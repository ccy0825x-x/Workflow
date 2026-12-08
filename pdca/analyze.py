"""把篩選後的資料轉成簡報需要的統計數字（全部可測試、不碰檔案）。"""
from __future__ import annotations

from dataclasses import dataclass, field

import pandas as pd

from .rules import Audit, apply_rules, classify_cause, is_tracked, pair_key


def month_bounds(ym: str) -> tuple[pd.Timestamp, pd.Timestamp]:
    """'2026-11' → (2026-11-01 00:00, 2026-12-01 00:00)。"""
    start = pd.Timestamp(f"{ym}-01")
    return start, start + pd.offsets.MonthBegin(1)


def roc_label(ts: pd.Timestamp) -> str:
    return f"{ts.year - 1911}/{ts.month}"


@dataclass
class MonthReport:
    ym: str
    start: pd.Timestamp
    end: pd.Timestamp
    rows: pd.DataFrame                    # 本月明細（已套規則）
    total: int
    prev_total: int | None
    avg_prev: float | None                # 前 N 月平均（不含本月）
    by_type: pd.Series
    by_type_prev: pd.Series
    by_cause: pd.Series
    by_staff: pd.Series
    by_location: pd.Series
    trend: pd.Series                      # index=民國年/月
    type_trend: pd.DataFrame              # 近 6 月 × 類型
    lasa_pairs: pd.DataFrame              # 本月易混淆配對＋近 N 月次數
    watch_candidates: pd.DataFrame
    audit: Audit
    excluded_sites: pd.Series = field(default_factory=pd.Series)
    last_entry: pd.Timestamp | None = None
    # 進階分析（insights.py）
    weekday_12m: pd.Series = field(default_factory=pd.Series)
    hourband_12m: pd.Series = field(default_factory=pd.Series)
    lasa_rank_3m: pd.DataFrame = field(default_factory=pd.DataFrame)
    candidates_12m: pd.DataFrame = field(default_factory=pd.DataFrame)
    interventions: list = field(default_factory=list)
    blank_cause_rate: float = 0.0
    blank_cause_rate_prev: float | None = None


def build_report(raw: pd.DataFrame, ym: str, cfg: dict) -> MonthReport:
    start, end = month_bounds(ym)
    audit = Audit()
    cur = apply_rules(raw, cfg, start, end, audit)

    # 全期（只套院區＋去重），供趨勢與回溯
    hist = apply_rules(raw, cfg)
    hist = hist[hist["時間戳記"] < end]
    hist["月"] = hist["時間戳記"].dt.to_period("M")

    n_trend = cfg["report"]["trend_months"]
    periods = pd.period_range(end=pd.Period(ym, "M"), periods=n_trend, freq="M")
    counts = hist.groupby("月").size().reindex(periods, fill_value=0)
    # 第一筆資料之前的月份視為「無資料」而非 0
    first = hist["月"].min() if len(hist) else pd.Period(ym, "M")
    counts = counts[counts.index >= first]
    trend = pd.Series(counts.values, index=[f"{p.year - 1911}/{p.month}" for p in counts.index])

    prev_p = pd.Period(ym, "M") - 1
    prev_total = int(counts.get(prev_p, 0)) if prev_p >= first else None
    prev_window = counts[counts.index < pd.Period(ym, "M")].tail(6)
    avg_prev = float(prev_window.mean()) if len(prev_window) else None

    cur = cur.assign(原因分類=cur["疏失原因"].map(lambda s: classify_cause(s, cfg)))
    prev_rows = hist[hist["月"] == prev_p]

    type_order = [f"{c} {n}" for c, n in cfg["error_types"].items()]
    by_type = cur["類型"].value_counts()
    by_type_prev = prev_rows["類型"].value_counts()

    last6 = pd.period_range(end=pd.Period(ym, "M"), periods=6, freq="M")
    tt = (hist[hist["月"].isin(last6)].groupby(["類型", "月"]).size()
          .unstack(fill_value=0).reindex(columns=last6, fill_value=0))
    tt.columns = [f"{p.year - 1911}/{p.month}" for p in tt.columns]
    tt = tt.loc[[t for t in type_order if t in tt.index] + [t for t in tt.index if t not in type_order]]
    tt = tt[tt.sum(axis=1) > 0]

    lasa, cand = _lasa(cur, hist, ym, cfg)

    excl = raw[(raw["時間戳記"] >= start) & (raw["時間戳記"] < end)
               & ~raw["院區"].isin(cfg["site"]["include"])]

    from . import insights as ins
    last12 = hist[hist["時間戳記"] >= end - pd.DateOffset(months=12)]
    last3 = hist[hist["時間戳記"] >= end - pd.DateOffset(months=3)]
    ivs = [ins.intervention_effect(hist, iv, end, cfg.get("volumes") or None)
           for iv in (cfg.get("interventions") or [])]
    extra = dict(
        weekday_12m=ins.weekday_counts(last12),
        hourband_12m=ins.hour_band_counts(last12),
        lasa_rank_3m=ins.lasa_ranking(last3, cfg).drop(columns="_key", errors="ignore"),
        candidates_12m=ins.intervention_candidates(hist, cfg, end),
        interventions=ivs,
        blank_cause_rate=float((cur["疏失原因"] == "").mean()) if len(cur) else 0.0,
        blank_cause_rate_prev=float((prev_rows["疏失原因"] == "").mean()) if len(prev_rows) else None,
    )
    return MonthReport(**extra,
        ym=ym, start=start, end=end, rows=cur, total=len(cur),
        prev_total=prev_total, avg_prev=avg_prev,
        by_type=by_type.reindex([t for t in type_order if t in by_type.index]
                                + [t for t in by_type.index if t not in type_order]),
        by_type_prev=by_type_prev,
        by_cause=cur["原因分類"].value_counts(),
        by_staff=cur["調劑者"].replace("", "未填").value_counts(),
        by_location=cur["地點"].value_counts(),
        trend=trend, type_trend=tt, lasa_pairs=lasa, watch_candidates=cand,
        audit=audit, excluded_sites=excl["院區"].value_counts(),
        last_entry=cur["時間戳記"].max() if len(cur) else None,
    )


def _lasa(cur: pd.DataFrame, hist: pd.DataFrame, ym: str, cfg: dict):
    codes = set(cfg["lasa_codes"])
    wl = cfg["watchlist"]
    lb_start = pd.Period(ym, "M") - (wl["lookback_months"] - 1)

    def pairs(df):
        df = df[df["代碼"].isin(codes) & (df["正確藥品"] != "") & (df["錯誤藥品"] != "")]
        return df.assign(配對=[pair_key(a, b) for a, b in zip(df["正確藥品"], df["錯誤藥品"])])

    h = pairs(hist[hist["月"] >= lb_start])
    lb_counts = h.groupby("配對").size()
    c = pairs(cur)
    if c.empty:
        empty = pd.DataFrame(columns=["正確藥品", "錯誤藥品", "類型", "本月", f"近{wl['lookback_months']}月", "狀態"])
        return empty, empty
    g = (c.groupby("配對")
          .agg(正確藥品=("正確藥品", "first"), 錯誤藥品=("錯誤藥品", "first"),
               類型=("代碼", "first"), 本月=("代碼", "size"))
          .reset_index())
    col = f"近{wl['lookback_months']}月"
    g[col] = g["配對"].map(lb_counts).fillna(0).astype(int)
    g["狀態"] = ["已追蹤" if is_tracked(k, cfg) else
                 ("建議列入觀察" if n >= wl["min_count"] else "")
                 for k, n in zip(g["配對"], g[col])]
    g = g.sort_values([col, "本月"], ascending=False).drop(columns="配對").reset_index(drop=True)
    return g, g[g["狀態"] == "建議列入觀察"]
