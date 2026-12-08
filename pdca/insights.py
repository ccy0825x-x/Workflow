"""進階分析（參考亞東醫院 2026PA-B17「調劑錯誤動態分析平台」的分析面向）。

全部是純函式，月報簡報（deck.py）與互動平台（app.py）共用。
輸入都是 apply_rules() 之後的 DataFrame。
"""
from __future__ import annotations

import pandas as pd

from .rules import drug_key, is_tracked, pair_key

WEEKDAYS = ["一", "二", "三", "四", "五", "六", "日"]
HOUR_BANDS = [(0, 9, "09 前"), (9, 12, "09–12"), (12, 14, "12–14"), (14, 15, "14–15"),
              (15, 17, "15–17"), (17, 19, "17–19"), (19, 24, "19 後")]


# --------------------------------------------------------------------------- 時段
def weekday_counts(df: pd.DataFrame) -> pd.Series:
    s = df["時間戳記"].dt.dayofweek.value_counts().reindex(range(7), fill_value=0)
    s.index = [f"星期{WEEKDAYS[i]}" for i in s.index]
    return s


def hour_band(h: int) -> str:
    return next(lab for lo, hi, lab in HOUR_BANDS if lo <= h < hi)


def hour_band_counts(df: pd.DataFrame) -> pd.Series:
    labs = [b[2] for b in HOUR_BANDS]
    return df["時間戳記"].dt.hour.map(hour_band).value_counts().reindex(labs, fill_value=0)


def weekday_hour_matrix(df: pd.DataFrame) -> pd.DataFrame:
    """列＝時段、欄＝星期，用於熱圖。登錄時間≈發現時間，不一定是調劑當下。"""
    t = pd.DataFrame({"星期": df["時間戳記"].dt.dayofweek.map(lambda i: WEEKDAYS[i]),
                      "時段": df["時間戳記"].dt.hour.map(hour_band)})
    m = pd.crosstab(t["時段"], t["星期"])
    return m.reindex(index=[b[2] for b in HOUR_BANDS], columns=WEEKDAYS, fill_value=0)


# --------------------------------------------------------------------------- 易混淆排名
def lasa_ranking(df: pd.DataFrame, cfg: dict, min_count: int = 1) -> pd.DataFrame:
    """易混淆配對排名：A↔B 視為同一組，並標示是否「雙向」（A 拿成 B、B 也拿成 A 都發生過）。"""
    codes = set(cfg["lasa_codes"])
    d = df[df["代碼"].isin(codes) & (df["正確藥品"] != "") & (df["錯誤藥品"] != "")]
    cols = ["配對", "次數", "雙向", "類型", "最近發生", "狀態"]
    if d.empty:
        return pd.DataFrame(columns=cols)
    d = d.assign(_k=[pair_key(a, b) for a, b in zip(d["正確藥品"], d["錯誤藥品"])],
                 _dir=[drug_key(a) for a in d["正確藥品"]])
    rows = []
    for k, g in d.groupby("_k"):
        if len(g) < min_count:
            continue
        first = g.iloc[0]
        rows.append({
            "配對": f"{first['正確藥品']} ↔ {first['錯誤藥品']}",
            "次數": len(g),
            "雙向": "是" if g["_dir"].nunique() > 1 else "",
            "類型": "/".join(sorted(g["代碼"].unique())),
            "最近發生": g["時間戳記"].max().strftime("%Y/%m/%d"),
            "狀態": "已追蹤" if is_tracked(k, cfg) else "",
            "_key": k,
        })
    if not rows:
        return pd.DataFrame(columns=cols + ["_key"])
    out = pd.DataFrame(rows).sort_values(["次數", "最近發生"], ascending=False).reset_index(drop=True)
    return out


def drug_lookup(df: pd.DataFrame, name: str) -> tuple[pd.DataFrame, pd.DataFrame]:
    """藥品雙向查詢：輸入藥名（部分即可），回傳 (相關明細, 被混淆的對象統計)。"""
    q = name.strip().lower()
    if not q:
        return df.iloc[0:0], pd.DataFrame(columns=["對象藥品", "方向", "次數"])
    ok = df["正確藥品"].str.lower().str.contains(q, regex=False)
    bad = df["錯誤藥品"].str.lower().str.contains(q, regex=False)
    hit = df[ok | bad]
    # 同一筆的正確／錯誤藥品正規化後相同 = 只錯數量（例如 Stilnox 10mg 28# vs 14#），不算混淆
    hit = hit.assign(_same=[drug_key(a) == drug_key(b) for a, b in zip(hit["正確藥品"], hit["錯誤藥品"])])
    pool = hit[~hit["_same"]]
    partners = pd.concat([
        pd.DataFrame({"對象藥品": pool.loc[ok[pool.index], "錯誤藥品"], "方向": "應給此藥→給成"}),
        pd.DataFrame({"對象藥品": pool.loc[bad[pool.index], "正確藥品"], "方向": "應給→誤給成此藥"}),
    ])
    hit = hit.drop(columns="_same")
    partners = partners[partners["對象藥品"] != ""]
    partners = (partners.assign(_k=partners["對象藥品"].map(drug_key))
                .groupby(["_k", "方向"]).agg(對象藥品=("對象藥品", "first"), 次數=("對象藥品", "size"))
                .reset_index().drop(columns="_k").sort_values("次數", ascending=False))
    return hit, partners[["對象藥品", "方向", "次數"]]


# --------------------------------------------------------------------------- 介入成效
def _pair_match(row, pair) -> bool:
    a, b = (p.lower() for p in pair)
    ka, kb = drug_key(row["正確藥品"]), drug_key(row["錯誤藥品"])
    def m(x, t):
        return x == t or x.startswith(t + " ")
    return (m(ka, a) and m(kb, b)) or (m(ka, b) and m(kb, a))


def intervention_effect(hist: pd.DataFrame, iv: dict, end: pd.Timestamp,
                        volumes: dict | None = None) -> dict:
    """介入前後比較。

    iv = {name, pair: [A, B], date: 'YYYY-MM-DD', baseline_months: 3}
    volumes = {'2026-05': 處方張數或調劑品項數, ...}（選填；有才算每十萬次）
    沒有分母時只比較「月平均件數」，並在簡報註明限制。
    """
    date = pd.Timestamp(iv["date"])
    base_n = int(iv.get("baseline_months", 3))
    start = (date - pd.DateOffset(months=base_n)).normalize()
    d = hist[(hist["時間戳記"] >= start) & (hist["時間戳記"] < end)]
    d = d[d.apply(lambda r: _pair_match(r, iv["pair"]), axis=1)] if len(d) else d
    months = pd.period_range(start.to_period("M"), (end - pd.Timedelta(days=1)).to_period("M"), freq="M")
    monthly = d.groupby(d["時間戳記"].dt.to_period("M")).size().reindex(months, fill_value=0)
    before = d[d["時間戳記"] < date]
    after = d[d["時間戳記"] >= date]
    days_b = max((date - start).days, 1)
    days_a = max((end - date).days, 1)
    res = {
        "name": iv.get("name", " ↔ ".join(iv["pair"])), "pair": iv["pair"], "date": date,
        "monthly": monthly, "before_n": len(before), "after_n": len(after),
        "before_per30": len(before) / days_b * 30, "after_per30": len(after) / days_a * 30,
        "after_rows": after, "rate_before": None, "rate_after": None,
    }
    if volumes:
        vol = pd.Series({pd.Period(k, "M"): v for k, v in volumes.items()})
        vb = vol[[p for p in months if p < date.to_period("M")]].sum()
        va = vol[[p for p in months if p >= date.to_period("M")]].sum()
        if vb and va:
            res["rate_before"] = len(before) / vb * 1e5
            res["rate_after"] = len(after) / va * 1e5
    return res


def intervention_candidates(hist: pd.DataFrame, cfg: dict, end: pd.Timestamp,
                            months: int = 12, top: int = 5) -> pd.DataFrame:
    """近 N 月重複發生、尚未追蹤的配對 → 下一個介入標的候選（類似海報的 Bisoprolol）。"""
    d = hist[(hist["時間戳記"] >= end - pd.DateOffset(months=months)) & (hist["時間戳記"] < end)]
    r = lasa_ranking(d, cfg, min_count=2)
    if r.empty:
        return r
    return r[r["狀態"] != "已追蹤"].head(top).drop(columns="_key", errors="ignore")
