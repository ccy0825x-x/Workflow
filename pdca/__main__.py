"""命令列：python -m pdca --xlsx 匯出檔.xlsx [--month 2026-11] [--out 報告.pptx]

未指定 --month 時，預設產生「上個月」的報告（每月初執行即可）。
"""
from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd

from .analyze import build_report
from .deck import build_deck
from .rules import load_config, load_workbook


def previous_month(now: datetime) -> str:
    return (pd.Timestamp(now.date()).replace(day=1) - pd.Timedelta(days=1)).strftime("%Y-%m")


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(prog="pdca", description="和平院區調劑疏失 PDCA 月報產生器")
    ap.add_argument("--xlsx", required=True, help="從 Google Sheets 匯出的「調劑疏失雲端紀錄表 (回應)」.xlsx")
    ap.add_argument("--month", help="報告月份 YYYY-MM；預設上個月")
    ap.add_argument("--out", help="輸出 .pptx 路徑；預設 output/調劑疏失PDCA_115年11月.pptx")
    ap.add_argument("--config", help="規則檔，預設 config/rules.yaml")
    ap.add_argument("--no-staff", action="store_true", help="不產生「調劑者分布」頁")
    ap.add_argument("--summary-json", help="另存統計摘要 JSON（給自動化流程回報用）")
    a = ap.parse_args(argv)

    cfg = load_config(a.config)
    now = datetime.now(ZoneInfo(cfg["period"]["timezone"])).replace(tzinfo=None)
    ym = a.month or previous_month(now)
    raw = load_workbook(a.xlsx, cfg)
    rep = build_report(raw, ym, cfg)

    start = rep.start
    out = Path(a.out or f"output/調劑疏失PDCA_{start.year - 1911}年{start.month:02d}月.pptx")
    out.parent.mkdir(parents=True, exist_ok=True)
    build_deck(rep, cfg, str(out), show_staff=not a.no_staff, generated_at=now)

    summary = {
        "month": ym, "total": rep.total, "prev_total": rep.prev_total,
        "avg_prev_6m": None if rep.avg_prev is None else round(rep.avg_prev, 1),
        "by_type": {k: int(v) for k, v in rep.by_type.items()},
        "watch_candidates": [f"{a} ↔ {b}" for a, b in
                             zip(rep.watch_candidates["正確藥品"], rep.watch_candidates["錯誤藥品"])],
        "flags": len(rep.audit.flags),
        "last_entry": None if rep.last_entry is None else f"{rep.last_entry:%Y-%m-%d %H:%M}",
        "partial_month": now < rep.end.to_pydatetime(),
        "output": str(out),
    }
    if a.summary_json:
        Path(a.summary_json).write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
