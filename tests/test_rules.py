"""規則測試（合成資料，不含真實人員或病人資料）。

每個測試對應 docs/VALIDATION.md 的一條驗證；用真實資料驗證的結果記錄在該文件。
"""
import pandas as pd
import pytest

from pdca.analyze import build_report, month_bounds
from pdca.rules import (COLS, Audit, apply_rules, classify_cause, drug_key, error_code,
                        is_tracked, load_config, normalize_sheet, pair_key)

CFG = load_config()


def row(ts, site="和平", code="B06數量不符", ok="DrugA 28#", bad="DrugA 30#", who="甲",
        cause="看錯數量", src="表單回應 1", loc="門診", note=""):
    return {"時間戳記": pd.Timestamp(ts), "院區": site, "地點": loc, "錯誤類型": code,
            "正確藥品": ok, "錯誤藥品": bad, "其他如裝訂錯誤需敘述情況者": note,
            "發藥者": "", "覆核者": "乙", "調劑者": who, "疏失原因": cause, "來源": src}


def frame(rows):
    return pd.DataFrame(rows)


# R2：月份含 1 日當天、不含次月 1 日（重現 Google Sheets「日期晚於」漏算問題）
def test_month_includes_first_day():
    df = frame([row("2026-10-01 17:21"), row("2026-10-01 17:22"), row("2026-10-15 09:00"),
                row("2026-10-31 23:59"), row("2026-11-01 00:00"), row("2026-09-30 23:59")])
    s, e = month_bounds("2026-10")
    out = apply_rules(df, CFG, s, e)
    assert len(out) == 4
    # 舊樞紐做法：DATE_AFTER 10/1 → 會少 2 筆
    assert (df["時間戳記"] >= pd.Timestamp("2026-10-02")).sum() - 1 == 2


# R1：排除非和平
def test_site_filter():
    df = frame([row("2026-10-02", site="和平"), row("2026-10-02 01:00", site="婦幼")])
    out = apply_rules(df, CFG, *month_bounds("2026-10"))
    assert out["院區"].tolist() == ["和平"]


# R4：歸檔與表單重複只算一次，且保留表單版本
def test_dedupe_prefers_live():
    a = row("2026-10-02 10:00", src="115年和平", cause="舊")
    b = row("2026-10-02 10:00", src="表單回應 1", cause="新")
    out = apply_rules(frame([a, b]), CFG, *month_bounds("2026-10"))
    assert len(out) == 1 and out.iloc[0]["疏失原因"] == "新"


# R5：表單文字變體歸入同一代碼
@pytest.mark.parametrize("txt,code", [("B06數量不符", "B06"), ("B09某藥部分夾雜錯誤/易混淆藥品", "B09"),
                                      ("B09某藥部分夾雜錯誤", "B09"), ("  B01藥名錯誤   ", "B01"), ("", "未分類")])
def test_error_code(txt, code):
    assert error_code(txt) == code


# R6：組長更正 *B07...by → 以 B07 統計；其他 by 註記只標示
def test_correction_and_note():
    df = frame([row("2026-01-08 15:23", code="B08藥品裝錯藥袋", cause="*B07裝釘錯誤by昱臻"),
                row("2026-01-09 10:00", code="B01藥名錯誤", cause="看太快//誤植發藥藥師by昱臻")])
    audit = Audit()
    out = apply_rules(df, CFG, *month_bounds("2026-01"), audit=audit)
    assert out["代碼"].tolist() == ["B07", "B01"]
    kinds = [f["說明"] for f in audit.flags]
    assert "類型更正 B08→B07" in kinds and "含組長註記，請人工確認" in kinds


# R7：原因分類
@pytest.mark.parametrize("txt,cat", [("看錯數量", "數量判讀錯誤"), ("殘留印象", "殘留印象"),
                                     ("位置相近", "位置相近／拿錯"), ("看太快", "匆忙／分心"),
                                     ("", "未填／無法分類"), ("完全沒有印象", "其他")])
def test_classify_cause(txt, cat):
    assert classify_cause(txt, CFG) == cat


# R8：藥名正規化與已追蹤配對
@pytest.mark.parametrize("raw,key", [("Stilnox[CR]6.25mg (管4)(Zolpidem)", "stilnox cr 6.25"),
                                     ("綠Amaryl 56#", "amaryl"), ("Allegra 60 28#", "allegra 60"),
                                     ("Lactulose 60ml *5", "lactulose 60ml"), ("Clopine 28", "clopine"),
                                     ("11/12 M0003 Brown mixture 2罐", "m0003 brown mixture 2罐")])
def test_drug_key(raw, key):
    assert drug_key(raw) == key


def test_tracked_pairs():
    assert is_tracked(pair_key("Exelon 3mg 56#", "Exmem 56#"), CFG)
    assert is_tracked(pair_key("Amaryl M 56#", "綠Amaryl 56#"), CFG)
    assert not is_tracked(pair_key("Xanax XR 28#", "Xanax 28#"), CFG)


def test_watchlist_candidate_needs_repeat():
    rows = [row("2026-09-05", code="B05劑型錯誤", ok="Xanax XR 28#", bad="Xanax 28#"),
            row("2026-10-06", code="B05劑型錯誤", ok="Xanax XR 28#", bad="Xanax 28#"),
            row("2026-10-07", code="B01藥名錯誤", ok="Zoloft 28#", bad="Zulitor 28#")]
    rep = build_report(frame(rows), "2026-10", CFG)
    assert rep.watch_candidates["正確藥品"].tolist() == ["Xanax XR 28#"]


def test_report_numbers_and_deck(tmp_path):
    from pdca.deck import build_deck
    rows = [row(f"2026-09-{d:02d} 10:00") for d in range(1, 11)]
    rows += [row(f"2026-10-{d:02d} 10:00", code="B01藥名錯誤" if d % 3 == 0 else "B06數量不符",
                 ok="Amaryl M", bad="Amaryl") for d in range(1, 21)]
    rows += [row("2026-10-05 11:00", site="婦幼")]
    rep = build_report(frame(rows), "2026-10", CFG)
    assert rep.total == 20 and rep.prev_total == 10
    assert rep.by_type["B01 藥名錯誤"] == 6 and rep.excluded_sites["婦幼"] == 1
    out = build_deck(rep, CFG, str(tmp_path / "t.pptx"))
    from pptx import Presentation
    assert len(Presentation(out).slides) >= 11


def test_normalize_sheet_strips_headers():
    df = pd.DataFrame([["2026/10/1 下午 5:21:26"] + ["x"] * 10], columns=[c + " " for c in COLS])
    out = normalize_sheet(df, "t")
    assert list(out.columns[:11]) == COLS


# --------------------------------------------------------------- insights（亞東海報對照的分析面向）
from pdca import insights as ins  # noqa: E402


def test_weekday_and_hour():
    df = frame([row("2026-11-02 15:30"), row("2026-11-02 16:10"), row("2026-11-03 10:00")])  # 一、一、二
    d = apply_rules(df, CFG)
    wd = ins.weekday_counts(d)
    assert wd["星期一"] == 2 and wd["星期二"] == 1 and wd.sum() == 3
    assert ins.hour_band_counts(d)["15–17"] == 2
    assert ins.weekday_hour_matrix(d).loc["15–17", "一"] == 2


def test_lasa_ranking_bidirectional():
    rows = [row("2026-10-01", code="B01藥名錯誤", ok="Kascoal", bad="Famotidine"),
            row("2026-10-02", code="B01藥名錯誤", ok="Famotidine", bad="Kascoal"),
            row("2026-10-03", code="B05劑型錯誤", ok="Xanax XR 28#", bad="Xanax 28#")]
    r = ins.lasa_ranking(apply_rules(frame(rows), CFG), CFG)
    top = r.iloc[0]
    assert top["次數"] == 2 and top["雙向"] == "是"


def test_drug_lookup_ignores_quantity_only_errors():
    rows = [row("2026-10-01", code="B06數量不符", ok="Stilnox 10mg 28#", bad="Stilnox 10mg 14#"),
            row("2026-10-02", code="B04含量錯誤", ok="Stilnox CR 6.25mg 28#", bad="Stilnox 10mg 28#")]
    hit, partners = ins.drug_lookup(apply_rules(frame(rows), CFG), "stilnox")
    assert len(hit) == 2 and len(partners) == 2          # 只有 6.25↔10 這一組，兩個方向各一
    assert set(partners["方向"]) == {"應給此藥→給成", "應給→誤給成此藥"}


def test_intervention_effect_counts_and_rate():
    rows = [row(f"2026-0{m}-10", code="B04含量錯誤", ok="Stilnox CR 6.25 28#", bad="Stilnox 10 28#")
            for m in (5, 6, 7)]
    rows += [row("2026-09-10", code="B04含量錯誤", ok="Stilnox 10 28#", bad="Stilnox CR 6.25 28#")]
    h = apply_rules(frame(rows), CFG)
    iv = {"pair": ["Stilnox CR 6.25", "Stilnox 10"], "date": "2026-08-01", "baseline_months": 3}
    res = ins.intervention_effect(h, iv, pd.Timestamp("2026-10-01"),
                                  volumes={f"2026-0{m}": 100000 for m in range(5, 10)})
    assert res["before_n"] == 3 and res["after_n"] == 1
    assert res["rate_before"] == pytest.approx(1.0) and res["rate_after"] == pytest.approx(0.5)


def test_intervention_slide_rendered(tmp_path):
    from pptx import Presentation
    from pdca.deck import build_deck
    cfg = dict(CFG, interventions=[{"name": "T", "pair": ["Stilnox CR 6.25", "Stilnox 10"],
                                    "date": "2026-10-15"}])
    rows = [row("2026-10-20", code="B04含量錯誤", ok="Stilnox CR 6.25", bad="Stilnox 10")]
    rep = build_report(frame(rows), "2026-10", cfg)
    out = build_deck(rep, cfg, str(tmp_path / "iv.pptx"))
    titles = [sh.text_frame.text for s in Presentation(out).slides for sh in s.shapes if sh.has_text_frame]
    assert any(t.startswith("介入成效：T") for t in titles)
