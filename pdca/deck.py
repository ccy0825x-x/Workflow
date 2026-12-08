"""產生 PDCA 月報簡報（.pptx，可直接上傳 Google 簡報或用 PowerPoint／Keynote 開啟）。

圖表一律用 PowerPoint 原生圖表，開啟後仍可點選修改數字。
"""
from __future__ import annotations

from datetime import datetime

import pandas as pd
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

from .analyze import MonthReport, roc_label

FONT = "Noto Sans TC"
INK = RGBColor(0x1F, 0x29, 0x37)
MUTED = RGBColor(0x6B, 0x72, 0x80)
ACCENT = RGBColor(0x0F, 0x76, 0x6E)      # teal
ACCENT2 = RGBColor(0x9C, 0xA3, 0xAF)     # 上月：灰
WARN = RGBColor(0xB4, 0x53, 0x09)
GOOD = RGBColor(0x04, 0x78, 0x57)
LINE = RGBColor(0xE5, 0xE7, 0xEB)
PANEL = RGBColor(0xF3, 0xF4, 0xF6)
W, H = Inches(13.333), Inches(7.5)


# --------------------------------------------------------------------------- 小工具
def _font(run, size, bold=False, color=INK):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = FONT
    rpr = run._r.get_or_add_rPr()
    ea = rpr.find(qn("a:ea"))
    if ea is None:
        ea = rpr.makeelement(qn("a:ea"), {})
        rpr.append(ea)
    ea.set("typeface", FONT)


def _text(slide, x, y, w, h, lines, size=16, color=INK, bold=False, align=PP_ALIGN.LEFT,
          anchor=MSO_ANCHOR.TOP, spacing=1.15):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(0.05)
    if isinstance(lines, str):
        lines = [lines]
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = spacing
        segs = line if isinstance(line, list) else [(line, {})]
        for seg, opt in segs:
            r = p.add_run()
            r.text = seg
            _font(r, opt.get("size", size), opt.get("bold", bold), opt.get("color", color))
    return tb


def _rect(slide, x, y, w, h, fill=PANEL, line=None):
    from pptx.enum.shapes import MSO_SHAPE
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h)
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
    s.shadow.inherit = False
    return s


def _header(prs, title, subtitle=None):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _rect(s, 0, 0, W, Inches(0.12), fill=ACCENT)
    _text(s, Inches(0.6), Inches(0.35), Inches(12), Inches(0.7), title, size=28, bold=True)
    if subtitle:
        _text(s, Inches(0.6), Inches(0.98), Inches(12), Inches(0.4), subtitle, size=13, color=MUTED)
    return s


def _footer(slide, text):
    _text(slide, Inches(0.6), Inches(7.05), Inches(12.1), Inches(0.3), text, size=9, color=MUTED)


def _style_chart(chart, legend=False):
    chart.font.size = Pt(12)
    chart.font.name = FONT
    chart.font.color.rgb = INK
    chart.has_title = False
    chart.has_legend = legend
    if legend:
        chart.legend.position = XL_LEGEND_POSITION.TOP
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(12)
    try:
        va = chart.value_axis
        va.has_major_gridlines = True
        va.major_gridlines.format.line.color.rgb = LINE
        va.format.line.fill.background()
        va.tick_labels.font.color.rgb = MUTED
        ca = chart.category_axis
        ca.format.line.color.rgb = LINE
        ca.tick_labels.font.color.rgb = INK
    except (AttributeError, ValueError):
        pass


def _table(slide, x, y, w, df: pd.DataFrame, col_w=None, size=11, row_h=0.32, header_fill=ACCENT,
           highlight=None):
    rows, cols = len(df) + 1, len(df.columns)
    shp = slide.shapes.add_table(rows, cols, x, y, w, Inches(row_h * rows))
    tbl = shp.table
    tblPr = tbl._tbl.tblPr
    style = tblPr.find(qn("a:tableStyleId"))
    if style is not None:
        style.text = "{5940675A-B579-460E-94D1-54222C63F5DA}"   # No Style, Table Grid
    if col_w:
        total = sum(col_w)
        for i, cw in enumerate(col_w):
            tbl.columns[i].width = Emu(int(w * cw / total))
    for r in range(rows):
        tbl.rows[r].height = Inches(row_h)
        for c in range(cols):
            cell = tbl.cell(r, c)
            cell.margin_left = cell.margin_right = Inches(0.06)
            cell.margin_top = cell.margin_bottom = Inches(0.02)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            val = df.columns[c] if r == 0 else df.iat[r - 1, c]
            txt = "" if val is None or (isinstance(val, float) and pd.isna(val)) else str(val)
            cell.text = ""
            p = cell.text_frame.paragraphs[0]
            run = p.add_run()
            run.text = txt
            num = r > 0 and isinstance(val, (int, float)) and not isinstance(val, bool)
            p.alignment = PP_ALIGN.RIGHT if num else PP_ALIGN.LEFT
            cell.fill.solid()
            if r == 0:
                cell.fill.fore_color.rgb = header_fill
                _font(run, size, True, RGBColor(0xFF, 0xFF, 0xFF))
            else:
                hl = highlight(r - 1) if highlight else None
                cell.fill.fore_color.rgb = hl or (PANEL if r % 2 == 0 else RGBColor(0xFF, 0xFF, 0xFF))
                _font(run, size)
    return tbl


def _pct(a, b):
    if b in (None, 0):
        return "—"
    d = (a - b) / b * 100
    return f"{'+' if d >= 0 else ''}{d:.0f}%"


# --------------------------------------------------------------------------- 主程式
def build_deck(r: MonthReport, cfg: dict, out_path: str, show_staff: bool = True,
               generated_at: datetime | None = None) -> str:
    rc = cfg["report"]
    prs = Presentation()
    prs.slide_width, prs.slide_height = W, H
    generated_at = generated_at or datetime.now()
    month_label = f"{r.start.year - 1911} 年 {r.start.month} 月"
    period = f"{r.start:%Y/%m/%d}–{(r.end - pd.Timedelta(days=1)):%Y/%m/%d}"
    foot = (f"資料來源：調劑疏失雲端紀錄表（{period}，院區＝{'/'.join(cfg['site']['include'])}）"
            f"｜產出 {generated_at:%Y/%m/%d %H:%M}｜自動產生，數字可於圖表上直接修改")
    partial = r.last_entry is not None and generated_at < r.end.to_pydatetime()

    # 1 封面 ------------------------------------------------------------------
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _rect(s, 0, 0, Inches(0.35), H, fill=ACCENT)
    _text(s, Inches(1.0), Inches(2.2), Inches(11), Inches(1.0), rc["title"], size=40, bold=True)
    _text(s, Inches(1.0), Inches(3.25), Inches(11), Inches(0.7), month_label, size=28, color=ACCENT, bold=True)
    sub = [f"{rc['unit']}｜資料區間 {period}｜共 {r.total} 件"]
    if partial:
        sub.append([(f"⚠ 本月尚未結束，資料截至 {r.last_entry:%m/%d %H:%M}，為暫定數字", {"color": WARN})])
    _text(s, Inches(1.0), Inches(4.1), Inches(11), Inches(1.0), sub, size=16, color=MUTED)

    # 2 本月重點 ----------------------------------------------------------------
    s = _header(prs, "本月重點", f"{month_label}｜和平院區")
    kpis = [("本月件數", f"{r.total}", ""),
            ("上月件數", "—" if r.prev_total is None else f"{r.prev_total}", f"本月 {_pct(r.total, r.prev_total)}"),
            ("前 6 月平均", "—" if r.avg_prev is None else f"{r.avg_prev:.1f}", f"本月 {_pct(r.total, r.avg_prev)}"),
            ("品項錯誤（LASA）", f"{int(r.rows['代碼'].isin(cfg['lasa_codes']).sum())}",
             f"占 {r.rows['代碼'].isin(cfg['lasa_codes']).mean() * 100:.0f}%" if r.total else "")]
    cw = Inches(2.9)
    for i, (lab, val, note) in enumerate(kpis):
        x = Inches(0.6) + i * (cw + Inches(0.2))
        _rect(s, x, Inches(1.6), cw, Inches(1.7))
        _text(s, x + Inches(0.2), Inches(1.72), cw, Inches(0.4), lab, size=13, color=MUTED)
        _text(s, x + Inches(0.2), Inches(2.08), cw, Inches(0.8), val, size=40, bold=True)
        if note:
            up = note.split()[-1].startswith("+")
            _text(s, x + Inches(0.2), Inches(2.85), cw, Inches(0.35), note, size=12,
                  color=WARN if up else GOOD)
    _text(s, Inches(0.6), Inches(3.65), Inches(12.1), Inches(3.2), _highlights(r, cfg), size=16, spacing=1.35)
    _footer(s, foot)

    # 3 趨勢 -------------------------------------------------------------------
    s = _header(prs, "月件數趨勢", f"近 {len(r.trend)} 個月（民國年/月）")
    cd = CategoryChartData()
    cd.categories = list(r.trend.index)
    cd.add_series("件數", [int(v) for v in r.trend.values])
    ch = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Inches(0.6), Inches(1.5), Inches(12.1),
                            Inches(5.3), cd).chart
    _style_chart(ch)
    ser = ch.plots[0].series[0]
    ser.format.line.color.rgb = ACCENT
    ser.format.line.width = Pt(2.5)
    ser.smooth = False
    ser.marker.format.fill.solid()
    ser.marker.format.fill.fore_color.rgb = ACCENT
    ser.marker.format.line.color.rgb = ACCENT
    pl = ch.plots[0]
    pl.has_data_labels = True
    pl.data_labels.font.size = Pt(11)
    pl.data_labels.position = XL_LABEL_POSITION.ABOVE
    _footer(s, foot)

    # 4 錯誤類型 本月 vs 上月 ------------------------------------------------------
    s = _header(prs, "錯誤類型分布", "本月 vs 上月（依錯誤代碼歸類；組長更正後的代碼已套用）")
    types = list(r.by_type.index)
    if types:
        cd = CategoryChartData()
        cd.categories = types
        cd.add_series(f"本月 {roc_label(r.start)}", [int(r.by_type.get(t, 0)) for t in types])
        cd.add_series("上月", [int(r.by_type_prev.get(t, 0)) for t in types])
        ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(0.6), Inches(1.5), Inches(8.0),
                                Inches(5.4), cd).chart
        _style_chart(ch, legend=True)
        ch.category_axis.reverse_order = True
        ch.plots[0].gap_width = 60
        ch.plots[0].overlap = -10
        ch.plots[0].series[0].format.fill.solid()
        ch.plots[0].series[0].format.fill.fore_color.rgb = ACCENT
        ch.plots[0].series[1].format.fill.solid()
        ch.plots[0].series[1].format.fill.fore_color.rgb = ACCENT2
        ch.plots[0].has_data_labels = True
        ch.plots[0].data_labels.font.size = Pt(11)
        tbl = pd.DataFrame({"錯誤類型": types,
                            "件數": [int(r.by_type[t]) for t in types],
                            "占比": [f"{r.by_type[t] / r.total * 100:.0f}%" for t in types]})
        _table(s, Inches(8.9), Inches(1.6), Inches(3.8), tbl, col_w=[3.2, 1, 1], size=11)
    _footer(s, foot)

    # 5 近 6 月 × 類型 -----------------------------------------------------------
    s = _header(prs, "近 6 個月錯誤類型", "用來看對策是否有效（Check）")
    tt = r.type_trend.copy()
    if not tt.empty:
        tt.loc["合計"] = tt.sum()
        tt = tt.reset_index().rename(columns={"類型": "錯誤類型", "index": "錯誤類型"})
        for c in tt.columns[1:]:
            tt[c] = tt[c].astype(int)
        last = len(tt) - 1
        _table(s, Inches(0.6), Inches(1.6), Inches(12.1), tt, col_w=[3.4] + [1] * (len(tt.columns) - 1),
               size=13, row_h=0.4, highlight=lambda i: LINE if i == last else None)
    _footer(s, foot)

    # 6 疏失原因 ---------------------------------------------------------------
    s = _header(prs, "疏失原因分類", "依「疏失原因」欄關鍵字自動分類（規則見 config/rules.yaml）")
    if len(r.by_cause):
        cd = CategoryChartData()
        cd.categories = list(r.by_cause.index)
        cd.add_series("件數", [int(v) for v in r.by_cause.values])
        ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(0.6), Inches(1.5), Inches(7.6),
                                Inches(5.4), cd).chart
        _style_chart(ch)
        ch.category_axis.reverse_order = True
        ch.plots[0].gap_width = 60
        ch.plots[0].series[0].format.fill.solid()
        ch.plots[0].series[0].format.fill.fore_color.rgb = ACCENT
        ch.plots[0].has_data_labels = True
        ch.plots[0].data_labels.font.size = Pt(11)
    loc = r.by_location.reset_index()
    loc.columns = ["地點", "件數"]
    _text(s, Inches(8.6), Inches(1.55), Inches(4), Inches(0.4), "依地點", size=14, bold=True)
    _table(s, Inches(8.6), Inches(2.0), Inches(4.1), loc, col_w=[3, 1], size=12)
    uncat = int(r.by_cause.get(cfg["uncategorized_label"], 0))
    if uncat:
        _text(s, Inches(8.6), Inches(2.2 + 0.32 * (len(loc) + 1)), Inches(4.1), Inches(1.2),
              f"⚠ {uncat} 件未填疏失原因，建議提醒同仁登錄時填寫，否則無法做原因分析。",
              size=12, color=WARN)
    _footer(s, foot)

    # 7 易混淆藥品 -------------------------------------------------------------
    lb = cfg["watchlist"]["lookback_months"]
    s = _header(prs, "易混淆藥品（LASA）配對",
                f"本月 B01/B04/B05/B09 的正確↔錯誤配對；近 {lb} 月 ≥ {cfg['watchlist']['min_count']} 次者建議列入觀察清單")
    lp = r.lasa_pairs.head(13)
    if len(lp):
        def hl(i):
            st = lp.iloc[i]["狀態"]
            return RGBColor(0xFE, 0xF3, 0xC7) if st == "建議列入觀察" else (
                RGBColor(0xD1, 0xFA, 0xE5) if st == "已追蹤" else None)
        _table(s, Inches(0.6), Inches(1.55), Inches(12.1), lp, col_w=[3.4, 3.4, 0.9, 0.9, 1.0, 1.8],
               size=11, row_h=0.36, highlight=hl)
        if len(r.lasa_pairs) > len(lp):
            _text(s, Inches(0.6), Inches(6.7), Inches(12), Inches(0.3),
                  f"另有 {len(r.lasa_pairs) - len(lp)} 組，見附錄明細", size=11, color=MUTED)
    else:
        _text(s, Inches(0.6), Inches(1.8), Inches(12), Inches(0.5), "本月無品項錯誤。", size=16)
    _footer(s, foot)

    # 7b 易混淆排名（近 3 月，雙向）＋介入標的候選（近 12 月） ------------------------
    s = _header(prs, "易混淆藥品排名與介入標的",
                "左：近 3 個月配對排名（A↔B 合併計算，標示雙向）｜右：近 12 個月重複 ≥2 次、尚未追蹤 → 介入候選")
    rk = r.lasa_rank_3m.head(12)
    if len(rk):
        _table(s, Inches(0.6), Inches(1.55), Inches(7.4), rk[["配對", "次數", "雙向", "類型", "狀態"]],
               col_w=[4.6, 0.8, 0.8, 0.9, 1.1], size=10.5, row_h=0.36)
    _text(s, Inches(8.3), Inches(1.5), Inches(4.4), Inches(0.4), "介入標的候選", size=14, bold=True)
    cand = r.candidates_12m
    if len(cand):
        _table(s, Inches(8.3), Inches(1.95), Inches(4.4), cand[["配對", "次數", "最近發生"]],
               col_w=[3.0, 0.7, 1.3], size=10.5, row_h=0.36,
               highlight=lambda i: RGBColor(0xFE, 0xF3, 0xC7) if i == 0 else None)
        _text(s, Inches(8.3), Inches(2.05 + 0.36 * (len(cand) + 1)), Inches(4.4), Inches(1.6),
              ["建議做法：選第 1 名，改藥盒標示／分櫃，於 config 的 interventions 填入介入日期，"
               "之後每月自動產出介入前後比較。"], size=11.5, color=MUTED)
    _footer(s, foot)

    # 7c 時段分析 -------------------------------------------------------------
    s = _header(prs, "錯誤登錄時段（近 12 個月）",
                "依登錄時間；近似發現時間，不一定是調劑當下")
    for j, (ser, lab) in enumerate([(r.weekday_12m, "星期"), (r.hourband_12m, "時段")]):
        if ser.sum() == 0:
            continue
        cd = CategoryChartData()
        cd.categories = list(ser.index)
        cd.add_series("件數", [int(v) for v in ser.values])
        x = Inches(0.6) + j * Inches(6.15)
        ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, x, Inches(1.9), Inches(5.95),
                                Inches(4.2), cd).chart
        _style_chart(ch)
        ch.plots[0].gap_width = 50
        ch.plots[0].series[0].format.fill.solid()
        ch.plots[0].series[0].format.fill.fore_color.rgb = ACCENT
        ch.plots[0].has_data_labels = True
        ch.plots[0].data_labels.font.size = Pt(11)
        _text(s, x, Inches(1.45), Inches(5.9), Inches(0.4), f"依{lab}", size=14, bold=True)
    wd = r.weekday_12m
    if wd.sum():
        mon_thu = wd.iloc[:4].sum() / wd.sum() * 100
        hb = r.hourband_12m
        _text(s, Inches(0.6), Inches(6.25), Inches(12.1), Inches(0.7),
              f"最多：{wd.idxmax()}（{wd.max()} 件，{wd.max() / wd.sum() * 100:.0f}%）｜星期一至四占 {mon_thu:.0f}%｜"
              f"時段最多 {hb.idxmax()}（{hb.max() / hb.sum() * 100:.0f}%）→ 可在尖峰時段加強覆核人力",
              size=13)
    _footer(s, foot)

    # 7d 介入成效（有設定才產生） ------------------------------------------------
    for iv in r.interventions:
        s = _header(prs, f"介入成效：{iv['name']}",
                    f"介入日 {iv['date']:%Y/%m/%d}｜配對：{' ↔ '.join(iv['pair'])}（雙向合併）")
        mon = iv["monthly"]
        cd = CategoryChartData()
        cd.categories = [f"{p.year - 1911}/{p.month}" for p in mon.index]
        cd.add_series("件數", [int(v) for v in mon.values])
        ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(1.5), Inches(7.6),
                                Inches(5.3), cd).chart
        _style_chart(ch)
        ch.plots[0].gap_width = 60
        ser = ch.plots[0].series[0]
        ip = iv["date"].to_period("M")
        for k, p in enumerate(mon.index):
            pt = ser.points[k]
            pt.format.fill.solid()
            pt.format.fill.fore_color.rgb = ACCENT if p >= ip else ACCENT2
        ch.plots[0].has_data_labels = True
        if iv["rate_before"] is not None:
            cards = [("每十萬次（前）", f"{iv['rate_before']:.2f}"), ("每十萬次（後）", f"{iv['rate_after']:.2f}"),
                     ("變化", _pct(iv["rate_after"], iv["rate_before"]))]
        else:
            cards = [("介入前 每 30 天", f"{iv['before_per30']:.2f} 件"),
                     ("介入後 每 30 天", f"{iv['after_per30']:.2f} 件"),
                     ("介入後累計", f"{iv['after_n']} 件")]
        for k, (lab, val) in enumerate(cards):
            y = Inches(1.6) + k * Inches(1.25)
            _rect(s, Inches(8.5), y, Inches(4.2), Inches(1.1))
            _text(s, Inches(8.7), y + Inches(0.08), Inches(4), Inches(0.35), lab, size=12, color=MUTED)
            _text(s, Inches(8.7), y + Inches(0.42), Inches(4), Inches(0.6), val, size=26, bold=True)
        note = ("未提供調劑量分母，僅比較件數；在 config 的 volumes 填入每月調劑量即可改算每十萬次錯誤率。"
                if iv["rate_before"] is None else "錯誤率＝件數 ÷ 當期調劑量 × 100,000。")
        _text(s, Inches(8.5), Inches(5.45), Inches(4.2), Inches(1.4), note, size=11, color=MUTED)
        _footer(s, foot)

    # 8 調劑者 -----------------------------------------------------------------
    if show_staff and len(r.by_staff):
        s = _header(prs, "調劑者分布", "用於個別輔導與排班參考，非懲處依據")
        cd = CategoryChartData()
        cd.categories = list(r.by_staff.index)
        cd.add_series("件數", [int(v) for v in r.by_staff.values])
        ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(1.5), Inches(12.1),
                                Inches(5.4), cd).chart
        _style_chart(ch)
        ch.plots[0].gap_width = 50
        ch.plots[0].series[0].format.fill.solid()
        ch.plots[0].series[0].format.fill.fore_color.rgb = ACCENT
        ch.plots[0].has_data_labels = True
        ch.plots[0].data_labels.font.size = Pt(11)
        _footer(s, foot)

    # 9 PDCA ------------------------------------------------------------------
    s = _header(prs, "PDCA 改善循環", "自動草擬，請於報告前依現場討論修改")
    boxes = _pdca_text(r, cfg)
    bw, bh = Inches(5.95), Inches(2.6)
    for i, (k, (title, body)) in enumerate(boxes.items()):
        x = Inches(0.6) + (i % 2) * (bw + Inches(0.2))
        y = Inches(1.5) + (i // 2) * (bh + Inches(0.2))
        _rect(s, x, y, bw, bh)
        _rect(s, x, y, Inches(0.12), bh, fill=ACCENT)
        _text(s, x + Inches(0.3), y + Inches(0.12), bw - Inches(0.4), Inches(0.45),
              [[(k + "  ", {"color": ACCENT, "bold": True, "size": 20}), (title, {"bold": True, "size": 16})]])
        _text(s, x + Inches(0.3), y + Inches(0.62), bw - Inches(0.45), bh - Inches(0.7), body, size=12.5,
              spacing=1.25)
    _footer(s, foot)

    # 10 資料品質 --------------------------------------------------------------
    s = _header(prs, "篩選紀錄與待確認事項", "每一步規則篩掉多少筆，可回頭核對原始表單")
    steps = pd.DataFrame([(n, b, a, b - a) for n, b, a in r.audit.steps], columns=["步驟", "前", "後", "排除"])
    _table(s, Inches(0.6), Inches(1.55), Inches(6.2), steps, col_w=[3.4, 0.9, 0.9, 0.9], size=11)
    extra = []
    if len(r.excluded_sites):
        extra.append("本月排除院區：" + "、".join(f"{k} {v} 件" for k, v in r.excluded_sites.items()))
    _text(s, Inches(0.6), Inches(1.75 + 0.32 * (len(steps) + 1)), Inches(6.2), Inches(1), extra, size=12,
          color=MUTED)
    flags = pd.DataFrame(r.audit.flags)
    _text(s, Inches(7.1), Inches(1.5), Inches(5.6), Inches(0.4), f"待確認（{len(flags)} 件）", size=14, bold=True)
    if len(flags):
        flags["時間"] = flags["時間"].map(lambda t: f"{t:%m/%d %H:%M}")
        flags["內容"] = flags["內容"].map(lambda t: t if len(t) <= 26 else t[:25] + "…")
        _table(s, Inches(7.1), Inches(1.95), Inches(5.6), flags.head(12), col_w=[1.1, 1.9, 2.6], size=10,
               row_h=0.34)
    else:
        _text(s, Inches(7.1), Inches(2.0), Inches(5.6), Inches(0.4), "無", size=13, color=MUTED)
    _footer(s, foot)

    # 11+ 附錄明細 -------------------------------------------------------------
    det = r.rows.copy()
    det["時間"] = det["時間戳記"].dt.strftime("%m/%d %H:%M")
    det = det[["時間", "地點", "代碼", "正確藥品", "錯誤藥品", "其他如裝訂錯誤需敘述情況者", "調劑者", "疏失原因"]]
    det = det.rename(columns={"其他如裝訂錯誤需敘述情況者": "其他說明"})
    for c in ["正確藥品", "錯誤藥品", "其他說明", "疏失原因"]:
        det[c] = det[c].map(lambda t: t if len(t) <= 22 else t[:21] + "…")
    per = 15
    pages = max(1, -(-len(det) // per))
    for p in range(pages):
        s = _header(prs, f"附錄：本月明細（{p + 1}/{pages}）")
        chunk = det.iloc[p * per:(p + 1) * per]
        if len(chunk):
            _table(s, Inches(0.4), Inches(1.2), Inches(12.5), chunk,
                   col_w=[1.0, 0.7, 0.6, 2.2, 2.2, 2.2, 0.8, 2.6], size=9.5, row_h=0.36)
        _footer(s, foot)

    prs.save(out_path)
    return out_path


# --------------------------------------------------------------------------- 文字草稿
def _highlights(r: MonthReport, cfg: dict) -> list:
    out = []
    if r.total == 0:
        return ["本月無和平院區調劑疏失紀錄。"]
    top = r.by_type.sort_values(ascending=False)
    t1 = top.index[0]
    out.append([("● ", {"color": ACCENT}), (f"最多為 {t1}：{top.iloc[0]} 件（{top.iloc[0] / r.total * 100:.0f}%）", {})])
    if len(top) > 1:
        out.append([("● ", {"color": ACCENT}),
                    (f"其次 {top.index[1]}：{top.iloc[1]} 件；前兩類合計 "
                     f"{(top.iloc[0] + top.iloc[1]) / r.total * 100:.0f}%", {})])
    # 變化最大的類型
    diff = (r.by_type.reindex(r.by_type.index.union(r.by_type_prev.index), fill_value=0)
            - r.by_type_prev.reindex(r.by_type.index.union(r.by_type_prev.index), fill_value=0))
    if r.prev_total is not None and len(diff) and diff.abs().max() > 0:
        k = diff.abs().idxmax()
        out.append([("● ", {"color": ACCENT}), (f"與上月相比變化最大：{k}（{'+' if diff[k] > 0 else ''}{int(diff[k])} 件）", {})])
    cause = r.by_cause.drop(cfg["uncategorized_label"], errors="ignore")
    if len(cause):
        out.append([("● ", {"color": ACCENT}), (f"主要原因：{cause.index[0]}（{cause.iloc[0]} 件）", {})])
    if len(r.watch_candidates):
        names = "；".join(f"{a} ↔ {b}" for a, b in
                         zip(r.watch_candidates["正確藥品"].head(3), r.watch_candidates["錯誤藥品"].head(3)))
        out.append([("● ", {"color": WARN}), (f"建議新增觀察清單：{names}", {"color": WARN})])
    return out


def _pdca_text(r: MonthReport, cfg: dict) -> dict:
    cm = cfg["report"].get("countermeasures", {})
    top = r.by_type.sort_values(ascending=False)
    codes = [t.split()[0] for t in top.index[:3]]
    plan = [f"本月 {r.total} 件" + (f"（上月 {r.prev_total}，{_pct(r.total, r.prev_total)}）" if r.prev_total is not None else "")]
    if len(top):
        plan.append(f"改善重點：{'、'.join(top.index[:2])}，合計 {int(top.iloc[:2].sum())} 件")
    if len(r.watch_candidates):
        plan.append(f"新出現重複易混淆配對 {len(r.watch_candidates)} 組")
    do = [f"• {c}：{cm[c]}" for c in codes if c in cm][:3] or ["（請填寫本月對策）"]
    chk = []
    for c in codes:
        lab = next((t for t in r.type_trend.index if t.startswith(c)), None)
        if lab is not None:
            row = r.type_trend.loc[lab]
            chk.append(f"• {lab}：近 6 月 " + "→".join(str(int(v)) for v in row.values))
    if r.avg_prev is not None:
        chk.append(f"• 總件數 vs 前 6 月平均 {r.avg_prev:.1f}：{_pct(r.total, r.avg_prev)}")
    act = []
    if len(r.watch_candidates):
        act += [f"• 列入觀察清單：{a} ↔ {b}" for a, b in
                zip(r.watch_candidates["正確藥品"].head(3), r.watch_candidates["錯誤藥品"].head(3))]
    tracked = r.lasa_pairs[r.lasa_pairs["狀態"] == "已追蹤"] if len(r.lasa_pairs) else r.lasa_pairs
    if len(tracked):
        act.append(f"• 已追蹤配對本月仍發生 {int(tracked['本月'].sum())} 件，檢討現行對策")
    uncat = int(r.by_cause.get(cfg["uncategorized_label"], 0))
    if uncat:
        act.append(f"• 提醒登錄完整：{uncat} 件未填疏失原因")
    if len(r.candidates_12m) and not r.interventions:
        act.append(f"• 介入標的建議：{r.candidates_12m.iloc[0]['配對']}（近 12 月 {r.candidates_12m.iloc[0]['次數']} 次）")
    for iv in r.interventions:
        act.append(f"• 追蹤介入「{iv['name']}」：介入後 {iv['after_n']} 件")
    act = act or ["• 維持現行措施，下月持續監測"]
    return {"P": ("問題與目標", plan), "D": ("執行對策", do), "C": ("成效確認", chk or ["（資料不足）"]),
            "A": ("標準化與追蹤", act)}
