"""調劑疏失動態分析平台（Streamlit）

執行：streamlit run app.py
資料：上傳從 Google Sheets 匯出的「調劑疏失雲端紀錄表 (回應)」.xlsx（只在本機記憶體處理，不會上傳到任何地方）
篩選規則與月報相同（config/rules.yaml）。
"""
from __future__ import annotations

import io
import tempfile

import pandas as pd
import plotly.express as px
import streamlit as st

from pdca import insights as ins
from pdca.analyze import build_report
from pdca.deck import build_deck
from pdca.rules import apply_rules, classify_cause, load_config, load_workbook

st.set_page_config(page_title="調劑疏失動態分析", page_icon="💊", layout="wide")
TEAL = "#0F766E"
cfg = load_config()


@st.cache_data(show_spinner="讀取資料中…")
def load(data: bytes) -> tuple[pd.DataFrame, pd.DataFrame]:
    raw = load_workbook(io.BytesIO(data), cfg)
    d = apply_rules(raw, cfg)
    d["原因分類"] = d["疏失原因"].map(lambda s: classify_cause(s, cfg))
    d["月"] = d["時間戳記"].dt.to_period("M").astype(str)
    return raw, d


st.title("調劑疏失動態分析平台")
st.caption(f"院區：{'/'.join(cfg['site']['include'])}｜規則：config/rules.yaml｜資料只在本機處理")

up = st.sidebar.file_uploader("上傳匯出的 .xlsx", type=["xlsx"])
if not up:
    st.info("請在左側上傳「調劑疏失雲端紀錄表 (回應)」.xlsx（Google Sheets → 檔案 → 下載 → Microsoft Excel）。")
    st.stop()
raw, data = load(up.getvalue())

# ---------------------------------------------------------------- 篩選
sb = st.sidebar
lo, hi = data["時間戳記"].min().date(), data["時間戳記"].max().date()
default_lo = max(lo, (pd.Timestamp(hi) - pd.DateOffset(months=6)).date())
rng = sb.date_input("期間", (default_lo, hi), min_value=lo, max_value=hi)
types = sb.multiselect("錯誤類型", sorted(data["類型"].unique()))
locs = sb.multiselect("地點", sorted(data["地點"].unique()))
people = sb.multiselect("調劑者", sorted(x for x in data["調劑者"].unique() if x))
drug = sb.text_input("藥品關鍵字（正確或錯誤藥品）")

d = data
if isinstance(rng, tuple) and len(rng) == 2:
    d = d[(d["時間戳記"] >= pd.Timestamp(rng[0])) & (d["時間戳記"] < pd.Timestamp(rng[1]) + pd.Timedelta(days=1))]
if types:
    d = d[d["類型"].isin(types)]
if locs:
    d = d[d["地點"].isin(locs)]
if people:
    d = d[d["調劑者"].isin(people)]
if drug:
    q = drug.lower()
    d = d[d["正確藥品"].str.lower().str.contains(q, regex=False) | d["錯誤藥品"].str.lower().str.contains(q, regex=False)]

c1, c2, c3, c4 = st.columns(4)
c1.metric("件數", len(d))
c2.metric("月平均", f"{len(d) / max(d['月'].nunique(), 1):.1f}")
c3.metric("品項錯誤（LASA）", int(d["代碼"].isin(cfg["lasa_codes"]).sum()))
c4.metric("未填疏失原因", f"{(d['疏失原因'] == '').mean() * 100:.0f}%" if len(d) else "—")

tabs = st.tabs(["月趨勢", "錯誤類型", "易混淆藥品", "藥品雙向查詢", "時段熱圖", "疏失原因", "調劑者", "介入成效", "明細", "產生月報"])

with tabs[0]:
    m = d.groupby("月").size().reset_index(name="件數")
    st.plotly_chart(px.line(m, x="月", y="件數", markers=True, text="件數",
                            color_discrete_sequence=[TEAL]).update_traces(textposition="top center"),
                    width="stretch")

with tabs[1]:
    tt = d.groupby(["月", "類型"]).size().reset_index(name="件數")
    st.plotly_chart(px.bar(tt, x="月", y="件數", color="類型"), width="stretch")
    st.dataframe(d.pivot_table(index="類型", columns="月", values="代碼", aggfunc="size", fill_value=0),
                 width="stretch")

with tabs[2]:
    st.subheader("易混淆藥品配對排名（A↔B 合併，標示雙向）")
    rk = ins.lasa_ranking(d, cfg).drop(columns="_key", errors="ignore")
    st.dataframe(rk, width="stretch", hide_index=True)
    st.caption("「雙向」＝A 拿成 B、B 也拿成 A 都發生過。狀態「已追蹤」來自 config 的 tracked_pairs。")

with tabs[3]:
    name = st.text_input("輸入藥名（例如 Stilnox、Xanax）", key="lookup")
    if name:
        hit, partners = ins.drug_lookup(d, name)
        a, b = st.columns([1, 2])
        a.markdown("**被混淆的對象**")
        a.dataframe(partners, hide_index=True, width="stretch")
        b.markdown(f"**相關紀錄（{len(hit)} 筆）**")
        b.dataframe(hit[["時間戳記", "代碼", "正確藥品", "錯誤藥品", "疏失原因"]], hide_index=True,
                    width="stretch")

with tabs[4]:
    mat = ins.weekday_hour_matrix(d)
    st.plotly_chart(px.imshow(mat, text_auto=True, color_continuous_scale="Teal", aspect="auto",
                              labels=dict(x="星期", y="時段", color="件數")), width="stretch")
    st.caption("依登錄時間；近似發現時間，不一定是調劑當下。")

with tabs[5]:
    cc = d["原因分類"].value_counts().reset_index()
    cc.columns = ["原因分類", "件數"]
    st.plotly_chart(px.pie(cc, names="原因分類", values="件數", hole=0.4), width="stretch")

with tabs[6]:
    s = d["調劑者"].replace("", "未填").value_counts().reset_index()
    s.columns = ["調劑者", "件數"]
    st.plotly_chart(px.bar(s, x="調劑者", y="件數", text="件數", color_discrete_sequence=[TEAL]),
                    width="stretch")
    st.caption("用於個別輔導與排班參考，非懲處依據。")

with tabs[7]:
    st.markdown("選一組配對與介入日，比較介入前後（例如改藥盒標示、分櫃）。")
    a, b, c = st.columns(3)
    pa = a.text_input("藥品 A", "Stilnox CR 6.25")
    pb = b.text_input("藥品 B", "Stilnox 10")
    day = c.date_input("介入日", pd.Timestamp.today().date())
    base = st.slider("介入前比較月數", 1, 12, 6)
    res = ins.intervention_effect(data, {"pair": [pa, pb], "date": str(day), "baseline_months": base},
                                  data["時間戳記"].max() + pd.Timedelta(seconds=1), cfg.get("volumes") or None)
    m = res["monthly"].reset_index()
    m.columns = ["月", "件數"]
    m["月"] = m["月"].astype(str)
    m["階段"] = ["介入後" if p >= str(pd.Timestamp(day).to_period("M")) else "介入前" for p in m["月"]]
    st.plotly_chart(px.bar(m, x="月", y="件數", color="階段", text="件數",
                           color_discrete_map={"介入前": "#9CA3AF", "介入後": TEAL}), width="stretch")
    x1, x2, x3 = st.columns(3)
    x1.metric("介入前 每 30 天", f"{res['before_per30']:.2f}")
    x2.metric("介入後 每 30 天", f"{res['after_per30']:.2f}")
    x3.metric("介入後累計", res["after_n"])
    if res["rate_before"] is None:
        st.caption("未提供調劑量分母，只比較件數。在 config/rules.yaml 的 volumes 填入每月調劑量，即可計算每十萬次錯誤率。")

with tabs[8]:
    st.dataframe(d.drop(columns=["來源"]), hide_index=True, width="stretch")
    st.download_button("下載篩選後明細 (CSV)", d.to_csv(index=False).encode("utf-8-sig"), "明細.csv", "text/csv")

with tabs[9]:
    months = sorted(data["月"].unique(), reverse=True)
    ym = st.selectbox("月份", months)
    staff = st.checkbox("包含調劑者分布頁", True)
    if st.button("產生 PDCA 月報 (.pptx)"):
        rep = build_report(raw, ym, cfg)
        with tempfile.NamedTemporaryFile(suffix=".pptx") as f:
            build_deck(rep, cfg, f.name, show_staff=staff)
            p = pd.Period(ym, "M")
            st.download_button("下載簡報", open(f.name, "rb").read(),
                               f"調劑疏失PDCA_{p.year - 1911}年{p.month:02d}月.pptx")
        st.success(f"{ym}：{rep.total} 件（上月 {rep.prev_total}）")
