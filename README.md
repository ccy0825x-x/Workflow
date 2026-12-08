# 調劑疏失 PDCA 月報自動化

把「調劑疏失雲端紀錄表 (回應)」每月自動篩選、統計，產出可直接報告的簡報（.pptx／Google 簡報）。

```
Google Sheets 匯出 .xlsx ─► 套用規則（config/rules.yaml）─► 統計 ─► PDCA 簡報 + 摘要 JSON
```

## 簡報內容（約 14–17 頁）

1. 封面（月份、資料區間、件數；月份未結束會標示「暫定」）
2. 本月重點：本月／上月／前 6 月平均／LASA 件數，自動摘要
3. 近 12 個月件數趨勢
4. 錯誤類型分布（本月 vs 上月）
5. 近 6 個月 × 錯誤類型表（Check 用）
6. 疏失原因分類、依地點
7. 易混淆藥品（LASA）配對：已追蹤／建議列入觀察
8. 易混淆藥品排名（近 3 月，標示雙向）＋介入標的候選（近 12 月）
9. 錯誤登錄時段：星期、時段（近 12 月）
10. 介入成效（在 `interventions` 設定後自動出現；有 `volumes` 分母時算每十萬次錯誤率）
11. 調劑者分布（可用 `--no-staff` 關閉）
12. PDCA 四格（自動草擬，報告前再修改）
13. 篩選紀錄與待確認事項（每一步篩掉幾筆、組長註記）
14. 附錄：本月明細

圖表都是 PowerPoint 原生圖表，開啟後可以直接改數字。

## 規則（已用真實資料驗證，見 [docs/VALIDATION.md](docs/VALIDATION.md)）

| | 規則 |
|---|---|
| R1 | 只算 **和平**院區 |
| R2 | 月份區間 = 當月 1 日 00:00 ～ 次月 1 日 00:00（**含 1 日**；原本樞紐的「日期晚於」會漏 1 日） |
| R3 | 地點全部保留，分開統計 |
| R4 | 表單與歸檔工作表重複只算一次 |
| R5 | 錯誤類型以 Bxx 代碼歸類 |
| R6 | 疏失原因中有 `*B07…by某人` 的更正，以更正後代碼統計 |
| R7 | 疏失原因依關鍵字分類 |
| R8 | 近 6 個月同一易混淆配對 ≥ 2 次 → 建議列入觀察清單 |

要改規則（例如加院區、改門檻、加對策文字），只改 `config/rules.yaml`。

## 在 Mac 上手動執行

```bash
# 1. 第一次：安裝
git clone https://github.com/ccy0825x-x/Workflow.git && cd Workflow
python3 -m venv .venv && source .venv/bin/activate
pip install -r requirements.txt

# 2. 每月：Google Sheets → 檔案 → 下載 → Microsoft Excel (.xlsx)，存到 ~/Downloads
python -m pdca --xlsx ~/Downloads/調劑疏失雲端紀錄表\ \(回應\).xlsx            # 預設上個月
python -m pdca --xlsx ~/Downloads/調劑疏失雲端紀錄表\ \(回應\).xlsx --month 2026-11

# 3. 結果：output/調劑疏失PDCA_115年11月.pptx
open output/
```

成功時終端機會印出摘要 JSON（件數、上月、觀察清單候選、待確認筆數）。

## 互動分析平台（Streamlit）

參考亞東醫院 2026PA-B17 海報的「調劑錯誤動態分析平台」，功能對照見 [docs/BENCHMARK.md](docs/BENCHMARK.md)。

```bash
pip install -r requirements.txt
streamlit run app.py          # 瀏覽器自動開啟 http://localhost:8501
```

上傳 xlsx 後可依期間／錯誤類型／地點／調劑者／藥品篩選，分頁：月趨勢、錯誤類型、易混淆藥品排名、
藥品雙向查詢、星期×時段熱圖、疏失原因、調劑者、介入成效（自選配對與日期）、明細下載、一鍵產生月報。
資料只在本機記憶體處理；資料量約 2,000 筆，負擔很輕。

## 每月自動執行

已設定 Claude 排程任務：每月 1 日自動下載最新表單 → 產生上月簡報 → 上傳到 Google Drive
「調劑疏失PDCA月報」資料夾並轉成 Google 簡報。流程見 [docs/AUTOMATION.md](docs/AUTOMATION.md)。

## 開發

```bash
pip install -r requirements.txt pytest
python -m pytest -q
```

測試只用合成資料。**不要把匯出的 .xlsx 或產出的簡報 commit 進來**（此 repo 是公開的，資料含人員姓名）；
`.gitignore` 已排除 `*.xlsx`、`*.pptx`、`output/`。
