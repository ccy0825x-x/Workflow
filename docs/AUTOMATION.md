# 每月自動化流程

**排程**：每月 1 日 08:49（臺北時間），以 Claude 排程任務執行（每次開新的雲端工作階段）。

| 步驟 | 動作 | 失敗時 |
|---|---|---|
| 1 | 取得本 repo 最新版（`git clone` / `git pull`），`pip install -r requirements.txt` | 回報錯誤，不產生簡報 |
| 2 | 用 Google Drive 連接器把「調劑疏失雲端紀錄表 (回應)」匯出成 .xlsx | 回報「無法存取表單」 |
| 3 | `python -m pytest -q` | 測試失敗就停止，不上傳 |
| 4 | `python -m pdca --xlsx <檔案> --summary-json summary.json`（預設上個月） | 回報錯誤訊息 |
| 5 | 上傳 .pptx 到 Drive 資料夾「調劑疏失PDCA月報」並轉成 Google 簡報 | 回報「已產生但未上傳」 |
| 6 | 回報：件數、上月比較、觀察清單候選、待確認筆數、簡報連結 | — |

- 試算表 ID：`1uIbF0cubSIZD71hkDsm7gyoXwjMesojDzdi0A75Tc78`
- Drive 輸出資料夾 ID：`1aQmHCY56Md0fXdqkjMcDtTgNISSLq1I4`
- 原始資料與簡報只放在 Drive，**不 commit 到 repo**。

## 手動補跑

在 Claude 對話中說「補跑 115 年 X 月調劑疏失 PDCA 月報」，或在 Mac 上依 README 執行
`python -m pdca --xlsx ... --month YYYY-MM`。

## 改規則

改 `config/rules.yaml` → 跑 `python -m pytest -q` → commit。下個月排程會自動使用新規則。
