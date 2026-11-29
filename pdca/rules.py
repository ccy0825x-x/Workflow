"""載入與篩選規則（R1–R8，定義見 config/rules.yaml）。

所有函式都是純函式：輸入 DataFrame，輸出新的 DataFrame 與稽核紀錄，
方便用測試逐條驗證。
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd
import yaml

COLS = ["時間戳記", "院區", "地點", "錯誤類型", "正確藥品", "錯誤藥品",
        "其他如裝訂錯誤需敘述情況者", "發藥者", "覆核者", "調劑者", "疏失原因"]

DEFAULT_CONFIG = Path(__file__).resolve().parent.parent / "config" / "rules.yaml"


def load_config(path: str | Path | None = None) -> dict:
    with open(path or DEFAULT_CONFIG, encoding="utf-8") as f:
        return yaml.safe_load(f)


# --------------------------------------------------------------------------- 載入
def _clean_text(v) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)) or v is pd.NA:
        return ""
    return re.sub(r"\s+", " ", str(v)).strip()


def normalize_sheet(df: pd.DataFrame, source: str) -> pd.DataFrame:
    """欄名去空白、只留標準欄位、文字去多餘空白、時間戳記轉 datetime。"""
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    missing = [c for c in COLS if c not in df.columns]
    if missing:
        raise ValueError(f"工作表 {source} 缺少欄位：{missing}")
    out = pd.DataFrame({c: df[c].map(_clean_text) for c in COLS if c != "時間戳記"})
    out.insert(0, "時間戳記", pd.to_datetime(df["時間戳記"], errors="coerce"))
    out["來源"] = source
    return out


def load_workbook(xlsx: str | Path, cfg: dict) -> pd.DataFrame:
    """讀取匯出的 xlsx：表單即時工作表＋歸檔工作表，合併成一張表。"""
    src = cfg["source"]
    wanted = [src["live_sheet"], *src.get("archive_sheets", [])]
    available = pd.ExcelFile(xlsx).sheet_names
    frames = []
    for name in wanted:
        if name not in available:
            continue
        frames.append(normalize_sheet(pd.read_excel(xlsx, sheet_name=name), name))
    if not frames:
        raise ValueError(f"找不到任何指定工作表 {wanted}；檔內工作表：{available}")
    return pd.concat(frames, ignore_index=True)


# --------------------------------------------------------------------------- 規則
@dataclass
class Audit:
    """每一步篩掉多少筆，寫進簡報最後一頁，確保可追溯。"""
    steps: list[tuple[str, int, int]] = field(default_factory=list)
    flags: list[dict] = field(default_factory=list)

    def log(self, name: str, before: int, after: int):
        self.steps.append((name, before, after))


def error_code(text: str) -> str:
    m = re.search(r"B\s*(\d{2})", text or "")
    return f"B{m.group(1)}" if m else "未分類"


def apply_rules(df: pd.DataFrame, cfg: dict, start: pd.Timestamp | None = None,
                end: pd.Timestamp | None = None, audit: Audit | None = None) -> pd.DataFrame:
    """依序套用 R1 院區、R2 期間、R3 地點、R4 去重、R5/R6 錯誤類型。"""
    audit = audit or Audit()
    d = df.dropna(subset=["時間戳記"]).copy()
    audit.log("移除無時間戳記", len(df), len(d))

    # R1 院區
    n = len(d)
    d = d[d["院區"].isin(cfg["site"]["include"])]
    audit.log(f"R1 院區＝{'/'.join(cfg['site']['include'])}", n, len(d))

    # R2 期間：start <= ts < end（含 1 日當天）
    if start is not None:
        n = len(d)
        d = d[(d["時間戳記"] >= start) & (d["時間戳記"] < end)]
        audit.log(f"R2 期間 {start:%Y-%m-%d}～{(end - pd.Timedelta(days=1)):%Y-%m-%d}", n, len(d))

    # R3 地點
    loc = cfg.get("location", {}).get("include") or []
    if loc:
        n = len(d)
        d = d[d["地點"].isin(loc)]
        audit.log(f"R3 地點＝{'/'.join(loc)}", n, len(d))

    # R4 去重（歸檔工作表與表單可能重疊；保留表單即時版本，因為更正會寫在那裡）
    n = len(d)
    live = cfg["source"]["live_sheet"]
    d = (d.assign(_live=(d["來源"] == live))
           .sort_values("_live", ascending=False)
           .drop_duplicates(subset=cfg["dedupe_keys"], keep="first")
           .drop(columns="_live")
           .sort_values("時間戳記"))
    audit.log("R4 去重", n, len(d))

    # R5 代碼歸類 + R6 組長更正
    d["原始代碼"] = d["錯誤類型"].map(error_code)
    corr = re.compile(cfg["correction_pattern"])
    note = re.compile(cfg["note_pattern"])

    def corrected(row):
        m = corr.search(row["疏失原因"])
        return m.group(1) if m else row["原始代碼"]

    d["代碼"] = d.apply(corrected, axis=1) if len(d) else pd.Series(dtype=str)
    names = cfg["error_types"]
    d["類型"] = d["代碼"].map(lambda c: f"{c} {names.get(c, '')}".strip())

    for _, r in d.iterrows():
        if r["代碼"] != r["原始代碼"]:
            audit.flags.append({"時間": r["時間戳記"], "說明": f"類型更正 {r['原始代碼']}→{r['代碼']}",
                                "內容": r["疏失原因"]})
        elif note.search(r["疏失原因"]):
            audit.flags.append({"時間": r["時間戳記"], "說明": "含組長註記，請人工確認",
                                "內容": r["疏失原因"]})
        if r["代碼"] == "未分類":
            audit.flags.append({"時間": r["時間戳記"], "說明": "錯誤類型無法辨識", "內容": r["錯誤類型"]})
        if not r["調劑者"]:
            audit.flags.append({"時間": r["時間戳記"], "說明": "未填調劑者", "內容": r["正確藥品"]})
    return d.reset_index(drop=True)


# --------------------------------------------------------------------------- R7 原因分類
def classify_cause(text: str, cfg: dict) -> str:
    if not text:
        return cfg["uncategorized_label"]
    for cat, kws in cfg["cause_categories"].items():
        if any(k in text for k in kws):
            return cat
    return "其他"


# --------------------------------------------------------------------------- R8 藥名正規化
_QTY = re.compile(r"\s*[\*x×]?\s*\d+(\.\d+)?\s*(#|顆|粒|錠|瓶|bot|支|包|盒|排|條|片)?\s*$", re.I)


def drug_key(text: str) -> str:
    """'Stilnox[CR]6.25mg (管4)(Zolpidem) 28#' → 'stilnox cr 6.25mg'。

    去括號註記、去最後一個數量、去開頭中文描述（例如「綠」「白蓋」）。"""
    s = re.sub(r"\([^)]*\)|（[^）]*）", " ", text or "")
    s = re.sub(r"[\[\]]", " ", s)
    s = re.sub(r"^[一-鿿]+", "", s.strip())
    s = re.sub(r"^\d{1,2}/\d{1,2}\s+", "", s)               # 開頭日期「11/12 」
    s = re.sub(r"\s+", " ", s).strip()
    s2 = _QTY.sub("", s)   # 先去數量（「10mg」結尾是 mg，不會被當成數量）
    if s2:                 # 只有數字時（例如「28#」）保留原樣
        s = s2
    s = re.sub(r"(\d)\s*mg\b", r"\1", s, flags=re.I)         # 6.25mg → 6.25
    return re.sub(r"\s+", " ", s).lower().strip()


def pair_key(a: str, b: str) -> tuple[str, str]:
    return tuple(sorted((drug_key(a), drug_key(b))))


def is_tracked(key: tuple[str, str], cfg: dict) -> bool:
    for x, y in cfg["watchlist"]["tracked_pairs"]:
        tx, ty = sorted((x.lower(), y.lower()))
        for p, q in (key, key[::-1]):
            if _match(p, tx) and _match(q, ty):
                return True
    return False


def _match(name: str, tracked: str) -> bool:
    """名稱相同，或 tracked 是前綴且後面接的是含量數字（'exelon 3mg' 符合 'exelon'，
    但 'amaryl m' 不符合 'amaryl'）。"""
    if name == tracked:
        return True
    return name.startswith(tracked + " ") and re.match(r"\d", name[len(tracked) + 1:] or "") is not None
