"""Excel 讀取與資料檢查 (不依賴 Snowflake，可在本機測試)。"""

from __future__ import annotations

import datetime as dt
import re
from dataclasses import dataclass

import pandas as pd

from config import Master

_DIGITS_RE = re.compile(r"^\d+$")
_NUMERIC_RE = re.compile(r"^[+-]?(\d+(\.\d*)?|\.\d+)$")
_CODE_RE = re.compile(r"^[A-Za-z0-9_\-]+$")


@dataclass
class Issue:
    row: int | None      # Excel 上的列號 (標題列=1)；None 表示整體問題
    column: str | None
    message: str


def _cell_to_str(v) -> str | None:
    """將 Excel 儲存格的值統一轉為字串；空白回傳 None。"""
    if v is None:
        return None
    if isinstance(v, float):
        if pd.isna(v):
            return None
        if v.is_integer():
            return str(int(v))
        return repr(v)
    if isinstance(v, (pd.Timestamp, dt.datetime)):
        if (v.hour, v.minute, v.second) == (0, 0, 0):
            return v.strftime("%Y/%m/%d")
        return v.strftime("%Y/%m/%d %H:%M:%S")
    if isinstance(v, dt.date):
        return v.strftime("%Y/%m/%d")
    if v is pd.NaT:
        return None
    s = str(v).strip()
    return s if s != "" else None


def read_excel(file, master: Master) -> pd.DataFrame:
    """讀取第一個工作表，第一列為標題。所有值轉為字串 (None 為空白)。"""
    raw = pd.read_excel(file, sheet_name=0, dtype=object, engine="openpyxl")
    # 標題可以是日文名稱或 Snowflake 欄位名 (例: BUTEN_CD)，統一成日文名稱
    by_db = {c.db_name.upper(): c.label for c in master.columns}
    raw.columns = [by_db.get(str(c).strip().upper(), str(c).strip()) for c in raw.columns]
    # 去掉 pandas 為空白標題自動產生的欄位
    raw = raw.loc[:, [c for c in raw.columns if not c.startswith("Unnamed:")]]
    df = raw.apply(lambda col: col.map(_cell_to_str)).astype(object)
    df = df.where(df.notna(), None)
    # 以原本 Excel 列號當 index 以利錯誤提示 (標題=1，資料從 2 開始)
    df.index = df.index + 2
    # 去掉完全空白的列
    return df.dropna(how="all")


def validate(df: pd.DataFrame, master: Master) -> list[Issue]:
    issues: list[Issue] = []
    expected = [c.name for c in master.columns]

    missing = [c for c in expected if c not in df.columns]
    extra = [c for c in df.columns if c not in expected]
    if missing:
        issues.append(Issue(None, None, f"缺少欄位: {', '.join(missing)}"))
    if extra:
        issues.append(Issue(None, None, f"多餘的欄位: {', '.join(extra)}"))
    if missing or extra:
        return issues

    if df.empty:
        issues.append(Issue(None, None, "沒有資料列"))
        return issues

    for col in master.columns:
        for row, v in df[col.name].items():
            if v is None:
                if col.required:
                    issues.append(Issue(row, col.name, "必填欄位為空白"))
                continue
            if col.kind == "digits":
                if not _DIGITS_RE.match(v):
                    issues.append(Issue(row, col.name, f"數字欄位不可輸入文字: 「{v}」"))
            elif col.kind == "text":
                if _NUMERIC_RE.match(v):
                    issues.append(Issue(row, col.name, f"文字欄位不可只輸入數字: 「{v}」"))
            elif col.kind == "code":
                if not _CODE_RE.match(v):
                    issues.append(Issue(row, col.name, f"代碼只能是英數字或底線: 「{v}」"))
            if col.max_length and len(v) > col.max_length:
                issues.append(Issue(row, col.name, f"超過最大長度 {col.max_length}: 「{v}」"))

    if master.primary_key:
        pk = master.primary_key
        dup_mask = df.duplicated(subset=pk, keep=False) & df[pk].notna().all(axis=1)
        if dup_mask.any():
            for key, grp in df[dup_mask].groupby(pk, sort=True):
                key_str = key if isinstance(key, str) else "/".join(map(str, key))
                rows = ", ".join(str(r) for r in grp.index)
                issues.append(Issue(None, "/".join(pk), f"主鍵重複「{key_str}」(第 {rows} 列)"))

    return issues


def issues_to_frame(issues: list[Issue]) -> pd.DataFrame:
    return pd.DataFrame(
        [{"列": i.row if i.row is not None else "-", "欄位": i.column or "-", "內容": i.message} for i in issues]
    )
