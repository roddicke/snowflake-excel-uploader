"""Excel 読み込みとデータチェック (Snowflake に依存しないためローカルでテスト可能)。"""

from __future__ import annotations

import datetime as dt
import re
import unicodedata
from dataclasses import dataclass

import pandas as pd

from config import Master

_DIGITS_RE = re.compile(r"^\d+$")
_NUMERIC_RE = re.compile(r"^[+-]?(\d+(\.\d*)?|\.\d+)$")
_CODE_RE = re.compile(r"^[A-Za-z0-9_\-]+$")
# 見えない文字 (ゼロ幅スペース、BOM など)。全角・半角スペース、改行、NBSP は strip() で除去される
_INVISIBLE_RE = re.compile("[\u200b\u200c\u200d\u2060\ufeff]")


@dataclass
class Issue:
    row: int | None      # Excel 上の行番号 (見出し行=1)。None はファイル全体の問題
    column: str | None
    message: str


def _cell_to_str(v) -> str | None:
    """Excel セルの値を文字列に統一する。空白は None を返す。"""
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
    s = _INVISIBLE_RE.sub("", str(v)).strip()
    return s if s != "" else None


def normalize_header(name) -> str:
    """見出し比較用の正規化: 全角/半角を統一 (NFKC)、空白・改行をすべて除去、大文字化。"""
    s = unicodedata.normalize("NFKC", str(name))
    return re.sub(r"\s+", "", s).upper()


def _display_header(name) -> str:
    """エラー表示用: 改行などの空白を 1 つの半角スペースにする。"""
    return re.sub(r"\s+", " ", str(name)).strip()


def read_excel(file, master: Master) -> pd.DataFrame:
    """先頭シートを読み込む (1 行目が見出し)。値はすべて文字列 (空白は None)。"""
    # keep_default_na=False: "NA" "NULL" "N/A" などの文字列を空白 (NaN) と解釈させない
    raw = pd.read_excel(file, sheet_name=0, dtype=object, engine="openpyxl", keep_default_na=False)
    # 見出しは日本語名・DB 列名 (例: BUTEN_CD) のどちらでも可。日本語名に統一する
    # 空白・改行・半角カナの違いは無視して照合する
    lookup = {}
    for c in master.columns:
        lookup[normalize_header(c.label)] = c.label
        lookup[normalize_header(c.db_name)] = c.label
    raw.columns = [lookup.get(normalize_header(c), _display_header(c)) for c in raw.columns]
    # 見出しが空白の列 (pandas が自動生成する Unnamed 列) を除外
    raw = raw.loc[:, [c for c in raw.columns if not c.startswith("Unnamed:")]]
    df = raw.apply(lambda col: col.map(_cell_to_str)).astype(object)
    df = df.where(df.notna(), None)
    # エラー表示用に Excel の行番号を index にする (見出し=1、データは 2 行目から)
    df.index = df.index + 2
    # 完全に空白の行を除外
    return df.dropna(how="all")


def validate(df: pd.DataFrame, master: Master) -> list[Issue]:
    issues: list[Issue] = []
    expected = [c.name for c in master.columns]

    missing = [c for c in expected if c not in df.columns]
    extra = [c for c in df.columns if c not in expected]
    if missing:
        issues.append(Issue(None, None, f"列が不足しています: {', '.join(missing)}"))
    if extra:
        issues.append(Issue(None, None, f"不要な列があります: {', '.join(extra)}"))
    if missing or extra:
        return issues

    if df.empty:
        issues.append(Issue(None, None, "データ行がありません"))
        return issues

    for col in master.columns:
        for row, v in df[col.name].items():
            if v is None:
                if col.required:
                    issues.append(Issue(row, col.name, "必須項目が空白です"))
                continue
            if col.kind == "digits":
                if not _DIGITS_RE.match(v):
                    issues.append(Issue(row, col.name, f"数字項目に文字は入力できません: 「{v}」"))
            elif col.kind == "text":
                if _NUMERIC_RE.match(v):
                    issues.append(Issue(row, col.name, f"文字項目に数字のみは入力できません: 「{v}」"))
            elif col.kind == "code":
                if not _CODE_RE.match(v):
                    issues.append(Issue(row, col.name, f"コードは英数字またはアンダースコアのみ入力できます: 「{v}」"))
            if col.max_length and len(v) > col.max_length:
                issues.append(Issue(row, col.name, f"最大桁数 {col.max_length} を超えています: 「{v}」"))

    for cond_col, cond_val, dep_cols, required_val in master.dependent_rules:
        for row, v in df[cond_col].items():
            if v != cond_val:
                continue
            for dep in dep_cols:
                dv = df.at[row, dep]
                if dv is not None and dv != required_val:
                    issues.append(Issue(
                        row, dep,
                        f"{cond_col}が{cond_val}の場合、{dep}も{required_val}にしてください: 「{dv}」",
                    ))

    if master.primary_key:
        pk = master.primary_key
        # 空白は '' として登録されるため、重複判定も '' として扱う
        keys = df[pk].fillna("")
        dup_mask = keys.duplicated(keep=False)
        if dup_mask.any():
            for key, grp in keys[dup_mask].groupby(pk, sort=True):
                parts = [key] if isinstance(key, str) else list(key)
                key_str = "/".join(p if p != "" else "(空白)" for p in map(str, parts))
                rows = ", ".join(str(r) for r in grp.index)
                issues.append(Issue(None, "/".join(pk), f"主キーが重複しています「{key_str}」({rows} 行目)"))

    return issues


def issues_to_frame(issues: list[Issue]) -> pd.DataFrame:
    return pd.DataFrame(
        [{"行": str(i.row) if i.row is not None else "-", "項目": i.column or "-", "内容": i.message} for i in issues]
    )
