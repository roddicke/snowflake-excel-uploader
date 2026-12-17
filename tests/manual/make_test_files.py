"""stg 手動テスト用の Excel ファイルを生成する。

    python tests/manual/make_test_files.py

tests/manual/data/ に Excel を出力し、各ファイルがアプリのチェックで
想定どおりの結果 (OK / エラー内容) になることも確認する。
"""

from __future__ import annotations

import sys
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))

from config import MASTERS_BY_CODE  # noqa: E402
from validation import read_excel, validate  # noqa: E402

OUT = Path(__file__).resolve().parent / "data"

H = {code: [c.label for c in m.columns] for code, m in MASTERS_BY_CODE.items()}

OK_ROWS = {
    "OP2ON121": [["583", "809"], ["583", "A09"], ["104", "104"]],
    "OP2ON122": [["1", "AB", "1"], ["10", "AC", "0"], ["3", None, "1"]],
    "OP2ON123": [["104", "商品企画部", "本社管理", "1", "1", "本社管理"],
                 ["305", "マーケディング部", None, "1", "3", "本社特例"]],
    "OP2ON124": [["AB", "VAB01_CA2BT061", "1", "BUTEN_CD"],
                 ["AB", "VAB01_CA2BT061", "2", None]],
    "OP2ON125": [["1055638", "森元真智", "451", "1", "1", "0", "1", "0", "1", "11/12/2026"],
                 ["B7940002", "井上(KD)", "A01", "0", "0", "0", "0", "0", "0", None]],
}

# (ファイル名, マスタ, 見出し, 行, 期待するエラーに含まれる文字列 (None は OK))
CASES: list[tuple[str, str, list[str], list[list], str | None]] = []
for code, rows in OK_ROWS.items():
    CASES.append((f"OK01_【{code}】正常.xlsx", code, H[code], rows, None))

h125 = list(H["OP2ON125"])
h125_messy = list(h125)
h125_messy[3] = "本社ﾘｽﾄ検索\n利用可能フラグ"
h125_messy[4] = "CFAS 利用可能フラグ"
h125_messy[7] = "最大出力\n件数区分"
r125 = OK_ROWS["OP2ON125"][0]

CASES += [
    ("OK02_【OP2ON125】見出しに改行・半角カナ.xlsx", "OP2ON125", h125_messy, [r125], None),
    ("OK03_【OP2ON125】DB列名の見出し.xlsx", "OP2ON125",
     [c.db_name for c in MASTERS_BY_CODE["OP2ON125"].columns], [r125], None),
    ("OK04_【OP2ON122】見えない空白.xlsx", "OP2ON122", H["OP2ON122"],
     [["1", "　", "1"], ["2", "AB​", "0"]], None),
    ("NG01_【OP2ON125】列不足.xlsx", "OP2ON125", h125[:-1], [r125[:-1]], "列が不足しています"),
    ("NG02_【OP2ON125】不要な列.xlsx", "OP2ON125", h125 + ["その他"], [r125 + ["x"]], "不要な列があります"),
    ("NG03_【OP2ON125】ユーザID重複.xlsx", "OP2ON125", h125, [r125, r125], "主キーが重複しています"),
    ("NG04_【OP2ON125】ユーザID空白.xlsx", "OP2ON125", h125, [[None] + r125[1:]], "必須項目が空白です"),
    ("NG05_【OP2ON125】フラグに文字.xlsx", "OP2ON125", h125,
     [r125[:3] + ["Y"] + r125[4:]], "数字項目に文字は入力できません"),
    ("NG06_【OP2ON125】名称が数字のみ.xlsx", "OP2ON125", h125,
     [r125[:1] + ["12345"] + r125[2:]], "文字項目に数字のみは入力できません"),
    ("NG07_【OP2ON125】ユーザID桁数超過.xlsx", "OP2ON125", h125,
     [["12345678901"] + r125[1:]], "最大桁数 10 を超えています"),
    ("NG08_【OP2ON123】部店コード重複.xlsx", "OP2ON123", H["OP2ON123"],
     [OK_ROWS["OP2ON123"][0], OK_ROWS["OP2ON123"][0]], "主キーが重複しています"),
    ("NG09_【OP2ON121】複合キー重複.xlsx", "OP2ON121", H["OP2ON121"],
     [["583", "809"], ["583", "809"]], "主キーが重複しています"),
    ("NG10_【OP2ON122】空白IDの重複.xlsx", "OP2ON122", H["OP2ON122"],
     [["3", None, "1"], ["3", None, "0"]], "主キーが重複しています"),
    ("NG11_【OP2ON124】複合キー重複.xlsx", "OP2ON124", H["OP2ON124"],
     [OK_ROWS["OP2ON124"][0], OK_ROWS["OP2ON124"][0]], "主キーが重複しています"),
    ("NG12_【OP2ON124】コードに記号.xlsx", "OP2ON124", H["OP2ON124"],
     [["AB", "VAB01 CA2BT061", "1", "BUTEN_CD"]], "コードは英数字"),
    ("NG13_【OP2ON122】データ行なし.xlsx", "OP2ON122", H["OP2ON122"], [], "データ行がありません"),
    ("NG14_【OP2ON125】検索フラグ0で他フラグ1.xlsx", "OP2ON125", h125,
     [r125[:3] + ["0", "1", "0", "0", "0", "0"] + r125[9:]], "本社リスト検索利用可能フラグが0の場合"),
]


def main() -> int:
    OUT.mkdir(exist_ok=True)
    failed = 0
    for name, code, headers, rows, expect in CASES:
        path = OUT / name
        pd.DataFrame(rows, columns=headers).to_excel(path, index=False)
        m = MASTERS_BY_CODE[code]
        issues = validate(read_excel(path, m), m)
        msgs = " / ".join(i.message for i in issues)
        ok = (not issues) if expect is None else any(expect in i.message for i in issues)
        failed += not ok
        print(f"{'PASS' if ok else 'FAIL'}  {name}  ->  {msgs or 'チェックOK'}")
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
