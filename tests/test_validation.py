import io
import sys
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from config import MASTERS_BY_CODE  # noqa: E402
from validation import read_excel, validate  # noqa: E402


def to_xlsx(rows, columns):
    buf = io.BytesIO()
    pd.DataFrame(rows, columns=columns).to_excel(buf, index=False)
    buf.seek(0)
    return buf


def cols(code):
    return [c.name for c in MASTERS_BY_CODE[code].columns]


def test_sample_data_passes_all_masters():
    samples = {
        "OP2ON121": [[583, 809]],
        "OP2ON122": [[1, "AB", 1], [10, "AC", 0]],
        "OP2ON123": [[104, "商品企画部", "本社管理", 1, 1, "本社管理"],
                     [305, "マーケディング部", "本社特例", 1, 3, "本社特例"]],
        "OP2ON124": [["AB", "VAB01_CA2BT061", 1, "BUTEN_CD"]],
        "OP2ON125": [[1055638, "森元真智", 451, 1, 1, 0, 1, 0, 1, "11/12/2026"]],
    }
    for code, rows in samples.items():
        m = MASTERS_BY_CODE[code]
        df = read_excel(to_xlsx(rows, cols(code)), m)
        assert validate(df, m) == [], code
        assert len(df) == len(rows)


def test_duplicate_pk_detected_with_row_numbers():
    m = MASTERS_BY_CODE["OP2ON125"]
    row = [1055638, "森元真智", 451, 1, 1, 0, 1, 0, 1, None]
    df = read_excel(to_xlsx([row, row], cols("OP2ON125")), m)
    issues = validate(df, m)
    assert len(issues) == 1
    assert "主キーが重複しています" in issues[0].message and "2, 3" in issues[0].message


def test_type_checks():
    m = MASTERS_BY_CODE["OP2ON123"]
    rows = [["A04", "123", None, "X", "B1", "本社管理"]]
    issues = validate(read_excel(to_xlsx(rows, cols("OP2ON123")), m), m)
    msgs = {(i.column, i.message.split(":")[0]) for i in issues}
    assert ("営業店区分", "数字項目に文字は入力できません") in msgs
    # 部店コード / 分類パターンコード accept letters
    assert all(i.column not in ("部店コード", "分類パターンコード") for i in issues)
    assert ("部店名", "文字項目に数字のみは入力できません") in msgs
    # 部店説明 is optional
    assert all(i.column != "部店説明" for i in issues)


def test_required_and_decimal():
    m = MASTERS_BY_CODE["OP2ON121"]
    issues = validate(read_excel(to_xlsx([[None, 1.5]], cols("OP2ON121")), m), m)
    assert {i.column for i in issues} == {"部店コード", "顧客処理部店"}


def test_missing_and_extra_columns():
    m = MASTERS_BY_CODE["OP2ON121"]
    issues = validate(read_excel(to_xlsx([[1, 2]], ["部店コード", "その他"]), m), m)
    assert any("列が不足しています" in i.message for i in issues)
    assert any("不要な列があります" in i.message for i in issues)


def test_blank_rows_skipped_and_dates_formatted():
    m = MASTERS_BY_CODE["OP2ON125"]
    rows = [[1, "山田", 451, 1, 1, 0, 1, 0, 1, pd.Timestamp("2026-11-12")],
            [None] * 10,
            [2, "田中", 451, 1, 1, 0, 1, 0, 1, None]]
    df = read_excel(to_xlsx(rows, cols("OP2ON125")), m)
    assert list(df.index) == [2, 4]
    assert df.loc[2, "備考"] == "2026/11/12"
    assert validate(df, m) == []


def test_length_from_ddl():
    m = MASTERS_BY_CODE["OP2ON121"]
    issues = validate(read_excel(to_xlsx([[12345, 1]], cols("OP2ON121")), m), m)
    assert [(i.column, "最大桁数 4" in i.message) for i in issues] == [("部店コード", True)]


def test_db_column_names_accepted_as_headers():
    m = MASTERS_BY_CODE["OP2ON121"]
    df = read_excel(to_xlsx([[583, 809]], ["BUTEN_CD", "shori_buten_cd"]), m)
    assert list(df.columns) == ["部店コード", "顧客処理部店"]
    assert validate(df, m) == []


def test_composite_pk_duplicates():
    m = MASTERS_BY_CODE["OP2ON121"]
    df = read_excel(to_xlsx([[583, 809], [583, 810], [583, 809]], cols("OP2ON121")), m)
    issues = validate(df, m)
    assert len(issues) == 1 and "583/809" in issues[0].message and "2, 4" in issues[0].message


def test_headers_with_newlines_spaces_and_halfwidth_kana():
    m = MASTERS_BY_CODE["OP2ON125"]
    headers = cols("OP2ON125")
    headers[3] = "本社ﾘｽﾄ検索\n利用可能フラグ"
    headers[4] = "CFAS 利用可能フラグ"
    headers[5] = "OLAP　利用可能フラグ"
    headers[7] = "最大出力\n件数区分"
    headers[8] = "お知らせ\n登録権限"
    row = [1055638, "森元真智", 451, 1, 1, 0, 1, 0, 1, None]
    df = read_excel(to_xlsx([row], headers), m)
    assert list(df.columns) == cols("OP2ON125")
    assert validate(df, m) == []


def test_unknown_header_shown_on_one_line():
    m = MASTERS_BY_CODE["OP2ON121"]
    df = read_excel(to_xlsx([[1, 2, 3]], ["部店コード", "顧客処理部店", "その他\n列"]), m)
    msg = validate(df, m)[0].message
    assert "\n" not in msg and "その他 列" in msg


def test_op2on121_shori_buten_allows_letters():
    m = MASTERS_BY_CODE["OP2ON121"]
    df = read_excel(to_xlsx([[583, "A09"], [583, "809"]], cols("OP2ON121")), m)
    assert validate(df, m) == []


def test_op2on122_category_id_may_be_blank():
    m = MASTERS_BY_CODE["OP2ON122"]
    df = read_excel(to_xlsx([[1, None, 1], [1, "AB", 0]], cols("OP2ON122")), m)
    assert validate(df, m) == []
    # blank counts as '' for the primary key check
    df = read_excel(to_xlsx([[1, None, 1], [1, None, 0]], cols("OP2ON122")), m)
    issues = validate(df, m)
    assert len(issues) == 1 and "1/(空白)" in issues[0].message


def test_op2on125_user_id_allows_letters():
    m = MASTERS_BY_CODE["OP2ON125"]
    rows = [[uid, "井上(KD)", 385, 0, 0, 0, 0, 0, 0, None]
            for uid in ["B7940002", "Z385599K", 104965]]
    df = read_excel(to_xlsx(rows, cols("OP2ON125")), m)
    assert validate(df, m) == []


def test_invisible_characters_count_as_blank():
    m = MASTERS_BY_CODE["OP2ON122"]
    rows = [[1, "　", 1], [2, " ​", 0], [3, "\xa0AB﻿", 1]]
    df = read_excel(to_xlsx(rows, cols("OP2ON122")), m)
    assert df.loc[2, "項目グループカテゴリID"] is None
    assert df.loc[3, "項目グループカテゴリID"] is None
    assert df.loc[4, "項目グループカテゴリID"] == "AB"
    assert validate(df, m) == []


def test_manual_test_files_match_expectations(tmp_path, monkeypatch):
    sys.path.insert(0, str(Path(__file__).resolve().parent / "manual"))
    import make_test_files
    monkeypatch.setattr(make_test_files, "OUT", tmp_path)
    assert make_test_files.main() == 0


def test_na_like_strings_are_kept_as_values():
    m = MASTERS_BY_CODE["OP2ON122"]
    rows = [[1, "NA", 1], [2, "NULL", 0], [3, "N/A", 1], [4, None, 1]]
    df = read_excel(to_xlsx(rows, cols("OP2ON122")), m)
    assert df["項目グループカテゴリID"].tolist() == ["NA", "NULL", "N/A", None]
    assert len(df) == 4


def test_op2on125_flags_must_be_zero_when_main_flag_is_zero():
    m = MASTERS_BY_CODE["OP2ON125"]
    rows = [
        ["1", "山田", "451", "0", "0", "0", "0", "0", "0", None],  # OK: all 0
        ["2", "田中", "451", "0", "1", "0", "0", "1", "0", None],  # NG: CFAS & 最大出力件数区分
        ["3", "佐藤", "451", "1", "1", "1", "1", "1", "1", None],  # OK: main flag 1
    ]
    issues = validate(read_excel(to_xlsx(rows, cols("OP2ON125")), m), m)
    assert [(i.row, i.column) for i in issues] == [(3, "CFAS利用可能フラグ"), (3, "最大出力件数区分")]
    assert "本社リスト検索利用可能フラグが0の場合" in issues[0].message
