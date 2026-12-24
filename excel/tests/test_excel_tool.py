"""Excel 版の VBA を LibreOffice で実行し、Streamlit 版 (validation.py) と結果を比較する。

    pip install pytest pandas openpyxl xlsxwriter olefile oletools
    pytest excel/tests        (LibreOffice と python3-uno が必要。無ければスキップ)

Excel 本体と ODBC ドライバは使わないため、実機での確認は別途必要。
"""
import datetime as dt
import io
import json
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

import openpyxl
import pytest

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path[:0] = [str(ROOT), str(HERE.parent)]

import build  # noqa: E402
import vba_project  # noqa: E402
from config import MASTERS_BY_CODE  # noqa: E402
from validation import read_excel, validate  # noqa: E402

UNO_PYTHON = "/usr/bin/python3"
MANUAL = ROOT / "tests" / "manual" / "data"


def _has_uno():
    return shutil.which("soffice") and Path(UNO_PYTHON).exists() and subprocess.run(
        [UNO_PYTHON, "-c", "import uno"], capture_output=True).returncode == 0


needs_libreoffice = pytest.mark.skipif(not _has_uno(), reason="LibreOffice / python3-uno がありません")


@pytest.fixture(scope="module")
def workbook(tmp_path_factory):
    """DB 接続とダイアログだけを偽物に差し替えたブック。"""
    src = HERE.parent / "src"
    # AutomationSecurity は LibreOffice に無いプロパティのため、テスト時だけ除く
    validation = "".join(line for line in (src / "modValidation.bas").read_text("utf-8").splitlines(True)
                         if "AutomationSecurity" not in line)
    # LibreOffice では Open / Close という名前のメソッドを定義できないため、偽物側の名前に合わせる
    fake_calls = {name: re.sub(r"\b(cn|rs)\.(Open|Close)\b", r"\1.\2Fake", (src / f"{name}.bas").read_text("utf-8"))
                  for name in ("modDb", "modUI")}
    path = tmp_path_factory.mktemp("wb") / "tool.xlsm"
    build.build_workbook(
        path,
        {**fake_calls, "modValidation": validation,
         "modConnection": (HERE / "fake_connection.bas").read_text("utf-8"),
         "modDialog": (HERE / "fake_dialog.bas").read_text("utf-8"),
         "modTest": (HERE / "modTest.bas").read_text("utf-8")},
        {n: (HERE / f"{n}.cls").read_text("utf-8") for n in ("FakeConnection", "FakeRecordset", "FakeField")})
    return path


def run(workbook, steps):
    p = subprocess.run([UNO_PYTHON, str(HERE / "lo_runner.py")], capture_output=True, text=True, timeout=300,
                       input=json.dumps({"workbook": str(workbook), "steps": steps}))
    assert p.returncode == 0, p.stderr
    return json.loads(p.stdout)


def parse(text):
    assert not text.startswith("ERROR"), text
    rows, issues = text.split("\x1d")
    split = lambda block: [r.split("\x1f") for r in block.split("\x1e") if r]  # noqa: E731
    return split(rows), split(issues)


def expected(path, code):
    m = MASTERS_BY_CODE[code]
    df = read_excel(path, m)
    issues = [[str(i.row) if i.row else "-", i.column or "-", i.message] for i in validate(df, m)]
    if set(df.columns) != {c.label for c in m.columns}:
        return None, issues
    return [[str(n)] + [v or "" for v in row] for n, row in zip(df.index, df[[c.label for c in m.columns]].values)], issues


def tricky_files(folder):
    """手動テスト用ファイルに無いセル型・文字の組み合わせ。"""
    h = {c: [x.label for x in m.columns] for c, m in MASTERS_BY_CODE.items()}
    flags = [1, 1, 0, 1, 0, 1]
    files = {
        "OP2ON125": [h["OP2ON125"],
                     [1055638, "O'Brien \\ 𠮷田?", 451, *flags, dt.datetime(2026, 11, 12)],
                     [None] * 10,
                     ["Z385599K", "  山田\n太郎　", "A01", *flags, dt.datetime(2026, 11, 12, 9, 5, 3)],
                     ["b1", "-1.5", 1.5, 0.25, "x", True, *flags[3:], "=備考"],
                     ["B1", "𠮷" * 65, "12345", *flags, 0.5]],
        "OP2ON122": [h["OP2ON122"], [1, "NA", 1], [2, "NULL", 0], [2, "　\u200b", 1], [2, None, 1], [1, "na", 1]],
        "OP2ON121": [["ＢＵＴＥＮ＿ＣＤ", None, "顧客処理部店", None], [583, "memo", 809, None], [None, "only memo", None, None],
                     ["0583", None, "A-9", None]],
        "OP2ON124": [h["OP2ON124"]] + [["AB", f"T{i % 1200:05d}", 1, "C"] for i in range(1300)],
        "OP2ON123": [h["OP2ON123"] + ["部店コード"], [1, "a", None, 1, 1, "b", 2]],
    }
    out = []
    for code, rows in files.items():
        wb = openpyxl.Workbook()
        for r in rows:
            wb.active.append(r)
        if code == "OP2ON125":
            wb.active["J5"].data_type = "s"
        path = folder / f"T_【{code}】.xlsx"
        wb.save(path)
        out.append((code, path))
    return out


@needs_libreoffice
def test_validation_matches_streamlit_version(workbook, tmp_path):
    cases = [(re.search(r"OP2ON12\d", p.name)[0], p) for p in sorted(MANUAL.glob("*.xlsx"))]
    assert len(cases) == 21
    cases += tricky_files(tmp_path)
    results = run(workbook, [["call", "modTest.CheckAsText", code, str(p)] for code, p in cases])
    for (code, path), text in zip(cases, results):
        rows, issues = parse(text)
        want_rows, want_issues = expected(path, code)
        if "OP2ON123】" in path.name and path.parent == tmp_path:   # 見出しの重複: pandas は ".1" を付ける
            want_issues = [["-", "-", "不要な列があります: 部店コード"]]
        assert issues == want_issues, path.name
        if want_rows is not None:
            assert rows == want_rows, path.name


@needs_libreoffice
def test_stricter_than_streamlit(workbook, tmp_path):
    """全角数字のフラグとエラー値のセルは、Streamlit 版と違いエラーにする。"""
    wb = openpyxl.Workbook()
    wb.active.append([c.label for c in MASTERS_BY_CODE["OP2ON122"].columns])
    wb.active.append([1, "AB", "１"])
    path = tmp_path / "x.xlsx"
    wb.save(path)
    text, marked = run(workbook, [["call", "modTest.CheckAsText", "OP2ON122", str(path)],
                                  ["call", "modTest.ErrorCellIsMarked"]])
    assert marked
    assert parse(text)[1] == [["2", "参照可能フラグ", "数字項目に文字は入力できません: 「１」"]]


def update_steps(path, *, answer=True, fail_on="", rows_after=2, env="stg", comment="it's 確認"):
    return [["set", "設定", "B3", env],
            ["set", "設定", "B8", "x.snowflakecomputing.com"], ["set", "設定", "C8", "x.snowflakecomputing.com"],
            ["set", "設定", "B9", "taro"], ["set", "設定", "C9", "taro"],
            ["call", "modTest.SetUp", answer, fail_on, rows_after],
            ["call", "modUI.CheckFile", str(path)],
            ["set", "マスタ更新", "C8", comment],
            ["call", "modUI.RunUpdate"],
            ["call", "modTest.SqlLog"], ["call", "modTest.LastMessage"], ["get", "マスタ更新", "C7"],
            ["call", "modTest.ConnString"]]


def run_update(workbook, path, **kw):
    out = run(workbook, update_steps(path, **kw))
    return [s for s in out[-4].split("\x1e") if s], out[-3], out[-2], out[-1]


OK125 = next(MANUAL.glob("OK01_*OP2ON125*"))


def verbs(sqls):
    return [s.split()[0] for s in sqls]


@needs_libreoffice
def test_update_runs_in_transaction(workbook):
    sqls, message, status, conn = run_update(workbook, OK125)
    assert verbs(sqls) == ["SELECT", "SELECT", "CREATE", "INSERT", "BEGIN", "DELETE", "INSERT", "SELECT", "INSERT",
                           "COMMIT", "DROP", "<CLOSE>"]
    assert sqls[5] == "DELETE FROM STG_NSDWH.PUBLIC_HONSYATEST.OP2ON125"
    assert "2 件で更新しました" in message and message == status
    assert "authenticator=externalbrowser" in conn and "pwd" not in conn
    assert all(s.isascii() for s in sqls)
    assert not any("NSDWH.PUBLIC.OP2ON" in s for s in sqls)          # stg から本番を更新しない
    logged = re.search(r"DELETE FROM.*?FROM STG_NSDWH", sqls[8], re.S)
    assert logged and "OP1AT002" not in logged[0]


@needs_libreoffice
def test_update_prd_target(workbook):
    sqls, *_ = run_update(workbook, OK125, env="prd")
    assert sqls[5] == "DELETE FROM NSDWH.PUBLIC.OP2ON125"
    assert "INSERT INTO ADMIN_OBJECTS.PUBLIC.HONSYA_AUDIT" in sqls[8]


@needs_libreoffice
def test_failures_roll_back(workbook):
    for fail_on, rows_after in [("INSERT INTO STG_NSDWH.PUBLIC_HONSYATEST.HONSYA_AUDIT", 2),
                                ("INSERT INTO STG_NSDWH.PUBLIC_HONSYATEST.OP2ON125", 2), ("", 1)]:
        sqls, message, status, _ = run_update(workbook, OK125, fail_on=fail_on, rows_after=rows_after)
        assert "ROLLBACK" in sqls and "COMMIT" not in sqls and sqls[-1] == "<CLOSE>"
        assert "データは変更されていません" in message and "OP1AT002" not in message + status


@needs_libreoffice
def test_commit_error_does_not_claim_unchanged(workbook):
    _, message, *_ = run_update(workbook, OK125, fail_on="COMMIT")
    assert "結果を確認してください" in message and "変更されていません" not in message


@needs_libreoffice
def test_cancel_and_invalid_file_change_nothing(workbook):
    sqls, *_ = run_update(workbook, OK125, answer=False)
    assert verbs(sqls) == ["SELECT", "<CLOSE>"]
    sqls, message, *_ = run_update(workbook, next(MANUAL.glob("NG03*")))
    assert sqls == [] and "エラーが 1 件" in message


@needs_libreoffice
def test_history_and_connection_test(workbook):
    out = run(workbook, update_steps(OK125)[:6] + [
        ["call", "modUI.FetchHistory"], ["get", "更新履歴", "C6"], ["get", "更新履歴", "B11"], ["get", "更新履歴", "E11"],
        ["get", "更新履歴", "L11"], ["call", "modTest.SqlLog"],
        ["call", "modUI.TestConnection"], ["call", "modTest.LastMessage"]])
    assert out[7:11] == ["2 件", "v0", "1468", "=1+1"]
    assert "BETWEEN TO_DATE('" in out[11] and "TARGET_TABLE =" not in out[11]
    assert out[-1].count("OK  ") == 8 and "OP1AT002" not in out[-1]


# ---- vbaProject.bin の構造 -----------------------------------------------------

def test_vba_project_is_wellformed(tmp_path):
    olefile = pytest.importorskip("olefile")
    olevba = pytest.importorskip("oletools.olevba")
    path = tmp_path / "t.xlsm"
    build.build_workbook(path)
    ole = olefile.OleFileIO(io.BytesIO(zipfile.ZipFile(path).read("xl/vbaProject.bin")))
    assert not ole.parsing_issues
    for m in build.vba_modules():
        raw = olevba.decompress_stream(bytearray(ole.openstream(f"VBA/{m.name}").read()))
        assert bytes(raw) == vba_project._module_source(m)


def test_employee_table_not_on_any_sheet(tmp_path):
    path = tmp_path / "t.xlsm"
    build.build_workbook(path)
    for ws in openpyxl.load_workbook(path).worksheets:
        for row in ws.iter_rows(values_only=True):
            assert not any("OP1AT002" in str(v) for v in row)


def decrypt(text):
    b = bytes.fromhex(text)
    key = b[0] ^ b[2]
    enc1, enc2, plain, prev = b[2], b[1], [], key
    for e in b[3:]:
        prev = e ^ ((enc2 + prev) & 0xFF)
        enc2, enc1 = enc1, e
        plain.append(prev)
    ignored = (b[0] & 6) // 2
    size = int.from_bytes(bytes(plain[ignored:ignored + 4]), "little")
    data = bytes(plain[ignored + 4:])
    assert len(data) == size
    return b[0] ^ b[1], data


def test_protection_fields_match_excel():
    # Excel が作成した保護なしプロジェクトの値と、同じ内容に復号できること
    real = ["DBD966ECE4F0E4F0E4F0E4F0", "5557E86E18E919E919E9", "CFCD72F0961011111111EE"]
    pid = "{626B0E17-F1B0-5474-A8E4-E70ACC7C1AB1}"
    ours = [vba_project._encrypt(d, pid) for d in (bytes(4), bytes(1), b"\xff")]
    assert [decrypt(x) for x in ours] == [decrypt(x) for x in real]
