"""Excel 版の VBA を LibreOffice で実行し、Streamlit 版 (validation.py) と結果を比較する。

    pip install pytest pandas openpyxl xlsxwriter olefile oletools
    pytest excel/tests        (LibreOffice と python3-uno が必要。無ければスキップ)

Excel 本体・HTTP 通信・Snowflake は使わないため、実機での確認は別途必要。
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
    """HTTP 通信とダイアログだけを偽物に差し替えたブック。"""
    src = HERE.parent / "src"
    # AutomationSecurity は LibreOffice に無いプロパティのため、テスト時だけ除く
    validation = "".join(line for line in (src / "modValidation.bas").read_text("utf-8").splitlines(True)
                         if "AutomationSecurity" not in line)
    path = tmp_path_factory.mktemp("wb") / "tool.xlsm"
    build.build_workbook(
        path,
        {"modValidation": validation,
         "modPlatform": (HERE / "fake_platform.bas").read_text("utf-8"),
         "modDialog": (HERE / "fake_dialog.bas").read_text("utf-8"),
         "modTest": (HERE / "modTest.bas").read_text("utf-8")})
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


KEY = "eyJ-dummy-access-key-for-test.0123456789"
SERVER = "https://My_Org-acc.snowflakecomputing.com/"
OK125 = next(MANUAL.glob("OK01_*OP2ON125*"))
FINAL = "BEGIN TRANSACTION"


@pytest.fixture
def key(tmp_path):
    """(保存先フォルダ, 受け取ったキーのファイル)。BOM と改行が付いていても読めること。"""
    source = tmp_path / "received.txt"
    source.write_text(KEY + "\n", encoding="utf-8-sig")
    return str(tmp_path / "store") + "/", str(source)


def setup_steps(key, *, answer=True, fail_on="", status=0, body="", logged="0", pending=0, env="stg", server=SERVER):
    return [["set", "設定", "B3", env],
            *[["set", "設定", c, server] for c in ("B6", "C6")],
            *[["set", "設定", c, "WH_X"] for c in ("B8", "C8")],
            ["call", "modTest.SetUp", answer, fail_on, status, body, logged, pending, *key]]


def requests(log):
    out = []
    for item in filter(None, log.split("\x1e")):
        method, url, access_key, body = item.split("\x1f")
        assert body.isascii() and access_key == KEY and KEY not in url + body
        assert url.startswith("https://my-org-acc.snowflakecomputing.com/api/v2/statements")
        out.append((method, url.split("/statements")[1], json.loads(body) if body else None))
    return out


def run_update(workbook, key, path=OK125, comment="it's 確認 \\ 𠮷", **kw):
    out = run(workbook, setup_steps(key, **kw) + [
        ["call", "modUI.CheckFile", str(path)],
        ["set", "マスタ更新", "C8", comment],
        ["call", "modUI.RunUpdate"],
        ["call", "modTest.HttpLog"], ["call", "modTest.LastMessage"], ["get", "マスタ更新", "C7"], ["get", "設定", "B4"]])
    log, message, status, detail = out[-4:]
    assert KEY not in message + status + detail and "OP1AT002" not in message + status + detail
    reqs = requests(log)
    return reqs, [b["statement"] for _, _, b in reqs if b], message, status, detail


def test_settings_rows():
    """上のテストが使う設定シートの行番号。"""
    assert [c[0] for c in build.CONNECTION] == ["SERVER", "ROLE", "WAREHOUSE"]


@needs_libreoffice
def test_update_runs_in_one_request(workbook, key):
    reqs, sqls, message, status, detail = run_update(workbook, key)
    assert [s.split()[0] for s in sqls] == ["SELECT", "CALL", "SELECT", "CREATE", "INSERT", "BEGIN", "DROP"]
    assert sqls[3].startswith("CREATE TRANSIENT TABLE STG_NSDWH.PUBLIC_HONSYATEST.")
    body = reqs[5][2]
    final = body["statement"].split(";\n")
    assert final[0] == "BEGIN TRANSACTION" and final[-1] == "COMMIT"
    assert final[1] == "DELETE FROM STG_NSDWH.PUBLIC_HONSYATEST.OP2ON125"
    assert final[3].startswith("SELECT 1 / IFF(") and " = 2, 1, 0)" in final[3]
    assert body["parameters"] == {"MULTI_STATEMENT_COUNT": "6"}
    assert body["warehouse"] == "WH_X" and "role" not in body and body["database"] == "STG_NSDWH"
    assert all("parameters" not in b for _, _, b in reqs if b is not body)
    assert "'it''s 確認 \\\\ 𠮷'" in body["statement"]
    assert not any(" NSDWH.PUBLIC.OP2ON" in s for s in sqls)          # stg から本番を更新しない
    logged = re.search(r"'DELETE FROM.*?;'", body["statement"], re.S)
    assert logged and "OP1AT002" not in logged[0]
    assert "FROM (SELECT 'z385599k' AS WINDOWS_USER) d" in body["statement"]
    assert "2 件で更新しました" in message and message == status and detail == ""
    assert "z385599k" not in message


@needs_libreoffice
def test_update_prd_target(workbook, key):
    _, sqls, *_ = run_update(workbook, key, env="prd")
    assert "DELETE FROM NSDWH.PUBLIC.OP2ON125;" in sqls[5]
    assert "INSERT INTO ADMIN_OBJECTS.PUBLIC.HONSYA_AUDIT" in sqls[5]


@needs_libreoffice
def test_slow_update_is_polled(workbook, key):
    reqs, _, message, *_ = run_update(workbook, key, pending=3)
    assert [r[1] for r in reqs if r[0] == "GET"] == ["/h-multi"] * 3
    assert "2 件で更新しました" in message


def failure(code, message):
    return json.dumps({"code": code, "message": message, "sqlState": "42501", "statementHandle": "h"})


@needs_libreoffice
def test_rejected_update_reports_unchanged(workbook, key):
    for fail_on, code, want in [
            (FINAL, "003001", "番号: 003001"), (FINAL, "100051", "件数が"), ("CREATE TRANSIENT", "003001", "番号: 003001")]:
        reqs, sqls, message, status, detail = run_update(
            workbook, key, fail_on=fail_on, status=422,
            body=failure(code, "Insufficient privileges on 'NSDWH.PUBLIC.OP1AT002'"))
        assert sqls[-1].startswith("DROP TABLE IF EXISTS")
        assert "データは変更されていません" in message and want in message and message == status
        assert "privileges" not in message                              # 権限の話は利用者に見せない
        assert "Insufficient privileges on '***'" in detail


@needs_libreoffice
def test_lost_response_is_checked_against_log(workbook, key):
    for kw in ({"status": 0}, {"status": 504, "body": "<html>"}, {"fail_on": "/h-multi", "pending": 1, "status": 401}):
        kw = {"fail_on": FINAL, **kw}
        _, sqls, message, *_ = run_update(workbook, key, logged="1", **kw)
        assert "2 件で更新しました" in message, kw
        _, sqls, message, *_ = run_update(workbook, key, logged="0", **kw)
        assert "結果を確認してください" in message and "変更されていません" not in message, kw
        assert not sqls[-1].startswith("DROP")


@needs_libreoffice
def test_cancel_and_invalid_file_change_nothing(workbook, key):
    _, sqls, *_ = run_update(workbook, key, answer=False)
    assert len(sqls) == 2 and sqls[1].startswith("CALL") and sqls[0].startswith("SELECT COUNT(*)")
    reqs, _, message, *_ = run_update(workbook, key, next(MANUAL.glob("NG03_*")))
    assert reqs == [] and "エラーが" in message


@needs_libreoffice
def test_access_key(workbook, key, tmp_path):
    folder, source = key
    run_update(workbook, key)
    stored = Path(folder) / "stg.key"
    assert stored.read_text().strip() == KEY
    # 登録後は受け取ったファイルが無くても使える。401 のときは再登録を案内する
    *_, message, _, _ = run_update(workbook, (folder, ""), fail_on="SELECT", status=401, body=failure("390318", "expired"))
    assert "アクセスキー登録" in message
    # 登録を取り消した場合、内容が不正な場合は通信しない
    bad = tmp_path / "bad.txt"
    bad.write_text("abc")
    for source in ("", str(bad)):
        reqs, _, message, *_ = run_update(workbook, (str(tmp_path / "none") + "/", source))
        assert reqs == [] and "アクセスキー" in message


@needs_libreoffice
def test_key_is_only_sent_to_snowflake(workbook, key):
    for server in ("", "example.com", "example.com/x.snowflakecomputing.com", "evil.com#.snowflakecomputing.com"):
        reqs, _, message, *_ = run_update(workbook, key, server=server)
        assert reqs == [] and "管理者" in message, server


@needs_libreoffice
def test_large_file_is_split(workbook, key):
    out = run(workbook, setup_steps(key) + [
        ["call", "modTest.InsertMany", 1300], ["call", "modTest.HttpLog"]])
    inserts = [b["statement"] for _, _, b in requests(out[-1]) if b["statement"].startswith("INSERT INTO STG")]
    assert [s.count("\n(") for s in inserts] == [500, 500, 300]


@needs_libreoffice
def test_key_expiry_warning(workbook):
    def shown(days, env="stg", col="B"):
        value = "" if days is None else (dt.date.today() + dt.timedelta(days=days)).isoformat()
        return [["set", "設定", "B3", env], ["set", "設定", "B9", ""], ["set", "設定", "C9", ""],
                ["date", "設定", f"{col}9", value], ["get", "マスタ更新", "B3"]]
    cases = [(None,), (8,), (7,), (0,), (-1,), (-1, "prd", "C"), (-1, "prd", "B")]
    out = run(workbook, [s for c in cases for s in shown(*c)])[4::5]
    assert out[0] == out[1] == out[6] == ""
    limit = (dt.date.today() + dt.timedelta(days=7)).strftime("%Y/%m/%d")
    assert limit in out[2] and "過ぎて" not in out[2] and "過ぎて" not in out[3] and out[3]
    assert "過ぎています" in out[4] and "過ぎています" in out[5]


@needs_libreoffice
def test_key_expiry_is_read_on_connection(workbook, key):
    """取得できた日付を優先し、失敗したら手入力の日付に戻る。"""
    near, far = dt.date.today() + dt.timedelta(days=3), dt.date.today() + dt.timedelta(days=300)
    connect = lambda expiry: [["call", "modTest.SetExpiry", expiry], ["call", "modUI.FetchHistory"],  # noqa: E731
                              ["get", "設定", "B10"], ["get", "マスタ更新", "B3"], ["get", "設定", "B4"],
                              ["call", "modTest.LastMessage"]]
    out = run(workbook, setup_steps(key) + [["date", "設定", "B9", far.isoformat()]]
              + connect(near.isoformat()) + connect("") + connect(far.isoformat())
              + [["call", "modTest.HttpLog"], ["call", "modUI.TestConnection"], ["call", "modTest.LastMessage"]])[-21:]
    auto, failed, ok = out[2:6], out[8:12], out[14:18]
    assert auto[0] == near.strftime("%Y/%m/%d") and near.strftime("%Y/%m/%d") in auto[1]
    assert failed[:3] == ["", "", ""]                                    # 失敗は利用者に見せず、手入力 (300 日後) を使う
    assert ok[0] == far.strftime("%Y/%m/%d") and ok[1] == ""
    assert "CALL STG_NSDWH.PUBLIC_HONSYATEST.MASTER_TOOL_KEY_EXPIRY()" in [b["statement"] for _, _, b in requests(out[18]) if b]
    assert out[-1].count("OK  ") == 8


@needs_libreoffice
def test_history_filters_and_export(workbook, key):
    folder = Path(key[0])
    out = run(workbook, setup_steps(key) + [
        ["call", "modUI.ExportHistory"], ["call", "modTest.LastMessage"],
        ["date", "更新履歴", "C3", "2026-12-01"], ["date", "更新履歴", "C4", "2026-12-27"],
        ["set", "更新履歴", "C5", MASTERS_BY_CODE["OP2ON122"].display_name],
        ["call", "modUI.FetchHistory"], ["call", "modTest.HttpLog"],
        ["call", "modUI.ExportHistory"], ["call", "modTest.LastMessage"],
        ["set", "更新履歴", "C3", "abc"], ["call", "modUI.FetchHistory"], ["call", "modTest.LastMessage"]])
    n = len(setup_steps(key))
    assert "保存する更新履歴がありません" in out[n + 1]
    sql = requests(out[n + 6])[0][2]["statement"]
    assert "BETWEEN TO_DATE('2026-12-01') AND TO_DATE('2026-12-27')" in sql
    assert "TARGET_TABLE = 'STG_NSDWH.PUBLIC_HONSYATEST.OP2ON122'" in sql and "ORDER BY REGISTERED_AT DESC" in sql
    saved = folder / "更新履歴_20261201-20261227.xlsx"
    assert str(saved) in out[n + 8]
    # LibreOffice は形式番号 51 (xlsx) を無視して xls で保存するため、変換して内容だけを確認する
    subprocess.run(["soffice", "--headless", f"-env:UserInstallation=file://{folder}/lo", "--convert-to", "xlsx",
                    "--outdir", str(folder / "x"), str(saved)], check=True, capture_output=True, timeout=60)
    rows = list(openpyxl.load_workbook(folder / "x" / saved.name).active.iter_rows(values_only=True))
    assert list(rows[0]) == build.LOG_HEADERS and [r[0] for r in rows[1:]] == ["first", "second"]
    assert rows[1][2] == "【x】.xlsx" and rows[1][10] == "=1+1"
    assert "日付を入力してください" in out[-1]


@needs_libreoffice
def test_history_and_connection_test(workbook, key):
    out = run(workbook, setup_steps(key) + [
        ["call", "modUI.FetchHistory"], *[["get", "更新履歴", c] for c in ("C6", "B11", "B12", "D11", "E11", "G11", "J11", "L11")],
        ["call", "modTest.HttpLog"], ["call", "modUI.TestConnection"], ["call", "modTest.LastMessage"]])
    assert out[-11:-3] == ["2 件", "first", "second", "【x】.xlsx", "1468", "", 'a\nb "q" c\\d', "=1+1"]
    reqs = requests(out[-3])
    assert "BETWEEN TO_DATE('" in reqs[0][2]["statement"] and "TARGET_TABLE =" not in reqs[0][2]["statement"]
    assert [r[1] for r in reqs] == ["", "/h-log?partition=1", ""]
    assert out[-1].count("OK  ") == 7 and "OP1AT002" not in out[-1]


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


def test_sheets_shown_to_users(tmp_path):
    path = tmp_path / "t.xlsm"
    build.build_workbook(path)
    wb = openpyxl.load_workbook(path)
    assert [ws.title for ws in wb.worksheets if ws.sheet_state == "visible"] == ["マスタ更新", "プレビュー", "更新履歴"]
    assert {ws.sheet_state for ws in wb.worksheets} == {"visible", "veryHidden"}
    assert [wb["設定"].cell(r, c).value for r in (6, 7, 8, 9, 10) for c in (2, 3)] == [None] * 10   # 接続情報は配布元に含めない
    for ws in wb.worksheets:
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
