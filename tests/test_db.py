import sys
from pathlib import Path

import pandas as pd
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import config  # noqa: E402
import db  # noqa: E402
from config import MASTERS_BY_CODE  # noqa: E402


class FakeResult:
    def collect(self):
        return [[0]]


class FakeSession:
    def __init__(self, fail_on=None):
        self.sqls, self.params, self.writes, self.fail_on = [], [], [], fail_on

    def write_pandas(self, df, name, **kw):
        self.writes.append((df.copy(), name, kw))

    def sql(self, text, params=None):
        self.sqls.append(text.strip())
        self.params.append(params)
        if self.fail_on and text.strip().startswith(self.fail_on):
            raise RuntimeError("boom")
        return FakeResult()


def sample_df():
    return pd.DataFrame({"部店コード": ["583"], "顧客処理部店": ["809"]}, index=[2])


def test_replace_runs_in_transaction_and_logs():
    s = FakeSession()
    n = db.replace_table(s, MASTERS_BY_CODE["OP2ON121"], sample_df(),
                         file_name="f.xlsx", login_user="TARO", comment="test")
    assert n == 1
    kinds = [x.split()[0] for x in s.sqls]
    assert kinds == ["BEGIN", "DELETE", "INSERT", "INSERT", "COMMIT", "DROP"]
    assert s.writes[0][2]["table_type"] == "temporary"
    log_params = s.params[3]
    assert log_params[0] == f"{config.DATABASE}.{config.SCHEMA}.OP2ON121" and log_params[3] == "TARO"
    assert log_params[4].startswith(f"DELETE FROM {config.DATABASE}.{config.SCHEMA}.OP2ON121;")
    assert '"BUTEN_CD"' in log_params[4] and 'SYSTEM_HMS' in log_params[4]
    up = s.writes[0][0]
    assert list(up.columns) == ['BUTEN_CD', 'SHORI_BUTEN_CD']


def test_replace_rolls_back_on_error():
    s = FakeSession(fail_on=f"INSERT INTO {config.DATABASE}.{config.SCHEMA}.OP2ON121")
    with pytest.raises(RuntimeError):
        db.replace_table(s, MASTERS_BY_CODE["OP2ON121"], sample_df(),
                         file_name="f.xlsx", login_user="TARO", comment=None)
    kinds = [x.split()[0] for x in s.sqls]
    assert "ROLLBACK" in kinds and "COMMIT" not in kinds


def test_replace_sql_fills_blanks_and_system_columns():
    insert = db.build_replace_sql(MASTERS_BY_CODE["OP2ON123"], "T")[1]
    assert "COALESCE(\"BUTEN_INFO\", '')" in insert
    for c in ["IF_JSHN_YMD", "SHORI_TAISHO_YMD", "SYSTEM_YMD", "SYSTEM_HMS", "DATA_SOURCE_ID"]:
        assert f'"{c}"' in insert


def test_system_column_values():
    from config import SYSTEM_COLUMNS
    assert SYSTEM_COLUMNS["DATA_SOURCE_ID"] == "'RQA'"
    assert "DATEADD(day, -1" in SYSTEM_COLUMNS["IF_JSHN_YMD"]
    assert "DATEADD(day, -1" in SYSTEM_COLUMNS["SHORI_TAISHO_YMD"]
    assert "DATEADD" not in SYSTEM_COLUMNS["SYSTEM_YMD"] and "HH24MISS" in SYSTEM_COLUMNS["SYSTEM_HMS"]


def test_stg_environment_targets():
    assert config.ENV == "stg"
    assert MASTERS_BY_CODE["OP2ON125"].table == "STG_NSDWH.PUBLIC_20261213_TEST.OP2ON125"
    assert config.LOG_TABLE.startswith("STG_NSDWH.PUBLIC_20261213_TEST.")
    s = FakeSession()
    db.replace_table(s, MASTERS_BY_CODE["OP2ON121"], sample_df(),
                     file_name="f.xlsx", login_user="TARO", comment=None)
    kw = s.writes[0][2]
    assert (kw["database"], kw["schema"]) == ("STG_NSDWH", "PUBLIC_20261213_TEST")
    assert all("NSDWH.PUBLIC.OP2ON" not in x for x in s.sqls)


def test_environment_keys():
    assert set(config.ENVIRONMENTS) == {"stg", "prd"}
    assert config.ENVIRONMENTS["prd"]["DATABASE"] == "NSDWH"


def test_safe_error_hides_employee_table():
    msg = ("SQL compilation error: Object 'NSDWH.PUBLIC.OP1AT002' does not exist; "
           'also "NSDWH"."PUBLIC"."OP1AT002" and op1at002')
    out = db.safe_error(RuntimeError(msg))
    assert "OP1AT002" not in out.upper()
    assert "SQL compilation error" in out


def test_employee_table_not_in_logged_sql():
    s = FakeSession()
    db.replace_table(s, MASTERS_BY_CODE["OP2ON121"], sample_df(),
                     file_name="f.xlsx", login_user="TARO", comment=None)
    logged_sql = s.params[3][4]
    assert "OP1AT002" not in logged_sql


class LogSession(FakeSession):
    def sql(self, text, params=None):
        super().sql(text, params)
        outer = self

        class R(FakeResult):
            def to_pandas(self):
                return pd.DataFrame({"LOG_ID": [1], "REGISTERED_AT": [pd.Timestamp("2026-12-13 06:30", tz="UTC")]})
        outer.last_sql = text
        return R()


def test_fetch_logs_filters_by_date_and_target():
    import datetime as dt
    s = LogSession()
    db.fetch_logs(s, dt.date(2026, 12, 1), dt.date(2026, 12, 13), "X.Y.OP2ON121")
    assert s.params[-1] == ["2026-12-01", "2026-12-13", "X.Y.OP2ON121"]
    assert "TARGET_TABLE = ?" in s.last_sql and "Asia/Tokyo" in s.last_sql
    db.fetch_logs(s, dt.date(2026, 12, 1), dt.date(2026, 12, 13))
    assert s.params[-1] == ["2026-12-01", "2026-12-13"] and "TARGET_TABLE" not in s.last_sql


def test_logs_to_excel_handles_timezone():
    import io as _io
    s = LogSession()
    logs = s.sql("x").to_pandas()
    data = db.logs_to_excel(logs)
    back = pd.read_excel(_io.BytesIO(data))
    assert back.loc[0, "REGISTERED_AT"] == "2026/12/13 15:30:00"


def test_log_sql_uses_employee_columns():
    sql = db.LOG_INSERT_SQL
    assert "e.SEI_NAME_JP" in sql and "e.BUTEN_MEI" in sql and "e.ACCOUNT_ID" in sql
    assert "e.NAME," not in sql
