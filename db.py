"""Snowflake 相關處理：目前資料取得、置換更新、更新ログ。"""

from __future__ import annotations

import uuid

import pandas as pd

import config
from config import Master


def q(ident: str) -> str:
    """以雙引號包住識別字 (日文欄位名需要)。"""
    return '"' + ident.replace('"', '""') + '"'


def current_login_user(session, streamlit_module=None) -> str:
    """取得操作者的 Snowflake 登入帳號。

    Streamlit in Snowflake 以 owner's rights 執行，所以優先使用 st.user /
    st.experimental_user 取得「看 app 的人」，取不到才使用 CURRENT_USER()。
    """
    if streamlit_module is not None:
        for attr in ("user", "experimental_user"):
            u = getattr(streamlit_module, attr, None)
            try:
                name = u.get("user_name") if u is not None else None
            except Exception:
                name = None
            if name:
                return str(name)
    return str(session.sql("SELECT CURRENT_USER()").collect()[0][0])


def count_rows(session, master: Master) -> int:
    return int(session.sql(f"SELECT COUNT(*) FROM {master.table}").collect()[0][0])


def fetch_current(session, master: Master) -> pd.DataFrame:
    """現在のデータ (列名は Excel と同じ日本語名)。"""
    cols = ", ".join(f"{q(c.db_name)} AS {q(c.label)}" for c in master.columns)
    return session.sql(f"SELECT {cols} FROM {master.table}").to_pandas()


def build_replace_sql(master: Master, temp_table: str) -> list[str]:
    target_cols = [q(c.db_name) for c in master.columns] + [q(c) for c in config.SYSTEM_COLUMNS]
    # DDL は NOT NULL DEFAULT '' なので空白は '' にする
    select_exprs = [f"COALESCE({q(c.db_name)}, '')" for c in master.columns] + list(config.SYSTEM_COLUMNS.values())
    return [
        f"DELETE FROM {master.table}",
        f"INSERT INTO {master.table} ({', '.join(target_cols)})\n"
        f"SELECT {', '.join(select_exprs)}\nFROM {temp_table}",
    ]


LOG_INSERT_SQL = f"""
INSERT INTO {config.LOG_TABLE}
    (TARGET_TABLE, FILE_NAME, ROW_COUNT, SF_LOGIN_USER,
     EMP_USER_ID, EMP_NAME, EMP_DEPARTMENT, SQL_STATEMENT, REGISTERED_AT, USER_COMMENT)
SELECT ?, ?, ?, ?,
       u.COMMENT, e.{config.EMPLOYEE_NAME_COL}, e.{config.EMPLOYEE_DEPT_COL},
       ?, CURRENT_TIMESTAMP(), ?
FROM (SELECT ? AS LOGIN_USER) d
LEFT JOIN {config.SF_USERS_VIEW} u
       ON u.DELETED_ON IS NULL
      AND (UPPER(u.NAME) = UPPER(d.LOGIN_USER) OR UPPER(u.LOGIN_NAME) = UPPER(d.LOGIN_USER))
LEFT JOIN {config.EMPLOYEE_TABLE} e
       ON TO_VARCHAR(e.{config.EMPLOYEE_ID_COL}) = TRIM(u.COMMENT)
QUALIFY ROW_NUMBER() OVER (ORDER BY u.CREATED_ON DESC NULLS LAST) = 1
"""


def replace_table(
    session,
    master: Master,
    df: pd.DataFrame,
    *,
    file_name: str,
    login_user: str,
    comment: str | None,
) -> int:
    """上傳資料置換整張表，並寫入更新ログ。成功時回傳寫入筆數。

    1. write_pandas 寫入暫存表 (TEMPORARY，session 結束自動刪除)
    2. 同一個 transaction 內 DELETE → INSERT ... SELECT → 寫 log
       任何一步失敗就 ROLLBACK，原本的資料不會被清掉。
    """
    upload = (
        df[[c.label for c in master.columns]]
        .rename(columns={c.label: c.db_name for c in master.columns})
        .astype("string")
        .reset_index(drop=True)
    )
    temp_name = f"TMP_{master.code}_{uuid.uuid4().hex[:8].upper()}"
    session.write_pandas(
        upload,
        temp_name,
        database=config.DATABASE,
        schema=config.SCHEMA,
        auto_create_table=True,
        table_type="temporary",
        quote_identifiers=True,
        overwrite=True,
    )
    temp_table = f"{config.DATABASE}.{config.SCHEMA}.{q(temp_name)}"

    statements = build_replace_sql(master, temp_table)
    sql_text = ";\n".join(statements) + ";"

    session.sql("BEGIN").collect()
    try:
        for stmt in statements:
            session.sql(stmt).collect()
        session.sql(
            LOG_INSERT_SQL,
            params=[master.table, file_name, len(upload), login_user, sql_text, comment or None, login_user],
        ).collect()
        session.sql("COMMIT").collect()
    except Exception:
        session.sql("ROLLBACK").collect()
        raise
    finally:
        try:
            session.sql(f"DROP TABLE IF EXISTS {temp_table}").collect()
        except Exception:
            pass
    return len(upload)


def fetch_logs(session, limit: int = 100) -> pd.DataFrame:
    return session.sql(
        f"SELECT * FROM {config.LOG_TABLE} ORDER BY REGISTERED_AT DESC LIMIT {int(limit)}"
    ).to_pandas()
