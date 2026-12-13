"""Snowflake 関連処理：現在データ取得、置換更新、更新ログ。"""

from __future__ import annotations

import io
import re
import uuid

import pandas as pd

import config
from config import Master


def q(ident: str) -> str:
    """識別子をダブルクォートで囲む (日本語列名用)。"""
    return '"' + ident.replace('"', '""') + '"'


_HIDDEN_RE = re.compile(
    r'[\w$"]*(?:\.[\w$"]*)*(?:' + "|".join(map(re.escape, config.HIDDEN_TABLES)) + r')"?',
    re.IGNORECASE,
)


def safe_error(e: BaseException | str) -> str:
    """画面表示用のエラーメッセージ。非表示テーブル (社員表) の名前を伏せ字にする。"""
    return _HIDDEN_RE.sub("***", str(e))


def current_login_user(session, streamlit_module=None) -> str:
    """操作者の Snowflake ログインユーザを取得する。

    Streamlit in Snowflake は owner's rights で実行されるため、st.user /
    st.experimental_user で「アプリを開いている人」を優先し、取得できない場合のみ CURRENT_USER() を使う。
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
    """アップロードデータでテーブル全体を置換し、更新ログを登録する。成功時は登録件数を返す。

    1. write_pandas で一時テーブル (TEMPORARY、セッション終了時に自動削除) に書き込む
    2. 同一トランザクション内で DELETE → INSERT ... SELECT → ログ登録
       いずれかが失敗した場合は ROLLBACK し、元のデータは削除されない。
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


def fetch_logs(session, date_from, date_to, target_table: str | None = None) -> pd.DataFrame:
    """登録日 (日本時間) の期間と対象マスタで絞り込んだ更新履歴。新しい順。"""
    sql = (
        f"SELECT * FROM {config.LOG_TABLE} "
        "WHERE TO_DATE(CONVERT_TIMEZONE('Asia/Tokyo', REGISTERED_AT)) BETWEEN TO_DATE(?) AND TO_DATE(?)"
    )
    params = [str(date_from), str(date_to)]
    if target_table:
        sql += " AND TARGET_TABLE = ?"
        params.append(target_table)
    sql += " ORDER BY REGISTERED_AT DESC"
    return session.sql(sql, params=params).to_pandas()


def logs_to_excel(logs: pd.DataFrame) -> bytes:
    """更新履歴を Excel (xlsx) に変換する。タイムゾーン付き日時は日本時間の文字列にする。"""
    out = logs.copy()
    for col in out.columns:
        if isinstance(out[col].dtype, pd.DatetimeTZDtype):
            out[col] = out[col].dt.tz_convert("Asia/Tokyo").dt.strftime("%Y/%m/%d %H:%M:%S")
    buf = io.BytesIO()
    out.to_excel(buf, index=False, engine="openpyxl")
    return buf.getvalue()
