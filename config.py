"""マスタ定義と各種設定 (2026/12/13 提供の DDL に準拠)。

欄位型別說明 (kind)：所有業務欄位在 Snowflake 都是 VARCHAR，kind 是內容檢查規則
  - "digits": 只能輸入數字 (例: 部店コード、フラグ、区分)。數字欄位不能輸入文字
  - "text"  : 一般文字 (名稱等)。不可只輸入數字
  - "code"  : 英數字代碼 (例: AB, VAB01_CA2BT061)。允許英數字與底線
  - "free"  : 自由輸入 (例: 備考、部店説明)

required=True：DDL 為 NOT NULL 且沒有 DEFAULT 的欄位 (主鍵)，不可空白。
其餘欄位 DDL 為 NOT NULL DEFAULT ''，空白時寫入 ''。
max_length：DDL 的 VARCHAR(n)。
"""

from __future__ import annotations

from dataclasses import dataclass, field

# ---- 環境切替 -----------------------------------------------------------------
# 本番へ切り替えるときは ENV = "production" に変更するだけ。
ENV = "staging"

ENVIRONMENTS: dict[str, dict[str, str]] = {
    "staging": {
        "DATABASE": "STG_NSDWH",
        "SCHEMA": "PUBLIC_20261213_TEST",
        # TODO(確認): staging のログ表の場所 (暫定: テスト用スキーマ内)
        "LOG_TABLE": "STG_NSDWH.PUBLIC_20261213_TEST.HONSYA_AUDIT",
        # 社員表は参照のみなので本番を参照
        "EMPLOYEE_TABLE": "NSDWH.PUBLIC.OP1AT002",
    },
    "production": {
        "DATABASE": "NSDWH",
        "SCHEMA": "PUBLIC",
        "LOG_TABLE": "ADMIN_OBJECTS.PUBLIC.HONSYA_AUDIT",
        "EMPLOYEE_TABLE": "NSDWH.PUBLIC.OP1AT002",
    },
}

_env = ENVIRONMENTS[ENV]
DATABASE = _env["DATABASE"]   # 5 張マスタ與暫存表的位置
SCHEMA = _env["SCHEMA"]

APP_TITLE = "【本社リスト検索】マスタメンテナンスツール"


@dataclass
class Column:
    label: str           # Excel 標題 (日文)
    db_name: str         # Snowflake 欄位名
    kind: str            # digits / text / code / free
    max_length: int
    required: bool = False

    @property
    def name(self) -> str:
        return self.label


@dataclass
class Master:
    code: str
    label: str
    columns: list[Column]

    @property
    def table(self) -> str:
        return f"{DATABASE}.{SCHEMA}.{self.code}"

    @property
    def display_name(self) -> str:
        return f"【{self.code}】{self.label}"

    @property
    def primary_key(self) -> list[str]:
        return [c.label for c in self.columns if c.required]


def C(label, db_name, kind, max_length, pk=False):
    return Column(label, db_name, kind, max_length, required=pk)


MASTERS: list[Master] = [
    Master("OP2ON121", "部店紐づけるマスタ", [
        C("部店コード", "BUTEN_CD", "digits", 4, pk=True),
        C("顧客処理部店", "SHORI_BUTEN_CD", "digits", 4, pk=True),
    ]),
    Master("OP2ON122", "分類パターン別項目グループ参照制御マスタ", [
        C("分類パターンコード", "BNRI_PTRN_CD", "digits", 4, pk=True),
        C("項目グループカテゴリID", "KMK_GRP_CAT_ID", "code", 8, pk=True),
        C("参照可能フラグ", "SNSH_KN_FLG", "digits", 1),
    ]),
    Master("OP2ON123", "部店別参照権限管理マスタ", [
        C("部店コード", "BUTEN_CD", "digits", 4, pk=True),
        C("部店名", "BUTEN_MEI", "text", 64),
        C("部店説明", "BUTEN_INFO", "free", 512),
        C("営業店区分", "EIGYTN_KBN", "digits", 1),
        C("分類パターンコード", "BNRI_PTRN_CD", "digits", 4),
        C("分類パターン名称", "BNRI_PTRN_MEI", "text", 64),
    ]),
    Master("OP2ON124", "部店別項目別グループ参照制御マスタ", [
        C("項目グループカテゴリID", "KMK_GRP_CAT_ID", "code", 4, pk=True),
        C("テーブル物理ID", "TBL_BTSR_ID", "code", 30, pk=True),
        C("カラム区分", "CLM_KBN", "digits", 1, pk=True),
        C("カラム物理名", "CLM_BTSR_MEI", "code", 30),
    ]),
    Master("OP2ON125", "システム利用可能ユーザマスタ", [
        C("ユーザID", "UID", "digits", 10, pk=True),
        C("ユーザ名称", "UID_MEI", "text", 64),
        C("部店番号", "BUTEN_CD", "digits", 4),
        C("本社リスト検索利用可能フラグ", "SKSK_RYKN_FLG", "digits", 1),
        C("CFAS利用可能フラグ", "CFAS_RYKN_FLG", "digits", 1),
        C("OLAP利用可能フラグ", "OLAP_RYKN_FLG", "digits", 1),
        C("アップロードツール利用可能フラグ", "UPLTL_RYKN_FLG", "digits", 1),
        C("最大出力件数区分", "MAX_OUT_CNT_KBN", "digits", 1),
        C("お知らせ登録権限", "OSRS_TRK_KNGN", "digits", 1),
        C("備考", "BIKO", "free", 512),
    ]),
]

# ---- 共通システム項目 (Excel には無い。更新時にアプリが設定) ------------------
# SYSTEM_YMD / SYSTEM_HMS     : 更新当日の日本時間 (例: 20261210 / 153348)
# IF_JSHN_YMD / SHORI_TAISHO_YMD: 前日の日付 (例: 20261209)
# DATA_SOURCE_ID              : 固定 'RQA'
_JST_NOW = "CONVERT_TIMEZONE('Asia/Tokyo', CURRENT_TIMESTAMP())"
_JST_YESTERDAY = f"DATEADD(day, -1, {_JST_NOW})"
SYSTEM_COLUMNS: dict[str, str] = {
    "IF_JSHN_YMD": f"TO_NUMBER(TO_CHAR({_JST_YESTERDAY}, 'YYYYMMDD'))",
    "SHORI_TAISHO_YMD": f"TO_NUMBER(TO_CHAR({_JST_YESTERDAY}, 'YYYYMMDD'))",
    "SYSTEM_YMD": f"TO_NUMBER(TO_CHAR({_JST_NOW}, 'YYYYMMDD'))",
    "SYSTEM_HMS": f"TO_NUMBER(TO_CHAR({_JST_NOW}, 'HH24MISS'))",
    "DATA_SOURCE_ID": "'RQA'",
}

MASTERS_BY_CODE = {m.code: m for m in MASTERS}

# ---- 更新ログ -------------------------------------------------------------
LOG_TABLE = _env["LOG_TABLE"]

# ---- 操作者情報 (log 用) ----------------------------------------------------
# Snowflake 登入帳號 -> SNOWFLAKE.ACCOUNT_USAGE.USERS (NAME / LOGIN_NAME)
# 社員の USERID    -> USERS.COMMENT
# 氏名・部門        -> NSDWH.PUBLIC.OP1AT002 (NAME, BUTEN_MEI)
# 注意: ACCOUNT_USAGE.USERS は反映まで最大 2 時間程度の遅延あり。
#       app owner role に SNOWFLAKE DB の IMPORTED PRIVILEGES が必要。
SF_USERS_VIEW = "SNOWFLAKE.ACCOUNT_USAGE.USERS"
EMPLOYEE_TABLE = _env["EMPLOYEE_TABLE"]
EMPLOYEE_ID_COL = "ACCOUNT_ID"   # USERS.COMMENT と対応
EMPLOYEE_NAME_COL = "NAME"
EMPLOYEE_DEPT_COL = "BUTEN_MEI"
