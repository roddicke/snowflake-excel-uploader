"""マスタ定義と各種設定。

欄位型別說明 (kind):
  - "number": 只能是整數 (例: 部店コード, フラグ)
  - "text"  : 一般文字 (名稱等)。不可只輸入數字
  - "code"  : 英數字代碼 (例: AB, VAB01_CA2BT061)。允許英數字與底線
  - "free"  : 自由輸入 (例: 備考)。不檢查內容

required=True 表示不可空白。
TODO(確認): 各欄位型別與必填與否是依範例資料推測，請對照實際 DDL 調整。
"""

from __future__ import annotations

from dataclasses import dataclass, field

DATABASE = "NSONLINE"
SCHEMA = "PUBLIC"

APP_TITLE = "【本社リスト検索】マスタメンテナンスツール"


@dataclass
class Column:
    name: str            # Excel 標題 = Snowflake 欄位名
    kind: str            # number / text / code / free
    required: bool = True
    max_length: int | None = None


@dataclass
class Master:
    code: str
    label: str
    columns: list[Column]
    primary_key: list[str] = field(default_factory=list)

    @property
    def table(self) -> str:
        return f"{DATABASE}.{SCHEMA}.{self.code}"

    @property
    def display_name(self) -> str:
        return f"【{self.code}】{self.label}"


MASTERS: list[Master] = [
    Master(
        code="OP2ON121",
        label="部店紐づけるマスタ",
        columns=[
            Column("部店コード", "number"),
            Column("顧客処理部店", "number"),
        ],
    ),
    Master(
        code="OP2ON122",
        label="分類パターン別項目グループ参照制御マスタ",
        columns=[
            Column("分類パターンコード", "number"),
            Column("項目グループカテゴリID", "code"),
            Column("参照可能フラグ", "number"),
        ],
    ),
    Master(
        code="OP2ON123",
        label="部店別参照権限管理マスタ",
        columns=[
            Column("部店コード", "number"),
            Column("部店名", "text"),
            Column("部店説明", "text", required=False),
            Column("営業店区分", "number"),
            Column("分類パターンコード", "number"),
            Column("分類パターン名称", "text"),
        ],
        primary_key=["部店コード"],
    ),
    Master(
        code="OP2ON124",
        label="部店別項目別グループ参照制御マスタ",
        columns=[
            Column("項目グループカテゴリID", "code"),
            Column("テーブル物理ID", "code"),
            Column("カラム区分", "number"),
            Column("カラム物理名", "code"),
        ],
    ),
    Master(
        code="OP2ON125",
        label="システム利用可能ユーザマスタ",
        columns=[
            Column("ユーザID", "number"),
            Column("ユーザ名称", "text"),
            Column("部店番号", "number"),
            Column("本社リスト検索利用可能フラグ", "number"),
            Column("CFAS利用可能フラグ", "number"),
            Column("OLAP利用可能フラグ", "number"),
            Column("アップロードツール利用可能フラグ", "number"),
            Column("最大出力件数区分", "number"),
            Column("お知らせ登録権限", "number"),
            Column("備考", "free", required=False),
        ],
        primary_key=["ユーザID"],
    ),
]

MASTERS_BY_CODE = {m.code: m for m in MASTERS}

# ---- 更新ログ -------------------------------------------------------------
LOG_TABLE = "ADMIN_OBJECTS.PUBLIC.HONSYA_AUDIT"

# ---- 操作者情報 (log 用) ----------------------------------------------------
# Snowflake 登入帳號 -> SNOWFLAKE.ACCOUNT_USAGE.USERS (NAME / LOGIN_NAME)
# 社員の USERID    -> USERS.COMMENT
# 氏名・部門        -> NSDWH.PUBLIC.OP1AT002 (NAME, BUTEN_MEI)
# 注意: ACCOUNT_USAGE.USERS は反映まで最大 2 時間程度の遅延あり。
#       app owner role に SNOWFLAKE DB の IMPORTED PRIVILEGES が必要。
SF_USERS_VIEW = "SNOWFLAKE.ACCOUNT_USAGE.USERS"
EMPLOYEE_TABLE = "NSDWH.PUBLIC.OP1AT002"
# TODO(確認): OP1AT002 中與 USERS.COMMENT 對應的員工 ID 欄位名稱
EMPLOYEE_ID_COL = "USERID"
EMPLOYEE_NAME_COL = "NAME"
EMPLOYEE_DEPT_COL = "BUTEN_MEI"
