"""マスタ定義と各種設定 (2026/12/13 提供の DDL に準拠)。

入力チェック種別 (kind)：業務項目は Snowflake 上すべて VARCHAR。kind は内容チェックのルール
  - "digits": 数字のみ (例: 部店コード、フラグ、区分)。文字は入力不可
  - "text"  : 一般文字 (名称など)。数字のみは入力不可
  - "code"  : 英数字コード (例: AB, VAB01_CA2BT061)。英数字とアンダースコアのみ
  - "free"  : 自由入力 (例: 備考、部店説明)

pk=True：DDL の主キー項目。重複チェックの対象。
required=True：空白不可 (既定は主キーと同じ)。主キーでも空白を許可する項目は required=False。
それ以外は DDL が NOT NULL DEFAULT '' のため、空白の場合は '' を登録する。
max_length：DDL の VARCHAR(n)。
"""

from __future__ import annotations

from dataclasses import dataclass, field

# ---- 環境切替 -----------------------------------------------------------------
# ENV の値を変えるだけで切り替わる (他のファイルの修正は不要)。
#   stg (ステージング) → prd (本番) : ENV = "prd" に変更
#   prd (本番) → stg (ステージング) : ENV = "stg" に変更
# 変更後、config.py を Snowsight の Streamlit アプリに再アップロードする。
ENV = "stg"

ENVIRONMENTS: dict[str, dict[str, str]] = {
    "stg": {
        "DATABASE": "STG_NSDWH",
        "SCHEMA": "PUBLIC_HONSYATEST",
        "LOG_TABLE": "STG_NSDWH.PUBLIC_HONSYATEST.HONSYA_AUDIT",
        # 社員表は参照のみなので本番を参照
        "EMPLOYEE_TABLE": "NSDWH.PUBLIC.OP1AT002",
    },
    "prd": {
        "DATABASE": "NSDWH",
        "SCHEMA": "PUBLIC",
        "LOG_TABLE": "ADMIN_OBJECTS.PUBLIC.HONSYA_AUDIT",
        "EMPLOYEE_TABLE": "NSDWH.PUBLIC.OP1AT002",
    },
}

_env = ENVIRONMENTS[ENV]
DATABASE = _env["DATABASE"]   # 5 マスタと一時テーブルの場所
SCHEMA = _env["SCHEMA"]

APP_TITLE = "【本社リスト検索】マスタメンテナンスツール"


@dataclass
class Column:
    label: str           # Excel の見出し (日本語)
    db_name: str         # Snowflake の列名
    kind: str            # digits / text / code / free
    max_length: int
    required: bool = False
    pk: bool = False

    @property
    def name(self) -> str:
        return self.label


@dataclass
class Master:
    code: str
    label: str
    columns: list[Column]
    # 項目間チェック: (条件列, 条件値, [連動列...], 連動列に必要な値)
    #   条件列 == 条件値 の行では、連動列もすべて必要な値でなければならない
    dependent_rules: list[tuple[str, str, list[str], str]] = field(default_factory=list)

    @property
    def table(self) -> str:
        return f"{DATABASE}.{SCHEMA}.{self.code}"

    @property
    def display_name(self) -> str:
        return f"【{self.code}】{self.label}"

    @property
    def primary_key(self) -> list[str]:
        return [c.label for c in self.columns if c.pk]


def C(label, db_name, kind, max_length, pk=False, required=None):
    return Column(label, db_name, kind, max_length,
                  required=pk if required is None else required, pk=pk)


MASTERS: list[Master] = [
    Master("OP2ON121", "部店紐づけるマスタ", [
        C("部店コード", "BUTEN_CD", "code", 4, pk=True),
        C("顧客処理部店", "SHORI_BUTEN_CD", "code", 4, pk=True),  # 英字を含む値あり
    ]),
    Master("OP2ON122", "分類パターン別項目グループ参照制御マスタ", [
        C("分類パターンコード", "BNRI_PTRN_CD", "code", 4, pk=True),
        C("項目グループカテゴリID", "KMK_GRP_CAT_ID", "code", 8, pk=True, required=False),  # 空白可 ('' で登録)
        C("参照可能フラグ", "SNSH_KN_FLG", "digits", 1),
    ]),
    Master("OP2ON123", "部店別参照権限管理マスタ", [
        C("部店コード", "BUTEN_CD", "code", 4, pk=True),
        C("部店名", "BUTEN_MEI", "text", 64),
        C("部店説明", "BUTEN_INFO", "free", 512),
        C("営業店区分", "EIGYTN_KBN", "digits", 1),
        C("分類パターンコード", "BNRI_PTRN_CD", "code", 4),
        C("分類パターン名称", "BNRI_PTRN_MEI", "text", 64),
    ]),
    Master("OP2ON124", "部店別項目別グループ参照制御マスタ", [
        C("項目グループカテゴリID", "KMK_GRP_CAT_ID", "code", 4, pk=True),
        C("テーブル物理ID", "TBL_BTSR_ID", "code", 30, pk=True),
        C("カラム区分", "CLM_KBN", "digits", 1, pk=True),
        C("カラム物理名", "CLM_BTSR_MEI", "code", 30),
    ]),
    Master("OP2ON125", "システム利用可能ユーザマスタ", [
        C("ユーザID", "UID", "code", 10, pk=True),  # 英字を含む値あり (例: B7940002, Z385599K)
        C("ユーザ名称", "UID_MEI", "text", 64),
        C("部店番号", "BUTEN_CD", "code", 4),
        C("本社リスト検索利用可能フラグ", "SKSK_RYKN_FLG", "digits", 1),
        C("CFAS利用可能フラグ", "CFAS_RYKN_FLG", "digits", 1),
        C("OLAP利用可能フラグ", "OLAP_RYKN_FLG", "digits", 1),
        C("アップロードツール利用可能フラグ", "UPLTL_RYKN_FLG", "digits", 1),
        C("最大出力件数区分", "MAX_OUT_CNT_KBN", "digits", 1),
        C("お知らせ登録権限", "OSRS_TRK_KNGN", "digits", 1),
        C("備考", "BIKO", "free", 512),
    ], dependent_rules=[
        # 本社リスト検索利用可能フラグが 0 の場合、後続の 0/1 項目もすべて 0
        ("本社リスト検索利用可能フラグ", "0",
         ["CFAS利用可能フラグ", "OLAP利用可能フラグ", "アップロードツール利用可能フラグ",
          "最大出力件数区分", "お知らせ登録権限"], "0"),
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

# 画面起動時に選択されているマスタ
DEFAULT_MASTER = "OP2ON125"

# ---- 更新ログ -------------------------------------------------------------
LOG_TABLE = _env["LOG_TABLE"]

# ---- 操作者情報 (ログ用) ----------------------------------------------------
# Snowflake ログインユーザ -> SNOWFLAKE.ACCOUNT_USAGE.USERS (NAME / LOGIN_NAME)
# 社員の USERID    -> USERS.COMMENT
# 氏名・部門        -> NSDWH.PUBLIC.OP1AT002 (SEI_NAME_JP, BUTEN_MEI)
# 注意: ACCOUNT_USAGE.USERS は反映まで最大 2 時間程度の遅延あり。
#       app owner role に SNOWFLAKE DB の IMPORTED PRIVILEGES が必要。
SF_USERS_VIEW = "SNOWFLAKE.ACCOUNT_USAGE.USERS"
EMPLOYEE_TABLE = _env["EMPLOYEE_TABLE"]
# 社員表は画面に表示しない (エラーメッセージ内のテーブル名も伏せ字にする)
HIDDEN_TABLES = ["OP1AT002"]
EMPLOYEE_ID_COL = "ACCOUNT_ID"   # USERS.COMMENT と対応
EMPLOYEE_NAME_COL = "SEI_NAME_JP"
EMPLOYEE_DEPT_COL = "BUTEN_MEI"
