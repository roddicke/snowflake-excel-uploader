# 【本社リスト検索】マスタメンテナンスツール

用 **Streamlit in Snowflake** 取代原本有密碼保護的 Excel VBA 上傳工具。

## 流程

1. 下拉選單選擇要更新的マスタ（5 選 1）
2. 上傳 Excel（第一個工作表、第 1 列為欄位名）
3. 預覽 + 檢查
   - 欄位是否齊全、有無多餘欄位
   - 必填欄位不可空白
   - 數字欄位不可輸入文字、文字欄位不可只輸入數字、代碼只能是英數字/底線
   - 主鍵不可重複（OP2ON123 部店コード、OP2ON125 ユーザID）
   - OP2ON125：本社リスト検索利用可能フラグ為 0 時，CFAS・OLAP・アップロードツール利用可能フラグ、最大出力件数区分、お知らせ登録権限 也必須為 0
4. 共通システム項目（IF_JSHN_YMD、SHORI_TAISHO_YMD、SYSTEM_YMD、SYSTEM_HMS、DATA_SOURCE_ID）由 app 自動設定（`config.SYSTEM_COLUMNS`：SYSTEM_YMD/HMS = 更新當下日本時間，IF_JSHN_YMD/SHORI_TAISHO_YMD = 前一天，DATA_SOURCE_ID = RQA），非 PK 的空白欄位寫入 `''`。
5. 確認後「更新実行」：在同一個 transaction 中 `DELETE` → `INSERT ... SELECT`（置換）→ 寫入更新ログ。失敗會 ROLLBACK，原資料不會被清掉。
6. 「更新履歴」分頁可依登録日期間（預設最近 30 天）與對象マスタ篩選 log，並下載成 Excel。

| マスタ | テーブル |
|---|---|
| 【OP2ON121】部店紐づけるマスタ | NSDWH.PUBLIC.OP2ON121 |
| 【OP2ON122】分類パターン別項目グループ参照制御マスタ | NSDWH.PUBLIC.OP2ON122 |
| 【OP2ON123】部店別参照権限管理マスタ | NSDWH.PUBLIC.OP2ON123 |
| 【OP2ON124】部店別項目別グループ参照制御マスタ | NSDWH.PUBLIC.OP2ON124 |
| 【OP2ON125】システム利用可能ユーザマスタ | NSDWH.PUBLIC.OP2ON125 |

## 更新ログ

`sql/create_log_table.sql` 建立 log 表 `ADMIN_OBJECTS.PUBLIC.HONSYA_AUDIT`。每次更新寫一列：

- Snowflake 登入帳號
- USERID：`SNOWFLAKE.ACCOUNT_USAGE.USERS.COMMENT`
- 姓名 / 部門：`NSDWH.PUBLIC.OP1AT002` 的 `SEI_NAME_JP` / `BUTEN_MEI`（`OP1AT002.ACCOUNT_ID` = `USERS.COMMENT` で join）
- 使用的 SQL、登録日、コメント

注意：`ACCOUNT_USAGE.USERS` 最多約有 2 小時延遲，新建立的帳號可能暫時取不到 USERID/姓名。

## 檔案

- `streamlit_app.py` – 畫面
- `config.py` – 5 張マスタ的欄位定義、log 表與員工表設定（`TODO(確認)` 為待確認項目）
- `validation.py` – Excel 讀取與檢查（可本機測試）
- `db.py` – 置換更新與 log
- `environment.yml` – SiS 套件（Streamlit 固定 1.39.0、openpyxl）
- `tests/` – `pytest tests`；`tests/manual/` 為上線前手動測試用 Excel（`docs/test_cases.md`）
- `sql/compare_stg_prd.sql` – stg 與 prd 的マスタ比對（唯讀）

## 部署 (Snowsight)

1. 執行 `sql/create_log_table.sql`
2. Projects → Streamlit → + Streamlit App，選擇 database/schema 與 warehouse
3. 把 `streamlit_app.py`、`config.py`、`validation.py`、`db.py`、`environment.yml` 放進 app（或用 `CREATE STREAMLIT ... FROM @stage`）
4. app owner role 需要：5 張表的 SELECT/INSERT/DELETE、log 表 INSERT/SELECT、`NSDWH.PUBLIC.OP1AT002` SELECT、SNOWFLAKE DB 的 IMPORTED PRIVILEGES、schema 的 CREATE TABLE（暫存表用）

## 環境切換 (stg / prd)

只要改 `config.py` 的 `ENV` 這一行，再把 `config.py` 重新上傳到 Snowsight 的 Streamlit app，其他檔案不用改。

| 切換方向 | 設定 |
|---|---|
| stg → prd（上線） | `ENV = "prd"` → `NSDWH.PUBLIC.OP2ON12x` |
| prd → stg（回到測試） | `ENV = "stg"` → `STG_NSDWH.PUBLIC_HONSYATEST.OP2ON12x` |

各環境的 database / schema / log 表 / 員工表 在 `ENVIRONMENTS` 中設定，暫存表也會建在同一個 schema。stg 時畫面上方會顯示黃色警告。stg 的準備 SQL：`sql/setup_stg.sql`（從 prd CLONE 5 張表）。
