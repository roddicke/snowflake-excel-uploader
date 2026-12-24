# Excel 版 マスタメンテナンスツール

Streamlit 版因公司政策無法使用時的替代版本。功能與 Streamlit 版相同，形式為含 VBA 巨集的活頁簿（`.xlsm`），透過 **Snowflake ODBC 驅動程式** 直接更新 5 張表，不使用 internal stage。

選擇 VBA 的原因：原本的工具就是 Excel 巨集，使用環境不變；Power Query 只能讀取，不能寫入 Snowflake；Python in Excel 在雲端執行，無法連線到外部。

## 前置條件

- Windows 版 Excel，並允許執行巨集
- 已安裝 Snowflake ODBC 驅動程式，位元數（32/64）需與 Excel 相同
- **使用者自己的 role** 需要以下權限（Streamlit 版是用 app owner 的權限執行，這點不同）
  - 5 張表的 SELECT / INSERT / DELETE，以及所在 database、schema 的 USAGE
  - log 表的 SELECT / INSERT
  - `NSDWH.PUBLIC.OP1AT002` 的 SELECT、SNOWFLAKE DB 的 IMPORTED PRIVILEGES（寫 log 用）
  - warehouse 的 USAGE

## 設定（「設定」工作表）

| 項目 | 內容 |
|---|---|
| 環境 (ENV) | `stg` / `prd`，改這一格就會切換更新目標 |
| SERVER | `<帳戶識別碼>.snowflakecomputing.com`（**待填**） |
| UID | Snowflake 登入名稱，每位使用者各自填寫（**待填**） |
| AUTHENTICATOR | `externalbrowser`（SSO）、`snowflake`（密碼）、`username_password_mfa` |
| ROLE / WAREHOUSE | 空白時使用該使用者的預設值 |
| DSN | 公司已建立 ODBC 資料來源時填這裡，不需要再填 DRIVER / SERVER |

填好後按「接続テスト」，會確認連線以及各表能否讀取，不會更改資料。密碼不會儲存在檔案裡，每次連線時輸入。

## 使用方式

1. 「マスタ更新」：選擇マスタ → ① ファイル選択・チェック → 需要時輸入コメント → ② 更新実行
2. 「プレビュー」：確認讀入的內容
3. 「更新履歴」：用登録日與マスタ篩選，可另存成 Excel

更新時會重新讀取並檢查檔案，再顯示確認視窗。DELETE → INSERT → 件數確認 → 寫 log 在同一個 transaction 中執行，COMMIT 前失敗會 ROLLBACK，原資料不變。

## 與 Streamlit 版不同的檢查

- 旗標、區分欄位的全形數字（例如「１」）會視為錯誤
- 儲存格是 `#N/A` 等錯誤值時會視為錯誤（Streamlit 版當成空白）

## 修改

- 欄位、位數、必須：「列定義」工作表。訊息文字：「メッセージ」工作表（隱藏）。都不需要改 VBA
- VBA 沒有設定密碼，可以按 Alt+F11 直接修改
- 要從原始碼重新產生：`pip install xlsxwriter && python excel/build.py`（欄位定義取自 `config.py`，輸出到 `excel/dist/`）

## 測試

`pytest excel/tests` 會在 LibreOffice 上執行 VBA，和 `validation.py` 比較檢查結果，並用模擬的連線確認 SQL 的執行順序與 ROLLBACK。實際的 Excel、ODBC 與 Snowflake 連線不在測試範圍，需在公司電腦上以 stg 確認。
