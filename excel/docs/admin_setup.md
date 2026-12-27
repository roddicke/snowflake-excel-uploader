# 管理者用：Snowflake 與配布前設定

> 只給管理者看。使用者請看 [user_guide.md](user_guide.md)。

以下 `<...>` 都是待填的值，SQL 尚未在實際環境執行過。請先在 stg 做一次，再做 prd。

## 1. 建立 role

```sql
CREATE ROLE IF NOT EXISTS <ROLE>;
GRANT USAGE ON WAREHOUSE <WAREHOUSE> TO ROLE <ROLE>;

-- 5 張表（stg 的例子。prd 為 NSDWH.PUBLIC）
GRANT USAGE ON DATABASE STG_NSDWH TO ROLE <ROLE>;
GRANT USAGE, CREATE TABLE ON SCHEMA STG_NSDWH.PUBLIC_HONSYATEST TO ROLE <ROLE>;   -- CREATE TABLE 用於作業表
GRANT SELECT, INSERT, DELETE ON TABLE STG_NSDWH.PUBLIC_HONSYATEST.OP2ON121 TO ROLE <ROLE>;
GRANT SELECT, INSERT, DELETE ON TABLE STG_NSDWH.PUBLIC_HONSYATEST.OP2ON122 TO ROLE <ROLE>;
GRANT SELECT, INSERT, DELETE ON TABLE STG_NSDWH.PUBLIC_HONSYATEST.OP2ON123 TO ROLE <ROLE>;
GRANT SELECT, INSERT, DELETE ON TABLE STG_NSDWH.PUBLIC_HONSYATEST.OP2ON124 TO ROLE <ROLE>;
GRANT SELECT, INSERT, DELETE ON TABLE STG_NSDWH.PUBLIC_HONSYATEST.OP2ON125 TO ROLE <ROLE>;

-- 更新ログ（prd 為 ADMIN_OBJECTS.PUBLIC.HONSYA_AUDIT，也需要該 DB 與 schema 的 USAGE）
GRANT SELECT, INSERT ON TABLE STG_NSDWH.PUBLIC_HONSYATEST.HONSYA_AUDIT TO ROLE <ROLE>;

-- 寫 log 時取得操作者的姓名與部門（stg 也參照 prd 的員工表）
GRANT USAGE ON DATABASE NSDWH TO ROLE <ROLE>;
GRANT USAGE ON SCHEMA NSDWH.PUBLIC TO ROLE <ROLE>;
GRANT SELECT ON TABLE NSDWH.PUBLIC.OP1AT002 TO ROLE <ROLE>;
GRANT IMPORTED PRIVILEGES ON DATABASE SNOWFLAKE TO ROLE <ROLE>;
```

工具畫面不會顯示員工表，但持有此 role 的人用其他方式連線時可以查詢它。

## 2. 建立 PAT

**建議每人一個 PAT。** 更新ログ的操作者取自 `CURRENT_USER()`，姓名用該帳號的 `COMMENT` 對應員工表。多人共用一個 service user 時，log 無法分辨是誰更新的，姓名與部門也會是空白。

```sql
GRANT ROLE <ROLE> TO USER <USER>;

ALTER USER <USER> ADD PROGRAMMATIC ACCESS TOKEN MASTER_TOOL_STG
  ROLE_RESTRICTION = '<ROLE>'
  DAYS_TO_EXPIRY = 365
  COMMENT = 'マスタメンテナンスツール';
```

- 結果中的 `token_secret` 只會顯示這一次。存成 `.txt`（只放 token 一行）交給本人。
- **有效期限預設是 15 天，必須指定 `DAYS_TO_EXPIRY = 365`。** 365 天是預設上限，公司的 authentication policy 可能設得更短。
- 使用者必須適用 network policy，否則 PAT 無法用於登入（service user 連建立都不行）。公司電腦的對外 IP 要在允許範圍內。
- 替別人建立 PAT，需要該 user 的 OWNERSHIP 或 `MODIFY PROGRAMMATIC AUTHENTICATION METHODS` 權限。

每年到期前更新，再請本人按「アクセスキー登録」：

```sql
SHOW USER PROGRAMMATIC ACCESS TOKENS FOR USER <USER>;   -- 確認期限
ALTER USER <USER> ROTATE PROGRAMMATIC ACCESS TOKEN MASTER_TOOL_STG;
```

人員異動或電腦遺失時立即停用：

```sql
ALTER USER <USER> REMOVE PROGRAMMATIC ACCESS TOKEN MASTER_TOOL_STG;
```

## 3. 設定工具並配布

1. 開啟 `.xlsm`，按 Alt+F8 執行 `AdminSheets`，會出現「設定」等工作表。
2. 填入「設定」的 stg / prd 欄：

   | 項目 | 內容 |
   |---|---|
   | SERVER | `<帳戶識別碼>.snowflakecomputing.com` |
   | ROLE | 上面建立的 role（區分大小寫，一般為大寫） |
   | WAREHOUSE | 同上 |

3. 按「接続テスト」。第一次會要求選擇アクセスキー的 `.txt`。全部顯示 OK 才算完成。
4. 用測試檔在 stg 實際更新一次，確認「更新履歴」。
5. 將「環境 (ENV)」改成要配布的環境，再執行一次 `AdminSheets` 隱藏，存檔後配布。

公司電腦需能以 HTTPS 連到 SERVER 的主機。工具使用 Windows 的 proxy 設定。

## 4. 排除問題

- 使用者只會看到番號。詳細訊息在該使用者檔案的「設定」B4（執行 `AdminSheets` 後可見）。
- 途中當機留下的作業表：

  ```sql
  SHOW TABLES LIKE 'TMP_OP2ON12%' IN SCHEMA STG_NSDWH.PUBLIC_HONSYATEST;
  -- 確認沒有人正在更新後 DROP
  ```

## 參考

- [Programmatic access tokens](https://docs.snowflake.com/en/user-guide/programmatic-access-tokens)
- [ALTER USER … ADD PROGRAMMATIC ACCESS TOKEN](https://docs.snowflake.com/en/sql-reference/sql/alter-user-add-programmatic-access-token)
- [SQL API：多個陳述式](https://docs.snowflake.com/en/developer-guide/sql-api/submitting-multiple-statements)
