# 管理者用：Snowflake 與配布前設定

> 只給管理者看。使用者請看 [user_guide.md](user_guide.md)。

以下 `<...>` 都是待填的值。請先在 stg 做一次，再做 prd。

**尚未測試（請在 stg 確認）**

- [ ] 本文件的所有 SQL，包含手順 4 的 procedure
- [ ] 在實際的 Excel 開啟活頁簿、執行巨集
- [ ] 從公司網路（proxy）連到 Snowflake，以 PAT 登入
- [ ] 更新 5 張表、失敗時的 ROLLBACK
- [ ] 更新ログ的 Windows 使用者名稱、姓名、部門
- [ ] 到期日的自動讀取，以及讀不到時改用 `KEY_EXPIRY`
- [ ] 更新履歴的篩選與「Excelで保存」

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
```

工具畫面不會顯示員工表，但持有此 role 的人用其他方式連線時可以查詢它。

## 2. 建立共用的 service user 與 PAT

整個 team 共用一個 service user 和一個 PAT。更新ログ的 `SF_LOGIN_USER` 都是這個 service user，操作者則以 **Windows 使用者名稱**自動記錄在 `EMP_USER_ID`。Windows 使用者名稱與員工表的 `ACCOUNT_ID` 相同時，會一併記錄姓名與部門；不同時這兩欄為空白。

```sql
CREATE USER IF NOT EXISTS <SERVICE_USER>
  TYPE = SERVICE
  DEFAULT_ROLE = <ROLE>
  DEFAULT_WAREHOUSE = <WAREHOUSE>;
GRANT ROLE <ROLE> TO USER <SERVICE_USER>;

-- service user 必須先適用 network policy，才能建立 PAT。帳戶層級已有設定時不需要這行
ALTER USER <SERVICE_USER> SET NETWORK_POLICY = <NETWORK_POLICY>;

ALTER USER <SERVICE_USER> ADD PROGRAMMATIC ACCESS TOKEN MASTER_TOOL_STG
  ROLE_RESTRICTION = '<ROLE>'
  DAYS_TO_EXPIRY = 365
  COMMENT = 'マスタメンテナンスツール';
```

- 結果中的 `token_secret` 只會顯示這一次。存成 `.txt`（只放 token 一行）交給 team 成員。
- **有效期限預設是 15 天，必須指定 `DAYS_TO_EXPIRY = 365`。** 365 天是預設上限，公司的 authentication policy 可能設得更短。
- network policy 是「允許從哪些 IP 位址登入」的清單，要包含公司電腦的對外 IP。用 `SHOW PARAMETERS LIKE 'NETWORK_POLICY' IN ACCOUNT;` 可確認帳戶層級是否已設定。
- 建立 PAT 需要該 user 的 OWNERSHIP 或 `MODIFY PROGRAMMATIC AUTHENTICATION METHODS` 權限。

每年到期前更新。先把 Excel「設定」的 `KEY_EXPIRY` 改成新的到期日，再把**新的 Excel 和 `.txt` 一起**交給所有人，請每個人按「アクセスキー登録」。沒有做手順 4 時，到期日只存在 Excel 檔裡，繼續用舊的 Excel 會一直顯示警告；有做的話，更新時只需交付新的 `.txt`。

```sql
SHOW USER PROGRAMMATIC ACCESS TOKENS FOR USER <SERVICE_USER>;   -- 確認期限
ALTER USER <SERVICE_USER> ROTATE PROGRAMMATIC ACCESS TOKEN MASTER_TOOL_STG
  EXPIRE_ROTATED_TOKEN_AFTER_HOURS = 72;                         -- 舊的 PAT 再保留 3 天。不能超過舊 PAT 剩下的時數
```

有人離開 team、電腦遺失或 PAT 外流時，因為是共用的，要換掉整個 PAT，所有人都需重新登録：

```sql
ALTER USER <SERVICE_USER> ROTATE PROGRAMMATIC ACCESS TOKEN MASTER_TOOL_STG
  EXPIRE_ROTATED_TOKEN_AFTER_HOURS = 0;                          -- 舊的 PAT 立即失效
```

## 3. 設定工具並配布

1. 開啟 `.xlsm`，按 Alt+F8 執行 `AdminSheets`，會出現「設定」等工作表。
2. 填入「設定」的 stg / prd 欄：

   | 項目 | 內容 |
   |---|---|
   | SERVER | `<帳戶識別碼>.snowflakecomputing.com` |
   | ROLE | 上面建立的 role（區分大小寫，一般為大寫） |
   | WAREHOUSE | 同上 |
   | KEY_EXPIRY | PAT 的到期日，手動輸入（例：2027/12/27）。到期 7 天前起，「マスタ更新」會顯示警告；過期後也會顯示。空白則不警告。做了手順 4 時作為備用 |

3. 按「接続テスト」。第一次會要求選擇アクセスキー的 `.txt`。全部顯示 OK 才算完成。
4. 用測試檔在 stg 實際更新一次，確認「更新履歴」。
5. 將「環境 (ENV)」改成要配布的環境，再執行一次 `AdminSheets` 隱藏，存檔後配布。

公司電腦需能以 HTTPS 連到 SERVER 的主機。工具使用 Windows 的 proxy 設定。

## 4. 自動讀取 PAT 到期日（選用）

建立一個 stored procedure，工具每次連線時用它讀取到期日。讀不到時，工具改用手動輸入的 `KEY_EXPIRY`，更新功能不受影響。

Procedure 以**擁有者的權限**（owner's rights）執行，所以工具的 role 只需要執行它的權限，不需要管理 PAT 的權限。它沒有參數，只會回傳這一個 PAT 的到期日。

```sql
-- (1) 讓 procedure 的擁有者 role（以 SYSADMIN 為例）能查看 service user 的 PAT。
--     SYSADMIN 已擁有該 user 時不需要。由 SECURITYADMIN 或 USERADMIN（該 user 的擁有者）執行
GRANT MODIFY PROGRAMMATIC AUTHENTICATION METHODS ON USER <SERVICE_USER> TO ROLE SYSADMIN;

-- (2) 建立 procedure。名稱固定，放在與 5 張表相同的 schema（stg 的例子。prd 為 NSDWH.PUBLIC，並改 PAT 名稱）
USE ROLE SYSADMIN;
CREATE OR REPLACE PROCEDURE STG_NSDWH.PUBLIC_HONSYATEST.MASTER_TOOL_KEY_EXPIRY()
RETURNS VARCHAR
LANGUAGE SQL
EXECUTE AS OWNER
AS
$$
DECLARE
  expiry VARCHAR;
BEGIN
  SHOW USER PROGRAMMATIC ACCESS TOKENS FOR USER <SERVICE_USER>;
  SELECT TO_CHAR(CONVERT_TIMEZONE('Asia/Tokyo', MAX("expires_at")::TIMESTAMP_LTZ), 'YYYY-MM-DD')
    INTO :expiry
    FROM TABLE(RESULT_SCAN(LAST_QUERY_ID()))
   WHERE "name" = 'MASTER_TOOL_STG';
  RETURN expiry;
END;
$$;

-- (3) 工具的 role 只給執行權限
GRANT USAGE ON PROCEDURE STG_NSDWH.PUBLIC_HONSYATEST.MASTER_TOOL_KEY_EXPIRY() TO ROLE <ROLE>;

-- (4) 確認：應回傳 YYYY-MM-DD
USE ROLE <ROLE>;
CALL STG_NSDWH.PUBLIC_HONSYATEST.MASTER_TOOL_KEY_EXPIRY();
```

- (1) 的權限也能替該 user 新增、更換 PAT，所以只給管理者的 role，**不要給工具的 `<ROLE>`**。
- SYSADMIN 需要能在該 schema 建立 procedure。
- (4) 回傳空白時，請確認 PAT 名稱。
- 最後按工具的「接続テスト」，應顯示「OK アクセスキーの有効期限の自動取得」。

## 5. 排除問題

- 使用者只會看到番號。詳細訊息在該使用者檔案的「設定」B4（執行 `AdminSheets` 後可見）。
- 途中當機留下的作業表：

  ```sql
  SHOW TABLES LIKE 'TMP_OP2ON12%' IN SCHEMA STG_NSDWH.PUBLIC_HONSYATEST;
  -- 確認沒有人正在更新後 DROP
  ```

## 參考

- [Programmatic access tokens](https://docs.snowflake.com/en/user-guide/programmatic-access-tokens)
- [ALTER USER … ADD PROGRAMMATIC ACCESS TOKEN](https://docs.snowflake.com/en/sql-reference/sql/alter-user-add-programmatic-access-token)
- [SHOW USER PROGRAMMATIC ACCESS TOKENS](https://docs.snowflake.com/en/sql-reference/sql/show-user-programmatic-access-tokens)
- [Owner's rights stored procedure 的限制](https://docs.snowflake.com/en/developer-guide/stored-procedure/stored-procedures-rights)
- [SQL API：多個陳述式](https://docs.snowflake.com/en/developer-guide/sql-api/submitting-multiple-statements)
