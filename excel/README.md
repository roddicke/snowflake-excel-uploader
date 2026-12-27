# Excel 版 マスタメンテナンスツール

Streamlit 版因公司政策無法使用時的替代版本。形式為含 VBA 巨集的活頁簿（`.xlsm`），透過 **Snowflake SQL API（HTTPS）** 直接更新 5 張表。**不需要 ODBC 驅動程式**，也不使用 internal stage。

| 文件 | 對象 |
|---|---|
| [docs/user_guide.md](docs/user_guide.md) | 使用工具的維護人員（日文，不含權限內容） |
| [docs/admin_setup.md](docs/admin_setup.md) | 管理者：Snowflake 的 role、PAT、配布前設定 |
| 本文件 | 修改工具的人 |

## 使用者看到的內容

- 工作表只有「マスタ更新」「プレビュー」「更新履歴」。「設定」「列定義」「メッセージ」為隱藏狀態，右鍵選單的「再表示」也不會列出。管理者按 Alt+F8 執行 `AdminSheets` 可切換顯示。這是為了畫面單純，不是安全機制。
- PAT 在畫面上稱為「アクセスキー」。出錯時只顯示簡單說明和番號，詳細訊息寫在「設定」的 B4。

## アクセスキー（PAT）的保存位置

第一次使用時，工具會請使用者選擇管理者給的 `.txt`，之後保存在該使用者的電腦：

```
%LOCALAPPDATA%\MasterMaintenanceTool\stg.key
%LOCALAPPDATA%\MasterMaintenanceTool\prd.key
```

- 不會寫入 `.xlsm`、repo、訊息或 log。檔案是未加密的純文字，只靠 Windows 使用者資料夾的權限保護。
- 更換時按「アクセスキー登録」；要移除就刪除上述檔案。
- 只會傳送到 `*.snowflakecomputing.com`（或 `.cn`），其他 SERVER 設定會被拒絕。

## 更新的流程

1. 重新讀取並檢查檔案，顯示確認視窗
2. 建立作業表 `TMP_<マスタ>_<日時>_<亂數>`（TRANSIENT），每 500 列以內分批 INSERT
3. 用**一次請求**執行 `BEGIN → DELETE → INSERT ... SELECT → 件數確認 → 寫 log → COMMIT`
4. 刪除作業表

SQL API 每次請求都是不同的 session，所以不能用暫存表，transaction 也必須放在同一次請求。第 3 步在 COMMIT 前失敗時，原資料不變。如果送出後斷線而收不到結果，工具會查更新ログ判斷是否已經 COMMIT；仍無法判斷時，會請使用者確認「更新履歴」。

PC 在途中當機時，作業表可能會留下來，處理方式見 [docs/admin_setup.md](docs/admin_setup.md)。

更新ログ的 `EMP_USER_ID` 記錄 Windows 使用者名稱（Streamlit 版是 `USERS.COMMENT`），因為 PAT 由 team 共用。

## 與 Streamlit 版不同的檢查

- 旗標、區分欄位的全形數字（例如「１」）會視為錯誤
- 儲存格是 `#N/A` 等錯誤值時會視為錯誤（Streamlit 版當成空白）

## 修改

- 欄位、位數、必須：「列定義」工作表。訊息文字：「メッセージ」工作表。都不需要改 VBA
- VBA 沒有設定密碼，可以按 Alt+F11 直接修改
- 從原始碼重新產生：`pip install xlsxwriter && python excel/build.py`（欄位定義取自 `config.py`，輸出到 `excel/dist/`）

| 模組 | 內容 |
|---|---|
| `modUI` | 按鈕的處理 |
| `modDb` | 置換更新、log |
| `modApi` / `modJson` | SQL API 呼叫、JSON |
| `modAccessKey` | PAT 的登録與讀取 |
| `modPlatform` / `modDialog` | HTTP 傳送、檔案選擇、訊息視窗（測試時替換） |
| `modValidation` / `modText` / `modConfig` | 檢查、文字處理、設定 |

## 測試

`pytest excel/tests` 會在 LibreOffice 上執行 VBA，和 `validation.py` 比較檢查結果，並用模擬的 HTTP 回應確認請求內容、失敗處理與 PAT 的處理。**實際的 Excel、HTTP 傳送（MSXML）、公司 proxy、Snowflake 都不在測試範圍**，需在公司電腦上以 stg 確認。
