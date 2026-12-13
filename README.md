# Snowflake Excel Uploader

用 **Streamlit in Snowflake** 取代原本有密碼保護的 Excel VBA 上傳工具。

## 目標

原本的流程：在 Excel 裡用下拉選單選擇 5 個 Excel 檔其中之一，上傳到 Snowflake internal stage，再更新對應的 5 張資料表。

新的做法：

1. 使用者在 Streamlit 畫面用下拉選單選擇要更新的資料類型（5 選 1）。
2. 上傳對應的 Excel 檔（`st.file_uploader`）。
3. 用 `pandas` + `openpyxl` 讀取檔案，預覽資料並檢查欄位。
4. 透過 Snowpark `session.write_pandas()` 直接寫入對應的 Snowflake 資料表（不經過 internal stage）。

## 待確認

- [ ] 5 個 Excel 檔與 5 張資料表的對應關係
- [ ] 每張表是整批覆蓋（overwrite）還是新增（append）
- [ ] 各檔案的欄位與範例資料

## 技術

- Streamlit in Snowflake
- Snowpark for Python
- pandas、openpyxl
