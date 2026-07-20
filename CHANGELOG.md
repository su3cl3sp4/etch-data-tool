# Changelog

## 0.2.0 — 2026-07-21

- 修正前導空白表頭被誤判為多層標題的問題。
- 支援同一來源列的多變數 pivot 與全文關聯搜尋。
- 搜尋 N2、H2 或其他文字時，同時取回該列的數值與分類欄位。
- 新增本機 Streamlit 資料總覽、搜尋、散佈圖與趨勢圖。
- 新增 review CSV 匯出、人工確認與交易式回寫。
- 回寫前驗證檔案 Hash、版本、工作表、Block、座標、原始欄名與原始值。
- 新增 `field_edit_history`，保留修改前後內容、確認者與備註。
- 新增複雜 bilingual 結構與 review round-trip 自動測試。

## 0.1.0 — 2026-07-17

- 初始 synthetic-first Excel ETL。
- 工作表 profiling、多區塊偵測、欄位擷取與圖片 metadata。
- SQLite 增量匯入、報告與通用 TCAD 前處理輸出。

