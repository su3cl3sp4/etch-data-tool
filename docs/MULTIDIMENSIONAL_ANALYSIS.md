# Multidimensional Analysis and Review

分析 grain 是 `file hash + version + sheet + block + source row`。全文搜尋先找出符合文字的來源列；介面只把真正命中的欄位列為結果，再以原 Excel 網格顯示同列脈絡。

資料庫保留 long format；介面只在查詢時 pivot 成 wide format，避免不同實驗欄位不完整時遺失資料。關係頁先選 X，再依同一 `data_node` 的真實數值交集產生 Y 選項；圖表只使用 X、Y 都可轉成數值的完整列。

人工更新流程：export review CSV → 修改 proposed 欄位 → apply review → 驗證 immutable provenance → transaction update → field_edit_history audit。原始欄位和值永遠保留。

目前的全文搜尋可找任意氣體或字串，不把 N2/H2 寫死。若複合 Recipe 字串日後需要拆成 gas、time、step，應在公司內先定義 grammar 與可接受格式，再加入 config-driven parser。

英文與數字查詢採詞彙邊界，例如 `amber` 不會命中 `chamber_pressure`；中文查詢維持包含比對。Recipe 步驟的長文字命中後，以 `recipe_step` 為單位取回同列欄位，介面可再讀取同一 block 的完整步驟順序。
