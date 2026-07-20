# Multidimensional Analysis and Review

分析 grain 是 `file hash + version + sheet + block + source row`。全文搜尋先找出符合文字的來源列，再帶回同列全部欄位，因此搜尋 N2 後仍可取得同列壓力、時間、CD 或其他已映射數值。

資料庫保留 long format；介面只在查詢時 pivot 成 wide format，避免不同實驗欄位不完整時遺失資料。圖表只使用同一查詢結果中至少有兩筆可轉為數值的變數。

人工更新流程：export review CSV → 修改 proposed 欄位 → apply review → 驗證 immutable provenance → transaction update → field_edit_history audit。原始欄位和值永遠保留。

目前的全文搜尋可找任意氣體或字串，不把 N2/H2 寫死。若複合 Recipe 字串日後需要拆成 gas、time、step，應在公司內先定義 grammar 與可接受格式，再加入 config-driven parser。
