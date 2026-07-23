# Multidimensional Analysis and Review

分析 grain 是 `file hash + version + sheet + block + source row`。全文搜尋結果以工作表分組；主要關鍵字與「同分頁相關字」可以位於同一工作表的不同資料列。介面只把真正命中的欄位列為結果，再用匯入時保存在資料庫的區塊矩陣重建同分頁快照。

資料庫保留 long format；介面只在查詢時 pivot 成 wide format，避免不同實驗欄位不完整時遺失資料。關係頁先選 X，再依同一 `data_node` 的真實數值交集產生 Y 選項；圖表只使用 X、Y 都可轉成數值的完整列。

一般人工更新直接在介面勾選資料列並修改標準名稱、標準值或單位；寫入前以畫面載入時的標準值做樂觀並行檢查，再以交易更新並寫入 `field_edit_history`。CSV round-trip 僅保留為大量離線校正的進階選項。原始欄位和值永遠保留。

目前的全文搜尋可找任意氣體或字串，不把 N2/H2 寫死。若複合 Recipe 字串日後需要拆成 gas、time、step，應在公司內先定義 grammar 與可接受格式，再加入 config-driven parser。

英文與數字查詢採詞彙邊界，例如 `amber` 不會命中 `chamber_pressure`；中文查詢維持包含比對。Recipe 步驟的長文字命中後，以 `recipe_step` 為單位取回同列欄位，介面可再讀取同一 block 的完整步驟順序。

查詢預設只使用每份 `source_file` 最大的 `version_number`。舊版本仍保留在資料庫供稽核，但不會與最新資料混在一般搜尋或關係圖中。
