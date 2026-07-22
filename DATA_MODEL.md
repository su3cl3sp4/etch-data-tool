# Data Model

核心追溯鏈：`source_files → workbook_versions → sheets → detected_blocks → data_nodes → extracted_fields`。圖片連至 sheet；validation issue 與 import run 相連。

`data_nodes` 提供人類可理解的階層：一般表格是 `block → source_row`；辨識到 Step 欄位時是 `block → recipe_step`。步驟節點保存標籤、來源列、父節點與 sequence，完整參數及文字仍放在 long-format `extracted_fields`，避免因不同 Recipe 欄位不一致而遺失。

`extracted_fields.field_role` 分為 `dimension / measure / note / unknown`。Instruction 或備註等長文字以 SQLite `TEXT` 原樣保存，包括換行；數字欄另保留可分析型態。介面可以用同一節點同時呈現步驟說明、分類脈絡與數值參數。

資料庫另預留 `experiments / recipes / recipe_steps / measurements / comments`。目前以通用 `data_nodes` 承接已辨識步驟，避免在無法可靠連結 Experiment ID 或 Recipe ID 時強行建立錯誤外鍵；因此專用表仍可能為空。彈性內容以 JSON 保存，穩定鍵以關聯欄位保存，未來可在內部識別碼確認後移植至專用表或 PostgreSQL。
