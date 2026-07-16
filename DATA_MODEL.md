# Data Model

核心追溯鏈：`source_files → workbook_versions → sheets → detected_blocks → extracted_fields`。圖片連至 sheet；validation issue 與 import run 相連。

資料庫另預留 `experiments / recipes / recipe_steps / measurements / comments`。第一版不在無法可靠辨識 record boundary 時強行建立這些實體，因此它們可能為空。彈性內容以 JSON 保存，穩定鍵以關聯欄位保存，未來可移植至 PostgreSQL。

