# Data Model

## 0.8 標準格式領域表與 X/Y 匯出

標準格式會保留原有通用 raw/block 架構，另外建立可跨分頁分析的領域長表：

- `standardized_runs`：一列是一個獨立實驗 run，含 node/layer、lot/wafer、Recipe 與完整機台識別。
- `tool_model_capabilities`：機台 model/version 的參數能力或合理範圍。
- `standardized_recipe_steps`：Recipe 的有序步驟定義。
- `standardized_recipe_parameters`：一列是一個 `run + step + parameter` 的實際值。
- `standardized_measurements`：一列是一個 `run + TEM sample + metric + replicate` 的量測值。
- `standardized_log_signals`：log 訊號與規則定義；`standardized_log_values` 儲存非空時間點。
- `standardized_links`：main 中的連結及系統產生的來源工作表入口。

分析粒度必須由 `standardized_measurements → standardized_runs` 回到獨立 run；同一 run 內多個 TEM site/image 是原始量測點，不是多個獨立實驗。`step_name + normalized_parameter_name + unit` 才是一個可比較的 Recipe feature，不能把不同 step 的 pressure 合併。

工程師選取實驗後，匯出資料包採以下公開契約：

- `ml_xy_wide.csv`：每個獨立 run 一列；識別欄以 `META__`、Recipe 輸入以 `X__`、TEM／量測輸出以 `Y__` 開頭。
- X 的身分為 `step_index + step_name + normalized_parameter_name + unit`；同一 run 的相同重複值只保留一次，互相衝突的重複值在寬表留白並警告，原始列仍全部保留。
- Y 的身分為 `normalized_metric_name + unit`；同一 run 的多個 TEM 點預設取中位數，也可明確選擇平均、最小或最大值。
- `selected_raw_long.csv` 保留每個被選取的 X/Y 原始值、可解析數值、單位、來源檔案、分頁與儲存格。
- `variable_dictionary.csv` 說明每個匯出欄位的 X/Y 角色、名稱、step、單位、覆蓋率與聚合方法。

匯出不含 SHA、資料庫 ID、run key 或 input path；缺值保持空白，不自動補值。這些資料是後續分析輸入，不代表參數與結果具有因果關係。

核心追溯鏈：`source_files → workbook_versions → sheets → detected_blocks → data_nodes → extracted_fields`。圖片連至 sheet；validation issue 與 import run 相連。

`detected_blocks.data_json` 保存該版本匯入當下的區塊矩陣。搜尋預覽從這份不可變快照重建工作表網格，不直接讀取可能已被修改的 Excel。來源檔目前 Hash 與 `workbook_versions.sha256` 不一致時，介面維持舊快照並要求重新匯入；新內容會建立下一個 `version_number`，舊版不覆蓋。

`data_nodes` 提供人類可理解的階層：一般表格是 `block → source_row`；辨識到 Step 欄位時是 `block → recipe_step`。步驟節點保存標籤、來源列、父節點與 sequence，完整參數及文字仍放在 long-format `extracted_fields`，避免因不同 Recipe 欄位不一致而遺失。

`extracted_fields.field_role` 分為 `dimension / measure / note / unknown`。Instruction 或備註等長文字以 SQLite `TEXT` 原樣保存，包括換行；數字欄另保留可分析型態。介面可以用同一節點同時呈現步驟說明、分類脈絡與數值參數。

資料庫另預留 `experiments / recipes / recipe_steps / measurements / comments`。目前以通用 `data_nodes` 承接已辨識步驟，避免在無法可靠連結 Experiment ID 或 Recipe ID 時強行建立錯誤外鍵；因此專用表仍可能為空。彈性內容以 JSON 保存，穩定鍵以關聯欄位保存，未來可在內部識別碼確認後移植至專用表或 PostgreSQL。
