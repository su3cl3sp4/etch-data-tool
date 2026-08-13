# Data Model

## 0.10 資料夾角色、儲存格值快照與 Recipe code 目錄

0.10 的主要輸入是共同根目錄下的 `Main/`、`Recipe/`、`Data/`；`Tool Model/`、`Log/` 與未分類資料夾為選用。資料夾角色是使用者提供的來源脈絡，不是格式驗證：不符合解析規則的 Excel 仍會建立檔案版本、工作表與儲存格值 raw snapshot。

跨檔目錄使用以下欄位與關聯表：

- `import_run_files`：記錄一次完整掃描當下實際存在的檔案與版本；重新配對只使用這個快照，避免已刪除或改名的舊檔繼續被當成目前資料。
- `source_files.folder_role`：依第一層資料夾保存 `main / recipe / data / tool_model / log / unclassified`；未知角色仍匯入。
- `workbook_versions`：以 `source_file_id + sha256` 判斷同一路徑的內容版本。SHA 不再全資料庫唯一，因此相同內容位於不同路徑時會建立不同來源版本。
- `sheets.snapshot_json`：保存整張工作表的匯入時矩陣，是不依賴解析成功的 primary raw layer；`profile_json` 只保存摘要。
- `standardized_runs`：Main 中每個找到的 Recipe code 建立一筆稀疏目錄 run；除 code、來源分頁、列與儲存格外，其餘欄位可為空。同一格有多個明確分隔 code 時拆成可分別搜尋的項目。
- `recipe_artifacts`：Recipe code 第一層來源索引；Recipe／Data 資料夾角色優先於區塊版面推測，單頁檔仍保留來源分頁與儲存格。角色不明時不強行加入 X/Y。
- `run_artifact_links`：Main run 與明細區塊的關聯，含比對方法、信心與 `confirmed / conflict` 狀態。
- `run_artifact_link_history`：每次完整掃描重建目前關係前，封存上一批關係狀態、理由與所屬匯入批次，供稽核。

Recipe code 有兩種鍵，目的必須分開：

- `recipe_code_key`：正式查詢與連結鍵。統一 Unicode 寬度、大小寫、空白與連字號字形，但保留 `- / _ .` 等可能有意義的符號；`A-1`、`A1`、`A_1` 不會被自動視為相同。
- `recipe_code_search_key`：候選搜尋鍵。另忽略空白、常見連字號、底線與句點，讓部分輸入或不同打字方式能找到候選，但不能直接建立關係。
- `recipe_code_fts`：SQLite 支援 FTS5 時建立的本機 trigram 候選索引，供三字元以上的中段片段搜尋；只回傳有上限的 code key，不參與正式連結。若執行環境缺少 FTS5，仍可在使用者按下搜尋後使用有上限的相容查詢。
- `recipe_code_index_state`：記錄 trigram 索引對應的完成匯入批次；舊資料庫缺少狀態或批次不一致時自動重建，避免沿用不完整或過期候選索引。

唯一精確候選才可確認。重複判斷依角色進行：一份 Recipe 加一份 Data 是正常組合；兩份 Recipe 或兩份 Data 才是同角色重複，必須全部顯示並要求人工確認。檔名與格內 code 衝突、或資料無法安全歸屬時也保持待確認，不會任選第一份。只有可安全歸屬的數值才可進入 X/Y。

人類查詢 API `suggest_recipe_codes()` 先用有硬上限的精確／搜尋 key 候選查詢；使用者選定完整 code 後，`lookup_recipe_code()` 才對 `recipe_artifacts.recipe_code_key` 與 `standardized_runs.recipe_code_key` 執行等值查詢。寬鬆候選不會寫入 `run_artifact_links`。Main 查詢結果提供目錄與實驗脈絡，不是 Recipe／Data 原始頁能否被保存的條件。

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

核心追溯鏈：`source_files(folder_role) → workbook_versions → sheets(snapshot_json) → detected_blocks → data_nodes → extracted_fields`。圖片 metadata 連至 sheet；validation issue 與 import run 相連。即使後半段解析沒有產生 block 或 field，前三層仍保存來源頁的儲存格值與定位資訊。

`sheets.snapshot_json` 保存整張工作表的匯入時計算值矩陣；`detected_blocks.data_json` 只在通用解析需要時保存辨識出的區塊矩陣。已明確放入 Main／Recipe／Data 等角色資料夾的頁面不再重複建立 full-sheet block，避免相同矩陣寫入兩次。搜尋預覽優先從不可變值快照重建 Excel 網格，不直接讀取可能已被修改的 Excel。快照不包含可還原的圖片本體、完整公式／Hyperlink、樣式或合併版面；這些仍以原始 Excel 為準。來源檔目前 Hash 與匯入版本不一致時，介面維持舊快照並要求重新匯入；新內容會建立下一個 `version_number`，舊版不覆蓋。

`data_nodes` 提供人類可理解的階層：一般表格是 `block → source_row`；辨識到 Step 欄位時是 `block → recipe_step`。步驟節點保存標籤、來源列、父節點與 sequence，完整參數及文字仍放在 long-format `extracted_fields`，避免因不同 Recipe 欄位不一致而遺失。

`extracted_fields.field_role` 分為 `dimension / measure / note / unknown`。Instruction 或備註等長文字以 SQLite `TEXT` 原樣保存，包括換行；數字欄另保留可分析型態。若應為數字卻收到文字，原始文字仍保留，資料品質提示不會拒絕整份活頁簿或擅自改值。

資料庫另預留 `experiments / recipes / recipe_steps / measurements / comments`。目前以通用 `data_nodes` 承接已辨識步驟，避免在無法可靠連結 Experiment ID 或 Recipe ID 時強行建立錯誤外鍵；因此專用表仍可能為空。彈性內容以 JSON 保存，穩定鍵以關聯欄位保存，未來可在內部識別碼確認後移植至專用表或 PostgreSQL。
