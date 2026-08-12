# 標準化 Recipe 活頁簿、搜尋與 X/Y 匯出

本文件定義「同一機台下，比較多個 Recipe 與 TEM Critical Dimension（CD）結果」的最小可用格式。資料可以集中在一份活頁簿，也可以由 Main 索引檔連到多份以 code 命名的單頁明細檔；來源 Excel 保持不改寫，所有結果都可回到真正的來源活頁簿、工作表與儲存格查核。跨檔配對細節見 [`CROSS_FILE_LINKING_MODEL.md`](CROSS_FILE_LINKING_MODEL.md)。

0.9.0 的主要目標是讓工程師不需要理解資料庫操作，也能完成三件事：

- 用 Recipe code、實驗編號、Lot、Wafer、站點或機台資訊找到歷史 run。
- 先看 `main`，再點選已連結的 `tool model`、`tool RCP`、`log`、`data` 查核詳細內容與原始 Excel。
- 選取 run、Recipe 數值參數 X 與 TEM／量測結果 Y，匯出給公司內部分析或機器學習軟體。

它不是用來證明某一個參數「造成」CD 改變。尤其在前段存在大量未觀測站點、且每個 Recipe 樣本很少時，系統只能呈現觀察到的差異、關聯與資料不足處。

## 五種邏輯資料角色

`main`、`tool model`、`tool RCP`、`log`、`data` 是資料角色，不是強制要求同一本 Excel 一定要有五個分頁。支援兩種配置：

- **合併式**：五種角色位於同一活頁簿的不同分頁。
- **索引與明細分離式**：Main 索引檔包含多筆 run/code，其他角色位於以 code 命名的單頁 Excel。

非標準 Excel 也會匯入原始快照並提供保底搜尋，但在建立確認關係前不屬於任何 Main run，也不能作為 X/Y。

### 1. `main`：多筆實驗的索引

一列代表一個可比較的實驗執行（run），一份 Main 索引檔可包含多列及多個不同 code。建議欄位如下：

| 類別 | 建議欄位 | 用途 |
| --- | --- | --- |
| 必要識別 | `experiment/run ID`、`RCP code`、`tool ID`、`chamber` | 把 Recipe、log、TEM 資料連到同一次執行。 |
| 產品／樣品脈絡 | `lot ID`、`wafer ID`、`part ID`、`TV#` | 篩選與追溯；不是預設的數值分析變數。 |
| 站點脈絡 | `node`、`stage`、`layer`、`ope_no` | 縮小比較範圍，避免把不相近站點直接混在一起。 |
| Recipe 脈絡 | `purpose of RCP`、`POR(start)`、`POR(end)` | 記錄比較目的與 POR 範圍。 |
| 機台脈絡 | `tool brand`、`tool model`、`tool version` | 限制同機台比較，並辨識硬體世代差異。 |
| 時間與來源 | `process start time`、`process end time`、`tool RCP link`、`log link`、`data link` | 查核來源與追蹤資料完整性。 |

若同一 run 的 Recipe、log 與 data 使用不同 code，應放在各角色自己的欄位；同一參照儲存格建議只填一個 code。目前同一格以逗號、分號、直線或換行明確分隔時，會拆成共享同一 Main 來源列的多個目錄項目；斜線及其他符號不會被擅自當成分隔規則。

目前範例已有多數索引欄位，但建議在公司正式空白格式中**明確新增 `experiment/run ID` 與 `tool version`**。沒有這兩個欄位時仍可匯入並發出提醒，但跨角色對應只能降級為候選關係，不能把它當成可靠連結。

`link` 欄位可以指向同一本活頁簿的工作表與儲存格，也可以指向公司核准位置的外部紀錄。若明細拆成獨立檔案，檔名 code 可作為配對證據。資料庫仍會保存 Main 與每份明細各自的路徑、版本、工作表與儲存格；介面中的「開啟 Excel」會回到實際擁有該值的來源。

### 2. `tool model`：機台能力與合理範圍

一個 model/version 欄代表一種可辨識的機台配置；第一列可放 model 名稱，第二列放 version，後續列放能力或範圍，例如 RF power、gas flow、ESC、pulsing mode。

- 對有明確上下限的欄位，建議使用可解析的範圍，例如 `0–500 W`、`5–100 sccm`，並盡量拆為 `min`、`max`、`unit`。
- 對模式或選項（例如 pulsing mode），保留文字，不強迫轉成數值。
- 合理範圍用於提示超出能力的設定與解釋參數差異的尺度；它不會自動修正或拒絕任何原始資料。

### 3. `tool RCP`：逐 step 的 Recipe 設定

第一列保存 `recipe ID`，第二列為欄名，其後一列一個 step。它可以是合併式活頁簿的 `tool RCP` 分頁，也可以是以相同 Recipe code 命名的單頁檔。每個 step 的壓力、RF、時間、gas flow、溫度、模式與文字說明都要保留；空白格保留在不可變的工作表快照中，但不建立 observation value row，也不以猜測補值。

為了比較不同廠商的名稱，欄名會先保留原文，再依公司內部的設定檔對應標準名稱。例如 `press`、`Pressure`、`Chamber Press` 可以候選對應為 `chamber_pressure`。只有明確字典規則或人工確認的對應才會當成已確認；相似字串僅提供建議。

建議欄名包含單位，例如 `press (mTorr)`、`RF 2M Hz (W)`、`N2 (sccm)`。若未提供單位，系統保留數值與原欄名，並標示待確認，而不是自行猜單位。

### 4. `log`：執行期間的時序訊號

以 run/chamber 作為表頭脈絡、`t0...tn` 作為時間點，列出 reflective power、coefficient、OES intensity、pressure、temperature、ESC bias voltage 等訊號。每個值保存為：訊號名稱、時間點、原始值、可解析數值、單位、來源儲存格。

`log` 適合做同 Recipe 的 run-to-run 一致性檢查，或在已確認的 run ID 下輔助解釋 TEM 差異。若 log 沒有可靠 run ID，不應自動宣稱它屬於某一筆 TEM 結果。

### 5. `data`：TEM／量測結果

每一欄代表一個樣品或量測切點；第一列是 sample ID，前幾列可放 `TRM`、`TRM RCP`、`Note`、`site`、`dist`、`POV`、`image no.` 等量測脈絡。之後每一列是一個量測指標，例如厚度、Top CD、Bottom CD、角度或其他 TEM 指標。

重複出現的同名指標不可覆蓋：資料庫會保留 `metric name + replicate index + sample ID`。圖片本身可保留原始檔案或公司內部連結；資料庫至少保存影像／量測的原始位置與相關 sample ID。

## 跨檔關係狀態

Main 與明細的關係必須顯示為以下狀態之一：

| 狀態 | 判斷 | 分析政策 |
| --- | --- | --- |
| 已連結 | 關係唯一且規則明確，例如 code 與角色候選只有一個可靠對應。 | 可以供明細顯示及 X/Y。 |
| 待確認 | 有候選，但存在多個可能檔案、角色不明或證據不足。 | 保留候選，但不可默認加入 X/Y。 |
| 未找到 | Main 有 code，但目前沒有可用候選。 | Main 仍可搜尋；缺少的明細保持空白。 |
| 其他可搜尋資料 | 檔案已匯入，但未證明屬於任何 Main run。 | 只供保底搜尋與來源查核。 |

目前「待確認」是安全狀態，而不是已完成的人工核准工作流。若來源 code 或檔名有誤，使用者可修正後重新匯入；接受／拒絕候選的專用介面屬於後續功能。

## 資料粒度與追溯

標準化資料以長表保存，核心粒度如下：

```text
Main workbook version → main run → code → link decision
                                      ↓
detail workbook version → sheet / block / cell → recipe step / log point / TEM sample
                                              → parameter or measurement
```

每一筆參數或 TEM 值應保留：

- Main 與明細各自的原始活頁簿相對路徑、檔案 Hash、匯入版本。
- 工作表名稱、列號、欄號與儲存格座標。
- 原始欄名、原始值、原始單位。
- 標準欄名、標準單位、對應方法、信心與是否需要人工確認。
- code 原文、正規化 code、關係狀態、配對方法與判斷理由。

這讓使用者可以在查詢結果中直接開啟 Excel，看見原本的網格脈絡，而不是只看被轉置後的清單。Hash、內部資料庫 ID、版本鍵與信心欄位只供系統追溯，不顯示在工程師的主要介面或分析寬表。

## 簡化主介面與查詢方式

主介面只有三個頁面：

1. **搜尋實驗**：搜尋標準模板 `main`，勾選要分析的 run，並查看五種相關資料；非標準檔案可用保底搜尋查原始位置。
2. **選取與匯出**：檢查已選 run、指定 X 與 Y、預覽一 run 一列的資料，再下載 ZIP。
3. **匯入資料**：輸入資料夾路徑並匯入；相同內容會跳過，Excel 內容變更後會建立新版。

「搜尋實驗」可以比對 `main` 中工程師看得懂的欄位，包括 Recipe code、Experiment ID、Lot、Wafer、Part、node、stage、layer、ope_no、tool brand／model／version、tool ID 與 chamber。結果不顯示 Hash 或內部 ID；內部 run ID 只用來維持勾選狀態。

選定一筆 run 後，畫面先依標準 `main` 欄位順序顯示摘要，再提供五種可點選資料：

- `main`：實驗、站點、Recipe、機台與時間索引。
- `tool model`：該機台型號／版本的能力與合理範圍。
- `tool RCP`：逐 step 的 Recipe 參數與文字設定。
- `log`：執行期間的時序訊號。
- `data`：TEM／量測樣品、指標與原始點。

每種資料顯示的是資料庫中的匯入快照，來源可能是另一份 Excel。若該來源 Excel 未變更，可按按鈕直接開啟到對應工作表與儲存格；若來源被修改或遺失，按鈕會停用，避免把新版 Excel 誤當成資料庫舊版的佐證。

非標準資料的保底搜尋會顯示檔案、分頁與儲存格，但不會把命中結果呈現成已連結的 Main 明細。這項界線可避免單純因為兩份檔案都出現相同文字就建立錯誤關係。

需要比較多個 Recipe 時，在搜尋結果勾選所需 run，再把它們一起帶到「選取與匯出」。為避免把不同硬體或站點條件混為一談，工程師仍應先用 `tool brand + tool model + tool version + tool ID + chamber` 及站點欄位縮小範圍。

## 小樣本與上游未觀測條件

此情境常見每個 Recipe 只有少量資料，且前段有大量未觀測站點。因此比較結果要採以下分級：

| 資料量 | 可提供結果 | 不可宣稱 |
| --- | --- | --- |
| 每 Recipe 少於 3 筆 | 原始點、非數字警告、描述統計與 Recipe 設定差異 | 趨勢穩定、顯著性或因果。 |
| 每 Recipe 3–4 筆 | 探索性相關排序與方向提示 | 參數造成結果改變。 |
| 每 Recipe 5 筆以上 | 較穩定的描述統計與探索性模型候選輸入 | 已排除上游／樣品／量測等混雜因素。 |

匯出的資料適合用來找探索性候選變數。後續分析仍應顯示有效 run 數、資料覆蓋率與觀察範圍；用途是幫工程師決定下一個 DOE 或人工查核方向，不是直接替代實驗設計與製程判斷。

## X 與 Y 的選取規則

### X：Recipe 數值參數

X 只列出已和 run 確認連結的 `tool RCP` 中，可以解析為數字的參數。每個 X 的唯一身分為：

```text
step index／step name + normalized parameter name + unit
```

因此 Step 1 的 Pressure 與 Step 3 的 Pressure 不會被誤當成同一個欄位，`W` 與 `kW` 也不會在未確認安全轉換前混在一起。若同一 run 內同一 X 身分重複出現且數值相同，寬表只保留一次；若重複值互相衝突，寬表保持空白並警告。每個原始列仍保存在長表。

### Y：TEM／量測數值

Y 只列出已和 run 確認連結的 `data` 中，可以解析為數字的量測指標，身分為標準量測名稱與單位。TEM 常在同一 run 中有多個 sample、site 或 replicate，因此機器學習寬表必須先在 run 內聚合，不能把每個 TEM 點假裝成獨立實驗。

預設聚合方式為中位數，另可由使用者選擇平均值、最小值或最大值。選擇任何方式都不會刪除或覆寫原始點。

## 給內部分析軟體的 ZIP

「選取與匯出」一次下載 `selected_experiment_xy_package.zip`，內容如下：

| 檔案 | 用途 |
| --- | --- |
| `ml_xy_wide.csv` | 每個獨立 run 一列；`META__` 為識別資訊、`X__` 為 Recipe 輸入、`Y__` 為 run 內聚合後的量測輸出。 |
| `selected_raw_long.csv` | 所有被選 X/Y 的原始列，保留原始值、可解析數值、單位、sample／replicate、來源檔案、分頁與儲存格。 |
| `variable_dictionary.csv` | 每個匯出欄位的 X/Y 身分、標準名稱、原始名稱範例、step、單位、run 覆蓋率、聚合方式與來源區段。 |
| `README.txt` | 說明檔案角色、Y 聚合方式、缺值政策與非因果限制。 |

`ml_xy_wide.csv` 不做缺值填補；沒有資料的位置維持空白。工程師應先檢查 `variable_dictionary.csv` 的單位與覆蓋率，必要時再使用 `selected_raw_long.csv` 回到 Excel 核對。主要匯出不包含 Hash、內部資料庫 ID 或其他只供系統運作的欄位。

這個 ZIP 是可追溯的分析輸入，不是已清理完成的建模承諾。文字誤填在數值欄時，原始文字仍會留在資料庫與長表脈絡中；系統不猜測修正、不偷偷轉值，也不補缺失資料。

## 更正資料

五種標準角色都以各自的來源 Excel 為正式來源。請從「搜尋實驗」開啟對應的來源活頁簿或原始儲存格，在 Excel 完成更正並儲存，再回到「匯入資料」重新匯入。Main 與明細檔分別建立新版本；舊版來源與解析快照仍保留，而目前有效的跨檔關係會按最新完整掃描重建。在重新匯入前，畫面仍顯示資料庫舊版並警告來源不同步。

主要介面不提供另一套資料庫內直接改值功能，避免工程師同時維護 Excel 與資料庫兩份互相矛盾的內容。

## 導入前檢查清單

1. 確認 `main` 每列都有唯一且穩定的 `experiment/run ID`。
2. 確認每台機台的 `tool model` 與 `tool version` 可唯一辨識。
3. 確認 `tool RCP` 的 Recipe ID 與 `main.RCP code` 使用相同或可對照的規則。
4. 確認 `data` 的 sample ID 能連回 run、wafer 或可追溯的量測紀錄。
5. 若使用拆分格式，確認明細檔名的 code 唯一、沒有重複候選，且資料角色可辨識。
6. 檢查「待確認」、「未找到」及「其他可搜尋資料」；不可把它們當成已確認的 X/Y。
7. 在公司內部維護同義欄位、單位與分類設定檔；不把真實名稱帶出公司環境。
8. 先以少量已核准的活頁簿做掃描、配對檢查與匯入，再擴大批次。
