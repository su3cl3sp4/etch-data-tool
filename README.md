# Etch Data Tool — Synthetic-first Offline Excel ETL

本機離線工具，用來匯入、搜尋與匯出研發 Excel。0.10 採用「資料夾角色＋Recipe code 目錄」：工程師把一頁式 Main、Recipe 與 Data Excel 分別放入資料夾，系統先保存匯入當下的工作表儲存格值快照與來源位置，再做可追溯的 code 探索。Excel 格式不是匯入門檻；解析不出的頁面與文字誤填值仍會保留，但系統不宣稱每種版面都能自動理解。公式、圖片、合併版面與樣式仍以未被程式修改的原始 Excel 為準。專案不含真實公司資料，內附資料全部標示為 `SYNTHETIC TEST DATA — NOT REAL PROCESS DATA`。FTV、VB 等文字僅用於測試可設定分類器，不代表任何真實欄位或參數。

目前版本為 `0.10.0`。一般工程師先閱讀 [`docs/SIMPLIFIED_ENGINEER_WORKFLOW.md`](docs/SIMPLIFIED_ENGINEER_WORKFLOW.md)；既有標準格式與分析限制請閱讀 [`docs/STANDARDIZED_RECIPE_ANALYSIS.md`](docs/STANDARDIZED_RECIPE_ANALYSIS.md)；資料夾角色、候選搜尋與跨檔連結規則請閱讀 [`docs/CROSS_FILE_LINKING_MODEL.md`](docs/CROSS_FILE_LINKING_MODEL.md)。

## 0.10 Main／Recipe／Data 資料夾工作流

0.10.0 的主介面保留三個日常頁面：

- **搜尋實驗**：輸入完整或部分 Recipe code，從有限候選選定 code，再查看 Main 目錄及同 code 的 Recipe／Data 原始頁面。
- **選取與匯出**：勾選實驗，再指定數值 Recipe 參數為 X、TEM／量測結果為 Y。
- **匯入資料**：選擇共同根目錄，匯入 `Main/`、`Recipe/`、`Data/` 與選用資料夾；同一路徑且內容未變的檔案會跳過。

建議的公司內資料夾如下；`Tool Model/`、`Log/` 與其他資料夾都是選用，缺少它們不會阻止匯入：

```text
internal_input/
├─ Main/          一頁式實驗目錄；每份 Excel 的欄列格式可以不同
├─ Recipe/        一個 code 一份一頁式 Excel，建議檔名為 <Recipe code>.xlsx
├─ Data/          一個 code 一份一頁式 Excel，建議檔名為 <Recipe code>.xlsx
├─ Tool Model/    選用
├─ Log/           選用
└─ Other/         仍會匯入並可搜尋，但不會被強行分類
```

Main 資料夾中的活頁簿不要求固定分頁名稱、固定表頭列或完整欄位。系統會嘗試從表格欄、水平 `Recipe Code | 值`、同格 `Recipe Code: 值` 及明確的多 code 儲存格建立稀疏目錄；找不到 code 時仍保存整張工作表並提出警告。Recipe／Data 以資料夾角色和 code 檔名建立來源頁，內部 Recipe step、TEM 表格或長文字可以維持原樣，不必先整併成統一寬表。

目前直接掃描 `.xlsx` 與 `.xlsm`。舊 `.xls` 或獨立 `.csv` 請先在公司核准工具中另存為 `.xlsx`；介面不會假裝已匯入目前未支援的副檔名。

候選搜尋忽略英文字母大小寫、空白與常見連字號／底線／句點差異，並支援部分 code，例如 `FX ALPHA` 或 `fxalpha` 可列出 `FX-ALPHA-01` 候選。這只是方便工程師找到候選；使用者選定完整 code 後，Main、Recipe 與 Data 的正式連結仍採保守精確鍵，不會用模糊相似度自動配對。`RCP-1` 不會被當成 `RCP-10`。同一 code 若有兩份同角色 Recipe 或 Data，全部保留並要求人工確認；一份 Recipe 加一份 Data 則是正常的兩種來源角色。

搜尋結果顯示 Main 目錄列及同 code 的 Recipe／Data 原始頁面。Hash、資料庫 ID、版本鍵與其他技術欄位不會出現在主要介面。沒有 Main 仍能依 Recipe／Data 檔名查詢、預覽及開啟來源；只有可安全歸屬到 run 的數值才會進入 X/Y，避免把重複 code 的資料錯接到同一實驗。

每張工作表另存完整的儲存格值矩陣 `snapshot_json`，因此標題、孤立儲存格、無法分類的區域及文字錯值不會只因解析失敗而消失。此快照不是原始活頁簿的二進位封存，不含可還原的圖片本體、樣式或完整公式／連結資訊；這些內容仍從原始 Excel 查看。內容相同但位於不同路徑的檔案仍視為不同來源保存；只有「同一路徑＋同一內容」才屬於未變更版本。來源 Excel 永遠不會被程式改寫。

X 的身分是 `Recipe step + 標準參數名稱 + 單位`，避免不同步驟或不同單位被誤合併。Y 是 `data` 分頁中的 TEM／量測數值；同一 run 有多個量測點時，寬表預設取中位數，但原始點完整保留。系統不補缺值，也不把觀察到的關聯解讀成因果。

要先驗證新的資料夾流程，可直接使用專案內完全虛構的 `demo_input/`：

```powershell
python -m etch_data_tool import .\demo_input --database .\data\demo_folder_workflow.db
python -m streamlit run src\etch_data_tool\app.py --server.address 127.0.0.1
```

在介面輸入 `DEMO`、`demorcp` 或 `RCP-01`，即可看到 Main 目錄與同 code 的 Recipe／Data 儲存格值預覽。

範例資料完全虛構，可用以下指令產生 9 份同機台、多 Recipe 的五分頁測試檔：

```powershell
python -m etch_data_tool generate-samples --output .\sample_data
python -m etch_data_tool import .\sample_data --database .\data\etch_data.db --output .\output\import
python -m streamlit run src\etch_data_tool\app.py --server.address 127.0.0.1
```

## Windows PowerShell 安裝

```powershell
cd experiment_data_tool
py -3.11 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -e ".[dev]"
```

## 開發者驗證指令

```powershell
python -m etch_data_tool generate-samples --output .\sample_data
python -m pytest
python -m ruff check src\etch_data_tool tests_v2
python -m mypy --no-site-packages src\etch_data_tool
python -m etch_data_tool inspect .\sample_data --output .\output\inspect
python -m etch_data_tool import .\sample_data --database .\data\etch_data.db --output .\output\import
python -m etch_data_tool report --database .\data\etch_data.db
python -m etch_data_tool export-tcad .\sample_data --output .\output\tcad
python -m streamlit run src\etch_data_tool\app.py --server.address 127.0.0.1
```

## 搜尋、來源連結與版本同步

「搜尋實驗」只有一個主要輸入框與一個搜尋按鈕。輸入完整或部分 Recipe code 後，系統會回傳有上限的候選，不會把數百萬筆 code 全部載入下拉選單，也不會在每次鍵盤輸入時重跑查詢。候選搜尋可容忍大小寫、空白與常見分隔符差異；三字元以上的中段片段會使用可用時的本機 trigram 索引。選定候選後才使用保守精確鍵取得 Main、Recipe 與 Data，搜尋寬鬆度不會轉變成模糊自動連結。若完全不知道 code，可使用一般關鍵字搜尋檔名、分頁或原始內容。

選定 code 後，畫面先顯示 Main 中找到的實驗目錄列，再依 `Recipe`、`Data`、`Tool Model`、`Log` 或其他角色列出實際來源。每筆資料都可查看資料庫中的工作表儲存格值快照；在 Windows 上按「在原始 Excel 開啟這個位置」可回到真正擁有完整圖片、公式與版面的活頁簿、工作表及儲存格。Main 與 Recipe／Data 不必具有相同格式，也不必位於同一活頁簿。

非標準檔案仍可使用保底搜尋查看原始位置，但命中只表示「這份檔案含有關鍵字」，不表示它已和某個 Main run 建立關係，也不會直接成為 X/Y。系統會保存無法解析的版面，不保證自動辨識其中每個欄位或實驗語意。

畫面固定讀取資料庫中的匯入版本，不會偷偷改讀磁碟上較新的 Excel。來源 Excel 被修改後，系統會提示不同步並停用來源開啟按鈕；回到「匯入資料」重新匯入後，搜尋與預覽才會切換到新版本。

## 多步驟 Recipe 與長文字

像食譜一樣「一列一個 Step」的工作表可以直接匯入。系統把每列保存成 `recipe_step` 節點：

- Step、Recipe ID、氣體名稱等作為分類與識別資訊。
- 時間、壓力、流量等真正數值仍是 `measure`，可以進入 X／Y 關係分析。
- Instruction、Procedure、Expected Observation、備註等長文字是 `note`，完整保留換行，不切短、不自行摘要。
- 搜尋長文字中的詞彙時，先顯示命中的步驟卡；需要上下文時，再展開同一區塊的全部步驟。
- 每張卡仍保留原始檔案、工作表、列號與儲存格，可以回到 Excel 核對。

若多個 Step 全部塞在同一個儲存格，系統會先把整格安全保存為一段 note，不會擅自切割。要拆成多個步驟，需先在公司內確認固定分隔規則，例如 `Step 1:`、`Step 2:`，再加入可設定解析器。

標準角色資料的更正方式是：從查詢畫面開啟真正的來源 Excel、在原始位置修正並儲存，再到「匯入資料」重新匯入。Main 與各明細檔會各自建立新版並保留舊版追溯，不在主要介面中另外維護一套容易與 Excel 不同步的數值。

清除測試輸出：

```powershell
Remove-Item -Recurse -Force .\output\* -ErrorAction SilentlyContinue
Remove-Item -Recurse -Force .\sample_data\*.xlsx -ErrorAction SilentlyContinue
Remove-Item -Force .\data\*.db -ErrorAction SilentlyContinue
```

## 公司內正式導入

1. 在公司內部建立一個不納入 Git 的共同根目錄，例如 `internal_input`，並在其中建立 `Main`、`Recipe`、`Data`；需要時再建立 `Tool Model`、`Log` 或其他資料夾。
2. 先備份來源，把一頁式 Main 放入 `Main/`，把一個 code 一份的 Recipe／Data Excel 分別放入 `Recipe/`、`Data/`。Main 格式可以不同；Recipe／Data 建議直接以完整 code 命名。
3. 執行 `run_analysis.bat`，從「匯入資料」匯入該資料夾。
4. 到「搜尋實驗」用完整或部分 code 找候選，選定後抽查 Main 原始列、Recipe／Data 檔名、儲存格值預覽與來源位置；圖片及版面請開啟原始 Excel 核對。
5. 同一 code 若出現多份同角色檔案，先人工核對；不要因候選字串相似就讓它進入 X/Y。再勾選少量可安全歸屬的 run，核對 X/Y、單位、缺值與原始長表。
6. 只有同義欄位或單位規則需要調整時，才由維護者在公司內修改設定檔並重新匯入。
7. 不要把真實輸入、SQLite、分析 ZIP 或 output 提交到 Git。

### 從 0.9 升級到 0.10

既有資料庫會以相容遷移補上資料夾角色、工作表儲存格值快照與搜尋用 code key，並把舊版「全資料庫 Hash 唯一」調整為「同一來源路徑內版本唯一」。因此內容相同、但位於不同路徑的檔案不再互相排除。第一次啟動前仍建議備份 SQLite；接著以同一輸入根目錄重新匯入，讓舊來源取得快照與資料夾角色。既有資料庫會綁定原本的匯入根目錄；若要改成另一個共同上層，請建立新的 SQLite 資料庫再匯入，避免同名相對路徑被誤合併。若既有檔案沒有放在 `Main/Recipe/Data` 子資料夾，仍可沿用舊偵測，但新資料建議按 0.10 資料夾工作流整理。

程式不呼叫外部 API、不做 OCR、不分析 TEM 圖片內容，也不修改來源 Excel。圖片只保留工作表、數量、錨點、大小及格式。

## 給一般工程師的最短流程

1. 執行 `run_analysis.bat`。
2. 到「匯入資料」，貼上含 `Main/Recipe/Data` 的共同根目錄並按「更新資料庫」。
3. 到「搜尋實驗」，輸入完整或部分 Recipe code，從有上限的候選中選定完整 code。
4. 查看 Main 實驗目錄列及同 code 的 Recipe／Data 完整原始頁面；同角色有多份來源時先人工核對。
5. 到「選取與匯出」，選擇 X Recipe 參數與 Y TEM／量測結果。
6. 按「建立預覽與下載」，核對一 run 一列的資料與原始點，再下載 `selected_experiment_xy_package.zip` 交給公司內部分析軟體。
7. 發現資料錯誤時回到來源 Excel 修正，再重新匯入。

ZIP 內含 `ml_xy_wide.csv`、`selected_raw_long.csv`、`variable_dictionary.csv` 與 `README.txt`。`META__` 是識別欄位、`X__` 是 Recipe 輸入、`Y__` 是量測輸出；主要匯出不含 Hash 或內部資料庫 ID。

## 資料品質原則

來源值永遠先保留。若應為數字的欄位誤填文字，系統仍保存匯入時的文字值與來源位置，能明確判斷時才建立警告供日後確認；不拒絕整份檔案、不猜測修正、不竄改來源 Excel。格式或角色無法辨識、Main 沒找到 code、或無法建立關係的檔案也會保留儲存格值快照並可回到原始 Excel，而不是匯入失敗。

## 小團隊多人使用

`run_analysis.bat` 預設只允許本機連線。若要讓其他同事透過瀏覽器使用，請由公司 IT 核准一台固定服務主機、網路規則、身分驗證與備份方式，再部署 Streamlit 與 SQLite；不要讓多台電腦直接操作網路磁碟上的 SQLite 檔。SQLite 使用 WAL，查詢可與單一匯入交易並行；需要多台應用主機、頻繁同時寫入或更細權限時，應遷移 PostgreSQL。遠端使用者按「開啟 Excel」只會在服務主機開啟，因此應複製介面顯示的 UNC／核准共享路徑，在自己的電腦開啟。詳見 `docs/OPERATIONS.md`。
