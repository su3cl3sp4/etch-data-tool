# Etch Data Tool — Synthetic-first Offline Excel ETL

本機離線工具，用來匯入、搜尋與匯出研發 Excel。第一層目錄是 `Recipe code`，不要求資料先符合標準格式，也不要求一定存在 Main。以 code 命名的單頁 Excel、未知版面及標準五角色活頁簿都能保留；`main`、`tool model`、`tool RCP`、`log`、`data` 只在能安全辨識時提供額外關係與 X/Y 分析。專案不含真實公司資料，內附資料全部標示為 `SYNTHETIC TEST DATA — NOT REAL PROCESS DATA`。FTV、VB 等文字僅用於測試可設定分類器，不代表任何真實欄位或參數。

目前版本為 `0.9.0`。一般工程師先閱讀 [`docs/SIMPLIFIED_ENGINEER_WORKFLOW.md`](docs/SIMPLIFIED_ENGINEER_WORKFLOW.md)；標準格式、欄位意義與分析限制請閱讀 [`docs/STANDARDIZED_RECIPE_ANALYSIS.md`](docs/STANDARDIZED_RECIPE_ANALYSIS.md)；跨檔配對與狀態定義請閱讀 [`docs/CROSS_FILE_LINKING_MODEL.md`](docs/CROSS_FILE_LINKING_MODEL.md)。

## 0.9 Recipe code 目錄與跨檔查詢

0.9.0 的主介面只保留三個頁面：

- **搜尋實驗**：輸入完整 Recipe code，以索引直接找到所有同 code 的來源檔與分頁；Main 若存在才補充實驗、站點與機台資訊。
- **選取與匯出**：勾選實驗，再指定數值 Recipe 參數為 X、TEM／量測結果為 Y。
- **匯入資料**：選擇包含 Main 索引、code 單頁明細及其他 Excel 的資料夾並匯入；內容未改變的檔案會自動跳過。

每份非 Main 工作表都可以用檔名 stem 建立 code 目錄項目，即使版面完全未知也仍可精確查詢及查看原始網格。完整 code 查詢使用索引等值比對，`RCP-1` 不會誤中 `RCP-10`；只記得開頭時可要求少量、有上限的前綴候選。Main 是可選的補充目錄；系統只把唯一且規則明確的候選標示為「已連結」，同 code 有多個來源或證據不足時保留全部並標示「待確認」。

搜尋結果先顯示 code 的所有來源檔與分頁，再於存在 Main 時顯示人類可讀的實驗補充資訊。Hash、資料庫 ID、版本鍵與其他技術欄位不會出現在主要介面。沒有 Main 仍能查詢、預覽及開啟來源；目前只有可唯一定位至 run 的「已連結」Recipe 與量測資料能進入 X/Y，避免把大量重複 code 的資料錯接到同一實驗。

X 的身分是 `Recipe step + 標準參數名稱 + 單位`，避免不同步驟或不同單位被誤合併。Y 是 `data` 分頁中的 TEM／量測數值；同一 run 有多個量測點時，寬表預設取中位數，但原始點完整保留。系統不補缺值，也不把觀察到的關聯解讀成因果。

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
python -m mypy src\etch_data_tool
python -m etch_data_tool inspect .\sample_data --output .\output\inspect
python -m etch_data_tool import .\sample_data --database .\data\etch_data.db --output .\output\import
python -m etch_data_tool report --database .\data\etch_data.db
python -m etch_data_tool export-tcad .\sample_data --output .\output\tcad
python -m streamlit run src\etch_data_tool\app.py --server.address 127.0.0.1
```

## 搜尋、來源連結與版本同步

「搜尋實驗」以完整 Recipe code 為主要入口，直接查索引，不先掃描全部欄位，也不要求 Main。若只記得 code 開頭，可在候選區輸入足夠明確的前綴；系統最多回傳少量候選，不載入數百萬筆選單。找不到完整 code 時，才使用一般關鍵字搜尋檔名、分頁或內容。

選定一筆實驗後，畫面以接近標準模板的順序顯示 `main`，再列出實際存在的相關資料。合併式活頁簿通常是 `main`、`tool model`、`tool RCP`、`log`、`data` 五種分頁；拆分式單頁檔可能把同頁 Recipe 與 Data 顯示為一個相關來源。每筆資料都可查看資料庫快照；在 Windows 上按「在 Excel 開啟」可回到真正擁有該資料的來源活頁簿、工作表與儲存格。

非標準檔案仍可使用保底搜尋查看命中值與原始位置，但保底結果只表示「這份檔案含有關鍵字」，不表示它已經和某個 Main run 建立關係，也不會直接成為 X/Y。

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

1. 在公司內部建立一個不納入 Git 的資料夾，例如 `internal_input`。
2. 先備份來源，放入少量已獲授權的 Main 索引檔、以 code 命名的單頁明細檔，以及需要保底搜尋的其他 `.xlsx`。
3. 執行 `run_analysis.bat`，從「匯入資料」匯入該資料夾。
4. 到「搜尋實驗」抽查 Recipe code、`main` 欄位、相關資料狀態與跨檔來源位置。
5. 先處理「待確認」或「未找到」的檔名／code 問題，再勾選少量已連結 run，在「選取與匯出」核對 X/Y、單位、缺值與原始長表。
6. 只有同義欄位或單位規則需要調整時，才由維護者在公司內修改設定檔並重新匯入。
7. 不要把真實輸入、SQLite、分析 ZIP 或 output 提交到 Git。

### 從 0.8 升級到 0.9

既有資料庫可繼續使用。若 0.8 已保存 Main-only 的原始快照但當時沒有建立目錄 run，0.9 在下一次匯入相同資料夾時會自動重建 Main 解析，不需要先修改 Excel 來繞過 Hash。第一次驗證仍建議保留舊資料庫備份，先以少量 Main 索引與 code 單頁檔確認跨檔來源連結及 X/Y 匯出結果。

程式不呼叫外部 API、不做 OCR、不分析 TEM 圖片內容，也不修改來源 Excel。圖片只保留工作表、數量、錨點、大小及格式。

## 給一般工程師的最短流程

1. 執行 `run_analysis.bat`。
2. 到「匯入資料」，貼上 Excel 資料夾路徑並按「開始匯入」。
3. 到「搜尋實驗」，輸入完整 Recipe code；若不記得完整 code，再用有上限的前綴候選或一般關鍵字。
4. 先查看所有同 code 的來源頁；Main 若存在才顯示實驗、樣品與機台補充資訊，並可把可靠 run 加入 X/Y 清單。
5. 到「選取與匯出」，選擇 X Recipe 參數與 Y TEM／量測結果。
6. 按「建立預覽與下載」，核對一 run 一列的資料與原始點，再下載 `selected_experiment_xy_package.zip` 交給公司內部分析軟體。
7. 發現資料錯誤時回到來源 Excel 修正，再重新匯入。

ZIP 內含 `ml_xy_wide.csv`、`selected_raw_long.csv`、`variable_dictionary.csv` 與 `README.txt`。`META__` 是識別欄位、`X__` 是 Recipe 輸入、`Y__` 是量測輸出；主要匯出不含 Hash 或內部資料庫 ID。

## 資料品質原則

來源值永遠先保留。若標準欄位預期為數字但 Excel 輸入文字，系統仍會匯入原始文字，並建立警告供日後確認；不拒絕整份檔案、不猜測修正、不竄改來源 Excel。無法辨識角色或無法連到 Main 的檔案也會保留為「其他可搜尋資料」，而不是匯入失敗。

## 小團隊多人使用

`run_analysis.bat` 預設只允許本機連線。若要讓其他同事透過瀏覽器使用，請由公司 IT 核准一台固定服務主機、網路規則、身分驗證與備份方式，再部署 Streamlit 與 SQLite；不要讓多台電腦直接操作網路磁碟上的 SQLite 檔。SQLite 使用 WAL，查詢可與單一匯入交易並行；需要多台應用主機、頻繁同時寫入或更細權限時，應遷移 PostgreSQL。遠端使用者按「開啟 Excel」只會在服務主機開啟，因此應複製介面顯示的 UNC／核准共享路徑，在自己的電腦開啟。詳見 `docs/OPERATIONS.md`。
