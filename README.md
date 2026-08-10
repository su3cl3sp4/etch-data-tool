# Etch Data Tool — Synthetic-first Offline Excel ETL

本機離線工具，用來匯入、搜尋與匯出研發 Excel。0.8 的工程師主流程以標準五分頁模板為核心；專案不含真實公司資料，內附資料全部標示為 `SYNTHETIC TEST DATA — NOT REAL PROCESS DATA`。FTV、VB 等文字僅用於測試可設定分類器，不代表任何真實欄位或參數。

目前版本為 `0.8.0`。一般工程師先閱讀 [`docs/SIMPLIFIED_ENGINEER_WORKFLOW.md`](docs/SIMPLIFIED_ENGINEER_WORKFLOW.md)；標準格式、欄位意義與分析限制請閱讀 [`docs/STANDARDIZED_RECIPE_ANALYSIS.md`](docs/STANDARDIZED_RECIPE_ANALYSIS.md)。

## 0.8 簡化工程師流程

0.8.0 的主介面只保留三個頁面：

- **搜尋實驗**：用 Recipe code、Experiment ID、Lot、Wafer、站點或機台資訊搜尋 `main`。
- **選取與匯出**：勾選實驗，再指定數值 Recipe 參數為 X、TEM／量測結果為 Y。
- **匯入資料**：選擇標準 Excel 資料夾並匯入；內容未改變的檔案會自動跳過。

標準活頁簿由 `main`、`tool model`、`tool RCP`、`log`、`data` 組成。搜尋結果依 `main` 的人類可讀欄位顯示；選定實驗後，可在畫面上點選五個分頁查看資料庫中的匯入版本，或直接開啟來源 Excel 到對應位置。Hash、資料庫 ID、版本鍵與其他技術欄位不會出現在主要介面。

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

「搜尋實驗」只搜尋標準格式 `main` 中工程師會使用的資訊，例如 Recipe code、Experiment ID、Lot、Wafer、站點、layer、機台型號、tool ID 與 chamber。結果表可以直接勾選要交給分析軟體的實驗，不顯示 Hash 或內部資料庫欄位。

選定一筆實驗後，畫面以接近標準模板的順序顯示 `main`，並提供 `main`、`tool model`、`tool RCP`、`log`、`data` 五個分頁。每個分頁都可查看資料庫快照；在 Windows 上按「在 Excel 開啟」可回到原始工作表與儲存格。

畫面固定讀取資料庫中的匯入版本，不會偷偷改讀磁碟上較新的 Excel。來源 Excel 被修改後，系統會提示不同步並停用來源開啟按鈕；回到「匯入資料」重新匯入後，搜尋與預覽才會切換到新版本。

## 多步驟 Recipe 與長文字

像食譜一樣「一列一個 Step」的工作表可以直接匯入。系統把每列保存成 `recipe_step` 節點：

- Step、Recipe ID、氣體名稱等作為分類與識別資訊。
- 時間、壓力、流量等真正數值仍是 `measure`，可以進入 X／Y 關係分析。
- Instruction、Procedure、Expected Observation、備註等長文字是 `note`，完整保留換行，不切短、不自行摘要。
- 搜尋長文字中的詞彙時，先顯示命中的步驟卡；需要上下文時，再展開同一區塊的全部步驟。
- 每張卡仍保留原始檔案、工作表、列號與儲存格，可以回到 Excel 核對。

若多個 Step 全部塞在同一個儲存格，系統會先把整格安全保存為一段 note，不會擅自切割。要拆成多個步驟，需先在公司內確認固定分隔規則，例如 `Step 1:`、`Step 2:`，再加入可設定解析器。

標準五分頁資料的更正方式是：從查詢畫面開啟來源 Excel、在原始位置修正並儲存，再到「匯入資料」重新匯入。資料庫會建立新版並保留舊版追溯，不在主要介面中另外維護一套容易與 Excel 不同步的數值。

清除測試輸出：

```powershell
Remove-Item -Recurse -Force .\output\* -ErrorAction SilentlyContinue
Remove-Item -Recurse -Force .\sample_data\*.xlsx -ErrorAction SilentlyContinue
Remove-Item -Force .\data\*.db -ErrorAction SilentlyContinue
```

## 公司內正式導入

1. 在公司內部建立一個不納入 Git 的資料夾，例如 `internal_input`。
2. 先備份來源，只放少量已獲授權且符合標準五分頁格式的 `.xlsx`。
3. 執行 `run_analysis.bat`，從「匯入資料」匯入該資料夾。
4. 到「搜尋實驗」抽查 Recipe code、`main` 欄位、五個明細分頁與原始 Excel 連結。
5. 勾選少量 run，在「選取與匯出」核對 X/Y、單位、缺值與原始長表，再逐步擴大批次。
6. 只有同義欄位或單位規則需要調整時，才由維護者在公司內修改設定檔並重新匯入。
7. 不要把真實輸入、SQLite、分析 ZIP 或 output 提交到 Git。

### 從 0.7 升級到 0.8

0.8 將主介面收斂為標準模板搜尋、X/Y 匯出與匯入三頁。既有資料庫可繼續使用；第一次驗證仍建議保留舊資料庫備份，並以標準五分頁範例確認 Recipe code 搜尋、來源連結及 X/Y 匯出結果。

程式不呼叫外部 API、不做 OCR、不分析 TEM 圖片內容，也不修改來源 Excel。圖片只保留工作表、數量、錨點、大小及格式。

## 給一般工程師的最短流程

1. 執行 `run_analysis.bat`。
2. 到「匯入資料」，貼上 Excel 資料夾路徑並按「開始匯入」。
3. 到「搜尋實驗」，輸入 Recipe code、Experiment ID、Lot、Wafer、站點或機台資訊。
4. 勾選需要分析的實驗；也可逐筆查看 `main`，再點選 `tool model`、`tool RCP`、`log` 或 `data`。
5. 到「選取與匯出」，選擇 X Recipe 參數與 Y TEM／量測結果。
6. 按「建立預覽與下載」，核對一 run 一列的資料與原始點，再下載 `selected_experiment_xy_package.zip` 交給公司內部分析軟體。
7. 發現資料錯誤時回到來源 Excel 修正，再重新匯入。

ZIP 內含 `ml_xy_wide.csv`、`selected_raw_long.csv`、`variable_dictionary.csv` 與 `README.txt`。`META__` 是識別欄位、`X__` 是 Recipe 輸入、`Y__` 是量測輸出；主要匯出不含 Hash 或內部資料庫 ID。

## 資料品質原則

來源值永遠先保留。若標準欄位預期為數字但 Excel 輸入文字，系統仍會匯入原始文字，並建立警告供日後確認；不拒絕整份檔案、不猜測修正、不竄改來源 Excel。

## 小團隊多人使用

`run_analysis.bat` 預設只允許本機連線。若要讓其他同事透過瀏覽器使用，請由公司 IT 核准一台固定服務主機、網路規則、身分驗證與備份方式，再部署 Streamlit 與 SQLite；不要讓多台電腦直接操作網路磁碟上的 SQLite 檔。SQLite 使用 WAL，查詢可與單一匯入交易並行；需要多台應用主機、頻繁同時寫入或更細權限時，應遷移 PostgreSQL。遠端使用者按「開啟 Excel」只會在服務主機開啟，因此應複製介面顯示的 UNC／核准共享路徑，在自己的電腦開啟。詳見 `docs/OPERATIONS.md`。
