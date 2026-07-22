# Etch Data Tool — Synthetic-first Offline Excel ETL

第一版離線工具，用來探索格式不一致的研發 Excel。專案不含真實公司資料；內附資料全部標示為 `SYNTHETIC TEST DATA — NOT REAL PROCESS DATA`。FTV、VB 等文字僅用於測試可設定分類器，不代表任何真實欄位或參數。

## Windows PowerShell 安裝

```powershell
cd experiment_data_tool
py -3.11 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -e ".[dev]"
```

## 完整操作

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

## 多維搜尋、趨勢與人工回寫

介面可全文搜尋氣體名稱、站點、Recipe 或結論文字。搜尋結果先顯示真正命中的儲存格，再用接近原 Excel 的網格呈現該列與附近資料；不再把整列欄位轉成難讀的直向清單。

「變數關係」只列出有實際數值的量測欄位。先選 X 軸後，Y 軸只會出現確實與 X 同列的欄位，並標示交集筆數，避免選完才得到查無結果。

表格前方的分類欄、識別欄與合併儲存格會保留為 `dimension`；高數值密度欄或字典中預期為數字的欄位才列為 `measure`。若分類欄沒有表頭，介面顯示「分類欄 A／B／C」，不會用第一筆分類內容當成變數名稱。

## 多步驟 Recipe 與長文字

像食譜一樣「一列一個 Step」的工作表可以直接匯入。系統把每列保存成 `recipe_step` 節點：

- Step、Recipe ID、氣體名稱等作為分類與識別資訊。
- 時間、壓力、流量等真正數值仍是 `measure`，可以進入 X／Y 關係分析。
- Instruction、Procedure、Expected Observation、備註等長文字是 `note`，完整保留換行，不切短、不自行摘要。
- 搜尋長文字中的詞彙時，先顯示命中的步驟卡；需要上下文時，再展開同一區塊的全部步驟。
- 每張卡仍保留原始檔案、工作表、列號與儲存格，可以回到 Excel 核對。

若多個 Step 全部塞在同一個儲存格，0.5 會先把整格安全保存為一段 note，不會擅自切割。要拆成多個步驟，需先在公司內確認固定分隔規則，例如 `Step 1:`、`Step 2:`，再加入可設定解析器。

人工確認採可稽核的 round-trip：

```powershell
python -m etch_data_tool export-review --database .\data\etch_data.db --output .\output\review.csv --text N2
# 修改 proposed_*、action、reviewer_note 後：
python -m etch_data_tool apply-review --database .\data\etch_data.db --input .\output\review.csv --reviewer your_name
```

`action` 可填 `keep`、`approve`、`update`。程式會核對檔案 Hash、版本、工作表、Block、座標與原始值；來源資訊不一致時拒絕更新。每次修改都寫入 `field_edit_history`，不覆蓋原始欄名與原始值。

清除測試輸出：

```powershell
Remove-Item -Recurse -Force .\output\* -ErrorAction SilentlyContinue
Remove-Item -Recurse -Force .\sample_data\*.xlsx -ErrorAction SilentlyContinue
Remove-Item -Force .\data\*.db -ErrorAction SilentlyContinue
```

## 白天帶入真實 Excel

1. 在公司內部建立一個不納入 Git 的資料夾，例如 `internal_input`。
2. 先備份來源，只放少量已獲授權的 `.xlsx`。
3. 先執行 `inspect`，檢查 unknown、low confidence、區塊範圍與來源座標。
4. 依公司內部確認結果修改 `config/field_dictionary.yaml`、`process_keywords.yaml`、`unit_mappings.yaml`。
5. 再執行 `import`。相同 Hash 會跳過，同路徑內容變更會建立新版本。
6. 不要把真實輸入、SQLite 或 output 提交到 Git。

### 從 0.3／0.4 升級到 0.5

0.5 修改了解析節點與步驟辨識。舊資料庫中已擷取的欄位不會自動重算；第一次驗證請保留舊資料庫備份，改用新的資料庫檔名重新匯入，例如 `data/etch_data_v050.db`。確認結果後再決定正式切換，避免覆蓋既有人工確認紀錄。

程式不呼叫外部 API、不做 OCR、不分析 TEM 圖片內容，也不修改來源 Excel。圖片只保留工作表、數量、錨點、大小及格式。

## 給一般工程師的最短流程

1. 執行 `run_analysis.bat`。
2. 到「匯入資料」，貼上 Excel 資料夾路徑並按「開始匯入」。
3. 到「搜尋資料」，輸入 N2、站點、Recipe 或量測名稱。
4. 選擇一筆結果，查看直接命中的欄位與原始 Excel 網格；黃色儲存格就是命中位置。
5. 需要修改欄位定義時，到「確認與修正」下載確認表，修改後上傳。

Hash、版本、Block ID 與信心分數預設不顯示；只有在「進階技術資訊」或「系統資訊」中才會出現。

## 資料品質原則

來源值永遠先保留。若標準欄位預期為數字但 Excel 輸入文字，系統仍會匯入原始文字，並建立警告供日後確認；不拒絕整份檔案、不猜測修正、不竄改來源 Excel。

## 小團隊多人使用

建議由一台固定電腦執行 Streamlit 與 SQLite，其他同事透過瀏覽器查詢。SQLite 使用 WAL，查詢可與單一匯入交易並行；同時發起的匯入會依序等待。不要讓多台電腦直接操作網路磁碟上的 SQLite 檔。需要多台應用主機、頻繁同時寫入或更細權限時，應遷移 PostgreSQL。詳見 `docs/OPERATIONS.md`。
