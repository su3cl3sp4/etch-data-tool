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

介面可全文搜尋氣體名稱、站點、Recipe 或結論文字，並把命中來源列的其他欄位一併帶回。使用者可選擇多個標準變數，檢視長表、來源列寬表、散佈圖或折線趨勢。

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

程式不呼叫外部 API、不做 OCR、不分析 TEM 圖片內容，也不修改來源 Excel。圖片只保留工作表、數量、錨點、大小及格式。

## 給一般工程師的最短流程

1. 執行 `run_analysis.bat`。
2. 到「匯入資料」，貼上 Excel 資料夾路徑並按「開始匯入」。
3. 到「搜尋資料」，輸入 N2、站點、Recipe 或量測名稱。
4. 選擇一筆結果，查看同列相關變數與原始 Excel／工作表／儲存格。
5. 需要修改欄位定義時，到「確認與修正」下載確認表，修改後上傳。

Hash、版本、Block ID 與信心分數預設不顯示；只有在「進階技術資訊」或「系統資訊」中才會出現。

## 資料品質原則

來源值永遠先保留。若標準欄位預期為數字但 Excel 輸入文字，系統仍會匯入原始文字，並建立警告供日後確認；不拒絕整份檔案、不猜測修正、不竄改來源 Excel。

## 小團隊多人使用

建議由一台固定電腦執行 Streamlit 與 SQLite，其他同事透過瀏覽器查詢。SQLite 使用 WAL，查詢可與單一匯入交易並行；同時發起的匯入會依序等待。不要讓多台電腦直接操作網路磁碟上的 SQLite 檔。需要多台應用主機、頻繁同時寫入或更細權限時，應遷移 PostgreSQL。詳見 `docs/OPERATIONS.md`。
