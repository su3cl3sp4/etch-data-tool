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
