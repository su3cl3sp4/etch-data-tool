# 離線安裝與啟動

在可連網、且作業系統與 Python 版本和公司電腦相同的電腦執行：

```powershell
pip download -r requirements-lock.txt -d wheelhouse
```

把整個專案（含 `wheelhouse`）帶入離線環境後，在專案資料夾執行：

```powershell
py -3.11 -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install --no-index --find-links=wheelhouse -r requirements-lock.txt
pip install --no-index --no-deps -e .
```

之後雙擊 `run_analysis.bat`，或執行：

```powershell
python -m streamlit run src\etch_data_tool\app.py --server.address 127.0.0.1
```

日常流程只有三步：

1. 「匯入資料」選擇公司內部的標準 Excel 資料夾。
2. 「搜尋實驗」以 Recipe code、Experiment ID、Lot、Wafer 或機台搜尋，並勾選實驗。
3. 「選取與匯出」指定 X／Y，下載 ZIP 交給公司內部分析軟體。

真實 Excel、SQLite、輸出 CSV／ZIP 與公司內部欄位設定都不可提交到 Git。來源 Excel 若有修改，請重新匯入建立新版本；不要直接修改資料庫檔。
