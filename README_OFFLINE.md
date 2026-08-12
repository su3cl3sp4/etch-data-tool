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

1. 「匯入資料」選擇包含 Main 索引檔、code 單頁明細檔與其他 Excel 的資料夾。
2. 「搜尋實驗」先輸入完整 Recipe code 找來源；Main 若存在才補充 Experiment ID、Lot、Wafer 與機台，並可勾選可唯一定位的實驗。
3. 「選取與匯出」指定 X／Y，下載 ZIP 交給公司內部分析軟體。

`main`、`tool model`、`tool RCP`、`log`、`data` 是五種邏輯角色，不要求一定存在同一活頁簿。跨檔候選會顯示為「已連結」、「待確認」或「未找到」；只有已連結資料會進入 X/Y。非標準檔案仍列為「其他可搜尋資料」，可依關鍵字找到原始檔案、工作表與儲存格，但不會被當成已確認的實驗關係。

目前「待確認」是安全阻擋狀態，不會自動加入分析資料；若是檔名或 code 有誤，請修正來源後重新匯入。人工接受／拒絕候選的專用介面屬於後續功能，不應假設目前已提供。

真實 Excel、SQLite、輸出 CSV／ZIP 與公司內部欄位設定都不可提交到 Git。來源 Excel 若有修改，請重新匯入建立新版本；不要直接修改資料庫檔。
