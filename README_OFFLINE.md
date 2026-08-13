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

1. 在共同根目錄建立 `Main/`、`Recipe/`、`Data/`，把一頁式 Main 與一個 code 一份的 Recipe／Data Excel 分別放入；再由「匯入資料」選擇共同根目錄。
2. 「搜尋實驗」輸入完整或部分 Recipe code，從有限候選選定完整 code，再查看 Main 目錄列及對應 Recipe／Data 原始頁面。
3. 「選取與匯出」指定 X／Y，下載 ZIP 交給公司內部分析軟體。

`Main/` 中每份一頁式 Excel 可以有不同表頭、欄位與 code 位置；系統會嘗試辨識表格、水平 key/value 及同格標記，但找不到 code 仍保存工作表儲存格值快照。`Recipe/`、`Data/` 建議直接以完整 code 命名，內部版面不要求統一。`Tool Model/`、`Log/` 與其他資料夾為選用；其他資料仍會匯入，不會因格式未知而被拒絕。

目前直接掃描 `.xlsx` 與 `.xlsm`。若公司仍有 `.xls` 或獨立 `.csv`，請先用公司核准的 Excel 另存為 `.xlsx` 再匯入。

候選搜尋可忽略大小寫、空白及常見連字號／底線／句點差異，也能用部分 code 導覽；這些寬鬆規則不會用來自動建立關係。選定 code 後只以保守精確鍵連結。相同 code 若有多份同角色 Recipe 或 Data，全部保留並要求人工確認；不會任意選第一份。內容相同但路徑不同的檔案也會分別保存。

每張工作表的儲存格值 raw snapshot 都會存入資料庫。應為數字卻誤填文字時仍照原樣匯入，不會拒絕整份檔案或自行改值；能明確判斷時才另列提示。解析不到格式表示「目前無法自動理解」，不表示儲存格值來源遺失，也不代表系統保證能解析所有 Excel。圖片、公式、Hyperlink、樣式及合併版面仍以原始 Excel 為準，資料庫快照不是完整活頁簿封存。

目前同角色重複來源是安全阻擋狀態，不會自動加入分析資料；若是檔名或 code 有誤，請修正來源後重新匯入。人工接受／拒絕候選的專用介面屬於後續功能，不應假設目前已提供。

真實 Excel、SQLite、輸出 CSV／ZIP 與公司內部欄位設定都不可提交到 Git。來源 Excel 若有修改，請重新匯入建立新版本；不要直接修改資料庫檔。
