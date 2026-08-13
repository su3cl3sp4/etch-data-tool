# 完全虛構的資料夾流程範例

這裡的 Excel 只用來測試程式，不代表任何真實公司、機台或製程資料。

```text
demo_input/
  Main/       實驗目錄；同一頁可列出多個 Recipe code
  Recipe/     一個 Recipe code 一份單頁 Excel
  Data/       一個 Recipe code 一份單頁 Excel
```

可用下列指令建立測試資料庫：

```powershell
python -m etch_data_tool import .\demo_input --database .\data\demo_folder_workflow.db
streamlit run src\etch_data_tool\app.py
```

進入介面後，搜尋 `DEMO`、`demorcp` 或 `RCP-01`，都應看到候選代碼；選定完整代碼後，可分別查看 Main、Recipe 與 Data 的原始網格。

實際使用時，Recipe／Data 的格式不需要模仿這些範例。資料夾角色與 Recipe code 檔名用於建立目錄，Excel 全頁會另外保存，無法解析的欄位也不會因此被拒絕。
