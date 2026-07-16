# 離線安裝

在可連網且作業系統與 Python 版本相同的電腦執行：

```powershell
pip download -r requirements-lock.txt -d wheelhouse
```

把整個專案（含 wheelhouse）帶入離線環境後：

```powershell
py -3.11 -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install --no-index --find-links=wheelhouse -r requirements-lock.txt
python main.py validate-config
```

真實欄位別名只應在公司內部修改 `config/variable_aliases.yaml`。第一次一律執行 `run_scan.bat`，檢查報告後才使用 Import。

