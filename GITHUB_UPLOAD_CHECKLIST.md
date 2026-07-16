# Private GitHub Upload Checklist

- [ ] 閱讀 `FINAL_REPORT.md` 與已知限制。
- [ ] 執行 pytest、ruff、mypy。
- [ ] 執行 `git status`，確認只有預期內容。
- [ ] 搜尋 `.env`、token、password、家用絕對路徑與真實公司資料。
- [ ] 確認 sample/output/database 未被追蹤。
- [ ] 在 GitHub 建立 **Private** repository。
- [ ] `git remote add origin <private-repository-url>`
- [ ] `git push -u origin codex/overnight-excel-etl-prototype`
- [ ] 不要將 Repository 改為 Public。

