# Private GitHub Upload Checklist

- [ ] 閱讀 `FINAL_REPORT.md` 與已知限制。
- [ ] 執行 pytest、ruff、mypy。
- [ ] 執行 `git status`，確認只有預期內容。
- [ ] 搜尋 `.env`、token、password、家用絕對路徑與真實公司資料。
- [ ] 確認 sample/output/database 未被追蹤。
- [ ] 確認 `git remote -v` 指向正確的 **Private** repository。
- [ ] `git add .` 後再次檢查 `git status`，不可包含真實 Excel、SQLite 或 output。
- [ ] `git commit -m "Improve synchronized previews and in-app review"`
- [ ] `git pull --rebase origin main`
- [ ] `git push origin main`
- [ ] 不要將 Repository 改為 Public。
