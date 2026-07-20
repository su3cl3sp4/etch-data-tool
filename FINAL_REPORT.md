# FINAL REPORT

## 0.2.0 Update — Multidimensional Analysis

2026-07-21 已加入來源列層級的多維 pivot、全文關聯搜尋、Streamlit 圖表介面，以及可稽核的 review CSV 回寫。使用者擴充的 bilingual 複雜案例揭露 leading-blank header 問題；修正後，左右並排區塊可分別解析，空白表頭保留為待審查欄位，且搜尋 N2 能帶回同列全部變數。測試資料庫實測為 24 個版本、25 張工作表、27 個區塊、373 個欄位值；12 項測試、Ruff、mypy 與 Streamlit AppTest 均通過。完整更新見 `CHANGELOG.md` 與 `docs/MULTIDIMENSIONAL_ANALYSIS.md`。

## 1. Executive Summary

已完成可上傳私人 GitHub 的第一版離線 Excel ETL。它使用完全合成資料，可產生 24 種 Excel 情境及一個損壞檔，讀取多工作表、盤點公式/合併儲存格/圖片、偵測多區塊、擷取欄位、分類 FTV/VB/Unknown、進行 Hash 增量匯入、輸出人類報告與通用 TCAD 前處理 CSV/JSON。

## 2. Repository 狀態

- Branch: `codex/overnight-excel-etl-prototype`
- Repository 已初始化，沒有 remote，沒有 push。
- 最終程式與文件已提交；sample Excel、output、SQLite、cache、venv 均被忽略。

## 3. 已完成項目

- 可安裝 Python package 與五個 CLI 指令。
- 25 個合成輸入檔（含 1 個損壞檔）。
- Workbook reader、sheet profile、block detection、五類擷取規則。
- YAML 欄位字典、單位與分類規則。
- 圖片 metadata 安全盤點，無 OCR/影像辨識。
- SQLite 14 張要求資料表、Hash 去重、同路徑新版本。
- CSV/JSON/Markdown 報告與 TCAD 基礎輸出。
- 單元、整合、E2E、lint、type check。

## 4. 尚未完成項目

- 無真實資料，因此 experiments/recipes/measurements 不會被強行建立；需人工確認 record boundary 後再啟用。
- Block v0.1 未完整利用框線、底色與合併儲存格樣式。
- Vertical Record 與跨列多層標題只提供保守基礎版本。
- 尚無 Streamlit 人工審查 UI。
- 尚未提供 PostgreSQL migration 或 `.xls` 圖片解析。

## 5. 專案架構

- `src/etch_data_tool`: CLI、reader、profile/pipeline、block、extract、database、reports、sample generator。
- `config`: field dictionary、process keywords、units、block rules。
- `tests_v2`: 端到端驗收。
- `docs` 與根目錄 Markdown：安全、架構、決策、進度、TCAD、GitHub。

## 6. 資料流程

`input xlsx → SHA-256 → workbook/sheet read → sheet profile → connected blocks → rule classification → field extraction → review metadata → SQLite/report/TCAD export`

## 7. Excel 解析策略

openpyxl 同時以 formula/value 模式讀取。保留工作表、公式座標、合併範圍、圖片錨點及原始矩陣；來源檔讀取前後比較 SHA-256。

## 8. 區塊偵測策略

第一版使用非空白儲存格四向連通區。每個 block 保留範圍、矩陣、規則、分類、關鍵字、信心、鄰近圖片與 review flag。無法分類時保留 `unknown`。

## 9. 圖片處理方式

只記錄工作表、anchor、row/column、尺寸及格式；不抽取內容、不 OCR、不影像辨識。圖片讀取失敗不應影響其他檔案。

## 10. FTV/VB/Unknown 分類

規則位於 `config/process_keywords.yaml`。檔名、工作表與文字只命中 FTV 或 VB 時分類；兩者同時命中或皆未命中均為 Unknown，避免猜測。

## 11. 資料庫 Schema

包含 source_files、workbook_versions、sheets、detected_blocks、experiments、recipes、recipe_steps、extracted_fields、measurements、comments、image_metadata、field_mappings、import_runs、validation_issues。核心追溯鏈詳見 `DATA_MODEL.md`。

## 12. 增量匯入

先查 SHA-256；相同內容整體跳過，不新增空來源記錄。同 relative path 新 Hash 取得下一個 version number；舊版本不覆蓋。Import report 顯示新增、跳過、版本、sheet、block、低信心與 issue。

## 13. TCAD Export 現況

輸出通用 CSV/JSON，不假設 TCAD 供應商格式。包含 value、unit、source、confidence、missing、estimated、human verified；第一版不自行估值。

## 14. 測試指令

```powershell
python -m pytest
python -m ruff check src\etch_data_tool tests_v2
python -m mypy src\etch_data_tool
```

## 15. 測試結果

- Pytest: `10 passed in 73.75s`
- 測試涵蓋多 sheet/block、KV/header、圖片、分類、同義詞、單位、缺值、重複欄位、損壞檔、來源不變、Hash 去重、版本、SQLite、report、TCAD。

## 16. Lint 與 Type Check

- Ruff: `All checks passed!`
- mypy: `Success: no issues found in 12 source files`

## 17. 範例輸出位置

全新 E2E 在 Codex 暫存區成功產生 28 個輸出檔；Repository 內 output 預設不追蹤。使用者可依 README 在本機重新產生。

## 18. 主要執行指令

```powershell
python -m etch_data_tool generate-samples --output .\sample_data
python -m etch_data_tool inspect .\sample_data --output .\output\inspect
python -m etch_data_tool import .\sample_data --database .\data\etch_data.db --output .\output\import
python -m etch_data_tool report --database .\data\etch_data.db
python -m etch_data_tool export-tcad .\sample_data --output .\output\tcad
```

## 19. Git Commit 清單

- `d02162a chore: initialize portable project structure`
- `26f548a feat: add synthetic workbook generator`
- `efd0d62 feat: add profiling block detection and extraction`
- `161361a feat: add sqlite incremental import`
- `8c62cd6 feat: add reports tcad export and cli`
- `37f79d4 test: add synthetic end-to-end coverage`
- `f880678 docs: add offline safety and github guidance`

## 20. Git Status

最終報告提交前工作樹乾淨；最終提交後再次核對。沒有 remote 或 push。

## 21. 已知限制

連通性切區塊會把沒有空白分隔、只靠樣式分隔的區域合併；也可能把圖片旁孤立 caption 分開。公式只保留 formula 與 cached value，Excel 未計算時 cached value 可能空白。拼字錯誤不會自動模糊合併。

## 22. 採用假設

只支援 `.xlsx` 作為第一版正式輸入；所有測試值沒有製程意義；Unknown 優先於猜測；人工核准前不將候選欄位視為已驗證量測。

## 23. 白天真實資料操作

先在公司內建立不進 Git 的 `internal_input`，放 3–5 個獲准副本，執行 inspect。檢查 block、unknown、low-confidence 與座標，修改 YAML 後再 import。真實 input/output/database 不得離開公司或提交 Git。

## 24. 需要使用者決定

- 真實工作表中「一筆實驗」的邊界及主要 ID。
- Recipe 與 TEM/measurement 的可靠連接鍵。
- 公司核准的標準欄位、單位與 FTV/VB 關鍵字。
- TEM 圖片只管理資產，或未來需要人工標註/影像分析。

## 25. 建議下一步

白天先執行小批次 inspect，不直接匯入大量資料。以實際誤判建立匿名結構案例，優先改善 block boundary、record linkage 與人工審查 UI，再把已核准欄位轉入 experiments/recipes/measurements。
