# Decisions

1. 使用 schema-on-read 與保留 unknown，避免在沒有真實資料時捏造 schema。
2. Block v0.1 使用非空白儲存格四向連通區；可解釋、可逆，但對只靠格式分隔的區塊有限。
3. 圖片只盤點 metadata，不 OCR、不抽取內容。
4. 相同 SHA-256 全域去重；同來源路徑的新 Hash 建立版本。
5. 未能可靠建立實驗紀錄時，不寫入 experiments/measurements，避免假關聯。
6. FTV/VB 同時命中或未命中均歸 Unknown。
7. Ruff 第一版檢查會影響執行正確性的規則；全面格式化列入後續改善。

