# Data Processing Safety

程式只在本機讀取指定資料夾。來源檔不會覆寫；每次讀取前後比較 Hash。圖片只取 openpyxl 提供的錨點與尺寸。報告可能包含儲存格值，因此真實資料的 output、SQLite 和 log 必須留在公司核准位置且不得進 Git。

