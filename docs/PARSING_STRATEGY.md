# Parsing Strategy

Reader 收集值、公式、合併範圍與圖片 metadata。Profiler 計算使用範圍、空白、文字、數字、日期、公式、合併與圖片比例。Block detector 以非空白四向連通性切區塊，再用 YAML 關鍵字分類。Extractor 根據矩陣形狀選擇 Key-Value、Header-Row、Vertical、Multi-level 或 Before/After。所有結果保留來源座標、規則、信心與 review status。

