# 標準化 Recipe 活頁簿與比較分析

本文件定義「同一機台下，比較多個 Recipe 與 TEM Critical Dimension（CD）結果」的最小可用格式。它適合把公司內的空白標準活頁簿匯入本機資料庫；來源 Excel 保持不改寫，所有結果都可回到原始工作表與儲存格查核。

這份格式的目標是讓工程師快速回答三類問題：

- 同一台機台／同一 chamber 下，不同 Recipe 的 TEM 指標分布是否不同？
- 兩個 Recipe 的哪幾個 step 參數差異最大？
- 要交給內部分析或機器學習軟體時，哪些可追溯的數值可以匯出？

它不是用來證明某一個參數「造成」CD 改變。尤其在前段存在大量未觀測站點、且每個 Recipe 樣本很少時，系統只能呈現觀察到的差異、關聯與資料不足處。

## 五個工作表

### 1. `main`：一次執行的索引

一列代表一個可比較的實驗執行（run）。建議欄位如下：

| 類別 | 建議欄位 | 用途 |
| --- | --- | --- |
| 必要識別 | `experiment/run ID`、`RCP code`、`tool ID`、`chamber` | 把 Recipe、log、TEM 資料連到同一次執行。 |
| 產品／樣品脈絡 | `lot ID`、`wafer ID`、`part ID`、`TV#` | 篩選與追溯；不是預設的數值分析變數。 |
| 站點脈絡 | `node`、`stage`、`layer`、`ope_no` | 縮小比較範圍，避免把不相近站點直接混在一起。 |
| Recipe 脈絡 | `purpose of RCP`、`POR(start)`、`POR(end)` | 記錄比較目的與 POR 範圍。 |
| 機台脈絡 | `tool brand`、`tool model`、`tool version` | 限制同機台比較，並辨識硬體世代差異。 |
| 時間與來源 | `process start time`、`process end time`、`tool RCP link`、`log link`、`data link` | 查核來源與追蹤資料完整性。 |

目前範例已有多數索引欄位，但建議在公司正式空白格式中**明確新增 `experiment/run ID` 與 `tool version`**。沒有這兩個欄位時仍可匯入並發出提醒，但跨分頁對應只能降級為候選對應，不能把它當成可靠連結。

`link` 欄位應指向同一本活頁簿的工作表與儲存格，或指向公司核准位置的原始紀錄。資料庫會同時保存來源活頁簿路徑、版本、工作表與儲存格；介面中的「開啟 Excel」可回到原始位置。

### 2. `tool model`：機台能力與合理範圍

一個 model/version 欄代表一種可辨識的機台配置；第一列可放 model 名稱，第二列放 version，後續列放能力或範圍，例如 RF power、gas flow、ESC、pulsing mode。

- 對有明確上下限的欄位，建議使用可解析的範圍，例如 `0–500 W`、`5–100 sccm`，並盡量拆為 `min`、`max`、`unit`。
- 對模式或選項（例如 pulsing mode），保留文字，不強迫轉成數值。
- 合理範圍用於提示超出能力的設定與解釋參數差異的尺度；它不會自動修正或拒絕任何原始資料。

### 3. `tool RCP`：逐 step 的 Recipe 設定

第一列保存 `recipe ID`，第二列為欄名，其後一列一個 step。每個 step 的壓力、RF、時間、gas flow、溫度、模式與文字說明都要保留；空白格保留在不可變的工作表快照中，但不建立 observation value row，也不以猜測補值。

為了比較不同廠商的名稱，欄名會先保留原文，再依公司內部的設定檔對應標準名稱。例如 `press`、`Pressure`、`Chamber Press` 可以候選對應為 `chamber_pressure`。只有明確字典規則或人工確認的對應才會當成已確認；相似字串僅提供建議。

建議欄名包含單位，例如 `press (mTorr)`、`RF 2M Hz (W)`、`N2 (sccm)`。若未提供單位，系統保留數值與原欄名，並標示待確認，而不是自行猜單位。

### 4. `log`：執行期間的時序訊號

以 run/chamber 作為表頭脈絡、`t0...tn` 作為時間點，列出 reflective power、coefficient、OES intensity、pressure、temperature、ESC bias voltage 等訊號。每個值保存為：訊號名稱、時間點、原始值、可解析數值、單位、來源儲存格。

`log` 適合做同 Recipe 的 run-to-run 一致性檢查，或在已確認的 run ID 下輔助解釋 TEM 差異。若 log 沒有可靠 run ID，不應自動宣稱它屬於某一筆 TEM 結果。

### 5. `data`：TEM／量測結果

每一欄代表一個樣品或量測切點；第一列是 sample ID，前幾列可放 `TRM`、`TRM RCP`、`Note`、`site`、`dist`、`POV`、`image no.` 等量測脈絡。之後每一列是一個量測指標，例如厚度、Top CD、Bottom CD、角度或其他 TEM 指標。

重複出現的同名指標不可覆蓋：資料庫會保留 `metric name + replicate index + sample ID`。圖片本身可保留原始檔案或公司內部連結；資料庫至少保存影像／量測的原始位置與相關 sample ID。

## 資料粒度與追溯

標準化資料以長表保存，核心粒度如下：

```text
workbook version → main run → recipe step / log time point / TEM sample → parameter or measurement
```

每一筆參數或 TEM 值應保留：

- 原始活頁簿相對路徑、檔案 Hash、匯入版本。
- 工作表名稱、列號、欄號與儲存格座標。
- 原始欄名、原始值、原始單位。
- 標準欄名、標準單位、對應方法、信心與是否需要人工確認。

這讓使用者可以在查詢結果中直接開啟 Excel，看見原本的網格脈絡，而不是只看被轉置後的清單。

## 同機台、多 Recipe 的比較方式

預設比較範圍應先固定為 `tool brand + tool model + tool version + tool ID + chamber`；資訊缺漏時，要在畫面上清楚顯示實際使用的篩選條件。之後選擇兩個以上 Recipe 與一個 TEM 指標，畫面至少提供：

1. 每個 Recipe 的獨立 run 數、非空原始點數、非數字比例、中位數、Q1–Q3、最小／最大值與原始點。
2. 逐 step 參數差異表：相同 step、相同標準欄位的設定值並列，依絕對差異排序。
3. 可追溯的明細表：run、sample、量測值、Recipe、機台、來源工作表與儲存格。
4. 交給公司內部工具的 CSV 匯出。

若 `tool model` 有可靠的能力範圍，參數差異可同時顯示相對於該範圍的比例；若沒有範圍，只能顯示觀察到的絕對差異或資料集內範圍，不能把兩者混為一談。

## 小樣本與上游未觀測條件

此情境常見每個 Recipe 只有少量資料，且前段有大量未觀測站點。因此比較結果要採以下分級：

| 資料量 | 可提供結果 | 不可宣稱 |
| --- | --- | --- |
| 每 Recipe 少於 3 筆 | 原始點、非數字警告、描述統計與 Recipe 設定差異 | 趨勢穩定、顯著性或因果。 |
| 每 Recipe 3–4 筆 | 探索性相關排序與方向提示 | 參數造成結果改變。 |
| 每 Recipe 5 筆以上 | 較穩定的描述統計與探索性模型候選輸入 | 已排除上游／樣品／量測等混雜因素。 |

相關排序應顯示有效配對筆數、資料覆蓋率與觀察範圍，並明確標示「探索性候選變數」。它的用途是幫工程師決定下一個 DOE 或人工查核方向，不是直接替代實驗設計與製程判斷。

## 給內部分析軟體的 CSV

建議提供兩種匯出，均含來源追溯欄位：

- **長表（analysis-ready long CSV）**：一列一個 Recipe 參數、log 值或 TEM 指標。適合稀疏資料、欄位不一致與後續篩選。
- **寬表（comparison wide CSV）**：一列一個 run/sample，欄位為已確認的參數與選定 TEM 指標。適合公司內部統計／機器學習工具；未確認欄位不應悄悄混入特徵。

匯出至少包含 `run ID`、Recipe、機台識別、sample ID、metric／parameter、數值、單位、資料品質狀態、來源檔案版本、工作表與儲存格。任何文字誤填於數值欄的資料仍會匯出原始值與警告標記，避免匯入時被竄改或遺失。

## 更正資料

0.7.0 的標準五分頁模式以來源 Excel 為正式來源。請從「Recipe 比較」的來源明細選一筆資料，按「開啟 Excel 到原始儲存格」，在 Excel 完成更正並儲存，再回到「匯入資料」重新匯入。系統會以檔案內容建立新版本，舊版與來源位置仍保留；在重新匯入前，來源不同步時按鈕會停用，避免畫面與資料庫版本不一致。

目前既有「確認與修正」頁仍只編輯通用格式的 normalized projection，不直接改寫標準五分頁專用表。未來可再加入專用表的行內修正與 audit history；在此之前，請不要用通用修正頁修改標準模板資料。

## 導入前檢查清單

1. 確認 `main` 每列都有唯一且穩定的 `experiment/run ID`。
2. 確認每台機台的 `tool model` 與 `tool version` 可唯一辨識。
3. 確認 `tool RCP` 的 Recipe ID 與 `main.RCP code` 使用相同或可對照的規則。
4. 確認 `data` 的 sample ID 能連回 run、wafer 或可追溯的量測紀錄。
5. 在公司內部維護同義欄位、單位與分類設定檔；不把真實名稱帶出公司環境。
6. 先以少量已核准的活頁簿做掃描、人工確認與匯入，再擴大批次。
