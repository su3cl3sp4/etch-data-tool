# Generic TCAD Preprocessing Export

本輸出不是任何 TCAD 供應商格式。CSV/JSON 每筆包含 category、field、value、unit、source、confidence、is_missing、is_estimated、is_human_verified。

- `process_input`：一般條件候選。
- `measurement_target`：名稱含 CD、depth、angle、rate 的候選量測。
- 推估值目前一律為 false；程式不會自行補值。
- human verified 只有明確 approved 才為 true。
- source 組合檔名、工作表、block 與 cell coordinate。

