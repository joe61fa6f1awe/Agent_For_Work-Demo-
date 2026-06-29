# Delay Rules

## 固定 Demo 時間

為了讓 demo 結果穩定，目前系統時間固定為：

```text
2026-06-28 12:00
```

## 判斷公式

```text
實際耗時 = 現在時間 - 測試開始時間
標準時長 = 工時表標準時長
風險門檻 = 標準時長 * 風險門檻比例
```

## 狀態定義

- NORMAL：實際耗時小於風險門檻。
- DELAY_RISK：實際耗時大於等於風險門檻，但尚未超過標準時長。
- DELAY：實際耗時大於標準時長。
- NO_ACTIVE_TEST：沒有進行中的測試，不能判斷 active test delay。
- STANDARD_NOT_FOUND：工時表找不到標準時長，不能判斷 delay。
- DATA_CONFLICT：資料衝突，必須先人工確認。

## 優先級處理

- 高優先級 + DELAY：建議立即處理。
- 高優先級 + DELAY_RISK：建議優先關注。
- 一般 + DELAY：建議排入處理。
- 低 + DELAY_RISK：可觀察，但不必插隊。
