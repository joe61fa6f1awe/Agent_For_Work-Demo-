# 實驗室 AI 助手 PoC

這是一個面向實驗室產品測試流轉場景的 AI 助手 PoC。

目標不是建立完整 MES 系統，而是用一份模擬 Excel 支撐兩個高頻問題：

1. `SN: ABC123 現在在哪？`
2. `SN: ABC123 超時了嗎？`

## 背景

實驗室流程：

```text
測試區 -> 外觀檢查 -> 功能檢查 -> 報告 -> 倉庫
```

目前各區域手工記 Excel，內容包含 SN、測試項目、時間戳與結果；另有一份工時表，規定不同測試項目的標準時長。

AI 助手的定位是：

```text
LLM 負責理解問題與生成回答
Tool / MCP 負責查 Excel
規則引擎負責判斷位置、狀態、Delay
```

不讓 LLM 直接猜答案，這樣結果比較可追溯。

## 檔案

主要資料檔：

```text
data/實驗室AI助手_模擬資料_大型版.xlsx
```

Excel 內含 5 個分頁：

| 分頁 | 對應文件 | 用途 |
| --- | --- | --- |
| 待測產品表 | 待測產品表 | 紀錄 SN、產品型號、Config、測試計劃 |
| 流轉紀錄 | 待測產品流轉紀錄 | 紀錄產品在各區域的進入與離開時間 |
| 測試紀錄 | 測試紀錄 | 紀錄測試項目、開始時間、結束時間、結果 |
| 工時表 | 工時表 | 定義測試項目的標準時長與 Delay Risk 門檻 |
| 測試報告 | 測試報告 | 模擬客戶報告的生成與提交狀態 |

輔助腳本：

```text
scripts/create_mock_excel.py
```

這個腳本用來重新產生 `實驗室AI助手_模擬資料.xlsx`。如果修改模擬資料結構，可以改這個腳本後重新生成 Excel。

## 為什麼用一個 Excel

這個任務沒有提供真實資料集，只有業務場景與功能要求。因此 PoC 階段先建立一份模擬 Excel。

選擇一個 Excel、多個分頁的原因：

1. 貼近現場：題目本身就是各區域手工記 Excel。
2. 方便展示：打開一個檔案就能看到所有資料。
3. 範圍可控：今天可以完成，不需要先做資料庫或後台。
4. 容易擴展：未來每個分頁都能對應到 SQL table、MES API 或 MCP resource。

## 測試模組與指標

PoC 不需要設計太多產品，否則會分散重點。這裡只保留三類產品：

| 產品型號 | Config | 測試計劃 |
| --- | --- | --- |
| 伺服器主板-X1 | CFG-A | 基礎老化測試 |
| 邊緣裝置-P2 | CFG-B | 環境完整測試 |
| 電源模組-M3 | CFG-C | 電源完整測試 |

測試項目設計：

| 測試模組 | 測試項目 | 主要指標 |
| --- | --- | --- |
| 環境壓力 | 高溫老化 | 55C 高溫穩定運行 |
| 環境壓力 | 溫度循環 | -10C 到 60C 循環完成 |
| 電源 | 電源壓力 | 輸出電壓與電流穩定 |
| 外觀 | 外觀檢查 | 無刮傷、變形、標籤錯誤 |
| 功能 | 功能預檢 | 開機與基本接口通過 |
| 功能 | 完整功能檢查 | 通訊、感測器、I/O 通過 |

這些不是 QA/QC 後段抽檢，而是出貨前的硬體測試與流轉管理場景。


## 優先級設計

`待測產品表` 內有兩個欄位：

```text
優先級
優先級原因
```

優先級不是單純裝飾欄位，而是用來模擬現場工程師判斷處理順序的依據。

| 優先級 | 模擬原因 | 說明 |
| --- | --- | --- |
| 高 | 急單出貨 | 客戶要求短時間內完成測試或出貨 |
| 高 | 客戶指定樣品 | 業務、客戶或主管指定追蹤的樣品 |
| 高 | 重測件 | 前一次測試失敗，修復後需要優先重測 |
| 高 | 重要客戶 | 關鍵客戶或高影響力專案 |
| 高 | Delay風險高 | 已接近或可能超過標準工時，需要提前處理 |
| 一般 | 正常排程 | 按照標準實驗室流程處理 |
| 低 | 工程觀察件 | 用於工程觀察，不直接影響當前出貨 |
| 低 | 備品/非急件 | 沒有近期交付壓力 |

固定 demo case 範例：

| SN | 優先級 | 優先級原因 |
| --- | --- | --- |
| ABC123 | 高 | 客戶指定樣品 |
| CDE345 | 高 | 急單出貨 |
| EFG567 | 高 | Delay風險高 |
| BCD234 | 一般 | 正常排程 |
| HIJ890 | 低 | 工程觀察件 |

Agent 回答時若查到優先級與原因，應一併說明。例如：

```text
CDE345 是高優先級，原因是急單出貨。
目前正在溫度循環，已超時 60 分鐘，建議優先處理。
```
## 場景一：查位置

工程師問：

```text
SN: ABC123 現在在哪？
```

判斷邏輯：

```text
1. 到「流轉紀錄」查指定 SN
2. 找出「離開時間」為空的紀錄
3. 如果只有一筆，該區域就是目前位置
4. 用現在時間 - 進入時間，計算停留時間
5. 再查「測試紀錄」補充目前測試狀態
```

回答範例：

```text
ABC123 目前在測試區，正在進行高溫老化。
進入時間為 09:00，目前已停留 180 分鐘。
```

異常處理：

```text
如果同一 SN 有兩筆以上離開時間為空的流轉紀錄，代表資料衝突，不能直接回答位置。
```

## 場景二：查 Delay

工程師問：

```text
SN: ABC123 超時了嗎？
```

判斷邏輯：

```text
1. 到「測試紀錄」找結束時間為空的測試項目
2. 到「待測產品表」取得產品型號與 Config
3. 用 產品型號 + Config + 測試項目 到「工時表」查標準時長
4. 計算 實際耗時 = 現在時間 - 開始時間
5. 比對標準時長與風險門檻
```

Delay 規則：

```text
實際耗時 > 標準時長 -> Delay
實際耗時 >= 標準時長 * 風險門檻比例 -> Delay Risk
其他 -> Normal
```

Demo 固定現在時間：

```text
2026-06-28 12:00
```

固定時間的原因是讓 demo 結果穩定，不會因為實際執行時間不同而改變。

## Demo Case

| SN | 設計目的 | 預期狀態 |
| --- | --- | --- |
| ABC123 | 正常測試中 | 在測試區，高溫老化，未超時 |
| BCD234 | 接近標準時長 | 在外觀檢查，Delay Risk |
| CDE345 | 已超時 | 在測試區，溫度循環，Delay |
| DEF456 | 多筆歷史紀錄 | 在功能檢查，完整功能檢查中，未超時 |
| EFG567 | 長時間壓力測試 | 在測試區，電源壓力，Delay Risk |
| FGH678 | 正常壓力測試 | 在測試區，電源壓力，未超時 |
| GHI789 | 資料衝突 | 測試區與外觀檢查都未離開，需人工確認 |
| HIJ890 | 流轉歷史不完整 | 已到報告階段，但前序流轉缺失 |

## Agent / MCP Tool 建議

後續若要做 100 到 200 行 agent，可以先做這幾個工具函式：

```text
get_product(sn)
get_current_location(sn)
get_current_test(sn)
get_standard_duration(product_model, config, test_item)
check_delay(sn)
validate_flow_records(sn)
```

AI 助手回答時應該附上依據，例如目前區域、開始時間、標準時長、已耗時，避免只給結論。


## 可執行 LLM Agent Demo

本專案的主要入口是：

```text
scripts/local_agent.py
```

這個版本不是 keyword-based demo，而是 LLM tool-calling agent。

運作方式：

```text
人類自然語言問題
  -> LLM 判斷要查位置、Delay、品項清單或位置分布
  -> LLM 呼叫 Python tools
  -> Python tools 讀 Excel 並計算狀態
  -> LLM 根據工具結果回答
```

重點：LLM 負責理解問題與選工具；位置、工時、Delay 計算仍由 Python 工具根據 Excel 完成。

### 啟用方式

必須先設定 OpenAI API key：

```powershell
$env:OPENAI_API_KEY="你的 API key"
$env:OPENAI_MODEL="gpt-4.1-mini"
```

然後執行：

```powershell
python scripts\local_agent.py "幫我看一下 ABC123 到底卡在哪"
python scripts\local_agent.py "CDE345 怎麼還沒好，是不是超時了"
python scripts\local_agent.py "這批電源模組哪幾台快超時"
python scripts\local_agent.py "主板現在都分布在哪些區域"
python scripts\local_agent.py "邊緣裝置"
```

如果不帶問題直接執行，會進入互動模式：

```powershell
python scripts\local_agent.py
```

### Agent 可用工具

LLM 可以自行選擇以下工具：

```text
get_current_location(sn)
check_delay(sn)
list_delay_items(category, status_filter, limit)
area_summary(category)
product_overview(category)
get_supported_categories()
```

這些工具未來可以直接包成 MCP tools。MCP 階段只是把同樣能力從本地 Python 函式包成 server，讓 Dify、Claude、ChatGPT 或內部 Copilot 呼叫。

### 為什麼不能只靠 keyword

實際工程師不會固定問：`SN: ABC123 現在在哪？`

他們可能會問：

```text
幫我看一下 ABC123 卡住沒
這批電源模組哪幾台快超時
主板現在是不是很多還在測試區
CDE345 為什麼還沒出去
```

所以 production 方案不能依賴本地 keyword 覆蓋率。這個版本改成由 LLM 理解自然語言，再用工具查資料與計算。
## 它怎麼接上 Agent / MCP

現在的 `local_agent.py` 已經把核心能力拆成工具函式：

```text
get_product(sn)
get_current_location(sn)
get_current_test(sn)
check_delay(sn)
validate_flow_records(sn)
```

這些函式就是未來 MCP tools 的內核。

PoC 階段：

```text
使用者問題 -> local_agent.py -> Python 工具函式 -> Excel -> 回答
```

MCP 階段：

```text
ChatGPT / Claude / Dify
  -> MCP client
  -> MCP server
  -> tools/call: 查詢SN位置 / 查詢SN是否超時
  -> Excel / Database
  -> 結構化結果
  -> LLM 整理回答
```

也就是說，MCP 不會自動開一個新的 Codex session 來處理問題。MCP 的角色是讓 Agent 可以呼叫你暴露出來的工具。Codex 可以幫你寫與測試這些工具，但實際執行時通常是由 Agent 平台呼叫 MCP server。

如果要把目前程式改成 MCP server，主要是把工具函式包成類似下面的 tool：

```text
Tool: 查詢SN位置
Input: { "sn": "ABC123" }
Output: { "area": "測試區", "elapsed_minutes": 180, "current_test": "高溫老化" }

Tool: 查詢SN是否超時
Input: { "sn": "CDE345" }
Output: { "status": "DELAY", "elapsed_minutes": 240, "standard_minutes": 180 }
```


## VS Code / Codex Agent 的角色

VS Code 或 Codex agent 適合用來：

```text
1. 開發與修改工具程式
2. 讀取專案資料與測試 agent 行為
3. 幫忙生成 MCP server、Dify workflow 或 API wrapper
4. 協助 debug 與補測試案例
```

但它不應該被設計成實驗室現場長期使用的 runtime。

長期方案應該是：

```text
Dify / ChatGPT / Claude / 內部 Copilot
  -> 呼叫 MCP server 或 API
  -> API 讀 Excel / Database / MES
  -> 回傳結構化狀態
```

Codex 是開發助手，不是現場工程師每天查 SN 的正式入口。

## 大型模擬資料

目前大型 Excel 包含約 2000 個 SN，並加入 `品項類別` 欄位：

```text
伺服器主板
邊緣裝置
電源模組
```

資料中刻意排列組合多種重複狀態：

```text
NORMAL
DELAY_RISK
DELAY
DATA_CONFLICT
NO_ACTIVE_TEST
```

這樣可以測試 agent 在較大資料量下是否能處理：

```text
單一 SN 查詢
品項類別查詢
批量 Delay / Risk 清單
位置分布統計
資料衝突提示
```
## 重新產生 Excel

```bash
python scripts/create_mock_excel.py
```





## Dify HTTP API 接入

Dify 試驗版新增本地 HTTP API：

```text
scripts/api_server.py
```

它把 Excel 查詢與 Delay 規則包成 HTTP 端點，給 Dify HTTP Tool / Workflow 呼叫。

### 啟動 API

在 PowerShell 執行：

```powershell
cd C:\Users\Joe\Desktop\lab-ai-assistant-dify-poc
python scripts\api_server.py
```

API 會啟動在：

```text
http://localhost:8000
```

如果 Dify 跑在 Docker 裡，Dify 內部要用這個 URL 呼叫 Windows 主機 API：

```text
http://host.docker.internal:8000
```

已驗證 Dify `api` container 可以成功訪問：

```text
http://host.docker.internal:8000/health
```

### API 端點

| 功能 | Method | URL |
| --- | --- | --- |
| 健康檢查 | GET | `/health` |
| 查 SN 位置 | GET | `/location?sn=ABC123` |
| 查 SN Delay | GET | `/delay?sn=CDE345` |
| 查 Delay / Risk 清單 | GET | `/delay-list?category=電源模組&status_filter=DELAY_RISK&limit=10` |
| 查位置分布 | GET | `/area-summary?category=伺服器主板` |
| 查品項概要 | GET | `/product-overview?category=邊緣裝置` |
| 查可用品項 | GET | `/categories` |

### Dify HTTP Tool 設定建議

在 Dify Workflow / Chatflow 裡，可以建立 HTTP Request tool：

查位置：

```text
Method: GET
URL: http://host.docker.internal:8000/location
Query:
  sn = {{sn}}
```

查 Delay：

```text
Method: GET
URL: http://host.docker.internal:8000/delay
Query:
  sn = {{sn}}
```

查品項 Delay Risk：

```text
Method: GET
URL: http://host.docker.internal:8000/delay-list
Query:
  category = {{category}}
  status_filter = DELAY_RISK
  limit = 10
```

查品項位置分布：

```text
Method: GET
URL: http://host.docker.internal:8000/area-summary
Query:
  category = {{category}}
```

### 建議 Dify Workflow

```text
Start / Chat Input
  -> LLM 或 Parameter Extractor 抽取 sn、category、intent
  -> IF intent = location，呼叫 /location
  -> IF intent = delay，呼叫 /delay
  -> IF intent = delay_list，呼叫 /delay-list
  -> IF intent = area_summary，呼叫 /area-summary
  -> LLM 節點根據 API JSON 整理回答
```

### 測試指令

```powershell
Invoke-RestMethod -Uri 'http://localhost:8000/location?sn=ABC123'
Invoke-RestMethod -Uri 'http://localhost:8000/delay?sn=CDE345'
Invoke-RestMethod -Uri 'http://localhost:8000/delay-list?category=%E9%9B%BB%E6%BA%90%E6%A8%A1%E7%B5%84&status_filter=DELAY_RISK&limit=3'
```

## Skills / SOP 同步

Dify 試驗分支也包含 `skills/` Markdown，用來模擬公司內部 SOP 與 Agent 行為規則。

目前包含：

| 檔案 | 用途 |
| --- | --- |
| `skills/lab_process_sop.md` | 實驗室流程與區域定義 |
| `skills/agent_answer_policy.md` | 回答格式、禁止亂猜、資料衝突處理 |
| `skills/delay_rules.md` | Delay / Delay Risk / Normal 判斷規則 |
| `skills/priority_policy.md` | 高、一般、低優先級規則 |
| `skills/factory_workspace.md` | 廠區、樓層、工位、設備回答規則 |
| `skills/demo_questions.md` | 展示問題與預期結果 |

`local_agent.py` 啟動時會讀取 `skills/*.md`，並注入 LLM / Ollama prompt。Dify 的 `api_server.py` 透過同一套 `LabDataTools` 查 Excel，因此 API 回傳也會包含工位、設備、優先級等欄位。

## 工位與設備欄位

Dify 試驗版 Excel 已同步新增：

```text
工位配置表
```

`流轉紀錄` 也新增：

```text
工位
```

因此 `/location` API 會回傳：

```json
{
  "area": "測試區",
  "workstation": "T-01",
  "factory_building": "A棟",
  "floor": "3F",
  "equipment_id": "CHB-01",
  "equipment_name": "高溫老化箱 1",
  "shift": "早班",
  "owner": "E001"
}
```

Dify Answer / LLM 節點可以把這些欄位整理成：

```text
ABC123 目前在 A棟 3F 測試區 T-01 工位，設備為 CHB-01 高溫老化箱 1。
```
