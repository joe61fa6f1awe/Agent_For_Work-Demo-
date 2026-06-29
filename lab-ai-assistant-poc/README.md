# 實驗室流轉與 Delay 判斷 AI 助手 PoC

本專案是一個面向實驗室產品測試流轉場景的 AI Agent PoC。目標是讓工程師用自然語言查詢 SN 位置、Delay 狀態、品項風險與工位設備資訊，不需要人工翻找多份 Excel。

## 使用方法

本專案分成兩個版本：

| 版本 | 適合用途 | 入口 |
| --- | --- | --- |
| 一般版 | 最快展示本地 Agent 能力，適合交付與 GitHub 展示 | `lab-ai-assistant-poc/scripts/local_agent.py` |
| Dify 版 | 展示可視化 Chatflow / Workflow 如何呼叫工具 API | `lab-ai-assistant-dify-poc/scripts/api_server.py` + Dify 頁面 |

建議交付時以一般版為主，Dify 版作為「可擴展到工作流平台」的補充展示。

## 一般版使用方式

一般版使用本地 Python Agent，流程是：

```text
使用者問題 -> local_agent.py -> LLM 判斷意圖 -> Python tools 查 Excel -> LLM 整理回答
```

### 1. 安裝並啟動 Ollama

本地版本預設使用 Ollama，不需要 OpenAI API key。

先確認已安裝 Ollama，並拉取模型：

```powershell
ollama pull qwen2.5:7b
ollama list
```

目前建議模型：

```text
qwen2.5:7b
```

也可以改用：

```text
llama3.1:8b
```

### 2. 用 VS Code 按 F5 執行

用 VS Code 開啟資料夾：

```text
C:\Users\Joe\Desktop\lab-ai-assistant-poc
```

按 `F5` 後選擇：

```text
Local Agent - Ollama Interactive
```

會進入互動模式，可以直接輸入問題。

也可以選擇：

```text
Local Agent - Demo Question
```

它會直接執行一個固定展示問題：

```text
ABC123 現在在哪個工位和設備上
```

F5 設定檔位於：

```text
.vscode/launch.json
```

### 3. 用 PowerShell 執行

如果不用 VS Code，也可以直接用 PowerShell：

```powershell
cd C:\Users\Joe\Desktop\lab-ai-assistant-poc
$env:AGENT_PROVIDER="ollama"
$env:OLLAMA_MODEL="qwen2.5:7b"
python scripts\local_agent.py "ABC123 現在在哪個工位和設備上"
```

不帶問題時會進入互動模式：

```powershell
python scripts\local_agent.py
```

### 4. 如果要改用 OpenAI API

若要用雲端模型，可以設定 OpenAI API key，不需要直接改程式碼：

```powershell
$env:AGENT_PROVIDER="openai"
$env:OPENAI_API_KEY="你的 API key"
$env:OPENAI_MODEL="gpt-4.1-mini"
python scripts\local_agent.py "CDE345 是不是已經超時了"
```

程式中會讀取這些環境變數：

```text
AGENT_PROVIDER
OLLAMA_MODEL
OPENAI_API_KEY
OPENAI_MODEL
```

相關邏輯在：

```text
scripts/local_agent.py
```

建議用環境變數切換模型，不要把 API key 寫死在程式碼或上傳到 GitHub。

## Dify 版使用方式

Dify 版不是另一套資料邏輯，而是把同一套 Excel 查詢能力包成 HTTP API，讓 Dify Chatflow / Workflow 可以呼叫。

流程是：

```text
Dify 對話頁面 -> HTTP Request 節點 -> 本地 API -> Excel / Python tools -> Dify 整理回答
```

### 1. 啟動 Dify Docker

Dify 官方 repo 位於：

```text
C:\Users\Joe\Desktop\dfiy-build\dify\docker
```

啟動：

```powershell
cd C:\Users\Joe\Desktop\dfiy-build\dify\docker
docker compose up -d
```

目前本機頁面使用：

```text
http://localhost:8080
```

這個帳號是在本機 Dify 頁面第一次進入時建立，不需要去 Dify 官網註冊。

### 2. 啟動本地 API

另外開一個 PowerShell：

```powershell
cd C:\Users\Joe\Desktop\lab-ai-assistant-dify-poc
python scripts\api_server.py
```

API 會啟動在：

```text
http://localhost:8000
```

因為 Dify 跑在 Docker 裡，Dify 內部要用下面這個位址呼叫 Windows 主機 API：

```text
http://host.docker.internal:8000
```

### 3. Dify 節點建議

Dify Chatflow / Workflow 可用這種結構：

```text
Start / Chat Input
  -> LLM 或 Parameter Extractor 抽取 sn、category、intent
  -> IF intent = location，呼叫 /location
  -> IF intent = delay，呼叫 /delay
  -> IF intent = delay_list，呼叫 /delay-list
  -> IF intent = area_summary，呼叫 /area-summary
  -> Answer / LLM 節點整理回答
```

HTTP Request 節點範例：

| 功能 | Method | URL |
| --- | --- | --- |
| 查 SN 位置 | GET | `http://host.docker.internal:8000/location?sn={{sn}}` |
| 查 SN Delay | GET | `http://host.docker.internal:8000/delay?sn={{sn}}` |
| 查品項風險 | GET | `http://host.docker.internal:8000/delay-list?category={{category}}&status_filter=DELAY_RISK&limit=10` |
| 查位置分布 | GET | `http://host.docker.internal:8000/area-summary?category={{category}}` |

注意：Dify 裡的 `{{sn}}`、`{{category}}` 要用 Dify 變數選擇器插入，不要只手打普通文字。

### 4. Dify 版和一般版差異

| 項目 | 一般版 | Dify 版 |
| --- | --- | --- |
| 使用入口 | VS Code / PowerShell | Dify Web UI |
| 主要展示 | 本地 Agent 自然語言查詢 | 可視化流程與 HTTP Tool 編排 |
| 資料來源 | Excel | 同一份 Excel |
| 計算邏輯 | Python tools | Python tools 透過 API 暴露 |
| 優點 | 簡單、穩定、容易放 GitHub | 展示工作流、節點、平台整合 |
| 限制 | 不夠像正式平台 | 架設 Docker 成本較高，智能程度仍取決於模型與工具設計 |

## 可展示問題

查位置：

```powershell
python scripts\local_agent.py "ABC123 現在在哪個工位和設備上"
```

查 Delay：

```powershell
python scripts\local_agent.py "CDE345 為什麼還沒好，是不是要優先處理"
```

查資料衝突：

```powershell
python scripts\local_agent.py "GHI789 現在在哪"
```

查批量風險：

```powershell
python scripts\local_agent.py "電源模組哪些快超時"
```

查品項分布：

```powershell
python scripts\local_agent.py "伺服器主板現在都分布在哪些區域"
```

## 設計流程與功能

## 專案內容

```text
lab-ai-assistant-poc/
  data/
    實驗室AI助手_模擬資料_大型版.xlsx
  scripts/
    create_mock_excel.py
    local_agent.py
  skills/
    lab_process_sop.md
    agent_answer_policy.md
    delay_rules.md
    priority_policy.md
    factory_workspace.md
    demo_questions.md
  .vscode/
    launch.json
  README.md
```

Dify 試驗版位於：

```text
lab-ai-assistant-dify-poc/
  scripts/
    api_server.py
```

## 核心設計

本專案採用：

```text
Excel 模擬現場資料
Python tools 負責查詢與計算
Ollama / OpenAI LLM 負責理解自然語言與整理回答
Markdown skills 模擬公司 SOP 與回答規則
```

設計原則：

```text
LLM 不直接猜資料
LLM 負責理解問題與選工具
Python 負責查 Excel 和計算 Delay
skills 負責約束回答口徑與業務規則
```

## 模型選型

推薦優先順序：

| 模型方案 | 適用情境 | 優點 | 限制 |
| --- | --- | --- | --- |
| Ollama + qwen2.5:7b | 本地 Demo、資料不想上雲 | 不需要 API key，可離線展示 | 工具調用與回答穩定性較弱 |
| Ollama + llama3.1:8b | 本地 Demo 替代模型 | 英文與推理能力穩定 | 中文場景可能不一定優於 qwen |
| OpenAI gpt-4.1-mini | 追求更穩定自然語言理解 | 工具選擇與回答品質較好 | 需要 API key，資料會送到雲端 |

本專案交付建議：

```text
展示時用 Ollama qwen2.5:7b
若要強調效果與穩定性，可切換 OpenAI API
```

## 模擬資料設計

資料檔：

```text
data/實驗室AI助手_模擬資料_大型版.xlsx
```

資料傾向是模擬實驗室現場常見 Excel，而不是完整 MES 系統。

包含內容：

| 類型 | 說明 |
| --- | --- |
| 待測產品資料 | SN、品項類別、產品型號、Config、測試計劃、優先級 |
| 流轉紀錄 | 產品在測試區、外觀檢查、功能檢查、報告等區域的進出時間 |
| 測試紀錄 | 測試項目、開始時間、結束時間、測試結果 |
| 工時標準 | 各產品與測試項目的標準時長與風險門檻 |
| 測試報告 | 模擬客戶報告生成狀態 |
| 工位配置 | 廠區、樓層、工位、設備、班別、負責人 |

資料規模：

```text
約 2000 筆 SN
多種產品品項
多種測試項目
多種狀態組合
```

刻意設計的狀態：

```text
NORMAL
DELAY_RISK
DELAY
DATA_CONFLICT
NO_ACTIVE_TEST
```

這樣可以展示 AI 助手不只處理正常資料，也能提示資料衝突與異常狀態。

## 品項與測試模組

模擬品項：

```text
伺服器主板
邊緣裝置
電源模組
```

測試模組：

| 模組 | 測試項目 | 主要指標 |
| --- | --- | --- |
| 環境壓力 | 高溫老化 | 高溫環境下穩定運行 |
| 環境壓力 | 溫度循環 | 低溫到高溫循環完成 |
| 電源 | 電源壓力 | 輸出電壓與電流穩定 |
| 外觀 | 外觀檢查 | 無刮傷、變形、標籤錯誤 |
| 功能 | 功能預檢 / 完整功能檢查 | 開機、I/O、通訊、感測器通過 |

## 優先級設計

資料中包含：

```text
優先級
優先級原因
```

優先級定義：

| 優先級 | 模擬原因 | 處理含義 |
| --- | --- | --- |
| 高 | 急單出貨、客戶指定樣品、重測件、重要客戶、Delay風險高 | 需要優先關注或處理 |
| 一般 | 正常排程 | 按標準流程處理 |
| 低 | 工程觀察件、備品/非急件 | 可觀察，不一定插隊 |

回答範例：

```text
CDE345 是高優先級，原因是急單出貨。
目前正在溫度循環，已超時 60 分鐘，建議優先處理。
```

## 工廠工作區設計

除了大區域，本專案也模擬更細的現場位置：

```text
廠區 -> 樓層 -> 區域 -> 工位 -> 設備
```

這讓 AI 可以回答：

```text
ABC123 目前在 A棟 3F 測試區 T-01 工位，設備為 CHB-01 高溫老化箱 1。
```

這比只回答「在測試區」更接近真實工廠現場。

## Markdown Skills

`skills/` 目錄用來模擬公司內部 SOP 與 Agent 行為規則。

| Skill | 用途 | 解決的問題 |
| --- | --- | --- |
| lab_process_sop.md | 定義實驗室流程與區域含義 | 讓 AI 理解測試、外觀、功能、報告的流轉邏輯 |
| agent_answer_policy.md | 規定回答格式與禁止亂猜 | 避免 AI 在資料不足時自行推測 |
| delay_rules.md | 定義 Delay / Risk 判斷口徑 | 統一超時與風險判斷標準 |
| priority_policy.md | 定義優先級與處理建議 | 讓 AI 能解釋為什麼某 SN 需要優先處理 |
| factory_workspace.md | 定義工位與設備回答口徑 | 讓 AI 回答到工位、設備、廠區、樓層 |
| demo_questions.md | 提供展示問題與預期結果 | 方便測試與簡報展示 |

這些 Markdown 會被 `local_agent.py` 自動讀取並注入 prompt，讓本地 AI 回答時遵循公司規則。

## Python 檔案用途

| 檔案 | 用途 |
| --- | --- |
| scripts/create_mock_excel.py | 生成模擬 Excel 資料，包括 SN、流轉、測試、工時、工位與設備 |
| scripts/local_agent.py | 本地 AI Agent 主程式，讀取 Excel 與 skills，透過 Ollama / OpenAI 回答問題 |
| scripts/api_server.py | Dify 版使用，將查詢能力包成 HTTP API |

## 目前完成度與限制

已完成：

```text
模擬資料設計
Excel 多分頁資料
Delay 判斷規則
優先級原因
工位與設備資訊
本地 Ollama Agent
Markdown skills / SOP
單一 SN 查詢
批量風險查詢
資料衝突提示
Dify HTTP API 試驗版
```

限制：

```text
資料為模擬資料，非真實 MES 系統
本地模型回答品質受模型能力影響
Dify 版主要展示工作流接入，不代表核心智能更強
尚未接入真實資料庫與權限系統
尚未實作完整告警、通知與報告自動生成
```

## 後續擴展方向

```text
接入真實 Excel / Database / MES API
封裝成 MCP server
接入 Dify / Chatflow 作為可視化入口
加入定時巡檢與 Delay Risk 通知
加入設備負載與工位瓶頸分析
加入測試報告自動生成
```
