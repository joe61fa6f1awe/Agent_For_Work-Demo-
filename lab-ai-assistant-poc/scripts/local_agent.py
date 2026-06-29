from __future__ import annotations

import json
import urllib.request
import os
import sys
from collections import Counter
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Callable

from openpyxl import load_workbook

BASE_DIR = Path(__file__).resolve().parents[1]
LARGE_EXCEL = BASE_DIR / "data" / "實驗室AI助手_模擬資料_大型版.xlsx"
DEFAULT_EXCEL = BASE_DIR / "data" / "實驗室AI助手_模擬資料.xlsx"
EXCEL_PATH = LARGE_EXCEL if LARGE_EXCEL.exists() else DEFAULT_EXCEL
DEMO_NOW = datetime.strptime("2026-06-28 12:00", "%Y-%m-%d %H:%M")
SUPPORTED_CATEGORIES = ["伺服器主板", "邊緣裝置", "電源模組"]


    # 讀取 skills 目錄下的 Markdown，作為 Agent 的 SOP、判斷規則與回答約束。
    # 這些內容會被放進 prompt，讓 LLM 回答時遵循實驗室規則。
def load_skill_context() -> str:
    skills_dir = BASE_DIR / "skills"
    if not skills_dir.exists():
        return ""
    parts: list[str] = []
    for skill_file in sorted(skills_dir.glob("*.md")):
        try:
            parts.append(f"\n## {skill_file.name}\n" + skill_file.read_text(encoding="utf-8"))
        except OSError:
            continue
    return "\n".join(parts).strip()


SKILL_CONTEXT = load_skill_context()

@dataclass
class ToolResult:
    status: str
    message: str
    data: dict[str, Any]

    def to_dict(self) -> dict[str, Any]:
        return {"status": self.status, "message": self.message, "data": self.data}


def load_sheet(sheet_name: str) -> list[dict[str, Any]]:
    wb = load_workbook(EXCEL_PATH, data_only=True, read_only=True)
    ws = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))
    headers = [str(h) for h in rows[0]]
    records: list[dict[str, Any]] = []
    for row in rows[1:]:
        records.append({headers[i]: row[i] if i < len(row) else None for i in range(len(headers))})
    return records


def parse_time(value: Any) -> datetime | None:
    if value in (None, ""):
        return None
    if isinstance(value, datetime):
        return value
    return datetime.strptime(str(value), "%Y-%m-%d %H:%M")


def minutes_between(start: Any, end: datetime = DEMO_NOW) -> int:
    start_dt = parse_time(start)
    if not start_dt:
        return 0
    return int((end - start_dt).total_seconds() // 60)

  # 將 Excel 分頁載入成記憶體資料結構。
  # PoC 階段使用 Excel 模擬現場資料，未來可替換成資料庫或 MES API。
class LabDataTools:
    """Deterministic tools. The LLM may choose tools, but these functions own facts."""

    def __init__(self) -> None:
        self.products = load_sheet("待測產品表")
        self.flows = load_sheet("流轉紀錄")
        self.tests = load_sheet("測試紀錄")
        self.standards = load_sheet("工時表")
        self.workstations = load_sheet("工位配置表") if "工位配置表" in load_workbook(EXCEL_PATH, read_only=True).sheetnames else []


    def get_workstation(self, workstation_id: str | None) -> dict[str, Any] | None:
        if not workstation_id:
            return None
        return next((r for r in self.workstations if r.get("工位") == workstation_id), None)
    def get_supported_categories(self) -> dict[str, Any]:
        return {"categories": SUPPORTED_CATEGORIES, "note": "若使用者只提供品項類別，請反問要查位置分布、Delay 清單，還是指定 SN。"}

    def get_product(self, sn: str) -> ToolResult:
        sn = sn.upper().strip()
        product = next((r for r in self.products if str(r["SN"]).upper() == sn), None)
        if not product:
            return ToolResult("SN_NOT_FOUND", f"找不到 SN {sn} 的待測產品資料。", {"sn": sn})
        return ToolResult("OK", "找到產品資料。", product)

    def _active_flow_records(self, sn: str) -> list[dict[str, Any]]:
        sn = sn.upper().strip()
        return [r for r in self.flows if str(r["SN"]).upper() == sn and not r.get("離開時間")]

    def _active_test_records(self, sn: str) -> list[dict[str, Any]]:
        sn = sn.upper().strip()
        return [r for r in self.tests if str(r["SN"]).upper() == sn and not r.get("結束時間")]
    
  # 查詢指定 SN 目前所在位置。
  # 判斷方式是從流轉紀錄中找「離開時間為空」的紀錄。
  # 若同一 SN 有多筆未離開紀錄，代表人工 Excel 資料可能衝突，不直接猜位置。
    def get_current_location(self, sn: str) -> ToolResult:
        sn = sn.upper().strip()
        product = self.get_product(sn)
        if product.status != "OK":
            return product

        active = self._active_flow_records(sn)
        if len(active) > 1:
            areas = [r["區域"] for r in active]
            return ToolResult(
                "DATA_CONFLICT",
                f"{sn} 的流轉紀錄存在衝突：{', '.join(areas)} 都沒有離開時間。",
                {"sn": sn, "category": product.data.get("品項類別"), "active_areas": areas},
            )
        if not active:
            return ToolResult("NO_ACTIVE_LOCATION", f"{sn} 沒有未離開的流轉紀錄。", {"sn": sn, "category": product.data.get("品項類別")})

        flow = active[0]
        active_tests = self._active_test_records(sn)
        current_test = active_tests[0]["測試項目"] if len(active_tests) == 1 else None
        workstation = self.get_workstation(flow.get("工位"))
        return ToolResult(
            "OK",
            f"{sn} 目前在{flow['區域']}，已停留 {minutes_between(flow['進入時間'])} 分鐘。",
            {
                "sn": sn,
                "category": product.data.get("品項類別"),
                "product_model": product.data.get("產品型號"),
                "priority": product.data.get("優先級"),
                "priority_reason": product.data.get("優先級原因"),
                "area": flow["區域"],
                "workstation": flow.get("工位"),
                "factory_building": workstation.get("廠區") if workstation else None,
                "floor": workstation.get("樓層") if workstation else None,
                "equipment_id": workstation.get("設備編號") if workstation else None,
                "equipment_name": workstation.get("設備名稱") if workstation else None,
                "shift": workstation.get("負責班別") if workstation else None,
                "owner": workstation.get("負責人") if workstation else None,
                "entered_at": flow["進入時間"],
                "elapsed_minutes": minutes_between(flow["進入時間"]),
                "current_test": current_test,
                "note": flow.get("備註"),
            },
        )

    def get_current_test(self, sn: str) -> ToolResult:
        sn = sn.upper().strip()
        product = self.get_product(sn)
        if product.status != "OK":
            return product

        active = self._active_test_records(sn)
        if len(active) > 1:
            items = [r["測試項目"] for r in active]
            return ToolResult("DATA_CONFLICT", f"{sn} 同時有多個未結束測試：{', '.join(items)}。", {"sn": sn, "active_tests": items})
        if not active:
            return ToolResult("NO_ACTIVE_TEST", f"{sn} 目前沒有進行中的測試。", {"sn": sn, "category": product.data.get("品項類別")})

        test = active[0]
        return ToolResult(
            "OK",
            f"{sn} 目前正在進行{test['測試項目']}，已執行 {minutes_between(test['開始時間'])} 分鐘。",
            {
                "sn": sn,
                "category": product.data.get("品項類別"),
                "product_model": product.data.get("產品型號"),
                "priority": product.data.get("優先級"),
                "priority_reason": product.data.get("優先級原因"),
                "config": product.data.get("Config"),
                "test_item": test["測試項目"],
                "started_at": test["開始時間"],
                "elapsed_minutes": minutes_between(test["開始時間"]),
                "note": test.get("備註"),
            },
        )
    
  # 查詢指定 SN 是否 Delay。
  # 先找目前進行中的測試項目，再用產品型號、Config、測試項目去工時表查標準時長。
  # 最後用已耗時與標準時長、風險門檻比較，得出 Normal / Delay_Risk / Delay
  # Normal / Delay / Delay_Risk的狀態在MD有說明給Agent
    def check_delay(self, sn: str) -> ToolResult:
        sn = sn.upper().strip()
        product = self.get_product(sn)
        if product.status != "OK":
            return product
        test = self.get_current_test(sn)
        if test.status != "OK":
            return test

        standard = next(
            (
                r
                for r in self.standards
                if r["產品型號"] == product.data["產品型號"]
                and r["Config"] == product.data["Config"]
                and r["測試項目"] == test.data["test_item"]
            ),
            None,
        )
        if not standard:
            return ToolResult(
                "STANDARD_NOT_FOUND",
                f"工時表找不到 {product.data['產品型號']} / {product.data['Config']} / {test.data['test_item']} 的標準時長。",
                {"sn": sn, "test": test.data},
            )

        elapsed = int(test.data["elapsed_minutes"])
        standard_minutes = int(standard["標準時長_分鐘"])
        risk_minutes = int(standard_minutes * float(standard["風險門檻比例"]))
        if elapsed > standard_minutes:
            status = "DELAY"
            message = f"{sn} 已超時 {elapsed - standard_minutes} 分鐘。"
        elif elapsed >= risk_minutes:
            status = "DELAY_RISK"
            message = f"{sn} 尚未超時，但已達 Delay Risk，距離標準時長剩 {standard_minutes - elapsed} 分鐘。"
        else:
            status = "NORMAL"
            message = f"{sn} 目前未超時，距離標準時長剩 {standard_minutes - elapsed} 分鐘。"

        return ToolResult(
            status,
            message,
            {
                "sn": sn,
                "category": product.data.get("品項類別"),
                "product_model": product.data["產品型號"],
                "priority": product.data.get("優先級"),
                "priority_reason": product.data.get("優先級原因"),
                "config": product.data["Config"],
                "test_item": test.data["test_item"],
                "module": standard["測試模組"],
                "primary_metric": standard["主要指標"],
                "started_at": test.data["started_at"],
                "elapsed_minutes": elapsed,
                "standard_minutes": standard_minutes,
                "risk_minutes": risk_minutes,
            },
        )

    def _iter_products(self, category: str | None = None):
        for product in self.products:
            if category and product.get("品項類別") != category:
                continue
            yield product
    # 查詢某一品項類別下 Delay 或 Delay Risk 的 SN 清單。
    # 用於回答「電源模組哪些快超時」這類批量風險問題。
    def list_delay_items(self, category: str | None = None, status_filter: str | None = None, limit: int = 10) -> dict[str, Any]:
        if category not in SUPPORTED_CATEGORIES:
            category = None
        limit = max(1, min(int(limit or 10), 30))
        allowed = {"DELAY", "DELAY_RISK", "NORMAL", "NO_ACTIVE_TEST", "DATA_CONFLICT", "STANDARD_NOT_FOUND", "SN_NOT_FOUND"}
        if status_filter and status_filter not in allowed:
            status_filter = None

        items: list[dict[str, Any]] = []
        counts: Counter[str] = Counter()
        for product in self._iter_products(category):
            sn = product["SN"]
            delay = self.check_delay(sn)
            counts[delay.status] += 1
            if status_filter and delay.status != status_filter:
                continue
            if not status_filter and delay.status not in {"DELAY", "DELAY_RISK"}:
                continue
            item = {
                "sn": sn,
                "category": product.get("品項類別"),
                "status": delay.status,
                "message": delay.message,
                "priority": product.get("優先級"),
                "priority_reason": product.get("優先級原因"),
                "test_item": delay.data.get("test_item"),
                "elapsed_minutes": delay.data.get("elapsed_minutes"),
                "standard_minutes": delay.data.get("standard_minutes"),
            }
            items.append(item)

        items.sort(key=lambda x: (0 if x["status"] == "DELAY" else 1, -(x.get("elapsed_minutes") or 0)))
        return {
            "scope": category or "全部品項",
            "counts": dict(counts),
            "returned": items[:limit],
            "matched_count": len(items),
        }


    # 統計某一品項目前分布在哪些區域。
    # 用於回答「伺服器主板現在都分布在哪些區域」這類管理視角問題。
    def area_summary(self, category: str | None = None) -> dict[str, Any]:
        if category not in SUPPORTED_CATEGORIES:
            category = None
        counter: Counter[str] = Counter()
        examples: dict[str, list[str]] = {}
        for product in self._iter_products(category):
            sn = product["SN"]
            active = self._active_flow_records(sn)
            if len(active) > 1:
                area = "資料衝突"
            elif len(active) == 1:
                area = active[0]["區域"]
            else:
                area = "無目前位置"
            counter[area] += 1
            examples.setdefault(area, [])
            if len(examples[area]) < 3:
                examples[area].append(sn)
        return {"scope": category or "全部品項", "areas": dict(counter), "examples": examples}

    def product_overview(self, category: str | None = None) -> dict[str, Any]:
        if category not in SUPPORTED_CATEGORIES:
            category = None
        total = 0
        priority_counts: Counter[str] = Counter()
        models: Counter[str] = Counter()
        for product in self._iter_products(category):
            total += 1
            priority_counts[str(product.get("優先級"))] += 1
            models[str(product.get("產品型號"))] += 1
        return {"scope": category or "全部品項", "total": total, "priority_counts": dict(priority_counts), "models": dict(models)}

  # 給 LLM 使用的工具定義。
  # Agent 不直接讀 Excel，而是透過這些工具取得可追溯的結構化結果。
TOOL_SCHEMAS = [
    {
        "type": "function",
        "function": {
            "name": "get_supported_categories",
            "description": "列出可查詢的品項類別。當使用者說主板、電源、邊緣裝置等模糊名稱時可先用這個工具確認範圍。",
            "parameters": {"type": "object", "properties": {}, "additionalProperties": False},
        },
    },
    {
        "type": "function",
        "function": {
            "name": "get_current_location",
            "description": "查詢單一 SN 目前所在區域、停留時間與目前測試。適合處理：在哪、卡在哪、現在到哪、位置、狀態。",
            "parameters": {
                "type": "object",
                "properties": {"sn": {"type": "string", "description": "產品序號，例如 ABC123"}},
                "required": ["sn"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "check_delay",
            "description": "查詢單一 SN 是否超時或有 Delay Risk。適合處理：超時、delay、快不快超時、為什麼還沒好。",
            "parameters": {
                "type": "object",
                "properties": {"sn": {"type": "string", "description": "產品序號，例如 CDE345"}},
                "required": ["sn"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "list_delay_items",
            "description": "查詢某品項或全部品項的 Delay / Delay Risk 清單與統計。適合處理：哪些超時、哪幾台快超時、風險清單、delay 排行。",
            "parameters": {
                "type": "object",
                "properties": {
                    "category": {"type": ["string", "null"], "enum": ["伺服器主板", "邊緣裝置", "電源模組", None]},
                    "status_filter": {"type": ["string", "null"], "enum": ["DELAY", "DELAY_RISK", "NORMAL", "NO_ACTIVE_TEST", "DATA_CONFLICT", "STANDARD_NOT_FOUND", None]},
                    "limit": {"type": "integer", "minimum": 1, "maximum": 30},
                },
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "area_summary",
            "description": "統計某品項或全部品項目前分布在哪些區域。適合處理：都在哪、位置分布、多少在測試區。",
            "parameters": {
                "type": "object",
                "properties": {"category": {"type": ["string", "null"], "enum": ["伺服器主板", "邊緣裝置", "電源模組", None]}},
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "product_overview",
            "description": "查詢某品項或全部品項的數量、優先級、產品型號概要。適合使用者只問某品項概況。",
            "parameters": {
                "type": "object",
                "properties": {"category": {"type": ["string", "null"], "enum": ["伺服器主板", "邊緣裝置", "電源模組", None]}},
                "additionalProperties": False,
            },
        },
    },
]
  # 呼叫 Ollama 本地模型。
  # 本地模型適合 PoC 與資料不出內網的場景，但工具調用穩定性可能不如雲端模型
  # 本地需先安裝Ollama模型才可使用
def ollama_tool_schemas() -> list[dict[str, Any]]:
    return [schema["function"] for schema in TOOL_SCHEMAS]


def system_prompt() -> str:
    return (
        "你是實驗室流轉與 Delay 查詢 Agent。背景：實驗室按 測試區 -> 外觀檢查 -> 功能檢查 -> 報告 -> 倉庫 流轉，"
        "資料存在 Excel 的待測產品表、流轉紀錄、測試紀錄、工時表、測試報告分頁。"
        "使用者會用自然語言亂問問題。你必須自己判斷是否需要呼叫工具，不要要求使用者使用固定句式。"
        "所有位置、測試、Delay、統計都必須來自工具結果，不能憑空猜。"
        "若使用者只提供品項類別但沒有說想查什麼，請用自然語言反問：要查位置分布、Delay 清單，還是指定 SN。"
        "回答要簡短、工程師可讀，並附上關鍵依據，例如區域、工位、廠區、樓層、設備、測試項目、已耗時、標準時長、狀態。若工具結果包含優先級與優先級原因，也要一起說明。"
        "Demo 固定現在時間是 2026-06-28 12:00。"
        "以下是公司內部 SOP / skill，回答時必須遵守："
        + SKILL_CONTEXT
    )
class LLMLabAgent:
    def __init__(self) -> None:
        self.tools = LabDataTools()
        self.tool_map: dict[str, Callable[..., Any]] = {
            "get_supported_categories": self.tools.get_supported_categories,
            "get_current_location": lambda sn: self.tools.get_current_location(sn).to_dict(),
            "check_delay": lambda sn: self.tools.check_delay(sn).to_dict(),
            "list_delay_items": self.tools.list_delay_items,
            "area_summary": self.tools.area_summary,
            "product_overview": self.tools.product_overview,
        }

    def provider(self) -> str:
        configured = os.getenv("AGENT_PROVIDER", "").strip().lower()
        if configured in {"openai", "ollama"}:
            return configured
        if os.getenv("OPENAI_API_KEY"):
            return "openai"
        return "ollama"

    def answer(self, question: str) -> str:
        provider = self.provider()
        if provider == "openai":
            if not os.getenv("OPENAI_API_KEY"):
                return "AGENT_PROVIDER=openai，但沒有設定 OPENAI_API_KEY。"
            return self.answer_openai(question)
        if provider == "ollama":
            return self.answer_ollama(question)
        return f"未知 provider：{provider}"

    def _call_tool(self, name: str, args: dict[str, Any]) -> dict[str, Any]:
        func = self.tool_map.get(name)
        if not func:
            return {"status": "TOOL_NOT_FOUND", "message": f"未知工具：{name}"}
        try:
            return func(**args)
        except Exception as exc:
            return {"status": "TOOL_ERROR", "message": f"工具 {name} 執行失敗：{type(exc).__name__}: {exc}"}

    def answer_openai(self, question: str) -> str:
        from openai import OpenAI

        client = OpenAI()
        model = os.getenv("OPENAI_MODEL", "gpt-4.1-mini")
        messages: list[dict[str, Any]] = [
            {"role": "system", "content": system_prompt()},
            {"role": "user", "content": question},
        ]

        for _ in range(6):
            response = client.chat.completions.create(
                model=model,
                messages=messages,
                tools=TOOL_SCHEMAS,
                tool_choice="auto",
                temperature=0,
            )
            msg = response.choices[0].message
            messages.append(msg.model_dump(exclude_none=True))

            if not msg.tool_calls:
                return msg.content or "沒有產生回答。"

            for call in msg.tool_calls:
                result = self._call_tool(call.function.name, json.loads(call.function.arguments or "{}"))
                messages.append(
                    {
                        "role": "tool",
                        "tool_call_id": call.id,
                        "content": json.dumps(result, ensure_ascii=False, default=str),
                    }
                )
        return "工具呼叫次數過多，請把問題縮小一點，例如指定 SN 或品項類別。"

    def ollama_chat(self, messages: list[dict[str, Any]], tools: list[dict[str, Any]] | None = None) -> dict[str, Any]:
        url = os.getenv("OLLAMA_HOST", "http://127.0.0.1:11434").rstrip("/") + "/api/chat"
        model = os.getenv("OLLAMA_MODEL", "qwen2.5:7b")
        payload: dict[str, Any] = {
            "model": model,
            "messages": messages,
            "stream": False,
            "options": {"temperature": 0},
        }
        if tools is not None:
            payload["tools"] = tools
        request = urllib.request.Request(
            url,
            data=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        try:
            with urllib.request.urlopen(request, timeout=120) as response:
                return json.loads(response.read().decode("utf-8"))
        except Exception as exc:
            return {"error": f"Ollama 呼叫失敗：{type(exc).__name__}: {exc}"}

    def plan_ollama_tool(self, question: str) -> dict[str, Any]:
        prompt = f"""
你是實驗室 AI Agent 的工具規劃器。資料在 Excel，不在你的上下文裡；你必須選工具查資料，不要猜。\n\n公司內部 SOP / skill：\n{SKILL_CONTEXT}
請只輸出 JSON，不要解釋。

判斷規則：
- 問 卡在哪、在哪、到哪、位置、還沒出去、目前狀態 -> get_current_location。
- 問 超時、delay、快不快超時、為什麼還沒好 -> check_delay。
- 問 哪些、哪幾台、一批、清單、排行 + 超時/風險 -> list_delay_items。
- 問 分布、都在哪些區域、多少在測試區 -> area_summary。

可用工具：
1. get_current_location args={{"sn":"ABC123"}}
2. check_delay args={{"sn":"CDE345"}}
3. list_delay_items args={{"category":"電源模組","status_filter":"DELAY_RISK","limit":10}}
4. area_summary args={{"category":"伺服器主板"}}
5. product_overview args={{"category":"邊緣裝置"}}
6. get_supported_categories args={{}}

category 只能是 伺服器主板、邊緣裝置、電源模組 或 null。
status_filter 可為 DELAY、DELAY_RISK、NORMAL、DATA_CONFLICT、NO_ACTIVE_TEST 或 null。
若只提供品項且沒說要查什麼，tool=get_supported_categories，讓回答反問使用者要查位置分布、Delay 清單，還是指定 SN。

範例：
幫我看一下 ABC123 到底卡在哪 -> {{"tool":"get_current_location","args":{{"sn":"ABC123"}}}}
CDE345 怎麼還沒好是不是超時 -> {{"tool":"check_delay","args":{{"sn":"CDE345"}}}}
這批電源模組哪幾台快超時 -> {{"tool":"list_delay_items","args":{{"category":"電源模組","status_filter":"DELAY_RISK","limit":10}}}}
主板現在都在哪些區域 -> {{"tool":"area_summary","args":{{"category":"伺服器主板"}}}}

使用者問題：{question}
輸出 JSON：
""".strip()
        response = self.ollama_chat([{"role": "user", "content": prompt}], tools=None)
        if "error" in response:
            return {"tool": "error", "args": {}, "error": response["error"]}
        content = (response.get("message", {}) or {}).get("content", "").strip()
        try:
            start = content.find("{")
            end = content.rfind("}") + 1
            return json.loads(content[start:end])
        except Exception:
            return {"tool": "error", "args": {}, "error": f"Ollama 沒有輸出可解析的工具計畫：{content}"}
    def synthesize_ollama_answer(self, question: str, tool_name: str, result: dict[str, Any]) -> str:
        prompt = (
            "你是實驗室查詢助手。請根據工具結果回答使用者，不能新增工具結果沒有的事實。\n"
            "回答要簡短、工程師可讀。若結果是清單，列出重點前幾筆即可。\n"
            f"使用者問題：{question}\n"
            f"工具：{tool_name}\n"
            f"工具結果 JSON：{json.dumps(result, ensure_ascii=False, default=str)}"
        )
        response = self.ollama_chat([{"role": "user", "content": prompt}], tools=None)
        if "error" in response:
            return json.dumps(result, ensure_ascii=False, indent=2, default=str)
        content = (response.get("message", {}) or {}).get("content", "").strip()
        return content or json.dumps(result, ensure_ascii=False, indent=2, default=str)
    def answer_ollama(self, question: str) -> str:
        messages: list[dict[str, Any]] = [
            {"role": "system", "content": system_prompt()},
            {"role": "user", "content": question},
        ]

        for _ in range(6):
            response = self.ollama_chat(messages, tools=ollama_tool_schemas())
            if "error" in response:
                return response["error"] + "\n請確認 Ollama 正在執行，並設定例如：$env:OLLAMA_MODEL=\"qwen2.5:7b\""

            message = response.get("message", {})
            messages.append(message)
            tool_calls = message.get("tool_calls") or []
            if not tool_calls:
                plan = self.plan_ollama_tool(question)
                if plan.get("tool") == "error":
                    return plan.get("error", "Ollama 無法選擇工具。")
                tool_name = plan.get("tool")
                args = plan.get("args") or {}
                result = self._call_tool(tool_name, args)
                return self.synthesize_ollama_answer(question, tool_name, result)

            for call in tool_calls:
                function = call.get("function", {})
                name = function.get("name")
                args = function.get("arguments") or {}
                if isinstance(args, str):
                    try:
                        args = json.loads(args)
                    except json.JSONDecodeError:
                        args = {}
                result = self._call_tool(name, args)
                messages.append(
                    {
                        "role": "tool",
                        "content": json.dumps(result, ensure_ascii=False, default=str),
                    }
                )

        return "Ollama 工具呼叫次數過多，請把問題縮小一點，例如指定 SN 或品項類別。"
    
  # Agent 主流程：
  # 1. 讀取使用者問題
  # 2. 載入 Excel tools 與 skills
  # 3. 交給 LLM 判斷要呼叫哪個工具
  # 4. 工具回傳結構化資料
  # 5. LLM 根據工具結果整理成人類可讀回答
def main() -> None:
    agent = LLMLabAgent()
    question = " ".join(sys.argv[1:]).strip()
    if question:
        print(agent.answer(question))
        return

    mode = f"LLM Agent / provider={agent.provider()}"
    print(f"Lab AI Assistant ({mode})")
    print(f"Excel: {EXCEL_PATH}")
    print("輸入 exit 離開。")
    while True:
        question = input("\n請輸入問題：").strip()
        if question.lower() in {"exit", "quit", "q"}:
            break
        if question:
            print(agent.answer(question))


if __name__ == "__main__":
    main()













