from __future__ import annotations

import json
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

from local_agent import LabDataTools

HOST = "0.0.0.0"
PORT = 8000
TOOLS = LabDataTools()


def json_default(value):
    return str(value)


def ok(data: dict, status: int = 200) -> tuple[int, dict]:
    return status, data


def bad_request(message: str) -> tuple[int, dict]:
    return 400, {"status": "BAD_REQUEST", "message": message}


def get_first(params: dict[str, list[str]], key: str, default=None):
    values = params.get(key)
    return values[0] if values else default


class Handler(BaseHTTPRequestHandler):
    def _send_json(self, status: int, payload: dict) -> None:
        body = json.dumps(payload, ensure_ascii=False, default=json_default, indent=2).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_OPTIONS(self) -> None:
        self._send_json(200, {"status": "OK"})

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        params = parse_qs(parsed.query)
        path = parsed.path.rstrip("/") or "/"

        try:
            status, payload = route(path, params)
        except Exception as exc:
            status, payload = 500, {"status": "SERVER_ERROR", "message": f"{type(exc).__name__}: {exc}"}
        self._send_json(status, payload)

    def log_message(self, format: str, *args) -> None:
        print(f"{self.address_string()} - {format % args}")


def route(path: str, params: dict[str, list[str]]) -> tuple[int, dict]:
    if path in {"/", "/health"}:
        return ok(
            {
                "status": "OK",
                "service": "lab-ai-assistant-dify-api",
                "excel": str(Path(__file__).resolve().parents[1] / "data" / "實驗室AI助手_模擬資料_大型版.xlsx"),
                "endpoints": ["/location", "/delay", "/delay-list", "/area-summary", "/product-overview", "/categories"],
            }
        )

    if path == "/categories":
        return ok(TOOLS.get_supported_categories())

    if path == "/location":
        sn = get_first(params, "sn")
        if not sn:
            return bad_request("缺少 sn，例如 /location?sn=ABC123")
        return ok(TOOLS.get_current_location(sn).to_dict())

    if path == "/delay":
        sn = get_first(params, "sn")
        if not sn:
            return bad_request("缺少 sn，例如 /delay?sn=CDE345")
        return ok(TOOLS.check_delay(sn).to_dict())

    if path == "/delay-list":
        category = get_first(params, "category")
        status_filter = get_first(params, "status_filter")
        limit = int(get_first(params, "limit", 10))
        return ok(TOOLS.list_delay_items(category=category, status_filter=status_filter, limit=limit))

    if path == "/area-summary":
        category = get_first(params, "category")
        return ok(TOOLS.area_summary(category=category))

    if path == "/product-overview":
        category = get_first(params, "category")
        return ok(TOOLS.product_overview(category=category))

    return 404, {"status": "NOT_FOUND", "message": f"未知端點：{path}"}


def main() -> None:
    server = ThreadingHTTPServer((HOST, PORT), Handler)
    print(f"Lab AI Assistant Dify API running at http://{HOST}:{PORT}")
    print("For Dify running in Docker, use: http://host.docker.internal:8000")
    server.serve_forever()


if __name__ == "__main__":
    main()
