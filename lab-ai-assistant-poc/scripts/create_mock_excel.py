from __future__ import annotations

from datetime import datetime, timedelta
from pathlib import Path
from random import Random

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BASE = Path(__file__).resolve().parents[1]
OUT = BASE / "data" / "實驗室AI助手_模擬資料_大型版.xlsx"
DEMO_NOW = datetime.strptime("2026-06-28 12:00", "%Y-%m-%d %H:%M")
RNG = Random(42)

PRODUCTS = [
    {
        "品項類別": "伺服器主板",
        "產品型號": "伺服器主板-X1",
        "Config": "CFG-A",
        "測試計劃": "基礎老化測試",
        "客戶": "Foxlink",
        "tests": ["高溫老化", "外觀檢查", "完整功能檢查"],
    },
    {
        "品項類別": "邊緣裝置",
        "產品型號": "邊緣裝置-P2",
        "Config": "CFG-B",
        "測試計劃": "環境完整測試",
        "客戶": "InnoTech",
        "tests": ["溫度循環", "功能預檢", "外觀檢查", "完整功能檢查"],
    },
    {
        "品項類別": "電源模組",
        "產品型號": "電源模組-M3",
        "Config": "CFG-C",
        "測試計劃": "電源完整測試",
        "客戶": "PowerMax",
        "tests": ["電源壓力", "外觀檢查", "完整功能檢查"],
    },
]

STANDARDS = {
    ("伺服器主板-X1", "CFG-A", "高溫老化"): (240, "環境壓力", "55C 高溫穩定運行"),
    ("伺服器主板-X1", "CFG-A", "外觀檢查"): (60, "外觀", "無刮傷、變形、標籤錯誤"),
    ("伺服器主板-X1", "CFG-A", "完整功能檢查"): (120, "功能", "開機、I/O、通訊通過"),
    ("邊緣裝置-P2", "CFG-B", "溫度循環"): (180, "環境壓力", "-10C 到 60C 循環完成"),
    ("邊緣裝置-P2", "CFG-B", "功能預檢"): (70, "功能", "開機與基本接口通過"),
    ("邊緣裝置-P2", "CFG-B", "外觀檢查"): (45, "外觀", "無外觀缺陷"),
    ("邊緣裝置-P2", "CFG-B", "完整功能檢查"): (100, "功能", "通訊、感測器、接口通過"),
    ("電源模組-M3", "CFG-C", "電源壓力"): (300, "電源", "輸出電壓與電流穩定"),
    ("電源模組-M3", "CFG-C", "外觀檢查"): (50, "外觀", "外殼與標籤通過"),
    ("電源模組-M3", "CFG-C", "完整功能檢查"): (90, "功能", "負載響應通過"),
}

AREA_BY_TEST = {
    "高溫老化": "測試區",
    "溫度循環": "測試區",
    "電源壓力": "測試區",
    "功能預檢": "測試區",
    "外觀檢查": "外觀檢查",
    "完整功能檢查": "功能檢查",
}

WORKSTATIONS = [
    ["工位", "廠區", "樓層", "區域", "設備編號", "設備名稱", "適用測試項目", "負責班別", "負責人"],
    ["T-01", "A棟", "3F", "測試區", "CHB-01", "高溫老化箱 1", "高溫老化", "早班", "E001"],
    ["T-02", "A棟", "3F", "測試區", "CHB-02", "高溫老化箱 2", "高溫老化", "早班", "E002"],
    ["T-03", "A棟", "3F", "測試區", "TC-01", "溫度循環箱 1", "溫度循環", "中班", "E003"],
    ["T-04", "A棟", "3F", "測試區", "PST-01", "電源壓力測試台 1", "電源壓力", "中班", "E004"],
    ["T-05", "A棟", "3F", "測試區", "FUNC-01", "功能預檢台 1", "功能預檢", "早班", "E005"],
    ["A-01", "A棟", "2F", "外觀檢查", "VIS-01", "外觀檢查台 1", "外觀檢查", "早班", "E006"],
    ["A-02", "A棟", "2F", "外觀檢查", "VIS-02", "外觀檢查台 2", "外觀檢查", "中班", "E007"],
    ["F-01", "B棟", "2F", "功能檢查", "FUNC-11", "完整功能檢查台 1", "完整功能檢查", "早班", "E008"],
    ["F-02", "B棟", "2F", "功能檢查", "FUNC-12", "完整功能檢查台 2", "完整功能檢查", "中班", "E009"],
    ["R-01", "B棟", "1F", "報告", "RPT-01", "報告製作工位 1", "報告", "日班", "E010"],
]

WORKSTATION_BY_AREA_TEST = {
    ("測試區", "高溫老化"): ["T-01", "T-02"],
    ("測試區", "溫度循環"): ["T-03"],
    ("測試區", "電源壓力"): ["T-04"],
    ("測試區", "功能預檢"): ["T-05"],
    ("外觀檢查", "外觀檢查"): ["A-01", "A-02"],
    ("功能檢查", "完整功能檢查"): ["F-01", "F-02"],
    ("報告", "報告"): ["R-01"],
}
FIXED_CASES = [
    ("ABC123", "伺服器主板", "高溫老化", 180, "NORMAL", "高", "客戶指定樣品", "正常測試中"),
    ("BCD234", "伺服器主板", "外觀檢查", 50, "DELAY_RISK", "一般", "正常排程", "外觀檢查接近超時"),
    ("CDE345", "邊緣裝置", "溫度循環", 240, "DELAY", "高", "急單出貨", "溫循已超時"),
    ("DEF456", "邊緣裝置", "完整功能檢查", 35, "NORMAL", "一般", "正常排程", "功能檢查中"),
    ("EFG567", "電源模組", "電源壓力", 290, "DELAY_RISK", "高", "Delay風險高", "長時間壓力測試風險"),
    ("FGH678", "電源模組", "電源壓力", 105, "NORMAL", "一般", "正常排程", "正常壓力測試"),
    ("GHI789", "伺服器主板", "高溫老化", 160, "DATA_CONFLICT", "一般", "正常排程", "流轉資料衝突"),
    ("HIJ890", "邊緣裝置", "溫度循環", 0, "NO_ACTIVE_TEST", "低", "工程觀察件", "已到報告但流轉歷史不完整"),
]


def fmt(dt: datetime) -> str:
    return dt.strftime("%Y-%m-%d %H:%M")


def product_by_category(category: str) -> dict:
    return next(p for p in PRODUCTS if p["品項類別"] == category)


def make_sn(i: int) -> str:
    letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
    return f"{letters[(i // 676) % 26]}{letters[(i // 26) % 26]}{letters[i % 26]}{100000 + i}"



def assign_workstation(area: str, test_item: str, seed: str) -> str:
    candidates = WORKSTATION_BY_AREA_TEST.get((area, test_item)) or WORKSTATION_BY_AREA_TEST.get((area, "報告")) or [""]
    return candidates[sum(ord(ch) for ch in seed) % len(candidates)]
def build_active_case(sn: str, product: dict, test_item: str, elapsed: int, status: str, priority: str, priority_reason: str, note: str):
    created = DEMO_NOW - timedelta(minutes=elapsed + RNG.randint(30, 240))
    started = DEMO_NOW - timedelta(minutes=elapsed) if elapsed else None
    area = AREA_BY_TEST.get(test_item, "測試區")

    product_row = [sn, product["品項類別"], product["產品型號"], product["Config"], product["測試計劃"], priority, priority_reason, fmt(created), product["客戶"]]

    flow_rows = []
    test_rows = []
    report_rows = []

    if status == "DATA_CONFLICT":
        flow_rows.append([sn, "測試區", assign_workstation("測試區", test_item, sn), fmt(DEMO_NOW - timedelta(minutes=elapsed)), "", "E001", note])
        flow_rows.append([sn, "外觀檢查", assign_workstation("外觀檢查", "外觀檢查", sn), fmt(DEMO_NOW - timedelta(minutes=90)), "", "E003", note])
        test_rows.append([sn, test_item, fmt(DEMO_NOW - timedelta(minutes=elapsed)), "", "進行中", "", note])
        return product_row, flow_rows, test_rows, report_rows

    if status == "NO_ACTIVE_TEST":
        flow_rows.append([sn, "報告", assign_workstation("報告", "報告", sn), fmt(DEMO_NOW - timedelta(minutes=60)), "", "E005", note])
        test_rows.append([sn, test_item, fmt(DEMO_NOW - timedelta(minutes=135)), fmt(DEMO_NOW - timedelta(minutes=70)), "通過", "", note])
        report_rows.append([f"RPT-{sn}", sn, product["客戶"], "草稿", fmt(DEMO_NOW - timedelta(minutes=40)), "", note])
        return product_row, flow_rows, test_rows, report_rows

    flow_rows.append([sn, area, assign_workstation(area, test_item, sn), fmt(started), "", f"E{RNG.randint(1, 5):03d}", note])
    test_rows.append([sn, test_item, fmt(started), "", "進行中", "", note])
    return product_row, flow_rows, test_rows, report_rows


def build_completed_history(sn: str, product: dict, current_test: str, current_start: datetime):
    rows = []
    flow_rows = []
    previous_tests = product["tests"][: product["tests"].index(current_test)] if current_test in product["tests"] else []
    cursor = current_start - timedelta(minutes=90 * len(previous_tests) + 30)
    for test in previous_tests:
        std, _, _ = STANDARDS[(product["產品型號"], product["Config"], test)]
        duration = max(20, min(std, int(std * RNG.uniform(0.45, 0.9))))
        area = AREA_BY_TEST[test]
        start = cursor
        end = cursor + timedelta(minutes=duration)
        flow_rows.append([sn, area, assign_workstation(area, test, sn), fmt(start), fmt(end + timedelta(minutes=5)), f"E{RNG.randint(1, 5):03d}", "歷史流轉紀錄"])
        rows.append([sn, test, fmt(start), fmt(end), "通過", "", "歷史測試紀錄"])
        cursor = end + timedelta(minutes=10)
    return flow_rows, rows


def build_data(total: int = 2000):
    products = [["SN", "品項類別", "產品型號", "Config", "測試計劃", "優先級", "優先級原因", "建立時間", "客戶"]]
    flows = [["SN", "區域", "工位", "進入時間", "離開時間", "操作人", "備註"]]
    tests = [["SN", "測試項目", "開始時間", "結束時間", "結果", "異常代碼", "備註"]]
    reports = [["報告編號", "SN", "客戶", "報告狀態", "生成時間", "提交時間", "備註"]]

    for sn, category, test_item, elapsed, status, priority, priority_reason, note in FIXED_CASES:
        product = product_by_category(category)
        product_row, flow_rows, test_rows, report_rows = build_active_case(sn, product, test_item, elapsed, status, priority, priority_reason, note)
        products.append(product_row)
        flows.extend(flow_rows)
        tests.extend(test_rows)
        reports.extend(report_rows)

    for i in range(total - len(FIXED_CASES)):
        product = PRODUCTS[i % len(PRODUCTS)]
        sn = make_sn(i)
        test_item = product["tests"][i % len(product["tests"])]
        std, _, _ = STANDARDS[(product["產品型號"], product["Config"], test_item)]
        pattern = i % 10
        if pattern in {0, 1}:
            elapsed = int(std * RNG.uniform(1.05, 1.6))
            status = "DELAY"
            note = "批量樣本：已超時"
        elif pattern in {2, 3, 4}:
            elapsed = int(std * RNG.uniform(0.8, 0.98))
            status = "DELAY_RISK"
            note = "批量樣本：接近超時"
        elif pattern == 5:
            elapsed = 0
            status = "NO_ACTIVE_TEST"
            note = "批量樣本：無進行中測試"
        elif pattern == 6:
            elapsed = int(std * RNG.uniform(0.4, 0.9))
            status = "DATA_CONFLICT"
            note = "批量樣本：流轉資料衝突"
        else:
            elapsed = int(std * RNG.uniform(0.1, 0.75))
            status = "NORMAL"
            note = "批量樣本：正常"

        priority = ["高", "一般", "低"][i % 3]
        if priority == "高":
            priority_reason = ["急單出貨", "客戶指定樣品", "重測件", "重要客戶", "Delay風險高"][i % 5]
        elif priority == "一般":
            priority_reason = "正常排程"
        else:
            priority_reason = ["工程觀察件", "備品/非急件"][i % 2]
        product_row, flow_rows, test_rows, report_rows = build_active_case(sn, product, test_item, elapsed, status, priority, priority_reason, note)
        products.append(product_row)
        flows.extend(flow_rows)
        tests.extend(test_rows)
        reports.extend(report_rows)

        if status not in {"NO_ACTIVE_TEST", "DATA_CONFLICT"}:
            started = DEMO_NOW - timedelta(minutes=elapsed)
            history_flows, history_tests = build_completed_history(sn, product, test_item, started)
            flows[-1:-1] = history_flows
            tests[-1:-1] = history_tests

    standards = [["產品型號", "Config", "測試項目", "標準時長_分鐘", "風險門檻比例", "測試模組", "主要指標"]]
    for (model, config, test), (minutes, module, metric) in STANDARDS.items():
        standards.append([model, config, test, minutes, 0.8, module, metric])

    return {
        "待測產品表": products,
        "流轉紀錄": flows,
        "測試紀錄": tests,
        "工時表": standards,
        "測試報告": reports,
        "工位配置表": WORKSTATIONS,
    }


def build_workbook():
    wb = Workbook()
    wb.remove(wb.active)
    header_fill = PatternFill("solid", fgColor="D9EAF7")
    header_font = Font(bold=True)
    for title, rows in build_data().items():
        ws = wb.create_sheet(title)
        for row in rows:
            ws.append(row)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                max_len = max(max_len, len(str(cell.value)) if cell.value is not None else 0)
            ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 36)
    return wb


if __name__ == "__main__":
    workbook = build_workbook()
    workbook.save(OUT)
    print(f"created: {OUT}")





