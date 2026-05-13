from __future__ import annotations

import json
import math
import textwrap
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor as PptRGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Inches as PptInches
from pptx.util import Pt as PptPt


ROOT = Path(__file__).resolve().parent
PROJECT_ROOT = ROOT / "mini-project-azure-functions"
SAMPLE_REPORT_PATH = ROOT / "sample report.docx"
LOGO_PATH = ROOT / "logobachkhoa.png"
DELIVERABLE_DIR = ROOT / "deliverables_cloud_computing"
ASSET_DIR = DELIVERABLE_DIR / "assets"
REPORT_PATH = DELIVERABLE_DIR / "BaoCaoCuoiKy_CloudComputing_AzureFunctions.docx"
SLIDE_PATH = DELIVERABLE_DIR / "Slide_CloudComputing_AzureFunctions.pptx"


PRIMARY = (0, 32, 139)
SECONDARY = (20, 136, 219)
ACCENT = (63, 182, 255)
TEXT_DARK = (35, 41, 70)
TEXT_MUTED = (83, 96, 127)
LIGHT_BG = (243, 247, 255)
BORDER = (206, 218, 246)
SUCCESS = (29, 161, 97)
WARNING = (232, 130, 46)


MEMBERS = [
    ("Lê Nhật Minh", "2212046", "N06"),
    ("Võ Đặng Thanh Bình", "2310316", "N06"),
    ("Trần Quang Vinh", "2312932", "N06"),
]


REPORT_META = {
    "course_name": "Điện toán đám mây",
    "report_title": "Serverless computing on Microsoft Azure with Azure Functions",
    "subtitle": "Thiết kế, hiện thực và đánh giá backend serverless cho dữ liệu cảm biến môi trường",
    "city_line": "Thành phố Hồ Chí Minh – Tháng 5 năm 2026",
    "instructor": "Thoại Nam",
    "resource_group": "rg-cc-mini-project",
    "function_app": "func-cc-mini-05115199",
    "storage_account": "stcc05115199",
    "queue_name": "sensor-ingest",
    "table_name": "SensorReadings",
    "base_url": "https://func-cc-mini-05115199.azurewebsites.net/api",
    "region": "Southeast Asia",
}


def load_json(path: Path) -> dict:
    with path.open("r", encoding="utf-8") as handle:
        return json.load(handle)


BENCHMARK = load_json(PROJECT_ROOT / "benchmark_results.json")
DEMO_OUTPUT = load_json(PROJECT_ROOT / "demo-output.json")


def ensure_dirs() -> None:
    DELIVERABLE_DIR.mkdir(exist_ok=True)
    ASSET_DIR.mkdir(exist_ok=True)


def load_font(size: int, bold: bool = False) -> ImageFont.ImageFont:
    candidates = []
    if bold:
        candidates.extend(
            [
                Path("C:/Windows/Fonts/arialbd.ttf"),
                Path("C:/Windows/Fonts/calibrib.ttf"),
                Path("C:/Windows/Fonts/segoeuib.ttf"),
            ]
        )
    else:
        candidates.extend(
            [
                Path("C:/Windows/Fonts/arial.ttf"),
                Path("C:/Windows/Fonts/calibri.ttf"),
                Path("C:/Windows/Fonts/segoeui.ttf"),
            ]
        )

    for candidate in candidates:
        if candidate.exists():
            return ImageFont.truetype(str(candidate), size=size)
    return ImageFont.load_default()


def wrap_text(draw: ImageDraw.ImageDraw, text: str, font: ImageFont.ImageFont, max_width: int) -> list[str]:
    words = text.split()
    if not words:
        return [""]

    lines: list[str] = []
    current = words[0]
    for word in words[1:]:
        trial = f"{current} {word}"
        width = draw.textbbox((0, 0), trial, font=font)[2]
        if width <= max_width:
            current = trial
        else:
            lines.append(current)
            current = word
    lines.append(current)
    return lines


def draw_text_block(
    draw: ImageDraw.ImageDraw,
    box: tuple[int, int, int, int],
    text: str,
    font: ImageFont.ImageFont,
    fill: tuple[int, int, int],
    align: str = "center",
    line_gap: int = 8,
) -> None:
    x1, y1, x2, y2 = box
    max_width = x2 - x1
    lines = []
    for paragraph in text.split("\n"):
        if not paragraph.strip():
            lines.append("")
            continue
        lines.extend(wrap_text(draw, paragraph, font, max_width))

    line_height = draw.textbbox((0, 0), "Ag", font=font)[3] + line_gap
    total_height = max(line_height * len(lines) - line_gap, 0)
    current_y = y1 + max((y2 - y1 - total_height) // 2, 0)

    for line in lines:
        bbox = draw.textbbox((0, 0), line, font=font)
        width = bbox[2] - bbox[0]
        if align == "left":
            current_x = x1
        elif align == "right":
            current_x = x2 - width
        else:
            current_x = x1 + (max_width - width) // 2
        draw.text((current_x, current_y), line, font=font, fill=fill)
        current_y += line_height


def rounded_box(
    draw: ImageDraw.ImageDraw,
    box: tuple[int, int, int, int],
    fill: tuple[int, int, int],
    outline: tuple[int, int, int] | None = None,
    width: int = 2,
    radius: int = 24,
) -> None:
    draw.rounded_rectangle(box, radius=radius, fill=fill, outline=outline, width=width)


def arrow(
    draw: ImageDraw.ImageDraw,
    start: tuple[int, int],
    end: tuple[int, int],
    fill: tuple[int, int, int],
    width: int = 6,
    head: int = 20,
) -> None:
    draw.line([start, end], fill=fill, width=width)
    angle = math.atan2(end[1] - start[1], end[0] - start[0])
    left = (
        end[0] - head * math.cos(angle) + head * 0.55 * math.sin(angle),
        end[1] - head * math.sin(angle) - head * 0.55 * math.cos(angle),
    )
    right = (
        end[0] - head * math.cos(angle) - head * 0.55 * math.sin(angle),
        end[1] - head * math.sin(angle) + head * 0.55 * math.cos(angle),
    )
    draw.polygon([end, left, right], fill=fill)


def caption(draw: ImageDraw.ImageDraw, text: str, width: int, y: int) -> None:
    draw_text_block(draw, (90, y, width - 90, y + 60), text, load_font(22), TEXT_MUTED, align="center", line_gap=4)


def generate_architecture_diagram(path: Path) -> None:
    width, height = 1800, 1020
    image = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(image)

    draw.rectangle((0, 0, width, 120), fill=PRIMARY)
    draw_text_block(draw, (80, 18, width - 80, 64), "Sơ đồ kiến trúc tổng thể của hệ thống", load_font(42, bold=True), (255, 255, 255))
    draw_text_block(
        draw,
        (80, 66, width - 80, 105),
        "Mô hình serverless theo hướng event-driven trên Microsoft Azure",
        load_font(22),
        (222, 233, 255),
    )

    boxes = [
        (
            (70, 250, 310, 420),
            LIGHT_BG,
            PRIMARY,
            "Client /\nSensor Device",
            "Gửi dữ liệu môi trường\nqua HTTP POST",
        ),
        (
            (390, 230, 760, 440),
            (230, 243, 255),
            SECONDARY,
            "Azure Function\nIngestSensorReading",
            "Kiểm tra payload,\ngán timestamp,\ngán mức cảnh báo\nvà đưa message vào Queue",
        ),
        (
            (840, 245, 1110, 425),
            (236, 244, 255),
            SECONDARY,
            "Azure Queue\nStorage",
            "Tách pha nhận request\nvà pha xử lý\nđể giảm coupling",
        ),
        (
            (1190, 230, 1500, 440),
            (236, 248, 240),
            SUCCESS,
            "Azure Function\nProcessSensorReading",
            "Queue trigger đọc\nmessage và lưu\nthành entity",
        ),
        (
            (1550, 250, 1740, 420),
            (244, 248, 255),
            PRIMARY,
            "Azure Table\nStorage",
            "Lưu dữ liệu theo\nPartitionKey = sensorId",
        ),
    ]

    for box, fill, outline, title, body in boxes:
        rounded_box(draw, box, fill=fill, outline=outline, width=4)
        x1, y1, x2, y2 = box
        draw_text_block(draw, (x1 + 18, y1 + 18, x2 - 18, y1 + 92), title, load_font(24, bold=True), outline, line_gap=6)
        draw_text_block(draw, (x1 + 22, y1 + 96, x2 - 22, y2 - 18), body, load_font(18), TEXT_DARK, align="center", line_gap=6)

    arrow(draw, (310, 335), (390, 335), SECONDARY, width=8)
    arrow(draw, (760, 335), (840, 335), SECONDARY, width=8)
    arrow(draw, (1110, 335), (1190, 335), SECONDARY, width=8)
    arrow(draw, (1500, 335), (1550, 335), SUCCESS, width=8)

    query_box = (470, 610, 1330, 840)
    rounded_box(draw, query_box, fill=(247, 250, 255), outline=PRIMARY, width=4)
    draw_text_block(draw, (505, 635, 1295, 695), "Khối truy vấn và quan sát", load_font(30, bold=True), PRIMARY)

    sub_boxes = [
        ((530, 718, 765, 818), "GET /health", "Kiểm tra trạng thái dịch vụ"),
        ((790, 718, 1030, 818), "GET\n/readings/recent", "Lấy dữ liệu mới nhất"),
        ((1055, 718, 1285, 818), "GET\n/readings/summary", "Tính trung bình,\nsố cảnh báo"),
    ]
    for box, title, body in sub_boxes:
        rounded_box(draw, box, fill=(255, 255, 255), outline=SECONDARY, width=3, radius=18)
        draw_text_block(draw, (box[0] + 10, box[1] + 8, box[2] - 10, box[1] + 60), title, load_font(18, bold=True), SECONDARY, line_gap=4)
        draw_text_block(draw, (box[0] + 12, box[1] + 54, box[2] - 12, box[3] - 8), body, load_font(16), TEXT_DARK, line_gap=4)

    arrow(draw, (1650, 420), (1650, 640), PRIMARY, width=6)
    arrow(draw, (1650, 640), (1330, 640), PRIMARY, width=6)
    arrow(draw, (470, 640), (250, 640), PRIMARY, width=6)
    arrow(draw, (250, 640), (250, 420), PRIMARY, width=6)

    caption(
        draw,
        "Luồng chính: HTTP trigger nhận request nhanh, Queue chịu trách nhiệm đệm tải, Queue trigger lưu dữ liệu xuống Table Storage, sau đó các API truy vấn khai thác dữ liệu đã lưu.",
        width,
        915,
    )
    image.save(path)


def generate_sequence_diagram(path: Path) -> None:
    width, height = 1700, 1050
    image = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(image)

    draw.rectangle((0, 0, width, 120), fill=PRIMARY)
    draw_text_block(draw, (80, 18, width - 80, 60), "Trình tự xử lý event-driven", load_font(40, bold=True), (255, 255, 255))
    draw_text_block(draw, (80, 62, width - 80, 103), "Các bước từ lúc nhận dữ liệu cảm biến đến lúc tạo được thống kê", load_font(22), (225, 234, 255))

    lanes = [
        ("Sensor", 160),
        ("HTTP Function", 480),
        ("Queue", 800),
        ("Queue Trigger", 1120),
        ("Table Storage", 1440),
    ]

    for name, x in lanes:
        rounded_box(draw, (x - 110, 160, x + 110, 235), fill=LIGHT_BG, outline=PRIMARY, width=3, radius=18)
        draw_text_block(draw, (x - 100, 170, x + 100, 225), name, load_font(24, bold=True), PRIMARY)
        draw.line((x, 235, x, 920), fill=BORDER, width=3)

    steps = [
        ("1. POST /readings", 300, 160, 480, SECONDARY),
        ("2. Validate payload\n+ generate alertLevel", 390, 480, 480, SECONDARY),
        ("3. Put message\nto sensor-ingest", 500, 480, 800, SECONDARY),
        ("4. Queue wake-up\ntrigger function", 610, 800, 1120, SUCCESS),
        ("5. Save entity\ninto SensorReadings", 720, 1120, 1440, SUCCESS),
        ("6. GET /readings/recent", 820, 160, 480, PRIMARY),
        ("7. Query Table Storage", 875, 480, 1440, PRIMARY),
        ("8. Return JSON list / summary", 940, 1440, 160, PRIMARY),
    ]

    for label, y, x1, x2, color in steps:
        arrow(draw, (x1, y), (x2, y), color, width=6)
        left = min(x1, x2) + 20
        right = max(x1, x2) - 20
        draw_text_block(draw, (left, y - 40, right, y - 4), label, load_font(18, bold=True), color)

    note_box = (110, 945, width - 110, 1010)
    rounded_box(draw, note_box, fill=LIGHT_BG, outline=SECONDARY, width=3, radius=16)
    draw_text_block(
        draw,
        (130, 955, width - 130, 1000),
        "Trình tự này cho thấy API ghi dữ liệu không bị khóa bởi thao tác lưu trữ. Queue đóng vai trò vùng đệm giúp hệ thống xử lý các đợt request tăng đột biến tốt hơn so với cách ghi trực tiếp đồng bộ.",
        load_font(21),
        TEXT_DARK,
        align="left",
        line_gap=5,
    )

    image.save(path)


def generate_deployment_diagram(path: Path) -> None:
    width, height = 1700, 1000
    image = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(image)

    draw.rectangle((0, 0, width, 120), fill=PRIMARY)
    draw_text_block(draw, (80, 18, width - 80, 62), "Luồng triển khai và hạ tầng Azure", load_font(40, bold=True), (255, 255, 255))
    draw_text_block(draw, (80, 64, width - 80, 103), "Từ source code cục bộ đến môi trường chạy thực tế trên cloud", load_font(22), (225, 234, 255))

    boxes = [
        ((90, 250, 460, 470), LIGHT_BG, PRIMARY, "Máy phát triển", "Node.js project\nPowerShell deploy scripts\nnpm test\nzip package"),
        ((600, 250, 970, 470), (234, 245, 255), SECONDARY, "Azure CLI / Zip Deploy", "az group create\naz storage account create\naz functionapp create\naz functionapp deployment source config-zip"),
        ((1120, 205, 1610, 520), (245, 248, 255), PRIMARY, "Resource Group: rg-cc-mini-project", ""),
    ]

    for box, fill, outline, title, body in boxes:
        rounded_box(draw, box, fill=fill, outline=outline, width=4)
        x1, y1, x2, y2 = box
        draw_text_block(draw, (x1 + 18, y1 + 18, x2 - 18, y1 + 76), title, load_font(30, bold=True), outline)
        if body:
            draw_text_block(draw, (x1 + 24, y1 + 86, x2 - 24, y2 - 24), body, load_font(22), TEXT_DARK, align="center")

    arrow(draw, (460, 360), (600, 360), SECONDARY, width=9)
    arrow(draw, (970, 360), (1120, 360), PRIMARY, width=9)

    inner = [
        ((1160, 280, 1400, 360), "Function App", REPORT_META["function_app"], SECONDARY),
        ((1420, 280, 1570, 360), "Storage", REPORT_META["storage_account"], SUCCESS),
        ((1160, 390, 1400, 470), "Queue", REPORT_META["queue_name"], WARNING),
        ((1420, 390, 1570, 470), "Table", REPORT_META["table_name"], PRIMARY),
    ]
    for box, title, body, color in inner:
        rounded_box(draw, box, fill=(255, 255, 255), outline=color, width=3, radius=18)
        draw_text_block(draw, (box[0] + 10, box[1] + 6, box[2] - 10, box[1] + 38), title, load_font(18, bold=True), color)
        draw_text_block(draw, (box[0] + 12, box[1] + 34, box[2] - 12, box[3] - 8), body, load_font(16), TEXT_DARK)

    callout = (160, 640, width - 160, 860)
    rounded_box(draw, callout, fill=(248, 250, 255), outline=BORDER, width=3, radius=24)
    draw_text_block(draw, (190, 670, width - 190, 722), "Các đầu ra đã kiểm chứng", load_font(28, bold=True), PRIMARY)
    lines = [
        "5 Azure Functions được Azure discover thành công.",
        "Resource thật đã được tạo tại vùng Southeast Asia.",
        "Demo cloud đã chạy với dữ liệu cảm biến thật và benchmark endpoint.",
        "Toàn bộ triển khai dùng Azure CLI, phù hợp cho demo học phần và mở rộng CI/CD về sau.",
    ]
    current_y = 740
    for line in lines:
        draw.ellipse((220, current_y + 8, 236, current_y + 24), fill=SECONDARY)
        draw_text_block(draw, (250, current_y, width - 220, current_y + 34), line, load_font(20), TEXT_DARK, align="left", line_gap=4)
        current_y += 42

    image.save(path)


def generate_data_model_diagram(path: Path) -> None:
    width, height = 1750, 980
    image = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(image)

    draw.rectangle((0, 0, width, 120), fill=PRIMARY)
    draw_text_block(draw, (80, 18, width - 80, 60), "Thiết kế message và entity lưu trữ", load_font(40, bold=True), (255, 255, 255))
    draw_text_block(draw, (80, 62, width - 80, 103), "Cấu trúc dữ liệu trung gian trong Queue và cấu trúc thực thể trong Table Storage", load_font(22), (225, 234, 255))

    left = (110, 190, 800, 820)
    right = (950, 190, 1640, 820)

    rounded_box(draw, left, fill=LIGHT_BG, outline=SECONDARY, width=4)
    rounded_box(draw, right, fill=(248, 250, 255), outline=PRIMARY, width=4)
    draw_text_block(draw, (140, 220, 770, 270), "Queue message", load_font(30, bold=True), SECONDARY)
    draw_text_block(draw, (980, 220, 1610, 270), "Table entity", load_font(30, bold=True), PRIMARY)

    queue_fields = [
        "id: UUID",
        "sensorId: string",
        "temperature: number",
        "humidity: number",
        "pressure: number | null",
        "location: string | null",
        "alertLevel: normal | warning",
        "receivedAt: ISO-8601 timestamp",
    ]
    entity_fields = [
        "partitionKey = sensorId",
        "rowKey = sortableTimestamp + '-' + id",
        "readingId",
        "sensorId",
        "temperature",
        "humidity",
        "pressure",
        "location",
        "alertLevel",
        "receivedAt",
    ]

    y = 300
    for field in queue_fields:
        rounded_box(draw, (150, y, 760, y + 54), fill=(255, 255, 255), outline=BORDER, width=2, radius=14)
        draw_text_block(draw, (172, y + 8, 738, y + 48), field, load_font(20), TEXT_DARK, align="left", line_gap=3)
        y += 68

    y = 300
    for field in entity_fields:
        rounded_box(draw, (990, y, 1600, y + 54), fill=(255, 255, 255), outline=BORDER, width=2, radius=14)
        draw_text_block(draw, (1012, y + 8, 1578, y + 48), field, load_font(20), TEXT_DARK, align="left", line_gap=3)
        y += 62

    arrow(draw, (800, 505), (950, 505), SUCCESS, width=8)
    draw_text_block(draw, (818, 450, 930, 560), "Map và persist", load_font(18, bold=True), SUCCESS)

    info = (
        "Thiết kế này giữ queue message đủ giàu thông tin để xử lý độc lập, đồng thời chuẩn hóa entity theo PartitionKey và RowKey để hỗ trợ sắp xếp theo sensorId và thời gian."
    )
    caption(draw, info, width, 890)
    image.save(path)


def generate_benchmark_chart(path: Path) -> None:
    width, height = 1700, 980
    image = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(image)

    draw.rectangle((0, 0, width, 120), fill=PRIMARY)
    draw_text_block(draw, (80, 18, width - 80, 60), "Kết quả đo độ trễ endpoint", load_font(40, bold=True), (255, 255, 255))
    draw_text_block(draw, (80, 62, width - 80, 103), "Số liệu benchmark thực nghiệm trên Function App đã deploy", load_font(22), (225, 234, 255))

    bars = [
        ("GET /health", BENCHMARK["summary"]["health_ms"], SECONDARY),
        ("POST /readings", BENCHMARK["summary"]["post_readings_ms"], SUCCESS),
        ("GET /recent", BENCHMARK["summary"]["recent_ms"], WARNING),
        ("GET /summary", BENCHMARK["summary"]["summary_ms"], PRIMARY),
    ]

    chart_left = 210
    chart_top = 220
    chart_bottom = 760
    chart_right = 1420
    max_value = max(item[1]["max_ms"] for item in bars) * 1.15

    draw.line((chart_left, chart_top, chart_left, chart_bottom), fill=TEXT_MUTED, width=3)
    draw.line((chart_left, chart_bottom, chart_right, chart_bottom), fill=TEXT_MUTED, width=3)

    for tick in range(0, int(max_value) + 1, 200):
        y = chart_bottom - int((tick / max_value) * (chart_bottom - chart_top))
        draw.line((chart_left - 10, y, chart_right, y), fill=(234, 239, 248), width=2)
        draw_text_block(draw, (70, y - 16, 180, y + 16), f"{tick} ms", load_font(16), TEXT_MUTED, align="right", line_gap=2)

    bar_width = 180
    gap = 95
    start_x = 320
    for index, (label, stats, color) in enumerate(bars):
        x1 = start_x + index * (bar_width + gap)
        x2 = x1 + bar_width
        avg_height = int((stats["avg_ms"] / max_value) * (chart_bottom - chart_top))
        y1 = chart_bottom - avg_height
        rounded_box(draw, (x1, y1, x2, chart_bottom), fill=color, outline=color, width=2, radius=18)
        draw_text_block(draw, (x1 - 10, chart_bottom + 18, x2 + 10, chart_bottom + 86), label, load_font(18, bold=True), TEXT_DARK)
        draw_text_block(draw, (x1, y1 - 44, x2, y1 - 8), f"avg {stats['avg_ms']} ms", load_font(18, bold=True), color)
        draw_text_block(draw, (x1 - 20, chart_bottom + 88, x2 + 20, chart_bottom + 138), f"min {stats['min_ms']}  |  max {stats['max_ms']}", load_font(16), TEXT_MUTED)

    note_box = (180, 820, width - 180, 900)
    rounded_box(draw, note_box, fill=LIGHT_BG, outline=SECONDARY, width=3, radius=18)
    draw_text_block(
        draw,
        (210, 835, width - 210, 885),
        "Endpoint GET /readings/recent có lần đo đầu cao hơn do ảnh hưởng của lần truy vấn đầu và việc duyệt tập entity hiện có. Các lần tiếp theo quay về khoảng 211–225 ms.",
        load_font(20),
        TEXT_DARK,
        align="left",
        line_gap=4,
    )
    image.save(path)


def generate_project_structure_diagram(path: Path) -> None:
    width, height = 1680, 980
    image = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(image)

    draw.rectangle((0, 0, width, 120), fill=PRIMARY)
    draw_text_block(draw, (80, 18, width - 80, 60), "Cấu trúc mã nguồn và thành phần triển khai", load_font(38, bold=True), (255, 255, 255))
    draw_text_block(draw, (80, 62, width - 80, 103), "Phân rã mã nguồn theo hướng dễ giải thích, dễ kiểm thử và dễ deploy", load_font(22), (225, 234, 255))

    sections = [
        ((120, 200, 520, 770), LIGHT_BG, PRIMARY, "src/functions", [
            "ingestSensorReading.js",
            "processSensorReading.js",
            "listSensorReadings.js",
            "getSensorSummary.js",
            "healthCheck.js",
        ]),
        ((640, 200, 1040, 770), (248, 250, 255), SECONDARY, "src/lib", [
            "env.js",
            "validation.js",
            "tableStorage.js",
            "summary.js",
            "http.js",
        ]),
        ((1160, 200, 1560, 770), (247, 252, 248), SUCCESS, "scripts + test", [
            "create-azure-resources.ps1",
            "deploy.ps1",
            "demo.ps1",
            "destroy-azure-resources.ps1",
            "project.test.js",
        ]),
    ]

    for box, fill, outline, title, items in sections:
        rounded_box(draw, box, fill=fill, outline=outline, width=4, radius=24)
        draw_text_block(draw, (box[0] + 16, box[1] + 16, box[2] - 16, box[1] + 70), title, load_font(28, bold=True), outline)
        current_y = box[1] + 95
        for item in items:
            rounded_box(draw, (box[0] + 24, current_y, box[2] - 24, current_y + 74), fill=(255, 255, 255), outline=BORDER, width=2, radius=16)
            draw_text_block(draw, (box[0] + 40, current_y + 12, box[2] - 40, current_y + 62), item, load_font(20), TEXT_DARK, align="left", line_gap=3)
            current_y += 92

    footer = (120, 830, width - 120, 900)
    rounded_box(draw, footer, fill=LIGHT_BG, outline=PRIMARY, width=3, radius=16)
    draw_text_block(
        draw,
        (150, 845, width - 150, 885),
        "Dự án hiện có 10 file JavaScript trong thư mục src, 5 Azure Functions chạy thật trên cloud và bộ script PowerShell phục vụ cấp phát tài nguyên, deploy và demo.",
        load_font(20),
        TEXT_DARK,
        align="left",
        line_gap=4,
    )

    image.save(path)


def generate_diagrams() -> dict[str, Path]:
    assets = {
        "architecture": ASSET_DIR / "architecture_overview.png",
        "sequence": ASSET_DIR / "event_sequence.png",
        "deployment": ASSET_DIR / "deployment_flow.png",
        "data_model": ASSET_DIR / "data_model.png",
        "benchmark": ASSET_DIR / "benchmark_chart.png",
        "structure": ASSET_DIR / "project_structure.png",
    }
    generate_architecture_diagram(assets["architecture"])
    generate_sequence_diagram(assets["sequence"])
    generate_deployment_diagram(assets["deployment"])
    generate_data_model_diagram(assets["data_model"])
    generate_benchmark_chart(assets["benchmark"])
    generate_project_structure_diagram(assets["structure"])
    return assets


def add_field(paragraph, instruction: str) -> None:
    run = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = instruction
    fld_separate = OxmlElement("w:fldChar")
    fld_separate.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_separate)
    run._r.append(fld_end)


def ensure_style(doc: Document, name: str, base: str = "Normal", size: int = 12, bold: bool = False) -> None:
    if name in doc.styles:
        style = doc.styles[name]
    else:
        style = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    style.base_style = doc.styles[base]
    style.font.name = "Times New Roman"
    style._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    style.font.size = Pt(size)
    style.font.bold = bold


def set_run_font(run, name="Times New Roman", size=12, bold=False, color: tuple[int, int, int] | None = None, italic=False):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    if color:
        run.font.color.rgb = RGBColor(*color)


def configure_report_styles(doc: Document) -> None:
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    normal.font.size = Pt(12)
    ensure_style(doc, "Heading 1", base="Normal", size=16, bold=True)
    ensure_style(doc, "Heading 2", base="Normal", size=14, bold=True)
    ensure_style(doc, "Heading 3", base="Normal", size=13, bold=True)
    ensure_style(doc, "Caption", base="Normal", size=11, bold=False)
    ensure_style(doc, "CodeBlock", base="Normal", size=10, bold=False)

    for style_name in ["Heading 1", "Heading 2", "Heading 3"]:
        style = doc.styles[style_name]
        style.paragraph_format.space_before = Pt(12)
        style.paragraph_format.space_after = Pt(6)
        style.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
        style.font.color.rgb = RGBColor(*PRIMARY)

    doc.styles["Caption"].paragraph_format.space_before = Pt(3)
    doc.styles["Caption"].paragraph_format.space_after = Pt(10)
    doc.styles["Caption"].font.italic = True


def trim_template_to_cover(doc: Document) -> None:
    body = doc.element.body
    children = list(body)
    if len(children) <= 15:
        return
    for child in children[14:-1]:
        body.remove(child)


def replace_paragraph_text(paragraph, text: str, bold: bool | None = None, size: int | None = None, align: WD_ALIGN_PARAGRAPH | None = None) -> None:
    paragraph.clear()
    run = paragraph.add_run(text)
    set_run_font(run, size=size or 12, bold=bold or False)
    if align is not None:
        paragraph.alignment = align


def update_cover(doc: Document) -> None:
    paragraphs = doc.paragraphs
    replace_paragraph_text(paragraphs[5], "BÁO CÁO CUỐI KỲ", bold=True, size=18, align=WD_ALIGN_PARAGRAPH.CENTER)
    replace_paragraph_text(paragraphs[6], REPORT_META["course_name"], bold=True, size=15, align=WD_ALIGN_PARAGRAPH.CENTER)
    replace_paragraph_text(paragraphs[7], f"Đề tài: {REPORT_META['report_title']}", bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER)
    replace_paragraph_text(paragraphs[8], REPORT_META["subtitle"], bold=False, size=13, align=WD_ALIGN_PARAGRAPH.CENTER)
    replace_paragraph_text(paragraphs[9], "Danh sách sinh viên:", bold=True, size=12, align=WD_ALIGN_PARAGRAPH.LEFT)
    replace_paragraph_text(paragraphs[10], f"Giảng viên phụ trách: {REPORT_META['instructor']}", bold=False, size=12, align=WD_ALIGN_PARAGRAPH.LEFT)
    replace_paragraph_text(paragraphs[11], "", bold=False, size=12, align=WD_ALIGN_PARAGRAPH.LEFT)
    replace_paragraph_text(paragraphs[12], REPORT_META["city_line"], bold=False, size=12, align=WD_ALIGN_PARAGRAPH.CENTER)

    for idx in [2, 3, 4]:
        paragraphs[idx].clear()
        paragraphs[idx].alignment = WD_ALIGN_PARAGRAPH.CENTER
    logo_run = paragraphs[3].add_run()
    logo_run.add_picture(str(LOGO_PATH), width=Inches(2.3))

    table = doc.tables[0]
    while len(table.rows) > 1:
        table._tbl.remove(table.rows[-1]._tr)
    for name, student_id, group in MEMBERS:
        cells = table.add_row().cells
        cells[0].text = name
        cells[1].text = student_id
        cells[2].text = group
    for row in table.rows:
        for cell in row.cells:
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    set_run_font(run, size=12, bold=row == table.rows[0])
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    footer = doc.sections[0].footer
    footer.paragraphs[0].clear()
    footer.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = footer.paragraphs[0].add_run("Cloud Computing Mini-Project | Trang ")
    set_run_font(r1, size=10)
    add_field(footer.paragraphs[0], " PAGE ")


def add_page_break(doc: Document) -> None:
    paragraph = doc.add_paragraph()
    run = paragraph.add_run()
    run.add_break(WD_BREAK.PAGE)


def add_toc_page(doc: Document) -> None:
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 1"]
    p.add_run("Mục lục")
    outline = [
        "Tóm tắt",
        "1. Giới thiệu đề tài",
        "2. Cơ sở lý thuyết",
        "3. Phát biểu bài toán và yêu cầu hệ thống",
        "4. Thiết kế hệ thống",
        "5. Hiện thực hệ thống",
        "6. Thực nghiệm và đánh giá",
        "7. Kết luận và hướng phát triển",
        "Tài liệu tham khảo",
    ]
    add_bullets(doc, outline)
    add_page_break(doc)


def add_heading(doc: Document, text: str, level: int) -> None:
    paragraph = doc.add_paragraph(style=f"Heading {level}")
    run = paragraph.add_run(text)
    set_run_font(run, size={1: 16, 2: 14, 3: 13}.get(level, 12), bold=True, color=PRIMARY)


def add_body_paragraph(doc: Document, text: str, indent_cm: float = 0.0, italic: bool = False) -> None:
    paragraph = doc.add_paragraph(style="Normal")
    paragraph.paragraph_format.first_line_indent = Cm(indent_cm)
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_after = Pt(6)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    run = paragraph.add_run(text)
    set_run_font(run, size=12, italic=italic)


def add_bullets(doc: Document, items: list[str]) -> None:
    for item in items:
        paragraph = doc.add_paragraph(style="Normal")
        paragraph.paragraph_format.left_indent = Cm(0.7)
        paragraph.paragraph_format.first_line_indent = Cm(-0.5)
        paragraph.paragraph_format.line_spacing = 1.35
        paragraph.paragraph_format.space_after = Pt(3)
        bullet = paragraph.add_run("• ")
        set_run_font(bullet, size=12, bold=True, color=SECONDARY)
        run = paragraph.add_run(item)
        set_run_font(run, size=12)


def add_figure(doc: Document, image_path: Path, caption_text: str, width_inches: float = 6.4) -> None:
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.add_run().add_picture(str(image_path), width=Inches(width_inches))
    caption_p = doc.add_paragraph(style="Caption")
    caption_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = caption_p.add_run(caption_text)
    set_run_font(run, size=11, italic=True)


def shade_cell(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def add_table(doc: Document, headers: list[str], rows: list[list[str]], widths: list[float] | None = None) -> None:
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    if "Table Grid" in doc.styles:
        table.style = "Table Grid"

    header_cells = table.rows[0].cells
    for idx, header in enumerate(headers):
        header_cells[idx].text = header
        shade_cell(header_cells[idx], "DCE9FF")
        for paragraph in header_cells[idx].paragraphs:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in paragraph.runs:
                set_run_font(run, size=11, bold=True, color=PRIMARY)

    for row in rows:
        cells = table.add_row().cells
        for idx, value in enumerate(row):
            cells[idx].text = value
            for paragraph in cells[idx].paragraphs:
                paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
                for run in paragraph.runs:
                    set_run_font(run, size=11)

    if widths:
        for row in table.rows:
            for idx, width in enumerate(widths):
                row.cells[idx].width = Cm(width)

    for row in table.rows:
        for cell in row.cells:
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def add_code_block(doc: Document, lines: list[str]) -> None:
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = table.rows[0].cells[0]
    shade_cell(cell, "F5F8FF")
    paragraph = cell.paragraphs[0]
    paragraph.paragraph_format.line_spacing = 1.1
    for index, line in enumerate(lines):
        run = paragraph.add_run(line)
        set_run_font(run, name="Consolas", size=10)
        if index < len(lines) - 1:
            run.add_break()
    doc.add_paragraph("")


def add_references(doc: Document) -> None:
    add_heading(doc, "Tài liệu tham khảo", 1)
    refs = [
        "Thoại Nam, Intro_Cloud Computing (ĐH)_25-26-HK2.pdf, HCMC University of Technology, 2025.",
        "Microsoft Learn. Azure Functions Overview. https://learn.microsoft.com/en-us/azure/azure-functions/functions-overview",
        "Microsoft Learn. Azure Functions Node.js developer guide. https://learn.microsoft.com/en-us/azure/azure-functions/functions-reference-node",
        "Microsoft Learn. Azure Queue Storage documentation. https://learn.microsoft.com/en-us/azure/storage/queues/",
        "Microsoft Learn. Azure Table storage documentation. https://learn.microsoft.com/en-us/azure/storage/tables/",
        "Mã nguồn mini-project và benchmark nội bộ tại thư mục mini-project-azure-functions trong workspace của nhóm.",
    ]
    add_bullets(doc, refs)


def build_report(diagrams: dict[str, Path]) -> None:
    doc = Document(str(SAMPLE_REPORT_PATH))
    configure_report_styles(doc)
    trim_template_to_cover(doc)
    update_cover(doc)
    add_page_break(doc)
    add_toc_page(doc)

    add_heading(doc, "Tóm tắt", 1)
    add_body_paragraph(
        doc,
        "Báo cáo này trình bày mini-project môn Điện toán đám mây với chủ đề xây dựng backend serverless trên Microsoft Azure bằng Azure Functions. Hệ thống được thiết kế để nhận dữ liệu cảm biến môi trường qua HTTP, xử lý theo hướng event-driven bằng Azure Queue Storage và lưu kết quả vào Azure Table Storage. Mục tiêu của đề tài là chứng minh một backend gọn, dễ triển khai nhưng vẫn có khả năng mở rộng tốt khi số lượng request tăng.",
        indent_cm=0.8,
    )
    add_body_paragraph(
        doc,
        "Nhóm đã hoàn thành một prototype chạy thật trên Azure tại vùng Southeast Asia, gồm 5 Azure Functions, 10 file JavaScript cho phần mã nguồn chính và bộ script PowerShell phục vụ cấp phát tài nguyên, deploy và demo. Kết quả benchmark thực nghiệm cho thấy các endpoint chính có độ trễ trung bình khoảng 199–216 ms, trong khi endpoint truy vấn recent có độ trễ đầu cao hơn do ảnh hưởng của lần truy vấn đầu và việc duyệt dữ liệu hiện có.",
        indent_cm=0.8,
    )

    add_heading(doc, "1. Giới thiệu đề tài", 1)
    add_body_paragraph(
        doc,
        "Điện toán đám mây cho phép ứng dụng khai thác tài nguyên tính toán, lưu trữ và mạng theo nhu cầu thay vì phải tự đầu tư và vận hành hạ tầng vật lý. Trong nhóm các mô hình cloud hiện nay, serverless là hướng tiếp cận đặc biệt phù hợp với những bài toán cần khởi tạo nhanh, chi trả theo mức sử dụng thực tế và có lưu lượng không ổn định. Azure Functions là dịch vụ Function-as-a-Service của Microsoft Azure, hỗ trợ nhiều loại trigger và binding, qua đó giúp lập trình viên tập trung vào logic nghiệp vụ thay vì quản trị server.",
        indent_cm=0.8,
    )
    add_body_paragraph(
        doc,
        "Từ phần giới thiệu đề tài ban đầu của nhóm, bài toán được đặt ra là: làm thế nào để xây dựng một backend đơn giản, dễ triển khai nhưng vẫn có khả năng tự mở rộng khi số request tăng lên; làm thế nào để lựa chọn trigger, lưu trữ, quản lý dữ liệu và trạng thái theo đúng tinh thần event-driven; và cuối cùng là đánh giá được độ trễ, khả năng scale và đặc tính pay-per-use trong triển khai thực tế.",
        indent_cm=0.8,
    )
    add_heading(doc, "1.1. Mục tiêu", 2)
    add_bullets(
        doc,
        [
            "Xây dựng backend serverless nhận dữ liệu cảm biến môi trường qua HTTP.",
            "Thể hiện rõ kiến trúc event-driven thông qua Queue Storage và queue trigger.",
            "Lưu dữ liệu theo cấu trúc NoSQL trên Azure Table Storage để đơn giản hóa truy vấn và chi phí.",
            "Cung cấp các API đọc dữ liệu gần nhất và thống kê tổng hợp để phục vụ demo, báo cáo và mở rộng sau này.",
            "Triển khai thật trên Azure và ghi nhận số liệu thực nghiệm cơ bản.",
        ],
    )
    add_heading(doc, "1.2. Phạm vi", 2)
    add_bullets(
        doc,
        [
            "Hệ thống tập trung vào backend và luồng dữ liệu serverless, không xây dựng giao diện web hoàn chỉnh.",
            "Dữ liệu đầu vào là dữ liệu cảm biến mô phỏng, gồm nhiệt độ, độ ẩm, áp suất và vị trí.",
            "Đánh giá hiệu năng ở mức mini-project: kiểm thử chức năng, benchmark endpoint và phân tích kiến trúc.",
        ],
    )

    add_heading(doc, "2. Cơ sở lý thuyết", 1)
    add_heading(doc, "2.1. Cloud computing và mô hình dịch vụ", 2)
    add_body_paragraph(
        doc,
        "Cloud computing cho phép truy cập linh hoạt đến tài nguyên tính toán dùng chung qua mạng. Ba mô hình dịch vụ thường được nhắc đến là Infrastructure as a Service (IaaS), Platform as a Service (PaaS) và Software as a Service (SaaS). Trong đề tài này, Azure Functions nằm gần với nhóm PaaS/FaaS vì nhóm chỉ cần quan tâm đến mã nguồn, trigger và cấu hình ứng dụng, còn việc cấp phát máy chủ, vá hệ thống và co giãn tài nguyên do Azure chịu trách nhiệm.",
        indent_cm=0.8,
    )
    add_heading(doc, "2.2. Serverless computing", 2)
    add_body_paragraph(
        doc,
        "Serverless không có nghĩa là không tồn tại server, mà là người phát triển không phải trực tiếp quản trị server. Với serverless, hạ tầng được cung cấp dưới dạng dịch vụ, code được kích hoạt khi có sự kiện và chi phí thường gắn với số lần chạy, thời gian thực thi hoặc dung lượng lưu trữ. Mô hình này đặc biệt phù hợp cho API nhỏ, xử lý nền, automation, ingest dữ liệu IoT và các workload có lưu lượng biến thiên.",
        indent_cm=0.8,
    )
    add_heading(doc, "2.3. Azure Functions, Queue Storage và Table Storage", 2)
    add_bullets(
        doc,
        [
            "Azure Functions: cung cấp HTTP trigger, timer trigger, queue trigger và nhiều binding khác để hiện thực các tác vụ event-driven.",
            "Azure Queue Storage: đóng vai trò hàng đợi trung gian, giúp tách thao tác nhận request và thao tác xử lý/lưu dữ liệu.",
            "Azure Table Storage: dịch vụ NoSQL key-attribute không áp schema cứng, phù hợp cho log, telemetry và metadata với chi phí thấp.",
            "Application Insights: hỗ trợ ghi log và quan sát hoạt động của function app trong môi trường thật.",
        ],
    )

    add_heading(doc, "3. Phát biểu bài toán và yêu cầu hệ thống", 1)
    add_heading(doc, "3.1. Phát biểu bài toán", 2)
    add_body_paragraph(
        doc,
        "Giả sử hệ thống cần nhận dữ liệu cảm biến môi trường gửi theo từng thời điểm từ nhiều điểm đo khác nhau. Nếu backend ghi trực tiếp xuống cơ sở dữ liệu trong cùng vòng xử lý HTTP, độ trễ của API sẽ phụ thuộc mạnh vào tầng lưu trữ và dễ bị nghẽn khi số lượng request tăng. Nhóm vì thế lựa chọn bài toán: thiết kế một backend serverless mà ở đó API nhận dữ liệu phản hồi nhanh, việc xử lý và lưu trữ được tách ra thành một pha bất đồng bộ, và dữ liệu sau cùng vẫn có thể được truy vấn theo hướng tiện cho demo và báo cáo.",
        indent_cm=0.8,
    )
    add_heading(doc, "3.2. Yêu cầu chức năng", 2)
    add_table(
        doc,
        ["Mã yêu cầu", "Nội dung"],
        [
            ["FR-01", "Nhận dữ liệu cảm biến qua HTTP POST ở định dạng JSON."],
            ["FR-02", "Kiểm tra payload và tạo message đưa vào Queue Storage."],
            ["FR-03", "Queue trigger đọc message và lưu thành entity trong Table Storage."],
            ["FR-04", "Cung cấp API lấy danh sách dữ liệu gần nhất, có thể lọc theo sensorId."],
            ["FR-05", "Cung cấp API thống kê tổng hợp số mẫu, trung bình nhiệt độ/độ ẩm và số cảnh báo."],
            ["FR-06", "Cung cấp health endpoint để kiểm tra tình trạng hệ thống."],
        ],
        widths=[3.2, 12.4],
    )
    add_heading(doc, "3.3. Yêu cầu phi chức năng", 2)
    add_bullets(
        doc,
        [
            "Triển khai được nhanh, phù hợp với quy mô bài tập lớn.",
            "Dễ mở rộng theo tải bằng cơ chế serverless của Azure.",
            "Có thể demo thật trên cloud và quan sát được các thành phần hạ tầng.",
            "Mã nguồn rõ ràng, chia tách hợp lý để dễ giải thích trong báo cáo cuối kỳ.",
        ],
    )

    add_heading(doc, "4. Thiết kế hệ thống", 1)
    add_heading(doc, "4.1. Kiến trúc tổng thể", 2)
    add_body_paragraph(
        doc,
        "Kiến trúc của hệ thống được tổ chức theo ba pha. Pha thứ nhất là tiếp nhận dữ liệu tại HTTP function. Pha thứ hai là đệm và tách tải bằng Azure Queue Storage. Pha thứ ba là queue trigger xử lý message và lưu thực thể vào Table Storage. Các API truy vấn chỉ đọc từ Table Storage, vì vậy việc ghi và việc đọc có thể phát triển tương đối độc lập. Đây là cấu trúc tối giản nhưng vẫn làm nổi bật được tinh thần serverless và event-driven của đề tài.",
        indent_cm=0.8,
    )
    add_figure(doc, diagrams["architecture"], "Hình 1. Kiến trúc tổng thể của hệ thống backend serverless.")

    add_heading(doc, "4.2. Luồng xử lý sự kiện", 2)
    add_body_paragraph(
        doc,
        "Khi client gửi dữ liệu lên endpoint POST /readings, function ingest thực hiện parse JSON, kiểm tra các trường bắt buộc và sinh message chuẩn hóa. Message sau đó được đưa vào queue sensor-ingest. Queue trigger processSensorReading được kích hoạt khi queue có phần tử mới, đọc message và lưu thông tin sang bảng SensorReadings. Sau khi dữ liệu đã tồn tại ở tầng lưu trữ, client có thể gọi GET /readings/recent hoặc GET /readings/summary để lấy dữ liệu. Luồng này giúp request ghi dữ liệu không bị chờ theo thời gian lưu trữ thực tế.",
        indent_cm=0.8,
    )
    add_figure(doc, diagrams["sequence"], "Hình 2. Trình tự xử lý event-driven từ ingest đến truy vấn.")

    add_heading(doc, "4.3. Thiết kế dữ liệu", 2)
    add_body_paragraph(
        doc,
        "Queue message chứa đầy đủ dữ liệu để queue trigger xử lý độc lập, bao gồm id, sensorId, temperature, humidity, pressure, location, alertLevel và receivedAt. Khi lưu xuống Table Storage, nhóm sử dụng partitionKey = sensorId để gom dữ liệu theo cảm biến và rowKey dạng sortableTimestamp-id để hỗ trợ sắp xếp theo thời gian. Thiết kế này phù hợp với nhu cầu hiện tại là đọc dữ liệu gần nhất và tổng hợp cơ bản mà không cần quan hệ phức tạp giữa nhiều bảng như ở mô hình SQL truyền thống.",
        indent_cm=0.8,
    )
    add_figure(doc, diagrams["data_model"], "Hình 3. Cấu trúc queue message và table entity.")

    add_heading(doc, "4.4. Thiết kế API", 2)
    add_table(
        doc,
        ["Endpoint", "Phương thức", "Ý nghĩa"],
        [
            ["/api/health", "GET", "Kiểm tra function app đang hoạt động và trả về queue/table đang dùng."],
            ["/api/readings", "POST", "Nhận dữ liệu cảm biến và đưa message vào queue để xử lý bất đồng bộ."],
            ["/api/readings/recent?limit=10", "GET", "Lấy danh sách dữ liệu gần nhất, có thể kèm sensorId."],
            ["/api/readings/summary?limit=20", "GET", "Tính toán trung bình nhiệt độ, độ ẩm, số cảnh báo và danh sách sensor."],
        ],
        widths=[6.2, 3.0, 8.2],
    )
    add_code_block(
        doc,
        [
            'POST /api/readings',
            '{',
            '  "sensorId": "sensor-lab-01",',
            '  "temperature": 31.2,',
            '  "humidity": 65.4,',
            '  "pressure": 1008.5,',
            '  "location": "Lab A"',
            '}',
        ],
    )

    add_heading(doc, "5. Hiện thực hệ thống", 1)
    add_heading(doc, "5.1. Công nghệ sử dụng", 2)
    add_bullets(
        doc,
        [
            "Ngôn ngữ: JavaScript chạy trên Node.js 22.",
            "Runtime serverless: Azure Functions runtime 4.",
            "Lưu trữ: Azure Queue Storage và Azure Table Storage.",
            "Thư viện chính: @azure/functions, @azure/data-tables.",
            "Công cụ triển khai: Azure CLI và PowerShell.",
            "Kiểm thử logic: node --test.",
        ],
    )
    add_heading(doc, "5.2. Cấu trúc mã nguồn", 2)
    add_body_paragraph(
        doc,
        "Thư mục src/functions chứa 5 Azure Functions tương ứng với 5 đầu việc rõ ràng: healthCheck, ingestSensorReading, processSensorReading, listSensorReadings và getSensorSummary. Thư mục src/lib chứa phần dùng chung như đọc biến môi trường, validate payload, dựng summary, thao tác với Table Storage và helper trả JSON. Cách tổ chức này giúp logic nghiệp vụ tách bạch với lớp hạ tầng, thuận lợi cho việc kiểm thử từng phần và giải thích khi bảo vệ bài.",
        indent_cm=0.8,
    )
    add_figure(doc, diagrams["structure"], "Hình 4. Cấu trúc mã nguồn chính của dự án.")

    add_heading(doc, "5.3. Cấp phát tài nguyên và deploy", 2)
    add_body_paragraph(
        doc,
        "Nhóm viết bộ script PowerShell để cấp phát resource group, storage account, function app, queue, table và cấu hình app settings. Sau khi mã nguồn sẵn sàng, script deploy đóng gói project kèm node_modules và thực hiện zip deploy bằng Azure CLI. Đây là một cách triển khai phù hợp cho mini-project vì tái hiện được quy trình thật nhưng vẫn đủ nhẹ để nhóm kiểm soát trong thời gian ngắn.",
        indent_cm=0.8,
    )
    add_figure(doc, diagrams["deployment"], "Hình 5. Luồng triển khai từ máy phát triển lên Azure.")
    add_table(
        doc,
        ["Thành phần", "Giá trị"],
        [
            ["Resource Group", REPORT_META["resource_group"]],
            ["Function App", REPORT_META["function_app"]],
            ["Storage Account", REPORT_META["storage_account"]],
            ["Queue", REPORT_META["queue_name"]],
            ["Table", REPORT_META["table_name"]],
            ["Region", REPORT_META["region"]],
        ],
        widths=[6.0, 9.4],
    )

    add_heading(doc, "5.4. Kết quả hiện thực", 2)
    add_bullets(
        doc,
        [
            "Mã nguồn chính hiện có 10 file JavaScript, khoảng 496 dòng mã trong thư mục src.",
            "Hệ thống đã được Azure discover đủ 5 function sau khi deploy.",
            "Bài test node --test đã pass 5/5 ca kiểm thử logic cốt lõi.",
            "Demo cloud và benchmark endpoint đã chạy thật trên Function App đã cấp phát.",
        ],
    )

    add_heading(doc, "6. Thực nghiệm và đánh giá", 1)
    add_heading(doc, "6.1. Môi trường thực nghiệm", 2)
    add_bullets(
        doc,
        [
            f"Function App URL: {REPORT_META['base_url']}",
            "Các request được gửi từ máy cục bộ bằng PowerShell/Python script.",
            "Benchmark gồm 5 lần gọi cho mỗi endpoint chính.",
            "Sau phần POST /readings, hệ thống chờ 20 giây để queue trigger xử lý rồi mới đo các endpoint truy vấn.",
        ],
    )
    add_heading(doc, "6.2. Kịch bản demo", 2)
    add_bullets(
        doc,
        [
            "Bước 1: gọi GET /health để xác nhận function app đang hoạt động.",
            "Bước 2: gửi dữ liệu cảm biến bằng POST /readings.",
            "Bước 3: chờ queue trigger lưu dữ liệu xuống Table Storage.",
            "Bước 4: gọi GET /readings/recent để lấy danh sách readings gần nhất.",
            "Bước 5: gọi GET /readings/summary để lấy thống kê tổng hợp.",
        ],
    )
    add_heading(doc, "6.3. Kết quả demo", 2)
    summary = BENCHMARK["api_result_snapshot"]["summary"]
    add_table(
        doc,
        ["Chỉ số", "Giá trị"],
        [
            ["Tổng số reading hiện có khi benchmark", str(summary["totalReadings"])],
            ["Nhiệt độ trung bình", f"{summary['averageTemperature']} °C"],
            ["Độ ẩm trung bình", f"{summary['averageHumidity']} %"],
            ["Số bản ghi warning", str(summary["warningCount"])],
            ["Danh sách sensor hiện có", ", ".join(summary["sensors"])],
        ],
        widths=[7.0, 8.4],
    )

    add_heading(doc, "6.4. Benchmark độ trễ", 2)
    add_figure(doc, diagrams["benchmark"], "Hình 6. Độ trễ trung bình, nhỏ nhất và lớn nhất của các endpoint trong benchmark.")
    add_table(
        doc,
        ["Endpoint", "Trung bình (ms)", "Nhỏ nhất (ms)", "Lớn nhất (ms)"],
        [
            ["GET /health", str(BENCHMARK["summary"]["health_ms"]["avg_ms"]), str(BENCHMARK["summary"]["health_ms"]["min_ms"]), str(BENCHMARK["summary"]["health_ms"]["max_ms"])],
            ["POST /readings", str(BENCHMARK["summary"]["post_readings_ms"]["avg_ms"]), str(BENCHMARK["summary"]["post_readings_ms"]["min_ms"]), str(BENCHMARK["summary"]["post_readings_ms"]["max_ms"])],
            ["GET /readings/recent", str(BENCHMARK["summary"]["recent_ms"]["avg_ms"]), str(BENCHMARK["summary"]["recent_ms"]["min_ms"]), str(BENCHMARK["summary"]["recent_ms"]["max_ms"])],
            ["GET /readings/summary", str(BENCHMARK["summary"]["summary_ms"]["avg_ms"]), str(BENCHMARK["summary"]["summary_ms"]["min_ms"]), str(BENCHMARK["summary"]["summary_ms"]["max_ms"])],
        ],
        widths=[5.4, 3.6, 3.6, 3.6],
    )
    add_body_paragraph(
        doc,
        "Kết quả đo cho thấy các endpoint health, ingest và summary có độ trễ trung bình khoảng 199–216 ms, phù hợp với kỳ vọng của một backend serverless đơn giản đang chạy trên cloud thật. Endpoint recent có lần gọi đầu cao hơn hẳn do ảnh hưởng của lần truy vấn đầu và chiến lược duyệt entity hiện tại; tuy nhiên các lần sau đều quay về mức khoảng 211–225 ms. Điều này cũng gợi ý một hướng tối ưu trong tương lai là cải thiện cách truy vấn và bổ sung cache nếu cần.",
        indent_cm=0.8,
    )

    add_heading(doc, "6.5. Đánh giá khả năng scale và chi phí", 2)
    add_body_paragraph(
        doc,
        "Về mặt kiến trúc, việc tách HTTP ingest và thao tác lưu trữ bằng Queue Storage mang lại lợi thế đáng kể khi số request tăng đột biến. API nhận dữ liệu chỉ cần validate và enqueue message nên thời gian phản hồi không bị phụ thuộc trực tiếp vào thao tác ghi lưu trữ. Queue trigger có thể mở rộng theo khả năng scale của Azure Functions. Về chi phí, mô hình serverless phù hợp với mini-project vì không cần duy trì máy chủ chạy thường trực cho một khối lượng truy cập nhỏ; nhóm chủ yếu phát sinh chi phí ở số lần thực thi, thời gian chạy và lưu trữ mức thấp.",
        indent_cm=0.8,
    )
    add_heading(doc, "6.6. Ưu điểm và hạn chế", 2)
    add_table(
        doc,
        ["Ưu điểm", "Hạn chế hiện tại"],
        [
            [
                "Kiến trúc đơn giản, đúng tinh thần serverless, dễ triển khai và dễ mở rộng theo event.",
                "Truy vấn recent hiện vẫn duyệt tập entity hiện có và tối ưu theo hướng đơn giản, chưa phải thiết kế tối ưu cho dữ liệu lớn.",
            ],
            [
                "Có demo thật trên Azure, có script tạo resource, deploy và benchmark nên tính thuyết phục cao.",
                "Chưa tích hợp lớp xác thực, chưa có dashboard UI và chưa có cơ chế retention/archival cho dữ liệu cũ.",
            ],
            [
                "Chi phí phù hợp cho bài học thuật nhờ mô hình pay-per-use và lưu trữ NoSQL nhẹ.",
                "Chưa đánh giá tải lớn hoặc stress test kéo dài, vì phạm vi của học phần ưu tiên minh họa đúng mô hình hơn là benchmark quy mô cao.",
            ],
        ],
        widths=[8.0, 8.0],
    )

    add_heading(doc, "7. Kết luận và hướng phát triển", 1)
    add_body_paragraph(
        doc,
        "Mini-project đã đạt được mục tiêu chính: hiện thực một backend serverless trên Microsoft Azure bằng Azure Functions, thể hiện được mô hình event-driven thông qua Queue Storage và lưu trữ dữ liệu bằng Table Storage. Hệ thống không chỉ dừng ở mức mô phỏng mã nguồn mà còn được deploy thành công trên cloud thật, có endpoint hoạt động, có bộ script vận hành và có benchmark minh chứng.",
        indent_cm=0.8,
    )
    add_body_paragraph(
        doc,
        "Trong thời gian tới, nhóm có thể phát triển thêm các hướng như: tích hợp Azure Cosmos DB hoặc Azure SQL khi yêu cầu truy vấn trở nên phức tạp hơn; thêm xác thực bằng Azure AD hoặc API key; xây dựng dashboard trực quan để xem dữ liệu theo thời gian; và bổ sung các cơ chế alert/notification khi giá trị cảm biến vượt ngưỡng. Những hướng này đều kế thừa thuận lợi từ kiến trúc hiện tại và có thể mở rộng thành một bài toán IoT cloud hoàn chỉnh hơn.",
        indent_cm=0.8,
    )

    add_references(doc)
    doc.save(REPORT_PATH)


def ppt_color(rgb: tuple[int, int, int]) -> PptRGBColor:
    return PptRGBColor(*rgb)


def add_slide_title(slide, title: str, subtitle: str | None = None, dark: bool = False) -> None:
    title_box = slide.shapes.add_textbox(PptInches(0.7), PptInches(0.45), PptInches(7.8), PptInches(0.9))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = title
    r.font.size = PptPt(24)
    r.font.bold = True
    r.font.color.rgb = ppt_color((255, 255, 255) if dark else PRIMARY)
    p.alignment = PP_ALIGN.LEFT
    if subtitle:
        sub = slide.shapes.add_textbox(PptInches(0.72), PptInches(1.2), PptInches(8.8), PptInches(0.55))
        tf2 = sub.text_frame
        p2 = tf2.paragraphs[0]
        r2 = p2.add_run()
        r2.text = subtitle
        r2.font.size = PptPt(10.5)
        r2.font.color.rgb = ppt_color((230, 236, 255) if dark else TEXT_MUTED)
        p2.alignment = PP_ALIGN.LEFT


def add_logo(slide, left: float, top: float, width: float) -> None:
    slide.shapes.add_picture(str(LOGO_PATH), PptInches(left), PptInches(top), width=PptInches(width))


def add_bullet_box(slide, left: float, top: float, width: float, height: float, items: list[str], font_size: float = 15, color: tuple[int, int, int] = TEXT_DARK) -> None:
    box = slide.shapes.add_textbox(PptInches(left), PptInches(top), PptInches(width), PptInches(height))
    tf = box.text_frame
    tf.word_wrap = True
    for index, item in enumerate(items):
        p = tf.paragraphs[0] if index == 0 else tf.add_paragraph()
        p.text = item
        p.level = 0
        p.font.size = PptPt(font_size)
        p.font.color.rgb = ppt_color(color)
        p.space_after = PptPt(6)
        p.bullet = True


def add_card(slide, left: float, top: float, width: float, height: float, title: str, body: str, accent: tuple[int, int, int]) -> None:
    shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, PptInches(left), PptInches(top), PptInches(width), PptInches(height))
    shape.fill.solid()
    shape.fill.fore_color.rgb = ppt_color((250, 252, 255))
    shape.line.color.rgb = ppt_color(accent)
    shape.line.width = PptPt(1.8)
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    p1 = tf.paragraphs[0]
    r1 = p1.add_run()
    r1.text = title
    r1.font.size = PptPt(14)
    r1.font.bold = True
    r1.font.color.rgb = ppt_color(accent)
    p1.space_after = PptPt(6)
    p2 = tf.add_paragraph()
    r2 = p2.add_run()
    r2.text = body
    r2.font.size = PptPt(11)
    r2.font.color.rgb = ppt_color(TEXT_DARK)


def add_footer(slide, text: str) -> None:
    line = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, PptInches(0), PptInches(7.1), PptInches(13.333), PptInches(0.08))
    line.fill.solid()
    line.fill.fore_color.rgb = ppt_color(PRIMARY)
    line.line.fill.background()
    box = slide.shapes.add_textbox(PptInches(0.7), PptInches(7.18), PptInches(5.2), PptInches(0.25))
    p = box.text_frame.paragraphs[0]
    r = p.add_run()
    r.text = text
    r.font.size = PptPt(8.5)
    r.font.color.rgb = ppt_color(TEXT_MUTED)


def build_presentation(diagrams: dict[str, Path]) -> None:
    prs = Presentation()
    prs.slide_width = PptInches(13.333)
    prs.slide_height = PptInches(7.5)

    # Slide 1 - Cover
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = ppt_color(PRIMARY)
    accent = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, PptInches(8.8), PptInches(0), PptInches(4.53), PptInches(7.5))
    accent.fill.solid()
    accent.fill.fore_color.rgb = ppt_color(SECONDARY)
    accent.line.fill.background()
    add_logo(slide, 0.72, 0.48, 2.2)
    add_slide_title(slide, "Serverless computing on Microsoft Azure with Azure Functions", "Mini-project môn Điện toán đám mây | Thiết kế, hiện thực và đánh giá backend serverless", dark=True)
    sub = slide.shapes.add_textbox(PptInches(0.72), PptInches(2.05), PptInches(6.8), PptInches(2.3))
    tf = sub.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = "Nhóm xây dựng backend nhận dữ liệu cảm biến môi trường, xử lý theo hướng event-driven bằng Azure Queue Storage và lưu xuống Azure Table Storage."
    r.font.size = PptPt(16)
    r.font.color.rgb = ppt_color((231, 237, 255))
    p.space_after = PptPt(12)
    p2 = tf.add_paragraph()
    p2.text = "Thành viên: Lê Nhật Minh 2212046 | Võ Đặng Thanh Bình 2310316 | Trần Quang Vinh 2312932"
    p2.font.size = PptPt(12)
    p2.font.color.rgb = ppt_color((231, 237, 255))
    p3 = tf.add_paragraph()
    p3.text = "Demo cloud thật tại vùng Southeast Asia"
    p3.font.size = PptPt(12)
    p3.font.color.rgb = ppt_color((231, 237, 255))
    slide.shapes.add_picture(str(diagrams["architecture"]), PptInches(8.95), PptInches(1.15), width=PptInches(3.95), height=PptInches(5.0))
    add_footer(slide, "Cloud Computing Mini-Project")

    # Slide 2 - Problem
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = ppt_color((255, 255, 255))
    add_logo(slide, 10.8, 0.45, 1.7)
    add_slide_title(slide, "Bài toán và mục tiêu", "Điểm xuất phát của đề tài và giá trị mà mô hình serverless mang lại")
    add_card(slide, 0.8, 1.8, 3.7, 2.15, "Bài toán", "Cần một backend đơn giản, dễ triển khai nhưng vẫn phản hồi nhanh khi số request tăng và có thể trình bày rõ tinh thần cloud-native.", SECONDARY)
    add_card(slide, 4.8, 1.8, 3.7, 2.15, "Mục tiêu", "Tách pha nhận request và pha lưu dữ liệu bằng queue, đồng thời tạo API thống kê để demo và đánh giá hiệu quả.", SUCCESS)
    add_card(slide, 8.8, 1.8, 3.7, 2.15, "Lý do chọn Azure", "Azure Functions, Queue Storage và Table Storage đủ gọn cho bài tập lớn, dễ triển khai và đúng hướng seminar Azure của nhóm.", PRIMARY)
    add_bullet_box(
        slide,
        0.95,
        4.45,
        11.6,
        2.0,
        [
            "HTTP trigger đóng vai trò API ingest cho thiết bị hoặc client gửi dữ liệu.",
            "Queue Storage giúp backend chịu tải tốt hơn khi có nhiều request đến cùng lúc.",
            "Table Storage là NoSQL nhẹ, phù hợp cho log, telemetry và dữ liệu cảm biến dạng key-attribute.",
            "Mọi thành phần đã được deploy thật lên Azure để nhóm demo cuối kỳ.",
        ],
        font_size=16,
    )
    add_footer(slide, "Problem Statement")

    # Slide 3 - Stack
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = ppt_color((248, 250, 255))
    add_logo(slide, 10.8, 0.45, 1.7)
    add_slide_title(slide, "Công nghệ và thành phần chính", "Các dịch vụ Azure và công cụ local được dùng trong bài")
    tech_cards = [
        (0.8, 1.75, "Azure Functions", "HTTP trigger, queue trigger, health endpoint", PRIMARY),
        (3.35, 1.75, "Queue Storage", "Message buffering cho xử lý bất đồng bộ", WARNING),
        (5.9, 1.75, "Table Storage", "Lưu entity NoSQL theo sensorId và thời gian", SECONDARY),
        (8.45, 1.75, "Node.js 22", "Môi trường chạy JavaScript cho function app", SUCCESS),
        (10.95, 1.75, "Azure CLI + PowerShell", "Tạo resource, deploy, demo và benchmark", PRIMARY),
    ]
    for left, top, title, body, color in tech_cards:
        add_card(slide, left, top, 1.9, 2.05, title, body, color)
    add_bullet_box(
        slide,
        0.95,
        4.35,
        11.7,
        2.2,
        [
            "Mã nguồn chính: 10 file JavaScript trong src, chia thành functions và lib.",
            "Thư viện chính: @azure/functions và @azure/data-tables.",
            "Kiểm thử logic: node --test với 5 ca kiểm thử đã pass.",
            "Hệ thống được Azure discover đủ 5 function sau khi deploy.",
        ],
        font_size=15.5,
    )
    add_footer(slide, "Technology Stack")

    # Slide 4 - Architecture
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = ppt_color((255, 255, 255))
    add_logo(slide, 10.8, 0.45, 1.7)
    add_slide_title(slide, "Kiến trúc tổng thể", "Mô hình serverless được triển khai trên Azure")
    slide.shapes.add_picture(str(diagrams["architecture"]), PptInches(0.75), PptInches(1.55), width=PptInches(8.5))
    add_card(slide, 9.55, 1.85, 2.95, 1.2, "Tầng ingest", "POST /readings nhận dữ liệu và enqueue message ngay.", SECONDARY)
    add_card(slide, 9.55, 3.2, 2.95, 1.2, "Tầng xử lý", "Queue trigger chuyển message sang entity chuẩn.", SUCCESS)
    add_card(slide, 9.55, 4.55, 2.95, 1.2, "Tầng truy vấn", "GET /recent và GET /summary đọc dữ liệu đã lưu.", PRIMARY)
    add_footer(slide, "System Architecture")

    # Slide 5 - Sequence
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = ppt_color((248, 250, 255))
    add_logo(slide, 10.8, 0.45, 1.7)
    add_slide_title(slide, "Luồng xử lý event-driven", "Từ lúc sensor gửi dữ liệu đến lúc backend trả kết quả truy vấn")
    slide.shapes.add_picture(str(diagrams["sequence"]), PptInches(0.72), PptInches(1.45), width=PptInches(8.25))
    add_bullet_box(
        slide,
        9.25,
        1.85,
        3.0,
        4.9,
        [
            "Request ghi dữ liệu chỉ thực hiện validate và push queue, nên response nhanh và ít phụ thuộc tầng lưu trữ.",
            "Queue trigger xử lý message nền, nhờ đó API ingest tránh bị khóa bởi thao tác ghi Table Storage.",
            "Các API đọc dữ liệu hoạt động sau khi entity đã tồn tại, giúp luồng đọc và ghi tách bạch.",
        ],
        font_size=15,
    )
    add_footer(slide, "Event-driven Flow")

    # Slide 6 - API and data model
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = ppt_color((255, 255, 255))
    add_logo(slide, 10.8, 0.45, 1.7)
    add_slide_title(slide, "API và thiết kế dữ liệu", "Những điểm quan trọng để giải thích implementation")
    slide.shapes.add_picture(str(diagrams["data_model"]), PptInches(0.72), PptInches(1.75), width=PptInches(6.3))
    table = slide.shapes.add_table(5, 3, PptInches(7.35), PptInches(1.95), PptInches(5.45), PptInches(2.7)).table
    headers = ["Endpoint", "Method", "Vai trò"]
    rows = [
        ["/health", "GET", "Health check"],
        ["/readings", "POST", "Ingest + enqueue"],
        ["/readings/recent", "GET", "Dữ liệu mới nhất"],
        ["/readings/summary", "GET", "Thống kê"],
    ]
    for col, header in enumerate(headers):
        cell = table.cell(0, col)
        cell.text = header
        cell.fill.solid()
        cell.fill.fore_color.rgb = ppt_color((220, 233, 255))
    for row_idx, row in enumerate(rows, start=1):
        for col_idx, value in enumerate(row):
            table.cell(row_idx, col_idx).text = value
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.text_frame.paragraphs:
                for run in paragraph.runs:
                    run.font.size = PptPt(11)
                    run.font.color.rgb = ppt_color(TEXT_DARK)
    add_card(slide, 7.35, 4.95, 5.45, 1.15, "Thiết kế khóa lưu trữ", "partitionKey = sensorId, rowKey = sortableTimestamp + '-' + id", PRIMARY)
    add_footer(slide, "API and Data Model")

    # Slide 7 - Implementation and deployment
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = ppt_color((248, 250, 255))
    add_logo(slide, 10.8, 0.45, 1.7)
    add_slide_title(slide, "Hiện thực và triển khai", "Cách nhóm biến source code thành demo cloud chạy thật")
    slide.shapes.add_picture(str(diagrams["deployment"]), PptInches(0.72), PptInches(1.6), width=PptInches(7.0))
    add_card(slide, 8.0, 1.8, 4.3, 1.15, "Source code", "10 file JavaScript trong src, tách functions và helper rõ ràng.", SECONDARY)
    add_card(slide, 8.0, 3.05, 4.3, 1.15, "Azure resources", "Resource Group, Function App, Storage Account, Queue, Table, Application Insights.", SUCCESS)
    add_card(slide, 8.0, 4.3, 4.3, 1.15, "Automation", "PowerShell scripts tạo resource, deploy zip package, chạy demo và benchmark.", PRIMARY)
    add_card(slide, 8.0, 5.55, 4.3, 1.15, "Verification", "5/5 tests pass, Azure discover đủ 5 functions, health endpoint hoạt động.", WARNING)
    add_footer(slide, "Implementation and Deployment")

    # Slide 8 - Benchmark
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = ppt_color((255, 255, 255))
    add_logo(slide, 10.8, 0.45, 1.7)
    add_slide_title(slide, "Kết quả demo và benchmark", "Số liệu thực nghiệm thu được từ Function App trên Azure")
    slide.shapes.add_picture(str(diagrams["benchmark"]), PptInches(0.72), PptInches(1.65), width=PptInches(7.1))
    metrics = [
        ("Tổng readings", str(BENCHMARK["api_result_snapshot"]["summary"]["totalReadings"]), PRIMARY),
        ("Avg temperature", f"{BENCHMARK['api_result_snapshot']['summary']['averageTemperature']} °C", SECONDARY),
        ("Avg humidity", f"{BENCHMARK['api_result_snapshot']['summary']['averageHumidity']} %", SUCCESS),
        ("Warning count", str(BENCHMARK["api_result_snapshot"]["summary"]["warningCount"]), WARNING),
    ]
    x = 8.15
    y = 1.9
    for index, (title, value, color) in enumerate(metrics):
        add_card(slide, x + (index % 2) * 2.15, y + (index // 2) * 1.5, 1.95, 1.1, title, value, color)
    add_bullet_box(
        slide,
        8.1,
        5.15,
        4.2,
        1.5,
        [
            "Health, POST và Summary duy trì quanh 200 ms.",
            "Recent có spike ở lần đầu, sau đó về khoảng 211–225 ms.",
        ],
        font_size=14,
    )
    add_footer(slide, "Demo Results")

    # Slide 9 - Evaluation
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = ppt_color((248, 250, 255))
    add_logo(slide, 10.8, 0.45, 1.7)
    add_slide_title(slide, "Đánh giá", "Điểm mạnh, hạn chế và ý nghĩa của mô hình đã chọn")
    add_card(slide, 0.8, 1.75, 3.8, 3.8, "Điểm mạnh", "• Đúng tinh thần serverless và event-driven.\n• Có demo thật trên Azure.\n• Hạ tầng gọn, dễ giải thích.\n• Triển khai nhanh, chi phí phù hợp cho học phần.", SUCCESS)
    add_card(slide, 4.78, 1.75, 3.8, 3.8, "Hạn chế hiện tại", "• Chưa có UI dashboard.\n• Truy vấn recent chưa tối ưu cho dữ liệu rất lớn.\n• Chưa có xác thực và phân quyền.\n• Chưa stress test ở mức tải cao kéo dài.", WARNING)
    add_card(slide, 8.76, 1.75, 3.8, 3.8, "Ý nghĩa học thuật", "Hệ thống chứng minh được cách dùng Azure Functions, Queue Storage và Table Storage để xây backend cloud-native gọn, có thể mở rộng và có quan sát thực nghiệm.", PRIMARY)
    add_footer(slide, "Evaluation")

    # Slide 10 - Future work
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = ppt_color((255, 255, 255))
    add_logo(slide, 10.8, 0.45, 1.7)
    add_slide_title(slide, "Kết luận và hướng phát triển", "Những gì nhóm đã đạt được và các bước mở rộng khả thi")
    add_bullet_box(
        slide,
        0.95,
        1.85,
        5.7,
        4.8,
        [
            "Đã hoàn thành backend serverless chạy thật trên Azure cho bài toán dữ liệu cảm biến môi trường.",
            "Đã triển khai trọn luồng ingest → queue → queue trigger → table storage → query API.",
            "Đã có benchmark và tài nguyên cloud thật để minh chứng cho báo cáo cuối kỳ.",
            "Đề tài bám sát cả mini-project và seminar Azure của nhóm, nên tính liên kết học thuật tốt.",
        ],
        font_size=16,
    )
    add_card(slide, 7.1, 1.95, 5.1, 1.05, "Mở rộng 1", "Bổ sung dashboard realtime hoặc web client để quan sát dữ liệu trực tiếp.", SECONDARY)
    add_card(slide, 7.1, 3.2, 5.1, 1.05, "Mở rộng 2", "Tích hợp xác thực, alert notification và pipeline CI/CD đầy đủ hơn.", SUCCESS)
    add_card(slide, 7.1, 4.45, 5.1, 1.05, "Mở rộng 3", "Tối ưu truy vấn recent, đánh giá tải lớn và cân nhắc thêm Durable Functions khi workflow phức tạp hơn.", PRIMARY)
    add_footer(slide, "Conclusion and Future Work")

    # Slide 11 - Closing
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = ppt_color(PRIMARY)
    add_logo(slide, 0.85, 0.65, 2.0)
    closing = slide.shapes.add_textbox(PptInches(0.9), PptInches(2.1), PptInches(11.5), PptInches(2.0))
    tf = closing.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = "Xin cảm ơn"
    r.font.size = PptPt(28)
    r.font.bold = True
    r.font.color.rgb = ppt_color((255, 255, 255))
    p.alignment = PP_ALIGN.CENTER
    p2 = tf.add_paragraph()
    p2.text = "Nhóm sẵn sàng demo trực tiếp luồng API và giải thích kiến trúc Azure Functions."
    p2.font.size = PptPt(16)
    p2.font.color.rgb = ppt_color((231, 237, 255))
    p2.alignment = PP_ALIGN.CENTER
    qna = slide.shapes.add_textbox(PptInches(4.1), PptInches(4.7), PptInches(5.1), PptInches(0.8))
    p3 = qna.text_frame.paragraphs[0]
    r3 = p3.add_run()
    r3.text = "Q&A"
    r3.font.size = PptPt(34)
    r3.font.bold = True
    r3.font.color.rgb = ppt_color((255, 255, 255))
    p3.alignment = PP_ALIGN.CENTER

    prs.save(SLIDE_PATH)


def main() -> None:
    ensure_dirs()
    diagrams = generate_diagrams()
    build_report(diagrams)
    build_presentation(diagrams)
    print("Generated report and slide deck successfully.")


if __name__ == "__main__":
    main()
