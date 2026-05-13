from __future__ import annotations

import math
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor as PptRGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Inches as PptInches
from pptx.util import Pt as PptPt


ROOT = Path(__file__).resolve().parent
LOGO_PATH = ROOT / "logobachkhoa.png"
MINI_PROJECT_ARCH_PATH = ROOT / "deliverables_cloud_computing" / "assets" / "architecture_overview.png"

OUT_DIR = ROOT / "deliverables_seminar_azure"
ASSET_DIR = OUT_DIR / "assets"
PPTX_PATH = OUT_DIR / "Seminar_Microsoft_Azure_Cloud_Ecosystem_template_style_v2.pptx"
CONTACT_SHEET_PATH = ASSET_DIR / "seminar_contact_sheet.png"

W, H = 1800, 1000

PRIMARY = (0, 32, 139)
SECONDARY = (20, 136, 219)
SUCCESS = (0, 153, 102)
WARNING = (245, 143, 32)
DANGER = (220, 68, 76)
LIGHT_BG = (244, 248, 255)
TEXT_DARK = (35, 41, 70)
TEXT_MUTED = (102, 113, 145)
WHITE = (255, 255, 255)

MEMBERS = [
    "Lê Nhật Minh - 2212046",
    "Võ Đăng Thành Bình - 2310316",
    "Trần Quang Vinh - 2312932",
]

REFERENCE_LINES = [
    "Microsoft Learn - Azure Functions Overview",
    "Microsoft Learn - Azure networking services overview",
    "Microsoft Learn - Azure SQL Database PaaS overview",
    "Microsoft Learn - Azure Monitor overview",
    "Microsoft Learn - Microsoft Defender for Cloud introduction",
    "Microsoft Learn - Azure App Service overview",
    "Microsoft Learn - What is Azure Kubernetes Service (AKS)?",
    "Microsoft Learn - What is Azure Blob Storage?",
    "Microsoft Azure - Product categories",
    "Microsoft Azure - Azure Virtual Machines",
]

REFERENCE_URLS = [
    "https://learn.microsoft.com/en-us/azure/azure-functions/functions-overview",
    "https://learn.microsoft.com/en-us/azure/networking/networking-overview",
    "https://learn.microsoft.com/en-us/azure/azure-sql/database/sql-database-paas-overview",
    "https://learn.microsoft.com/en-us/azure/azure-monitor/fundamentals/overview",
    "https://learn.microsoft.com/en-us/azure/defender-for-cloud/defender-for-cloud-introduction",
    "https://learn.microsoft.com/en-us/azure/app-service/overview",
    "https://learn.microsoft.com/en-us/azure/aks/what-is-aks",
    "https://learn.microsoft.com/en-us/azure/storage/blobs/storage-blobs-overview",
    "https://azure.microsoft.com/en-us/products/category/",
    "https://azure.microsoft.com/en-us/products/virtual-machines/",
]


def ensure_dirs() -> None:
    OUT_DIR.mkdir(exist_ok=True)
    ASSET_DIR.mkdir(exist_ok=True)


def ppt_color(rgb: tuple[int, int, int]) -> PptRGBColor:
    return PptRGBColor(*rgb)


def load_font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    candidates = [
        "C:/Windows/Fonts/arialbd.ttf" if bold else "C:/Windows/Fonts/arial.ttf",
        "C:/Windows/Fonts/segoeuib.ttf" if bold else "C:/Windows/Fonts/segoeui.ttf",
        "C:/Windows/Fonts/calibrib.ttf" if bold else "C:/Windows/Fonts/calibri.ttf",
    ]
    for candidate in candidates:
        path = Path(candidate)
        if path.exists():
            return ImageFont.truetype(str(path), size=size)
    return ImageFont.load_default()


def text_wrap(draw: ImageDraw.ImageDraw, text: str, font: ImageFont.FreeTypeFont, max_width: int) -> list[str]:
    words = text.split()
    if not words:
        return [""]
    lines: list[str] = []
    current = words[0]
    for word in words[1:]:
        trial = f"{current} {word}"
        if draw.textbbox((0, 0), trial, font=font)[2] <= max_width:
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
    font: ImageFont.FreeTypeFont,
    fill: tuple[int, int, int],
    align: str = "left",
    valign: str = "top",
    line_gap: int = 8,
) -> None:
    x1, y1, x2, y2 = box
    max_width = x2 - x1
    lines: list[str] = []
    for para in text.split("\n"):
        lines.extend(text_wrap(draw, para, font, max_width) if para else [""])
    line_h = draw.textbbox((0, 0), "Ag", font=font)[3] + line_gap
    total_h = max(len(lines) * line_h - line_gap, 0)
    y = y1 + max((y2 - y1 - total_h) // 2, 0) if valign == "center" else y1
    for line in lines:
        bbox = draw.textbbox((0, 0), line, font=font)
        width = bbox[2] - bbox[0]
        if align == "center":
            x = x1 + (max_width - width) // 2
        elif align == "right":
            x = x2 - width
        else:
            x = x1
        draw.text((x, y), line, font=font, fill=fill)
        y += line_h


def rounded_box(
    draw: ImageDraw.ImageDraw,
    box: tuple[int, int, int, int],
    fill: tuple[int, int, int],
    outline: tuple[int, int, int],
    width: int = 4,
    radius: int = 26,
) -> None:
    draw.rounded_rectangle(box, radius=radius, fill=fill, outline=outline, width=width)


def arrow(draw: ImageDraw.ImageDraw, start: tuple[int, int], end: tuple[int, int], color: tuple[int, int, int], width: int = 7) -> None:
    sx, sy = start
    ex, ey = end
    dx = ex - sx
    dy = ey - sy
    dist = math.hypot(dx, dy)
    if dist == 0:
        return

    ux = dx / dist
    uy = dy / dist
    nx = -uy
    ny = ux

    head_len = max(26, width * 4)
    head_half = max(12, int(width * 1.8))
    shaft_end = (ex - ux * head_len * 0.72, ey - uy * head_len * 0.72)
    draw.line((start, shaft_end), fill=color, width=width)

    base_x = ex - ux * head_len
    base_y = ey - uy * head_len
    draw.polygon(
        [
            (ex, ey),
            (base_x + nx * head_half, base_y + ny * head_half),
            (base_x - nx * head_half, base_y - ny * head_half),
        ],
        fill=color,
    )


def diagram_canvas(title: str, subtitle: str) -> tuple[Image.Image, ImageDraw.ImageDraw]:
    img = Image.new("RGB", (W, H), WHITE)
    draw = ImageDraw.Draw(img)
    draw.rectangle((0, 0, W, 128), fill=PRIMARY)
    draw_text_block(draw, (80, 20, W - 80, 64), title, load_font(40, True), WHITE)
    draw_text_block(draw, (80, 68, W - 80, 108), subtitle, load_font(21), (226, 234, 255))
    return img, draw


def generate_service_model_diagram(path: Path) -> None:
    img, draw = diagram_canvas("Mô hình dịch vụ trong Azure", "Từ infrastructure đến managed services và ứng dụng sẵn có")
    columns = [
        ("IaaS", "Nhiều quyền kiểm soát", "Virtual Machines\nVirtual Network", SECONDARY),
        ("PaaS", "Cân bằng tốc độ và kiểm soát", "App Service\nAzure SQL\nAzure Functions", SUCCESS),
        ("SaaS", "Dùng ngay, vận hành ít nhất", "Microsoft 365\nDynamics 365", WARNING),
    ]
    x_positions = [170, 650, 1130]
    for index, (title, subtitle, examples, color) in enumerate(columns):
        x = x_positions[index]
        rounded_box(draw, (x, 225, x + 400, 470), fill=LIGHT_BG, outline=color, width=5)
        draw_text_block(draw, (x + 30, 250, x + 370, 300), title, load_font(34, True), color, align="center")
        draw_text_block(draw, (x + 30, 310, x + 370, 355), subtitle, load_font(22), TEXT_DARK, align="center")
        draw_text_block(draw, (x + 30, 368, x + 370, 448), examples, load_font(18), TEXT_MUTED, align="center", line_gap=4)
        if index < 2:
            arrow(draw, (x + 420, 337), (x + 470, 337), PRIMARY, width=7)

    rows = [
        ("Người dùng quản lý", "OS, middleware, runtime, app", "Chủ yếu ứng dụng và data", "Chỉ sử dụng dịch vụ"),
        ("Khi phù hợp", "Migration, cần control chi tiết", "Web/API, database, serverless", "Ứng dụng sẵn để dùng ngay"),
    ]
    y = 590
    for label, iaas, paas, saas in rows:
        rounded_box(draw, (140, y, 1660, y + 95), fill=(250, 252, 255), outline=(210, 221, 245), width=2, radius=18)
        draw_text_block(draw, (170, y + 22, 400, y + 72), label, load_font(22, True), PRIMARY)
        draw_text_block(draw, (465, y + 20, 750, y + 75), iaas, load_font(19), TEXT_DARK, align="center")
        draw_text_block(draw, (875, y + 20, 1160, y + 75), paas, load_font(19), TEXT_DARK, align="center")
        draw_text_block(draw, (1285, y + 20, 1570, y + 75), saas, load_font(19), TEXT_DARK, align="center")
        y += 125
    img.save(path)


def generate_ecosystem_diagram(path: Path) -> None:
    img, draw = diagram_canvas("Bản đồ hệ sinh thái Azure", "Các nhóm dịch vụ thường gặp khi thiết kế một hệ thống cloud")
    center_box = (712, 330, 1088, 688)
    rounded_box(draw, center_box, fill=(245, 249, 255), outline=PRIMARY, width=5, radius=42)
    draw_text_block(draw, (760, 445, 1040, 498), "MICROSOFT", load_font(28, True), TEXT_MUTED, align="center")
    draw_text_block(draw, (760, 500, 1040, 585), "AZURE", load_font(58, True), PRIMARY, align="center")
    draw_text_block(draw, (760, 590, 1040, 635), "Cloud ecosystem", load_font(20), TEXT_MUTED, align="center")

    node_boxes = [
        ((755, 150, 1045, 255), "Compute", "VMs, App Service", SECONDARY, ((900, 330), (900, 255))),
        ((1150, 245, 1460, 353), "Containers", "AKS, Container Apps", SUCCESS, ((1088, 350), (1150, 315))),
        ((1240, 465, 1550, 573), "Networking", "VNet, Front Door", WARNING, ((1088, 520), (1240, 520))),
        ((1150, 742, 1470, 850), "Security", "Defender, WAF", DANGER, ((1046, 688), (1150, 742))),
        ((740, 752, 1060, 860), "Monitoring", "Azure Monitor", SECONDARY, ((900, 688), (900, 752))),
        ((330, 742, 650, 850), "Databases", "Azure SQL, Cosmos DB", SUCCESS, ((754, 688), (650, 742))),
        ((250, 465, 560, 573), "Storage", "Blob, Files, Queues", WARNING, ((712, 520), (560, 520))),
        ((340, 245, 650, 353), "Hybrid + AI", "Azure Arc, OpenAI", PRIMARY, ((712, 350), (650, 315))),
    ]
    for box, title, subtitle, color, (line_start, line_end) in node_boxes:
        arrow(draw, line_start, line_end, color, width=5)
        rounded_box(draw, box, fill=WHITE, outline=color, width=4, radius=20)
        draw_text_block(draw, (box[0] + 20, box[1] + 16, box[2] - 20, box[1] + 50), title, load_font(24, True), color, align="center")
        draw_text_block(draw, (box[0] + 20, box[1] + 56, box[2] - 20, box[3] - 16), subtitle, load_font(17), TEXT_DARK, align="center")
        draw.ellipse((line_start[0] - 6, line_start[1] - 6, line_start[0] + 6, line_start[1] + 6), fill=color)

    rounded_box(draw, (150, 875, 1650, 955), fill=LIGHT_BG, outline=SECONDARY, width=3, radius=18)
    draw_text_block(
        draw,
        (190, 892, 1610, 940),
        "Điểm mạnh của Azure là khả năng kết hợp compute, data, network, security, monitoring và serverless trên cùng một nền tảng.",
        load_font(22),
        TEXT_DARK,
        align="center",
        line_gap=5,
    )
    img.save(path)


def generate_functions_flow_diagram(path: Path) -> None:
    img, draw = diagram_canvas("Azure Functions trong kiến trúc serverless", "Luồng demo: HTTP trigger, queue, function xử lý nền và storage")
    boxes = [
        ((120, 225, 430, 375), "Client / Sensor", "Gửi HTTP request\nPOST /readings", PRIMARY),
        ((520, 225, 860, 375), "HTTP Function", "Validate payload\nEnqueue message", SECONDARY),
        ((950, 225, 1290, 375), "Azure Queue", "Đệm tải và tách xử lý", WARNING),
        ((950, 470, 1290, 620), "Queue Function", "Xử lý bất đồng bộ", SUCCESS),
        ((950, 715, 1290, 865), "Azure Table Storage", "Lưu readings và phục vụ API truy vấn", PRIMARY),
    ]
    for box, title, body, color in boxes:
        rounded_box(draw, box, fill=LIGHT_BG, outline=color, width=5, radius=24)
        draw_text_block(draw, (box[0] + 20, box[1] + 18, box[2] - 20, box[1] + 66), title, load_font(24, True), color, align="center")
        draw_text_block(draw, (box[0] + 22, box[1] + 72, box[2] - 22, box[3] - 18), body, load_font(19), TEXT_DARK, align="center", line_gap=5)

    arrow(draw, (430, 300), (520, 300), SECONDARY, 8)
    arrow(draw, (860, 300), (950, 300), SECONDARY, 8)
    arrow(draw, (1120, 375), (1120, 470), SUCCESS, 8)
    arrow(draw, (1120, 620), (1120, 715), SUCCESS, 8)

    rounded_box(draw, (165, 540, 735, 825), fill=WHITE, outline=SECONDARY, width=4, radius=22)
    draw_text_block(draw, (205, 580, 695, 635), "Giá trị của serverless", load_font(28, True), SECONDARY)
    draw_text_block(
        draw,
        (205, 650, 695, 765),
        "Nhận request nhanh, đưa vào queue để xử lý bất đồng bộ, scale theo sự kiện và giảm công vận hành hạ tầng.",
        load_font(21),
        TEXT_DARK,
        line_gap=6,
    )
    img.save(path)


def generate_all_diagrams() -> dict[str, Path]:
    diagrams = {
        "models": ASSET_DIR / "seminar_service_models.png",
        "ecosystem": ASSET_DIR / "seminar_azure_ecosystem.png",
        "functions": ASSET_DIR / "seminar_functions_flow.png",
    }
    generate_service_model_diagram(diagrams["models"])
    generate_ecosystem_diagram(diagrams["ecosystem"])
    generate_functions_flow_diagram(diagrams["functions"])
    return diagrams


def set_background(slide, color: tuple[int, int, int]) -> None:
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = ppt_color(color)


def add_logo(slide, left: float = 10.8, top: float = 0.45, width: float = 1.7) -> None:
    slide.shapes.add_picture(str(LOGO_PATH), PptInches(left), PptInches(top), width=PptInches(width))


def add_slide_title(slide, title: str, subtitle: str | None = None, dark: bool = False) -> None:
    title_box = slide.shapes.add_textbox(PptInches(0.7), PptInches(0.42), PptInches(8.8), PptInches(0.95))
    tf = title_box.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = title
    r.font.size = PptPt(24)
    r.font.bold = True
    r.font.name = "Arial"
    r.font.color.rgb = ppt_color(WHITE if dark else PRIMARY)
    p.alignment = PP_ALIGN.LEFT
    if subtitle:
        sub = slide.shapes.add_textbox(PptInches(0.72), PptInches(1.17), PptInches(9.2), PptInches(0.55))
        tf2 = sub.text_frame
        tf2.word_wrap = True
        tf2.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
        p2 = tf2.paragraphs[0]
        r2 = p2.add_run()
        r2.text = subtitle
        r2.font.size = PptPt(10.5)
        r2.font.name = "Arial"
        r2.font.color.rgb = ppt_color((230, 236, 255) if dark else TEXT_MUTED)


def add_footer(slide, text: str) -> None:
    line = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, PptInches(0), PptInches(7.1), PptInches(13.333), PptInches(0.08))
    line.fill.solid()
    line.fill.fore_color.rgb = ppt_color(PRIMARY)
    line.line.fill.background()
    box = slide.shapes.add_textbox(PptInches(0.7), PptInches(7.18), PptInches(6.6), PptInches(0.25))
    p = box.text_frame.paragraphs[0]
    r = p.add_run()
    r.text = text
    r.font.size = PptPt(8.5)
    r.font.name = "Arial"
    r.font.color.rgb = ppt_color(TEXT_MUTED)


def add_card(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    title: str,
    body: str,
    accent: tuple[int, int, int],
    body_size: float = 11,
    title_size: float = 14,
) -> None:
    shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, PptInches(left), PptInches(top), PptInches(width), PptInches(height))
    shape.fill.solid()
    shape.fill.fore_color.rgb = ppt_color((250, 252, 255))
    shape.line.color.rgb = ppt_color(accent)
    shape.line.width = PptPt(1.8)
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    tf.margin_left = PptInches(0.16)
    tf.margin_right = PptInches(0.16)
    tf.margin_top = PptInches(0.12)
    tf.margin_bottom = PptInches(0.08)
    p1 = tf.paragraphs[0]
    r1 = p1.add_run()
    r1.text = title
    r1.font.size = PptPt(title_size)
    r1.font.bold = True
    r1.font.name = "Arial"
    r1.font.color.rgb = ppt_color(accent)
    p1.space_after = PptPt(6)
    p2 = tf.add_paragraph()
    r2 = p2.add_run()
    r2.text = body
    r2.font.size = PptPt(body_size)
    r2.font.name = "Arial"
    r2.font.color.rgb = ppt_color(TEXT_DARK)


def add_bullets(slide, left: float, top: float, width: float, height: float, items: list[str], font_size: float = 14) -> None:
    box = slide.shapes.add_textbox(PptInches(left), PptInches(top), PptInches(width), PptInches(height))
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    for index, item in enumerate(items):
        p = tf.paragraphs[0] if index == 0 else tf.add_paragraph()
        p.text = item
        p.level = 0
        p.font.size = PptPt(font_size)
        p.font.name = "Arial"
        p.font.color.rgb = ppt_color(TEXT_DARK)
        p.space_after = PptPt(8)
        p.bullet = True


def add_metric(slide, left: float, top: float, title: str, value: str, color: tuple[int, int, int]) -> None:
    add_card(slide, left, top, 2.45, 1.05, title, value, color, body_size=18, title_size=12)


def add_reference_table(slide) -> None:
    table = slide.shapes.add_table(11, 2, PptInches(0.75), PptInches(1.65), PptInches(11.85), PptInches(4.75)).table
    table.columns[0].width = PptInches(4.8)
    table.columns[1].width = PptInches(7.05)
    headers = ["Nguồn", "URL"]
    for col, text in enumerate(headers):
        cell = table.cell(0, col)
        cell.text = text
        cell.fill.solid()
        cell.fill.fore_color.rgb = ppt_color(PRIMARY)
        for paragraph in cell.text_frame.paragraphs:
            for run in paragraph.runs:
                run.font.size = PptPt(9)
                run.font.bold = True
                run.font.name = "Arial"
                run.font.color.rgb = ppt_color(WHITE)
    for row_idx, (label, url) in enumerate(zip(REFERENCE_LINES, REFERENCE_URLS), start=1):
        table.cell(row_idx, 0).text = label
        table.cell(row_idx, 1).text = url
        for col in range(2):
            cell = table.cell(row_idx, col)
            cell.fill.solid()
            cell.fill.fore_color.rgb = ppt_color((250, 252, 255))
            cell.text_frame.word_wrap = True
            cell.text_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
            for paragraph in cell.text_frame.paragraphs:
                for run in paragraph.runs:
                    run.font.size = PptPt(7.4)
                    run.font.name = "Arial"
                    run.font.color.rgb = ppt_color(TEXT_DARK if col == 0 else TEXT_MUTED)


def build_presentation(diagrams: dict[str, Path]) -> None:
    prs = Presentation()
    prs.slide_width = PptInches(13.333)
    prs.slide_height = PptInches(7.5)
    blank = prs.slide_layouts[6]

    slide = prs.slides.add_slide(blank)
    set_background(slide, PRIMARY)
    accent = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, PptInches(8.8), PptInches(0), PptInches(4.53), PptInches(7.5))
    accent.fill.solid()
    accent.fill.fore_color.rgb = ppt_color(SECONDARY)
    accent.line.fill.background()
    add_logo(slide, 0.72, 0.48, 2.2)
    add_slide_title(slide, "Hệ sinh thái dịch vụ đám mây Microsoft Azure", "Seminar môn Điện toán đám mây | Tổng quan hệ sinh thái dịch vụ cloud", dark=True)
    intro = slide.shapes.add_textbox(PptInches(0.72), PptInches(2.05), PptInches(6.8), PptInches(2.25))
    tf = intro.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = "Seminar trình bày Azure ở mức tổng quan: Azure là gì, các nhóm dịch vụ chính, vị trí của Azure Functions và cách liên hệ với mini-project của nhóm."
    r.font.size = PptPt(16)
    r.font.name = "Arial"
    r.font.color.rgb = ppt_color((231, 237, 255))
    p.space_after = PptPt(12)
    for member in MEMBERS:
        mp = tf.add_paragraph()
        mp.text = member
        mp.font.size = PptPt(11)
        mp.font.name = "Arial"
        mp.font.color.rgb = ppt_color((231, 237, 255))
    slide.shapes.add_picture(str(diagrams["ecosystem"]), PptInches(8.95), PptInches(1.2), width=PptInches(3.95), height=PptInches(4.95))
    add_footer(slide, "Seminar Điện toán đám mây")

    slide = prs.slides.add_slide(blank)
    set_background(slide, WHITE)
    add_logo(slide)
    add_slide_title(slide, "Mục tiêu và nội dung seminar", "Phần seminar bổ sung nền tảng Azure để liên kết với bài tập lớn Azure Functions")
    add_card(slide, 0.8, 1.8, 3.7, 2.2, "Nội dung", "Azure là gì; mô hình IaaS, PaaS, SaaS; compute, storage, database, networking, monitoring, security và serverless.", SECONDARY)
    add_card(slide, 4.8, 1.8, 3.7, 2.2, "Vì sao chọn Azure", "Phù hợp với mini-project đã triển khai bằng Azure Functions, Queue Storage và Table Storage.", SUCCESS)
    add_card(slide, 8.8, 1.8, 3.7, 2.2, "Thông điệp chính", "Azure không chỉ là máy ảo, mà là một ecosystem cloud đầy đủ cho ứng dụng, dữ liệu, tích hợp và vận hành.", PRIMARY)
    add_bullets(slide, 1.0, 4.65, 11.5, 1.2, [
        "Sau seminar, người nghe có thể đọc được một kiến trúc Azure ở mức tổng quan.",
        "Nhóm có thể giải thích vị trí của Azure Functions trong hướng serverless/event-driven.",
        "Nội dung seminar và mini-project trở thành một câu chuyện thống nhất: lý thuyết Azure -> demo backend cloud.",
    ], font_size=14)
    add_footer(slide, "Mục tiêu seminar")

    slide = prs.slides.add_slide(blank)
    set_background(slide, (248, 250, 255))
    add_logo(slide)
    add_slide_title(slide, "Azure tổng quan và mô hình dịch vụ", "Azure bao phủ từ infrastructure đến managed services và ứng dụng sẵn có")
    slide.shapes.add_picture(str(diagrams["models"]), PptInches(0.7), PptInches(1.55), width=PptInches(7.25))
    add_card(slide, 8.25, 1.7, 4.1, 1.35, "Azure là gì?", "Nền tảng cloud của Microsoft cho phép xây dựng, deploy và vận hành ứng dụng trên hạ tầng do Microsoft quản lý.", PRIMARY)
    add_card(slide, 8.25, 3.2, 4.1, 1.35, "Điểm cần nhớ", "Azure gồm nhiều nhóm dịch vụ: compute, storage, database, networking, monitoring, security, hybrid và AI.", SECONDARY)
    add_card(slide, 8.25, 4.7, 4.1, 1.35, "Liên hệ bài tập lớn", "Mini-project nằm ở nhóm PaaS/serverless: Azure Functions kết hợp Queue Storage và Table Storage.", SUCCESS)
    add_footer(slide, "Tổng quan Azure")

    slide = prs.slides.add_slide(blank)
    set_background(slide, WHITE)
    add_logo(slide)
    add_slide_title(slide, "Hệ sinh thái dịch vụ Azure", "Một cách nhìn gọn các nhóm dịch vụ quan trọng trong Azure")
    slide.shapes.add_picture(str(diagrams["ecosystem"]), PptInches(0.72), PptInches(1.5), width=PptInches(8.25))
    add_card(slide, 9.3, 1.85, 3.05, 1.15, "Compute", "VMs, App Service, AKS, Azure Functions.", SECONDARY)
    add_card(slide, 9.3, 3.15, 3.05, 1.15, "Dữ liệu", "Blob Storage, Azure SQL, Cosmos DB và Storage Account.", SUCCESS)
    add_card(slide, 9.3, 4.45, 3.05, 1.15, "Vận hành", "Networking, Monitor, Defender for Cloud giúp hệ thống vận hành nghiêm túc.", PRIMARY)
    add_footer(slide, "Bản đồ dịch vụ Azure")

    slide = prs.slides.add_slide(blank)
    set_background(slide, (248, 250, 255))
    add_logo(slide)
    add_slide_title(slide, "Cụm dịch vụ compute", "Azure cho nhiều mức control và abstraction khác nhau khi chạy workload")
    add_card(slide, 0.8, 1.75, 2.9, 3.7, "Azure Virtual Machines", "IaaS, nhiều control nhất. Phù hợp migration, workload cần quản lý OS/runtime/network chi tiết.", PRIMARY)
    add_card(slide, 3.95, 1.75, 2.9, 3.7, "Azure App Service", "PaaS cho web apps và APIs. Deploy nhanh, giảm công quản lý hạ tầng.", SECONDARY)
    add_card(slide, 7.1, 1.75, 2.9, 3.7, "Azure Kubernetes Service", "Managed Kubernetes cho container, microservices và workload cloud-native.", WARNING)
    add_card(slide, 10.25, 1.75, 2.25, 3.7, "Azure Functions", "Serverless compute được kích hoạt theo sự kiện. Đây là dịch vụ nhóm dùng trong mini-project.", SUCCESS)
    add_footer(slide, "Dịch vụ compute")

    slide = prs.slides.add_slide(blank)
    set_background(slide, WHITE)
    add_logo(slide)
    add_slide_title(slide, "Storage và database", "Azure tách rõ lưu trữ đối tượng, dữ liệu quan hệ và NoSQL theo từng bài toán")
    add_card(slide, 0.8, 1.75, 3.65, 1.6, "Azure Blob Storage", "Object storage cho ảnh, tài liệu, log, backup, archive, media và data lake.", SECONDARY)
    add_card(slide, 0.8, 3.65, 3.65, 1.6, "Storage Account", "Umbrella cho blobs, files, queues và tables. Rất hợp với demo cloud/serverless.", SUCCESS)
    add_card(slide, 4.8, 1.75, 3.65, 1.6, "Azure SQL Database", "Relational database dạng PaaS, giảm patching, backup và monitoring cho người dùng.", PRIMARY)
    add_card(slide, 4.8, 3.65, 3.65, 1.6, "Azure Cosmos DB", "NoSQL phân tán toàn cầu, hợp cho JSON data, low latency và horizontal scale.", WARNING)
    add_card(slide, 8.8, 1.75, 3.6, 3.5, "Gợi ý cách chọn", "Blob cho file/log; Azure SQL cho schema và transaction; Cosmos DB cho JSON/global scale; Queue/Table rất hợp cho telemetry và serverless flow.", SECONDARY)
    add_footer(slide, "Dịch vụ dữ liệu")

    slide = prs.slides.add_slide(blank)
    set_background(slide, (248, 250, 255))
    add_logo(slide)
    add_slide_title(slide, "Networking, monitoring và security", "Ba lớp vận hành giúp Azure không chỉ dùng cho demo mà còn phù hợp hệ thống nghiêm túc")
    add_card(slide, 0.8, 1.75, 3.65, 3.65, "Azure Networking", "VNet, Private Link, Load Balancer, Application Gateway, Front Door, VPN Gateway và ExpressRoute.", SECONDARY)
    add_card(slide, 4.8, 1.75, 3.65, 3.65, "Azure Monitor", "Thu thập metrics, logs, traces và events; hỗ trợ quan sát app, VM, Kubernetes, network và hybrid resources.", SUCCESS)
    add_card(slide, 8.8, 1.75, 3.65, 3.65, "Defender for Cloud", "Cloud security posture và workload protection; hỗ trợ hybrid, multicloud và security recommendations.", DANGER)
    add_footer(slide, "Vận hành nền tảng")

    slide = prs.slides.add_slide(blank)
    set_background(slide, WHITE)
    add_logo(slide)
    add_slide_title(slide, "Serverless với Azure Functions", "Azure Functions là cầu nối rõ nhất giữa seminar Azure và mini-project của nhóm")
    slide.shapes.add_picture(str(diagrams["functions"]), PptInches(0.7), PptInches(1.55), width=PptInches(7.15))
    add_card(slide, 8.15, 1.65, 4.25, 1.1, "Điểm cần nhớ", "Function được kích hoạt bởi trigger và có thể nối dịch vụ Azure bằng bindings.", PRIMARY)
    add_card(slide, 8.15, 2.95, 4.25, 1.1, "Use case tiêu biểu", "HTTP APIs, queue processing, timer jobs, blob processing và automation.", SECONDARY)
    add_card(slide, 8.15, 4.25, 4.25, 1.1, "Liên hệ demo", "Mini-project dùng HTTP trigger, Queue trigger, Queue Storage và Table Storage.", SUCCESS)
    if MINI_PROJECT_ARCH_PATH.exists():
        frame = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, PptInches(8.9), PptInches(5.46), PptInches(3.0), PptInches(1.52))
        frame.fill.solid()
        frame.fill.fore_color.rgb = ppt_color((250, 252, 255))
        frame.line.color.rgb = ppt_color((190, 205, 235))
        frame.line.width = PptPt(1.4)
        slide.shapes.add_picture(str(MINI_PROJECT_ARCH_PATH), PptInches(9.03), PptInches(5.55), width=PptInches(2.72))
    add_footer(slide, "Azure Functions")

    slide = prs.slides.add_slide(blank)
    set_background(slide, (248, 250, 255))
    add_logo(slide)
    add_slide_title(slide, "Ứng dụng thực tế", "Azure phù hợp nhiều dạng workload, không chỉ hosting website")
    add_card(slide, 0.8, 1.75, 5.55, 1.55, "Web apps và APIs", "App Service cho web/API managed; Functions cho micro APIs, webhook và automation; Front Door/Application Gateway cho routing.", SECONDARY)
    add_card(slide, 6.8, 1.75, 5.55, 1.55, "IoT và event ingestion", "Queue, Event Hubs, Functions và storage cho telemetry. Mini-project của nhóm là minh họa trực tiếp.", SUCCESS)
    add_card(slide, 0.8, 3.75, 5.55, 1.55, "Data và analytics", "Blob Storage, Azure SQL, Cosmos DB, Databricks, Fabric; phù hợp từ operational data đến analytics/AI.", WARNING)
    add_card(slide, 6.8, 3.75, 5.55, 1.55, "Hybrid / enterprise systems", "VNet, VPN, ExpressRoute, Defender for Cloud, Azure Arc; hỗ trợ migration dần dần và governance nghiêm túc.", DANGER)
    add_footer(slide, "Ứng dụng thực tế")

    slide = prs.slides.add_slide(blank)
    set_background(slide, WHITE)
    add_logo(slide)
    add_slide_title(slide, "Ưu điểm và hạn chế", "Cần nhìn Azure cân bằng: mạnh, nhiều dịch vụ, nhưng cần phạm vi và governance tốt")
    add_card(slide, 0.8, 1.75, 5.55, 3.8, "Ưu điểm", "• Hệ sinh thái rộng và liên thông tốt.\n• Nhiều dịch vụ managed giúp tăng tốc phát triển.\n• Hỗ trợ hybrid, security, monitoring và governance.\n• Rất hợp cho PaaS/serverless như Azure Functions.", SUCCESS, body_size=12)
    add_card(slide, 6.8, 1.75, 5.55, 3.8, "Hạn chế và trade-off", "• Danh mục dịch vụ lớn nên người mới dễ bị ngợp.\n• Chi phí có thể tăng nếu chọn sai tier.\n• Networking/security phức tạp khi hệ thống lớn.\n• Cần cân nhắc vendor lock-in nếu muốn multicloud.", WARNING, body_size=12)
    add_footer(slide, "Đánh giá")

    slide = prs.slides.add_slide(blank)
    set_background(slide, (248, 250, 255))
    add_logo(slide)
    add_slide_title(slide, "Kết luận", "Tổng hợp những điểm seminar muốn để lại")
    add_card(slide, 0.8, 1.75, 3.65, 2.9, "Ý chính 1", "Azure là một nền tảng cloud đầy đủ, không chỉ là tập hợp máy ảo.", PRIMARY)
    add_card(slide, 4.8, 1.75, 3.65, 2.9, "Ý chính 2", "Azure Functions thể hiện rõ tinh thần serverless và event-driven.", SECONDARY)
    add_card(slide, 8.8, 1.75, 3.65, 2.9, "Ý chính 3", "Seminar và mini-project bổ trợ nhau: lý thuyết Azure -> demo backend serverless.", SUCCESS)
    add_bullets(slide, 1.15, 5.1, 11.0, 0.7, ["Nói ngắn gọn: Azure là lựa chọn đáng cân nhắc khi cần cloud platform mạnh, nhiều dịch vụ managed và dễ đi theo hướng cloud-native."], font_size=14)
    add_footer(slide, "Kết luận")

    slide = prs.slides.add_slide(blank)
    set_background(slide, WHITE)
    add_logo(slide)
    add_slide_title(slide, "Tài liệu tham khảo", "Nguồn chính thống được sử dụng để tổng hợp nội dung seminar")
    add_reference_table(slide)
    qna = slide.shapes.add_textbox(PptInches(5.1), PptInches(6.55), PptInches(3.2), PptInches(0.45))
    p = qna.text_frame.paragraphs[0]
    r = p.add_run()
    r.text = "Q&A"
    r.font.size = PptPt(22)
    r.font.bold = True
    r.font.color.rgb = ppt_color(SECONDARY)
    p.alignment = PP_ALIGN.CENTER
    add_footer(slide, "Tài liệu tham khảo")

    prs.save(PPTX_PATH)


def build_contact_sheet() -> None:
    img = Image.new("RGB", (1500, 930), (245, 248, 255))
    draw = ImageDraw.Draw(img)
    draw_text_block(draw, (40, 26, 1460, 70), "Seminar Azure - kiểm tra template", load_font(30, True), PRIMARY)
    draw_text_block(
        draw,
        (40, 84, 1460, 136),
        "Deck đã được dùng lại style của slide bài tập lớn: cover xanh đậm, nội dung nền sáng, card trắng/nhạt, logo góc phải và footer xanh.",
        load_font(20),
        TEXT_DARK,
    )
    previews = [
        (ASSET_DIR / "seminar_service_models.png", "Mô hình dịch vụ"),
        (ASSET_DIR / "seminar_azure_ecosystem.png", "Hệ sinh thái Azure"),
        (ASSET_DIR / "seminar_functions_flow.png", "Luồng Azure Functions"),
        (MINI_PROJECT_ARCH_PATH, "Liên hệ mini-project"),
    ]
    x_positions = [50, 780, 50, 780]
    y_positions = [170, 170, 540, 540]
    for (path, label), x, y in zip(previews, x_positions, y_positions):
        draw.rounded_rectangle((x, y, x + 660, y + 300), radius=18, fill=WHITE, outline=(190, 205, 235), width=2)
        if path.exists():
            preview = Image.open(path).convert("RGB")
            preview.thumbnail((620, 238))
            img.paste(preview, (x + 20, y + 20))
        draw_text_block(draw, (x + 20, y + 260, x + 640, y + 290), label, load_font(18, True), PRIMARY, align="center")
    img.save(CONTACT_SHEET_PATH)


def main() -> None:
    ensure_dirs()
    diagrams = generate_all_diagrams()
    build_presentation(diagrams)
    build_contact_sheet()
    print("Generated seminar deck with Vietnamese diacritics and template-style layout.")


if __name__ == "__main__":
    main()
