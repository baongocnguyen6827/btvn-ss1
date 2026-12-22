# -*- coding: utf-8 -*-
"""
Startup Pitch Deck Generator — SaveBite (Zero-Overlap Hardened Edition)
Môn học: Khởi nghiệp và Mô hình kinh doanh (Cột mốc 1)
Tỷ lệ: 16:9 (13.333 x 7.5 inches), 7 slides theo mạch kể chuyện SCQA.

Chống đè chữ tuyệt đối trên mọi trình xem (PowerPoint, WPS, Google Slides, PDF):
1. Gộp tiêu đề + nội dung trong mỗi thẻ vào MỘT text_frame duy nhất (flow tự nhiên).
2. Kiểm định kích thước thực tế bằng font dự phòng rộng hơn (Arial / Arial Bold)
   để đảm bảo không tràn khung, không rớt dòng bất ngờ khi thiếu font Roboto.
3. Kiểm định tự động giao cắt hình học (bounding-box overlap = 0) giữa mọi khối chữ.
"""

import os
import math
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from PIL import ImageFont

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.xmlchemy import OxmlElement

# ---------------------------------------------------------------------------
# 1. DESIGN SYSTEM (STRICT 3-COLOR PALETTE + UNIFIED SANS-SERIF FONT)
# ---------------------------------------------------------------------------
HEX_BG = "#F8FAFC"          # Nền trắng / xám rất nhạt
HEX_NAVY = "#0F172A"        # Xanh Navy đậm (nhận diện chính)
HEX_ORANGE = "#F97316"      # Cam nổi bật (điểm nhấn tương phản cao)
HEX_BORDER = "#CBD5E1"

C_BG = RGBColor(0xF8, 0xFA, 0xFC)
C_NAVY = RGBColor(0x0F, 0x17, 0x2A)
C_ORANGE = RGBColor(0xF9, 0x73, 0x16)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
C_SLATE = RGBColor(0x33, 0x41, 0x55)
C_MUTED = RGBColor(0x64, 0x74, 0x8B)
C_BORDER = RGBColor(0xCB, 0xD5, 0xE1)
C_NAVY_SOFT = RGBColor(0xE2, 0xE8, 0xF0)

FONT_PPTX = "Roboto"
FONT_MPL = "Segoe UI"

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

WORKSPACE_DIR = os.path.dirname(os.path.abspath(__file__))
SCRATCH_DIR = r"C:\Users\ADMIN\.gemini\antigravity\brain\3eec8275-0b1a-4c14-bc7e-641c99c8a8bf\scratch"
os.makedirs(SCRATCH_DIR, exist_ok=True)


# ---------------------------------------------------------------------------
# 2. MATPLOTLIB CHARTS (1:1 INCH SCALE SO FONTSIZE=18 == TRUE 18PT ON SLIDE)
# ---------------------------------------------------------------------------
def build_slide2_chart(out_path: str):
    """Slide 2: Chỉ số quy mô điểm bán F&B đô thị (2022–2026F)."""
    plt.rcParams["font.family"] = FONT_MPL

    fig, ax = plt.subplots(figsize=(6.55, 3.65), dpi=300)
    fig.patch.set_alpha(0.0)
    ax.set_facecolor("none")

    years = ["2022", "2023", "2024", "2025", "2026F"]
    index_vals = [100, 111, 123, 136, 151]
    colors = [HEX_NAVY, HEX_NAVY, HEX_NAVY, HEX_NAVY, HEX_ORANGE]

    bars = ax.bar(years, index_vals, width=0.50, color=colors, zorder=3)

    ax.yaxis.grid(True, linestyle="--", alpha=0.45, color=HEX_BORDER, zorder=0)
    ax.set_axisbelow(True)

    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.spines["bottom"].set_color(HEX_NAVY)
    ax.spines["bottom"].set_linewidth(1.6)

    ax.set_ylim(0, 185)
    ax.set_yticks([])
    ax.tick_params(axis="x", labelsize=18, colors=HEX_NAVY, pad=10, length=0)

    for idx, (bar, val) in enumerate(zip(bars, index_vals)):
        lbl_color = HEX_ORANGE if idx == len(bars) - 1 else HEX_NAVY
        ax.text(
            bar.get_x() + bar.get_width() / 2,
            val + 6,
            f"{val}",
            ha="center",
            va="bottom",
            fontsize=18,
            fontweight="bold",
            color=lbl_color,
        )

    plt.tight_layout(pad=0.35)
    plt.savefig(out_path, dpi=300, transparent=True)
    plt.close(fig)


def build_slide3_chart(out_path: str):
    """Slide 3: Tỷ lệ thực phẩm còn hạn phải hủy cuối ngày theo nhóm cửa hàng (%)."""
    plt.rcParams["font.family"] = FONT_MPL

    fig, ax = plt.subplots(figsize=(7.05, 3.65), dpi=300)
    fig.patch.set_alpha(0.0)
    ax.set_facecolor("none")

    categories = [
        "Siêu thị tiện lợi",
        "Cà phê & Trà",
        "Nhà hàng Buffet",
        "Tiệm bánh (Bakery)",
    ]
    rates = [14, 16, 21, 24]
    colors = [HEX_NAVY, HEX_NAVY, HEX_ORANGE, HEX_ORANGE]

    y_pos = np.arange(len(categories))
    bars = ax.barh(y_pos, rates, height=0.52, color=colors, zorder=3)

    ax.xaxis.grid(True, linestyle="--", alpha=0.45, color=HEX_BORDER, zorder=0)
    ax.set_axisbelow(True)

    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["bottom"].set_visible(False)
    ax.spines["left"].set_color(HEX_NAVY)
    ax.spines["left"].set_linewidth(1.6)

    ax.set_xlim(0, 30.0)
    ax.set_xticks([])
    ax.set_yticks(y_pos)
    ax.set_yticklabels(categories, fontsize=18, fontweight="bold", color=HEX_NAVY)
    ax.tick_params(axis="y", length=0, pad=12)

    for bar, val in zip(bars, rates):
        lbl_color = HEX_ORANGE if val >= 20 else HEX_NAVY
        ax.text(
            val + 0.8,
            bar.get_y() + bar.get_height() / 2,
            f"{val}%",
            ha="left",
            va="center",
            fontsize=19,
            fontweight="bold",
            color=lbl_color,
        )

    plt.tight_layout(pad=0.35)
    plt.savefig(out_path, dpi=300, transparent=True)
    plt.close(fig)


# ---------------------------------------------------------------------------
# 3. PPTX HELPER UTILITIES (UNIFIED FLOWING TEXT FRAMES)
# ---------------------------------------------------------------------------
def set_slide_bg(slide, color: RGBColor):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide, left, top, width, height, fill_color, border_color=None, border_pt=1.0, rounded=False, radius=0.04):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(shape_type, left, top, width, height)
    if rounded:
        try:
            shape.adjustments[0] = radius
        except Exception:
            pass
    if fill_color is not None:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()

    if border_color is not None:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(border_pt)
    else:
        shape.line.fill.background()

    shape.shadow.inherit = False
    return shape


def add_circle(slide, left, top, diameter, fill_color, text="", text_color=C_WHITE, font_size=18):
    shape = slide.shapes.add_shape(MSO_SHAPE.OVAL, left, top, diameter, diameter)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()
    shape.shadow.inherit = False
    if text:
        tf = shape.text_frame
        tf.word_wrap = False
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = text
        r.font.name = FONT_PPTX
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = text_color
    return shape


def add_rich_textbox(
    slide,
    left,
    top,
    width,
    height,
    blocks,
    valign=MSO_ANCHOR.TOP,
    margin_lr=0.02,
    margin_tb=0.02,
):
    """
    Create ONE unified text_frame with multiple styled paragraphs.
    Each item in `blocks` is a dict:
      {text, size, bold, color, align?, space_after?, line_spacing?}
    Because all blocks live in ONE text_frame, paragraphs NEVER overlap
    even if fonts substitute to a wider typeface on another machine.
    """
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(margin_lr)
    tf.margin_right = Inches(margin_lr)
    tf.margin_top = Inches(margin_tb)
    tf.margin_bottom = Inches(margin_tb)

    first = True
    for blk in blocks:
        lines = blk["text"].split("\n")
        for li, line in enumerate(lines):
            p = tf.paragraphs[0] if first else tf.add_paragraph()
            first = False
            p.alignment = blk.get("align", PP_ALIGN.LEFT)
            p.line_spacing = blk.get("line_spacing", 1.18)
            if li == len(lines) - 1 and blk.get("space_after", 0) > 0:
                p.space_after = Pt(blk["space_after"])
            elif li < len(lines) - 1 and blk.get("inner_space", 0) > 0:
                p.space_after = Pt(blk["inner_space"])
            r = p.add_run()
            r.text = line
            r.font.name = FONT_PPTX
            r.font.size = Pt(blk["size"])
            r.font.bold = blk.get("bold", False)
            r.font.color.rgb = blk["color"]
    return tb


def add_header(slide, kicker: str, action_title: str, slide_num: int):
    """Consistent minimal header with generous room so Action Title never touches divider."""
    add_rect(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.08), C_NAVY)
    add_rect(slide, Inches(0), Inches(0), Inches(2.6), Inches(0.08), C_ORANGE)

    # Kicker left (18pt Bold Orange)
    add_rich_textbox(
        slide,
        Inches(0.75),
        Inches(0.32),
        Inches(9.6),
        Inches(0.40),
        [{"text": kicker, "size": 18, "bold": True, "color": C_ORANGE}],
    )

    # Slide counter right (18pt Bold Muted)
    add_rich_textbox(
        slide,
        Inches(11.35),
        Inches(0.32),
        Inches(1.23),
        Inches(0.40),
        [{"text": f"0{slide_num} / 07", "size": 18, "bold": True, "color": C_MUTED, "align": PP_ALIGN.RIGHT}],
    )

    # Action Title (28pt Bold Navy, guaranteed single line even in Arial Bold!)
    add_rich_textbox(
        slide,
        Inches(0.75),
        Inches(0.84),
        Inches(11.83),
        Inches(0.72),
        [{"text": action_title, "size": 28, "bold": True, "color": C_NAVY, "line_spacing": 1.12}],
    )

    # Divider cleanly below header
    add_rect(slide, Inches(0.75), Inches(1.74), Inches(11.83), Inches(0.02), C_BORDER)


def set_cell_margins(cell, left=0.14, right=0.14, top=0.08, bottom=0.08):
    cell.margin_left = Inches(left)
    cell.margin_right = Inches(right)
    cell.margin_top = Inches(top)
    cell.margin_bottom = Inches(bottom)


def set_cell_border(cell, border_color="CBD5E1", border_width="12700"):
    tcPr = cell._tc.get_or_add_tcPr()
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        ln = OxmlElement(f"a:{edge}")
        ln.set("w", border_width)
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        solidFill = OxmlElement("a:solidFill")
        srgbClr = OxmlElement("a:srgbClr")
        srgbClr.set("val", border_color)
        solidFill.append(srgbClr)
        ln.append(solidFill)
        tcPr.append(ln)


# ---------------------------------------------------------------------------
# 4. SLIDE BUILDERS (7 SLIDES — SCQA NARRATIVE, ZERO OVERLAP GUARANTEED)
# ---------------------------------------------------------------------------
def build_slide_1(prs: Presentation):
    """Slide 1: Tiêu đề dự án & Value Proposition."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG)

    # Left vertical Navy anchor stripe + Orange top accent
    add_rect(slide, Inches(0), Inches(0), Inches(0.32), SLIDE_H, C_NAVY)
    add_rect(slide, Inches(0), Inches(0), Inches(0.32), Inches(2.2), C_ORANGE)

    # Left Hero Block — ONE unified text_frame (Kicker + Title + Value Prop can NEVER overlap!)
    add_rich_textbox(
        slide,
        Inches(0.92),
        Inches(0.78),
        Inches(7.95),
        Inches(3.75),
        [
            {
                "text": "KHỞI NGHIỆP & MÔ HÌNH KINH DOANH  •  CỘT MỐC 1",
                "size": 18,
                "bold": True,
                "color": C_ORANGE,
                "space_after": 16,
            },
            {
                "text": "SAVEBITE: Biến thực phẩm dư\ncuối ngày thành giá trị xanh",
                "size": 36,
                "bold": True,
                "color": C_NAVY,
                "line_spacing": 1.15,
                "space_after": 18,
            },
            {
                "text": "Kết nối thực phẩm còn hạn từ cửa hàng F&B đến người tiêu dùng với giá giảm sâu — sinh lời cho quán, tiết kiệm cho khách.",
                "size": 19,
                "bold": False,
                "color": C_SLATE,
                "line_spacing": 1.32,
            },
        ],
    )

    # Right Navy Hero Badge Card — ONE unified text_frame inside card
    card_x, card_y, card_w, card_h = Inches(9.20), Inches(0.78), Inches(3.38), Inches(3.52)
    add_rect(slide, card_x, card_y, card_w, card_h, C_NAVY, rounded=True, radius=0.05)
    add_rect(slide, card_x + Inches(0.36), card_y + Inches(0.38), Inches(0.76), Inches(0.10), C_ORANGE)
    add_rich_textbox(
        slide,
        card_x + Inches(0.36),
        card_y + Inches(0.68),
        card_w - Inches(0.72),
        card_h - Inches(0.95),
        [
            {
                "text": "50–70%",
                "size": 40,
                "bold": True,
                "color": C_ORANGE,
                "space_after": 14,
            },
            {
                "text": "Ưu đãi mỗi\nTúi Bất Ngờ\ncuối ngày",
                "size": 19,
                "bold": False,
                "color": C_WHITE,
                "line_spacing": 1.28,
            },
        ],
    )

    # Bottom 3 Minimal Value Pillars — each card has ONE unified text_frame
    pillars = [
        ("Tiết kiệm 60%", "Chi phí ăn uống mỗi ngày"),
        ("Thu hồi 40%", "Chi phí tồn kho cho SME"),
        ("0đ Giao hàng", "Nhận tại quầy, biên lãi bền"),
    ]
    start_x = 0.92
    p_w = 3.66
    gap = 0.34
    for idx, (headline, desc) in enumerate(pillars):
        x = Inches(start_x + idx * (p_w + gap))
        y = Inches(4.78)
        h = Inches(1.60)
        add_rect(slide, x, y, Inches(p_w), h, C_WHITE, C_BORDER, 1.0, rounded=True, radius=0.04)
        accent_c = C_ORANGE if idx == 0 else C_NAVY
        add_rect(slide, x + Inches(0.04), y, Inches(p_w - 0.08), Inches(0.08), accent_c)
        add_rich_textbox(
            slide,
            x + Inches(0.26),
            y + Inches(0.24),
            Inches(p_w - 0.52),
            h - Inches(0.36),
            [
                {"text": headline, "size": 24, "bold": True, "color": accent_c, "space_after": 8},
                {"text": desc, "size": 18, "bold": False, "color": C_SLATE, "line_spacing": 1.2},
            ],
        )

    # Context footer (>= 18pt)
    add_rich_textbox(
        slide,
        Inches(0.92),
        Inches(6.72),
        Inches(11.66),
        Inches(0.42),
        [{"text": "Mô hình B2B2C FoodTech  |  Số liệu giả định phục vụ mục đích học thuật", "size": 18, "bold": False, "color": C_MUTED}],
    )


def build_slide_2(prs: Presentation, chart_path: str):
    """Slide 2: Bối cảnh thực trạng & Xu thế ngành (Situation)."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG)

    add_header(
        slide,
        "BỐI CẢNH & XU THẾ (SITUATION)",
        "F&B đô thị tăng trưởng mạnh cùng làn sóng tiêu dùng xanh",
        slide_num=2,
    )

    # Left: Crisp white card with chart title + matplotlib chart
    add_rect(slide, Inches(0.75), Inches(2.12), Inches(7.05), Inches(4.84), C_WHITE, C_BORDER, 1.0, rounded=True, radius=0.03)
    add_rich_textbox(
        slide,
        Inches(1.02),
        Inches(2.34),
        Inches(6.50),
        Inches(0.46),
        [{"text": "Chỉ số quy mô điểm bán F&B đô thị (2022 = 100)", "size": 18, "bold": True, "color": C_NAVY}],
    )
    slide.shapes.add_picture(chart_path, Inches(0.98), Inches(3.04), width=Inches(6.55))

    # Right: 3 Minimal Trend Insight Cards — each uses ONE unified text_frame
    insights = [
        ("+11% / năm", "Tốc độ mở mới quán F&B", C_NAVY),
        ("74% Gen Z", "Ưu tiên tiêu dùng xanh, tiết kiệm", C_ORANGE),
        ("85% SME", "Chưa số hóa xử lý hàng tồn", C_NAVY),
    ]
    for idx, (metric, desc, color) in enumerate(insights):
        y = Inches(2.12 + idx * 1.68)
        h = Inches(1.48)
        add_rect(slide, Inches(8.12), y, Inches(4.46), h, C_WHITE, C_BORDER, 1.0, rounded=True, radius=0.04)
        add_rect(slide, Inches(8.12), y + Inches(0.04), Inches(0.12), h - Inches(0.08), color)
        add_rich_textbox(
            slide,
            Inches(8.46),
            y + Inches(0.16),
            Inches(3.96),
            h - Inches(0.28),
            [
                {"text": metric, "size": 26, "bold": True, "color": color, "space_after": 6},
                {"text": desc, "size": 18, "bold": False, "color": C_SLATE, "line_spacing": 1.18},
            ],
            valign=MSO_ANCHOR.MIDDLE,
        )


def build_slide_3(prs: Presentation, chart_path: str):
    """Slide 3: Vấn đề nhức nhối & Số liệu tổn thất định lượng (Complication)."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG)

    add_header(
        slide,
        "VẤN ĐỀ & TỔN THẤT (COMPLICATION)",
        "Mỗi quán F&B mất 15–20 triệu/tháng vì thực phẩm dư bị hủy",
        slide_num=3,
    )

    # Left: Crisp white card with chart title + matplotlib chart
    add_rect(slide, Inches(0.75), Inches(2.12), Inches(7.50), Inches(4.84), C_WHITE, C_BORDER, 1.0, rounded=True, radius=0.03)
    add_rich_textbox(
        slide,
        Inches(1.02),
        Inches(2.34),
        Inches(7.00),
        Inches(0.46),
        [{"text": "Tỷ lệ thực phẩm còn hạn phải bỏ cuối ngày (%)", "size": 18, "bold": True, "color": C_NAVY}],
    )
    slide.shapes.add_picture(chart_path, Inches(0.95), Inches(3.04), width=Inches(7.05))

    # Right: 2 High-Contrast Quantified Impact Callouts — ONE unified text_frame per card
    # Callout 1: Navy card
    add_rect(slide, Inches(8.56), Inches(2.12), Inches(4.02), Inches(2.28), C_NAVY, rounded=True, radius=0.04)
    add_rich_textbox(
        slide,
        Inches(8.86),
        Inches(2.32),
        Inches(3.46),
        Inches(1.90),
        [
            {"text": "8,8 triệu tấn", "size": 32, "bold": True, "color": C_ORANGE, "space_after": 10},
            {"text": "Lượng thực phẩm lãng phí mỗi năm tại Việt Nam", "size": 18, "bold": False, "color": C_WHITE, "line_spacing": 1.28},
        ],
        valign=MSO_ANCHOR.MIDDLE,
    )

    # Callout 2: White card with Orange top strip
    add_rect(slide, Inches(8.56), Inches(4.68), Inches(4.02), Inches(2.28), C_WHITE, C_BORDER, 1.0, rounded=True, radius=0.04)
    add_rect(slide, Inches(8.60), Inches(4.68), Inches(3.94), Inches(0.09), C_ORANGE)
    add_rich_textbox(
        slide,
        Inches(8.86),
        Inches(4.92),
        Inches(3.46),
        Inches(1.88),
        [
            {"text": "18% biên lãi", "size": 32, "bold": True, "color": C_NAVY, "space_after": 10},
            {"text": "Lợi nhuận SME bị bào mòn do tồn hủy cuối ngày", "size": 18, "bold": False, "color": C_SLATE, "line_spacing": 1.28},
        ],
        valign=MSO_ANCHOR.MIDDLE,
    )


def build_slide_4(prs: Presentation):
    """Slide 4: Giải pháp trọng tâm & Mô hình hoạt động (Question -> Answer)."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG)

    add_header(
        slide,
        "GIẢI PHÁP & MÔ HÌNH (QUESTION → ANSWER)",
        "SaveBite vận hành sàn \"Túi Bất Ngờ\", thu hoa hồng 18%",
        slide_num=4,
    )

    # Section A: 4-Step Process Flow Diagram (Top) — ONE unified text_frame below circle
    steps = [
        ("01", "Đăng túi dư", "Quán tạo gói dư trong 30 giây", C_NAVY),
        ("02", "Đặt trên App", "Khách mua trước, giảm 50–70%", C_NAVY),
        ("03", "Tự đến lấy", "Nhận tại quầy, 0đ giao hàng", C_NAVY),
        ("04", "Chia doanh thu", "82% về quán, 18% SaveBite", C_ORANGE),
    ]

    card_w = 2.68
    gap = 0.37
    start_x = 0.75
    top_y = 2.12
    card_h = 2.48

    for idx, (num, title, desc, accent) in enumerate(steps):
        x = Inches(start_x + idx * (card_w + gap))
        y = Inches(top_y)

        is_dark = idx == 3
        fill_c = C_NAVY if is_dark else C_WHITE
        border_c = None if is_dark else C_BORDER
        title_c = C_WHITE if is_dark else C_NAVY
        desc_c = C_BG if is_dark else C_SLATE

        add_rect(slide, x, y, Inches(card_w), Inches(card_h), fill_c, border_c, 1.0, rounded=True, radius=0.05)
        add_circle(slide, x + Inches(0.22), y + Inches(0.20), Inches(0.50), C_ORANGE if is_dark else accent, num, C_WHITE, 18)

        add_rich_textbox(
            slide,
            x + Inches(0.22),
            y + Inches(0.82),
            Inches(card_w - 0.44),
            Inches(card_h - 0.96),
            [
                {"text": title, "size": 20, "bold": True, "color": title_c, "space_after": 8},
                {"text": desc, "size": 18, "bold": False, "color": desc_c, "line_spacing": 1.24},
            ],
        )

        if idx < 3:
            arrow_x = x + Inches(card_w + 0.07)
            arrow_y = y + Inches(card_h / 2 - 0.18)
            arrow = slide.shapes.add_shape(MSO_SHAPE.CHEVRON, arrow_x, arrow_y, Inches(0.23), Inches(0.36))
            arrow.fill.solid()
            arrow.fill.fore_color.rgb = C_ORANGE
            arrow.line.fill.background()
            arrow.shadow.inherit = False

    # Section B: Lean Business Model Strip (Bottom — ONE unified text_frame per card)
    bmc_blocks = [
        ("ĐỐI TÁC CUNG ỨNG", "Tiệm bánh, chuỗi cà phê và siêu thị mini nội thành"),
        ("TỆP KHÁCH HÀNG", "Sinh viên và văn phòng ưu tiên tiêu dùng xanh"),
        ("DÒNG DOANH THU", "Hoa hồng 18%/túi bán và gói nổi bật B2B"),
    ]
    bmc_w = 3.74
    bmc_gap = 0.305
    bmc_y = Inches(4.92)
    bmc_h = Inches(2.04)

    for idx, (label, content) in enumerate(bmc_blocks):
        x = Inches(0.75 + idx * (bmc_w + bmc_gap))
        add_rect(slide, x, bmc_y, Inches(bmc_w), bmc_h, C_WHITE, C_BORDER, 1.0, rounded=True, radius=0.04)
        bar_c = C_ORANGE if idx == 2 else C_NAVY
        add_rect(slide, x + Inches(0.04), bmc_y, Inches(bmc_w - 0.08), Inches(0.08), bar_c)

        add_rich_textbox(
            slide,
            x + Inches(0.24),
            bmc_y + Inches(0.24),
            Inches(bmc_w - 0.48),
            bmc_h - Inches(0.38),
            [
                {"text": label, "size": 18, "bold": True, "color": bar_c, "space_after": 10},
                {"text": content, "size": 18, "bold": False, "color": C_SLATE, "line_spacing": 1.28},
            ],
        )


def build_slide_5(prs: Presentation):
    """Slide 5: Kế hoạch triển khai & Lộ trình thực hiện (Roadmap Timeline)."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG)

    add_header(
        slide,
        "LỘ TRÌNH TRIỂN KHAI (ROADMAP)",
        "Lộ trình 12 tháng: từ 50 quán thí điểm đến hòa vốn",
        slide_num=5,
    )

    # Horizontal timeline track
    track_y = Inches(3.02)
    add_rect(slide, Inches(1.4), track_y, Inches(10.53), Inches(0.08), C_NAVY_SOFT)
    add_rect(slide, Inches(1.4), track_y, Inches(7.2), Inches(0.08), C_ORANGE)

    phases = [
        (
            "1",
            "THÁNG 1 – 3",
            "Thử nghiệm (MVP)",
            "50 cửa hàng thí điểm",
            "Phủ Quận 1 & Quận 3\nĐạt 1.500 túi/tháng",
            C_NAVY,
        ),
        (
            "2",
            "THÁNG 4 – 8",
            "Tăng trưởng (PMF)",
            "300 đối tác F&B",
            "15.000 người dùng app\nTỷ lệ đặt lại đạt 35%",
            C_NAVY,
        ),
        (
            "3",
            "THÁNG 9 – 12",
            "Mở rộng (Scale)",
            "Hòa vốn vận hành",
            "Phủ TP.HCM & Hà Nội\nVượt 45.000 túi năm 1",
            C_ORANGE,
        ),
    ]

    col_w = 3.68
    gap = 0.395
    start_x = 0.75

    for idx, (num, period, title, kpi, detail, color) in enumerate(phases):
        cx = Inches(start_x + idx * (col_w + gap))

        add_rich_textbox(
            slide,
            cx,
            Inches(2.18),
            Inches(col_w),
            Inches(0.42),
            [{"text": period, "size": 18, "bold": True, "color": color, "align": PP_ALIGN.CENTER}],
        )

        node_x = cx + Inches(col_w / 2 - 0.34)
        add_circle(slide, node_x, Inches(2.72), Inches(0.68), color, num, C_WHITE, 22)

        card_y = Inches(3.76)
        card_h = Inches(3.14)
        is_final = idx == 2
        fill_c = C_NAVY if is_final else C_WHITE
        border_c = None if is_final else C_BORDER
        title_c = C_WHITE if is_final else C_NAVY
        detail_c = C_BG if is_final else C_SLATE

        add_rect(slide, cx, card_y, Inches(col_w), card_h, fill_c, border_c, 1.0, rounded=True, radius=0.04)
        add_rect(slide, cx + Inches(0.05), card_y, Inches(col_w - 0.10), Inches(0.08), C_ORANGE if is_final else C_NAVY)

        # ONE unified text_frame inside each Roadmap card
        add_rich_textbox(
            slide,
            cx + Inches(0.26),
            card_y + Inches(0.28),
            Inches(col_w - 0.52),
            card_h - Inches(0.42),
            [
                {"text": title, "size": 21, "bold": True, "color": title_c, "space_after": 10},
                {"text": kpi, "size": 19, "bold": True, "color": C_ORANGE, "space_after": 14},
                {"text": detail, "size": 18, "bold": False, "color": detail_c, "line_spacing": 1.38},
            ],
        )


def build_slide_6(prs: Presentation):
    """Slide 6: Kết quả đo lường, Lợi ích & Bài học khởi nghiệp (KPIs + Matrix)."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG)

    add_header(
        slide,
        "ĐO LƯỜNG & BÀI HỌC KHỞI NGHIỆP",
        "Hòa vốn sau 11 tháng nhờ mật độ cao và 0đ giao hàng",
        slide_num=6,
    )

    # Top Row: 3 High-Impact KPI Cards — ONE unified text_frame per card
    kpis = [
        ("45.000+", "Túi cứu hộ năm 1", C_NAVY),
        ("35%", "Khách đặt lại sau 30 ngày", C_ORANGE),
        ("1,2 tỷ đ", "Doanh thu hoa hồng năm 1", C_NAVY),
    ]
    kpi_w = 3.74
    kpi_gap = 0.305
    for idx, (val, lbl, color) in enumerate(kpis):
        x = Inches(0.75 + idx * (kpi_w + kpi_gap))
        y = Inches(2.12)
        h = Inches(1.48)
        add_rect(slide, x, y, Inches(kpi_w), h, C_WHITE, C_BORDER, 1.0, rounded=True, radius=0.04)
        add_rect(slide, x, y + Inches(0.04), Inches(0.12), h - Inches(0.08), color)
        add_rich_textbox(
            slide,
            x + Inches(0.28),
            y + Inches(0.14),
            Inches(kpi_w - 0.42),
            h - Inches(0.24),
            [
                {"text": val, "size": 32, "bold": True, "color": color, "space_after": 6},
                {"text": lbl, "size": 18, "bold": False, "color": C_SLATE, "line_spacing": 1.18},
            ],
            valign=MSO_ANCHOR.MIDDLE,
        )

    # Bottom: Structured 3x4 Matrix Table (ALL cells >= 18pt, generous cell height)
    rows, cols = 4, 3
    tbl_shape = slide.shapes.add_table(rows, cols, Inches(0.75), Inches(3.88), Inches(11.83), Inches(3.06))
    table = tbl_shape.table

    table.columns[0].width = Inches(2.25)
    table.columns[1].width = Inches(4.45)
    table.columns[2].width = Inches(5.13)

    headers = ["Khía cạnh", "Lợi ích đo lường", "Bài học khởi nghiệp cốt lõi"]
    data = [
        ("Kinh tế", "SME thu hồi 40% chi phí tồn", "Bỏ giao hàng giúp biên lãi dương sớm"),
        ("Xã hội & Xanh", "Giảm ~50 tấn khí thải CO₂/năm", "Giữ mật độ quận trước khi mở rộng"),
        ("Vận hành", "Chi phí thu hút khách thấp", "Kiểm soát chất lượng túi giữ niềm tin"),
    ]

    for c_idx, text in enumerate(headers):
        cell = table.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = C_NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_cell_margins(cell, 0.16, 0.14, 0.10, 0.10)
        set_cell_border(cell, "0F172A", "12700")
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        r = p.add_run()
        r.text = text
        r.font.name = FONT_PPTX
        r.font.size = Pt(18)
        r.font.bold = True
        r.font.color.rgb = C_WHITE

    for r_idx, row_vals in enumerate(data, start=1):
        row_bg = C_WHITE if r_idx % 2 == 1 else C_BG
        for c_idx, text in enumerate(row_vals):
            cell = table.cell(r_idx, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = row_bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            set_cell_margins(cell, 0.16, 0.14, 0.10, 0.10)
            set_cell_border(cell, "CBD5E1", "12700")
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            r = p.add_run()
            r.text = text
            r.font.name = FONT_PPTX
            r.font.size = Pt(18)
            r.font.bold = (c_idx == 0)
            r.font.color.rgb = C_ORANGE if (c_idx == 0 and r_idx == 1) else (C_NAVY if c_idx == 0 else C_SLATE)


def build_slide_7(prs: Presentation):
    """Slide 7: Slide kết bài, lời cảm ơn & Kêu gọi hành động (CTA)."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, C_BG)

    add_header(
        slide,
        "KÊU GỌI HÀNH ĐỘNG (CALL TO ACTION)",
        "Cùng SaveBite biến lãng phí thực phẩm thành giá trị bền vững",
        slide_num=7,
    )

    # Left Column: 2 Concrete Next Actions — ONE unified text_frame per card
    actions = [
        ("01", "Dành cho Đối tác F&B", "Thử nghiệm miễn phí 30 ngày đầu để chuyển hóa hàng tồn thành doanh thu."),
        ("02", "Dành cho Nhà đầu tư & Cố vấn", "Đồng hành vòng hạt giống 1,5 tỷ VNĐ triển khai MVP tại 50 cửa hàng."),
    ]
    for idx, (num, title, desc) in enumerate(actions):
        y = Inches(2.26 + idx * 2.34)
        h = Inches(2.06)
        add_rect(slide, Inches(0.75), y, Inches(6.42), h, C_WHITE, C_BORDER, 1.0, rounded=True, radius=0.04)
        add_circle(slide, Inches(1.02), y + Inches(0.36), Inches(0.62), C_ORANGE if idx == 0 else C_NAVY, num, C_WHITE, 20)
        add_rich_textbox(
            slide,
            Inches(1.84),
            y + Inches(0.22),
            Inches(5.10),
            h - Inches(0.36),
            [
                {"text": title, "size": 21, "bold": True, "color": C_NAVY, "space_after": 8},
                {"text": desc, "size": 18, "bold": False, "color": C_SLATE, "line_spacing": 1.28},
            ],
            valign=MSO_ANCHOR.MIDDLE,
        )

    # Right Column: High-Contrast Navy Thank You & CTA Card — ONE unified top text_frame + separate lower CTA pill
    card_x = Inches(7.50)
    card_y = Inches(2.26)
    card_w = Inches(5.08)
    card_h = Inches(4.40)
    add_rect(slide, card_x, card_y, card_w, card_h, C_NAVY, rounded=True, radius=0.04)
    add_rect(slide, card_x + Inches(0.40), card_y + Inches(0.40), Inches(0.85), Inches(0.10), C_ORANGE)

    add_rich_textbox(
        slide,
        card_x + Inches(0.40),
        card_y + Inches(0.68),
        card_w - Inches(0.80),
        Inches(2.18),
        [
            {"text": "Cảm ơn đã lắng nghe!", "size": 26, "bold": True, "color": C_WHITE, "space_after": 14},
            {
                "text": "Sẵn sàng giải đáp câu hỏi và trao đổi sâu hơn về mô hình SaveBite.",
                "size": 18,
                "bold": False,
                "color": C_BG,
                "line_spacing": 1.32,
            },
        ],
    )

    # Orange CTA Pill cleanly placed below with generous gap
    pill_y = card_y + Inches(3.16)
    pill_h = Inches(0.82)
    add_rect(slide, card_x + Inches(0.40), pill_y, card_w - Inches(0.80), pill_h, C_ORANGE, rounded=True, radius=0.12)
    add_rich_textbox(
        slide,
        card_x + Inches(0.40),
        pill_y,
        card_w - Inches(0.80),
        pill_h,
        [{"text": "pilot@savebite.vn  •  savebite.vn", "size": 18, "bold": True, "color": C_WHITE, "align": PP_ALIGN.CENTER}],
        valign=MSO_ANCHOR.MIDDLE,
    )


# ---------------------------------------------------------------------------
# 5. AUTOMATED ZERO-OVERLAP & ARIAL-FALLBACK OVERFLOW AUDIT
# ---------------------------------------------------------------------------
def _estimate_text_height_inches_arial(tf, box_w_in: float) -> float:
    """Measure rendered height using Arial / Arial Bold (wider than Roboto) as worst-case safety check."""
    dpi = 96.0
    usable_w_px = max(10.0, (box_w_in - 0.06) * dpi)
    total_px = 0.0

    for p in tf.paragraphs:
        text = "".join(r.text for r in p.runs)
        if not text.strip():
            continue
        r0 = p.runs[0]
        pt_size = r0.font.size.pt if r0.font.size else 18.0
        is_bold = bool(r0.font.bold)
        font_file = r"C:\Windows\Fonts\arialbd.ttf" if is_bold else r"C:\Windows\Fonts\arial.ttf"
        px_size = int(round(pt_size * dpi / 72.0))
        font = ImageFont.truetype(font_file, px_size)

        # Greedy word wrap
        words = text.split(" ")
        lines = 1
        cur = ""
        for w in words:
            cand = f"{cur} {w}".strip()
            if font.getlength(cand) <= usable_w_px:
                cur = cand
            else:
                lines += 1
                cur = w

        ls = p.line_spacing if isinstance(p.line_spacing, (int, float)) else 1.2
        line_h_px = px_size * ls * 1.12  # +12% safety for Vietnamese diacritics
        total_px += lines * line_h_px
        if p.space_after:
            total_px += p.space_after.pt * dpi / 72.0

    return total_px / dpi


def audit_presentation(pptx_path: str):
    prs = Presentation(pptx_path)
    print(f"=== HARDENED AUDIT REPORT: {os.path.basename(pptx_path)} ===")
    print(f"Slide size: {prs.slide_width.inches:.3f} x {prs.slide_height.inches:.3f} in")
    print(f"Total slides: {len(prs.slides)}")

    all_fonts = set()
    min_pt_overall = 999
    overlaps_found = 0
    overflows_found = 0

    for idx, slide in enumerate(prs.slides, start=1):
        sizes = []
        words = 0
        text_boxes = []

        for shape in slide.shapes:
            if shape.has_text_frame:
                txt_all = shape.text_frame.text.strip()
                if txt_all:
                    x1 = shape.left.inches
                    y1 = shape.top.inches
                    w = shape.width.inches
                    h = shape.height.inches
                    x2, y2 = x1 + w, y1 + h
                    text_boxes.append((x1, y1, x2, y2, txt_all[:35]))

                    # Worst-case Arial height check (skip ovals with centered single number)
                    if shape.shape_type != 1 or shape.auto_shape_type != MSO_SHAPE.OVAL:
                        est_h = _estimate_text_height_inches_arial(shape.text_frame, w)
                        if est_h > h * 1.02:
                            overflows_found += 1
                            print(f"  [OVERFLOW RISK] Slide {idx}: '{txt_all[:40]}...' est_h={est_h:.2f}in > box_h={h:.2f}in")

                for p in shape.text_frame.paragraphs:
                    for r in p.runs:
                        txt = r.text.strip()
                        if txt:
                            words += len(txt.split())
                            if r.font.name:
                                all_fonts.add(r.font.name)
                            if r.font.size:
                                pt_val = r.font.size.pt
                                sizes.append(pt_val)
                                min_pt_overall = min(min_pt_overall, pt_val)

            if shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        for p in cell.text_frame.paragraphs:
                            for r in p.runs:
                                txt = r.text.strip()
                                if txt:
                                    words += len(txt.split())
                                    if r.font.name:
                                        all_fonts.add(r.font.name)
                                    if r.font.size:
                                        pt_val = r.font.size.pt
                                        sizes.append(pt_val)
                                        min_pt_overall = min(min_pt_overall, pt_val)

        # Pairwise bounding-box overlap check across ALL text shapes on slide
        for i in range(len(text_boxes)):
            ax1, ay1, ax2, ay2, albl = text_boxes[i]
            for j in range(i + 1, len(text_boxes)):
                bx1, by1, bx2, by2, blbl = text_boxes[j]
                ix = min(ax2, bx2) - max(ax1, bx1)
                iy = min(ay2, by2) - max(ay1, by1)
                if ix > 0.02 and iy > 0.02:
                    overlaps_found += 1
                    print(f"  [OVERLAP] Slide {idx}: '{albl}' overlaps '{blbl}' by {ix:.2f}x{iy:.2f} in")

        min_s = min(sizes) if sizes else 0
        max_s = max(sizes) if sizes else 0
        print(f"  Slide {idx}: {words:3d} words | min={min_s:.0f}pt, max={max_s:.0f}pt | text_shapes={len(text_boxes)}")

    print(f"Fonts used: {sorted(all_fonts)} | Min font: {min_pt_overall:.0f}pt")
    print(f"Geometric text overlaps: {overlaps_found} | Arial-fallback overflow risks: {overflows_found}")
    assert min_pt_overall >= 18, f"Font size violation: {min_pt_overall}pt < 18pt!"
    assert all_fonts == {FONT_PPTX}, f"Font consistency violation: {all_fonts}"
    assert overlaps_found == 0, f"Detected {overlaps_found} text box overlaps!"
    assert overflows_found == 0, f"Detected {overflows_found} Arial-fallback overflow risks!"
    print("ALL ZERO-OVERLAP, ARIAL-FALLBACK, AND TYPOGRAPHY CHECKS PASSED!")


def main():
    chart2_path = os.path.join(SCRATCH_DIR, "chart_slide2_trend.png")
    chart3_path = os.path.join(SCRATCH_DIR, "chart_slide3_waste.png")

    build_slide2_chart(chart2_path)
    build_slide3_chart(chart3_path)

    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    build_slide_1(prs)
    build_slide_2(prs, chart2_path)
    build_slide_3(prs, chart3_path)
    build_slide_4(prs)
    build_slide_5(prs)
    build_slide_6(prs)
    build_slide_7(prs)

    out_pptx = os.path.join(WORKSPACE_DIR, "Startup_Pitch_Deck.pptx")
    prs.save(out_pptx)
    print(f"Saved: {out_pptx}")
    audit_presentation(out_pptx)


if __name__ == "__main__":
    main()
