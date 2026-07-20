"""
SMIC (中芯国际) 2023-2025 Financial Analysis PPT
Style: Financial Elite (Goldman Sachs/McKinsey)
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# Brand colors
CHARCOAL = RGBColor(0x2C, 0x3E, 0x50)
GOLD = RGBColor(0xD4, 0xAF, 0x37)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GRAY = RGBColor(0xF5, 0xF5, 0xF5)
MEDIUM_GRAY = RGBColor(0x95, 0xA5, 0xA6)
DARK_BG = RGBColor(0x1A, 0x25, 0x2F)
GREEN_UP = RGBColor(0x27, 0xAE, 0x60)
RED_DOWN = RGBColor(0xE7, 0x4C, 0x3C)

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)


def add_bg(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_textbox(slide, left, top, width, height, text, font_size=24,
                color=CHARCOAL, bold=False, alignment=PP_ALIGN.LEFT,
                font_name="Georgia"):
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top),
                                     Inches(width), Inches(height))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    return tf


def add_shape_rect(slide, left, top, width, height, color, transparency=0):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(left), Inches(top),
        Inches(width), Inches(height)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape


def add_metric_card(slide, left, top, label, value, sub="", color=GREEN_UP):
    """Add a KPI card"""
    # Card background
    card = add_shape_rect(slide, left, top, 2.8, 1.8, WHITE)
    card.shadow.inherit = False

    # Gold top bar
    add_shape_rect(slide, left, top, 2.8, 0.06, GOLD)

    # Value
    add_textbox(slide, left + 0.2, top + 0.25, 2.4, 0.8, value,
                font_size=36, color=CHARCOAL, bold=True)

    # Label
    add_textbox(slide, left + 0.2, top + 1.05, 2.4, 0.5, label,
                font_size=13, color=MEDIUM_GRAY, bold=False)

    # Sub
    if sub:
        add_textbox(slide, left + 0.2, top + 1.45, 2.4, 0.3, sub,
                    font_size=11, color=color, bold=True)


# ============================================================
# SLIDE 1: Title + Revenue Trends
# ============================================================
slide1 = prs.slides.add_slide(prs.slide_layouts[6])  # blank
add_bg(slide1, WHITE)

# Top accent bar
add_shape_rect(slide1, 0, 0, 13.333, 0.08, GOLD)

# Title area
add_textbox(slide1, 1, 0.5, 11.3, 1.0,
            "中芯国际 SMIC",
            font_size=48, color=CHARCOAL, bold=True)

add_textbox(slide1, 1, 1.3, 11.3, 0.6,
            "2023–2025 年度财务分析",
            font_size=26, color=MEDIUM_GRAY, bold=False)

# Gold divider
add_shape_rect(slide1, 1, 2.0, 2.5, 0.04, GOLD)

# KPI Cards Row
add_metric_card(slide1, 1.0, 2.5,
                "2025 营业收入 (Revenue)",
                "$9.33B", "↑ 16.2% YoY", GREEN_UP)

add_metric_card(slide1, 4.2, 2.5,
                "2024 营业收入 (Revenue)",
                "$8.03B", "↑ 27.0% YoY", GREEN_UP)

add_metric_card(slide1, 7.4, 2.5,
                "2023 营业收入 (Revenue)",
                "$6.32B", "↓ 13.1% YoY", RED_DOWN)

add_metric_card(slide1, 10.6, 2.5,
                "三年 CAGR",
                "~13.8%", "强劲复苏", GOLD)

# Revenue bar visual (simple rectangles)
add_textbox(slide1, 1.0, 4.8, 11.3, 0.5,
            "营业收入趋势  Revenue Trend（亿美元）",
            font_size=16, color=MEDIUM_GRAY, bold=False)

bar_top = 5.3
bar_max_w = 9.0
heights = [6.32, 8.03, 9.33]
max_h = max(heights)
bar_colors = [MEDIUM_GRAY, RGBColor(0x34, 0x49, 0x5E), GOLD]
years = ["2023", "2024", "2025"]

for i, (h, c, y) in enumerate(zip(heights, bar_colors, years)):
    bw = (h / max_h) * bar_max_w
    bh = 0.55
    by = bar_top + i * 0.7
    # Bar
    add_shape_rect(slide1, 2.5, by, bw, bh, c)
    # Label
    add_textbox(slide1, 1.2, by, 1.2, bh, y, font_size=17,
                color=CHARCOAL, bold=True)
    # Value
    add_textbox(slide1, 2.5 + bw + 0.15, by, 1.5, bh,
                f"${h}B", font_size=17, color=c, bold=True)

# Bottom bar
add_shape_rect(slide1, 0, 7.42, 13.333, 0.08, CHARCOAL)
add_textbox(slide1, 1, 7.02, 11.3, 0.35,
            "数据来源：SMIC 年度报告 (HKEX: 00981 / SSE: 688981)",
            font_size=10, color=MEDIUM_GRAY)


# ============================================================
# SLIDE 2: Profitability + Key Business Metrics
# ============================================================
slide2 = prs.slides.add_slide(prs.slide_layouts[6])  # blank
add_bg(slide2, WHITE)

# Top accent bar
add_shape_rect(slide2, 0, 0, 13.333, 0.08, GOLD)

# Title
add_textbox(slide2, 1, 0.5, 11.3, 0.9,
            "盈利能力与关键指标",
            font_size=42, color=CHARCOAL, bold=True)
add_textbox(slide2, 1, 1.2, 11.3, 0.5,
            "Profitability & Key Business Metrics",
            font_size=18, color=MEDIUM_GRAY, bold=False)

add_shape_rect(slide2, 1, 1.8, 2.5, 0.04, GOLD)

# ---- Left side: Profitability KPIs ----
add_metric_card(slide2, 1.0, 2.2,
                "2025 归母净利润",
                "$6.85亿", "↑ 39.0% YoY", GREEN_UP)

add_metric_card(slide2, 4.2, 2.2,
                "2024 归母净利润",
                "$4.93亿", "↓ 45.4% YoY", RED_DOWN)

add_metric_card(slide2, 7.4, 2.2,
                "2025 毛利率",
                "21.0%", "↑ 3.0pp YoY", GREEN_UP)

add_metric_card(slide2, 10.6, 2.2,
                "2025 EBITDA",
                "$52.6亿", "↑ 20.0% YoY", GREEN_UP)

# ---- Left Column: Key Business Metrics ----
add_textbox(slide2, 1.0, 4.3, 5.5, 0.5,
            "核心业务指标",
            font_size=21, color=CHARCOAL, bold=True)

left_metrics = [
    ("晶圆出货量 (8\"当量)", "970 万片", "↑ 20.9%"),
    ("产能利用率", "93.5%", "↑ 8pp"),
    ("月产能 (8\"当量)", "105.9 万片", "新增 11.1 万片"),
    ("资本支出 (2025)", "$81 亿", "持续扩产"),
]

for i, (label, val, sub) in enumerate(left_metrics):
    y_pos = 4.8 + i * 0.65
    # Dot
    add_shape_rect(slide2, 1.0, y_pos + 0.1, 0.12, 0.12, GOLD)
    add_textbox(slide2, 1.3, y_pos, 2.5, 0.5, label,
                font_size=14, color=MEDIUM_GRAY)
    add_textbox(slide2, 3.8, y_pos, 1.8, 0.5, val,
                font_size=18, color=CHARCOAL, bold=True)
    add_textbox(slide2, 5.5, y_pos, 1.5, 0.5, sub,
                font_size=13, color=GREEN_UP, bold=True)

# ---- Right Column: Revenue by Region ----
add_textbox(slide2, 7.8, 4.3, 5.0, 0.5,
            "收入地区分布 (2025)",
            font_size=21, color=CHARCOAL, bold=True)

# China bar
add_textbox(slide2, 7.8, 4.9, 2.0, 0.4, "中国 China",
            font_size=15, color=CHARCOAL, bold=True)
add_shape_rect(slide2, 7.8, 5.3, 4.2, 0.45, RGBColor(0xD4, 0xAF, 0x37))
add_textbox(slide2, 12.1, 5.3, 1.0, 0.45, "85.6%",
            font_size=18, color=GOLD, bold=True)

# US bar
add_textbox(slide2, 7.8, 5.95, 2.0, 0.4, "美国 USA",
            font_size=15, color=CHARCOAL, bold=True)
add_shape_rect(slide2, 7.8, 6.35, 0.58, 0.45, MEDIUM_GRAY)
add_textbox(slide2, 8.5, 6.35, 1.0, 0.45, "11.6%",
            font_size=18, color=MEDIUM_GRAY, bold=True)

# Other
add_textbox(slide2, 7.8, 6.95, 2.0, 0.4, "其他 Other",
            font_size=13, color=MEDIUM_GRAY)
add_textbox(slide2, 8.5, 7.0, 1.0, 0.35, "2.8%",
            font_size=13, color=MEDIUM_GRAY)

# ---- Insight box ----
insight_box = add_shape_rect(slide2, 1.0, 6.95, 11.3, 0.45, LIGHT_GRAY)
add_textbox(slide2, 1.2, 6.98, 10.9, 0.38,
            "核心洞察：营收连续两年双位数增长；净利润 2025 年强劲反弹 39%；中国市场占比 85.6%，国产替代趋势明显",
            font_size=13, color=CHARCOAL, bold=False)

# Bottom bar
add_shape_rect(slide2, 0, 7.42, 13.333, 0.08, CHARCOAL)
add_textbox(slide2, 1, 7.02, 11.3, 0.35,
            "数据来源：SMIC 2023/2024/2025 年度报告  |  HKEX: 00981  |  SSE: 688981",
            font_size=10, color=MEDIUM_GRAY)


# Save
output_path = "/Users/oran/Documents/cc/SMIC_Financial_Analysis_2023-2025.pptx"
prs.save(output_path)
print(f"PPT saved to: {output_path}")
print(f"Slides: {len(prs.slides)}")
