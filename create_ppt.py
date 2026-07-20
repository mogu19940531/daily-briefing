#!/usr/bin/env python3
"""
上海临港科创投资管理有限公司 AI二期子基金投资建议书
Professional Investment Proposal PPT Generator
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu, Cm
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import os

# ============================================================
# DESIGN SYSTEM - Red / Orange / Gray / Black / Pink
# Primary: Deep red 主色调为红色系
# ============================================================
PRIMARY = RGBColor(0x8B, 0x1A, 0x2B)          # Deep Chinese red - main color
PRIMARY_DARK = RGBColor(0x3D, 0x08, 0x0B)     # Very dark red (for BGs)
ACCENT_GOLD = RGBColor(0xE8, 0x6A, 0x2E)      # Orange (KPI highlights, top bars)
ACCENT_BLUE = RGBColor(0xD4, 0x20, 0x30)      # Bright red (table data, card titles)
ACCENT_TEAL = RGBColor(0xF0, 0xA8, 0xB4)      # Soft pink (gentle contrast zones)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GRAY = RGBColor(0xF5, 0xF3, 0xF3)       # Warm light gray
MED_GRAY = RGBColor(0xA0, 0x9B, 0x98)         # Warm medium gray
DARK_GRAY = RGBColor(0x54, 0x4E, 0x4A)        # Warm dark gray
BLACK = RGBColor(0x1A, 0x14, 0x14)            # Near black with red undertone
RED_ACCENT = RGBColor(0xD4, 0x20, 0x30)       # Bright red for emphasis
GREEN_ACCENT = RGBColor(0x1E, 0x84, 0x45)     # Keep green for positive numbers

# Special tones
GOLD_LIGHT = RGBColor(0xFD, 0xEB, 0xEE)       # Light pink (replaces light gold)
NAVY_LIGHT = RGBColor(0x6B, 0x22, 0x30)       # Medium-dark red (replaces navylight)

SLIDE_W = Inches(13.333)  # 16:9 widescreen
SLIDE_H = Inches(7.5)

prs = Presentation()
prs.slide_width = SLIDE_W
prs.slide_height = SLIDE_H

# ============================================================
# HELPER FUNCTIONS
# ============================================================
def add_blank_slide():
    """Add a blank slide"""
    layout = prs.slide_layouts[6]  # blank
    return prs.slides.add_slide(layout)

def add_bg(slide, color):
    """Set solid background color"""
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_rect(slide, left, top, width, height, color, transparency=0):
    """Add a colored rectangle"""
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape

def add_line(slide, left, top, width, color, thickness=Pt(2)):
    """Add a horizontal line"""
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, thickness)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape

def add_textbox(slide, left, top, width, height, text="", font_size=Pt(18), color=BLACK, bold=False, alignment=PP_ALIGN.LEFT, font_name='Microsoft YaHei'):
    """Add a text box"""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = font_size
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    return tf

def add_multiline_textbox(slide, left, top, width, height, lines, font_size=Pt(16), color=BLACK, line_spacing=Pt(28), font_name='Microsoft YaHei', bold_first=False):
    """Add a text box with multiple lines"""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, line_data in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()

        if isinstance(line_data, str):
            p.text = line_data
            p.font.size = font_size
            p.font.color.rgb = color
            p.font.name = font_name
            p.space_after = Pt(6)
        elif isinstance(line_data, tuple):
            p.text = line_data[0]
            p.font.size = line_data[1] if len(line_data) > 1 else font_size
            p.font.color.rgb = line_data[2] if len(line_data) > 2 else color
            p.font.bold = line_data[3] if len(line_data) > 3 else False
            p.font.name = font_name
            if len(line_data) > 4:
                p.alignment = line_data[4]

        if bold_first and i == 0:
            p.font.bold = True
    return tf

def add_section_header(slide, title, subtitle=""):
    """Standard section header bar"""
    # Top accent line
    add_line(slide, Inches(0), Inches(0), SLIDE_W, ACCENT_GOLD, Pt(4))
    # Title
    add_textbox(slide, Inches(1.2), Inches(0.6), Inches(10.9), Inches(0.7), title,
                Pt(36), PRIMARY, True)
    # Bottom separator
    add_line(slide, Inches(1.2), Inches(1.25), Inches(2.5), ACCENT_GOLD, Pt(3))
    if subtitle:
        add_textbox(slide, Inches(1.2), Inches(1.35), Inches(10.9), Inches(0.4), subtitle,
                    Pt(16), MED_GRAY, False)

def add_page_number(slide, num):
    """Add page number"""
    add_textbox(slide, Inches(12.2), Inches(7.0), Inches(0.8), Inches(0.4), str(num),
                Pt(11), MED_GRAY, False, PP_ALIGN.RIGHT)

def add_footer_bar(slide, text="上海临港科创投资管理有限公司 | AI二期子基金投资建议书 | 机密材料"):
    """Add footer bar"""
    add_line(slide, Inches(0), Inches(7.15), SLIDE_W, ACCENT_GOLD, Pt(1))
    add_textbox(slide, Inches(0.8), Inches(7.2), Inches(11.5), Inches(0.3), text,
                Pt(9), MED_GRAY, False, PP_ALIGN.LEFT)

def add_kpi_box(slide, left, top, width, height, number, label, num_color=ACCENT_GOLD):
    """Add a KPI/metric box"""
    # Background
    box = add_rect(slide, left, top, width, height, WHITE, 0)
    box.shadow.inherit = False

    # Number
    add_textbox(slide, left + Inches(0.15), top + Inches(0.15), width - Inches(0.3), height * 0.55,
                number, Pt(32), num_color, True, PP_ALIGN.LEFT)
    # Label
    add_textbox(slide, left + Inches(0.15), top + height * 0.55, width - Inches(0.3), height * 0.4,
                label, Pt(12), DARK_GRAY, False, PP_ALIGN.LEFT)

def add_card(slide, left, top, width, height, title, content_lines, title_color=PRIMARY):
    """Add a styled card"""
    box = add_rect(slide, left, top, width, height, WHITE)
    box.shadow.inherit = False
    # Top accent
    add_line(slide, left, top, width, ACCENT_GOLD, Pt(3))
    # Title
    add_textbox(slide, left + Inches(0.2), top + Inches(0.12), width - Inches(0.4), Inches(0.4),
                title, Pt(16), title_color, True, PP_ALIGN.LEFT)
    # Content
    add_multiline_textbox(slide, left + Inches(0.2), top + Inches(0.5), width - Inches(0.4), height - Inches(0.65),
                          content_lines, Pt(12), DARK_GRAY, Pt(20))

def add_bullet_card(slide, left, top, width, height, title, bullets, title_color=PRIMARY):
    """Add a card with bullet points"""
    box = add_rect(slide, left, top, width, height, WHITE)
    box.shadow.inherit = False
    add_line(slide, left, top, width, ACCENT_GOLD, Pt(3))
    add_textbox(slide, left + Inches(0.2), top + Inches(0.1), width - Inches(0.4), Inches(0.4),
                title, Pt(17), title_color, True)

    bullet_lines = []
    for b in bullets:
        bullet_lines.append(f"• {b}")
    add_multiline_textbox(slide, left + Inches(0.2), top + Inches(0.5), width - Inches(0.4), height - Inches(0.65),
                          bullet_lines, Pt(12), DARK_GRAY, Pt(21))

# ============================================================
# SLIDE 1: COVER
# ============================================================
slide = add_blank_slide()
add_bg(slide, PRIMARY_DARK)

# Decorative elements
add_rect(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.08), ACCENT_GOLD)
add_rect(slide, Inches(0), Inches(7.42), SLIDE_W, Inches(0.08), ACCENT_GOLD)
add_rect(slide, Inches(0), Inches(3.2), Inches(8.5), Inches(0.005), ACCENT_GOLD)

# Main title
add_textbox(slide, Inches(1.5), Inches(1.5), Inches(10.3), Inches(1.2),
            "上海临港科创投资管理有限公司", Pt(28), GOLD_LIGHT, False)
add_textbox(slide, Inches(1.5), Inches(2.0), Inches(10.3), Inches(1.5),
            "AI二期子基金投资建议书", Pt(54), WHITE, True)

add_textbox(slide, Inches(1.5), Inches(3.5), Inches(10.3), Inches(0.8),
            "人工智能与半导体产业投资布局 · 深度分析报告", Pt(22), ACCENT_GOLD, False)

# Bottom info bar
add_rect(slide, Inches(1.5), Inches(5.2), Inches(3.5), Inches(0.005), ACCENT_GOLD)
add_textbox(slide, Inches(1.5), Inches(5.4), Inches(5), Inches(0.5),
            "2026年7月  |  机密材料", Pt(16), MED_GRAY, False)

# Right side decorative geometric
add_rect(slide, Inches(10.8), Inches(4.5), Inches(1.5), Inches(1.5), ACCENT_GOLD)

add_textbox(slide, Inches(1.5), Inches(6.5), Inches(8), Inches(0.4),
            "上海临港科创投资管理有限公司  |  临科智慧创业投资基金", Pt(13), MED_GRAY, False)

# ============================================================
# SLIDE 2: TABLE OF CONTENTS
# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "目录", "CONTENTS")

toc_items = [
    ("01", "执行摘要", "核心投资建议与基金概览"),
    ("02", "管理人概况", "公司背景、股权结构与管理规模"),
    ("03", "机构定位与市场特色", "上海AI投资最专业的国资平台"),
    ("04", "历史基金业绩深度分析", "已退出/在管基金盈利能力全景"),
    ("05", "明星项目退出案例", "澜起科技、盛合晶微等标杆项目"),
    ("06", "明星在管项目组合", "当前高回报储备项目分析"),
    ("07", "AI二期子基金概况", "基金要素、架构与核心条款"),
    ("08", "AI二期已投及拟投项目", "项目质量与未来盈利分析"),
    ("09", "投资策略与赛道布局", "研究方法论与全产业链覆盖"),
    ("10", "项目捕获与早期布局能力", "明星项目覆盖与独家额度"),
    ("11", "AI赛道细分领域覆盖与命中率", "GPU/大模型/具身智能/应用全覆盖"),
    ("12", "半导体赛道细分领域覆盖与命中率", "EDA/封装/芯片/设备材料全链卡位"),
    ("13", "头部项目投资时机与估值增长", "布局早·扎得深·判得准的8大案例"),
    ("14", "智兆二期基金深度业绩分析", "48项目全扫描：重仓/上市/MoC/退出"),
    ("15", "AI一期基金直投深度业绩分析", "38项目全扫描：重仓/上市/MoC/退出"),
    ("16", "投后赋能与增值服务", "产业落地、跨国资源、华为体系"),
    ("17", "专家网络与生态资源", "全球顶级学术与产业资源链接"),
    ("18", "政策影响力与建言献策", "国家级政策参与与影响力"),
    ("19", "投资团队专业度", "核心成员背景与团队基因"),
    ("20", "组织架构与人员构成", "精简高效的组织体系"),
    ("21", "风控与投后管理体系", "系统化、全生命周期的管理"),
    ("22", "基金管理人财务健康度", "营收、利润与资产负债表"),
    ("23", "机构亮点与特色总结", "九大核心竞争力"),
    ("24", "风险提示与应对措施", "投资风险识别与管理"),
    ("25", "投资建议", "最终建议与核心理由"),
]

y_start = Inches(1.7)
for i, (num, title, desc) in enumerate(toc_items):
    row = i % 10
    col = i // 10
    x = Inches(1.2) + col * Inches(6.0)
    y = y_start + row * Inches(0.52)

    # Number
    add_textbox(slide, x, y, Inches(0.5), Inches(0.35), num, Pt(18), ACCENT_GOLD, True)
    # Title
    add_textbox(slide, x + Inches(0.55), y, Inches(4.5), Inches(0.3), title, Pt(14), PRIMARY, True)
    # Desc
    add_textbox(slide, x + Inches(0.55), y + Inches(0.22), Inches(4.5), Inches(0.22), desc, Pt(10), MED_GRAY, False)

add_page_number(slide, 2)
add_footer_bar(slide)

# ============================================================
# SLIDE 3: EXECUTIVE SUMMARY
# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "01 执行摘要", "EXECUTIVE SUMMARY")

# Key KPIs across top
kpi_data = [
    ("154亿", "累计认缴管理规模"),
    ("114个", "直投项目总数"),
    ("21家", "独角兽企业"),
    ("18家", "已上市项目"),
    ("25%", "已退出项目IRR"),
    ("~1.7x", "AI二期当前MoC"),
]
for i, (num, label) in enumerate(kpi_data):
    add_kpi_box(slide, Inches(0.8 + i * 2.0), Inches(1.7), Inches(1.85), Inches(0.85), num, label)

# Main recommendation box
add_rect(slide, Inches(0.8), Inches(2.8), Inches(11.7), Inches(1.8), RGBColor(0xF7, 0xF3, 0xEB))
add_textbox(slide, Inches(1.1), Inches(2.9), Inches(11.1), Inches(0.4),
            "核心投资建议", Pt(22), ACCENT_GOLD, True)
rec_lines = [
    "建议以LP身份参与上海临港科创投资管理有限公司管理的「上海临科智慧创业投资基金」（AI二期子基金），拟投资金额不超过1亿元。",
    "",
    "核心理由：① 管理人是上海AI投资领域最专业的国资平台，2016年起深耕AI赛道，历史核心基金直投IRR 11%-20%；",
    "② AI二期刚开投6个月即达约1.7x MoC，已锁定阶跃星辰、面壁智能、昉擎科技等多个准IPO/高增长标的；",
    "③ 管理人具备独特的政策+市场双重优势，项目获取能力极强（GPU四家上市投中两家并任唯一外部董事，大模型除智谱外全覆盖）；",
    "④ 团队精干高效（31人），激励机制完善（团队控股55%），能为LP提供丰富的专家/产业/跨国企业资源赋能。",
]
add_multiline_textbox(slide, Inches(1.1), Inches(3.35), Inches(11.1), Inches(1.2), rec_lines, Pt(13.5), DARK_GRAY, Pt(22))

# Fund overview
add_textbox(slide, Inches(0.8), Inches(4.8), Inches(3), Inches(0.35), "基金核心要素", Pt(18), PRIMARY, True)
fund_info = [
    ("基金名称", "上海临科智慧创业投资合伙企业（有限合伙）"),
    ("基金规模", "已首关2.43亿元，已认缴4.9亿元，拟终关7-8亿元"),
    ("基金期限", "投资期4年（至2029.1）+ 退出期至2032.12 + 可延长2年"),
    ("投资方向", "AI算力+数据+算法+应用全产业链，含具身智能/元宇宙等"),
    ("管理费", "投资期2%/年，退出期2%/年（广西方投资部分退出期1.5%/年）"),
    ("收益分配", "优先回报8%/年（单利），超额收益GP 12% / SLP 8%"),
    ("已投项目", "6个项目签约，8个项目过投决会，MOC约1.7x"),
]
for i, (k, v) in enumerate(fund_info):
    y = Inches(5.15) + i * Inches(0.3)
    add_textbox(slide, Inches(0.9), y, Inches(1.8), Inches(0.28), k, Pt(11), ACCENT_GOLD, True)
    add_textbox(slide, Inches(2.7), y, Inches(9.8), Inches(0.28), v, Pt(11), DARK_GRAY, False)

add_page_number(slide, 3)
add_footer_bar(slide)

# ============================================================
# SLIDE 4: MANAGEMENT COMPANY OVERVIEW
# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "02 管理人概况", "MANAGEMENT COMPANY OVERVIEW")

# Left column - basic info
info_lines = [
    "• 公司全称：上海临港科创投资管理有限公司（简称'临港科创投'）",
    "• 成立时间：2019年3月29日",
    "• 注册资本：10,000万元（实缴1,633.33万元）",
    "• 管理人登记：中基协P1070059",
    "• 注册地址：上海自贸区临港新片区",
    "• 企业性质：国资参股、管理团队控股的混合所有制",
    "",
    "股权结构：",
    "• 上海灵致企业管理中心（有限合伙）55% — 实控人吴巍",
    "• 上海临创投资管理有限公司 30% — 临港集团旗下",
    "• 深圳市厚望投资管理有限公司 15% — 元禾厚望控股",
]
add_multiline_textbox(slide, Inches(0.8), Inches(1.6), Inches(6.2), Inches(3.5), info_lines, Pt(12.5), DARK_GRAY, Pt(22))

# Right column - KPIs
kpi_right = [
    ("154亿", "认缴管理规模", ACCENT_GOLD),
    ("135亿", "实缴到位规模", ACCENT_BLUE),
    ("83亿", "累计股权直投", ACCENT_TEAL),
    ("9支", "盲池基金管理", ACCENT_GOLD),
    ("3支", "FOF母基金", ACCENT_BLUE),
    ("22支", "已投子基金", ACCENT_TEAL),
]
for i, (num, label, color) in enumerate(kpi_right):
    y = Inches(1.7) + i * Inches(0.85)
    add_kpi_box(slide, Inches(7.5), y, Inches(5.0), Inches(0.75), num, label, color)

# Bottom - awards strip
add_rect(slide, Inches(0.8), Inches(5.4), Inches(11.7), Inches(0.8), RGBColor(0xF0, 0xF3, 0xF8))
add_textbox(slide, Inches(1.0), Inches(5.45), Inches(11.3), Inches(0.3),
            "行业荣誉", Pt(14), PRIMARY, True)
add_textbox(slide, Inches(1.0), Inches(5.75), Inches(11.3), Inches(0.35),
            "清科 / 投中 / 融中等权威榜单累计超70项奖项荣誉  |  2025年清科'中国人工智能领域投资机构20强'  |  '中国国资投资机构50强'",
            Pt(12), DARK_GRAY, False)

# Product matrix
add_textbox(slide, Inches(0.8), Inches(6.35), Inches(11.7), Inches(0.35),
            "三大产品矩阵：科创孵化系列（交大产学研/国家实验室成果转化）+ 产业基金系列（AI/智能制造/氢能）+ 并购基金系列（EDA/集成电路）",
            Pt(12), ACCENT_BLUE, False)

add_page_number(slide, 4)
add_footer_bar(slide)

# ============================================================
# SLIDE 5: INSTITUTIONAL POSITIONING
# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "03 机构定位与市场特色", "INSTITUTIONAL POSITIONING & DIFFERENTIATION")

# Main positioning statement
add_rect(slide, Inches(0.8), Inches(1.6), Inches(11.7), Inches(0.8), PRIMARY)
add_textbox(slide, Inches(1.1), Inches(1.7), Inches(11.1), Inches(0.6),
            '上海AI投资最专业的上海国资平台 —— 离市场很近，离政府很近，懂政策，布局早，产业深',
            Pt(20), ACCENT_GOLD, True, PP_ALIGN.CENTER)

# Six positioning cards
positions = [
    ("AI赛道最早布局者", [
        "2016年即聚焦AI，出首份行业报告《人工智能+区块链》",
        "历经上一代AI完整周期（2019-2022），认知沉淀深厚",
        "新一代AI浪潮中精准卡位大模型/GPU/具身智能",
        "上海第一支智能制造基金（2017年）发起者",
    ]),
    ("市场化基因+国资血脉", [
        "上海国资委第一例职业经理人制度实践者",
        "团队控股55%，市场化激励机制完善",
        "从不做招商驱动型投资，纯粹以行业研究出发",
        "获得众多政府LP信赖：上海/临港/国盛/国投等",
    ]),
    ("顶级政策参与度", [
        "2024年代表上海竞标国家AI大基金（书面+答辩双第一）",
        "吴巍为唯一外部专家参与国家AI 2030/2035产业规划",
        "参与特斯拉上海落地谈判、蔚来汽车谈判等重大产业项目",
        "常年为工信部科技司/规划司提供行业深度报告",
    ]),
    ("全球视野+本土深耕", [
        "自2016年起每年2次硅谷深度走访调研",
        "连接DeepMind、Google、李飞飞团队等全球顶级AI资源",
        "为被投企业打通巴斯夫、博世等500强合作通道",
        "19年即主导海外EDA标的拆分落地上海",
    ]),
    ("全产业链纵深布局", [
        "AI投资占比49%，半导体39%，能源10%",
        "底层绿色能源→算力→算法大模型→应用全覆盖",
        "在EDA行业率先开展科技并购整合",
        "管理产业基金群总规模达770亿元（含子基金）",
    ]),
    ("投研驱动型GP", [
        "TDD技术尽调完全自主，不委托第三方",
        "MD级以上亲自撰写行业研究报告",
        "每半年系统性review和调整投资策略",
        "自研飞书投资管理系统+思绒猫数据系统",
    ]),
]

for i, (title, bullets) in enumerate(positions):
    row = i // 3
    col = i % 3
    x = Inches(0.8 + col * 4.0)
    y = Inches(2.6 + row * 2.3)
    add_bullet_card(slide, x, y, Inches(3.8), Inches(2.15), title, bullets)

add_page_number(slide, 5)
add_footer_bar(slide)

# Continuing with more slides...
print("Slides 1-5 done, continuing...")

# ============================================================
# SLIDE 6: HISTORICAL FUND PERFORMANCE
# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "04 历史基金业绩深度分析", "HISTORICAL FUND PERFORMANCE")

# Performance table header
add_rect(slide, Inches(0.5), Inches(1.55), Inches(12.3), Inches(0.42), PRIMARY)
table_headers = ["基金名称", "设立", "规模(亿)", "类型", "投资项目", "DPI", "TVPI", "IRR(毛)", "IRR(净)", "明星项目"]
for i, h in enumerate(table_headers):
    widths = [3.0, 0.8, 0.9, 1.0, 0.7, 0.75, 0.75, 1.0, 1.0, 2.4]
    x = Inches(0.5 + sum(widths[:i]))
    add_textbox(slide, x + Inches(0.05), Inches(1.58), Inches(widths[i] - 0.1), Inches(0.36),
                h, Pt(11), WHITE, True, PP_ALIGN.CENTER)

# Exit period funds
funds_data = [
    ["智兆一期(母+直)", "2017.04", "15.4", "母+直", "13", "0.81", "1.44x", "13.82%", "6.90%", "壁仞/澜起/格科微/同创普润"],
    ["智兆二期(PE)", "2019.08", "13.52", "PE", "48", "0.22", "1.31x", "11.23%", "4.94%", "盛合晶微/银河通用/屹唐/杰华特"],
    ["通临智创(PE)", "2020.08", "0.60", "PE", "8", "0", "2.14x", "20.37%", "14.05%", "氢晨科技"],
]

for j, row_data in enumerate(funds_data):
    y = Inches(2.05 + j * 0.42)
    bg_color = WHITE if j % 2 == 0 else RGBColor(0xF7, 0xF7, 0xF9)
    add_rect(slide, Inches(0.5), y, Inches(12.3), Inches(0.42), bg_color)
    widths = [3.0, 0.8, 0.9, 1.0, 0.7, 0.75, 0.75, 1.0, 1.0, 2.4]
    for i, val in enumerate(row_data):
        x = Inches(0.5 + sum(widths[:i]))
        c = DARK_GRAY
        if i in [5, 6, 7, 8]:
            c = ACCENT_BLUE
        add_textbox(slide, x + Inches(0.05), y + Inches(0.06), Inches(widths[i] - 0.1), Inches(0.3),
                    val, Pt(10.5), c, False, PP_ALIGN.CENTER)

# Investment period funds
add_textbox(slide, Inches(0.5), Inches(3.4), Inches(5), Inches(0.3), "在投期基金（直投部分）", Pt(13), ACCENT_GOLD, True)
add_rect(slide, Inches(0.5), Inches(3.7), Inches(12.3), Inches(0.42), PRIMARY)
in_headers = ["基金名称", "设立", "规模(亿)", "类型", "投资项目", "DPI", "TVPI", "IRR(毛)", "IRR(净)", "备注"]
for i, h in enumerate(in_headers):
    widths2 = [3.0, 0.8, 0.9, 1.0, 0.7, 0.75, 0.75, 1.0, 1.0, 2.4]
    x = Inches(0.5 + sum(widths2[:i]))
    add_textbox(slide, x + Inches(0.05), Inches(3.73), Inches(widths2[i] - 0.1), Inches(0.36),
                h, Pt(11), WHITE, True, PP_ALIGN.CENTER)

in_funds = [
    ["AI产业基金(母+直)", "2020.07", "31.16", "母+直", "38", "0.06", "1.39x", "17.28%", "9.00%", "银河通用/地平线/壁仞/天数/阶跃"],
    ["AI二期(PE)", "2025.01", "2.43", "PE", "3", "0", "1.01x", "41.1%", "1.09%", "刚开投6个月，已1.7x"],
    ["科创基金(母+直)", "2024.01", "10.00", "母+直", "7", "0", "0.99x", "1.68%", "-0.5%", "投资期早期，月之暗面等"],
    ["氢能基金(PE)", "2023.10", "8.65", "PE", "2", "0", "0.99x", "1.74%", "-0.3%", "航发商发/阳光氢能"],
    ["南通基金(PE)", "2023.02", "2.02", "PE", "5", "0.09", "1.03x", "17.27%", "0.96%", "知合计算/同创普润"],
    ["EDA并购基金(PE)", "2025.02", "31.04", "PE", "4", "0", "0.97x", "-4.5%", "-3.7%", "概伦电子/鸿芯微纳/华芯程"],
]
for j, row_data in enumerate(in_funds):
    y = Inches(4.2 + j * 0.42)
    bg_color = WHITE if j % 2 == 0 else RGBColor(0xF7, 0xF7, 0xF9)
    add_rect(slide, Inches(0.5), y, Inches(12.3), Inches(0.42), bg_color)
    for i, val in enumerate(row_data):
        x = Inches(0.5 + sum(widths2[:i]))
        c = DARK_GRAY
        if i in [5, 6, 7, 8]:
            c = ACCENT_BLUE
        add_textbox(slide, x + Inches(0.05), y + Inches(0.06), Inches(widths2[i] - 0.1), Inches(0.3),
                    val, Pt(10.5), c, False, PP_ALIGN.CENTER)

# Key takeaways
add_rect(slide, Inches(0.5), Inches(6.8), Inches(12.3), Inches(0.4), RGBColor(0xFD, 0xF2, 0xE9))
add_textbox(slide, Inches(0.7), Inches(6.83), Inches(11.9), Inches(0.35),
            "★ 核心结论：退出期3支基金直投IRR 11%-20%，DPI最高0.81。智兆一期+二期合计已分配15.46亿元。专项基金表现突出：壁仞专项IRR 107.9%，天数智芯专项IRR 58.2%。AI二期刚开投6个月MOC已约1.7x，增长势头强劲。",
            Pt(11), RED_ACCENT, True)

add_page_number(slide, 6)
add_footer_bar(slide)

# ============================================================
# SLIDE 7: STAR EXIT PROJECTS
# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "05 明星项目退出案例分析", "STAR EXIT PROJECT ANALYSIS")

exit_projects = [
    ("澜起科技", "半导体", "2019.03", "Pre-IPO", "1,998万", "8,796万", "4.40x", "26.8%", "IPO退出，上周高点完成最后清仓"),
    ("盛合晶微", "半导体", "2021.06", "C轮", "专项", "专项", "28x", "—", "3D封装龙头，提前行业2-3年布局"),
    ("杰华特", "半导体", "2021.08", "Pre-IPO", "1,960万", "5,057万", "2.58x", "19.0%", "电源管理芯片，IPO退出"),
    ("翱捷科技", "半导体", "2019.12", "C+轮", "5,664万", "13,447万", "2.37x", "14.8%", "通信芯片平台，IPO退出"),
    ("壁仞科技", "半导体", "2020.09", "A轮", "4,958万", "10,414万", "2.10x", "16.9%", "GPU龙头，股权转让退出"),
    ("思尔芯", "半导体", "2019.12", "A轮领投", "15,000万", "17,748万", "2.03x", "19.9%", "EDA原型验证，部分退出"),
    ("同创普润", "新材料", "2023.01", "A轮", "2,000万", "3,325万", "1.66x", "21.5%", "新材料，股权转让退出"),
    ("氢晨新能源", "氢能", "2020.11", "Pre-A", "1,000万", "4,421万", "4.42x", "47.3%", "氢能龙头，部分退出"),
]

# Table
add_rect(slide, Inches(0.3), Inches(1.55), Inches(12.7), Inches(0.4), PRIMARY)
exit_headers = ["项目", "行业", "投资时间", "轮次", "投资额", "回收/价值", "回报倍数", "IRR", "退出亮点"]
widths_exit = [1.3, 0.8, 1.1, 1.2, 1.2, 1.4, 1.2, 1.1, 3.3]
for i, h in enumerate(exit_headers):
    x = Inches(0.3 + sum(widths_exit[:i]))
    add_textbox(slide, x + Inches(0.03), Inches(1.57), Inches(widths_exit[i] - 0.06), Inches(0.36),
                h, Pt(10.5), WHITE, True, PP_ALIGN.CENTER)

for j, proj in enumerate(exit_projects):
    y = Inches(2.03 + j * 0.55)
    bg_c = WHITE if j % 2 == 0 else RGBColor(0xF7, 0xF7, 0xF9)
    add_rect(slide, Inches(0.3), y, Inches(12.7), Inches(0.52), bg_c)
    for i, val in enumerate(proj):
        x = Inches(0.3 + sum(widths_exit[:i]))
        c = DARK_GRAY
        if i in [5, 6, 7]:
            c = ACCENT_BLUE
            if val.startswith("28x") or val.startswith("4."):
                c = RED_ACCENT
        add_textbox(slide, x + Inches(0.03), y + Inches(0.08), Inches(widths_exit[i] - 0.06), Inches(0.36),
                    val, Pt(10), c, i in [5, 6, 7], PP_ALIGN.CENTER)

add_textbox(slide, Inches(0.3), Inches(6.55), Inches(12.7), Inches(0.3),
            "★ 全部退出项目（11个）平均回报1.65x，平均IRR约17.5%。半导体为核心退出赛道，IPO为主要退出方式。最近一周完成澜起科技、翱捷科技等所有流动性股票的清仓操作，全部在高点执行。",
            Pt(11), ACCENT_GOLD, True)

add_page_number(slide, 7)
add_footer_bar(slide)

print("Slides 1-7 done, continuing...")

# ============================================================
# SLIDE 8: STAR PORTFOLIO (CURRENT)
# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "06 明星在管项目组合分析", "CURRENT STAR PORTFOLIO ANALYSIS")

star_projects = [
    ("昉擎科技", "AI芯片", "寒武纪CTO梁军创业，LPU架构，PB分离方案被英伟达Jensen认可，芯片年内问世", "天使/Pre-A", "4,999万", "6,791万", "1.86x/1.20x", "109.7%/82.9%"),
    ("东方算芯", "AI芯片", "清华魏少军教授（存算一体）倾力之作，上海重点支持，赵毅创新战略合作", "A2/A+", "3,427万", "11,248万", "4.91x/—", "571.6%/—"),
    ("银河通用", "具身智能", "具身智能头部，博世与其成立合资公司，同一轮巴斯夫与傅利叶战略合作", "战略", "7,992万", "22,806万", "3.97x/2.48x", "131.3%/125.5%"),
    ("阶跃星辰", "大模型", "国内头部大模型公司，26年预计报港股IPO，DeepSeek有4亿额度待分配", "B/B+", "8,016万", "8,015万", "1.0x(成本法)", "投后增值预期高"),
    ("面壁智能", "端侧AI", "端侧大模型领导者，60亿独家进入（其他机构100亿+），现200亿close中", "B+", "未披露", "浮盈233%+", ">3x", "快速增值中"),
    ("傅利叶", "具身智能", "康复机器人先驱，巴斯夫战略合作研发下一代外骨骼材料", "C+领投", "3,000万", "15,703万", "5.23x", "38.2%"),
    ("天数智芯", "GPU", "国产GPU龙头，已上市，1400+亿市值，临港科创投为外部唯一董事", "D3", "3,003万", "8,527万", "2.84x", "58.2%"),
    ("海致科技", "企业服务", "大数据+AI企业级服务，已上市", "D-1", "7,102万", "30,567万", "4.30x", "49.0%"),
    ("诺亦腾", "数据", "动作捕捉数据龙头，美国下半年大规模采购中国数据，DeepMind关注", "—", "待定", "待定", "—", "储备高增长"),
]

add_rect(slide, Inches(0.2), Inches(1.55), Inches(12.9), Inches(0.38), PRIMARY)
star_h = ["项目", "赛道", "核心亮点", "投资轮次", "投资金额", "当前价值", "MoC", "IRR"]
star_w = [1.2, 0.9, 3.8, 1.2, 1.2, 1.2, 1.2, 1.2]
for i, h in enumerate(star_h):
    x = Inches(0.2 + sum(star_w[:i]))
    add_textbox(slide, x + Inches(0.03), Inches(1.57), Inches(star_w[i] - 0.06), Inches(0.34),
                h, Pt(10.5), WHITE, True, PP_ALIGN.CENTER)

for j, proj in enumerate(star_projects):
    y = Inches(2.0 + j * Inches(0.58))
    bg_c = WHITE if j % 2 == 0 else RGBColor(0xF7, 0xF7, 0xF9)
    add_rect(slide, Inches(0.2), y, Inches(12.9), Inches(0.55), bg_c)
    for i, val in enumerate(proj):
        x = Inches(0.2 + sum(star_w[:i]))
        c = DARK_GRAY
        fs = Pt(9.5)
        if i == 2:
            fs = Pt(9)
        if i in [5, 6, 7]:
            c = ACCENT_BLUE
            if "5." in str(val) or "571" in str(val) or "233" in str(val):
                c = RED_ACCENT
        add_textbox(slide, x + Inches(0.03), y + Inches(0.06), Inches(star_w[i] - 0.06), Inches(0.43),
                    val, fs, c, i in [5, 6, 7], PP_ALIGN.CENTER if i < 2 else PP_ALIGN.LEFT)

add_page_number(slide, 8)
add_footer_bar(slide)

# ============================================================
# SLIDE 9: AI FUND II OVERVIEW
# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "07 AI二期子基金概况", "AI FUND II - KEY TERMS & STRUCTURE")

# Fund structure - left
add_rect(slide, Inches(0.5), Inches(1.65), Inches(6.0), Inches(5.3), RGBColor(0xF5, 0xF7, 0xFB))
add_textbox(slide, Inches(0.8), Inches(1.75), Inches(5.4), Inches(0.35), "基金核心要素", Pt(18), PRIMARY, True)

terms = [
    ("基金全称", "上海临科智慧创业投资合伙企业（有限合伙）"),
    ("基金类型", "创业投资基金（PE）"),
    ("设立日期", "2025年1月17日（首关完成）"),
    ("注册地", "上海市宝山区"),
    ("基金规模", "首关2.43亿 → 已认缴4.9亿 → 拟终关7-8亿"),
    ("投资期", "4年（至2029.1.17），可延长2年"),
    ("退出期", "至2032.12.13止"),
    ("投决机制", "3名委员（吴巍/刘经国/丁俊博），2/3通过"),
    ("管理费", "投资期2%/年，退出期2%/年"),
    ("优先回报", "8%/年（单利），追补分配后GP/SLP按60:40"),
    ("超额收益", "LP 80% / GP 12% / SLP 8%"),
    ("GP出资", "GP+SLP联合出资 ≥ 基金规模的1%"),
    ("基石投资人", "上海国投集团、上海AI产业基金、宝山区国投、商汤科技"),
]

for i, (k, v) in enumerate(terms):
    y = Inches(2.15) + i * Inches(0.36)
    add_textbox(slide, Inches(0.9), y, Inches(1.8), Inches(0.3), k, Pt(10.5), ACCENT_GOLD, True)
    add_textbox(slide, Inches(2.7), y, Inches(3.6), Inches(0.3), v, Pt(10.5), DARK_GRAY, False)

# Right - investment strategy & progress
add_textbox(slide, Inches(7.0), Inches(1.65), Inches(5.8), Inches(0.35), "投资策略", Pt(18), PRIMARY, True)
strategy_lines = [
    "① 算力中心软硬件：补齐算力缺口（芯片架构/存算一体/光互联等）",
    "② 数据全链条：打通数据瓶颈（隐私计算/数据库/数据安全）",
    "③ 开发工具与大模型：保障算法迭代（LLM/世界模型/AI for Science）",
    "④ AI多实体行业落地：赋能产业智能化（具身智能/工业AI/医疗AI）",
    "⑤ 前沿颠覆性技术：产学研转化，夯实产业长期创新能力",
]
add_multiline_textbox(slide, Inches(7.0), Inches(2.1), Inches(5.8), Inches(2.3), strategy_lines, Pt(12), DARK_GRAY, Pt(26))

add_textbox(slide, Inches(7.0), Inches(4.3), Inches(5.8), Inches(0.35), "投资进度", Pt(18), PRIMARY, True)
progress_lines = [
    "• 已过投决会项目：8个",
    "• 已完成投资签约：6个",
    "• 已投资金额合计：约1.6亿元",
    "• 当前基金MoC：约1.7x（开投仅6个月！）",
    "• 储备拟投项目：投资金额约2.3亿元",
    "• 募资进度：刚完成首关，二关进行中",
    "• DeepSeek额度：4亿（年底融9000亿，明年上市）",
]
add_multiline_textbox(slide, Inches(7.0), Inches(4.7), Inches(5.8), Inches(2.4), progress_lines, Pt(12), DARK_GRAY, Pt(22))

add_page_number(slide, 9)
add_footer_bar(slide)

# ============================================================
# SLIDE 10: AI FUND II INVESTED PROJECTS
# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "08 AI二期已投及拟投项目详解", "AI FUND II - INVESTED & PIPELINE PROJECTS")

# Invested projects
add_textbox(slide, Inches(0.5), Inches(1.55), Inches(6), Inches(0.35), "已投项目（6个签约）", Pt(17), PRIMARY, True)

invested_cards = [
    ("昉擎科技", "AI芯片/算力",
     ["寒武纪CTO梁军创业，天使即锁定",
      "PB分离方案获英伟达Jensen认可",
      "芯片预计年内问世",
      "市场独一份LPU架构定位"]),
    ("阶跃星辰", "大模型/算法",
     ["国内头部大模型，26年港股IPO",
      "DeepSeek同批论文发布后精准进入",
      "具备底层pretrain能力",
      "产品化+模型能力双轮驱动"]),
    ("东方算芯", "存算一体芯片",
     ["清华魏少军教授'最后一战'",
      "存算一体架构突破",
      "上海重点支持+赵毅创新战略合作",
      "初创公司独享的产业资源"]),
    ("面壁智能", "端侧大模型",
     ["端侧大模型领导者",
      "60亿独家进入(别家100亿+)",
      "现200亿估值close中",
      "商业模式升级为分成制"]),
    ("求知", "具身智能",
     ["大疆系创业团队",
      "智能轮椅切入→通用具身",
      "天使轮进入，IDG 34亿领投下轮",
      "10亿美金新轮次正在进行"]),
    ("诺亦腾", "数据基础设施",
     ["动作捕捉数据龙头",
      "DeepMind/Physical Intelligence关注",
      "美国下半年大规模采购中国数据",
      "数据赛道稀缺标的"]),
]

for i, (name, track, bullets) in enumerate(invested_cards):
    row = i // 3
    col = i % 3
    x = Inches(0.5 + col * 4.15)
    y = Inches(2.0 + row * 2.55)
    card_lines = [f"[{track}]"] + bullets
    add_bullet_card(slide, x, y, Inches(3.95), Inches(2.4), name, card_lines)

add_page_number(slide, 10)
add_footer_bar(slide)

# ============================================================
# SLIDE 11: INVESTMENT STRATEGY
# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "09 投资策略与赛道布局", "INVESTMENT STRATEGY & SECTOR LAYOUT")

# Core methodology
add_rect(slide, Inches(0.5), Inches(1.55), Inches(4.0), Inches(0.5), ACCENT_GOLD)
add_textbox(slide, Inches(0.7), Inches(1.6), Inches(3.6), Inches(0.4),
            "核心理念：投通用型技术", Pt(18), WHITE, True, PP_ALIGN.CENTER)

method_lines = [
    "• 单点技术解决单点问题 → 十亿级公司",
    "• 单点技术赋能一个行业 → 百亿级公司（如商汤）",
    "• 通用型技术重构产业秩序、发挥网络协同效应 → 千亿级公司",
    "• 全球前十大市值公司的变化，均由通用技术引领",
    "  （内燃机→IT通信→互联网→人工智能）",
]
add_multiline_textbox(slide, Inches(0.5), Inches(2.15), Inches(6.5), Inches(1.8), method_lines, Pt(12), DARK_GRAY, Pt(24))

# Two-pronged strategy
add_rect(slide, Inches(0.5), Inches(3.8), Inches(6.0), Inches(1.8), RGBColor(0xEE, 0xF2, 0xF9))
add_textbox(slide, Inches(0.7), Inches(3.9), Inches(5.6), Inches(0.3),
            "投资两端策略", Pt(16), PRIMARY, True)
strategy_2p = [
    "前端：重技术、重基础",
    "• 早期布局核心底层技术（芯片架构、算力、基础模型）",
    "• 国内+国外同步看，对标全球最前沿",
    "• TDD技术尽调完全自主，MD亲自操刀",
    "",
    "后端：重应用、促转型",
    "• 传统产业转型升级中的AI赋能机会",
    "• 结合上市公司实现从百亿到千亿的跨越",
    "• 新生产+新流通：AI重构产业人货场关系",
]
add_multiline_textbox(slide, Inches(0.7), Inches(4.2), Inches(5.6), Inches(1.3), strategy_2p, Pt(10.5), DARK_GRAY, Pt(17))

# Full chain layout - right side
add_textbox(slide, Inches(7.2), Inches(1.55), Inches(5.5), Inches(0.35), "AI全产业链布局", Pt(17), PRIMARY, True)

chain_layers = [
    ("🌱 底层绿色能源", "可控核聚变（诺瓦聚变天使6.4x）、SMR小型核电堆（君和原子天使，红杉共同领投）、氢能全链"),
    ("⚡ 算力基础设施", "GPU（壁仞/天数 四上市投中二家，外部唯一董事）、存算一体（东方算芯）、LPU新架构（昉擎科技）、光互联/芯片互联"),
    ("🧠 算法大模型", "基础大模型（月之暗面/阶跃星辰/面壁智能/百川智能/可灵AI）、世界模型（即将投资）、AI for Science（即将投资）"),
    ("🤖 应用层", "具身智能（银河通用/傅利叶/它石智航/求知）、工业AI（滴普科技已上市）、AI+医疗（格式塔脑机接口）"),
    ("🔗 数据与安全", "隐私计算（数牍科技）、数据库、数据安全、动作捕捉数据（诺亦腾）"),
]

for i, (layer, desc) in enumerate(chain_layers):
    y = Inches(2.0 + i * Inches(1.03))
    add_rect(slide, Inches(7.2), y, Inches(5.6), Inches(0.95), RGBColor(0xF8, 0xF9, 0xFC) if i % 2 == 0 else WHITE)
    add_textbox(slide, Inches(7.4), y + Inches(0.05), Inches(5.2), Inches(0.3), layer, Pt(12), ACCENT_BLUE, True)
    add_textbox(slide, Inches(7.4), y + Inches(0.32), Inches(5.2), Inches(0.58), desc, Pt(10), DARK_GRAY, False)

add_page_number(slide, 11)
add_footer_bar(slide)

# ============================================================
# SLIDE 12: DEAL SOURCING CAPABILITY
# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "10 项目捕获与早期布局能力", "DEAL SOURCING & EARLY-STAGE POSITIONING")

# Three key showcases
add_textbox(slide, Inches(0.5), Inches(1.55), Inches(12), Inches(0.35),
            "核心指标：不仅投到，更要投得早、投得多、投得独", Pt(18), ACCENT_GOLD, True)

showcases = [
    ("GPU赛道：四家上市，直投覆盖两家", [
        "• 壁仞科技：A轮即投（2020年），至今为外部唯一董事，专项基金IRR 107.9%",
        "• 天数智芯：早期投入，至今为外部唯一董事，专项基金IRR 58.2%，1400+亿市值",
        "• 行业判断：传统半导体投资机构大量缺席GPU赛道，临港科创投凭借AI认知提前卡位",
    ]),
    ("大模型赛道：除智谱外全覆盖", [
        "• Kimi（月之暗面）：天使轮唯一对其开放的机构（给出产品经理+算力建议）",
        "• 阶跃星辰：风口浪尖时果断进入（大量负面舆论期），26年港股IPO",
        "• 面壁智能：天使即接触→观察→春节前重新评估→60亿独家进入（别家100亿+）",
        "• 可灵AI：内部争议大→吴巍硅谷调研后力排众议→毛利30-40%但有时间窗口",
        "• 百川智能、智谱（已观察）等均有覆盖",
    ]),
    ("硬件赛道：深耕产业，提前2-3年布局", [
        "• 盛合晶微（3D封装）：三四年前即布局，上海机构中最早，28倍回报",
        "• 澜起科技：2019年Pre-IPO进入，持至上周高点全仓清退，14倍回报",
        "• 仿秦（昉擎科技）：寒武纪CTO梁军创业，天使即锁定（扫街发现注册信息）",
        "• 东方算芯：清华魏少军教授项目，首轮谨慎投资3000万→二轮追加",
    ]),
]

for i, (title, bullets) in enumerate(showcases):
    y = Inches(2.1 + i * Inches(1.7))
    add_rect(slide, Inches(0.5), y, Inches(12.3), Inches(1.55), RGBColor(0xF8, 0xF9, 0xFC) if i % 2 == 0 else WHITE)
    add_line(slide, Inches(0.5), y, Inches(0.06), ACCENT_GOLD, Inches(1.55))
    add_textbox(slide, Inches(0.8), y + Inches(0.08), Inches(11.7), Inches(0.3), title, Pt(15), PRIMARY, True)
    add_multiline_textbox(slide, Inches(0.8), y + Inches(0.4), Inches(11.7), Inches(1.1), bullets, Pt(11.5), DARK_GRAY, Pt(20))

add_page_number(slide, 12)
add_footer_bar(slide)

# ============================================================
# SLIDE 13: AI SECTOR COVERAGE DEEP DIVE
# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "11 AI赛道细分领域覆盖与命中率分析", "AI SECTOR: SUB-VERTICAL COVERAGE & HIT RATE")

# Intro text
add_textbox(slide, Inches(0.5), Inches(1.47), Inches(12.3), Inches(0.35),
            "核心结论：AI产业三大热门赛道（GPU算力/大模型/具身智能）中，头部明星项目几乎全部命中，且多为早期+独家+多轮加仓",
            Pt(13), RED_ACCENT, True)

# AI sub-sectors data
ai_sectors = [
    ("GPU/AI算力芯片", "4家上市公司中直投2家，均为外部唯一董事", [
        ("壁仞科技 ★", "A轮(2020.09)→C轮加仓(2024.12)", "4,958万+20,180万", "上市,1400亿+市值", "2.10x~2.53x", "★★★★★"),
        ("天数智芯 ★", "D3轮(2023.12)", "3,003万", "上市,1400亿+市值", "2.84x (IRR 58.2%)", "★★★★★"),
        ("昉擎科技", "天使++(2025.05)", "3,000万+1,000万", "Pre-A3,芯片年内问世", "1.86x (IRR 109.7%)", "★★★★★"),
        ("东方算芯", "A2/A+(2025.05-2026.02)", "3,427万", "存算一体,拟IPO", "4.91x (IRR 571.6%)", "★★★★★"),
    ]),
    ("大模型/LLM", "除智谱外全部覆盖，头部项目早期+独家进入", [
        ("月之暗面(Kimi) ★", "B+轮(2025.03)", "3,567万", "天使轮唯一开放机构", "天使轮→B+轮估值跃升数十倍", "★★★★★"),
        ("阶跃星辰 ★", "B/B+轮(2025.07-2026.03)", "8,016万", "港股IPO申报中(2026)", "争议期底部进入", "★★★★★"),
        ("面壁智能 ★", "B+轮(2026初)", "—", "60亿独家(别家100亿+)", "现200亿估值close中,浮盈233%+", "★★★★★"),
        ("可灵AI", "B+轮(2026)", "—", "文生视频赛道,力排众议进入", "时间窗口期内精准卡位", "★★★★"),
        ("百川智能", "A轮(2023.08)", "7,122万", "王小川创业", "1.10x,持续观察", "★★★"),
    ]),
    ("具身智能/机器人", "2020年即开始布局，行业最早一批投资人", [
        ("银河通用 ★", "战略(2024.08)", "7,992万", "博世合资公司,头部标的", "2.48x~3.97x (IRR 125-131%)", "★★★★★"),
        ("傅利叶智能 ★", "C+轮领投(2021.02)", "3,000万", "巴斯夫战略合作", "5.23x (IRR 38.2%)", "★★★★★"),
        ("它石智航", "天使+(2025.07)", "4,999.5万", "天使轮即进入", "成本法,最新估值待释放", "★★★★"),
        ("求知", "天使(2025)", "—", "IDG领投34亿", "10亿美金新轮次进行中", "★★★★"),
    ]),
    ("AI应用/数据", "多个IPO+独角兽，覆盖AI企业服务全链条", [
        ("海致科技 ★", "D-1轮(2022.06)", "7,102万", "已上市", "4.30x (IRR 49.0%)", "★★★★★"),
        ("滴普科技 ★", "A3/A4轮领投(2020.11)", "3,889万+3,873万", "已上市", "2.57x (IRR 19.2%)", "★★★★★"),
        ("诺亦腾", "—", "—", "动作捕捉数据龙头", "DeepMind/PI深度关注", "★★★★"),
        ("数牍科技", "A轮领投(2021.09)", "3,000万", "隐私计算", "1.17x", "★★★"),
    ]),
]

y = Inches(1.85)
for sector_name, summary, projects in ai_sectors:
    # Sector name + summary on one line
    add_rect(slide, Inches(0.3), y, Inches(0.06), Inches(0.85), RED_ACCENT)
    add_textbox(slide, Inches(0.5), y, Inches(6.0), Inches(0.22), sector_name, Pt(14), PRIMARY, True)
    add_textbox(slide, Inches(5.0), y, Inches(7.3), Inches(0.22), summary, Pt(11), RED_ACCENT, False)

    # Project table header
    y2 = y + Inches(0.25)
    headers = ["项目", "投资时间/轮次", "投资金额", "当前状态/估值", "回报倍数", "命中质量"]
    h_widths = [1.5, 2.3, 2.2, 2.6, 2.3, 1.4]
    for i, h in enumerate(headers):
        x = Inches(0.5 + sum(h_widths[:i]))
        add_textbox(slide, x, y2, Inches(h_widths[i]), Inches(0.18), h, Pt(8.5), MED_GRAY, True)

    # Project rows
    for j, proj in enumerate(projects):
        y3 = y2 + Inches(0.2) + j * Inches(0.17)
        for i, val in enumerate(proj):
            x = Inches(0.5 + sum(h_widths[:i]))
            c = DARK_GRAY
            if i == 4:
                c = RED_ACCENT
            elif i == 5:
                c = ACCENT_GOLD
            add_textbox(slide, x, y3, Inches(h_widths[i]), Inches(0.16), val, Pt(8), c, "★" in val or i == 4)

    y += Inches(1.35)

add_page_number(slide, 13)
add_footer_bar(slide)

# ============================================================
# SLIDE 14: SEMICONDUCTOR SECTOR COVERAGE DEEP DIVE
# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "12 半导体赛道细分领域覆盖与命中率分析", "SEMICONDUCTOR SECTOR: SUB-VERTICAL COVERAGE & HIT RATE")

add_textbox(slide, Inches(0.5), Inches(1.47), Inches(12.3), Inches(0.35),
            "核心结论：半导体全产业链布局，从EDA→设计→设备→材料→制造→封测全覆盖，多个赛道提前行业2-3年卡位",
            Pt(13), RED_ACCENT, True)

semi_sectors = [
    ("GPU/AI算力芯片", "4家上市公司中直投2家，均为外部唯一董事 → 传统半导体机构几乎全部缺席此赛道", [
        ("壁仞科技 ★", "A轮(2020)+C轮(2024)加仓", "4,958+20,180万", "1400亿+市值,已上市", "2.53x (IRR 107.9%)"),
        ("天数智芯 ★", "D3(2023.12)", "3,003万", "1400亿+市值,已上市", "2.84x (IRR 58.2%)"),
    ]),
    ("3D先进封装", "提前行业2-3年布局，上海所有机构中最早", [
        ("盛合晶微 ★", "C轮(2021.06)", "6,833万", "3D封装唯一方案,IPO中", "28x (整体回报)"),
        ("精积微", "A轮(2023.03)", "500万", "半导体检测", "1.02x"),
    ]),
    ("EDA/工业软件", "深度布局，从天使到并购全覆盖，上海EDA并购整合操盘者", [
        ("思尔芯 ★", "A轮领投(2019.12)", "15,000万", "原型验证龙头", "2.03x (IRR 19.9%)"),
        ("概伦电子", "股份转让(2025.09)", "61,273万", "已上市(限售期)", "0.93x(含流动性折扣)"),
        ("鸿芯微纳", "战略领投(2025.08)", "114,442万", "EDA并购核心标的", "成本法,最新估值待释放"),
        ("比昂芯", "天使(2021.11)", "498万", "Pre-A,估值跃升", "4.08x (IRR 38.3%)"),
        ("华芯程", "A+领投(2025.12)", "20,000万", "EDA新锐", "成本法,刚完成交割"),
        ("合见工软", "老股转让(2026.03)", "15,000万", "EDA龙头", "成本法,刚完成交割"),
    ]),
    ("通信/接口芯片", "Pre-IPO精准进入，高点退出纪律严明", [
        ("澜起科技 ★", "Pre-IPO(2019.03)", "1,998万", "内存接口全球双寡头", "14x (上周高点全仓清退)"),
        ("翱捷科技 ★", "C+轮(2019.12)", "5,664万", "通信芯片平台,IPO退出", "2.37x (IRR 14.8%)"),
        ("晟联科 ★", "B轮(2023.09)", "1,765万", "SerDes IP,19年海外锁定", "1.77x (IRR 25.2%)"),
        ("楠菲微 ★", "A/B2轮(2020.10)", "1,486万", "网络交换芯片", "3.14x (IRR 28.0%)"),
    ]),
    ("设备/材料/制造", "产业链关键节点均有布局", [
        ("屹唐股份 ★", "Pre-IPO(2020.09)", "1,046万", "半导体设备,已上市", "2.60x (IRR 18.8%)"),
        ("积塔半导体", "B+轮(2021.11)", "5,018万", "特色工艺制造", "1.06x"),
        ("同创普润", "A轮(2023.01)", "2,000万", "新材料,全部退出", "1.66x (IRR 21.5%)"),
        ("杰华特 ★", "Pre-IPO(2021.08)", "1,960万", "电源管理芯片,IPO退出", "2.58x (IRR 19.0%)"),
        ("格科微", "IPO战配(2021.08)", "8,168万", "CIS图像传感器,IPO退出", "1.39x (IRR 24.2%)"),
        ("海飞科", "A2轮(2021.04)", "980万+1,000万", "AI芯片新锐", "3.70x (IRR 30.4%)"),
    ]),
]

y = Inches(1.85)
for sector_name, summary, projects in semi_sectors:
    add_rect(slide, Inches(0.3), y, Inches(0.06), Inches(0.58), RED_ACCENT)
    add_textbox(slide, Inches(0.5), y, Inches(6.5), Inches(0.18), sector_name, Pt(12), PRIMARY, True)
    add_textbox(slide, Inches(5.8), y, Inches(6.5), Inches(0.18), summary, Pt(9.5), RED_ACCENT, False)

    y2 = y + Inches(0.2)
    headers = ["项目", "投资时间/轮次", "金额", "状态", "回报"]
    h_widths = [1.5, 2.5, 2.3, 2.5, 2.0]
    for i, h in enumerate(headers):
        x = Inches(0.5 + sum(h_widths[:i]))
        add_textbox(slide, x, y2, Inches(h_widths[i]), Inches(0.15), h, Pt(8), MED_GRAY, True)

    for j, proj in enumerate(projects):
        y3 = y2 + Inches(0.17) + j * Inches(0.15)
        for i, val in enumerate(proj):
            x = Inches(0.5 + sum(h_widths[:i]))
            c = DARK_GRAY
            if i == 4:
                c = RED_ACCENT
            add_textbox(slide, x, y3, Inches(h_widths[i]), Inches(0.14), val, Pt(7.5), c, "★" in val or i == 4)

    y += Inches(0.8 + len(projects) * 0.15)

add_page_number(slide, 14)
add_footer_bar(slide)

# ============================================================
# SLIDE 15: INVESTMENT TIMING & VALUATION GROWTH ANALYSIS
# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "13 头部项目投资时机与估值增长深度分析", "INVESTMENT TIMING & VALUATION GROWTH DEEP DIVE")

add_textbox(slide, Inches(0.5), Inches(1.47), Inches(12.3), Inches(0.35),
            "三大维度验证「布局早、扎得深、判得准」：进入时点领先行业、多轮加仓信心足、估值增长倍数惊人",
            Pt(13), RED_ACCENT, True)

# Top projects deep analysis
deep_projects = [
    ("澜起科技", "内存接口芯片", "2019.03", "Pre-IPO (1,998万)",
     "全球内存接口双寡头（与IDT合计占80-90%份额），商业格局极佳→高毛利壁垒",
     "14倍+", "上周高点完成全部流动性股票清仓，持有了6年以上，跨越整个上市周期",
     "行业极少有人在半导体公司上持这么久——因为看清了竞争格局，敢于长期持有"),
    ("盛合晶微", "3D先进封装", "2021.06 (实际更早)", "C轮 (6,833万)",
     "3D封装是突破摩尔定律的唯一方案，上海所有机构中提前2-3年布局",
     "28倍", "从三四年前首次投资到如今IPO中，全周期覆盖",
     "验证了团队从技术路线判断产业趋势的能力——不是跟风，是预判"),
    ("壁仞科技", "GPU/AI算力", "2020.09→2024.12", "A轮 (4,958万)→C轮加仓 (20,180万)",
     "GPU四家上市中投中两家，且至今任外部唯一董事",
     "2.10x~2.53x (IRR 107.9%)", "A轮早期进入→C轮大额加仓→上市后继续持有",
     "传统半导体投资机构大量缺席GPU赛道。临港科创投凭借AI认知提前卡位，并且敢于在C轮大额加仓"),
    ("银河通用", "具身智能", "2024.08", "战略轮 (两基金合计7,992万)",
     "具身智能头部，博世与其成立合资公司，同一轮巴斯夫与傅利叶战略合作",
     "2.48x~3.97x (IRR 125-131%)", "投资不到2年即达125%+IRR",
     "机器人赛道2020年就通过傅利叶开始布局，比市场热炒具身智能早了3-4年"),
    ("Kimi/月之暗面", "大模型", "天使轮接触→观察→B+轮(2025.03)", "3,567万 (B+轮)",
     "天使轮唯一对Kimi开放的机构。给出两个关键建议：找产品经理+与上海合作拿算力",
     "天使轮→B+轮估值跃升数十倍", "天使轮因清华论文处分问题审慎放过→论文发布当晚团队通读→立即决策进入",
     "'AI时代不相信权威，而是看谁贴近行业更近、谁能不停迭代'——投的是人的迭代能力"),
    ("面壁智能", "端侧大模型", "2026春节前", "B+轮 (60亿估值独家进入)",
     "端侧大模型龙头，天使期即接触→去年底复盘→春节前重新评估→果断进入",
     "60亿→200亿 (仅2个月)", "别家只能100亿+进入，面壁只给临港科创投开了60亿的窗口",
     "沉得住气（天使不追高）+敢于纠错（复盘发现超预期重新杀入）+行业地位（唯一拿到60亿估值）"),
    ("东方算芯", "存算一体AI芯片", "2025.05-2026.02", "A2/A+轮 (3,427万)",
     "清华魏少军教授'最后一个项目'，上海重点支持+赵毅创新战略合作",
     "4.91x (IRR 571.6%)", "首轮要求6,000万→吴巍坚持只投3,000万→验证后立即追加",
     "'投资上一直比较克制，逐轮加仓'——看到证明后才加重注，风控+弹性兼备"),
    ("昉擎科技", "LPU新架构AI芯片", "2025.05→2025.12", "天使++→Pre-A (共4,000万)",
     "寒武纪CTO梁军创业，PB分离方案被英伟达Jensen在大会上专门提及",
     "天使轮→Pre-A3估值快速跃升", "芯片预计年内问世,如验证成功将继续加仓",
     "Bottom-up扫街发现的标的（在注册信息中发现新公司→北京拜访→锁定梁军团队），验证了系统化项目挖掘能力"),
]

for i, (name, track, timing, amount, rationale, growth, progress, insight) in enumerate(deep_projects):
    row = i // 2
    col = i % 2
    x = Inches(0.4 + col * 6.3)
    y = Inches(1.9 + row * Inches(2.65))

    # Card background
    add_rect(slide, x, y, Inches(6.1), Inches(2.5), RGBColor(0xFC, 0xF8, 0xF8) if col == 0 else RGBColor(0xF8, 0xF8, 0xFC))
    # Top accent
    add_line(slide, x, y, Inches(6.1), RED_ACCENT, Pt(3))
    # Project name + track
    add_textbox(slide, x + Inches(0.15), y + Inches(0.08), Inches(3.0), Inches(0.28), f"{name}", Pt(15), PRIMARY, True)
    add_textbox(slide, x + Inches(2.5), y + Inches(0.1), Inches(3.4), Inches(0.25), f"[{track}]", Pt(11), ACCENT_GOLD, False)
    # Timing + amount
    add_textbox(slide, x + Inches(0.15), y + Inches(0.38), Inches(5.8), Inches(0.2),
                f"投资时点：{timing}  |  轮次/金额：{amount}", Pt(9), DARK_GRAY, False)
    # Rationale
    add_textbox(slide, x + Inches(0.15), y + Inches(0.6), Inches(5.8), Inches(0.6), rationale, Pt(9.5), DARK_GRAY, False)
    # Growth
    add_textbox(slide, x + Inches(0.15), y + Inches(1.2), Inches(5.8), Inches(0.2),
                f"估值增长：{growth}", Pt(10), RED_ACCENT, True)
    # Progress
    add_textbox(slide, x + Inches(0.15), y + Inches(1.42), Inches(5.8), Inches(0.2),
                f"现状：{progress}", Pt(9), DARK_GRAY, False)
    # Insight
    add_textbox(slide, x + Inches(0.15), y + Inches(1.65), Inches(5.8), Inches(0.7),
                f"💡 {insight}", Pt(9), ACCENT_GOLD, False)

add_page_number(slide, 15)
add_footer_bar(slide)

# ============================================================
# SLIDE 16: 智兆二期基金深度业绩分析
# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "14 智兆二期基金深度业绩分析", "ZHIZHAO II FUND DEEP DIVE — CORE DIRECT INVESTMENT FUND")

# Fund KPIs row
zk2_kpis = [
    ("13.52亿", "认缴规模"),
    ("11.28亿", "已直投规模"),
    ("48个", "直投项目数"),
    ("1.31x", "基金TVPI"),
    ("11.23%", "IRR(毛)"),
    ("2.96亿", "已分配金额"),
]
for i, (num, label) in enumerate(zk2_kpis):
    add_kpi_box(slide, Inches(0.4 + i * 2.1), Inches(1.55), Inches(1.95), Inches(0.72), num, label, RED_ACCENT)

# Top 10 by investment amount
add_textbox(slide, Inches(0.4), Inches(2.45), Inches(6.5), Inches(0.28), "▎重仓项目 Top 10（按投资金额排序）", Pt(15), PRIMARY, True)

zk2_top10 = [
    ("盛合晶微★", "半导体/3D封装", "C轮", "6,833万", "IPO中", "1.53x(此轮)/28x(整体)", "全球3D封装龙头,提前2-3年布局"),
    ("翱捷科技★", "半导体/通信芯片", "C+轮", "5,664万", "已上市,全部退出", "2.37x IRR 14.8%", "IPO退出,回收13,447万"),
    ("积塔半导体", "半导体/制造", "B+轮", "5,018万", "B++轮", "1.06x", "特色工艺制造龙头"),
    ("它石智航", "AI/具身智能", "天使+", "5,000万", "天使+", "成本法,待释放", "头部具身智能,2025.07新投"),
    ("阶跃星辰★", "AI/大模型", "B轮", "5,000万", "港股IPO申报中", "成本法,待释放", "国内头部大模型,2025.07新投"),
    ("华立聚能", "高端装备", "B轮", "5,000万", "B轮", "成本法,待释放", "2025.08新投,观察中"),
    ("氢晨新能源★", "氢能源", "A+轮领投", "4,980万", "B轮", "2.50x IRR 23.9%", "氢能龙头,估值翻2.5倍"),
    ("稷以科技", "半导体/设备", "D轮领投", "3,984万", "E轮", "1.29x", "半导体设备,稳步增长"),
    ("鲲游光电", "半导体/光电", "B轮领投", "3,950万", "C轮", "1.65x", "AR/VR光芯片,即将报板"),
    ("滴普科技★", "企业服务/AI", "A3/A4领投", "3,873万", "已上市", "2.57x IRR 19.2%", "数据智能平台,已IPO"),
]
zk2_hw = [1.55, 1.5, 0.65, 1.0, 1.2, 2.15, 3.0]
for i, h in enumerate(["项目", "赛道", "轮次", "金额", "状态", "回报倍数", "备注"]):
    add_textbox(slide, Inches(0.4 + sum(zk2_hw[:i])), Inches(2.78), Inches(zk2_hw[i]), Inches(0.18), h, Pt(8.5), MED_GRAY, True)
for j, proj in enumerate(zk2_top10):
    y = Inches(2.98 + j * Inches(0.22))
    for i, val in enumerate(proj):
        c = DARK_GRAY
        if i == 5: c = RED_ACCENT
        add_textbox(slide, Inches(0.4 + sum(zk2_hw[:i])), y, Inches(zk2_hw[i]), Inches(0.2), val, Pt(8), c, "★" in val)

# Analysis metrics - right side
add_textbox(slide, Inches(0.4), Inches(5.25), Inches(12.5), Inches(0.28), "▎项目表现多维分析", Pt(15), PRIMARY, True)

# Build detailed analysis sections
# Listed projects
listed_zk2 = "翱捷科技(2.37x)、和元生物(1.74x)、英集芯(1.81x)、杰华特(2.58x)、国鸿氢能(0.24x)、盛合晶微(28x整体)、屹唐股份(2.60x)、滴普科技(2.57x)、图达通(1.45x)"
moc2x_zk2 = "盛合晶微(28x)、楠菲微(3.14x)、海飞科(3.70x)、传芯半导体(2.52x)、氢晨新能源(2.50x)、屹唐股份(2.60x)、比昂芯(4.08x)、滴普科技(2.57x)、银河通用(3.97x)、翱捷科技(2.37x)、杰华特(2.58x)"
growth_zk2 = "除近期新投的成本法项目外，32/48个项目实现估值增长，占比66.7%"
nogrowth_zk2 = "国鸿氢能(0.24x,IPO破发)、治臻新能源(0.73x)、询盘云(0.81x)、Petuum(0.003x,业务不及预期)、近期成本法项目6个(它石/阶跃/华立聚能/方硕/诺瓦聚变/见真机械,刚投尚未到下一轮估值)"
exited_zk2 = "嘉赛科技(1.52x,股权转让)、衡泰软件(1.12x,回购)、云合智网(1.26x,股权转让)、知合计算(1.33x,并购)、翱捷科技(2.37x,IPO部分退出)、和元生物(1.74x,IPO部分退出)、英集芯(1.81x,IPO部分退出)、杰华特(2.58x,IPO部分退出)、国鸿氢能(0.24x,IPO部分退出)、图达通(1.45x,股权转让)"

zk2_metrics = [
    ("已上市/IPO中项目 (9/48=18.8%)", listed_zk2, RED_ACCENT),
    ("MoC > 2x 项目 (11/48=22.9%)", moc2x_zk2, RED_ACCENT),
    ("实现估值增长项目 (32/48=66.7%)", growth_zk2, GREEN_ACCENT),
    ("无估值增长/亏损项目 (16/48)", nogrowth_zk2, MED_GRAY),
    ("已退出/部分退出项目 (10/48=20.8%)", exited_zk2, ACCENT_GOLD),
]
y = Inches(5.55)
for title, detail, color in zk2_metrics:
    add_textbox(slide, Inches(0.5), y, Inches(2.8), Inches(0.2), title, Pt(9.5), color, True)
    add_textbox(slide, Inches(3.3), y, Inches(9.3), Inches(0.22), detail, Pt(8), DARK_GRAY, False)
    y += Inches(0.32)

add_textbox(slide, Inches(0.4), Inches(7.05), Inches(12.5), Inches(0.15),
            "★ 结论：智兆二期48个项目中，9个已上市/IPO中，11个MoC超2倍，32个实现估值增长，10个已实现退出。重仓Top10中5个为明星项目（★标注），整体组合质量优良。",
            Pt(9), PRIMARY, True)
add_page_number(slide, 16)
add_footer_bar(slide)

# ============================================================
# SLIDE 17: AI一期基金直投部分深度业绩分析
# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "15 AI一期基金直投部分深度业绩分析", "AI FUND I DIRECT INVESTMENT DEEP DIVE")

ai1_kpis = [
    ("31.16亿", "认缴规模"),
    ("17.08亿", "已直投规模"),
    ("38个", "直投项目数"),
    ("1.39x", "直投TVPI"),
    ("17.28%", "IRR(毛)"),
    ("1.86亿", "已分配金额"),
]
for i, (num, label) in enumerate(ai1_kpis):
    add_kpi_box(slide, Inches(0.4 + i * 2.1), Inches(1.55), Inches(1.95), Inches(0.72), num, label, RED_ACCENT)

add_textbox(slide, Inches(0.4), Inches(2.45), Inches(6.5), Inches(0.28), "▎重仓项目 Top 10（按投资金额排序）", Pt(15), PRIMARY, True)

ai1_top10 = [
    ("壁仞科技★", "半导体/GPU", "C轮领投", "20,180万", "已上市", "2.53x IRR 107.9%", "GPU龙头,唯一外部董事,1400亿+市值"),
    ("地平线★", "半导体/汽车AI", "C2轮", "9,712万", "已上市", "1.93x IRR 13.6%", "车载AI芯片龙头,已港股IPO"),
    ("芯盾时代", "企业服务/安全", "D轮领投", "8,000万", "D轮", "成本法,待释放", "安全领域,观察中"),
    ("来也科技", "企业服务/AI", "C+轮", "7,763万", "C++轮", "1.39x", "RPA+AI,稳步增长"),
    ("极兔速递", "企业服务/物流", "C轮", "7,141万", "已上市", "0.90x(破发)", "二级市场估值下滑至低于投资成本"),
    ("奇绩智峰", "AI/前沿", "种子轮", "7,143万", "种子轮", "成本法,待释放", "早期前沿项目,刚投"),
    ("百川智能", "AI/大模型", "A轮", "7,122万(可转债)", "A+轮", "1.10x", "王小川创业,稳步推进"),
    ("海致科技★", "企业服务/大数据", "D-1轮", "7,102万", "已上市", "4.30x IRR 49.0%", "大数据+AI龙头,已IPO,回报优异"),
    ("乐言科技", "企业服务/AI", "Pre-IPO领投", "7,000万", "Pre-IPO", "0.74x(减值)", "业务发展不及预期,已减值"),
    ("银河通用★", "AI/具身智能", "战略轮", "6,000万", "B2轮", "2.48x IRR 125.5%", "博世合资,具身智能头部,IRR极高"),
]
ai1_hw = [1.55, 1.5, 0.7, 1.15, 1.1, 2.1, 3.05]
for i, h in enumerate(["项目", "赛道", "轮次", "金额", "状态", "回报倍数", "备注"]):
    add_textbox(slide, Inches(0.4 + sum(ai1_hw[:i])), Inches(2.78), Inches(ai1_hw[i]), Inches(0.18), h, Pt(8.5), MED_GRAY, True)
for j, proj in enumerate(ai1_top10):
    y = Inches(2.98 + j * Inches(0.22))
    for i, val in enumerate(proj):
        c = DARK_GRAY
        if i == 5: c = RED_ACCENT
        add_textbox(slide, Inches(0.4 + sum(ai1_hw[:i])), y, Inches(ai1_hw[i]), Inches(0.2), val, Pt(8), c, "★" in val)

add_textbox(slide, Inches(0.4), Inches(5.25), Inches(12.5), Inches(0.28), "▎项目表现多维分析", Pt(15), PRIMARY, True)

listed_ai1 = "地平线(1.93x,已上市)、极兔速递(0.90x,破发)、商汤科技(0.50x,破发)、海致科技(4.30x,已上市)、壁仞科技(2.53x,已上市)、天数智芯(2.84x,已上市)、滴普科技(2.57x,已上市)、和元生物(1.73x,IPO部分退出)"
moc2x_ai1 = "壁仞科技(2.53x)、海致科技(4.30x)、银河通用(2.48x)、天数智芯(2.84x)、滴普科技(2.57x)、思尔芯(2.57x,已全退)、傅利叶(5.23x)、海飞科(3.70x)、东方算芯(4.91x)、应帆科技(2.66x)"
growth_ai1 = "除近期成本法项目和极兔/商汤(二级破发)及乐言科技(业务减值)外，多数项目实现估值增长"
nogrowth_ai1 = "极兔速递(0.90x,破发)、商汤科技(0.50x,破发)、乐言科技(0.74x,业务不及预期)、科亚医疗(1.00x,部分退出未盈利)、近期成本法项目5个(芯盾/商越/青藤云/奇绩智峰/诚恒微等,刚投/观察中)"
exited_ai1 = "思尔芯(2.57x,全部退出,IRR 64.8%)、和元生物(1.73x,IPO部分退出)、科亚医疗(1.00x,股权转让部分退出)、知合计算(1.64x,并购全部退出)"

ai1_metrics = [
    ("已上市/IPO中项目 (8/38=21.1%)", listed_ai1, RED_ACCENT),
    ("MoC > 2x 项目 (10/38=26.3%)", moc2x_ai1, RED_ACCENT),
    ("实现估值增长项目 (约26/38=68.4%)", growth_ai1, GREEN_ACCENT),
    ("无估值增长/亏损项目 (约12/38)", nogrowth_ai1, MED_GRAY),
    ("已退出/部分退出项目 (4/38=10.5%)", exited_ai1, ACCENT_GOLD),
]
y = Inches(5.55)
for title, detail, color in ai1_metrics:
    add_textbox(slide, Inches(0.5), y, Inches(2.8), Inches(0.2), title, Pt(9.5), color, True)
    add_textbox(slide, Inches(3.3), y, Inches(9.3), Inches(0.22), detail, Pt(8), DARK_GRAY, False)
    y += Inches(0.32)

add_textbox(slide, Inches(0.4), Inches(7.05), Inches(12.5), Inches(0.15),
            "★ 结论：AI一期38个直投项目中，8个已上市，10个MoC超2倍，约68%实现估值增长。重仓Top10中4个（★）为明星项目。因2020年设立正值估值高峰+上一代AI泡沫，部分项目（商汤/极兔/乐言）承压，但新一代AI标的（壁仞/银河通用/海致/天数/东方算芯）表现极为亮眼。",
            Pt(9), PRIMARY, True)
add_page_number(slide, 17)
add_footer_bar(slide)

# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "16 投后赋能与增值服务", "POST-INVESTMENT VALUE-ADD SERVICES")

empowerment = [
    ("产业落地能力", [
        "• 46%投资在上海，其中15%为投后引进（商汤/鸿芯微纳/晟联科等）",
        "• 19年主导海外EDA标的（鸿芯微纳）分拆落地上海",
        "• 可控核聚变标的诺瓦聚变天使轮即引进落地上海",
        "• 为被投企业提供临港园区+上海各区的落地对接服务",
    ]),
    ("跨国企业资源对接", [
        "• 巴斯夫：全球CFO每年1-2次到访，与傅利叶签署战略合作协议（下一代外骨骼材料共同研发）",
        "• 博世：与银河通用快速成立合资公司（博园），共同推进具身智能",
        "• 海外500强链主资源网络正在快速扩展（欧洲/海外已开拓）",
        "• 为被投企业出海和海外技术引进搭建双向桥梁",
    ]),
    ("华为体系赋能", [
        "• 主办「华为战略研习日」，邀请5位华为副总裁为被投企业授课",
        "• 课程覆盖：海外组织团队搭建、绩效管理、战略管理、考核体系",
        "• '以奋斗者为本，而不是躺在功劳簿上'——被投企业深度获益",
    ]),
    ("上市与资本运作支持", [
        "• 科创板上市工作站：上海基金首家，龚市长揭牌",
        "• 每年2个科创板重点加速+孵化名额",
        "• 丰富的IPO/并购/股权转让退出经验（23个项目已部分/全部退出）",
        "• EDA并购基金先行探索科技行业并购范式",
    ]),
]

for i, (title, bullets) in enumerate(empowerment):
    row = i // 2
    col = i % 2
    x = Inches(0.5 + col * 6.3)
    y = Inches(1.65 + row * Inches(2.8))
    add_bullet_card(slide, x, y, Inches(6.0), Inches(2.6), title, bullets)

add_page_number(slide, 18)
add_footer_bar(slide)

print("Slides 1-13 done, continuing...")

# ============================================================
# SLIDE 14: EXPERT NETWORK
# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "17 专家网络与生态资源", "EXPERT NETWORK & ECOSYSTEM RESOURCES")

# Expert categories
expert_cats = [
    ("顶级学术专家", [
        "• 姚期智 — 图灵奖获得者，清华大学交叉信息研究院院长",
        "• 汤晓鸥（已故）— 商汤科技创始人",
        "• 陈杰 — 原同济大学校长，后任国家科技部副部长，现哈工大",
        "• 朱松纯 — 北京通用人工智能研究院院长（临港科创投参与引进回国）",
        "• 邢波（Eric Xing）— 卡耐基梅隆大学教授，AI领域顶级学者",
        "• Demis Hassabis — DeepMind创始人（硅谷深度连接）",
    ]),
    ("产业与投资领袖", [
        "• 陆奇 — YC中国/奇绩创坛创始人，上海AI学院合作方",
        "• 沈南鹏 — 红杉资本全球执行合伙人（专家委员会成员）",
        "• 朱啸虎 — 金沙江创投主管合伙人（专家委员会成员）",
        "• 张磊 — 高瓴资本创始人（专家委员会成员）",
        "• 吴建雄 — 上海数据局董事长",
    ]),
    ("产学研平台", [
        "• 上海交大（产学研基金合作，林忠钦/丁奎岭两任校长）",
        "• 清华/北大/复旦/同济/华东师大",
        "• 中科院西安光机所/半导体所",
        "• 上海国家人工智能实验室（周伯文，首支合作基金即将宣布）",
        "• 上海人工智能学院（与陆奇博士合作）",
    ]),
    ("硅谷深度连接", [
        "• 每年2次硅谷深度走访（2016年起坚持至今）",
        "• DeepMind全球VP、李飞飞教授团队核心成员",
        "• Google文生视频负责人、微软OpenAI算力负责人等",
        "• 硅谷dinner聚合顶级AI researcher进行深度交流",
        "• 发现并跟踪世界模型、AI for Science等前沿赛道",
    ]),
]

for i, (title, bullets) in enumerate(expert_cats):
    row = i // 2
    col = i % 2
    x = Inches(0.5 + col * 6.3)
    y = Inches(1.65 + row * Inches(2.75))
    add_bullet_card(slide, x, y, Inches(6.0), Inches(2.55), title, bullets)

add_page_number(slide, 19)
add_footer_bar(slide)

# ============================================================
# SLIDE 15: POLICY INFLUENCE
# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "18 政策影响力与建言献策", "POLICY INFLUENCE & ADVISORY ROLE")

policy_items = [
    ("2024年国家AI大基金申报",
     "代表上海与国盛/诚通/中国银行联合竞标国家AI产业基金管理人。16天完成全套材料，将AI定位为'中美军事竞赛'，600亿Portfolio全维度覆盖中美差距分析。书面评审第一名、答辩第一名，成功竞得管理人资格。吴巍任国家AI大基金副董事长。"),
    ("国家AI 2030/2035产业规划",
     "吴巍作为唯一外部专家被邀请参与国家人工智能2030/2035产业规划编制，刘经国封闭参与规划起草。在此过程中深度理解国家在AI领域的战略考量——制造业AI化是国家认为最重要的方向。"),
    ("科创板AI企业上市推动",
     "撰写《关于进一步推动人工智能企业在科创板上市的分析和建议》，单篇报全国政协。经信委主任转报市里，获吴清市长（现证监会主席）批复'支持'。推动国家出台工业软件上市支持政策。"),
    ("工信部行业报告",
     "2024年硅谷深度调研后撰写世界模型行业报告，提交工信部科技司和规划司。常年为工信部、上海市领导提供AI产业发展方向和行业分析。"),
    ("特斯拉及重大产业项目",
     "2016年参与特斯拉中国落地谈判，主导国产化率条款（≥60-70%），推动宁德时代进入特斯拉供应链（从800亿→万亿市值）。参与蔚来汽车离开上海谈判。深刻理解政府'invisible hands'在产业中的作用。"),
]

for i, (title, desc) in enumerate(policy_items):
    y = Inches(1.6 + i * Inches(1.1))
    # Number badge
    add_rect(slide, Inches(0.5), y + Inches(0.05), Inches(0.4), Inches(0.4), ACCENT_GOLD)
    add_textbox(slide, Inches(0.5), y + Inches(0.08), Inches(0.4), Inches(0.35),
                str(i+1), Pt(16), WHITE, True, PP_ALIGN.CENTER)
    # Content
    add_textbox(slide, Inches(1.1), y, Inches(11.5), Inches(0.3), title, Pt(15), PRIMARY, True)
    add_textbox(slide, Inches(1.1), y + Inches(0.32), Inches(11.5), Inches(0.7), desc, Pt(11), DARK_GRAY, False)

add_page_number(slide, 20)
add_footer_bar(slide)

# ============================================================
# SLIDE 16: TEAM PROFESSIONALISM
# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "19 投资团队专业度", "TEAM PROFESSIONALISM & EXPERTISE")

team_members = [
    ("吴巍", "总经理/创始人/法定代表人", "牛津大学", "数学与统计学硕士",
     ["近20年全球一二级市场投资经验",
      "前全球最大商品对冲基金Clive Capital核心策略成员（全球表现第四）",
      "高盛商品指数创始管理人",
      "汇丰伦敦总部唯一女性外汇交易员（交易floor战场训练）",
      "上海国资委第一例职业经理人（2016年）",
      "主导国家AI大基金申报（全国第一），任副董事长",
      "参与特斯拉谈判、国家AI 2030/2035规划唯一外部专家"]),
    ("刘经国", "投研合伙人", "清华大学", "MBA",
     ["近10年司龄（2017年加入），公司最资深成员之一",
      "中芯国际资深工程师（半导体产业出身）",
      "LED芯片创业经历（创业板上市公司创始团队）",
      "飞利浦资深系统工程师",
      "天风证券分析师（产业研究→金融卖方研究）",
      "兼具半导体产业化+金融投资复合视角",
      "主导策略研究、项目研判和风控体系"]),
    ("王罕", "投资总监", "德克萨斯大学奥斯汀分校", "MBA",
     ["前思科/微软软件工程师（技术底层能力）",
      "华创资本（软件投资）+ 高瓴资本（顶级机构方法论）",
      "2023年加入，带来美元基金视角与硅谷技术判断力",
      "聚焦模型/AI应用领域投资"]),
]

for i, (name, title, school, degree, bullets) in enumerate(team_members):
    x = Inches(0.4 + i * Inches(4.2))
    # Photo placeholder
    add_rect(slide, x, Inches(1.7), Inches(3.9), Inches(0.7), PRIMARY)
    add_textbox(slide, x + Inches(0.2), Inches(1.75), Inches(3.5), Inches(0.35), name, Pt(24), WHITE, True)
    add_textbox(slide, x + Inches(0.2), Inches(2.1), Inches(3.5), Inches(0.25), f"{title}  |  {school} {degree}", Pt(11), GOLD_LIGHT, False)

    add_bullet_card(slide, x, Inches(2.5), Inches(3.9), Inches(4.35), "核心履历", bullets, ACCENT_BLUE)

# Team stats
add_rect(slide, Inches(0.4), Inches(7.0), Inches(12.5), Inches(0.2), RGBColor(0xE8, 0xEE, 0xF7))
add_textbox(slide, Inches(0.6), Inches(6.95), Inches(12.1), Inches(0.3),
            "★ 核心团队共事年限：吴巍-刘经国6年 | 吴巍-李晶6年 | 吴巍-丁俊博5年 → 团队稳定性极强，磨合充分",
            Pt(11), ACCENT_BLUE, True)

add_page_number(slide, 21)
add_footer_bar(slide)

# ============================================================
# SLIDE 17: ORGANIZATIONAL STRUCTURE
# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "20 组织架构与人员构成", "ORGANIZATIONAL STRUCTURE & TEAM COMPOSITION")

# Org structure visualization
add_textbox(slide, Inches(0.5), Inches(1.55), Inches(12), Inches(0.35),
            "总人数：31人（精简高效，人效比极高）", Pt(18), ACCENT_GOLD, True)

# Three pillars
pillars = [
    ("前台 · 投资（12人）", ACCENT_BLUE, [
        "AI团队：4人（含前美元基金投资人，专注模型/前沿领域）",
        "半导体团队：3人（覆盖算力/芯片/互联/EDA全链）",
        "能源团队：3人（核聚变/氢能/新能源，为AI提供底层能源）",
        "行业组之间灵活协作，不设硬边界",
        "TDD技术尽调完全由投资团队自主完成",
    ]),
    ("中台 · 风控投后（12人）", ACCENT_TEAL, [
        "风控部：项目风险评估、投决委员（丁俊博）",
        "投后部：每6个月系统性review+退出策略制定",
        "对外联络部：募资/政府关系/生态资源对接",
        "李晶团队负责复杂退出+投后赋能+母基金协同",
        "资源赋能平台：信息资源汇聚hub",
    ]),
    ("后台 · 综合管理（7人）", MED_GRAY, [
        "财务部：多基金财务管理和LP报告",
        "人力资源：市场化薪酬+绩效考核+跟投管理",
        "行政支持：30+人团队高效运转保障",
        "法务合规（张育晴）：全方位法律风控",
        "年审计十余场，管理规范化程度高",
    ]),
]

for i, (title, color, bullets) in enumerate(pillars):
    x = Inches(0.4 + i * Inches(4.2))
    add_rect(slide, x, Inches(2.1), Inches(3.95), Inches(0.6), color)
    add_textbox(slide, x + Inches(0.15), Inches(2.15), Inches(3.65), Inches(0.5), title, Pt(18), WHITE, True)
    add_bullet_card(slide, x, Inches(2.8), Inches(3.95), Inches(3.3), "主要职责", bullets)

# Bottom stats
add_rect(slide, Inches(0.4), Inches(6.3), Inches(12.5), Inches(0.9), RGBColor(0xF0, 0xF4, 0xFA))
stats_text = [
    "核心团队共事：吴巍-刘经国/李晶/余焱6年 | 丁俊博5年 | 王罕/贾宁3年 | 潘洁蓉2年 | 近一年无核心人员离职",
    "激励机制：团队控股55%（灵致企业管理中心，吴巍持股97%） → 第一轮跟投资金已全部退回给团队",
    "人才策略：产业思维+金融思维并行 | 专业技能+商业综合素质培养 | fighting for glory, not settle for good",
]
add_multiline_textbox(slide, Inches(0.6), Inches(6.35), Inches(12.1), Inches(0.8), stats_text, Pt(11), DARK_GRAY, Pt(22))

add_page_number(slide, 22)
add_footer_bar(slide)

# ============================================================
# SLIDE 18: RISK MANAGEMENT
# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "21 风控与投后管理体系", "RISK MANAGEMENT & POST-INVESTMENT SYSTEM")

# Process flow
rm_items = [
    ("项目筛选漏斗", [
        "• 年sourse约4000个项目 → 初筛400个（10%）→ 立项80个（20%）",
        "• 立项通过 → 投决20-30个（25-33%）→ 投决会通过率95%+",
        "• 充分前置沟通，上投决会前问题已基本解决",
    ]),
    ("全生命周期投后管理", [
        "• 投后3-6个月：首次系统性review（方向对不对？人对不对？）",
        "• 6个月：制定首次退出策略（投错了就撤，绝不等）",
        "• 每6个月：定期review+策略更新",
        "• Top-down退出决策：基于宏观风险（如大算力风险敞口调整）",
        "• 中部项目管理：重点赋能，提升项目质量（决定基金整体收益的关键）",
        "• 底层项目：主动回收，减少损失",
    ]),
    ("分层次退出策略", [
        "• 高倍数项目：择机退出（如澜起14倍高点全清）",
        "• 正常项目：跟随下轮融资逐步退出",
        "• 达预期项目：与项目方协商退出",
        "• 不赚最后一笔钱：'上周高点清仓'，不赌新闻",
    ]),
    ("系统化管理工具", [
        "• 自研飞书投资管理系统：全生命周期管理",
        "• 思绒猫数据系统（2019年70万投入）：本地化server",
        "• 日报体系：团队自写，涵盖二级/一级/国内/海外信息",
        "• 立项会48小时前上传全部材料，投决会48小时出结论",
    ]),
]

for i, (title, bullets) in enumerate(rm_items):
    row = i // 2
    col = i % 2
    x = Inches(0.5 + col * 6.3)
    y = Inches(1.6 + row * Inches(2.75))
    add_bullet_card(slide, x, y, Inches(6.0), Inches(2.55), title, bullets)

add_page_number(slide, 23)
add_footer_bar(slide)

# ============================================================
# SLIDE 19: FINANCIAL HEALTH
# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "22 基金管理人财务健康度", "FINANCIAL HEALTH OF THE MANAGEMENT COMPANY")

# Financial KPIs
fin_kpis = [
    ("1.13亿", "2025年营业收入\n（同比+22%）", ACCENT_GOLD),
    ("5,038万", "2025年净利润\n（同比+37%）", GREEN_ACCENT),
    ("44.8%", "净利润率", ACCENT_BLUE),
    ("7,508万", "所有者权益", ACCENT_TEAL),
    ("24.4%", "资产负债率", ACCENT_GOLD),
    ("16,333万", "实收资本", ACCENT_BLUE),
]
for i, (num, label, color) in enumerate(fin_kpis):
    add_kpi_box(slide, Inches(0.5 + i * 2.1), Inches(1.65), Inches(1.95), Inches(1.0), num, label, color)

# Balance sheet summary
add_textbox(slide, Inches(0.5), Inches(2.85), Inches(6), Inches(0.3), "资产负债表摘要（2025年12月31日审计）", Pt(15), PRIMARY, True)
bs_lines = [
    "• 资产总计：9,933万元（同比+60%）",
    "• 货币资金：1,811万元",
    "• 交易性金融资产：3,013万元",
    "• 应收账款：2,722万元",
    "• 长期股权投资：1,462万元",
    "• 负债合计：2,425万元（流动负债2,165万）",
    "• 未分配利润：3,798万元（同比+125%）",
]
add_multiline_textbox(slide, Inches(0.5), Inches(3.2), Inches(6.0), Inches(2.5), bs_lines, Pt(11.5), DARK_GRAY, Pt(24))

# Income statement
add_textbox(slide, Inches(7.0), Inches(2.85), Inches(5.8), Inches(0.3), "利润表摘要", Pt(15), PRIMARY, True)
pl_lines = [
    "• 营业收入：11,259万元（管理费+业绩报酬）",
    "• 税金及附加：66万元",
    "• 管理费用：4,677万元",
    "• 投资收益：194万元",
    "• 营业利润：6,698万元",
    "• 利润总额：6,687万元",
    "• 所得税：1,649万元",
    "• 净利润：5,038万元",
    "",
    "★ 营收持续增长，盈利能力强，现金流健康",
    "★ 审计机构：立信会计师事务所",
]
add_multiline_textbox(slide, Inches(7.0), Inches(3.2), Inches(5.8), Inches(2.5), pl_lines, Pt(11.5), DARK_GRAY, Pt(22))

# Cash flow
add_textbox(slide, Inches(0.5), Inches(5.8), Inches(12), Inches(0.3), "现金流与分红", Pt(15), PRIMARY, True)
cf_lines = [
    "• 经营活动现金净流入：3,007万元（持续正向）| 投资活动现金净流出：1,383万元（持续布局）",
    "• 筹资活动现金净流出：2,506万元（主要源于分红2,410万元 → 积极回报股东）",
    "• 期末现金余额：1,811万元（流动性充裕）",
]
add_multiline_textbox(slide, Inches(0.5), Inches(6.1), Inches(12.3), Inches(1.0), cf_lines, Pt(11.5), DARK_GRAY, Pt(22))

add_page_number(slide, 24)
add_footer_bar(slide)

print("Slides 1-19 done, continuing...")

# ============================================================
# SLIDE 20-21: KEY HIGHLIGHTS & CHARACTERISTICS
# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "23 机构亮点与特色总结（一）", "KEY HIGHLIGHTS & COMPETITIVE ADVANTAGES I")

highlights_1 = [
    ("1", "上海AI投资最专业的国资平台",
     "2016年起深耕AI赛道，历经上一代AI完整周期沉淀，新一代浪潮中精准卡位。清科'中国AI领域投资机构20强'。不是'现在才开始投AI'的新玩家——经历过所有AI+行业的坑，知道怎么投、怎么管、怎么退。"),
    ("2", "市场+政府双重优势，难以复制",
     "既是市场化基因（团队控股55%，纯行业研究驱动的投资策略），又深度参与国家级政策制定（国家AI大基金申报第一名，AI 2035规划唯一外部专家）。'离市场很近、离政府很近、懂政策'——这种定位在上海独此一家。"),
    ("3", "投研驱动+技术深度，TDD完全自主",
     "16年起就AI paper和芯片架构进行深度研究。TDD技术尽调完全自主，不委托任何第三方。MD以上亲自撰写行业报告，在券商都还没写报告之前就已出品。两次自主研发管理系统（思绒猫+飞书系统）。"),
    ("4", "全球化视野+本土化深耕",
     "每年2次硅谷深度走访（2016年坚持至今），连接DeepMind/Google/李飞飞团队等全球顶级AI资源。既是国家部委行业报告的提供方，也是被投企业出海的桥梁。欧洲及海外资源网络正在快速构建中。"),
    ("5", "历史业绩扎实，退出纪律严明",
     "核心基金直投IRR 11%-20%，明星项目回报最高28倍。退出纪律：'不赚最后一笔钱'——上周高点将澜起科技等全部流动性股票清仓。已退出11个项目平均回报1.65x、IRR~17.5%。多个专项基金IRR超50%。"),
]

for i, (num, title, desc) in enumerate(highlights_1):
    y = Inches(1.55 + i * Inches(1.1))
    add_rect(slide, Inches(0.4), y + Inches(0.03), Inches(0.45), Inches(0.45), ACCENT_GOLD)
    add_textbox(slide, Inches(0.4), y + Inches(0.08), Inches(0.45), Inches(0.35), num, Pt(18), WHITE, True, PP_ALIGN.CENTER)
    add_textbox(slide, Inches(1.1), y, Inches(11.5), Inches(0.35), title, Pt(16), PRIMARY, True)
    add_textbox(slide, Inches(1.1), y + Inches(0.35), Inches(11.5), Inches(0.7), desc, Pt(11), DARK_GRAY, False)

add_page_number(slide, 25)
add_footer_bar(slide)

# Slide 21 - Highlights continued
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "23 机构亮点与特色总结（二）", "KEY HIGHLIGHTS & COMPETITIVE ADVANTAGES II")

highlights_2 = [
    ("6", "项目捕获能力极强，'三星级'命中率",
     "GPU赛道：四家上市公司直投两家，且至今为两家公司外部唯一董事。大模型赛道：除智谱外全覆盖（Kimi天使轮唯一开放机构/阶跃风口浪尖进入/面壁60亿独家）。具身智能赛道：2020年即布局（傅利叶），天使投银河通用/它石。"),
    ("7", "组织精干高效，团队基因独特",
     "31人管理154亿AUM，人效比极高。核心团队平均共事5年以上，近一年无核心人员离职。产业+金融双基因：投资团队兼具芯片制造/创业/投行/对冲基金/AI研究等多元背景。团队控股+跟投制度，利益高度绑定。"),
    ("8", "投后赋能独一无二，超越资金价值",
     "跨国公司资源（巴斯夫/博世战略合作）、华为体系赋能（5位副总裁驻场授课）、科创板工作站（上海首家）、AI会客厅生态平台、产学研融合（交大/清华/国家AI实验室）。'不只是一个投资公司，而是一个产业平台'。"),
    ("9", "前瞻性战略布局，抢占下一波机遇",
     "AI下半场判断：新生产+新流通是更大机会。率先开展EDA并购整合（为AI行业并购储备范式）。险资引入（国寿+太平），LP结构持续优化。国际化战略持续推进（欧洲布局已启动）。DeepSeek 4亿独家额度。"),
]

for i, (num, title, desc) in enumerate(highlights_2):
    y = Inches(1.55 + i * Inches(1.35))
    add_rect(slide, Inches(0.4), y + Inches(0.05), Inches(0.45), Inches(0.45), ACCENT_GOLD)
    add_textbox(slide, Inches(0.4), y + Inches(0.1), Inches(0.45), Inches(0.35), num, Pt(18), WHITE, True, PP_ALIGN.CENTER)
    add_textbox(slide, Inches(1.1), y, Inches(11.5), Inches(0.35), title, Pt(16), PRIMARY, True)
    add_textbox(slide, Inches(1.1), y + Inches(0.35), Inches(11.5), Inches(0.9), desc, Pt(11), DARK_GRAY, False)

add_page_number(slide, 26)
add_footer_bar(slide)

# ============================================================
# SLIDE 22: RISK FACTORS
# ============================================================
slide = add_blank_slide()
add_bg(slide, WHITE)
add_section_header(slide, "24 风险提示与应对措施", "RISK FACTORS & MITIGATION STRATEGIES")

risks = [
    ("风险1：直投基金业绩释放尚需时间", "中等",
     "部分在投基金（AI一期、氢能、科创等）仍处于投资期，DPI和IRR尚未充分释放。",
     "① AI一期已投38个项目，多个已上市/IPO中，TVPI 1.39x，价值释放可期；"
     "② AI二期刚开投6个月MOC已达1.7x，增长趋势明确；"
     "③ 退出期3支基金已验证了完整退出能力（已分配15.46亿元）。"),
    ("风险2：在管基金数量较多", "较低",
     "目前管理9支盲池基金+多支专项基金，可能面临投资压力和潜在利益冲突。",
     "① 历史已证明同期管理50亿级直投的能力（2019-2021高峰期）；"
     "② 团队精简高效，已在合伙协议中约定了利益冲突防范机制；"
     "③ 投资流程系统化（飞书系统），降低管理复杂度。"),
    ("风险3：关键人物依赖（吴巍）", "中等",
     "中国投资机构普遍存在'一人制公司'特征，管理人对创始人的依赖程度较高。",
     "① 团队已形成多层次人才梯队（刘经国/王罕/李晶等可独立开拓资源）；"
     "② 核心资源逐步下沉（实验室基金首项目由李晶独立开拓）；"
     "③ 行业特质：红杉沈南鹏等同样深度一线，创始人活跃是优秀GP的共同特征。"),
    ("风险4：AI赛道估值波动", "中等",
     "AI行业热度高，部分赛道存在估值泡沫风险，二级市场波动可能影响退出收益。",
     "① 分散化投资策略（单项目控制在2000-5000万，早期≤30%）；"
     "② 早期低估值进入+逐轮验证后加仓（'谨慎克制，不追高'）；"
     "③ 主动退出管理（top-down策略调整仓位，如降低大算力风险敞口）；"
     "④ 投资纪律：不赚最后一笔钱。"),
    ("风险5：国资LP诉求与市场化平衡", "较低",
     "部分LP为政府引导基金，可能对返投/招商有一定要求。",
     "① 历史做法：46%投资在上海，其中15%为投后引进（主动服务而非被动妥协）；"
     "② 返投要求很低/超额完成，不构成投资约束；"
     "③ 资金来源多元化（险资/国投/民营LP），逐步降低单一LP依赖。"),
]

for i, (title, level, risk_desc, mitigation) in enumerate(risks):
    y = Inches(1.55 + i * Inches(1.1))
    level_color = RED_ACCENT if "中" in level else RGBColor(0xE6, 0x7E, 0x22)

    add_rect(slide, Inches(0.4), y + Inches(0.02), Inches(0.08), Inches(1.0), level_color)
    add_textbox(slide, Inches(0.7), y, Inches(3.5), Inches(0.3), title, Pt(14), PRIMARY, True)
    add_textbox(slide, Inches(4.3), y + Inches(0.02), Inches(1.0), Inches(0.28), f"风险等级：{level}", Pt(10), WHITE, True, PP_ALIGN.CENTER)
    add_rect(slide, Inches(4.3), y + Inches(0.02), Inches(0.9), Inches(0.28), level_color)
    # Re-draw text on top
    add_textbox(slide, Inches(4.3), y + Inches(0.02), Inches(0.9), Inches(0.28), f"风险等级：{level}", Pt(10), WHITE, True, PP_ALIGN.CENTER)

    add_textbox(slide, Inches(0.7), y + Inches(0.3), Inches(11.8), Inches(0.25), f"风险描述：{risk_desc}", Pt(10.5), DARK_GRAY, False)
    add_textbox(slide, Inches(0.7), y + Inches(0.55), Inches(11.8), Inches(0.4), f"应对措施：{mitigation}", Pt(10), ACCENT_BLUE, False)

add_page_number(slide, 27)
add_footer_bar(slide)

# ============================================================
# SLIDE 23: INVESTMENT RECOMMENDATION
# ============================================================
slide = add_blank_slide()
add_bg(slide, PRIMARY_DARK)
add_rect(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.06), ACCENT_GOLD)
add_rect(slide, Inches(0), Inches(7.44), SLIDE_W, Inches(0.06), ACCENT_GOLD)

add_textbox(slide, Inches(1.0), Inches(0.5), Inches(11.3), Inches(0.6),
            "20 投资建议", Pt(42), ACCENT_GOLD, True)

add_textbox(slide, Inches(1.0), Inches(1.2), Inches(11.3), Inches(0.4),
            "INVESTMENT RECOMMENDATION", Pt(18), MED_GRAY, False)

add_line(slide, Inches(1.0), Inches(1.7), Inches(3.0), ACCENT_GOLD, Pt(2))

# Recommendation box
add_rect(slide, Inches(1.0), Inches(2.0), Inches(11.3), Inches(1.0), RGBColor(0x15, 0x28, 0x48))
rec_text = [
    "建议：作为LP参与「上海临科智慧创业投资基金」（AI二期子基金）",
    "拟投资金额：不超过1亿元",
    "建议投资时机：当前（基金已首关2.43亿，已认缴4.9亿，二关进行中，投资窗口良好）",
]
add_multiline_textbox(slide, Inches(1.3), Inches(2.1), Inches(10.7), Inches(0.8), rec_text, Pt(15), WHITE, Pt(30))

# Eight reasons
add_textbox(slide, Inches(1.0), Inches(3.2), Inches(11.3), Inches(0.4),
            "八大核心理由", Pt(22), ACCENT_GOLD, True)

reasons = [
    "管理人AI赛道能力上海领先 — 2016年起深耕，历经完整周期，清科'AI投资机构20强'",
    "历史业绩扎实 — 退出期基金直投IRR 11%-20%，明星项目回报最高28倍，已退出项目平均1.65x",
    "AI二期表现优异 — 刚开投6个月即达约1.7x MoC，已锁定多个准IPO/高增长标的",
    "项目捕获能力极强 — GPU四家投中两家+唯一外部董事，大模型除智谱外全覆盖，均早期进入",
    "独特政策+市场优势 — 国家AI大基金申报第一，AI 2035规划唯一外部专家，难以复制",
    "投后赋能丰富独特 — 跨国公司/华为体系/科创板工作站/产学研平台/AI会客厅生态",
    "团队精干高效 — 31人管理154亿AUM，核心团队共事5年以上，团队控股利益绑定",
    "投资时机良好 — 基金刚开始投资6个月，大部分价值尚未释放，DeepSeek 4亿额度待分配",
]

for i, reason in enumerate(reasons):
    y = Inches(3.7 + i * Inches(0.42))
    add_rect(slide, Inches(1.0), y, Inches(0.08), Inches(0.32), ACCENT_GOLD)
    add_textbox(slide, Inches(1.3), y + Inches(0.02), Inches(11.0), Inches(0.3), reason, Pt(13), WHITE, False)

add_page_number(slide, 28)
add_footer_bar(slide)
# Override footer for dark bg
add_textbox(slide, Inches(0.8), Inches(7.2), Inches(11.5), Inches(0.3),
            "上海临港科创投资管理有限公司 | AI二期子基金投资建议书 | 机密材料", Pt(9), MED_GRAY, False)

# ============================================================
# SLIDE 24: THANK YOU
# ============================================================
slide = add_blank_slide()
add_bg(slide, PRIMARY_DARK)

add_rect(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.08), ACCENT_GOLD)
add_rect(slide, Inches(0), Inches(7.42), SLIDE_W, Inches(0.08), ACCENT_GOLD)

# Decorative
add_rect(slide, Inches(5.5), Inches(2.8), Inches(2.3), Inches(0.005), ACCENT_GOLD)

add_textbox(slide, Inches(2.0), Inches(2.0), Inches(9.3), Inches(1.0),
            "感谢阅读", Pt(60), WHITE, True, PP_ALIGN.CENTER)
add_textbox(slide, Inches(2.0), Inches(3.1), Inches(9.3), Inches(0.6),
            "THANK YOU", Pt(28), ACCENT_GOLD, False, PP_ALIGN.CENTER)

add_textbox(slide, Inches(2.0), Inches(4.2), Inches(9.3), Inches(0.5),
            "上海临港科创投资管理有限公司", Pt(22), WHITE, False, PP_ALIGN.CENTER)
add_textbox(slide, Inches(2.0), Inches(4.7), Inches(9.3), Inches(0.5),
            "AI二期子基金投资建议书", Pt(18), MED_GRAY, False, PP_ALIGN.CENTER)

add_textbox(slide, Inches(2.0), Inches(5.8), Inches(9.3), Inches(0.5),
            "本文件为机密材料，仅供内部投资决策参考使用", Pt(14), MED_GRAY, False, PP_ALIGN.CENTER)
add_textbox(slide, Inches(2.0), Inches(6.2), Inches(9.3), Inches(0.4),
            "2026年7月", Pt(14), ACCENT_GOLD, False, PP_ALIGN.CENTER)

# ============================================================
# SAVE
# ============================================================
output_path = "/Users/oran/Desktop/临港科创投_AI二期子基金投资建议书.pptx"
prs.save(output_path)
print(f"\n{'='*60}")
print(f"✅ PPT saved to: {output_path}")
print(f"Total slides: {len(prs.slides)}")
print(f"{'='*60}")
