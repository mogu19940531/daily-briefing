#!/usr/bin/env python3
"""
《国务院关于对外投资的规定》新规解读与跨境并购影响分析
Professional Presentation Generator - Financial Elite Style
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu, Cm
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
import copy

# ============================================================
# DESIGN SYSTEM - Financial Elite / Corporate Navy-Gold
# ============================================================

COLORS = {
    'navy_dark':    RGBColor(0x0B, 0x1D, 0x3A),   # Deep navy background
    'navy_mid':     RGBColor(0x13, 0x2D, 0x55),   # Mid navy
    'navy_light':   RGBColor(0x1A, 0x3C, 0x6E),   # Light navy
    'gold':         RGBColor(0xD4, 0xA8, 0x3C),   # Gold accent
    'gold_light':   RGBColor(0xE8, 0xC8, 0x6A),   # Light gold
    'white':        RGBColor(0xFF, 0xFF, 0xFF),
    'off_white':    RGBColor(0xF0, 0xF2, 0xF5),
    'text_primary': RGBColor(0xE8, 0xEA, 0xED),
    'text_secondary': RGBColor(0xA0, 0xA8, 0xB4),
    'text_muted':   RGBColor(0x70, 0x78, 0x84),
    'red_accent':   RGBColor(0xC0, 0x39, 0x2B),   # For warnings/penalties
    'green_accent': RGBColor(0x27, 0xAE, 0x60),   # For positive impacts
    'dark_bg':      RGBColor(0x08, 0x16, 0x2E),   # Darkest bg
}

FONT_TITLE = 'Microsoft YaHei'
FONT_BODY = 'Microsoft YaHei'

SLIDE_W = Inches(13.333)  # 16:9 widescreen
SLIDE_H = Inches(7.5)


def set_slide_bg(slide, color):
    """Set solid background color for a slide."""
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_gradient_bar(slide, left, top, width, height, color1, color2, angle=90):
    """Add a gradient rectangle (simulated with solid + overlay)."""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, left, top, width, height
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color1
    shape.line.fill.background()
    return shape


def add_text_box(slide, left, top, width, height, text, font_size=18,
                 font_color=None, bold=False, alignment=PP_ALIGN.LEFT,
                 font_name=FONT_BODY, anchor=MSO_ANCHOR.TOP, line_spacing=1.3):
    """Add a text box with formatting."""
    if font_color is None:
        font_color = COLORS['text_primary']

    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    tf.auto_size = None

    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = font_color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    p.space_after = Pt(0)
    # Set line spacing
    pPr = p._pPr
    if pPr is None:
        pPr = p._p.get_or_add_pPr()
    lnSpc = pPr.makeelement(qn('a:lnSpc'), {})
    spcPct = lnSpc.makeelement(qn('a:spcPct'), {'val': str(int(line_spacing * 100000))})
    lnSpc.append(spcPct)
    pPr.append(lnSpc)

    return tf


def add_multiline_text_box(slide, left, top, width, height, lines,
                           font_name=FONT_BODY, anchor=MSO_ANCHOR.TOP):
    """Add a text box with multiple formatted lines.
    lines is a list of dicts: {text, size, color, bold, alignment, spacing_after}
    """
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    tf.auto_size = None

    for i, line in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()

        p.text = line.get('text', '')
        p.font.size = Pt(line.get('size', 18))
        p.font.color.rgb = line.get('color', COLORS['text_primary'])
        p.font.bold = line.get('bold', False)
        p.font.name = font_name
        p.alignment = line.get('alignment', PP_ALIGN.LEFT)
        p.space_after = Pt(line.get('spacing_after', 8))

        # Line spacing
        pPr = p._pPr
        if pPr is None:
            pPr = p._p.get_or_add_pPr()
        lnSpc = pPr.makeelement(qn('a:lnSpc'), {})
        spcPct = lnSpc.makeelement(qn('a:spcPct'), {'val': str(int(line.get('line_spacing', 1.3) * 100000))})
        lnSpc.append(spcPct)
        pPr.append(lnSpc)

    return tf


def add_rectangle(slide, left, top, width, height, fill_color=None,
                  border_color=None, border_width=None, corner_radius=None):
    """Add a rectangle shape."""
    if corner_radius:
        shape = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height
        )
    else:
        shape = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, left, top, width, height
        )

    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color

    if border_color:
        shape.line.color.rgb = border_color
        if border_width:
            shape.line.width = Pt(border_width)
    else:
        shape.line.fill.background()

    return shape


def add_gold_divider(slide, left, top, width):
    """Add a thin gold divider line."""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, left, top, width, Pt(3)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = COLORS['gold']
    shape.line.fill.background()
    return shape


def add_header_bar(slide):
    """Standard header bar for content slides."""
    # Top accent line
    add_rectangle(slide, Inches(0), Inches(0), SLIDE_W, Pt(4),
                  fill_color=COLORS['gold'])


def add_footer(slide, slide_num, total=None):
    """Standard footer with slide number."""
    footer_text = f'{slide_num}'
    if total:
        footer_text = f'{slide_num} / {total}'
    add_text_box(slide, Inches(11.8), Inches(7.1), Inches(1.3), Inches(0.3),
                 footer_text, font_size=9, font_color=COLORS['text_muted'],
                 alignment=PP_ALIGN.RIGHT)


def add_gold_circle_number(slide, left, top, number, size=Inches(0.4)):
    """Add a numbered circle in gold."""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, left, top, size, size
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = COLORS['gold']
    shape.line.fill.background()

    tf = shape.text_frame
    tf.word_wrap = False
    p = tf.paragraphs[0]
    p.text = str(number)
    p.font.size = Pt(11)
    p.font.color.rgb = COLORS['navy_dark']
    p.font.bold = True
    p.font.name = FONT_BODY
    p.alignment = PP_ALIGN.CENTER

    # Vertical centering
    tf.paragraphs[0].space_before = Pt(0)
    tf.paragraphs[0].space_after = Pt(0)

    return shape


# ============================================================
# SLIDE CREATION FUNCTIONS
# ============================================================

def create_title_slide(prs):
    """Slide 1: Title Slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank
    set_slide_bg(slide, COLORS['dark_bg'])

    # Large decorative gold bar on top
    add_rectangle(slide, Inches(0), Inches(0), SLIDE_W, Pt(8),
                  fill_color=COLORS['gold'])

    # Left accent bar
    add_rectangle(slide, Inches(1.2), Inches(1.8), Pt(5), Inches(2.5),
                  fill_color=COLORS['gold'])

    # Title
    add_text_box(slide, Inches(1.6), Inches(1.8), Inches(10), Inches(1.2),
                 '《国务院关于对外投资的规定》',
                 font_size=44, font_color=COLORS['white'], bold=True,
                 font_name=FONT_TITLE, line_spacing=1.2)

    # Subtitle
    add_text_box(slide, Inches(1.6), Inches(3.0), Inches(10), Inches(0.6),
                 '新规解读与中资企业跨境并购影响分析',
                 font_size=22, font_color=COLORS['gold'], bold=False,
                 font_name=FONT_TITLE)

    # Gold divider
    add_gold_divider(slide, Inches(1.6), Inches(3.8), Inches(3))

    # Meta info
    meta_lines = [
        {'text': '国务院令第837号  |  2026年7月1日正式实施', 'size': 14, 'color': COLORS['text_secondary']},
        {'text': '2026年6月  |  战略研究简报', 'size': 12, 'color': COLORS['text_muted'], 'spacing_after': 4},
    ]
    add_multiline_text_box(slide, Inches(1.6), Inches(4.1), Inches(5), Inches(0.8), meta_lines)

    # Bottom decorative element
    add_rectangle(slide, Inches(1.6), Inches(6.5), Inches(10), Pt(1),
                  fill_color=RGBColor(0x30, 0x45, 0x6A))

    return slide


def create_agenda_slide(prs, total_slides):
    """Slide 2: Agenda"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, COLORS['navy_dark'])
    add_header_bar(slide)
    add_footer(slide, 2, total_slides)

    # Section title
    add_text_box(slide, Inches(1.2), Inches(0.6), Inches(3), Inches(0.5),
                 '汇报提纲', font_size=13, font_color=COLORS['gold'], bold=True,
                 font_name=FONT_TITLE)

    # Main title
    add_text_box(slide, Inches(1.2), Inches(1.0), Inches(8), Inches(0.7),
                 'CONTENTS',
                 font_size=36, font_color=COLORS['white'], bold=True,
                 font_name=FONT_TITLE)

    # Gold divider
    add_gold_divider(slide, Inches(1.2), Inches(1.7), Inches(1.5))

    # Agenda items
    agenda_items = [
        ('01', '法规概览与立法背景', '为何此时出台？首部行政法规的里程碑意义'),
        ('02', '核心制度框架', '分类分级监管 · 安全审查 · 合规红线'),
        ('03', '处罚与法律责任体系', '违规成本全面升级'),
        ('04', '对跨境并购的关键影响', '交易流程 · 行业分化 · 合规成本'),
        ('05', '企业应对策略建议', '合规体系建设与战略调整方向'),
    ]

    start_y = 2.2
    for i, (num, title, desc) in enumerate(agenda_items):
        y = start_y + i * 1.0

        # Number
        add_text_box(slide, Inches(1.5), Inches(y), Inches(0.6), Inches(0.45),
                     num, font_size=28, font_color=COLORS['gold'], bold=True,
                     font_name=FONT_TITLE)

        # Title
        add_text_box(slide, Inches(2.3), Inches(y), Inches(5), Inches(0.35),
                     title, font_size=18, font_color=COLORS['white'], bold=True,
                     font_name=FONT_TITLE)

        # Description
        add_text_box(slide, Inches(2.3), Inches(y + 0.38), Inches(7), Inches(0.3),
                     desc, font_size=11, font_color=COLORS['text_muted'])

        # Separator line
        if i < len(agenda_items) - 1:
            add_rectangle(slide, Inches(2.3), Inches(y + 0.78), Inches(8.5), Pt(0.5),
                          fill_color=RGBColor(0x25, 0x3A, 0x60))

    # Right side decorative element
    add_rectangle(slide, Inches(12.5), Inches(0), Inches(0.833), SLIDE_H,
                  fill_color=COLORS['navy_mid'])

    return slide


def create_section_header(slide_num, total_slides, section_num, title_en, title_cn, prs):
    """Create a section divider slide."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, COLORS['dark_bg'])
    add_header_bar(slide)

    # Large section number
    add_text_box(slide, Inches(1.2), Inches(1.5), Inches(3), Inches(1.2),
                 f'0{section_num}', font_size=96, font_color=COLORS['gold'],
                 bold=True, font_name=FONT_TITLE, line_spacing=1.0)

    # Gold accent bar
    add_rectangle(slide, Inches(1.2), Inches(2.7), Inches(1.5), Pt(4),
                  fill_color=COLORS['gold'])

    # English title
    add_text_box(slide, Inches(1.2), Inches(2.9), Inches(10), Inches(0.6),
                 title_en, font_size=28, font_color=COLORS['white'], bold=True,
                 font_name=FONT_TITLE)

    # Chinese subtitle
    add_text_box(slide, Inches(1.2), Inches(3.5), Inches(10), Inches(0.5),
                 title_cn, font_size=16, font_color=COLORS['text_secondary'])

    # Right accent
    add_rectangle(slide, Inches(12.5), Inches(0), Inches(0.833), SLIDE_H,
                  fill_color=COLORS['navy_mid'])

    add_footer(slide, slide_num, total_slides)
    return slide


def create_overview_slide(prs, slide_num, total_slides):
    """Slide 3: Regulation Overview & Background"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, COLORS['navy_dark'])
    add_header_bar(slide)
    add_footer(slide, slide_num, total_slides)

    # Section label
    add_text_box(slide, Inches(1.2), Inches(0.5), Inches(2), Inches(0.35),
                 '01  法规概览', font_size=12, font_color=COLORS['gold'], bold=True)

    # Title
    add_text_box(slide, Inches(1.2), Inches(0.85), Inches(8), Inches(0.6),
                 '中国首部对外投资行政法规正式出台',
                 font_size=30, font_color=COLORS['white'], bold=True, font_name=FONT_TITLE)

    add_gold_divider(slide, Inches(1.2), Inches(1.55), Inches(2))

    # Left column - Key facts cards
    facts = [
        ('国令第837号', '发文字号', '国务院总理李强签署'),
        ('34条', '条文总数', '涵盖总则、服务、管理、保护、法律责任等'),
        ('2026.4.17', '国务院常务会议通过', '第83次常务会议审议'),
        ('2026.7.1', '正式施行日期', '距今不足1个月准备期'),
    ]

    card_w = Inches(5.2)
    card_h = Inches(1.1)
    cards_per_row = 2

    for i, (big, label, desc) in enumerate(facts):
        row = i // cards_per_row
        col = i % cards_per_row
        x = Inches(1.2) + col * (card_w + Inches(0.3))
        y = Inches(2.0) + row * (card_h + Inches(0.2))

        # Card background
        add_rectangle(slide, x, y, card_w, card_h,
                      fill_color=COLORS['navy_mid'])

        # Left gold accent on card
        add_rectangle(slide, x, y, Pt(3), card_h, fill_color=COLORS['gold'])

        # Big number/text
        add_text_box(slide, x + Inches(0.25), y + Inches(0.12), Inches(2.2), Inches(0.5),
                     big, font_size=26, font_color=COLORS['gold'], bold=True,
                     font_name=FONT_TITLE)

        # Label
        add_text_box(slide, x + Inches(0.25), y + Inches(0.58), Inches(2), Inches(0.25),
                     label, font_size=12, font_color=COLORS['white'], bold=True)

        # Description
        add_text_box(slide, x + Inches(2.6), y + Inches(0.58), Inches(2.5), Inches(0.25),
                     desc, font_size=10, font_color=COLORS['text_muted'])

    # Right sidebar - significance
    add_rectangle(slide, Inches(11.2), Inches(2.0), Inches(1.2), SLIDE_H - Inches(2.0),
                  fill_color=COLORS['navy_mid'])

    # Key significance text
    sig_lines = [
        {'text': '里程碑意义', 'size': 14, 'color': COLORS['gold'], 'bold': True, 'spacing_after': 16},
        {'text': '首部', 'size': 22, 'color': COLORS['white'], 'bold': True, 'spacing_after': 6},
        {'text': '对外投资领域', 'size': 12, 'color': COLORS['text_secondary'], 'spacing_after': 2},
        {'text': '行政法规', 'size': 12, 'color': COLORS['text_secondary'], 'spacing_after': 16},
        {'text': '从此告别', 'size': 11, 'color': COLORS['text_muted'], 'spacing_after': 2},
        {'text': '部门规章', 'size': 11, 'color': COLORS['text_muted'], 'spacing_after': 2},
        {'text': '"分头管理"', 'size': 11, 'color': COLORS['text_muted'], 'spacing_after': 2},
        {'text': '时代', 'size': 11, 'color': COLORS['text_muted'], 'spacing_after': 16},
        {'text': '进入统一', 'size': 11, 'color': COLORS['text_secondary'], 'spacing_after': 2},
        {'text': '"综合治理"', 'size': 11, 'color': COLORS['text_secondary'], 'spacing_after': 2},
        {'text': '新阶段', 'size': 11, 'color': COLORS['text_secondary']},
    ]
    add_multiline_text_box(slide, Inches(11.45), Inches(2.8), Inches(0.9), Inches(4), sig_lines)

    # Bottom note
    add_text_box(slide, Inches(1.2), Inches(5.8), Inches(10), Inches(0.4),
                 '※ 此前监管依据：发改委《企业境外投资管理办法》(11号令) + 商务部《境外投资管理办法》(3号令) + 外汇局相关规定，均为部门规章层级',
                 font_size=9, font_color=COLORS['text_muted'])

    return slide


def create_framework_slide(prs, slide_num, total_slides):
    """Slide 4: Core Framework - Five Pillars"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, COLORS['navy_dark'])
    add_header_bar(slide)
    add_footer(slide, slide_num, total_slides)

    add_text_box(slide, Inches(1.2), Inches(0.5), Inches(2), Inches(0.35),
                 '01  法规概览', font_size=12, font_color=COLORS['gold'], bold=True)
    add_text_box(slide, Inches(1.2), Inches(0.85), Inches(8), Inches(0.6),
                 '核心制度框架：五大支柱',
                 font_size=30, font_color=COLORS['white'], bold=True, font_name=FONT_TITLE)
    add_gold_divider(slide, Inches(1.2), Inches(1.5), Inches(1.5))

    # Five pillars as vertical cards
    pillars = [
        ('📋', '适用范围', '企业、其他组织、\n居民个人均纳入\n港澳台参照执行',
         COLORS['navy_mid']),
        ('🏛️', '综合服务', '海外综合服务体系\n金融/保险/法律/\n财税/海关统筹',
         COLORS['navy_mid']),
        ('⚙️', '分类分级管理', '鼓励/限制/禁止\n三类清单管理\n全过程监管',
         COLORS['navy_mid']),
        ('🛡️', '投资保护', '监测预警\n风险评估\n壁垒调查与反制',
         COLORS['navy_mid']),
        ('⚖️', '法律责任', '罚款最高10‰投资额\n资格罚1-3年\n3年禁入期',
         COLORS['navy_mid']),
    ]

    card_w = Inches(2.0)
    start_x = Inches(1.0)
    gap = Inches(0.2)

    for i, (icon, title, desc, bg) in enumerate(pillars):
        x = start_x + i * (card_w + gap)
        y = Inches(2.0)

        # Card
        add_rectangle(slide, x, y, card_w, Inches(4.2), fill_color=bg)

        # Gold top accent on card
        add_rectangle(slide, x + Inches(0.3), y + Inches(0.2), Inches(0.6), Pt(3),
                      fill_color=COLORS['gold'])

        # Icon
        add_text_box(slide, x + Inches(0.15), y + Inches(0.45), Inches(1.6), Inches(0.6),
                     icon, font_size=28, font_color=COLORS['white'])

        # Title
        add_text_box(slide, x + Inches(0.15), y + Inches(1.1), Inches(1.7), Inches(0.4),
                     title, font_size=16, font_color=COLORS['gold'], bold=True,
                     font_name=FONT_TITLE)

        # Description
        add_text_box(slide, x + Inches(0.15), y + Inches(1.65), Inches(1.7), Inches(2.2),
                     desc, font_size=10, font_color=COLORS['text_secondary'],
                     line_spacing=1.6)

    # Bottom highlight bar
    add_rectangle(slide, Inches(1.0), Inches(6.5), Inches(11.2), Pt(1),
                  fill_color=RGBColor(0x30, 0x45, 0x6A))

    add_text_box(slide, Inches(1.2), Inches(6.65), Inches(11), Inches(0.35),
                 '核心主线：贯彻总体国家安全观 → 对接国际高标准经贸规则 → 推进高质量共建"一带一路" → 市场化原则（自主决策、自担风险、自负盈亏）',
                 font_size=10, font_color=COLORS['text_secondary'])

    return slide


def create_scope_slide(prs, slide_num, total_slides):
    """Slide 5: Scope of Application"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, COLORS['navy_dark'])
    add_header_bar(slide)
    add_footer(slide, slide_num, total_slides)

    add_text_box(slide, Inches(1.2), Inches(0.5), Inches(2), Inches(0.35),
                 '01  法规概览', font_size=12, font_color=COLORS['gold'], bold=True)
    add_text_box(slide, Inches(1.2), Inches(0.85), Inches(8), Inches(0.6),
                 '适用范围全面扩展：谁被纳入监管？',
                 font_size=30, font_color=COLORS['white'], bold=True, font_name=FONT_TITLE)
    add_gold_divider(slide, Inches(1.2), Inches(1.5), Inches(1.5))

    # Three columns
    col_data = [
        ('投资主体', [
            '✅ 境内企业（含国企/民企）',
            '✅ 其他组织（基金/合伙等）',
            '🆕 居民个人（首次纳入！）',
            '→ 个人对外投资管理办法另行制定',
        ]),
        ('投资形式', [
            '投入资产、权益',
            '提供融资、担保',
            '直接投资 + 间接投资',
            '含SPV多层架构',
            '境外再投资同样适用',
        ]),
        ('地域范围', [
            '境外（其他国家/地区）',
            '获得所有权/控制权/经营管理权',
            '港澳台投资 → 参照执行',
            '境外金融市场投资同步适用',
        ]),
    ]

    col_w = Inches(3.5)
    for i, (title, items) in enumerate(col_data):
        x = Inches(1.2) + i * (col_w + Inches(0.3))
        y = Inches(2.0)

        # Column header
        header_bg = add_rectangle(slide, x, y, col_w, Inches(0.55),
                                   fill_color=COLORS['gold'])
        add_text_box(slide, x + Inches(0.2), y + Inches(0.08), Inches(3), Inches(0.4),
                     title, font_size=16, font_color=COLORS['navy_dark'], bold=True,
                     font_name=FONT_TITLE, anchor=MSO_ANCHOR.MIDDLE)

        # Items
        for j, item in enumerate(items):
            item_y = y + Inches(0.75) + j * Inches(0.48)
            is_new = '🆕' in item
            item_color = COLORS['gold'] if is_new else COLORS['text_primary']

            add_text_box(slide, x + Inches(0.15), item_y, Inches(3.2), Inches(0.4),
                         item, font_size=12, font_color=item_color,
                         bold=is_new)

    # Bottom highlight box
    highlight = add_rectangle(slide, Inches(1.2), Inches(5.8), Inches(11), Inches(1.0),
                               fill_color=COLORS['navy_mid'])
    add_rectangle(slide, Inches(1.2), Inches(5.8), Pt(3), Inches(1.0),
                  fill_color=COLORS['gold'])

    add_multiline_text_box(slide, Inches(1.5), Inches(5.95), Inches(10.5), Inches(0.7), [
        {'text': '⚠️ 关键变化：居民个人对外投资首次纳入行政法规监管框架', 'size': 13, 'color': COLORS['gold'], 'bold': True, 'spacing_after': 6},
        {'text': '此前个人境外投资主要依赖外汇管理规定，新规明确将由国务院投资主管部门、商务主管部门另行制定居民个人对外投资具体管理办法，预示个人境外投资监管将体系化升级。', 'size': 10, 'color': COLORS['text_secondary']},
    ])

    return slide


def create_classification_slide(prs, slide_num, total_slides):
    """Slide 6: Classification System"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, COLORS['navy_dark'])
    add_header_bar(slide)
    add_footer(slide, slide_num, total_slides)

    add_text_box(slide, Inches(1.2), Inches(0.5), Inches(2), Inches(0.35),
                 '02  核心制度', font_size=12, font_color=COLORS['gold'], bold=True)
    add_text_box(slide, Inches(1.2), Inches(0.85), Inches(8), Inches(0.6),
                 '分类分级监管：鼓励 · 限制 · 禁止',
                 font_size=30, font_color=COLORS['white'], bold=True, font_name=FONT_TITLE)
    add_gold_divider(slide, Inches(1.2), Inches(1.5), Inches(1.5))

    # Three category cards
    categories = [
        ('鼓励类', '✅', COLORS['green_accent'], [
            '"一带一路"沿线投资',
            '高端制造、新能源',
            '基础设施互联互通',
            '能源资源合作开发',
            '有利于技术和标准输出',
        ]),
        ('限制类', '⚠️', COLORS['gold'], [
            '房地产、酒店',
            '影城、娱乐业',
            '体育俱乐部',
            '无具体实业项目的\n股权投资基金/平台',
            '需严格核准 + 穿透审查',
        ]),
        ('禁止类', '🚫', COLORS['red_accent'], [
            '赌博业、色情业',
            '未经批准的军事核心\n技术与产品输出',
            '禁止出口技术/工艺\n的境外投资',
            '危害国家安全的投资',
            '一票否决 · 刑事责任风险',
        ]),
    ]

    card_w = Inches(3.5)
    for i, (title, emoji, color, items) in enumerate(categories):
        x = Inches(1.2) + i * (card_w + Inches(0.3))
        y = Inches(2.0)

        # Card bg
        add_rectangle(slide, x, y, card_w, Inches(4.6), fill_color=COLORS['navy_mid'])

        # Color bar on top
        add_rectangle(slide, x, y, card_w, Pt(4), fill_color=color)

        # Emoji + Title
        add_text_box(slide, x + Inches(0.2), y + Inches(0.25), Inches(3), Inches(0.45),
                     f'{emoji}  {title}', font_size=20, font_color=color, bold=True,
                     font_name=FONT_TITLE)

        # Items
        for j, item in enumerate(items):
            item_y = y + Inches(0.9) + j * Inches(0.62)
            # Bullet point
            add_text_box(slide, x + Inches(0.2), item_y, Inches(0.2), Inches(0.25),
                         '▸', font_size=10, font_color=color)
            add_text_box(slide, x + Inches(0.45), item_y, Inches(2.8), Inches(0.55),
                         item, font_size=11, font_color=COLORS['text_primary'],
                         line_spacing=1.4)

    # Bottom insight
    add_text_box(slide, Inches(1.2), Inches(6.8), Inches(11), Inches(0.35),
                 '💡 核心原则：鼓励类"开绿灯" → 限制类"严审查" → 禁止类"零容忍"  |  具体清单由国务院投资主管、商务主管部门制定并动态调整',
                 font_size=10, font_color=COLORS['text_secondary'])

    return slide


def create_compliance_slide(prs, slide_num, total_slides):
    """Slide 7: Key Compliance Requirements"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, COLORS['navy_dark'])
    add_header_bar(slide)
    add_footer(slide, slide_num, total_slides)

    add_text_box(slide, Inches(1.2), Inches(0.5), Inches(2), Inches(0.35),
                 '02  核心制度', font_size=12, font_color=COLORS['gold'], bold=True)
    add_text_box(slide, Inches(1.2), Inches(0.85), Inches(8), Inches(0.6),
                 '全链条合规要求：从备案到退出',
                 font_size=30, font_color=COLORS['white'], bold=True, font_name=FONT_TITLE)
    add_gold_divider(slide, Inches(1.2), Inches(1.5), Inches(1.5))

    # Horizontal process flow
    steps = [
        ('立项\n准备', '分类自评\n合规清单梳理'),
        ('核准备案', '发改委核准/备案\n商务部备案'),
        ('外汇登记', '外汇局\n跨境资金登记'),
        ('安全审查', '🆕 涉及国家安全\n须通过安全审查'),
        ('投后管理', '信息报告\n重大事项报告'),
        ('退出/转让', '🆕 资产转让\n亦可能触发审查'),
    ]

    step_w = Inches(1.7)
    arrow_w = Inches(0.25)

    for i, (title, desc) in enumerate(steps):
        x = Inches(0.8) + i * (step_w + arrow_w)
        y = Inches(2.2)

        # Step box
        add_rectangle(slide, x, y + Inches(0.7), step_w, Inches(0.7),
                      fill_color=COLORS['navy_mid'])

        # Step number
        add_text_box(slide, x + Inches(0.1), y, Inches(step_w - Inches(0.2)), Inches(0.5),
                     f'0{i+1}', font_size=28, font_color=COLORS['gold'], bold=True,
                     font_name=FONT_TITLE)

        # Arrow between steps
        if i < len(steps) - 1:
            add_text_box(slide, x + step_w, y + Inches(0.75), arrow_w, Inches(0.5),
                         '→', font_size=18, font_color=COLORS['text_muted'],
                         alignment=PP_ALIGN.CENTER)

        # Title in box
        add_text_box(slide, x + Inches(0.08), y + Inches(0.75), step_w - Inches(0.16), Inches(0.35),
                     title, font_size=10, font_color=COLORS['white'], bold=True,
                     alignment=PP_ALIGN.CENTER, line_spacing=1.3)

        # Description below
        add_text_box(slide, x, y + Inches(1.55), step_w, Inches(0.6),
                     desc, font_size=9, font_color=COLORS['text_muted'],
                     alignment=PP_ALIGN.CENTER, line_spacing=1.4)

    # Section 2: Cross-cutting requirements (Article 14)
    add_text_box(slide, Inches(1.2), Inches(3.8), Inches(5), Inches(0.35),
                 '▎第十四条：跨部门合规联动（一揽子合规义务）',
                 font_size=12, font_color=COLORS['gold'], bold=True)

    cross_items = [
        '资金汇兑', '货物/技术进出口', '数据跨境流动', '人员出入境',
        '经营者集中审查', '出口管制', '网络安全监管', '税收征管', '国资监管'
    ]

    item_w = Inches(1.8)
    item_h = Inches(0.35)
    items_per_row = 5

    for i, item in enumerate(cross_items):
        row = i // items_per_row
        col = i % items_per_row
        x = Inches(1.2) + col * (item_w + Inches(0.15))
        y = Inches(4.3) + row * (item_h + Inches(0.12))

        add_rectangle(slide, x, y, item_w, item_h, fill_color=COLORS['navy_mid'])
        add_text_box(slide, x + Inches(0.05), y + Inches(0.02), item_w - Inches(0.1), item_h - Inches(0.04),
                     item, font_size=10, font_color=COLORS['text_secondary'],
                     alignment=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # Bottom highlight
    add_rectangle(slide, Inches(1.2), Inches(5.5), Inches(11), Inches(1.2),
                  fill_color=COLORS['navy_mid'])
    add_rectangle(slide, Inches(1.2), Inches(5.5), Pt(3), Inches(1.2),
                  fill_color=COLORS['gold'])

    add_multiline_text_box(slide, Inches(1.5), Inches(5.65), Inches(10.5), Inches(0.9), [
        {'text': '🔑 实操要点', 'size': 12, 'color': COLORS['gold'], 'bold': True, 'spacing_after': 8},
        {'text': '• 过去企业"先出去再说"、"先投再补手续"的做法将面临严重法律后果', 'size': 10, 'color': COLORS['text_primary'], 'spacing_after': 4},
        {'text': '• 跨境并购需在交易结构设计阶段即嵌入全链条合规审查节点', 'size': 10, 'color': COLORS['text_primary'], 'spacing_after': 4},
        {'text': '• 建议建立"一项目一合规清单"制度，覆盖 ODI核准备案 → 外汇 → 出口管制 → 数据出境 → 国安审查全流程', 'size': 10, 'color': COLORS['text_primary']},
    ])

    return slide


def create_tech_redline_slide(prs, slide_num, total_slides):
    """Slide 8: Technology & Data Security Red Lines"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, COLORS['navy_dark'])
    add_header_bar(slide)
    add_footer(slide, slide_num, total_slides)

    # Red accent theme for this slide
    add_rectangle(slide, Inches(0), Inches(0), SLIDE_W, Pt(4),
                  fill_color=COLORS['red_accent'])

    add_text_box(slide, Inches(1.2), Inches(0.5), Inches(2), Inches(0.35),
                 '02  合规红线', font_size=12, font_color=COLORS['red_accent'], bold=True)
    add_text_box(slide, Inches(1.2), Inches(0.85), Inches(10), Inches(0.6),
                 '⚠️ 技术与数据安全：不可逾越的合规红线',
                 font_size=30, font_color=COLORS['white'], bold=True, font_name=FONT_TITLE)
    add_text_box(slide, Inches(1.2), Inches(1.4), Inches(10), Inches(0.35),
                 '第十三条 —— 对AI、半导体、先进制造等高科技企业影响最大的条款',
                 font_size=12, font_color=COLORS['text_muted'])

    # Three red-line columns
    red_lines = [
        ('禁止出口/使用\n受管制物项', [
            '国家禁止或限制出口的\n货物、技术、服务',
            '相关数据一并纳入管控',
            '含模型参数、算法、\n源代码、训练数据等',
        ]),
        ('禁止变相转移\n受管制技术', [
            '跨境派遣技术人员 ❌',
            '技术指导/培训 ❌',
            '不得以任何形式规避\n出口管制规定',
        ]),
        ('境外团队访问\n境内系统受限', [
            '境外访问境内技术系统',
            '模型参数远程调用',
            '算力跨境部署',
            '均可能触发合规风险',
        ]),
    ]

    col_w = Inches(3.5)
    for i, (title, items) in enumerate(red_lines):
        x = Inches(1.2) + i * (col_w + Inches(0.3))
        y = Inches(2.1)

        # Card with red left border
        add_rectangle(slide, x, y, col_w, Inches(3.8), fill_color=COLORS['navy_mid'])
        add_rectangle(slide, x, y, Pt(4), Inches(3.8), fill_color=COLORS['red_accent'])

        # Title
        add_text_box(slide, x + Inches(0.25), y + Inches(0.25), Inches(3), Inches(0.7),
                     title, font_size=14, font_color=COLORS['white'], bold=True,
                     font_name=FONT_TITLE, line_spacing=1.3)

        # Separator
        add_rectangle(slide, x + Inches(0.25), y + Inches(1.1), Inches(1.5), Pt(1),
                      fill_color=COLORS['red_accent'])

        # Items
        for j, item in enumerate(items):
            item_y = y + Inches(1.35) + j * Inches(0.55)
            add_text_box(slide, x + Inches(0.25), item_y, Inches(3), Inches(0.5),
                         f'• {item}', font_size=11, font_color=COLORS['text_primary'],
                         line_spacing=1.3)

    # Bottom warning bar
    add_rectangle(slide, Inches(1.2), Inches(6.2), Inches(11), Inches(0.8),
                  fill_color=RGBColor(0x3D, 0x15, 0x12))
    add_rectangle(slide, Inches(1.2), Inches(6.2), Pt(3), Inches(0.8),
                  fill_color=COLORS['red_accent'])

    add_multiline_text_box(slide, Inches(1.5), Inches(6.3), Inches(10.5), Inches(0.6), [
        {'text': '🚨 高危场景识别：', 'size': 12, 'color': COLORS['red_accent'], 'bold': True, 'spacing_after': 4},
        {'text': '境外并购涉及技术引进/输出 → 境外研发中心设立 → 技术人员跨境派遣 → 境内算法/模型境外调用 → 跨境数据共享 —— 均须事前完成出口管制 + 数据出境安全评估', 'size': 10, 'color': COLORS['text_primary']},
    ])

    return slide


def create_security_review_slide(prs, slide_num, total_slides):
    """Slide 9: National Security Review System"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, COLORS['navy_dark'])
    add_header_bar(slide)
    add_footer(slide, slide_num, total_slides)

    add_text_box(slide, Inches(1.2), Inches(0.5), Inches(2), Inches(0.35),
                 '02  核心制度', font_size=12, font_color=COLORS['gold'], bold=True)
    add_text_box(slide, Inches(1.2), Inches(0.85), Inches(10), Inches(0.6),
                 '境外投资安全审查制度：中国版"Reverse CFIUS"',
                 font_size=30, font_color=COLORS['white'], bold=True, font_name=FONT_TITLE)
    add_gold_divider(slide, Inches(1.2), Inches(1.5), Inches(2))

    # Left: Key features
    add_text_box(slide, Inches(1.2), Inches(2.0), Inches(5), Inches(0.35),
                 '▎第十五条核心要素', font_size=14, font_color=COLORS['gold'], bold=True)

    features = [
        ('覆盖全面', '不仅审查投资行为本身，相关资产、权益的\n转让、处分同样纳入审查范围'),
        ('全生命周期', '从投资进入到运营再到退出，全周期覆盖\n—— 退出≠自由，出售亦需审查'),
        ('无上限', '审查范围及申报标准有待配套规则明确，\n但原则性条款已赋予广泛裁量空间'),
        ('一票否决', '安全审查具有"一票否决"效力，\n不通过则项目不可推进'),
    ]

    for i, (title, desc) in enumerate(features):
        y = Inches(2.55) + i * Inches(1.05)

        # Feature card
        add_rectangle(slide, Inches(1.2), y, Inches(5.5), Inches(0.9),
                      fill_color=COLORS['navy_mid'])
        add_rectangle(slide, Inches(1.2), y, Pt(3), Inches(0.9),
                      fill_color=COLORS['gold'])

        add_text_box(slide, Inches(1.45), y + Inches(0.08), Inches(1.5), Inches(0.3),
                     title, font_size=13, font_color=COLORS['gold'], bold=True)
        add_text_box(slide, Inches(1.45), y + Inches(0.38), Inches(5), Inches(0.45),
                     desc, font_size=10, font_color=COLORS['text_secondary'],
                     line_spacing=1.3)

    # Right: Impact assessment
    add_rectangle(slide, Inches(7.2), Inches(2.0), Inches(5.2), Inches(4.5),
                  fill_color=COLORS['navy_mid'])
    add_rectangle(slide, Inches(7.2), Inches(2.0), Pt(4), Inches(4.5),
                  fill_color=COLORS['gold'])

    impact_lines = [
        {'text': '对跨境并购的直接影响', 'size': 14, 'color': COLORS['gold'], 'bold': True, 'spacing_after': 16},
        {'text': '⏱️ 交易时间表延长', 'size': 12, 'color': COLORS['white'], 'bold': True, 'spacing_after': 4},
        {'text': '现行ODI备案/核准 3-6个月', 'size': 11, 'color': COLORS['text_secondary'], 'spacing_after': 2},
        {'text': '+ 安全审查 → 可能延至 6-12个月', 'size': 11, 'color': COLORS['red_accent'], 'spacing_after': 12},
        {'text': '🎯 敏感领域门槛提高', 'size': 12, 'color': COLORS['white'], 'bold': True, 'spacing_after': 4},
        {'text': '关键基础设施、战略矿产资源、', 'size': 11, 'color': COLORS['text_secondary'], 'spacing_after': 1},
        {'text': '前沿核心技术、敏感国别/地区', 'size': 11, 'color': COLORS['text_secondary'], 'spacing_after': 12},
        {'text': '📋 交易文件需新增', 'size': 12, 'color': COLORS['white'], 'bold': True, 'spacing_after': 4},
        {'text': '安全审查通过作为交割先决条件', 'size': 11, 'color': COLORS['text_secondary'], 'spacing_after': 2},
        {'text': '分手费/反向分手费条款需重设', 'size': 11, 'color': COLORS['text_secondary'], 'spacing_after': 2},
        {'text': '长停止（long-stop date）需预留', 'size': 11, 'color': COLORS['text_secondary']},
    ]
    add_multiline_text_box(slide, Inches(7.5), Inches(2.2), Inches(4.7), Inches(4.2), impact_lines)

    return slide


def create_protection_slide(prs, slide_num, total_slides):
    """Slide 10: Investment Protection & Countermeasures"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, COLORS['navy_dark'])
    add_header_bar(slide)
    add_footer(slide, slide_num, total_slides)

    add_text_box(slide, Inches(1.2), Inches(0.5), Inches(2), Inches(0.35),
                 '02  核心制度', font_size=12, font_color=COLORS['gold'], bold=True)
    add_text_box(slide, Inches(1.2), Inches(0.85), Inches(10), Inches(0.6),
                 '投资保护与反制机制：企业出海"安全网"',
                 font_size=30, font_color=COLORS['white'], bold=True, font_name=FONT_TITLE)
    add_gold_divider(slide, Inches(1.2), Inches(1.5), Inches(2))

    # Two main columns
    # Left: Protection mechanisms
    add_text_box(slide, Inches(1.2), Inches(2.0), Inches(5), Inches(0.35),
                 '🛡️ 保护机制', font_size=16, font_color=COLORS['green_accent'], bold=True)

    protections = [
        ('监测预警与风险评估', '及时发布国家安全状况，\n提示投资风险信息'),
        ('领事保护', '为境外中国公民和员工\n提供领事保护，重大突发事件\n时采取避险安排'),
        ('多元化纠纷解决', '鼓励协商、调解、仲裁等\n方式解决投资争议'),
        ('海外综合服务体系', '统筹外事、法律、财税、\n金融、海关等资源'),
    ]

    for i, (title, desc) in enumerate(protections):
        y = Inches(2.5) + i * Inches(1.05)
        add_rectangle(slide, Inches(1.2), y, Inches(5.3), Inches(0.9),
                      fill_color=COLORS['navy_mid'])
        add_rectangle(slide, Inches(1.2), y, Pt(3), Inches(0.9),
                      fill_color=COLORS['green_accent'])
        add_text_box(slide, Inches(1.45), y + Inches(0.1), Inches(2.5), Inches(0.3),
                     title, font_size=12, font_color=COLORS['white'], bold=True)
        add_text_box(slide, Inches(1.45), y + Inches(0.42), Inches(4.8), Inches(0.42),
                     desc, font_size=10, font_color=COLORS['text_secondary'],
                     line_spacing=1.3)

    # Right: Countermeasure mechanisms
    add_text_box(slide, Inches(7.0), Inches(2.0), Inches(5), Inches(0.35),
                 '⚔️ 反制工具箱', font_size=16, font_color=COLORS['red_accent'], bold=True)

    countermeasures = [
        ('投资壁垒调查（第23条）', '遭遇投资壁垒时，商务主管部门\n可组织调查并采取反制措施'),
        ('反制清单（第24条）', '对采取歧视性限制措施的国家/地区，\n可依据《反外国制裁法》将相关\n主体列入反制清单'),
        ('反"长臂管辖"（第25条）', '对外国组织/个人危害中国利益、\n中断正常交易、采取歧视性措施的，\n可限制其进出口、在华投资、\n交易合作、入境等'),
        ('政策性保险支持', '鼓励政策性保险机构提供\n海外投资保险等服务'),
    ]

    for i, (title, desc) in enumerate(countermeasures):
        y = Inches(2.5) + i * Inches(1.05)
        add_rectangle(slide, Inches(7.0), y, Inches(5.3), Inches(0.9),
                      fill_color=COLORS['navy_mid'])
        add_rectangle(slide, Inches(7.0), y, Pt(3), Inches(0.9),
                      fill_color=COLORS['red_accent'])
        add_text_box(slide, Inches(7.25), y + Inches(0.1), Inches(4.5), Inches(0.3),
                     title, font_size=12, font_color=COLORS['white'], bold=True)
        add_text_box(slide, Inches(7.25), y + Inches(0.42), Inches(4.8), Inches(0.42),
                     desc, font_size=10, font_color=COLORS['text_secondary'],
                     line_spacing=1.3)

    return slide


def create_penalties_slide(prs, slide_num, total_slides):
    """Slide 11: Penalties & Enforcement"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, COLORS['navy_dark'])
    add_header_bar(slide)
    add_footer(slide, slide_num, total_slides)

    # Red accent for penalties
    add_rectangle(slide, Inches(0), Inches(0), SLIDE_W, Pt(4),
                  fill_color=COLORS['red_accent'])

    add_text_box(slide, Inches(1.2), Inches(0.5), Inches(2), Inches(0.35),
                 '03  法律责任', font_size=12, font_color=COLORS['red_accent'], bold=True)
    add_text_box(slide, Inches(1.2), Inches(0.85), Inches(8), Inches(0.6),
                 '违规成本全面升级：处罚力度前所未有',
                 font_size=30, font_color=COLORS['white'], bold=True, font_name=FONT_TITLE)
    add_text_box(slide, Inches(1.2), Inches(1.4), Inches(10), Inches(0.3),
                 '第27-31条  |  罚款与投资规模挂钩 + "资格罚" + 禁入期',
                 font_size=12, font_color=COLORS['text_muted'])

    # Penalty comparison table
    penalties = [
        ('投资禁止类项目', '责令停止 · 限期处分股份/资产\n没收违法所得', '投资额 5‰-10‰\n（拒不执行）', '个人 5万-10万'),
        ('未履行核准备案', '责令改正 · 没收违法所得', '投资额 1‰-5‰\n拒改加罚至 5‰-10‰', '个人 2万-5万'),
        ('欺骗/贿赂获备案', '撤销核准备案文件\n没收违法所得', '投资额 1‰-5‰\n已投加罚至 5‰-10‰', '个人 2万-5万'),
        ('不配合安全审查', '责令改正 · 没收违法所得\n危害国安→禁业1-3年', '并处罚款', '个人罚款'),
    ]

    # Table header
    headers = ['违法行为', '行政措施', '对单位罚款', '对个人罚款']
    col_widths = [Inches(2.6), Inches(3.2), Inches(3.0), Inches(2.5)]
    header_x = [Inches(1.2)]
    for w in col_widths[:-1]:
        header_x.append(header_x[-1] + w)

    y_start = Inches(2.0)

    # Header row
    for j, header in enumerate(headers):
        x = header_x[j]
        add_rectangle(slide, x, y_start, col_widths[j], Inches(0.45),
                      fill_color=COLORS['red_accent'])
        add_text_box(slide, x + Inches(0.1), y_start + Inches(0.05),
                     col_widths[j] - Inches(0.2), Inches(0.35),
                     header, font_size=11, font_color=COLORS['white'], bold=True,
                     anchor=MSO_ANCHOR.MIDDLE, alignment=PP_ALIGN.CENTER)

    # Data rows
    for i, (violation, measures, corp_penalty, personal) in enumerate(penalties):
        y = y_start + Inches(0.5) + i * Inches(1.05)
        bg_color = COLORS['navy_mid'] if i % 2 == 0 else COLORS['dark_bg']

        row_data = [violation, measures, corp_penalty, personal]
        for j, text in enumerate(row_data):
            x = header_x[j]
            add_rectangle(slide, x, y, col_widths[j], Inches(1.0),
                          fill_color=bg_color)
            tc = COLORS['red_accent'] if j == 0 else COLORS['text_primary']
            tf_size = 11 if j == 0 else 10
            add_text_box(slide, x + Inches(0.12), y + Inches(0.08),
                         col_widths[j] - Inches(0.24), Inches(0.84),
                         text, font_size=tf_size, font_color=tc,
                         line_spacing=1.3, anchor=MSO_ANCHOR.TOP)

    # Bottom warning
    add_rectangle(slide, Inches(1.2), Inches(6.5), Inches(11), Inches(0.6),
                  fill_color=RGBColor(0x3D, 0x15, 0x12))
    add_rectangle(slide, Inches(1.2), Inches(6.5), Pt(3), Inches(0.6),
                  fill_color=COLORS['red_accent'])
    add_text_box(slide, Inches(1.5), Inches(6.55), Inches(10.5), Inches(0.5),
                 '⚠️ 附加处罚：处罚生效后 3年内不受理核准备案申请，或禁止 1-3年 从事对外投资活动 —— "资格罚"比罚款更具杀伤力',
                 font_size=11, font_color=COLORS['red_accent'], bold=True,
                 anchor=MSO_ANCHOR.MIDDLE)

    return slide


def create_impact1_slide(prs, slide_num, total_slides):
    """Slide 12: Impact on Cross-Border M&A (1)"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, COLORS['navy_dark'])
    add_header_bar(slide)
    add_footer(slide, slide_num, total_slides)

    add_text_box(slide, Inches(1.2), Inches(0.5), Inches(2), Inches(0.35),
                 '04  影响分析', font_size=12, font_color=COLORS['gold'], bold=True)
    add_text_box(slide, Inches(1.2), Inches(0.85), Inches(10), Inches(0.6),
                 '对中资企业跨境并购的五大核心影响',
                 font_size=30, font_color=COLORS['white'], bold=True, font_name=FONT_TITLE)
    add_gold_divider(slide, Inches(1.2), Inches(1.5), Inches(2))

    # Five impact cards - 2 rows
    impacts = [
        ('⏱️', '交易周期显著延长', '安全审查叠加现有ODI程序，\n大型并购项目周期可能从\n3-6个月延至6-12个月，\n竞标项目中时间表劣势明显', COLORS['red_accent']),
        ('🔬', '科技领域门槛提高', '半导体、AI、生物医药、\n先进材料等敏感行业并购\n面临更严格安全审查和\n技术出口管制双重约束', COLORS['red_accent']),
        ('💰', '合规成本大幅上升', '专业服务机构费用增加、\n前期准备工作增多、\n中小企业出海合规负担\n显著加重', COLORS['red_accent']),
        ('📋', '交易文件需重构', '安全审查通过作为CP、\n分手费/反向分手费条款、\n长停止日期等均需重设，\n交易保护机制复杂化', COLORS['gold']),
        ('🔄', '退出安排受约束', '境外资产出售、股权转让\n同样可能触发安全审查，\n"投得出"也要"退得合规"，\n全生命周期管理成刚需', COLORS['gold']),
    ]

    card_w = Inches(3.45)
    card_h = Inches(2.1)

    for i, (icon, title, desc, accent) in enumerate(impacts):
        row = i // 3
        col = i % 3
        x = Inches(1.2) + col * (card_w + Inches(0.25))
        y = Inches(2.0) + row * (card_h + Inches(0.25))

        # Card
        add_rectangle(slide, x, y, card_w, card_h, fill_color=COLORS['navy_mid'])
        add_rectangle(slide, x, y, card_w, Pt(3), fill_color=accent)

        # Icon
        add_text_box(slide, x + Inches(0.15), y + Inches(0.15), Inches(0.5), Inches(0.5),
                     icon, font_size=22, font_color=COLORS['white'])

        # Title
        add_text_box(slide, x + Inches(0.15), y + Inches(0.7), Inches(3.1), Inches(0.35),
                     title, font_size=14, font_color=accent, bold=True, font_name=FONT_TITLE)

        # Description
        add_text_box(slide, x + Inches(0.15), y + Inches(1.1), Inches(3.1), Inches(0.85),
                     desc, font_size=10, font_color=COLORS['text_secondary'],
                     line_spacing=1.4)

    return slide


def create_impact2_slide(prs, slide_num, total_slides):
    """Slide 13: Impact Analysis (2) - Industry & Structural"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, COLORS['navy_dark'])
    add_header_bar(slide)
    add_footer(slide, slide_num, total_slides)

    add_text_box(slide, Inches(1.2), Inches(0.5), Inches(2), Inches(0.35),
                 '04  影响分析', font_size=12, font_color=COLORS['gold'], bold=True)
    add_text_box(slide, Inches(1.2), Inches(0.85), Inches(10), Inches(0.6),
                 '行业分化与结构影响：利好与挑战并存',
                 font_size=30, font_color=COLORS['white'], bold=True, font_name=FONT_TITLE)
    add_gold_divider(slide, Inches(1.2), Inches(1.5), Inches(2))

    # Left: Positive impacts
    add_rectangle(slide, Inches(1.2), Inches(2.0), Inches(5.5), Inches(4.8),
                  fill_color=COLORS['navy_mid'])
    add_rectangle(slide, Inches(1.2), Inches(2.0), Pt(4), Inches(4.8),
                  fill_color=COLORS['green_accent'])

    positive_lines = [
        {'text': '✅  利好方向', 'size': 16, 'color': COLORS['green_accent'], 'bold': True, 'spacing_after': 16},
        {'text': '1. "一带一路"沿线并购', 'size': 12, 'color': COLORS['white'], 'bold': True, 'spacing_after': 4},
        {'text': '政策明确支持，融资和保险保障到位，\n是最大受益方向', 'size': 10, 'color': COLORS['text_secondary'], 'spacing_after': 14},
        {'text': '2. 高端制造与能源资源', 'size': 12, 'color': COLORS['white'], 'bold': True, 'spacing_after': 4},
        {'text': '新能源、先进制造、战略矿产等\n符合国家战略方向，审批优先级高', 'size': 10, 'color': COLORS['text_secondary'], 'spacing_after': 14},
        {'text': '3. 合规能力强的龙头企业', 'size': 12, 'color': COLORS['white'], 'bold': True, 'spacing_after': 4},
        {'text': '规则清晰后制度不确定性降低，\n长期利好合规体系完善的大型企业', 'size': 10, 'color': COLORS['text_secondary'], 'spacing_after': 14},
        {'text': '4. 海外维权制度化', 'size': 12, 'color': COLORS['white'], 'bold': True, 'spacing_after': 4},
        {'text': '遭遇不公正待遇时有正式制度通道\n寻求政府支持，降低政治风险', 'size': 10, 'color': COLORS['text_secondary']},
    ]
    add_multiline_text_box(slide, Inches(1.5), Inches(2.3), Inches(5), Inches(4.3), positive_lines)

    # Right: Challenges
    add_rectangle(slide, Inches(7.0), Inches(2.0), Inches(5.5), Inches(4.8),
                  fill_color=COLORS['navy_mid'])
    add_rectangle(slide, Inches(7.0), Inches(2.0), Pt(4), Inches(4.8),
                  fill_color=COLORS['red_accent'])

    challenge_lines = [
        {'text': '⚠️  主要挑战', 'size': 16, 'color': COLORS['red_accent'], 'bold': True, 'spacing_after': 16},
        {'text': '1. 竞标项目竞争力下降', 'size': 12, 'color': COLORS['white'], 'bold': True, 'spacing_after': 4},
        {'text': '审批周期长于其他竞标方，\n在时间敏感的拍卖/竞标中处于劣势', 'size': 10, 'color': COLORS['text_secondary'], 'spacing_after': 14},
        {'text': '2. 科技敏感交易受阻', 'size': 12, 'color': COLORS['white'], 'bold': True, 'spacing_after': 4},
        {'text': '涉及半导体、AI、量子计算等前沿科技\n的交易可能面临更严格审查甚至否决', 'size': 10, 'color': COLORS['text_secondary'], 'spacing_after': 14},
        {'text': '3. 中小企业出海难度加大', 'size': 12, 'color': COLORS['white'], 'bold': True, 'spacing_after': 4},
        {'text': '合规成本上升、专业服务费用增加，\n中小企业跨境并购门槛显著提高', 'size': 10, 'color': COLORS['text_secondary'], 'spacing_after': 14},
        {'text': '4. 灰色操作空间压缩', 'size': 12, 'color': COLORS['white'], 'bold': True, 'spacing_after': 4},
        {'text': '假并购真转移资产、假投资真利益输送\n等行为面临极高的法律风险', 'size': 10, 'color': COLORS['text_secondary']},
    ]
    add_multiline_text_box(slide, Inches(7.3), Inches(2.3), Inches(5), Inches(4.3), challenge_lines)

    return slide


def create_recommendations_slide(prs, slide_num, total_slides):
    """Slide 14: Strategic Recommendations"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, COLORS['navy_dark'])
    add_header_bar(slide)
    add_footer(slide, slide_num, total_slides)

    add_text_box(slide, Inches(1.2), Inches(0.5), Inches(2), Inches(0.35),
                 '05  应对策略', font_size=12, font_color=COLORS['gold'], bold=True)
    add_text_box(slide, Inches(1.2), Inches(0.85), Inches(10), Inches(0.6),
                 '企业应对策略：构建合规竞争力',
                 font_size=30, font_color=COLORS['white'], bold=True, font_name=FONT_TITLE)
    add_gold_divider(slide, Inches(1.2), Inches(1.5), Inches(2))

    # Five strategic recommendations
    recommendations = [
        ('01', '建立全链条\n合规清单', '涵盖ODI核准备案、外汇登记、出口管制、\n数据出境安全评估、国安审查、反垄断\n等全节点，做到"一项目一清单"',
         COLORS['gold']),
        ('02', '提前嵌入\n合规审查', '在交易结构设计阶段即启动合规预判，\n将安全审查通过设为交割先决条件，\n预留充足的长停止日期',
         COLORS['gold']),
        ('03', '技术/数据\n专项合规', '对涉及技术出境、数据跨境的并购，\n事前完成出口管制分类和\n数据出境安全评估，不得"先斩后奏"',
         COLORS['gold']),
        ('04', '完善投后\n管理体系', '建立境外企业合规经营、内部控制、\n安全生产、突发事件处置制度，\n资产转让/退出亦须合规审查',
         COLORS['gold']),
        ('05', '善用政策\n支持工具', '充分利用海外综合服务体系、\n政策性保险、投资壁垒调查等\n制度工具，降低出海风险',
         COLORS['gold']),
    ]

    for i, (num, title, desc, color) in enumerate(recommendations):
        y = Inches(2.0) + i * Inches(1.05)

        # Card
        add_rectangle(slide, Inches(1.2), y, Inches(11.0), Inches(0.92),
                      fill_color=COLORS['navy_mid'])
        add_rectangle(slide, Inches(1.2), y, Pt(3), Inches(0.92),
                      fill_color=color)

        # Number
        add_text_box(slide, Inches(1.45), y + Inches(0.15), Inches(0.45), Inches(0.4),
                     num, font_size=22, font_color=color, bold=True,
                     font_name=FONT_TITLE, anchor=MSO_ANCHOR.MIDDLE)

        # Title
        add_text_box(slide, Inches(2.1), y + Inches(0.08), Inches(1.6), Inches(0.6),
                     title, font_size=14, font_color=COLORS['white'], bold=True,
                     font_name=FONT_TITLE, line_spacing=1.2)

        # Description
        add_text_box(slide, Inches(3.8), y + Inches(0.1), Inches(8.2), Inches(0.7),
                     desc, font_size=10, font_color=COLORS['text_secondary'],
                     line_spacing=1.4, anchor=MSO_ANCHOR.MIDDLE)

    return slide


def create_conclusion_slide(prs, slide_num, total_slides):
    """Slide 15: Conclusion"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, COLORS['dark_bg'])

    # Gold top bar
    add_rectangle(slide, Inches(0), Inches(0), SLIDE_W, Pt(6), fill_color=COLORS['gold'])

    # Main message
    add_text_box(slide, Inches(1.5), Inches(1.5), Inches(10.5), Inches(1.0),
                 '从"资本驱动"到"制度能力驱动"',
                 font_size=40, font_color=COLORS['gold'], bold=True, font_name=FONT_TITLE)

    add_text_box(slide, Inches(1.5), Inches(2.4), Inches(10.5), Inches(0.6),
                 '中国对外投资进入"高质量发展"新阶段',
                 font_size=22, font_color=COLORS['white'], font_name=FONT_TITLE)

    # Gold divider
    add_gold_divider(slide, Inches(1.5), Inches(3.2), Inches(3))

    # Three key takeaways
    takeaways = [
        ('大门没有关闭', '继续支持市场化对外投资，\n"一带一路"和战略新兴产业\n仍是政策鼓励方向'),
        ('合规是通行证', '合规能力成为跨境并购的\n核心竞争力，"先出去再说"\n时代终结'),
        ('制度工具升级', '政府为企业海外维权提供\n法律后盾，投资壁垒调查\n与反制机制正式入法'),
    ]

    for i, (title, desc) in enumerate(takeaways):
        x = Inches(1.5) + i * Inches(3.8)
        y = Inches(3.8)

        # Card
        add_rectangle(slide, x, y, Inches(3.3), Inches(2.2),
                      fill_color=COLORS['navy_mid'])
        add_rectangle(slide, x, y, Inches(3.3), Pt(3), fill_color=COLORS['gold'])

        # Number
        add_text_box(slide, x + Inches(0.2), y + Inches(0.2), Inches(0.5), Inches(0.5),
                     f'0{i+1}', font_size=32, font_color=COLORS['gold'], bold=True,
                     font_name=FONT_TITLE)

        # Title
        add_text_box(slide, x + Inches(0.2), y + Inches(0.85), Inches(2.9), Inches(0.4),
                     title, font_size=18, font_color=COLORS['white'], bold=True,
                     font_name=FONT_TITLE)

        # Description
        add_text_box(slide, x + Inches(0.2), y + Inches(1.35), Inches(2.9), Inches(0.7),
                     desc, font_size=11, font_color=COLORS['text_secondary'],
                     line_spacing=1.4)

    # Bottom
    add_rectangle(slide, Inches(1.5), Inches(6.5), Inches(10.3), Pt(1),
                  fill_color=RGBColor(0x30, 0x45, 0x6A))
    add_text_box(slide, Inches(1.5), Inches(6.65), Inches(10.3), Inches(0.4),
                 '2026年7月1日正式施行  |  留给企业准备的时间已不足一个月  |  建议立即启动合规差距分析',
                 font_size=11, font_color=COLORS['text_muted'], alignment=PP_ALIGN.CENTER)

    add_footer(slide, slide_num, total_slides)
    return slide


def create_end_slide(prs, total_slides):
    """Final slide: Thank you"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, COLORS['dark_bg'])

    add_rectangle(slide, Inches(0), Inches(0), SLIDE_W, Pt(6), fill_color=COLORS['gold'])

    add_text_box(slide, Inches(0), Inches(2.2), SLIDE_W, Inches(1.0),
                 '感谢聆听', font_size=52, font_color=COLORS['white'], bold=True,
                 font_name=FONT_TITLE, alignment=PP_ALIGN.CENTER)

    add_gold_divider(slide, Inches(5.4), Inches(3.2), Inches(2.5))

    add_text_box(slide, Inches(0), Inches(3.6), SLIDE_W, Inches(0.5),
                 '《国务院关于对外投资的规定》新规解读与跨境并购影响分析',
                 font_size=16, font_color=COLORS['text_secondary'],
                 alignment=PP_ALIGN.CENTER)

    add_text_box(slide, Inches(0), Inches(4.3), SLIDE_W, Inches(0.4),
                 '国务院令第837号  |  2026年7月1日正式实施',
                 font_size=13, font_color=COLORS['text_muted'],
                 alignment=PP_ALIGN.CENTER)

    # Sources
    add_text_box(slide, Inches(0), Inches(5.8), SLIDE_W, Inches(0.4),
                 '资料来源：中国政府网、新华社、司法部/发改委/商务部答记者问、汉坤/锦天城/安理等律师事务所解读',
                 font_size=9, font_color=COLORS['text_muted'], alignment=PP_ALIGN.CENTER)

    add_footer(slide, total_slides, total_slides)
    return slide


# ============================================================
# MAIN - Build Presentation
# ============================================================

def main():
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    TOTAL_SLIDES = 16

    # Build all slides
    print("Creating title slide...")
    create_title_slide(prs)

    print("Creating agenda...")
    create_agenda_slide(prs, TOTAL_SLIDES)

    # Section 1: Overview
    print("Creating Section 1: Overview...")
    create_section_header(3, TOTAL_SLIDES, 1,
                          'REGULATORY OVERVIEW',
                          '法规概览与立法背景', prs)
    create_overview_slide(prs, 4, TOTAL_SLIDES)
    create_framework_slide(prs, 5, TOTAL_SLIDES)
    create_scope_slide(prs, 6, TOTAL_SLIDES)

    # Section 2: Core Systems
    print("Creating Section 2: Core Systems...")
    create_section_header(7, TOTAL_SLIDES, 2,
                          'CORE REGULATORY FRAMEWORK',
                          '核心监管制度与合规红线', prs)
    create_classification_slide(prs, 8, TOTAL_SLIDES)
    create_compliance_slide(prs, 9, TOTAL_SLIDES)
    create_tech_redline_slide(prs, 10, TOTAL_SLIDES)
    create_security_review_slide(prs, 11, TOTAL_SLIDES)
    create_protection_slide(prs, 12, TOTAL_SLIDES)

    # Section 3: Penalties
    print("Creating Section 3: Penalties...")
    create_penalties_slide(prs, 13, TOTAL_SLIDES)

    # Section 4: Impact Analysis
    print("Creating Section 4: Impact Analysis...")
    create_impact1_slide(prs, 14, TOTAL_SLIDES)
    create_impact2_slide(prs, 15, TOTAL_SLIDES)

    # Section 5: Recommendations & Conclusion
    print("Creating Section 5: Recommendations & Conclusion...")
    create_recommendations_slide(prs, 16, TOTAL_SLIDES)
    create_conclusion_slide(prs, 17, TOTAL_SLIDES)

    # End slide (not counted in TOTAL_SLIDES display)
    print("Creating end slide...")
    create_end_slide(prs, 18)

    # Save
    output_path = '/Users/oran/Documents/cc/对外投资新规解读_汇报材料.pptx'
    prs.save(output_path)
    print(f"\n✅ Presentation saved to: {output_path}")
    print(f"   Total slides: 18 (designed for ~10-minute delivery)")
    print(f"   Format: 16:9 widescreen")
    print(f"   Design: Financial Elite (Navy + Gold)")

if __name__ == '__main__':
    main()
