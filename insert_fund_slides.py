#!/usr/bin/env python3
"""
将智兆二期 & AI一期深度分析页面插入到原始建议书PPT中
- 智兆二期详情（5页）插入在原第14页之后
- AI一期详情（5页）插入在原第15页之后
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu, Cm
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from lxml import etree
import openpyxl
import copy
import io

# =====================================================================
# 0. DATA LOADING (same as before)
# =====================================================================
wb = openpyxl.load_workbook('/Users/oran/Desktop/临港报告/基金业绩情况3.31（补充已退出项目业绩）.xlsx', data_only=True)
ws = wb['附表2 管理机构累计投资项目的业绩情况表 ']

projects = []
for row in ws.iter_rows(min_row=38, values_only=True):
    if row[0] is None or not isinstance(row[0], (int, float)):
        continue
    proj = {
        'name': str(row[1]).strip() if row[1] else '',
        'location': str(row[2]).strip() if row[2] else '',
        'fund': str(row[3]).strip() if row[3] else '',
        'industry': str(row[4]).strip() if row[4] else '',
        'invest_date': str(row[5]).strip() if row[5] else '',
        'round': str(row[6]).strip() if row[6] else '',
        'lead_follow': str(row[7]).strip() if row[7] else '',
        'currency': str(row[8]).strip() if row[8] else '',
        'invest_amt': float(row[9]) if row[9] else 0,
        'stake': str(row[10]) if row[10] else '',
        'current_round': str(row[11]).strip() if row[11] else '',
        'latest_val': float(row[12]) if row[12] else 0,
        'val_date': str(row[13]).strip() if row[13] else '',
        'val_method': str(row[14]).strip() if row[14] else '',
        'exit_status': str(row[15]).strip() if row[15] else '',
        'exit_date': str(row[16]).strip() if row[16] else '',
        'exit_method': str(row[17]).strip() if row[17] else '',
        'recovered': float(row[18]) if row[18] else 0,
        'total_val': float(row[19]) if row[19] else 0,
        'DPI': float(row[20]) if row[20] else 0,
        'MoC': float(row[21]) if row[21] else 0,
        'gross_IRR': float(row[22]) if row[22] else 0,
        'impair_reason': str(row[23]).strip() if row[23] and len(str(row[23]).strip())>0 else '',
        'note': str(row[24]).strip() if row[24] and len(str(row[24]).strip())>0 else '',
    }
    projects.append(proj)

# Update with complete exit data
ws3 = wb['已完全减持项目数据更新']
for row in ws3.iter_rows(min_row=100, values_only=True):
    if row[0] is None or not isinstance(row[0], (int, float)):
        continue
    name = str(row[1]).strip() if row[1] else ''
    new_recovery = float(row[18]) if row[18] else 0
    new_moic = float(row[20]) if row[20] else 0
    for p in projects:
        if p['name'] == name:
            p['recovered'] = new_recovery
            p['MoC'] = new_moic
            p['exit_status'] = '全部退出（更新）'
            break

zz2_all = [p for p in projects if p['fund'] == '智兆二期']
ai1_all = [p for p in projects if p['fund'] == 'AI基金']

FUND_META = {
    '智兆二期': {
        'full_name': '上海临港智兆二期股权投资基金合伙企业（有限合伙）',
        'type': 'PE（直投为主）',
        'established': '2019年8月',
        'term': '5+3+1+1',
        'commitment': '13.52亿',
        'paid_in': '13.51亿',
        'direct_invest': '11.28亿',
        'total_projects': 48,
        'tracked_projects': 26,
        'direct_TVPI': '1.31x',
        'direct_MoIC': '1.48x',
        'direct_gross_IRR': '11.26%',
        'direct_net_IRR': '4.93%',
        'DPI': '0.22',
        'distributed': '2.96亿',
        'nav': '14.75亿',
        'star_projects': '盛合晶微(28x)/银河通用(3.97x)/屹唐股份(2.60x)/滴普科技(2.57x)/杰华特(2.58x)',
    },
    'AI一期': {
        'full_name': '上海人工智能产业股权投资基金合伙企业（有限合伙）',
        'type': '母基金+直投',
        'established': '2020年7月',
        'term': '8+4+2',
        'commitment': '31.16亿',
        'paid_in': '29.82亿',
        'direct_invest': '17.08亿',
        'total_projects': 38,
        'tracked_projects': 38,
        'direct_TVPI': '1.48x',
        'direct_MoIC': '1.73x',
        'direct_gross_IRR': '17.07%',
        'direct_net_IRR': '10.59%',
        'DPI': '0.06',
        'distributed': '1.86亿',
        'nav': '42.34亿',
        'star_projects': '壁仞科技(2.53x,IRR107.9%)/海致科技(4.30x)/东方算芯(4.91x)/傅利叶(5.23x)',
    },
}

def classify_stage(round_str):
    s = str(round_str)
    if any(x in s for x in ['天使', '种子']):
        return '天使/种子轮'
    if any(x in s for x in ['Pre-A', 'A+', 'A++']):
        return 'A轮系列(Pre-A/A+)'
    if 'A轮' in s or s.strip() in ['A', 'A1', 'A2', 'A3', 'A4']:
        return 'A轮系列(Pre-A/A+)'
    if any(x in s for x in ['B+', 'B1', 'B2', 'B3']):
        return 'B+轮系列'
    if 'B轮' in s or s.strip() == 'B':
        return 'B轮'
    if any(x in s for x in ['C+', 'C++', 'C2', 'C轮']):
        return 'C轮系列'
    if any(x in s for x in ['D', 'D-', 'D1', 'D3']):
        return 'D轮系列'
    if any(x in s for x in ['Pre-IPO', 'IPO']):
        return 'Pre-IPO/IPO战配'
    if '战略' in s:
        return '战略轮'
    if '混改' in s:
        return '混改'
    if '基石' in s:
        return '基石投资'
    if 'E' in s:
        return 'E轮'
    return s.strip()

def classify_projects(proj_list):
    fully_exited = []
    partial_exit = []
    listed_unexited = []
    growth_unexited = []
    cost_unexited = []
    loss_unexited = []

    for p in proj_list:
        if '全部退出' in p['exit_status']:
            fully_exited.append(p)
        elif '部分退出' in p['exit_status']:
            partial_exit.append(p)
        elif p['current_round'] == 'IPO' and '尚未退出' in p['exit_status']:
            listed_unexited.append(p)
        elif p['MoC'] > 1.05 and '尚未退出' in p['exit_status'] and p['current_round'] != 'IPO':
            growth_unexited.append(p)
        elif 0.99 <= p['MoC'] <= 1.05 and '尚未退出' in p['exit_status'] and p['current_round'] != 'IPO':
            cost_unexited.append(p)
        elif p['MoC'] < 0.99 and '尚未退出' in p['exit_status']:
            loss_unexited.append(p)
        else:
            cost_unexited.append(p)

    return {
        'fully_exited': fully_exited,
        'partial_exit': partial_exit,
        'listed_unexited': listed_unexited,
        'growth_unexited': growth_unexited,
        'cost_unexited': cost_unexited,
        'loss_unexited': loss_unexited,
    }

# =====================================================================
# 1. STYLING CONSTANTS (matching original PPT style - white background, professional)
# =====================================================================
# Original PPT uses a clean white/light professional style
WHITE_BG = RGBColor(0xFF, 0xFF, 0xFF)
DARK_TEXT = RGBColor(0x1A, 0x1A, 0x2E)
MEDIUM_TEXT = RGBColor(0x33, 0x33, 0x44)
LIGHT_BG_SECTION = RGBColor(0xF0, 0xF4, 0xF8)
ACCENT_BLUE = RGBColor(0x1E, 0x5C, 0xB8)     # Professional blue
ACCENT_DARK = RGBColor(0x0D, 0x2B, 0x55)      # Dark navy header
ACCENT_GREEN = RGBColor(0x16, 0xA0, 0x54)
ACCENT_RED = RGBColor(0xD0, 0x2E, 0x2E)
ACCENT_ORANGE = RGBColor(0xE0, 0x7A, 0x1B)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
SUBTLE_GRAY = RGBColor(0x88, 0x8B, 0x92)
TABLE_HEADER_BG = RGBColor(0x1A, 0x2D, 0x50)
TABLE_BORDER = RGBColor(0xD0, 0xD5, 0xDD)
TABLE_ROW_ALT = RGBColor(0xF5, 0xF7, 0xFA)

# =====================================================================
# 2. LOAD ORIGINAL PPT
# =====================================================================
orig_path = '/Users/oran/Desktop/临港科创投_AI二期子基金投资建议书.pptx'
prs = Presentation(orig_path)

# We need slide dimensions from original
slide_w = prs.slide_width
slide_h = prs.slide_height

print(f"Original PPT: {len(prs.slides)} slides")
print(f"Slide size: {slide_w}x{slide_h}")

# =====================================================================
# 3. HELPER FUNCTIONS
# =====================================================================
def add_bg_white(slide):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = WHITE_BG

def add_section_header(slide, title, subtitle='', page_num=''):
    """Top section header bar matching original PPT style"""
    # Dark header bar
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(slide_w/914400), Inches(0.75)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = ACCENT_DARK
    shape.line.fill.background()

    # Accent line
    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0.75), Inches(slide_w/914400), Inches(0.03)
    )
    line.fill.solid()
    line.fill.fore_color.rgb = ACCENT_BLUE
    line.line.fill.background()

    # Title
    txBox = slide.shapes.add_textbox(Inches(0.5), Inches(0.12), Inches(12), Inches(0.5))
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(20)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.font.name = 'Microsoft YaHei'

    if subtitle:
        txBox2 = slide.shapes.add_textbox(Inches(0.5), Inches(0.48), Inches(12), Inches(0.25))
        tf2 = txBox2.text_frame
        p2 = tf2.paragraphs[0]
        p2.text = subtitle
        p2.font.size = Pt(9)
        p2.font.color.rgb = RGBColor(0xAA, 0xB5, 0xC5)
        p2.font.name = 'Microsoft YaHei'

    if page_num:
        txBox3 = slide.shapes.add_textbox(Inches(12), Inches(0.15), Inches(1), Inches(0.4))
        tf3 = txBox3.text_frame
        p3 = tf3.paragraphs[0]
        p3.text = str(page_num)
        p3.font.size = Pt(10)
        p3.font.color.rgb = RGBColor(0x88, 0x95, 0xAA)
        p3.font.name = 'Microsoft YaHei'
        p3.alignment = PP_ALIGN.RIGHT

def add_kpi(slide, left, top, w, h, label, value, val_color=DARK_TEXT, unit=''):
    """KPI metric card"""
    # Background box
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(w), Inches(h)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = LIGHT_BG_SECTION
    shape.line.color.rgb = RGBColor(0xDD, 0xE2, 0xE8)
    shape.line.width = Pt(0.5)

    # Value
    txBox = slide.shapes.add_textbox(Inches(left + 0.08), Inches(top + 0.05), Inches(w - 0.16), Inches(0.4))
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    p.text = str(value)
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = val_color
    p.font.name = 'Microsoft YaHei'
    p.alignment = PP_ALIGN.CENTER

    # Label
    txBox2 = slide.shapes.add_textbox(Inches(left + 0.08), Inches(top + h - 0.38), Inches(w - 0.16), Inches(0.3))
    tf2 = txBox2.text_frame
    p2 = tf2.paragraphs[0]
    p2.text = str(label)
    p2.font.size = Pt(8)
    p2.font.color.rgb = MEDIUM_TEXT
    p2.font.name = 'Microsoft YaHei'
    p2.alignment = PP_ALIGN.CENTER

def add_basic_table(slide, left, top, col_widths, headers, rows, font_size=8, header_size=8, row_height=0.3):
    """Add a formatted table matching professional style"""
    n_rows = len(rows) + 1
    n_cols = len(headers)
    total_w = sum(col_widths)

    tbl_shape = slide.shapes.add_table(n_rows, n_cols, Inches(left), Inches(top), Inches(total_w), Inches(row_height * n_rows))
    tbl = tbl_shape.table

    for i, w in enumerate(col_widths):
        tbl.columns[i].width = Inches(w)

    # Header
    for i, h in enumerate(headers):
        cell = tbl.cell(0, i)
        cell.text = str(h) if h else ''
        cell.fill.solid()
        cell.fill.fore_color.rgb = TABLE_HEADER_BG
        # Remove default margins
        cell.margin_left = Pt(3)
        cell.margin_right = Pt(3)
        cell.margin_top = Pt(2)
        cell.margin_bottom = Pt(2)
        for p in cell.text_frame.paragraphs:
            p.font.size = Pt(header_size)
            p.font.bold = True
            p.font.color.rgb = WHITE
            p.font.name = 'Microsoft YaHei'
            p.alignment = PP_ALIGN.CENTER

    # Data rows
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            cell = tbl.cell(r + 1, c)
            cell.text = str(val) if val is not None else ''
            cell.margin_left = Pt(3)
            cell.margin_right = Pt(3)
            cell.margin_top = Pt(1)
            cell.margin_bottom = Pt(1)

            if r % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = TABLE_ROW_ALT
            else:
                cell.fill.solid()
                cell.fill.fore_color.rgb = WHITE_BG

            for p in cell.text_frame.paragraphs:
                p.font.size = Pt(font_size)
                p.font.name = 'Microsoft YaHei'
                p.font.color.rgb = DARK_TEXT
                p.alignment = PP_ALIGN.CENTER

                # Color code MoC / IRR values
                text = str(val).strip()
                if text.endswith('x'):
                    try:
                        num = float(text.replace('x',''))
                        if num >= 2.0:
                            p.font.color.rgb = ACCENT_GREEN
                            p.font.bold = True
                        elif num < 0.99:
                            p.font.color.rgb = ACCENT_RED
                    except:
                        pass
                if text.endswith('%'):
                    try:
                        num = float(text.replace('%',''))
                        if num > 50:
                            p.font.color.rgb = ACCENT_GREEN
                        elif num < 0:
                            p.font.color.rgb = ACCENT_RED
                    except:
                        pass

    return tbl

def add_summary_bar(slide, left, top, width, text, color=ACCENT_BLUE):
    """Summary text bar"""
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(0.3))
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(10)
    p.font.bold = True
    p.font.color.rgb = color
    p.font.name = 'Microsoft YaHei'

def add_footer_line(slide, text):
    """Footer with data disclaimer"""
    txBox = slide.shapes.add_textbox(Inches(0.5), Inches(7.1), Inches(12), Inches(0.25))
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(7)
    p.font.color.rgb = SUBTLE_GRAY
    p.font.name = 'Microsoft YaHei'

# =====================================================================
# 4. BUILD FUND SLIDES (return list of slides to insert)
# =====================================================================
def build_fund_detail_slides(fund_key, proj_list, meta):
    """Create 5 detailed slides for a fund, return list of slides"""

    classified = classify_projects(proj_list)
    n = len(proj_list)
    total_inv = sum(p['invest_amt'] for p in proj_list)
    avg_inv = total_inv / n if n > 0 else 0

    # Investment ranges
    r1 = [p for p in proj_list if p['invest_amt'] < 1000]
    r2 = [p for p in proj_list if 1000 <= p['invest_amt'] < 3000]
    r3 = [p for p in proj_list if 3000 <= p['invest_amt'] < 5000]
    r4 = [p for p in proj_list if p['invest_amt'] >= 5000]

    # Stage distribution
    stage_counts = {}
    for p in proj_list:
        sk = classify_stage(p['round'])
        stage_counts[sk] = stage_counts.get(sk, 0) + 1

    # Industry distribution
    ind_counts = {}
    for p in proj_list:
        ind = p['industry']
        ind_counts[ind] = ind_counts.get(ind, 0) + 1

    slides_list = []

    # ===== P1: Fund Overview =====
    slide1 = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg_white(slide1)
    add_section_header(slide1,
        f'附：{fund_key}基金直投深度业绩分析 — 基金概况',
        f'{meta["full_name"]} | 设立：{meta["established"]} | 类型：{meta["type"]} | 基金期限：{meta["term"]}',
        '')

    # KPI row 1 - Key financial metrics
    kpi_data = [
        ('直投MoC', meta['direct_MoIC'], ACCENT_GREEN),
        ('直投TVPI', meta['direct_TVPI'], DARK_TEXT),
        ('直投IRR(毛)', meta['direct_gross_IRR'], ACCENT_GREEN),
        ('直投IRR(净)', meta['direct_net_IRR'], ACCENT_ORANGE),
        ('DPI', meta['DPI'], ACCENT_BLUE),
        ('已分配金额', meta['distributed'], DARK_TEXT),
        ('认缴规模', meta['commitment'], ACCENT_BLUE),
        ('基金净值', meta['nav'], DARK_TEXT),
    ]
    for i, (label, val, color) in enumerate(kpi_data):
        add_kpi(slide1, 0.3 + i * 1.58, 0.95, 1.45, 0.7, label, val, color)

    # KPI row 2 - Portfolio stats
    add_kpi(slide1, 0.3, 1.78, 1.45, 0.6, '跟踪项目数', str(n), ACCENT_BLUE, f'基金总项目{meta["total_projects"]}个')
    add_kpi(slide1, 1.88, 1.78, 1.45, 0.6, '直投总规模', f'{total_inv/10000:.2f}亿', ACCENT_ORANGE)
    add_kpi(slide1, 3.46, 1.78, 1.45, 0.6, '单笔平均投资', f'{avg_inv:,.0f}万', DARK_TEXT)

    # Investment range distribution - visual bars
    range_data = [
        ('<1,000万', len(r1), len(r1)/n*100, ACCENT_BLUE),
        ('1,000-3,000万', len(r2), len(r2)/n*100, ACCENT_BLUE),
        ('3,000-5,000万', len(r3), len(r3)/n*100, ACCENT_ORANGE),
        ('≥5,000万', len(r4), len(r4)/n*100, ACCENT_RED),
    ]
    # Section label
    txBox = slide1.shapes.add_textbox(Inches(5.3), Inches(1.78), Inches(3), Inches(0.25))
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    p.text = '投资金额分布'
    p.font.size = Pt(12)
    p.font.bold = True
    p.font.color.rgb = DARK_TEXT
    p.font.name = 'Microsoft YaHei'

    for i, (label, cnt, pct, color) in enumerate(range_data):
        y = 2.1 + i * 0.38
        # Label
        txL = slide1.shapes.add_textbox(Inches(5.3), Inches(y), Inches(1.5), Inches(0.22))
        tfL = txL.text_frame
        pL = tfL.paragraphs[0]
        pL.text = label
        pL.font.size = Pt(8)
        pL.font.color.rgb = MEDIUM_TEXT
        pL.font.name = 'Microsoft YaHei'

        # Bar (max width ~6.5 inches for 100%)
        max_bar = 6.0
        bar_w = max(0.1, pct / 100 * max_bar)
        bar = slide1.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(6.6), Inches(y + 0.02), Inches(bar_w), Inches(0.22)
        )
        bar.fill.solid()
        bar.fill.fore_color.rgb = color
        bar.line.fill.background()

        # Value
        txV = slide1.shapes.add_textbox(Inches(6.6 + bar_w + 0.05), Inches(y), Inches(1.3), Inches(0.22))
        tfV = txV.text_frame
        pV = tfV.paragraphs[0]
        pV.text = f'{cnt}个 ({pct:.1f}%)'
        pV.font.size = Pt(8)
        pV.font.color.rgb = DARK_TEXT
        pV.font.name = 'Microsoft YaHei'

    # Stage distribution table
    txS = slide1.shapes.add_textbox(Inches(0.3), Inches(2.6), Inches(5), Inches(0.25))
    tfS = txS.text_frame
    pS = tfS.paragraphs[0]
    pS.text = '投资阶段分布'
    pS.font.size = Pt(12)
    pS.font.bold = True
    pS.font.color.rgb = DARK_TEXT
    pS.font.name = 'Microsoft YaHei'

    stage_items = sorted(stage_counts.items(), key=lambda x: -x[1])
    stage_rows = [[sk, f'{cnt}个', f'{cnt/n*100:.1f}%'] for sk, cnt in stage_items]
    add_basic_table(slide1, 0.3, 2.9, [2.8, 1.0, 1.0], ['阶段', '项目数', '占比'], stage_rows, font_size=7.5)

    # Industry distribution table
    txI = slide1.shapes.add_textbox(Inches(5.3), 2.6, Inches(5), Inches(0.25))
    tfI = txI.text_frame
    pI = tfI.paragraphs[0]
    pI.text = '行业分布'
    pI.font.size = Pt(12)
    pI.font.bold = True
    pI.font.color.rgb = DARK_TEXT
    pI.font.name = 'Microsoft YaHei'

    ind_items = sorted(ind_counts.items(), key=lambda x: -x[1])
    ind_rows = [[ind, f'{cnt}个', f'{cnt/n*100:.1f}%'] for ind, cnt in ind_items]
    add_basic_table(slide1, 5.3, 2.9, [2.8, 1.0, 1.0], ['行业', '项目数', '占比'], ind_rows, font_size=7.5)

    # Exit/Growth summary
    total_classified = (len(classified['fully_exited']) + len(classified['partial_exit']) +
                       len(classified['listed_unexited']) + len(classified['growth_unexited']) +
                       len(classified['cost_unexited']) + len(classified['loss_unexited']))

    txE = slide1.shapes.add_textbox(Inches(0.3), Inches(5.2), Inches(5), Inches(0.25))
    tfE = txE.text_frame
    pE = tfE.paragraphs[0]
    pE.text = '项目退出与估值状态概览'
    pE.font.size = Pt(12)
    pE.font.bold = True
    pE.font.color.rgb = DARK_TEXT
    pE.font.name = 'Microsoft YaHei'

    exit_summary = [
        ['已全部退出', str(len(classified['fully_exited'])), f'{len(classified["fully_exited"])/n*100:.1f}%' if n>0 else '0%'],
        ['已部分退出', str(len(classified['partial_exit'])), f'{len(classified["partial_exit"])/n*100:.1f}%' if n>0 else '0%'],
        ['已上市未退出', str(len(classified['listed_unexited'])), f'{len(classified["listed_unexited"])/n*100:.1f}%' if n>0 else '0%'],
        ['未退出·估值增长(>1.05x)', str(len(classified['growth_unexited'])), f'{len(classified["growth_unexited"])/n*100:.1f}%' if n>0 else '0%'],
        ['未退出·成本法(≈1.0x)', str(len(classified['cost_unexited'])), f'{len(classified["cost_unexited"])/n*100:.1f}%' if n>0 else '0%'],
        ['未退出·亏损/减值(<0.99x)', str(len(classified['loss_unexited'])), f'{len(classified["loss_unexited"])/n*100:.1f}%' if n>0 else '0%'],
    ]
    add_basic_table(slide1, 0.3, 5.5, [3.2, 1.0, 1.0], ['状态分类', '项目数', '占比'], exit_summary, font_size=8)

    # Star projects reference
    add_summary_bar(slide1, 0.3, 6.6, 12, f'★ 明星项目：{meta["star_projects"]}', ACCENT_BLUE)

    add_footer_line(slide1, f'数据基准日：2026年3月31日（未审数）| 项目明细来自管理人附表2 | 部分项目因统计口径差异可能与PPT正文数据略有出入 | 机密材料')
    slides_list.append(slide1)

    # ===== P2: Heavy Position Top 10 =====
    slide2 = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg_white(slide2)

    top10 = sorted(proj_list, key=lambda x: -x['invest_amt'])[:10]
    top_total = sum(x['invest_amt'] for x in top10)

    add_section_header(slide2,
        f'附：{fund_key}基金 — 重仓项目 Top 10（按投资金额排序）',
        f'Top10合计投资{top_total/10000:.2f}亿，占直投总规模{top_total/total_inv*100:.0f}% | 单笔最大{top10[0]["invest_amt"]/10000:.2f}亿')

    top_rows = []
    for proj in top10:
        exit_info = proj['exit_status']
        if '全部退出' in exit_info:
            exit_info = f'全部退出({proj["exit_method"]})' if proj['exit_method'] else '全部退出'
        elif '部分退出' in exit_info:
            exit_info = f'部分退出({proj["exit_method"]})' if proj['exit_method'] else '部分退出'

        irr_str = f'{proj["gross_IRR"]*100:.1f}%' if proj['gross_IRR'] != 0 else '-'
        val_str = f'{proj["latest_val"]:,.0f}万' if proj['latest_val'] > 0 else '-'
        rec_str = f'{proj["recovered"]:,.0f}万' if proj['recovered'] > 0 else '-'

        top_rows.append([
            proj['name'], proj['industry'], proj['round'],
            f'{proj["invest_amt"]:,.0f}万', val_str, rec_str,
            f'{proj["MoC"]:.2f}x', irr_str, exit_info
        ])

    add_basic_table(slide2, 0.2, 1.1, [1.1, 1.0, 1.4, 1.2, 1.3, 1.3, 0.9, 1.2, 2.0],
              ['项目', '行业', '投资轮次', '投资金额', '最新估值', '已回收金额', 'MoC', 'IRR(毛)', '退出状态'],
              top_rows, font_size=8.5, row_height=0.32)

    # Stats below
    avg_moc = sum(x['MoC'] for x in top10) / 10
    moes_above_2 = sum(1 for x in top10 if x['MoC'] >= 2.0)
    moes_below_1 = sum(1 for x in top10 if x['MoC'] < 1.0)

    add_summary_bar(slide2, 0.3, 4.8, 12,
        f'Top10平均MoC：{avg_moc:.2f}x | MoC≥2x：{moes_above_2}个 | MoC<1x亏损：{moes_below_1}个 | '
        f'合计总价值：{sum(x["total_val"] for x in top10)/10000:.2f}亿 | 加权平均IRR：{sum(x["gross_IRR"]*x["invest_amt"] for x in top10)/top_total*100:.1f}%',
        ACCENT_BLUE)

    add_footer_line(slide2, f'数据基准日：2026年3月31日（未审数）| 估值方法：融资价格法/市场乘数法/市场价格法 | 机密材料')
    slides_list.append(slide2)

    # ===== P3: Listed/Exited/Partial Exit =====
    slide3 = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg_white(slide3)

    exited_all = classified['fully_exited'] + classified['partial_exit'] + classified['listed_unexited']
    total_recovered = sum(x['recovered'] for x in exited_all)

    add_section_header(slide3,
        f'附：{fund_key}基金 — 已上市/已退出/部分退出项目',
        f'共{len(exited_all)}个项目 | 已回收金额合计：{total_recovered/10000:.2f}亿')

    if exited_all:
        exit_rows = []
        for proj in sorted(exited_all, key=lambda x: -x['MoC']):
            method = proj['exit_method'] if proj['exit_method'] else ('二级持仓' if proj['current_round'] == 'IPO' else '-')
            irr_str = f'{proj["gross_IRR"]*100:.1f}%' if proj['gross_IRR'] != 0 else '-'
            val_str = f'{proj["latest_val"]:,.0f}万' if proj['latest_val'] > 0 else '-'
            rec_str = f'{proj["recovered"]:,.0f}万' if proj['recovered'] > 0 else '-'
            note = proj['impair_reason'] if proj['impair_reason'] else proj['note']

            exit_rows.append([
                proj['name'], proj['industry'], proj['round'],
                f'{proj["invest_amt"]:,.0f}万', proj['invest_date'][:7] if proj['invest_date'] else '-',
                val_str, rec_str, f'{proj["MoC"]:.2f}x', irr_str, method, note
            ])

        add_basic_table(slide3, 0.2, 1.1, [1.0, 0.9, 1.2, 1.0, 0.8, 1.1, 1.1, 0.9, 1.1, 1.2, 1.3],
                  ['项目', '行业', '轮次', '投资金额', '投资时间', '最新估值', '已回收', 'MoC', 'IRR(毛)', '退出方式', '备注'],
                  exit_rows, font_size=7.8, row_height=0.28)
    else:
        txBox = slide3.shapes.add_textbox(Inches(0.5), Inches(2), Inches(12), Inches(0.5))
        tf = txBox.text_frame
        p = tf.paragraphs[0]
        p.text = '暂无已上市/已退出/部分退出项目'
        p.font.size = Pt(14)
        p.font.color.rgb = SUBTLE_GRAY
        p.font.name = 'Microsoft YaHei'

    add_footer_line(slide3, f'数据基准日：2026年3月31日（未审数）| 含已完全减持更新数据(2026.7.8) | 机密材料')
    slides_list.append(slide3)

    # ===== P4: Unlisted with Valuation Growth =====
    slide4 = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg_white(slide4)

    growth = classified['growth_unexited']
    growth_total_inv = sum(x['invest_amt'] for x in growth)
    growth_total_val = sum(x['total_val'] for x in growth)

    add_section_header(slide4,
        f'附：{fund_key}基金 — 未退出但有估值增长项目（MoC > 1.05x）',
        f'共{len(growth)}个项目 | 合计投资：{growth_total_inv/10000:.2f}亿 | 合计估值：{growth_total_val/10000:.2f}亿 | 加权MoC：{growth_total_val/growth_total_inv:.2f}x' if growth_total_inv > 0 else '')

    if growth:
        growth_rows = []
        for proj in sorted(growth, key=lambda x: -x['MoC']):
            irr_str = f'{proj["gross_IRR"]*100:.1f}%' if proj['gross_IRR'] != 0 else '-'
            val_method = proj['val_method']
            # Simplify val method names
            val_method = val_method.replace('融资（交易）价格调整法', '融资价格法').replace('融资（交易）价格法', '融资价格法').replace('市场乘数法', '可比公司法')
            lead = '领投' if '领投' in proj['lead_follow'] else ('跟投' if '跟投' in proj['lead_follow'] else '-')

            growth_rows.append([
                proj['name'], proj['industry'], proj['round'], lead,
                f'{proj["invest_amt"]:,.0f}万', proj['invest_date'][:7] if proj['invest_date'] else '-',
                proj['current_round'], f'{proj["latest_val"]:,.0f}万',
                f'{proj["MoC"]:.2f}x', irr_str, val_method
            ])

        add_basic_table(slide4, 0.15, 1.1, [1.0, 0.85, 1.2, 0.5, 1.05, 0.8, 1.1, 1.1, 0.9, 1.1, 1.7],
                  ['项目', '行业', '投资轮次', '角色', '投资金额', '投资时间', '最新轮次', '最新估值', 'MoC', 'IRR(毛)', '估值方法'],
                  growth_rows, font_size=7.5, row_height=0.28)
    else:
        txBox = slide4.shapes.add_textbox(Inches(0.5), Inches(2), Inches(12), Inches(0.5))
        tf = txBox.text_frame
        p = tf.paragraphs[0]
        p.text = '暂无符合条件的未退出有估值增长项目'
        p.font.size = Pt(14)
        p.font.color.rgb = SUBTLE_GRAY
        p.font.name = 'Microsoft YaHei'

    add_footer_line(slide4, f'数据基准日：2026年3月31日（未审数）| 估值方法以管理人提供为准 | 机密材料')
    slides_list.append(slide4)

    # ===== P5: Other Projects (Cost/Loss) =====
    slide5 = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg_white(slide5)

    others = classified['cost_unexited'] + classified['loss_unexited']
    others_total_inv = sum(x['invest_amt'] for x in others)

    add_section_header(slide5,
        f'附：{fund_key}基金 — 其他项目（成本法/亏损/减值）',
        f'共{len(others)}个项目 | 合计投资：{others_total_inv/10000:.2f}亿 | 成本法{len(classified["cost_unexited"])}个 | 亏损/减值{len(classified["loss_unexited"])}个')

    if others:
        other_rows = []
        for proj in sorted(others, key=lambda x: x['MoC']):
            if proj['MoC'] < 0.99:
                status = '⚠ 亏损/减值'
            else:
                status = '成本法(新投)'

            irr_str = f'{proj["gross_IRR"]*100:.1f}%' if proj['gross_IRR'] != 0 else '-'
            note = proj['impair_reason'] if proj['impair_reason'] else (proj['note'] if proj['note'] else '近期新投，尚未进入下一轮估值')

            other_rows.append([
                proj['name'], proj['industry'], proj['round'],
                f'{proj["invest_amt"]:,.0f}万', proj['invest_date'][:7] if proj['invest_date'] else '-',
                proj['current_round'], f'{proj["latest_val"]:,.0f}万',
                f'{proj["MoC"]:.2f}x', irr_str, status, note
            ])

        add_basic_table(slide5, 0.15, 1.1, [0.95, 0.85, 1.2, 1.0, 0.8, 1.1, 1.05, 0.85, 1.0, 1.0, 1.7],
                  ['项目', '行业', '轮次', '投资金额', '投资时间', '最新轮次', '最新估值', 'MoC', 'IRR(毛)', '状态', '说明'],
                  other_rows, font_size=7.3, row_height=0.27)
    else:
        txBox = slide5.shapes.add_textbox(Inches(0.5), Inches(2), Inches(12), Inches(0.5))
        tf = txBox.text_frame
        p = tf.paragraphs[0]
        p.text = '暂无成本法/亏损项目'
        p.font.size = Pt(14)
        p.font.color.rgb = SUBTLE_GRAY
        p.font.name = 'Microsoft YaHei'

    add_footer_line(slide5, f'数据基准日：2026年3月31日（未审数）| 成本法项目多为近6个月内新投，估值尚未更新 | 机密材料')
    slides_list.append(slide5)

    return slides_list

# =====================================================================
# 5. BUILD AND INSERT SLIDES
# =====================================================================

# Step 1: Build all 10 new slides
print("Building 智兆二期 detail slides...")
zz2_slides = build_fund_detail_slides('智兆二期', zz2_all, FUND_META['智兆二期'])

print("Building AI一期 detail slides...")
ai1_slides = build_fund_detail_slides('AI一期', ai1_all, FUND_META['AI一期'])

print(f"Created {len(zz2_slides)} 智兆二期 slides and {len(ai1_slides)} AI一期 slides")

# Step 2: Reorder slides - we need to move the new slides to after slides 14 and 15
# python-pptx doesn't have native slide reordering, so we use XML manipulation

# Get the sldIdLst
presentation_xml = prs.part._element
sldIdLst = presentation_xml.find(qn('p:sldIdLst'))

# Get all slide entries
slide_entries = list(sldIdLst)
total_orig = len(prs.slides)

print(f"Original slides: {total_orig}")
print(f"New slides total: {len(zz2_slides) + len(ai1_slides)}")

# The new slides are at the end (indices 29-38 for original 29 slides)
# We need to move:
#   - zz2_slides (5 slides) to after original slide 14 (rId index 14)
#   - ai1_slides (5 slides) to after original slide 15 (rId index 15 + 5 = 20, accounting for zz2 insertion)

# Let's identify the slide entries by checking their order
# First, let's get the original slide entries (first 29)
orig_entries = slide_entries[:total_orig]
new_entries = slide_entries[total_orig:]  # The 10 new slides we just created

# Split new entries
zz2_entries = new_entries[:5]
ai1_entries = new_entries[5:]

# Build new order:
# indices 0-14 (slides 1-14): original slides 1-14
# zz2_entries (5 slides): after slide 14
# index 15 (slide 15): original slide 15 (AI一期 summary)
# ai1_entries (5 slides): after slide 15
# indices 16-28 (slides 16-29): original slides 16-29

# New order construction
new_order = []
for i, entry in enumerate(orig_entries):
    new_order.append(entry)
    if i == 13:  # After slide 14 (0-indexed)
        for ze in zz2_entries:
            new_order.append(ze)
    if i == 14:  # After slide 15 (0-indexed)
        for ae in ai1_entries:
            new_order.append(ae)

# Clear sldIdLst and re-add in new order
for entry in slide_entries:
    sldIdLst.remove(entry)

for entry in new_order:
    sldIdLst.append(entry)

# =====================================================================
# 6. SAVE
# =====================================================================
output_path = '/Users/oran/Desktop/临港科创投_AI二期子基金投资建议书_补充深度分析版.pptx'
prs.save(output_path)
print(f'\nSaved to: {output_path}')
print(f'Total slides: {len(prs.slides)} (original 29 + new 10)')
print('Slide structure:')
print('  1-14:  Original slides 1-14')
print('  15-19: [NEW] 智兆二期深度分析 (5 pages)')
print('  20:    Original slide 15 (AI一期 summary)')
print('  21-25: [NEW] AI一期深度分析 (5 pages)')
print('  26-39: Original slides 16-29')
print('Done!')
