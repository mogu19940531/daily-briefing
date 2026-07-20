#!/usr/bin/env python3
"""
生成智兆二期 & AI一期基金深度业绩分析 PPT
结构（每只基金5页）：
  P1: 基金概况总览（MoC/TVPI/IRR/DPI/投资金额分布/阶段分布）
  P2: 重仓项目列表
  P3: 已上市/已退出/部分退出项目
  P4: 未退出但有估值增长项目
  P5: 其他项目（成本法/亏损）
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu, Cm
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import openpyxl
import copy

# =====================================================================
# 0. DATA LOADING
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

# Fund-level metrics (from PPT & Excel 附表1)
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
        'star_projects': '盛合晶微(28x)/银河通用(3.97x)/屹唐股份(2.60x)/滴普科技(2.57x)/杰华特(2.58x)/翱捷科技(2.37x)',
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
        'star_projects': '壁仞科技(2.53x,IRR107.9%)/银河通用(2.48x,IRR125.5%)/海致科技(4.30x)/天数智芯(2.84x)/东方算芯(4.91x)/傅利叶(5.23x)',
    },
}

# Classification helpers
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
    """Classify projects into groups"""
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
            # fallback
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
# 1. PPT CREATION
# =====================================================================
prs = Presentation()
prs.slide_width = Inches(13.333)  # 16:9 widescreen
prs.slide_height = Inches(7.5)

# Color scheme
DARK_BG = RGBColor(0x0D, 0x14, 0x2B)       # Dark navy
HEADER_BG = RGBColor(0x14, 0x1F, 0x3D)      # Slightly lighter navy
ACCENT_BLUE = RGBColor(0x2E, 0x86, 0xDE)     # Bright blue accent
ACCENT_ORANGE = RGBColor(0xF3, 0x96, 0x21)   # Orange for numbers
ACCENT_GREEN = RGBColor(0x27, 0xAE, 0x60)    # Green for positive
ACCENT_RED = RGBColor(0xE7, 0x4C, 0x3C)      # Red for negative
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GRAY = RGBColor(0xBD, 0xC3, 0xCF)
MED_GRAY = RGBColor(0x95, 0xA5, 0xA6)
TABLE_HEADER = RGBColor(0x1A, 0x2D, 0x4A)
TABLE_ROW1 = RGBColor(0x12, 0x1F, 0x38)
TABLE_ROW2 = RGBColor(0x18, 0x28, 0x45)
TABLE_BORDER = RGBColor(0x2C, 0x3E, 0x60)

def add_bg(slide, color=DARK_BG):
    """Add solid color background"""
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_textbox(slide, left, top, width, height, text, font_size=12, bold=False, color=WHITE, alignment=PP_ALIGN.LEFT, font_name='Microsoft YaHei'):
    """Add text box to slide"""
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.font.name = font_name
    p.alignment = alignment
    return tf

def add_title_bar(slide, title_text, subtitle_text=''):
    """Add consistent title bar"""
    # Title background bar
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.85)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = HEADER_BG
    shape.line.fill.background()

    # Accent line
    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0.85), Inches(13.333), Inches(0.04)
    )
    line.fill.solid()
    line.fill.fore_color.rgb = ACCENT_BLUE
    line.line.fill.background()

    # Title text
    add_textbox(slide, 0.5, 0.12, 12, 0.5, title_text, font_size=24, bold=True, color=WHITE)
    if subtitle_text:
        add_textbox(slide, 0.5, 0.52, 12, 0.3, subtitle_text, font_size=11, color=LIGHT_GRAY)

def add_kpi_box(slide, left, top, width, height, label, value, value_color=WHITE, sub_text=''):
    """Add a KPI metric box"""
    # Box background
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(0x13, 0x20, 0x3A)
    shape.line.color.rgb = RGBColor(0x22, 0x35, 0x55)
    shape.line.width = Pt(0.5)

    # Value
    add_textbox(slide, left + 0.1, top + 0.08, width - 0.2, 0.4, value,
                font_size=22, bold=True, color=value_color, alignment=PP_ALIGN.CENTER)
    # Label
    add_textbox(slide, left + 0.1, top + height - 0.42, width - 0.2, 0.35, label,
                font_size=9, color=LIGHT_GRAY, alignment=PP_ALIGN.CENTER)
    if sub_text:
        add_textbox(slide, left + 0.1, top + 0.48, width - 0.2, 0.25, sub_text,
                    font_size=8, color=MED_GRAY, alignment=PP_ALIGN.CENTER)

def add_table(slide, left, top, col_widths, headers, rows, font_size=9, header_font_size=9):
    """Add a formatted table"""
    n_rows = len(rows) + 1
    n_cols = len(headers)
    total_width = sum(col_widths)

    table_shape = slide.shapes.add_table(n_rows, n_cols, Inches(left), Inches(top), Inches(total_width), Inches(0.35 * n_rows))
    table = table_shape.table

    # Set column widths
    for i, w in enumerate(col_widths):
        table.columns[i].width = Inches(w)

    # Header row
    for i, h in enumerate(headers):
        cell = table.cell(0, i)
        cell.text = h
        cell.fill.solid()
        cell.fill.fore_color.rgb = TABLE_HEADER
        for p in cell.text_frame.paragraphs:
            p.font.size = Pt(header_font_size)
            p.font.bold = True
            p.font.color.rgb = WHITE
            p.font.name = 'Microsoft YaHei'
            p.alignment = PP_ALIGN.CENTER

    # Data rows
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            cell = table.cell(r + 1, c)
            cell.text = str(val) if val is not None else ''
            # Alternating row colors
            if r % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = TABLE_ROW1
            else:
                cell.fill.solid()
                cell.fill.fore_color.rgb = TABLE_ROW2

            # Color coding for MoC
            for p in cell.text_frame.paragraphs:
                p.font.size = Pt(font_size)
                p.font.name = 'Microsoft YaHei'
                p.font.color.rgb = LIGHT_GRAY
                p.alignment = PP_ALIGN.CENTER

                # Color MoC values
                text = str(val)
                if text.endswith('x') or text.startswith('0.') or text.startswith('1.') or text.startswith('2.') or text.startswith('3.') or text.startswith('4.') or text.startswith('5.'):
                    try:
                        num = float(text.replace('x','').replace('%',''))
                        if text.endswith('x') and num >= 2.0:
                            p.font.color.rgb = ACCENT_GREEN
                        elif text.endswith('x') and num < 0.99:
                            p.font.color.rgb = ACCENT_RED
                    except:
                        pass

    return table

def add_footer(slide, page_num, fund_name):
    """Add consistent footer"""
    add_textbox(slide, 0.5, 7.1, 6, 0.3, f'数据基准日：2026年3月31日（未审数）| {fund_name}',
                font_size=7, color=MED_GRAY)
    add_textbox(slide, 11.5, 7.1, 1.5, 0.3, str(page_num),
                font_size=7, color=MED_GRAY, alignment=PP_ALIGN.RIGHT)

# =====================================================================
# FUND ANALYSIS SLIDES GENERATOR
# =====================================================================

def create_fund_slides(fund_key, proj_list, meta, start_page=1):
    """Create 5 detailed slides for a fund"""
    classified = classify_projects(proj_list)
    n = len(proj_list)
    total_inv = sum(p['invest_amt'] for p in proj_list)
    avg_inv = total_inv / n if n > 0 else 0

    # Investment amount ranges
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

    p = start_page

    # ===== SLIDE 1: Fund Overview =====
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    add_bg(slide)
    add_title_bar(slide, f'{fund_key}基金（直投部分）深度业绩分析 — 基金概况',
                  f'{meta["full_name"]} | 设立：{meta["established"]} | 类型：{meta["type"]}')

    # KPI Row 1 - Key Metrics
    kpis = [
        ('直投MoC', meta['direct_MoIC'], ACCENT_GREEN),
        ('TVPI', meta['direct_TVPI'], WHITE),
        ('直投IRR(毛)', meta['direct_gross_IRR'], ACCENT_GREEN),
        ('直投IRR(净)', meta['direct_net_IRR'], ACCENT_ORANGE),
        ('DPI', meta['DPI'], ACCENT_BLUE),
        ('已分配金额', meta['distributed'], WHITE),
        ('基金净值', meta['nav'], WHITE),
        ('认缴规模', meta['commitment'], ACCENT_BLUE),
    ]
    for i, (label, val, color) in enumerate(kpis):
        add_kpi_box(slide, 0.4 + i * 1.58, 1.1, 1.45, 0.85, label, val, color)

    # KPI Row 2 - Portfolio Stats
    add_kpi_box(slide, 0.4, 2.15, 1.45, 0.75, '跟踪项目数', str(n), ACCENT_BLUE, f'基金总项目{meta["total_projects"]}个')
    add_kpi_box(slide, 1.98, 2.15, 1.45, 0.75, '直投总规模', f'{total_inv/10000:.2f}亿', ACCENT_ORANGE)
    add_kpi_box(slide, 3.56, 2.15, 1.45, 0.75, '单笔平均投资', f'{avg_inv:,.0f}万', WHITE)

    # Investment range distribution as bar-like boxes
    add_textbox(slide, 5.3, 2.15, 3, 0.25, '投资金额分布', font_size=12, bold=True, color=WHITE)
    range_data = [
        ('<1,000万', len(r1), len(r1)/n*100),
        ('1,000-3,000万', len(r2), len(r2)/n*100),
        ('3,000-5,000万', len(r3), len(r3)/n*100),
        ('≥5,000万', len(r4), len(r4)/n*100),
    ]
    y_start = 2.45
    for i, (label, cnt, pct) in enumerate(range_data):
        add_textbox(slide, 5.3, y_start + i * 0.42, 1.6, 0.2, label, font_size=9, color=LIGHT_GRAY)
        # Bar
        bar_width = pct / 100 * 5.0
        bar = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(6.8), Inches(y_start + i * 0.42), Inches(bar_width), Inches(0.28)
        )
        bar.fill.solid()
        bar.fill.fore_color.rgb = [ACCENT_BLUE, ACCENT_GREEN, ACCENT_ORANGE, RGBColor(0x95, 0x39, 0xBD)][i]
        bar.line.fill.background()
        add_textbox(slide, 6.8 + bar_width + 0.05, y_start + i * 0.42, 1.2, 0.2, f'{cnt}个 ({pct:.1f}%)', font_size=8, color=LIGHT_GRAY)

    # Stage distribution table (left)
    add_textbox(slide, 0.4, 3.1, 4, 0.25, '投资阶段分布', font_size=12, bold=True, color=WHITE)
    stage_items = sorted(stage_counts.items(), key=lambda x: -x[1])
    stage_rows = [[sk, f'{cnt}个', f'{cnt/n*100:.1f}%'] for sk, cnt in stage_items]
    add_table(slide, 0.4, 3.4, [2.2, 1.0, 1.0], ['阶段', '项目数', '占比'], stage_rows, font_size=8)

    # Industry distribution (right)
    add_textbox(slide, 4.8, 3.1, 4, 0.25, '行业分布', font_size=12, bold=True, color=WHITE)
    ind_items = sorted(ind_counts.items(), key=lambda x: -x[1])
    ind_rows = [[ind, f'{cnt}个', f'{cnt/n*100:.1f}%'] for ind, cnt in ind_items]
    add_table(slide, 4.8, 3.4, [2.2, 1.0, 1.0], ['行业', '项目数', '占比'], ind_rows, font_size=8)

    # Exit/Growth summary
    add_textbox(slide, 0.4, 5.5, 12, 0.25, '项目退出与估值状态概览', font_size=12, bold=True, color=WHITE)
    exit_summary = [
        ['已全部退出', len(classified['fully_exited']), f'{len(classified["fully_exited"])/n*100:.1f}%'],
        ['已部分退出', len(classified['partial_exit']), f'{len(classified["partial_exit"])/n*100:.1f}%'],
        ['已上市未退出', len(classified['listed_unexited']), f'{len(classified["listed_unexited"])/n*100:.1f}%'],
        ['未退出·有估值增长(>1.05x)', len(classified['growth_unexited']), f'{len(classified["growth_unexited"])/n*100:.1f}%'],
        ['未退出·成本法(≈1.0x)', len(classified['cost_unexited']), f'{len(classified["cost_unexited"])/n*100:.1f}%'],
        ['未退出·亏损/减值(<0.99x)', len(classified['loss_unexited']), f'{len(classified["loss_unexited"])/n*100:.1f}%'],
    ]
    add_table(slide, 0.4, 5.8, [3.0, 1.2, 1.2], ['状态分类', '项目数', '占比'], exit_summary, font_size=9)

    add_footer(slide, p, fund_key)
    p += 1

    # ===== SLIDE 2: Heavy Position Projects =====
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide)
    add_title_bar(slide, f'{fund_key}基金 — 重仓项目（按投资金额排序）',
                  f'投资金额Top 10项目 | 总投资{sum(x["invest_amt"] for x in sorted(proj_list, key=lambda x: -x["invest_amt"])[:10])/10000:.2f}亿 | 占直投总规模{sum(x["invest_amt"] for x in sorted(proj_list, key=lambda x: -x["invest_amt"])[:10])/total_inv*100:.0f}%')

    top10 = sorted(proj_list, key=lambda x: -x['invest_amt'])[:10]
    top_rows = []
    for proj in top10:
        exit_info = proj['exit_status']
        if '全部退出' in exit_info:
            exit_info = f'全部退出({proj["exit_method"]})'
        moic_color = ''
        irr_str = f'{proj["gross_IRR"]*100:.1f}%' if proj['gross_IRR'] != 0 else 'N/A'
        val_str = f'{proj["latest_val"]:,.0f}万' if proj['latest_val'] > 0 else '-'
        rec_str = f'{proj["recovered"]:,.0f}万' if proj['recovered'] > 0 else '-'

        top_rows.append([
            proj['name'], proj['industry'], proj['round'],
            f'{proj["invest_amt"]:,.0f}万',
            val_str, rec_str,
            f'{proj["MoC"]:.2f}x', irr_str,
            exit_info
        ])

    add_table(slide, 0.3, 1.2, [1.1, 0.9, 1.3, 1.1, 1.2, 1.2, 0.9, 1.1, 1.7],
              ['项目', '行业', '轮次', '投资金额', '最新估值', '已回收', 'MoC', 'IRR(毛)', '退出状态/方式'],
              top_rows, font_size=8.5)

    # Summary stats below table
    top_total_inv = sum(x['invest_amt'] for x in top10)
    top_total_val = sum(x['total_val'] for x in top10)
    avg_moc = sum(x['MoC'] for x in top10) / 10
    add_textbox(slide, 0.4, 5.8, 12, 0.3,
                f'重仓Top10合计投资：{top_total_inv/10000:.2f}亿 | 合计总价值：{top_total_val/10000:.2f}亿 | 平均MoC：{avg_moc:.2f}x',
                font_size=10, bold=True, color=ACCENT_BLUE)

    add_footer(slide, p, fund_key)
    p += 1

    # ===== SLIDE 3: Listed/Exited/Partial Exit Projects =====
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide)

    exited_all = classified['fully_exited'] + classified['partial_exit'] + classified['listed_unexited']
    add_title_bar(slide, f'{fund_key}基金 — 已上市/已退出/部分退出项目',
                  f'共{len(exited_all)}个项目 | 已回收金额合计：{sum(x["recovered"] for x in exited_all)/10000:.2f}亿')

    if exited_all:
        exit_rows = []
        for proj in sorted(exited_all, key=lambda x: -x['MoC']):
            status = proj['exit_status']
            method = proj['exit_method'] if proj['exit_method'] else ('持股中' if 'IPO' in proj['current_round'] else '-')
            irr_str = f'{proj["gross_IRR"]*100:.1f}%' if proj['gross_IRR'] != 0 else '-'
            val_str = f'{proj["latest_val"]:,.0f}万' if proj['latest_val'] > 0 else '-'
            rec_str = f'{proj["recovered"]:,.0f}万' if proj['recovered'] > 0 else '-'
            note = proj['impair_reason'] if proj['impair_reason'] else proj['note']

            exit_rows.append([
                proj['name'], proj['industry'], proj['round'],
                f'{proj["invest_amt"]:,.0f}万', proj['invest_date'][:7] if proj['invest_date'] else '-',
                val_str, rec_str,
                f'{proj["MoC"]:.2f}x', irr_str,
                method, note
            ])

        add_table(slide, 0.3, 1.2, [1.1, 0.9, 1.1, 1.0, 0.9, 1.1, 1.1, 0.9, 1.0, 1.3, 1.2],
                  ['项目', '行业', '轮次', '投资金额', '投资时间', '最新估值', '已回收', 'MoC', 'IRR(毛)', '退出方式', '备注'],
                  exit_rows, font_size=8)
    else:
        add_textbox(slide, 0.5, 1.5, 12, 0.5, '暂无已上市/已退出/部分退出项目', font_size=14, color=MED_GRAY)

    add_footer(slide, p, fund_key)
    p += 1

    # ===== SLIDE 4: Unlisted with Valuation Growth =====
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide)

    growth = classified['growth_unexited']
    add_title_bar(slide, f'{fund_key}基金 — 未退出但有估值增长项目（MoC > 1.05x）',
                  f'共{len(growth)}个项目 | 合计投资：{sum(x["invest_amt"] for x in growth)/10000:.2f}亿 | 合计估值：{sum(x["total_val"] for x in growth)/10000:.2f}亿')

    if growth:
        growth_rows = []
        for proj in sorted(growth, key=lambda x: -x['MoC']):
            irr_str = f'{proj["gross_IRR"]*100:.1f}%' if proj['gross_IRR'] != 0 else '-'
            val_method = proj['val_method'].replace('融资（交易）价格', '融资价格').replace('调整法', '').replace('法', '') if proj['val_method'] else '-'

            growth_rows.append([
                proj['name'], proj['industry'], proj['round'],
                f'{proj["invest_amt"]:,.0f}万', proj['invest_date'][:7] if proj['invest_date'] else '-',
                proj['current_round'],
                f'{proj["latest_val"]:,.0f}万',
                f'{proj["MoC"]:.2f}x', irr_str,
                val_method
            ])

        add_table(slide, 0.3, 1.2, [1.1, 0.9, 1.3, 1.1, 0.9, 1.3, 1.2, 0.9, 1.0, 1.5],
                  ['项目', '行业', '投资轮次', '投资金额', '投资时间', '最新轮次', '最新估值', 'MoC', 'IRR(毛)', '估值方法'],
                  growth_rows, font_size=8)
    else:
        add_textbox(slide, 0.5, 1.5, 12, 0.5, '暂无符合条件的未退出有估值增长项目', font_size=14, color=MED_GRAY)

    add_footer(slide, p, fund_key)
    p += 1

    # ===== SLIDE 5: Other Projects (Cost/Loss) =====
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide)

    others = classified['cost_unexited'] + classified['loss_unexited']
    add_title_bar(slide, f'{fund_key}基金 — 其他项目（成本法/亏损/减值项目）',
                  f'共{len(others)}个项目 | 合计投资：{sum(x["invest_amt"] for x in others)/10000:.2f}亿 | 成本法{len(classified["cost_unexited"])}个 | 亏损/减值{len(classified["loss_unexited"])}个')

    if others:
        other_rows = []
        for proj in sorted(others, key=lambda x: x['MoC']):
            status = '⚠️减值' if proj['MoC'] < 0.99 else '成本法'
            irr_str = f'{proj["gross_IRR"]*100:.1f}%' if proj['gross_IRR'] != 0 else '-'
            val_method = proj['val_method'].replace('融资（交易）价格', '融资价格').replace('调整法', '').replace('法', '') if proj['val_method'] else '-'
            note = proj['impair_reason'] if proj['impair_reason'] else (proj['note'] if proj['note'] else '近期新投，尚未到下一轮估值时点')

            other_rows.append([
                proj['name'], proj['industry'], proj['round'],
                f'{proj["invest_amt"]:,.0f}万', proj['invest_date'][:7] if proj['invest_date'] else '-',
                proj['current_round'],
                f'{proj["latest_val"]:,.0f}万',
                f'{proj["MoC"]:.2f}x', irr_str,
                status, note
            ])

        add_table(slide, 0.3, 1.2, [1.0, 0.9, 1.2, 1.0, 0.9, 1.2, 1.1, 0.9, 1.0, 0.9, 1.8],
                  ['项目', '行业', '轮次', '投资金额', '投资时间', '最新轮次', '最新估值', 'MoC', 'IRR(毛)', '状态', '说明'],
                  other_rows, font_size=7.8)
    else:
        add_textbox(slide, 0.5, 1.5, 12, 0.5, '暂无成本法/亏损项目', font_size=14, color=MED_GRAY)

    add_footer(slide, p, fund_key)
    p += 1

    return p

# =====================================================================
# GENERATE ALL SLIDES
# =====================================================================

# Title slide
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_textbox(slide, 1, 2.0, 11, 1.0, '临港科创投 历史核心基金', font_size=36, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)
add_textbox(slide, 1, 3.0, 11, 0.8, '智兆二期 & AI一期 直投深度业绩分析', font_size=28, bold=True, color=ACCENT_BLUE, alignment=PP_ALIGN.CENTER)
add_textbox(slide, 1, 4.2, 11, 0.5, '基于底层Excel数据（基准日2026.3.31）· 逐项目穿透 · 多维度分类', font_size=14, color=LIGHT_GRAY, alignment=PP_ALIGN.CENTER)
add_textbox(slide, 1, 5.2, 11, 0.5, '上海临港科创投资管理有限公司 | 机密材料 | 2026年7月', font_size=11, color=MED_GRAY, alignment=PP_ALIGN.CENTER)

# 智兆二期 slides
next_page = create_fund_slides('智兆二期', zz2_all, FUND_META['智兆二期'], start_page=1)

# AI一期 slides
next_page = create_fund_slides('AI一期', ai1_all, FUND_META['AI一期'], start_page=next_page)

# =====================================================================
# SAVE
# =====================================================================
output_path = '/Users/oran/Documents/cc/核心基金深度业绩分析_智兆二期_AI一期.pptx'
prs.save(output_path)
print(f'PPT saved to: {output_path}')
print(f'Total slides: {len(prs.slides)}')
print('Done!')
