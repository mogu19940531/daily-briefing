#!/usr/bin/env python3
"""
为智兆一期、通临智创、南通基金生成深度分析页面，插入到已有补充版PPT中。
最终PPT结构：
  1-6:   原始 slides 1-6
  7-11:  [NEW] 智兆一期深度分析 (5 pages)
  12-16: [NEW] 通临智创深度分析 (5 pages)
  17-21: [NEW] 南通基金深度分析 (5 pages)
  22-35: 原始 slides 7-20 (shifted)
  ...existing 智兆二期 & AI一期 detail slides remain...
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu, Cm
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
import openpyxl

# =====================================================================
# 0. DATA LOADING
# =====================================================================
wb = openpyxl.load_workbook('/Users/oran/Desktop/临港报告/基金业绩情况3.31（补充已退出项目业绩）.xlsx', data_only=True)
ws = wb['附表2 管理机构累计投资项目的业绩情况表 ']

# Parse ALL projects from row 3 (first data row)
all_projects = []
for row in ws.iter_rows(min_row=3, values_only=True):
    r0 = row[0]
    if r0 is None or not isinstance(r0, (int, float)):
        continue
    all_projects.append({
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
        'impair_reason': str(row[23]).strip() if row[23] and len(str(row[23]).strip()) > 0 else '',
        'note': str(row[24]).strip() if row[24] and len(str(row[24]).strip()) > 0 else '',
    })

# Update with complete exit data
ws3 = wb['已完全减持项目数据更新']
for row in ws3.iter_rows(min_row=100, values_only=True):
    if row[0] is None or not isinstance(row[0], (int, float)):
        continue
    name = str(row[1]).strip() if row[1] else ''
    new_recovery = float(row[18]) if row[18] else 0
    new_moic = float(row[20]) if row[20] else 0
    for p in all_projects:
        if p['name'] == name:
            p['recovered'] = new_recovery
            p['MoC'] = new_moic
            p['exit_status'] = '全部退出（更新）'
            break

# Fund project lists
zz1 = [p for p in all_projects if p['fund'] == '智兆一期']
tc = [p for p in all_projects if p['fund'] == '产学研基金']
nt = [p for p in all_projects if p['fund'] == '南通基金']
zz2 = [p for p in all_projects if p['fund'] == '智兆二期']
ai1 = [p for p in all_projects if p['fund'] == 'AI基金']

print(f"智兆一期: {len(zz1)} projects, total invest: {sum(p['invest_amt'] for p in zz1)/10000:.2f}亿")
print(f"通临智创: {len(tc)} projects, total invest: {sum(p['invest_amt'] for p in tc)/10000:.2f}亿")
print(f"南通基金: {len(nt)} projects, total invest: {sum(p['invest_amt'] for p in nt)/10000:.2f}亿")

# Fund-level metrics (from 附表1, carefully parsed)
FUND_META = {
    '智兆一期': {
        'full_name': '上海临港智兆股权投资基金合伙企业（有限合伙）',
        'type': '母基金+直投',
        'established': '2017年4月',
        'term': '7+3',
        'commitment': '15.40亿',
        'paid_in': '15.40亿',
        'direct_invest': '5.73亿',
        'total_projects': 13,
        'tracked_projects': 13,
        'direct_MoIC': '1.61x',
        'direct_TVPI': '1.44x',
        'direct_gross_IRR': '13.81%',
        'direct_net_IRR': '8.71%',
        'DPI': '0.81',
        'distributed': '12.50亿',
        'nav': '9.68亿',
        'star_projects': '澜起科技(4.40x)/壁仞科技(2.10x)/思尔芯(2.03x)/格科微(1.39x)/同创普润(1.66x)',
    },
    '通临智创': {
        'full_name': '上海通临智创投资中心（有限合伙）',
        'type': 'PE（产学研）',
        'established': '2020年8月',
        'term': '5+3+2',
        'commitment': '0.60亿',
        'paid_in': '0.60亿',
        'direct_invest': '0.70亿',
        'total_projects': 8,
        'tracked_projects': 8,
        'direct_MoIC': '2.04x',
        'direct_TVPI': '2.14x',
        'direct_gross_IRR': '20.37%',
        'direct_net_IRR': '14.05%',
        'DPI': '0',
        'distributed': '0',
        'nav': '1.28亿',
        'star_projects': '氢晨科技(4.42x)/嘉资新材料(2.58x)/唐锋能源(1.93x)',
    },
    '南通基金': {
        'full_name': '南通临港东久先进科技股权投资基金合伙企业（有限合伙）',
        'type': 'PE（区域产业）',
        'established': '2023年2月',
        'term': '3+4+1+1',
        'commitment': '2.02亿',
        'paid_in': '0.61亿',
        'direct_invest': '0.31亿',
        'total_projects': 5,
        'tracked_projects': 5,
        'direct_MoIC': '1.36x',
        'direct_TVPI': '1.03x',
        'direct_gross_IRR': '17.27%',
        'direct_net_IRR': '0.96%',
        'DPI': '0.09',
        'distributed': '0.06亿',
        'nav': '0.57亿',
        'star_projects': '晟联科(1.77x)/传芯半导体(1.67x)/知合计算(1.33x)',
    },
}

# =====================================================================
# 1. STYLING
# =====================================================================
WHITE_BG = RGBColor(0xFF, 0xFF, 0xFF)
DARK_TEXT = RGBColor(0x1A, 0x1A, 0x2E)
MEDIUM_TEXT = RGBColor(0x33, 0x33, 0x44)
LIGHT_BG_SECTION = RGBColor(0xF0, 0xF4, 0xF8)
ACCENT_BLUE = RGBColor(0x1E, 0x5C, 0xB8)
ACCENT_DARK = RGBColor(0x0D, 0x2B, 0x55)
ACCENT_GREEN = RGBColor(0x16, 0xA0, 0x54)
ACCENT_RED = RGBColor(0xD0, 0x2E, 0x2E)
ACCENT_ORANGE = RGBColor(0xE0, 0x7A, 0x1B)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
SUBTLE_GRAY = RGBColor(0x88, 0x8B, 0x92)
TABLE_HEADER_BG = RGBColor(0x1A, 0x2D, 0x50)
TABLE_ROW_ALT = RGBColor(0xF5, 0xF7, 0xFA)

def classify_stage(round_str):
    s = str(round_str)
    if any(x in s for x in ['天使', '种子']): return '天使/种子轮'
    if any(x in s for x in ['Pre-A', 'A+', 'A++']): return 'A轮系列'
    if 'A轮' in s or s.strip() in ['A', 'A1', 'A2', 'A3', 'A4']: return 'A轮系列'
    if any(x in s for x in ['B+', 'B1', 'B2', 'B3']): return 'B+轮系列'
    if 'B轮' in s or s.strip() == 'B': return 'B轮'
    if any(x in s for x in ['C+', 'C++', 'C2', 'C轮']): return 'C轮系列'
    if any(x in s for x in ['D', 'D-', 'D1', 'D3']): return 'D轮系列'
    if any(x in s for x in ['Pre-IPO', 'IPO']): return 'Pre-IPO/IPO战配'
    if '战略' in s: return '战略轮'
    if '混改' in s: return '混改'
    if '基石' in s: return '基石投资'
    return s.strip()

def classify_projects(proj_list):
    fully_exited, partial_exit, listed_unexited = [], [], []
    growth_unexited, cost_unexited, loss_unexited = [], [], []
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
        'fully_exited': fully_exited, 'partial_exit': partial_exit,
        'listed_unexited': listed_unexited, 'growth_unexited': growth_unexited,
        'cost_unexited': cost_unexited, 'loss_unexited': loss_unexited,
    }

# =====================================================================
# 2. LOAD EXISTING SUPPLEMENTED PPT
# =====================================================================
ppt_path = '/Users/oran/Desktop/临港科创投_AI二期子基金投资建议书_补充深度分析版.pptx'
prs = Presentation(ppt_path)
slide_w = prs.slide_width
slide_h = prs.slide_height
print(f"\nLoaded PPT: {len(prs.slides)} slides")

# =====================================================================
# 3. SLIDE BUILDING HELPERS
# =====================================================================
def add_bg_white(slide):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = WHITE_BG

def add_section_header(slide, title, subtitle=''):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(slide_w/914400), Inches(0.75))
    shape.fill.solid(); shape.fill.fore_color.rgb = ACCENT_DARK; shape.line.fill.background()
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0.75), Inches(slide_w/914400), Inches(0.03))
    line.fill.solid(); line.fill.fore_color.rgb = ACCENT_BLUE; line.line.fill.background()
    txBox = slide.shapes.add_textbox(Inches(0.5), Inches(0.12), Inches(12), Inches(0.5))
    p = txBox.text_frame.paragraphs[0]
    p.text = title; p.font.size = Pt(20); p.font.bold = True; p.font.color.rgb = WHITE; p.font.name = 'Microsoft YaHei'
    if subtitle:
        txBox2 = slide.shapes.add_textbox(Inches(0.5), Inches(0.48), Inches(12), Inches(0.25))
        p2 = txBox2.text_frame.paragraphs[0]
        p2.text = subtitle; p2.font.size = Pt(9); p2.font.color.rgb = RGBColor(0xAA, 0xB5, 0xC5); p2.font.name = 'Microsoft YaHei'

def add_kpi(slide, left, top, w, h, label, value, val_color=DARK_TEXT):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(w), Inches(h))
    shape.fill.solid(); shape.fill.fore_color.rgb = LIGHT_BG_SECTION
    shape.line.color.rgb = RGBColor(0xDD, 0xE2, 0xE8); shape.line.width = Pt(0.5)
    txBox = slide.shapes.add_textbox(Inches(left + 0.08), Inches(top + 0.05), Inches(w - 0.16), Inches(0.38))
    p = txBox.text_frame.paragraphs[0]
    p.text = str(value); p.font.size = Pt(17); p.font.bold = True; p.font.color.rgb = val_color
    p.font.name = 'Microsoft YaHei'; p.alignment = PP_ALIGN.CENTER
    txBox2 = slide.shapes.add_textbox(Inches(left + 0.08), Inches(top + h - 0.35), Inches(w - 0.16), Inches(0.28))
    p2 = txBox2.text_frame.paragraphs[0]
    p2.text = str(label); p2.font.size = Pt(8); p2.font.color.rgb = MEDIUM_TEXT
    p2.font.name = 'Microsoft YaHei'; p2.alignment = PP_ALIGN.CENTER

def add_basic_table(slide, left, top, col_widths, headers, rows, font_size=8, header_size=8, row_height=0.3):
    n_rows = len(rows) + 1; n_cols = len(headers); total_w = sum(col_widths)
    tbl_shape = slide.shapes.add_table(n_rows, n_cols, Inches(left), Inches(top), Inches(total_w), Inches(row_height * n_rows))
    tbl = tbl_shape.table
    for i, w in enumerate(col_widths): tbl.columns[i].width = Inches(w)
    for i, h in enumerate(headers):
        cell = tbl.cell(0, i); cell.text = str(h) if h else ''
        cell.fill.solid(); cell.fill.fore_color.rgb = TABLE_HEADER_BG
        cell.margin_left = Pt(3); cell.margin_right = Pt(3); cell.margin_top = Pt(2); cell.margin_bottom = Pt(2)
        for p in cell.text_frame.paragraphs:
            p.font.size = Pt(header_size); p.font.bold = True; p.font.color.rgb = WHITE
            p.font.name = 'Microsoft YaHei'; p.alignment = PP_ALIGN.CENTER
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            cell = tbl.cell(r + 1, c); cell.text = str(val) if val is not None else ''
            cell.margin_left = Pt(3); cell.margin_right = Pt(3); cell.margin_top = Pt(1); cell.margin_bottom = Pt(1)
            cell.fill.solid()
            cell.fill.fore_color.rgb = TABLE_ROW_ALT if r % 2 == 0 else WHITE_BG
            for p in cell.text_frame.paragraphs:
                p.font.size = Pt(font_size); p.font.name = 'Microsoft YaHei'; p.font.color.rgb = DARK_TEXT
                p.alignment = PP_ALIGN.CENTER
                text = str(val).strip()
                if text.endswith('x'):
                    try:
                        if float(text.replace('x','')) >= 2.0: p.font.color.rgb = ACCENT_GREEN; p.font.bold = True
                        elif float(text.replace('x','')) < 0.99: p.font.color.rgb = ACCENT_RED
                    except: pass
    return tbl

def add_summary_bar(slide, left, top, width, text, color=ACCENT_BLUE):
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(0.3))
    p = txBox.text_frame.paragraphs[0]
    p.text = text; p.font.size = Pt(10); p.font.bold = True; p.font.color.rgb = color; p.font.name = 'Microsoft YaHei'

def add_footer_line(slide, text):
    txBox = slide.shapes.add_textbox(Inches(0.5), Inches(7.1), Inches(12), Inches(0.25))
    p = txBox.text_frame.paragraphs[0]
    p.text = text; p.font.size = Pt(7); p.font.color.rgb = SUBTLE_GRAY; p.font.name = 'Microsoft YaHei'

# =====================================================================
# 4. BUILD 5 SLIDES FOR A FUND
# =====================================================================
def build_fund_detail_slides(prs, fund_key, proj_list, meta):
    classified = classify_projects(proj_list)
    n = len(proj_list)
    total_inv = sum(p['invest_amt'] for p in proj_list)
    avg_inv = total_inv / n if n > 0 else 0

    r1 = [p for p in proj_list if p['invest_amt'] < 1000]
    r2 = [p for p in proj_list if 1000 <= p['invest_amt'] < 3000]
    r3 = [p for p in proj_list if 3000 <= p['invest_amt'] < 5000]
    r4 = [p for p in proj_list if p['invest_amt'] >= 5000]

    stage_counts = {}
    for p in proj_list:
        sk = classify_stage(p['round'])
        stage_counts[sk] = stage_counts.get(sk, 0) + 1

    ind_counts = {}
    for p in proj_list:
        ind_counts[p['industry']] = ind_counts.get(p['industry'], 0) + 1

    slides_list = []

    # ===== P1: Fund Overview =====
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg_white(s)
    add_section_header(s, f'附：{fund_key}基金直投深度业绩分析 — 基金概况',
                       f'{meta["full_name"]} | 设立：{meta["established"]} | 类型：{meta["type"]} | 期限：{meta["term"]}')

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
        add_kpi(s, 0.3 + i * 1.58, 0.95, 1.45, 0.7, label, val, color)

    add_kpi(s, 0.3, 1.78, 1.45, 0.6, '跟踪项目数', str(n), ACCENT_BLUE)
    add_kpi(s, 1.88, 1.78, 1.45, 0.6, '直投总规模', f'{total_inv/10000:.2f}亿', ACCENT_ORANGE)
    add_kpi(s, 3.46, 1.78, 1.45, 0.6, '单笔平均投资', f'{avg_inv:,.0f}万', DARK_TEXT)

    txBox = s.shapes.add_textbox(Inches(5.3), Inches(1.78), Inches(3), Inches(0.25))
    p = txBox.text_frame.paragraphs[0]
    p.text = '投资金额分布'; p.font.size = Pt(12); p.font.bold = True; p.font.color.rgb = DARK_TEXT; p.font.name = 'Microsoft YaHei'

    range_data = [
        ('<1,000万', len(r1), len(r1)/n*100 if n>0 else 0, ACCENT_BLUE),
        ('1,000-3,000万', len(r2), len(r2)/n*100 if n>0 else 0, ACCENT_BLUE),
        ('3,000-5,000万', len(r3), len(r3)/n*100 if n>0 else 0, ACCENT_ORANGE),
        ('≥5,000万', len(r4), len(r4)/n*100 if n>0 else 0, ACCENT_RED),
    ]
    for i, (label, cnt, pct, color) in enumerate(range_data):
        y = 2.1 + i * 0.38
        txL = s.shapes.add_textbox(Inches(5.3), Inches(y), Inches(1.5), Inches(0.22))
        pL = txL.text_frame.paragraphs[0]
        pL.text = label; pL.font.size = Pt(8); pL.font.color.rgb = MEDIUM_TEXT; pL.font.name = 'Microsoft YaHei'
        bar_w = max(0.1, pct / 100 * 6.0)
        bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.6), Inches(y + 0.02), Inches(bar_w), Inches(0.22))
        bar.fill.solid(); bar.fill.fore_color.rgb = color; bar.line.fill.background()
        txV = s.shapes.add_textbox(Inches(6.6 + bar_w + 0.05), Inches(y), Inches(1.3), Inches(0.22))
        pV = txV.text_frame.paragraphs[0]
        pV.text = f'{cnt}个 ({pct:.1f}%)'; pV.font.size = Pt(8); pV.font.color.rgb = DARK_TEXT; pV.font.name = 'Microsoft YaHei'

    txS = s.shapes.add_textbox(Inches(0.3), Inches(2.6), Inches(5), Inches(0.25))
    pS = txS.text_frame.paragraphs[0]
    pS.text = '投资阶段分布'; pS.font.size = Pt(12); pS.font.bold = True; pS.font.color.rgb = DARK_TEXT; pS.font.name = 'Microsoft YaHei'
    stage_items = sorted(stage_counts.items(), key=lambda x: -x[1])
    add_basic_table(s, 0.3, 2.9, [2.8, 1.0, 1.0], ['阶段', '项目数', '占比'],
                    [[sk, f'{cnt}个', f'{cnt/n*100:.1f}%'] for sk, cnt in stage_items], font_size=7.5)

    txI = s.shapes.add_textbox(Inches(5.3), 2.6, Inches(5), Inches(0.25))
    pI = txI.text_frame.paragraphs[0]
    pI.text = '行业分布'; pI.font.size = Pt(12); pI.font.bold = True; pI.font.color.rgb = DARK_TEXT; pI.font.name = 'Microsoft YaHei'
    ind_items = sorted(ind_counts.items(), key=lambda x: -x[1])
    add_basic_table(s, 5.3, 2.9, [2.8, 1.0, 1.0], ['行业', '项目数', '占比'],
                    [[ind, f'{cnt}个', f'{cnt/n*100:.1f}%'] for ind, cnt in ind_items], font_size=7.5)

    txE = s.shapes.add_textbox(Inches(0.3), Inches(5.2), Inches(5), Inches(0.25))
    pE = txE.text_frame.paragraphs[0]
    pE.text = '项目退出与估值状态概览'; pE.font.size = Pt(12); pE.font.bold = True; pE.font.color.rgb = DARK_TEXT; pE.font.name = 'Microsoft YaHei'
    add_basic_table(s, 0.3, 5.5, [3.2, 1.0, 1.0], ['状态分类', '项目数', '占比'],
        [['已全部退出', str(len(classified['fully_exited'])), f'{len(classified["fully_exited"])/n*100:.1f}%' if n>0 else '0%'],
         ['已部分退出', str(len(classified['partial_exit'])), f'{len(classified["partial_exit"])/n*100:.1f}%' if n>0 else '0%'],
         ['已上市未退出', str(len(classified['listed_unexited'])), f'{len(classified["listed_unexited"])/n*100:.1f}%' if n>0 else '0%'],
         ['未退出·估值增长(>1.05x)', str(len(classified['growth_unexited'])), f'{len(classified["growth_unexited"])/n*100:.1f}%' if n>0 else '0%'],
         ['未退出·成本法(≈1.0x)', str(len(classified['cost_unexited'])), f'{len(classified["cost_unexited"])/n*100:.1f}%' if n>0 else '0%'],
         ['未退出·亏损/减值(<0.99x)', str(len(classified['loss_unexited'])), f'{len(classified["loss_unexited"])/n*100:.1f}%' if n>0 else '0%']], font_size=8)

    add_summary_bar(s, 0.3, 6.6, 12, f'★ 明星项目：{meta["star_projects"]}', ACCENT_BLUE)
    add_footer_line(s, f'数据基准日：2026年3月31日（未审数）| 项目明细来自管理人附表2 | 机密材料')
    slides_list.append(s)

    # ===== P2: Heavy Position =====
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg_white(s)
    top_n = min(10, n)
    top_items = sorted(proj_list, key=lambda x: -x['invest_amt'])[:top_n]
    top_total = sum(x['invest_amt'] for x in top_items)
    add_section_header(s, f'附：{fund_key}基金 — 重仓项目（按投资金额排序）',
                       f'Top{top_n}合计投资{top_total/10000:.2f}亿，占直投总规模{top_total/total_inv*100:.0f}%' if total_inv>0 else '')
    top_rows = []
    for proj in top_items:
        exit_info = proj['exit_status']
        if '全部退出' in exit_info: exit_info = f'全部退出({proj["exit_method"]})' if proj['exit_method'] else '全部退出'
        elif '部分退出' in exit_info: exit_info = f'部分退出({proj["exit_method"]})' if proj['exit_method'] else '部分退出'
        irr_str = f'{proj["gross_IRR"]*100:.1f}%' if proj['gross_IRR'] != 0 else '-'
        val_str = f'{proj["latest_val"]:,.0f}万' if proj['latest_val'] > 0 else '-'
        rec_str = f'{proj["recovered"]:,.0f}万' if proj['recovered'] > 0 else '-'
        top_rows.append([proj['name'], proj['industry'], proj['round'], f'{proj["invest_amt"]:,.0f}万',
                        val_str, rec_str, f'{proj["MoC"]:.2f}x', irr_str, exit_info])
    add_basic_table(s, 0.2, 1.1, [1.1, 1.0, 1.4, 1.2, 1.3, 1.3, 0.9, 1.2, 2.0],
              ['项目', '行业', '投资轮次', '投资金额', '最新估值', '已回收金额', 'MoC', 'IRR(毛)', '退出状态'],
              top_rows, font_size=8.5, row_height=0.32)
    add_footer_line(s, f'数据基准日：2026年3月31日（未审数）| 机密材料')
    slides_list.append(s)

    # ===== P3: Exited/Listed =====
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg_white(s)
    exited_all = classified['fully_exited'] + classified['partial_exit'] + classified['listed_unexited']
    total_recovered = sum(x['recovered'] for x in exited_all)
    add_section_header(s, f'附：{fund_key}基金 — 已上市/已退出/部分退出项目',
                       f'共{len(exited_all)}个项目 | 已回收金额合计：{total_recovered/10000:.2f}亿')
    if exited_all:
        exit_rows = []
        for proj in sorted(exited_all, key=lambda x: -x['MoC']):
            method = proj['exit_method'] if proj['exit_method'] else ('二级持仓' if proj['current_round'] == 'IPO' else '-')
            irr_str = f'{proj["gross_IRR"]*100:.1f}%' if proj['gross_IRR'] != 0 else '-'
            val_str = f'{proj["latest_val"]:,.0f}万' if proj['latest_val'] > 0 else '-'
            rec_str = f'{proj["recovered"]:,.0f}万' if proj['recovered'] > 0 else '-'
            note = proj['impair_reason'] if proj['impair_reason'] else proj['note']
            exit_rows.append([proj['name'], proj['industry'], proj['round'], f'{proj["invest_amt"]:,.0f}万',
                            proj['invest_date'][:7] if proj['invest_date'] else '-', val_str, rec_str,
                            f'{proj["MoC"]:.2f}x', irr_str, method, note])
        add_basic_table(s, 0.2, 1.1, [1.0, 0.9, 1.2, 1.0, 0.8, 1.1, 1.1, 0.9, 1.1, 1.2, 1.3],
                  ['项目', '行业', '轮次', '投资金额', '投资时间', '最新估值', '已回收', 'MoC', 'IRR(毛)', '退出方式', '备注'],
                  exit_rows, font_size=7.8, row_height=0.28)
    else:
        txBox = s.shapes.add_textbox(Inches(0.5), Inches(2), Inches(12), Inches(0.5))
        p = txBox.text_frame.paragraphs[0]
        p.text = '暂无已上市/已退出/部分退出项目'; p.font.size = Pt(14); p.font.color.rgb = SUBTLE_GRAY; p.font.name = 'Microsoft YaHei'
    add_footer_line(s, f'数据基准日：2026年3月31日（未审数）| 含已完全减持更新数据(2026.7.8) | 机密材料')
    slides_list.append(s)

    # ===== P4: Growth =====
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg_white(s)
    growth = classified['growth_unexited']
    growth_total_inv = sum(x['invest_amt'] for x in growth)
    growth_total_val = sum(x['total_val'] for x in growth)
    add_section_header(s, f'附：{fund_key}基金 — 未退出但有估值增长项目（MoC > 1.05x）',
                       f'共{len(growth)}个项目 | 合计投资：{growth_total_inv/10000:.2f}亿 | 合计估值：{growth_total_val/10000:.2f}亿')
    if growth:
        growth_rows = []
        for proj in sorted(growth, key=lambda x: -x['MoC']):
            irr_str = f'{proj["gross_IRR"]*100:.1f}%' if proj['gross_IRR'] != 0 else '-'
            val_method = proj['val_method'].replace('融资（交易）价格调整法', '融资价格法').replace('融资（交易）价格法', '融资价格法').replace('市场乘数法', '可比公司法')
            lead = '领投' if '领投' in proj['lead_follow'] else ('跟投' if '跟投' in proj['lead_follow'] else '-')
            growth_rows.append([proj['name'], proj['industry'], proj['round'], lead, f'{proj["invest_amt"]:,.0f}万',
                              proj['invest_date'][:7] if proj['invest_date'] else '-', proj['current_round'],
                              f'{proj["latest_val"]:,.0f}万', f'{proj["MoC"]:.2f}x', irr_str, val_method])
        add_basic_table(s, 0.15, 1.1, [1.0, 0.85, 1.2, 0.5, 1.05, 0.8, 1.1, 1.1, 0.9, 1.1, 1.7],
                  ['项目', '行业', '投资轮次', '角色', '投资金额', '投资时间', '最新轮次', '最新估值', 'MoC', 'IRR(毛)', '估值方法'],
                  growth_rows, font_size=7.5, row_height=0.28)
    else:
        txBox = s.shapes.add_textbox(Inches(0.5), Inches(2), Inches(12), Inches(0.5))
        p = txBox.text_frame.paragraphs[0]
        p.text = '暂无符合条件的未退出有估值增长项目'; p.font.size = Pt(14); p.font.color.rgb = SUBTLE_GRAY; p.font.name = 'Microsoft YaHei'
    add_footer_line(s, f'数据基准日：2026年3月31日（未审数）| 机密材料')
    slides_list.append(s)

    # ===== P5: Other =====
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg_white(s)
    others = classified['cost_unexited'] + classified['loss_unexited']
    others_total_inv = sum(x['invest_amt'] for x in others)
    add_section_header(s, f'附：{fund_key}基金 — 其他项目（成本法/亏损/减值）',
                       f'共{len(others)}个项目 | 合计投资：{others_total_inv/10000:.2f}亿 | 成本法{len(classified["cost_unexited"])}个 | 亏损/减值{len(classified["loss_unexited"])}个')
    if others:
        other_rows = []
        for proj in sorted(others, key=lambda x: x['MoC']):
            status = '⚠ 亏损/减值' if proj['MoC'] < 0.99 else '成本法(新投)'
            irr_str = f'{proj["gross_IRR"]*100:.1f}%' if proj['gross_IRR'] != 0 else '-'
            note = proj['impair_reason'] if proj['impair_reason'] else (proj['note'] if proj['note'] else '近期新投')
            other_rows.append([proj['name'], proj['industry'], proj['round'], f'{proj["invest_amt"]:,.0f}万',
                             proj['invest_date'][:7] if proj['invest_date'] else '-', proj['current_round'],
                             f'{proj["latest_val"]:,.0f}万', f'{proj["MoC"]:.2f}x', irr_str, status, note])
        add_basic_table(s, 0.15, 1.1, [0.95, 0.85, 1.2, 1.0, 0.8, 1.1, 1.05, 0.85, 1.0, 1.0, 1.7],
                  ['项目', '行业', '轮次', '投资金额', '投资时间', '最新轮次', '最新估值', 'MoC', 'IRR(毛)', '状态', '说明'],
                  other_rows, font_size=7.3, row_height=0.27)
    else:
        txBox = s.shapes.add_textbox(Inches(0.5), Inches(2), Inches(12), Inches(0.5))
        p = txBox.text_frame.paragraphs[0]
        p.text = '暂无成本法/亏损项目'; p.font.size = Pt(14); p.font.color.rgb = SUBTLE_GRAY; p.font.name = 'Microsoft YaHei'
    add_footer_line(s, f'数据基准日：2026年3月31日（未审数）| 成本法项目多为新投，估值尚未更新 | 机密材料')
    slides_list.append(s)

    return slides_list

# =====================================================================
# 5. BUILD NEW SLIDES & INSERT
# =====================================================================

# Build slides for 3 funds
print("\nBuilding 智兆一期 slides...")
zz1_slides = build_fund_detail_slides(prs, '智兆一期', zz1, FUND_META['智兆一期'])
print(f"  智兆一期: {len(zz1_slides)} slides")

print("Building 通临智创 slides...")
tc_slides = build_fund_detail_slides(prs, '通临智创', tc, FUND_META['通临智创'])
print(f"  通临智创: {len(tc_slides)} slides")

print("Building 南通基金 slides...")
nt_slides = build_fund_detail_slides(prs, '南通基金', nt, FUND_META['南通基金'])
print(f"  南通基金: {len(nt_slides)} slides")

# Now reorder: the new 15 slides are at the end. We need to insert them after slide 6.
# Current structure: [1-39 existing] + [15 new]
# Target: 1-6 orig, 7-11 zz1, 12-16 tc, 17-21 nt, 22+ rest (shifted)

total_slides = len(prs.slides)
print(f"\nTotal slides after building: {total_slides}")

presentation_xml = prs.part._element
sldIdLst = presentation_xml.find(qn('p:sldIdLst'))
all_entries = list(sldIdLst)

orig_count = total_slides - 15  # 15 new slides at end
orig_entries = all_entries[:orig_count]
new_entries = all_entries[orig_count:]

zz1_entries = new_entries[:5]
tc_entries = new_entries[5:10]
nt_entries = new_entries[10:15]

# Build new order:
# 0-5: original 1-6
# 6-10: zz1 (5 slides)
# 11-15: tc (5 slides)
# 16-20: nt (5 slides)
# 21+: original 7 onwards

new_order = []
for i, entry in enumerate(orig_entries):
    new_order.append(entry)
    if i == 5:  # After original slide 6 (0-indexed)
        for e in zz1_entries:
            new_order.append(e)
        for e in tc_entries:
            new_order.append(e)
        for e in nt_entries:
            new_order.append(e)

# Clear and re-add
for entry in all_entries:
    sldIdLst.remove(entry)
for entry in new_order:
    sldIdLst.append(entry)

# =====================================================================
# 6. SAVE
# =====================================================================
output_path = '/Users/oran/Desktop/临港科创投_AI二期子基金投资建议书_完整深度分析版.pptx'
prs.save(output_path)

print(f'\nSaved to: {output_path}')
print(f'Total slides: {len(prs.slides)} (original 29 + 25 new detail slides)')
print(f'\nSlide structure:')
print(f'  1-6:   Original slides (执行摘要~历史基金业绩)')
print(f'  7-11:  [NEW] 智兆一期深度分析 (5 pages)')
print(f'  12-16: [NEW] 通临智创深度分析 (5 pages)')
print(f'  17-21: [NEW] 南通基金深度分析 (5 pages)')
print(f'  22-35: Original slides 7-20 (明星项目~投资建议)')
print(f'  36-40: [NEW] 智兆二期深度分析 (5 pages)')
print(f'  41:    Original slide (AI一期概要)')
print(f'  42-46: [NEW] AI一期深度分析 (5 pages)')
print(f'  47-54: Original slides (投后赋能~结尾)')
print('Done!')
