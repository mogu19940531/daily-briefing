"""
Export 2026 H1 Consumer M&A Analysis to Word document with formatted tables.
"""

from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
import os

doc = Document()

# ---- Page setup ----
section = doc.sections[0]
section.orientation = WD_ORIENT.LANDSCAPE
section.page_width = Cm(29.7)
section.page_height = Cm(21.0)
section.left_margin = Cm(2.0)
section.right_margin = Cm(2.0)
section.top_margin = Cm(1.5)
section.bottom_margin = Cm(1.5)

# ---- Styles ----
style = doc.styles['Normal']
font = style.font
font.name = '微软雅黑'
font.size = Pt(10)
style.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

# Helper functions
def set_cell_shading(cell, color):
    """Set cell background color"""
    shading_elm = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color}"/>')
    cell._tc.get_or_add_tcPr().append(shading_elm)

def set_cell_border(cell, **kwargs):
    """Set cell borders"""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = parse_xml(f'<w:tcBorders {nsdecls("w")}/>')
    for edge, val in kwargs.items():
        element = parse_xml(
            f'<w:{edge} {nsdecls("w")} w:val="{val.get("val", "single")}" '
            f'w:sz="{val.get("sz", "4")}" '
            f'w:color="{val.get("color", "B0B0B0")}" '
            f'w:space="0"/>'
        )
        tcBorders.append(element)
    tcPr.append(tcBorders)

def add_styled_table(doc, headers, rows, col_widths=None, header_color="2C3E50"):
    """Add a professionally styled table"""
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True

    # Header row
    for i, header in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = ''
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(str(header))
        run.bold = True
        run.font.size = Pt(9)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        run.font.name = '微软雅黑'
        run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
        set_cell_shading(cell, header_color)

    # Data rows
    for r_idx, row_data in enumerate(rows):
        for c_idx, cell_text in enumerate(row_data):
            cell = table.rows[r_idx + 1].cells[c_idx]
            cell.text = ''
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_idx > 0 else WD_ALIGN_PARAGRAPH.LEFT
            run = p.add_run(str(cell_text))
            run.font.size = Pt(8.5)
            run.font.name = '微软雅黑'
            run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            # Alternate row shading
            if r_idx % 2 == 0:
                set_cell_shading(cell, "F8F9FA")

    # Set header row height
    for row in table.rows:
        row.height = Cm(0.65)

    return table

def add_title(doc, text, level=1):
    """Add section title"""
    heading = doc.add_heading(text, level=level)
    for run in heading.runs:
        run.font.name = '微软雅黑'
        run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    return heading

def add_paragraph_text(doc, text):
    """Add styled paragraph"""
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.size = Pt(9)
    run.font.name = '微软雅黑'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    return p

def add_separator(doc):
    """Add a visual separator"""
    p = doc.add_paragraph()
    p.space_before = Pt(2)
    p.space_after = Pt(2)
    return p

# ================================================================
# DOCUMENT CONTENT
# ================================================================

# Cover title
title = doc.add_heading('2026 年上半年中国消费行业并购市场分析', level=0)
for run in title.runs:
    run.font.name = '微软雅黑'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    run.font.color.rgb = RGBColor(0x2C, 0x3E, 0x50)

add_paragraph_text(doc, '数据来源：2025年1月至2026年7月中国市场消费行业并购交易清单（500笔交易）')
add_paragraph_text(doc, '分析日期：2026年7月12日')
add_separator(doc)

# ================================================================
# 一、整体市场趋势
# ================================================================
add_title(doc, '一、整体市场交易量及金额趋势', level=1)

add_paragraph_text(doc, '核心判断：2026上半年消费并购市场明显降温。交易数量环比下降近20%，总披露金额环比大幅下降39.4%，平均交易规模也从8.69亿降至6.69亿。市场从"量价齐升"转入"缩量调整"阶段。')

add_separator(doc)

headers_1 = ['指标', '2025 H1', '2025 H2', '2026 H1', '环比变化 (vs 2025 H2)']
rows_1 = [
    ['交易数量（笔）', '165', '182', '146', '-19.8%'],
    ['披露金额交易数（笔）', '120', '140', '110', '-21.4%'],
    ['总披露金额（亿 CNY）', '884.9', '1,216.0', '736.4', '-39.4%'],
    ['平均单笔金额（亿 CNY）', '7.37', '8.69', '6.69', '-23.0%'],
    ['500笔总披露金额（亿 CNY）', '—', '—', '5,719.7', '—'],
    ['全周期披露金额交易占比', '—', '—', '374/500 (74.8%)', '—'],
]
add_styled_table(doc, headers_1, rows_1, header_color="2C3E50")
add_separator(doc)

# ================================================================
# 二、细分赛道活跃度
# ================================================================
add_title(doc, '二、2026 H1 各细分赛道活跃度及代表性交易', level=1)

add_title(doc, '2.1 各赛道交易量与金额汇总', level=2)

headers_2 = ['赛道', '交易笔数', '占比', '披露金额（亿 CNY）', '活跃度评级']
rows_2 = [
    ['餐饮/食品饮料', '48', '32.9%', '255.8', '🔥🔥🔥 最活跃'],
    ['零售/电商/分销', '25', '17.1%', '75.1', '🔥🔥 活跃'],
    ['服饰/时尚/运动', '22', '15.1%', '195.3', '🔥🔥🔥 大额集中'],
    ['汽车出行', '22', '15.1%', '88.7', '🔥🔥 活跃'],
    ['其他消费', '16', '11.0%', '88.4', '🔥 一般'],
    ['家电/3C电子', '6', '4.1%', '22.9', '🔹 平稳'],
    ['家居/家具/家装', '2', '1.4%', '5.6', '❄️ 冷清'],
    ['医疗/健康/保健', '1', '0.7%', '3.6', '❄️ 冷清'],
    ['宠物', '1', '0.7%', '0.7', '❄️ 冷清'],
    ['物流/供应链', '1', '0.7%', '0.4', '❄️ 冷清'],
    ['媒体/文娱', '1', '0.7%', '0.0', '❄️ 冷清'],
    ['酒店/旅游/娱乐', '1', '0.7%', '0.0', '❄️ 冷清'],
    ['合计', '146', '100%', '736.4', '—'],
]
add_styled_table(doc, headers_2, rows_2, header_color="2C3E50")
add_separator(doc)

# ================================================================
# 2.2 餐饮/食品饮料
# ================================================================
add_title(doc, '2.2 餐饮/食品饮料 — 代表交易', level=2)

headers_food = ['日期', '交易内容', '金额（亿 CNY）', '战略解读']
rows_food = [
    ['2026-06-16', '百胜中国 100% 收购必胜客中国业务', '81.2', 'Yum! Brands 剥离中国资产，百胜中国完全独立运营'],
    ['2026-02-05', '美团 100% 收购叮咚买菜', '49.8', '即时零售整合加速，美团补强生鲜供应链'],
    ['2026-01-02', '仁怀酱酒集团 45% 股权转让', '35.4', '白酒赛道大额交易，国资整合'],
    ['2026-01-20', 'FountainVest 收购吉祥馄饨 92%', '16.8', 'PE 抄底连锁餐饮，押注快餐刚需赛道'],
    ['2026-04-22', '张海国收购万辰食品 5.5%', '17.3', '个人投资者加码食品供应链'],
    ['2026-03-10', '佳沃集团收购鑫荣懋 4.87%', '4.2', '农产品/水果供应链上下游整合'],
]
add_styled_table(doc, headers_food, rows_food)
add_separator(doc)

# ================================================================
# 2.3 服饰/时尚/运动
# ================================================================
add_title(doc, '2.3 服饰/时尚/运动 — 代表交易', level=2)

headers_fashion = ['日期', '交易内容', '金额（亿 CNY）', '战略解读']
rows_fashion = [
    ['2026-01-27', '安踏体育收购 PUMA SE 29.06% 股权', '124.4', '🔥 年度最大交易！安踏全球化战略里程碑，继 FILA、始祖鸟后再下一城'],
    ['2026-01-19', '中免集团收购 DFS 中国旅游零售业务 100%', '20.5', '免税龙头整合旅游零售渠道'],
    ['2026-02-09', 'Playboy 中国业务 50% 股权出售', '8.5', '品牌授权资产流转'],
    ['2026-03-27', '浙江展川品牌管理收购佛山星期六鞋业 100%', '4.5', '女鞋品牌资产整合'],
    ['2026-04-14', '浙江RGB纺织收购绍兴裕博新材料 100%', '4.3', '纺织面料上游整合'],
]
add_styled_table(doc, headers_fashion, rows_fashion)
add_separator(doc)

# ================================================================
# 2.4 零售/电商
# ================================================================
add_title(doc, '2.4 零售/电商/分销 — 代表交易', level=2)

headers_retail = ['日期', '交易内容', '金额（亿 CNY）', '战略解读']
rows_retail = [
    ['2026-01-01', '杭州拼便宜网络收购嘉亨家化 50.8%', '23.3', '电商代运营向上游品牌延伸'],
    ['2026-01-15', '玛氏箭牌收购益海嘉里家乐氏 50%', '4.2', '跨国食品巨头在华合资整合'],
    ['2026-04-09', '东方新民控股收购来伊份 10%', '3.8', '休闲零食渠道价值重估'],
    ['2026-01-28', '杭州拼便宜网络收购春都食品 63.03%', '2.5', '电商平台向上游食品制造渗透'],
    ['2026-01-14', '杭州景祺电子收购银川新华商业 10%', '2.9', '区域零售渠道整合'],
]
add_styled_table(doc, headers_retail, rows_retail)
add_separator(doc)

# ================================================================
# 2.5 汽车出行
# ================================================================
add_title(doc, '2.5 汽车出行 — 代表交易', level=2)

headers_auto = ['日期', '交易内容', '金额（亿 CNY）', '战略解读']
rows_auto = [
    ['2026-03-31', 'TCL 电子收购索尼家庭娱乐业务 51%', '32.6', '中国消费电子出海标杆，反向整合日本品牌'],
    ['2026-01-14', '国药集团收购山东药玻 23.08%', '32.4', '医药包装供应链整合'],
    ['2026-01-10', '圆通速递收购北京万佳高科技 100%', '3.0', '快递物流跨界汽车科技'],
    ['2026-01-10', '贝卡尔特收购中国贝卡尔特钢帘线 10%', '1.6', '外资加码在华汽车零部件产能'],
]
add_styled_table(doc, headers_auto, rows_auto)
add_separator(doc)

# ================================================================
# 三、出境/入境消费并购
# ================================================================
add_title(doc, '三、出境/入境消费并购代表交易', level=1)

add_paragraph_text(doc, '统计期内共 44 笔出境交易（中国买海外）、20 笔入境交易（海外买中国）。中国资本出海明显强于外资入境。德国是最热门目的地（Top 8 中 4 笔在德国）。')

add_title(doc, '3.1 出境代表交易（中国 → 海外）', level=2)

headers_out = ['日期', '交易内容', '金额（亿 CNY）', '目标国家', '战略意义']
rows_out = [
    ['2025-07-24', '京东 100% 收购 Ceconomy AG', '339.6', '德国', '京东最大海外并购，欧洲消费电子零售版图'],
    ['2026-01-27', '安踏体育 29.06% 入股 PUMA SE', '124.4', '德国', '继 FILA、始祖鸟后再下一城，全球化关键一步'],
    ['2026-03-31', 'TCL 电子收购索尼家庭娱乐 51% + 索尼马来西亚', '32.6', '日本/马来西亚', '反向整合日系品牌，东南亚制造布局'],
    ['2025-12-10', '深圳 PICEA 机器人收购 iRobot 100%', '26.6', '美国', '扫地机器人全球龙头被中国收购'],
    ['2025-04-10', '安踏体育收购 Jack Wolfskin 100%', '21.3', '德国', '户外品牌矩阵完善'],
    ['2025-06-06', '佳禾智能收购拜亚动力 100%', '10.0', '德国', '老牌德国耳机品牌入华'],
    ['2026-03-31', '林斌个人收购迈阿密海豚队 1% 股权', '8.6', '美国', '个人体育 IP 投资'],
    ['2026-03-17', '青岛酷特智能收购 apM Group 东大门女装 50%', '5.0', '韩国', '服装定制企业出海韩国时尚'],
]
add_styled_table(doc, headers_out, rows_out)
add_separator(doc)

add_title(doc, '3.2 入境代表交易（海外 → 中国）', level=2)

headers_in = ['日期', '交易内容', '金额（亿 CNY）', '来源国家', '战略解读']
rows_in = [
    ['2025-04-21', '正大食品收购卜蜂国际 23.8%', '80.3', '泰国', '正大系内部重组，非典型入境交易'],
    ['2025-06-06', 'Quartzsea Acquisition 收购 Broadway Technology 100%', '37.3', '美国', 'SPAC 跨境反向并购'],
    ['2025-02-18', 'Restaurant Brands 收购汉堡王中国股权', '11.5', '美国', '餐饮品牌方收回中国运营权'],
    ['2025-03-19', '三井物产收购天津德瑞特种业 34%', '4.9', '日本', '种子/农业领域日资持续加注'],
    ['2025-10-28', 'Amaneos SE 收购和承汽车配件 67%', '1.8', '德国', '汽车零部件外资在华整合'],
]
add_styled_table(doc, headers_in, rows_in)
add_separator(doc)

# ================================================================
# 四、2026 H1 重磅交易 TOP 10
# ================================================================
add_title(doc, '四、2026 H1 重磅交易 TOP 10', level=1)

headers_top = ['排名', '日期', '交易内容', '金额（亿 CNY）', '所属赛道']
rows_top = [
    ['1', '2026-01-27', '安踏体育收购 PUMA SE 29.06%', '124.4', '服饰/时尚/运动'],
    ['2', '2026-06-16', '百胜中国收购必胜客中国 100%', '81.2', '餐饮/食品饮料'],
    ['3', '2026-02-05', '美团收购叮咚买菜 100%', '49.8', '餐饮/食品饮料'],
    ['4', '2026-01-02', '仁怀酱酒集团 45% 股权转让', '35.4', '其他消费'],
    ['5', '2026-03-31', 'TCL 电子收购索尼家庭娱乐 51%', '32.6', '汽车出行'],
    ['6', '2026-01-14', '国药集团收购山东药玻 23.08%', '32.4', '汽车出行'],
    ['7', '2026-01-01', '拼便宜网络收购嘉亨家化 50.8%', '23.3', '零售/电商/分销'],
    ['8', '2026-01-19', '中免集团收购 DFS 中国旅游零售 100%', '20.5', '服饰/时尚/运动'],
    ['9', '2026-04-22', '张海国收购万辰食品集团 5.5%', '17.3', '餐饮/食品饮料'],
    ['10', '2026-01-20', 'FountainVest 收购吉祥馄饨 92%', '16.8', '餐饮/食品饮料'],
]
add_styled_table(doc, headers_top, rows_top)
add_separator(doc)

# ================================================================
# 五、总结判断
# ================================================================
add_title(doc, '五、总结判断', level=1)

summary_items = [
    ('1. 缩量调整', '2026 H1 消费并购市场从 2025 年高位回落，交易量下降 19.8%，金额下降 39.4%，市场进入理性期。宏观经济不确定性及二级市场估值回调是主因。'),
    ('2. 餐饮食品最热', '交易数量最多（48 笔，占 33%），美团-叮咚、百胜中国-必胜客等大型整合交易集中，反映刚需消费的防御性价值。'),
    ('3. 出海是主线', '44 笔出境 vs 20 笔入境。安踏-PUMA（124.4亿）、京东-Ceconomy（339.6亿）、TCL-索尼（32.6亿）展现中国消费企业全球化野心。德国为最热门目的地。'),
    ('4. 小而美趋势', '平均交易规模从 8.69 亿降至 6.69 亿，市场偏好中小型战略并购而非大型杠杆收购。'),
    ('5. 赛道分化明显', '餐饮食品、服饰运动保持活跃；家居、教育、旅游等可选消费赛道几乎冰封。'),
]

for title_text, content in summary_items:
    p = doc.add_paragraph()
    run_title = p.add_run(title_text + '：')
    run_title.bold = True
    run_title.font.size = Pt(10)
    run_title.font.name = '微软雅黑'
    run_title._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    run_title.font.color.rgb = RGBColor(0x2C, 0x3E, 0x50)
    run_content = p.add_run(content)
    run_content.font.size = Pt(9)
    run_content.font.name = '微软雅黑'
    run_content._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

# ---- Save ----
output_path = '/Users/oran/Documents/cc/2026H1_中国消费并购市场分析.docx'
doc.save(output_path)
print(f'✅ Word 文档已导出: {output_path}')
print(f'   包含 {len(doc.tables)} 个格式化表格')
