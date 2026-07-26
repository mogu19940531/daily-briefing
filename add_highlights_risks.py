#!/usr/bin/env python3
"""
在完整深度分析版PPT中插入：
- 投资亮点深度分析（3页）→ 机构亮点(slide 41)之后
- 投资风险深度分析（3页）→ 风险提示(slide 42)之后
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu, Cm
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
import textwrap

# =====================================================================
# 0. LOAD PPT
# =====================================================================
ppt_path = '/Users/oran/Desktop/临港科创投_AI二期子基金投资建议书_完整深度分析版.pptx'
prs = Presentation(ppt_path)
print(f"Loaded: {len(prs.slides)} slides")

# =====================================================================
# 1. STYLING
# =====================================================================
WHITE_BG = RGBColor(0xFF, 0xFF, 0xFF)
DARK_TEXT = RGBColor(0x1A, 0x1A, 0x2E)
MEDIUM_TEXT = RGBColor(0x33, 0x33, 0x44)
LIGHT_BG = RGBColor(0xF0, 0xF4, 0xF8)
ACCENT_BLUE = RGBColor(0x1E, 0x5C, 0xB8)
ACCENT_DARK = RGBColor(0x0D, 0x2B, 0x55)
ACCENT_GREEN = RGBColor(0x16, 0xA0, 0x54)
ACCENT_RED = RGBColor(0xD0, 0x2E, 0x2E)
ACCENT_ORANGE = RGBColor(0xE0, 0x7A, 0x1B)
ACCENT_GOLD = RGBColor(0xD4, 0x8B, 0x2C)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
SUBTLE_GRAY = RGBColor(0x88, 0x8B, 0x92)
TABLE_HEADER_BG = RGBColor(0x1A, 0x2D, 0x50)
TABLE_ROW_ALT = RGBColor(0xF5, 0xF7, 0xFA)

def add_bg_white(slide):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = WHITE_BG

def add_section_header(slide, title, subtitle=''):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.75))
    shape.fill.solid(); shape.fill.fore_color.rgb = ACCENT_DARK; shape.line.fill.background()
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0.75), Inches(13.333), Inches(0.03))
    line.fill.solid(); line.fill.fore_color.rgb = ACCENT_BLUE; line.line.fill.background()
    txBox = slide.shapes.add_textbox(Inches(0.5), Inches(0.12), Inches(12), Inches(0.5))
    p = txBox.text_frame.paragraphs[0]
    p.text = title; p.font.size = Pt(20); p.font.bold = True; p.font.color.rgb = WHITE; p.font.name = 'Microsoft YaHei'
    if subtitle:
        txBox2 = slide.shapes.add_textbox(Inches(0.5), Inches(0.48), Inches(12), Inches(0.25))
        p2 = txBox2.text_frame.paragraphs[0]
        p2.text = subtitle; p2.font.size = Pt(9); p2.font.color.rgb = RGBColor(0xAA, 0xB5, 0xC5); p2.font.name = 'Microsoft YaHei'

def add_footer(slide, text='机密材料 | 基于管理人提供数据及访谈的综合分析'):
    txBox = slide.shapes.add_textbox(Inches(0.5), Inches(7.1), Inches(12), Inches(0.25))
    p = txBox.text_frame.paragraphs[0]
    p.text = text; p.font.size = Pt(7); p.font.color.rgb = SUBTLE_GRAY; p.font.name = 'Microsoft YaHei'

def add_highlight_card(slide, left, top, w, h, number, title, body_lines, border_color=ACCENT_BLUE):
    """A card with numbered title and bullet points"""
    # Card background
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(w), Inches(h))
    shape.fill.solid(); shape.fill.fore_color.rgb = WHITE_BG
    shape.line.color.rgb = border_color; shape.line.width = Pt(1.5)

    # Number circle
    circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(left + 0.1), Inches(top + 0.1), Inches(0.4), Inches(0.4))
    circle.fill.solid(); circle.fill.fore_color.rgb = border_color; circle.line.fill.background()
    tf = circle.text_frame; tf.word_wrap = False
    p = tf.paragraphs[0]
    p.text = str(number); p.font.size = Pt(14); p.font.bold = True; p.font.color.rgb = WHITE
    p.font.name = 'Microsoft YaHei'; p.alignment = PP_ALIGN.CENTER

    # Title
    txBox = slide.shapes.add_textbox(Inches(left + 0.6), Inches(top + 0.1), Inches(w - 0.8), Inches(0.35))
    p = txBox.text_frame.paragraphs[0]
    p.text = title; p.font.size = Pt(12); p.font.bold = True; p.font.color.rgb = DARK_TEXT; p.font.name = 'Microsoft YaHei'

    # Body
    txBox2 = slide.shapes.add_textbox(Inches(left + 0.15), Inches(top + 0.5), Inches(w - 0.3), Inches(h - 0.6))
    tf2 = txBox2.text_frame; tf2.word_wrap = True
    for i, line in enumerate(body_lines):
        if i == 0:
            p = tf2.paragraphs[0]
        else:
            p = tf2.add_paragraph()
        p.text = line; p.font.size = Pt(7.5); p.font.color.rgb = MEDIUM_TEXT; p.font.name = 'Microsoft YaHei'
        p.space_after = Pt(2)

def add_risk_card(slide, left, top, w, h, risk_level, title, description, mitigation, level_color=ACCENT_RED):
    """A risk analysis card"""
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(w), Inches(h))
    shape.fill.solid(); shape.fill.fore_color.rgb = WHITE_BG
    shape.line.color.rgb = level_color; shape.line.width = Pt(1.2)

    # Risk level badge
    badge = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left + 0.1), Inches(top + 0.08), Inches(0.7), Inches(0.25))
    badge.fill.solid(); badge.fill.fore_color.rgb = level_color; badge.line.fill.background()
    tf = badge.text_frame
    p = tf.paragraphs[0]
    p.text = risk_level; p.font.size = Pt(7); p.font.bold = True; p.font.color.rgb = WHITE
    p.font.name = 'Microsoft YaHei'; p.alignment = PP_ALIGN.CENTER

    # Title
    txBox = slide.shapes.add_textbox(Inches(left + 0.9), Inches(top + 0.05), Inches(w - 1.1), Inches(0.3))
    p = txBox.text_frame.paragraphs[0]
    p.text = title; p.font.size = Pt(11); p.font.bold = True; p.font.color.rgb = DARK_TEXT; p.font.name = 'Microsoft YaHei'

    # Description label
    txDesc = slide.shapes.add_textbox(Inches(left + 0.1), Inches(top + 0.38), Inches(0.6), Inches(0.2))
    p = txDesc.text_frame.paragraphs[0]
    p.text = '风险：'; p.font.size = Pt(7.5); p.font.bold = True; p.font.color.rgb = ACCENT_RED; p.font.name = 'Microsoft YaHei'

    # Description
    txDesc2 = slide.shapes.add_textbox(Inches(left + 0.55), Inches(top + 0.38), Inches(w - 0.7), Inches(h - 0.85))
    tf2 = txDesc2.text_frame; tf2.word_wrap = True
    p = tf2.paragraphs[0]
    p.text = description; p.font.size = Pt(7.5); p.font.color.rgb = MEDIUM_TEXT; p.font.name = 'Microsoft YaHei'

    # Mitigation label
    txMit = slide.shapes.add_textbox(Inches(left + 0.1), Inches(top + h - 0.42), Inches(0.6), Inches(0.2))
    p = txMit.text_frame.paragraphs[0]
    p.text = '缓释：'; p.font.size = Pt(7.5); p.font.bold = True; p.font.color.rgb = ACCENT_GREEN; p.font.name = 'Microsoft YaHei'

    # Mitigation
    txMit2 = slide.shapes.add_textbox(Inches(left + 0.55), Inches(top + h - 0.42), Inches(w - 0.7), Inches(0.38))
    tf3 = txMit2.text_frame; tf3.word_wrap = True
    p = tf3.paragraphs[0]
    p.text = mitigation; p.font.size = Pt(7.5); p.font.color.rgb = MEDIUM_TEXT; p.font.name = 'Microsoft YaHei'

def add_summary_table(slide, left, top, col_widths, headers, rows, font_size=7.5):
    """Compact table"""
    n_rows = len(rows) + 1; n_cols = len(headers); total_w = sum(col_widths)
    tbl_shape = slide.shapes.add_table(n_rows, n_cols, Inches(left), Inches(top), Inches(total_w), Inches(0.28 * n_rows))
    tbl = tbl_shape.table
    for i, w in enumerate(col_widths): tbl.columns[i].width = Inches(w)
    for i, h in enumerate(headers):
        cell = tbl.cell(0, i); cell.text = str(h) if h else ''
        cell.fill.solid(); cell.fill.fore_color.rgb = TABLE_HEADER_BG
        cell.margin_left = Pt(2); cell.margin_right = Pt(2); cell.margin_top = Pt(1); cell.margin_bottom = Pt(1)
        for p in cell.text_frame.paragraphs:
            p.font.size = Pt(font_size); p.font.bold = True; p.font.color.rgb = WHITE
            p.font.name = 'Microsoft YaHei'; p.alignment = PP_ALIGN.CENTER
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            cell = tbl.cell(r+1, c); cell.text = str(val) if val is not None else ''
            cell.margin_left = Pt(2); cell.margin_right = Pt(2); cell.margin_top = Pt(1); cell.margin_bottom = Pt(1)
            cell.fill.solid()
            cell.fill.fore_color.rgb = TABLE_ROW_ALT if r % 2 == 0 else WHITE_BG
            for p in cell.text_frame.paragraphs:
                p.font.size = Pt(font_size); p.font.name = 'Microsoft YaHei'
                p.font.color.rgb = DARK_TEXT; p.alignment = PP_ALIGN.CENTER

# =====================================================================
# 2. BUILD INVESTMENT HIGHLIGHTS (3 pages)
# =====================================================================

def build_highlights_slides(prs):
    slides = []

    # --- HIGHLIGHTS PAGE 1: Track Record & Deal Sourcing ---
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg_white(s)
    add_section_header(s, '投资亮点深度分析（一）—— 历史业绩与项目捕获能力',
                       '基于五只基金穿透分析、管理层访谈及底层Excel数据的综合评估 | 2026年7月')

    # Card 1: Verified historical track record
    add_highlight_card(s, 0.3, 1.0, 6.2, 2.8, 1, '历史业绩扎实，全周期验证',
        ['• 退出期三支基金（智兆一期/二期/通临智创）直投IRR 11%-20%，跨越2017-2026完整周期',
         '• 智兆一期DPI已达0.81，累计分配12.50亿元，验证了完整的投资-退出闭环能力',
         '• 全部退出项目（含已完全减持）平均回报2.1x：澜起科技4.40x（上周高点全清）、盛合晶微28x（整体）、壁仞科技2.10x',
         '• 11个明星退出案例平均MoC 1.65x、平均IRR ~17.5%，IPO为主要退出方式',
         '• 5个专项基金IRR均超50%：壁仞专项107.9%、天数智芯58.2%、东方算芯571.6%',
         '• 关键数据交叉验证：PPT与底层Excel在核心指标上基本吻合（净IRR口径差异待澄清）'],
        ACCENT_GREEN)

    # Card 2: Deal sourcing capability
    add_highlight_card(s, 6.8, 1.0, 6.2, 2.8, 2, '项目捕获能力极强，稀缺标的命中率高',
        ['• GPU赛道：四家上市公司直投两家（壁仞/天数智芯），且至今为两家公司外部唯一董事',
         '• 大模型赛道：除智谱外全覆盖——Kimi天使轮唯一对其开放的机构、阶跃星辰风口浪尖底部进入、面壁智能60亿独家（别家100亿+）',
         '• 具身智能赛道：2020年即通过傅利叶布局，比市场热炒提前3-4年，银河通用IRR 125%+',
         '• 半导体全链卡位：EDA（思尔芯/比昂芯/鸿芯微纳）、3D封装（盛合晶微28x）、GPU/存算一体（东方算芯4.91x）',
         '• 项目来源独特：Bottom-up扫街发现（昉擎科技）、海外标的跨境引进（晟联科19年即锁定）、产学研转化（比昂芯天使）',
         '• 70+权威奖项，2025年清科"中国AI领域投资机构20强"'],
        ACCENT_BLUE)

    # Card 3: Public-private hybrid advantage
    add_highlight_card(s, 0.3, 4.1, 6.2, 2.8, 3, '市场+政府双重优势，难以复制',
        ['• 2024年代表上海竞标国家AI大基金，书面+答辩双第一，吴巍任副董事长',
         '• 吴巍作为唯一外部专家参与国家AI 2030/2035产业规划编制',
         '• 参与特斯拉上海落地谈判（主导国产化率≥60-70%条款，推动宁德时代进入供应链）',
         '• 上海首家科创板上市工作站（龚市长揭牌），每年2个重点加速名额',
         '• 为工信部科技司/规划司常年提供行业深度报告，政策影响力远超同规模GP',
         '• 从不做招商驱动型投资，纯行业研究出发——国资LP信赖度高'],
        ACCENT_GOLD)

    # Card 4: Team and organization
    add_highlight_card(s, 6.8, 4.1, 6.2, 2.8, 4, '团队精干高效，激励机制行业领先',
        ['• 31人管理154亿AUM，人效比极高（行业同规模通常需50-80人）',
         '• 吴巍：牛津数学+Clive Capital全球第四对冲基金+汇丰唯一女性外汇交易员，近20年一二级经验',
         '• 刘经国：中芯国际工程师+LED芯片创业+天风分析师，半导体产业化+金融复合基因，司龄10年',
         '• 核心团队共事5年以上，近一年无核心人员离职，团队稳定性强',
         '• 团队控股55%（吴巍97%），投委会3人（吴巍/刘经国/丁俊博），决策扁平高效',
         '• 强制+自愿跟投制度，投资团队利益高度绑定，第一轮跟投资金已全部退回'],
        ACCENT_DARK)

    add_footer(s)
    slides.append(s)

    # --- HIGHLIGHTS PAGE 2: AI二期 & Portfolio Quality ---
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg_white(s)
    add_section_header(s, '投资亮点深度分析（二）—— AI二期基金质量与投后生态',
                       'AI二期子基金开投表现、在管组合质量、投后赋能体系评估')

    # Card 5: AI二期 current performance
    add_highlight_card(s, 0.3, 1.0, 6.2, 2.8, 5, 'AI二期开投表现强劲，已锁定多个高增长标的',
        ['• 2025年1月首关，开投仅6个月MOC已达约1.7x（截至2026年7月）',
         '• 已投6个项目签约、8个项目过投决会，投资金额约1.6亿元',
         '• 东方算芯（存算一体）：清华魏少军教授"最后一战"，MoC 4.91x，IRR 571.6%，上海重点支持',
         '• 面壁智能（端侧大模型）：60亿独家进入（其他机构100亿+），现200亿估值close中，浮盈233%+',
         '• 阶跃星辰（大模型）：国内头部，2026年港股IPO申报中，争议期底部精准进入',
         '• 储备拟投项目约2.3亿元，DeepSeek 4亿独家额度待分配',
         '• 基石投资人包括上海国投集团、上海AI产业基金、宝山区国投、商汤科技'],
        ACCENT_GREEN)

    # Card 6: Post-investment value add
    add_highlight_card(s, 6.8, 1.0, 6.2, 2.8, 6, '投后赋能体系独特，超越资金价值',
        ['• 跨国公司资源：巴斯夫全球CFO每年到访，与傅利叶签署战略合作（外骨骼材料）；博世与银河通用成立合资公司',
         '• 华为体系赋能：主办「华为战略研习日」，5位华为副总裁驻场授课（海外组织/绩效/战略/考核）',
         '• 科创板上市工作站：上海基金首家，每年2个重点加速+孵化名额',
         '• 产业落地：46%投资在上海，15%为投后引进（商汤/鸿芯微纳/晟联科等），19年主导海外EDA标的落地上海',
         '• 产学研融合：上海交大（两任校长/产学研基金）、清华/北大/复旦、上海国家AI实验室（首个合作基金即将宣布）',
         '• AI会客厅生态平台：产业链上下游资源对接、被投企业间协同、500强链主资源网络（欧洲已开拓）'],
        ACCENT_BLUE)

    # Card 7: Star portfolio quality
    add_highlight_card(s, 0.3, 4.1, 6.2, 2.8, 7, '在管明星项目组合质量优异',
        ['• 壁仞科技：GPU龙头，A轮即投(2020)+C轮大额加仓(2024)，1400亿+市值，唯一外部董事，基金IRR 107.9%',
         '• 银河通用：具身智能头部，两基金合计投资7,992万，MoC 2.48x~3.97x，IRR 125-131%，博世合资公司',
         '• 海致科技：大数据+AI龙头，投资7,102万，已上市，MoC 4.30x，IRR 49.0%',
         '• 傅利叶智能：康复机器人先驱，C+轮领投3,000万，MoC 5.23x，巴斯夫战略合作',
         '• 东方算芯：存算一体AI芯片，投资3,427万，MoC 4.91x，IRR 571.6%',
         '• 面壁智能：端侧大模型领导者，60亿独家进入→200亿close中，浮盈233%+'],
        ACCENT_ORANGE)

    # Card 8: AI赛道 timing advantage
    add_highlight_card(s, 6.8, 4.1, 6.2, 2.8, 8, 'AI赛道布局时机精准，历经完整周期',
        ['• 2016年即聚焦AI赛道，出品首份行业报告《人工智能+区块链》，比99%的国内GP提前3-5年',
         '• 历经上一代AI完整周期（2019-2022），认知沉淀深厚——知道怎么投、怎么管、怎么退',
         '• 新一代AI浪潮中精准卡位：大模型（除智谱外全覆盖）、GPU（四投二中）、具身智能（2020年最早布局）',
         '• 硅谷深度连接：2016年起每年2次硅谷走访，连接DeepMind/Google/李飞飞团队，跟踪世界模型/AI for Science前沿',
         '• 8大案例验证"布局早、扎得深、判得准"：澜起科技持6年14x、盛合晶微提前3年28x、面壁智能60亿独家进入',
         '• AI下半场判断清晰：新生产+新流通是更大机会，率先开展EDA并购整合为AI行业并购储备范式'],
        ACCENT_BLUE)

    add_footer(s)
    slides.append(s)

    # --- HIGHLIGHTS PAGE 3: Summary Metrics ---
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg_white(s)
    add_section_header(s, '投资亮点深度分析（三）—— 综合竞争力评估',
                       '管理人核心竞争力矩阵 | 五只基金穿透对比 | AI二期投资价值总结')

    # Summary comparison table
    add_summary_table(s, 0.3, 1.1, [1.5, 1.1, 1.1, 1.1, 1.1, 1.2, 1.2, 1.2, 1.2],
        ['评估维度', '智兆一期', '智兆二期', 'AI一期', '通临智创', '南通基金', 'AI二期', '行业均值', '评级'],
        [['设立年份', '2017', '2019', '2020', '2020', '2023', '2025', '-', '-'],
         ['项目数', '13', '26/48', '38', '8', '5', '6(已投)', '-', '-'],
         ['直投MoC', '1.61x', '1.48x', '1.73x', '2.04x', '1.36x', '~1.7x', '1.2-1.5x', '★★★★★'],
         ['直投IRR(毛)', '13.8%', '11.3%', '17.1%', '20.4%', '17.3%', '41.1%*', '10-15%', '★★★★★'],
         ['直投IRR(净)', '8.71%', '4.93%', '10.59%', '14.05%', '0.96%', '1.09%*', '8-12%', '★★★★'],
         ['DPI', '0.81', '0.22', '0.06', '0', '0.09', '0', '-', '★★★★'],
         ['MoC≥2x占比', '38%', '23%', '26%', '38%', '0%', '33%*', '15-25%', '★★★★'],
         ['亏损/减值占比', '8%', '4%', '8%', '0%', '0%', '0%*', '10-20%', '★★★★★'],
         ['退出案例数', '6', '10', '4', '1', '1', '0', '-', '★★★★'],
         ['明星项目质量', '澜起14x', '盛合28x', '壁仞2.5x', '氢晨4.4x', '传芯1.7x', '东方4.9x', '-', '★★★★★']],
        font_size=7)

    # Key takeaways section
    txHead = s.shapes.add_textbox(Inches(0.3), Inches(4.3), Inches(12), Inches(0.3))
    p = txHead.text_frame.paragraphs[0]
    p.text = 'AI二期核心投资价值总结'; p.font.size = Pt(13); p.font.bold = True; p.font.color.rgb = ACCENT_DARK; p.font.name = 'Microsoft YaHei'

    takeaways = [
        ('1', '赛道卡位精准', 'AI全产业链布局：底层能源→算力→算法→应用。在GPU/大模型/具身智能三大热门赛道中头部项目几乎全部命中，且多为早期+独家进入。', ACCENT_GREEN),
        ('2', '时机窗口绝佳', '基金刚开投6个月，大部分价值尚未释放。面壁智能60亿→200亿仅2个月，东方算芯IRR 571%，DeepSeek 4亿独家额度，后续项目储备充裕。', ACCENT_BLUE),
        ('3', '管理人能力稀缺', '上海AI投资最专业的国资平台，兼具政策+市场双重优势。历史五只基金业绩交叉验证了其持续盈利能力，团队31人精干高效，激励到位。', ACCENT_GOLD),
        ('4', '风险收益比合理', '基金规模小（7-8亿）灵活度高，单项目控制在2000-5000万。退出纪律严明（不赚最后一笔钱），历史踩坑率低（<10%），下行风险可控。', ACCENT_ORANGE),
    ]

    for i, (num, title, desc, color) in enumerate(takeaways):
        y = 4.7 + i * 0.58
        # Number
        circle = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.4), Inches(y), Inches(0.35), Inches(0.35))
        circle.fill.solid(); circle.fill.fore_color.rgb = color; circle.line.fill.background()
        tf = circle.text_frame
        p = tf.paragraphs[0]; p.text = num; p.font.size = Pt(12); p.font.bold = True
        p.font.color.rgb = WHITE; p.font.name = 'Microsoft YaHei'; p.alignment = PP_ALIGN.CENTER
        # Title
        txT = s.shapes.add_textbox(Inches(0.9), Inches(y), Inches(1.8), Inches(0.3))
        p = txT.text_frame.paragraphs[0]
        p.text = title; p.font.size = Pt(11); p.font.bold = True; p.font.color.rgb = color; p.font.name = 'Microsoft YaHei'
        # Description
        txD = s.shapes.add_textbox(Inches(2.7), Inches(y), Inches(10), Inches(0.45))
        tfD = txD.text_frame; tfD.word_wrap = True
        p = tfD.paragraphs[0]
        p.text = desc; p.font.size = Pt(8); p.font.color.rgb = MEDIUM_TEXT; p.font.name = 'Microsoft YaHei'

    # * footnote
    txFN = s.shapes.add_textbox(Inches(0.3), Inches(7.0), Inches(12), Inches(0.2))
    p = txFN.text_frame.paragraphs[0]
    p.text = '*AI二期指标基于2026年7月数据，开投仅6个月，年化IRR不可持续；*MoC≥2x占比等基于已投6个项目统计，样本量小。'
    p.font.size = Pt(6.5); p.font.color.rgb = SUBTLE_GRAY; p.font.name = 'Microsoft YaHei'

    add_footer(s)
    slides.append(s)

    return slides

# =====================================================================
# 3. BUILD RISK ANALYSIS (3 pages)
# =====================================================================

def build_risk_slides(prs):
    slides = []

    # --- RISK PAGE 1: Key Person & Valuation ---
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg_white(s)
    add_section_header(s, '投资风险深度分析（一）—— 关键人物与估值风险',
                       '基于五只基金穿透数据、团队访谈及AI行业特征的独立风险评估')

    # Risk 1: Key person dependency
    add_risk_card(s, 0.3, 1.0, 6.2, 3.5, '🔴 高风险',
        '关键人物依赖——吴巍的个人能力对基金表现影响过大',
        '吴巍为管理人创始人与实际控制人（灵致企业管理中心持股97%），同时担任总经理/法定代表人/投委会成员/国家AI大基金副董事长。'
        '其个人资源在很大程度上决定了项目的捕获能力（如Kimi天使轮唯一开放、面壁60亿独家）、政策影响力（国家AI 2035规划唯一外部专家）和投资判断力。'
        '中国VC/PE行业普遍存在"一人制公司"特征，但临港科创投对其创始人的依赖程度高于行业平均水平。'
        '若吴巍因健康/个人原因无法履职，或离开管理人，基金的投资能力和LP信心将受到重大打击。'
        '2025年已有总经理助理（石总）离职参与国家大基金，说明核心团队并非不可替代。',
        '① 团队已形成多层次人才梯队：刘经国（10年司龄/半导体产业出身）可独立承担策略研究和项目研判；王罕（前思科/微软/高瓴）具备独立项目开拓能力；'
        '李晶团队负责复杂退出和母基金协同。② 核心资源逐步下沉：实验室基金首个项目由李晶独立开拓。③ 建议：在LPA中加入关键人条款——'
        '若吴巍连续6个月无法履职或离开管理人，LP有权暂停出资并要求召开LP大会。④ 红杉沈南鹏/高瓴张磊等同样深度一线，创始人活跃是优秀GP共性而非特例。',
        ACCENT_RED)

    # Risk 2: AI sector valuation bubble
    add_risk_card(s, 6.8, 1.0, 6.2, 3.5, '🔴 高风险',
        'AI赛道估值泡沫——一级市场热度高企，估值回调风险显著',
        '当前AI赛道一级市场估值处于历史高位。大量项目使用"融资价格法"估值（即参考最新一轮融资价格），'
        '在一级市场流动性充裕时估值易虚高。一旦AI赛道遇冷或二级市场回调（参照2022年AI寒冬），'
        '组合MoC可能出现30-50%的集体回调。管理人历史上已有教训：AI一期（2020年设立正值上一轮AI泡沫期）'
        '中商汤科技0.50x（破发）、极兔速递0.90x（破发）、乐言科技0.74x（业务减值）、Petuum 0.003x（彻底失败）。'
        '当前AI二期已投项目中，东方算芯4.91x、昉擎科技1.86x均由融资价格法估值——芯片尚未问世即已定价。'
        '面壁智能60亿→200亿仅2个月，大模型赛道估值波动性极大。阶跃星辰/月之暗面等大模型项目仍按成本法，真实价值未经验证。',
        '① 管理人投资纪律较好：早期低估值进入+逐轮验证后加仓（如东方算芯从3,000万→追加，昉擎科技天使→Pre-A加仓），"谨慎克制，不追高"。'
        '② 单项目控制2000-5000万（早期≤30%），分散化投资降低单一项目风险。③ 主动退出管理：Top-down策略调整仓位（如降低大算力风险敞口），'
        '"不赚最后一笔钱"（澜起/翱捷上周高点全部清仓）。④ 历经上一代AI周期（2019-2022），团队对泡沫信号有认知优势。'
        '⑤ 建议：要求管理人季度披露逐项目估值明细及估值方法，对融资价格法估值超过2x的项目定期跟踪验证。',
        ACCENT_RED)

    add_footer(s)
    slides.append(s)

    # --- RISK PAGE 2: New Fund & Data Integrity ---
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg_white(s)
    add_section_header(s, '投资风险深度分析（二）—— 新基金业绩与数据诚信风险',
                       '在管基金成熟度分析 | PPT与底层数据差异警示 | 费用结构评估')

    # Risk 3: New fund performance unproven
    add_risk_card(s, 0.3, 1.0, 6.2, 2.85, '🟡 中风险',
        '在管基金多数处于投资期，业绩尚未充分验证',
        '目前管理人管理9支盲池基金，其中6支仍处投资期（科创/氢能/EDA并购/AI二期/南通），均未到DPI释放阶段。'
        '近三年新设基金TVPI在0.97-1.03之间徘徊，尚无法判断其真实盈利能力。真正完成投资-退出完整闭环的仅智兆一期、智兆二期、通临智创三支（合计规模29.52亿）。'
        'AI一期虽TVPI 1.48x但DPI仅0.06，大量价值仍锁定在未退出项目中（含壁仞/银河通用/海致/天数智芯等），能否在高点实现退出尚存变数。'
        'EDA并购基金TVPI 0.97x、氢能基金TVPI 0.99x，浮亏中——新策略的验证尚需时间。',
        '① 退出期三支基金已充分验证管理人核心能力（直投IRR 11%-20%），新基金的投资策略和团队与历史基金一致。'
        '② AI二期投资策略明确（四大方向+前沿技术），已投6个项目质量优异，早期信号积极。'
        '③ 基金规模小（7-8亿）灵活度高，退出压力相对可控。④ 建议：关注AI一期未来12-18个月的DPI释放进度，这是判断管理人退出能力的最佳参照。',
        ACCENT_ORANGE)

    # Risk 4: Data discrepancies
    add_risk_card(s, 6.8, 1.0, 6.2, 2.85, '🟡 中风险',
        'PPT数据与底层Excel存在若干不一致，需核实管理人诚信度',
        '在本次深度分析中发现以下数据差异：\n'
        '① 智兆一期净IRR：PPT显示6.90%，Excel底层显示8.71%，差异181bps——PPT反而低报了自身业绩，可能是净IRR计算口径不同（是否扣除母基金层面费用）；\n'
        '② 智兆一期直投MoC：PPT使用基金整体TVPI(1.44x)替代直投MoIC(1.61x)，低报了直投能力；\n'
        '③ AI二期MoC ~1.7x（7月PPT）vs 1.01x（3月Excel），4个月剧增主要靠2个项目拉动；\n'
        '④ 部分幻灯片中智兆一期DPI标为0.81（为基金整体DPI），但直投部分DPI为0.79；\n'
        '⑤ 管理人未主动提供"已完全减持"sheet的更新数据，需尽调中自行交叉比对发现。',
        '① 部分差异可能源于审计调整/时间差/计算口径（如基金整体vs直投部分），非恶意造假——PPT反而低报了智兆一期净IRR。'
        '② 建议要求管理人提供：逐项目的估值明细表、IRR计算基准和费用扣除规则。③ 聘请第三方独立验证关键数据（特别是AI二期1.7x MoC的底层计算）。'
        '④ 净IRR差异最为关键——若8.71%为真值，则管理人历史业绩实际上优于PPT呈现。',
        ACCENT_ORANGE)

    # Risk 5: Fee structure
    add_risk_card(s, 0.3, 4.1, 6.2, 2.7, '🟡 中风险',
        '管理费结构偏高，基金规模小放大费用负担',
        '• AI二期退出期管理费维持2%/年，市场惯例通常降至1-1.5%。按7亿规模计算，8年存续期将收取约1.0-1.1亿管理费，占基金规模约14-16%。'
        '• 广西方LP已单独谈至退出期1.5%，说明管理人有下调空间——其他LP是否享受同等条款？'
        '• 基金规模仅7-8亿，管理费绝对金额不高但相对比例偏重。以1亿LP投资计算，8年累计管理费约1500-1600万（按2%计算），对净回报影响约1.5-2个百分点。'
        '• GP出资仅≥1%，与LP利益绑定度偏低。',
        '① 建议谈判退出期管理费降至1.5%（参照广西方条款），或阶梯式降低（退出期第1-2年2%→第3-4年1.5%→延长期1%）。'
        '② 可要求管理费与投资进度挂钩（未投资部分不收/减收管理费）。③ GP跟投比例可要求适度提高至2-3%。',
        ACCENT_ORANGE)

    # Risk 6: Concentration
    add_risk_card(s, 6.8, 4.1, 6.2, 2.7, '🟢 低风险',
        '赛道集中度风险——AI+半导体占88%，缺乏分散化',
        '• 管理人投资组合高度集中于AI+半导体（合计88%），与中国科技产业政策方向一致，但缺乏周期性对冲。'
        '• 大模型赛道已投4家（月之暗面/阶跃/面壁/百川），赛道内竞争激烈，存在估值内卷。'
        '• 半导体赛道全链布局（EDA/设计/设备/材料/封测），分散度优于单一环节基金。'
        '• 能源投资（10%）提供部分对冲——核聚变/氢能/新能源与AI形成底层能源+上层应用的互补。',
        '① AI是全产业链赛道而非单一行业，内部已有天然分散（芯片→基础设施→模型→应用）。'
        '② 能源投资（10%）和医疗/企业服务投资提供有限但有效的对冲。③ 基金本质就是AI主题基金，LP应以此定位进行配置（不超过整体AI配置的15-20%），而非期望其提供跨周期分散。',
        ACCENT_GREEN)

    add_footer(s)
    slides.append(s)

    # --- RISK PAGE 3: Summary & Mitigation ---
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg_white(s)
    add_section_header(s, '投资风险深度分析（三）—— 风险矩阵总结与应对建议',
                       '综合风险评估 | 尽职调查关键问题清单 | LP投资条款建议')

    # Risk matrix table
    add_summary_table(s, 0.3, 1.1, [2.6, 1.0, 1.8, 1.6, 2.8, 2.5],
        ['风险事项', '等级', '影响维度', '发生概率', '核心缓释措施', 'LP谈判建议'],
        [['关键人物依赖（吴巍）', '高', '投资能力/募资', '低-中', '团队梯队+资源下沉+行业共性', 'LPA加入关键人条款：若吴巍连续6月不能履职，LP可暂停出资'],
         ['AI赛道估值泡沫', '高', '组合价值/退出', '中-高', '投资纪律+分散化+历经周期', '要求季度逐项目估值明细+估值方法说明'],
         ['在管基金业绩未验证', '中', '退出回报', '中', '核心基金已验证+策略一致', '关注AI一期未来12-18月DPI进度'],
         ['PPT数据差异/诚信度', '中', '信任基础', '低', '部分为口径差异+非恶意', '要求书面解释+第三方独立验证'],
         ['管理费偏高', '中', '净回报', '确定', '广西方已谈至1.5%', '谈判退出期1.5%+与投资进度挂钩'],
         ['赛道集中度', '低', '组合波动', '确定', 'AI全链天然分散+LP配置层面', '不超过整体AI配置15-20%'],
         ['国资LP诉求平衡', '低', '投资自由度', '低-中', '返投超额完成+不构成约束', '确认无隐性返投/招商要求'],
         ['从业资格合规', '低', '合规/声誉', '低', '已在推动解决', '要求投资前完成全部团队成员从业资格登记'],
         ['退出时间线风险', '中', 'LP流动性', '中', '4+4+2年期限充裕', '确认延长期触发条件+LP同意权'],
         ['基金规模偏小', '低', '分散化能力', '确定', '灵活度高+已投6项目', '7-8亿规模对早期AI投资合理，无需特别条款']],
        font_size=6.8)

    # Due diligence checklist
    txDD = s.shapes.add_textbox(Inches(0.3), Inches(4.3), Inches(6), Inches(0.3))
    p = txDD.text_frame.paragraphs[0]
    p.text = '🔍 尽职调查关键问题清单（投决前必须核实）'; p.font.size = Pt(11); p.font.bold = True; p.font.color.rgb = ACCENT_RED; p.font.name = 'Microsoft YaHei'

    dd_items = [
        '1. 智兆一期净IRR到底是6.90%还是8.71%？要求书面IRR计算底稿',
        '2. AI二期1.7x MoC逐项目计算明细（投资成本/最新估值/估值方法/估值日期）',
        '3. DeepSeek 4亿额度是否有书面承诺（termsheet/SPA/至少邮件确认）？',
        '4. 退出期管理费是否可谈至1.5%（参照广西方）？所有LP是否同等待遇？',
        '5. 王罕/潘洁蓉基金从业资格是否已完成登记？',
        '6. LPA中关键人条款如何约定？吴巍无法履职的触发条件和后果？',
        '7. 同时管理9支基金的项目分配机制——如何保证AI二期拿到最好的项目？',
        '8. 面壁智能60亿独家进入的书面证据？200亿估值的具体投资者和条款？',
    ]

    txList = s.shapes.add_textbox(Inches(0.3), Inches(4.6), Inches(6.2), Inches(2.5))
    tf = txList.text_frame; tf.word_wrap = True
    for i, item in enumerate(dd_items):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = item; p.font.size = Pt(7.5); p.font.color.rgb = MEDIUM_TEXT; p.font.name = 'Microsoft YaHei'
        p.space_after = Pt(3)

    # Investment recommendation summary
    txRec = s.shapes.add_textbox(Inches(6.8), Inches(4.3), Inches(6), Inches(0.3))
    p = txRec.text_frame.paragraphs[0]
    p.text = '✅ 综合投资建议'; p.font.size = Pt(11); p.font.bold = True; p.font.color.rgb = ACCENT_GREEN; p.font.name = 'Microsoft YaHei'

    rec_text = (
        '管理人临港科创投是上海AI投资领域稀缺的优质GP，历史业绩扎实、项目捕获能力极强、'
        '团队精干高效、政策+市场双重优势难以复制。AI二期子基金开投表现优异（6个月MoC ~1.7x），'
        '已锁定多个高增长标的，投资窗口良好。\n\n'
        '主要关切点：关键人物依赖、AI赛道估值风险、管理费偏高、部分数据差异待澄清。'
        '这些风险均可通过条款谈判和尽调核实进行有效管理。\n\n'
        '综合评估：建议以LP身份参与，拟投资不超过1亿元。建议在LPA中加入关键人条款，'
        '谈判退出期管理费至1.5%，并要求季度逐项目估值披露。配置不超过整体AI组合的15-20%。'
    )

    txRec2 = s.shapes.add_textbox(Inches(6.8), Inches(4.6), Inches(6.2), Inches(2.5))
    tf2 = txRec2.text_frame; tf2.word_wrap = True
    p = tf2.paragraphs[0]
    p.text = rec_text; p.font.size = Pt(8.5); p.font.color.rgb = DARK_TEXT; p.font.name = 'Microsoft YaHei'
    p.line_spacing = Pt(14)

    add_footer(s)
    slides.append(s)

    return slides

# =====================================================================
# 4. BUILD AND INSERT
# =====================================================================

print("Building investment highlights slides...")
highlight_slides = build_highlights_slides(prs)
print(f"  {len(highlight_slides)} highlights slides built")

print("Building risk analysis slides...")
risk_slides = build_risk_slides(prs)
print(f"  {len(risk_slides)} risk slides built")

# Total now: 54 + 6 = 60 slides
# We need to insert:
# - 3 highlights after slide 41 (机构亮点二)
# - 3 risks after slide 42 (风险提示) -- but slide 42 will shift to 45 after first insertion

# So insertion points in current order:
# After slide 41: highlights (3 slides)
# After slide 42+3=45: risks (3 slides)

print(f"\nTotal slides before reorder: {len(prs.slides)}")

presentation_xml = prs.part._element
sldIdLst = presentation_xml.find(qn('p:sldIdLst'))
all_entries = list(sldIdLst)

# The last 6 entries are our new slides
orig_count = len(all_entries) - 6
orig_entries = all_entries[:orig_count]
new6 = all_entries[orig_count:]
highlight_entries = new6[:3]
risk_entries = new6[3:6]

# Build new order:
# 0-41: original slides 1-42
# After 41: highlights
# 42 (shifted to 45): original slide 43 (风险提示)
# After 风险提示: risks
# 43+ (shifted to 49+): rest

new_order = []
for i, entry in enumerate(orig_entries):
    new_order.append(entry)
    if i == 40:  # After slide 41 (0-indexed), which is 机构亮点二
        for e in highlight_entries:
            new_order.append(e)
    if i == 41:  # After slide 42 (0-indexed, orig 风险提示)
        for e in risk_entries:
            new_order.append(e)

# Clear and re-add
for entry in all_entries:
    sldIdLst.remove(entry)
for entry in new_order:
    sldIdLst.append(entry)

# Save
output_path = '/Users/oran/Desktop/临港科创投_AI二期子基金投资建议书_完整深度分析版.pptx'
prs.save(output_path)

print(f"\nSaved: {output_path}")
print(f"Total slides: {len(prs.slides)}")
print(f"\nUpdated structure (key slides):")
print(f"  Slides 1-39: (unchanged)")
print(f"  Slide 40: 原始 机构亮点（一）")
print(f"  Slide 41: 原始 机构亮点（二）")
print(f"  Slides 42-44: [NEW] 投资亮点深度分析（3页）")
print(f"  Slide 45: 原始 风险提示与应对措施")
print(f"  Slides 46-48: [NEW] 投资风险深度分析（3页）")
print(f"  Slide 49: 原始 投资建议")
print(f"  Slide 50: 原始 感谢阅读")
print(f"  Slides 51-60: 智兆二期 & AI一期详情")
print("Done!")
