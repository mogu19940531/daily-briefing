#!/usr/bin/env python3
"""Build SuperLink Conference top-20 institutions PowerPoint."""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import copy

# ── Design System ──────────────────────────────────────────────
BG_DARK      = RGBColor(0x0B, 0x0E, 0x14)   # near-black navy
BG_CARD      = RGBColor(0x15, 0x19, 0x23)   # card background
BG_ACCENT    = RGBColor(0x1A, 0x20, 0x2E)   # accent panel
GOLD         = RGBColor(0xD4, 0xA8, 0x3C)   # gold accent
GOLD_LIGHT   = RGBColor(0xF0, 0xD6, 0x8A)   # light gold
WHITE        = RGBColor(0xFF, 0xFF, 0xFF)
WHITE_SOFT   = RGBColor(0xCC, 0xCE, 0xD4)   # soft white text
GRAY         = RGBColor(0x7D, 0x82, 0x8E)   # body gray
BLUE_ACCENT  = RGBColor(0x3B, 0x82, 0xF6)   # accent blue
GREEN        = RGBColor(0x22, 0xC5, 0x5E)   # success green
RED_ACCENT   = RGBColor(0xEF, 0x44, 0x44)   # red

# Tier colors
TIER1 = RGBColor(0xD4, 0xA8, 0x3C)  # gold
TIER2 = RGBColor(0x3B, 0x82, 0xF6)  # blue
TIER3 = RGBColor(0x22, 0xC5, 0x5E)  # green

prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)

# ── Helpers ────────────────────────────────────────────────────
def add_bg(slide, color=BG_DARK):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_rect(slide, left, top, width, height, fill_color=None, border_color=None, border_width=None):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.line.fill.background()
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    if border_color:
        shape.line.color.rgb = border_color
        shape.line.fill.solid()
        if border_width:
            shape.line.width = border_width
    return shape

def add_textbox(slide, left, top, width, height, text, font_size=18, color=WHITE, bold=False, alignment=PP_ALIGN.LEFT, font_name='Arial'):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    return txBox

def add_paragraph(tf, text, font_size=14, color=WHITE_SOFT, bold=False, space_before=0, space_after=0, alignment=PP_ALIGN.LEFT, font_name='Arial'):
    p = tf.add_paragraph()
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    p.space_before = Pt(space_before)
    p.space_after = Pt(space_after)
    return p

def add_gold_divider(slide, left, top, width):
    return add_rect(slide, left, top, width, Pt(2), fill_color=GOLD)

def add_rank_badge(slide, left, top, rank):
    """Gold badge with rank number."""
    badge_size = Inches(0.55)
    shape = slide.shapes.add_shape(MSO_SHAPE.OVAL, left, top, badge_size, badge_size)
    shape.fill.solid()
    shape.fill.fore_color.rgb = GOLD if rank <= 5 else (BLUE_ACCENT if rank <= 12 else GREEN)
    shape.line.fill.background()
    tf = shape.text_frame
    tf.word_wrap = False
    p = tf.paragraphs[0]
    p.text = str(rank)
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = BG_DARK
    p.alignment = PP_ALIGN.CENTER
    tf.paragraphs[0].space_before = Pt(0)
    return shape

# ═══════════════════════════════════════════════════════════════
# SLIDE 1: COVER
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
add_bg(slide)

# Decorative top bar
add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), fill_color=GOLD)

# Left accent line
add_rect(slide, Inches(1.2), Inches(2.0), Inches(0.06), Inches(2.8), fill_color=GOLD)

# Conference tag
add_textbox(slide, Inches(1.6), Inches(1.8), Inches(6), Inches(0.5),
            '2026 投资界 SuperLink 大会', font_size=18, color=GOLD, bold=False)

# Main title
add_textbox(slide, Inches(1.6), Inches(2.2), Inches(10), Inches(1.4),
            '硬科技 · AI · 具身智能\n前20家值得交流的投资机构', font_size=52, color=WHITE, bold=True)

# Subtitle
add_textbox(slide, Inches(1.6), Inches(3.9), Inches(9), Inches(0.8),
            '基于明星项目投资能力（持股比例、投资轮次、投资数量）的综合筛选', font_size=20, color=GRAY)

# Divider
add_rect(slide, Inches(1.6), Inches(4.9), Inches(8), Inches(0.015), fill_color=GOLD)

# Info
add_textbox(slide, Inches(1.6), Inches(5.2), Inches(6), Inches(0.5),
            '筛选日期：2026.06.03  |  数据来源：公开报道、36氪、投中网、证券时报等', font_size=14, color=GRAY)
add_textbox(slide, Inches(1.6), Inches(5.7), Inches(6), Inches(0.5),
            '仅供内部参考  ·  不构成投资建议', font_size=12, color=GRAY)

# Bottom bar
add_rect(slide, Inches(0), Inches(7.44), Inches(13.333), Inches(0.06), fill_color=GOLD)

print("Slide 1 done")

# ═══════════════════════════════════════════════════════════════
# SLIDE 2: AGENDA  /  METHODOLOGY
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), fill_color=GOLD)

add_textbox(slide, Inches(0.8), Inches(0.5), Inches(6), Inches(0.7), '筛选标准与方法论', font_size=36, color=WHITE, bold=True)
add_rect(slide, Inches(0.8), Inches(1.15), Inches(2.5), Inches(0.015), fill_color=GOLD)

# Three criteria boxes
criteria = [
    ('🎯', '硬科技/AI/具身智能\n赛道专注度', '机构在该赛道投资数量、\n金额占比、品牌认知度'),
    ('⭐', '明星项目质量', '领投比例、天使/Pre-A轮\n早期进入能力、持股深度'),
    ('📊', '投资回报与退出', 'IPO数量、MOC/IRR表现、\n行业影响力与生态构建'),
]

for i, (icon, title, desc) in enumerate(criteria):
    x = Inches(0.8 + i * 4.1)
    card = add_rect(slide, x, Inches(1.6), Inches(3.8), Inches(2.4), fill_color=BG_CARD)
    add_textbox(slide, x + Inches(0.3), Inches(1.8), Inches(3.2), Inches(0.5),
                icon, font_size=32, color=GOLD)
    add_textbox(slide, x + Inches(0.3), Inches(2.4), Inches(3.2), Inches(0.8),
                title, font_size=18, color=WHITE, bold=True)
    add_textbox(slide, x + Inches(0.3), Inches(3.0), Inches(3.2), Inches(0.8),
                desc, font_size=14, color=GRAY)

# Search scope
add_textbox(slide, Inches(0.8), Inches(4.5), Inches(12), Inches(0.4),
            '数据范围', font_size=22, color=WHITE, bold=True)
add_textbox(slide, Inches(0.8), Inches(5.0), Inches(12), Inches(1.2),
            '• 从嘉宾名单中识别约 75 家投资机构，排除LP/引导基金/政府平台/产业集团\n'
            '• 每家机构的多维度数据交叉验证：公开报道、机构官网、企查查、36氪、投中网、证券时报\n'
            '• 综合评估具身智能/AI大模型/硬科技三个子赛道的投资密度与头部项目命中率',
            font_size=15, color=WHITE_SOFT)

# Bottom
add_rect(slide, Inches(0.8), Inches(6.5), Inches(11.5), Inches(0.015), fill_color=GOLD)
add_textbox(slide, Inches(0.8), Inches(6.7), Inches(12), Inches(0.5),
            '最终筛选 20 家机构，分三个优先级，覆盖 VC、CVC、国资、美元基金全类型',
            font_size=14, color=GRAY)

add_rect(slide, Inches(0), Inches(7.44), Inches(13.333), Inches(0.06), fill_color=GOLD)
print("Slide 2 done")

# ═══════════════════════════════════════════════════════════════
# SLIDE 3: TOP 20 OVERVIEW TABLE
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), fill_color=GOLD)
add_textbox(slide, Inches(0.8), Inches(0.4), Inches(10), Inches(0.7), '🏆 综合排名总览 TOP 20', font_size=34, color=WHITE, bold=True)

# Table - simplified compact version (2 columns x 10 rows)
institutions = [
    # (rank, name, rep, tier_label, tier_color)
    (1, '红杉中国', '周逵', 'T1 · 必聊', TIER1),
    (2, '高瓴资本', '李良', 'T1 · 必聊', TIER1),
    (3, '蓝驰创投', '曹巍', 'T1 · 必聊', TIER1),
    (4, '经纬创投', '徐传陞', 'T1 · 必聊', TIER1),
    (5, '美团龙珠', '王新宇', 'T1 · 必聊', TIER1),
    (6, 'IDG资本', '牛奎光', 'T2 · 重点聊', TIER2),
    (7, '源码资本', '黄云刚/曹毅', 'T2 · 重点聊', TIER2),
    (8, '五源资本', '孟醒', 'T2 · 重点聊', TIER2),
    (9, '启明创投', '邝子平', 'T3 · 值得聊', TIER3),
    (10, '中科创星', '袁博', 'T2 · 重点聊', TIER2),
    (11, '深创投', '刘苏华', 'T2 · 重点聊', TIER2),
    (12, '达晨财智', '窦勇/邬曦', 'T3 · 值得聊', TIER3),
    (13, '君联资本', '李家庆', 'T3 · 值得聊', TIER3),
    (14, '联想创投', '王光熙', 'T3 · 值得聊', TIER3),
    (15, '鼎晖投资', '王霖', 'T2 · 重点聊', TIER2),
    (16, '祥峰投资', '夏志进', 'T2 · 重点聊', TIER2),
    (17, '真格基金', '戴雨森/方爱之', 'T3 · 值得聊', TIER3),
    (18, '松禾资本', '罗飞', 'T3 · 值得聊', TIER3),
    (19, '峰瑞资本', '沈炯/李丰', 'T3 · 值得聊', TIER3),
    (20, '明势创投', '黄明明', 'T3 · 值得聊', TIER3),
]

# Header
y_start = Inches(1.2)
row_h = Inches(0.29)
col_x = [Inches(0.5), Inches(1.1), Inches(3.6), Inches(6.6), Inches(9.2)]
header_texts = ['#', '机构', '参会代表', '优先级', '核心赛道']
for i, (hdr, x) in enumerate(zip(header_texts, col_x)):
    add_textbox(slide, x, y_start, Inches(2.5), Inches(0.3), hdr, font_size=11, color=GRAY, bold=True)

# Divider under header
add_rect(slide, Inches(0.5), y_start + Inches(0.3), Inches(12.3), Inches(0.01), fill_color=GOLD)

# Even rows get subtle background
for i, (rank, name, rep, tier_label, tier_color) in enumerate(institutions):
    y = y_start + Inches(0.35) + i * row_h
    if i % 2 == 0:
        add_rect(slide, Inches(0.5), y - Inches(0.02), Inches(12.3), row_h + Inches(0.04), fill_color=BG_CARD)

    add_textbox(slide, col_x[0], y, Inches(0.5), Inches(0.28), str(rank), font_size=12, color=tier_color, bold=True, alignment=PP_ALIGN.CENTER)
    add_textbox(slide, col_x[1], y, Inches(2.5), Inches(0.28), name, font_size=13, color=WHITE, bold=True)
    add_textbox(slide, col_x[2], y, Inches(2.8), Inches(0.28), rep, font_size=11, color=WHITE_SOFT)
    add_textbox(slide, col_x[3], y, Inches(2.5), Inches(0.28), tier_label, font_size=11, color=tier_color, bold=True)
    add_textbox(slide, col_x[4], y, Inches(3.8), Inches(0.28),
                {'红杉中国':'具身智能全覆盖',
                 '高瓴资本':'具身/AI 最重仓',
                 '蓝驰创投':'具身智能最猛出手',
                 '经纬创投':'具身全产业链',
                 '美团龙珠':'宇树第二大股东',
                 'IDG资本':'消费级具身智能',
                 '源码资本':'宇树+Kimi',
                 '五源资本':'小米/快手/小鹏天使',
                 '启明创投':'诺亦腾领投',
                 '中科创星':'硬科技首创者',
                 '深创投':'4900亿国资之王',
                 '达晨财智':'660亿具身全链',
                 '君联资本':'具身端到端大模型',
                 '联想创投':'CVC制造生态',
                 '鼎晖投资':'星动纪元领投',
                 '祥峰投资':'宇树首个外部股东',
                 '真格基金':'天使轮极早卡位',
                 '松禾资本':'壁仞60倍回报',
                 '峰瑞资本':'清华系具身生态',
                 '明势创投':'理想最早投资人'}[name],
                font_size=11, color=WHITE_SOFT)

# Bottom legend
add_rect(slide, Inches(0.5), Inches(7.0), Inches(12.3), Inches(0.015), fill_color=GOLD)
legend_y = Inches(7.1)
add_textbox(slide, Inches(0.5), legend_y, Inches(0.4), Inches(0.28), '●', font_size=10, color=TIER1, bold=True)
add_textbox(slide, Inches(0.8), legend_y, Inches(2), Inches(0.28), '第一优先级 (必聊)', font_size=11, color=TIER1, bold=True)
add_textbox(slide, Inches(3.2), legend_y, Inches(0.4), Inches(0.28), '●', font_size=10, color=TIER2, bold=True)
add_textbox(slide, Inches(3.5), legend_y, Inches(2.5), Inches(0.28), '第二优先级 (重点聊)', font_size=11, color=TIER2, bold=True)
add_textbox(slide, Inches(6.2), legend_y, Inches(0.4), Inches(0.28), '●', font_size=10, color=TIER3, bold=True)
add_textbox(slide, Inches(6.5), legend_y, Inches(2.5), Inches(0.28), '第三优先级 (值得聊)', font_size=11, color=TIER3, bold=True)

add_rect(slide, Inches(0), Inches(7.44), Inches(13.333), Inches(0.06), fill_color=GOLD)
print("Slide 3 done")

# ═══════════════════════════════════════════════════════════════
# SLIDES 4-23: INDIVIDUAL INSTITUTION DETAILS
# ═══════════════════════════════════════════════════════════════

institution_data = [
    {
        'rank': 1, 'name': '红杉中国', 'rep': '周逵（合伙人）',
        'tier': '🥇 第一优先级 · 必聊', 'tier_color': TIER1,
        'scale': '管理规模超 3,000亿人民币，中国最大VC',
        'assessment': [
            '具身智能赛道几乎"全覆盖"，2024-2025年出手密度行业第一',
            '天使轮/Pre-A轮即重注领投，锁定早期入口',
            '偏好"大厂高管创业"团队：华为、百度、地平线、理想背景',
            '它石智航创具身智能史上最大单轮融资（Pre-A轮4.55亿美元）',
        ],
        'projects': [
            '它石智航 — 天使+Pre-A近7亿美元(联合领投)【估值~150-180亿】',
            '无界动力 — 首轮3亿天使+累计超5亿(领投)【估值~30亿】',
            '穹彻智能 — 连续三轮加注，斯坦福团队【估值~60-80亿】',
            '自变量机器人 — A+轮近10亿(跟投)【估值~100亿+】',
            '珞博智能 — 天使+独家领投，AI陪伴机器人',
            '至简动力 — 两轮约5000万美元(联合投资)',
            '智元机器人【~150-200亿】· 银河通用【~200亿+】',
        ],
        'why': '具身智能赛道绝对定价权机构，对技术路线与商业化拐点有最全面判断。',
    },
    {
        'rank': 2, 'name': '高瓴资本', 'rep': '李良（创始合伙人）',
        'tier': '🥇 第一优先级 · 必聊', 'tier_color': TIER1,
        'scale': '亚洲最大PE/VC之一，管理规模超 6,000亿人民币',
        'assessment': [
            '在AI/具身智能领域出手重、金额大、持续加注',
            '与红杉罕见多次"同框"联合领投最大融资',
            '偏好全栈型团队，从大模型到硬件全覆盖',
            '已与智元机器人联合成立早期VC基金',
        ],
        'projects': [
            '它石智航 — Pre-A轮4.55亿美元(联合领投)【估值~150-180亿】',
            '维他动力 — 近亿元种子轮(领投)，与地平线联合',
            '地瓜机器人 — 1亿美元A轮(参投)【估值~80-100亿】',
            '星海图 — 近3亿A轮(持续加码)【估值~100亿+】',
            '灵初智能 — 天使轮(领投)，强化学习具身智能',
            'MiniMax【~2500亿港元】· 百川智能 — 大模型早期投资',
            '深度原理 — 亿元级Pre-A轮(战略融资)',
        ],
        'why': '弹药最足的顶级资本，用PE体量做VC投资，产业链整合能力独一无二。',
    },
    {
        'rank': 3, 'name': '蓝驰创投', 'rep': '曹巍（合伙人）',
        'tier': '🥇 第一优先级 · 必聊', 'tier_color': TIER1,
        'scale': '管理规模近 200亿，2026.4完成第四期39亿双币基金募集',
        'assessment': [
            '业界公认"具身智能出手最猛"的VC',
            '"三浪叠加"理论：AI + 3D交互 + Robotics融合',
            '每年看1000-2000个项目仅投1%，但看准后多轮跟进',
            '判断具身智能市场容量至少是汽车的10倍',
        ],
        'projects': [
            '银河通用 — 种子轮即入，多轮加注【~200亿+，国内最高估值】',
            '智元机器人 — A1轮进入，连续加注四轮【~150-200亿】',
            '它石智航 — 天使轮1.2亿美元(联合领投)【~150-180亿】',
            '深庭纪 — 亿元级天使轮(领投)，消费级户外具身',
            '月之暗面(Kimi) — A轮参与【~200亿美元=1400亿】',
            'Genspark — 天使轮，11个月ARR破2亿$【~16亿美元】',
            'Hillbot — 全球仿真器唯一华人团队',
        ],
        'why': '具身智能出手最"猛"且最"准"，对"六边形战士"创始人画像理解独到。',
    },
    {
        'rank': 4, 'name': '经纬创投', 'rep': '徐传陞（创始管理合伙人）',
        'tier': '🥇 第一优先级 · 必聊', 'tier_color': TIER1,
        'scale': '最老牌美元VC之一，管理规模超 500亿',
        'assessment': [
            '具身智能"本体→零部件→数据基础设施"完整产业链布局',
            '宇树/智元/银河通用/星尘智能全覆盖',
            '极早期重注灵巧手赛道（TetherIA天使轮领投）',
            '星尘智能Pre-A轮领投并A++轮追加，全球首个量产绳驱AI机器人',
        ],
        'projects': [
            '宇树科技 — 早期投资【IPO估值~420亿，人形机器人第一股】',
            '银河通用 — 早期投资【~200亿+，国内最高估值】',
            '智元机器人 — 早期投资【~150-200亿】',
            '星尘智能 — Pre-A领投+A++追加【B轮估值~100亿+】',
            'TetherIA.ai — 天使轮领投，前特斯拉Optimus灵巧手',
            '乐享科技 — 天使轮即入并超额加投【9个月三轮近5亿】',
            '诺亦腾机器人 — Pre-A+轮追加，全球70%动捕份额',
            'RoboParty — 种子轮联合投资，全开源双足人形',
        ],
        'why': '产业链全覆盖视角独特，对具身智能"哪里卡脖子、哪里有机会"判断精准。',
    },
    {
        'rank': 5, 'name': '美团龙珠', 'rep': '王新宇（合伙人）',
        'tier': '🥇 第一优先级 · 必聊', 'tier_color': TIER1,
        'scale': '美团系双资本并行，三年累计投资 30+ 家机器人企业',
        'assessment': [
            '持有宇树科技约10.46%股份，为第二大股东',
            '自有场景（配送/零售/仓储）提供天然落地验证场',
            '王兴："对AI策略是进攻而不是防守"',
            '2024年AI相关投入超百亿，2025年8笔机器人投资',
        ],
        'projects': [
            '宇树科技 — B+/C轮连续追加，第二大股东(~10.46%)【IPO~420亿】',
            '银河通用 — 天使轮7亿联合领投【~200亿+】',
            '它石智航 — 天使+美团战投首次领投【~150-180亿】',
            '星海图 — A4/A5轮联合领投超1亿美元【~100亿+】',
            '自变量机器人 — A轮战投领投+龙珠跟投【~100亿+】',
            '康诺思腾 — C+轮8亿参投，医疗手术机器人',
        ],
        'why': '最具"场景+资本"双轮驱动力，机器人投资到真实落地有最完整闭环。',
    },
    {
        'rank': 6, 'name': 'IDG资本', 'rep': '牛奎光（合伙人）',
        'tier': '🥈 第二优先级 · 重点聊', 'tier_color': TIER2,
        'scale': '中国最早外资VC之一，管理规模超 1,500亿',
        'assessment': [
            '2024-2025年明显加速具身智能布局',
            '2025年投资数量增长18%，退出金额增长50%',
            '消费级具身智能天使轮领投（乐享科技近2亿）',
            '全球化视野和跨周期经验深厚',
        ],
        'projects': [
            '乐享科技 — 天使轮领投近2亿，9个月三轮近5亿',
            '银河通用 — 早期投资【~200亿+】',
            '加速进化 — 超亿元投资，人形机器人',
            '智谱AI — 大模型投资【港股市值~6500亿港元】',
            '梅卡曼德 — AI+工业机器人3D视觉',
            '小米集团 · 小鹏汽车 · 商汤科技 — 早期经典',
        ],
        'why': '老牌VC全球化视野，在消费级具身智能方向的判断值得关注。',
    },
    {
        'rank': 7, 'name': '源码资本', 'rep': '黄云刚 / 曹毅',
        'tier': '🥈 第二优先级 · 重点聊', 'tier_color': TIER2,
        'scale': '管理规模超 350亿，源码律动首期美元基金超1.5亿美元超募',
        'assessment': [
            '以字节跳动早期投资一战成名，命中率高',
            '在AI和机器人赛道布局精准（宇树+Kimi）',
            '"三横九纵"投资地图，硬科技为重要支柱',
            '加速进化Pre-A轮领投+A轮持续加码',
        ],
        'projects': [
            '宇树科技 — 早期投资，已启动IPO【~420亿】',
            '月之暗面(Kimi) — 早期投资【~200亿美元=1400亿】',
            '加速进化 — Pre-A轮领投+A轮加码，人形机器人',
            '银河通用 · 智元机器人 — 参与布局【均100亿+】',
            '字节跳动 · 美团 · 理想汽车 — 经典案例',
        ],
        'why': '曹毅个人影响力极高，"源码生态"已形成强大创业者网络。',
    },
    {
        'rank': 8, 'name': '五源资本', 'rep': '孟醒（合伙人，2024.10新加入）',
        'tier': '🥈 第二优先级 · 重点聊', 'tier_color': TIER2,
        'scale': '管理规模超 50亿美元，小米/快手/小鹏最早投资人',
        'assessment': [
            '"市场非共识"投资理念，"精选+超配"策略',
            '孟醒加入后加速具身智能布局',
            '此前已投云从科技、智行者、Momenta等AI项目',
            '2025-2026密集出手具身数据/飞行/仿生机器人',
        ],
        'projects': [
            '小米集团 — 天使投资方，最大机构投资人【市值~8000亿港元】',
            '地平线机器人 — 首批自动驾驶投资【市值~700-875亿港元】',
            '诺亦腾机器人 — 全球70%动捕份额',
            '微分智飞 — 天使+联合领投，飞行具身智能',
            '首形科技 — 过亿融资参投，情绪基座+仿生人脸',
            '地瓜机器人 — 机器人计算芯片【~80-100亿】',
        ],
        'why': '孟醒刚加入处于投资策略调整窗口，对具身智能+自动驾驶交叉领域有独特洞见。',
    },
    {
        'rank': 9, 'name': '启明创投', 'rep': '邝子平（创始主管合伙人）',
        'tier': '🥉 第三优先级 · 值得聊', 'tier_color': TIER3,
        'scale': '中国最头部双币VC之一，管理规模超 95亿美元',
        'assessment': [
            '在硬科技/半导体/AI领域积累深厚',
            '诺亦腾Pre-A+轮领投，切入具身智能数据基础设施',
            '小米早期投资人，对"软硬一体"理解深刻',
            '邝子平为中国VC界"教父级"人物',
        ],
        'projects': [
            '诺亦腾机器人 — Pre-A+轮领投',
            '原力灵机 — A轮+跟投，旷视系具身智能',
            '小米集团 · 美团 — 早期经典案例',
            '优必选 · 云知声 · 壁仞科技 · 爱芯元智 — 已上市',
            '文远知行 — L4自动驾驶',
            '智谱AI — 大模型早期参与【港股市值~6500亿港元】',
        ],
        'why': '邝子平对科技投资有跨越30年的周期视角，对当下AI泡沫与机遇有冷静判断。',
    },
    {
        'rank': 10, 'name': '中科创星', 'rep': '袁博（合伙人）',
        'tier': '🥈 第二优先级 · 重点聊', 'tier_color': TIER2,
        'scale': '管理规模超 140亿，累计投资 540+ 家企业',
        'assessment': [
            '"硬科技"概念的首创者和最坚定的实践者',
            '光电芯片领域已投资超180家企业',
            '提出"光+AI"核心策略，80%以上为首轮/二轮投资',
            '中科院西安光机所孵化，技术判断力行业顶级',
        ],
        'projects': [
            '曦智科技 — C轮超15亿(连续追加)【港股上市~814亿港元】',
            '智谱AI — 天使轮投资【港股市值~6500亿港元】',
            '本源量子 — 2018年布局，量子计算头部【~100亿】',
            '智元机器人 — 2023年布局【~150-200亿】',
            '源杰科技 — 第一个光芯片IPO(2022科创板)',
            '天科合达 — 碳化硅半导体龙头',
        ],
        'why': '最"纯粹"的硬科技投资者，对光子/光电芯片/量子计算有12年以上的积累。',
    },
    {
        'rank': 11, 'name': '深创投', 'rep': '刘苏华（总裁）',
        'tier': '🥈 第二优先级 · 重点聊', 'tier_color': TIER2,
        'scale': '中国最大国有创投，管理规模超 4,900亿，274家上市公司',
        'assessment': [
            '90%资金投向硬科技，84%投向初创/成长期企业',
            '2025设15.5亿AI+具身机器人基金、50亿半导体基金',
            '宇树B轮进入，估值8-10亿→120亿，回报数十倍',
            '退出项目IRR最高近700%',
        ],
        'projects': [
            '宇树科技 — B轮+追投，数十倍回报【IPO~420亿】',
            '摩尔线程 — Pre-A轮布局【科创板市值~2800-3000亿】',
            '智平方 — A系列领投超亿【~100亿+】',
            '乐聚智能 — 持股3.64%，创业板IPO受理',
            '越疆机器人 — 天使轮起多轮追投，全球出货第二',
            '中科飞测 — 已科创板上市',
        ],
        'why': '国资创投"天花板"，对半导体国产替代和机器人产业链的政策方向把握最准。',
    },
    {
        'rank': 12, 'name': '达晨财智', 'rep': '窦勇 / 邬曦',
        'tier': '🥉 第三优先级 · 值得聊', 'tier_color': TIER3,
        'scale': '管理规模超 660亿，2025年投资65个项目金额42.17亿',
        'assessment': [
            '2025年强势反弹，具身智能"本体→减速器→灵巧手→AI"全链布局',
            '获评甲子光年四大硬科技行业最佳投资机构',
            '智平方Pre-A轮联合领投，因时机器人B2轮领投',
            '极佳视界A2轮领投2亿，卡位物理AI赛道',
        ],
        'projects': [
            '智平方 — Pre-A联合领投数亿【~100亿+】',
            '因时机器人 — B2轮领投超亿，国内首款商业化灵巧手',
            '三凯机电 — A轮领投过亿，精密减速机',
            '极佳视界 — A2轮领投2亿，世界模型+具身大模型',
            '无问芯穹 — AI异构算力平台，打通7家国产芯片',
        ],
        'why': '老牌人民币基金2025年大举加仓具身智能，处于新一轮投资爆发期。',
    },
    {
        'rank': 13, 'name': '君联资本', 'rep': '李家庆（总裁）',
        'tier': '🥉 第三优先级 · 值得聊', 'tier_color': TIER3,
        'scale': '联想控股旗下，管理规模超 600亿，累计投资 600+ 企业',
        'assessment': [
            '与联想之星+联想创投形成"铁三角"，联想系具身生态核心支柱',
            '坚定押注"大小脑统一端到端大模型"，Pre-A++轮即领投自变量',
            '具身智能"数据→大模型→场景"三环覆盖：诺亦腾→自变量→原力灵机',
            '董事总经理纪海泉：具身智能正站在发展关键转折点',
        ],
        'projects': [
            '自变量机器人 — Pre-A++领投数亿→A+轮近10亿追投【~100亿+】',
            '原力灵机 — 天使2亿→A轮超额→A+轮，旷视姚班团队【累计近10亿】',
            '诺亦腾机器人 — Pre-A+轮参与，具身数据基础设施',
            '智在无界 — 联想之星天使领投，前智源北大团队',
            '宁德时代 · 科大讯飞 · B站 · 药明康德 — 经典案例',
        ],
        'why': '联想系产业资源最深+端到端大模型路线最坚定的实践者，在全栈具身智能产业链中扮演"连接器"角色。',
    },
    {
        'rank': 14, 'name': '联想创投', 'rep': '王光熙（联想集团VP）',
        'tier': '🥉 第三优先级 · 值得聊', 'tier_color': TIER3,
        'scale': '联想集团旗下CVC，管理规模超 200亿，机器人类布局 30+ 家',
        'assessment': [
            '唯一具备"投资+量产"闭环的产业CVC——联想南方基地已量产两款人形机器人',
            '2024-2026密集出手：星动纪元天使领投→戴盟天使+→原力灵机→微分智飞',
            '2026年战略转向："从投本体转向投核心零部件"——灵巧手/触觉传感器/关节模组',
            '联想之星+君联资本+联想创投合计布局机器人 40+ 家，构建最大CVC机器人生态',
        ],
        'projects': [
            '星动纪元 — 天使轮领投→Pre-A追投，清华系【~100亿+】',
            '戴盟机器人 — 天使+联合投资，全球唯一毫米级视触觉传感器',
            '跨维智能 — 战略轮领投，Sim2Real 3D VLA大模型',
            '逐际动力 — 早期轮，估值从3-4亿→30-40亿',
            '本末科技 · 原力灵机 · 维他动力 · 微分智飞 · 途见科技',
        ],
        'why': '最"接地气"的产业CVC——2周试产/3个月转量产的制造能力，2026年战略转向上游零部件，卡位最具价值的产业链环节。',
    },
    {
        'rank': 15, 'name': '鼎晖投资', 'rep': '王霖（创始合伙人）',
        'tier': '🥈 第二优先级 · 重点聊', 'tier_color': TIER2,
        'scale': '中国最大PE之一，管理规模超 1,700亿',
        'assessment': [
            '鼎晖VGC专注科技创新早中期投资',
            '星动纪元A轮近5亿联合领投，2025已交付超200台',
            '具身智能以领投大额A轮为特色',
            '具备从VC到PE再到并购的全阶段投资能力',
        ],
        'projects': [
            '星动纪元 — A轮近5亿联合领投(海尔资本)【~100亿+】',
            '云深处 — 四足机器人"六小龙"之一，近5亿新融资',
            '竹马创新 — 天使+跟投，为具身智能采集三维数据',
            '商汤科技 · 蚂蚁集团 · 美的集团 — 经典案例',
        ],
        'why': 'PE思维引入VC硬科技投资，对商业化落地和规模化扩产有独特资本方案。',
    },
    {
        'rank': 16, 'name': '祥峰投资', 'rep': '夏志进（管理合伙人）',
        'tier': '🥈 第二优先级 · 重点聊', 'tier_color': TIER2,
        'scale': '淡马锡集团旗下，管理规模约 200亿人民币',
        'assessment': [
            '宇树科技首个外部机构投资者（2020年Pre-A轮）',
            '地平线2016年A轮投资，市值近1200亿港元',
            '在半导体领域培育10家独角兽级企业',
            '2025年完成二期天使基金超5亿募集',
        ],
        'projects': [
            '宇树科技 — 2020年Pre-A轮，首个外部机构股东(现象级)【IPO~420亿】',
            '地平线 — 2016年A轮，港股上市市值近1200亿港元',
            '极智嘉 — 仓储机器人龙头，2025年港股上市',
            '世航智能 — A轮领投数亿，万米级海洋具身机器人',
            '曦智科技 · 芯驰科技 · 松灵机器人',
        ],
        'why': '"逆共识"投资能力全榜最稀缺——所有人没看懂宇树/地平线时重注进入。',
    },
    {
        'rank': 17, 'name': '真格基金', 'rep': '戴雨森 / 方爱之',
        'tier': '🥉 第三优先级 · 值得聊', 'tier_color': TIER3,
        'scale': '中国最头部天使投资机构，管理规模超 100亿',
        'assessment': [
            '核心能力是"最早发现"——天使/种子轮进入',
            '偏好年轻技术型创始人，系出"追觅系"生态',
            '乐享科技成立当月即进入，持股6%',
            '2024年底密集布局消费级具身智能',
        ],
        'projects': [
            '乐享科技 — 天使轮即入(持股6%)，9个月三轮近5亿',
            '非夕机器人 — 国内自适应机器人先驱',
            '云望创新 — 早期领投，全球首款全自动AI康复机器人',
            '大象机器人 · 享刻智能 — 消费级机器人',
            '月之暗面(Kimi) — 参与投资【~200亿美元=1400亿】',
        ],
        'why': '全行业最强"看人"能力——想知道下一个稚晖君在哪，最好的交流对象。',
    },
    {
        'rank': 18, 'name': '松禾资本', 'rep': '罗飞（创始合伙人）',
        'tier': '🥉 第三优先级 · 值得聊', 'tier_color': TIER3,
        'scale': '深圳老牌VC，管理规模超 240亿，累计投资 500+ 企业',
        'assessment': [
            '2025.12-2026.1创造"18天三连IPO"纪录',
            '壁仞科技投资2000万美元，账面回报超60倍',
            '在半导体+机器人+AI的交叉点布局精准',
            '硬科技企业投资超200家，早期项目占比超70%',
        ],
        'projects': [
            '壁仞科技 — 投资2000万美元，港交所IPO千亿港元，60倍回报',
            '影身智能 — 天使至Pre-A连续追投，原生3D世界模型',
            '大疆创新 · 商汤科技 · 优必选 — 经典案例',
            '五一视界(51WORLD) — "Physical AI第一股"',
            '曦望Sunrise — 近10亿融资，全栈AI算力芯片',
        ],
        'why': 'IPO兑现能力极强，对硬科技从投资到上市的全周期理解深刻。',
    },
    {
        'rank': 19, 'name': '峰瑞资本', 'rep': '沈炯 / 李丰',
        'tier': '🥉 第三优先级 · 值得聊', 'tier_color': TIER3,
        'scale': '早期VC，管理规模超 100亿',
        'assessment': [
            '2024-2025在具身智能形成清晰"清华生态"布局',
            '天使轮领投为主，后续持续追投',
            '与智谱Z基金、水木清华基金深度绑定',
            '产业链：本体→灵巧手（因时/星际光年）→关节模组',
        ],
        'projects': [
            '动易科技 — 天使领投+超额追投，AI Native人形机器人',
            '星际光年 — 天使领投，Pantheon Hand性能提升300%',
            '因时机器人 — A轮+B3轮持续支持，首款商业化灵巧手',
            '逐际动力 — 天使轮起多轮跟投，阿里+蔚来押注',
            '百曜科技 — 天使领投，AI虚拟细胞大模型',
        ],
        'why': '清华系AI创业生态理解最深，灵巧手关键零部件赛道布局最早最全。',
    },
    {
        'rank': 20, 'name': '明势创投', 'rep': '黄明明（创始人）',
        'tier': '🥉 第三优先级 · 值得聊', 'tier_color': TIER3,
        'scale': '专注早期科技投资，理想汽车最早投资人',
        'assessment': [
            '理想汽车最早投资人，回报数百倍',
            '对"从0到1"的硬科技创业有深刻理解',
            '2025年积极参与云鲸智能具身智能转型融资',
            '"超级捕手"型投资人——投一个中一个',
        ],
        'projects': [
            '理想汽车 — 最早投资人，回报数百倍【市值~1500亿港元】',
            '云鲸智能 — 1亿美元融资跟投，进军家庭具身智能【~100亿】',
            '小牛电动 — 早期投资，已纳斯达克上市',
            '镁伽机器人 — 生命科学自动化',
            '酷家乐 · 神策数据 — 经典案例',
        ],
        'why': '"硬件产品到平台生态"路径有亲身陪跑经验，产品化建议非常实用。',
    },
]

for inst in institution_data:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide)
    add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), fill_color=inst['tier_color'])

    # LEFT PANEL: name, rank, tier
    left_panel_w = Inches(4.0)
    add_rect(slide, Inches(0), Inches(0.06), left_panel_w, Inches(7.38), fill_color=BG_ACCENT)

    # Rank big number
    add_textbox(slide, Inches(0.5), Inches(0.4), Inches(1.5), Inches(1.2),
                f"#{inst['rank']}", font_size=72, color=inst['tier_color'], bold=True)

    # Name
    add_textbox(slide, Inches(0.5), Inches(1.6), Inches(3.3), Inches(0.8),
                inst['name'], font_size=36, color=WHITE, bold=True)

    # Tier badge
    tier_bg = add_rect(slide, Inches(0.5), Inches(2.4), Inches(3.3), Inches(0.45), fill_color=inst['tier_color'])
    tf = tier_bg.text_frame
    p = tf.paragraphs[0]
    p.text = inst['tier']
    p.font.size = Pt(14)
    p.font.bold = True
    p.font.color.rgb = BG_DARK
    p.alignment = PP_ALIGN.CENTER

    # Rep
    add_textbox(slide, Inches(0.5), Inches(3.1), Inches(3.3), Inches(0.5),
                f"👤 {inst['rep']}", font_size=13, color=WHITE_SOFT)

    # Scale
    add_textbox(slide, Inches(0.5), Inches(3.6), Inches(3.3), Inches(0.7),
                f"💰 {inst['scale']}", font_size=12, color=GRAY)

    # Divider
    add_rect(slide, Inches(0.5), Inches(4.4), Inches(3.3), Inches(0.01), fill_color=inst['tier_color'])

    # Why section
    add_textbox(slide, Inches(0.5), Inches(4.6), Inches(3.3), Inches(0.4),
                '🎯 值得交流的原因', font_size=13, color=inst['tier_color'], bold=True)
    add_textbox(slide, Inches(0.5), Inches(5.0), Inches(3.3), Inches(2.0),
                inst['why'], font_size=12, color=WHITE_SOFT)

    # RIGHT PANEL: Assessment + Projects
    right_x = Inches(4.4)

    # Assessment
    add_textbox(slide, right_x, Inches(0.4), Inches(5), Inches(0.5),
                '📋 投资能力评估', font_size=18, color=WHITE, bold=True)

    for i, point in enumerate(inst['assessment']):
        add_textbox(slide, right_x + Inches(0.3), Inches(1.0 + i * 0.45), Inches(8.3), Inches(0.5),
                    f'▸ {point}', font_size=13, color=WHITE_SOFT)

    # Divider
    y_assess_end = Inches(1.0 + len(inst['assessment']) * 0.45 + 0.2)
    add_rect(slide, right_x, y_assess_end, Inches(8.5), Inches(0.01), fill_color=GOLD)

    # Star projects
    add_textbox(slide, right_x, y_assess_end + Inches(0.2), Inches(5), Inches(0.5),
                f'⭐ 明星项目（{len(inst["projects"])}个）', font_size=18, color=GOLD, bold=True)

    proj_y = y_assess_end + Inches(0.7)
    half = (len(inst['projects']) + 1) // 2
    cols = [right_x, right_x + Inches(4.3)]
    for idx, proj in enumerate(inst['projects']):
        col = 0 if idx < half else 1
        row = idx if idx < half else idx - half
        x = cols[col]
        y = proj_y + row * Inches(0.42)
        add_textbox(slide, x + Inches(0.2), y, Inches(4.0), Inches(0.42),
                    f'• {proj}', font_size=11, color=WHITE_SOFT)

    add_rect(slide, Inches(0), Inches(7.44), Inches(13.333), Inches(0.06), fill_color=inst['tier_color'])
    print(f"  Institution slide: {inst['name']}")

# ═══════════════════════════════════════════════════════════════
# SLIDE: PRIORITY STRATEGY
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), fill_color=GOLD)
add_textbox(slide, Inches(0.8), Inches(0.5), Inches(10), Inches(0.7), '🎯 三层优先级沟通策略', font_size=34, color=WHITE, bold=True)
add_rect(slide, Inches(0.8), Inches(1.15), Inches(2.5), Inches(0.015), fill_color=GOLD)

tiers_info = [
    ('🥇 第一优先级 · 必聊（5家）', TIER1,
     ['红杉中国', '高瓴资本', '蓝驰创投', '经纬创投', '美团龙珠'],
     '具身智能赛道最核心的定价者和生态构建者，交流含金量最高。覆盖几乎所有头部项目的布局视角。'),
    ('🥈 第二优先级 · 重点聊（7家）', TIER2,
     ['IDG资本', '源码资本', '五源资本', '中科创星', '深创投', '鼎晖投资', '祥峰投资'],
     '在特定维度有独特优势：早期发现能力/硬科技深度/退出能力/生态资源。与第一梯队形成互补视角。'),
    ('🥉 第三优先级 · 值得聊（8家）', TIER3,
     ['启明创投', '达晨财智', '君联资本', '联想创投', '真格基金', '松禾资本', '峰瑞资本', '明势创投'],
     '各有特色能力（天使投资/产业CVC/IPO退出/清华生态），可作为高质量补充交流，丰富整体判断。'),
]

for ti, (title, color, firms, desc) in enumerate(tiers_info):
    y = Inches(1.6 + ti * 1.85)
    # Tier card
    add_rect(slide, Inches(0.8), y, Inches(11.7), Inches(1.65), fill_color=BG_CARD)
    # Color bar
    add_rect(slide, Inches(0.8), y, Inches(0.06), Inches(1.65), fill_color=color)

    add_textbox(slide, Inches(1.2), y + Inches(0.1), Inches(8), Inches(0.4),
                title, font_size=20, color=color, bold=True)

    # Firm chips
    chip_x = Inches(1.2)
    for firm in firms:
        chip = add_rect(slide, chip_x, y + Inches(0.6), Inches(1.35), Inches(0.38), fill_color=color)
        tf = chip.text_frame
        p = tf.paragraphs[0]
        p.text = firm
        p.font.size = Pt(11)
        p.font.bold = True
        p.font.color.rgb = BG_DARK
        p.alignment = PP_ALIGN.CENTER
        chip_x += Inches(1.5)

    add_textbox(slide, Inches(1.2), y + Inches(1.1), Inches(10.5), Inches(0.45),
                desc, font_size=13, color=WHITE_SOFT)

# Bottom note
add_textbox(slide, Inches(0.8), Inches(7.0), Inches(12), Inches(0.35),
            '💡 建议：第一优先级安排在精力最充沛的时段，每家准备2-3个有针对性的问题。', font_size=12, color=GRAY)

add_rect(slide, Inches(0), Inches(7.44), Inches(13.333), Inches(0.06), fill_color=GOLD)
print("Priority strategy slide done")

# ═══════════════════════════════════════════════════════════════
# SLIDE: HONORABLE MENTIONS
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), fill_color=GOLD)
add_textbox(slide, Inches(0.8), Inches(0.5), Inches(10), Inches(0.7), '📊 补充：未进前20但值得关注的机构', font_size=30, color=WHITE, bold=True)

honorable = [
    ('砺思资本', '曹曦', 'Monolith，管理~100亿。宇树/Kimi/沐曦/乐享/地瓜。福布斯Midas #39', 'AI单一主线"狙击手"，Preqin全球第四'),
    ('金石投资', '常军胜', '中信证券直投，管理~500亿。宇树B2轮领投近10亿', '券商直投退出能力最强，IPO路径把控精准'),
    ('耀途资本', '白宗义', '管理~40亿。爱芯元智(港股)/壁仞(港股)/Credo(纳斯达克$110亿)', '半导体&AI交叉投资体系化最强，天使/A轮命中多个IPO'),
    ('华控基金', '华桦/金豫江', '清华系，管理~200亿。沃飞长空(eVTOL)/摩尔线程', '军工+低空经济差异化赛道，10人专职产业研究团队'),
    ('水木清华基金', '王学辉', '第一支高校校友基金。松延动力/星际光年灵巧手/零次方', '"清华创业第一站"，种子期最强风向标'),
    ('芯联资本', '袁锋', '芯联集成CVC，首期12.5亿。袁锋(前广汽资本CEO/投过地平线/速腾聚创)', '半导体CVC新锐，"资本+制造"双轮驱动'),
    ('英诺基金', '祝晓成', '清华系天使，管理数十亿。松延动力/加速进化/千诀科技/云深处', '极早期"清华生态"入口，2025具身智能出手近30次'),
    ('元璟资本', '刘毅然', '阿里系，星动纪元Pre-A/有鹿/至简动力/斜跃智能', '理想汽车生态圈'),
    ('北极光创投', '邓锋/宋高广', '芯片创业教父，兆易创新/韦尔股份经典', '半导体产业链资源极深'),
]

# Table header
add_textbox(slide, Inches(0.8), Inches(1.3), Inches(2.8), Inches(0.35), '机构', font_size=12, color=GRAY, bold=True)
add_textbox(slide, Inches(3.8), Inches(1.3), Inches(1.8), Inches(0.35), '参会代表', font_size=12, color=GRAY, bold=True)
add_textbox(slide, Inches(5.8), Inches(1.3), Inches(3.8), Inches(0.35), '核心亮点', font_size=12, color=GRAY, bold=True)
add_textbox(slide, Inches(9.8), Inches(1.3), Inches(3.0), Inches(0.35), '值得关注的理由', font_size=12, color=GRAY, bold=True)
add_rect(slide, Inches(0.8), Inches(1.65), Inches(12.0), Inches(0.01), fill_color=GOLD)

for i, (name, rep, highlight, reason) in enumerate(honorable):
    y = Inches(1.8 + i * 0.52)
    if i % 2 == 0:
        add_rect(slide, Inches(0.8), y - Inches(0.02), Inches(12.0), Inches(0.44), fill_color=BG_CARD)
    add_textbox(slide, Inches(1.0), y, Inches(2.6), Inches(0.35), name, font_size=13, color=WHITE, bold=True)
    add_textbox(slide, Inches(3.8), y, Inches(1.8), Inches(0.35), rep, font_size=12, color=WHITE_SOFT)
    add_textbox(slide, Inches(5.8), y, Inches(3.8), Inches(0.35), highlight, font_size=12, color=WHITE_SOFT)
    add_textbox(slide, Inches(9.8), y, Inches(3.0), Inches(0.35), reason, font_size=12, color=GRAY)

add_rect(slide, Inches(0), Inches(7.44), Inches(13.333), Inches(0.06), fill_color=GOLD)
print("Honorable mentions slide done")

# ═══════════════════════════════════════════════════════════════
# THANK YOU / END SLIDE
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), fill_color=GOLD)

add_textbox(slide, Inches(1.5), Inches(2.0), Inches(10), Inches(1.2),
            '2026 投资界 SuperLink 大会', font_size=28, color=GOLD, bold=False)
add_textbox(slide, Inches(1.5), Inches(2.7), Inches(10), Inches(1.0),
            '祝交流顺利，收获满满 🤝', font_size=48, color=WHITE, bold=True)

add_rect(slide, Inches(1.5), Inches(3.9), Inches(10), Inches(0.015), fill_color=GOLD)

add_textbox(slide, Inches(1.5), Inches(4.3), Inches(10), Inches(0.5),
            '数据截至 2026.06.03  |  基于公开信息整理  |  仅供内部参考', font_size=14, color=GRAY)

add_textbox(slide, Inches(1.5), Inches(5.0), Inches(10), Inches(1.0),
            '硬科技 · AI · 具身智能\n前20家值得交流的投资机构', font_size=22, color=WHITE_SOFT)

add_rect(slide, Inches(0), Inches(7.44), Inches(13.333), Inches(0.06), fill_color=GOLD)
print("Thank you slide done")

# ── Save ───────────────────────────────────────────────────────
output_path = '/Users/oran/Documents/cc/SuperLink大会_前20机构筛选.pptx'
prs.save(output_path)
print(f"\n✅ Saved to: {output_path}")
print(f"Total slides: {len(prs.slides)}")
