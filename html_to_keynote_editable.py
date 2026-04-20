#!/usr/bin/env python3
"""
Convert the AI research HTML deck into an editable PPTX.
All text, cards, tables are native PowerPoint objects so they can be edited
in Keynote / PowerPoint.
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# ── colour palette ──────────────────────────────────────────
BG      = RGBColor(0x0c, 0x0e, 0x1a)   # #0c0e1a
BG2     = RGBColor(0x12, 0x14, 0x28)   # #121428
SURFACE = RGBColor(0x16, 0x1b, 0x2e)   # #161b2e
INK     = RGBColor(0xc0, 0xca, 0xf5)   # #c0caf5
INK2    = RGBColor(0x7a, 0x88, 0xb8)   # #7a88b8
INK3    = RGBColor(0x4a, 0x55, 0x88)   # #4a5588
BLUE    = RGBColor(0x7a, 0xa2, 0xf7)   # #7aa2f7
PURPLE  = RGBColor(0xbb, 0x9a, 0xf7)   # #bb9af7
CYAN    = RGBColor(0x7d, 0xcf, 0xff)   # #7dcfff
AMBER   = RGBColor(0xe0, 0xaf, 0x68)   # #e0af68
GREEN   = RGBColor(0x9e, 0xce, 0x6a)   # #9ece6a
RED     = RGBColor(0xf7, 0x76, 0x8e)   # #f7768e

# ── helpers ─────────────────────────────────────────────────
def set_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_tx(slide, left, top, width, height, text,
           size=14, color=INK, bold=False, font='Inter',
           align=PP_ALIGN.LEFT, line_spacing=1.2):
    """Add an editable text box."""
    box = slide.shapes.add_textbox(Inches(left), Inches(top),
                                    Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font
    p.alignment = align
    p.line_spacing = line_spacing
    return box

def add_bullet_tx(slide, left, top, width, height, lines,
                  size=14, color=INK2, font='Inter', line_spacing=1.6):
    """Add a text box with multiple bullet paragraphs."""
    box = slide.shapes.add_textbox(Inches(left), Inches(top),
                                    Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = line
        p.font.size = Pt(size)
        p.font.color.rgb = color
        p.font.name = font
        p.line_spacing = line_spacing
    return box

def add_card(slide, left, top, width, height,
             fill=SURFACE, border=BLUE, border_alpha=0.18):
    """Add a rounded-rectangle card."""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(left), Inches(top), Inches(width), Inches(height))
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.color.rgb = border
    shape.line.width = Pt(1)
    # corner radius (0–1)
    shape.adjustments[0] = 0.06
    return shape

def add_card_with_text(slide, left, top, width, height,
                       label, title, body,
                       title_color=BLUE, title_size=20,
                       label_color=INK3, body_color=INK2,
                       card_border=BLUE, card_fill=SURFACE):
    """Card + label + title + body text all in one helper."""
    card = add_card(slide, left, top, width, height,
                    fill=card_fill, border=card_border)
    # label
    add_tx(slide, left + 0.15, top + 0.12, width - 0.3, 0.25,
           label, size=9, color=label_color, font='JetBrains Mono')
    # title
    add_tx(slide, left + 0.15, top + 0.35, width - 0.3, 0.4,
           title, size=title_size, color=title_color, bold=True)
    # body
    add_tx(slide, left + 0.15, top + 0.75, width - 0.3, height - 0.9,
           body, size=12, color=body_color, line_spacing=1.5)
    return card

def add_tag(slide, left, top, text, color=BLUE, bg_alpha=SURFACE):
    """Rounded pill tag."""
    # estimate width from text length (~0.1" per char + padding)
    w = min(max(len(text) * 0.09 + 0.3, 0.6), 2.0)
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(left), Inches(top), Inches(w), Inches(0.28))
    shape.fill.solid()
    shape.fill.fore_color.rgb = bg_alpha
    shape.line.color.rgb = color
    shape.line.width = Pt(0.5)
    shape.adjustments[0] = 0.5
    tf = shape.text_frame
    tf.word_wrap = False
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(10)
    p.font.color.rgb = color
    p.font.name = 'JetBrains Mono'
    p.alignment = PP_ALIGN.CENTER
    return shape

def add_progress(slide, pct, color1=BLUE, color2=AMBER):
    """Thin gradient-ish progress bar at bottom."""
    h = 7.5 - 0.04
    # full bar bg
    bg = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(0), Inches(h), Inches(13.333 * pct / 100), Inches(0.04))
    bg.fill.solid()
    bg.fill.fore_color.rgb = color1
    bg.line.fill.background()
    return bg

def add_snum(slide, num, total):
    add_tx(slide, 11.8, 0.25, 1.2, 0.3,
           f"{num:02d} / {total:02d}",
           size=9, color=INK3, font='JetBrains Mono', align=PP_ALIGN.RIGHT)

# ── slide builders ──────────────────────────────────────────

def build_cover(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_bg(slide, BG)
    add_snum(slide, 1, 10)
    add_progress(slide, 10)

    # kicker
    add_tx(slide, 1.0, 2.8, 8.0, 0.3,
           "Industry Research · 2026",
           size=10, color=AMBER, font='JetBrains Mono')
    # title line 1
    add_tx(slide, 1.0, 3.1, 10.0, 0.9,
           "AI 智能助手", size=56, color=BLUE, bold=True)
    # title line 2
    add_tx(slide, 1.0, 3.9, 10.0, 0.6,
           "工具调研报告", size=38, color=INK2)
    # lede
    add_tx(slide, 1.0, 4.6, 10.0, 0.5,
           "交易平台 AI 应用全景扫描 —— 从投研助手到 AI Agent，从行业标配到新兴趋势。",
           size=16, color=INK2)
    # tags
    tags = [("Binance", BLUE), ("OKX", BLUE), ("Bitget", BLUE),
            ("富途牛牛", AMBER), ("老虎证券", AMBER)]
    x = 1.0
    for t, c in tags:
        tw = len(t) * 0.09 + 0.35
        add_tag(slide, x, 5.2, t, color=c)
        x += tw + 0.12


def build_overview(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, BG)
    add_snum(slide, 2, 10)
    add_progress(slide, 20)

    add_tx(slide, 1.0, 0.6, 8.0, 0.3, "Landscape",
           size=10, color=AMBER, font='JetBrains Mono')
    add_tx(slide, 1.0, 0.9, 11.0, 0.7,
           "三大应用方向，两大阵营", size=42, color=INK, bold=True)

    cards = [
        ("方向 01 · 新兴趋势", "AI Agent",
         "面向开发者 / 高阶交易者。通过多轮对话实现行情分析、交易下单、管理订单。Binance、OKX、Bitget 已上线。",
         BLUE, SURFACE),
        ("方向 02 · 行业标配", "AI 投研助手",
         "面向普通用户。基于大模型+微调，自然语言提问快速了解代币/股票。券商平台用户感知极强。",
         AMBER, SURFACE),
        ("方向 03 · 辅助场景", "风控 / 客服 / 策略",
         "AI 风控降本 20%、客服机器人（用户反馈负面）、AI 策略机器人（用户保持怀疑）。",
         PURPLE, SURFACE),
    ]
    cw = 3.6
    gap = 0.2
    x0 = 1.0
    for i, (lbl, ttl, body, col, fill) in enumerate(cards):
        x = x0 + i * (cw + gap)
        add_card_with_text(slide, x, 2.0, cw, 3.5,
                           lbl, ttl, body,
                           title_color=col, card_border=col, card_fill=fill)


def build_ai_agent(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, BG)
    add_snum(slide, 3, 10)
    add_progress(slide, 30)

    add_tx(slide, 1.0, 0.6, 8.0, 0.3, "Emerging Trend",
           size=10, color=AMBER, font='JetBrains Mono')
    add_tx(slide, 1.0, 0.9, 11.0, 0.7,
           "AI Agent\n交易助手的下一个形态", size=38, color=INK, bold=True)

    # 2-col cards
    cw = 5.4
    gap = 0.3
    x0 = 1.0
    cards = [
        ("核心能力", "",
         "• 多轮对话交互实现行情分析\n• 交易下单、管理订单、访问账户\n• 调用 Skills 和 API 接口完成复杂任务\n• 覆盖衍生品、保证金、资产管理等",
         INK, INK2),
        ("用户反馈", "",
         "• 功能很新（2026年3月上线），感知不强\n• 观望情绪重，对安全性有担忧\n• 认知：AI 能在「研究、风控、复盘」提供价值\n• 但最终下单和风险决策仍要靠自己",
         INK, INK2),
    ]
    for i, (lbl, ttl, body, tcol, bcol) in enumerate(cards):
        x = x0 + i * (cw + gap)
        card = add_card(slide, x, 1.9, cw, 2.8)
        add_tx(slide, x + 0.15, 2.05, cw - 0.3, 0.25, lbl,
               size=9, color=INK3, font='JetBrains Mono')
        add_tx(slide, x + 0.15, 2.35, cw - 0.3, 2.4, body,
               size=12, color=bcol, line_spacing=1.6)

    # bottom insight card
    add_card(slide, 1.0, 4.9, 11.3, 1.2, border=BLUE)
    add_tx(slide, 1.15, 5.05, 11.0, 0.25, "// binance-insight",
           size=9, color=INK3, font='JetBrains Mono')
    add_tx(slide, 1.15, 5.35, 11.0, 0.7,
           "定位：为有经验交易者提供基础增值服务，通过提高交易频次和交易额驱动收入。"
           "内部目标：带动 FTT 提升 ~10%，渗透率 30%，日均使用 ≥2 次。",
           size=13, color=INK2, line_spacing=1.5)


def build_research_assistant(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, BG)
    add_snum(slide, 4, 10)
    add_progress(slide, 40)

    add_tx(slide, 1.0, 0.6, 8.0, 0.3, "Industry Standard",
           size=10, color=AMBER, font='JetBrains Mono')
    add_tx(slide, 1.0, 0.9, 11.0, 0.5,
           "AI 投研助手 · 行业共识与标配", size=38, color=INK, bold=True)
    add_tx(slide, 1.0, 1.45, 11.0, 0.4,
           "基于大模型+微调，通过自然语言提问，快速了解代币/股票相关内容。",
           size=14, color=INK2)

    cards = [
        ("本质", "",
         "辅助研究工具。减少用户手动外部搜索，定位偏「决策辅助」。",
         AMBER),
        ("用户反馈", "",
         "偏正向。帮助「节省时间、提高效率、筛选机会」，大幅降低新项目研究门槛。",
         GREEN),
        ("不足之处", "",
         "建议偏保守、偏模糊，实际决策价值有限。需要模型 Fine-tuning 和多模型验证。",
         RED),
    ]
    cw = 3.6
    gap = 0.2
    x0 = 1.0
    for i, (lbl, ttl, body, col) in enumerate(cards):
        x = x0 + i * (cw + gap)
        card = add_card(slide, x, 2.1, cw, 2.0, border=col)
        add_tx(slide, x + 0.15, 2.25, cw - 0.3, 0.25, lbl,
               size=9, color=INK3, font='JetBrains Mono')
        add_tx(slide, x + 0.15, 2.55, cw - 0.3, 1.5, body,
               size=12, color=INK2, line_spacing=1.5)

    # bottom card
    add_card(slide, 1.0, 4.3, 11.3, 1.0, border=INK3)
    add_tx(slide, 1.15, 4.45, 11.0, 0.25, "// binance-metrics",
           size=9, color=INK3, font='JetBrains Mono')
    add_tx(slide, 1.15, 4.75, 11.0, 0.5,
           "渗透率约 35%（内部属于高频刚需水平）。定位：提升日活和使用率，"
           "为后续打通「投研→交易」闭环做铺垫。",
           size=13, color=INK2, line_spacing=1.5)


def build_matrix(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, BG)
    add_snum(slide, 5, 10)
    add_progress(slide, 50)

    add_tx(slide, 1.0, 0.6, 8.0, 0.3, "Platform Matrix",
           size=10, color=AMBER, font='JetBrains Mono')
    add_tx(slide, 1.0, 0.9, 11.0, 0.5,
           "五大平台 · AI 能力全景", size=38, color=INK, bold=True)

    # native table
    rows, cols = 6, 6
    table = slide.shapes.add_table(rows, cols,
        Inches(1.0), Inches(1.7), Inches(11.3), Inches(4.0)).table

    headers = ["平台", "AI 投研", "AI Agent", "策略机器人", "客服 AI", "核心亮点"]
    for i, h in enumerate(headers):
        cell = table.cell(0, i)
        cell.text = h
        p = cell.text_frame.paragraphs[0]
        p.font.size = Pt(9)
        p.font.color.rgb = INK3
        p.font.name = 'JetBrains Mono'
        p.font.bold = True
        cell.fill.solid()
        cell.fill.fore_color.rgb = BG2

    data = [
        ["Binance",     "✓ BiBi AI",  "✓ 11 Skills",  "✓",           "✗ 负面",    "渗透率 35%，目标 FTT +10%"],
        ["OKX",         "✓",          "✓ OnchainOS",  "✓ AI Bot",    "✗ 负面",    "链上+CEX 无缝切换"],
        ["Bitget",      "✓",          "✓ GetAgent",   "✓ 一键跟单",  "△",        "研究→下单→持仓一站式闭环"],
        ["富途牛牛",     "✓ 牛牛AI",   "△ 即将推出",    "△ 部分市场",  "✓",        "选股逻辑透明，用户感知最强"],
        ["老虎证券",     "✓ Tiger AI", "✗ NA",         "✗",           "✓",        "类似富途，功能完整"],
    ]
    color_map = {"✓": GREEN, "✗": RED, "△": AMBER}
    for r, row in enumerate(data, start=1):
        for c, val in enumerate(row):
            cell = table.cell(r, c)
            cell.text = val
            p = cell.text_frame.paragraphs[0]
            p.font.size = Pt(11)
            p.font.name = 'Inter'
            if c == 0:
                p.font.bold = True
                p.font.color.rgb = INK
            elif c < 5:
                p.font.color.rgb = color_map.get(val[:1], INK2)
                p.font.bold = True
            else:
                p.font.color.rgb = INK2
            cell.fill.solid()
            cell.fill.fore_color.rgb = BG if r % 2 == 1 else BG2


def build_expert(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, BG)
    add_snum(slide, 6, 10)
    add_progress(slide, 60)

    add_tx(slide, 1.0, 0.5, 8.0, 0.25, "Expert Interview",
           size=10, color=AMBER, font='JetBrains Mono')
    add_tx(slide, 1.0, 0.75, 11.0, 0.5,
           "专家访谈 · 五大核心结论", size=38, color=INK, bold=True)

    items = [
        ("01 · 战略定位",
         "Binance 将 AI 作为基础增值服务，目的是驱动交易收入，而非直接收 AI 订阅费。"
         "当前 9.99 美元/月只是形式，真正看的是间接转化。", BLUE),
        ("02 · 核心指标",
         "最核心指标是渗透率，不是 ROI。DAU 2000万，投研助手渗透率 35%（高频刚需），Agent 目标 30%。", AMBER),
        ("03 · 核心场景",
         "现阶段最核心场景是「交易辅助/Agent」和「投研助手」。Agent 3月刚公测，仍处于早期。", CYAN),
        ("04 · 最大门槛",
         "最大门槛不是用户需求，而是安全性、准确性和稳定性。"
         "单独账户+本地密钥+限额确认比多给策略建议更重要。", RED),
        ("05 · 内部提效",
         "AI 在风控和审核方面已产生明确价值，帮助相关人工人力 HC 减少约 20%。AI 团队约 50 人。", GREEN),
    ]
    y = 1.4
    for lbl, body, col in items:
        h = 1.05
        add_card(slide, 1.0, y, 11.3, h, border=col)
        add_tx(slide, 1.15, y + 0.08, 11.0, 0.22, lbl,
               size=9, color=INK3, font='JetBrains Mono')
        add_tx(slide, 1.15, y + 0.32, 11.0, 0.65, body,
               size=12, color=INK2, line_spacing=1.4)
        y += h + 0.12


def build_metrics(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, BG)
    add_snum(slide, 7, 10)
    add_progress(slide, 70)

    add_tx(slide, 1.0, 0.6, 8.0, 0.3, "Key Metrics",
           size=10, color=AMBER, font='JetBrains Mono')
    add_tx(slide, 1.0, 0.9, 11.0, 0.5,
           "数据不说谎", size=38, color=INK, bold=True, align=PP_ALIGN.CENTER)

    metrics = [
        ("35", "%", "投研助手渗透率", "高频刚需水平", BLUE),
        ("30", "%", "AI Agent 目标渗透率", "内部预期", AMBER),
        ("10", "%", "FTT 提升目标", "Agent 驱动", BLUE),
        ("20", "%", "风控人力减少", "AI 提效", GREEN),
    ]
    cw = 2.8
    gap = 0.3
    x0 = 1.3
    for i, (num, unit, lbl, sub, col) in enumerate(metrics):
        x = x0 + i * (cw + gap)
        add_tx(slide, x, 2.0, cw, 0.9, num, size=72, color=col, bold=True,
               align=PP_ALIGN.CENTER)
        add_tx(slide, x, 2.85, cw, 0.3, unit, size=14, color=INK2,
               align=PP_ALIGN.CENTER)
        add_tx(slide, x, 3.15, cw, 0.3, lbl, size=11, color=INK3,
               align=PP_ALIGN.CENTER)
        add_tx(slide, x, 3.45, cw, 0.25, sub, size=10, color=col,
               align=PP_ALIGN.CENTER)

    # bottom card
    add_card(slide, 1.0, 4.3, 11.3, 0.9, border=INK3)
    add_tx(slide, 1.15, 4.55, 11.0, 0.5,
           "Binance DAU 2000 万（全球口径）· AI 团队约 50 人 · 投研团队 AI 占比 1/3",
           size=14, color=INK2, align=PP_ALIGN.CENTER)


def build_user_feedback(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, BG)
    add_snum(slide, 8, 10)
    add_progress(slide, 80)

    add_tx(slide, 1.0, 0.6, 8.0, 0.3, "User Insights",
           size=10, color=AMBER, font='JetBrains Mono')
    add_tx(slide, 1.0, 0.9, 11.0, 0.5,
           "用户反馈 · 三类声音", size=38, color=INK, bold=True)

    cards = [
        ("positive · 投研助手", GREEN,
         "「节省时间、提高效率、便于筛选机会」\n\n"
         "富途用户：AI 选股逻辑很透明，会告诉你为什么选这只股票，而不是给黑箱结果。"),
        ("neutral · ai agent", AMBER,
         "「期待但观望」\n\n"
         "用户认可 AI 能在研究、风控、复盘提供价值，但最终下单和风险决策仍要靠自己。对安全性有担忧。"),
        ("negative · 客服 ai", RED,
         "「回答模板化、敷衍」\n\n"
         "标准问题/简单排障有用，但复杂问题（KYC、出金、账户冻结）用户更在意能否快速转人工。"),
    ]
    cw = 3.7
    gap = 0.15
    x0 = 1.0
    for i, (lbl, col, body) in enumerate(cards):
        x = x0 + i * (cw + gap)
        add_card(slide, x, 1.8, cw, 3.5, border=col)
        add_tx(slide, x + 0.15, 1.95, cw - 0.3, 0.25, lbl,
               size=9, color=col, font='JetBrains Mono')
        add_tx(slide, x + 0.15, 2.25, cw - 0.3, 3.0, body,
               size=12, color=INK2, line_spacing=1.6)


def build_outlook(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, BG)
    add_snum(slide, 9, 10)
    add_progress(slide, 90)

    add_tx(slide, 1.0, 0.6, 8.0, 0.3, "Outlook",
           size=10, color=AMBER, font='JetBrains Mono')
    add_tx(slide, 1.0, 0.9, 11.0, 0.7,
           "未来趋势\n安全性是最大门槛", size=38, color=INK, bold=True)

    # 2 col cards
    cards = [
        ("short-term · 6-12m", INK,
         "• 投研助手继续成为标配，渗透率向 50% 迈进\n"
         "• Agent 从「辅助下单」进化到「策略执行」\n"
         "• 富途、老虎等券商平台跟进 Agent 功能\n"
         "• 多模型交互验证成为投研助手的标准配置"),
        ("long-term · 2-3y", INK,
         "• 「投研→交易」闭环完全打通\n"
         "• 隔离子账户 + 本地密钥 + 限额确认成为安全标准\n"
         "• AI 风控从降本转向主动防御\n"
         "• 语音交互、复杂任务执行准确率大幅提升"),
    ]
    cw = 5.5
    gap = 0.3
    x0 = 1.0
    for i, (lbl, tcol, body) in enumerate(cards):
        x = x0 + i * (cw + gap)
        add_card(slide, x, 1.9, cw, 2.6)
        add_tx(slide, x + 0.15, 2.05, cw - 0.3, 0.25, lbl,
               size=9, color=INK3, font='JetBrains Mono')
        add_tx(slide, x + 0.15, 2.35, cw - 0.3, 2.2, body,
               size=13, color=INK2, line_spacing=1.6)

    # quote
    add_tx(slide, 1.0, 4.8, 11.3, 0.6,
           '“对于交易平台来说，AI 是否「有用」，不只取决于它能不能给建议，'
           '更取决于它能不能让用户放心用。”',
           size=15, color=AMBER, line_spacing=1.5)


def build_thanks(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, BG)
    add_snum(slide, 10, 10)
    add_progress(slide, 100)

    add_tx(slide, 1.0, 2.0, 11.3, 1.0, "Thanks.",
           size=96, color=BLUE, bold=True, align=PP_ALIGN.CENTER)
    add_tx(slide, 1.0, 3.1, 11.3, 0.4,
           "AI 智能助手工具调研 · 2026\n数据来源：平台公开信息、社区反馈、专家访谈",
           size=14, color=INK2, align=PP_ALIGN.CENTER, line_spacing=1.5)

    tags = ["#AI-Agent", "#投研助手", "#Fintech", "#交易平台"]
    x = 4.0
    for t in tags:
        tw = len(t) * 0.09 + 0.35
        add_tag(slide, x, 3.8, t, color=BLUE)
        x += tw + 0.15


# ── main ────────────────────────────────────────────────────
def main():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    build_cover(prs)
    build_overview(prs)
    build_ai_agent(prs)
    build_research_assistant(prs)
    build_matrix(prs)
    build_expert(prs)
    build_metrics(prs)
    build_user_feedback(prs)
    build_outlook(prs)
    build_thanks(prs)

    out = "AI-智能助手工具调研-可编辑.pptx"
    prs.save(out)
    print(f"Saved: {out}  ({len(prs.slides)} slides)")


if __name__ == "__main__":
    main()
