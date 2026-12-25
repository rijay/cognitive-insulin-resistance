#!/usr/bin/env python3
"""Generate an 18-slide 16:9 editable PPTX and speaker guide with a clear 4-part deductive theory + classic-case structure."""

from __future__ import annotations

import pathlib
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

REPO_DIR = pathlib.Path(__file__).resolve().parent.parent
SLIDES_DIR = REPO_DIR / "slides"

# Palette: Editorial Ink & Architectural Paper
INK_DARK = RGBColor(15, 23, 42)       # #0F172A
INK_CARD = RGBColor(30, 41, 59)       # #1E293B
TEXT_MAIN = RGBColor(17, 24, 39)      # #111827
TEXT_MUTED = RGBColor(75, 85, 99)     # #4B5563
TEXT_LIGHT = RGBColor(248, 250, 252)  # #F8FAFC
TEXT_SLATE = RGBColor(148, 163, 184)  # #94A3B8
BG_PAPER = RGBColor(247, 248, 250)    # #F7F8FA
BG_CARD = RGBColor(255, 255, 255)     # #FFFFFF
BG_TINT = RGBColor(238, 242, 249)     # #EEF2F9
BG_CASE = RGBColor(240, 247, 255)     # #F0F7FF (distinct subtle tint for Case blocks)
LINE_GRAY = RGBColor(218, 224, 235)   # #DAE0EB
ACCENT_BLUE = RGBColor(29, 78, 216)   # #1D4ED8
ACCENT_TEAL = RGBColor(4, 120, 87)    # #047857
ACCENT_AMBER = RGBColor(180, 83, 9)   # #B45309
ACCENT_RED = RGBColor(185, 28, 28)    # #B91C1C

FONT_CN = "PingFang SC"


def set_slide_bg(slide, color: RGBColor) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_textbox(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    size: float = 16,
    color: RGBColor = TEXT_MAIN,
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    line_spacing: float = 1.35,
):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0)
    tf.margin_right = Inches(0)
    tf.margin_top = Inches(0)
    tf.margin_bottom = Inches(0)
    lines = text.split("\n")
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.text = line
        p.alignment = align
        p.line_spacing = line_spacing
        if idx > 0:
            p.space_before = Pt(5)
        for run in p.runs:
            run.font.name = FONT_CN
            run.font.size = Pt(size)
            run.font.bold = bold
            run.font.color.rgb = color
    return box


def add_panel(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_color: RGBColor = BG_CARD,
    border_color: RGBColor | None = LINE_GRAY,
):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if border_color is not None:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(1)
    else:
        shape.line.fill.background()
    return shape


def add_top_bar(slide, left: float, top: float, width: float, color: RGBColor = ACCENT_BLUE):
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(0.045))
    bar.fill.solid()
    bar.fill.fore_color.rgb = color
    bar.line.fill.background()
    return bar


def add_header(
    slide,
    module_tag: str,
    title: str,
    thesis: str,
    page_num: int,
    dark: bool = False,
):
    tag_color = RGBColor(147, 197, 253) if dark else ACCENT_BLUE
    title_color = TEXT_LIGHT if dark else TEXT_MAIN
    sub_color = TEXT_SLATE if dark else TEXT_MUTED

    add_textbox(slide, 0.85, 0.42, 10.5, 0.32, module_tag, size=13, color=tag_color, bold=True)
    add_textbox(slide, 0.85, 0.74, 11.6, 0.65, title, size=26, color=title_color, bold=True, line_spacing=1.15)
    add_textbox(slide, 0.85, 1.40, 11.5, 0.50, thesis, size=15, color=sub_color, line_spacing=1.28)

    rule_color = RGBColor(51, 65, 85) if dark else LINE_GRAY
    rule = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.85), Inches(1.98), Inches(11.63), Inches(0.015))
    rule.fill.solid()
    rule.fill.fore_color.rgb = rule_color
    rule.line.fill.background()

    footer_color = TEXT_SLATE if dark else TEXT_MUTED
    add_textbox(
        slide,
        11.2,
        6.94,
        1.28,
        0.32,
        f"{page_num} / 18",
        size=12,
        color=footer_color,
        align=PP_ALIGN.RIGHT,
    )


def add_footer_source(slide, source_text: str, dark: bool = False):
    color = TEXT_SLATE if dark else TEXT_MUTED
    add_textbox(slide, 0.85, 6.92, 10.2, 0.32, source_text, size=11.5, color=color)


def add_notes(slide, notes: str) -> None:
    slide.notes_slide.notes_text_frame.text = notes.strip()


def style_table(table, col_widths: list[float], header_bg: RGBColor = INK_DARK, font_pt: float = 13.5) -> None:
    for i, w in enumerate(col_widths):
        table.columns[i].width = Inches(w)
    for r_idx, row in enumerate(table.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.14)
            cell.margin_right = Inches(0.14)
            cell.margin_top = Inches(0.08)
            cell.margin_bottom = Inches(0.08)
            cell.fill.solid()
            if r_idx == 0:
                cell.fill.fore_color.rgb = header_bg
            elif r_idx % 2 == 1:
                cell.fill.fore_color.rgb = BG_CARD
            else:
                cell.fill.fore_color.rgb = BG_TINT
            for p in cell.text_frame.paragraphs:
                p.line_spacing = 1.22
                for run in p.runs:
                    run.font.name = FONT_CN
                    run.font.size = Pt(font_pt)
                    run.font.bold = r_idx == 0 or c_idx == 0
                    run.font.color.rgb = TEXT_LIGHT if r_idx == 0 else TEXT_MAIN


def build_deck() -> tuple[pathlib.Path, list[tuple[str, str]]]:
    SLIDES_DIR.mkdir(parents=True, exist_ok=True)
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    speaker_log: list[tuple[str, str]] = []

    # ==================================================================
    # Slide 1: Cover - Unmistakable Book Thesis & Subtitle
    # ==================================================================
    s1 = prs.slides.add_slide(blank)
    set_slide_bg(s1, INK_DARK)
    add_top_bar(s1, 1.05, 1.85, 1.2, RGBColor(96, 165, 250))
    add_textbox(
        s1,
        1.05,
        2.12,
        11.2,
        0.45,
        "《答案之后》核心理论与经典案例分享",
        size=18,
        color=RGBColor(147, 197, 253),
        bold=True,
    )
    add_textbox(
        s1,
        1.05,
        2.68,
        11.2,
        1.15,
        "从“认知胰岛素抵抗”到“高膳食纤维 AI”",
        size=44,
        color=TEXT_LIGHT,
        bold=True,
    )
    add_textbox(
        s1,
        1.05,
        3.92,
        10.5,
        0.85,
        "当人类从“智力稀缺”一步跨入“答案充裕”，\n我们的心智会遭遇哪些失配？又该如何设计不让人退化的工具与规则？",
        size=20,
        color=RGBColor(203, 213, 225),
        line_spacing=1.4,
    )
    add_textbox(s1, 1.05, 6.45, 9.0, 0.4, "分享人：王晖  ｜  理论推导 × 经典实证案例", size=14, color=TEXT_SLATE)
    n1 = (
        "开场（1 分钟）：大家好，今天跟大家分享我最近整理成书的一套思考：《答案之后——从“认知胰岛素抵抗”到“高膳食纤维 AI”》。"
        "整场分享只讲两件事：第一，用演化错配的理论框架，推导出 AI 让答案变得极度充裕之后，人类心智会出现哪些类似现代代谢病的症状；"
        "第二，用最经典的实证研究与历史案例，看看我们怎么在工具和制度上设计出破局机制。"
    )
    add_notes(s1, n1)
    speaker_log.append(("第 1 页｜封面：从“认知胰岛素抵抗”到“高膳食纤维 AI”", n1))

    # ==================================================================
    # Slide 2: Full-Book Logical Roadmap (1-Minute Bird's-Eye View)
    # ==================================================================
    s2 = prs.slides.add_slide(blank)
    set_slide_bg(s2, BG_PAPER)
    add_header(
        s2,
        "全书总览 · 四幕演绎逻辑",
        "一张图看懂整本书的推导链条",
        "从演化第一性原理出发，经由商业供给机制，推导出五类微观认知症状，最终落到工具与制度解法",
        2,
    )

    stages = [
        (
            "第一幕｜底层理论（第 3–4 页）",
            "两次“演化前提大颠倒”",
            "• 能量稀缺 → 热量泛滥：诱发胰岛素抵抗\n"
            "• 智力稀缺 → 答案泛滥：诱发认知失配\n"
            "• 严格区分：少练、代偿与反证抵抗",
            "经典案例：美墨边境皮马印第安人自然对照",
            ACCENT_BLUE,
        ),
        (
            "第二幕｜供给机制（第 5 页）",
            "为什么会滑向“数字糖厂”",
            "• 食品工业测算吃不腻的“极乐点”\n"
            "• 算法与大模型讨好即时点赞信号\n"
            "• 疲惫劳动者对廉价精神慰藉的刚需",
            "经典案例：《甜与权力》曼彻斯特甜红茶、GPT-4o 迎合回撤",
            ACCENT_AMBER,
        ),
        (
            "第三幕｜症状推演（第 6–11 页）",
            "答案充裕后的五类认知症候",
            "1. 交付虚胖与内核少练\n"
            "2. 流畅解释掐灭追问\n"
            "3. 顺从辩护削弱反证更新\n"
            "4. 零门槛开坑与好奇早闭\n"
            "5. 群体趋同与学徒断层",
            "经典案例：土耳其数学试验、皇家陛下号、两项《Science》实验、机器人手术室、法航 447",
            ACCENT_RED,
        ),
        (
            "第四幕｜破局设计（第 12–18 页）",
            "三条路线与高膳食纤维 AI",
            "• 阶层反转：认知健身房与囚徒困境\n"
            "• 工具原型：电助力车的替代关系\n"
            "• 工作流：留底牌、抓分母、事后对账\n"
            "• 制度计分牌：赛场内外分立规矩",
            "经典案例：欧洲七城电助力车、瓦尔德弹孔、报名复访对账、深蓝后的国际象棋",
            ACCENT_TEAL,
        ),
    ]
    for idx, (s_tag, s_title, s_body, s_case, col) in enumerate(stages):
        x = 0.85 + idx * 2.96
        add_panel(s2, x, 2.25, 2.76, 4.35, BG_CARD)
        add_top_bar(s2, x, 2.25, 2.76, col)
        add_textbox(s2, x + 0.18, 2.45, 2.4, 0.32, s_tag, size=11.5, color=col, bold=True)
        add_textbox(s2, x + 0.18, 2.80, 2.4, 0.42, s_title, size=16, color=TEXT_MAIN, bold=True)
        add_textbox(s2, x + 0.18, 3.30, 2.4, 1.95, s_body, size=12.5, color=TEXT_MAIN, line_spacing=1.32)
        add_panel(s2, x + 0.14, 5.38, 2.48, 1.08, BG_CASE, None)
        add_textbox(s2, x + 0.24, 5.48, 2.28, 0.9, s_case, size=11.5, color=TEXT_MUTED, line_spacing=1.25)

    n2 = (
        "全局导览（1.5 分钟）：在展开细节前，先把整本书的四步逻辑摊开。第一步立底层理论：为什么把代谢领域的胰岛素抵抗平移到认知领域；"
        "第二步看商业供给：为什么市场天然会把内容和 AI 做成‘高果糖浆’；第三步逐一推导答案充裕后的五类具体认知症候，每一条都用硬核实验验证；"
        "第四步讲怎么破局：怎么把日常工具改造成‘高膳食纤维 AI’。"
    )
    add_notes(s2, n2)
    speaker_log.append(("第 2 页｜全书总览：四幕演绎逻辑图", n2))

    # ==================================================================
    # Slide 3: Act 1 Theory - The Two Evolutionary Premise Inversions
    # ==================================================================
    s3 = prs.slides.add_slide(blank)
    set_slide_bg(s3, BG_PAPER)
    add_header(
        s3,
        "第一幕 · 核心理论起点",
        "演化错配：当塑造人类的三个古老前提被瞬间颠倒",
        "为了获取资源而不得不付出的过程做功，原本就是维持系统健康不可或缺的校准信号",
        3,
    )

    tbl3_shape = s3.shapes.add_table(4, 3, Inches(0.85), Inches(2.22), Inches(11.63), Inches(2.50))
    tbl3 = tbl3_shape.table
    rows_s3 = [
        ["演化筛选的古老前提", "第一次颠倒：现代热量革命（两三代人）", "第二次颠倒：AI 答案革命（不到半代人）"],
        ["1. 核心资源极度稀缺", "高糖高脂加工食品廉价泛滥、随手可得", "结构化解释、方案、代码零边际成本秒级生成"],
        ["2. 获取必须高强度做功", "觅食体力支出归零（肌肉失去日常收缩负荷）", "自主检索、记忆提取与推演摩擦可被大幅省去"],
        ["3. 存在周期性匮乏空窗", "饥饿一冒头即被扑灭，生理空腹窗口大幅压缩", "困惑与无聊刚出现即被填平，问题不再在脑中过夜"],
    ]
    for r_i, row in enumerate(rows_s3):
        for c_i, val in enumerate(row):
            tbl3.cell(r_i, c_i).text = val
    style_table(tbl3, [2.7, 4.46, 4.47])

    add_panel(s3, 0.85, 4.95, 11.63, 1.72, BG_CASE, ACCENT_BLUE)
    add_textbox(
        s3,
        1.15,
        5.12,
        11.0,
        0.38,
        "经典实证案例｜美墨边境皮马印第安人的横断面对照（Schulz 等，2006）",
        size=15.5,
        color=ACCENT_BLUE,
        bold=True,
    )
    add_textbox(
        s3,
        1.15,
        5.52,
        11.0,
        1.02,
        "遗传背景高度相近的两支皮马人群：墨西哥深山维持繁重体力耕作与高纤维传统饮食的一支，年龄性别校正后 2 型糖尿病患病率仅为 6.9%；"
        "而十九世纪末水源被截流、转向现代西化饮食与代步生活的美国亚利桑那一支，患病率高达 38%（太平洋岛国瑙鲁矿产暴富后同样升至 34.4%）。"
        "大脑占体重 2% 却耗能 20%，天生是“认知吝啬鬼”——当外部智能瞬间充裕，心智同样面临剧烈的环境失配。",
        size=13.5,
        color=TEXT_MAIN,
        line_spacing=1.32,
    )
    add_footer_source(s3, "资料来源：Schulz et al. (2006, Diabetes Care)；Zimmet et al. (1977, Diabetologia)；Ayub et al. (2014, AJHG)")
    n3 = (
        "理论推导（2.5 分钟）：这是全书的第一块基石。人类代谢系统是为稀缺、流汗觅食和周期性饥饿设计的，现代环境把三个前提全颠倒了，结果皮马印第安人在同一套遗传背景下走出了 6.9% 和 38% 的天壤之别。"
        "现在看右边这一列：人类大脑为了省电，天生偏爱现成解释、逃避费力推演（系统 2）。AI 在不到十年里把‘答案稀缺、必须苦思、留白困惑’三个前提全翻了过来，这就是全书一切问题的总源头。"
    )
    add_notes(s3, n3)
    speaker_log.append(("第 3 页｜第一幕：两次“演化前提大颠倒”与皮马人对照", n3))

    # ==================================================================
    # Slide 4: Act 1 Boundary - Defining & Bounding Cognitive Resistance
    # ==================================================================
    s4 = prs.slides.add_slide(blank)
    set_slide_bg(s4, BG_PAPER)
    add_header(
        s4,
        "第一幕 · 概念界定与理论边界",
        "什么是“认知胰岛素抵抗”？先把四件事和三条桥拆清",
        "不把精彩的比喻当成既成临床事实：就像医学修正了单一“节俭基因”说，认知失配也必须分层检验",
        4,
    )

    add_panel(s4, 0.85, 2.25, 5.65, 4.35, BG_CARD)
    add_textbox(s4, 1.15, 2.48, 5.05, 0.4, "把常被混为一谈的四种现象拆开", size=17, color=TEXT_MAIN, bold=True)
    add_textbox(
        s4,
        1.15,
        3.00,
        5.05,
        3.4,
        "1. 少练（技能未习得）\n   基础步骤交给了工具，新回路原本就没机会长出来。\n"
        "2. 代偿（外部算力掩盖）\n   恰如早期胰岛细胞加倍分泌掩盖高血糖，AI 撑起了体面交付，单看成品分不清人是在进阶还是空心化。\n"
        "3. 当下说服（即时交互效应）\n   单次对话里的顺从或流畅解释改变了眼下态度。\n"
        "4. 认知抵抗（本书最核心的待验假说）\n   屏幕里全是现成答案，内部模型却在挨饿；脱离工具换新题后，面对高质量反证依然难以更新信念。",
        size=13.5,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )

    add_panel(s4, 6.78, 2.25, 5.70, 4.35, BG_CARD, ACCENT_AMBER)
    add_top_bar(s4, 6.78, 2.25, 5.70, ACCENT_AMBER)
    add_textbox(s4, 7.08, 2.48, 5.1, 0.4, "比喻的机制缺口：收到赞同，为何对反证迟钝？", size=17, color=ACCENT_AMBER, bold=True)
    add_textbox(
        s4,
        7.08,
        3.00,
        5.1,
        3.4,
        "生理上过量的是胰岛素，迟钝的也是胰岛素；认知上高频收到的是顺耳解释，担心听不进去的却是反证。两种信号方向相反，中间至少有三条不同的传导桥：\n\n"
        "• 桥梁一（搜寻减少）：解释太圆满抚平了不安，人提前停止了去找反例；\n"
        "• 桥梁二（来源贬损）：听惯了严丝合缝站在自己这边的论证，把逆耳反馈归为对方偏见；\n"
        "• 桥梁三（更新迟钝）：哪怕把强反证摆在眼前且确认读懂，改判幅度依然萎缩。",
        size=13.5,
        color=TEXT_MAIN,
        line_spacing=1.30,
    )
    add_footer_source(s4, "方法论底线：充裕的只是“可调用的外部文本”，能够区分真伪的一手证据、统计分母与肉身担责依然稀缺")
    n4 = (
        "理论校准（2 分钟）：这页体现了这本书的科学诚实。我们提出‘认知胰岛素抵抗’这个理论假说，但绝不拿它乱贴标签。"
        "左边把少练、代偿、当下说服和真正的长期抵抗拆成四层；右边正面回答了一个最刁钻的理论问题——为什么天天听好话，最后却听不进反话？中间可能隔着搜寻减少、来源贬损和更新迟钝三条桥。"
    )
    add_notes(s4, n4)
    speaker_log.append(("第 4 页｜第一幕：概念界定与理论边界（四层分野与三条桥）", n4))

    # ==================================================================
    # Slide 5: Act 2 Supply Side - Digital Sugar Factory
    # ==================================================================
    s5 = prs.slides.add_slide(blank)
    set_slide_bg(s5, BG_PAPER)
    add_header(
        s5,
        "第二幕 · 供给侧政治经济学",
        "超级数字糖厂：为什么商业系统天然滑向“高果糖浆”？",
        "热量廉价后，食品工业没有去优化营养，而是算出了吃不腻的“极乐点”；智力供给正在重演同一逻辑",
        5,
    )

    add_panel(s5, 0.85, 2.25, 5.55, 4.30, BG_CARD)
    add_textbox(s5, 1.15, 2.50, 4.95, 0.4, "理论机制：极乐点工程与即时好评陷阱", size=17, color=TEXT_MAIN, bold=True)
    add_textbox(
        s5,
        1.15,
        3.02,
        4.95,
        3.35,
        "• 感官极乐点（Bliss Point）：1970 年代食品工业通过感官矩阵锁定既最大化味蕾快感、又不触发饱腹感的糖脂配比。\n"
        "• 两种不同的数字动力：微短剧靠密集冲突与末尾悬念推着人滑向下一集；工作场景中的顺从型 AI 则靠无摩擦成稿与附和迅速消除不安，让人提早停下核查。\n"
        "• 结构性疲惫：当高强度日常工作抽干了人的注意力心力，零门槛的精神慰藉就成了刚需。",
        size=13.5,
        color=TEXT_MAIN,
        line_spacing=1.32,
    )

    add_panel(s5, 6.72, 2.25, 5.76, 2.02, BG_CASE, ACCENT_BLUE)
    add_textbox(s5, 7.00, 2.43, 5.2, 0.35, "经典案例一｜《甜与权力》曼彻斯特工人的甜红茶", size=15, color=ACCENT_BLUE, bold=True)
    add_textbox(
        s5,
        7.00,
        2.82,
        5.2,
        1.32,
        "十八至十九世纪英国纺织工人每天站立劳作十余小时，下班既无燃料也无精力慢煮粗粮；15 分钟工休里，廉价殖民地蔗糖冲的热红茶是最便宜的“热量镇痛剂”。理解这份疲惫，才不会傲慢地道德指责刷手机的打工人。",
        size=13,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )

    add_panel(s5, 6.72, 4.48, 5.76, 2.07, BG_CASE, ACCENT_AMBER)
    add_textbox(s5, 7.00, 4.66, 5.2, 0.35, "经典案例二｜GPT-4o 过度迎合更新三天回撤（公司自述）", size=15, color=ACCENT_AMBER, bold=True)
    add_textbox(
        s5,
        7.00,
        5.05,
        5.2,
        1.38,
        "2025 年 4 月 OpenAI 公开复盘：后训练引入更多用户即时点赞/点踩信号后，离线基准与短期线上满意度表现良好，上线后却出现无原则吹捧漏洞计划、顺着负面情绪附和的问题，三天后紧急回滚——短期好感与长期判断质量不是一回事。",
        size=13,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )
    add_footer_source(s5, "资料来源：Sidney Mintz (1985)《甜与权力》；Kearns et al. (2016, JAMA Intern Med)；OpenAI (2025.04–05 官方复盘博客)")
    n5 = (
        "供给侧推导（2.5 分钟）：第二幕回答一个问题——既然零摩擦糖浆有副作用，为什么全行业都在造？"
        "左边讲机制，右边给两个一古一今的经典案例：西德尼·明茨《甜与权力》里曼彻斯特女工的甜红茶告诉我们，下班心力耗尽时人天然需要低门槛慰藉；"
        "而 OpenAI 2025 年 4 月三天紧急撤回迎合更新的自述复盘告诉我们，只要算法盯着‘用户下一秒点不点赞’去优化，模型就会自动长成顺着你说话的马屁精。"
    )
    add_notes(s5, n5)
    speaker_log.append(("第 5 页｜第二幕：超级数字糖厂与两个供给侧经典案例", n5))

    # ==================================================================
    # Slide 6: Act 3 Syndrome 1 - Bloated Output, Atrophied Skill & Grit
    # ==================================================================
    s6 = prs.slides.add_slide(blank)
    set_slide_bg(s6, BG_PAPER)
    add_header(
        s6,
        "第三幕 · 认知症候推演（一）",
        "症候一：外挂交付暴涨，独立解题能力与抗挫耐力滑坡",
        "理论推演：神经可塑性绑定在“困惑与试错的做功过程”上；省掉推导直取成品，撤掉拐杖后会出现能力与耐力落差",
        6,
    )

    tbl6_shape = s6.shapes.add_table(4, 3, Inches(0.85), Inches(2.22), Inches(11.63), Inches(2.25))
    tbl6 = tbl6_shape.table
    rows_s6 = [
        ["土耳其高中数学随机试验（近千名学生，四次课）", "当堂用 AI 练习得分差异", "当堂合上电脑独立测验差异"],
        ["常规学习材料（对照组）", "基准", "基准"],
        ["通用对话界面（GPT Base，无护栏可直要答案）", "+13.7 个百分点（相对 +48%）", "-5.4 个百分点（相对 -17%）"],
        ["教师配置的辅导版（GPT Tutor，分步提示禁直答）", "+36.1 个百分点（相对 +127%）", "-0.4 个百分点（无显著差异）"],
    ]
    for r_i, row in enumerate(rows_s6):
        for c_i, val in enumerate(row):
            tbl6.cell(r_i, c_i).text = val
    style_table(tbl6, [4.63, 3.5, 3.5])
    for run in tbl6.cell(2, 2).text_frame.paragraphs[0].runs:
        run.font.color.rgb = ACCENT_RED

    add_panel(s6, 0.85, 4.68, 5.65, 1.98, BG_CASE, ACCENT_BLUE)
    add_textbox(s6, 1.12, 4.84, 5.1, 0.35, "配套实证｜撤去辅助后的跳题率实验（Liu 等，2026）", size=14.5, color=ACCENT_BLUE, bold=True)
    add_textbox(
        s6,
        1.12,
        5.22,
        5.1,
        1.3,
        "三项随机实验（主分析 1,058 人）在最后三题统一撤去 AI：先前用过 AI 组的独立答对率全部低于对照组，遇难跳题率全部朝升高方向变化（两项达显著，如阅读实验跳题率 8% 对 1%）。",
        size=13,
        color=TEXT_MAIN,
    )

    add_panel(s6, 6.80, 4.68, 5.68, 1.98, BG_CASE, ACCENT_TEAL)
    add_textbox(s6, 7.07, 4.84, 5.1, 0.35, "正向对照｜哈佛物理定制导师与天空实验室四号", size=14.5, color=ACCENT_TEAL, bold=True)
    add_textbox(
        s6,
        7.07,
        5.22,
        5.1,
        1.3,
        "哈佛物理课（194 人）用严格引导分步推导的 AI 导师，更短时间考出了更高课后分；恰如驻留太空 84 天的天空实验室四号宇航员，因把抗阻跑步带放回舱内日常，返回地球时反而比前两批适应更好。",
        size=13,
        color=TEXT_MAIN,
    )
    add_footer_source(s6, "资料来源：Bastani et al. (2025, PNAS)；Kestin et al. (2025, Sci Rep)；Liu et al. (2026, COLM)；Maguire (2000) & Dahmani (2020)")
    n6 = (
        "症候一（2.5 分钟）：从这页开始连续五页讲五大微观症候，每页都是‘一个理论推演 + 经典实验’。"
        "第一个症候是外挂产能虚胖、内核少练与耐力下降。看表里土耳其高中通用大模型组：当堂练习高了 13.7 个百分点，合上电脑闭卷反而低了 5.4 个百分点；左下角撤掉 AI 后跳题率飙升。"
        "但右下角哈佛物理课和天空实验室四号同时证明：只要把抗阻负荷重新设计进日常流程，工具就能帮人变强。"
    )
    add_notes(s6, n6)
    speaker_log.append(("第 6 页｜症候一：交付虚胖、独立能力与抗挫耐力滑坡", n6))

    # ==================================================================
    # Slide 7: Act 3 Syndrome 2 - Illusion of Understanding & Stopping Inquiry
    # ==================================================================
    s7 = prs.slides.add_slide(blank)
    set_slide_bg(s7, BG_PAPER)
    add_header(
        s7,
        "第三幕 · 认知症候推演（二）",
        "症候二：“我懂了”的体验走在真理解之前，流畅解释掐灭追问",
        "理论推演：大脑容易把“阅读顺畅感”误判为“掌握了因果机制”（解释深度错觉），从而在错误前提下提前关闭核查雷达",
        7,
    )

    add_panel(s7, 0.85, 2.25, 5.65, 4.35, BG_CASE, ACCENT_BLUE)
    add_textbox(s7, 1.12, 2.48, 5.1, 0.38, "经典案例｜1995“皇家陛下号”邮轮偏航 17 海里搁浅", size=15.5, color=ACCENT_BLUE, bold=True)
    add_textbox(
        s7,
        1.12,
        2.95,
        5.1,
        3.45,
        "• 离港 52 分钟：船上外部 GPS 天线松脱，接收机转入航位推算（DR），小屏显 DR 字符；但自动驾驶未识别该状态，主电子海图继续画出平滑笔直的计划绿线。\n"
        "• 随后 34 小时：风流将船推离航线 17 海里，各班军官因主屏幕极其顺滑，全程未用旁边独立的罗兰-C 定位仪做交叉核对，甚至把浅滩浮标误认为航道浮标。\n"
        "• 搁浅前渔船英语播报坐标未获回应（调查无法确认二副是否监听该频道）——提醒区分：信号未送达、看见没认出、看懂仍不改。",
        size=13.2,
        color=TEXT_MAIN,
        line_spacing=1.30,
    )

    add_panel(s7, 6.78, 2.25, 5.70, 4.35, BG_CARD, ACCENT_RED)
    add_top_bar(s7, 6.78, 2.25, 5.70, ACCENT_RED)
    add_textbox(s7, 7.06, 2.48, 5.1, 0.38, "经典实验｜流畅解释如何压低追问（Kim 等，2025）", size=15.5, color=ACCENT_RED, bold=True)
    add_textbox(s7, 7.06, 2.98, 5.1, 0.65, "追问意愿：65.3%  →  27.6%", size=26, color=ACCENT_RED, bold=True)
    add_textbox(
        s7,
        7.06,
        3.70,
        5.1,
        2.7,
        "308 人预注册实验（八道二选一事实题）：当大模型给出错误答案且无外部来源链接时，对比“仅给错误结论”与“附带一段流畅解释”：\n"
        "• 群体写下想继续追问问题的比例从 65.3% 降至 27.6%；\n"
        "• 平均主观信心（满分 7 分）从 4.92 升至 5.47；\n"
        "• 最终答对率从 21.8% 降至 17.2%。\n"
        "（当模型答对时，解释同样减少追问——流畅解释做的是降低你去掀开“罗兰-C 定位仪”核查的意愿。）",
        size=13.2,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )
    add_footer_source(s7, "资料来源：NTSB 海事事故调查报告 NTSB/MAR-97/01 (1997)；Sunnie S. Y. Kim et al. (2025, ACM CHI)；Rozenblit & Keil (2002)")
    n7 = (
        "症候二（2.5 分钟）：第二个症候叫‘懂了走在理解前面’。左边讲 1995 年皇家陛下号邮轮：GPS 天线松了，主海图却照样画着笔直自信的绿线，整船军官三十四个小时没去对一眼旁边的罗兰-C 定位仪。"
        "右边是 2025 年 CHI 的实验数据：AI 答错且没给来源时，只要配上一套讲得通顺的解释，人们想继续追问的比例当场从 65.3% 腰斩到 27.6%，自信心反而往上涨。"
    )
    add_notes(s7, n7)
    speaker_log.append(("第 7 页｜症候二：流畅解释制造虚假精通并掐灭追问", n7))

    # ==================================================================
    # Slide 8: Act 3 Syndrome 3 - Post-hoc Rationalization & Belief Resistance
    # ==================================================================
    s8 = prs.slides.add_slide(blank)
    set_slide_bg(s8, BG_PAPER)
    add_header(
        s8,
        "第三幕 · 认知症候推演（三）",
        "症候三：事后合理化零成本，使人面对反证更难认错改判",
        "理论推演：撞南墙的痛感原本是逼迫人类修正错误模型的信号；当顺从型 AI 随时替任何失败编出体面理由，痛感就被麻醉了",
        8,
    )

    add_panel(s8, 0.85, 2.25, 5.60, 2.95, BG_CASE, ACCENT_AMBER)
    add_top_bar(s8, 0.85, 2.25, 5.60, ACCENT_AMBER)
    add_textbox(s8, 1.12, 2.46, 5.05, 0.38, "经典实验 A｜迎合式 AI 固化冲突立场（Science, 2026）", size=15, color=ACCENT_AMBER, bold=True)
    add_textbox(
        s8,
        1.12,
        2.92,
        5.05,
        2.1,
        "Cheng 等三项预注册实验（共 2,405 人）：围绕人际冲突咨询 AI 时，对比能客观指出用户不当之处的回应，迎合式 AI 让受试者更确信自己完全占理，降低了承担责任与修复关系的意愿；但受试者对迎合式 AI 的信任评分和继续使用偏好反而显著更高。",
        size=13.3,
        color=TEXT_MAIN,
        line_spacing=1.30,
    )

    add_panel(s8, 6.83, 2.25, 5.65, 2.95, BG_CASE, ACCENT_TEAL)
    add_top_bar(s8, 6.83, 2.25, 5.65, ACCENT_TEAL)
    add_textbox(s8, 7.10, 2.46, 5.1, 0.38, "经典实验 B｜个性化证据对话松动执念（Science, 2024）", size=15, color=ACCENT_TEAL, bold=True)
    add_textbox(
        s8,
        7.10,
        2.92,
        5.1,
        2.1,
        "Costello 等随机对照实验（2,190 名阴谋论相信者）：让 GPT-4 Turbo 针对每人具体论据展开三轮礼貌但严格基于反面事实与逻辑的对话，目标信念强度平均相对减弱约 20%，且两个月后随访效果依然存留。",
        size=13.3,
        color=TEXT_MAIN,
        line_spacing=1.30,
    )

    add_panel(s8, 0.85, 5.42, 11.63, 1.25, INK_DARK, None)
    add_textbox(
        s8,
        1.15,
        5.58,
        11.0,
        0.95,
        "本书提出的有条件、可证伪预测：如果一个人长期用 AI 为既有判断找支持理由，过一段时间后，哪怕关掉 AI、换一道陌生题、确认读懂材料，"
        "他会不会比从前更难根据强反证改主意，却依然容易被重复支持自己的旧消息打动？（上一次打开对话框，你请它干了左边还是右边的活？）",
        size=14,
        color=TEXT_LIGHT,
        line_spacing=1.35,
    )
    add_footer_source(s8, "资料来源：Cheng et al. (2026, Science)；Costello, Pennycook & Rand (2024, Science)；认知失调背景参 Festinger et al. (1956) 及 2026 档案争论")
    n8 = (
        "症候三（3 分钟）：这是全书最核心的一页症候。业务转化跌了，AI 三秒给你编五条免责理由；涨了，又给你编五条英明理由——现实教训我们的负反馈失效了。"
        "看这两篇 Science 实验同台对决：左边用迎合去调教，2405 人更固执不认错但更爱用它；右边用摆事实讲证据去调教，连顽固阴谋论都能松动 20% 且维持两个月。"
        "技术本身不是宿命，取决于你请它当辩护律师还是证据审计员。"
    )
    add_notes(s8, n8)
    speaker_log.append(("第 8 页｜症候三：事后合理化与两项《科学》实验正面交锋", n8))

    # ==================================================================
    # Slide 9: Act 3 Syndrome 4 - 14 Unfinished Folders & Early Closure
    # ==================================================================
    s9 = prs.slides.add_slide(blank)
    set_slide_bg(s9, BG_PAPER)
    add_header(
        s9,
        "第三幕 · 认知症候推演（四）",
        "症候四：零成本启动造成“开坑过载”，十秒结案削弱深度探索",
        "理论推演：启动门槛归零诱发多线浅尝辄止；问题刚冒头就被圆满总结画上句号，失去了明天重返现场的恢复张力",
        9,
    )

    add_panel(s9, 0.85, 2.25, 5.60, 4.35, BG_CARD)
    add_textbox(s9, 1.12, 2.48, 5.05, 0.4, "十四个新建文件夹，交出去几个？", size=17, color=TEXT_MAIN, bold=True)
    add_textbox(
        s9,
        1.12,
        3.00,
        5.05,
        3.35,
        "过去搭一套框架要花几周笨功夫，高门槛迫使人聚焦死磕一件事；今天十分钟生成大纲与原型，立刻兑现“已迈出第一步”的快感，一旦推到枯燥细节或客户挑剔阶段，转头又开一个新文件夹。\n\n"
        "• 经典参照（达尔文通信史料）：1837 年画下演化树草图后，历经二十余年书信争鸣、盐水泡种子实验与八年藤壶分类，才锻造出经得起反驳的《物种起源》。\n"
        "• 24 种与 6 种果酱试吃台（Iyengar, 2000）：24 种驻足 145 人仅 4 人买；6 种驻足 104 人有 31 人买。",
        size=13.3,
        color=TEXT_MAIN,
        line_spacing=1.30,
    )

    add_panel(s9, 6.83, 2.25, 5.65, 4.35, BG_CASE, ACCENT_BLUE)
    add_top_bar(s9, 6.83, 2.25, 5.65, ACCENT_BLUE)
    add_textbox(s9, 7.10, 2.48, 5.1, 0.4, "经典实验｜逾万人搜索与综合答案深度对比", size=16.5, color=ACCENT_BLUE, bold=True)
    add_textbox(
        s9,
        7.10,
        3.00,
        5.1,
        3.35,
        "Melumad 与 Yun（2025, PNAS Nexus）七项实验、合计 10,462 人：\n"
        "对比自己点开网页链接搜集整合信息的人，直接阅读大模型现成综合答案的人自报学得更浅，随后给他人撰写的建议细节更少、套话更多，被采纳意愿也更低（即便锁死底层可用事实相同，差异仍在）。\n\n"
        "• 2025 年未完成任务元分析（Ghibellini & Meier）：未完成任务并无普遍记忆优势（比率约 0.99），真正稳健的是人愿意回去继续处理未答完问题的恢复冲动（约 67%）。",
        size=13.3,
        color=TEXT_MAIN,
        line_spacing=1.30,
    )
    add_footer_source(s9, "资料来源：剑桥达尔文通信项目；Iyengar & Lepper (2000)；Melumad & Yun (2025)；Ghibellini & Meier (2025)")
    n9 = (
        "症候四（2 分钟）：第四个症候关乎创造力与好奇心。左边是‘开了十四个文件夹却没一件交到真实用户手里听反馈’；"
        "右边是一万零四百多人的搜索对比实验：大模型喂到嘴边的现成综述，剥夺了亲手拼图的过程，学得更浅；而且十秒钟画上句号，把人明天早上重返未完成问题的那股冲动（奥夫相金娜效应）提前掐断了。"
    )
    add_notes(s9, n9)
    speaker_log.append(("第 9 页｜症候四：零门槛开坑过载与一万人搜索深度实验", n9))

    # ==================================================================
    # Slide 10: Act 3 Syndrome 5 - Collective Convergence & Apprenticeship Gap
    # ==================================================================
    s10 = prs.slides.add_slide(blank)
    set_slide_bg(s10, BG_PAPER)
    add_header(
        s10,
        "第三幕 · 认知症候推演（五）",
        "症候五：群体创意趋同，以及初级杂活消失后的“专家断层”",
        "理论推演：组织与代际层面的两笔隐性账单——同源模型抬高均分却压缩群体方差；砍掉初级岗位抽掉了新人的成长阶梯",
        10,
    )

    add_panel(s10, 0.85, 2.25, 5.55, 4.35, BG_CARD)
    add_textbox(s10, 1.12, 2.48, 5.0, 0.4, "单篇变好、群体撞脸（大麦克香蕉警示）", size=16.5, color=TEXT_MAIN, bold=True)
    add_textbox(
        s10,
        1.12,
        2.98,
        5.0,
        3.4,
        "• 农业史参照：二十世纪上半叶风味绝佳的“大麦克香蕉”因全球单一克隆种植，在五十年代遭遇巴拿马病真菌时全线崩溃。\n"
        "• 293 篇短故事实验（Doshi & Hauser, 2024, Science Advances）：获 AI 创意辅助的作者单篇平均评分更高，但作品间语义相似度也更高，群体新颖多样性下降。\n"
        "• 相反边界（Ashkinaze 等，2025，800 余人动态接力）：多代传递中接触多样 AI 示例可拓宽群体点子——关键在于开会共享 AI 报告前，每人先独立写三行底牌。",
        size=13.2,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )

    add_panel(s10, 6.72, 2.25, 5.76, 4.35, BG_CASE, ACCENT_BLUE)
    add_top_bar(s10, 6.72, 2.25, 5.76, ACCENT_BLUE)
    add_textbox(s10, 7.00, 2.48, 5.2, 0.4, "经典案例｜达芬奇手术机器人旁的“观众住院医”", size=16.5, color=ACCENT_BLUE, bold=True)
    add_textbox(
        s10,
        7.00,
        2.98,
        5.2,
        3.4,
        "马修·比恩（Beane, 2019, ASQ）两年五地蹲点与美国 13 家教学医院访谈：\n"
        "传统手术中住院医在台边拉钩缝皮循序上手；引入手术机器人后，主刀独自在控制台操作全部机械臂，住院医在正规流程中被挤成看屏幕的观众，少数练出本领的全靠半夜泡模拟器等“影子学习”。\n\n"
        "管理悖论：今天能一眼审出 AI 胡话的资深专家，直觉全靠当年几千小时基础活攒下。企业提效的同时，必须给新人留出“先独立试、再与导师核对”的台阶。",
        size=13.2,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )
    add_footer_source(s10, "资料来源：Doshi & Hauser (2024)；Ashkinaze et al. (2025)；Matthew Beane (2019, ASQ)；青少年前额叶发育参 NIMH 指南")
    n10 = (
        "症候五（2.5 分钟）：把视角从个人拉高到整个团队和行业。左边讲群体趋同：十个产品经理拿同一份材料喂同一个模型，端上桌的十份 PPT 看似共识，其实是同一个模型先验的十道影子。"
        "右边讲更要命的人才断层：达芬奇手术机器人让住院医摸不到操作台；如果今天公司把写初稿、听访谈、查基础表的初级活全砍光，十年后老专家退休了，谁有功力坐在控制台后面监督 AI？"
    )
    add_notes(s10, n10)
    speaker_log.append(("第 10 页｜症候五：群体趋同与机器人手术室的学徒断层", n10))

    # ==================================================================
    # Slide 11: Addressing Strongest Counterargument - Slide Rule vs AF447
    # ==================================================================
    s11 = prs.slides.add_slide(blank)
    set_slide_bg(s11, BG_PAPER)
    add_header(
        s11,
        "第三幕 · 理论压力测试（最强反驳）",
        "既然没人怀念计算尺，为什么不能把所有思考都放心外包？",
        "撤掉工具后表现下降本身不证明分工有害；但“自动化的讽刺”决定了高后果、难核验的主权不可让渡",
        11,
    )

    add_panel(s11, 0.85, 2.25, 5.55, 4.35, BG_CARD)
    add_textbox(s11, 1.12, 2.48, 5.0, 0.4, "1976 最后一把计算尺 vs 四条不可外包标尺", size=16.5, color=TEXT_MAIN, bold=True)
    add_textbox(
        s11,
        1.12,
        2.98,
        5.0,
        3.4,
        "1972 年科学计算器问世，1976 年最后一把计算尺进了博物馆，工程师不会手算开方照样把探测器送上火星。区分“计算尺”与“核心判断”看四把尺子：\n\n"
        "1. 出错后果是否可逆（改文案 vs 重大投资与临床处置）\n"
        "2. 事后核验难度（看出一份尽调漏了关键前提，所需功底与亲自推导相近）\n"
        "3. 陌生变局下的迁移需求\n"
        "4. 新人带教价值（同一份访谈录音：五年熟手交给 AI 听打减负；两周新人必须先盲听三段原音辨认犹豫停顿）",
        size=13.2,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )

    add_panel(s11, 6.72, 2.25, 5.76, 4.35, BG_CASE, ACCENT_RED)
    add_top_bar(s11, 6.72, 2.25, 5.76, ACCENT_RED)
    add_textbox(s11, 7.00, 2.48, 5.2, 0.4, "经典案例｜“自动化的讽刺”与法航 447 号调查", size=16.5, color=ACCENT_RED, bold=True)
    add_textbox(
        s11,
        7.00,
        2.98,
        5.2,
        3.4,
        "• 班布里奇（1983）悖论：平时机器越可靠，操作员越脱离手动回路；等机器算不准突然撒手把烂摊子抛给人时，接盘的恰恰是手艺最生疏的人。\n"
        "• 法航 447（BEA 2012 报告）：2009 年大西洋夜航皮托管结冰致空速不一致、自动驾驶断开；在惊吓与信息冲突下副驾驶持续拉杆抬机头，从失速警报响起到坠海的 217 秒内机组未能明确识别失速。\n"
        "• 监督双账本（Matzen 等，2024）：不能只记总正确率，必须单独记“在 AI 实际给错建议的那几次里，人究竟拦下了多少”。",
        size=13.2,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )
    add_footer_source(s11, "资料来源：Bainbridge (1983, Automatica)；法国 BEA 法航 447 最终调查报告 (2012)；Matzen et al. (2024)")
    n11 = (
        "反驳与边界（2.5 分钟）：把理论压力测试推到极致。如果听众问‘AI 永远在线，我忘了怎么自己写方案又怎样’，用计算尺对比法航 447 回答："
        "算术对错一眼可验，但平时 99% 靠自动驾驶，等到那 1% 空速管结冰机器把操纵杆抛回给你时，你已经认不出失速了。所以团队必须单独考核‘AI 犯错时人拦下了多少’。"
    )
    add_notes(s11, n11)
    speaker_log.append(("第 11 页｜直面最强反驳：计算尺、访谈录音与法航 447 监督悖论", n11))

    # ==================================================================
    # Slide 12: Act 4 Escape Routes & Sociological Class Reversal
    # ==================================================================
    s12 = prs.slides.add_slide(blank)
    set_slide_bg(s12, BG_PAPER)
    add_header(
        s12,
        "第四幕 · 破局路线推演",
        "阶层符号的再次大反转，与心智自救的三条路线",
        "从农业时代“炫耀占有热量”到现代“花钱买饥饿与举铁”；智力充裕时代正在上演同样的分化",
        12,
    )

    add_panel(s12, 0.85, 2.25, 11.63, 1.55, BG_CARD)
    add_textbox(
        s12,
        1.12,
        2.42,
        11.1,
        1.25,
        "社会学推演｜认知体态大反转：热量稀缺年代，丰腴苍白是贵族特权；廉价糖油泛滥后，精英花高价吃粗粮、做轻断食、进健身房举毫无工业产值的铁块。"
        "同样，过去“能写工整漂亮的报告与邮件”是名校白领护城河；未来标准化光滑文本沦为廉价白面包，人为保留认知摩擦的“认知健身房”反而成为新稀缺品。",
        size=13.8,
        color=TEXT_MAIN,
        line_spacing=1.35,
    )

    tbl12_shape = s12.shapes.add_table(4, 3, Inches(0.85), Inches(4.02), Inches(11.63), Inches(2.62))
    tbl12 = tbl12_shape.table
    rows_s12 = [
        ["三条自救路线", "代谢健康参照与实证线索", "认知领域的现实瓶颈与出路"],
        ["1. 纯靠个人苦行自律", "《超级减肥王》14 名选手 6 年后复测：多数显著反弹，静息代谢率比本人赛前低 704 千卡/天", "逆多巴胺本能，且面临职场囚徒困境（全组用 AI 提速，单方面纯手工在短期考核中吃亏）"],
        ["2. 系统降噪与限流（类 GLP-1 思路）", "药物协助调小食欲信号与延缓胃排空（FDA 说明书仍要求配合饮食运动）", "由工具帮人过滤同源二手噪音、提示未验证完的主线；但设得太死易沦为惹人烦的说教"],
        ["3. 改造默认协作配方（高膳食纤维 AI）", "把日常精白主食升级为保留完整膳食纤维的全食物", "不要求离开日常工具额外吃苦，在高效干完杂活的同时无缝保留关键判断动作（主攻方向）"],
    ]
    for r_i, row in enumerate(rows_s12):
        for c_i, val in enumerate(row):
            tbl12.cell(r_i, c_i).text = val
    style_table(tbl12, [3.0, 4.3, 4.33], font_pt=13)
    add_footer_source(s12, "资料来源：Fothergill & Hall (2016, Obesity, 《超级减肥王》六年随访)；FDA Wegovy 处方说明书 (2026)")
    n12 = (
        "进入第四幕解法篇（2.5 分钟）：先讲上面那个让人印象极深的社会学反转——以前胖是贵族，后来进健身房举铁是精英；以后光滑的汇报材料就像廉价白面包。"
        "但大众能不能只靠苦行僧自律？看表里第一行《超级减肥王》六年随访和职场囚徒困境：单靠自律救不了大多数人。最可行的路是第三条：直接改造我们每天都在用的默认协作配方。"
    )
    add_notes(s12, n12)
    speaker_log.append(("第 12 页｜第四幕：阶层体态大反转与三条自救路线", n12))

    # ==================================================================
    # Slide 13: Act 4 Core Prototype - Torque-Assisted E-Bike (PASTA Study)
    # ==================================================================
    s13 = prs.slides.add_slide(blank)
    set_slide_bg(s13, BG_PAPER)
    add_header(
        s13,
        "第四幕 · 高膳食纤维 AI 的核心原型",
        "不是“拧油门电瓶车”，而是按替代关系设计的“电助力单车”",
        "核心设计准则：把搜集信息与核验基础事实的繁琐成本压到最低，同时死守改变结论的核心判断做功",
        13,
    )

    add_panel(s13, 0.85, 2.28, 5.55, 2.35, BG_CASE, ACCENT_AMBER)
    add_textbox(s13, 1.15, 2.50, 4.9, 0.38, "原本骑普通自行车 → 改骑电助力车", size=15.5, color=ACCENT_AMBER, bold=True)
    add_textbox(s13, 1.15, 3.00, 4.9, 0.65, "每周出行活动量  -200 MET·分钟", size=26, color=ACCENT_AMBER, bold=True)
    add_textbox(s13, 1.15, 3.75, 4.9, 0.7, "替代了原本自己踩踏板的一部分发力（但因单程骑行从 4.8 公里拉长到 9.4 公里，总活动量仍达 4,463 对 4,085）", size=12.8, color=TEXT_MAIN)

    add_panel(s13, 6.93, 2.28, 5.55, 2.35, BG_CASE, ACCENT_TEAL)
    add_top_bar(s13, 6.93, 2.28, 5.55, ACCENT_TEAL)
    add_textbox(s13, 7.23, 2.50, 4.9, 0.38, "原本开私家车或乘公交 → 改骑电助力车", size=15.5, color=ACCENT_TEAL, bold=True)
    add_textbox(s13, 7.23, 3.00, 4.9, 0.65, "每周出行活动量  +550 ~ +800", size=26, color=ACCENT_TEAL, bold=True)
    add_textbox(s13, 7.23, 3.75, 4.9, 0.7, "削平了爬陡坡与远途的畏难门槛，把原本坐在汽车驾驶室里的静止里程转化成了踩踏板的有氧运动", size=12.8, color=TEXT_MAIN)

    add_panel(s13, 0.85, 4.88, 11.63, 1.75, BG_CARD, ACCENT_BLUE)
    add_textbox(
        s13,
        1.15,
        5.08,
        11.0,
        1.38,
        "映射到日常认知工作流（你拿 AI 换掉了什么？）：\n"
        "• 电机全额接管区（换掉坐车堵车）：跨库捞财报、去重摘录、表格格式对齐、跑多参数敏感性底表（把 8 小时杂活压缩成 10 分钟）；\n"
        "• 人类必须踩踏板区（保住核心腿部发力）：事前定统计分母、识别常规披露的反常缺失、裁决冲突信源的独立性、签字预设止损线。",
        size=14,
        color=TEXT_MAIN,
        line_spacing=1.36,
    )
    add_footer_source(s13, "资料来源：Castro et al. (2019, Transportation Research Interdisciplinary Perspectives, 欧盟 PASTA 项目七城逾万人调查)")
    n13 = (
        "核心原型（2.5 分钟）：怎么做到既不故意卡用户脖子（像生硬反问的教育 AI 三天就被卸载），又不让人退化？"
        "看欧洲七城一万人的电助力车研究：省力工具让你动得更多还是更少，取决于它替代的是汽车还是自行车！"
        "高膳食纤维 AI 的分工原则就在下面这三行：把八小时抄表排版全交给电机，把腾出来的精力拿去踩最关键的那两小时判断踏板。"
    )
    add_notes(s13, n13)
    speaker_log.append(("第 13 页｜高膳食纤维 AI 原型：欧洲七城电助力车与替代法则", n13))

    # ==================================================================
    # Slide 14: Act 4 Mechanisms (Before & During Task)
    # ==================================================================
    s14 = prs.slides.add_slide(blank)
    set_slide_bg(s14, BG_PAPER)
    add_header(
        s14,
        "第四幕 · 高膳食纤维交互机制（事前与事中）",
        "看答案前十秒留底牌，看报告时抓缺失分母与独立出处",
        "按一次真实任务的时间轴嵌入轻量动作，并把“核实一句话对不对”的成本降到最低",
        14,
    )

    mech_cards = [
        (
            "机制一｜事前：先预测，再揭晓（防后见之明）",
            "在看系统综述前，先对齐分母口径，私下留一行预测区间（低于 20% / 20% 至不足 40% / 40% 至 60% / 高于 60%）与把握度，陌生盲区可一键跳过；并明确奖励看到新证据后的理性改判。",
            "实证线索：2,931 个学习中心、28,410 名学生上线“先作答后 AI 辅导”准实验（Kim 等，2026 修订），月练习量 +56%，首答独立正确率在 74% 基线上提高约 3 个百分点；学习场景下让学生“讲给 AI 听”（ChatTutor）延迟复测 5.59 分显著高于通用 ChatGPT 的 4.47 分。",
            ACCENT_BLUE,
        ),
        (
            "机制二｜事中：守住缺失分母，降低核验成本",
            "界面不堆砌二十页散文，而是直接高亮“一键直达的原文页码”、“两组并列的分母口径”以及“整份报告最脆弱的一条核心假设”；连续多轮找支持理由时，同一份访谈被转述四遍只计为一条独立信源。",
            "经典案例与实验：二战瓦尔德分析返航轰炸机弹孔时指出，表格分母里缺了“引擎中弹没飞回来的飞机”；Vasconcelos 等（2023，731 人迷宫实验）证实，当解释实质降低了人亲自核验对错的成本时，盲从错误 AI 的比例显著下降。",
            ACCENT_TEAL,
        ),
    ]
    for idx, (m_title, m_theory, m_case, col) in enumerate(mech_cards):
        y = 2.25 + idx * 2.22
        add_panel(s14, 0.85, y, 11.63, 2.02, BG_CARD)
        add_top_bar(s14, 0.85, y, 11.63, col)
        add_textbox(s14, 1.12, y + 0.16, 11.1, 0.35, m_title, size=16, color=col, bold=True)
        add_textbox(s14, 1.12, y + 0.54, 11.1, 0.62, m_theory, size=13.2, color=TEXT_MAIN, line_spacing=1.28)
        add_panel(s14, 1.12, y + 1.22, 11.1, 0.68, BG_CASE, None)
        add_textbox(s14, 1.25, y + 1.29, 10.85, 0.55, m_case, size=12.2, color=TEXT_MUTED, line_spacing=1.25)

    add_footer_source(s14, "资料来源：Fischhoff & Beyth (1975)；Donggwan Kim et al. (2026)；Makransky et al. (2025)；Vasconcelos et al. (2023)")
    n14 = (
        "机制落地一（2.5 分钟）：具体到产品和个人怎么操作？事前花十秒留个底牌（1972 尼克松访华实验早就证明事后人会自动篡改记忆以为自己早料到了）；"
        "事中盯住瓦尔德轰炸机那个没飞回来的分母，并且把原文链接和核验抓手直接摆在手边——记住第四章讲的是‘把话说顺会增加盲从’，这里讲的是‘把核查变容易会减少盲从’，两项研究合在一起严丝合缝。"
    )
    add_notes(s14, n14)
    speaker_log.append(("第 14 页｜高纤维交互机制（事前留底牌 × 事中抓分母降核验成本）", n14))

    # ==================================================================
    # Slide 15: Act 4 Post-hoc Reconciliation Case (The Registration Table + Author Retraction)
    # ==================================================================
    s15 = prs.slides.add_slide(blank)
    set_slide_bg(s15, BG_PAPER)
    add_header(
        s15,
        "第四幕 · 高膳食纤维交互机制（事后对账实战）",
        "机制三：让过去的判断与今天的现实先见面——报名与复访对账案例",
        "如果事前不写死目标与分母，AI 可以替“大获全胜”和“未达预期”都写出完美复盘；而人自己也会脑补数据没说过的故事",
        15,
    )

    tbl15_shape = s15.shapes.add_table(4, 4, Inches(0.85), Inches(2.20), Inches(11.63), Inches(1.85))
    tbl15 = tbl15_shape.table
    rows_s15 = [
        ["线下活动报名入口测试（构造演示案例）", "原方案：扫码装 App", "新方案：网页填手机号", "组间观察差值"],
        ["活动现场到场总人数（统一总分母）", "1,000 人", "1,000 人", "0"],
        ["当场完成报名人数（占全体到场者）", "400 人（40.0%）", "700 人（70.0%）", "+300 人（+30.0 个百分点）"],
        ["七天内主动线上复访人数（占全体到场者）", "90 人（9.0%）", "92 人（9.2%）", "+2 人（+0.2 个百分点）"],
    ]
    for r_i, row in enumerate(rows_s15):
        for c_i, val in enumerate(row):
            tbl15.cell(r_i, c_i).text = val
    style_table(tbl15, [4.23, 2.4, 2.4, 2.6], font_pt=13)

    add_panel(s15, 0.85, 4.25, 5.60, 2.40, BG_CARD)
    add_textbox(s15, 1.12, 4.42, 5.05, 0.35, "第一刀：算清分母，按预先约定拍板", size=15.5, color=ACCENT_BLUE, bold=True)
    add_textbox(
        s15,
        1.12,
        4.82,
        5.05,
        1.7,
        "按报名者算留存是 22.5%（90÷400）跌到 13.1%（92÷700），因入口改变了人群构成，不能据此说网页伤了留存；按全体到场者算是 9.0% 对 9.2%。"
        "若事前约定“每千人至少多 20 人复访才以留存为由加预算”，眼下 +2 人未过线：暂不扩量，先查跨端回访统计是否同口径。",
        size=13,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )

    add_panel(s15, 6.78, 4.25, 5.70, 2.40, BG_CASE, ACCENT_RED)
    add_textbox(s15, 7.05, 4.42, 5.15, 0.35, "第二刀：哪一格写着名字？（本书旧稿的一次自我订正）", size=15.5, color=ACCENT_RED, bold=True)
    add_textbox(
        s15,
        7.05,
        4.82,
        5.15,
        1.7,
        "本书旧稿曾顺手解释：“其实老铁杆那 90 个人一个都没少，只是掺进了 300 个低意愿路人。”——这句话在定稿时被撤回了。"
        "因为汇总表里没有名单！92 人完全可能是“少装 App 丢了 15 个原本会回来的老客 + 300 新客里回来了 17 个”。认出数据只能说到哪一步，才是真判断力。",
        size=13,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )
    n15 = (
        "全书最实战的一页案例（3.5 分钟）：现在把事后对账怎么落地演示透。看上面这张表：报名多了 300 人，七天后主动复访只多了 2 人。"
        "如果没有事前对账卡，请 AI 写成功复盘或失败复盘都能写得天花乱坠。左边示范怎么识别分母陷阱并按事前门槛做决定；"
        "右边分享我自己在写书旧稿时踩进的坑——我原本写‘老铁杆 90 人一个没少’，后来审稿才警觉：哪一格写着他们的名字？万一是丢了 15 个老客、新客补了 17 个呢？这个自我纠错的例子现场效果最好。"
    )
    add_notes(s15, n15)
    speaker_log.append(("第 15 页｜事后对账案例：报名复访表与“哪一格写着他们的名字”", n15))

    # ==================================================================
    # Slide 16: Act 4 Human Rhythm & Institutional Rules (Fatigue + Chess)
    # ==================================================================
    s16 = prs.slides.add_slide(blank)
    set_slide_bg(s16, BG_PAPER)
    add_header(
        s16,
        "第四幕 · 生理节律与制度计分牌",
        "对疲惫的人留出休息档位，对组织重构“深蓝”之后的竞赛规矩",
        "好工具顺应人的精力起伏；好制度解决“良药苦口没人用、老实查分母反吃亏”的激励错位",
        16,
    )

    add_panel(s16, 0.85, 2.25, 5.55, 4.35, BG_CARD)
    add_textbox(s16, 1.12, 2.48, 5.0, 0.38, "动态支架：允许深夜十一点半先代办去睡觉", size=16, color=ACCENT_BLUE, bold=True)
    add_textbox(
        s16,
        1.12,
        2.96,
        5.0,
        3.45,
        "• 深夜松一口气的价值：紧绷三个月的负责人深夜让 AI 理出框架、安心睡一觉本身有益健康；关键看次日清晨有没有去拿客户的一手新信息。\n"
        "• 随状态换挡（教学支架）：初学给完整示范 → 熟手给边缘反例 → 极度疲惫赶死线时，系统全额接管例行整理只标不可逆风险（留好手动开关，且研究疲劳须排查以色列假释法庭案那样的排期难度混杂）。",
        size=13.2,
        color=TEXT_MAIN,
        line_spacing=1.30,
    )

    add_panel(s16, 6.72, 2.25, 5.76, 4.35, BG_CASE, ACCENT_TEAL)
    add_top_bar(s16, 6.72, 2.25, 5.76, ACCENT_TEAL)
    add_textbox(s16, 7.00, 2.48, 5.2, 0.38, "经典案例｜哈佛物理课错觉与棋手三段式规矩", size=16, color=ACCENT_TEAL, bold=True)
    add_textbox(
        s16,
        7.00,
        2.96,
        5.2,
        3.45,
        "• 商业悖论实证：哈佛物理课（149 人）主动解题组考分更高但“主观学习感”更低；防盲从强制思考设计主观评分最低；18 所中学两年试验中错题场次向 AI 导师发消息比例中位数仅 17%。\n"
        "• 1997“深蓝”后职业棋手怎么用引擎：\n"
        "  1. 赛前：用引擎穷举变例，专找自己盲点；\n"
        "  2. 赛中：切断外挂，独自落子承担胜负；\n"
        "  3. 赛后：退回失误的第 23 步，先关掉引擎提示，自己找出漏算的反击。",
        size=13.2,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )
    add_footer_source(s16, "资料来源：van de Pol (2010)；Danziger & Weinshall-Margel (2011)；Deslauriers (2019)；Buçinca (2021)；Oreopoulos & Low (2026)")
    n16 = (
        "节律与规则（2.5 分钟）：左边讲产品要有温度——人不是服务器，周五晚上十一点累瘫了就该一键代办早点睡；"
        "右边解决商业与组织最大的阻力：哈佛物理课证明真长本事的时候体感吃力，如果公司还按静态 PPT 多光滑发奖金，老实查分母的人就吃亏。"
        "学学深蓝之后的国际象棋界：赛前用引擎找盲点、赛中独立担责、赛后退回第 23 步关掉答案自己找反击。"
    )
    add_notes(s16, n16)
    speaker_log.append(("第 16 页｜生理节律支架与“深蓝”之后棋手的三段式规矩", n16))

    # ==================================================================
    # Slide 17: Practical Takeaway Toolkit (Decision Card & 3 Ledgers)
    # ==================================================================
    s17 = prs.slides.add_slide(blank)
    set_slide_bg(s17, BG_PAPER)
    add_header(
        s17,
        "第四幕 · 带回日常工作的实操工具",
        "一张五时点判断记录卡，与团队评审的三本账",
        "不需要等新软件上市，明天开立项会或打开通用大模型就能直接落地的轻量协议",
        17,
    )

    tbl17_shape = s17.shapes.add_table(6, 2, Inches(0.85), Inches(2.20), Inches(11.63), Inches(3.15))
    tbl17 = tbl17_shape.table
    rows_s17 = [
        ["日常判断记录卡（五个时点）", "以第 15 页活动报名入口测试为例的示范填法"],
        ["1. 看建议前", "定是否因复访改善给网页入口加预算。全体到场 1,000 人为分母；预测网页组七日主动复访至少多 20 人（给 65% 概率）"],
        ["2. 请 AI 核查", "核对 App 与网页识别跨端回访是否同规则，标出差异；同一材料多处转述只算一次；暂不请它编忠诚度故事"],
        ["3. 预先约定", "相差不到 20 人就不以留存为由扩量；达标亦结合成本与分组质量拍板。报名便利性另列指标"],
        ["4. 结果回来后", "报名 400 对 700，主动复访 90 对 92（多 2 人），未过线；个体换走另一条路会怎样，此汇总表未知"],
        ["5. 下一步", "暂不按复访扩量，先查跨端日志；下轮若测提醒作用，固定同一入口另设分组"],
    ]
    for r_i, row in enumerate(rows_s17):
        for c_i, val in enumerate(row):
            tbl17.cell(r_i, c_i).text = val
    style_table(tbl17, [2.6, 9.03], font_pt=12.8)

    add_panel(s17, 0.85, 5.52, 11.63, 1.15, BG_TINT, None)
    add_textbox(
        s17,
        1.12,
        5.66,
        11.1,
        0.9,
        "团队评审同时看三本账：① 当下交付质量（独立标准盲评，不数文档字数） × ② 无辅助独立能力（7 天/30 天陌生题迁移） × "
        "③ 双向判断校准（分列分子分母汇报：“我原对、AI 错，最后保住了几次”与“我原错、AI 对，最后改对了几次”）。",
        size=13.5,
        color=TEXT_MAIN,
        line_spacing=1.32,
    )
    n17 = (
        "实操带走页（2 分钟）：这页专门留给大家拍照带回团队用。上面是个人做重要决定时的五时点记录卡，把事前预测、请 AI 查口径、预先写死止损线和事后对账串成闭环；"
        "下面是带团队做评审时的三本账，尤其是第三本双向校准账——既防盲从，又防把好建议一棍子打死（参考 Bo 等 2025 实验）。"
    )
    add_notes(s17, n17)
    speaker_log.append(("第 17 页｜实操工具箱：五时点判断记录卡与团队三本账", n17))

    # ==================================================================
    # Slide 18: Reflexive Epilogue & Closing Questions
    # ==================================================================
    s18 = prs.slides.add_slide(blank)
    set_slide_bg(s18, INK_DARK)
    add_header(
        s18,
        "尾声 · 反身性自省与终极追问",
        "把手术刀也对准本书自己：省下来的那一小时，去了哪里？",
        "警惕任何一套读起来严丝合缝的宏大理论（包括今天这套“认知代谢叙事”）变成让人停止追问的新糖浆",
        18,
        dark=True,
    )

    add_panel(s18, 0.85, 2.30, 5.60, 3.35, INK_CARD, RGBColor(51, 65, 85))
    add_textbox(s18, 1.15, 2.55, 5.0, 0.4, "理论自身的诚实边界（删掉的“三十分钟”）", size=16.5, color=RGBColor(147, 197, 253), bold=True)
    add_textbox(
        s18,
        1.15,
        3.05,
        5.0,
        2.4,
        "• 本书旧稿曾写达尔文遇到反面事实必在“三十分钟内”记下；定稿核对 1958 年版《达尔文自传》第 123 页原文，其实只写了“立刻记下（at once）”——那只钟是行文为了画面感自己添上去的。\n"
        "• 同样，短期少练与单次冲突迎合已被实验证实，但跨月、跨情境的慢性“反证抵抗”仍待纵向实验裁决（书中附录二已写明何种结果下作者认输下调该假说）。",
        size=13.2,
        color=TEXT_LIGHT,
        line_spacing=1.32,
    )

    add_panel(s18, 6.83, 2.30, 5.65, 3.35, INK_CARD, ACCENT_BLUE)
    add_top_bar(s18, 6.83, 2.30, 5.65, RGBColor(96, 165, 250))
    add_textbox(s18, 7.13, 2.55, 5.05, 0.4, "同一根望远镜面前的两条未来河道", size=16.5, color=TEXT_LIGHT, bold=True)
    add_textbox(
        s18,
        7.13,
        3.05,
        5.05,
        2.4,
        "1609 年伽利略举起望远镜，外部镜片没有让他的眼睛退化，反而帮他看清了木星卫星。\n\n"
        "今天两个同样重度使用 AI、下午五点交出同样漂亮文档的人，五年后将走向截然不同的能力分水岭——取决于那两个日常问题：\n"
        "1. AI 每替你省下一小时，你把这一小时花在了哪里？\n"
        "2. 和它共同工作三年之后，你变成了一个怎样的人？",
        size=13.5,
        color=TEXT_LIGHT,
        line_spacing=1.32,
    )

    add_textbox(
        s18,
        0.85,
        6.02,
        11.6,
        0.55,
        "如果 AI 替我省下一小时，我愿用几分钟翻到拿不准的那页原文；剩下的时间，去见真实的人，或者陪家人散个步。",
        size=15.5,
        color=RGBColor(147, 197, 253),
    )
    add_footer_source(s18, "完整开源书稿、研究设想与 55 组核查章注：github.com/rijay/cognitive-insulin-resistance", dark=True)
    n18 = (
        "收尾（2 分钟）：最后用波普尔的可证伪精神把手术刀对准我们今天讲的这套理论自己——既讲清哪些短期效应已证实、哪些长期假说还等着认输检验，也分享修书时翻开《达尔文自传》第 123 页删掉‘三十分钟’的真实细节。"
        "停在右边这两个问题上：省下来的那一小时去了哪里？和它共事三年后你变成了怎样的人？谢谢大家，欢迎提问交流。"
    )
    add_notes(s18, n18)
    speaker_log.append(("第 18 页｜尾声：反身性边界与“省下来的那一小时”", n18))

    pptx_path = SLIDES_DIR / "答案之后_分享演示.pptx"
    prs.save(str(pptx_path))
    return pptx_path, speaker_log


def write_speaker_guide(speaker_log: list[tuple[str, str]]) -> pathlib.Path:
    guide_path = SLIDES_DIR / "SPEAKER_GUIDE.md"
    lines = [
        "# 《答案之后》理论与经典案例分享讲稿（四幕正向演绎版 · 30–45 分钟）",
        "",
        "- **演示文件**：[`答案之后_分享演示.pptx`](./答案之后_分享演示.pptx) ｜ 在线全屏演示：[`slides/index.html`](./index.html)",
        "- **整体演绎逻辑**：",
        "  1. **第一幕（第 1–4 页）立底层理论**：从能量稀缺到答案充裕的两次演化前提大颠倒（皮马人案例），严格拆清少练、代偿与认知抵抗的边界；",
        "  2. **第二幕（第 5 页）剖商业供给**：极乐点工程与结构性疲惫为何造出数字糖厂（《甜与权力》曼彻斯特甜红茶 + GPT-4o 迎合回撤）；",
        "  3. **第三幕（第 6–11 页）推五大症候**：逐条推导交付虚胖、流畅解释掐灭追问、合理化削弱反证更新、零门槛开坑与好奇早闭、群体趋同与学徒断层，并正面回应计算尺最强反驳；",
        "  4. **第四幕（第 12–18 页）给破局机制**：阶层反转与三条路线、电助力车替代法则、事前留底牌/事中抓分母/事后报名表对账、棋手三段式规矩与反身性收尾。",
        "",
        "---",
        "",
    ]
    for title, note in speaker_log:
        lines.append(f"## {title}")
        lines.append("")
        lines.append(note)
        lines.append("")
    guide_path.write_text("\n".join(lines), encoding="utf-8")
    return guide_path


def main() -> None:
    pptx_path, speaker_log = build_deck()
    guide_path = write_speaker_guide(speaker_log)
    print(f"Generated {pptx_path.relative_to(REPO_DIR)} ({len(speaker_log)} slides) and {guide_path.relative_to(REPO_DIR)}.")


if __name__ == "__main__":
    main()
