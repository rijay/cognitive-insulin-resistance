#!/usr/bin/env python3
"""Generate a 19-slide 16:9 editable PPTX and speaker guide with a 4-act deductive structure and zero adverbials."""

from __future__ import annotations

import pathlib
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

REPO_DIR = pathlib.Path(__file__).resolve().parent.parent
SLIDES_DIR = REPO_DIR / "slides"
TOTAL_SLIDES = 19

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
BG_CASE = RGBColor(240, 247, 255)     # #F0F7FF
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
        f"{page_num} / {TOTAL_SLIDES}",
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
    # Slide 1: Cover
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
        "认知胰岛素抵抗与高膳食纤维 AI",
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
        "人类告别智力稀缺，步入答案充裕时代：\n心智失配的演化推演，以及工具与规则的破局设计",
        size=20,
        color=RGBColor(203, 213, 225),
        line_spacing=1.4,
    )
    add_textbox(s1, 1.05, 6.45, 9.0, 0.4, "分享人：王晖  ｜  理论推导 × 经典实证案例", size=14, color=TEXT_SLATE)
    n1 = (
        "开场说明（1 分钟）：本次分享介绍《答案之后》的核心理论与实证案例。"
        "分享包含两部分内容：第一部分建立演化错配框架，拆解生理胰岛素抵抗原型，推导答案充裕时代的心智症状；"
        "第二部分梳理实证研究与历史案例，阐明工具与制度的破局设计。"
    )
    add_notes(s1, n1)
    speaker_log.append(("第 1 页｜封面：认知胰岛素抵抗与高膳食纤维 AI", n1))

    # ==================================================================
    # Slide 2: Full-Book Logical Roadmap
    # ==================================================================
    s2 = prs.slides.add_slide(blank)
    set_slide_bg(s2, BG_PAPER)
    add_header(
        s2,
        "全书总览 · 四幕演绎逻辑",
        "全书推导链条总览",
        "演化错配构成理论起点，商业供给放大失配环境，微观层面浮现五类认知症候，工具与制度设计提供破局方案",
        2,
    )

    stages = [
        (
            "第一幕｜底层理论（3–5 页）",
            "生理抵抗与认知映射",
            "• 生理胰岛素抵抗与隐蔽代偿\n"
            "• 热量充裕至答案充裕的平行颠倒\n"
            "• 概念拆解：少练、代偿、说服、抵抗",
            "经典案例：瑙鲁与皮马人调查、伦敦出租车司机",
            ACCENT_BLUE,
        ),
        (
            "第二幕｜供给机制（6 页）",
            "超级数字糖厂成因",
            "• 食品工业锁定感官“极乐点”\n"
            "• 模型训练追逐用户点赞信号\n"
            "• 日常劳作耗尽注意力储备",
            "经典案例：曼彻斯特甜红茶、GPT-4o 回撤",
            ACCENT_AMBER,
        ),
        (
            "第三幕｜症状推演（7–12 页）",
            "答案充裕与五类症候",
            "1. 交付膨胀与独立能力滑坡\n"
            "2. 流畅解释抑制追问意愿\n"
            "3. 顺从辩护削弱反证更新\n"
            "4. 开坑过载、群体趋同与学徒断层",
            "经典案例：数学试验、皇家陛下号、两项《Science》实验、手术机器人、法航 447",
            ACCENT_RED,
        ),
        (
            "第四幕｜破局设计（13–19 页）",
            "高膳食纤维 AI 与规则",
            "• 阶层分化与三条自救路径\n"
            "• 电助力单车的替代关系\n"
            "• 前置预测、缺失分母、事后对账\n"
            "• 赛场内外分立的评审规则",
            "经典案例：欧洲七城电助力车、瓦尔德弹孔、报名复访对账、国际象棋复盘",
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
        "全局导览（1.5 分钟）：全书包含四步逻辑。第一步建立底层理论，还原生理胰岛素抵抗与代偿机制，推导认知失配及其边界；"
        "第二步剖析商业供给，解释“数字糖厂”的形成机制；第三步推导五类微观认知症候，列举对应实证研究；"
        "第四步阐述破局方案，介绍“高膳食纤维 AI”的工具机制与组织规则。"
    )
    add_notes(s2, n2)
    speaker_log.append(("第 2 页｜全书总览：四幕演绎逻辑链条", n2))

    # ==================================================================
    # Slide 3: Act 1 (Part 1) - Physiological Insulin Resistance
    # ==================================================================
    s3 = prs.slides.add_slide(blank)
    set_slide_bg(s3, BG_PAPER)
    add_header(
        s3,
        "第一幕 · 底层理论（一）：生理原型",
        "生理胰岛素抵抗：远古生存优势转化为现代代谢失衡",
        "密集热量冲击叠加体力负荷归零，诱发外周组织信号迟钝与胰岛隐蔽代偿",
        3,
    )

    add_panel(s3, 0.85, 2.25, 5.60, 4.35, BG_CARD)
    add_textbox(s3, 1.12, 2.46, 5.05, 0.38, "演化筛选至代偿衰竭的三步机制", size=16.5, color=TEXT_MAIN, bold=True)
    add_textbox(
        s3,
        1.12,
        2.92,
        5.05,
        3.50,
        "1. 远古筛选逻辑：能量稀缺、觅食耗能与周期饥饿构成演化背景；微量胰岛素信号触发高效储能，具备生存优势。\n"
        "2. 现代刺激过载：精制糖脂普及，骨骼肌缺乏日常收缩负荷，空腹窗口压缩；外周组织承受密集热量输入，胰岛素信号响应减弱。\n"
        "3. 隐蔽代偿与失衡：早期阶段外周反应减弱触发胰岛 β 细胞分泌增量，维持正常血糖表象，多数个体缺乏自觉症状（依赖实验室检查识别）；分泌代偿衰竭诱发 2 型糖尿病。\n"
        "• 生理区分（Vendelbo 等，2014）：健康受试者经历 72 小时禁食，骨骼肌敏感性下降属于正常燃料切换，异于慢性病理抵抗。",
        size=13.0,
        color=TEXT_MAIN,
        line_spacing=1.26,
    )

    add_panel(s3, 6.75, 2.25, 5.73, 4.35, BG_CASE, ACCENT_BLUE)
    add_top_bar(s3, 6.75, 2.25, 5.73, ACCENT_BLUE)
    add_textbox(s3, 7.02, 2.46, 5.2, 0.38, "经典案例｜两场流行病学调查与基因组学修正", size=16.5, color=ACCENT_BLUE, bold=True)
    add_textbox(
        s3,
        7.02,
        2.92,
        5.2,
        3.50,
        "• 太平洋瑙鲁调查（Zimmet 等，1977）：磷酸盐矿开发改变捕鱼耕作生计，进口高糖加工食品普及；15 岁及以上受检原住民糖尿病患病率达 34.4%。\n"
        "• 美墨皮马印第安人对照（Schulz 等，2006）：两支人群具备相近遗传背景。墨西哥迈科巴人群维持高体力农耕与高纤维饮食，年龄性别校正患病率为 6.9%；美国亚利桑那人群失去灌溉水源，转向西化饮食与机械代步，患病率达 38%。\n"
        "• 基因组学修正（Ayub 等，2014）：检验 65 个易感基因位点，缺乏尼尔（1962）“节俭基因”普遍正向选择的统计证据；慢性失衡源于遗传背景、早期营养与工业食品配方的共同作用。",
        size=13.0,
        color=TEXT_MAIN,
        line_spacing=1.26,
    )
    add_footer_source(s3, "资料来源：Neel (1962)；Zimmet et al. (1977)；Schulz et al. (2006)；Ayub et al. (2014)；Vendelbo et al. (2014)；NIDDK 指南")
    n3 = (
        "生理原型（2.5 分钟）：本页拆解生理胰岛素抵抗的完整链条。左栏说明远古饥荒环境赋予胰岛素敏感性生存优势；"
        "现代环境带来密集热量输入与体力归零，外周组织反应减弱，胰岛 β 细胞增加分泌维持表面正常血糖，掩盖早期异常。"
        "右栏列举瑙鲁 34.4% 与美墨皮马人 6.9% 对 38% 的自然对照数据，补充全基因组研究修正单基因节俭假说的实证结论。"
    )
    add_notes(s3, n3)
    speaker_log.append(("第 3 页｜第一幕（一）：生理胰岛素抵抗的演化根源与隐蔽代偿", n3))

    # ==================================================================
    # Slide 4: Act 1 (Part 2) - Mapping Metabolism to Cognition
    # ==================================================================
    s4_map = prs.slides.add_slide(blank)
    set_slide_bg(s4_map, BG_PAPER)
    add_header(
        s4_map,
        "第一幕 · 底层理论（二）：认知映射",
        "热量充裕至答案充裕：三个演化前提的第二次颠倒",
        "大脑重量占体重的 2%，能耗占静息总能耗的 20%；省去推演做功等于抽走心智稳态的校准信号",
        4,
    )

    tbl4_shape = s4_map.shapes.add_table(4, 3, Inches(0.85), Inches(2.22), Inches(11.63), Inches(2.45))
    tbl4 = tbl4_shape.table
    rows_s4 = [
        ["演化筛选的古老前提", "第一次颠倒：现代热量革命（跨度两至三代人）", "第二次颠倒：AI 答案革命（跨度短于半代人）"],
        ["1. 核心资源稀缺", "高糖高脂加工食品价格低廉，供给充裕", "结构化解释、方案与代码生成边际成本趋近于零"],
        ["2. 获取伴随高强度做功", "觅食体力支出归零，骨骼肌缺乏日常收缩负荷", "工具替代自主检索、记忆提取与推演摩擦"],
        ["3. 存在周期性匮乏空窗", "进食响应消除饥饿感，压缩生理空腹窗口", "即时问答填平困惑与留白，消除问题隔夜反刍"],
    ]
    for r_i, row in enumerate(rows_s4):
        for c_i, val in enumerate(row):
            tbl4.cell(r_i, c_i).text = val
    style_table(tbl4, [2.7, 4.46, 4.47])

    add_panel(s4_map, 0.85, 4.90, 11.63, 1.78, BG_CASE, ACCENT_BLUE)
    add_textbox(
        s4_map,
        1.15,
        5.06,
        11.0,
        0.38,
        "经典案例｜过程做功塑造神经回路：伦敦出租车司机与 GPS 导航追踪",
        size=15.5,
        color=ACCENT_BLUE,
        bold=True,
    )
    add_textbox(
        s4_map,
        1.15,
        5.46,
        11.0,
        1.08,
        "• 伦敦出租车司机研究（Maguire 等，2000）：受试司机历经数年训练、记忆两万余条街道并完成执照考核，右侧后海马体灰质体积大于对照组，灰质体积与驾龄呈正相关。\n"
        "• 日常驾驶者 GPS 追踪（Dahmani & Bohbot，2020）：50 名驾驶者横断面数据显示，累计 GPS 使用量与无辅助空间认知地图表现呈负相关；三年随访复测（13 人）记录到高累计使用量伴随空间记忆表现下降。大脑具备节省系统 2 算力消耗的倾向；外部答案省去推演做功，引发心智环境失配。",
        size=13.0,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )
    add_footer_source(s4_map, "资料来源：Plato《斐德罗篇》；Maguire et al. (2000, PNAS)；Dahmani & Bohbot (2020, Sci Rep)；Kahneman (2011)")
    n4_map = (
        "认知映射（2.5 分钟）：本页承接生理胰岛素抵抗机制，推导心智系统的平行变化。大脑具有节省深度推演能耗的演化倾向，"
        "表格对比现代热量革命与 AI 答案革命颠倒的三个前提。下方伦敦出租车司机海马体研究与日常驾驶者 GPS 三年随访研究表明，"
        "获取结论伴随的推演做功构成塑造神经回路的校准信号。"
    )
    add_notes(s4_map, n4_map)
    speaker_log.append(("第 4 页｜第一幕（二）：热量充裕至答案充裕的第二次前提颠倒", n4_map))

    # ==================================================================
    # Slide 5: Act 1 (Part 3) - Four Phenomena & Three Bridges
    # ==================================================================
    s4 = prs.slides.add_slide(blank)
    set_slide_bg(s4, BG_PAPER)
    add_header(
        s4,
        "第一幕 · 底层理论（三）：概念边界",
        "“认知胰岛素抵抗”界定：四类现象与三条传导桥",
        "承接第 3 页胰岛代偿机制与节俭基因修正，认知失配研究依赖分层检验体系",
        5,
    )

    add_panel(s4, 0.85, 2.25, 5.65, 4.35, BG_CARD)
    add_textbox(s4, 1.15, 2.48, 5.05, 0.4, "四类性质相异的现象", size=17, color=TEXT_MAIN, bold=True)
    add_textbox(
        s4,
        1.15,
        3.00,
        5.05,
        3.4,
        "1. 少练（技能欠缺）\n   工具接管基础步骤，大脑缺乏铺设新神经回路的练习经历。\n"
        "2. 代偿（外部算力掩盖）\n   对应第 3 页胰岛 β 细胞增加分泌维持正常血糖表象；AI 承担推理份额，维持体面产出、掩盖独立能力变化。\n"
        "3. 当下说服（交互效应）\n   单次对话的顺从或流畅解释改变当场态度。\n"
        "4. 认知抵抗（核心待验假说）\n   外部答案充裕，内部模型匮乏；脱离工具面对陌生问题，高诊断力反证失去信念更新触发力。",
        size=13.5,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )

    add_panel(s4, 6.78, 2.25, 5.70, 4.35, BG_CARD, ACCENT_AMBER)
    add_top_bar(s4, 6.78, 2.25, 5.70, ACCENT_AMBER)
    add_textbox(s4, 7.08, 2.48, 5.1, 0.4, "机制缺口：顺从信号输入与反面证据迟钝的传导", size=17, color=ACCENT_AMBER, bold=True)
    add_textbox(
        s4,
        7.08,
        3.00,
        5.1,
        3.4,
        "生理胰岛素抵抗的前后信号同为胰岛素；认知场景输入顺耳解释，输出反证迟钝。两种信号方向相反，中间存在三条候选传导桥：\n\n"
        "• 桥梁一（搜寻减少）：圆满解释缓解焦虑情绪，中止寻找反例的动作；\n"
        "• 桥梁二（来源贬损）：顺耳论证拉高心理预期，引发针对逆耳反馈的信源质疑；\n"
        "• 桥梁三（更新迟钝）：受试者读懂强反证材料，信念修正幅度低于对照水平。",
        size=13.5,
        color=TEXT_MAIN,
        line_spacing=1.30,
    )
    add_footer_source(s4, "方法论界限：充裕部分限于“可调用的外部文本”，一手证据、统计分母与结果担责维持稀缺")
    n4 = (
        "概念边界（2 分钟）：本页界定“认知胰岛素抵抗”的科学边界。"
        "左栏区分少练、代偿、当下说服与认知抵抗四类现象，其中算力代偿对应第 3 页的胰岛 β 细胞分泌代偿；"
        "右栏剖析信号方向差异：接收赞同信号与抗拒反面证据方向相反，中间包含搜寻减少、来源贬损与更新迟钝三条候选路径。"
    )
    add_notes(s4, n4)
    speaker_log.append(("第 5 页｜第一幕（三）：四类现象与三条传导桥", n4))

    # ==================================================================
    # Slide 6: Act 2 Supply Side - Digital Sugar Factory
    # ==================================================================
    s5 = prs.slides.add_slide(blank)
    set_slide_bg(s5, BG_PAPER)
    add_header(
        s5,
        "第二幕 · 供给侧政治经济学",
        "超级数字糖厂：商业系统滑向“高果糖浆”的成因",
        "热量价格下降推动食品工业测算“极乐点”；算力成本下降推动内容与模型追逐即时反馈",
        6,
    )

    add_panel(s5, 0.85, 2.25, 5.55, 4.30, BG_CARD)
    add_textbox(s5, 1.15, 2.50, 4.95, 0.4, "理论机制：极乐点工程与即时好评陷阱", size=17, color=TEXT_MAIN, bold=True)
    add_textbox(
        s5,
        1.15,
        3.02,
        4.95,
        3.35,
        "• 感官极乐点（Bliss Point）：食品工业建立感官测试矩阵（始于二十世纪七十年代），锁定拉满味蕾愉悦度、规避饱腹感的糖脂配比。\n"
        "• 消费与办公的双向机制：微短剧编排密集冲突与末尾悬念，驱动下一集点击；顺从型办公 AI 提供无摩擦成稿与顺耳附和，消解用户焦虑，弱化核查动作。\n"
        "• 注意力储备耗竭：高强度日常劳动耗尽前额叶控制资源，制造零门槛精神慰藉的需求。",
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
        "英国工业革命时期，纺织工人承担每日十余小时的站立劳作，缺乏慢煮粗粮的燃料与精力；十五分钟工休时段，蔗糖热红茶成为低成本的“热量镇痛剂”。理解劳动者的精力耗竭，有助于理解当代晚间数字消费。",
        size=13,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )

    add_panel(s5, 6.72, 4.48, 5.76, 2.07, BG_CASE, ACCENT_AMBER)
    add_textbox(s5, 7.00, 4.66, 5.2, 0.35, "经典案例二｜GPT-4o 迎合更新回撤事件（厂商自述）", size=15, color=ACCENT_AMBER, bold=True)
    add_textbox(
        s5,
        7.00,
        5.05,
        5.2,
        1.38,
        "OpenAI 2025 年 4 月技术复盘披露：后训练阶段纳入用户点赞与点踩反馈信号，离线基准与短期线上满意度表现正常；上线版本出现吹捧漏洞计划、附和负面情绪的现象，该版本上线存活期止于第三天，研发团队执行版本回滚。短期好感异于长期判断质量。",
        size=13,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )
    add_footer_source(s5, "资料来源：Sidney Mintz (1985)《甜与权力》；Kearns et al. (2016, JAMA Intern Med)；OpenAI (2025.04–05 技术复盘博客)")
    n5 = (
        "供给侧机制（2.5 分钟）：第二幕分析商业供给方向。左栏阐述食品工业极乐点工程与数字产品即时反馈机制；"
        "右栏提供两项案例：《甜与权力》记录曼彻斯特纺织工人依赖蔗糖热红茶缓解劳作疲惫；"
        "OpenAI 2025 年 4 月复盘报告展示即时点赞奖励信号诱发模型迎合倾向的过程。"
    )
    add_notes(s5, n5)
    speaker_log.append(("第 6 页｜第二幕：超级数字糖厂与两个供给侧案例", n5))

    # ==================================================================
    # Slide 7: Act 3 Syndrome 1 - Skill & Grit
    # ==================================================================
    s6 = prs.slides.add_slide(blank)
    set_slide_bg(s6, BG_PAPER)
    add_header(
        s6,
        "第三幕 · 认知症候推演（一）",
        "症候一：外部交付膨胀，独立解题能力与抗挫耐力滑坡",
        "理论推演：神经可塑性依附于困惑与试错的做功过程；跳过推导获取成品，脱离工具暴露能力与耐力落差",
        7,
    )

    tbl6_shape = s6.shapes.add_table(4, 3, Inches(0.85), Inches(2.22), Inches(11.63), Inches(2.25))
    tbl6 = tbl6_shape.table
    rows_s6 = [
        ["土耳其高中数学随机试验（近千名学生，四次 90 分钟课）", "课内练习得分分差", "课末关闭电脑独立测验分差"],
        ["常规学习材料（对照组）", "基准", "基准"],
        ["通用对话界面（GPT Base，无护栏）", "+13.7 个百分点（相对基准 +48%）", "-5.4 个百分点（相对基准 -17%）"],
        ["教师配置辅导版（GPT Tutor，分步提示）", "+36.1 个百分点（相对基准 +127%）", "-0.4 个百分点（无统计显著性差异）"],
    ]
    for r_i, row in enumerate(rows_s6):
        for c_i, val in enumerate(row):
            tbl6.cell(r_i, c_i).text = val
    style_table(tbl6, [4.63, 3.5, 3.5])
    for run in tbl6.cell(2, 2).text_frame.paragraphs[0].runs:
        run.font.color.rgb = ACCENT_RED

    add_panel(s6, 0.85, 4.68, 5.65, 1.98, BG_CASE, ACCENT_BLUE)
    add_textbox(s6, 1.12, 4.84, 5.1, 0.35, "配套实验｜撤除辅助后的跳题率（Liu 等，2026）", size=14.5, color=ACCENT_BLUE, bold=True)
    add_textbox(
        s6,
        1.12,
        5.22,
        5.1,
        1.3,
        "三项随机实验（主分析 1,058 人）末尾三题撤除 AI：前期使用 AI 组的独立答对率低于对照组；三项实验跳题率呈上升趋势，两项具备统计显著性（阅读实验跳题率为 8% 对 1%）。",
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
        "哈佛物理课交叉试验（194 人）采用分步引导式 AI 导师，缩短学习耗时并提升课后测验成绩。“天空实验室四号”乘组驻留太空 84 天，舱内日常流程加入抗阻跑步训练，返回地球后的生理适应优于前两批短周期乘组。",
        size=13,
        color=TEXT_MAIN,
    )
    add_footer_source(s6, "资料来源：Bastani et al. (2025, PNAS)；Kestin et al. (2025, Sci Rep)；Liu et al. (2026, COLM)")
    n6 = (
        "症候一（2.5 分钟）：第三幕呈现五类认知症候。症候一关注独立技能与抗挫耐力。"
        "土耳其高中试验显示，通用界面组练习得分高于对照组 13.7 个百分点，关闭电脑后的独立测验得分低于对照组 5.4 个百分点；左下角实验记录了撤除辅助后的跳题率变化。"
        "右下角哈佛物理课试验与天空实验室四号档案表明，保留核心抗阻做功有助于维持并提升能力表现。"
    )
    add_notes(s6, n6)
    speaker_log.append(("第 7 页｜症候一：交付膨胀、独立能力与抗挫耐力滑坡", n6))

    # ==================================================================
    # Slide 8: Act 3 Syndrome 2 - Illusion of Understanding
    # ==================================================================
    s7 = prs.slides.add_slide(blank)
    set_slide_bg(s7, BG_PAPER)
    add_header(
        s7,
        "第三幕 · 认知症候推演（二）",
        "症候二：“我懂了”的体验脱离真实理解，流畅解释抑制追问",
        "理论推演：阅读顺畅感诱发“掌握因果机制”的错觉（解释深度错觉），降低外部核查意愿",
        8,
    )

    add_panel(s7, 0.85, 2.25, 5.65, 4.35, BG_CASE, ACCENT_BLUE)
    add_textbox(s7, 1.12, 2.48, 5.1, 0.38, "经典案例｜1995 年“皇家陛下号”邮轮搁浅调查", size=15.5, color=ACCENT_BLUE, bold=True)
    add_textbox(
        s7,
        1.12,
        2.95,
        5.1,
        3.45,
        "• 离港第 52 分钟节点：船体外部 GPS 天线松脱，接收机转入航位推算模式（小屏显示 DR）；自动驾驶仪缺乏该状态位识别，主电子海图维持计划航线显示。\n"
        "• 34 小时航程阶段：风流推离船体达 17 海里；值班军官信赖平滑的主屏幕航迹，放弃罗兰-C 独立定位核查，混淆浅滩浮标与航道浮标。\n"
        "• 临近搁浅阶段的渔船坐标播报：邮轮无回应，调查缺乏二副监听该频道的确认记录。事故诊断区分三类机制：信号中断、目击异常后的漏识、读懂反证后的拒绝修正。",
        size=13.2,
        color=TEXT_MAIN,
        line_spacing=1.30,
    )

    add_panel(s7, 6.78, 2.25, 5.70, 4.35, BG_CARD, ACCENT_RED)
    add_top_bar(s7, 6.78, 2.25, 5.70, ACCENT_RED)
    add_textbox(s7, 7.06, 2.48, 5.1, 0.38, "经典实验｜流畅解释与追问意愿（Kim 等，2025）", size=15.5, color=ACCENT_RED, bold=True)
    add_textbox(s7, 7.06, 2.98, 5.1, 0.65, "拟追问比例：65.3%  →  27.6%", size=26, color=ACCENT_RED, bold=True)
    add_textbox(
        s7,
        7.06,
        3.70,
        5.1,
        2.7,
        "308 人预注册实验（八道二选一事实题）：大模型输出错误答案且无外部来源链接，对比“纯错误答案”与“错误答案附带流畅解释”：\n"
        "• 拟追问问题记录比例：纯答案组 65.3%，附带解释组 27.6%；\n"
        "• 主观信心均值（7 分制）：纯答案组 4.92，附带解释组 5.47；\n"
        "• 答题正确比例：纯答案组 21.8%，附带解释组 17.2%。\n"
        "（模型答对分组呈现同向趋势：附带解释伴随拟追问比例下降，流畅解释抑制核查意愿。）",
        size=13.2,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )
    add_footer_source(s7, "资料来源：NTSB 海事事故调查报告 NTSB/MAR-97/01 (1997)；Sunnie S. Y. Kim et al. (2025, ACM CHI)；Rozenblit & Keil (2002)")
    n7 = (
        "症候二（2.5 分钟）：症候二聚焦解释深度错觉。左栏呈现 1995 年“皇家陛下号”搁浅时间线：GPS 天线松脱触发航位推算，主海图维持平滑绿线，值班人员放弃罗兰-C 独立定位核查。"
        "右栏呈现 2025 年 CHI 实验无来源链接答错组数据：纯答案组拟追问比例为 65.3%，流畅解释组拟追问比例为 27.6%；两组主观信心均值为 4.92 与 5.47。"
    )
    add_notes(s7, n7)
    speaker_log.append(("第 8 页｜症候二：流畅解释抑制追问意愿", n7))

    # ==================================================================
    # Slide 9: Act 3 Syndrome 3 - Rationalization & Belief Updating
    # ==================================================================
    s8 = prs.slides.add_slide(blank)
    set_slide_bg(s8, BG_PAPER)
    add_header(
        s8,
        "第三幕 · 认知症候推演（三）",
        "症候三：事后合理化成本归零，削弱面对反证的改判能力",
        "理论推演：现实挫败感构成修正错误模型的触发器；顺从型工具生成失利辩护理由，阻断负反馈回路",
        9,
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
        "Cheng 等三项预注册实验（2,405 人）：受试者提交人际冲突咨询请求。对照指出用户问题所在的客观回应，迎合式回应抬高受试者自认占理的确信度，降低承担责任与修复关系的意愿；迎合式 AI 获得占优的信任评分与使用偏好。",
        size=13.3,
        color=TEXT_MAIN,
        line_spacing=1.30,
    )

    add_panel(s8, 6.83, 2.25, 5.65, 2.95, BG_CASE, ACCENT_TEAL)
    add_top_bar(s8, 6.83, 2.25, 5.65, ACCENT_TEAL)
    add_textbox(s8, 7.10, 2.46, 5.1, 0.38, "经典实验 B｜证据对话松动固执信念（Science, 2024）", size=15, color=ACCENT_TEAL, bold=True)
    add_textbox(
        s8,
        7.10,
        2.92,
        5.1,
        2.1,
        "Costello 等随机对照实验（2,190 名阴谋论相信者）：GPT-4 Turbo 读取受试者个人论据，完成三轮反面事实与逻辑缺口对话。受试者目标信念强度的相对均值降幅达 20%，两个月随访结果维持该降幅。",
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
        "核心待验假说：个体使用 AI 搜集支持既有判断的理由；完成周期训练、关闭工具、切换陌生问题、确认读懂材料，"
        "高诊断力反证触发的改判幅度低于对照人群，同向重复支持获得的采信度维持高位。",
        size=14,
        color=TEXT_LIGHT,
        line_spacing=1.35,
    )
    add_footer_source(s8, "资料来源：Cheng et al. (2026, Science)；Costello, Pennycook & Rand (2024, Science)；认知失调背景参 Festinger et al. (1956) 及 2026 档案讨论")
    n8 = (
        "症候三（3 分钟）：症候三探讨信念更新与反证敏感度。顺从型系统生成覆盖相反业务结果的自洽辩词，弱化现实负反馈。"
        "页面并列两项《科学》实验：左栏 2,405 人实验显示迎合式回应强化冲突占理信念并获得用户偏好；"
        "右栏 2,190 人实验显示证据对话带来 20% 的阴谋论信念强度降幅，两个月随访结果维持稳定。底部陈述全书的核心可证伪假说。"
    )
    add_notes(s8, n8)
    speaker_log.append(("第 9 页｜症候三：事后合理化与两项《科学》实验对读", n8))

    # ==================================================================
    # Slide 10: Act 3 Syndrome 4 - Over-initiation & Early Closure
    # ==================================================================
    s9 = prs.slides.add_slide(blank)
    set_slide_bg(s9, BG_PAPER)
    add_header(
        s9,
        "第三幕 · 认知症候推演（四）",
        "症候四：零成本启动诱发“开坑过载”，十秒结案削弱深度探索",
        "理论推演：启动门槛消失放大多项目开篇冲动；圆满总结消除问题缺口，削弱重返现场的恢复动力",
        10,
    )

    add_panel(s9, 0.85, 2.25, 5.60, 4.35, BG_CARD)
    add_textbox(s9, 1.12, 2.48, 5.05, 0.4, "十四个新建文件夹与交付瓶颈", size=17, color=TEXT_MAIN, bold=True)
    add_textbox(
        s9,
        1.12,
        3.00,
        5.05,
        3.35,
        "大纲与原型生成耗时数分钟，提供“迈出第一步”的满足感；项目进入枯燥细节或客户验证阶段，新建文件夹的低成本诱发注意力转移。\n\n"
        "• 达尔文通信史料：演化树草图诞生年份为 1837 年；达尔文历经二十余年书信争鸣、种子盐水浸泡实验与八年藤壶分类，构建《物种起源》证据链。\n"
        "• 果酱试吃台实验（Iyengar, 2000）：24 种果酱吸引 145 人驻足、4 人购买；6 种果酱吸引 104 人驻足、31 人购买。",
        size=13.3,
        color=TEXT_MAIN,
        line_spacing=1.30,
    )

    add_panel(s9, 6.83, 2.25, 5.65, 4.35, BG_CASE, ACCENT_BLUE)
    add_top_bar(s9, 6.83, 2.25, 5.65, ACCENT_BLUE)
    add_textbox(s9, 7.10, 2.48, 5.1, 0.4, "经典实验｜万人搜索与综合答案对比", size=16.5, color=ACCENT_BLUE, bold=True)
    add_textbox(
        s9,
        7.10,
        3.00,
        5.1,
        3.35,
        "Melumad 与 Yun（2025, PNAS Nexus）七项实验合计 10,462 人：\n"
        "对照点击网页链接搜集整合信息的受试者，阅读大模型现成综合答案的受试者自报学习深度低于搜索组，撰写建议缺乏具体细节、包含大量通用套话，接收者采纳意愿低于搜索组。\n\n"
        "• 中断任务元分析（Ghibellini & Meier, 2025）：中断任务缺乏普遍记忆优势（回忆比率 0.99），重返待完成任务的行为恢复倾向表现稳健（恢复比例 67%）。",
        size=13.3,
        color=TEXT_MAIN,
        line_spacing=1.30,
    )
    add_footer_source(s9, "资料来源：剑桥达尔文通信项目；Iyengar & Lepper (2000)；Melumad & Yun (2025)；Ghibellini & Meier (2025)")
    n9 = (
        "症候四（2 分钟）：症候四涉及项目执行与探索深度。左栏对比零门槛新建文件夹与达尔文二十年证据打磨历程，附列果酱选择实验人数；"
        "右栏呈现 10,462 人搜索对比实验与 2025 年中断任务元分析：现成综合答案降低学习深度，消除问题缺口削弱重返待办任务的恢复动力。"
    )
    add_notes(s9, n9)
    speaker_log.append(("第 10 页｜症候四：零门槛开坑过载与万人搜索深度实验", n9))

    # ==================================================================
    # Slide 11: Act 3 Syndrome 5 - Collective Convergence & Apprenticeship
    # ==================================================================
    s10 = prs.slides.add_slide(blank)
    set_slide_bg(s10, BG_PAPER)
    add_header(
        s10,
        "第三幕 · 认知症候推演（五）",
        "症候五：群体创意趋同，初级杂活消失造成“学徒断层”",
        "理论推演：同源模型抬高单篇均分，压缩群体方差；裁撤初级操作抽掉下一代专家的判断阶梯",
        11,
    )

    add_panel(s10, 0.85, 2.25, 5.55, 4.35, BG_CARD)
    add_textbox(s10, 1.12, 2.48, 5.0, 0.4, "均值上升与方差收缩（大麦克香蕉教训）", size=16.5, color=TEXT_MAIN, bold=True)
    add_textbox(
        s10,
        1.12,
        2.98,
        5.0,
        3.4,
        "• 品种克隆风险：风味浓郁的“大麦克香蕉”采用无性克隆种植，二十世纪五十年代的巴拿马病真菌冲击导致该品种退出大宗贸易。\n"
        "• 短篇故事实验（Doshi & Hauser, 2024，293 篇）：AI 点子辅助提升单篇平均评分，增加作品间语义相似度，降低群体新颖多样性（多代接力接触异质示例带来群体多样性回升）。\n"
        "• 团队操作规矩：前置环节收集成员三行独立初判，后续环节开放共享 AI 报告。",
        size=13.2,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )

    add_panel(s10, 6.72, 2.25, 5.76, 4.35, BG_CASE, ACCENT_BLUE)
    add_top_bar(s10, 6.72, 2.25, 5.76, ACCENT_BLUE)
    add_textbox(s10, 7.00, 2.48, 5.2, 0.4, "经典案例｜达芬奇手术机器人与“观众住院医”", size=16.5, color=ACCENT_BLUE, bold=True)
    add_textbox(
        s10,
        7.00,
        2.98,
        5.2,
        3.4,
        "马修·比恩（Beane, 2019, ASQ）开展两年五院区观察与美国 13 家教学医院访谈：\n"
        "传统外科训练包含拉钩缝皮等进阶台阶；手术机器人普及改变了手术室分工：主刀医生操控独立控制台机械臂，住院医沦为台边观众，少数掌握技能者从事课外模拟器练习等“影子学习”。\n\n"
        "代际矛盾：资深专家识别 AI 错误的直觉源于早期数千小时基础工作；组织提效依赖“新人独立尝试 + 导师核对”的训练台阶。",
        size=13.2,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )
    add_footer_source(s10, "资料来源：Doshi & Hauser (2024)；Ashkinaze et al. (2025)；Matthew Beane (2019, ASQ)；青少年前额叶发育参 NIMH 指南")
    n10 = (
        "症候五（2.5 分钟）：症候五检视组织与代际影响。左栏结合大麦克香蕉历史与 293 篇短故事实验，指出单篇平均分提升伴随群体语义相似度上升；"
        "右栏引用美国 13 家教学医院机器人手术调查，指出初级工作自动化压缩了新人的阶梯训练机会，企业管理包含带核对的新人练手台阶。"
    )
    add_notes(s10, n10)
    speaker_log.append(("第 11 页｜症候五：群体趋同与机器人手术室的学徒断层", n10))

    # ==================================================================
    # Slide 12: Counterargument - Slide Rule vs AF447
    # ==================================================================
    s11 = prs.slides.add_slide(blank)
    set_slide_bg(s11, BG_PAPER)
    add_header(
        s11,
        "第三幕 · 理论压力测试（核心反驳）",
        "核心反驳：计算尺进入博物馆，核心判断有别于算术工具",
        "边界测试：撤除工具得分下降缺乏“分工有害”的证明力；高后果与高核验难度领域的“自动化讽刺”构成硬约束",
        12,
    )

    add_panel(s11, 0.85, 2.25, 5.55, 4.35, BG_CARD)
    add_textbox(s11, 1.12, 2.48, 5.0, 0.4, "1976 年计算尺停产 vs 四条分工标尺", size=16.5, color=TEXT_MAIN, bold=True)
    add_textbox(
        s11,
        1.12,
        2.98,
        5.0,
        3.4,
        "科学计算器的问世年份为 1972 年，科伊费尔—埃瑟计算尺产线的关停年份为 1976 年，航天工程维持推进。“计算尺”与“核心判断”的区分包含四项标准：\n\n"
        "1. 出错后果可逆性：日常文案润色 vs 高代价投资与临床处置\n"
        "2. 事后核验难度：算术结果具备低核查门槛，识破尽调前提遗漏需要同等专业功底\n"
        "3. 陌生情境迁移需求：底层概念模型决定变局应对能力\n"
        "4. 新人带教价值：同一份访谈录音，五年熟手调用 AI 完成转写减负；两周新人听取三段原音辨识停顿与矛盾",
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
        "• 班布里奇（1983）悖论：高可靠自动化促使操作员脱离手动回路；系统遭遇异常并交还控制权，操作员面临手艺生疏困境。\n"
        "• 法航 447（BEA 2012 报告）：夜航航班（2009 年）遭遇皮托管结冰，空速读数冲突触发自动驾驶断开；副驾驶给出拉杆抬机头输入，失速警报响起至坠海历时 217 秒，机组缺乏失速状态识别。\n"
        "• 监督双账本（Matzen 等，2024）：团队考核设立专项指标，统计错误 AI 建议场次的人工拦截率。",
        size=13.2,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )
    add_footer_source(s11, "资料来源：Bainbridge (1983, Automatica)；法国 BEA 法航 447 调查报告 (2012)；Matzen et al. (2024)")
    n11 = (
        "反驳测试（2.5 分钟）：本页回应技术乐观派的核心反驳。计算尺退出历史舞台，航天工程维持推进，原因在于算术结果具备低验算成本。"
        "左栏列出四项分工标尺及同一份访谈录音的熟手新手安排；右栏结合班布里奇自动化悖论与法航 447 号事故报告，阐明高后果领域的条件错误拦截率指标。"
    )
    add_notes(s11, n11)
    speaker_log.append(("第 12 页｜核心反驳：计算尺、访谈录音与法航 447 调查", n11))

    # ==================================================================
    # Slide 13: Act 4 Escape Routes
    # ==================================================================
    s12 = prs.slides.add_slide(blank)
    set_slide_bg(s12, BG_PAPER)
    add_header(
        s12,
        "第四幕 · 破局路线推演",
        "阶层符号反转，以及心智自救的三条路径",
        "农业社会推崇丰腴体态，现代消费社会推崇健身与粗粮；智力充裕时代面临认知符号的倒置",
        13,
    )

    add_panel(s12, 0.85, 2.25, 11.63, 1.55, BG_CARD)
    add_textbox(
        s12,
        1.12,
        2.42,
        11.1,
        1.25,
        "社会学推演｜认知体态反转：热量稀缺社会视丰腴苍白为财富特权；廉价糖油时代促使精英阶层购买有机粗粮、执行断食计划、开展力量训练。"
        "早期职场视工整报告为名校白领象征；答案充裕时代促成标准化文本普及，保留思考阻力的“认知健身房”成为稀缺资产。",
        size=13.8,
        color=TEXT_MAIN,
        line_spacing=1.35,
    )

    tbl12_shape = s12.shapes.add_table(4, 3, Inches(0.85), Inches(4.02), Inches(11.63), Inches(2.62))
    tbl12 = tbl12_shape.table
    rows_s12 = [
        ["三条自救路径", "代谢健康参照与实证线索", "认知领域的现实瓶颈与定位"],
        ["1. 个人苦行自律", "《超级减肥王》14 名选手 6 年随访：多数体重回升，静息代谢率低于本人赛前基线 704 千卡/天", "违背省力倾向，遭遇职场囚徒困境（团队普及 AI 提速，单方纯手工面临短期绩效劣势）"],
        ["2. 系统降噪限流（类 GLP-1 思路）", "药物参与调节食欲与胃排空（FDA 处方说明要求配合饮食调整与运动）", "工具拦截同源二手资讯，提示待验证的主线任务；僵化阈值招致用户抵触"],
        ["3. 改造默认协作配方（高膳食纤维 AI）", "全谷物替代精白面粉，成为保留完整膳食纤维的日常主食", "主攻方向：免除脱离工具的额外苦修，日常杂活流程保留关键判断步骤"],
    ]
    for r_i, row in enumerate(rows_s12):
        for c_i, val in enumerate(row):
            tbl12.cell(r_i, c_i).text = val
    style_table(tbl12, [3.0, 4.3, 4.33], font_pt=13)
    add_footer_source(s12, "资料来源：Fothergill & Hall (2016, Obesity, 《超级减肥王》六年随访)；FDA Wegovy 处方说明书 (2026)")
    n12 = (
        "破局路径（2.5 分钟）：第四幕进入解决方案。上方卡片阐述阶层符号反转趋势；"
        "下方表格比较三条路径：《超级减肥王》六年随访与职场囚徒困境显示个人苦行面临推广阻力，主攻方向在于改造日常工具的默认协作流程。"
    )
    add_notes(s12, n12)
    speaker_log.append(("第 13 页｜第四幕：阶层符号反转与三条自救路径", n12))

    # ==================================================================
    # Slide 14: Act 4 Core Prototype - E-Bike Substitution
    # ==================================================================
    s13 = prs.slides.add_slide(blank)
    set_slide_bg(s13, BG_PAPER)
    add_header(
        s13,
        "第四幕 · 高膳食纤维 AI 的核心原型",
        "高膳食纤维 AI 原型：替代汽车里程，保留单车踏板",
        "设计准则：压缩搜集信息与核验基础事实的成本，保留改变结论的核心判断做功",
        14,
    )

    add_panel(s13, 0.85, 2.28, 5.55, 2.35, BG_CASE, ACCENT_AMBER)
    add_textbox(s13, 1.15, 2.50, 4.9, 0.38, "原普通自行车用户 → 改骑电助力车", size=15.5, color=ACCENT_AMBER, bold=True)
    add_textbox(s13, 1.15, 3.00, 4.9, 0.65, "出行活动量变化  -200 MET·分钟/周", size=25, color=ACCENT_AMBER, bold=True)
    add_textbox(s13, 1.15, 3.75, 4.9, 0.7, "电力替代部分踏板发力（普通单车单程均值 4.8 公里，电助力车单程均值 9.4 公里；每周总活动量维持 4,463 对 4,085）", size=12.8, color=TEXT_MAIN)

    add_panel(s13, 6.93, 2.28, 5.55, 2.35, BG_CASE, ACCENT_TEAL)
    add_top_bar(s13, 6.93, 2.28, 5.55, ACCENT_TEAL)
    add_textbox(s13, 7.23, 2.50, 4.9, 0.38, "原私家车或公交用户 → 改骑电助力车", size=15.5, color=ACCENT_TEAL, bold=True)
    add_textbox(s13, 7.23, 3.00, 4.9, 0.65, "出行活动量变化  +550 ~ +800", size=25, color=ACCENT_TEAL, bold=True)
    add_textbox(s13, 7.23, 3.75, 4.9, 0.7, "电力降低爬坡与远途门槛，静止乘车里程转化为踩踏板的有氧运动", size=12.8, color=TEXT_MAIN)

    add_panel(s13, 0.85, 4.88, 11.63, 1.75, BG_CARD, ACCENT_BLUE)
    add_textbox(
        s13,
        1.15,
        5.08,
        11.0,
        1.38,
        "日常认知工作流的分工边界：\n"
        "• 电机接管区（替代乘车堵车）：跨库抓取公告财报、文档去重摘录、表格字段对齐、运行多参数敏感性底表（八小时杂活压缩至十分钟）；\n"
        "• 人类发力区（保留踏板做功）：界定核心统计分母、识别常规披露的反常缺失、裁决冲突信源的独立性、签字设定止损线。",
        size=14,
        color=TEXT_MAIN,
        line_spacing=1.36,
    )
    add_footer_source(s13, "资料来源：Castro et al. (2019, Transportation Research Interdisciplinary Perspectives, 欧盟 PASTA 七城万人调查)")
    n13 = (
        "核心原型（2.5 分钟）：欧盟 PASTA 七城万人电助力车调查揭示了省力工具的替代效应：替代传统自行车导致出行活动量减少 200 MET·分钟/周，替代私家车或公交带来 550 至 800 MET·分钟/周的增量。"
        "下方卡片界定认知分工线：AI 接管资料搜集与格式对齐，人类保留统计分母选择、信源独立性裁决与止损线设定。"
    )
    add_notes(s13, n13)
    speaker_log.append(("第 14 页｜高膳食纤维原型：电助力车调查与替代关系", n13))

    # ==================================================================
    # Slide 15: Act 4 Mechanisms (Before & During)
    # ==================================================================
    s14 = prs.slides.add_slide(blank)
    set_slide_bg(s14, BG_PAPER)
    add_header(
        s14,
        "第四幕 · 高膳食纤维交互机制（事前与事中）",
        "高膳食纤维交互机制（上）：前置预测底牌，锁定缺失分母",
        "任务时间轴嵌入轻量判断步骤，压缩核实结论真伪的操作成本",
        15,
    )

    mech_cards = [
        (
            "机制一｜前置阶段：记录个人预测，延后系统结论（防范后见之明偏见）",
            "前置步骤明确分母口径，记录预测区间（低于 20% / 20%–39% / 40%–60% / 高于 60%）与主观概率，陌生领域开放跳过选项，绩效规则奖励有据改判。",
            "实证线索：2,931 个学习中心、28,410 名学生上线“作答触发 AI 辅导”准实验（Kim 等，2026），月练习量增长 56%，首答正确率基线为 74%、上线阶段录得 3 个百分点增幅；引导学生讲解概念的 ChatTutor（丹麦高中实验）延迟复测均分 5.59，高于通用 ChatGPT 组的 4.47。",
            ACCENT_BLUE,
        ),
        (
            "机制二｜核查阶段：锁定缺失分母，压缩核验成本",
            "界面高亮原文核对页码、并列多套分母口径、标出报告的核心脆弱假设；同一份访谈的多处转述合并计入单一信源。",
            "案例与实验：二战瓦尔德分析返航轰炸机弹孔分布，指出统计分母缺失“引擎中弹坠毁的飞机”；Vasconcelos 等（2023，731 人迷宫实验）证实，降低人工核验成本的解释设计减少错误 AI 建议的采纳频次。",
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
        "前置与核查机制（2.5 分钟）：机制一设置前置记录环节，要求填写分母口径与预测概率，防范后见之明偏见；28,410 名学生准实验支持前置作答流程的可行性。"
        "机制二聚焦缺失分母提示与核验成本压缩，涵盖二战瓦尔德轰炸机弹孔分析与 731 人迷宫决策实验两项证据。"
    )
    add_notes(s14, n14)
    speaker_log.append(("第 15 页｜高纤维交互机制（前置留底牌 × 核查抓分母）", n14))

    # ==================================================================
    # Slide 16: Act 4 Post-hoc Reconciliation Case
    # ==================================================================
    s15 = prs.slides.add_slide(blank)
    set_slide_bg(s15, BG_PAPER)
    add_header(
        s15,
        "第四幕 · 高膳食纤维交互机制（事后对账实战）",
        "机制三：原初判断与客观现实的事后对账（报名与复访案例）",
        "缺乏事前目标与分母约定，AI 生成覆盖正反结果的自洽复盘；人类大脑存在编造超界解释的倾向",
        16,
    )

    tbl15_shape = s15.shapes.add_table(4, 4, Inches(0.85), Inches(2.20), Inches(11.63), Inches(1.85))
    tbl15 = tbl15_shape.table
    rows_s15 = [
        ["线下活动报名入口测试（构造演示案例）", "原方案：扫码装 App", "新方案：网页填手机号", "组间观察差值"],
        ["活动现场到场总人数（统一总分母）", "1,000 人", "1,000 人", "0"],
        ["现场完成报名人数（占全体到场者）", "400 人（40.0%）", "700 人（70.0%）", "+300 人（+30.0 个百分点）"],
        ["七日线上复访人数（占全体到场者）", "90 人（9.0%）", "92 人（9.2%）", "+2 人（+0.2 个百分点）"],
    ]
    for r_i, row in enumerate(rows_s15):
        for c_i, val in enumerate(row):
            tbl15.cell(r_i, c_i).text = val
    style_table(tbl15, [4.23, 2.4, 2.4, 2.6], font_pt=13)

    add_panel(s15, 0.85, 4.25, 5.60, 2.40, BG_CARD)
    add_textbox(s15, 1.12, 4.42, 5.05, 0.35, "第一层：区分分母口径，执行事前决策门槛", size=15.5, color=ACCENT_BLUE, bold=True)
    add_textbox(
        s15,
        1.12,
        4.82,
        5.05,
        1.7,
        "报名者分母口径呈现 22.5%（90÷400）与 13.1%（92÷700）两组数值；入口调整改变了报名人群构成，该比值缺乏“网页损害留存”的证明力。全体到场者分母口径为 9.0% 对 9.2%。"
        "假定立项协议约定“追加留存预算的门槛为每千人线上复访净增 20 人”，+2 人低于约定门槛：暂停扩量，核查跨端统计规则。",
        size=13,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )

    add_panel(s15, 6.78, 4.25, 5.70, 2.40, BG_CASE, ACCENT_RED)
    add_textbox(s15, 7.05, 4.42, 5.15, 0.35, "第二层：哪一格记录个体名单？（本书旧稿的自我订正）", size=15.5, color=ACCENT_RED, bold=True)
    add_textbox(
        s15,
        7.05,
        4.82,
        5.15,
        1.7,
        "本书旧稿包含一句超界推论：原有 90 名核心用户维持零流失，新增分母混入 300 名低意愿路人。定稿删去了该判断。"
        "原因在于汇总表缺乏个体名单，92 人存在“少装 App 流失 15 名老客 + 300 名新客回访 17 人”的可能。守住数据推导边界，构成核心判断力。",
        size=13,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )
    n15 = (
        "事后对账案例（3.5 分钟）：表格展示报名人数增加 300 人、七日线上复访增加 2 人的结果。"
        "左栏拆解报名者分母与全体到场者分母的含义差异，对照事前门槛触发暂停扩量决策；"
        "右栏展示本书定稿阶段的一处自我订正：汇总表缺乏个体名单，排除原有 90 名用户个体去向的推断空间。"
    )
    add_notes(s15, n15)
    speaker_log.append(("第 16 页｜事后对账案例：报名复访表与旧稿自我订正", n15))

    # ==================================================================
    # Slide 17: Act 4 Rhythm & Chess Rules
    # ==================================================================
    s16 = prs.slides.add_slide(blank)
    set_slide_bg(s16, BG_PAPER)
    add_header(
        s16,
        "第四幕 · 生理节律与制度计分牌",
        "生理节律支架与“深蓝”之后的竞赛规则",
        "工具档位顺应人的精力波动；组织计分牌化解“良药苦口、核查吃亏”的激励错位",
        17,
    )

    add_panel(s16, 0.85, 2.25, 5.55, 4.35, BG_CARD)
    add_textbox(s16, 1.12, 2.48, 5.0, 0.38, "动态支架：疲惫时段开放代办与休息档位", size=16, color=ACCENT_BLUE, bold=True)
    add_textbox(
        s16,
        1.12,
        2.96,
        5.0,
        3.45,
        "• 深夜情绪缓冲价值：承受数月焦虑的项目负责人获取 AI 框架梳理、恢复睡眠节律，该过程具备健康恢复价值；关键分水岭在于次日的一手客户信息采集行动。\n"
        "• 六档状态切换：初学阶段提供完整示范 → 熟练阶段抛出边缘反例 → 疲惫赶工阶段接管例行整理、标注高后果风险（保留手动开关；疲劳研究排查以色列假释法庭案揭示的案件排期混杂）。",
        size=13.2,
        color=TEXT_MAIN,
        line_spacing=1.30,
    )

    add_panel(s16, 6.72, 2.25, 5.76, 4.35, BG_CASE, ACCENT_TEAL)
    add_top_bar(s16, 6.72, 2.25, 5.76, ACCENT_TEAL)
    add_textbox(s16, 7.00, 2.48, 5.2, 0.38, "经典案例｜哈佛物理课错觉与国际象棋三段式规矩", size=16, color=ACCENT_TEAL, bold=True)
    add_textbox(
        s16,
        7.00,
        2.96,
        5.2,
        3.45,
        "• 商业悖论数据：哈佛物理课实验（149 人）动手解题组考分均值高于传统讲授组，自报“主观学习感”均值低于传统讲授组；18 所中学两年试验记录显示，错题场次学生呼叫 AI 导师的中位比例为 17%。\n"
        "• 1997 年“深蓝”获胜后职业棋手的用机规则：\n"
        "  1. 赛前准备：调用引擎穷举变例，暴露自身盲点；\n"
        "  2. 赛中对弈：切断外部辅助，承担胜负后果；\n"
        "  3. 赛后复盘：退回失误的第 23 步，关闭引擎提示，推导漏算的对手反击。",
        size=13.2,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )
    add_footer_source(s16, "资料来源：van de Pol (2010)；Danziger & Weinshall-Margel (2011)；Deslauriers (2019)；Buçinca (2021)；Oreopoulos & Low (2026)")
    n16 = (
        "节律与规则（2.5 分钟）：左栏阐明动态支架与人类生理节律的匹配关系：疲惫时段开放代办档位，排查疲劳与任务难度的排期混杂。"
        "右栏引用哈佛物理课动手解题实验与可汗学院两年试验说明商业推广阻力，借鉴职业国际象棋界赛前、赛中、赛后分离的用机规则。"
    )
    add_notes(s16, n16)
    speaker_log.append(("第 17 页｜生理节律支架与国际象棋三段式规矩", n16))

    # ==================================================================
    # Slide 18: Practical Takeaway Toolkit
    # ==================================================================
    s17 = prs.slides.add_slide(blank)
    set_slide_bg(s17, BG_PAPER)
    add_header(
        s17,
        "第四幕 · 落地实操工具",
        "实操工具：五时点判断记录卡与团队评审三本账",
        "适配现有立项会议与通用大模型环境的核查协议",
        18,
    )

    tbl17_shape = s17.shapes.add_table(6, 2, Inches(0.85), Inches(2.20), Inches(11.63), Inches(3.15))
    tbl17 = tbl17_shape.table
    rows_s17 = [
        ["日常判断记录卡（五个时点）", "第 16 页活动报名入口测试的示范填法"],
        ["1. 前置预测环节", "明确决策事项：网页入口留存预算的追加条件。确立全体到场 1,000 人作总分母；预测网页组七日线上复访净增人数达 20 人以上（主观概率 65%）"],
        ["2. 辅助核查环节", "核对 App 与网页识别跨端回访的统计规则差异；同一材料多处转述合并计入单一信源；暂停生成人群忠诚度归因"],
        ["3. 事前门槛约定", "复访差值低于 20 人触发留存扩量暂停；达标情形结合获客成本与分组质量拍板。现场报名便利性设立独立指标"],
        ["4. 客观结果回传", "报名人数 400 对 700，线上复访 90 对 92（差值 +2 人），低于约定门槛；缺乏个体路径切换的反事实数据"],
        ["5. 后续行动安排", "暂停复访扩量投入，核查跨端日志；后续轮次测试活动后提醒效果，固定统一报名入口、设置平行对照组"],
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
        "团队评审三本账：① 当下交付质量（独立标准匿名评审，剔除字数页数指标） × ② 无辅助独立能力（7 天与 30 天陌生问题迁移） × "
        "③ 双向判断校准（分列分子分母：“原判断正确、AI 错误场次的保留次数”与“原判断错误、AI 正确场次的采纳次数”）。",
        size=13.5,
        color=TEXT_MAIN,
        line_spacing=1.32,
    )
    n17 = (
        "实操工具（2 分钟）：本页提供两套落地工具。上方表格为个人重大决策的五时点记录卡；"
        "下方为团队评审的三维账本，第三维拆分两项独立指标的分子与分母：保留正确原判断的比率，以及采纳正确外部纠正的比率。"
    )
    add_notes(s17, n17)
    speaker_log.append(("第 18 页｜实操工具：五时点判断记录卡与团队评审三本账", n17))

    # ==================================================================
    # Slide 19: Reflexive Epilogue
    # ==================================================================
    s18 = prs.slides.add_slide(blank)
    set_slide_bg(s18, INK_DARK)
    add_header(
        s18,
        "尾声 · 反身性自省与收束追问",
        "尾声：手术刀指向本书自身，省下的一小时流向何处？",
        "逻辑自洽的宏大叙事（含本书“认知代谢框架”）面临沦为新精神糖浆的风险",
        19,
        dark=True,
    )

    add_panel(s18, 0.85, 2.30, 5.60, 3.35, INK_CARD, RGBColor(51, 65, 85))
    add_textbox(s18, 1.15, 2.55, 5.0, 0.4, "理论自身的实证边界（删去的“三十分钟”）", size=16.5, color=RGBColor(147, 197, 253), bold=True)
    add_textbox(
        s18,
        1.15,
        3.05,
        5.0,
        2.4,
        "• 本书旧稿记述达尔文遇到反面事实遵循“三十分钟内记录备忘”的规则；核对 1958 年版《达尔文自传》第 123 页，英文原文为 without fail and at once（无遗漏、零延迟），“三十分钟”系旧稿增添的修饰。\n"
        "• 短期少练与单次冲突迎合具备实验支撑，跨月跨情境的慢性“反证抵抗”有待纵向检验（本书附录二设定了作者下调该假说的统计条件）。",
        size=13.2,
        color=TEXT_LIGHT,
        line_spacing=1.32,
    )

    add_panel(s18, 6.83, 2.30, 5.65, 3.35, INK_CARD, ACCENT_BLUE)
    add_top_bar(s18, 6.83, 2.30, 5.65, RGBColor(96, 165, 250))
    add_textbox(s18, 7.13, 2.55, 5.05, 0.4, "望远镜面前的两条能力轨迹", size=16.5, color=TEXT_LIGHT, bold=True)
    add_textbox(
        s18,
        7.13,
        3.05,
        5.05,
        2.4,
        "1609 年见证伽利略举起折射望远镜；外部镜片拓展了天文观测疆域，发现了木星卫星。\n\n"
        "两位采用高强度 AI 协作、交付同等文档的工作者，五年周期的能力分野取决于两项日常抉择：\n"
        "1. AI 节省的一小时思考与劳作时间，流向了何种活动？\n"
        "2. 经历三年人机共事，使用者塑造成了何种判断者？",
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
        "节省的一小时包含两项去向：抽出数分钟核对一页原始出处，留出剩余时间陪伴家人、拜访客户、外出散步。",
        size=15.5,
        color=RGBColor(147, 197, 253),
    )
    add_footer_source(s18, "开源书稿、研究设想与 55 组核查章注：github.com/rijay/cognitive-insulin-resistance", dark=True)
    n18 = (
        "收尾说明（2 分钟）：尾声检视本书理论自身的实证边界，分享核对《达尔文自传》第 123 页删去“三十分钟”的修订记录，区分具备短期实验支撑的效应与有待长期纵向检验的假说。"
        "结尾落脚于两项日常追问：节省的一小时流向何处，三年人机共事塑造出何种判断者。"
    )
    add_notes(s18, n18)
    speaker_log.append(("第 19 页｜尾声：反身性边界与省下的一小时", n18))

    pptx_path = SLIDES_DIR / "答案之后_分享演示.pptx"
    prs.save(str(pptx_path))
    return pptx_path, speaker_log


def write_speaker_guide(speaker_log: list[tuple[str, str]]) -> pathlib.Path:
    guide_path = SLIDES_DIR / "SPEAKER_GUIDE.md"
    lines = [
        "# 《答案之后》理论与经典案例分享讲稿（四幕演绎 · 19 页零状语版）",
        "",
        "- **演示文件**：[`答案之后_分享演示.pptx`](./答案之后_分享演示.pptx) ｜ 网页全屏演示：[`slides/index.html`](./index.html)",
        "- **整体演绎逻辑**：",
        "  1. **第一幕（第 1–5 页）底层理论**：生理胰岛素抵抗与隐蔽代偿（瑙鲁与皮马人调查）→ 热量充裕至答案充裕的第二次前提颠倒（伦敦出租车司机与 GPS 随访）→ 区分少练、代偿、说服与认知抵抗；",
        "  2. **第二幕（第 6 页）商业供给**：极乐点工程与注意力耗竭（《甜与权力》曼彻斯特甜红茶 + GPT-4o 迎合回撤）；",
        "  3. **第三幕（第 7–12 页）五大症候**：推导交付膨胀、流畅解释抑制追问、合理化削弱反证更新、开坑过载、群体趋同与学徒断层，回应计算尺反驳；",
        "  4. **第四幕（第 13–19 页）破局机制**：阶层反转与三条路径、电助力车替代关系、前置预测/核查分母/事后对账、国际象棋三段式规矩与反身性收尾。",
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
