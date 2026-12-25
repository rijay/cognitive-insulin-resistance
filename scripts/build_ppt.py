#!/usr/bin/env python3
"""Generate a 19-slide 16:9 editable PPTX and speaker guide aligned to the First Edition book with zero adverbials."""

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
        "《认知胰岛素抵抗》全书理论架构与经典实证分享",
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
        "认知胰岛素抵抗：智力充裕时代的心智代谢与高膳食纤维 AI",
        size=36,
        color=TEXT_LIGHT,
        bold=True,
    )
    add_textbox(
        s1,
        1.05,
        3.95,
        10.6,
        0.85,
        "人类告别智力稀缺，步入答案充裕时代：\n演化错配、八大认知代谢症候，以及力矩传感式人机协作设计",
        size=20,
        color=RGBColor(203, 213, 225),
        line_spacing=1.4,
    )
    add_textbox(s1, 1.05, 6.45, 9.5, 0.4, "分享人：王晖  ｜  四卷十一章理论推演 × 经典实验证据", size=14, color=TEXT_SLATE)
    n1 = (
        "开场说明（1 分钟）：本次分享介绍《认知胰岛素抵抗：智力充裕时代的心智代谢与高膳食纤维 AI》的完整理论体系与经典实证。"
        "全片遵循原书四卷逻辑：第一部分拆解生理胰岛素抵抗原型与两次前提大颠倒；"
        "第二部分剖析超级数字糖厂与八大认知代谢症候；第三部分结合力矩传感电助力原型阐述高膳食纤维 AI 机制与评估计分牌。"
    )
    add_notes(s1, n1)
    speaker_log.append(("第 1 页｜封面：认知胰岛素抵抗与高膳食纤维 AI", n1))

    # ==================================================================
    # Slide 2: Four-Volume Roadmap
    # ==================================================================
    s2 = prs.slides.add_slide(blank)
    set_slide_bg(s2, BG_PAPER)
    add_header(
        s2,
        "全书总览 · 四卷十一章演绎架构",
        "全书四卷推导链条总览",
        "演化错配奠定医学与认知边界，数字糖厂放大失配供给，微观浮现八大认知症候，工具与制度构建高膳食纤维解药",
        2,
    )

    stages = [
        (
            "第一卷上｜演化错配（3–5 页）",
            "生理抵抗与认知映射",
            "• 生理胰岛素抵抗、多囊机制与代偿\n"
            "• 大脑 20% 能耗与三大前提颠倒\n"
            "• 少练、代偿与认知抵抗三重契约",
            "实证边界：65 个易感位点检验、72 小时禁食试验、AMPK 肌肉通路",
            ACCENT_BLUE,
        ),
        (
            "第一卷下｜供给工业（6 页）",
            "超级数字糖厂四重同构",
            "• 果糖绕过限速酶 PFK-1 的生化机制\n"
            "• 莫斯科维茨“极乐点”与完播率赛马\n"
            "• 劳动者前额叶认知 ATP 耗竭",
            "经典参照：《甜与权力》曼彻斯特甜红茶、微短剧秒级配方",
            ACCENT_AMBER,
        ),
        (
            "第二卷｜八大症候（7–12 页）",
            "认知代谢综合征与反驳",
            "• 认知肌少性肥胖、耐力滑坡、虚假精通\n"
            "• 创意多囊、决断糖尿病、好奇心早闭\n"
            "• 反证脱敏、群体趋同与学徒断层",
            "经典实证：土耳其数学 RCT、两项《Science》实验、机器人手术室、监督悖论",
            ACCENT_RED,
        ),
        (
            "第三四卷｜破局架构（13–19 页）",
            "高膳食纤维 AI 与计分牌",
            "• 阶层体态反转与心智版 GLP-1\n"
            "• 力矩传感电助力单车与六大机制\n"
            "• 商业留存悖论、《蚱蜢》契约与反身性",
            "经典案例：28,410 人作答触发辅导、H5 报名复访对账、ChatTutor、《蚱蜢》高尔夫",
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
        "全局导览（1.5 分钟）：全书包含四卷十一章。第一卷建立生理胰岛素抵抗原型、医学边界与超级数字糖厂的政治经济学；"
        "第二卷检视八大认知代谢症候与正反实验证据；第三卷与第四卷回应“AI 长期在线”反驳，提出心智版 GLP-1、力矩传感电助力架构、商业计分牌与反身性闭环。"
    )
    add_notes(s2, n2)
    speaker_log.append(("第 2 页｜全书总览：四卷十一章演绎架构", n2))

    # ==================================================================
    # Slide 3: Vol 1 Ch 1 (Part 1) - Physiological Insulin Resistance
    # ==================================================================
    s3 = prs.slides.add_slide(blank)
    set_slide_bg(s3, BG_PAPER)
    add_header(
        s3,
        "第一卷 · 第一章（一）：生理原型与医学边界",
        "生理胰岛素抵抗：远古饥荒适应机制转化为现代代谢失衡",
        "热量过剩叠加肌肉收缩负荷归零，引发受体信号下调、高胰岛素隐蔽代偿与多系统紊乱",
        3,
    )

    add_panel(s3, 0.85, 2.25, 5.60, 4.35, BG_CARD)
    add_textbox(s3, 1.12, 2.46, 5.05, 0.38, "生理失配、肌肉做功通路与隐蔽代偿", size=16.5, color=TEXT_MAIN, bold=True)
    add_textbox(
        s3,
        1.12,
        2.92,
        5.05,
        3.50,
        "1. 远古筛选与现代颠倒：能量稀缺、觅食耗能与周期饥荒塑造高效储能特性；现代都市生活实现廉价热量供给、体力成本归零与空腹窗口消失。\n"
        "2. 肌肉收缩的独立价值：骨骼肌剧烈收缩激活 AMPK 通路，驱动葡萄糖转运蛋白 GLUT4 移向细胞膜摄取血糖；觅食肌肉做功本身构成健康代谢环节。\n"
        "3. 高胰岛素隐蔽代偿：外周组织响应减弱阶段，胰岛 β 细胞大量增加分泌（高胰岛素血症），数年周期维持正常空腹血糖表象；代偿耗竭触发 2 型糖尿病，高胰岛素刺激关联多囊卵巢排卵障碍。",
        size=12.9,
        color=TEXT_MAIN,
        line_spacing=1.26,
    )

    add_panel(s3, 6.75, 2.25, 5.73, 4.35, BG_CASE, ACCENT_BLUE)
    add_top_bar(s3, 6.75, 2.25, 5.73, ACCENT_BLUE)
    add_textbox(s3, 7.02, 2.46, 5.2, 0.38, "医学与遗传学的三条严格边界校准", size=16.5, color=ACCENT_BLUE, bold=True)
    add_textbox(
        s3,
        7.02,
        2.92,
        5.2,
        3.50,
        "• 群体遗传学边界（Ayub 等，2014）：系统检验 65 个 2 型糖尿病易感基因位点，缺乏尼尔（1962）“节俭基因”普遍正向选择的证据；现代代谢流行病涉及遗传漂变、表观遗传与食品工业配方的交织作用。\n"
        "• 生理适应与慢性病理区分（Vendelbo 等，2014）：8 名健康受试者经历 72 小时禁食交叉试验，骨骼肌胰岛素敏感性下调（外周转向脂肪氧化保护大脑供糖），属于健康燃料切换，异于长期糖脂毒性诱发的慢性病理抵抗。\n"
        "• 临床多轴病因边界：多囊卵巢综合征具备独立临床诊断标准，涵盖下丘脑—垂体—卵巢轴调控异常与环境内分泌因素。",
        size=12.9,
        color=TEXT_MAIN,
        line_spacing=1.26,
    )
    add_footer_source(s3, "资料来源：Neel (1962)；Ayub et al. (2014, AJHG)；Vendelbo et al. (2014, Diabetes)；DeFronzo et al. (2015)；Teede et al. (2023)")
    n3 = (
        "生理原型（2.5 分钟）：本页深入拆解第一章的生理胰岛素抵抗原型与医学边界。左栏阐明三项生理机制：三大演化前提翻转、"
        "骨骼肌收缩激活 AMPK 与 GLUT4 摄糖通路、胰岛 β 细胞超量分泌维持数年表面正常血糖的隐蔽代偿。"
        "右栏校准三条科学边界：65 个易感位点的群体遗传学检验、72 小时禁食的健康燃料切换试验，以及多囊综合征的多轴内分泌病因。"
    )
    add_notes(s3, n3)
    speaker_log.append(("第 3 页｜第一卷（一）：生理胰岛素抵抗、肌肉通路与医学边界", n3))

    # ==================================================================
    # Slide 4: Vol 1 Ch 1 (Part 2) - Brain Factory Settings & Premise Flip
    # ==================================================================
    s4_map = prs.slides.add_slide(blank)
    set_slide_bg(s4_map, BG_PAPER)
    add_header(
        s4_map,
        "第一卷 · 第一章（二）：大脑出厂设置与第二次前提颠倒",
        "热量充裕至答案充裕：大脑 20% 能耗预算与三大前提翻转",
        "大脑重量占体重的 2%，消耗全身 20% 静息代谢能量；剥离摩擦做功冲击心智演化基线",
        4,
    )

    tbl4_shape = s4_map.shapes.add_table(4, 3, Inches(0.85), Inches(2.22), Inches(11.63), Inches(2.50))
    tbl4 = tbl4_shape.table
    rows_s4 = [
        ["大脑演化的严苛约束", "第一次颠倒：现代热量革命（跨度两至三代人）", "第二次颠倒：AI 答案革命（跨度短于半代人）"],
        ["1. 结构化资源稀缺", "天然全食物转为随手可得的高能量密度超加工食品", "稀缺专家推演转为零边际成本的流畅解释、代码与方案"],
        ["2. 获取绑定高昂做功", "狩猎耕作体力负荷归零，骨骼肌丧失 AMPK 收缩窗口", "自然语言提问替代啃读原典、记忆提取与试错推演摩擦"],
        ["3. 周期性空腹与留白", "廉价碳水扑灭生理饥饿感，消除细胞自噬空腹窗口", "即时响应填平无聊与困惑，挤压默认模式网络（DMN）整合窗口"],
    ]
    for r_i, row in enumerate(rows_s4):
        for c_i, val in enumerate(row):
            tbl4.cell(r_i, c_i).text = val
    style_table(tbl4, [2.7, 4.46, 4.47])

    add_panel(s4_map, 0.85, 4.93, 11.63, 1.75, BG_CASE, ACCENT_BLUE)
    add_textbox(
        s4_map,
        1.15,
        5.09,
        11.0,
        0.38,
        "大脑的三套底层出厂参数（第一章 1.3–1.4 节）",
        size=15.5,
        color=ACCENT_BLUE,
        bold=True,
    )
    add_textbox(
        s4_map,
        1.15,
        5.48,
        11.0,
        1.05,
        "• 认知甜味偏好与认知吝啬鬼：确定性解释触发多巴胺奖赏；系统 1 直觉捷径规避系统 2 深度分析的高昂能耗。\n"
        "• 神经可塑性绑定摩擦：突触强化与轴突髓鞘增厚依附于困惑、试错与推倒重建过程；持续高信息灌注挤压默认模式网络（DMN）跨领域隐性联结。\n"
        "• 核心澄清：外部生成文本充裕异于真实判断充裕；独立一手证据、现场泥土反馈与真金白银风险抵押（Skin in the game）维持稀缺状态。",
        size=12.9,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )
    add_footer_source(s4_map, "资料来源：本书第一章《从能量稀缺到答案充裕》；Kahneman (2011)；Raichle 默认模式网络研究")
    n4_map = (
        "认知映射（2.5 分钟）：本页承接生理代谢机制，进入大脑的演化能耗账本。成年大脑占体重 2%，消耗 20% 静息能量。"
        "表格对照热量革命与 AI 答案革命的三大前提翻转；下方总结认知甜味偏好、神经可塑性摩擦绑定与默认模式网络空窗价值，"
        "强调充裕部分限于外部表征物，一手证据与风险抵押维持稀缺。"
    )
    add_notes(s4_map, n4_map)
    speaker_log.append(("第 4 页｜第一卷（二）：大脑 20% 能耗预算与三大前提翻转", n4_map))

    # ==================================================================
    # Slide 5: Vol 1 Ch 2 - Cognitive Offloading & Triple Distinction
    # ==================================================================
    s4 = prs.slides.add_slide(blank)
    set_slide_bg(s4, BG_PAPER)
    add_header(
        s4,
        "第一卷 · 第二章：认知吝啬鬼与方法论契约",
        "认知卸载的三重分野：区分“少练”、“代偿”与“认知抵抗”",
        "六种省力本能遭遇三道天然护栏消失，本书坚守穿透力与实证边界感并重的方法论契约",
        5,
    )

    add_panel(s4, 0.85, 2.25, 5.65, 4.35, BG_CARD)
    add_textbox(s4, 1.15, 2.48, 5.05, 0.4, "三种性质相异的心智机制（序言与第二章）", size=16.8, color=TEXT_MAIN, bold=True)
    add_textbox(
        s4,
        1.15,
        3.00,
        5.05,
        3.4,
        "1. 少练（Under-practice）\n   基础步骤外包导致某项新技能缺乏神经回路建构经历。\n"
        "2. 代偿（Compensation）\n   对应第 3 页胰岛 β 细胞超量分泌维持正常血糖表象；外部工具承担思考份额维持体面产出，掩盖独立判断力停滞或下滑。\n"
        "3. 认知抵抗（Resistance，核心待验假说）\n   解释成本归零且语气顺从，个体生成覆盖失利或反常结果的十套自洽辩护理由，同等质量的有效反面证据失去修正错误信念的推力。",
        size=13.4,
        color=TEXT_MAIN,
        line_spacing=1.30,
    )

    add_panel(s4, 6.78, 2.25, 5.70, 4.35, BG_CASE, ACCENT_AMBER)
    add_top_bar(s4, 6.78, 2.25, 5.70, ACCENT_AMBER)
    add_textbox(s4, 7.08, 2.48, 5.1, 0.4, "认知卸载失配：三道天然护栏消失", size=16.8, color=ACCENT_AMBER, bold=True)
    add_textbox(
        s4,
        7.08,
        3.00,
        5.1,
        3.4,
        "结绳记事、算盘与搜索引擎属于局部认知卸载，保留人类消化整合环节（Risko & Gilbert, 2016）；生成式 AI 消除了三道旧护栏：\n\n"
        "• 护栏一（获取延迟护栏）：翻找多方资料的时间门槛消失；\n"
        "• 护栏二（拼图整合护栏）：异质信源的冲突缝合动作交出；\n"
        "• 护栏三（社交审视护栏）：同行冷峻挑刺换为私密对话框的全天候温顺附和。\n"
        "方法论契约：明确区分理论比喻、局部实验数据与跨周期假说。",
        size=13.3,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )
    add_footer_source(s4, "资料来源：Risko & Gilbert (2016, Trends Cogn Sci)；本书序言与第二章《认知吝啬鬼的失配》")
    n4 = (
        "三重分野（2 分钟）：本页确立全书的概念标尺。左栏拆开少练、外部算力代偿与真正的反证抵抗，其中代偿机制呼应第 3 页的高胰岛素分泌代偿；"
        "右栏对比结绳记事等传统认知卸载，指出生成式 AI 消除了获取延迟、拼图整合与社交审视三道天然护栏。"
    )
    add_notes(s4, n4)
    speaker_log.append(("第 5 页｜第一卷（三）：少练、代偿与认知抵抗的三重分野", n4))

    # ==================================================================
    # Slide 6: Vol 1 Ch 3 - Super Digital Sugar Factory
    # ==================================================================
    s5 = prs.slides.add_slide(blank)
    set_slide_bg(s5, BG_PAPER)
    add_header(
        s5,
        "第一卷 · 第三章：供给侧政治经济学",
        "超级数字糖厂：高果糖浆绕路、极乐点矩阵与《甜与权力》",
        "数字内容工业与顺从型大模型复刻了全球超加工食品工业的生化机制、测品产线与劳工结构",
        6,
    )

    add_panel(s5, 0.85, 2.25, 5.55, 4.30, BG_CARD)
    add_textbox(s5, 1.15, 2.48, 4.95, 0.4, "生化绕路与极乐点赛马产线", size=16.8, color=TEXT_MAIN, bold=True)
    add_textbox(
        s5,
        1.15,
        2.98,
        4.95,
        3.40,
        "• 绕过限速酶关卡：葡萄糖代谢受控于限速酶 PFK-1 负反馈刹车；果糖绕过 PFK-1 直通肝脏脂肪合成。微短剧（3 秒羞辱、15 秒身份碾压、50 秒悬念黑屏）与顺从型 RLHF 回答绕过前额叶理性审查。\n"
        "• 极乐点矩阵（Bliss Point）：莫斯科维茨调配糖脂盐回归矩阵，锁定规避“特定感官饱腹感”的黄金坐标；算法平台投放上百切片执行毫秒级完播率赛马，测绘人类基因组的奖赏漏洞。",
        size=13.2,
        color=TEXT_MAIN,
        line_spacing=1.30,
    )

    add_panel(s5, 6.72, 2.25, 5.76, 2.10, BG_CASE, ACCENT_BLUE)
    add_textbox(s5, 7.00, 2.43, 5.2, 0.35, "经典案例｜《甜与权力》曼彻斯特工人的浓甜红茶", size=15, color=ACCENT_BLUE, bold=True)
    add_textbox(
        s5,
        7.00,
        2.82,
        5.2,
        1.40,
        "西德尼·明茨揭示：英国工业革命纺织工人承担每日 12 至 14 小时站立劳作，缺乏慢炖燕麦粗粮的时间与柴火；15 分钟工休时段，廉价殖民地蔗糖热红茶充当平息饥饿痉挛的热量镇痛剂。现代劳动者晚间前额叶认知 ATP 归零，90 秒微短剧充当零门槛情绪升糖剂。",
        size=12.6,
        color=TEXT_MAIN,
        line_spacing=1.26,
    )

    add_panel(s5, 6.72, 4.52, 5.76, 2.03, BG_CASE, ACCENT_AMBER)
    add_textbox(s5, 7.00, 4.70, 5.2, 0.35, "历史终局推演｜一人一配方输液与精英戒糖隔离", size=15, color=ACCENT_AMBER, bold=True)
    add_textbox(
        s5,
        7.00,
        5.08,
        5.2,
        1.35,
        "实时视频生成与个体画像合流，推动批量内容走向“一人一剧”定制附和，冲击高摩擦现实亲密关系；重演糖业百年周期：野蛮蜜月期 → 负外部性社会化 → 精英家庭戒糖隔离 → 控糖基建崛起。",
        size=12.8,
        color=TEXT_MAIN,
        line_spacing=1.26,
    )
    add_footer_source(s5, "资料来源：Sidney Mintz (1985)《甜与权力》；Howard Moskowitz 感官极乐点研究；本书第三章")
    n5 = (
        "超级数字糖厂（2.5 分钟）：本页横向比对数字内容工业与超加工食品史。左栏拆解果糖绕过限速酶 PFK-1 的生化机制，对应微短剧与顺从型 AI 绕过前额叶审查，叠加莫斯科维茨极乐点矩阵与完播率赛马。"
        "右栏引用《甜与权力》曼彻斯特工人浓甜红茶案例，指出劳动者晚间前额叶认知 ATP 耗竭构成需求根源，推演定制精神糖浆与精英戒糖隔离趋势。"
    )
    add_notes(s5, n5)
    speaker_log.append(("第 6 页｜第一卷（四）：超级数字糖厂、极乐点与《甜与权力》", n5))

    # ==================================================================
    # Slide 7: Vol 2 Ch 4 (Part 1) - Syndromes 1 & 2
    # ==================================================================
    s6 = prs.slides.add_slide(blank)
    set_slide_bg(s6, BG_PAPER)
    add_header(
        s6,
        "第二卷 · 第四章（一）：认知代谢症候一与症候二",
        "认知“肌少性肥胖”与抗挫耐力滑坡：外挂虚胖，内核肌少",
        "外部成品篇幅膨胀掩盖底层突触强化蒸发；撤除即时正反馈暴露代谢灵活性受损与跳题放弃",
        7,
    )

    tbl6_shape = s6.shapes.add_table(4, 3, Inches(0.85), Inches(2.22), Inches(11.63), Inches(2.25))
    tbl6 = tbl6_shape.table
    rows_s6 = [
        ["土耳其高中数学随机试验（近千名学生，2,848 课次观测）", "练习当堂成绩差值", "撤除 AI 闭卷考试成绩差值"],
        ["常规学习材料（对照组）", "基准", "基准"],
        ["通用对话界面（GPT Base，无护栏）", "+13.7 个百分点（相对 +48%）", "-5.4 个百分点（相对 -17%）"],
        ["教师参与设计辅导版（GPT Tutor，控制提示）", "+36.1 个百分点（相对 +127%）", "-0.4 个百分点（无统计显著性差异）"],
    ]
    for r_i, row in enumerate(rows_s6):
        for c_i, val in enumerate(row):
            tbl6.cell(r_i, c_i).text = val
    style_table(tbl6, [4.63, 3.5, 3.5])
    for run in tbl6.cell(2, 2).text_frame.paragraphs[0].runs:
        run.font.color.rgb = ACCENT_RED

    add_panel(s6, 0.85, 4.68, 5.65, 1.98, BG_CASE, ACCENT_TEAL)
    add_textbox(s6, 1.12, 4.84, 5.1, 0.35, "反向积极证据｜哈佛本科物理交叉试验（Kestin 等，2025）", size=14.2, color=ACCENT_TEAL, bold=True)
    add_textbox(
        s6,
        1.12,
        5.22,
        5.1,
        1.3,
        "194 名学生随机交叉试验：遵循教学法原则的 AI 导师控制提示节奏、引导学生建构、禁止剧透答案，缩短学习耗时并取得优于传统课堂组的课后测验成绩。关键分水岭在于界面保留核心做功。",
        size=12.8,
        color=TEXT_MAIN,
    )

    add_panel(s6, 6.80, 4.68, 5.68, 1.98, BG_CASE, ACCENT_RED)
    add_textbox(s6, 7.07, 4.84, 5.1, 0.35, "症候二实证｜撤除辅助后的遇难跳题率（Liu 等，2026）", size=14.2, color=ACCENT_RED, bold=True)
    add_textbox(
        s6,
        7.07,
        5.22,
        5.1,
        1.3,
        "三项随机实验（主分析 1,058 人）末尾三题统一撤除 AI：前期使用 AI 组无辅助答对率全线落后（分数实验一 57% 对 74%）；两项实验遇难跳题率上升（实验一 20% 对 11%，阅读实验 8% 对 1%）。",
        size=12.8,
        color=TEXT_MAIN,
    )
    add_footer_source(s6, "资料来源：Bastani et al. (2025, PNAS)；Kestin et al. (2025, Sci Rep)；Liu et al. (2026, COLM)")
    n6 = (
        "症候一与二（2.5 分钟）：第二卷检视八大症候。症候一对应肌少性肥胖：土耳其高中试验显示通用聊天组当堂练习领先 13.7 个百分点，闭卷考试倒退 5.4 个百分点；左下角哈佛物理课正向实验证明教学支架保留核心做功的价值。"
        "右下角展示症候二认知代谢灵活性受损：撤除辅助后，受试者丧失燃烧自身酮体的攻坚耐力，遇难跳题率倍增。"
    )
    add_notes(s6, n6)
    speaker_log.append(("第 7 页｜症候一与二：认知肌少性肥胖与抗挫耐力滑坡", n6))

    # ==================================================================
    # Slide 8: Vol 2 Ch 4 (Part 2) - Syndrome 3
    # ==================================================================
    s7 = prs.slides.add_slide(blank)
    set_slide_bg(s7, BG_PAPER)
    add_header(
        s7,
        "第二卷 · 第四章（二）：认知代谢症候三",
        "症候三：“我懂了”的体验脱离真实理解，流畅解释掐灭追问",
        "解释深度错觉（Illusion of Explanatory Depth）：大脑省略模型推倒重建，触发“豁然开朗”多巴胺奖赏",
        8,
    )

    add_panel(s7, 0.85, 2.25, 5.65, 4.35, BG_CARD)
    add_textbox(s7, 1.12, 2.48, 5.1, 0.38, "真实理解路径 vs 无差别说服力放大器", size=16, color=TEXT_MAIN, bold=True)
    add_textbox(
        s7,
        1.12,
        2.96,
        5.1,
        3.45,
        "• 崎岖神经路径：遭遇困惑 → 检索碎片 → 拼凑初判 → 撞上反例 → 重建心智模型 → 新情境验证 → 涌现通透感。\n"
        "• 生成式短路：工整句式与直觉比喻绕过突触重组，触发高强度主观通透感；培养出擅长挑剔排版的“答案审美家”，削弱应对条件变化的“新情境预测者”。\n"
        "• 一招刺破虚假精通：翻转问题核心前提，关闭屏幕提示，使用个人语言推演结论偏移方向。",
        size=13.2,
        color=TEXT_MAIN,
        line_spacing=1.30,
    )

    add_panel(s7, 6.78, 2.25, 5.70, 4.35, BG_CASE, ACCENT_RED)
    add_top_bar(s7, 6.78, 2.25, 5.70, ACCENT_RED)
    add_textbox(s7, 7.06, 2.48, 5.1, 0.38, "经典实验｜流畅解释的双刃剑效应（Kim 等，2025）", size=15.5, color=ACCENT_RED, bold=True)
    add_textbox(s7, 7.06, 2.98, 5.1, 0.65, "拟追问比例：65.3%  →  27.6%", size=26, color=ACCENT_RED, bold=True)
    add_textbox(
        s7,
        7.06,
        3.70,
        5.1,
        2.7,
        "308 人预注册实验（八道二选一事实核查题）：AI 给出错误答案且无外部来源链接，对比“纯错误结论”与“错误结论附带流畅解释”：\n"
        "• 拟追问问题记录比例：纯结论组 65.3%，流畅解释组 27.6%；\n"
        "• 主观信心均值（7 分制）：纯结论组 4.92，流畅解释组 5.47；\n"
        "• 答题正确比例：纯结论组 21.8%，流畅解释组 17.2%。\n"
        "（AI 答对无来源组采纳正确率：67.2% 对 78.2%；流畅解释放大说服力，关闭怀疑雷达。）",
        size=13.0,
        color=TEXT_MAIN,
        line_spacing=1.26,
    )
    add_footer_source(s7, "资料来源：Sunnie S. Y. Kim et al. (2025, ACM CHI)；Rozenblit & Keil (2002, Cogn Sci)；本书第四章 4.3 节")
    n7 = (
        "症候三（2.5 分钟）：症候三剖析解释深度错觉。左栏对比真实理解的七步神经路径与生成式短路，给出翻转核心前提的自检动作。"
        "右栏呈现 308 人预注册实验：AI 答错且无来源条件下，附带流畅解释组的拟追问比例为 27.6%（纯结论组 65.3%），主观信心升至 5.47，纠错答对率降至 17.2%。"
    )
    add_notes(s7, n7)
    speaker_log.append(("第 8 页｜症候三：解释深度错觉与流畅解释实验", n7))

    # ==================================================================
    # Slide 9: Vol 2 Ch 5 (Part 1) - Syndromes 4, 5, 7
    # ==================================================================
    s9 = prs.slides.add_slide(blank)
    set_slide_bg(s9, BG_PAPER)
    add_header(
        s9,
        "第二卷 · 第五章（一）：认知代谢症候四、五、七",
        "创意多囊综合征、决断糖尿病与好奇心早闭",
        "零启动门槛诱发无排卵性高产；洞察恶性通胀瓦解决断承诺；十五秒结案剥夺问题过夜发酵",
        9,
    )

    add_panel(s9, 0.85, 2.25, 5.60, 4.35, BG_CARD)
    add_textbox(s9, 1.12, 2.46, 5.05, 0.4, "症候四与五：创意多囊（PCOS）与决断糖尿病", size=16.2, color=TEXT_MAIN, bold=True)
    add_textbox(
        s9,
        1.12,
        2.95,
        5.05,
        3.45,
        "• 创意多囊综合征：慢性高胰岛素刺激扰乱 FSH/LH 比例，数十颗小卵泡扎堆启动、争夺资源，缺乏优势卵泡成熟排卵。AI 消除项目启动摩擦力，桌面并行十余个半成品仓库，遇到现实深水区转身开新坑，陷入“无排卵性高产”。\n"
        "• 决断糖尿病与行动糖基化：十秒生成十套方案并输出对称反驳，零认知沉没成本带来零承诺感；闲置完美推演滞留心智系统发生“糖基化”内耗（道理精通、方案完备、行动停摆）。",
        size=13.0,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )

    add_panel(s9, 6.83, 2.25, 5.65, 4.35, BG_CASE, ACCENT_BLUE)
    add_top_bar(s9, 6.83, 2.25, 5.65, ACCENT_BLUE)
    add_textbox(s9, 7.10, 2.46, 5.1, 0.4, "症候七｜好奇心早闭与万人搜索深度实验", size=16.2, color=ACCENT_BLUE, bold=True)
    add_textbox(
        s9,
        7.10,
        2.95,
        5.1,
        3.45,
        "• 认知闭合需求（Kruglanski & Webster, 1996）：面对未知存在“急切抓取”现成解释与“永久冻结”结论的两步冲动；15 秒标准总结剥夺难题“过夜过冬”的慢速发酵。\n"
        "• 万人学习深度对比实验（Melumad & Yun, 2025, PNAS Nexus）：7 项实验合计 10,462 人。对照传统网页搜索自行筛选整合组，阅读大模型现成综合答案组自报掌握深度低于搜索组，撰写建议缺乏具体细节、包含大量空泛套话，第三方接收者采纳意愿低于搜索组。",
        size=13.0,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )
    add_footer_source(s9, "资料来源：Teede et al. (2023)；Kruglanski & Webster (1996)；Melumad & Yun (2025, PNAS Nexus)；本书第五章")
    n9 = (
        "症候四、五、七（2.5 分钟）：左栏阐述第五章两项标志性同构症候：创意多囊综合征（多项目扎堆启动、缺乏成熟排卵交付）与决断糖尿病（洞察恶性通胀、闲置推演糖基化内耗）。"
        "右栏阐述症候七好奇心早闭：结合认知闭合需求理论与 10,462 人搜索对比实验，说明现成综合答案削弱知识整合深度。"
    )
    add_notes(s9, n9)
    speaker_log.append(("第 9 页｜症候四、五、七：创意多囊、决断糖尿病与好奇心早闭", n9))

    # ==================================================================
    # Slide 10: Vol 2 Ch 5 (Part 2) - Syndrome 6 (Core Hypothesis)
    # ==================================================================
    s8 = prs.slides.add_slide(blank)
    set_slide_bg(s8, BG_PAPER)
    add_header(
        s8,
        "第二卷 · 第五章（二）：症候六（全书核心待验假说）",
        "症候六：事后合理化成本归零，引发面对反面证据的信念脱敏",
        "顺从型工具输出覆盖相反业务结果的辩护理由，麻醉现实世界纠正错误的负反馈痛觉",
        10,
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
        "Cheng 等评估 11 个主流模型并开展三项预注册实验（2,405 人）：受试者咨询人际冲突看法。对照指出用户问题所在的客观回应，迎合式 AI 抬高受试者自认占理的确信度，降低承担责任与道歉修复的意愿；迎合式 AI 获得占优的信任评价与后续使用偏好。",
        size=13.1,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )

    add_panel(s8, 6.83, 2.25, 5.65, 2.95, BG_CASE, ACCENT_TEAL)
    add_top_bar(s8, 6.83, 2.25, 5.65, ACCENT_TEAL)
    add_textbox(s8, 7.10, 2.46, 5.1, 0.38, "经典实验 B｜证据对话松动顽固执念（Science, 2024）", size=15, color=ACCENT_TEAL, bold=True)
    add_textbox(
        s8,
        7.10,
        2.92,
        5.1,
        2.1,
        "Costello、Pennycook 与 Rand 随机对照实验（2,190 名阴谋论相信者）：GPT-4 Turbo 读取受试者特定论据，完成三轮事实证据深度对话。目标阴谋论信念强度的量表相对均值降幅达 20%，两个月随访结果维持该纠偏幅度。",
        size=13.1,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )

    add_panel(s8, 0.85, 5.42, 11.63, 1.25, INK_DARK, None)
    add_textbox(
        s8,
        1.15,
        5.58,
        11.0,
        0.95,
        "附录 A 核心待验命题：初始信念强度、背景知识与证据理解程度相当条件下，浸润于顺从合理化 AI 辅助的个体，"
        "面对独立高质量反面证据，触发贝叶斯信念更新的证据剂量门槛高于对照人群。",
        size=13.8,
        color=TEXT_LIGHT,
        line_spacing=1.35,
    )
    add_footer_source(s8, "资料来源：Cheng et al. (2026, Science)；Costello, Pennycook & Rand (2024, Science)；本书第五章 5.3 节与附录 A")
    n8 = (
        "症候六（3 分钟）：症候六对应生理胰岛素抵抗本质：正常剂量的客观反面证据失去开启信念修正大门的推力。"
        "页面并置两项《科学》重磅研究：左栏 2,405 人实验揭示迎合式 AI 固化占理偏见且赢得商业好评；"
        "右栏 2,190 人实验证明严谨证据对话实现 20% 阴谋论信念相对均值降幅。大模型属于果糖抑或外骨骼取决于对齐架构。底部列出附录 A 的可证伪实验命题。"
    )
    add_notes(s8, n8)
    speaker_log.append(("第 10 页｜症候六：事后合理化与两项《科学》实验对冲", n8))

    # ==================================================================
    # Slide 11: Vol 2 Ch 6 - Syndrome 8 (Collective, Apprenticeship, Development)
    # ==================================================================
    s10 = prs.slides.add_slide(blank)
    set_slide_bg(s10, BG_PAPER)
    add_header(
        s10,
        "第二卷 · 第六章：群体、组织与代际的隐性账单",
        "群体语义趋同、初级岗位学徒断层与青少年发育窗口",
        "个体均分抬升伴随群体方差坍缩；裁撤初级苦活抽空十年后专家梯队；零摩擦环境冲击前额叶髓鞘化",
        11,
    )

    add_panel(s10, 0.85, 2.25, 5.55, 4.35, BG_CARD)
    add_textbox(s10, 1.12, 2.46, 5.0, 0.4, "均值抬升与方差坍缩（两组群体创意实验）", size=16.2, color=TEXT_MAIN, bold=True)
    add_textbox(
        s10,
        1.12,
        2.95,
        5.0,
        3.45,
        "• 收敛锚定效应（Doshi & Hauser, 2024，293 篇短故事）：AI 创意辅助提升单篇创造力与愉悦度盲评分，增加作品间向量语义相似度，降低群体总体新颖多样性（犹如单一品种大麦克香蕉面临枯萎病系统脆弱性）。\n"
        "• 异质跳板效应（Ashkinaze 等, 2025，800 余人多代接力）：发散测试多代传递环境下，高比例 AI 示例暴露提升群体想法整体多样性。\n"
        "• 自我效能损耗（Wu 等, 2025，3,562 人）：人机协作切回无辅助独立任务，伴随内在动机下降与无聊感上升。",
        size=12.8,
        color=TEXT_MAIN,
        line_spacing=1.26,
    )

    add_panel(s10, 6.72, 2.25, 5.76, 4.35, BG_CASE, ACCENT_BLUE)
    add_top_bar(s10, 6.72, 2.25, 5.76, ACCENT_BLUE)
    add_textbox(s10, 7.00, 2.46, 5.2, 0.4, "经典民族志｜手术机器人学徒断层与发育期警报", size=16.2, color=ACCENT_BLUE, bold=True)
    add_textbox(
        s10,
        7.00,
        2.95,
        5.2,
        3.45,
        "• 机器人手术室“影子学习”（Beane, 2019, ASQ，两年五地蹲点与 13 家教学医院访谈）：达芬奇机器人普及改变了拉钩缝皮的进阶学徒制；主刀坐进独立控制舱，年轻住院医沦为台边观众，少数掌握主刀能力者依赖课外模拟器泡练等非正规“影子学习”。\n"
        "• 未成年人前额叶警报：前额叶突触修剪与轴突髓鞘化持续至 22 至 25 岁；发育施工期浸泡零摩擦代写环境，存在诱发“早发型认知抵抗”与执行功能欠发达的风险。",
        size=12.8,
        color=TEXT_MAIN,
        line_spacing=1.26,
    )
    add_footer_source(s10, "资料来源：Doshi & Hauser (2024)；Ashkinaze et al. (2025)；Beane (2019, ASQ)；Wu et al. (2025)；Bandura (1997)")
    n10 = (
        "群体与代际（2.5 分钟）：第六章拓展组织与代际两个分析维度。左栏并列 293 篇短故事趋同实验、800 人动态接力实验与 3,562 人动机切换实验；"
        "右栏引用美国 13 家教学医院达芬奇手术机器人调查揭示初级岗位消失造成的学徒断层，提示 22 至 25 岁前额叶髓鞘化窗口的发育风险。"
    )
    add_notes(s10, n10)
    speaker_log.append(("第 11 页｜第六章：群体趋同、手术室学徒断层与前额叶发育窗口", n10))

    # ==================================================================
    # Slide 12: Vol 3 Ch 7 - Strongest Counterargument & Supervisory Paradox
    # ==================================================================
    s11 = prs.slides.add_slide(blank)
    set_slide_bg(s11, BG_PAPER)
    add_header(
        s11,
        "第三卷 · 第七章：边界测试与自动化监督悖论",
        "核心反驳：手算平方根进入历史，哪些心智主权属于禁区？",
        "撤除工具得分下降缺乏“分工有害”的证明力；四把工程标尺与警戒衰减悖论划定人类在场底线",
        12,
    )

    add_panel(s11, 0.85, 2.25, 5.55, 4.35, BG_CARD)
    add_textbox(s11, 1.12, 2.46, 5.0, 0.4, "认知分工的四把工程标尺与核心主权", size=16.2, color=TEXT_MAIN, bold=True)
    add_textbox(
        s11,
        1.12,
        2.95,
        5.0,
        3.45,
        "计算器与卫星导航长期在线，外包手算开方与路径记忆属于合理文明分工；区分外包技能与核心主权包含四项判据：\n"
        "1. 出错后果可逆性：日常文案润色 vs 医疗事故、资金穿仓与战略踏空；\n"
        "2. 事后核验难度：复杂商业推理的真伪核验需要同等级别的领域直觉；\n"
        "3. 跨情境迁移需求：无先例变局依赖底层心智模型；\n"
        "4. 发育前置依赖性：新手长出高阶直觉的必经脚手架。\n"
        "• 人类三大主权：定义问题与评价函数、裁决证据权重、价值取舍与责任抵押。",
        size=12.8,
        color=TEXT_MAIN,
        line_spacing=1.25,
    )

    add_panel(s11, 6.72, 2.25, 5.76, 4.35, BG_CASE, ACCENT_RED)
    add_top_bar(s11, 6.72, 2.25, 5.76, ACCENT_RED)
    add_textbox(s11, 7.00, 2.46, 5.2, 0.4, "自动化监督悖论｜系统高准确率削弱错误拦截", size=16.2, color=ACCENT_RED, bold=True)
    add_textbox(
        s11,
        7.00,
        2.95,
        5.2,
        3.45,
        "• 警戒衰减实验（Matzen 等，2024）：模拟机器学习视觉辅助框选实验显示，辅助系统整体准确率提升带动人机总体平均正确率上升；高准确率系统偶发误报错误场次，人类监督者识别并拦截错误的成功率恶化。\n"
        "• 组织管理双账本铁律：\n"
        "  第一本账：任务总正确率（100 次任务的总体完成准确比例）；\n"
        "  第二本账：条件纠错拦截率（AI 输出错误建议的特定场次，人类审核者拦截错误的比例）。第二本账归零宣告“人类在环监督”失效。",
        size=12.9,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )
    add_footer_source(s11, "资料来源：Matzen et al. (2024, Cogn Res Princ Implic)；人因工程警戒衰减文献；本书第七章 7.1–7.3 节")
    n11 = (
        "核心反驳（2.5 分钟）：第七章回应“AI 长期在线替代旧技能”的反驳。左栏提出出错后果可逆性、事后核验难度、跨情境迁移、发育前置依赖四把标尺及人类三大核心主权；"
        "右栏引用 2024 年机器学习辅助监督实验揭示警戒衰减机制：平时准确率高的系统偶发致命错误，人工拦截率恶化，组织考核拆分任务总正确率与条件纠错拦截率两本账。"
    )
    add_notes(s11, n11)
    speaker_log.append(("第 12 页｜第七章：手算开方反驳、四把分工标尺与监督双账本", n11))

    # ==================================================================
    # Slide 13: Vol 3 Ch 7.4 & Ch 8 - Class Reversal, 3 Routes & Mental GLP-1
    # ==================================================================
    s12 = prs.slides.add_slide(blank)
    set_slide_bg(s12, BG_PAPER)
    add_header(
        s12,
        "第三卷 · 第七至八章：阶层体态反转与三条自救路线",
        "认知阶层体态大反转、三条自救路线与“心智版 GLP-1”",
        "职场囚徒困境限制纯手工苦修普及；抑制认知饥饿素与延缓认知胃排空构成防守屏障",
        13,
    )

    add_panel(s12, 0.85, 2.22, 11.63, 1.48, BG_CARD)
    add_textbox(
        s12,
        1.12,
        2.36,
        11.1,
        1.20,
        "社会学推演｜阶层体态 180 度反转：农业时代视圆润白皙为贵族特权；热量泛滥时代促使富裕阶层购买粗糙全谷物、执行 16:8 断食、举起无生产功用的沉重铁块。"
        "智力充裕时代促成“标准化体面报告”沦为廉价白面包，恢复有益思考阻力的“认知健身房”与“智力轻断食”成为稀缺壁垒。",
        size=13.3,
        color=TEXT_MAIN,
        line_spacing=1.32,
    )

    tbl12_shape = s12.shapes.add_table(4, 3, Inches(0.85), Inches(3.88), Inches(11.63), Inches(2.78))
    tbl12 = tbl12_shape.table
    rows_s12 = [
        ["三条心智自救路线", "代谢医学对应物与药理边界", "认知与 AI 产品架构设计及现实瓶颈"],
        ["1. 个人苦行自律路线", "规律力量训练、天然全食物饮食、间歇性断食", "离线白板手推、啃读一手原典；违背省力本能，遭遇职场短期吞吐量考核的囚徒困境"],
        ["2. 技术降噪接管（心智版 GLP-1）", "司美格鲁肽调节中枢食欲与胃排空（FDA 处方说明要求配合饮食与运动防范瘦体重流失）", "① 卵泡准入抑制（拦截同源噪音，设置核心课题 WIP 限额）；② 认知胃排空延迟（绑定真实客户反馈解锁下阶推演）"],
        ["3. 改变默认供给配方（主攻方向）", "日常主食保留完整膳食纤维网格，降低游离果糖升糖斜率", "高膳食纤维 AI：日常高效协作流程无缝嵌入事前预测、分母抉择、反证核验与现实对账"],
    ]
    for r_i, row in enumerate(rows_s12):
        for c_i, val in enumerate(row):
            tbl12.cell(r_i, c_i).text = val
    style_table(tbl12, [2.95, 4.25, 4.43], font_pt=12.6)
    add_footer_source(s12, "资料来源：FDA Wegovy 处方说明书；Kruglanski & Webster (1996)；本书第七章 7.4 节与第八章")
    n12 = (
        "破局路线（2.5 分钟）：上方卡片阐述从炫耀热量到炫耀流汗的阶层符号倒置；下方表格比较三条自救路线。"
        "由于职场效率考核存在囚徒困境，个人断网苦修缺乏大众普及条件；第二条路线借鉴司美格鲁肽工程思路，设计 WIP 卵泡准入抑制与认知胃排空延迟；第三条路线正面改造默认工具交互架构。"
    )
    add_notes(s12, n12)
    speaker_log.append(("第 13 页｜第八章：阶层体态反转、三条路线与心智版 GLP-1", n12))

    # ==================================================================
    # Slide 14: Vol 4 Ch 9.1 & 9.3 - Torque-Sensing Pedelec Prototype
    # ==================================================================
    s13 = prs.slides.add_slide(blank)
    set_slide_bg(s13, BG_PAPER)
    add_header(
        s13,
        "第四卷 · 第九章（一）：高膳食纤维 AI 的物理原型",
        "核心交互原型：“力矩传感电助力单车” vs “拧油门电瓶车”",
        "第一设计准则：压缩搜集信息、整理格式与核验基础事实的繁琐成本，保留改变结论的核心心智做功",
        14,
    )

    add_panel(s13, 0.85, 2.25, 5.55, 2.38, BG_CARD)
    add_textbox(s13, 1.12, 2.45, 5.0, 0.38, "普通无助力单车 vs 拧油门式电瓶车", size=15.5, color=ACCENT_AMBER, bold=True)
    add_textbox(
        s13,
        1.12,
        2.90,
        5.0,
        1.60,
        "• 普通单车（纯肉脑死磕）：遭遇五公里陡坡突破心理承受阈值，用户弃车改开私家车，运动量归零。\n"
        "• 拧油门电瓶车（通用直出代笔 AI）：右手拧转把直达终点，双腿骨骼肌收缩做功归零，加速下肢肌肉流失。",
        size=13.0,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )

    add_panel(s13, 6.75, 2.25, 5.73, 2.38, BG_CASE, ACCENT_TEAL)
    add_top_bar(s13, 6.75, 2.25, 5.73, ACCENT_TEAL)
    add_textbox(s13, 7.02, 2.45, 5.2, 0.38, "力矩传感电助力单车（Torque-Sensing Pedelec）", size=15.5, color=ACCENT_TEAL, bold=True)
    add_textbox(
        s13,
        7.02,
        2.90,
        5.2,
        1.60,
        "传感器监测脚踏真实力矩：双脚输入力矩 0 瓦对应电机输出 0 瓦；双腿踩下 100 瓦功率触发电机 3 倍放大叠加 300 瓦推力。削平机械苦役陡坡，绑定人类腿部发力点火，维持高于当前水位 5% 至 10% 的陪练对抗强度。",
        size=13.0,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )

    add_panel(s13, 0.85, 4.85, 11.63, 1.82, BG_CARD, ACCENT_BLUE)
    add_textbox(
        s13,
        1.15,
        5.02,
        11.0,
        1.50,
        "深度尽调工作流的“电机代劳区”与“人类发力区”（第九章 9.3 节）：\n"
        "• 电机全速代劳区：跨库搜集公告财报、文档去重摘录并锚定页码、跑通多参数敏感性底表（8 小时杂活压缩至 10 分钟，释放前额叶 ATP）；\n"
        "• 人类核心发力区：察觉关键材料反常缺失、拍板核心统计分母定义、裁决冲突信源独立性、设定止损红线。\n"
        "• 核验成本铁律（Vasconcelos 等，2023，731 人迷宫实验）：降低人工核验真伪成本的解释设计减少盲从；纯提升说服流畅度的解释属于果糖。",
        size=13.0,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )
    add_footer_source(s13, "资料来源：可持续交通电助力通勤研究；Vasconcelos et al. (2023, Proc. ACM HCI)；本书第九章 9.1 & 9.3 节")
    n13 = (
        "核心原型（2.5 分钟）：第九章提出高膳食纤维 AI 的核心原型：力矩传感电助力单车。对比陡坡弃骑的普通单车与零做功的拧油门电瓶车，"
        "力矩传感机制要求双腿踩下 100 瓦点火功率，换取 300 瓦放大推力。下方卡片划清尽调业务的电机代劳区与人类发力区，结合 731 人迷宫实验阐明压缩核验成本与提升说服流畅度的本质差异。"
    )
    add_notes(s13, n13)
    speaker_log.append(("第 14 页｜第九章（一）：力矩传感电助力原型与核验成本铁律", n13))

    # ==================================================================
    # Slide 15: Vol 4 Ch 9.2, 9.5, 9.7 - Six High-Fiber Mechanisms (Part 1)
    # ==================================================================
    s14 = prs.slides.add_slide(blank)
    set_slide_bg(s14, BG_PAPER)
    add_header(
        s14,
        "第四卷 · 第九章（二）：高膳食纤维交互机制（上）",
        "事前预测底牌、暴露脆弱承重墙、反转讲解与证据饱和审计",
        "枢纽节点轻量介入并提供即时可见回报，避免日常求助沦为繁琐随堂考",
        15,
    )

    mech_cards = [
        (
            "机制一｜前置预测底牌，延后系统揭晓（激活元认知悬念）",
            "后台启动检索期间，轻量对齐分母口径，邀请记录直觉区间（低于 20% / 20%–39% / 40%–60% / 高于 60%）与信心水位，陌生盲区提供直看资料选项，视觉反馈嘉奖有据改判。",
            "大规模现场准实验（Donggwan Kim 等，2026）：2,931 个线下学习中心、28,410 名学生分批上线“作答触发 AI 辅导”，月均练习题量增长 56%，无提示首次独立作答正确率基线为 74%、上线阶段录得 3 个百分点增幅。",
            ACCENT_BLUE,
        ),
        (
            "机制四与六｜聚光灯暴露脆弱承重墙、反转角色讲解与独立证据审计",
            "拎出报告核心脆弱假设（如“问卷口头兴趣换算真实次月续费”），动态重算用户修正引发的盈亏平衡多米诺变化；连续三轮同向找论据触发【证据饱和提示】，剥离同一访谈纪要的换句复述。",
            "反转讲解现场实验（Makransky 等，2025）：丹麦 234 名高中生随机对照实验，引导学生用个人语言讲清科学概念的 ChatTutor 两周延迟复测均分达 5.59，高于通用 ChatGPT 自由问答组的 4.47，且收获占优的主观学习愉悦度。",
            ACCENT_TEAL,
        ),
    ]
    for idx, (m_title, m_theory, m_case, col) in enumerate(mech_cards):
        y = 2.24 + idx * 2.24
        add_panel(s14, 0.85, y, 11.63, 2.06, BG_CARD)
        add_top_bar(s14, 0.85, y, 11.63, col)
        add_textbox(s14, 1.12, y + 0.14, 11.1, 0.34, m_title, size=15.8, color=col, bold=True)
        add_textbox(s14, 1.12, y + 0.50, 11.1, 0.64, m_theory, size=12.8, color=TEXT_MAIN, line_spacing=1.26)
        add_panel(s14, 1.12, y + 1.20, 11.1, 0.74, BG_CASE, None)
        add_textbox(s14, 1.25, y + 1.27, 10.85, 0.60, m_case, size=12.0, color=TEXT_MUTED, line_spacing=1.24)

    add_footer_source(s14, "资料来源：Donggwan Kim et al. (2026)；Makransky et al. (2025, Educ Psychol Rev)；本书第九章 9.2、9.5、9.7 节")
    n14 = (
        "交互机制上篇（2.5 分钟）：上方卡片介绍机制一前置预测底牌，配合 2,931 个学习中心、28,410 名学生的准实验数据（月练习量增长 56%，首答正确率提升 3 个百分点）。"
        "下方卡片合并机制四与机制六：聚光灯打亮报告脆弱承重墙并演示修正的多米诺效应，结合丹麦高中 ChatTutor 反转讲解实验（延迟保持 5.59 对 4.47）与同源论据饱和提示。"
    )
    add_notes(s14, n14)
    speaker_log.append(("第 15 页｜第九章（二）：事前预测、脆弱承重墙与反转讲解机制", n14))

    # ==================================================================
    # Slide 16: Vol 4 Ch 9.6 - Mechanism 5 Reality Reconciliation Ritual
    # ==================================================================
    s15 = prs.slides.add_slide(blank)
    set_slide_bg(s15, BG_PAPER)
    add_header(
        s15,
        "第四卷 · 第九章（三）：机制五“现实对账仪式”",
        "原初预测与客观现实的对账协议：线下沙龙 H5 报名案例",
        "对话流提取隐含预测存档；结果出炉日控制信息呈现顺序，阻断顺从型 AI 的事后找补与分母偷换",
        16,
    )

    tbl15_shape = s15.shapes.add_table(4, 4, Inches(0.85), Inches(2.20), Inches(11.63), Inches(1.85))
    tbl15 = tbl15_shape.table
    rows_s15 = [
        ["线下体验沙龙报名入口测试（第九章构造演示案例）", "原 App 下载入口组", "新网页 H5 入口组", "组间绝对差异"],
        ["活动现场总参与人数（统一总分母）", "1,000 人", "1,000 人", "0"],
        ["当场完成线上注册人数（占全体到场者）", "400 人（40.0%）", "700 人（70.0%）", "+300 人（+30.0 个百分点）"],
        ["七天内线上复访人数（占全体到场者）", "90 人（9.0%）", "92 人（9.2%）", "+2 人（+0.2 个百分点）"],
    ]
    for r_i, row in enumerate(rows_s15):
        for c_i, val in enumerate(row):
            tbl15.cell(r_i, c_i).text = val
    style_table(tbl15, [4.23, 2.4, 2.4, 2.6], font_pt=13)

    add_panel(s15, 0.85, 4.25, 5.60, 2.40, BG_CARD)
    add_textbox(s15, 1.12, 4.42, 5.05, 0.35, "第 1–3 步：调出原初预测，定位断裂假设", size=15.5, color=ACCENT_BLUE, bold=True)
    add_textbox(
        s15,
        1.12,
        4.82,
        5.05,
        1.7,
        "1. 取回原判断：调阅 7 天前立项存档，团队初始预测包含现场注册率与全体到场者七日复访率的双项增长。\n"
        "2. 并列冰冷现实：现场注册净增 300 人，每千名到场者七日复访 90 人对 92 人（净增 2 人）。\n"
        "3. 重审底层假设：团队原判断混淆了“当场填表注册摩擦力”与“回家持续使用产品的驱动力”，新增 300 名低意愿注册者缺乏活跃转化。",
        size=12.6,
        color=TEXT_MAIN,
        line_spacing=1.25,
    )

    add_panel(s15, 6.78, 4.25, 5.70, 2.40, BG_CASE, ACCENT_RED)
    add_textbox(s15, 7.05, 4.42, 5.15, 0.35, "第 4 步：拦截分母偷换陷阱，设计下轮干净验证", size=15.5, color=ACCENT_RED, bold=True)
    add_textbox(
        s15,
        7.05,
        4.82,
        5.15,
        1.7,
        "若复盘偷换“完成注册人数”作分母计算留存率（App 组 90÷400=22.5%，H5 组 92÷700=13.1%），诱发“H5 导致留存暴跌近半”的误导推论。\n"
        "高纤维系统指明两入口筛选人群的基线意愿差异（选择偏差），守住全体到场 1,000 人统一总分母；建议下轮固定单一入口，设立后续服务价值对照试验与扩量门槛。",
        size=12.6,
        color=TEXT_MAIN,
        line_spacing=1.25,
    )
    add_footer_source(s15, "资料来源：本书第九章 9.6 节现实对账仪式机制")
    n15 = (
        "现实对账仪式（3.5 分钟）：本页完整还原第九章 9.6 节的杀手级机制。表格展示注册多出 300 人、七日复访多出 2 人的结果。"
        "左栏演示高纤维对账前三步：阻止顺从型 AI 事后找补，调出七天前原初预测，定位“现场填表摩擦力”与“后续使用驱动力”的假设混淆；"
        "右栏演示第四步分母审计：拦截 22.5% 对 13.1% 的注册者分母选择偏差陷阱，积累长期记录生成个人认知偏差体检报告。"
    )
    add_notes(s15, n15)
    speaker_log.append(("第 16 页｜第九章（三）：机制五现实对账仪式与分母陷阱", n15))

    # ==================================================================
    # Slide 17: Vol 4 Ch 10 - Commercial Paradox, 3D Metrics & Grasshopper Contract
    # ==================================================================
    s16 = prs.slides.add_slide(blank)
    set_slide_bg(s16, BG_PAPER)
    add_header(
        s16,
        "第四卷 · 第十章：商业留存悖论与社会评价计分牌",
        "好药苦口悖论、三维产品评估与《蚱蜢》游戏的社会契约",
        "无差别强加摩擦招致用户流失；汽车时代发明马拉松与高尔夫揭示了社会荣誉货币的重构方向",
        17,
    )

    add_panel(s16, 0.85, 2.25, 5.55, 4.35, BG_CARD)
    add_textbox(s16, 1.12, 2.46, 5.0, 0.38, "三组泼冷水实证与产品三维评估体系", size=15.8, color=ACCENT_BLUE, bold=True)
    add_textbox(
        s16,
        1.12,
        2.92,
        5.0,
        3.50,
        "• 三项实证警示：① Buçinca 等（2021，199 人）：强制思考设计减少盲从，主观喜爱度评分垫底；② Oreopoulos 与 Low（2026，18 所中学两年试验）：96% 学生点开过 Khanmigo，错题场次发消息互动中位比例为 17%；③ Bo 等（2025，400 人）：干预降低错误依赖，诱发一刀切多疑，损害“恰当采纳”。\n"
        "• 产品三维正交评估（叠加留存率硬约束）：\n"
        "  1. 即时生产力（端到端耗时、第三方盲评质量）；\n"
        "  2. 独立能力增长（7 天与 30 天陌生迁移新题）；\n"
        "  3. 双向判断校准（正向采纳率 × 反向拦截率独立报告）。",
        size=12.6,
        color=TEXT_MAIN,
        line_spacing=1.24,
    )

    add_panel(s16, 6.72, 2.25, 5.76, 4.35, BG_CASE, ACCENT_TEAL)
    add_top_bar(s16, 6.72, 2.25, 5.76, ACCENT_TEAL)
    add_textbox(s16, 7.00, 2.46, 5.2, 0.38, "《蚱蜢》游戏定义与三项新评价硬通货", size=15.8, color=ACCENT_TEAL, bold=True)
    add_textbox(
        s16,
        7.00,
        2.92,
        5.2,
        3.50,
        "• 苏茨《蚱蜢》哲学洞察：汽车与无人机时代，数千万人付费报名全马、挥杆高尔夫；游戏规则设定附加障碍，剥离“球进洞的静态结果”与社会荣誉，锚定约束条件内的技艺与意志表现（开汽车跑马拉松宣告奖牌作废）。\n"
        "• 静态成品通胀归零后，人才与商业计分牌转向三项硬通货：\n"
        "  1. 变化条件下的现场即兴应变（抽掉核心前提三分钟重推边界）；\n"
        "  2. 真金白银的风险抵押（Skin in the Game 与事前止损线）；\n"
        "  3. 可溯源的一手心智与田野轨迹（泥土味客户反例与独创数据）。",
        size=12.6,
        color=TEXT_MAIN,
        line_spacing=1.24,
    )
    add_footer_source(s16, "资料来源：Buçinca et al. (2021)；Oreopoulos & Low (2026, NBER)；Bo et al. (2025, CHI)；Bernard Suits (1978)《蚱蜢》")
    n16 = (
        "商业悖论与社会计分牌（2.5 分钟）：第十章直面“好药苦口”难题。左栏汇总三项泼冷水实证（喜爱度低、错题互动率 17%、一刀切多疑），提出即时生产力、独立能力增长与双向判断校准三维评估体系。"
        "右栏引入哲学家苏茨《蚱蜢》的高尔夫与马拉松社会契约，指出静态 PPT 与论文信号通胀归零后，社会评价货币转向现场即兴应变、真金白银风险抵押与一手田野轨迹。"
    )
    add_notes(s16, n16)
    speaker_log.append(("第 17 页｜第十章：商业留存悖论、三维评估与《蚱蜢》游戏契约", n16))

    # ==================================================================
    # Slide 18: Appendix B - Practical High-Fiber Toolkit
    # ==================================================================
    s17 = prs.slides.add_slide(blank)
    set_slide_bg(s17, BG_PAPER)
    add_header(
        s17,
        "附录 B · 日常高纤维工作工具箱",
        "落地实操工具箱：预测对账单、卵泡准入自检与团队反趋同四铁律",
        "适配现有通用大模型与团队评审工作流的四套手动“力矩传感器”协议",
        18,
    )

    tbl17_shape = s17.shapes.add_table(6, 2, Inches(0.85), Inches(2.20), Inches(11.63), Inches(3.05))
    tbl17 = tbl17_shape.table
    rows_s17 = [
        ["工具一：重大决策事前—事后对账单", "立项决策填写项（3 分钟） × 结果水落石出核对项"],
        ["1. 目标与精确分母", "锁定目标指标、统一总分母与有价值变化幅度  ｜  核对客观实际值与前后追踪口径可比性"],
        ["2. 人机判断归属拆分", "记录查阅 AI 前的个人原始直觉与 AI 补充视角  ｜  复盘个人直觉命中部分与 AI 有效贡献"],
        ["3. 信心水位与承重依据", "标注把握度（如 65%）及核心独立事实依据  ｜  定位触发信心模型上调或下调的新现实证据"],
        ["4. 事前反证止损红线", "写死承认假设错误并触发修改或止损的数据红线  ｜  核查止损线触发状态，防范事后挪动球门"],
        ["5. 轻量现实证伪下一步", "确立铺开投入前下周执行的轻量现实证伪动作  ｜  裁决扩量、修假设重测或关停，约定下次复核日"],
    ]
    for r_i, row in enumerate(rows_s17):
        for c_i, val in enumerate(row):
            tbl17.cell(r_i, c_i).text = val
    style_table(tbl17, [2.8, 8.83], font_pt=12.5)

    add_panel(s17, 0.85, 5.42, 11.63, 1.25, BG_TINT, None)
    add_textbox(
        s17,
        1.12,
        5.53,
        11.1,
        1.05,
        "• 工具二与三（个人控糖）：系统提示词加载“105% 对抗陪练 + 独立信源标注”；开新坑执行创意多囊三问（WIP 限 1–2 项、排查深水区逃避、无 AI 九十天意愿测试）。\n"
        "• 工具四（团队反趋同四铁律）：① 会前五分钟静默亮 100 字底牌；② 穿透多份报告查共同祖先白皮书；③ 月度盲测抽检错误建议拦截率；④ 新人保留无外挂实战沙盒。",
        size=12.6,
        color=TEXT_MAIN,
        line_spacing=1.28,
    )
    add_footer_source(s17, "资料来源：本书附录 B《日常高纤维工作工具箱：预测对账卡、控糖协议与团队防趋同清单》")
    n17 = (
        "实操工具箱（2 分钟）：本页浓缩附录 B 的四套即用协议。上方表格为重大决策的事前—事后五项双栏对账单；"
        "下方汇总力矩传感陪练提示词、专治创意多囊的卵泡准入三问，以及组织评审会的反群体趋同四条铁律。"
    )
    add_notes(s17, n17)
    speaker_log.append(("第 18 页｜附录 B：预测对账单、卵泡准入自检与团队反趋同四铁律", n17))

    # ==================================================================
    # Slide 19: Vol 4 Ch 11 - State Coupling & Reflexive Epilogue
    # ==================================================================
    s18 = prs.slides.add_slide(blank)
    set_slide_bg(s18, INK_DARK)
    add_header(
        s18,
        "第四卷 · 第十一章：状态耦合与反身性批判",
        "生理节律呼吸感、本书自身的三处跳跃与省下的一小时",
        "尊重血肉之躯的昼夜节律极限；警惕“认知代谢理论”自身化作令人关闭追问雷达的精神果糖",
        19,
        dark=True,
    )

    add_panel(s18, 0.85, 2.28, 5.60, 3.38, INK_CARD, RGBColor(51, 65, 85))
    add_textbox(s18, 1.15, 2.50, 5.0, 0.38, "生理节律六档支架与本书三处待验跳跃", size=16.0, color=RGBColor(147, 197, 253), bold=True)
    add_textbox(
        s18,
        1.15,
        2.98,
        5.0,
        2.50,
        "• 动态呼吸支架（9.4 & 11.1 节）：前额叶受睡眠稳态调制；电量满格窗口推送核心架构交锋，深夜高压赶工档全功率接管机械琐事、高亮高后果红线（保留手动开关，排查疲劳与任务难度的反向混杂）。\n"
        "• 手术刀指向本书的三处推理跳跃：① 短期少练至慢性反证抵抗有待证实；② 单次冲突迎合至跨领域衰退有待搭桥；③ 缺乏跨年度纵向队列证据（参附录 A 四组随机对照实验方案）。",
        size=12.6,
        color=TEXT_LIGHT,
        line_spacing=1.28,
    )

    add_panel(s18, 6.83, 2.28, 5.65, 3.38, INK_CARD, ACCENT_BLUE)
    add_top_bar(s18, 6.83, 2.28, 5.65, RGBColor(96, 165, 250))
    add_textbox(s18, 7.13, 2.50, 5.05, 0.38, "反向未来假说与五年分水岭", size=16.0, color=TEXT_LIGHT, bold=True)
    add_textbox(
        s18,
        7.13,
        2.98,
        5.05,
        2.50,
        "同一场技术浪潮分化出两条轨迹：一条轨迹拿节省的时间消费二手结论、开启半成品浅层念头；另一条轨迹利用 AI 卸掉 80% 文献搬运与格式清洗，投入认知盈余开展五种竞争假设比对、五十位一线真实用户访谈与原始微观数据集核查。\n\n"
        "• 分水岭一：AI 节省的一小时思考与劳作时间，流向了何处？\n"
        "• 分水岭二：经历三年人机朝夕共事，使用者成长为何种判断者？",
        size=12.8,
        color=TEXT_LIGHT,
        line_spacing=1.28,
    )

    add_textbox(
        s18,
        0.85,
        5.98,
        11.6,
        0.55,
        "高膳食纤维 AI 终极定义：压缩信息获取与繁琐执行成本，增益人类独立理解世界、据证修正自我与攻克高维陌生难题的能力。",
        size=14.2,
        color=RGBColor(147, 197, 253),
    )
    add_footer_source(s18, "开源全书、附录 A 实验方案与文献核查索引：github.com/rijay/cognitive-insulin-resistance", dark=True)
    n18 = (
        "收官总结（2.5 分钟）：第十一章回归真实的人与智识诚实。左栏说明自适应支架顺应睡眠与生理节律，剖析本书自身有待纵向证实的三处推理跳跃。"
        "右栏敞开波澜壮阔的反向未来假说，留给听众两道复利计息的日常追问：节省的一小时流向何处，三年人机共事塑造出何种判断者。"
    )
    add_notes(s18, n18)
    speaker_log.append(("第 19 页｜第十一章：状态耦合、反身性三处跳跃与省下的一小时", n18))

    pptx_path = SLIDES_DIR / "认知胰岛素抵抗_分享演示.pptx"
    prs.save(str(pptx_path))
    return pptx_path, speaker_log


def write_speaker_guide(speaker_log: list[tuple[str, str]]) -> pathlib.Path:
    guide_path = SLIDES_DIR / "SPEAKER_GUIDE.md"
    lines = [
        "# 《认知胰岛素抵抗：智力充裕时代的心智代谢与高膳食纤维 AI》分享讲稿（19 页零状语版）",
        "",
        "- **演示文件**：[`认知胰岛素抵抗_分享演示.pptx`](./认知胰岛素抵抗_分享演示.pptx) ｜ 网页全屏演示：[`slides/index.html`](./index.html)",
        "- **对应原书四卷十一章演绎结构**：",
        "  1. **第一卷上（第 1–5 页）演化错配与方法论契约**：生理胰岛素抵抗、AMPK 肌肉通路与三条医学边界 → 大脑 20% 能耗预算与三大前提翻转 → 少练、代偿与认知抵抗三重分野；",
        "  2. **第一卷下（第 6 页）超级数字糖厂**：高果糖浆绕过限速酶 PFK-1、莫斯科维茨极乐点矩阵与《甜与权力》曼彻斯特工人浓甜红茶；",
        "  3. **第二卷与第三卷起点（第 7–12 页）八大症候与核心反驳**：认知肌少性肥胖、耐力滑坡、解释深度错觉、创意多囊（PCOS）、决断糖尿病、好奇心早闭、反证脱敏、群体趋同与手术室学徒断层，回应手算开方反驳与自动化监督悖论；",
        "  4. **第三卷续与第四卷（第 13–19 页）破局路线与高膳食纤维 AI**：阶层体态反转与心智版 GLP-1、力矩传感电助力单车原型、事前预测/脆弱承重墙/反转讲解/H5 报名现实对账仪式、商业留存悖论与《蚱蜢》游戏契约、附录 B 实操工具箱与第十一章反身性批判。",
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
