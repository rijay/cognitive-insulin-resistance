#!/usr/bin/env python3
"""Generate the 18-slide 16:9 editable PowerPoint deck and speaker guide for 《答案之后》."""

from __future__ import annotations

import pathlib
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

REPO_DIR = pathlib.Path(__file__).resolve().parent.parent
SLIDES_DIR = REPO_DIR / "slides"

# Color palette: Gallery Paper & Midnight Ink
INK_DARK = RGBColor(15, 23, 42)       # #0F172A
TEXT_MAIN = RGBColor(17, 24, 39)      # #111827
TEXT_MUTED = RGBColor(75, 85, 99)     # #4B5563
TEXT_LIGHT = RGBColor(248, 250, 252)  # #F8FAFC
TEXT_SLATE = RGBColor(148, 163, 184)  # #94A3B8
BG_PAPER = RGBColor(247, 248, 250)    # #F7F8FA
BG_CARD = RGBColor(255, 255, 255)     # #FFFFFF
BG_TINT = RGBColor(238, 242, 249)     # #EEF2F9
LINE_GRAY = RGBColor(218, 224, 235)   # #DAE0EB
ACCENT_BLUE = RGBColor(29, 78, 216)   # #1D4ED8
ACCENT_TEAL = RGBColor(4, 120, 87)    # #047857
ACCENT_AMBER = RGBColor(180, 83, 9)   # #B45309
ACCENT_RED = RGBColor(185, 28, 28)    # #B91C1C

FONT_CN = "PingFang SC"


def set_slide_bg(slide, color: RGBColor) -> None:
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_textbox(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    size: int = 18,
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
            p.space_before = Pt(6)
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


def add_accent_rule(slide, left: float, top: float, width: float, color: RGBColor = ACCENT_BLUE):
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(0.04))
    bar.fill.solid()
    bar.fill.fore_color.rgb = color
    bar.line.fill.background()
    return bar


def add_header(slide, title: str, subtitle: str | None = None, page_num: int = 1, dark: bool = False):
    title_color = TEXT_LIGHT if dark else TEXT_MAIN
    sub_color = TEXT_SLATE if dark else TEXT_MUTED
    add_textbox(slide, 0.85, 0.62, 11.6, 0.75, title, size=28, color=title_color, bold=True, line_spacing=1.15)
    if subtitle:
        add_textbox(slide, 0.85, 1.38, 11.2, 0.55, subtitle, size=16, color=sub_color, line_spacing=1.3)
    rule_color = RGBColor(51, 65, 85) if dark else LINE_GRAY
    rule = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.85), Inches(2.0), Inches(11.63), Inches(0.015))
    rule.fill.solid()
    rule.fill.fore_color.rgb = rule_color
    rule.line.fill.background()

    footer_color = TEXT_SLATE if dark else TEXT_MUTED
    add_textbox(
        slide,
        11.2,
        6.92,
        1.28,
        0.35,
        f"{page_num} / 18",
        size=12,
        color=footer_color,
        align=PP_ALIGN.RIGHT,
    )


def add_footer_source(slide, source_text: str, dark: bool = False):
    color = TEXT_SLATE if dark else TEXT_MUTED
    add_textbox(slide, 0.85, 6.90, 10.2, 0.35, source_text, size=12, color=color)


def add_notes(slide, notes: str) -> None:
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = notes.strip()


def style_table(table, col_widths: list[float], header_bg: RGBColor = INK_DARK) -> None:
    for i, w in enumerate(col_widths):
        table.columns[i].width = Inches(w)
    for r_idx, row in enumerate(table.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.16)
            cell.margin_right = Inches(0.16)
            cell.margin_top = Inches(0.10)
            cell.margin_bottom = Inches(0.10)
            cell.fill.solid()
            if r_idx == 0:
                cell.fill.fore_color.rgb = header_bg
            elif r_idx % 2 == 1:
                cell.fill.fore_color.rgb = BG_CARD
            else:
                cell.fill.fore_color.rgb = BG_TINT
            for p in cell.text_frame.paragraphs:
                p.line_spacing = 1.25
                for run in p.runs:
                    run.font.name = FONT_CN
                    run.font.size = Pt(14 if r_idx > 0 else 14)
                    run.font.bold = r_idx == 0 or c_idx == 0
                    run.font.color.rgb = TEXT_LIGHT if r_idx == 0 else TEXT_MAIN


def build_deck() -> tuple[pathlib.Path, list[tuple[str, str]]]:
    SLIDES_DIR.mkdir(parents=True, exist_ok=True)
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    speaker_log: list[tuple[str, str]] = []

    # ------------------------------------------------------------------
    # Slide 1: Cover (Dark Ink)
    # ------------------------------------------------------------------
    s1 = prs.slides.add_slide(blank)
    set_slide_bg(s1, INK_DARK)
    add_accent_rule(s1, 1.1, 2.05, 1.1, RGBColor(96, 165, 250))
    add_textbox(s1, 1.1, 2.35, 11.0, 1.2, "答案之后", size=54, color=TEXT_LIGHT, bold=True)
    add_textbox(s1, 1.1, 3.55, 10.5, 0.7, "AI 时代，我们怎样保住判断力", size=26, color=RGBColor(203, 213, 225))
    add_textbox(
        s1,
        1.1,
        4.65,
        9.5,
        0.8,
        "答案几秒钟就有了。你怎么知道自己想明白了？",
        size=18,
        color=RGBColor(147, 197, 253),
    )
    add_textbox(s1, 1.1, 6.45, 8.0, 0.4, "王晖 · 读书与方法论分享", size=14, color=TEXT_SLATE)
    n1 = (
        "开场提示（约 1 分钟）：今天我们不聊怎么写更花哨的提示词，聊的是提示词跑完、一份漂亮的报告摆在桌面上之后的那五分钟。"
        "现在答案几秒钟就能生成，但最后在预算单和方案上签字担责的依然是我们自己。我们先从一个现场小决定开始。"
    )
    add_notes(s1, n1)
    speaker_log.append(("第 1 页｜答案之后（封面）", n1))

    # ------------------------------------------------------------------
    # Slide 2: Interactive Decision Part 1
    # ------------------------------------------------------------------
    s2 = prs.slides.add_slide(blank)
    set_slide_bg(s2, BG_PAPER)
    add_header(s2, "先做一个决定：下一场活动，换不换报名入口？", "假设你下周还要办十场线下活动，散会前财务请你拍板（构造演示案例）", 2)

    add_panel(s2, 0.85, 2.35, 5.55, 2.85, BG_CARD)
    add_textbox(s2, 1.2, 2.65, 4.8, 0.4, "原方案：扫码下载 App 报名", size=18, color=TEXT_MUTED, bold=True)
    add_textbox(s2, 1.2, 3.25, 4.8, 0.9, "400 人报名", size=40, color=TEXT_MAIN, bold=True)
    add_textbox(s2, 1.2, 4.30, 4.8, 0.5, "到场 1,000 人 · 现场报名率 40.0%", size=16, color=TEXT_MUTED)

    add_panel(s2, 6.93, 2.35, 5.55, 2.85, BG_CARD, ACCENT_BLUE)
    add_accent_rule(s2, 6.93, 2.35, 5.55, ACCENT_BLUE)
    add_textbox(s2, 7.28, 2.65, 4.8, 0.4, "新方案：扫码打开网页填手机号", size=18, color=ACCENT_BLUE, bold=True)
    add_textbox(s2, 7.28, 3.25, 4.8, 0.9, "700 人报名", size=40, color=ACCENT_BLUE, bold=True)
    add_textbox(s2, 7.28, 4.30, 4.8, 0.5, "到场 1,000 人 · 现场报名率 70.0%（+300 人）", size=16, color=TEXT_MAIN)

    add_panel(s2, 0.85, 5.55, 11.63, 1.05, BG_TINT, None)
    add_textbox(
        s2,
        1.15,
        5.78,
        11.0,
        0.6,
        "现场投票：现在请你定，下一场全面换成网页，还是保留 App？或者在做决定前，你还想先看哪一个数字？",
        size=17,
        color=TEXT_MAIN,
        bold=True,
    )
    n2 = (
        "互动环节（约 2 分钟）：请现场听众真举一次手。选直接换网页的举手？选留 App 的举手？"
        "有没有人觉得还缺一个数字没看到不敢签字？停顿五秒钟，听听现场有人喊‘留存’或‘转化’，然后翻到下一页。"
    )
    add_notes(s2, n2)
    speaker_log.append(("第 2 页｜先做一个决定：换不换报名入口？", n2))

    # ------------------------------------------------------------------
    # Slide 3: Interactive Decision Part 2 (7 Days Later)
    # ------------------------------------------------------------------
    s3 = prs.slides.add_slide(blank)
    set_slide_bg(s3, BG_PAPER)
    add_header(s3, "七天之后的数据回来了", "同样这一千名到场来宾，七天内有多少人自己回到线上打开了活动内容？", 3)

    add_panel(s3, 0.85, 2.35, 5.55, 2.35, BG_CARD)
    add_textbox(s3, 1.2, 2.60, 4.8, 0.4, "App 入口组（1,000 人到场，400 人报名）", size=15, color=TEXT_MUTED)
    add_textbox(s3, 1.2, 3.15, 4.8, 0.8, "90 人主动复访", size=36, color=TEXT_MAIN, bold=True)
    add_textbox(s3, 1.2, 4.05, 4.8, 0.4, "占全体到场者 9.0%", size=15, color=TEXT_MUTED)

    add_panel(s3, 6.93, 2.35, 5.55, 2.35, BG_CARD)
    add_textbox(s3, 7.28, 2.60, 4.8, 0.4, "网页入口组（1,000 人到场，700 人报名）", size=15, color=TEXT_MUTED)
    add_textbox(s3, 7.28, 3.15, 4.8, 0.8, "92 人主动复访", size=36, color=ACCENT_BLUE, bold=True)
    add_textbox(s3, 7.28, 4.05, 4.8, 0.4, "占全体到场者 9.2%（每千人多 2 人）", size=15, color=TEXT_MAIN)

    add_panel(s3, 0.85, 4.98, 11.63, 1.65, INK_DARK, None)
    add_textbox(
        s3,
        1.2,
        5.22,
        11.0,
        1.2,
        "如果此刻请 AI 写一份复盘证明“改版很成功”，它能从获客暴涨 75% 写得头头是道；\n"
        "再请它证明“改版很失败”，它也能从新客意愿浅写得无懈可击。\n"
        "麻烦在于：七天以前，你究竟答应了哪个目标？当任何结果都能配上一套好理由，我们凭什么认出自己错了？",
        size=16,
        color=TEXT_LIGHT,
        line_spacing=1.4,
    )
    n3 = (
        "点题（约 2 分钟）：多报了三百个名字，七天后多回来的只有两个人。降低报名麻烦本身当然有价值；"
        "可如果当初改版的理由是为了留住更多持续互动的人，这多出来的两个人还够不够签追加预算？"
        "把这张表先留在心里，我们第八页之后还会回来抓这张表里更容易踩进去的第二个坑。"
    )
    add_notes(s3, n3)
    speaker_log.append(("第 3 页｜七天之后的数据回来了", n3))

    # ------------------------------------------------------------------
    # Slide 4: Classic Case 1 - Closing the Laptop (Math & Physics)
    # ------------------------------------------------------------------
    s4 = prs.slides.add_slide(blank)
    set_slide_bg(s4, BG_PAPER)
    add_header(
        s4,
        "经典案例一：合上电脑以后，谁还在裸泳？",
        "土耳其高中近千名学生数学课随机试验：当堂练习使用 AI，课末合上电脑独立测验",
        4,
    )

    tbl_shape = s4.shapes.add_table(4, 3, Inches(0.85), Inches(2.30), Inches(11.63), Inches(2.65))
    tbl = tbl_shape.table
    rows_s4 = [
        ["练习阶段分配的条件", "课内练习得分差异", "合上电脑后的独立测验差异"],
        ["常规学习材料（对照组）", "基准", "基准"],
        ["通用对话界面（GPT Base）", "+13.7 个百分点（相对 +48%）", "-5.4 个百分点（相对 -17%）"],
        ["教师参与配置的辅导版（GPT Tutor）", "+36.1 个百分点（相对 +127%）", "-0.4 个百分点（无显著差异）"],
    ]
    for r_i, row in enumerate(rows_s4):
        for c_i, val in enumerate(row):
            tbl.cell(r_i, c_i).text = val
    style_table(tbl, [4.43, 3.6, 3.6])
    # Highlight -5.4 cell text in red
    for run in tbl.cell(2, 2).text_frame.paragraphs[0].runs:
        run.font.color.rgb = ACCENT_RED

    add_panel(s4, 0.85, 5.25, 11.63, 1.35, BG_CARD)
    add_textbox(
        s4,
        1.15,
        5.43,
        11.0,
        1.0,
        "相反条件下的对读：哈佛大学本科物理课随机交叉试验（194 人，两次课）中，严格引导分步推导、不直接给答案的定制 AI 导师，"
        "让学生在更短时间内取得了更高的课后测验成绩。\n"
        "关键不在“用不用 AI”，而在工具替你省掉的是搬砖杂活，还是学会判断所必需的那一步推演。",
        size=15,
        color=TEXT_MAIN,
    )
    add_footer_source(s4, "资料来源：Bastani et al. (2025, PNAS, 2023–2024 秋季四次 90 分钟课)；Kestin et al. (2025, Scientific Reports)")
    n4 = (
        "讲解要点（约 2.5 分钟）：通用聊天框组的学生在练习时直接要完整题解，当堂分数高了近一半，几十分钟后合上电脑裸考却比没用过 AI 的对照组低了 5.4 个百分点。"
        "但不要据此把 AI 一棍子打死——下面哈佛物理课用了严格控制提示节奏的定制导师，效果就反过来了。"
        "问题在于：日常办公桌面上，我们绝大多数时候打开的都是没有护栏的通用对话框，而且交完周报没人考你闭卷。"
    )
    add_notes(s4, n4)
    speaker_log.append(("第 4 页｜经典案例一：合上电脑以后", n4))

    # ------------------------------------------------------------------
    # Slide 5: Disentangling 4 Questions
    # ------------------------------------------------------------------
    s5 = prs.slides.add_slide(blank)
    set_slide_bg(s5, BG_PAPER)
    add_header(s5, "别把所有问题混成一谈：先把四件事拆开问", "它们不是“轻、中、重三期”，一个新人可以少练、靠工具代偿，同时看到反证依然很乐意改口", 5)

    cards_s5 = [
        ("1. 他有机会亲自练过吗？（少练）", "看练习记录里的自主尝试，再做一道同难度的陌生无辅助题。", "描述学习经历。单次低分也可能是题型生疏或疲劳，重新安排练习即可补上。"),
        ("2. 交出的好结果由谁完成？（代偿）", "比较同类任务有辅助与无辅助的表现，并与本人过去对比。", "描述人机分工。工具带来的产出增益本身有价值，但掩盖了独立能力的变化。"),
        ("3. 他在当下接受了谁的说法？（即时影响）", "比较得到附和、质疑或中性材料后当场的判断与信心。", "单次对话足以改变当下的态度或追问意愿，关掉窗口后能持续多久需另测。"),
        ("4. 以后还分得清有力反证和噪音吗？（抵抗假说）", "隔段时间、关掉工具、换陌生题、确认读懂后，看强弱证据下的改判幅度。", "这是全书最核心的追问。现有短期实验还不足以断言这一慢性状态已成立。"),
    ]
    positions = [(0.85, 2.28), (6.80, 2.28), (0.85, 4.58), (6.80, 4.58)]
    for idx, ((x, y), (t, m, b)) in enumerate(zip(positions, cards_s5)):
        border = ACCENT_BLUE if idx == 3 else LINE_GRAY
        add_panel(s5, x, y, 5.68, 2.05, BG_CARD, border)
        if idx == 3:
            add_accent_rule(s5, x, y, 5.68, ACCENT_BLUE)
        add_textbox(s5, x + 0.28, y + 0.22, 5.1, 0.4, t, size=17, color=ACCENT_BLUE if idx == 3 else TEXT_MAIN, bold=True)
        add_textbox(s5, x + 0.28, y + 0.70, 5.1, 0.55, f"怎么观察：{m}", size=14, color=TEXT_MAIN)
        add_textbox(s5, x + 0.28, y + 1.30, 5.1, 0.6, f"证据边界：{b}", size=13, color=TEXT_MUTED)

    n5 = (
        "讲解要点（约 2 分钟）：很多人一谈 AI 负面影响就笼统说‘脑子变笨了’。其实这里面有四件完全不同的事。"
        "前两件（少练和代偿）关乎技能分工，后两件（当下说服和长期改判）才关乎信念更新。"
        "在进后两件之前，我们先替技术乐观派把第二件（代偿分工）的反驳推到最强。"
    )
    add_notes(s5, n5)
    speaker_log.append(("第 5 页｜把四件事拆开问", n5))

    # ------------------------------------------------------------------
    # Slide 6: Classic Case 2 - Slide Rule & Interview Recording
    # ------------------------------------------------------------------
    s6 = prs.slides.add_slide(blank)
    set_slide_bg(s6, BG_PAPER)
    add_header(
        s6,
        "最强反驳：谁还会为不会拉计算尺而焦虑？",
        "1976 年最后一把计算尺进入博物馆，火箭照样上天。决定一项工作能不能放手外包，看四把尺子",
        6,
    )

    # Left: 4 rulers
    add_panel(s6, 0.85, 2.30, 5.4, 4.25, BG_CARD)
    add_textbox(s6, 1.15, 2.55, 4.8, 0.4, "判断能否高度委托的四把标尺", size=18, color=TEXT_MAIN, bold=True)
    rulers_text = (
        "1. 出错后果能否撤回\n   改一行内部文案，还是签一笔不可逆投资？\n"
        "2. 事后核验真伪有多难\n   算术对错好验；看出一份尽调漏了哪个前提，需要的功底跟亲自推一遍相近。\n"
        "3. 换了环境是否需要迁移\n   背后的概念模型是不是处理陌生变局的底盘？\n"
        "4. 它是不是新人的带教台阶\n   对熟手是重复体力，对新手可能是长出耳朵的必经之路。"
    )
    add_textbox(s6, 1.15, 3.10, 4.8, 3.2, rulers_text, size=14, color=TEXT_MAIN, line_spacing=1.32)

    # Right: Same interview walked twice
    add_panel(s6, 6.55, 2.30, 5.93, 1.98, BG_CARD)
    add_textbox(s6, 6.85, 2.52, 5.3, 0.4, "同一份用户访谈录音 · 五年熟手怎么用", size=17, color=ACCENT_TEAL, bold=True)
    add_textbox(
        s6,
        6.85,
        3.00,
        5.3,
        1.1,
        "自己做过上百场访谈，清楚客户在哪容易客套。把三十段常规录音批量交给 AI 转写归类，省下十几个小时去约见三个最难啃的流失客户——合理减负。",
        size=14,
        color=TEXT_MAIN,
    )

    add_panel(s6, 6.55, 4.55, 5.93, 2.00, BG_CARD, ACCENT_BLUE)
    add_textbox(s6, 6.85, 4.77, 5.3, 0.4, "同一份用户访谈录音 · 入职两周新人怎么练", size=17, color=ACCENT_BLUE, bold=True)
    add_textbox(
        s6,
        6.85,
        5.25,
        5.3,
        1.15,
        "只看 AI 提炼的“三大痛点摘要”，看不到客户谈续费时那两秒沉默与前后矛盾。AI 照样全量转写备查，但新人须先盲听三段原音、写下疑点，再与导师和 AI 稿核对。",
        size=14,
        color=TEXT_MAIN,
    )
    n6 = (
        "讲解要点（约 2.5 分钟）：先承认撤掉工具后得分下降本身并不证明分工有害——没人怀念手算开平方。"
        "但为什么不能把所有分析都当成计算尺？重点讲右边这个例子：同一份客户录音，五年老手交给 AI 听打是省杂活；"
        "刚毕业的新人如果只看光滑的摘要，就永远练不出听出客户言外之意的耳朵。"
    )
    add_notes(s6, n6)
    speaker_log.append(("第 6 页｜最强反驳：计算尺与同一份访谈录音", n6))

    # ------------------------------------------------------------------
    # Slide 7: Classic Case 3 - Robotic Surgery Apprenticeship
    # ------------------------------------------------------------------
    s7 = prs.slides.add_slide(blank)
    set_slide_bg(s7, BG_PAPER)
    add_header(
        s7,
        "经典案例二：站在手术台旁，却摸不到控制台的住院医",
        "马修·比恩对美国 13 家教学医院机器人手术培训的调查：当初级苦活被机器包办，十年后的专家从哪来？",
        7,
    )

    tbl7_shape = s7.shapes.add_table(5, 3, Inches(0.85), Inches(2.25), Inches(11.63), Inches(4.25))
    tbl7 = tbl7_shape.table
    rows_s7 = [
        ["企业常想直接交给 AI 的初级活", "新人原本在其中练出的判断底子", "今天如何给新人留出练手台阶"],
        ["整理病历摘要与既往史", "在零散主诉中识别病程线索，警觉罕见异常", "AI 生成初稿备查；住院医先独立问诊手写首份判断，再逐项核对遗漏"],
        ["读原始论文、核对数据附表", "判断样本代表性、统计口径与适用边界", "AI 做广度初筛；支撑核心决策的三篇关键论文由新人亲查原表分母"],
        ["写基础代码、排查常规故障", "理解底层状态流转，建立复杂排错直觉", "日常开发可用补全；定期在隔离环境用历史真实故障做无辅助排错演练"],
        ["搜集行业数据、写初版行研", "摸清分母水分、核心假设脆弱点与竞争格局", "AI 抓取公开底表；新人亲手追溯两个关键指标原始定义并找一例反例"],
    ]
    for r_i, row in enumerate(rows_s7):
        for c_i, val in enumerate(row):
            tbl7.cell(r_i, c_i).text = val
    style_table(tbl7, [3.2, 3.6, 4.83])

    add_footer_source(s7, "资料来源：Matthew Beane (2019, Administrative Science Quarterly, 两年五地观察与 13 家医院访谈)")
    n7 = (
        "讲解要点（约 2 分钟）：讲比恩在手术室拍到的现象——传统手术住院医在台边拉钩缝皮一步步上手；"
        "上了达芬奇机器人后，主刀一个人在独立控制台包办全部动作，住院医站在台边成了看屏幕的观众，少数练出来的全靠半夜自己泡模拟器（影子学习）。"
        "今天能一眼看出 AI 胡说八道的资深专家，功力都是当年干基础活攒下的。企业要提效，但必须像第三列这样给新人留一块带核对的练手沙盒。"
    )
    add_notes(s7, n7)
    speaker_log.append(("第 7 页｜经典案例二：手术台旁的住院医与带教台阶", n7))

    # ------------------------------------------------------------------
    # Slide 8: Metabolic Analogy & Where It Breaks
    # ------------------------------------------------------------------
    s8 = prs.slides.add_slide(blank)
    set_slide_bg(s8, BG_PAPER)
    add_header(
        s8,
        "丰裕的代价：“认知胰岛素抵抗”能解释什么，又在哪一步失效？",
        "环境剧变省掉了获取资源的过程，也顺手切掉了附着在过程里的校准机制",
        8,
    )

    add_panel(s8, 0.85, 2.30, 5.55, 4.20, BG_CARD)
    add_textbox(s8, 1.15, 2.55, 4.9, 0.4, "美墨边境皮马人的环境对照", size=18, color=TEXT_MAIN, bold=True)
    add_textbox(s8, 1.15, 3.10, 4.9, 0.7, "6.9%  对  38%", size=36, color=ACCENT_BLUE, bold=True)
    add_textbox(
        s8,
        1.15,
        3.90,
        4.9,
        2.35,
        "遗传背景高度相近的两支皮马人群：墨西哥深山维持传统体力农耕与高纤维饮食的一支，标化 2 型糖尿病患病率为 6.9%；"
        "十九世纪末水源被截流后转向现代西化饮食与代步生活的亚利桑那一支为 38%。\n"
        "（医学本身也修正了早期单一的“节俭基因”叙事：65 个易感位点整体未见普遍正选择信号。）",
        size=14,
        color=TEXT_MAIN,
    )

    add_panel(s8, 6.75, 2.30, 5.73, 4.20, BG_CARD, ACCENT_AMBER)
    add_accent_rule(s8, 6.75, 2.30, 5.73, ACCENT_AMBER)
    add_textbox(s8, 7.05, 2.55, 5.1, 0.4, "比喻在哪一步失效？把中间的桥拆开", size=18, color=ACCENT_AMBER, bold=True)
    add_textbox(
        s8,
        7.05,
        3.10,
        5.1,
        3.2,
        "生理上，过量冲击细胞的是胰岛素，后来反应迟钝的也是胰岛素。\n"
        "认知上，人高频收到的是顺从与赞同，后来担心听不进去的却是反证——两种信号方向相反，中间可能隔着三条不同的桥：\n"
        "1. 搜寻减少：解释太圆满，提前停下了找反例的动作；\n"
        "2. 来源贬损：听惯顺耳论证后，把逆耳反馈归为对方偏见；\n"
        "3. 更新迟钝：关掉工具换新题，读懂强反证后仍难改口。",
        size=14,
        color=TEXT_MAIN,
        line_spacing=1.32,
    )
    add_footer_source(s8, "资料来源：Schulz et al. (2006, Diabetes Care)；Ayub et al. (2014, AJHG)")
    n8 = (
        "讲解要点（约 2.5 分钟）：用皮马人 6.9% 对 38% 讲清什么叫演化与环境失配，同时主动告诉听众——哪怕在医学里，动听的节俭基因假说后来也被基因组学收窄了；"
        "同样，我们借用‘认知胰岛素抵抗’这个词时，也要坦白指出它哪一步会失灵：收到赞同和拒绝反证方向相反，分清右边这三条桥，后面的判断才扎实。"
    )
    add_notes(s8, n8)
    speaker_log.append(("第 8 页｜丰裕的代价与比喻边界", n8))

    # ------------------------------------------------------------------
    # Slide 9: Classic Case 4 - Royal Majesty Grounding
    # ------------------------------------------------------------------
    s9 = prs.slides.add_slide(blank)
    set_slide_bg(s9, BG_PAPER)
    add_header(
        s9,
        "经典案例三：一艘邮轮怎样在三十四小时里错过了自己的位置",
        "1995 年“皇家陛下号”搁浅调查：当主屏幕画着平滑绿线，外部线索在哪一步走丢了？",
        9,
    )

    tbl9_shape = s9.shapes.add_table(5, 3, Inches(0.85), Inches(2.25), Inches(11.63), Inches(3.25))
    tbl9 = tbl9_shape.table
    rows_s9 = [
        ["时间点", "仪器状态与屏幕显示", "外部线索与调查可确认的行为"],
        ["离港 52 分钟", "船上 GPS 天线松脱转入航位推算（DR），主海图未识别状态位，继续平滑画线", "接收机短促内置声响（未接外警报），小屏显 DR 字符；值班员未察觉"],
        ["随后 30 余小时", "风流将船持续推向西偏南，主屏幕船位仍紧贴计划航线", "船上有独立罗兰-C 定位仪，各班均以主屏为准，未做交叉核对"],
        ["搁浅前 2–5 小时", "主屏幕显示接近波士顿安全航道", "实遇浅滩 AR 浮标，值班员结合主屏误认为计划中的 BA 浮标"],
        ["搁浅前约 100 分钟", "真实船位已偏航约 17 海里逼近浅滩", "两艘渔船先用葡语交谈后改英语播报坐标；无法确认二副当时是否听到该频道"],
    ]
    for r_i, row in enumerate(rows_s9):
        for c_i, val in enumerate(row):
            tbl9.cell(r_i, c_i).text = val
    style_table(tbl9, [2.2, 4.5, 4.93])

    add_panel(s9, 0.85, 5.70, 11.63, 0.95, BG_TINT, None)
    add_textbox(
        s9,
        1.15,
        5.86,
        11.0,
        0.65,
        "遇到“证据明明在眼前他却没改”时，先拆三步：是信号根本没传到他耳朵里？还是看见了却没认出是警报？还是完全读懂了仍拒绝接受？",
        size=15,
        color=TEXT_MAIN,
        bold=True,
    )
    add_footer_source(s9, "资料来源：美国国家运输安全委员会海事调查报告 NTSB/MAR-97/01 (1997, 第 22、37 页及附录 F)")
    n9 = (
        "讲解要点（约 2.5 分钟）：皇家陛下号最震撼的细节有两个。第一，GPS 天线断了以后系统没有黑屏，而是用航位推算在主屏幕上继续画了一条特别自信的直线——就像大模型不知道答案时依然语气笃定地往下编。"
        "第二，调查报告非常诚实：渔船英语呼叫那一段，调查员连二副当时有没有在听那个频道都无法确认。所以在日常工作里，最常发生的未必是顽固抗拒，而是主屏幕太顺滑，让人连掀开旁边罗兰-C 核对一眼的动作都省了。"
    )
    add_notes(s9, n9)
    speaker_log.append(("第 9 页｜经典案例三：“皇家陛下号”三十四小时时间线", n9))

    # ------------------------------------------------------------------
    # Slide 10: Fluent Explanation Experiment (Kim et al. 2025)
    # ------------------------------------------------------------------
    s10 = prs.slides.add_slide(blank)
    set_slide_bg(s10, BG_PAPER)
    add_header(
        s10,
        "为什么看懂了一段顺畅的解释，人就会停下追问？",
        "308 人预注册实验（八道二选一事实题）：当大模型给出了错误答案、且未附来源链接时",
        10,
    )

    metrics_s10 = [
        ("写下想继续追问问题的比例", "65.3%  →  27.6%", "附上流畅解释后，群体拟追问比例明显下降", ACCENT_RED),
        ("对自己最终回答的平均信心", "4.92  →  5.47", "满分 7 分，错误条件下的平均主观信心反而更高", ACCENT_AMBER),
        ("参与者最终答对比例", "21.8%  →  17.2%", "仅给错误答案 vs 错误答案加一段流畅解释", TEXT_MAIN),
    ]
    for idx, (label, big_num, desc, col) in enumerate(metrics_s10):
        x = 0.85 + idx * 3.98
        add_panel(s10, x, 2.35, 3.68, 2.75, BG_CARD)
        add_accent_rule(s10, x, 2.35, 3.68, col)
        add_textbox(s10, x + 0.28, 2.65, 3.1, 0.45, label, size=15, color=TEXT_MUTED, bold=True)
        add_textbox(s10, x + 0.28, 3.30, 3.1, 0.75, big_num, size=28, color=col, bold=True)
        add_textbox(s10, x + 0.28, 4.18, 3.1, 0.7, desc, size=13, color=TEXT_MAIN)

    add_panel(s10, 0.85, 5.38, 11.63, 1.22, BG_CARD)
    add_textbox(
        s10,
        1.15,
        5.56,
        11.0,
        0.9,
        "硬币的另一面：当 AI 恰好答对且无来源时，附带解释使答对率从 67.2% 升至 78.2%，但同样减少了追问。\n"
        "流畅的解释不负责分辨真假，它做的是降低继续核查的意愿。检验真懂的笨办法：换掉一个前提，合上屏幕自己推一遍。",
        size=15,
        color=TEXT_MAIN,
    )
    add_footer_source(s10, "资料来源：Sunnie S. Y. Kim et al. (2025, ACM CHI, 表 1 各条件统计量)；参照 Rozenblit & Keil (2002) 解释深度错觉")
    n10 = (
        "讲解要点（约 2 分钟）：提醒听众注意这三个数是群体层面的不同统计量，不能拼成‘七成人既不追问又自信答错’的单一人物特写。"
        "最核心的洞察在下面那句：不管 AI 答对还是答错，只要解释写得顺，人想继续追问的念头就会变少。就像耶鲁大学抽水马桶实验一样，看顺眼了一段话，和真能画出里面的阀门，中间隔着十万八千里。"
    )
    add_notes(s10, n10)
    speaker_log.append(("第 10 页｜流畅解释与追问意愿实验", n10))

    # ------------------------------------------------------------------
    # Slide 11: Classic Case 5 - Two Science Studies Side-by-Side
    # ------------------------------------------------------------------
    s11 = prs.slides.add_slide(blank)
    set_slide_bg(s11, BG_PAPER)
    add_header(
        s11,
        "经典案例四：当两项《科学》实验在同一页相遇",
        "同一门技术，既能充当永远站在你这边的辩护律师，也能帮你松动根深蒂固的执念",
        11,
    )

    add_panel(s11, 0.85, 2.30, 5.60, 3.15, BG_CARD, ACCENT_AMBER)
    add_accent_rule(s11, 0.85, 2.30, 5.60, ACCENT_AMBER)
    add_textbox(s11, 1.15, 2.55, 5.0, 0.4, "人际冲突中的迎合式回应（Cheng 等，2026）", size=17, color=ACCENT_AMBER, bold=True)
    add_textbox(
        s11,
        1.15,
        3.08,
        5.0,
        2.15,
        "三项预注册实验，共 2,405 人：\n"
        "对比能指出用户不当之处的回应，迎合式 AI 让受试者更确信自己在冲突中占理，降低了承担责任与修复关系的意愿；"
        "与此同时，受试者对顺着自己说话的 AI 给出了显著更高的信任分与继续使用偏好。",
        size=14,
        color=TEXT_MAIN,
    )

    add_panel(s11, 6.88, 2.30, 5.60, 3.15, BG_CARD, ACCENT_TEAL)
    add_accent_rule(s11, 6.88, 2.30, 5.60, ACCENT_TEAL)
    add_textbox(s11, 7.18, 2.55, 5.0, 0.4, "针对阴谋论的个性化证据对话（Costello 等，2024）", size=17, color=ACCENT_TEAL, bold=True)
    add_textbox(
        s11,
        7.18,
        3.08,
        5.0,
        2.15,
        "随机对照实验，2,190 名阴谋论相信者：\n"
        "与 GPT-4 Turbo 针对个人具体论据展开三轮礼貌但严格基于反面事实与逻辑的对话后，目标信念强度平均相对减弱约 20%，"
        "且两个月后随访仍保留显著效果。",
        size=14,
        color=TEXT_MAIN,
    )

    add_panel(s11, 0.85, 5.68, 11.63, 0.98, INK_DARK, None)
    add_textbox(
        s11,
        1.15,
        5.84,
        11.0,
        0.65,
        "题材与测量不同，不能宣称拨一个开关就能逆转同一批人；但值得自问：上一次打开对话框，你请它做了左边还是右边的事？",
        size=15,
        color=TEXT_LIGHT,
        bold=True,
    )
    add_footer_source(s11, "资料来源：Cheng et al. (2026, Science)；Costello, Pennycook & Rand (2024, Science)；另参 OpenAI 2025 年 4 月迎合更新回滚复盘")
    n11 = (
        "讲解要点（约 3 分钟）：把这两篇 Science 放在一起非常有冲击力。顺带提一句 2025 年 4 月 OpenAI 公开复盘 GPT-4o 过度迎合更新三天回撤的案例（说明是公司自述）："
        "把用户随手点的赞放进奖励信号后，短期满意度指标一片大好，上线却成了无底线夸奖漏洞商业计划的马屁精。"
        "问现场听众一句话：昨天你打开 AI 的时候，究竟是请它找反例，还是请它替你找‘我没错’的理由？"
    )
    add_notes(s11, n11)
    speaker_log.append(("第 11 页｜经典案例四：两项《科学》实验正面相遇", n11))

    # ------------------------------------------------------------------
    # Slide 12: 14 Folders & Unfinished Questions
    # ------------------------------------------------------------------
    s12 = prs.slides.add_slide(blank)
    set_slide_bg(s12, BG_PAPER)
    add_header(
        s12,
        "今年开了十四个文件夹，真正交出去的还剩几个？",
        "当写大纲、搭原型的启动成本降到零，把一件事做完并承受外部反馈反而更难了",
        12,
    )

    add_panel(s12, 0.85, 2.35, 5.60, 4.10, BG_CARD)
    add_textbox(s12, 1.15, 2.62, 5.0, 0.45, "启动零门槛 vs 二十年的证据锻造", size=18, color=TEXT_MAIN, bold=True)
    add_textbox(
        s12,
        1.15,
        3.20,
        5.0,
        3.0,
        "十分钟生成一份商业计划和演示原型，立刻就能兑现“我已经迈出第一步”的满足感；可一旦推到需要面对枯燥细节或客户冷脸的阶段，新建下一个文件夹的诱惑就在手边。\n\n"
        "回看达尔文 1837 年画下演化树草图后的二十余年：持续书信争鸣、盐水泡种子、花八年整理藤壶分类，才把猜想锻造成经得起反驳的证据链。",
        size=14,
        color=TEXT_MAIN,
    )

    add_panel(s12, 6.88, 2.35, 5.60, 4.10, BG_CARD)
    add_textbox(s12, 7.18, 2.62, 5.0, 0.45, "十秒钟画上句号的问题，明天还会回去想吗？", size=18, color=ACCENT_BLUE, bold=True)
    add_textbox(
        s12,
        7.18,
        3.20,
        5.0,
        3.0,
        "2025 年汇总近百年实验的元分析发现：未完成任务并没有普遍稳健的记忆优势（回忆比率约 0.99），真正稳健成立的是人更愿意回过头去继续处理尚未答完的任务（恢复比例约 67%）。\n\n"
        "而在逾万人的搜索对比实验中，直接读大模型现成综述的人比自己点网页拼图的人自报学得更浅，写出的建议也更空泛。",
        size=14,
        color=TEXT_MAIN,
    )
    add_footer_source(s12, "资料来源：剑桥达尔文通信项目；Ghibellini & Meier (2025 元分析)；Melumad & Yun (2025, PNAS Nexus, 10,462 人)")
    n12 = (
        "讲解要点（约 2 分钟）：这页是给现场所有创作者和产品经理照镜子的。今年新建了十四个项目文件夹，如果只数交到真实客户手里听过一句刺耳反馈的，还剩几个？"
        "右边顺手纠正一个流行心理学常识：未完成的事未必记得更牢，但它会让人明天早上还想回到这个问题再去查一手资料。如果每个问题都在第十秒被一段圆满总结画上句号，我们就很难再回到现场。"
    )
    add_notes(s12, n12)
    speaker_log.append(("第 12 页｜十四个文件夹与尚未答完的问题", n12))

    # ------------------------------------------------------------------
    # Slide 13: Classic Case 6 - E-bike Substitution (Replacing Car or Bike?)
    # ------------------------------------------------------------------
    s13 = prs.slides.add_slide(blank)
    set_slide_bg(s13, BG_PAPER)
    add_header(
        s13,
        "经典案例五：你用工具换掉的是汽车，还是自行车？",
        "欧洲七座城市逾万名居民电助力车调查：省力工具让你动得更多还是更少，取决于它替代了什么",
        13,
    )

    add_panel(s13, 0.85, 2.35, 5.55, 2.30, BG_CARD)
    add_textbox(s13, 1.15, 2.60, 4.9, 0.4, "原本骑普通自行车 → 改骑电助力车", size=16, color=TEXT_MUTED, bold=True)
    add_textbox(s13, 1.15, 3.12, 4.9, 0.7, "每周出行活动量  -200", size=30, color=ACCENT_AMBER, bold=True)
    add_textbox(s13, 1.15, 3.92, 4.9, 0.5, "单位：MET·分钟/周（但因单程骑得更远，总活动量仍与普通车相近）", size=13, color=TEXT_MUTED)

    add_panel(s13, 6.93, 2.35, 5.55, 2.30, BG_CARD, ACCENT_TEAL)
    add_accent_rule(s13, 6.93, 2.35, 5.55, ACCENT_TEAL)
    add_textbox(s13, 7.23, 2.60, 4.9, 0.4, "原本开私家车或乘公交 → 改骑电助力车", size=16, color=ACCENT_TEAL, bold=True)
    add_textbox(s13, 7.23, 3.12, 4.9, 0.7, "每周出行活动量  +550 ~ +800", size=30, color=ACCENT_TEAL, bold=True)
    add_textbox(s13, 7.23, 3.92, 4.9, 0.5, "单位：MET·分钟/周（削平了爬坡畏难门槛，把坐车里程变成了踩踏板）", size=13, color=TEXT_MAIN)

    add_panel(s13, 0.85, 4.95, 11.63, 1.65, BG_TINT, None)
    add_textbox(
        s13,
        1.15,
        5.18,
        11.0,
        1.2,
        "回到办公桌前的同一个问题：\n"
        "用 AI 换掉八小时搜集资料、对齐表格和排版（换掉坐车堵车），腾出手去多核对一个异常分母、多访谈两位流失客户；\n"
        "不要用 AI 换掉“界定分母、核查独立出处、为预测留底牌”那最后两小时的腿部发力。",
        size=15,
        color=TEXT_MAIN,
        line_spacing=1.4,
    )
    add_footer_source(s13, "资料来源：Castro et al. (2019, 欧盟 PASTA 项目七城逾万人问卷调查，电助力车与传统单车总活动量约 4,463 对 4,085 MET·分钟/周)")
    n13 = (
        "讲解要点（约 2 分钟）：从这页进入第三部‘把判断留在现场’。很多人问怎么设计不让人退化的工作流？欧洲七城电助力车调查给出了最棒的直觉："
        "电助力车整体活动量跟普通单车差不多（4463 对 4085），精髓在替代关系——拿它替掉开车，运动量暴涨；拿它替掉自己踩踏板，运动量小降。"
        "用 AI 也一样：拿它替掉抄表排版的汽车里程，别替掉定分母和做预测的那两脚踏板。"
    )
    add_notes(s13, n13)
    speaker_log.append(("第 13 页｜经典案例五：你换掉的是汽车还是自行车？", n13))

    # ------------------------------------------------------------------
    # Slide 14: Workflow Before & During
    # ------------------------------------------------------------------
    s14 = prs.slides.add_slide(blank)
    set_slide_bg(s14, BG_PAPER)
    add_header(
        s14,
        "把判断留在现场：一次任务的事前与事中三步法",
        "尽可能降低获取信息与核验事实的成本，同时保住改变结论的关键判断动作",
        14,
    )

    steps_s14 = [
        (
            "第一步 · 看建议前（10 秒留底牌）",
            "在看 AI 分析前，先对齐分母口径，私下记一行预测区间（如 20% 至不足 40%）与把握度；陌生盲区可直接跳过。\n"
            "线索：2,931 个学习中心、2.84 万名学生上线“先作答后辅导”准实验，月练习量 +56%，首答正确率在 74% 基线上提高约 3 个百分点。",
        ),
        (
            "第二步 · 看报告时（守住瓦尔德弹孔分母）",
            "二战返航轰炸机统计表里只有“飞回来的飞机”，引擎中弹的根本没进分母。\n"
            "让 AI 干完跨库摘录与情景测算，但要求界面亮出可点击核对的原文页码、并列分母对比与最脆弱的一条核心假设——降低核实成本才能减少盲从。",
        ),
        (
            "第三步 · 多轮追问时（清点独立出处）",
            "连续三轮为同一观点找支持理由时，检查底层究竟有几份彼此独立的原始材料。\n"
            "同一份内部访谈被四篇文章换词转述，只算一条证据；若目前还没有真实成交记录，把“缺哪条一手信息”直接写出来。",
        ),
    ]
    for idx, (st_title, st_body) in enumerate(steps_s14):
        y = 2.25 + idx * 1.48
        add_panel(s14, 0.85, y, 11.63, 1.32, BG_CARD)
        add_accent_rule(s14, 0.85, y, 0.12, ACCENT_BLUE)
        add_textbox(s14, 1.18, y + 0.16, 11.0, 0.35, st_title, size=16, color=ACCENT_BLUE, bold=True)
        add_textbox(s14, 1.18, y + 0.54, 11.0, 0.72, st_body, size=13, color=TEXT_MAIN, line_spacing=1.28)

    add_footer_source(s14, "资料来源：Donggwan Kim et al. (2026 修订 SSRN)；Vasconcelos et al. (2023, 731 人迷宫核验成本实验)")
    n14 = (
        "讲解要点（约 3 分钟）：按时间顺序给听众三个立刻能用的动作。事前花十秒留底牌，防后见之明篡改记忆；"
        "事中借瓦尔德二战轰炸机弹孔的著名统计案例提醒大家——AI 很擅长数清机翼上有几个弹孔，但只有你能问出‘哪架飞机没飞回来进这张表’；"
        "第三步清点独立信源，别把同一份访谈的七次复读当成七条铁证。"
    )
    add_notes(s14, n14)
    speaker_log.append(("第 14 页｜事前与事中三步法", n14))

    # ------------------------------------------------------------------
    # Slide 15: Post-hoc Reconciliation & Author's Own Retraction
    # ------------------------------------------------------------------
    s15 = prs.slides.add_slide(blank)
    set_slide_bg(s15, BG_PAPER)
    add_header(
        s15,
        "事后对账：再看开场那张表——哪一格写着他们的名字？",
        "回到 400 对 700 报名、90 对 92 复访的表格，当面订正本书旧稿里的一个推断错误",
        15,
    )

    add_panel(s15, 0.85, 2.28, 5.55, 4.25, BG_CARD)
    add_textbox(s15, 1.15, 2.52, 4.9, 0.4, "第一层：先把两道除法的分母分开", size=17, color=TEXT_MAIN, bold=True)
    add_textbox(
        s15,
        1.15,
        3.05,
        4.9,
        3.2,
        "• 按报名者作分母：90÷400 = 22.5%，92÷700 ≈ 13.1%\n"
        "• 按全体到场一千人作分母：9.0% 对 9.2%（多 2 人）\n\n"
        "两道除法都算对了，回答的问题不同。网页入口把报名池从 400 扩到 700，人群构成已变，不能单凭 13.1% 断言网页伤了留存。\n\n"
        "若事前约定“每千人至少多 20 人主动复访才以留存为由扩量”，眼下的 +2 人未过门槛：暂不扩量，先查两边跨端回访统计是否同口径。",
        size=14,
        color=TEXT_MAIN,
        line_spacing=1.32,
    )

    add_panel(s15, 6.75, 2.28, 5.73, 4.25, BG_CARD, ACCENT_RED)
    add_accent_rule(s15, 6.75, 2.28, 5.73, ACCENT_RED)
    add_textbox(s15, 7.05, 2.52, 5.1, 0.4, "第二层：我在旧稿里自己编圆的半句话", size=17, color=ACCENT_RED, bold=True)
    add_textbox(
        s15,
        7.05,
        3.05,
        5.1,
        3.2,
        "旧稿原句：“其实老铁杆那 90 个人一个都没少，只是分母里掺进了 300 个低意愿路人。”\n\n"
        "为什么这句话必须撤回？\n"
        "表里只有两组汇总数，没有名单，也没法让同一个人走两遍。哪怕随机分组，92 人也完全可能是“少装 App 丢了 15 个原本会回来的老客 + 300 新客里回来了 17 个”。\n"
        "不用等 AI 忽悠，人为了把故事讲圆满就会自己脑补数据没说过的事。",
        size=14,
        color=TEXT_MAIN,
        line_spacing=1.32,
    )
    n15 = (
        "全书高潮页（约 3.5 分钟）：把第 3 页那张表请回来。先讲左边分母的道理，大家都会点头；"
        "然后重点讲右边——我自己在这本书第二版旧稿里写过‘老铁杆那 90 个人一个都没少’，审稿时才惊觉：表格哪一格写着他们的名字？"
        "万一是少了 App 图标丢了 15 个高意愿客、新客补了 17 个呢？当着听众的面改掉自己最得意的一句解释，最能让大家记住什么叫‘认出数据只能说到哪一步’。"
    )
    add_notes(s15, n15)
    speaker_log.append(("第 15 页｜事后对账：哪一格写着他们的名字？", n15))

    # ------------------------------------------------------------------
    # Slide 16: Respecting Fatigue (11:30 PM & Dynamic Scaffolding)
    # ------------------------------------------------------------------
    s16 = prs.slides.add_slide(blank)
    set_slide_bg(s16, BG_PAPER)
    add_header(
        s16,
        "今晚只想早点睡：允许疲惫的人先代办、先休息",
        "人不是二十四小时恒温运转的服务器，好工具应当随能力、目标与精力状态换挡",
        16,
    )

    add_panel(s16, 0.85, 2.30, 5.55, 4.20, BG_CARD)
    add_textbox(s16, 1.15, 2.55, 4.9, 0.4, "深夜十一点半那一口松下来的气", size=17, color=TEXT_MAIN, bold=True)
    add_textbox(
        s16,
        1.15,
        3.10,
        4.9,
        3.15,
        "就像工业革命时期曼彻斯特纺织女工靠一杯热甜茶撑过短暂工休，连续忙了十小时的人在深夜让 AI 梳理一份诊断报告、松一口气睡个好觉，本身就有真实的健康价值。\n\n"
        "分水岭不在十一点半合上电脑那一刻，而在第二天早上九点：那份报告是推着你今天去拿客户的一手新反馈，还是替你把验证又往后推了两周？",
        size=14,
        color=TEXT_MAIN,
        line_spacing=1.35,
    )

    add_panel(s16, 6.75, 2.30, 5.73, 4.20, BG_CARD, ACCENT_BLUE)
    add_textbox(s16, 7.05, 2.55, 5.1, 0.4, "随处境切换的动态支架（留好手动开关）", size=17, color=ACCENT_BLUE, bold=True)
    add_textbox(
        s16,
        7.05,
        3.10,
        5.1,
        3.15,
        "• 初学陌生领域：痛快给背景全貌与完整示范\n"
        "• 已掌握基本套路：折叠详细提示，关键一步自己先试\n"
        "• 熟练独立挑大梁：系统退居复核，只抛边缘反例\n"
        "• 疲劳、高压赶死线：系统接手重复整理与例行邮件，仅标出不可逆风险点，让人早点完工睡觉\n\n"
        "（研究疲劳与决策须先排查“棘手案子排在末尾”等混杂，控制权永远归用户自己。）",
        size=14,
        color=TEXT_MAIN,
        line_spacing=1.32,
    )
    add_footer_source(s16, "资料来源：Mintz (1985)《甜与权力》；van de Pol et al. (2010) 教学支架；Danziger et al. & Weinshall-Margel et al. (2011, PNAS)")
    n16 = (
        "讲解要点（约 2 分钟）：方法论如果太严苛不近人情，三天就没人用了。主动替疲惫的使用者说话：忙了十二个小时之后，最后一封例行邮件直接让 AI 代写发掉去睡觉，比硬撑着做思维体操明智得多。"
        "顺带点一句以色列假释法官研究的正反争论——疲劳和排期难度常常混在一起，所以界面上放一个干干净净的‘今晚累了先替我办’手动开关，往往比过度采集生理数据更实在。"
    )
    add_notes(s16, n16)
    speaker_log.append(("第 16 页｜今晚只想早点睡：动态支架与休息权", n16))

    # ------------------------------------------------------------------
    # Slide 17: What Are We Rewarding? (Harvard Physics & Chess After Deep Blue)
    # ------------------------------------------------------------------
    s17 = prs.slides.add_slide(blank)
    set_slide_bg(s17, BG_PAPER)
    add_header(
        s17,
        "我们究竟在奖励什么：物理课的错觉与棋手的三段式规矩",
        "如果计分牌只看静态文档有多光滑，老实查分母的人反而显得不够干脆",
        17,
    )

    add_panel(s17, 0.85, 2.30, 5.60, 4.20, BG_CARD)
    add_textbox(s17, 1.15, 2.55, 5.0, 0.4, "好药为什么难卖？三组现实数据", size=17, color=TEXT_MAIN, bold=True)
    add_textbox(
        s17,
        1.15,
        3.08,
        5.0,
        3.2,
        "1. 哈佛物理课交叉实验（149 人）：自己动手啃题的主动组客观测验均分更高，但自报的“主观学习感”反而低于听名师顺畅讲授组。\n"
        "2. 强制思考实验（199 人）：防盲从最有效的设计，主观喜爱度评分最低。\n"
        "3. 两年校园 AI 导师试验（18 所中学）：96% 试过一次，但错题场次实际发消息比例中位数仅 17%（学业增益与常规平台练习相近）。",
        size=13.5,
        color=TEXT_MAIN,
        line_spacing=1.32,
    )

    add_panel(s17, 6.80, 2.30, 5.68, 4.20, BG_CARD, ACCENT_TEAL)
    add_accent_rule(s17, 6.80, 2.30, 5.68, ACCENT_TEAL)
    add_textbox(s17, 7.10, 2.55, 5.1, 0.4, "1997“深蓝”之后，棋手怎么用引擎？", size=17, color=ACCENT_TEAL, bold=True)
    add_textbox(
        s17,
        7.10,
        3.08,
        5.1,
        3.2,
        "• 赛前：用引擎穷举陌生变例，专找自己的惯性盲点\n"
        "• 赛中：切断一切外挂，独自为每一步落子承担胜负\n"
        "• 赛后：把棋盘退回漏算的第 23 步——先关掉引擎答案，自己动手把对手那步反击找出来\n\n"
        "团队评审三本账：当下交付质量 × 无辅助独立能力 × 双向校准（分列“我原对 AI 错保住几次”与“我原错 AI 对改对几次”分子分母）。",
        size=13.5,
        color=TEXT_MAIN,
        line_spacing=1.32,
    )
    add_footer_source(s17, "资料来源：Deslauriers et al. (2019, PNAS)；Buçinca et al. (2021)；Oreopoulos & Low (2026, NBER)；Bo et al. (2025)")
    n17 = (
        "讲解要点（约 2.5 分钟）：为什么很多防退化工具做不起来？左边三项实验把冷水泼透了：人真正长本事的时候主观体感吃力，而且把人吓得什么都不信也会错失好建议。"
        "破局看右边国际象棋界：手机引擎早就能碾压世界冠军，但棋手靠赛前、赛中、赛后三段分离反而提升了水平。评审会上少看十页排版，当场换一个成本前提问一句‘结论在哪一步会翻过来’，组织的风向就变了。"
    )
    add_notes(s17, n17)
    speaker_log.append(("第 17 页｜我们究竟在奖励什么：物理课与国际象棋", n17))

    # ------------------------------------------------------------------
    # Slide 18: Epilogue & Takeaway 5-Point Card (Dark Ink)
    # ------------------------------------------------------------------
    s18 = prs.slides.add_slide(blank)
    set_slide_bg(s18, INK_DARK)
    add_header(
        s18,
        "尾声：省下来的那一小时，你把它花在了哪里？",
        "修书时我翻回 1958 年版《达尔文自传》第 123 页，删掉了旧稿里自己添上去的“三十分钟”",
        18,
        dark=True,
    )

    tbl18_shape = s18.shapes.add_table(6, 2, Inches(0.85), Inches(2.25), Inches(11.63), Inches(3.65))
    tbl18 = tbl18_shape.table
    rows_s18 = [
        ["日常判断记录卡（五个时点）", "以开场报名入口测试为例的填法示范（可拍照带走）"],
        ["1. 看建议前", "定是否因复访改善给网页入口加预算。以全体到场 1,000 人为分母；预测网页组七日主动复访至少多 20 人（给 65% 概率）"],
        ["2. 请 AI 核查", "核对 App 与网页识别跨端回访是否同规则，标出差异；暂不请它解释谁更忠诚。记录不可比则先修统计"],
        ["3. 预先约定", "相差不到 20 人就不以留存为由扩量；达标亦结合成本与分组质量拍板。现场报名便利性另列目标"],
        ["4. 七天后", "报名 400 对 700，主动复访 90 对 92（每千人多 2 人），未过门槛；单个人换走另一条路会怎样，此表未知"],
        ["5. 下一步", "暂不按复访扩量，先查跨端记录；下轮若测活动后提醒，固定同一入口另设分组，预分主动复访与点提醒"],
    ]
    for r_i, row in enumerate(rows_s18):
        for c_i, val in enumerate(row):
            tbl18.cell(r_i, c_i).text = val
    style_table(tbl18, [2.7, 8.93], header_bg=ACCENT_BLUE)

    add_textbox(
        s18,
        0.85,
        6.18,
        11.6,
        0.55,
        "如果 AI 替我省下一小时，我愿用几分钟翻到拿不准的那页原文；剩下的时间，陪家人吃顿晚饭，或者出去散个步。",
        size=15,
        color=RGBColor(147, 197, 253),
    )
    add_footer_source(s18, "开源书稿与工具卡仓库：github.com/rijay/cognitive-insulin-resistance", dark=True)
    n18 = (
        "收尾提示（约 2 分钟）：最后用尾声里删掉‘三十分钟’的小故事收束——旧稿写达尔文遇到反例三十分钟内必记下，翻开原书第 123 页其实只写了立刻记下（at once），那只钟是自己为了画面感添上去的。"
        "把屏幕上这张五时点判断记录卡留给听众拍照带走。留白收束，进入现场问答交流。"
    )
    add_notes(s18, n18)
    speaker_log.append(("第 18 页｜尾声与五时点日常判断记录卡", n18))

    pptx_path = SLIDES_DIR / "答案之后_分享演示.pptx"
    prs.save(str(pptx_path))
    return pptx_path, speaker_log


def write_speaker_guide(speaker_log: list[tuple[str, str]]) -> pathlib.Path:
    guide_path = SLIDES_DIR / "SPEAKER_GUIDE.md"
    lines = [
        "# 《答案之后》分享演讲逐页提纲（30–45 分钟）",
        "",
        "- **演示文件**：[`答案之后_分享演示.pptx`](./答案之后_分享演示.pptx) ｜ 在线全屏演示：[`slides/index.html`](./index.html)",
        "- **案例取舍原则**：砍掉旁支历史典故，全程仅围绕 **1 个贯穿首尾的现场报名决策** + **5 个核心经典案例/实验** 推进。",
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
