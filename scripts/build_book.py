#!/usr/bin/env python3
"""Build FULL_BOOK.md from modular chapter and appendix Markdown files and validate links."""

from __future__ import annotations

import pathlib
import re
import sys

REPO_DIR = pathlib.Path(__file__).resolve().parent.parent

SECTIONS: list[tuple[str, str, str]] = [
    ("ch-00", "序言　赤道磷酸盐岛的奇迹与法老塔姆斯的预言", "chapters/00-preface.md"),
    ("vol-1", "第一卷　丰裕的背叛：演化错配与超级数字糖厂", ""),
    ("ch-01", "第一章　两条河流与同一副基因：从皮马人的自然实验到答案充裕时代", "chapters/01-evolutionary-mismatch.md"),
    ("ch-02", "第二章　记账员库辛的泥板与偏航十七海里的邮轮：认知卸载的失配史", "chapters/02-cognitive-offloading.md"),
    ("ch-03", "第三章　超级数字糖厂：从曼彻斯特的甜红茶、奥利奥实验室到凌晨两点的微短剧", "chapters/03-digital-sugar-empire.md"),
    ("vol-2", "第二卷　心智的临床切片：八大症候与正反实证", ""),
    ("ch-04", "第四章　太空舱里的萎缩肌肉与抽水马桶之谜：虚胖的产出、崩塌的耐力与虚假精通", "chapters/04-clinical-syndromes-skill-grit.md"),
    ("ch-05", "第五章　达尔文的二十二年抽屉与芝加哥的飞碟冬夜：创意多囊、决断瘫痪与反证抵抗", "chapters/05-clinical-syndromes-pcos-belief.md"),
    ("ch-06", "第六章　大麦克香蕉的灭绝与手术室角落的住院医：群体趋同、学徒断层与少年前额叶", "chapters/06-collective-and-structural-risks.md"),
    ("vol-3", "第三卷　重塑游戏规则：分工边界与高膳食纤维 AI", ""),
    ("ch-07", "第七章　最后一把计算尺与法航 447 号的失速警报：永恒在线时代的不可让渡主权", "chapters/07-division-of-cognitive-labor.md"),
    ("ch-08", "第八章　希拉毒蜥的唾液与《超级减肥王》的反弹：三条自救路线与认知食欲", "chapters/08-three-escape-routes.md"),
    ("ch-09", "第九章　阿尔卑斯山脚的电助力单车：力矩传感器与高膳食纤维 AI 的六把手术刀", "chapters/09-high-fiber-mechanisms.md"),
    ("ch-10", "第十章　哈佛物理课的错觉与深蓝之后的国际象棋繁荣：突破良药苦口的商业悖论", "chapters/10-commercial-paradox-and-metrics.md"),
    ("vol-4", "第四卷　血肉之躯与反身性审判", ""),
    ("ch-11", "第十一章　假释法官的午餐迷雾与卡尔·波普尔的断头台：疲惫的肉身及本书自身的盲点", "chapters/11-state-coupling-and-reflexivity.md"),
    ("vol-app", "附录与工具箱", ""),
    ("app-a", "附录 A　怎样检验“认知抵抗”假说：四组随机对照纵向试验方案", "appendices/appendix-a-experimental-protocol.md"),
    ("app-b", "附录 B　日常高纤维工作工具箱：预测对账卡、控糖协议与团队防趋同清单", "appendices/appendix-b-decision-toolkit.md"),
    ("app-c", "附录 C　研究依据、历史档案与经典著作核查索引（46 项完整文献）", "appendices/appendix-c-references.md"),
]


def strip_nav(markdown_text: str) -> str:
    """Remove top and bottom breadcrumb navigation bars from standalone chapter files."""
    lines = markdown_text.strip().splitlines()
    if lines and "返回总目录" in lines[0]:
        lines = lines[1:]
        while lines and lines[0].strip() in ("", "---"):
            lines = lines[1:]
    if lines and "返回总目录" in lines[-1]:
        lines = lines[:-1]
        while lines and lines[-1].strip() in ("", "---"):
            lines = lines[:-1]
    return "\n".join(lines).strip()


def rewrite_links_for_single_file(text: str, file_to_anchor: dict[str, str]) -> str:
    """Rewrite cross-file relative links to internal anchors in FULL_BOOK.md."""
    text = re.sub(
        r"\(\.\./appendices/appendix-c-references\.md#(ref-\d+)\)",
        r"(#\1)",
        text,
    )
    for rel_path, anchor in file_to_anchor.items():
        basename = pathlib.Path(rel_path).name
        text = re.sub(
            rf"\((?:\./|\.\./(?:chapters|appendices)/){re.escape(basename)}\)",
            f"(#{anchor})",
            text,
        )
    return text


def validate_markdown_files() -> None:
    """Validate relative links across all Markdown files."""
    md_files = sorted(REPO_DIR.rglob("*.md"))
    link_pattern = re.compile(r"\[[^\]]+\]\(([^)]+)\)")
    errors: list[str] = []

    for md_file in md_files:
        if md_file.name == "FULL_BOOK.md":
            continue
        content = md_file.read_text(encoding="utf-8")
        for match in link_pattern.finditer(content):
            target = match.group(1).strip()
            if target.startswith(("http://", "https://", "mailto:", "#")):
                continue
            path_part, _, anchor_part = target.partition("#")
            resolved = (md_file.parent / path_part).resolve()
            if not resolved.exists():
                errors.append(f"{md_file.relative_to(REPO_DIR)} -> missing target: {target}")
            elif anchor_part:
                target_text = resolved.read_text(encoding="utf-8")
                if f'id="{anchor_part}"' not in target_text and f"#{anchor_part}" not in target_text:
                    errors.append(
                        f"{md_file.relative_to(REPO_DIR)} -> missing anchor #{anchor_part} in {path_part}"
                    )

    if errors:
        for err in errors:
            print(f"[ERROR] {err}", file=sys.stderr)
        sys.exit(1)


def build_full_book() -> pathlib.Path:
    file_to_anchor = {rel: anchor for anchor, _, rel in SECTIONS if rel}

    toc_lines: list[str] = []
    body_blocks: list[str] = []

    for anchor, title, rel_path in SECTIONS:
        if not rel_path:
            toc_lines.append(f"\n### {title}\n")
            body_blocks.append(f'<a id="{anchor}"></a>\n\n---\n\n# {title}\n')
            continue

        toc_lines.append(f"- [{title}](#{anchor})")
        src_path = REPO_DIR / rel_path
        cleaned = strip_nav(src_path.read_text(encoding="utf-8"))
        cleaned = rewrite_links_for_single_file(cleaned, file_to_anchor)
        body_blocks.append(
            f'<a id="{anchor}"></a>\n\n{cleaned}\n\n[↑ 返回全书总目录](#book-top)'
        )

    header = """<a id="book-top"></a>

# 认知胰岛素抵抗：智力充裕时代的心智代谢与高膳食纤维 AI

**当答案比饥饿更容易解除，人类如何保卫独立判断、创造力与自我修正的能力？**

作者：**王晖** · 2026 年 12 月（第二版 · 历史叙事与实证增订全书合集版）

> 一万年前，智人以为自己驯化了小麦，却在不知不觉中用椎间盘突出和单调的劳作替小麦打工；  
> 两百年前，工业化让人类第一次不必流汗就能吞咽精制蔗糖，却在三代人之后迎来了胰岛素抵抗的全球流行；  
> 今天，生成式 AI 让我们不必经历困惑就能在十秒钟内拿到一份无懈可击的分析——这究竟是一场伟大的心智解放，还是人类前额叶正面临的第二次“丰裕陷阱”？

---

## 全书总目录
"""

    full_content = (
        header
        + "\n".join(toc_lines)
        + "\n\n"
        + "\n\n---\n\n".join(body_blocks)
        + "\n"
    )

    out_path = REPO_DIR / "FULL_BOOK.md"
    out_path.write_text(full_content, encoding="utf-8")
    return out_path


def main() -> None:
    out_path = build_full_book()
    validate_markdown_files()
    char_count = len(out_path.read_text(encoding="utf-8"))
    print(f"Successfully built {out_path.name} ({char_count:,} characters) and verified all links.")


if __name__ == "__main__":
    main()
