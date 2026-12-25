#!/usr/bin/env python3
"""Build FULL_BOOK.md from modular chapter and appendix Markdown files and validate links."""

from __future__ import annotations

import pathlib
import re
import sys

REPO_DIR = pathlib.Path(__file__).resolve().parent.parent

SECTIONS: list[tuple[str, str, str]] = [
    ("ch-00", "序言　两次历史性的“前提大颠倒”与本书的方法论契约", "chapters/00-preface.md"),
    ("vol-1", "第一卷　演化错配与超级数字糖厂", ""),
    ("ch-01", "第一章　从能量稀缺到答案充裕：代谢类比的起点与医学边界", "chapters/01-evolutionary-mismatch.md"),
    ("ch-02", "第二章　认知吝啬鬼的失配：卸载、代偿与“抵抗”的三重分野", "chapters/02-cognitive-offloading.md"),
    ("ch-03", "第三章　超级数字糖厂：叙事果糖、极乐点算法与《甜与权力》的重演", "chapters/03-digital-sugar-empire.md"),
    ("vol-2", "第二卷　认知代谢综合征：八大症候与正反实证", ""),
    ("ch-04", "第四章　外挂虚胖与内核肌少：交付膨胀、耐力滑坡与虚假精通感", "chapters/04-clinical-syndromes-skill-grit.md"),
    ("ch-05", "第五章　创意多囊与决断糖尿病：想法过载、行动糖基化与反证脱敏", "chapters/05-clinical-syndromes-pcos-belief.md"),
    ("ch-06", "第六章　群体趋同、学徒断层与发育风险：组织与代际的隐性账单", "chapters/06-collective-and-structural-risks.md"),
    ("vol-3", "第三卷　分工哲学与高膳食纤维 AI 设计学", ""),
    ("ch-07", "第七章　如果 AI 永远在线：最强反驳、监督悖论与阶层体态大反转", "chapters/07-division-of-cognitive-labor.md"),
    ("ch-08", "第八章　三条自救路线：反人性自律、心智版 GLP-1 与认知食欲的解剖", "chapters/08-three-escape-routes.md"),
    ("ch-09", "第九章　高膳食纤维 AI 的核心架构：力矩传感电助力与六大交互机制", "chapters/09-high-fiber-mechanisms.md"),
    ("ch-10", "第十章　好药苦口与商业悖论：用户留存、适当依赖与游戏的社会契约", "chapters/10-commercial-paradox-and-metrics.md"),
    ("vol-4", "第四卷　动态人类与反身性审视", ""),
    ("ch-11", "第十一章　状态耦合与反身性批判：生理节律、恢复窗口及本书自身的盲点", "chapters/11-state-coupling-and-reflexivity.md"),
    ("vol-app", "附录与工具箱", ""),
    ("app-a", "附录 A　怎样检验“认知抵抗”假说：可证伪实验方案", "appendices/appendix-a-experimental-protocol.md"),
    ("app-b", "附录 B　日常高纤维工作工具箱：预测对账卡、控糖协议与团队防趋同清单", "appendices/appendix-b-decision-toolkit.md"),
    ("app-c", "附录 C　研究依据、经典著作与原文核查索引", "appendices/appendix-c-references.md"),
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

作者：**王晖** · 2026 年 12 月（单文件全书合集版）

> 工业化让许多人即使很少运动，也能获得充足的热量；生成式 AI 让人即使很少亲自推演，也能获得一份体面的分析。  
> 前一种变化让我们在付出几代人代谢疾病的代价后才意识到：**肌肉做功有独立于获取食物的生理价值。**  
> 后一种变化正在不到半代人的时间里迫使我们追问：**思考的摩擦过程中，究竟有哪些东西是“直接拿到一份正确答案”永远无法替代的？**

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
