#!/usr/bin/env python3
"""Build FULL_BOOK.md from modular chapters and appendices, and validate links and editorial metrics."""

from __future__ import annotations

import pathlib
import re
import sys

REPO_DIR = pathlib.Path(__file__).resolve().parent.parent

SECTIONS: list[tuple[str, str, str]] = [
    ("ch-00", "序　多了三百个名字", "chapters/00-prologue.md"),
    ("part-1", "第一部　交出去的是什么", ""),
    ("ch-01", "第一章　合上电脑以后", "chapters/01-after-closing-the-laptop.md"),
    ("ch-02", "第二章　谁还需要计算尺", "chapters/02-who-needs-a-slide-rule.md"),
    ("ch-03", "第三章　丰裕的代价", "chapters/03-the-price-of-abundance.md"),
    ("part-2", "第二部　人为什么肯相信", ""),
    ("ch-04", "第四章　一艘船怎样错过了自己的位置", "chapters/04-how-a-ship-lost-its-position.md"),
    ("ch-05", "第五章　永远站在我这边的律师", "chapters/05-the-lawyer-always-on-my-side.md"),
    ("ch-06", "第六章　下一位专家在哪里", "chapters/06-where-is-the-next-expert.md"),
    ("part-3", "第三部　把判断留在现场", ""),
    ("ch-07", "第七章　今晚只想早点睡", "chapters/07-tonight-i-just-want-to-sleep.md"),
    ("ch-08", "第八章　七天以后再看一次", "chapters/08-look-again-seven-days-later.md"),
    ("ch-09", "第九章　我们究竟在奖励什么", "chapters/09-what-are-we-actually-rewarding.md"),
    ("ch-10", "尾声　省下来的那一小时", "chapters/10-epilogue.md"),
    ("part-app", "附录", ""),
    ("app-a", "附录一　日常判断记录卡", "appendices/appendix-a-decision-cards.md"),
    ("app-b", "附录二　一个月后，我们还能据证改判吗？一项研究设想", "appendices/appendix-b-research-proposal.md"),
    ("app-c", "附录三　资料索引与章注", "appendices/appendix-c-notes-and-sources.md"),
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
        r"\(\.\./appendices/appendix-c-notes-and-sources\.md#(ref-\d+)\)",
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
    """Validate relative links, anchors, and editorial constraints across all Markdown files."""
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

    # Audit chapter prose metrics (exclamation marks & bold density)
    chapter_files = sorted((REPO_DIR / "chapters").glob("*.md"))
    exclamations = 0
    bold_spans = 0
    for ch in chapter_files:
        txt = strip_nav(ch.read_text(encoding="utf-8"))
        exclamations += txt.count("！")
        bold_spans += len(re.findall(r"\*\*[^*]+\*\*", txt))

    ref_file = REPO_DIR / "appendices/appendix-c-notes-and-sources.md"
    ref_anchors = re.findall(r'<a id="(ref-\d+)"></a>', ref_file.read_text(encoding="utf-8"))

    if errors:
        for err in errors:
            print(f"[ERROR] {err}", file=sys.stderr)
        sys.exit(1)

    print(
        f"Editorial audit passed: {len(chapter_files)} chapter files, "
        f"{len(ref_anchors)} reference groups, {exclamations} full-width exclamation marks, "
        f"{bold_spans} bold spans across main chapters."
    )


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
            f'<a id="{anchor}"></a>\n\n{cleaned}\n\n[↑ 返回目录](#book-top)'
        )

    header = """<a id="book-top"></a>

# 答案之后

**AI 时代，我们怎样保住判断力**

作者：**王晖** · 2026 年 12 月修订版（单文件全书合集）

> 答案几秒钟就有了。你怎么知道自己想明白了？

---

## 目录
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
