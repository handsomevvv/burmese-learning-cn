#!/usr/bin/env python3
"""Convert the 20 Burmese-learning DOCX chapters into GitHub-friendly READMEs."""

from __future__ import annotations

import html
import re
from dataclasses import dataclass
from pathlib import Path

from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph


ROOT = Path(__file__).resolve().parents[1]
CHAPTERS_DIR = ROOT / "chapters"

CHINESE_NUMBERS = {
    "一": 1,
    "二": 2,
    "三": 3,
    "四": 4,
    "五": 5,
    "六": 6,
    "七": 7,
    "八": 8,
    "九": 9,
    "十": 10,
    "十一": 11,
    "十二": 12,
    "十三": 13,
    "十四": 14,
    "十五": 15,
    "十六": 16,
    "十七": 17,
    "十八": 18,
    "十九": 19,
    "二十": 20,
}

TITLE_RE = re.compile(r"^第([一二三四五六七八九十]+)章[\u3000 ]+(.+)$")
LABEL_RE = re.compile(r"^([^：:]{1,12})[：:]\s*(.*)$")


@dataclass(frozen=True)
class Chapter:
    number: int
    number_zh: str
    theme: str
    title: str
    source: Path
    directory: Path


def clean(text: str) -> str:
    return text.replace("\xa0", " ").strip()


def cell_lines(cell) -> list[str]:
    lines: list[str] = []
    for paragraph in cell.paragraphs:
        for line in paragraph.text.splitlines():
            line = clean(line)
            if line:
                lines.append(line)
    return lines


def md_inline(text: str) -> str:
    return clean(text).replace("\\", "\\\\").replace("|", "\\|")


def md_cell(text: str) -> str:
    lines = [md_inline(line) for line in text.splitlines() if clean(line)]
    return "<br>".join(lines)


def contains_myanmar(text: str) -> bool:
    return any("\u1000" <= char <= "\u109f" or "\uaa60" <= char <= "\uaa7f" for char in text)


def contains_cjk(text: str) -> bool:
    return any("\u3400" <= char <= "\u9fff" for char in text)


def split_label(line: str) -> tuple[str | None, str]:
    match = LABEL_RE.match(line)
    if not match:
        return None, line
    return clean(match.group(1)), clean(match.group(2))


def discover_chapters() -> list[Chapter]:
    chapters: list[Chapter] = []
    for source in ROOT.glob("缅甸语教材_第*章_*.docx"):
        document = Document(source)
        title = next((clean(p.text) for p in document.paragraphs if clean(p.text)), "")
        match = TITLE_RE.match(title)
        if not match:
            raise ValueError(f"无法从标题识别章节：{source.name}: {title!r}")
        number_zh, theme = match.groups()
        number = CHINESE_NUMBERS[number_zh]
        directory = CHAPTERS_DIR / f"{number:02d}-{theme}"
        chapters.append(Chapter(number, number_zh, theme, title, source, directory))

    chapters.sort(key=lambda chapter: chapter.number)
    numbers = [chapter.number for chapter in chapters]
    if numbers != list(range(1, 21)):
        raise ValueError(f"章节不完整，实际编号：{numbers}")
    return chapters


def nav_line(chapters: list[Chapter], index: int) -> str:
    chapter = chapters[index]
    links: list[str] = []
    if index:
        previous = chapters[index - 1]
        links.append(
            f"[← 第{previous.number_zh}章：{previous.theme}]"
            f"(../{previous.directory.name}/README.md)"
        )
    links.append("[在线目录](../README.md)")
    links.append(f"[下载本章 DOCX](../../{chapter.source.name})")
    if index + 1 < len(chapters):
        following = chapters[index + 1]
        links.append(
            f"[第{following.number_zh}章：{following.theme} →]"
            f"(../{following.directory.name}/README.md)"
        )
    return " · ".join(links)


def stats_table(table: Table) -> list[str]:
    labels: list[str] = []
    values: list[str] = []
    for cell in table.rows[0].cells:
        lines = cell_lines(cell)
        if not lines:
            labels.append("项目")
            values.append("—")
        elif len(lines) == 1:
            labels.append("项目")
            values.append(lines[0])
        else:
            values.append(lines[0])
            labels.append(" / ".join(lines[1:]))
    return [
        "| " + " | ".join(md_inline(label) for label in labels) + " |",
        "| " + " | ".join("---" for _ in labels) + " |",
        "| " + " | ".join(f"**{md_inline(value)}**" for value in values) + " |",
        "",
    ]


def note_table(table: Table) -> list[str]:
    lines = cell_lines(table.cell(0, 0))
    if not lines:
        return []
    output = ["> [!NOTE]"]
    output.extend(f"> {md_inline(line)}" if line else ">" for line in lines)
    output.append("")
    return output


def regular_table(table: Table) -> list[str]:
    rows = table.rows
    if not rows:
        return []
    headers = [md_cell(cell.text) for cell in rows[0].cells]
    output = [
        "| " + " | ".join(headers) + " |",
        "| " + " | ".join("---" for _ in headers) + " |",
    ]
    for row in rows[1:]:
        output.append("| " + " | ".join(md_cell(cell.text) for cell in row.cells) + " |")
    output.append("")
    return output


def pronunciation_lines(lines: list[str]) -> list[str]:
    output: list[str] = []
    for line in lines:
        label, value = split_label(line)
        if label:
            output.append(f"  - **{md_inline(label)}：** {md_inline(value)}")
        else:
            output.append(f"  - {md_inline(line)}")
    return output


def example_lines(lines: list[str]) -> list[str]:
    if not lines:
        return []
    output = [f"  - **缅甸语：** <span lang=\"my\">{html.escape(lines[0])}</span>"]
    for line in lines[1:]:
        label, value = split_label(line)
        if label:
            output.append(f"  - **{md_inline(label)}：** {md_inline(value)}")
        elif contains_cjk(line) and not contains_myanmar(line):
            output.append(f"  - **中文：** {md_inline(line)}")
        elif contains_myanmar(line):
            output.append(f"  - <span lang=\"my\">{html.escape(line)}</span>")
        else:
            output.append(f"  - **发音：** {md_inline(line)}")
    return output


def information_lines(lines: list[str]) -> list[str]:
    output: list[str] = []
    for line in lines:
        label, value = split_label(line)
        if label:
            output.append(f"- **{md_inline(label)}：** {md_inline(value)}")
        else:
            output.append(f"- {md_inline(line)}")
    return output


def vocabulary_table(table: Table) -> list[str]:
    output: list[str] = []
    seen_numbers: list[int] = []

    for row in table.rows[1:]:
        cells = [cell_lines(cell) for cell in row.cells]
        first = cells[0][0] if cells[0] else ""
        if not first.isdigit():
            group = next((lines[0] for lines in cells if lines), "")
            if group:
                output.extend([f"### {md_inline(group)}", ""])
            continue

        number = int(first)
        seen_numbers.append(number)
        chinese_lines = cells[1]
        frequency = next((line for line in chinese_lines if "★" in line), "")
        chinese = "；".join(line for line in chinese_lines if "★" not in line)
        burmese = " ".join(cells[2])

        output.extend(
            [
                f"<a id=\"word-{number}\"></a>",
                "<details>",
                (
                    f"<summary><strong>{number}. {html.escape(chinese)}</strong>"
                    f"　<code>{html.escape(frequency)}</code>"
                    f"　—　<span lang=\"my\">{html.escape(burmese)}</span></summary>"
                ),
                "",
                f"- **缅甸语：** <span lang=\"my\">{html.escape(burmese)}</span>",
                "- **发音：**",
            ]
        )
        output.extend(pronunciation_lines(cells[3]))
        output.append("- **例句：**")
        output.extend(example_lines(cells[4]))
        output.extend(information_lines(cells[5]))
        output.extend(["", "</details>", ""])

    if seen_numbers != list(range(1, 51)):
        raise ValueError(f"词条编号不是完整的 1—50：{seen_numbers}")
    return output


def paragraph_markdown(paragraph: Paragraph, is_first_title: bool) -> list[str]:
    text = clean(paragraph.text)
    if not text:
        return []

    style = paragraph.style.name
    if is_first_title:
        return [f"# {md_inline(text)}", ""]
    if style in {"ChapterTitle", "Title"}:
        return [f"# {md_inline(text)}", ""]
    if style == "Subtitle":
        return [f"> {md_inline(text)}", ""]
    if style in {"SectionTitle", "Heading 2"}:
        return ["", f"## {md_inline(text)}", ""]
    if style in {"SubTitle", "Heading 3"}:
        return ["", f"### {md_inline(text)}", ""]
    if style == "List Bullet" or text.startswith("• "):
        item = text[2:] if text.startswith("• ") else text
        return [f"- {md_inline(item)}"]
    if text.startswith("□ "):
        return [f"- [ ] {md_inline(text[2:])}"]
    if style == "List Number":
        return [f"1. {md_inline(text)}"]
    return [md_inline(text), ""]


def normalize_blank_lines(lines: list[str]) -> list[str]:
    normalized: list[str] = []
    for line in lines:
        if line == "" and normalized and normalized[-1] == "":
            continue
        normalized.append(line)
    while normalized and normalized[0] == "":
        normalized.pop(0)
    while normalized and normalized[-1] == "":
        normalized.pop()
    normalized.append("")
    return normalized


def convert_chapter(chapters: list[Chapter], index: int) -> Path:
    chapter = chapters[index]
    document = Document(chapter.source)
    chapter.directory.mkdir(parents=True, exist_ok=True)
    output: list[str] = [
        nav_line(chapters, index),
        "",
        (
            "> 在线版由本章 DOCX 转换，内容与下载版一致；"
            "如需横向表格排版或打印，请下载 DOCX。"
        ),
        "",
    ]

    first_title_pending = True
    for block in document.iter_inner_content():
        if isinstance(block, Paragraph):
            text = clean(block.text)
            is_first_title = first_title_pending and bool(text)
            output.extend(paragraph_markdown(block, is_first_title))
            if is_first_title:
                first_title_pending = False
        elif isinstance(block, Table):
            rows = len(block.rows)
            columns = len(block.columns)
            if rows >= 51 and columns == 6:
                output.extend(vocabulary_table(block))
            elif rows == 1 and columns == 4:
                output.extend(stats_table(block))
            elif rows == 1 and columns == 1:
                output.extend(note_table(block))
            else:
                output.extend(regular_table(block))

    output.extend(["---", "", nav_line(chapters, index), ""])
    destination = chapter.directory / "README.md"
    destination.write_text("\n".join(normalize_blank_lines(output)), encoding="utf-8")
    return destination


def write_index(chapters: list[Chapter]) -> Path:
    output = [
        "# 《缅甸语教材》在线阅读目录",
        "",
        "本目录包含第一至第二十章在线版，共 1000 个高频词或常用表达。",
        "每章保留词语组成、标准与口语读法、例句、语法、情景对话、练习和答案。",
        "",
        "> [!IMPORTANT]",
        "> 学习前建议先熟悉 33 个缅语基本辅音字母。拉丁转写按英语式拉丁字母组合理解，不要套用汉语拼音读法。",
        "",
        "| 章节 | 主题 | 在线阅读 | DOCX |",
        "|---|---|---|---|",
    ]
    for chapter in chapters:
        output.append(
            f"| 第{chapter.number_zh}章 | {md_inline(chapter.theme)} | "
            f"[打开](./{chapter.directory.name}/README.md) | "
            f"[下载](../{chapter.source.name}) |"
        )
    output.extend(
        [
            "",
            "## 阅读建议",
            "",
            "1. 先看缅文自行拼读，再展开词条核对发音。",
            "2. 拉丁转写只作为辅助，优先记住缅文、词义和完整例句。",
            "3. 对比“标准拆分”和“口语连读”，不要用口语弱化形式替代标准拼写。",
            "4. 完成每章对话和练习后再进入下一章。",
            "",
            "[返回仓库主页](../README.md)",
            "",
        ]
    )
    CHAPTERS_DIR.mkdir(parents=True, exist_ok=True)
    destination = CHAPTERS_DIR / "README.md"
    destination.write_text("\n".join(normalize_blank_lines(output)), encoding="utf-8")
    return destination


def main() -> None:
    chapters = discover_chapters()
    destinations = [convert_chapter(chapters, index) for index in range(len(chapters))]
    destinations.append(write_index(chapters))
    for destination in destinations:
        print(destination.relative_to(ROOT))


if __name__ == "__main__":
    main()
