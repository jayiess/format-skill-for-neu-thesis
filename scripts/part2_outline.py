from __future__ import annotations

import json
import re
from dataclasses import dataclass, asdict
from pathlib import Path
from typing import Any

from docx import Document
from docx.oxml.ns import qn


HEADING_NUMBER_PATTERNS = [
    (4, re.compile(r"^\d+(?:\.\d+){3}\s+\S+")),
    (3, re.compile(r"^\d+(?:\.\d+){2}\s+\S+")),
    (2, re.compile(r"^\d+\.\d+\s+\S+")),
    (1, re.compile(r"^\d+\s+\S+")),
]

FRONT_TITLES = {
    "摘要": "Chinese abstract",
    "Abstract": "English abstract",
    "ABSTRACT": "English abstract",
    "目录": "Table of contents",
}

END_TITLES = {"参考文献", "致谢", "附录"}


@dataclass
class Block:
    block_index: int
    kind: str
    paragraph_index: int | None = None
    table_index: int | None = None
    text: str = ""
    style: str = ""
    has_drawing: bool = False
    has_equation: bool = False


@dataclass
class OutlineItem:
    id: str
    text: str
    level: int
    role: str
    paragraph_index: int
    block_index: int
    style: str
    detection: str
    confidence: str
    parent_id: str | None = None
    content_start_block: int | None = None
    content_end_block: int | None = None
    content_counts: dict[str, int] | None = None


def normalize_text(text: str) -> str:
    return re.sub(r"\s+", " ", text.replace("\u3000", " ")).strip()


def is_toc_style(style: str) -> bool:
    return style.lower().startswith("toc") or "目录" in style


def is_caption_style(style: str) -> bool:
    return style.lower() == "caption" or "题注" in style


def style_heading_level(style: str) -> int | None:
    match = re.search(r"Heading\s*([1-9])", style, re.I)
    if match:
        return int(match.group(1))
    match = re.search(r"标题\s*([1-9])", style)
    if match:
        return int(match.group(1))
    return None


def number_heading_level(text: str) -> int | None:
    for level, pattern in HEADING_NUMBER_PATTERNS:
        if pattern.match(text):
            return level
    return None


def is_caption_text(text: str) -> bool:
    return bool(re.match(r"^(图|表)\s*[A-Z]?\d+[-\.]\d+", text))


def body_blocks(doc: Document) -> list[Block]:
    blocks: list[Block] = []
    paragraph_index = 0
    table_index = 0
    paragraphs = iter(doc.paragraphs)
    tables = iter(doc.tables)

    for child in doc.element.body:
        tag = child.tag
        if tag == qn("w:p"):
            paragraph_index += 1
            paragraph = next(paragraphs)
            text = normalize_text(paragraph.text)
            has_drawing = bool(child.xpath(".//w:drawing"))
            has_equation = bool(child.xpath(".//m:oMath | .//m:oMathPara"))
            blocks.append(
                Block(
                    block_index=len(blocks) + 1,
                    kind="paragraph",
                    paragraph_index=paragraph_index,
                    text=text,
                    style=paragraph.style.name if paragraph.style is not None else "",
                    has_drawing=has_drawing,
                    has_equation=has_equation,
                )
            )
        elif tag == qn("w:tbl"):
            table_index += 1
            next(tables)
            blocks.append(
                Block(
                    block_index=len(blocks) + 1,
                    kind="table",
                    table_index=table_index,
                    text=f"[table {table_index}]",
                )
            )
    return blocks


def classify_heading(block: Block, seen_toc: bool) -> tuple[int, str, str, str] | None:
    text = block.text
    style = block.style
    if block.kind != "paragraph" or not text:
        return None
    if is_toc_style(style):
        return None
    if is_caption_style(style) or is_caption_text(text):
        return None

    if text in FRONT_TITLES:
        return (0, "front", f"front-title:{FRONT_TITLES[text]}", "high")

    if text in END_TITLES or any(text.startswith(title) for title in END_TITLES):
        level = style_heading_level(style) or 1
        return (level, "end", "end-title", "high")

    style_level = style_heading_level(style)
    number_level = number_heading_level(text)

    if style_level is not None and number_level is not None:
        confidence = "high" if style_level == number_level else "medium"
        return (number_level, "body", f"style+number:{style}", confidence)

    if style_level is not None and seen_toc:
        return (style_level, "body", f"style:{style}", "medium")

    if number_level is not None and seen_toc:
        return (number_level, "body", "number-pattern", "medium")

    return None


def assign_parents(items: list[OutlineItem]) -> None:
    stack: list[OutlineItem] = []
    for item in items:
        if item.role == "front":
            item.parent_id = None
            continue
        while stack and stack[-1].level >= item.level:
            stack.pop()
        item.parent_id = stack[-1].id if stack else None
        if item.level > 0:
            stack.append(item)


def count_range(blocks: list[Block], start: int, end: int) -> dict[str, int]:
    selected = [block for block in blocks if start <= block.block_index <= end]
    paragraph_count = sum(1 for block in selected if block.kind == "paragraph" and block.text)
    table_count = sum(1 for block in selected if block.kind == "table")
    figure_caption_count = sum(1 for block in selected if re.match(r"^图\s*[A-Z]?\d+[-\.]\d+", block.text))
    table_caption_count = sum(1 for block in selected if re.match(r"^表\s*[A-Z]?\d+[-\.]\d+", block.text))
    drawing_count = sum(1 for block in selected if block.has_drawing)
    equation_count = sum(1 for block in selected if block.has_equation or re.search(r"（\s*[A-Z]?\d+(\.\d+)?\s*）", block.text))
    return {
        "paragraphs": paragraph_count,
        "tables": table_count,
        "figure_captions": figure_caption_count,
        "table_captions": table_caption_count,
        "drawings": drawing_count,
        "equations": equation_count,
    }


def assign_ranges(items: list[OutlineItem], blocks: list[Block]) -> None:
    for idx, item in enumerate(items):
        if item.level <= 0:
            item.content_start_block = item.block_index + 1
            item.content_end_block = item.block_index
            item.content_counts = count_range(blocks, item.content_start_block, item.content_end_block)
            continue

        end_block = len(blocks)
        for next_item in items[idx + 1 :]:
            if next_item.level > 0 and next_item.level <= item.level:
                end_block = next_item.block_index - 1
                break
        item.content_start_block = item.block_index + 1
        item.content_end_block = max(item.block_index, end_block)
        item.content_counts = count_range(blocks, item.content_start_block, item.content_end_block)


def extract_outline(source: Path) -> dict[str, Any]:
    doc = Document(source)
    blocks = body_blocks(doc)
    seen_toc = False
    items: list[OutlineItem] = []
    counters: dict[int, int] = {}

    for block in blocks:
        if block.text == "目录":
            seen_toc = True
        classified = classify_heading(block, seen_toc)
        if classified is None:
            continue
        level, role, detection, confidence = classified
        counters[level] = counters.get(level, 0) + 1
        item_id = f"{role}-{level}-{counters[level]:03d}"
        items.append(
            OutlineItem(
                id=item_id,
                text=block.text,
                level=level,
                role=role,
                paragraph_index=block.paragraph_index or 0,
                block_index=block.block_index,
                style=block.style,
                detection=detection,
                confidence=confidence,
            )
        )

    assign_parents(items)
    assign_ranges(items, blocks)

    body_items = [item for item in items if item.role == "body"]
    end_items = [item for item in items if item.role == "end"]
    front_items = [item for item in items if item.role == "front"]
    ambiguities = [
        item
        for item in items
        if item.confidence != "high"
        or item.detection == "number-pattern"
        or (item.style == "Normal" and item.role == "body")
    ]

    return {
        "source": str(source),
        "total_blocks": len(blocks),
        "total_top_level_paragraphs": len([b for b in blocks if b.kind == "paragraph"]),
        "total_top_level_tables": len([b for b in blocks if b.kind == "table"]),
        "front_matter": [asdict(item) for item in front_items],
        "body_outline": [asdict(item) for item in body_items],
        "end_matter": [asdict(item) for item in end_items],
        "body_start": asdict(body_items[0]) if body_items else None,
        "body_end_before": asdict(end_items[0]) if end_items else None,
        "ambiguities": [asdict(item) for item in ambiguities],
    }


def markdown_tree(items: list[dict[str, Any]]) -> list[str]:
    lines: list[str] = []
    for item in items:
        indent = "  " * max(0, item["level"] - 1)
        counts = item.get("content_counts") or {}
        counts_text = ", ".join(f"{key}={value}" for key, value in counts.items() if value)
        suffix = f" ({counts_text})" if counts_text else ""
        lines.append(
            f"{indent}- L{item['level']} {item['text']} "
            f"[p{item['paragraph_index']}, block {item['block_index']}, {item['confidence']}, {item['detection']}]{suffix}"
        )
    return lines


def write_reports(report: dict[str, Any], out_dir: Path) -> None:
    out_dir.mkdir(parents=True, exist_ok=True)
    json_path = out_dir / "part2_outline_report.json"
    md_path = out_dir / "part2_outline_report.md"
    json_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    lines = [
        "# Part 2 Outline Extraction Report",
        "",
        f"Source: `{report['source']}`",
        "",
        "## Boundary Detection",
        "",
    ]
    if report["body_start"]:
        start = report["body_start"]
        lines.append(f"- Body start: `{start['text']}` at paragraph {start['paragraph_index']}, block {start['block_index']}.")
    else:
        lines.append("- Body start: not detected.")
    if report["body_end_before"]:
        end = report["body_end_before"]
        lines.append(f"- Body end before: `{end['text']}` at paragraph {end['paragraph_index']}, block {end['block_index']}.")
    else:
        lines.append("- Body end before: not detected.")

    lines.extend(["", "## Front Matter", ""])
    if report["front_matter"]:
        for item in report["front_matter"]:
            lines.append(f"- {item['text']} [p{item['paragraph_index']}, {item['detection']}]")
    else:
        lines.append("- None detected.")

    lines.extend(["", "## Body Outline", ""])
    lines.extend(markdown_tree(report["body_outline"]) or ["- None detected."])

    lines.extend(["", "## End Matter", ""])
    lines.extend(markdown_tree(report["end_matter"]) or ["- None detected."])

    lines.extend(["", "## Ambiguities / Review Items", ""])
    if report["ambiguities"]:
        for item in report["ambiguities"]:
            lines.append(
                f"- `{item['text']}` at paragraph {item['paragraph_index']}: "
                f"confidence={item['confidence']}, detection={item['detection']}, style={item['style']}"
            )
    else:
        lines.append("- None. All extracted outline items were high-confidence style/number matches or known front/end titles.")

    md_path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main() -> None:
    import argparse

    parser = argparse.ArgumentParser(description="Extract thesis outline skeleton from a DOCX source.")
    parser.add_argument("--source", required=True, type=Path)
    parser.add_argument("--out-dir", required=True, type=Path)
    args = parser.parse_args()

    report = extract_outline(args.source)
    write_reports(report, args.out_dir)
    print(json.dumps({"json": str(args.out_dir / "part2_outline_report.json"), "markdown": str(args.out_dir / "part2_outline_report.md")}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
