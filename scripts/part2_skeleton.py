from __future__ import annotations

import argparse
import json
import subprocess
from collections import Counter
from dataclasses import dataclass, asdict
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


SIMHEI = "\u9ed1\u4f53"
SIMSUN = "\u5b8b\u4f53"
TIMES = "Times New Roman"
HEADER_LEFT = "\u4e1c\u5317\u5927\u5b66\u672c\u79d1\u751f\u6bd5\u4e1a\u8bbe\u8ba1\uff08\u8bba\u6587\uff09"
CHAPTER_SPACE_BEFORE_PT = 12.45
HALF_LINE_SPACE_PT = 7.8
STANDARD_CHARACTER_SPACING = "0"
AUTO_TEXT_COLOR = "auto"


@dataclass
class InsertedHeading:
    text: str
    role: str
    level: int
    style: str
    source_id: str
    font_east_asia: str
    font_ascii: str
    size_points: float
    bold: bool
    space_before_points: float
    space_after_points: float
    character_spacing: str
    font_color: str


def ps_quote(path: Path) -> str:
    return "'" + str(path).replace("'", "''") + "'"


def run_powershell(script: str) -> tuple[bool, str]:
    completed = subprocess.run(
        ["powershell", "-NoProfile", "-Command", script],
        text=True,
        capture_output=True,
        check=False,
    )
    output = (completed.stdout + "\n" + completed.stderr).strip()
    return completed.returncode == 0, output


def export_pdf_with_word(docx_path: Path, pdf_path: Path) -> dict[str, Any]:
    script = f"""
$docx = {ps_quote(docx_path)}
$pdf = {ps_quote(pdf_path)}
if (Test-Path -LiteralPath $pdf) {{ Remove-Item -LiteralPath $pdf -Force }}
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$doc = $null
try {{
  $doc = $word.Documents.Open($docx, $false, $true)
  $doc.Repaginate()
  $pages = $doc.ComputeStatistics(2)
  $sections = $doc.Sections.Count
  $doc.ExportAsFixedFormat($pdf, 17)
  $doc.Close($false)
  [PSCustomObject]@{{ Pages = $pages; Sections = $sections; Pdf = $pdf }} | ConvertTo-Json -Depth 3
}} finally {{
  if ($doc -ne $null) {{ try {{ $doc.Close($false) }} catch {{}} }}
  $word.Quit()
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
  Start-Sleep -Milliseconds 300
}}
"""
    ok, output = run_powershell(script)
    if not ok:
        return {"ok": False, "output": output}
    try:
        parsed = json.loads(output)
    except json.JSONDecodeError:
        parsed = {"raw": output}
    parsed["ok"] = True
    return parsed


def set_run_fonts(run, *, east_asia: str, ascii_font: str, size_points: float, bold: bool) -> None:
    run.font.name = ascii_font
    run.font.size = Pt(size_points)
    run.font.bold = bold
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for key, value in {
        "w:eastAsia": east_asia,
        "w:ascii": ascii_font,
        "w:hAnsi": ascii_font,
        "w:cs": ascii_font,
    }.items():
        rfonts.set(qn(key), value)
    spacing = rpr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        rpr.append(spacing)
    spacing.set(qn("w:val"), STANDARD_CHARACTER_SPACING)
    color = rpr.find(qn("w:color"))
    if color is None:
        color = OxmlElement("w:color")
        rpr.append(color)
    color.set(qn("w:val"), AUTO_TEXT_COLOR)


def set_outline_level(paragraph, level: int) -> None:
    ppr = paragraph._p.get_or_add_pPr()
    outline = ppr.find(qn("w:outlineLvl"))
    if outline is None:
        outline = OxmlElement("w:outlineLvl")
        ppr.append(outline)
    outline.set(qn("w:val"), str(max(0, min(level, 9) - 1)))


def set_keep_next(paragraph) -> None:
    ppr = paragraph._p.get_or_add_pPr()
    if ppr.find(qn("w:keepNext")) is None:
        ppr.append(OxmlElement("w:keepNext"))


def clear_paragraph(paragraph) -> None:
    for run in list(paragraph.runs):
        run._element.getparent().remove(run._element)


def setup_new_body_section(section) -> None:
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin = Cm(3.0)
    section.right_margin = Cm(2.5)
    section.header_distance = Cm(1.5)
    section.footer_distance = Cm(1.5)
    section.header.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False
    for paragraph in section.header.paragraphs:
        clear_paragraph(paragraph)
    for paragraph in section.footer.paragraphs:
        clear_paragraph(paragraph)


def heading_format(level: int, role: str, text: str) -> dict[str, Any]:
    if role == "front" and text.strip().lower() == "abstract":
        return {
            "style": "Heading 1",
            "size": 18.0,
            "bold": True,
            "alignment": WD_ALIGN_PARAGRAPH.CENTER,
            "before": CHAPTER_SPACE_BEFORE_PT,
            "after": HALF_LINE_SPACE_PT,
        }
    if level <= 1:
        return {
            "style": "Heading 1",
            "size": 18.0,
            "bold": True,
            "alignment": WD_ALIGN_PARAGRAPH.CENTER,
            "before": CHAPTER_SPACE_BEFORE_PT,
            "after": HALF_LINE_SPACE_PT,
        }
    if level == 2:
        return {
            "style": "Heading 2",
            "size": 14.0,
            "bold": True,
            "alignment": WD_ALIGN_PARAGRAPH.LEFT,
            "before": HALF_LINE_SPACE_PT,
            "after": HALF_LINE_SPACE_PT,
        }
    return {
        "style": f"Heading {min(level, 4)}",
        "size": 12.0,
        "bold": True,
        "alignment": WD_ALIGN_PARAGRAPH.LEFT,
        "before": HALF_LINE_SPACE_PT,
        "after": HALF_LINE_SPACE_PT,
    }


def add_page_break(document: Document) -> None:
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.add_run().add_break(WD_BREAK.PAGE)


def add_heading_paragraph(document: Document, item: dict[str, Any], *, role: str) -> InsertedHeading:
    source_level = int(item.get("level") or 1)
    level = 1 if role in {"front", "end"} else max(1, min(source_level, 4))
    text = str(item["text"]).strip()
    if role == "front" and text.lower() == "abstract":
        text = "ABSTRACT"
    fmt = heading_format(level, role, text)

    paragraph = document.add_paragraph()
    paragraph.style = fmt["style"]
    paragraph.alignment = fmt["alignment"]
    paragraph.paragraph_format.space_before = Pt(fmt["before"])
    paragraph.paragraph_format.space_after = Pt(fmt["after"])
    set_outline_level(paragraph, level)
    set_keep_next(paragraph)

    run = paragraph.add_run(text)
    set_run_fonts(
        run,
        east_asia=SIMHEI,
        ascii_font=TIMES,
        size_points=fmt["size"],
        bold=fmt["bold"],
    )
    return InsertedHeading(
        text=text,
        role=role,
        level=level,
        style=fmt["style"],
        source_id=str(item.get("id", "")),
        font_east_asia=SIMHEI,
        font_ascii=TIMES,
        size_points=fmt["size"],
        bold=fmt["bold"],
        space_before_points=fmt["before"],
        space_after_points=fmt["after"],
        character_spacing=STANDARD_CHARACTER_SPACING,
        font_color=AUTO_TEXT_COLOR,
    )


def clear_body_header_footer(section) -> None:
    header = section.header
    footer = section.footer
    if header.paragraphs:
        paragraph = header.paragraphs[0]
        clear_paragraph(paragraph)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = paragraph.add_run(HEADER_LEFT)
        set_run_fonts(run, east_asia=SIMSUN, ascii_font=TIMES, size_points=10.5, bold=False)
    for paragraph in footer.paragraphs:
        clear_paragraph(paragraph)


def build_skeleton(base_docx: Path, outline_json: Path, out_docx: Path) -> dict[str, Any]:
    outline = json.loads(outline_json.read_text(encoding="utf-8"))
    document = Document(base_docx)
    original_paragraph_count = len(document.paragraphs)
    section = document.add_section(WD_SECTION.NEW_PAGE)
    setup_new_body_section(section)
    clear_body_header_footer(section)

    inserted: list[InsertedHeading] = []

    front = outline.get("front_matter", [])
    for index, item in enumerate(front):
        if index > 0:
            add_page_break(document)
        inserted.append(add_heading_paragraph(document, item, role="front"))

    body = outline.get("body_outline", [])
    if front and body:
        add_page_break(document)
    seen_body_chapter = False
    for item in body:
        if int(item.get("level") or 1) == 1:
            if seen_body_chapter:
                add_page_break(document)
            seen_body_chapter = True
        inserted.append(add_heading_paragraph(document, item, role="body"))

    for item in outline.get("end_matter", []):
        add_page_break(document)
        inserted.append(add_heading_paragraph(document, item, role="end"))

    out_docx.parent.mkdir(parents=True, exist_ok=True)
    document.save(out_docx)

    return {
        "base_docx": str(base_docx),
        "outline_json": str(outline_json),
        "out_docx": str(out_docx),
        "source": outline.get("source"),
        "original_paragraph_count": original_paragraph_count,
        "inserted": [asdict(item) for item in inserted],
        "inserted_counts": {
            "total": len(inserted),
            "by_role": dict(Counter(item.role for item in inserted)),
            "by_level": dict(Counter(str(item.level) for item in inserted)),
        },
        "outline_ambiguities": outline.get("ambiguities", []),
    }


def read_outline_level(paragraph) -> str | None:
    ppr = paragraph._p.pPr
    if ppr is None:
        return None
    outline = ppr.find(qn("w:outlineLvl"))
    return outline.get(qn("w:val")) if outline is not None else None


def read_first_run_info(paragraph) -> dict[str, Any]:
    run = next((candidate for candidate in paragraph.runs if candidate.text.strip()), None)
    if run is None:
        return {}
    rpr = run._element.rPr
    fonts = rpr.rFonts if rpr is not None else None
    size = run.font.size.pt if run.font.size is not None else None
    return {
        "text": run.text,
        "font_east_asia": fonts.get(qn("w:eastAsia")) if fonts is not None else None,
        "font_ascii": fonts.get(qn("w:ascii")) if fonts is not None else None,
        "font_hAnsi": fonts.get(qn("w:hAnsi")) if fonts is not None else None,
        "size_points": size,
        "bold": run.font.bold,
        "character_spacing": rpr.find(qn("w:spacing")).get(qn("w:val"))
        if rpr is not None and rpr.find(qn("w:spacing")) is not None
        else None,
        "font_color": rpr.find(qn("w:color")).get(qn("w:val"))
        if rpr is not None and rpr.find(qn("w:color")) is not None
        else None,
    }


def read_paragraph_spacing(paragraph) -> dict[str, Any]:
    before = paragraph.paragraph_format.space_before
    after = paragraph.paragraph_format.space_after
    return {
        "space_before_points": before.pt if before is not None else None,
        "space_after_points": after.pt if after is not None else None,
    }


def validate_skeleton(docx_path: Path, build_report: dict[str, Any]) -> dict[str, Any]:
    document = Document(docx_path)
    paragraphs = document.paragraphs[int(build_report["original_paragraph_count"]) :]
    cursor = 0
    heading_checks: list[dict[str, Any]] = []

    for expected in build_report["inserted"]:
        found = None
        found_index = None
        while cursor < len(paragraphs):
            candidate = paragraphs[cursor]
            cursor += 1
            if candidate.text.strip() == expected["text"]:
                found = candidate
                found_index = cursor - 1
                break
        if found is None:
            heading_checks.append({"text": expected["text"], "pass": False, "reason": "missing"})
            continue

        run_info = read_first_run_info(found)
        paragraph_spacing = read_paragraph_spacing(found)
        outline_value = read_outline_level(found)
        expected_outline = str(expected["level"] - 1)
        check = {
            "text": expected["text"],
            "role": expected["role"],
            "level": expected["level"],
            "paragraph_offset": found_index,
            "style": found.style.name,
            "expected_style": expected["style"],
            "outline_level": outline_value,
            "expected_outline_level": expected_outline,
            "paragraph_spacing": paragraph_spacing,
            "run": run_info,
        }
        check["pass"] = (
            check["style"] == expected["style"]
            and outline_value == expected_outline
            and run_info.get("font_east_asia") == expected["font_east_asia"]
            and run_info.get("font_ascii") == expected["font_ascii"]
            and abs(float(run_info.get("size_points") or 0) - float(expected["size_points"])) < 0.1
            and run_info.get("bold") == expected["bold"]
            and run_info.get("character_spacing") == expected["character_spacing"]
            and run_info.get("font_color") == expected["font_color"]
            and abs(
                float(paragraph_spacing.get("space_before_points") or 0)
                - float(expected["space_before_points"])
            )
            < 0.1
            and abs(
                float(paragraph_spacing.get("space_after_points") or 0)
                - float(expected["space_after_points"])
            )
            < 0.1
        )
        heading_checks.append(check)

    return {
        "checked_headings": len(heading_checks),
        "failed_headings": [item for item in heading_checks if not item.get("pass")],
        "all_headings_pass": all(item.get("pass") for item in heading_checks),
        "heading_checks": heading_checks,
    }


def write_markdown(report: dict[str, Any], path: Path) -> None:
    validation = report.get("validation", {})
    word_export = report.get("word_export", {})
    lines = [
        "# Part 2 Outline Skeleton Report",
        "",
        f"- Output DOCX: `{report['out_docx']}`",
        f"- Output PDF: `{report.get('pdf', '')}`",
        f"- Source outline: `{report['outline_json']}`",
        f"- Inserted headings: {report['inserted_counts']['total']}",
        f"- By role: {report['inserted_counts']['by_role']}",
        f"- By level: {report['inserted_counts']['by_level']}",
        f"- Outline ambiguities: {len(report.get('outline_ambiguities') or [])}",
        f"- Word export: {'Pass' if word_export.get('ok') else 'Fail'}",
        f"- Page count: {word_export.get('Pages', 'unknown')}",
        f"- Section count: {word_export.get('Sections', 'unknown')}",
        f"- Heading style/font/spacing validation: {'Pass' if validation.get('all_headings_pass') else 'Fail'}",
        "",
        "## Applied Heading Rules",
        "",
        "- Heading 1/front/end: Word `Heading 1`, outline level 1, SimHei font, 18 pt, Times New Roman for English and numbers, centered, 0.8 line before and 0.5 line after.",
        "- Heading 2: Word `Heading 2`, outline level 2, SimHei font, 14 pt, Times New Roman for English and numbers, left aligned, 0.5 line before and 0.5 line after.",
        "- Heading 3/4 if present: Word `Heading 3/4`, outline level 3/4, SimHei font, 12 pt, Times New Roman for English and numbers, 0.5 line before and 0.5 line after.",
        "- Run character spacing is standard (`w:spacing=0`); text color is Word automatic/black (`w:color=auto`).",
        "- Body text is not inserted in this experiment. In the next body-content module, non-heading text must use fixed 23 pt line spacing and standard character spacing.",
        "- No body paragraphs, tables, figures, equations, or references content were inserted in this experiment.",
    ]
    failed = validation.get("failed_headings") or []
    if failed:
        lines.extend(["", "## Failed Heading Checks", ""])
        for item in failed[:20]:
            lines.append(f"- `{item.get('text')}`: {item}")
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main() -> None:
    parser = argparse.ArgumentParser(description="Build a real Word-heading outline skeleton after fixed front matter.")
    parser.add_argument("--base", required=True, type=Path, help="Part 1 fixed front matter DOCX.")
    parser.add_argument("--outline", required=True, type=Path, help="Part 2 outline JSON.")
    parser.add_argument("--out-docx", required=True, type=Path)
    parser.add_argument("--report-json", type=Path)
    parser.add_argument("--report-md", type=Path)
    parser.add_argument("--pdf", type=Path)
    args = parser.parse_args()

    report = build_skeleton(args.base, args.outline, args.out_docx)
    pdf_path = args.pdf or args.out_docx.with_suffix(".pdf")
    report["pdf"] = str(pdf_path)
    report["validation"] = validate_skeleton(args.out_docx, report)
    report["word_export"] = export_pdf_with_word(args.out_docx, pdf_path)

    report_json = args.report_json or args.out_docx.with_name("part2_skeleton_report.json")
    report_md = args.report_md or args.out_docx.with_name("part2_skeleton_report.md")
    report_json.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    write_markdown(report, report_md)
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
