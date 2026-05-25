from __future__ import annotations

import argparse
import copy
import json
import posixpath
import re
import subprocess
from dataclasses import dataclass, asdict
from pathlib import Path
from typing import Any
from zipfile import ZipFile

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from lxml import etree


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
IMAGE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
NS = {"w": W_NS, "r": R_NS, "a": A_NS, "m": M_NS, "rel": REL_NS}

SIMHEI = "\u9ed1\u4f53"
SIMSUN = "\u5b8b\u4f53"
TIMES = "Times New Roman"
HEADER_LEFT = "\u4e1c\u5317\u5927\u5b66\u672c\u79d1\u751f\u6bd5\u4e1a\u8bbe\u8ba1\uff08\u8bba\u6587\uff09"
CHAPTER_SPACE_BEFORE_PT = 12.45
HALF_LINE_SPACE_PT = 7.8
BODY_LINE_SPACING_PT = 23
FIGURE_CAPTION_STYLE = "NEU Figure Caption"
TABLE_CAPTION_STYLE = "NEU Table Caption"


@dataclass
class Block:
    block_index: int
    tag: str
    paragraph_index: int | None
    table_index: int | None
    text: str
    element: Any
    has_drawing: bool
    has_equation: bool


@dataclass
class InsertStats:
    headings: int = 0
    body_paragraphs: int = 0
    abstract_paragraphs: int = 0
    reference_paragraphs: int = 0
    data_tables: int = 0
    figures: int = 0
    equation_blocks: int = 0
    skipped_source_toc_blocks: int = 0
    skipped_caption_blocks: int = 0
    skipped_empty_blocks: int = 0
    unclassified_tables: int = 0
    skipped_unknown_drawing_blocks: int = 0
    figure_layout_top_bottom: int = 0
    figure_layout_failures: int = 0
    figure_captions_formatted: int = 0
    figure_captions_missing: int = 0
    figure_caption_citation_markers: int = 0


def ps_quote(path: Path) -> str:
    return "'" + str(path).replace("'", "''") + "'"


def run_powershell(script: str) -> tuple[bool, str]:
    completed = subprocess.run(
        ["powershell", "-NoProfile", "-Command", script],
        text=True,
        capture_output=True,
        check=False,
    )
    return completed.returncode == 0, (completed.stdout + "\n" + completed.stderr).strip()


def update_fields_export_pdf(docx_path: Path, pdf_path: Path) -> dict[str, Any]:
    script = f"""
$docx = {ps_quote(docx_path)}
$pdf = {ps_quote(pdf_path)}
if (Test-Path -LiteralPath $pdf) {{ Remove-Item -LiteralPath $pdf -Force }}
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$doc = $null
try {{
  $doc = $word.Documents.Open($docx, $false, $false)
  $converted = 0
  $wrapFailures = 0
  $pageBreakRepairs = 0
  $pageWidth = $doc.PageSetup.PageWidth
  $usableWidth = $pageWidth - $doc.PageSetup.LeftMargin - $doc.PageSetup.RightMargin
  while ($doc.InlineShapes.Count -gt 0) {{
    try {{
      $shape = $doc.InlineShapes.Item(1).ConvertToShape()
      $shape.WrapFormat.Type = 4
      $shape.WrapFormat.AllowOverlap = $false
      $shape.RelativeHorizontalPosition = 0
      $shape.Left = [Math]::Max(0, ($usableWidth - $shape.Width) / 2)
      $shape.RelativeVerticalPosition = 2
      $shape.Top = 0
      $shape.LockAnchor = $true
      $converted += 1
    }} catch {{
      $wrapFailures += 1
      break
    }}
  }}
  function Get-FigureCaptionPairs {{
    param($wordDoc)
    $captions = @()
    foreach ($paragraph in $wordDoc.Paragraphs) {{
      $styleName = ""
      try {{ $styleName = $paragraph.Range.Style.NameLocal }} catch {{ $styleName = "" }}
      if ($styleName -eq "{FIGURE_CAPTION_STYLE}") {{
        $captions += [PSCustomObject]@{{
          Start = $paragraph.Range.Start
          Page = $paragraph.Range.Information(3)
          Text = $paragraph.Range.Text.Trim()
        }}
      }}
    }}
    $pairs = @()
    foreach ($shape in $wordDoc.Shapes) {{
      if ($shape.WrapFormat.Type -ne 4) {{ continue }}
      $anchorStart = $shape.Anchor.Start
      $caption = $null
      foreach ($candidate in $captions) {{
        if ($candidate.Start -gt $anchorStart) {{
          $caption = $candidate
          break
        }}
      }}
      if ($caption -ne $null) {{
        $pairs += [PSCustomObject]@{{
          AnchorStart = $anchorStart
          AnchorPage = $shape.Anchor.Information(3)
          CaptionStart = $caption.Start
          CaptionPage = $caption.Page
          Caption = $caption.Text
        }}
      }}
    }}
    return @($pairs | Sort-Object AnchorStart)
  }}
  for ($pass = 1; $pass -le 6; $pass++) {{
    $doc.Repaginate()
    $pairs = @(Get-FigureCaptionPairs $doc)
    $splits = @($pairs | Where-Object {{ $_.AnchorPage -ne $_.CaptionPage }})
    if ($splits.Count -eq 0) {{ break }}
    foreach ($split in ($splits | Sort-Object AnchorStart -Descending)) {{
      $range = $doc.Range($split.AnchorStart, $split.AnchorStart)
      $range.InsertBreak(7)
      $pageBreakRepairs += 1
    }}
  }}
  $doc.Repaginate()
  $figureCaptionPairs = @(Get-FigureCaptionPairs $doc)
  $figureCaptionsSamePage = @($figureCaptionPairs | Where-Object {{ $_.AnchorPage -eq $_.CaptionPage }}).Count
  $figureCaptionSplits = @($figureCaptionPairs | Where-Object {{ $_.AnchorPage -ne $_.CaptionPage }})
  $topBottomShapes = 0
  $paragraphAnchoredShapes = 0
  $lockedAnchorShapes = 0
  $centeredShapes = 0
  foreach ($shape in $doc.Shapes) {{
    if ($shape.WrapFormat.Type -eq 4) {{ $topBottomShapes += 1 }}
    if ($shape.RelativeVerticalPosition -eq 2) {{ $paragraphAnchoredShapes += 1 }}
    if ($shape.LockAnchor) {{ $lockedAnchorShapes += 1 }}
    $expectedLeft = [Math]::Max(0, ($usableWidth - $shape.Width) / 2)
    if ([Math]::Abs($shape.Left - $expectedLeft) -lt 2.0) {{ $centeredShapes += 1 }}
  }}
  $doc.Fields.Update() | Out-Null
  foreach ($toc in $doc.TablesOfContents) {{ $toc.Update() | Out-Null }}
  $doc.Repaginate()
  $pages = $doc.ComputeStatistics(2)
  $sections = $doc.Sections.Count
  $paragraphs = $doc.Paragraphs.Count
  $tables = $doc.Tables.Count
  $inlineShapes = $doc.InlineShapes.Count
  $shapes = $doc.Shapes.Count
  $tocCount = $doc.TablesOfContents.Count
  $doc.Save()
  $doc.ExportAsFixedFormat($pdf, 17)
  $doc.Close($false)
  [PSCustomObject]@{{
    Path = $docx
    Pdf = $pdf
    Pages = $pages
    Sections = $sections
    Paragraphs = $paragraphs
    Tables = $tables
    InlineShapes = $inlineShapes
    Shapes = $shapes
    ConvertedInlineShapesToTopBottom = $converted
    TopBottomShapes = $topBottomShapes
    ParagraphAnchoredShapes = $paragraphAnchoredShapes
    LockedAnchorShapes = $lockedAnchorShapes
    CenteredShapes = $centeredShapes
    FigureCaptionPairs = $figureCaptionPairs.Count
    FigureCaptionsSamePage = $figureCaptionsSamePage
    FigureCaptionSplits = $figureCaptionSplits.Count
    FigurePageBreakRepairs = $pageBreakRepairs
    FigureWrapFailures = $wrapFailures
    TablesOfContents = $tocCount
  }} | ConvertTo-Json -Depth 4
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
        return {"ok": False, "output": output}
    parsed["ok"] = True
    return parsed


def normalize_text(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").replace("\u3000", " ")).strip()


def element_text(element: Any) -> str:
    return normalize_text("".join(element.xpath(".//w:t/text()", namespaces=NS)))


def document_blocks(source: Path) -> list[Block]:
    with ZipFile(source) as zf:
        document = etree.fromstring(zf.read("word/document.xml"))
    body = document.find("w:body", NS)
    blocks: list[Block] = []
    paragraph_index = 0
    table_index = 0
    for child in body:
        local = etree.QName(child).localname
        if local == "p":
            paragraph_index += 1
            blocks.append(
                Block(
                    block_index=len(blocks) + 1,
                    tag="p",
                    paragraph_index=paragraph_index,
                    table_index=None,
                    text=element_text(child),
                    element=child,
                    has_drawing=bool(child.xpath(".//w:drawing", namespaces=NS)),
                    has_equation=bool(child.xpath(".//m:oMath|.//m:oMathPara", namespaces=NS)),
                )
            )
        elif local == "tbl":
            table_index += 1
            blocks.append(
                Block(
                    block_index=len(blocks) + 1,
                    tag="tbl",
                    paragraph_index=None,
                    table_index=table_index,
                    text=element_text(child),
                    element=child,
                    has_drawing=bool(child.xpath(".//w:drawing", namespaces=NS)),
                    has_equation=bool(child.xpath(".//m:oMath|.//m:oMathPara", namespaces=NS)),
                )
            )
    return blocks


def rel_id_to_media(source: Path) -> dict[str, str]:
    with ZipFile(source) as zf:
        rels = etree.fromstring(zf.read("word/_rels/document.xml.rels"))
    mapping: dict[str, str] = {}
    for rel in rels.xpath("//rel:Relationship", namespaces=NS):
        if rel.get("Type") == IMAGE_REL_TYPE:
            mapping[rel.get("Id")] = posixpath.normpath("word/" + rel.get("Target"))
    return mapping


def load_json(path: Path) -> dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8"))


def body_ranges(outline: dict[str, Any]) -> tuple[int, int]:
    body_start = int(outline["body_start"]["block_index"])
    end_items = outline.get("end_matter") or []
    end = max(int(item["block_index"]) for item in end_items) if end_items else outline.get("total_blocks", body_start)
    return body_start, int(outline.get("total_blocks") or end)


def outline_items_by_block(outline: dict[str, Any]) -> dict[int, dict[str, Any]]:
    items = outline.get("front_matter", []) + outline.get("body_outline", []) + outline.get("end_matter", [])
    return {int(item["block_index"]): item for item in items}


def manifest_records_by_block(manifest: dict[str, Any], asset_type: str) -> dict[int, dict[str, Any]]:
    result: dict[int, dict[str, Any]] = {}
    for record in manifest.get("records", []):
        if record.get("asset_type") == asset_type:
            result[int(record["block_index"])] = record
    return result


def is_table_caption(text: str) -> bool:
    return bool(re.match(r"^表\s*[A-Z]?\d+[-.]\d+\s+\S+", text))


def is_figure_caption(text: str) -> bool:
    return bool(re.match(r"^图\s*[A-Z]?\d+[-.]\d+\s+\S+", text))


def is_pure_caption(text: str) -> bool:
    return (is_table_caption(text) or is_figure_caption(text)) and len(text) <= 120


def short_figure_caption(record: dict[str, Any]) -> str | None:
    candidates = [
        record.get("text_preview"),
        record.get("caption_after"),
        record.get("caption_before"),
    ]
    for candidate in candidates:
        text = normalize_text(candidate or "")
        if is_figure_caption(text) and len(text) <= 140:
            return text
    return None


def normalize_figure_caption(text: str) -> str:
    text = normalize_text(text)
    match = re.match(r"^图\s*([A-Z]?\d+)[-.](\d+)\s+(.+)$", text)
    if match:
        return f"图{match.group(1)}.{match.group(2)} {match.group(3).strip()}"
    match = re.match(r"^图([A-Z]?\d+)\.(\d+)\s+(.+)$", text)
    if match:
        return f"图{match.group(1)}.{match.group(2)} {match.group(3).strip()}"
    return text


def split_citation_marker(text: str) -> tuple[str, str | None]:
    match = re.search(r"(\[\d+(?:[-,，]\d+)*\])$", text)
    if not match:
        return text, None
    return text[: match.start()].rstrip(), match.group(1)


def strip_embedded_table_caption(table: Any, caption: str | None) -> None:
    if not caption or not table.rows or not table.rows[0].cells:
        return
    cell = table.rows[0].cells[0]
    for paragraph in cell.paragraphs:
        text = normalize_text(paragraph.text)
        if text.startswith(caption):
            if text == caption:
                paragraph._element.getparent().remove(paragraph._element)
            else:
                for run in paragraph.runs:
                    run.text = run.text.replace(caption, "", 1).lstrip()
            return


def caption_skip_texts(manifest: dict[str, Any]) -> set[str]:
    texts: set[str] = set()
    for record in manifest.get("records", []):
        if record.get("asset_type") == "table":
            caption = normalize_text(record.get("caption_before") or "")
            if caption and is_table_caption(caption):
                texts.add(caption)
        if record.get("asset_type") == "figure":
            caption = short_figure_caption(record)
            if caption:
                texts.add(caption)
    return texts


def ensure_new_content_section(document: Document) -> None:
    section = document.add_section(WD_SECTION.NEW_PAGE)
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
    if section.header.paragraphs:
        paragraph = section.header.paragraphs[0]
        clear_paragraph(paragraph)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = paragraph.add_run(HEADER_LEFT)
        set_run_fonts(run, east_asia=SIMSUN, ascii_font=TIMES, size_points=10.5, bold=False)
    for paragraph in section.footer.paragraphs:
        clear_paragraph(paragraph)


def add_page_break(document: Document) -> None:
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.add_run().add_break(WD_BREAK.PAGE)


def clear_paragraph(paragraph: Any) -> None:
    for run in list(paragraph.runs):
        run._element.getparent().remove(run._element)


def ensure_caption_styles(document: Document) -> None:
    for style_name in [FIGURE_CAPTION_STYLE, TABLE_CAPTION_STYLE]:
        if style_name not in document.styles:
            style = document.styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)
        else:
            style = document.styles[style_name]
        style.font.name = TIMES
        style._element.rPr.rFonts.set(qn("w:eastAsia"), SIMSUN)
        style.font.size = Pt(10.5)
        style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        style.paragraph_format.space_before = Pt(HALF_LINE_SPACE_PT)
        style.paragraph_format.space_after = Pt(HALF_LINE_SPACE_PT)
        style.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        style.paragraph_format.line_spacing = Pt(BODY_LINE_SPACING_PT)


def set_run_fonts(run: Any, *, east_asia: str, ascii_font: str, size_points: float, bold: bool | None = None) -> None:
    run.font.name = ascii_font
    run.font.size = Pt(size_points)
    if bold is not None:
        run.font.bold = bold
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.rFonts
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    for key, value in {
        "w:eastAsia": east_asia,
        "w:ascii": ascii_font,
        "w:hAnsi": ascii_font,
        "w:cs": ascii_font,
    }.items():
        r_fonts.set(qn(key), value)
    spacing = r_pr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        r_pr.append(spacing)
    spacing.set(qn("w:val"), "0")


def set_paragraph_spacing(paragraph: Any, *, before: float = 0, after: float = 0, line: float = BODY_LINE_SPACING_PT) -> None:
    paragraph.paragraph_format.space_before = Pt(before)
    paragraph.paragraph_format.space_after = Pt(after)
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    paragraph.paragraph_format.line_spacing = Pt(line)


def set_outline_level(paragraph: Any, level: int) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    outline = p_pr.find(qn("w:outlineLvl"))
    if outline is None:
        outline = OxmlElement("w:outlineLvl")
        p_pr.append(outline)
    outline.set(qn("w:val"), str(max(0, min(level, 9) - 1)))


def set_keep_next(paragraph: Any) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    if p_pr.find(qn("w:keepNext")) is None:
        p_pr.append(OxmlElement("w:keepNext"))


def set_keep_lines(paragraph: Any) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    if p_pr.find(qn("w:keepLines")) is None:
        p_pr.append(OxmlElement("w:keepLines"))


def heading_format(item: dict[str, Any]) -> dict[str, Any]:
    role = item.get("role")
    text = str(item.get("text") or "")
    level = int(item.get("level") or 1)
    if role in {"front", "end"}:
        if text.lower() == "abstract":
            return {"style": "Heading 1", "level": 1, "size": 18.0, "bold": True, "align": WD_ALIGN_PARAGRAPH.CENTER}
        return {"style": "Heading 1", "level": 1, "size": 18.0, "bold": True, "align": WD_ALIGN_PARAGRAPH.CENTER}
    if level <= 1:
        return {"style": "Heading 1", "level": 1, "size": 18.0, "bold": True, "align": WD_ALIGN_PARAGRAPH.CENTER}
    if level == 2:
        return {"style": "Heading 2", "level": 2, "size": 14.0, "bold": True, "align": WD_ALIGN_PARAGRAPH.LEFT}
    return {
        "style": f"Heading {min(level, 4)}",
        "level": min(level, 4),
        "size": 12.0,
        "bold": True,
        "align": WD_ALIGN_PARAGRAPH.LEFT,
    }


def add_heading(document: Document, item: dict[str, Any]) -> None:
    text = str(item["text"]).strip()
    if item.get("role") == "front" and text.lower() == "abstract":
        text = "ABSTRACT"
    fmt = heading_format(item)
    paragraph = document.add_paragraph()
    paragraph.style = fmt["style"]
    paragraph.alignment = fmt["align"]
    paragraph.paragraph_format.space_before = Pt(CHAPTER_SPACE_BEFORE_PT if fmt["level"] == 1 else HALF_LINE_SPACE_PT)
    paragraph.paragraph_format.space_after = Pt(HALF_LINE_SPACE_PT)
    set_outline_level(paragraph, fmt["level"])
    set_keep_next(paragraph)
    run = paragraph.add_run(text)
    set_run_fonts(run, east_asia=SIMHEI, ascii_font=TIMES, size_points=fmt["size"], bold=fmt["bold"])


def insert_before_sect_pr(document: Document, element: Any) -> None:
    body = document.element.body
    sect_pr = body.sectPr
    if sect_pr is None:
        body.append(element)
    else:
        sect_pr.addprevious(element)


def append_paragraph_element(document: Document, p_el: Any) -> Any:
    insert_before_sect_pr(document, copy.deepcopy(p_el))
    return document.paragraphs[-1]


def append_table_element(document: Document, tbl_el: Any) -> Any:
    insert_before_sect_pr(document, copy.deepcopy(tbl_el))
    return document.tables[-1]


def format_body_paragraph(paragraph: Any, *, first_line: bool = True, reference: bool = False) -> None:
    paragraph.style = "Normal"
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT if reference else WD_ALIGN_PARAGRAPH.JUSTIFY
    set_paragraph_spacing(paragraph, before=0, after=0, line=BODY_LINE_SPACING_PT)
    paragraph.paragraph_format.first_line_indent = Pt(24) if first_line and not reference else Pt(0)
    for run in paragraph.runs:
        set_run_fonts(run, east_asia=SIMSUN, ascii_font=TIMES, size_points=12.0, bold=None)


def format_equation_paragraph(paragraph: Any) -> None:
    paragraph.style = "Normal"
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(paragraph, before=0, after=0, line=BODY_LINE_SPACING_PT)
    paragraph.paragraph_format.first_line_indent = Pt(0)
    for run in paragraph.runs:
        set_run_fonts(run, east_asia=SIMSUN, ascii_font=TIMES, size_points=12.0, bold=None)


def add_caption(document: Document, text: str, *, kind: str) -> dict[str, Any]:
    paragraph = document.add_paragraph()
    paragraph.style = FIGURE_CAPTION_STYLE if kind == "figure" else TABLE_CAPTION_STYLE
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(paragraph, before=HALF_LINE_SPACE_PT, after=HALF_LINE_SPACE_PT, line=BODY_LINE_SPACING_PT)
    paragraph.paragraph_format.first_line_indent = Pt(0)
    if kind == "figure":
        text = normalize_figure_caption(text)
    text_without_marker, citation_marker = split_citation_marker(text) if kind == "figure" else (text, None)
    run = paragraph.add_run(text_without_marker)
    set_run_fonts(run, east_asia=SIMSUN, ascii_font=TIMES, size_points=10.5, bold=None)
    if citation_marker:
        cite_run = paragraph.add_run(citation_marker)
        set_run_fonts(cite_run, east_asia=SIMSUN, ascii_font=TIMES, size_points=10.5, bold=None)
        cite_run.font.superscript = True
    if kind == "table":
        set_keep_next(paragraph)
    if kind == "figure":
        set_keep_lines(paragraph)
    return {"text": text_without_marker, "citation_marker": citation_marker}


def add_toc_field(document: Document) -> None:
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = r'TOC \o "1-3" \h \z \u'
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    placeholder = OxmlElement("w:t")
    placeholder.text = "Right-click and update field."
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_sep)
    run._r.append(placeholder)
    run._r.append(fld_end)


def set_border_element(parent: Any, edge: str, val: str, sz: int = 4) -> None:
    existing = parent.find(qn(f"w:{edge}"))
    if existing is None:
        existing = OxmlElement(f"w:{edge}")
        parent.append(existing)
    existing.set(qn("w:val"), val)
    existing.set(qn("w:sz"), str(sz if val not in {"nil", "none"} else 0))
    existing.set(qn("w:space"), "0")
    existing.set(qn("w:color"), "auto")


def set_table_borders(table: Any) -> None:
    tbl_pr = table._tbl.tblPr
    if tbl_pr is None:
        tbl_pr = OxmlElement("w:tblPr")
        table._tbl.insert(0, tbl_pr)
    tbl_borders = tbl_pr.find(qn("w:tblBorders"))
    if tbl_borders is None:
        tbl_borders = OxmlElement("w:tblBorders")
        tbl_pr.append(tbl_borders)
    set_border_element(tbl_borders, "top", "single", 8)
    set_border_element(tbl_borders, "bottom", "single", 8)
    for edge in ["left", "right", "insideH", "insideV"]:
        set_border_element(tbl_borders, edge, "nil", 0)


def set_cell_borders(cell: Any, borders: dict[str, tuple[str, int]]) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_borders = tc_pr.find(qn("w:tcBorders"))
    if tc_borders is None:
        tc_borders = OxmlElement("w:tcBorders")
        tc_pr.append(tc_borders)
    for edge in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        val, size = borders.get(edge, ("nil", 0))
        set_border_element(tc_borders, edge, val, size)


def format_table_body(table: Any, *, three_line: bool) -> None:
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    if three_line:
        set_table_borders(table)
        rows = list(table.rows)
        for row_index, row in enumerate(rows):
            for cell in row.cells:
                borders = {
                    "top": ("nil", 0),
                    "left": ("nil", 0),
                    "bottom": ("nil", 0),
                    "right": ("nil", 0),
                    "insideH": ("nil", 0),
                    "insideV": ("nil", 0),
                }
                if row_index == 0:
                    borders["bottom"] = ("single", 4)
                if row_index == len(rows) - 1:
                    borders["bottom"] = ("single", 8)
                set_cell_borders(cell, borders)
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.space_before = Pt(0)
                paragraph.paragraph_format.space_after = Pt(0)
                for run in paragraph.runs:
                    set_run_fonts(run, east_asia=SIMSUN, ascii_font=TIMES, size_points=10.5, bold=None)


def add_figure(document: Document, record: dict[str, Any]) -> dict[str, int]:
    files = [Path(path) for path in record.get("details", {}).get("extracted_files", [])]
    inserted = 0
    for image_file in files:
        if not image_file.exists():
            continue
        paragraph = document.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.first_line_indent = Pt(0)
        set_keep_next(paragraph)
        set_keep_lines(paragraph)
        run = paragraph.add_run()
        inline = run.add_picture(str(image_file), width=Cm(14.5))
        # The later Word COM pass converts this inline picture to a top-bottom
        # floating shape. Reserve the picture's rendered height in the anchor
        # paragraph so captions and following text stay at the original insert
        # point instead of collapsing to a single 23 pt text line.
        rendered_height_pt = max(BODY_LINE_SPACING_PT, inline.height.pt)
        if rendered_height_pt >= 330:
            paragraph.paragraph_format.page_break_before = True
        set_paragraph_spacing(paragraph, before=0, after=0, line=rendered_height_pt)
        inserted += 1
    caption = short_figure_caption(record)
    captions = 0
    citation_markers = 0
    if caption:
        caption_info = add_caption(document, caption, kind="figure")
        captions += 1
        citation_markers += 1 if caption_info.get("citation_marker") else 0
    return {"images": inserted, "captions": captions, "citation_markers": citation_markers}


def build_document(
    base_docx: Path,
    source: Path,
    outline_json: Path,
    manifest_json: Path,
    out_docx: Path,
) -> dict[str, Any]:
    outline = load_json(outline_json)
    manifest = load_json(manifest_json)
    blocks = document_blocks(source)
    heading_by_block = outline_items_by_block(outline)
    table_by_block = manifest_records_by_block(manifest, "table")
    figure_by_block = manifest_records_by_block(manifest, "figure")
    captions_to_skip = caption_skip_texts(manifest)
    body_start, source_end = body_ranges(outline)
    front_items = outline.get("front_matter") or []
    front_start = int(front_items[0]["block_index"]) if front_items else body_start
    toc_block = next((int(item["block_index"]) for item in front_items if item.get("text") == "目录"), None)

    document = Document(base_docx)
    ensure_caption_styles(document)
    ensure_new_content_section(document)
    stats = InsertStats()
    processed_blocks: list[dict[str, Any]] = []
    current_role = "front"
    body_started = False

    for block in blocks:
        if block.block_index < front_start or block.block_index > source_end:
            continue

        if toc_block is not None and toc_block < block.block_index < body_start:
            stats.skipped_source_toc_blocks += 1
            continue

        item = heading_by_block.get(block.block_index)
        if item is not None:
            text = str(item.get("text") or "")
            role = str(item.get("role") or "")
            if text == "目录":
                add_page_break(document)
                add_heading(document, item)
                add_toc_field(document)
                stats.headings += 1
                processed_blocks.append({"block": block.block_index, "type": "toc"})
                continue
            if role == "front" and stats.headings > 0:
                add_page_break(document)
            if role == "body":
                if not body_started:
                    add_page_break(document)
                    body_started = True
                elif int(item.get("level") or 1) == 1:
                    add_page_break(document)
            if role == "end":
                add_page_break(document)
            add_heading(document, item)
            stats.headings += 1
            current_role = role
            processed_blocks.append({"block": block.block_index, "type": f"heading:{role}", "text": text})
            continue

        if not block.text and block.tag == "p" and not block.has_drawing and not block.has_equation:
            stats.skipped_empty_blocks += 1
            continue

        if block.block_index in figure_by_block:
            figure_result = add_figure(document, figure_by_block[block.block_index])
            stats.figures += figure_result["images"]
            stats.figure_captions_formatted += figure_result["captions"]
            stats.figure_caption_citation_markers += figure_result["citation_markers"]
            if not figure_result["captions"]:
                stats.figure_captions_missing += 1
            processed_blocks.append({"block": block.block_index, "type": "figure", **figure_result})
            continue

        if block.tag == "p" and normalize_text(block.text) in captions_to_skip:
            stats.skipped_caption_blocks += 1
            continue

        if block.tag == "tbl" and block.block_index in table_by_block:
            record = table_by_block[block.block_index]
            caption = normalize_text(record.get("caption_before") or "")
            if caption:
                add_caption(document, caption, kind="table")
            table = append_table_element(document, block.element)
            strip_embedded_table_caption(table, caption)
            format_table_body(table, three_line=True)
            stats.data_tables += 1
            processed_blocks.append({"block": block.block_index, "type": "data-table", "table_index": block.table_index})
            continue

        if block.tag == "tbl":
            stats.unclassified_tables += 1
            processed_blocks.append({"block": block.block_index, "type": "unclassified-table", "table_index": block.table_index, "text": block.text[:160]})
            continue

        if block.has_drawing:
            stats.skipped_unknown_drawing_blocks += 1
            processed_blocks.append({"block": block.block_index, "type": "unknown-drawing-skipped", "text": block.text[:120]})
            continue

        paragraph = append_paragraph_element(document, block.element)
        if block.has_equation:
            format_equation_paragraph(paragraph)
            stats.equation_blocks += 1
            processed_blocks.append({"block": block.block_index, "type": "equation"})
        else:
            reference = current_role == "end"
            format_body_paragraph(paragraph, first_line=True, reference=reference)
            if current_role == "front":
                stats.abstract_paragraphs += 1
            elif current_role == "end":
                stats.reference_paragraphs += 1
            else:
                stats.body_paragraphs += 1
            processed_blocks.append({"block": block.block_index, "type": "paragraph", "role": current_role})

    out_docx.parent.mkdir(parents=True, exist_ok=True)
    if out_docx.exists():
        out_docx.unlink()
    document.save(out_docx)

    pdf_path = out_docx.with_suffix(".pdf")
    word_validation = update_fields_export_pdf(out_docx, pdf_path)
    stats.figure_layout_top_bottom = int(word_validation.get("TopBottomShapes") or 0) if word_validation.get("ok") else 0
    stats.figure_layout_failures = int(word_validation.get("FigureWrapFailures") or 0) if word_validation.get("ok") else 0
    validation = validate_output(out_docx, stats, manifest, outline, blocks, word_validation)
    report = {
        "base_docx": str(base_docx),
        "source": str(source),
        "outline_json": str(outline_json),
        "manifest_json": str(manifest_json),
        "outputs": {"docx": str(out_docx), "pdf": str(pdf_path)},
        "stats": asdict(stats),
        "processed_blocks_sample": processed_blocks[:80],
        "processed_blocks_total": len(processed_blocks),
        "word_validation": word_validation,
        "validation": validation,
        "overall_status": "Pass" if word_validation.get("ok") and validation.get("ok") else "Fail",
    }
    return report


def validate_output(
    out_docx: Path,
    stats: InsertStats,
    manifest: dict[str, Any],
    outline: dict[str, Any],
    blocks: list[Block],
    word_validation: dict[str, Any],
) -> dict[str, Any]:
    expected_tables = int(manifest.get("counts", {}).get("tables") or 0)
    expected_figures = int(manifest.get("image_folder_validation", {}).get("file_count") or manifest.get("counts", {}).get("figures") or 0)
    expected_headings = len(outline.get("front_matter", [])) + len(outline.get("body_outline", [])) + len(outline.get("end_matter", []))
    front_items = outline.get("front_matter") or []
    front_start = int(front_items[0]["block_index"]) if front_items else int(outline["body_start"]["block_index"])
    _, source_end = body_ranges(outline)
    expected_equation_blocks = len(
        [
            block
            for block in blocks
            if front_start <= block.block_index <= source_end and block.has_equation
        ]
    )
    failures: list[str] = []
    if stats.data_tables != expected_tables:
        failures.append(f"Expected {expected_tables} data tables, inserted {stats.data_tables}.")
    if stats.figures != expected_figures:
        failures.append(f"Expected {expected_figures} figures/images, inserted {stats.figures}.")
    if stats.figure_captions_formatted != expected_figures:
        failures.append(f"Expected {expected_figures} figure captions, formatted {stats.figure_captions_formatted}.")
    if stats.headings != expected_headings:
        failures.append(f"Expected {expected_headings} headings/front titles, inserted {stats.headings}.")
    if stats.equation_blocks != expected_equation_blocks:
        failures.append(f"Expected {expected_equation_blocks} equation blocks, inserted {stats.equation_blocks}.")
    if stats.skipped_unknown_drawing_blocks:
        failures.append(f"Skipped {stats.skipped_unknown_drawing_blocks} drawing blocks without manifest records.")
    if stats.unclassified_tables:
        failures.append(f"Encountered {stats.unclassified_tables} unclassified thesis-body tables.")
    if word_validation.get("FigureWrapFailures"):
        failures.append(f"Word COM failed while converting {word_validation.get('FigureWrapFailures')} figure layout item(s).")
    if int(word_validation.get("TopBottomShapes") or 0) < expected_figures:
        failures.append(
            f"Expected at least {expected_figures} top-bottom wrapped figures, found {word_validation.get('TopBottomShapes')}."
        )
    if int(word_validation.get("ParagraphAnchoredShapes") or 0) < expected_figures:
        failures.append(
            f"Expected at least {expected_figures} paragraph-anchored figures, found {word_validation.get('ParagraphAnchoredShapes')}."
        )
    if int(word_validation.get("LockedAnchorShapes") or 0) < expected_figures:
        failures.append(
            f"Expected at least {expected_figures} locked-anchor figures, found {word_validation.get('LockedAnchorShapes')}."
        )
    if int(word_validation.get("CenteredShapes") or 0) < expected_figures:
        failures.append(
            f"Expected at least {expected_figures} centered top-bottom figures, found {word_validation.get('CenteredShapes')}."
        )
    if int(word_validation.get("FigureCaptionPairs") or 0) != expected_figures:
        failures.append(
            f"Expected {expected_figures} figure-caption pairs, found {word_validation.get('FigureCaptionPairs')}."
        )
    if int(word_validation.get("FigureCaptionsSamePage") or 0) != expected_figures:
        failures.append(
            f"Expected {expected_figures} figures to be on the same page as their captions, found {word_validation.get('FigureCaptionsSamePage')}."
        )
    if int(word_validation.get("FigureCaptionSplits") or 0) != 0:
        failures.append(f"Found {word_validation.get('FigureCaptionSplits')} figure(s) split from their captions across pages.")
    if int(word_validation.get("InlineShapes") or 0) != 0:
        failures.append(f"Expected 0 inline figures after top-bottom conversion, found {word_validation.get('InlineShapes')}.")

    with ZipFile(out_docx) as zf:
        root = etree.fromstring(zf.read("word/document.xml"))
    actual_tables = len(root.xpath("//w:tbl", namespaces=NS))
    top_level_tables = len(root.xpath("/w:document/w:body/w:tbl", namespaces=NS))
    inline_shapes = len(root.xpath("//w:drawing", namespaces=NS))
    figure_caption_paragraphs = len(
        root.xpath(
            "//w:p[w:pPr/w:pStyle[@w:val='NEUFigureCaption']]",
            namespaces=NS,
        )
    )
    if figure_caption_paragraphs != expected_figures:
        failures.append(f"Expected {expected_figures} styled figure captions, found {figure_caption_paragraphs}.")
    if top_level_tables < expected_tables:
        failures.append(f"Expected at least {expected_tables} top-level data tables, found {top_level_tables}.")
    if inline_shapes < expected_figures:
        failures.append(f"Expected at least {expected_figures} drawings, found {inline_shapes}.")
    equation_nodes = len(root.xpath("//m:oMath|//m:oMathPara", namespaces=NS))
    if equation_nodes < expected_equation_blocks:
        failures.append(f"Expected at least {expected_equation_blocks} OMML equation nodes, found {equation_nodes}.")
    return {
        "ok": not failures,
        "failures": failures,
        "expected": {
            "data_tables": expected_tables,
            "figures": expected_figures,
            "figure_captions": expected_figures,
            "headings": expected_headings,
            "equation_blocks": expected_equation_blocks,
        },
        "actual": {
            "inserted_data_tables": stats.data_tables,
            "inserted_figures": stats.figures,
            "formatted_figure_captions": stats.figure_captions_formatted,
            "styled_figure_caption_paragraphs": figure_caption_paragraphs,
            "figure_caption_citation_markers": stats.figure_caption_citation_markers,
            "inserted_headings": stats.headings,
            "inserted_equation_blocks": stats.equation_blocks,
            "all_tables_in_docx_xml": actual_tables,
            "top_level_tables_in_docx_xml": top_level_tables,
            "drawings_in_docx_xml": inline_shapes,
            "top_bottom_shapes_word": word_validation.get("TopBottomShapes"),
            "paragraph_anchored_shapes_word": word_validation.get("ParagraphAnchoredShapes"),
            "locked_anchor_shapes_word": word_validation.get("LockedAnchorShapes"),
            "centered_shapes_word": word_validation.get("CenteredShapes"),
            "figure_caption_pairs_word": word_validation.get("FigureCaptionPairs"),
            "figure_captions_same_page_word": word_validation.get("FigureCaptionsSamePage"),
            "figure_caption_splits_word": word_validation.get("FigureCaptionSplits"),
            "figure_page_break_repairs_word": word_validation.get("FigurePageBreakRepairs"),
            "inline_shapes_word": word_validation.get("InlineShapes"),
            "omml_equation_nodes_in_docx_xml": equation_nodes,
        },
    }


def write_markdown(report: dict[str, Any], output: Path) -> None:
    stats = report["stats"]
    validation = report.get("validation", {})
    word = report.get("word_validation", {})
    lines = [
        "# Part 5 Body And Asset Insertion Report",
        "",
        f"- Output DOCX: `{report['outputs']['docx']}`",
        f"- Output PDF: `{report['outputs']['pdf']}`",
        f"- Overall status: {report['overall_status']}",
        f"- Word open/update/export validation: {'Pass' if word.get('ok') else 'Fail'}",
        f"- Structural validation: {'Pass' if validation.get('ok') else 'Fail'}",
        "",
        "## Inserted Counts",
        "",
        f"- Headings/front titles: {stats['headings']}",
        f"- Abstract/front paragraphs: {stats['abstract_paragraphs']}",
        f"- Body paragraphs: {stats['body_paragraphs']}",
        f"- Reference/acknowledgement paragraphs: {stats['reference_paragraphs']}",
        f"- Data tables formatted as three-line tables: {stats['data_tables']}",
        f"- Unclassified thesis-body tables: {stats['unclassified_tables']}",
        f"- Figures/images inserted from media folder: {stats['figures']}",
        f"- Figure captions formatted below figures: {stats['figure_captions_formatted']}",
        f"- Figure caption citation markers preserved as superscript: {stats['figure_caption_citation_markers']}",
        f"- Figures converted to top-bottom layout: {stats['figure_layout_top_bottom']}",
        f"- Figures anchored to their own paragraphs: {word.get('ParagraphAnchoredShapes', 'unknown')}",
        f"- Figure anchors locked: {word.get('LockedAnchorShapes', 'unknown')}",
        f"- Figure-caption pairs on the same page: {word.get('FigureCaptionsSamePage', 'unknown')}",
        f"- Figure page-break repairs applied: {word.get('FigurePageBreakRepairs', 'unknown')}",
        f"- Equation blocks copied as Word OMML: {stats['equation_blocks']}",
        f"- Source manual TOC blocks skipped: {stats['skipped_source_toc_blocks']}",
        f"- Caption blocks skipped because captions were reinserted with assets: {stats['skipped_caption_blocks']}",
        "",
        "## Rules Applied",
        "",
        "- Pages 1-4 come from the locked Part 1 front-matter output and were not globally reformatted.",
        "- Source manual TOC entries were skipped; a real Word TOC field was inserted and updated through Word COM.",
        "- Data tables were inserted from source content and converted to the NEU three-line table format.",
        "- Thesis-body tables are either inserted as data tables or reported as unclassified; unclassified tables cause validation failure.",
        "- Figures were inserted from `part3_extracted_media/`, captions were placed below each figure, Word COM converted figures to top-bottom wrapping, and the validator requires each figure to remain on the same page as its caption.",
        "- Figure captions use `图{chapter}.{number} 标题` numbering, centered SimSun/Times New Roman 10.5 pt, 0.5 line before/after, and fixed 23 pt line spacing.",
        "- OMML equations were copied as Word equation content. LaTeX transcription/review remains a later formula-specific checkpoint.",
    ]
    if validation.get("failures"):
        lines.extend(["", "## Failures", ""])
        for failure in validation["failures"]:
            lines.append(f"- {failure}")
    output.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main() -> None:
    parser = argparse.ArgumentParser(description="Insert thesis body text, figures, tables, and equations after fixed front matter.")
    parser.add_argument("--base", required=True, type=Path, help="Part 1 fixed front matter DOCX.")
    parser.add_argument("--source", required=True, type=Path)
    parser.add_argument("--outline", required=True, type=Path)
    parser.add_argument("--manifest", required=True, type=Path)
    parser.add_argument("--out-docx", required=True, type=Path)
    parser.add_argument("--report-json", type=Path)
    parser.add_argument("--report-md", type=Path)
    args = parser.parse_args()

    report = build_document(args.base, args.source, args.outline, args.manifest, args.out_docx)
    report_json = args.report_json or args.out_docx.with_name("part5_body_assets_report.json")
    report_md = args.report_md or args.out_docx.with_name("part5_body_assets_report.md")
    report_json.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    write_markdown(report, report_md)
    print(
        json.dumps(
            {
                "json": str(report_json),
                "markdown": str(report_md),
                "docx": report["outputs"]["docx"],
                "pdf": report["outputs"]["pdf"],
                "overall_status": report["overall_status"],
                "stats": report["stats"],
                "validation": report["validation"],
                "word_validation": report["word_validation"],
            },
            ensure_ascii=False,
            indent=2,
        )
    )


if __name__ == "__main__":
    main()
