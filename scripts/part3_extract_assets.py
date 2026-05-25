from __future__ import annotations

import argparse
import copy
import json
import posixpath
import re
import shutil
import subprocess
from collections import defaultdict
from dataclasses import dataclass, asdict
from pathlib import Path
from typing import Any
from zipfile import ZIP_DEFLATED, ZipFile

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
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

SIMSUN = "\u5b8b\u4f53"
SIMHEI = "\u9ed1\u4f53"
TIMES = "Times New Roman"


@dataclass
class Block:
    block_index: int
    tag: str
    paragraph_index: int | None
    table_index: int | None
    text: str
    element: Any


@dataclass
class AssetRecord:
    asset_id: str
    asset_type: str
    subtype: str
    block_index: int
    paragraph_index: int | None
    table_index: int | None
    nearest_heading: str | None
    heading_path: list[str]
    caption_before: str | None
    caption_after: str | None
    text_preview: str
    details: dict[str, Any]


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


def word_open_check(paths: list[Path]) -> dict[str, Any]:
    escaped = "@(" + ",".join(ps_quote(path) for path in paths) + ")"
    script = f"""
$paths = {escaped}
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$rows = @()
try {{
  foreach ($path in $paths) {{
    $doc = $word.Documents.Open($path, $false, $true)
    $doc.Repaginate()
    $rows += [PSCustomObject]@{{
      Path = $path
      Pages = $doc.ComputeStatistics(2)
      Sections = $doc.Sections.Count
      Paragraphs = $doc.Paragraphs.Count
      Tables = $doc.Tables.Count
      InlineShapes = $doc.InlineShapes.Count
    }}
    $doc.Close($false)
  }}
  $rows | ConvertTo-Json -Depth 4
}} finally {{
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
    return {"ok": True, "documents": parsed if isinstance(parsed, list) else [parsed]}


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
                )
            )
    return blocks


def table_elements(source: Path) -> dict[int, Any]:
    with ZipFile(source) as zf:
        document = etree.fromstring(zf.read("word/document.xml"))
    tables: dict[int, Any] = {}
    table_index = 0
    for child in document.find("w:body", NS):
        if etree.QName(child).localname == "tbl":
            table_index += 1
            tables[table_index] = child
    return tables


def rel_id_to_media(source: Path) -> dict[str, str]:
    with ZipFile(source) as zf:
        rels = etree.fromstring(zf.read("word/_rels/document.xml.rels"))
    mapping: dict[str, str] = {}
    for rel in rels.xpath("//rel:Relationship", namespaces=NS):
        if rel.get("Type") == IMAGE_REL_TYPE:
            mapping[rel.get("Id")] = posixpath.normpath("word/" + rel.get("Target"))
    return mapping


def image_relationships(source: Path) -> dict[str, str]:
    with ZipFile(source) as zf:
        rels = etree.fromstring(zf.read("word/_rels/document.xml.rels"))
    mapping: dict[str, str] = {}
    for rel in rels.xpath("//rel:Relationship", namespaces=NS):
        if rel.get("Type") == IMAGE_REL_TYPE:
            mapping[rel.get("Id")] = rel.get("Target")
    return mapping


def load_outline(outline_json: Path) -> dict[str, Any]:
    return json.loads(outline_json.read_text(encoding="utf-8"))


def outline_ranges(outline: dict[str, Any]) -> list[dict[str, Any]]:
    items = outline.get("front_matter", []) + outline.get("body_outline", []) + outline.get("end_matter", [])
    return sorted(items, key=lambda item: item["block_index"])


def heading_for_block(block_index: int, items: list[dict[str, Any]]) -> tuple[dict[str, Any] | None, list[str]]:
    current: dict[str, Any] | None = None
    stack: dict[int, dict[str, Any]] = {}
    for item in items:
        if item["block_index"] > block_index:
            break
        if item.get("role") in {"body", "end", "front"}:
            level = max(1, int(item.get("level") or 1))
            stack[level] = item
            for key in list(stack):
                if key > level:
                    del stack[key]
            current = item
    path = [stack[key]["text"] for key in sorted(stack) if stack[key]["block_index"] <= block_index]
    return current, path


def nearest_caption(blocks: list[Block], block_index: int, direction: int) -> str | None:
    start = block_index - 2 if direction < 0 else block_index
    stop = max(-1, start - 4) if direction < 0 else min(len(blocks), start + 4)
    indices = range(start, stop, -1) if direction < 0 else range(start, stop)
    for idx in indices:
        if idx < 0 or idx >= len(blocks):
            continue
        text = blocks[idx].text
        if re.match(r"^(图|表)\s*[A-Z]?\d+[-\.]\d+|^(图|表)\s*\d+[-\.]\d+", text):
            return text
    return None


def table_cell_paragraph_texts(tbl_el: Any) -> list[str]:
    texts: list[str] = []
    for paragraph in tbl_el.xpath("./w:tr[1]/w:tc[1]/w:p", namespaces=NS):
        text = normalize_text("".join(paragraph.xpath(".//w:t/text()", namespaces=NS)))
        if text:
            texts.append(text)
    return texts


def embedded_table_caption(tbl_el: Any) -> str | None:
    texts = table_cell_paragraph_texts(tbl_el)
    if not texts:
        return None
    first = texts[0]
    if re.match(r"^表\s*[A-Z]?\d+[-\.]\d+\s+\S+", first):
        return first
    return None


def table_shape(tbl_el: Any) -> tuple[int, int]:
    rows = tbl_el.xpath("./w:tr", namespaces=NS)
    max_cols = 0
    for row in rows:
        max_cols = max(max_cols, len(row.xpath("./w:tc", namespaces=NS)))
    return len(rows), max_cols


def classify_table(tbl_el: Any, text: str) -> str:
    rows, cols = table_shape(tbl_el)
    drawings = len(tbl_el.xpath(".//w:drawing", namespaces=NS))
    math_nodes = len(tbl_el.xpath(".//m:oMath|.//m:oMathPara", namespaces=NS))
    starts_with_figure = bool(re.match(r"^图\s*[A-Z]?\d+[-\.]\d+|^图\s*\d+[-\.]\d+", text))
    starts_with_table = bool(re.match(r"^表\s*[A-Z]?\d+[-\.]\d+|^表\s*\d+[-\.]\d+", text))
    if drawings > 0 or (rows == 1 and cols == 1 and starts_with_figure):
        return "figure-container"
    if starts_with_table:
        return "data-table"
    if rows <= 2 and cols <= 2 and not starts_with_table:
        return "unclassified-table"
    if rows == 1 and cols == 1 and len(text) > 160:
        return "data-table" if embedded_table_caption(tbl_el) else "unclassified-table"
    if starts_with_table and rows <= 2 and cols <= 2:
        return "data-table"
    if rows >= 2 and cols >= 2:
        return "data-table"
    if math_nodes:
        return "equation-layout"
    return "unclassified-table"


def image_rids(element: Any) -> list[str]:
    rids = element.xpath(".//a:blip/@r:embed", namespaces=NS)
    return list(dict.fromkeys(rids))


def math_text(element: Any) -> str:
    return normalize_text("".join(element.xpath(".//m:t/text()|.//w:t/text()", namespaces=NS)))


def make_base_doc(title: str) -> Document:
    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin = Cm(3)
    section.right_margin = Cm(2.5)
    styles = doc.styles
    styles["Normal"].font.name = TIMES
    styles["Normal"]._element.rPr.rFonts.set(qn("w:eastAsia"), SIMSUN)
    styles["Normal"].font.size = Pt(10.5)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(title)
    run.bold = True
    run.font.name = TIMES
    run._element.rPr.rFonts.set(qn("w:eastAsia"), SIMHEI)
    run.font.size = Pt(16)
    return doc


def add_meta(doc: Document, record: AssetRecord) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(3)
    r = p.add_run(
        f"{record.asset_id} | {record.subtype} | block {record.block_index}"
        + (f" | table {record.table_index}" if record.table_index else "")
        + (f" | paragraph {record.paragraph_index}" if record.paragraph_index else "")
    )
    r.bold = True
    r.font.name = TIMES
    r._element.rPr.rFonts.set(qn("w:eastAsia"), SIMHEI)
    r.font.size = Pt(10.5)
    lines = []
    if record.heading_path:
        lines.append("Heading: " + " > ".join(record.heading_path))
    if record.caption_before:
        lines.append("Caption before: " + record.caption_before)
    if record.caption_after:
        lines.append("Caption after: " + record.caption_after)
    if record.text_preview:
        lines.append("Preview: " + record.text_preview[:160])
    for line in lines:
        p2 = doc.add_paragraph(line)
        p2.paragraph_format.space_after = Pt(0)
        for run in p2.runs:
            run.font.size = Pt(9)


def append_ooxml_paragraph(doc: Document, text: str = "") -> Any:
    p = doc.add_paragraph(text)
    return p


def insert_before_sect_pr(doc: Document, element: Any) -> None:
    body = doc.element.body
    sect_pr = body.sectPr
    if sect_pr is None:
        body.append(element)
    else:
        sect_pr.addprevious(element)


def append_table_element(doc: Document, tbl_el: Any) -> None:
    insert_before_sect_pr(doc, copy.deepcopy(tbl_el))
    doc.add_paragraph()


def append_paragraph_element(doc: Document, p_el: Any) -> None:
    insert_before_sect_pr(doc, copy.deepcopy(p_el))


def save_with_media(
    base_doc: Document,
    output: Path,
    source: Path,
    media_paths: set[str],
    relationship_ids: set[str] | None = None,
) -> None:
    temp = output.with_suffix(".tmp.docx")
    patched = output.with_suffix(".patched.docx")
    base_doc.save(temp)
    relationship_ids = relationship_ids or set()
    if media_paths or relationship_ids:
        rel_targets = image_relationships(source)
        with ZipFile(source) as src, ZipFile(temp) as original, ZipFile(patched, "w", ZIP_DEFLATED) as dst:
            original_names = set(original.namelist())
            for item in original.infolist():
                if item.filename == "word/_rels/document.xml.rels":
                    continue
                dst.writestr(item, original.read(item.filename))
            for media in sorted(media_paths):
                if media in original_names:
                    continue
                dst.writestr(media, src.read(media))
            if relationship_ids:
                rels_path = "word/_rels/document.xml.rels"
                rels = etree.fromstring(original.read(rels_path))
                existing_ids = {rel.get("Id") for rel in rels.xpath("//rel:Relationship", namespaces=NS)}
                for rid in sorted(relationship_ids):
                    if rid in existing_ids or rid not in rel_targets:
                        continue
                    rel = etree.Element(f"{{{REL_NS}}}Relationship")
                    rel.set("Id", rid)
                    rel.set("Type", IMAGE_REL_TYPE)
                    rel.set("Target", rel_targets[rid])
                    rels.append(rel)
                dst.writestr(
                    rels_path,
                    etree.tostring(rels, xml_declaration=True, encoding="UTF-8", standalone=True),
                )
            else:
                dst.writestr("word/_rels/document.xml.rels", original.read("word/_rels/document.xml.rels"))
        temp.unlink()
        temp = patched
    if output.exists():
        output.unlink()
    temp.replace(output)


def add_table_documents(
    source: Path,
    blocks: list[Block],
    outline_items: list[dict[str, Any]],
    output_docx: Path,
) -> tuple[list[AssetRecord], set[str]]:
    doc = make_base_doc("Extracted Tables")
    records: list[AssetRecord] = []
    media_paths: set[str] = set()
    table_counter = 0
    for block in blocks:
        if block.tag != "tbl":
            continue
        subtype = classify_table(block.element, block.text)
        if subtype != "data-table":
            continue
        if block.block_index < outline_items[0]["block_index"]:
            continue
        table_counter += 1
        heading, path = heading_for_block(block.block_index, outline_items)
        rows, cols = table_shape(block.element)
        record = AssetRecord(
            asset_id=f"T{table_counter:03d}",
            asset_type="table",
            subtype=subtype,
            block_index=block.block_index,
            paragraph_index=None,
            table_index=block.table_index,
            nearest_heading=heading["text"] if heading else None,
            heading_path=path,
            caption_before=nearest_caption(blocks, block.block_index, -1) or embedded_table_caption(block.element),
            caption_after=nearest_caption(blocks, block.block_index, 1),
            text_preview=block.text,
            details={"rows": rows, "columns": cols},
        )
        records.append(record)
        add_meta(doc, record)
        append_table_element(doc, block.element)
    save_with_media(doc, output_docx, source, media_paths)
    return records, media_paths


def extract_figure_files(
    source: Path,
    blocks: list[Block],
    outline_items: list[dict[str, Any]],
    extracted_media_dir: Path,
) -> tuple[list[AssetRecord], set[str]]:
    rid_map = rel_id_to_media(source)
    if extracted_media_dir.exists():
        shutil.rmtree(extracted_media_dir)
    extracted_media_dir.mkdir(parents=True, exist_ok=True)
    records: list[AssetRecord] = []
    media_paths: set[str] = set()
    seen_locations: set[tuple[int, str]] = set()
    figure_counter = 0
    for block in blocks:
        rids = image_rids(block.element)
        if not rids:
            continue
        if block.block_index < outline_items[0]["block_index"]:
            continue
        if block.tag == "tbl" and classify_table(block.element, block.text) == "data-table":
            continue
        figure_counter += 1
        heading, path = heading_for_block(block.block_index, outline_items)
        medias = [rid_map[rid] for rid in rids if rid in rid_map]
        key = (block.block_index, ",".join(rids))
        if key in seen_locations:
            continue
        seen_locations.add(key)
        image_files: list[Path] = []
        with ZipFile(source) as zf:
            for image_index, media in enumerate(medias, start=1):
                source_name = posixpath.basename(media)
                extracted = extracted_media_dir / f"F{figure_counter:03d}_{image_index:02d}_{source_name}"
                extracted.write_bytes(zf.read(media))
                image_files.append(extracted)
        subtype = "figure-container-table" if block.tag == "tbl" else "image-paragraph"
        record = AssetRecord(
            asset_id=f"F{figure_counter:03d}",
            asset_type="figure",
            subtype=subtype,
            block_index=block.block_index,
            paragraph_index=block.paragraph_index,
            table_index=block.table_index,
            nearest_heading=heading["text"] if heading else None,
            heading_path=path,
            caption_before=nearest_caption(blocks, block.block_index, -1),
            caption_after=nearest_caption(blocks, block.block_index, 1),
            text_preview=block.text,
            details={
                "relationship_ids": rids,
                "media": medias,
                "extracted_files": [str(path) for path in image_files],
                "copy_mode": "reinserted_picture_file",
            },
        )
        records.append(record)
    return records, media_paths


def add_equation_documents(
    source: Path,
    blocks: list[Block],
    outline_items: list[dict[str, Any]],
    output_docx: Path,
) -> tuple[list[AssetRecord], set[str]]:
    doc = make_base_doc("Extracted Equations")
    records: list[AssetRecord] = []
    media_paths: set[str] = set()
    eq_counter = 0
    for block in blocks:
        math_nodes = block.element.xpath(".//m:oMathPara|.//m:oMath", namespaces=NS)
        if not math_nodes:
            continue
        if block.block_index < outline_items[0]["block_index"]:
            continue
        for math_node in math_nodes:
            eq_counter += 1
            heading, path = heading_for_block(block.block_index, outline_items)
            record = AssetRecord(
                asset_id=f"E{eq_counter:03d}",
                asset_type="equation",
                subtype=etree.QName(math_node).localname,
                block_index=block.block_index,
                paragraph_index=block.paragraph_index,
                table_index=block.table_index,
                nearest_heading=heading["text"] if heading else None,
                heading_path=path,
                caption_before=nearest_caption(blocks, block.block_index, -1),
                caption_after=nearest_caption(blocks, block.block_index, 1),
                text_preview=math_text(math_node) or block.text,
                details={"latex_status": "not_transcribed"},
            )
            records.append(record)
            add_meta(doc, record)
            paragraph = doc.add_paragraph()
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph._p.append(copy.deepcopy(math_node))
    save_with_media(doc, output_docx, source, media_paths)
    return records, media_paths


def build_manifest(
    source: Path,
    outline_json: Path,
    out_dir: Path,
) -> dict[str, Any]:
    out_dir.mkdir(parents=True, exist_ok=True)
    outline = load_outline(outline_json)
    items = outline_ranges(outline)
    blocks = document_blocks(source)
    paths = {
        "tables_docx": out_dir / "part3_tables.docx",
        "figures_dir": out_dir / "part3_extracted_media",
        "equations_docx": out_dir / "part3_equations.docx",
    }
    old_figures_docx = out_dir / "part3_figures.docx"
    if old_figures_docx.exists():
        old_figures_docx.unlink()
    table_records, table_media = add_table_documents(source, blocks, items, paths["tables_docx"])
    figure_records, figure_media = extract_figure_files(source, blocks, items, paths["figures_dir"])
    equation_records, equation_media = add_equation_documents(source, blocks, items, paths["equations_docx"])

    all_records = table_records + figure_records + equation_records
    by_heading: dict[str, dict[str, int]] = defaultdict(lambda: {"table": 0, "figure": 0, "equation": 0})
    for record in all_records:
        key = " > ".join(record.heading_path) if record.heading_path else "(unknown)"
        by_heading[key][record.asset_type] += 1

    extracted_table_indices = {record.table_index for record in table_records}
    extracted_figure_table_indices = {record.table_index for record in figure_records if record.table_index}
    unclassified_tables = []
    for block in blocks:
        if block.tag != "tbl":
            continue
        if block.table_index in extracted_table_indices or block.table_index in extracted_figure_table_indices:
            continue
        if block.block_index >= items[0]["block_index"]:
            subtype = classify_table(block.element, block.text)
            if subtype != "data-table":
                unclassified_tables.append(
                    {
                        "table_index": block.table_index,
                        "block_index": block.block_index,
                        "classification": subtype,
                        "preview": block.text[:160],
                    }
                )

    manifest = {
        "source": str(source),
        "outline_json": str(outline_json),
        "outputs": {key: str(value) for key, value in paths.items()},
        "counts": {
            "tables": len(table_records),
            "figures": len(figure_records),
            "equations": len(equation_records),
            "unclassified_tables": len(unclassified_tables),
        },
        "records": [asdict(record) for record in all_records],
        "by_heading": by_heading,
        "unclassified_tables": unclassified_tables,
        "media_copied": sorted(table_media | figure_media | equation_media),
    }
    validation = word_open_check([paths["tables_docx"], paths["equations_docx"]])
    manifest["validation"] = validation
    image_file_count = sum(1 for path in paths["figures_dir"].iterdir() if path.is_file()) if paths["figures_dir"].exists() else 0
    expected_image_file_count = sum(len(record.details.get("extracted_files", [])) for record in figure_records)
    manifest["image_folder_validation"] = {
        "ok": paths["figures_dir"].exists() and image_file_count == expected_image_file_count,
        "file_count": image_file_count,
        "expected_file_count": expected_image_file_count,
    }
    return manifest


def write_markdown(manifest: dict[str, Any], output: Path) -> None:
    lines = [
        "# Part 3 Asset Extraction Report",
        "",
        f"- Source: `{manifest['source']}`",
        f"- Tables DOCX: `{manifest['outputs']['tables_docx']}`",
        f"- Figures/images folder: `{manifest['outputs']['figures_dir']}`",
        f"- Equations DOCX: `{manifest['outputs']['equations_docx']}`",
        f"- Data tables extracted: {manifest['counts']['tables']}",
        f"- Figures/images extracted: {manifest['counts']['figures']}",
        f"- Equations extracted: {manifest['counts']['equations']}",
        f"- Unclassified tables: {manifest['counts']['unclassified_tables']}",
        f"- Word open validation: {'Pass' if manifest.get('validation', {}).get('ok') else 'Fail'}",
        f"- Image folder validation: {'Pass' if manifest.get('image_folder_validation', {}).get('ok') else 'Fail'}; files={manifest.get('image_folder_validation', {}).get('file_count', 0)}",
        "",
        "## Classification Rules",
        "",
        "- Data tables are Word tables with semantic row/column data. They go to `part3_tables.docx`.",
        "- Figure-container tables are extracted as figures/images. Other thesis-body tables must be classified as data tables or reported as unclassified.",
        "- Figure/image containers are extracted as image files under `part3_extracted_media`; `part3_assets_manifest.json` is the source of truth for their original locations and captions.",
        "- OMML equations go to `part3_equations.docx`; LaTeX transcription is deferred for review.",
        "",
        "## By Heading",
        "",
    ]
    for heading, counts in manifest["by_heading"].items():
        lines.append(f"- {heading}: tables={counts['table']}, figures={counts['figure']}, equations={counts['equation']}")
    if manifest["unclassified_tables"]:
        lines.extend(["", "## Unclassified Tables", ""])
        for item in manifest["unclassified_tables"][:80]:
            lines.append(
                f"- table {item['table_index']} block {item['block_index']} `{item['classification']}`: {item['preview']}"
            )
    output.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main() -> None:
    parser = argparse.ArgumentParser(description="Extract thesis tables, figures/images, and equations into review assets.")
    parser.add_argument("--source", required=True, type=Path)
    parser.add_argument("--outline", required=True, type=Path)
    parser.add_argument("--out-dir", required=True, type=Path)
    args = parser.parse_args()

    manifest = build_manifest(args.source, args.outline, args.out_dir)
    json_path = args.out_dir / "part3_assets_manifest.json"
    md_path = args.out_dir / "part3_assets_report.md"
    json_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    write_markdown(manifest, md_path)
    print(json.dumps({"json": str(json_path), "markdown": str(md_path), **manifest["counts"]}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
