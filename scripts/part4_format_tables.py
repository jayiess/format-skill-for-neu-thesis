from __future__ import annotations

import argparse
import copy
import json
import subprocess
from dataclasses import dataclass, asdict
from pathlib import Path
from typing import Any
from zipfile import ZipFile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from lxml import etree


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W_NS}

SIMSUN = "\u5b8b\u4f53"
TIMES = "Times New Roman"

CAPTION_STYLE = "NEU Table Caption"
TABLE_BODY_STYLE = "NEU Table Body"


@dataclass
class TableFormatRecord:
    asset_id: str
    source_table_index: int
    block_index: int
    caption: str | None
    heading_path: list[str]
    rows: int
    columns: int
    status: str
    notes: list[str]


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


def word_open_check(path: Path) -> dict[str, Any]:
    script = f"""
$path = {ps_quote(path)}
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {{
  $doc = $word.Documents.Open($path, $false, $true)
  $doc.Repaginate()
  $row = [PSCustomObject]@{{
    Path = $path
    Pages = $doc.ComputeStatistics(2)
    Sections = $doc.Sections.Count
    Paragraphs = $doc.Paragraphs.Count
    Tables = $doc.Tables.Count
    InlineShapes = $doc.InlineShapes.Count
  }}
  $doc.Close($false)
  $row | ConvertTo-Json -Depth 4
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
        return {"ok": True, "document": json.loads(output)}
    except json.JSONDecodeError:
        return {"ok": False, "output": output}


def load_manifest(manifest_path: Path) -> dict[str, Any]:
    return json.loads(manifest_path.read_text(encoding="utf-8"))


def data_table_records(manifest: dict[str, Any]) -> list[dict[str, Any]]:
    records = [
        record
        for record in manifest.get("records", [])
        if record.get("asset_type") == "table" and record.get("subtype") == "data-table"
    ]
    return sorted(records, key=lambda record: (record.get("block_index") or 0, record.get("table_index") or 0))


def source_table_elements(source: Path) -> dict[int, Any]:
    with ZipFile(source) as zf:
        document = etree.fromstring(zf.read("word/document.xml"))
    tables: dict[int, Any] = {}
    table_index = 0
    for child in document.find("w:body", NS):
        if etree.QName(child).localname == "tbl":
            table_index += 1
            tables[table_index] = child
    return tables


def table_shape(tbl_el: Any) -> tuple[int, int]:
    rows = tbl_el.xpath("./w:tr", namespaces=NS)
    max_cols = 0
    for row in rows:
        max_cols = max(max_cols, len(row.xpath("./w:tc", namespaces=NS)))
    return len(rows), max_cols


def ensure_styles(doc: Document) -> None:
    styles = doc.styles
    if CAPTION_STYLE not in styles:
        style = styles.add_style(CAPTION_STYLE, WD_STYLE_TYPE.PARAGRAPH)
    else:
        style = styles[CAPTION_STYLE]
    style.font.name = TIMES
    style._element.rPr.rFonts.set(qn("w:eastAsia"), SIMSUN)
    style.font.size = Pt(10.5)
    style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    style.paragraph_format.space_before = Pt(7.8)
    style.paragraph_format.space_after = Pt(7.8)
    style.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    style.paragraph_format.line_spacing = Pt(23)

    if TABLE_BODY_STYLE not in styles:
        style = styles.add_style(TABLE_BODY_STYLE, WD_STYLE_TYPE.CHARACTER)
    else:
        style = styles[TABLE_BODY_STYLE]
    style.font.name = TIMES
    style._element.rPr.rFonts.set(qn("w:eastAsia"), SIMSUN)
    style.font.size = Pt(10.5)


def set_run_font(run: Any, *, size_pt: float = 10.5) -> None:
    run.font.name = TIMES
    run.font.size = Pt(size_pt)
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.rFonts
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.append(r_fonts)
    r_fonts.set(qn("w:ascii"), TIMES)
    r_fonts.set(qn("w:hAnsi"), TIMES)
    r_fonts.set(qn("w:eastAsia"), SIMSUN)
    r_fonts.set(qn("w:cs"), TIMES)


def add_caption(doc: Document, caption: str) -> None:
    paragraph = doc.add_paragraph(style=CAPTION_STYLE)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(7.8)
    paragraph.paragraph_format.space_after = Pt(7.8)
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    paragraph.paragraph_format.line_spacing = Pt(23)
    run = paragraph.add_run(caption)
    set_run_font(run, size_pt=10.5)


def strip_embedded_table_caption(table: Any, caption: str | None) -> None:
    if not caption or not table.rows or not table.rows[0].cells:
        return
    cell = table.rows[0].cells[0]
    for paragraph in list(cell.paragraphs):
        text = " ".join(paragraph.text.split())
        if text.startswith(caption):
            if text == caption:
                paragraph._element.getparent().remove(paragraph._element)
            else:
                for run in paragraph.runs:
                    run.text = run.text.replace(caption, "", 1).lstrip()
            return


def insert_before_sect_pr(doc: Document, element: Any) -> None:
    body = doc.element.body
    sect_pr = body.sectPr
    if sect_pr is None:
        body.append(element)
    else:
        sect_pr.addprevious(element)


def append_source_table(doc: Document, tbl_el: Any) -> Any:
    insert_before_sect_pr(doc, copy.deepcopy(tbl_el))
    return doc.tables[-1]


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
    set_border_element(tbl_borders, "left", "nil", 0)
    set_border_element(tbl_borders, "right", "nil", 0)
    set_border_element(tbl_borders, "insideH", "nil", 0)
    set_border_element(tbl_borders, "insideV", "nil", 0)


def set_cell_borders(cell: Any, borders: dict[str, tuple[str, int]]) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_borders = tc_pr.find(qn("w:tcBorders"))
    if tc_borders is None:
        tc_borders = OxmlElement("w:tcBorders")
        tc_pr.append(tc_borders)
    for edge in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        val, size = borders.get(edge, ("nil", 0))
        set_border_element(tc_borders, edge, val, size)


def format_table_body(table: Any) -> None:
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.space_before = Pt(0)
                paragraph.paragraph_format.space_after = Pt(0)
                for run in paragraph.runs:
                    set_run_font(run, size_pt=10.5)


def format_three_line_table(table: Any) -> None:
    set_table_borders(table)
    rows = list(table.rows)
    if not rows:
        return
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
    format_table_body(table)


def make_base_doc() -> Document:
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
    ensure_styles(doc)
    return doc


def build_formatted_tables(source: Path, manifest_path: Path, out_dir: Path) -> dict[str, Any]:
    out_dir.mkdir(parents=True, exist_ok=True)
    manifest = load_manifest(manifest_path)
    records = data_table_records(manifest)
    source_tables = source_table_elements(source)
    doc = make_base_doc()
    report_records: list[TableFormatRecord] = []

    for record in records:
        notes: list[str] = []
        source_table_index = int(record["table_index"])
        tbl_el = source_tables.get(source_table_index)
        if tbl_el is None:
            report_records.append(
                TableFormatRecord(
                    asset_id=record["asset_id"],
                    source_table_index=source_table_index,
                    block_index=int(record["block_index"]),
                    caption=record.get("caption_before"),
                    heading_path=record.get("heading_path") or [],
                    rows=0,
                    columns=0,
                    status="Fail",
                    notes=["Source table was not found."],
                )
            )
            continue

        rows, columns = table_shape(tbl_el)
        caption = record.get("caption_before")
        status = "Pass"
        if not caption:
            status = "Fail"
            notes.append("Missing table caption above the data table.")
            caption = f"{record['asset_id']} MISSING TABLE CAPTION"

        add_caption(doc, caption)
        table = append_source_table(doc, tbl_el)
        strip_embedded_table_caption(table, caption)
        format_three_line_table(table)
        trailing = doc.add_paragraph()
        trailing.paragraph_format.space_before = Pt(0)
        trailing.paragraph_format.space_after = Pt(0)

        report_records.append(
            TableFormatRecord(
                asset_id=record["asset_id"],
                source_table_index=source_table_index,
                block_index=int(record["block_index"]),
                caption=record.get("caption_before"),
                heading_path=record.get("heading_path") or [],
                rows=rows,
                columns=columns,
                status=status,
                notes=notes,
            )
        )

    output_docx = out_dir / "part4_formatted_tables.docx"
    if output_docx.exists():
        output_docx.unlink()
    doc.save(output_docx)

    table_audit = audit_table_borders(output_docx, expected_count=len(records))
    word_validation = word_open_check(output_docx)
    report = {
        "source": str(source),
        "manifest": str(manifest_path),
        "outputs": {"formatted_tables_docx": str(output_docx)},
        "counts": {
            "data_tables_in_manifest": len(records),
            "formatted_tables": len(report_records),
            "caption_failures": sum(1 for item in report_records if item.status == "Fail"),
        },
        "records": [asdict(item) for item in report_records],
        "table_format_validation": table_audit,
        "word_open_validation": word_validation,
        "overall_status": "Pass"
        if (
            report_records
            and all(item.status == "Pass" for item in report_records)
            and table_audit.get("ok")
            and word_validation.get("ok")
        )
        else "Fail",
    }

    json_path = out_dir / "part4_tables_report.json"
    md_path = out_dir / "part4_tables_report.md"
    json_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    write_markdown(report, md_path)
    return {"json": str(json_path), "markdown": str(md_path), **report}


def border_val(element: Any, edge: str) -> str | None:
    border = element.find(qn(f"w:{edge}"))
    return None if border is None else border.get(qn("w:val"))


def audit_table_borders(docx_path: Path, expected_count: int) -> dict[str, Any]:
    failures: list[dict[str, Any]] = []
    with ZipFile(docx_path) as zf:
        root = etree.fromstring(zf.read("word/document.xml"))
    tables = root.xpath("//w:tbl", namespaces=NS)
    if len(tables) != expected_count:
        failures.append({"table": None, "issue": f"Expected {expected_count} tables, found {len(tables)}."})

    for table_index, table in enumerate(tables, start=1):
        tbl_borders = table.find("./w:tblPr/w:tblBorders", NS)
        if tbl_borders is None:
            failures.append({"table": table_index, "issue": "Missing table-level borders."})
            continue
        if border_val(tbl_borders, "top") != "single":
            failures.append({"table": table_index, "issue": "Top border is not single."})
        if border_val(tbl_borders, "bottom") != "single":
            failures.append({"table": table_index, "issue": "Bottom border is not single."})
        for edge in ["left", "right", "insideH", "insideV"]:
            if border_val(tbl_borders, edge) not in {"nil", "none"}:
                failures.append({"table": table_index, "issue": f"{edge} border was not removed."})

        rows = table.xpath("./w:tr", namespaces=NS)
        if not rows:
            failures.append({"table": table_index, "issue": "Table has no rows."})
            continue
        first_row_cells = rows[0].xpath("./w:tc", namespaces=NS)
        last_row_cells = rows[-1].xpath("./w:tc", namespaces=NS)
        for cell_index, cell in enumerate(first_row_cells, start=1):
            tc_borders = cell.find("./w:tcPr/w:tcBorders", NS)
            if tc_borders is None or border_val(tc_borders, "bottom") != "single":
                failures.append(
                    {"table": table_index, "cell": cell_index, "issue": "Header-row bottom border is missing."}
                )
        for cell_index, cell in enumerate(last_row_cells, start=1):
            tc_borders = cell.find("./w:tcPr/w:tcBorders", NS)
            if tc_borders is None or border_val(tc_borders, "bottom") != "single":
                failures.append(
                    {"table": table_index, "cell": cell_index, "issue": "Last-row bottom border is missing."}
                )
    return {"ok": not failures, "failures": failures}


def write_markdown(report: dict[str, Any], output: Path) -> None:
    lines = [
        "# Part 4 Table Formatting Report",
        "",
        f"- Source: `{report['source']}`",
        f"- Manifest: `{report['manifest']}`",
        f"- Formatted tables DOCX: `{report['outputs']['formatted_tables_docx']}`",
        f"- Data tables in manifest: {report['counts']['data_tables_in_manifest']}",
        f"- Formatted tables: {report['counts']['formatted_tables']}",
        f"- Caption failures: {report['counts']['caption_failures']}",
        f"- Three-line table validation: {'Pass' if report.get('table_format_validation', {}).get('ok') else 'Fail'}",
        f"- Word open validation: {'Pass' if report.get('word_open_validation', {}).get('ok') else 'Fail'}",
        f"- Overall status: {report['overall_status']}",
        "",
        "## Rules Applied",
        "",
        "- Only `data-table` records from `part3_assets_manifest.json` are formatted.",
        "- Table caption is placed above the table and centered.",
        "- Table caption uses SimSun 10.5 pt for Chinese text and Times New Roman 10.5 pt for numbers/letters.",
        "- Table caption spacing is 0.5 line before and after, with fixed 23 pt line spacing.",
        "- Table body uses SimSun 10.5 pt for Chinese text and Times New Roman 10.5 pt for numbers/letters.",
        "- Three-line table borders are enforced: top border, header-bottom border, and bottom border only.",
        "",
        "## Per Table",
        "",
    ]
    for item in report["records"]:
        notes = "; ".join(item["notes"]) if item["notes"] else "None"
        caption = item["caption"] if item["caption"] else "Missing"
        lines.append(
            f"- {item['asset_id']} table {item['source_table_index']} block {item['block_index']}: "
            f"{item['status']}; rows={item['rows']}; columns={item['columns']}; caption=`{caption}`; notes={notes}"
        )
    if report.get("table_format_validation", {}).get("failures"):
        lines.extend(["", "## Three-Line Validation Failures", ""])
        for failure in report["table_format_validation"]["failures"]:
            lines.append(f"- {failure}")
    output.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main() -> None:
    parser = argparse.ArgumentParser(description="Format extracted data tables as NEU three-line tables.")
    parser.add_argument("--source", required=True, type=Path)
    parser.add_argument("--manifest", required=True, type=Path)
    parser.add_argument("--out-dir", required=True, type=Path)
    args = parser.parse_args()
    result = build_formatted_tables(args.source, args.manifest, args.out_dir)
    print(
        json.dumps(
            {
                "json": result["json"],
                "markdown": result["markdown"],
                "formatted_tables_docx": result["outputs"]["formatted_tables_docx"],
                "overall_status": result["overall_status"],
                **result["counts"],
            },
            ensure_ascii=False,
            indent=2,
        )
    )


if __name__ == "__main__":
    main()
