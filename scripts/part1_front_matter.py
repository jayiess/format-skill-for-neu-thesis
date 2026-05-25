from __future__ import annotations

import json
import re
import shutil
import subprocess
from dataclasses import dataclass
from pathlib import Path
from typing import Any
from zipfile import ZipFile

from docx import Document
from lxml import etree


SKILL_DIR = Path(__file__).resolve().parents[1]
ASSETS_DIR = SKILL_DIR / "assets"

PAGE_INPUTS = (
    ("page-01-cover.docx", "01-cover-filled.docx"),
    ("page-02-chinese-cover.docx", "02-chinese-cover-filled.docx"),
    ("page-03-english-cover.docx", "03-english-cover-filled.docx"),
    ("page-04-declaration.docx", "04-declaration-copy.docx"),
)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W_NS}


@dataclass(frozen=True)
class FrontMatterPaths:
    output_dir: Path
    pages_dir: Path
    docx: Path
    pdf: Path
    json_report: Path
    validation_report: Path


def default_paths(output_dir: Path) -> FrontMatterPaths:
    output_dir = output_dir.resolve()
    return FrontMatterPaths(
        output_dir=output_dir,
        pages_dir=output_dir / "part1_pages",
        docx=output_dir / "part1_fixed_front_matter.docx",
        pdf=output_dir / "part1_fixed_front_matter.pdf",
        json_report=output_dir / "part1_report.json",
        validation_report=output_dir / "part1_validation.md",
    )


def spaced_cn(value: str) -> str:
    chars = [ch for ch in value if ch.strip()]
    return " ".join(chars)


def build_replacements(metadata: dict[str, str]) -> dict[str, dict[str, str]]:
    return {
        "page-01-cover.docx": {
            "{{COVER_TITLE}}": metadata["title_cn"],
            "{{COVER_COLLEGE_NAME}}": metadata["college_cn"],
            "{{COVER_MAJOR}}": metadata["major_cn"],
            "{{COVER_NAME}}": metadata["student_cn"],
            "{{COVER_SUPERVISOR}}": metadata["supervisor_cn"],
            "{{COVER_YEAR}}": metadata["cover_year"],
        },
        "page-02-chinese-cover.docx": {
            "{{CN_TITLE}}": metadata["title_cn"],
            "{{CN_COLLEGE_NAME}}": spaced_cn(metadata["college_cn"]),
            "{{CN_MAJOR}}": spaced_cn(metadata["major_cn"]),
            "{{CN_NAME}}": spaced_cn(metadata["student_cn"]),
            "{{CN_SUPERVISOR}}": spaced_cn(metadata["supervisor_cn"]),
            "{{CN_JOB}}": metadata.get("supervisor_job_cn", ""),
            "{{CN_DATE}}": metadata["year"],
        },
        "page-03-english-cover.docx": {
            "{{EN_TITLE}}": metadata["title_en"],
            "{{EN_NAME}}": metadata["student_en"],
            "{{EN_JOB}}": metadata.get("supervisor_job_en", ""),
            "{{EN_SUPERVISOR}}": metadata["supervisor_en"],
            "{{EN_DATE}}": metadata["year"],
        },
    }


def replace_text_preserve_runs(paragraph, replacements: dict[str, str]) -> list[str]:
    replaced: list[str] = []
    if not paragraph.runs:
        return replaced

    full = "".join(run.text for run in paragraph.runs)
    if "{{" not in full:
        return replaced

    new_text = full
    for key, value in replacements.items():
        if key in new_text:
            new_text = new_text.replace(key, value)
            replaced.append(key)

    if not replaced:
        return replaced

    first = paragraph.runs[0]
    first.text = new_text
    for run in paragraph.runs[1:]:
        run.text = ""
    return replaced


def replace_in_docx(path_in: Path, path_out: Path, replacements: dict[str, str]) -> dict[str, Any]:
    doc = Document(path_in)
    found: list[str] = []

    for paragraph in doc.paragraphs:
        found.extend(replace_text_preserve_runs(paragraph, replacements))

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    found.extend(replace_text_preserve_runs(paragraph, replacements))

    doc.save(path_out)
    return {
        "input": str(path_in),
        "output": str(path_out),
        "replaced": sorted(set(found)),
        "remaining_placeholders": collect_placeholders(path_out),
    }


def collect_placeholders(path: Path) -> list[str]:
    doc = Document(path)
    chunks: list[str] = []
    chunks.extend(p.text for p in doc.paragraphs)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                chunks.append(cell.text)
    whole = "\n".join(chunks)
    return sorted(set(re.findall(r"\{\{[^{}]+\}\}", whole)))


def run_powershell(script: str) -> tuple[bool, str]:
    completed = subprocess.run(
        ["powershell", "-NoProfile", "-Command", script],
        text=True,
        capture_output=True,
        check=False,
        encoding="utf-8",
        errors="replace",
    )
    stdout = completed.stdout or ""
    stderr = completed.stderr or ""
    output = (stdout + "\n" + stderr).strip()
    return completed.returncode == 0, output


def ps_quote(path: Path | str) -> str:
    return "'" + str(path).replace("'", "''") + "'"


def compose_docx_with_word(page_paths: list[Path], out_path: Path) -> tuple[bool, str]:
    escaped_pages = "@(" + ",".join(ps_quote(path) for path in page_paths) + ")"
    script = f"""
$pages = {escaped_pages}
$out = {ps_quote(out_path)}
if (Test-Path -LiteralPath $out) {{ Remove-Item -LiteralPath $out -Force }}
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$doc = $null
try {{
  $doc = $word.Documents.Open($pages[0], $false, $false)
  for ($i = 1; $i -lt $pages.Count; $i++) {{
    $range = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1)
    if ($i -eq 3) {{
      $range.InsertBreak(2)
    }} else {{
      $range.InsertBreak(7)
    }}
    $range = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1)
    $range.InsertFile($pages[$i])
  }}
  if ($doc.Sections.Count -ge 3) {{
    $declarationSection = $doc.Sections.Item($doc.Sections.Count)
    foreach ($idx in 1..3) {{
      $declarationSection.Headers.Item($idx).LinkToPrevious = $false
      $declarationSection.Footers.Item($idx).LinkToPrevious = $false
      $declarationSection.Headers.Item($idx).Range.Font.Name = '宋体'
      $declarationSection.Headers.Item($idx).Range.Font.NameFarEast = '宋体'
      $declarationSection.Footers.Item($idx).Range.Font.Name = '宋体'
      $declarationSection.Footers.Item($idx).Range.Font.NameFarEast = '宋体'
      $declarationSection.Headers.Item($idx).Range.ParagraphFormat.Borders.Item(-3).LineStyle = 1
      $declarationSection.Headers.Item($idx).Range.ParagraphFormat.Borders.Item(-3).LineWidth = 6
    }}
    $declarationSection.Range.Font.Name = '宋体'
    $declarationSection.Range.Font.NameFarEast = '宋体'
  }}
  $doc.SaveAs([ref]$out, [ref]16)
  $pagesCount = $doc.ComputeStatistics(2)
  $sectionCount = $doc.Sections.Count
  $doc.Close($false)
  Write-Output "pages=$pagesCount"
  Write-Output "sections=$sectionCount"
}} finally {{
  if ($doc -ne $null) {{ try {{ $doc.Close($false) }} catch {{}} }}
  $word.Quit()
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
  Start-Sleep -Milliseconds 300
}}
"""
    return run_powershell(script)


def export_pdf_with_word(docx: Path, pdf: Path) -> tuple[bool, str]:
    script = f"""
$docx = {ps_quote(docx)}
$pdf = {ps_quote(pdf)}
if (Test-Path -LiteralPath $pdf) {{ Remove-Item -LiteralPath $pdf -Force }}
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$doc = $null
try {{
  $doc = $word.Documents.Open($docx, $false, $false)
  $doc.ExportAsFixedFormat($pdf, 17)
  $pages = $doc.ComputeStatistics(2)
  $doc.Close($false)
  Write-Output "pages=$pages"
}} finally {{
  if ($doc -ne $null) {{ try {{ $doc.Close($false) }} catch {{}} }}
  $word.Quit()
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
  Start-Sleep -Milliseconds 300
}}
"""
    return run_powershell(script)


def word_stats(paths: list[Path]) -> dict[str, dict[str, Any]]:
    escaped_paths = "@(" + ",".join(ps_quote(path) for path in paths) + ")"
    script = f"""
$paths = {escaped_paths}
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$rows = @()
try {{
  foreach ($path in $paths) {{
    $doc = $word.Documents.Open($path, $false, $true)
    $doc.Repaginate()
    $starts = @()
    for ($i = 1; $i -le $doc.Sections.Count; $i++) {{
      $starts += $doc.Sections.Item($i).PageSetup.SectionStart
    }}
    $rows += [PSCustomObject]@{{
      Path = $path
      Pages = $doc.ComputeStatistics(2)
      Sections = $doc.Sections.Count
      SectionStarts = ($starts -join ',')
    }}
    $doc.Close($false)
  }}
  $rows | ConvertTo-Json -Depth 3
}} finally {{
  $word.Quit()
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
  Start-Sleep -Milliseconds 300
}}
"""
    ok, output = run_powershell(script)
    if not ok:
        return {"_error": {"output": output}}
    parsed = json.loads(output)
    if isinstance(parsed, dict):
        parsed = [parsed]
    return {
        item["Path"]: {
            "pages": int(item["Pages"]),
            "sections": int(item["Sections"]),
            "section_starts": item["SectionStarts"],
        }
        for item in parsed
    }


def declaration_word_info(path: Path, section_index: int | None = None) -> dict[str, Any]:
    section_expr = "$doc.Sections.Item($doc.Sections.Count)" if section_index is None else f"$doc.Sections.Item({section_index})"
    script = f"""
$path = {ps_quote(path)}
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$doc = $null
try {{
  $doc = $word.Documents.Open($path, $false, $true)
  $doc.Repaginate()
  $section = {section_expr}
  $headerText = $section.Headers.Item(1).Range.Text -replace "`r", "|" -replace "`a", ""
  $headerBottomBorder = $section.Headers.Item(1).Range.ParagraphFormat.Borders.Item(-3)
  $titleInfo = $null
  $bodyInfo = $null
  foreach ($para in $doc.Paragraphs) {{
    $text = ($para.Range.Text -replace "`r", "" -replace "`a", "").Trim()
    if ($text -eq '郑 重 声 明') {{
      $titleInfo = [PSCustomObject]@{{
        FontName = $para.Range.Font.Name
        FontNameFarEast = $para.Range.Font.NameFarEast
        Size = $para.Range.Font.Size
        Bold = $para.Range.Font.Bold
      }}
    }}
    if ($text.StartsWith('本人呈交')) {{
      $bodyInfo = [PSCustomObject]@{{
        FontName = $para.Range.Font.Name
        FontNameFarEast = $para.Range.Font.NameFarEast
        Size = $para.Range.Font.Size
        Bold = $para.Range.Font.Bold
      }}
    }}
  }}
  [PSCustomObject]@{{
    Pages = $doc.ComputeStatistics(2)
    Sections = $doc.Sections.Count
    HeaderText = $headerText
    HeaderBottomBorderLineStyle = $headerBottomBorder.LineStyle
    HeaderBottomBorderLineWidth = $headerBottomBorder.LineWidth
    Title = $titleInfo
    Body = $bodyInfo
  }} | ConvertTo-Json -Depth 4
  $doc.Close($false)
}} finally {{
  if ($doc -ne $null) {{ try {{ $doc.Close($false) }} catch {{}} }}
  $word.Quit()
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
  Start-Sleep -Milliseconds 300
}}
"""
    ok, output = run_powershell(script)
    if not ok:
        return {"error": output}
    return json.loads(output)


def text_dump(path: Path) -> str:
    doc = Document(path)
    chunks: list[str] = []
    chunks.extend(p.text for p in doc.paragraphs)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                chunks.append(cell.text)
    return "\n".join(chunks)


def attr(el, name: str) -> str | None:
    return el.get(f"{{{W_NS}}}{name}") if el is not None else None


def english_title_style(path: Path) -> dict[str, Any] | None:
    with ZipFile(path) as zf:
        document = etree.fromstring(zf.read("word/document.xml"))
        styles = etree.fromstring(zf.read("word/styles.xml"))

    for paragraph in document.xpath("//w:p", namespaces=NS):
        text = "".join(paragraph.xpath(".//w:t/text()", namespaces=NS))
        if "{{EN_TITLE}}" not in text and "Anomaly Detection Report Generation" not in text:
            continue

        ppr = paragraph.find("w:pPr", NS)
        pstyle = ppr.find("w:pStyle", NS) if ppr is not None else None
        style_id = attr(pstyle, "val")
        style_nodes = styles.xpath(f"//w:style[@w:styleId='{style_id}']", namespaces=NS) if style_id else []
        if not style_nodes:
            return {"text": text, "style_id": style_id, "style_missing": True}

        style = style_nodes[0]
        style_name = attr(style.find("w:name", NS), "val")
        style_rpr = style.find("w:rPr", NS)
        style_ppr = style.find("w:pPr", NS)
        size = attr(style_rpr.find("w:sz", NS), "val") if style_rpr is not None else None
        fonts_el = style_rpr.find("w:rFonts", NS) if style_rpr is not None else None
        fonts = fonts_el.attrib if fonts_el is not None else {}
        jc = attr(style_ppr.find("w:jc", NS), "val") if style_ppr is not None else None
        spacing = style_ppr.find("w:spacing", NS) if style_ppr is not None else None
        run_bold = []
        for run in paragraph.findall("w:r", NS):
            rpr = run.find("w:rPr", NS)
            bold = rpr.find("w:b", NS) if rpr is not None else None
            run_bold.append(None if bold is None else attr(bold, "val") or "1")

        return {
            "text": text,
            "style_id": style_id,
            "style_name": style_name,
            "style_size_half_points": size,
            "style_size_points": int(size) / 2 if size and size.isdigit() else None,
            "style_font_ascii": fonts.get(f"{{{W_NS}}}ascii"),
            "style_font_hAnsi": fonts.get(f"{{{W_NS}}}hAnsi"),
            "alignment": jc,
            "line": attr(spacing, "line"),
            "line_rule": attr(spacing, "lineRule"),
            "spacing_before": attr(spacing, "before"),
            "spacing_after": attr(spacing, "after"),
            "run_bold": run_bold,
        }
    return None


def validate_front_matter(paths: FrontMatterPaths, metadata: dict[str, str]) -> dict[str, Any]:
    page_paths = [paths.pages_dir / output for _, output in PAGE_INPUTS]
    stats = word_stats(page_paths + [paths.docx])
    page2_text = text_dump(paths.pages_dir / "02-chinese-cover-filled.docx")
    page2_expected = [
        spaced_cn(metadata["college_cn"]),
        spaced_cn(metadata["major_cn"]),
        spaced_cn(metadata["student_cn"]),
        spaced_cn(metadata["supervisor_cn"]),
    ]
    resource_title = english_title_style(ASSETS_DIR / "page-03-english-cover.docx")
    filled_title = english_title_style(paths.pages_dir / "03-english-cover-filled.docx")
    merged_title = english_title_style(paths.docx)
    resource_declaration = declaration_word_info(ASSETS_DIR / "page-04-declaration.docx", 1)
    merged_declaration = declaration_word_info(paths.docx)

    return {
        "stats": stats,
        "page1_pass": stats.get(str(paths.pages_dir / "01-cover-filled.docx"), {}).get("pages") == 1,
        "page2_spacing_pass": all(value in page2_text for value in page2_expected) and "\u3000" not in page2_text,
        "page2_expected_values": page2_expected,
        "page2_full_width_space_present": "\u3000" in page2_text,
        "page3_resource_title_style": resource_title,
        "page3_filled_title_style": filled_title,
        "page3_merged_title_style": merged_title,
        "page3_title_style_pass": title_styles_match(resource_title, merged_title),
        "page4_resource_info": resource_declaration,
        "page4_merged_info": merged_declaration,
        "page4_header_pass": declaration_header_matches(resource_declaration, merged_declaration),
        "page4_header_line_pass": declaration_header_line_matches(resource_declaration, merged_declaration),
        "page4_font_pass": declaration_fonts_match(resource_declaration, merged_declaration),
        "placeholder_pass": collect_placeholders(paths.docx) == [],
        "fixed_four_pages_pass": stats.get(str(paths.docx), {}).get("pages") == 4,
    }


def title_styles_match(a: dict[str, Any] | None, b: dict[str, Any] | None) -> bool:
    if not a or not b:
        return False
    keys = [
        "style_name",
        "style_size_half_points",
        "style_font_ascii",
        "style_font_hAnsi",
        "alignment",
        "line",
        "line_rule",
        "spacing_before",
        "spacing_after",
    ]
    return all(a.get(key) == b.get(key) for key in keys) and b.get("run_bold") == ["1"]


def declaration_header_matches(a: dict[str, Any], b: dict[str, Any]) -> bool:
    return bool(a.get("HeaderText")) and a.get("HeaderText") == b.get("HeaderText")


def declaration_header_line_matches(a: dict[str, Any], b: dict[str, Any]) -> bool:
    return (
        a.get("HeaderBottomBorderLineStyle") == b.get("HeaderBottomBorderLineStyle")
        and a.get("HeaderBottomBorderLineWidth") == b.get("HeaderBottomBorderLineWidth")
        and b.get("HeaderBottomBorderLineStyle") not in (None, 0)
    )


def declaration_fonts_match(a: dict[str, Any], b: dict[str, Any]) -> bool:
    if not a.get("Title") or not b.get("Title") or not a.get("Body") or not b.get("Body"):
        return False
    return (
        a["Title"].get("FontName") == b["Title"].get("FontName")
        and a["Title"].get("Size") == b["Title"].get("Size")
        and a["Title"].get("Bold") == b["Title"].get("Bold")
        and a["Body"].get("FontName") == b["Body"].get("FontName")
        and a["Body"].get("Size") == b["Body"].get("Size")
        and a["Body"].get("Bold") == b["Body"].get("Bold")
    )


def write_validation_markdown(paths: FrontMatterPaths, validation: dict[str, Any]) -> None:
    status = lambda ok: "Pass" if ok else "Fail"
    lines = [
        "# Part 1 Fixed Front Matter Validation",
        "",
        "Generated files:",
        "",
        f"- DOCX: `{paths.docx}`",
        f"- PDF: `{paths.pdf}`",
        "",
        "## Results",
        "",
        f"- Page 1 cover: {status(validation['page1_pass'])}.",
        f"- Page 2 Chinese cover spacing: {status(validation['page2_spacing_pass'])}. Expected values: "
        + ", ".join(f"`{value}`" for value in validation["page2_expected_values"])
        + ".",
        f"- Page 3 English title formatting: {status(validation['page3_title_style_pass'])}. Expected: Times New Roman, 22 pt, bold, centered, fixed 32 pt line spacing.",
        f"- Page 4 declaration header: {status(validation['page4_header_pass'])}.",
        f"- Page 4 declaration header line: {status(validation['page4_header_line_pass'])}.",
        f"- Page 4 declaration font: {status(validation['page4_font_pass'])}.",
        f"- Placeholders: {status(validation['placeholder_pass'])}.",
        f"- Fixed four-page count: {status(validation['fixed_four_pages_pass'])}.",
        "",
        "## Notes",
        "",
    ]
    if not validation["fixed_four_pages_pass"]:
        lines.append(
            "The output does not currently render as exactly four pages. If the page-3 English title remains in the exact resource style, a long English title can overflow and create an extra page. Do not silently shrink the title font; report or resolve the layout rule explicitly."
        )
    else:
        lines.append("The fixed front matter renders as exactly four pages.")
    paths.validation_report.write_text("\n".join(lines) + "\n", encoding="utf-8")


def build_front_matter(metadata: dict[str, str], output_dir: Path, assets_dir: Path = ASSETS_DIR) -> dict[str, Any]:
    paths = default_paths(output_dir)
    paths.output_dir.mkdir(parents=True, exist_ok=True)
    paths.pages_dir.mkdir(parents=True, exist_ok=True)

    replacements = build_replacements(metadata)
    report: dict[str, Any] = {
        "metadata": metadata,
        "assets_dir": str(assets_dir),
        "pages": [],
    }
    filled_paths: list[Path] = []

    for source_name, output_name in PAGE_INPUTS:
        src = assets_dir / source_name
        out = paths.pages_dir / output_name
        if source_name in replacements:
            page_report = replace_in_docx(src, out, replacements[source_name])
        else:
            shutil.copy2(src, out)
            page_report = {
                "input": str(src),
                "output": str(out),
                "replaced": [],
                "remaining_placeholders": collect_placeholders(out),
                "copied_as_is": True,
            }
        report["pages"].append(page_report)
        filled_paths.append(out)

    ok, compose_output = compose_docx_with_word(filled_paths, paths.docx)
    report["compose_ok"] = ok
    report["compose_output"] = compose_output
    if not ok:
        paths.json_report.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        raise RuntimeError(compose_output)

    report["composed_docx"] = str(paths.docx)
    report["composed_remaining_placeholders"] = collect_placeholders(paths.docx)

    ok, pdf_output = export_pdf_with_word(paths.docx, paths.pdf)
    report["pdf"] = str(paths.pdf)
    report["pdf_export_ok"] = ok
    report["pdf_export_output"] = pdf_output

    validation = validate_front_matter(paths, metadata)
    report["validation"] = validation
    paths.json_report.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    write_validation_markdown(paths, validation)
    return report


def load_metadata(path: Path) -> dict[str, str]:
    return json.loads(path.read_text(encoding="utf-8"))


def main() -> None:
    import argparse

    parser = argparse.ArgumentParser(description="Build NEU fixed front matter pages.")
    parser.add_argument("--metadata", required=True, type=Path, help="JSON file containing required front matter metadata.")
    parser.add_argument("--out-dir", required=True, type=Path, help="Output directory for generated part1 files.")
    args = parser.parse_args()

    report = build_front_matter(load_metadata(args.metadata), args.out_dir)
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
