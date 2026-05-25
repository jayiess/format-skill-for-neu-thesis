---
name: neu-thesis-format
description: Generate a new Chinese undergraduate thesis DOCX according to Northeastern University (东北大学) undergraduate thesis formatting rules, using the client's thesis only as a content source. Use when Codex is asked to create, rebuild, format, or audit a thesis, paper, graduation design, 毕业论文, 毕业设计, 本科论文, or Word .docx document to 东北大学 requirements, including fixed cover pages, declaration, abstracts, automatic TOC, headings, body text, headers, footers, page numbers, equations, figures, tables, citations, references, appendices, and final PDF-ready layout. Focus on formatting only, not thesis content quality.
---

# NEU Thesis Format

Use this skill to generate a new Word thesis document that conforms to Northeastern University undergraduate thesis formatting requirements. Treat the client's thesis as a content source, not as the formatting base. Formatting is the task boundary: rebuild layout, styles, numbering, captions, headers, footers, and reference presentation; do not rewrite research content unless the user explicitly asks.

## Source Of Truth

- Read `references/format-rules.md` for the full formatting rules.
- Read `references/style-map.md` before applying Word styles or building automation.
- Read `references/rebuild-workflow.md` when a thesis needs structural reconstruction, fake/manual heading repair, or content extraction/reinsertion.
- Use `scripts/part1_front_matter.py` for the fixed first-four-page generation module.
- Use `scripts/part2_outline.py` for source thesis boundary detection and outline extraction.
- Use `scripts/part2_skeleton.py` to append a real Word-heading skeleton after the fixed first four pages for staged experiments and structural rebuilds.
- Use `scripts/part3_extract_assets.py` after outline extraction to create review DOCX files for data tables and equations, extract figures/images into a media folder, and write a JSON insertion manifest.
- Use `scripts/part4_format_tables.py` after `part3_assets_manifest.json` exists to format only confirmed content/data tables as NEU three-line tables and produce a table-format validation report.
- Use `scripts/part5_insert_body_assets.py` after Parts 1-4 to insert the source body, figures, data tables, and equations into the new thesis copy.
- Use `assets/neu-undergraduate-thesis-format.docx` as the original source document when rules are ambiguous.
- Use `assets/format-template-original.docx` as the untouched full template resource copied from the user's `格式.docx`.
- Use `assets/page-01-cover.docx` as the page-1 cover resource when inserting or rebuilding the thesis cover. This is the user-provided `格式-第13页.docx` copied into the skill assets.
- Use `assets/page-02-chinese-cover.docx` and `assets/page-03-english-cover.docx` as the resource for the Chinese cover page and English cover page extracted from the user's marked template pages 14-15.
- Use `assets/page-04-declaration.docx` as the fixed declaration resource for page 4 of the thesis.

## Workflow

1. Collect the required metadata before creating the output document:
   - Required from the user: 论文题目、学院名称、专业名称、学号、班级、学生姓名、指导教师姓名、指导教师职称、是否有副指导教师.
   - Ask for 英文论文题目 when it is available. If it is not supplied, generate a proposed English title from the Chinese title and mark it for confirmation.
   - Do not ask for student or supervisor English names by default. Generate English name forms from the Chinese names, usually by pinyin/transliteration, and record them in the final confirmation notes.
   - If there is a deputy/associate supervisor, collect the deputy supervisor's Chinese name and title; generate the English name/title form unless the user supplies a preferred English form.
2. Locate the input thesis `.docx`; if the user has not provided one, ask for the file path. Preserve the original file and create a new output document. The client document is only a content source.
3. Create the new thesis document first. Set A4 page setup and standard section defaults before inserting content.
4. Copy the fixed first-four-page set into the new document in this exact order:
   - page 1: `assets/page-01-cover.docx`
   - page 2: `assets/page-02-chinese-cover.docx`
   - page 3: `assets/page-03-english-cover.docx`
   - page 4: `assets/page-04-declaration.docx`
   These pages are protected template pages. Only fill approved placeholders/fields; do not run global body/heading/table formatting passes across them.
   When composing these resources, use Microsoft Word's native file insertion/format-preserving paste path when available. Do not merge by copying only `word/document.xml` body elements, because independent resource files can reuse the same style IDs for different styles and cause page-2/page-3 formatting drift.
5. Fill pages 1-3 by replacing explicit `{{...}}` placeholders only. Keep the resource page geometry, page breaks, and all placeholder formatting intact. Page 4 has no placeholders and must be copied exactly as-is, including its section, header/footer, and effective fonts.
   Prefer calling the module `scripts/part1_front_matter.py` for this whole Part 1 step. It fills the four page resources, composes them through Microsoft Word native insertion, exports a PDF, and writes JSON/Markdown validation reports.
6. Extract content from the client thesis:
   - Chinese abstract, Chinese keywords.
   - English abstract, English keywords.
   - Main outline, including manually typed headings.
   - Body paragraphs under each heading.
   - Tables, figures/images, equations, captions, references, appendices, acknowledgements.
   For the outline stage, prefer calling `scripts/part2_outline.py` first. It reads the source `.docx`, skips TOC entries, detects front matter, body start, body headings, references/acknowledgements boundaries, and writes JSON/Markdown outline reports without modifying the source.
   For the table/figure/equation asset stage, prefer calling `scripts/part3_extract_assets.py` with the source `.docx`, the Part 2 outline JSON, and the experiment/output directory. It writes `part3_tables.docx`, `part3_equations.docx`, `part3_extracted_media/`, `part3_assets_manifest.json`, and `part3_assets_report.md`.
7. Build the new document body from scratch after the fixed four pages:
   - Insert Chinese abstract, English abstract, and a real Word automatic TOC field.
   - Recreate the main outline with real Word `Heading 1`, `Heading 2`, `Heading 3`, and `Heading 4` styles so the result can collapse/expand in Word and drive the TOC.
   - For outline-only experiments, call `scripts/part2_skeleton.py` with the Part 1 output and the Part 2 outline JSON. It appends only the fixed front-matter titles, body headings, references, and acknowledgements; it does not insert body paragraphs, tables, figures, or equations.
   - Reinsert body content according to the extracted insertion manifest.
   - For body/assets insertion experiments, call `scripts/part5_insert_body_assets.py` with the Part 1 fixed-front-matter DOCX, source DOCX, Part 2 outline JSON, and Part 3 manifest. It inserts front/body/end headings, body text, figures from `part3_extracted_media/`, data tables as three-line tables, OMML equations, and a real Word TOC field, then writes `part5_body_assets.docx`, `.pdf`, and validation reports.
8. Format inserted content only, not the protected first-four-page set:
   - Body, abstract, keyword, conclusion, reference, appendix, and acknowledgement styles.
   - Header/footer and page numbers. Number from the Chinese abstract through the TOC with uppercase Roman numerals formatted as `I`, `II`, `III`; restart at the first body chapter with Arabic numerals formatted as `-1-`, `-2-`, `-3-`.
   - Tables. In the thesis body, classify each Word table as either a content/data table or a figure/image container.
     One-cell tables whose first cell begins with a valid table title such as `表 6-2 ...` are content/data tables. Extract the embedded title as the table caption, remove it from inside the table during insertion, and convert the remaining table content to the required three-line table format.
     In asset extraction, do not treat one-cell image-container tables as data tables. Extract their images into `part3_extracted_media/` and record their original table/block location in the manifest.
     If a thesis-body table is neither a data table nor a figure/image container, mark it as unclassified and stop/report instead of inserting it.
     For a table-format checkpoint, call `scripts/part4_format_tables.py` with the source `.docx`, `part3_assets_manifest.json`, and the output directory. It formats only manifest records marked `data-table`, creates `part4_formatted_tables.docx`, and writes `part4_tables_report.json` / `.md`.
     Required data-table format: three-line table only; table caption above and centered; caption Chinese SimSun/Songti size 5, caption numbers/letters Times New Roman size 5; caption spacing before 0.5 line and after 0.5 line, fixed 23 pt line spacing; table body Chinese SimSun/Songti size 5 and numbers/letters Times New Roman size 5.
   - Figures. Every inserted figure must have a figure number and title below the figure. Normalize figure numbers to chapter-based dot format such as `图1.4`; if the source uses `图 1-4`, convert it to `图1.4`. Figure caption format is `图1.4 图标题`, centered, Chinese SimSun/Songti size 5, numbers/letters Times New Roman size 5, spacing before/after 0.5 line, fixed 23 pt line spacing. All inserted figures must be Word top-bottom layout (`上下型`), not inline layout. If a source figure title contains a known citation marker such as `[3]`, keep it as superscript at the upper-right of the figure title; do not invent missing citation numbers.
   - Equations. Identify all existing equations, extract or transcribe them into a reviewable equation inventory with document locations and numbers, then insert/replace using Word equation objects when unambiguous. Use LaTeX as the preferred source representation before conversion.
9. Generate or refresh the table of contents as a real Word automatic TOC field. Do not leave a manually typed TOC. If fields cannot be refreshed programmatically, insert/update the TOC field and tell the user to refresh fields in Word.
10. Validate the result against `references/format-rules.md`.
11. Render and visually inspect the DOCX when document rendering tools are available. On this Windows workspace, prefer the known-working Microsoft Word COM export-to-PDF path first. Use the packaged `render_docx.py` path only if its dependencies are available. Check the fixed first four pages, margins, page breaks, headers, footers, captions, tables, figures, equations, and overlap/clipping.
12. Report the generated output path, confirmation assumptions, and any manual-review items such as unknown English title, generated English name forms, ambiguous formulas, missing captions, or handwritten signature requirements.

## Cover Page Workflow

- The first four pages of every formatted thesis must be fixed: `封皮` -> `中文封面` -> `英文封面` -> `郑重声明`.
- Always rebuild this four-page set from the skill assets into a new document. Do not keep the client's existing first pages as the formatting source.
- Insert the fixed first-four-page set before extracting/reinserting body content.
- If required cover fields are missing, ask the user for: 论文题目、学院名称、专业名称、学号、班级、学生姓名、指导教师姓名、指导教师职称、是否有副指导教师.
- `assets/page-01-cover.docx` must render as one page. It intentionally keeps a second continuous section because the cover background image is anchored in an otherwise empty paragraph. Do not delete that paragraph or convert the final section back to a next-page section; doing so can either remove the cover background or recreate a blank page.
- Insert the filled cover as the first page of the new thesis. Never use the client's original cover as the output cover.
- Replace only the explicit placeholders listed in "Fixed Page Placeholder Map". If any required placeholder is missing from the resource page, stop and report the missing placeholder instead of guessing a replacement target.
- Keep the month as `六月` / `6月`; do not change it to the current calendar month unless the user explicitly requests another month.
- Format the thesis title value and the left label `论文题目` as small size 3 / 15 pt, bold, single line spacing; Chinese characters use SimSun/Songti and English letters or digits use Times New Roman.
- Format the college/school row as SimSun/Songti small size 3 / 15 pt, bold.
- Format the major name, student name, supervisor name, and year-month line as SimSun/Songti small size 3 / 15 pt, not bold.
- After filling the fixed pages, treat them as protected pages. Do not apply body paragraph formatting, heading normalization, TOC processing, table three-line formatting, or global font replacement to these pages.

## Fixed Page Placeholder Map

Replace placeholders only in `assets/page-01-cover.docx`, `assets/page-02-chinese-cover.docx`, and `assets/page-03-english-cover.docx`. Preserve all formatting from the resource files. Do not replace text by searching for examples such as `XXX`, underscores, names, or dates.

Placeholder formatting is authoritative. When replacing a placeholder, keep the placeholder's existing run/paragraph/table-cell formatting exactly: font family, East Asian font, Latin font, size, bold/italic, alignment, line spacing, indentation, spacing before/after, table geometry, and page position must not be changed. The replacement operation should change only the visible text. Do not apply a later normalization pass to pages 1-4.

After composing the fixed pages, verify that critical placeholder paragraphs still resolve to the same effective formatting as their resource page. In particular, the page-3 English title must keep the page-3 resource style: Times New Roman, 22 pt, bold, centered, fixed 32 pt line spacing. If preserving this exact style makes the generated English title wrap or affect pagination, report the title-length/layout issue instead of silently shrinking the font.

### Page 1: `assets/page-01-cover.docx`

| Placeholder | Value |
| --- | --- |
| `{{COVER_TITLE}}` | Chinese thesis title |
| `{{COVER_COLLEGE_NAME}}` | College/school name in Chinese |
| `{{COVER_MAJOR}}` | Major name in Chinese |
| `{{COVER_NAME}}` | Student name in Chinese |
| `{{COVER_SUPERVISOR}}` | Supervisor name in Chinese |
| `{{COVER_YEAR}}` | Current Chinese year text, such as `二○二六年`; the resource already contains `六月` |

### Page 2: `assets/page-02-chinese-cover.docx`

| Placeholder | Value |
| --- | --- |
| `{{CN_TITLE}}` | Chinese thesis title |
| `{{CN_COLLEGE_NAME}}` | College/school name in Chinese |
| `{{CN_MAJOR}}` | Major name in Chinese |
| `{{CN_NAME}}` | Student name in Chinese |
| `{{CN_SUPERVISOR}}` | Supervisor name in Chinese |
| `{{CN_JOB}}` | Supervisor job title in Chinese, e.g. `教授`, `副教授`. Must preserve the original text as-is; do NOT insert spaces between Chinese characters |
| `{{CN_DATE}}` | Current Arabic year only, such as `2026`; the resource already contains `年6月` |

The current page-2 resource also contains blank student-number and class fields as literal underscores, not placeholders. If the user wants them filled, first ask them to add explicit placeholders such as `{{CN_STUDENT_ID}}` and `{{CN_CLASS}}` or approve adding those placeholders.

Before replacing the following page-2 placeholders, insert one ASCII half-width space ` ` between every Chinese character in the value:

- `{{CN_COLLEGE_NAME}}`
- `{{CN_MAJOR}}`
- `{{CN_NAME}}`
- `{{CN_SUPERVISOR}}`

Example: `理学院` becomes `理 学 院`; `数学与应用数学` becomes `数 学 与 应 用 数 学`. Apply this only to the replacement values for these four page-2 placeholders. Do not insert spaces into page 1, page 3, or the thesis title.

### Page 3: `assets/page-03-english-cover.docx`

| Placeholder | Value |
| --- | --- |
| `{{EN_TITLE}}` | English thesis title, supplied by the user or generated from the Chinese title and recorded as an assumption |
| `{{EN_NAME}}` | Generated English student name |
| `{{EN_JOB}}` | Supervisor job title in English, e.g. `Professor`, `Associate Professor` |
| `{{EN_SUPERVISOR}}` | Generated English supervisor name (name only, without title) |
| `{{EN_DATE}}` | Current Arabic year only, such as `2026`; the resource already contains `June` |

If there is no associate supervisor, preserve the existing blank associate-supervisor row/cells in the resource.

## Chinese And English Cover Workflow

- Insert or rebuild the Chinese cover and English cover as part of the new document's protected fixed first-four-page set.
- Before filling these pages, ask the user for necessary information: 论文题目, 英文论文题目 if available, 学号, 班级, 学院名称, 专业名称, 学生姓名, 指导教师姓名, 指导教师职称, 是否有副指导教师/associate supervisor.
- Do not ask for student or supervisor English names by default. Generate English name forms from Chinese names and record them as assumptions for the user to confirm.
- If an English thesis title is not supplied, generate a proposed English title from the Chinese title and record it as an assumption for confirmation.
- Use `assets/page-02-chinese-cover.docx` and `assets/page-03-english-cover.docx` as the reusable source: `assets/page-02-chinese-cover.docx` is the Chinese cover and `assets/page-03-english-cover.docx` is the English cover. Ignore any trailing blank page created by section breaks.
- Fill the Chinese cover with Chinese metadata and the English cover with English metadata. Preserve the table/page structure from the resource.
- On the Chinese cover, format 学号 and 班级 as SimHei size 5.
- On the Chinese cover, format the thesis title as size 2, centered, 32 pt line spacing; Chinese characters use SimHei and English letters/digits use Times New Roman.
- On the Chinese cover, format 学院名称、专业名称、学生姓名、指导教师 values as SimSun/Songti small size 3 / 15 pt. Insert one ASCII half-width space between every Chinese character in these display values.
- On the Chinese cover, the supervisor's job title is filled via the `{{CN_JOB}}` placeholder. Use the Chinese title as-is (e.g. `教授`, `副教授`); do not insert spaces between Chinese characters in this value. If the user provides no supervisor title, leave `{{CN_JOB}}` empty.
- On the Chinese cover date line, replace `20XX年` with the current year and keep `6月` unchanged.
- On the English cover, format the thesis title as Times New Roman size 2 / 22 pt, bold, centered, 32 pt line spacing.
- On the English cover, format all remaining English and numeric information as Times New Roman small size 3 / 15 pt.
- On the English cover, convert/fill information in English format: title, student name, supervisor name (`{{EN_SUPERVISOR}}`, name only), supervisor job title (`{{EN_JOB}}`, e.g. `Professor` / `Associate Professor`), optional associate supervisor name/title, school name, and `Northeastern University June {current year}`.
- If there is no associate supervisor, delete the content of the associate-supervisor row/cells while preserving the table itself.

## Declaration Workflow

- Use `assets/page-04-declaration.docx` as the fixed page-4 declaration resource.
- Insert it immediately after the English cover and before the Chinese abstract.
- Preserve its declaration text, section, header/footer, theme-derived fonts, and formatting. The declaration page is part of the fixed first-four-page set.
- When composing Part 1, insert page 4 after a next-page section break, not a plain page break, and break header/footer inheritance for the declaration section. Preserve the declaration header text and the bottom header rule; the current resource uses a single bottom border with width `6` on the header paragraph. Because the declaration resource may use theme fonts such as `+中文正文`, verify the effective Word font after composition; the current declaration resource expects the declaration title and body to render as Songti/SimSun (`宋体`) with the original sizes.
- Treat the declaration page as protected template content. Do not run global body formatting or table formatting on it.
- The declaration signature/date line is a manual completion area; flag it if the final submitted PDF requires a handwritten signature scan.

## Generation And Review Gate

- Default behavior is generation of a new formatted thesis, not repair of the client's original formatting.
- Do not overwrite the client source file.
- Internal preflight is still required, but it is for content extraction: locate abstracts, TOC, body start, body end, headings, tables, figures, formulas, references, appendices, and acknowledgements.
- Do not present a long "what is wrong with the old file" report unless the user explicitly asks for an audit. Instead, report only extraction assumptions and ambiguity that can affect the generated document.
- If a required metadata field is missing, ask before creating the final output.
- If a content boundary, heading level, figure/table ownership, formula transcription, or reference block is ambiguous, pause and ask before resolving that item.
- If the user asks only to check/audit a document, then use strict binary audit wording: `Pass`, `Fail`, or `Ambiguous - ask user`. Do not write vague phrases such as "looks basically compliant", "appears okay", or "mostly meets requirements".

## Formatting Priorities

- Use named Word styles wherever possible instead of one-off direct formatting.
- Replace fake/manual headings with real Word heading styles and outline levels; do not leave headings as plain Normal paragraphs with only direct font formatting.
- When the document is structurally messy, prefer the staged reconstruction process in `references/rebuild-workflow.md`: outline skeleton first, body/assets second, then formatted reinsertion.
- Prefer deterministic, minimal style repair over broad rewriting.
- Leave compliant formatting untouched, even if another valid style would be more internally convenient.
- Pause for clarification when evidence conflicts, the source document is inconsistent, or an item could reasonably map to multiple NEU roles.
- Use strict wording in reports: state whether each checked item passes, fails, or is ambiguous. Do not use approximate approval language.
- Keep Chinese text in SimSun/Songti-style fonts where required and English/numbers in Times New Roman.
- Preserve academic content, paragraph order, figures, tables, equations, and references unless movement is required by the required thesis structure.
- Do not judge whether the abstract, conclusion, citations, or thesis argument are high quality; only fix their required format.

## Common Triggers

User requests that should use this skill include:

- "把我的论文改成东北大学格式"
- "按格式.docx修改毕业论文格式"
- "帮我检查本科论文格式"
- "套东北大学毕业设计模板"
- "调整封面、摘要、目录、页眉页脚、图表和参考文献格式"
