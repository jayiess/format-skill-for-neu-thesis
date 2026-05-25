# Thesis Reconstruction Workflow

Use this workflow when generating a new standard thesis document from a client's thesis content. Preserve the original thesis. Treat the source document as a content library only; do not use its formatting as the output base.

## 1. Collect Metadata And Create The Fixed Front Matter

- Before creating the output document, collect: 论文题目、学院名称、专业名称、学号、班级、学生姓名、指导教师姓名、指导教师职称、是否有副指导教师.
- Ask for 英文论文题目 only if available; otherwise generate a proposed English title and record it as an assumption.
- Do not ask for English student or supervisor names by default. Generate English name forms from Chinese names and record them as assumptions.
- Create a new DOCX output document. Never overwrite or directly repair the source thesis.
- Insert the fixed four-page set first and protect it from later global formatting:
  - page 1: `assets/page-01-cover.docx`
  - page 2: Chinese cover page from `assets/page-02-chinese-cover.docx`
  - page 3: English cover page from `assets/page-03-english-cover.docx`
  - page 4: `assets/page-04-declaration.docx`
- For this fixed front-matter step, prefer the reusable module `scripts/part1_front_matter.py`. It accepts a metadata JSON file and an output directory, generates filled page resources, composes the DOCX using Microsoft Word native file insertion, exports a PDF, and writes `part1_report.json` plus `part1_validation.md`.
- Fill only explicit `{{...}}` placeholders in pages 1-3. Preserve their tables, spacing, page breaks, section properties, and placeholder text formatting. Placeholder formatting is authoritative: replacement must change only the visible text and must not change font, size, bold/italic, alignment, line spacing, indentation, spacing before/after, table geometry, or page position.
- Page 4 has no placeholders and must be copied exactly as a protected declaration page, including its section, header/footer, header bottom line, and effective Songti/SimSun font rendering. Insert it after a next-page section break and break header/footer inheritance for the declaration section; do not insert it as ordinary body content after a plain page break.
- For page 2 only, insert one ASCII half-width space ` ` between every Chinese character before replacing `{{CN_COLLEGE_NAME}}`, `{{CN_MAJOR}}`, `{{CN_NAME}}`, and `{{CN_SUPERVISOR}}`. Do not apply this spacing rule to page 1, page 3, thesis titles, or `{{CN_JOB}}` (supervisor job title).
- Copy page 4 declaration exactly as-is. Do not replace text, update dates, or adjust formatting on page 4.
- If a required placeholder is missing from pages 1-3, stop and report the missing placeholder instead of searching for example text.
- Do not run body style normalization, heading detection, automatic TOC processing, content-table three-line conversion, or global font replacement on these first four pages.

## 2. Locate Main Text Boundaries In The Source

- Ignore the client's existing first-four-page arrangement as a source of truth. Use it only to recover metadata when useful; the final output must use the fixed assets and order.
- Identify the main text start. Usually it is the first chapter heading such as `1 绪论` after the TOC. Do not treat TOC entries, figure/table captions, reference entries, or equation numbers as body headings.
- Identify the main text end. Usually references, appendices, and acknowledgements begin after the last chapter/conclusion.
- Record boundary evidence in the extraction manifest: page/paragraph location, matched text, and why it is classified as body start/end.
- If the first body heading or final body boundary is ambiguous, pause and ask the user before rebuilding.

## 3. Extract The Outline First

- Extract only the thesis outline, not body paragraphs.
- Prefer the reusable module `scripts/part2_outline.py` for this stage. It writes `part2_outline_report.json` and `part2_outline_report.md` and must not modify the source thesis.
- Detect headings even when they are manually typed Normal paragraphs. Use text patterns, visual formatting, and surrounding context together.
- Classify heading levels:
  - `^\d+\s+\S+` -> chapter / `Heading 1`.
  - `^\d+\.\d+\s+\S+` -> level-1 section / `Heading 2`.
  - `^\d+\.\d+\.\d+\s+\S+` -> level-2 section / `Heading 3`.
  - `^\d+\.\d+\.\d+\.\d+\s+\S+` -> lower heading / `Heading 4` when it is a standalone heading.
- Include conclusion, references, appendices, and acknowledgements as outline items when they must appear in navigation/TOC.
- Exclude body text, captions, equation numbers, citations, list items, and TOC lines from the outline.
- Produce an outline report with original location, detected level, detected text, confidence, and any ambiguity.

## 4. Build A Heading Skeleton In The New Document

- After the fixed four pages and front matter placeholders, build the body skeleton from the extracted outline.
- For an outline-only experiment or staged rebuild checkpoint, prefer `scripts/part2_skeleton.py`: pass the Part 1 fixed-front-matter DOCX and `part2_outline_report.json`, then inspect `part2_skeleton_report.json` / `.md`.
- Apply real Word heading styles and outline levels to every heading.
- Use NEU heading formatting from `style-map.md`:
  - Chapter -> `Heading 1` / `NEU Chapter Heading`.
  - Level-1 section -> `Heading 2` / `NEU Section Heading 1`.
  - Level-2 section -> `Heading 3` / `NEU Section Heading 2`.
  - Level-3/lower section -> `Heading 4` / `NEU Section Heading 3`.
- Do not inherit the client's heading style definitions blindly. For generated headings, explicitly set Chinese text to SimHei and English letters/numbers to Times New Roman; enforce the required size, bold state, standard character spacing, Word automatic/black color, and required paragraph spacing on the heading run/paragraph as well as the Word style/outline level. `SimHei` / `黑体` is a font family instruction, not a special text-color instruction.
- Preserve visible heading wording unless the user explicitly asks to rewrite it.
- Generate the TOC only after headings are real Word headings/outline levels.

## 5. Extract Body Content And Assets

- After the heading skeleton exists, extract the content that belongs under each heading.
- For the table/figure/equation checkpoint, prefer `scripts/part3_extract_assets.py`: pass the source DOCX, `part2_outline_report.json`, and an output directory. It creates `part3_tables.docx`, `part3_equations.docx`, `part3_extracted_media/`, and `part3_assets_manifest.json`.
- Maintain an insertion manifest. For every content block, record:
  - `source_location`: source page/paragraph/table/image/equation identifier.
  - `target_heading`: heading path where it should be inserted.
  - `insert_after`: target heading or preceding content marker.
  - `type`: paragraph, table, figure/image, equation, list, caption, note, reference entry, appendix item, or unknown.
  - `required_style`: NEU style to apply.
  - `status`: ready, ambiguous, needs user review, or skipped.
- Store extracted body content in separate working DOCX or manifest documents when useful for review. Keep text, tables, figures, and equations grouped by heading.
- For thesis-body tables, classify the object first. A content/data table has semantic information and should be preserved with its nearest or embedded table caption. A figure/image container table should be extracted through the figure/image pipeline. If it is neither data nor figure/image, mark it unclassified and stop/report.
- A one-cell table can still be a content/data table when its first cell begins with a valid table title such as `表 6-2 ...`. Extract that embedded title as the table caption, remove it from inside the table during insertion, and format the remaining table content as a three-line table.
- For content/data tables, record table number, title, target heading, and formatting status before reformatting.
- For unclassified thesis-body tables, record their location and preview text as a failure/review item. Do not insert them in the rebuilt body.
- For the table-format checkpoint, prefer `scripts/part4_format_tables.py` after `part3_assets_manifest.json` exists. It must format only records classified as `data-table`, create `part4_formatted_tables.docx`, and write `part4_tables_report.json` / `.md`.
- Required content/data table formatting: table title above the table, centered; title Chinese text SimSun/Songti size 5, numbers and letters Times New Roman size 5; title paragraph spacing before and after 0.5 line; title line spacing fixed 23 pt; table body Chinese SimSun/Songti size 5, numbers and Latin letters Times New Roman size 5; three-line table borders only, with top border, header-row bottom border, and bottom border retained.
- For figures/images, preserve the image and nearest figure caption together by extracting the underlying image files into `part3_extracted_media/`. Do not rely on a separate image-preview DOCX as the canonical source; record the original relationship id, media path, table/block location, caption, and copy mode in the manifest.
- On reinsertion, every figure must be followed by a styled figure caption below the figure. Normalize captions to `图{chapter}.{number} 图标题`, for example converting `图 1-4` to `图1.4`. Use centered SimSun/Songti size 5 for Chinese and Times New Roman size 5 for numbers/letters; paragraph spacing before/after 0.5 line; fixed 23 pt line spacing. Convert all inserted figures to Word top-bottom layout (`上下型`) with Word COM and validate there are zero inline figure objects. Preserve known source citation markers in figure captions as superscript; do not invent missing citation numbers.
- For equations, create an equation inventory before reinsertion. Record visible equation, current representation, equation number, proposed LaTeX source, target heading, and ambiguity status.
- After asset extraction, open the generated table/equation DOCX files with Word COM and record page counts, table counts, and equation inventory status. Also verify the image folder exists and the manifest image count matches the extracted file count. Treat Word repair prompts, DOCX open failures, or missing image files as `Fail`; fix relationships/insertion order before continuing.
- Do not silently move content across headings. If a content block could belong to multiple headings, pause and ask.

## 6. Reinsert Content With Required Formatting

- Insert body content into the clean heading skeleton according to the insertion manifest.
- For the body/assets insertion checkpoint, prefer `scripts/part5_insert_body_assets.py`: pass the Part 1 fixed-front-matter DOCX, source DOCX, `part2_outline_report.json`, `part3_assets_manifest.json`, and an output DOCX path. It inserts headings/front titles, source body paragraphs, figures from `part3_extracted_media/`, data tables as three-line tables, OMML equations, references/acknowledgements, and a real Word TOC field.
- Validate Part 5 by count: inserted headings must match the Part 2 outline, inserted data tables must match Part 3 table records, inserted figures/images must match the extracted media file count, inserted equation blocks must match source blocks containing OMML, and unclassified thesis-body tables must be zero.
- Apply NEU body formatting on insertion: body paragraphs use SimSun small size 4 / 12 pt, English letters and numbers Times New Roman 12 pt, justified alignment, first-line indent 2 Chinese characters, fixed 23 pt line spacing.
- Apply caption, table, figure, equation, reference, appendix, note, and citation rules from `format-rules.md`.
- Convert tables to the required three-line table style only after confirming they are content/data tables and identifying their caption.
- Insert equations from reviewed LaTeX/source into Word equation objects/OMML when possible.
- Keep figures and captions together; keep table captions and tables together where possible.
- Leave content unchanged when it already passes formatting and structure checks.

## 7. Review Gates

- Before final generation, ask only for missing required metadata and ambiguous extraction decisions.
- Do not report a long list of source-format differences unless the user explicitly asks for an audit.
- Ask before resolving ambiguous headings, ambiguous content placement, uncertain equations, missing captions, or unclear references.
- After generation, compare the extracted outline and insertion manifest against the output: every approved heading and content block must be accounted for.
- Render and visually inspect the output. Check heading hierarchy, TOC generation, body flow, table/figure/equation placement, clipping, page breaks, headers, footers, and page numbering.
