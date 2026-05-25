# NEU Thesis Word Style Map

Use named styles for repeatable formatting. Style names below are suggested implementation names; map them to an existing document's styles when possible instead of creating duplicates.

## Style Mapping

| Semantic role | Suggested Word style | Formatting |
| --- | --- | --- |
| Cover school title | NEU Cover School Title | SimSun 26 pt, bold, centered |
| Cover Chinese title | NEU Cover Thesis Title CN | SimHei 22 pt, centered, 32 pt line spacing |
| Cover English title | NEU Cover Thesis Title EN | Times New Roman 22 pt, bold, centered, 32 pt line spacing |
| Cover metadata | NEU Cover Metadata | SimSun 15 pt |
| Cover resource thesis title | NEU Cover Resource Title | Left label `论文题目` and title value: Chinese SimSun/Songti 15 pt, English/digits Times New Roman 15 pt, bold, single line spacing |
| Cover resource college row | NEU Cover Resource College | SimSun/Songti 15 pt, bold |
| Cover resource field | NEU Cover Resource Field | SimSun/Songti 15 pt, not bold |
| Chinese cover student/class | NEU Chinese Cover Student Class | SimHei 10.5 pt |
| Chinese cover title | NEU Chinese Cover Title | Chinese SimHei 22 pt, English/digits Times New Roman 22 pt, centered, 32 pt line spacing |
| Chinese cover metadata | NEU Chinese Cover Metadata | SimSun/Songti 15 pt; page-2 metadata values use one ASCII half-width space between Chinese characters |
| English cover title | NEU English Cover Title | Times New Roman 22 pt, bold, centered, 32 pt line spacing |
| English cover metadata | NEU English Cover Metadata | Times New Roman 15 pt |
| Declaration title | NEU Declaration Title | SimSun 22 pt, bold, centered |
| Declaration body | NEU Declaration Body | SimSun 14 pt |
| Chinese abstract title | NEU Abstract Title CN | SimHei 18 pt, centered, before 0.8 line, after 0.5 line |
| Chinese abstract body | NEU Abstract Body CN | SimSun 12 pt, justified, fixed 23 pt |
| Chinese keyword label | NEU Keywords Label CN | SimHei 12 pt |
| Chinese keywords | NEU Keywords CN | SimSun 12 pt |
| English abstract title | NEU Abstract Title EN | Times New Roman 18 pt, bold, uppercase, centered, before 0.8 line, after 0.5 line |
| English abstract body | NEU Abstract Body EN | Times New Roman 12 pt, justified, fixed 23 pt |
| English keyword label | NEU Keywords Label EN | Times New Roman 12 pt, bold |
| English keywords | NEU Keywords EN | Times New Roman 12 pt |
| TOC title | NEU TOC Title | SimHei 18 pt, centered, before 0.8 line, after 0.5 line |
| TOC chapter entry | NEU TOC Chapter | SimHei 14 pt, 1.5 line spacing |
| TOC lower entry | NEU TOC Entry | SimSun 12 pt, 1.5 line spacing |
| Chapter heading | Heading 1 / NEU Chapter Heading | Chinese SimHei 18 pt, English/numbers Times New Roman 18 pt, Word automatic/black color, standard character spacing, before 0.8 line, after 0.5 line |
| Level-1 heading | Heading 2 / NEU Section Heading 1 | Chinese SimHei 14 pt, English/numbers Times New Roman 14 pt, Word automatic/black color, standard character spacing, before 0.5 line, after 0.5 line |
| Level-2 heading | Heading 3 / NEU Section Heading 2 | Chinese SimHei 12 pt, English/numbers Times New Roman 12 pt, Word automatic/black color, standard character spacing, before 0.5 line, after 0.5 line |
| Level-3 heading | Heading 4 / NEU Section Heading 3 | Chinese SimHei 12 pt, English/numbers Times New Roman 12 pt, Word automatic/black color, standard character spacing, before 0.5 line, after 0.5 line |
| Item heading | NEU Item Heading | SimHei 12 pt |
| Body | Normal / NEU Body | SimSun 12 pt, English/numbers Times New Roman 12 pt, justified, first-line indent 2 Chinese chars, fixed 23 pt |
| Equation paragraph | NEU Equation | Centered, fixed 23 pt |
| Equation number | NEU Equation Number | Times New Roman/SimSun 12 pt, right aligned |
| Table title | NEU Table Caption | Centered, SimSun 10.5 pt, numbers/letters Times New Roman 10.5 pt, before/after 0.5 line, fixed 23 pt |
| Table body | NEU Table Body | SimSun or Times New Roman 10.5 pt |
| Figure title | NEU Figure Caption | Centered, SimSun 10.5 pt, numbers/letters Times New Roman 10.5 pt, before/after 0.5 line, fixed 23 pt |
| Figure inner text | NEU Figure Text | SimSun 10.5 pt and Times New Roman 10.5 pt |
| Note | NEU Note | SimSun 10.5 pt |
| References title | NEU References Title | SimHei 18 pt, centered, before 0.8 line, after 0.5 line |
| Reference entry | NEU Reference Entry | SimSun 12 pt, left aligned or hanging indent as needed |
| Appendix title | NEU Appendix Title | SimHei 18 pt |
| Header | NEU Header | SimSun 10.5 pt |
| Footer page number | NEU Page Number | Times New Roman 10.5 pt, centered; front matter displays Roman numerals such as `I`; body displays Arabic numerals with surrounding hyphens such as `-1-` |

## Section And Page Setup Mapping

Apply to all sections unless a front-matter section needs special pagination:

- Page size: A4.
- Margins: top 2.5 cm, bottom 2.5 cm, left 3.0 cm, right 2.5 cm.
- Gutter: 0.
- Header distance: 1.5 cm.
- Footer distance: 1.5 cm.
- Section start: odd page for chapters and major front-matter divisions where possible.

## Numbering Mapping

- Front-matter page numbers: start at Chinese abstract with uppercase Roman numerals displayed as `I`, `II`, `III`.
- Body page numbers: restart at the first body chapter with Arabic numerals displayed as `-1-`, `-2-`, `-3-`.
- Heading 1: `1`, `2`, `3`.
- Heading 2: `1.1`, `1.2`.
- Heading 3: `1.1.1`, `1.1.2`.
- Heading 4: `1.1.1.1`.
- Lower list level 1: `(1)`.
- Lower list level 2: `①`.
- Table captions: `表 {chapter}.{number} 标题`.
- Figure captions: `图 {chapter}.{number} 标题`.
- Equation numbers: `（{chapter}.{number}）`.
- Appendix captions: `图A1`, `表A1`, `（A1）`.

## Formatting Automation Notes

- Before applying any style changes, produce an audit report and get explicit user approval to modify the document.
- The audit report should identify fake/manual headings, missing outline levels, wrong page setup, wrong fonts/sizes, TOC problems, header/footer/page-number problems, caption problems, table/figure splitting, reference formatting issues, and manual tasks such as signature scans.
- For each audit finding, write `Current`, `Required`, and `Proposed change`. Do not only say that something is wrong.
- Report conclusions as `Pass`, `Fail`, or `Ambiguous - ask user`. Do not use vague language like "basically compliant", "seems fine", "roughly correct", or "looks okay".
- For structural rebuilds, first produce and ask the user to approve the main-text boundary report, extracted outline, and body/asset insertion manifest before generating the rebuilt thesis copy.
- If an item passes the rule check, leave it unchanged.
- If the full document passes the audit, re-check once; if it still passes, report that no formatting changes are needed.
- If a classification or formatting fix is ambiguous, stop and ask the user before modifying that area.
- After approval, preserve the original document and write changes to a new copy unless the user explicitly asks to overwrite.
- For every formatted thesis, rebuild the first four pages from assets in this exact order: `assets/page-01-cover.docx`, 中文封面 from `assets/page-02-chinese-cover.docx`, 英文封面 from `assets/page-03-english-cover.docx`, and `assets/page-04-declaration.docx`. Treat any different first-four-page arrangement as `Fail` in the audit.
- For cover insertion/replacement, first collect 论文题目、学院名称、专业名称、学生姓名、指导教师. Use `assets/page-01-cover.docx`, copy only page 1, fill the table fields, and insert it as thesis page 1. If copying by page range fails in Word COM, use the known-working Selection method: go to page 1 in the cover asset, copy the `\Page` bookmark range, then paste with original formatting into the target document. Ignore the asset's trailing blank page.
- For Chinese/English cover insertion, use `assets/page-02-chinese-cover.docx` and `assets/page-03-english-cover.docx`: `assets/page-02-chinese-cover.docx` is 中文封面 and `assets/page-03-english-cover.docx` is 英文封面. Ask for all required Chinese metadata and English metadata before filling. If English title/name/title translations are inferred, ask the user to confirm before final insertion.
- Chinese cover metadata values such as 学院名称, 专业名称, 学生姓名, 指导教师 replacements must be displayed with one ASCII half-width space between each Chinese character. Preserve the resource table/page geometry.
- Chinese cover date uses the current year plus fixed `6月`. English cover date uses `June {current year}`.
- If no supervisor title is supplied on the Chinese cover, leave `{{CN_JOB}}` empty. If no supervisor title is supplied on the English cover, leave `{{EN_JOB}}` empty. If there is no associate supervisor on the English cover, clear that row/cell content but preserve the table.
- For the cover date line, use the current year but keep the month as `六月` unless the user explicitly requests a different month.
- For page numbers, detect section boundaries for Chinese abstract, English abstract, TOC, first body chapter, references, appendices, and acknowledgements. Apply uppercase Roman `I` style without hyphens from Chinese abstract through TOC, then restart Arabic `-1-` style at the first body chapter.
- For tables, first classify each Word table as `content/data table` or `layout/format-control table`. Covers, title pages, signature blocks, form-like metadata, blank field grids, and alignment-only tables are layout tables.
- Only content/data tables should be paired with the nearest preceding table caption matching `^表\\s*[A-Z]?\\d+(\\.\\d+)?\\s+`, receive table title/body styles, and be converted to three-line borders. Do not convert plain paragraphs that merely mention a table into captions.
- Preserve layout/format-control table geometry and borders unless a specific cover/form rule says otherwise. Do not number, caption, or three-line-format layout tables.
- For three-line content/data tables, retain only the table top border, the header row bottom border, and the table bottom border. Remove vertical borders and other internal horizontal borders unless the user approves an exception.
- For visual/render QA on this Windows workspace, try Microsoft Word COM export-to-PDF first because it has already succeeded here. Treat `render_docx.py` / LibreOffice rendering as secondary unless its dependencies are confirmed available.
- Prefer updating existing styles over replacing all paragraphs with newly created styles.
- For messy documents, use `references/rebuild-workflow.md`: identify body boundaries, extract outline without body text, create a real-heading skeleton, extract body content/assets into a manifest, then reinsert content with NEU formatting.
- Detect manually typed headings and convert them to real Word heading styles with outline levels.
- A paragraph that matches `^\d+\s+\S+` is usually a chapter heading; apply `Heading 1` / `NEU Chapter Heading`.
- A paragraph that matches `^\d+\.\d+\s+\S+` is usually a level-1 section heading; apply `Heading 2` / `NEU Section Heading 1`.
- A paragraph that matches `^\d+\.\d+\.\d+\s+\S+` is usually a level-2 section heading; apply `Heading 3` / `NEU Section Heading 2`.
- A paragraph that matches `^\d+\.\d+\.\d+\.\d+\s+\S+` is usually a lower numbered heading; apply `Heading 4` / `NEU Section Heading 3` if it is a standalone heading.
- Treat standalone front-matter titles such as `摘 要`, `ABSTRACT`, `目 录`, `参考文献`, `附录A`, and `致谢` as titled sections with the corresponding NEU title styles; use outline level/heading style when they need TOC/navigation participation.
- Do not classify decimal-leading body sentences, numbered list items, equation numbers, table captions, figure captions, or reference entries as headings.
- Use surrounding context to avoid false positives: a true heading is usually short, standalone, not sentence-ending punctuation, and followed by body text or lower-level headings.
- Detect Chinese abstract by title `摘 要` or `摘要`.
- Detect English abstract by title `ABSTRACT` or `Abstract`.
- Detect TOC by title `目 录` or `目录`.
- Detect references by title `参考文献`.
- Detect appendices by headings beginning with `附录`.
- Detect figure captions with regex-like pattern `^图\\s*[A-Z]?\\d+(\\.\\d+)?`.
- Detect table captions with regex-like pattern `^表\\s*[A-Z]?\\d+(\\.\\d+)?`.
- Detect equation numbers with full-width parenthesized patterns such as `（2.1）` or `（A1）`.
- Keep captions with their figure/table objects using keep-with-next / keep-lines where supported.
- If TOC fields cannot be refreshed programmatically, insert correct fields and tell the user to press Ctrl+A then F9 in Word.
- For TOC formatting, enforce consistent dot leaders, tab stops, indentation, and right-aligned page numbers for each TOC level. Treat uneven dot spacing as `Fail`, not as a cosmetic note.
- Treat a manually typed TOC as `Fail`. Replace it with a real Word automatic TOC field generated from heading styles / outline levels.
- For equations, first inventory all existing equation-like content: OMML equations, equation images, plain-text formulas, LaTeX-like strings, tables used for equation-number alignment, and standalone equation numbers.
- For each equation inventory item, record location, current content, current equation number, current representation, proposed LaTeX source, and whether conversion is certain or ambiguous.
- Prefer LaTeX as the review/edit source for formulas, then convert to Word equation objects / OMML for final DOCX output. Do not leave raw LaTeX visible in the final thesis unless explicitly requested.
- Pause and ask the user when an equation cannot be confidently extracted, transcribed, or matched to its number.
- For final checking, render the DOCX and inspect page images for clipping, table splitting, missing glyphs, header/footer drift, and caption separation.
