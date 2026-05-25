# Northeastern University Undergraduate Thesis Formatting Rules

These rules are extracted from `assets/neu-undergraduate-thesis-format.docx`. Use them for formatting and validation only. Ignore content-quality guidance unless the user explicitly asks for writing advice.

The untouched full source template is also stored as `assets/format-template-original.docx` for copying, page extraction, and comparison work.

## Document Order

Use this final order:

1. 封皮
2. 中文封面
3. 英文封面
4. 郑重声明
5. Chinese abstract
6. English abstract
7. Table of contents
8. Main text
9. References
10. Appendices
11. Acknowledgements

The first four pages are mandatory and fixed for every formatted thesis, regardless of the client's input document structure. Rebuild them from the skill assets in this order: `assets/page-01-cover.docx`, `assets/page-02-chinese-cover.docx`, `assets/page-03-english-cover.docx`, and `assets/page-04-declaration.docx`.

## Page Setup

- Paper: A4.
- Print intent: double-sided.
- Binding: left side.
- Top margin: 2.5 cm.
- Bottom margin: 2.5 cm.
- Left margin: 3.0 cm.
- Right margin: 2.5 cm.
- Gutter: 0 cm.
- Header distance from edge: 1.5 cm.
- Footer distance from edge: 1.5 cm.
- Document grid: no grid.
- Section start: odd page.
- Each chapter starts on a new page and should start on an odd page for double-sided printing.

## Paragraph Spacing And Line Spacing

- Chapter title: before 0.8 line, after 0.5 line.
- Section title: before 0.5 line, after 0.5 line.
- Non-heading text: fixed line spacing 23 pt.
- Character spacing: standard.
- Unless a supplied school template page explicitly uses another color, thesis text uses Word automatic/black color. `SimHei` / `黑体` means the Chinese font family, not colored black as a special styling instruction.
- Body paragraphs: justify alignment.
- Body first-line indent: use 2 Chinese characters unless the source style already encodes the local equivalent.

## Fonts And Sizes

Use Chinese font rules for Chinese text and Times New Roman for English letters, symbols, and numbers where specified.

| Role | Required format |
| --- | --- |
| Thesis title | SimHei, size 2 |
| Chapter title | SimHei, small size 2 |
| Level-1 section title | SimHei, size 4 |
| Level-2 section title | SimHei, small size 4 |
| Level-3 section title | SimHei, small size 4 |
| Item heading | SimHei, small size 4 |
| Body text | SimSun, small size 4 |
| Chinese abstract title | SimHei, small size 2 |
| Chinese abstract content | SimSun, small size 4 |
| Conclusion title | SimHei, small size 2 |
| Conclusion content | SimSun, small size 4 |
| References title | SimHei, small size 2 |
| References content | SimSun, small size 4 |
| English abstract title | Times New Roman, small size 2, bold, uppercase |
| English abstract content | Times New Roman, small size 4 |
| Chinese keyword label | SimHei, small size 4 |
| Chinese keywords | SimSun, small size 4 |
| English keyword label | Times New Roman, small size 4, bold |
| English keywords | Times New Roman, small size 4 |
| TOC title | SimHei, small size 2 |
| TOC chapter entries | SimHei, size 4 |
| Other TOC entries | SimSun, small size 4 |
| Header and footer | SimSun, size 5 |
| Page number | Times New Roman, size 5 |

Approximate Word point sizes:

| Chinese size | Points |
| --- | ---: |
| size 1 | 26 pt |
| size 2 | 22 pt |
| small size 2 | 18 pt |
| size 3 | 16 pt |
| small size 3 | 15 pt |
| size 4 | 14 pt |
| small size 4 | 12 pt |
| size 5 | 10.5 pt |

## Cover

- When inserting or rebuilding the cover from the bundled page-1 cover resource, first collect: 论文题目、学院名称、专业名称、学生姓名、指导教师.
- Use `assets/page-01-cover.docx` as the cover resource and copy only its first page into the thesis front matter. This file is the user-provided `格式-第13页.docx`.
- Replace the sample title, college/school, major, student, supervisor, and date fields with the collected values.
- The generated date line uses the current year and the fixed month `六月`; do not change `六月` to the current calendar month unless the user explicitly requests another month.
- Resource cover thesis title value and the left label `论文题目`: Chinese characters SimSun/Songti, English letters and digits Times New Roman, small size 3 / 15 pt, bold, single line spacing.
- Resource cover college/school row: SimSun/Songti, small size 3 / 15 pt, bold.
- Resource cover major name, student name, supervisor name, and date line: SimSun/Songti, small size 3 / 15 pt, not bold.
- Student number: SimHei, size 5.
- Security classification: SimHei, size 5.
- "东北大学本科生毕业设计（论文）" or template title line: SimSun, size 1, bold, centered.
- Chinese thesis title: SimHei, size 2, centered.
- English letters and numbers in title: Times New Roman.
- Title line spacing for the bundled page-1 cover resource: single line spacing.
- School/college name: SimSun, small size 3.
- Major name: SimSun, small size 3.
- Student name: SimSun, small size 3.
- Supervisor: SimSun, small size 3.
- Year/month line: SimSun, size 3.
- English thesis title: Times New Roman, size 2, bold, centered, line spacing 32 pt.
- English cover can include "Northeastern University" and "June 20XX".

### Chinese Cover

- Resource: `assets/page-02-chinese-cover.docx`.
- Before filling, collect: 论文题目, 学号, 班级, 学院名称, 专业名称, 学生姓名, 指导教师姓名, 指导教师职称.
- Student number and class line: SimHei, size 5.
- Thesis title: size 2, centered, 32 pt line spacing. Chinese characters: SimHei. English letters and digits: Times New Roman.
- 学院名称、专业名称、学生姓名、指导教师 values: SimSun/Songti, small size 3 / 15 pt.
- The page-2 metadata replacement values for 学院名称、专业名称、学生姓名、指导教师 must include one ASCII half-width space between every Chinese character, such as `学 院 名 称`.
- Supervisor display: fill the `{{CN_JOB}}` placeholder with the Chinese job title (e.g. `教授`, `副教授`). Do not insert spaces between Chinese characters in this value. If no title is supplied, leave `{{CN_JOB}}` empty.
- Date line: replace `20XX年` with the current year. Keep `6月` unchanged.

### English Cover

- Resource: `assets/page-03-english-cover.docx`.
- Before filling, collect or confirm English forms for: English thesis title, student name, supervisor name/title, optional associate supervisor name/title, and school/college name.
- If the user supplies only Chinese metadata, generate proposed English translations/transliterations and ask for confirmation before final insertion.
- Thesis title: Times New Roman, size 2 / 22 pt, bold, centered, 32 pt line spacing.
- All remaining English and numeric information: Times New Roman, small size 3 / 15 pt.
- Fill the information in English format: `by {Student Name}`, `Supervisor: {{EN_JOB}} {{EN_SUPERVISOR}}` where `{{EN_JOB}}` is the English job title (e.g. `Professor`, `Associate Professor`) and `{{EN_SUPERVISOR}}` is the name only, optional `Associate Supervisor: {Title} {Name}`, `Northeastern University`, and `June {current year}`.
- If there is no associate supervisor, delete the content of the associate-supervisor row/cells while preserving the table layout.
- Ignore any trailing blank page caused by section breaks in the resource.

## Academic Declaration

- Resource: `assets/page-04-declaration.docx`.
- This page must be page 4 of the formatted thesis, after 英文封面 and before the Chinese abstract.
- Title "郑 重 声 明": SimSun, size 2, bold, centered.
- Declaration body: SimSun, size 4.
- Include signature/date line: "本人签名： 日期：".
- Final electronic submission requires a handwritten signature scan; flag this as manual if not present.

## Chinese Abstract

- Title "摘 要": SimHei, small size 2, centered.
- Title spacing: before 0.8 line, after 0.5 line.
- Abstract body: SimSun, small size 4, fixed line spacing 23 pt.
- Leave one blank line between abstract body and keywords.
- Keyword label "关键词": SimHei, small size 4.
- Keyword content: SimSun, small size 4.
- Separate Chinese keywords with Chinese semicolon "；".
- Do not add punctuation after the final keyword.

## English Abstract

- English abstract starts on a new page.
- Title "ABSTRACT": Times New Roman, small size 2, bold, uppercase, centered.
- Title spacing: before 0.8 line, after 0.5 line.
- Body: Times New Roman, small size 4, fixed line spacing 23 pt.
- Leave one blank line before keywords.
- Keyword label "Key words:": Times New Roman, small size 4, bold.
- Keyword content: Times New Roman, small size 4.

## Table Of Contents

- Title "目 录": SimHei, small size 2, centered.
- Title spacing: before 0.8 line, after 0.5 line.
- Include chapter, section, and subsection headings.
- Numbering format must match body headings: `1`, `1.1`, `1.1.1`.
- Arabic numerals in TOC use Times New Roman.
- Chapter entries, including conclusion, references, acknowledgements, and appendices: SimHei, size 4.
- Other entries: SimSun, small size 4.
- Example TOC line spacing: 1.5.
- TOC titles must match body titles exactly.
- TOC dot leaders must have consistent spacing within the same TOC level.
- TOC entries must use consistent tab stops and right-aligned page numbers. Do not manually type variable-length dot strings.
- If dot leaders appear uneven, rebuild or normalize the TOC field/tab settings instead of manually adding or deleting dots.
- The TOC must be a real Word automatic table of contents field, not manually typed text.
- The TOC must be generated from Word heading styles / outline levels.
- If programmatic field refresh is unavailable, insert the correct TOC field and instruct the user to refresh it in Word with `Ctrl+A` then `F9`.

## Main Text Headings

- Convert manually typed headings into real Word heading styles. A paragraph that visually or textually functions as a heading must not remain a Normal/body paragraph with only direct formatting.
- Apply Word outline levels through heading styles so headings appear in the Word navigation pane, can be collapsed/expanded, and can feed the table of contents.
- Map chapter headings to `Heading 1`, level-1 section headings to `Heading 2`, level-2 section headings to `Heading 3`, and level-3/lower numbered headings to `Heading 4` when appropriate.
- Chapter heading example: `1 绪论`; SimHei, small size 2.
- Level-1 heading example: `1.1 课题研究背景及意义`; SimHei, size 4.
- Level-2 heading example: `1.1.1 本文的研究内容`; SimHei, small size 4.
- Level-3 heading: SimHei, small size 4.
- Item heading: SimHei, small size 4.
- Heading text should not end with punctuation.
- Preserve the visible heading text while changing the paragraph style; do not rewrite heading wording unless the user asks.
- Number hierarchy:
  - Chapter: `1`
  - Section: `1.1`
  - Subsection: `1.1.1`
  - Lower level: `1.1.1.1`
  - Then `(1)`
  - Then `①`

## Headers, Footers, And Page Numbers

- Header left text: `东北大学本科生毕业设计（论文）`.
- Header right text: current chapter/front-matter title, such as `摘要`, `Abstract`, `目录`, `2 尾砂胶结充填体力学特性研究`, or `参考文献`.
- Header/footer font: SimSun, size 5.
- Add a separating underline between header and body.
- Page numbers start at the Chinese abstract, not the cover or academic declaration.
- Chinese abstract, English abstract, and table of contents use uppercase Roman numerals.
- The first Chinese abstract page is `I`; continue as `II`, `III`, `IV` through the end of the TOC.
- Main text restarts page numbering at the first body chapter using Arabic numerals.
- The first body-text page is `1`; continue as `2`, `3`, etc. through references, appendices, and acknowledgements unless the user provides a school-specific exception.
- Page number: centered in footer.
- Front-matter Roman page number display format: no hyphens, such as `I`, `II`, `III`.
- Body Arabic page number display format: add hyphens on both sides, such as `-1-`, `-2-`, `-3-`.
- Page number font: Times New Roman, size 5.

## Equations

- Identify all existing equations before editing them. Build an equation inventory containing document location, visible equation content, current representation, current number, and proposed LaTeX/source representation.
- Prefer LaTeX as the intermediate/source representation for formulas during repair, because it is easier to review and compare.
- Final DOCX output should use real Word equation objects / equation-editor content where possible, not raw LaTeX text, unless the user explicitly asks to keep LaTeX source visible.
- Do not replace equations until ambiguous formulas have been reviewed or approved by the user.
- Place each equation on its own line.
- Center the equation.
- Use an equation editor where possible.
- Equation font size must not exceed body text size.
- Chinese text inside equations: SimSun.
- Latin letters and symbols: Times New Roman.
- Variables: italic.
- Constants: upright.
- Units: upright.
- Equation number: right aligned.
- Equation number format: full-width parentheses with chapter-based numbering, such as `（2.1）` or `（3.2）`.
- Appendix equation number format: `（A1）`, `（A2）`.
- Do not use dotted leaders between equation and number.
- In body text, cite equations as `见公式（3.2）`.

## Tables

- Before applying any table formatting, classify each Word table as either a content/data table or a layout/format-control table.
- Content/data tables hold research data, comparisons, experiment results, parameters, schedules, or other semantic row/column information. Only these tables require table captions, chapter numbering, and three-line table formatting.
- Layout/format-control tables are used only to constrain placement or visual format, such as cover-page metadata blocks, title-page forms, signature/date areas, alignment grids, blank field lines, or tables whose purpose is page layout rather than data. Do not number these tables, do not create table captions for them, and do not convert them to three-line tables.
- Identify every content/data table and its nearest table title before modifying table formatting. Do not style a paragraph as a table title unless it is the title for a content/data table.
- If the classification is ambiguous, mark it as `Ambiguous - ask user` and pause before changing borders, captions, numbering, or layout.
- Convert every content/data thesis table to the required three-line table style unless the user or school-provided template explicitly marks a special non-statistical layout.
- Every table must have a table number and title.
- Number tables by chapter, such as `表 2.1`.
- Format: `表 2.1 不同配比充填体力学参数`.
- Put one space between table number and title.
- Do not end table titles with punctuation.
- Place table title above the table, centered.
- Table title Chinese text: SimSun, size 5.
- Table title numbers and letters: Times New Roman, size 5.
- Table title spacing: before 0.5 line, after 0.5 line.
- Table title line spacing: fixed 23 pt.
- Table body: SimSun or Times New Roman, size 5.
- Table body Chinese text: SimSun, size 5.
- Table body numbers and Latin letters: Times New Roman, size 5.
- Three-line table style: top border, header-bottom border, and bottom border only. Remove vertical borders and internal horizontal borders unless an approved exception is needed for readability.
- Keep table title and table together when possible.
- If a table continues onto another page, add `续表 x.xx` on the continuation page.
- If the remaining page space cannot fit the table and title together, move the table to the top of the next page and allow following text to move earlier.

## Figures

- Every figure must have a figure number and title.
- Number figures by chapter, such as `图 2.1`.
- Format: `图 2.1 不同配比充填体应力-应变曲线`.
- Put one space between figure number and title.
- Place figure title below the figure, centered.
- Figure title Chinese text: SimSun, size 5.
- Figure title numbers and letters: Times New Roman, size 5.
- Figure title spacing: before 0.5 line, after 0.5 line.
- Figure title line spacing: fixed 23 pt.
- Authoritative figure-number format: use chapter-based dot numbering, such as `图1.4` for the fourth figure in chapter 1. If the source uses a hyphen form such as `图 1-4`, normalize it to `图1.4`.
- Authoritative figure-caption format: `图1.4 图标题`, with one half-width space between the figure number and title.
- All inserted figures must use Word top-bottom wrapping layout (`上下型`), not inline layout.
- If the figure is cited from another source, keep or add the citation number as a superscript at the upper-right of the figure title when the citation number is known. Do not invent a citation number when the source figure title has none.
- Keep figure and figure title together when possible.
- If a figure continues onto another page, add `图 x.xx（续）`.
- Subfigure labels use `(a)`, `(b)`, etc., below each subfigure and above the overall figure title.
- Text inside figures must not be larger than body text.
- Chinese text inside figures: SimSun, size 5.
- Numbers and letters inside figures: Times New Roman, size 5.
- Prefer vector graphics for drawn figures.
- Circuit diagrams must not have background colors or background shading.
- Coordinate axes must label physical quantity names and coordinate units when numeric coordinates are shown.

## Notes

- Notes may be footnotes or endnotes.
- Note font: SimSun, size 5.
- Note markers: `①`, `②`, `③`.
- Place note marker at the upper-right of the explained term in body text.
- Footnote separator: thin line.
- Separator width: 1 pt.
- Separator length: no more than one third of page width.

## Citations

- Use GB/T 7714-2005 sequential numeric citations.
- Number references by first appearance in the body.
- Single citation: `[3]`, superscript at the end of cited sentence.
- Multiple citations: `[2,4,7]`, separated by English commas.
- Continuous citation range: `[4-7]`.
- Do not add citations to headings.
- Narrative citation form can be `文献[1，2，6-9]`.

## References

- Title "参考文献": SimHei, small size 2.
- Title spacing: before 0.8 line, after 0.5 line.
- Reference entries: SimSun, small size 4.
- Numbering: left aligned, `[1]`, `[2]`, `[3]`.
- Sort by citation order in the main text.
- Include each cited source once.
- Each entry ends with English period `.`.
- Use half-width punctuation in reference entries.
- Add one half-width space after Western half-width punctuation.
- For engineering theses, the source document recommends at least 40 references; treat this as a non-format warning unless the user asks for content checks.

Common source type identifiers:

| Type | Code |
| --- | --- |
| Book | M |
| Conference proceedings | C |
| Collection | G |
| Newspaper | N |
| Journal | J |
| Dissertation/thesis | D |
| Report | R |
| Standard | S |
| Patent | P |
| Database | DB |
| Computer program | CP |
| Electronic bulletin | EB |

Electronic carrier identifiers:

| Carrier | Code |
| --- | --- |
| Magnetic tape | MT |
| CD-ROM | CD |
| Disk | DK |
| Online | OL |

Reference format patterns:

- Book: `[序号]作者. 书名[M]:版次. 出版地:出版单位, 出版年份:引文页码.`
- Conference proceedings: `[序号]作者. 论文集名[C]. 出版地:出版单位,出版年份:起止页码.`
- Dissertation/thesis: `[序号]作者. 论文题目[D]. 保存地:保存单位,年份.`
- Report: `[序号]报告者. 报告题目[R]. 报告地: 报告会主办单位, 报告年份.`
- Patent: `[序号]专利所有者. 专利名称: 专利号[P]. 发布日期.`
- Standard: `[序号]标准制定者. 标准名称:标准代号[S]. 出版地: 出版单位, 出版年份.`
- Journal article: `[序号] 作者. 文章题目[J]. 期刊名, 年, 卷(期): 页码.`
- Newspaper article: `[序号] 作者. 文章题目[N]. 报纸名, 出版日期(版次).`
- Electronic source: `[序号] 作者. 文献题目[文献类型标识/文献载体标识]. 电子文献的可获取地址, 发表或更新日期/引用日期.`

## Appendices

- Appendix labels: `附录A`, `附录B`, `附录C`.
- Internal appendix heading numbering: `附A1`, `附A1.1`, `附A1.1.1`.
- Appendix figure numbering: `图A1`.
- Appendix table numbering: `表A1`.
- Appendix equation numbering: `式（A1）` or equation number `（A1）`.

## Final Export

- Final electronic thesis should be a single unencrypted PDF.
- The PDF layout must match the print version.
- Academic declaration must include handwritten signature scan; flag this for manual completion if absent.
