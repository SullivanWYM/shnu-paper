---
name: docx-editor-cn
description: "Use this skill whenever the user wants to create, read, edit, or manipulate Word documents (.docx files), especially Chinese academic papers and Shanghai Normal University (上海师范大学) Applied Economics master's theses (盲审版/终稿). Triggers include: any mention of \"Word doc\", \"word document\", \".docx\", SHNU thesis formatting, or requests to produce professional Chinese academic documents with tables of contents, headings, three-line tables, OMML equations, footnotes, headers/footers, or page numbers. Also use when extracting or reorganizing content from .docx files, inserting or replacing images in documents, performing find-and-replace, working with tracked changes or comments, or converting Markdown/chapter drafts into a polished Word document. Do NOT use for PDFs, spreadsheets, Google Docs, or general coding tasks unrelated to document generation."
license: Proprietary. LICENSE.txt has complete terms
---

# DOCX Creation, Editing & SHNU Applied Economics Thesis Formatting

## Overview

A `.docx` file is a ZIP archive containing OOXML files. This skill is customized for **Shanghai Normal University (上海师范大学) Applied Economics Academic Master's Thesis Standards (2025.12 Final)** while retaining full general Chinese academic `.docx` creation, XML editing, and validation capabilities.

For the complete section-by-section specification covering all 10 thesis parts (封面、独创性声明与使用授权声明、中文摘要、英文摘要、目录、正文与章序、图表公式、参考文献、附录、攻读学位期间取得的研究成果、致谢), read `references/shnu-applied-econ-spec.md`.

## Quick Reference

| Task | Approach |
| :--- | :--- |
| Read/analyze content | `pandoc` or unpack for raw XML (`python scripts/office/unpack.py`) |
| Create new document (Node/docx-js) | `node scripts/new_doc.js` (multi-section SHNU A4/margins/fonts/headers/outer page numbers/autoSpace off) |
| Edit existing document (XML) | Unpack -> edit XML -> repack (`scripts/office/pack.py`) |
| Insert 三线表 (XML editing) | `python scripts/table.py unpacked/ "3-2" "标题" --headers ... --rows ...` |
| Insert block formula (XML editing) | `python scripts/formula.py unpacked/ "LaTeX" "3-1" --anchor "锚文本"` |
| Validate OOXML schema | `python scripts/office/validate.py doc.docx` |
| **SHNU 8-module thesis audit** | `python scripts/validate_shnu.py doc.docx [--blind-review] [--redact 姓名,学号,导师]` |
| Convert to PDF/images for QA | `python scripts/office/soffice.py --headless --convert-to pdf doc.docx` then `pdftoppm -png -r 150` |

> Note: The legacy generic RL demo script (`convert_paper.js`, 9070 DXA) has been archived under `examples/legacy_convert_paper.js`. Always use `scripts/new_doc.js` for SHNU theses.

## Shanghai Normal University (SHNU) Applied Economics Standards

When creating or editing Chinese master's thesis chapters or merged manuscripts for SHNU Applied Economics, strictly apply these defaults (unless the user explicitly overrides them for another journal or template):

### 1. Page Setup, Multi-Section Breaks & Content Width

- **Paper**: A4 (`11906 x 16838` DXA, 21.00 cm x 29.70 cm).
- **Margins**: Top `2.54 cm` (`1440` DXA), Bottom `2.54 cm` (`1440` DXA), Left `3.17 cm` (`1797` DXA), Right `3.17 cm` (`1797` DXA).
- **Header / Footer distance**: `2.00 cm` (`1134` DXA); enable `<w:evenAndOddHeaders/>` (`evenAndOddHeaderAndFooters: true`) for duplex printing.
- **Content Width**: `8312` DXA (`11906 - 2 * 1797`). All full-width three-line tables and 3-column block formula tables must sum to `8312` DXA (for landscape wide tables: `13958` DXA).
- **Multi-Section Architecture (`buildShnuSection`)**:
  - **Cover & Declarations**: Separate section(s) with **no header and no page number**.
  - **Chinese Abstract, English Abstract, TOC**: Separate section(s) with section-specific centered headers (`摘  要`, `Abstract`, `目  录`) and **continuous uppercase Roman numerals** (`I, II, III...`) in the outer footer.
  - **Chapter 1 onward (Body, References, Appendix, Achievements, Acknowledgements)**: Each chapter/back-matter part starts a new section with its own chapter title in the header; **Chapter 1 restarts Arabic numbering at `1`** (`decimal`, `start: 1`), continuing sequentially through the end.
  - **Duplex Outer Page Numbers**: Odd pages right-aligned (`default`), even pages left-aligned (`even`).

### 2. Fonts, Body Paragraph & CJK Auto-Spacing Control

- **Chinese font**: SimSun (宋体) for body, figure captions, table text, references, appendix, and notes; SimHei (黑体) for headings, cover labels, and table captions; FangSong (仿宋) for TOC entries.
- **English & Numbers**: **Times New Roman** across body, headings, tables, captions, and references (always specify `{ ascii: 'Times New Roman', hAnsi: 'Times New Roman', eastAsia: 'SimSun' | 'SimHei' }`; never fall back to `Cambria Math` for non-math text or heading numbers—reserve `Cambria Math` strictly for native OMML math runs).
- **Body**: 小四号 (12pt, `size: 24`), justified (`AlignmentType.BOTH`), first-line indent 2 Chinese characters (`firstLine: 480` DXA), **1.5x line spacing** (`line: 360, lineRule: LineRuleType.AUTO`), 0pt before/after. No bolding inside thesis body paragraphs unless explicitly requested.
- **Disable Word CJK Auto-Spacing & Strip Redundant Spaces**:
  - Explicitly disable Word's automatic Chinese-Latin and Chinese-digit spacing in `word/styles.xml` (`w:docDefaults` and `Normal`):
    ```xml
    <w:autoSpaceDE w:val="0"/>
    <w:autoSpaceDN w:val="0"/>
    ```
  - Clean redundant literal spaces between Chinese characters and digits/Latin letters (`cleanCjkSpacing()`), while preserving spaces between English words and the required single space in heading/caption labels (`第1章 标题`, `1.1 标题`, `图 4-1`, `表 3-2`).

### 3. Front Matter, Back Matter & Headings

- **Cover & Declarations**: School code `10270` right-aligned (小四宋体); `硕士学位论文` (40pt SimSun) + `（学术学位）` (二号 SimHei); Chinese/English titles (四号 SimHei/TNR); 6 metadata lines (三号 SimHei; leave student name/ID/advisor blank for 盲审); submission date (三号 SimSun bold). Declarations use 小三 SimHei titles and 四号 SimSun body with the 2025.12 GenAI compliance clause; no header or page number on Cover or Declarations.
- **Chinese & English Abstracts**: `摘  要` (**三号黑体**加粗居中, `16pt`, `size: 32`, 1 line before/after) + 小四 SimSun 1.5x body + bold `关键词：` (3-5 terms separated by `；`). `Abstract` (**三号 Times New Roman** bold centered, `size: 32`) + 小四 TNR 1.5x body with Tab first-line indent + bold `Key Words:`.
- **TOC (`目  录`)**: Placed **after English Abstract** (never forced before English Abstract). Title **三号黑体**加粗居中 (`16pt`, `size: 32`, 1 line before/after); entries 仿宋小四 1.5x, right-aligned page numbers with dot leaders, chapter/top-level entries bold, L2 indent 2 chars (`480` DXA), L3 indent 4 chars (`960` DXA). When parsing Markdown `## 目录`, stop skipping at **any** heading level (`^#{1,6}\s+`) so `## 第1章` is never dropped.
- **Heading 1 (章)**: `第1章 标题` (Arabic chapter number + 1 space + title), SimHei + Times New Roman, **三号 (16pt, `size: 32`)**, Bold, Centered, single spacing (`line: 240`), 1 line before/after (`before: 240, after: 240`), starts on a new page (`pageBreakBefore: true`), `outlineLevel: 0`.
- **Heading 2 (节)**: `1.1 标题` (number + 1 space + title), SimHei + Times New Roman, **小三号 (15pt, `size: 30`)**, Bold, Left-aligned, single spacing, 1 line before/after (`before: 240, after: 240`), `outlineLevel: 1`.
- **Heading 3 (目)**: `1.1.1 标题` (number + 1 space + title), SimHei + Times New Roman, **四号 (14pt, `size: 28`)**, Bold, Left-aligned, single spacing, 0.5 line before/after (`before: 120, after: 120`), `outlineLevel: 2`.
- **Heading 4 (四级)**: SimHei + Times New Roman, **小四号 (12pt, `size: 24`)**, Bold, Left-aligned, single spacing.
- **Appendix, Achievements & Acknowledgements**: Each starts on a new page with Heading 1 styling (三号黑体加粗居中). Appendix body uses 五号 SimSun/TNR 1.5x (`A, B, C...` and `A1, A2...` numbering). Achievements (`一、主要学术论文及专著` / `二、科研获奖` / `三、其它成果`) and `致  谢` use 小四 SimSun (五号 TNR) 1.5x; anonymize for blind review.

### 4. Figures, Tables & Formulas

- **Numbering**: Chapter-based Arabic numbering (`图 4-1`, `表 3-2`, `(5-1)`). Appendix uses `A, B, C...` (`附录 A`, `图 A1` / `附图 A-1`, `表 A1` / `附表 A-1`).
- **Figure Captions (below figure)**: **五号宋体** (10.5pt, `size: 21`, SimSun + Times New Roman), **non-bold (`bold: false`)**, Centered, no indent, single spacing, 6pt before (`120` DXA), 12pt after (`240` DXA), 1 space between number and title. Notes/sources below caption: 小五号 (9pt, `size: 18`) SimSun.
- **Table Captions (above table)**: **五号黑体** (10.5pt, `size: 21`, SimHei + Times New Roman), **Bold (`bold: true`)**, Centered, no indent, single spacing, 6pt before (`120` DXA), 6pt after (`120` DXA), 1 space between number and title.
- **Three-Line Tables (三线表)**: Top border 1.5pt (`sz=12`), header-bottom border 0.75pt (`sz=6`), last-row bottom border 1.5pt (`sz=12`), all other borders `NONE`, no header shading (`ShadingType.CLEAR`). Cell text: 小五号 (9pt, `size: 18`) SimSun + Times New Roman (may shrink down to 7号 `5.5pt` for dense regression tables). Table notes below table: 小五号 SimSun, left indent 2 chars. Always set explicit DXA `columnWidths` and cell widths summing to `8312` DXA.
- **Block Formulas**: 3-column borderless table `[567, 7178, 567]` DXA (total `8312` DXA), `VerticalAlign.CENTER` on all cells, native Word OMML (`<m:oMath>`) centered in col 2, chapter-based equation number `(3-1)` right-aligned in col 3 without leader dots, 6pt spacing from body text. Never leave raw `$$...$$` LaTeX in `.docx`.

### 5. Citations, References, Footnotes, Headers & Page Numbers

- **In-Text Citations**: Applied Economics uses **Author (Year)** format (e.g., `Acemoglu等（2022）`, `（Autor et al., 2003）`). Do NOT convert Author-Year citations to superscript `[1]`. Only use superscript `[n]` if explicitly formatting a numeric-citation paper.
- **References (GB/T 7714-2015)**: Sorted alphabetically by Pinyin (or author surname), numbered `[1]`, `[2]`, ...; 五号 (10.5pt, `size: 21`) SimSun + Times New Roman, 1.5x line spacing, 0pt before/after, hanging indent.
- **Footnotes**: Restart numbering on every page (`<w:numRestart w:val="eachPage"/>` in `word/settings.xml`).
- **Headers & Page Numbers**: Omitted on Cover/Declarations; uppercase Roman numerals (`I, II, III...`) for Abstracts & TOC; continuous Arabic numerals (`1, 2, 3...`) from Chapter 1 onward; duplex outer-side alignment in footers; current section/chapter title centered in 五号 (10.5pt) SimSun with a single bottom border line.

---

## Creating New Documents

### Option A: Node.js (`docx-js`) via `scripts/new_doc.js`

```bash
npm install docx temml fast-xml-parser
node scripts/new_doc.js input.md output.docx
python3 scripts/office/validate.py output.docx
python3 scripts/validate_shnu.py output.docx --blind-review
```

`scripts/new_doc.js` is pre-configured with SHNU Applied Economics constants (`MARGIN_TB = 1440`, `MARGIN_LR = 1797`, `CONTENT_W = 8312`, Times New Roman + SimSun/SimHei, 1.5x body spacing, SHNU heading sizes, three-line table borders, multi-section duplex headers/footers, `temml` + `mathml-to-docx.js` native OMML equations, and post-pack OOXML patching for `autoSpaceDE="0"`, `autoSpaceDN="0"`, and `eachPage` footnotes).

### Critical Rules for `docx-js`

- Never use `\n` inside `TextRun`; use separate `Paragraph` elements.
- Never use raw Unicode bullets (`•`); use `LevelFormat.BULLET` numbering config.
- `PageBreak` must be wrapped inside a `Paragraph`.
- `ImageRun` requires `type` (`png`, `jpg`, etc.) and `altText` (`title`, `description`, `name`).
- Always use `WidthType.DXA` (never `PERCENTAGE`) and match `columnWidths` to cell `width`.
- Always use `ShadingType.CLEAR` (never `SOLID`).
- Always set `font: { ascii: 'Times New Roman', eastAsia: 'SimHei' | 'SimSun', hAnsi: 'Times New Roman' }` object form so Chinese characters do not fall back to Normal font and numbers/English never fall back to `Cambria Math`.
- Include `outlineLevel` (`0`, `1`, `2`) on overridden `Heading1`/`Heading2`/`Heading3` styles so Word TOC updates properly.

### Option B: Python (`python-docx`)

For complex multi-chapter thesis merges, custom cover tables, native OOXML footnotes (`eachPage`), or embedding high-DPI figures alongside existing `.docx` chapters, `python-docx` + OOXML manipulation is also supported. Always validate the output with both `scripts/office/validate.py` and `scripts/validate_shnu.py`, then visually inspect rendered PDF pages via LibreOffice + `pdftoppm`.

---

## Editing Existing Documents (Unpack -> Edit -> Pack)

Follow all 3 steps in order when modifying an existing `.docx` in place so template styles and relationships remain intact:

### Step 1: Unpack

```bash
python3 scripts/office/unpack.py document.docx unpacked/
```

Extracts XML, pretty-prints, merges adjacent runs, and encodes smart quotes as XML entities (`&#x201C;`, `&#x201D;`, `&#x2018;`, `&#x2019;`).

### Step 2: Edit XML

- Edit files under `unpacked/word/`. Never overwrite `word/styles.xml` unless explicitly asked, and always preserve `<w:pStyle>` and `<w:rPr>` when inserting paragraphs or tracked changes.
- **Insert 三线表**: `python3 scripts/table.py unpacked/ "3-2" "描述性统计" --headers "变量,均值" --rows '[["X","0.52"]]' --anchor "锚文本"`
- **Insert block formula**: `python3 scripts/formula.py unpacked/ "Y_i = \\alpha + \\beta X_i + \\varepsilon_i" "4-1" --anchor "锚文本"`
- **Add comments**: `python3 scripts/comment.py unpacked/ 0 "Comment text"` then place `<w:commentRangeStart>` and `<w:commentRangeEnd>` as direct children of `<w:p>` (never inside `<w:r>`).
- **Tracked changes**: Wrap deletions in `<w:del><w:r><w:delText>...</w:delText></w:r></w:del>` and insertions in `<w:ins><w:r><w:t>...</w:t></w:r></w:ins>` as siblings of `<w:r>`.
- **Accept tracked changes**: `python3 scripts/accept_changes.py input.docx output.docx`

### Step 3: Pack, Validate & SHNU Audit

```bash
python3 scripts/office/pack.py unpacked/ output.docx --original document.docx
python3 scripts/validate_shnu.py output.docx --blind-review
```

`pack.py` validates OOXML schema, repairs `durableId` and `xml:space="preserve"`, and repacks the `.docx`. `validate_shnu.py` runs the 8-module SHNU thesis compliance check (页面与分节、字体、段落与中西文间距、图表与三线表、公式、页眉与页码、引文/参考文献与脚注、盲审与文档洁净度).

### Visual QA Verification

Always render finished `.docx` deliverables to PDF and PNGs before delivery to catch overflow, orphan captions, broken borders, or misaligned equations:

```bash
python3 scripts/office/soffice.py --headless --convert-to pdf output.docx
pdftoppm -png -r 150 output.pdf qa_page
```
