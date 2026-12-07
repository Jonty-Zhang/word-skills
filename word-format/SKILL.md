---
name: word-format
description: Use when asked to do Word 排版, format a DOCX, polish a report/实验报告/course document, apply Chinese academic formatting, or generate a submission-ready .docx file. Also use when formatting lab reports, course papers, homework assignments, or any Chinese document that needs A4 margins, proper fonts, heading hierarchy, tables, figures, equations, and page numbers.
---

# Word Format

## Overview

Use this skill to turn user-provided text, notes, Markdown, or existing documents into a polished, submission-ready `.docx` file that follows Chinese academic Word formatting conventions.

Always produce an actual Word document. Do not stop at formatting advice.

## When to Use

**Use this skill when:**
- User asks to format/排版 a Word document
- User provides a report, lab report, or course paper that needs formatting
- User wants Chinese academic formatting (A4, 宋体/黑体, proper headings)
- User needs a submission-ready .docx file
- User mentions "实验报告", "课程论文", "作业文档"

**Do NOT use when:**
- User only wants writing advice (no document output)
- User is working with PDFs only
- User needs English-only academic formatting (APA, MLA)

## 表格硬规则：只有三线表

**所有表格都必须是三线表，没有例外，禁止双线表。**只有模板明确规定了别的表格样式时才例外。

- **线**：只有顶线和底线（1.5 磅）、栏目线（0.75 磅），可选分组线和合计线（0.5 磅）。全部是黑色单实线。
- **一律不允许**：
  - 双线、粗细线组合、虚线；
  - 单元格间距（会把每条线画成两条）；
  - 网格型、浅色列表、网格表等内置表格样式（条件格式会自动加线）；
  - 段落边框补线；
  - 只有上下两条线、缺栏目线；
  - 竖线、表身横线、底纹。
- **用 python-docx 生成时**：建表后必须调用 `references/word-format-spec.md` 里的 `make_three_line()`。
- **交付前**：逐个表格检查。如果装了 word-report skill，可以运行它的 `check_docx.py`，`TABLE_NOT_3LINE` 必须为 0。

## Before/After Example

**Before (raw text):**
```
实验目的
了解示波器的基本工作原理
实验仪器
示波器、信号发生器、万用表
```

**After (formatted .docx):**
- A4 portrait, 2.5cm margins
- 一级标题：宋体小三加粗（一、实验目的）
- 正文：宋体五号，首行缩进2字符，1.5倍行距
- 原生Word三线表，公式可编辑
- 图表编号用题注，正文引用用交叉引用
- 页码居中，无AI痕迹

## Core Workflow

1. Read the source content or existing document and identify whether it is a general document, course paper, lab report, code-heavy document, or template-based assignment.
2. If the user provides a school, course, teacher, or department template, follow that template first and use this skill only for unspecified details.
3. Read `references/word-format-spec.md` before applying detailed formatting rules.
4. Preserve the original core content, paragraph logic, and writing tone. Do not add process text such as “根据用户要求”, “AI 生成”, “以下是整理后的内容”, or placeholder instructions.
5. Create or edit a `.docx` file with real Word structures: native tables, editable formulas when formulas are present, normal paragraphs and headings, inserted images, and proper page settings.
6. Render or otherwise inspect the finished document when possible, then fix visible layout problems before delivery.
7. Deliver the final `.docx` file. Export PDF as well only when the user requests it.

## Formatting Priorities

Apply these defaults unless the user or template says otherwise:

- A4 portrait pages with 2.5 cm margins on all sides and no gutter.
- **Always add page numbers**, regardless of length: Arabic numerals centered in the footer, 五号; no page number on a cover. With python-docx, call `add_page_number(doc)` from the spec before saving.
- Chinese body text in Songti/宋体, five-point size; English, digits, variables, and units in Times New Roman at the surrounding size.
- First-level headings in Songti/宋体, 小三, bold; second-level headings in Heiti/黑体, 小四, not bold; lower headings in Heiti/黑体, 五号, not bold.
- Body paragraphs with first-line indent of 2 Chinese characters, justified alignment, and 1.5 line spacing.
- Chinese hierarchical numbering by default: `一、`, `（一）`, `1.`, `（1）`. Preserve an existing complete numbering system if it is already consistent.
- Light blue highlight or text color only for genuinely important content, never more than 20% of the document, and never combined with bold.
- Tables as Word native **three-line tables (三线表)**: top and bottom rules 1.5 pt, header rule 0.75 pt, optional 0.5 pt group rule under a merged upper header and 0.5 pt rule above a total row; no vertical lines, no other horizontal lines, no shading. Header centered and not bold; numeric and short columns centered, long-text columns left-aligned; single line spacing; cell padding 0.1 cm top/bottom, 0.19 cm left/right; rows never split across pages and header rows repeat.
- Table width sized to content, between 60% and 100% of the text width (full width for ≥5 columns or long-text columns); column widths proportional to content, each at least 1.8 cm. Table titles above (楷体五号, centered), notes below starting with “注：”.
- Table cell text with 0 spacing before and after. Never add 段后间距 after text inside a table; when building with python-docx, zero it explicitly, because the default template adds 10 pt after every paragraph and cells inherit it.
- Figures centered, proportional, clear, and paired with captions below.
- Self-drawn charts and diagrams must look human-made, not like an AI template: black lines on white, gray or hatched fills, curves told apart by line style and markers, closed axis box with inward ticks and no gridlines, black text only, square-cornered boxes with thin black lines in diagrams. No colored text, rounded colored boxes, shadows, gradients, colored arrows or “−28.6%” call-outs, no title inside the figure, one unit per axis. The color scheme is the user's choice: ask once before drawing (black/white/gray, gray plus one accent color, or a low-saturation palette such as mist blue and apricot); never deep or navy blue, and bars always in soft, low-saturation fills; if you cannot ask, use black/white/gray and say so on delivery. See “自己画的图” in the spec.
- Figure and table numbers are Word captions (SEQ fields) and in-text mentions such as “如图 3.2 所示” are cross-references (REF fields to `_Ref` bookmarks), never typed by hand. Theses, course papers, reviews and documents of 10+ pages number by chapter (图 3.16); lab reports and short documents number continuously (图 1). See the 题注与交叉引用 section of the spec.
- References follow **GB/T 7714—2025** (in force since 2026-07-01, replacing the 2015 edition; follow 2015 only if the template requires it), numeric order: document-type codes mandatory except for standards, Western surnames with only the initial capitalized (Einstein A), access dates only for online resources, persistent identifiers (DOI/CSTR) last, half-width symbols. In-text citations are cross-references to the reference numbers (SEQ number + bookmark in the list, `REF` field in the text), superscript, merged as [1,3] or [2-4]; never hand-typed. The reference list has **no first-line indent and a 2-character hanging indent** with the number flush left and a tab stop at the hanging position, so continuation lines align with the entry text.
- Cover, table of contents and where page numbering starts are the user's call: follow the template if one is given; otherwise ask whether a cover and a TOC are wanted and where numbering starts (body page 1 by default, or from the TOC, or from the cover). Use an automatic TOC field and separate sections so the cover and TOC can stay unnumbered. See 目录要求 in the spec.
- No unnecessary forced page breaks. Start a new page only after the cover, before and after the TOC, around a landscape section, or where the template or user asks for it. Chapters, abstract, references, acknowledgements and appendices continue on the same page; never insert a page break to push a figure or table down (use keep-with-next instead), never set “page break before” on heading styles, and remove page breaks that leave blank pages. See “强制换页：非必要不用” in the spec.
- A full-document title always comes first: 黑体 小二 (18 pt), centered, not numbered, optionally followed by a subtitle and one info line (name, student ID, course) in 楷体 小四. Keep an existing title; if there is none, draft one of at most 25 characters and say so on delivery.
- Equations are written in LaTeX and converted to editable Word equations (OMML, e.g. with pandoc), never screenshots and never plain text with font subscripts. This applies to inline expressions too: “ζ = R_Σ/R_cr ≈ 0.79” in a sentence must be an inline Word equation. See “用 LaTeX 生成 Word 公式” in the spec.

## Document-Type Handling

For lab reports, prefer this structure when the source content does not already provide a better complete structure:

```text
一、实验目的
二、实验仪器
三、实验原理
四、实验内容与步骤
五、数据记录与处理
六、误差分析
七、思考题
八、实验总结
```

Keep original questions, data, calculations, code, and important conclusions intact. Improve organization and formatting, but do not invent missing experimental results.

## Quality Gate

Before final delivery, check the document against `references/word-format-spec.md`, especially:

- Page size, margins, fonts, heading levels, paragraph indentation, and line spacing.
- Whether the document starts with a full-document title.
- Whether every expression, including inline ones, is a Word equation rather than typed text or leftover LaTeX ($…$, \frac).
- Whether every section's footer has a centered page number, and tables, figures, formulas and captions are visible and correctly placed.
- Whether every paragraph inside a table has 0 spacing before and after.
- Whether every table is a three-line table with single solid rules only — no double lines, cell spacing, built-in table styles or paragraph borders — and sensible width and column proportions.
- Whether citations are cross-references and the reference list uses a hanging indent (not the body's first-line indent), with every entry cited and every entry in GB/T 7714—2025 form (no 2015 habits such as EINSTEIN A or access dates on print sources).
- Whether figure/table numbers are caption fields, in-text references are cross-reference fields, numbering is continuous, and nothing shows “错误！未找到引用源” after updating fields (Ctrl+A, F9).
- Whether highlights are light blue, restrained, and not bold.
- Whether there are extra blank pages, excessive empty lines, broken captions, or AI/process wording.

## Common Mistakes

| Mistake | Fix |
|---------|-----|
| No full-document title; the document opens with “一、…” | Add a centered 黑体 小二 title at the top; keep the original title if there is one |
| Inline formula typed as text with font subscripts (Word underlines it) | Write it in LaTeX and insert an inline Word equation (OMML) |
| Using screenshots for tables/equations | Always use Word native tables and editable equations |
| Full grid table (Table Grid) with vertical lines | Use a three-line table: only top/bottom 1.5 pt and header 0.75 pt rules |
| Double-line table (double borders, cell spacing, or a built-in style's conditional formatting) | Rebuild with `make_three_line()`: Normal Table style, conditional formatting off, no cell spacing, single solid rules only |
| Hand-typed 图 N / 见图 N goes wrong after adding or deleting a figure | Insert captions as SEQ fields and references as REF cross-references, then update fields |
| Reference entries indented like body text, wrapped lines flush left | Remove the first-line indent; use a 2-character hanging indent and a tab after the number |
| No page numbers (the old rule only added them to documents of 10+ pages) | Always insert a centered PAGE field in the footer with `add_page_number(doc)` |
| Blank gap under the text in every table row | Set cell paragraphs' space before/after to 0; with python-docx also set the Normal style's spacing to 0 |
| AI process wording in output | Remove "根据用户要求", "AI 生成", etc. |
| Small-print notes such as “注：本报告严格按照用户要求生成” or “本报告缺少了数据” | Strictly forbidden anywhere in the document (body, under figures, footer, end). Tell the user what is missing in the delivery message instead |
| Every chapter or the reference list starts on a new page; a page break pushes a figure down; a blank last page | Remove the forced breaks and let content flow; keep only breaks after the cover, around the TOC, around landscape pages, or ones the template requires |
| Overusing highlights | Light blue only, max 20%, never bold+highlight |
| Chart in brick red and navy, rounded colored boxes, colored % arrows, bold title on top | Redraw in the color scheme the user chose, with square boxes and black text; caption below, change rates in the body text |
| Wrong font for numbers | Use Times New Roman for English/digits/variables |
| Missing Quality Gate check | Always run final checklist before delivery |

## Reference

Read `references/word-format-spec.md` for the complete formatting standard copied from the source specification.
