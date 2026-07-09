# Recognition Rules

Use these rules to classify Word document elements while preserving content. Existing Word styles are more reliable than text patterns; text patterns are fallback signals.

## Protected Content

Skip or preserve these structures unless the user explicitly asks for formatting:

- TOC paragraphs: style names like `TOC 1`, `TOC 2`, `目录 1`, or field instructions containing `TOC`.
- Image/drawing paragraphs: paragraphs containing `w:drawing`, `w:pict`, or VML drawing elements.
- OMML equations: paragraphs containing `m:oMath` or `m:oMathPara`.
- Field instruction text: `w:instrText`, except for reading it to detect TOC fields.
- Empty spacer paragraphs.
- Page breaks, section breaks, page number fields, bookmarks, cross-reference fields, hyperlinks, comments, and tracked revisions.

## Headings

High-confidence signals:

- Paragraph style is `Heading 1`, `Heading 2`, `Heading 3`, `标题 1`, `标题 2`, `标题 3`, or equivalent built-in style ID.
- Paragraph has outline level 0, 1, or 2.

Fallback text patterns:

- Level 1: `第X章`, `第X节`, `第X篇`, Chinese numeral headings like `一、`, or numeric headings like `1 标题` when the next token is not another numeric level.
- Level 2: `1.1 标题`, `（一）标题`, `(一) 标题`, or `1.1. 标题`.
- Level 3: `1.1.1 标题`, `1.1.1. 标题`, `（1）标题`, `(1) 标题`.

Do not renumber headings or add missing numbering. If a paragraph looks like a heading but would require changing text or numbering to fit the outline, leave the text unchanged and only apply the detected heading style.

## Body Text

Classify a non-empty paragraph as body text when it is outside tables and not a protected structure, caption, code/protocol block, formula, or heading. Apply `Normal` style and body paragraph formatting. Do not modify paragraph text, punctuation, inline links, references, or numbering properties.

## Figure Captions

Recognize as figure captions when text begins with:

- `图` followed by Chinese, Arabic, or dotted numbering, such as `图1`, `图 1-1`, `图2.3`.
- `Figure` or `Fig.` followed by numbering.

Apply 黑体, 五号, centered. Do not change caption numbering or cross-reference anchors.

## Table Captions

Recognize as table captions when text begins with:

- `表` followed by Chinese, Arabic, or dotted numbering, such as `表1`, `表 1-1`, `表2.3`.
- `Table` followed by numbering.

Apply 黑体, 五号, centered. Do not move the caption above/below the table.

## Tables

Treat `w:tbl` content as table content. Use the first row as the header unless the document has a clear repeated-header row marker. Format table text only; do not alter cell text, row order, column count, merges, widths, borders, shading, formulas, or embedded objects.

Header cells:

- 宋体 for Chinese, Times New Roman for Latin/numbers
- 五号
- bold
- horizontal center
- vertical center

Body cells:

- 宋体 for Chinese, Times New Roman for Latin/numbers
- 五号
- regular

## Code Blocks

Recognize as code when one or more signals are present:

- Existing style name contains `Code`, `代码`, `Source`, `Preformatted`, or `HTML Preformatted`.
- Existing run font is `Consolas`, `Courier New`, `Courier`, `Menlo`, or another monospace font.
- Paragraphs are indented or tab-prefixed and contain code syntax such as braces, semicolons, imports, function definitions, XML/JSON delimiters, SQL keywords, shell prompts, or assignment operators.

Apply Consolas if available, otherwise Courier New, 五号. Preserve all spacing and line breaks.

## Protocol Messages

Recognize protocol/report message blocks when text resembles:

- HTTP request/response lines such as `GET /... HTTP/1.1` or `HTTP/1.1 200 OK`.
- Header lines such as `Content-Type: ...`.
- Hex dumps or offset lines such as `0000  45 00 ...`.
- JSON/XML protocol payloads shown as message examples.
- Frames containing labels like `Request`, `Response`, `Header`, `Payload`, `报文`, `请求`, `响应`.

Apply the same formatting as code. Preserve exact bytes as visible text.

## Formulas

If the paragraph contains OMML math (`m:oMath` or `m:oMathPara`), preserve the formula object exactly and do not rewrite it. Keep formula numbering and vertical spacing unchanged.

If the formula is ordinary paragraph text, recognize it by dense formula syntax such as `=`, `+`, `-`, `×`, `÷`, `∑`, `∫`, Greek letters, superscript/subscript-like notation, or equation numbering at the line end. Apply Consolas/Courier New, 五号, without changing text.

## Ambiguity Handling

When classification is uncertain:

- Prefer existing Word style over heuristic text matching.
- Prefer body text over inventing a heading.
- Prefer not formatting a protected paragraph over damaging fields or images.
- Report ambiguous cases to the user instead of silently changing document structure.
