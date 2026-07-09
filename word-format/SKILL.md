---
name: word-format
description: Normalize Microsoft Word .docx formatting only, without changing wording, punctuation, numbering, formulas, images, table content, hyperlinks, comments, page numbers, references, or document structure. Use when Codex is asked to standardize Word document layout, typography, headings, body text, captions, tables, code blocks, protocol messages, or formula text while preserving all content.
---

# Word Format

## Core Rule

Treat this as a formatting-only skill. Never revise, polish, translate, summarize, delete, add, reorder, renumber, regenerate, or "fix" document content. If text, numbering, formulas, links, references, captions, comments, or tables appear incorrect, keep them unchanged and report the issue separately.

Only change formatting properties such as paragraph style, font family, font size, bold, spacing, indentation, line spacing, alignment, table cell vertical alignment, and table text formatting.

## Required Workflow

1. Work only on `.docx` files. If the input is `.doc`, ask the user to convert it to `.docx` first unless they explicitly permit conversion.
2. Create a copy of the document before editing. Never overwrite the only original unless the user explicitly asks for in-place formatting.
3. Inspect structure before formatting:
   - identify existing Word styles, headings, captions, tables, code blocks, protocol messages, ordinary-text formulas, OMML formulas, TOC paragraphs, hyperlinks, comments, and tracked revisions when possible.
   - read `references/recognition-rules.md` when classification is ambiguous or the document contains mixed Chinese/English technical content.
4. Prefer updating Word built-in styles first: `Heading 1`, `Heading 2`, `Heading 3`, and `Normal`.
5. Apply paragraph styles to recognized headings and body paragraphs without deleting existing numbering, bookmarks, hyperlinks, comments, fields, images, formulas, page breaks, section breaks, or relationship IDs.
6. Apply direct formatting only where styles are insufficient: captions, table cells, code/protocol paragraphs, and ordinary-text formulas.
7. Do not regenerate the table of contents. You may format existing TOC paragraphs only if the user explicitly asks. Otherwise skip TOC content.
8. After saving, verify that the document text stream is unchanged. If a tool reports content changes, discard that output and use a more conservative method.
9. Render or open-check the result when possible, especially for documents with complex tables, equations, images, or tracked changes.

## Formatting Specification

Use these Word sizes:

- 三号: 16 pt
- 四号: 14 pt
- 小四: 12 pt
- 五号: 10.5 pt

Apply:

| Element | Formatting |
| --- | --- |
| 一级标题 | 黑体, 三号, bold, 12 pt before, 6 pt after, 1.5 line spacing |
| 二级标题 | 黑体, 四号, bold, 6 pt before, 6 pt after, 1.5 line spacing |
| 三级标题 | 黑体, 小四, bold, 6 pt before, 0 pt after, 1.25 line spacing |
| 正文 | Chinese 宋体, Latin/number Times New Roman, 小四, regular, 0 pt before/after, 1.25 line spacing, justified, first-line indent 2 characters |
| 图题 | 黑体, 五号, centered |
| 表题 | 黑体, 五号, centered |
| 表头 | Chinese 宋体, Latin/number Times New Roman, 五号, bold, horizontal center, vertical center |
| 表格内容 | Chinese 宋体, Latin/number Times New Roman, 五号, regular |
| 代码 | Consolas preferred, otherwise Courier New, 五号 |
| 协议报文 | Consolas preferred, otherwise Courier New, 五号 |
| OMML 公式对象 | Keep the original formula object formatting, numbering, and spacing |
| 普通文本公式 | Consolas preferred, otherwise Courier New, 五号 |

Do not insert/remove page breaks, section breaks, page fields, TOC fields, figure objects, or drawing size properties. Formatting can cause Word to reflow pages; the rule is to avoid direct pagination edits.

## Scripted Formatting

Use `scripts/format_docx.py` for deterministic OOXML formatting. It edits only `word/styles.xml` and `word/document.xml`, preserves other package parts, and checks that text tokens in `document.xml` are unchanged.

Basic usage from the skill directory:

```bash
python scripts/format_docx.py input.docx -o output.docx
```

Preview recognition and counts without writing:

```bash
python scripts/format_docx.py input.docx --dry-run --json
```

Use a conservative pass when the document has heavy tracked changes, unusual field codes, or fragile layout:

```bash
python scripts/format_docx.py input.docx -o output.docx --conservative
```

Use `python3` instead of `python` on systems where that is the Python 3 executable. The script uses only the Python standard library.

The default pass standardizes recognized paragraph and run formatting. `--conservative` updates built-in styles and paragraph properties but avoids broad run-level formatting outside captions, tables, code, protocol text, and ordinary-text formulas.

## Recognition Strategy

Use existing Word styles as the highest-confidence signal. Use text patterns only when styles are missing or inconsistent. Read `references/recognition-rules.md` for detailed rules.

Priority order:

1. Skip protected structures: TOC paragraphs, paragraphs containing drawing/picture objects, OMML equations, field instruction text, and empty spacer paragraphs unless the user explicitly asks to format them.
2. Recognize table content by XML table position; treat the first row as the table header unless a repeated header row is explicitly marked differently.
3. Recognize captions by text prefix: Chinese `图`/`表` plus numbering, or English `Figure`/`Table` plus numbering.
4. Recognize code/protocol blocks by existing style names, monospace fonts, indentation patterns, and protocol/message syntax.
5. Recognize formulas as OMML objects or ordinary text dominated by formula symbols.
6. Recognize headings by existing heading styles, outline levels, or stable numbering patterns.
7. Treat remaining non-empty paragraphs outside tables as body text.

## Safety Requirements

- Keep all visible text unchanged, including whitespace inside runs.
- Keep all numbering text and `w:numPr` numbering properties unchanged.
- Keep hyperlinks, bookmarks, comments, tracked revisions, references, and relationship IDs intact.
- Keep images in their original location and size; skip paragraphs containing drawings when applying body indentation or heading styles.
- Keep OMML formula objects unchanged.
- Keep TOC content unchanged unless explicitly requested.
- If validation shows any text-token change, stop and report the failure instead of delivering the formatted file.

## Best Practices

- Run `--dry-run` first for unfamiliar documents and review the classification counts.
- Keep the original and formatted files side by side.
- For documents with heavy manual formatting, use the default pass, then visually inspect headings, captions, tables, and code.
- For documents with legal, thesis, contract, or reviewed content, prefer `--conservative` first.
- If automatic heading detection is uncertain, do not invent a new outline. Preserve existing heading styles and report ambiguous paragraphs.
