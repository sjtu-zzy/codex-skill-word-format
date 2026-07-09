# codex-skill-word-format

`word-format` is a Codex Skill for normalizing Microsoft Word `.docx` document formatting without changing document content.

It is designed for Chinese academic and technical documents that need consistent typography for headings, body text, captions, tables, code blocks, protocol messages, and formula text.

## Safety Boundary

This is a formatting-only skill.

It must not rewrite, polish, translate, summarize, add, delete, reorder, renumber, regenerate, or fix document content. Suspected content errors should be preserved and reported separately.

The skill is intended to preserve:

- visible text and punctuation
- numbering and Word numbering properties
- formulas and formula numbering
- images and image sizes
- table content and table structure
- hyperlinks, bookmarks, comments, references, and relationship IDs
- table of contents content unless explicitly requested

## Formatting Rules

- Heading 1: 黑体, 三号, bold, 12 pt before, 6 pt after, 1.5 line spacing
- Heading 2: 黑体, 四号, bold, 6 pt before, 6 pt after, 1.5 line spacing
- Heading 3: 黑体, 小四, bold, 6 pt before, 0 pt after, 1.25 line spacing
- Body: 宋体 for Chinese, Times New Roman for Latin/numbers, 小四, justified, first-line indent 2 characters
- Figure/table captions: 黑体, 五号, centered
- Table header: 宋体/Times New Roman, 五号, bold, centered
- Table body: 宋体/Times New Roman, 五号, regular
- Code/protocol/plain-text formulas: Consolas or Courier New, 五号

## Repository Contents

```text
word-format/
  SKILL.md
  agents/openai.yaml
  references/recognition-rules.md
  scripts/format_docx.py
```

## Install

Copy the `word-format` folder into your Codex skills directory.

macOS/Linux:

```bash
mkdir -p ~/.codex/skills
cp -R word-format ~/.codex/skills/word-format
```

Windows PowerShell:

```powershell
New-Item -ItemType Directory -Force "$env:USERPROFILE\.codex\skills" | Out-Null
Copy-Item -Recurse -Force .\word-format "$env:USERPROFILE\.codex\skills\word-format"
```

Then invoke it in Codex:

```text
Use $word-format to format this .docx without changing content.
```

## Script Usage

The bundled script uses OOXML-level edits and validates that text tokens are unchanged. It uses only the Python standard library.

Preview classification:

```bash
python word-format/scripts/format_docx.py input.docx --dry-run --json
```

Create formatted output:

```bash
python word-format/scripts/format_docx.py input.docx -o input_formatted.docx
```

Use conservative mode for fragile reviewed documents:

```bash
python word-format/scripts/format_docx.py input.docx -o input_formatted.docx --conservative
```

Use `python3` instead of `python` if your system requires it.

## Release Package

The release zip should contain the repository files at the root:

```text
README.md
LICENSE
GITHUB_UPLOAD_STEPS.md
RELEASE_NOTES.md
word-format/
```

Users can install from a release by extracting the zip and copying `word-format/` into their Codex skills directory.
