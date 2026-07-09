# word-format v0.1.0

Initial open-source release of the `word-format` Codex Skill.

## Included

- Formatting-only Codex Skill for Microsoft Word `.docx` files.
- OOXML script that edits `word/styles.xml` and `word/document.xml` only.
- Text-token validation to refuse output if visible document text changes.
- Recognition rules for headings, body text, figure/table captions, tables, code blocks, protocol messages, and formula text.
- Conservative mode for fragile or reviewed documents.

## Install

Extract the release zip and copy `word-format/` into your Codex skills directory.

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
