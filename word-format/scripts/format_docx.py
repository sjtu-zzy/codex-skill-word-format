#!/usr/bin/env python3
"""Format .docx documents without changing text content.

This script edits only word/styles.xml and word/document.xml in a .docx
package. It preserves package entries and verifies that document text tokens
are unchanged after formatting.
"""

from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
import tempfile
import zipfile
from collections import Counter
from pathlib import Path
from xml.etree import ElementTree as ET


NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "v": "urn:schemas-microsoft-com:vml",
}

for prefix, uri in NS.items():
    ET.register_namespace(prefix, uri)


def qn(name: str) -> str:
    prefix, local = name.split(":", 1)
    return f"{{{NS[prefix]}}}{local}"


def wval(element: ET.Element | None, attr: str = "w:val", default: str = "") -> str:
    if element is None:
        return default
    return element.get(qn(attr), default)


def get_or_add(parent: ET.Element, tag: str, index: int | None = None) -> ET.Element:
    child = parent.find(qn(tag))
    if child is not None:
        return child
    child = ET.Element(qn(tag))
    if index is None:
        parent.append(child)
    else:
        parent.insert(index, child)
    return child


def get_or_add_ppr(p: ET.Element) -> ET.Element:
    ppr = p.find(qn("w:pPr"))
    if ppr is not None:
        return ppr
    ppr = ET.Element(qn("w:pPr"))
    p.insert(0, ppr)
    return ppr


def get_or_add_rpr(container: ET.Element) -> ET.Element:
    rpr = container.find(qn("w:rPr"))
    if rpr is not None:
        return rpr
    rpr = ET.Element(qn("w:rPr"))
    container.insert(0, rpr)
    return rpr


def set_on_off(rpr: ET.Element, tag: str, enabled: bool) -> None:
    el = get_or_add(rpr, tag)
    if enabled:
        el.attrib.pop(qn("w:val"), None)
    else:
        el.set(qn("w:val"), "0")


def set_fonts(rpr: ET.Element, east_asia: str, latin: str) -> None:
    fonts = get_or_add(rpr, "w:rFonts")
    fonts.set(qn("w:eastAsia"), east_asia)
    fonts.set(qn("w:ascii"), latin)
    fonts.set(qn("w:hAnsi"), latin)
    fonts.set(qn("w:cs"), latin)


def set_size(rpr: ET.Element, half_points: int) -> None:
    sz = get_or_add(rpr, "w:sz")
    sz.set(qn("w:val"), str(half_points))
    sz_cs = get_or_add(rpr, "w:szCs")
    sz_cs.set(qn("w:val"), str(half_points))


def set_paragraph_format(
    p: ET.Element,
    *,
    before: int | None = None,
    after: int | None = None,
    line: int | None = None,
    align: str | None = None,
    first_line_chars: int | None = None,
) -> None:
    ppr = get_or_add_ppr(p)
    if before is not None or after is not None or line is not None:
        spacing = get_or_add(ppr, "w:spacing")
        if before is not None:
            spacing.set(qn("w:before"), str(before))
        if after is not None:
            spacing.set(qn("w:after"), str(after))
        if line is not None:
            spacing.set(qn("w:line"), str(line))
            spacing.set(qn("w:lineRule"), "auto")
    if align is not None:
        jc = get_or_add(ppr, "w:jc")
        jc.set(qn("w:val"), align)
    if first_line_chars is not None:
        ind = get_or_add(ppr, "w:ind")
        ind.set(qn("w:firstLineChars"), str(first_line_chars))


def set_paragraph_style(p: ET.Element, style_id: str) -> None:
    ppr = get_or_add_ppr(p)
    pstyle = ppr.find(qn("w:pStyle"))
    if pstyle is None:
        pstyle = ET.Element(qn("w:pStyle"))
        ppr.insert(0, pstyle)
    pstyle.set(qn("w:val"), style_id)


def text_of(p: ET.Element) -> str:
    parts: list[str] = []
    text_tag = qn("w:t")
    tab_tag = qn("w:tab")
    br_tag = qn("w:br")
    for node in p.iter():
        if node.tag == text_tag:
            parts.append(node.text or "")
        elif node.tag == tab_tag:
            parts.append("\t")
        elif node.tag == br_tag:
            parts.append("\n")
    return "".join(parts)


def text_signature(root: ET.Element) -> list[tuple[str, str]]:
    tokens: list[tuple[str, str]] = []
    for tag in ("w:t", "w:instrText", "w:delText"):
        for node in root.iter(qn(tag)):
            tokens.append((tag, node.text or ""))
    return tokens


def has_any(p: ET.Element, tags: tuple[str, ...]) -> bool:
    return any(p.find(f".//{qn(tag)}") is not None for tag in tags)


def paragraph_style_id(p: ET.Element) -> str:
    return wval(p.find(f"{qn('w:pPr')}/{qn('w:pStyle')}"))


def outline_level(p: ET.Element) -> int | None:
    val = wval(p.find(f"{qn('w:pPr')}/{qn('w:outlineLvl')}"), default="")
    if val.isdigit():
        return int(val)
    return None


def build_style_maps(styles_root: ET.Element | None) -> tuple[dict[str, str], dict[str, str]]:
    by_id: dict[str, str] = {}
    by_name: dict[str, str] = {}
    if styles_root is None:
        return by_id, by_name
    for style in styles_root.findall(qn("w:style")):
        style_id = style.get(qn("w:styleId"), "")
        name = wval(style.find(qn("w:name"))).strip()
        if style_id:
            by_id[style_id.lower()] = style_id
        if name:
            by_name[name.lower()] = style_id
    return by_id, by_name


def find_style_id(
    styles_root: ET.Element,
    candidates: list[str],
    fallback_id: str,
    style_name: str,
    style_type: str = "paragraph",
) -> str:
    by_id, by_name = build_style_maps(styles_root)
    for candidate in candidates:
        if candidate.lower() in by_id:
            return by_id[candidate.lower()]
        if candidate.lower() in by_name:
            return by_name[candidate.lower()]
    new_style = ET.Element(qn("w:style"))
    new_style.set(qn("w:type"), style_type)
    new_style.set(qn("w:styleId"), fallback_id)
    name = ET.SubElement(new_style, qn("w:name"))
    name.set(qn("w:val"), style_name)
    styles_root.append(new_style)
    return fallback_id


def update_style(
    styles_root: ET.Element,
    style_id: str,
    *,
    east_asia: str,
    latin: str,
    size: int,
    bold: bool,
    before: int,
    after: int,
    line: int,
    align: str | None = None,
    first_line_chars: int | None = None,
) -> None:
    style = None
    for candidate in styles_root.findall(qn("w:style")):
        if candidate.get(qn("w:styleId")) == style_id:
            style = candidate
            break
    if style is None:
        return
    ppr = get_or_add(style, "w:pPr")
    spacing = get_or_add(ppr, "w:spacing")
    spacing.set(qn("w:before"), str(before))
    spacing.set(qn("w:after"), str(after))
    spacing.set(qn("w:line"), str(line))
    spacing.set(qn("w:lineRule"), "auto")
    if align is not None:
        jc = get_or_add(ppr, "w:jc")
        jc.set(qn("w:val"), align)
    if first_line_chars is not None:
        ind = get_or_add(ppr, "w:ind")
        ind.set(qn("w:firstLineChars"), str(first_line_chars))
    rpr = get_or_add(style, "w:rPr")
    set_fonts(rpr, east_asia, latin)
    set_size(rpr, size)
    set_on_off(rpr, "w:b", bold)
    set_on_off(rpr, "w:i", False)


def set_run_format(p: ET.Element, *, east_asia: str, latin: str, size: int, bold: bool | None) -> None:
    if has_any(p, ("m:oMath", "m:oMathPara")):
        return
    for run in p.iter(qn("w:r")):
        rpr = get_or_add_rpr(run)
        set_fonts(rpr, east_asia, latin)
        set_size(rpr, size)
        if bold is not None:
            set_on_off(rpr, "w:b", bold)
            if not bold:
                set_on_off(rpr, "w:i", False)


def set_cell_vertical_center(tc: ET.Element) -> None:
    tcpr = get_or_add(tc, "w:tcPr", 0)
    valign = get_or_add(tcpr, "w:vAlign")
    valign.set(qn("w:val"), "center")


CHINESE_NUM = "一二三四五六七八九十百千万"
HEADING1_RE = re.compile(
    rf"^\s*(第[{CHINESE_NUM}0-9]+[章节篇]|[{CHINESE_NUM}]+[、.．]|[0-9]+[、.．]\s*[^\d])"
)
HEADING2_RE = re.compile(
    rf"^\s*((\d+[.．]){{1}}\d+[.．]?\s+\S|[（(][{CHINESE_NUM}]+[）)]\s*\S)"
)
HEADING3_RE = re.compile(r"^\s*((\d+[.．]){2}\d+[.．]?\s+\S|[（(]\d+[）)]\s*\S)")
FIGURE_RE = re.compile(rf"^\s*(图\s*[\d{CHINESE_NUM}]+|Fig\.?\s*\d+|Figure\s+\d+)", re.I)
TABLE_RE = re.compile(rf"^\s*(表\s*[\d{CHINESE_NUM}]+|Table\s+\d+)", re.I)
CODE_RE = re.compile(
    r"^\s*(import |from |def |class |for |while |if |else:|return |SELECT |UPDATE |INSERT |DELETE |<\w+|[{[\]}];?|[$>#]\s+)",
    re.I,
)
PROTOCOL_RE = re.compile(
    r"^\s*((GET|POST|PUT|DELETE|PATCH|HEAD)\s+\S+\s+HTTP/|HTTP/\d|[A-Za-z-]+:\s+\S|"
    r"[0-9A-Fa-f]{4}\s+([0-9A-Fa-f]{2}\s+){4,}|(Request|Response|Header|Payload|报文|请求|响应)\b)"
)
FORMULA_TEXT_RE = re.compile(r"[=+\-*/×÷∑∫√≤≥≈≠α-ωΑ-Ω].*(\(\s*\d+[\-.]?\d*\s*\))?$")


def classify_paragraph(
    p: ET.Element,
    *,
    style_names: dict[str, str],
    in_table: bool = False,
) -> str:
    text = text_of(p)
    stripped = text.strip()
    style_id = paragraph_style_id(p)
    style_name = style_names.get(style_id, "").lower()
    style_key = f"{style_id} {style_name}".lower()

    if not stripped:
        return "empty"
    if "toc" in style_key or "目录" in style_key or any("TOC" in (node.text or "") for node in p.iter(qn("w:instrText"))):
        return "toc"
    if has_any(p, ("w:drawing", "w:pict", "v:shape", "v:imagedata")):
        return "drawing"
    if has_any(p, ("m:oMath", "m:oMathPara")):
        return "omml_formula"
    if in_table:
        return "table_paragraph"
    if FIGURE_RE.match(stripped):
        return "figure_caption"
    if TABLE_RE.match(stripped):
        return "table_caption"
    if any(key in style_key for key in ("code", "代码", "source", "preformatted")):
        return "code"
    if CODE_RE.search(text) or (text.startswith(("    ", "\t")) and any(ch in text for ch in "{}[]();=<>")):
        return "code"
    if PROTOCOL_RE.search(text):
        return "protocol"
    if FORMULA_TEXT_RE.search(stripped) and len(stripped) <= 160:
        return "text_formula"
    if "heading 1" in style_key or "标题 1" in style_key or style_id.lower() in {"heading1", "1"} or outline_level(p) == 0:
        return "heading1"
    if "heading 2" in style_key or "标题 2" in style_key or style_id.lower() in {"heading2", "2"} or outline_level(p) == 1:
        return "heading2"
    if "heading 3" in style_key or "标题 3" in style_key or style_id.lower() in {"heading3", "3"} or outline_level(p) == 2:
        return "heading3"
    if HEADING3_RE.match(stripped):
        return "heading3"
    if HEADING2_RE.match(stripped):
        return "heading2"
    if HEADING1_RE.match(stripped):
        return "heading1"
    return "body"


def style_name_map(styles_root: ET.Element | None) -> dict[str, str]:
    result: dict[str, str] = {}
    if styles_root is None:
        return result
    for style in styles_root.findall(qn("w:style")):
        sid = style.get(qn("w:styleId"), "")
        if sid:
            result[sid] = wval(style.find(qn("w:name")))
    return result


def table_paragraphs(document_root: ET.Element) -> set[int]:
    ids: set[int] = set()
    for tbl in document_root.iter(qn("w:tbl")):
        for p in tbl.iter(qn("w:p")):
            ids.add(id(p))
    return ids


def format_tables(document_root: ET.Element, *, counts: Counter) -> None:
    for tbl in document_root.iter(qn("w:tbl")):
        rows = list(tbl.findall(qn("w:tr")))
        for row_index, row in enumerate(rows):
            header = row_index == 0
            for tc in row.findall(qn("w:tc")):
                if header:
                    set_cell_vertical_center(tc)
                for p in tc.iter(qn("w:p")):
                    counts["table_header" if header else "table_body"] += 1
                    if header:
                        set_paragraph_format(p, align="center")
                        set_run_format(p, east_asia="宋体", latin="Times New Roman", size=21, bold=True)
                    else:
                        set_run_format(p, east_asia="宋体", latin="Times New Roman", size=21, bold=False)


def format_document(
    document_root: ET.Element,
    styles_root: ET.Element,
    *,
    conservative: bool = False,
    mono_font: str = "Consolas",
) -> Counter:
    normal_id = find_style_id(styles_root, ["Normal", "正文"], "Normal", "Normal")
    h1_id = find_style_id(styles_root, ["Heading1", "Heading 1", "标题 1", "标题1", "1"], "Heading1", "heading 1")
    h2_id = find_style_id(styles_root, ["Heading2", "Heading 2", "标题 2", "标题2", "2"], "Heading2", "heading 2")
    h3_id = find_style_id(styles_root, ["Heading3", "Heading 3", "标题 3", "标题3", "3"], "Heading3", "heading 3")

    update_style(styles_root, h1_id, east_asia="黑体", latin="Times New Roman", size=32, bold=True, before=240, after=120, line=360)
    update_style(styles_root, h2_id, east_asia="黑体", latin="Times New Roman", size=28, bold=True, before=120, after=120, line=360)
    update_style(styles_root, h3_id, east_asia="黑体", latin="Times New Roman", size=24, bold=True, before=120, after=0, line=300)
    update_style(styles_root, normal_id, east_asia="宋体", latin="Times New Roman", size=24, bold=False, before=0, after=0, line=300, align="both", first_line_chars=200)

    counts: Counter = Counter()
    style_names = style_name_map(styles_root)
    in_table_ids = table_paragraphs(document_root)
    format_tables(document_root, counts=counts)

    for p in document_root.iter(qn("w:p")):
        if id(p) in in_table_ids:
            continue
        kind = classify_paragraph(p, style_names=style_names, in_table=False)
        counts[kind] += 1

        if kind in {"empty", "toc", "drawing", "omml_formula"}:
            continue
        if kind == "heading1":
            set_paragraph_style(p, h1_id)
            set_paragraph_format(p, before=240, after=120, line=360)
            if not conservative:
                set_run_format(p, east_asia="黑体", latin="Times New Roman", size=32, bold=True)
        elif kind == "heading2":
            set_paragraph_style(p, h2_id)
            set_paragraph_format(p, before=120, after=120, line=360)
            if not conservative:
                set_run_format(p, east_asia="黑体", latin="Times New Roman", size=28, bold=True)
        elif kind == "heading3":
            set_paragraph_style(p, h3_id)
            set_paragraph_format(p, before=120, after=0, line=300)
            if not conservative:
                set_run_format(p, east_asia="黑体", latin="Times New Roman", size=24, bold=True)
        elif kind == "body":
            set_paragraph_style(p, normal_id)
            set_paragraph_format(p, before=0, after=0, line=300, align="both", first_line_chars=200)
            if not conservative:
                set_run_format(p, east_asia="宋体", latin="Times New Roman", size=24, bold=False)
        elif kind in {"figure_caption", "table_caption"}:
            set_paragraph_format(p, align="center")
            set_run_format(p, east_asia="黑体", latin="Times New Roman", size=21, bold=True)
        elif kind in {"code", "protocol", "text_formula"}:
            set_paragraph_format(p, before=0, after=0, line=300)
            set_run_format(p, east_asia=mono_font, latin=mono_font, size=21, bold=False)

    return counts


def read_xml_from_docx(docx_path: Path, member: str) -> ET.Element:
    with zipfile.ZipFile(docx_path, "r") as zin:
        return ET.fromstring(zin.read(member))


def write_formatted_docx(input_path: Path, output_path: Path, document_root: ET.Element, styles_root: ET.Element) -> None:
    modified = {
        "word/document.xml": ET.tostring(document_root, encoding="utf-8", xml_declaration=True),
        "word/styles.xml": ET.tostring(styles_root, encoding="utf-8", xml_declaration=True),
    }
    with zipfile.ZipFile(input_path, "r") as zin, zipfile.ZipFile(output_path, "w") as zout:
        for info in zin.infolist():
            data = modified.get(info.filename)
            if data is None:
                data = zin.read(info.filename)
            zout.writestr(info, data)


def default_output_path(input_path: Path) -> Path:
    return input_path.with_name(f"{input_path.stem}_formatted{input_path.suffix}")


def parse_args(argv: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Normalize .docx formatting without changing document text.")
    parser.add_argument("input", type=Path, help="Input .docx file")
    parser.add_argument("-o", "--output", type=Path, help="Output .docx file")
    parser.add_argument("--in-place", action="store_true", help="Replace input after successful validation")
    parser.add_argument("--dry-run", action="store_true", help="Classify and report without writing output")
    parser.add_argument("--conservative", action="store_true", help="Avoid broad run-level formatting outside tables/captions/code/formula text")
    parser.add_argument("--mono-font", default="Consolas", help="Monospace font for code/protocol/plain-text formulas")
    parser.add_argument("--json", action="store_true", help="Print machine-readable JSON report")
    return parser.parse_args(argv)


def main(argv: list[str]) -> int:
    args = parse_args(argv)
    input_path = args.input
    if input_path.suffix.lower() != ".docx":
        print("ERROR: input must be a .docx file", file=sys.stderr)
        return 2
    if not input_path.exists():
        print(f"ERROR: input not found: {input_path}", file=sys.stderr)
        return 2
    if args.in_place and args.output:
        print("ERROR: use either --in-place or --output, not both", file=sys.stderr)
        return 2

    try:
        document_root = read_xml_from_docx(input_path, "word/document.xml")
        styles_root = read_xml_from_docx(input_path, "word/styles.xml")
    except KeyError as exc:
        print(f"ERROR: missing required OOXML member: {exc}", file=sys.stderr)
        return 2

    before_sig = text_signature(document_root)
    counts = format_document(document_root, styles_root, conservative=args.conservative, mono_font=args.mono_font)
    after_sig = text_signature(document_root)
    if before_sig != after_sig:
        print("ERROR: text-token validation failed; refusing to write output", file=sys.stderr)
        return 1

    report = {
        "input": str(input_path),
        "output": None,
        "dry_run": bool(args.dry_run),
        "conservative": bool(args.conservative),
        "counts": dict(sorted(counts.items())),
        "text_tokens_unchanged": True,
    }

    if not args.dry_run:
        if args.in_place:
            with tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as tmp:
                tmp_path = Path(tmp.name)
            try:
                write_formatted_docx(input_path, tmp_path, document_root, styles_root)
                shutil.move(str(tmp_path), str(input_path))
                output_path = input_path
            finally:
                if tmp_path.exists():
                    tmp_path.unlink(missing_ok=True)
        else:
            output_path = args.output or default_output_path(input_path)
            write_formatted_docx(input_path, output_path, document_root, styles_root)
        report["output"] = str(output_path)

    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        print("word-format report")
        for key, value in report.items():
            if key == "counts":
                print("counts:")
                for name, count in value.items():
                    print(f"  {name}: {count}")
            else:
                print(f"{key}: {value}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
