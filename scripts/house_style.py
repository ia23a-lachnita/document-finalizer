#!/usr/bin/env python3
"""Apply the house style to a .docx without touching its content.

Targets the deterministic, non-editorial parts of the finalization checklist:
native Word defaults, de-CH language, a three-zone header, native page-number
fields in the footer, page breaks before Heading 1, and an optional Title rule.

The input file is never modified. Pass --output to write a new file.
"""

from __future__ import annotations

import argparse
import re
import shutil
import tempfile
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

HEADER_TEMPLATE = """<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:p><w:pPr><w:pStyle w:val="Header"/><w:tabs><w:tab w:val="center" w:pos="4507"/><w:tab w:val="right" w:pos="9014"/></w:tabs></w:pPr>
<w:r><w:rPr><w:color w:val="595959"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t>{left}</w:t></w:r>
<w:r><w:tab/></w:r>
<w:r><w:rPr><w:color w:val="595959"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t>{center}</w:t></w:r>
<w:r><w:tab/></w:r>
<w:r><w:rPr><w:color w:val="595959"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t>{right}</w:t></w:r>
</w:p></w:hdr>"""

FOOTER_TEMPLATE = """<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:p><w:pPr><w:pStyle w:val="Footer"/><w:jc w:val="center"/></w:pPr>
<w:r><w:rPr><w:color w:val="595959"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t xml:space="preserve">Seite </w:t></w:r>
<w:fldSimple w:instr=" PAGE "><w:r><w:rPr><w:color w:val="595959"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t>1</w:t></w:r></w:fldSimple>
<w:r><w:rPr><w:color w:val="595959"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t xml:space="preserve"> von </w:t></w:r>
<w:fldSimple w:instr=" NUMPAGES "><w:r><w:rPr><w:color w:val="595959"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t>1</w:t></w:r></w:fldSimple>
</w:p></w:ftr>"""

TITLE_BORDER = (
    '<w:pBdr><w:bottom w:val="single" w:sz="8" w:space="4" '
    'w:color="0F4761" w:themeColor="accent1" w:themeShade="BF"/></w:pBdr>'
)


def default_part(parts: dict[str, bytes], kind: str) -> str | None:
    """Find the header/footer part used by the section's default reference."""
    document = parts["word/document.xml"].decode("utf-8")
    rels = parts["word/_rels/document.xml.rels"].decode("utf-8")
    reference = re.search(
        rf'<w:{kind}Reference\b[^>]*\bw:type="default"[^>]*\br:id="([^"]+)"',
        document,
    )
    if not reference:
        reference = re.search(rf'<w:{kind}Reference\b[^>]*\br:id="([^"]+)"', document)
    if not reference:
        return None
    rel_id = reference.group(1)
    for rel in re.findall(r"<Relationship\b[^>]*/>", rels):
        if re.search(rf'\bId="{re.escape(rel_id)}"', rel):
            target = re.search(r'\bTarget="([^"]+)"', rel)
            if not target:
                return None
            name = target.group(1).lstrip("/")
            if not name.startswith("word/"):
                name = "word/" + name
            return name if name in parts else None
    return None


def patch_doc_defaults(styles: str, language: str) -> str:
    match = re.search(r"<w:rPrDefault>.*?</w:rPrDefault>", styles, re.S)
    if not match:
        raise SystemExit("styles.xml has no rPrDefault")
    block = match.group(0)
    block = re.sub(
        r"<w:rFonts[^>]*/>",
        '<w:rFonts w:asciiTheme="minorHAnsi" w:eastAsiaTheme="minorHAnsi" '
        'w:hAnsiTheme="minorHAnsi" w:cstheme="minorBidi"/>',
        block,
        count=1,
    )
    if "<w:kern " not in block:
        block = block.replace("<w:sz ", '<w:kern w:val="2"/><w:sz ', 1)
    block = re.sub(r"(<w:lang\b[^>]*\bw:val=\")[^\"]*(\")", r"\1" + language + r"\2", block)
    styles = styles[: match.start()] + block + styles[match.end() :]

    ppr = re.search(r"<w:pPrDefault>.*?</w:pPrDefault>", styles, re.S)
    if not ppr:
        raise SystemExit("styles.xml has no pPrDefault")
    block = re.sub(
        r"<w:spacing[^>]*/>",
        '<w:spacing w:after="160" w:line="259" w:lineRule="auto"/>',
        ppr.group(0),
        count=1,
    )
    return styles[: ppr.start()] + block + styles[ppr.end() :]


def patch_title_border(styles: str) -> str:
    match = re.search(r'<w:style [^>]*w:styleId="Title".*?</w:style>', styles, re.S)
    if not match:
        raise SystemExit("styles.xml has no Title style")
    block = match.group(0)
    if "<w:pBdr>" in block:
        return styles
    if "<w:pPr><w:spacing" not in block:
        raise SystemExit("Title style has an unexpected pPr; cannot add the rule")
    block = block.replace("<w:pPr><w:spacing", "<w:pPr>" + TITLE_BORDER + "<w:spacing", 1)
    return styles[: match.start()] + block + styles[match.end() :]


def patch_styles(styles: str, language: str, title_border: bool) -> str:
    styles = patch_doc_defaults(styles, language)
    styles = re.sub(
        r'(<w:lang\b[^>]*\bw:val=")[^"]*(")',
        r"\1" + language + r"\2",
        styles,
    )
    if title_border:
        styles = patch_title_border(styles)
    return styles


def patch_settings(settings: str, language: str) -> str:
    return re.sub(
        r'(<w:themeFontLang\b[^>]*\bw:val=")[^"]*(")',
        r"\1" + language + r"\2",
        settings,
    )


def patch_document(document: str, language: str, heading_breaks: bool) -> str:
    if heading_breaks:
        seen = 0

        def repl(match: re.Match[str]) -> str:
            nonlocal seen
            para = match.group(0)
            if '<w:pStyle w:val="Heading1"/>' not in para:
                return para
            seen += 1
            if seen == 1 or "<w:pageBreakBefore" in para:
                return para
            if "<w:keepNext/>" in para:
                return para.replace("<w:keepNext/>", "<w:keepNext/><w:pageBreakBefore/>", 1)
            return para.replace(
                '<w:pStyle w:val="Heading1"/>',
                '<w:pStyle w:val="Heading1"/><w:pageBreakBefore/>',
                1,
            )

        document = re.sub(r"<w:p>.*?</w:p>", repl, document, flags=re.S)

    return re.sub(
        r'(<w:lang\b[^>]*\bw:val=")[^"]*(")',
        r"\1" + language + r"\2",
        document,
    )


def main() -> None:
    parser = argparse.ArgumentParser(description="Apply the document-finalizer house style.")
    parser.add_argument("file", type=Path)
    parser.add_argument("-o", "--output", type=Path)
    parser.add_argument("--language", default="de-CH")
    parser.add_argument("--header-left")
    parser.add_argument("--header-center")
    parser.add_argument("--header-right")
    parser.add_argument("--no-heading-page-breaks", action="store_true")
    parser.add_argument("--title-border", action="store_true")
    args = parser.parse_args()

    source = args.file.resolve()
    output = (args.output or args.file).resolve()
    if output == source:
        output = source.with_name(source.stem + ".styled" + source.suffix)

    with zipfile.ZipFile(source) as zin:
        parts = {name: zin.read(name) for name in zin.namelist()}

    for required in ("word/styles.xml", "word/settings.xml", "word/document.xml"):
        if required not in parts:
            raise SystemExit(f"{required} is missing")

    parts["word/styles.xml"] = patch_styles(
        parts["word/styles.xml"].decode("utf-8"),
        args.language,
        args.title_border,
    ).encode("utf-8")
    parts["word/settings.xml"] = patch_settings(
        parts["word/settings.xml"].decode("utf-8"), args.language
    ).encode("utf-8")
    parts["word/document.xml"] = patch_document(
        parts["word/document.xml"].decode("utf-8"),
        args.language,
        not args.no_heading_page_breaks,
    ).encode("utf-8")

    header_values = (args.header_left, args.header_center, args.header_right)
    if any(value is not None for value in header_values):
        if not all(value is not None for value in header_values):
            raise SystemExit("Pass all three of --header-left/--header-center/--header-right")
        header = default_part(parts, "header")
        if not header:
            raise SystemExit("no default header part found")
        parts[header] = HEADER_TEMPLATE.format(
            left=escape(args.header_left or ""),
            center=escape(args.header_center or ""),
            right=escape(args.header_right or ""),
        ).encode("utf-8")

    footer = default_part(parts, "footer")
    if footer:
        parts[footer] = FOOTER_TEMPLATE.encode("utf-8")

    output.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(
        delete=False, dir=output.parent, suffix=".docx"
    ) as tmp:
        tmp_path = Path(tmp.name)
    try:
        with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for name, data in parts.items():
                zout.writestr(name, data)
        shutil.move(tmp_path, output)
    finally:
        if tmp_path.exists():
            tmp_path.unlink()

    print(output)


if __name__ == "__main__":
    main()
