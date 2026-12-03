#!/usr/bin/env python3
"""Make a generated .docx indistinguishable from one built in plain Microsoft Word.

Takes the package written by `docx create --from final.md` and rebuilds the
parts that give a generator away:

* styles.xml, theme1.xml, fontTable.xml and settings.xml come from Word's own
  blank document (`empty_default_word_template.docx`), plus the few built-in
  styles Word adds on first use (Table Grid, Caption, TOC Heading, TOC 1-3,
  No Spacing). No custom style survives.
* numbering.xml is rewritten with Word's default bullet (Symbol/Courier New/
  Wingdings) and numbered-list (1. a. i.) definitions and indents.
* The first Heading 1 becomes Title (an italic line straight after it becomes
  Subtitle); remaining headings are promoted when the title was the only H1.
* Tables get the built-in Table Grid style, a bold repeating header row, and
  lose direct borders and shading.
* Direct run formatting (fonts, colours, sizes, highlight, shading) and custom
  character styles are removed; bold and italic are kept.
* Empty body paragraphs and typed heading numbers are removed.
* A footer with native PAGE / NUMPAGES fields ("Page X of Y", localised) and,
  for longer documents, a native TOC field are added.
* docProps are reset to empty, provenance-free core/app properties.

The input is never modified unless it is also the output.

Usage:
  python scripts/nativize_docx.py IN.docx -o OUT.docx [--language en-GB]
         [--page-size a4|letter] [--toc auto|on|off] [--font calibri|aptos]
         [--no-title] [--update-fields-on-open]
"""

from __future__ import annotations

import argparse
import datetime as dt
import html
import json
import os
import re
import sys
import tempfile
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
TEMPLATE = ROOT / "empty_default_word_template.docx"

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
FOOTER_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer"
FOOTER_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"

# ---------------------------------------------------------------------------
# Built-in styles Word adds to styles.xml the first time they are used.
# ---------------------------------------------------------------------------
EXTRA_STYLES = {
    "TableGrid": (
        '<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/>'
        '<w:basedOn w:val="TableNormal"/><w:uiPriority w:val="39"/><w:rsid w:val="00000000"/>'
        '<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
        "<w:tblPr><w:tblBorders>"
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
        "</w:tblBorders></w:tblPr></w:style>"
    ),
    "Caption": (
        '<w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/>'
        '<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="35"/>'
        "<w:unhideWhenUsed/><w:qFormat/>"
        '<w:pPr><w:spacing w:after="200" w:line="240" w:lineRule="auto"/></w:pPr>'
        '<w:rPr><w:i/><w:iCs/><w:color w:val="0E2841" w:themeColor="text2"/>'
        '<w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style>'
    ),
    "TOCHeading": (
        '<w:style w:type="paragraph" w:styleId="TOCHeading"><w:name w:val="TOC Heading"/>'
        '<w:basedOn w:val="Heading1"/><w:next w:val="Normal"/><w:uiPriority w:val="39"/>'
        "<w:unhideWhenUsed/><w:qFormat/>"
        '<w:pPr><w:spacing w:before="240" w:after="0" w:line="259" w:lineRule="auto"/>'
        '<w:outlineLvl w:val="9"/></w:pPr>'
        '<w:rPr><w:kern w:val="0"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>'
    ),
    "TOC1": (
        '<w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/>'
        '<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:autoRedefine/>'
        '<w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="100"/></w:pPr></w:style>'
    ),
    "TOC2": (
        '<w:style w:type="paragraph" w:styleId="TOC2"><w:name w:val="toc 2"/>'
        '<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:autoRedefine/>'
        '<w:uiPriority w:val="39"/><w:unhideWhenUsed/>'
        '<w:pPr><w:spacing w:after="100"/><w:ind w:left="220"/></w:pPr></w:style>'
    ),
    "TOC3": (
        '<w:style w:type="paragraph" w:styleId="TOC3"><w:name w:val="toc 3"/>'
        '<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:autoRedefine/>'
        '<w:uiPriority w:val="39"/><w:unhideWhenUsed/>'
        '<w:pPr><w:spacing w:after="100"/><w:ind w:left="440"/></w:pPr></w:style>'
    ),
    "NoSpacing": (
        '<w:style w:type="paragraph" w:styleId="NoSpacing"><w:name w:val="No Spacing"/>'
        '<w:uiPriority w:val="1"/><w:qFormat/>'
        '<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:style>'
    ),
    "FootnoteText": (
        '<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/>'
        '<w:basedOn w:val="Normal"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/>'
        '<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
        '<w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>'
    ),
    "FootnoteReference": (
        '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/>'
        '<w:basedOn w:val="DefaultParagraphFont"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/>'
        '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>'
    ),
    "EndnoteText": (
        '<w:style w:type="paragraph" w:styleId="EndnoteText"><w:name w:val="endnote text"/>'
        '<w:basedOn w:val="Normal"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/>'
        '<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
        '<w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>'
    ),
    "EndnoteReference": (
        '<w:style w:type="character" w:styleId="EndnoteReference"><w:name w:val="endnote reference"/>'
        '<w:basedOn w:val="DefaultParagraphFont"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/>'
        '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>'
    ),
}

BUILTIN_PARAGRAPH_STYLES = frozenset(
    {
        "Normal",
        "Title",
        "Subtitle",
        "Heading1",
        "Heading2",
        "Heading3",
        "Heading4",
        "Heading5",
        "Heading6",
        "Heading7",
        "Heading8",
        "Heading9",
        "ListParagraph",
        "Quote",
        "IntenseQuote",
        "Caption",
        "NoSpacing",
        "Header",
        "Footer",
        "TOCHeading",
        "TOC1",
        "TOC2",
        "TOC3",
        "FootnoteText",
        "EndnoteText",
    }
)

MAX_IMAGE_WIDTH_EMU = {
    "a4": 5734050,  # 210mm - 2*25mm = 160mm -> ~15.93cm safe printable width
    "letter": 5943600,  # 8.5in - 2*1in = 6.5in
}

THEME_FONTS = {
    # Office 2013-2022 theme (Calibri) and the current Office theme (Aptos).
    "calibri": (
        '<a:latin typeface="Calibri Light" panose="020F0302020204030204"/>',
        '<a:latin typeface="Calibri" panose="020F0502020204030204"/>',
    ),
    "aptos": (
        '<a:latin typeface="Aptos Display" panose="02110004020202020204"/>',
        '<a:latin typeface="Aptos" panose="02110004020202020204"/>',
    ),
}

LOCALE = {
    "en": {"page": "Page {PAGE} of {NUMPAGES}", "toc": "Contents"},
    "de": {"page": "Seite {PAGE} von {NUMPAGES}", "toc": "Inhalt"},
    "fr": {"page": "Page {PAGE} sur {NUMPAGES}", "toc": "Table des matières"},
    "it": {"page": "Pagina {PAGE} di {NUMPAGES}", "toc": "Sommario"},
}

PAGE_SIZES = {
    "a4": '<w:pgSz w:w="11906" w:h="16838"/>',
    "letter": '<w:pgSz w:w="12240" w:h="15840"/>',
}
PAGE_MARGINS = {
    "a4": '<w:pgMar w:top="1417" w:right="1417" w:bottom="1134" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/>',
    "letter": '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>',
}

# Word's default list definitions, levels 0-8.
_BULLET_GLYPHS = [
    ("\uf0b7", "Symbol"),
    ("o", "Courier New"),
    ("\uf0a7", "Wingdings"),
]
_NUMBER_FORMATS = [("decimal", "left", 360), ("lowerLetter", "left", 360), ("lowerRoman", "right", 180)]


def bullet_levels() -> str:
    out = []
    for i in range(9):
        glyph, font = _BULLET_GLYPHS[i % 3]
        out.append(
            f'<w:lvl w:ilvl="{i}"><w:start w:val="1"/><w:numFmt w:val="bullet"/>'
            f'<w:lvlText w:val="{glyph}"/><w:lvlJc w:val="left"/>'
            f'<w:pPr><w:ind w:left="{720 * (i + 1)}" w:hanging="360"/></w:pPr>'
            f'<w:rPr><w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:hint="default"/></w:rPr></w:lvl>'
        )
    return "".join(out)


def number_levels(start: int = 1) -> str:
    out = []
    for i in range(9):
        fmt, jc, hanging = _NUMBER_FORMATS[i % 3]
        st = start if i == 0 else 1
        out.append(
            f'<w:lvl w:ilvl="{i}"><w:start w:val="{st}"/><w:numFmt w:val="{fmt}"/>'
            f'<w:lvlText w:val="%{i + 1}."/><w:lvlJc w:val="{jc}"/>'
            f'<w:pPr><w:ind w:left="{720 * (i + 1)}" w:hanging="{hanging}"/></w:pPr></w:lvl>'
        )
    return "".join(out)


def rewrite_numbering(xml: str) -> str:
    def repl(m: re.Match[str]) -> str:
        block = m.group(0)
        abs_id = re.search(r'w:abstractNumId="(\d+)"', block).group(1)
        first = re.search(r'<w:lvl w:ilvl="0".*?</w:lvl>', block, re.S)
        lvl0 = first.group(0) if first else ""
        fmt = re.search(r'<w:numFmt w:val="([^"]+)"', lvl0)
        start = re.search(r'<w:start w:val="(\d+)"', lvl0)
        levels = (
            bullet_levels()
            if (fmt and fmt.group(1) == "bullet")
            else number_levels(int(start.group(1)) if start else 1)
        )
        return (
            f'<w:abstractNum w:abstractNumId="{abs_id}">'
            f'<w:multiLevelType w:val="hybridMultilevel"/>{levels}</w:abstractNum>'
        )

    return re.sub(r"<w:abstractNum\b.*?</w:abstractNum>", repl, xml, flags=re.S)


# ---------------------------------------------------------------------------
# Styles, theme, settings
# ---------------------------------------------------------------------------
def build_styles(template_styles: str, language: str) -> str:
    styles = template_styles
    for style_id, xml in EXTRA_STYLES.items():
        if f'w:styleId="{style_id}"' not in styles:
            styles = styles.replace("</w:styles>", xml.replace('<w:rsid w:val="00000000"/>', "") + "</w:styles>")
    styles = re.sub(r'(<w:lang\b[^>]*\bw:val=")[^"]*(")', r"\g<1>" + language + r"\g<2>", styles)
    return styles


def build_theme(template_theme: str, font: str) -> str:
    major, minor = THEME_FONTS[font]
    theme = re.sub(
        r"(<a:majorFont>\s*)<a:latin\b[^>]*/>", lambda m: m.group(1) + major, template_theme, count=1
    )
    theme = re.sub(r"(<a:minorFont>\s*)<a:latin\b[^>]*/>", lambda m: m.group(1) + minor, theme, count=1)
    return theme


def build_settings(
    template_settings: str,
    language: str,
    update_fields: bool,
    *,
    has_footnotes: bool = False,
    has_endnotes: bool = False,
) -> str:
    s = template_settings
    # Drop parts we do not ship (glossary, rsid history, doc vars, unused notes).
    drop_tags = ["w:rsids", "w:docVars", "w:attachedTemplate"]
    if not has_footnotes:
        drop_tags.append("w:footnotePr")
    if not has_endnotes:
        drop_tags.append("w:endnotePr")
    for tag in drop_tags:
        s = re.sub(rf"<{tag}\b[^>]*/>", "", s)
        s = re.sub(rf"<{tag}\b.*?</{tag}>", "", s, flags=re.S)
    s = re.sub(r"<w:updateFields\b[^>]*/>", "", s)
    s = re.sub(r'(<w:themeFontLang\b[^>]*\bw:val=")[^"]*(")', r"\g<1>" + language + r"\g<2>", s)
    if update_fields:
        s = re.sub(r"(<w:settings\b[^>]*>)", r'\1<w:updateFields w:val="true"/>', s, count=1)
    if 'w:name="compatibilityMode"' not in s:
        raise SystemExit("template settings lost compatibilityMode")
    return s


# ---------------------------------------------------------------------------
# document.xml
# ---------------------------------------------------------------------------
def _para_text(p: str) -> str:
    return html.unescape("".join(re.findall(r"<w:t\b[^>]*>(.*?)</w:t>", p, re.S)))


def _set_pstyle(p: str, style: str) -> str:
    if "<w:pStyle " in p:
        return re.sub(r'<w:pStyle w:val="[^"]*"/>', f'<w:pStyle w:val="{style}"/>', p, count=1)
    if "<w:pPr>" in p:
        return p.replace("<w:pPr>", f'<w:pPr><w:pStyle w:val="{style}"/>', 1)
    return re.sub(r"^(<w:p\b[^>]*>)", rf'\1<w:pPr><w:pStyle w:val="{style}"/></w:pPr>', p, count=1)


def _pstyle(p: str) -> str | None:
    m = re.search(r'<w:pStyle w:val="([^"]+)"/>', p)
    return m.group(1) if m else None


_RUN_PROP_STRIP = re.compile(
    r"<w:(?:rFonts|color|sz|szCs|highlight|shd|kern|spacing|w|position|vertAlign|caps|smallCaps|effect|lang)\b[^>]*/>"
)


def clean_run_props(xml: str) -> str:
    def fix_rpr(m: re.Match[str]) -> str:
        inner = m.group(1)
        inner = _RUN_PROP_STRIP.sub("", inner)
        inner = re.sub(
            r'<w:rStyle w:val="(?!Hyperlink|Strong|Emphasis|FootnoteReference|EndnoteReference)[^"]*"/>',
            "",
            inner,
        )
        return f"<w:rPr>{inner}</w:rPr>" if inner.strip() else ""

    # Only run-level rPr (inside <w:r>), not paragraph mark rPr inside pPr.
    return re.sub(r"(?<=<w:r>)<w:rPr>(.*?)</w:rPr>", fix_rpr, xml, flags=re.S)


def fix_tables(xml: str) -> str:
    def fix_tbl_pr(m: re.Match[str]) -> str:
        inner = m.group(1)
        inner = re.sub(r"<w:tblBorders>.*?</w:tblBorders>", "", inner, flags=re.S)
        inner = re.sub(r"<w:shd\b[^>]*/>", "", inner)
        inner = re.sub(r"<w:tblStyle\b[^>]*/>", "", inner)
        inner = re.sub(r"<w:tblLook\b[^>]*/>", "", inner)
        return (
            '<w:tblPr><w:tblStyle w:val="TableGrid"/>'
            + inner
            + '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" '
            'w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr>'
        )

    xml = re.sub(r"<w:tblPr>(.*?)</w:tblPr>", fix_tbl_pr, xml, flags=re.S)
    # Cell shading and cell borders come from the style, not direct formatting.
    xml = re.sub(r"<w:tcBorders>.*?</w:tcBorders>", "", xml, flags=re.S)
    xml = re.sub(r"(<w:tcPr>.*?)<w:shd\b[^>]*/>(.*?</w:tcPr>)", r"\1\2", xml, flags=re.S)
    xml = re.sub(r"<w:tcPr></w:tcPr>", "", xml)

    def normalize_rows(m: re.Match[str]) -> str:
        tbl = m.group(0)
        rows = list(re.finditer(r"<w:tr\b[^>]*>.*?</w:tr>", tbl, re.S))
        if not rows:
            return tbl

        out: list[str] = []
        last = 0
        for idx, rm in enumerate(rows):
            out.append(tbl[last : rm.start()])
            row = rm.group(0)
            # Keep every row intact across page breaks.
            if "<w:cantSplit" not in row:
                if "<w:trPr>" in row:
                    row = row.replace("<w:trPr>", "<w:trPr><w:cantSplit/>", 1)
                else:
                    row = re.sub(r"^(<w:tr\b[^>]*>)", r"\1<w:trPr><w:cantSplit/></w:trPr>", row, count=1)
            # First row repeats as header on multi-row tables and carries bold text.
            if idx == 0 and len(rows) >= 2:
                if "<w:tblHeader" not in row:
                    row = row.replace("<w:trPr>", "<w:trPr><w:tblHeader/>", 1)

                def bold_run(r: re.Match[str]) -> str:
                    run = r.group(0)
                    if "<w:b/>" in run:
                        return run
                    if "<w:rPr>" in run:
                        return run.replace("<w:rPr>", "<w:rPr><w:b/>", 1)
                    return run.replace("<w:r>", "<w:r><w:rPr><w:b/></w:rPr>", 1)

                row = re.sub(r"<w:r>.*?</w:r>", bold_run, row, flags=re.S)
            out.append(row)
            last = rm.end()
        out.append(tbl[last:])
        return "".join(out)

    return re.sub(r"<w:tbl\b[^>]*>.*?</w:tbl>", normalize_rows, xml, flags=re.S)


def clamp_drawings(xml: str, page_size: str) -> str:
    """Keep inline/anchor visuals within printable page width, preserving aspect ratio."""
    max_cx = MAX_IMAGE_WIDTH_EMU[page_size]

    def fix_drawing(m: re.Match[str]) -> str:
        block = m.group(0)
        ext = re.search(r'<wp:extent\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"', block)
        if not ext:
            return block
        cx, cy = int(ext.group(1)), int(ext.group(2))
        if cx <= max_cx or cx <= 0:
            return block
        scale = max_cx / cx
        new_cx = max_cx
        new_cy = max(1, int(round(cy * scale)))
        block = re.sub(
            r'(<wp:extent\b[^>]*\bcx=")\d+("[^>]*\bcy=")\d+(")',
            rf"\g<1>{new_cx}\g<2>{new_cy}\g<3>",
            block,
            count=1,
        )
        block = re.sub(
            rf'(<a:ext\b[^>]*\bcx="){cx}("[^>]*\bcy="){cy}(")',
            rf"\g<1>{new_cx}\g<2>{new_cy}\g<3>",
            block,
        )
        return block

    return re.sub(r"<w:drawing>.*?</w:drawing>", fix_drawing, xml, flags=re.S)


def normalize_chart_xml(xml: str) -> str:
    """Ensure embedded OOXML charts use Word theme fonts rather than custom fonts."""
    xml = re.sub(
        r'(<a:latin\b[^>]*\btypeface=")(?!\+m[jn]-lt)[^"]*(")',
        r"\g<1>+mn-lt\g<2>",
        xml,
    )
    xml = re.sub(
        r'(<a:ea\b[^>]*\btypeface=")(?!\+m[jn]-ea)[^"]*(")',
        r"\g<1>+mn-ea\g<2>",
        xml,
    )
    xml = re.sub(
        r'(<a:cs\b[^>]*\btypeface=")(?!\+m[jn]-cs)[^"]*(")',
        r"\g<1>+mn-cs\g<2>",
        xml,
    )
    return xml


_HEADING_NUM_RE = re.compile(r"^\s*(?:\d+\.)+\d*\s+|^\s*\d+(?:\.\d+)+\s+")


def strip_heading_numbers(paragraphs: list[str]) -> list[str]:
    heads = [i for i, p in enumerate(paragraphs) if (_pstyle(p) or "").startswith("Heading")]
    numbered = [i for i in heads if _HEADING_NUM_RE.match(_para_text(paragraphs[i]))]
    if len(numbered) < 2:
        return paragraphs
    for i in numbered:
        p = paragraphs[i]
        m = re.search(r"(<w:t\b[^>]*>)(.*?)(</w:t>)", p, re.S)
        if m:
            new_text = _HEADING_NUM_RE.sub("", html.unescape(m.group(2)), count=1)
            p = p[: m.start()] + m.group(1) + html.escape(new_text, quote=False) + m.group(3) + p[m.end() :]
        paragraphs[i] = p
    return paragraphs


def _is_empty_paragraph(p: str) -> bool:
    if _para_text(p).strip():
        return False
    return not re.search(r"<w:(?:drawing|pict|object|fldChar|fldSimple|sectPr|br|tab|sym|bookmarkStart)\b", p)


def split_body(body: str) -> list[str]:
    """Split body XML into top-level blocks (paragraphs, tables, sectPr)."""
    blocks: list[str] = []
    i = 0
    n = len(body)
    while i < n:
        if body.startswith("<w:tbl>", i) or body.startswith("<w:tbl ", i):
            depth = 0
            j = i
            for m in re.finditer(r"<w:tbl[ >]|</w:tbl>", body[i:]):
                depth += 1 if m.group(0) != "</w:tbl>" else -1
                if depth == 0:
                    j = i + m.end()
                    break
            blocks.append(body[i:j])
            i = j
        elif body.startswith("<w:p>", i) or body.startswith("<w:p ", i):
            depth = 0
            j = i
            for m in re.finditer(r"<w:p[ >]|<w:p/>|</w:p>", body[i:]):
                tok = m.group(0)
                if tok == "<w:p/>":
                    if depth == 0:
                        j = i + m.end()
                        break
                    continue
                depth += 1 if tok != "</w:p>" else -1
                if depth == 0:
                    j = i + m.end()
                    break
            blocks.append(body[i:j])
            i = j
        elif body.startswith("<w:p/>", i):
            blocks.append("<w:p/>")
            i += 6
        else:
            nxt = body.find("<", i + 1)
            # Consume other top-level elements whole (sectPr, sdt, bookmarks).
            m = re.match(r"<(w:[A-Za-z]+)\b[^>]*?(/?)>", body[i:])
            if m and not m.group(2):
                end_tag = f"</{m.group(1)}>"
                k = body.find(end_tag, i)
                k = k + len(end_tag) if k >= 0 else (nxt if nxt > 0 else n)
                blocks.append(body[i:k])
                i = k
            elif m:
                blocks.append(body[i : i + m.end()])
                i += m.end()
            else:
                blocks.append(body[i : nxt if nxt > 0 else n])
                i = nxt if nxt > 0 else n
    return blocks


def field_runs(instr: str, placeholder: str) -> str:
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        f'<w:r><w:instrText xml:space="preserve"> {instr} </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        f"<w:r><w:rPr><w:noProof/></w:rPr><w:t>{placeholder}</w:t></w:r>"
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


def toc_blocks(title: str) -> list[str]:
    heading = f'<w:p><w:pPr><w:pStyle w:val="TOCHeading"/></w:pPr><w:r><w:t>{html.escape(title)}</w:t></w:r></w:p>'
    field = (
        '<w:p><w:pPr><w:pStyle w:val="TOC1"/><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9062"/></w:tabs></w:pPr>'
        '<w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        "<w:r><w:rPr><w:noProof/></w:rPr><w:t>Update this field to show the table of contents.</w:t></w:r>"
        '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
    )
    return [heading, field]


def footer_xml(language: str) -> str:
    template = LOCALE.get(language.split("-")[0], LOCALE["en"])["page"]
    parts = re.split(r"(\{PAGE\}|\{NUMPAGES\})", template)
    runs = []
    for part in parts:
        if part == "{PAGE}":
            runs.append(field_runs("PAGE   \\* MERGEFORMAT", "1"))
        elif part == "{NUMPAGES}":
            runs.append(field_runs("NUMPAGES   \\* MERGEFORMAT", "1"))
        elif part:
            runs.append(f'<w:r><w:t xml:space="preserve">{html.escape(part)}</w:t></w:r>')
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
        f'<w:ftr xmlns:w="{W_NS}" xmlns:r="{R_NS}">'
        '<w:p><w:pPr><w:pStyle w:val="Footer"/><w:jc w:val="center"/></w:pPr>'
        + "".join(runs)
        + "</w:p></w:ftr>"
    )


def transform_document(
    document: str,
    *,
    make_title: bool,
    toc: str,
    language: str,
    page_size: str,
    footer_rid: str | None,
) -> tuple[str, dict]:
    m = re.search(r"(<w:body>)(.*)(</w:body>)", document, re.S)
    if not m:
        raise SystemExit("document.xml has no body")
    blocks = split_body(m.group(2))
    report: dict = {}

    paragraphs_idx = [i for i, b in enumerate(blocks) if b.startswith("<w:p")]

    # 1. Title / Subtitle.
    if make_title and paragraphs_idx:
        first = paragraphs_idx[0]
        if _pstyle(blocks[first]) == "Heading1":
            blocks[first] = _set_pstyle(blocks[first], "Title")
            report["title"] = _para_text(blocks[first])
            if len(paragraphs_idx) > 1:
                nxt = paragraphs_idx[1]
                p = blocks[nxt]
                runs = re.findall(r"<w:r>.*?</w:r>", p, re.S)
                text_runs = [r for r in runs if "<w:t" in r]
                if (
                    nxt == first + 1
                    and _pstyle(p) is None
                    and text_runs
                    and all("<w:i/>" in r for r in text_runs)
                    and len(_para_text(p)) <= 160
                ):
                    p = p.replace("<w:i/>", "").replace("<w:iCs/>", "")
                    blocks[nxt] = _set_pstyle(p, "Subtitle")
                    report["subtitle"] = _para_text(blocks[nxt])

    # 2. Promote headings when the title was the only Heading 1.
    styles_used = [_pstyle(blocks[i]) for i in paragraphs_idx]
    if make_title and "Title" in styles_used and "Heading1" not in styles_used:
        for i in paragraphs_idx:
            st = _pstyle(blocks[i])
            if st and re.fullmatch(r"Heading[2-9]", st):
                blocks[i] = _set_pstyle(blocks[i], f"Heading{int(st[-1]) - 1}")
        report["headings_promoted"] = True

    # 3. Paragraph cleanup: enforce built-in styles only, fix skipped heading
    #    levels, strip direct shading/borders/indents on quotes.
    last_heading_level = 0
    for i in paragraphs_idx:
        p = blocks[i]
        st = _pstyle(p)
        if st and st not in BUILTIN_PARAGRAPH_STYLES:
            p = re.sub(r'<w:pStyle w:val="[^"]*"/>', "", p, count=1)
            st = None
        if st and re.fullmatch(r"Heading[1-9]", st):
            lvl = int(st[-1])
            if last_heading_level == 0 and lvl > 1:
                lvl = 1
                p = _set_pstyle(p, "Heading1")
            elif last_heading_level > 0 and lvl > last_heading_level + 1:
                lvl = last_heading_level + 1
                p = _set_pstyle(p, f"Heading{lvl}")
            last_heading_level = lvl
        if st in ("Quote", "IntenseQuote"):
            p = re.sub(r"<w:ind\b[^>]*/>", "", p)
        p = re.sub(
            r"<w:pPr>(.*?)</w:pPr>",
            lambda mm: "<w:pPr>"
            + re.sub(r"<w:pBdr>.*?</w:pBdr>|<w:shd\b[^>]*/>", "", mm.group(1), flags=re.S)
            + "</w:pPr>",
            p,
            flags=re.S,
        )
        blocks[i] = p

    para_list = [blocks[i] for i in paragraphs_idx]
    para_list = strip_heading_numbers(para_list)
    for k, i in enumerate(paragraphs_idx):
        blocks[i] = para_list[k]

    # 3b. Style figure/table caption paragraphs with built-in Caption style.
    caption_re = re.compile(r"^(?:Figure|Fig\.|Table|Abbildung|Abb\.|Tabelle)\s+\d+", re.I)
    for idx, b in enumerate(blocks):
        if not b.startswith("<w:p"):
            continue
        st = _pstyle(b)
        if st is not None:
            continue
        txt = _para_text(b).strip()
        if not caption_re.match(txt) or len(txt) > 180:
            continue
        prev_is_img = idx > 0 and "<w:drawing>" in blocks[idx - 1]
        next_is_tbl = idx + 1 < len(blocks) and blocks[idx + 1].startswith("<w:tbl")
        if prev_is_img or next_is_tbl:
            b = b.replace("<w:i/>", "").replace("<w:iCs/>", "")
            blocks[idx] = _set_pstyle(b, "Caption")

    removed_empty = 0
    kept: list[str] = []
    for b in blocks:
        if b.startswith("<w:p") and _is_empty_paragraph(b):
            removed_empty += 1
            continue
        kept.append(b)
    blocks = kept
    report["empty_paragraphs_removed"] = removed_empty

    # 4. TOC.
    body_text = " ".join(_para_text(b) for b in blocks if b.startswith("<w:p") or b.startswith("<w:tbl"))
    words = len(re.findall(r"\w+", body_text))
    heading_count = sum(1 for b in blocks if (_pstyle(b) or "").startswith("Heading"))
    report["words"] = words
    want_toc = toc == "on" or (toc == "auto" and words > 1200 and heading_count >= 4)
    if want_toc:
        insert_at = 0
        for idx, b in enumerate(blocks):
            if _pstyle(b) in ("Title", "Subtitle"):
                insert_at = idx + 1
        toc_title = LOCALE.get(language.split("-")[0], LOCALE["en"])["toc"]
        blocks[insert_at:insert_at] = toc_blocks(toc_title)
        # First heading after the TOC starts on a new page.
        for idx in range(insert_at + 2, len(blocks)):
            if (_pstyle(blocks[idx]) or "").startswith("Heading"):
                if "<w:pageBreakBefore" not in blocks[idx]:
                    blocks[idx] = re.sub(r'(<w:pStyle w:val="[^"]+"/>)', r"\1<w:pageBreakBefore/>", blocks[idx], count=1)
                break
        report["toc"] = True
    else:
        report["toc"] = False

    body = "".join(blocks)
    body = fix_tables(body)
    body = clean_run_props(body)
    body = clamp_drawings(body, page_size)

    # 5. Section: page size, margins, footer.
    def fix_sect(sm: re.Match[str]) -> str:
        sect = sm.group(0)
        sect = re.sub(r"<w:footerReference\b[^>]*/>", "", sect)
        sect = re.sub(r"<w:pgSz\b[^>]*/>", PAGE_SIZES[page_size], sect)
        sect = re.sub(r"<w:pgMar\b[^>]*/>", PAGE_MARGINS[page_size], sect)
        if "<w:pgSz" not in sect:
            sect = sect.replace("</w:sectPr>", PAGE_SIZES[page_size] + PAGE_MARGINS[page_size] + "</w:sectPr>")
        if footer_rid:
            sect = re.sub(r"(<w:sectPr\b[^>]*>)", rf'\1<w:footerReference w:type="default" r:id="{footer_rid}"/>', sect, count=1)
        return sect

    body = re.sub(r"<w:sectPr\b.*?</w:sectPr>", fix_sect, body, flags=re.S)
    if "<w:sectPr" not in body:
        sect = "<w:sectPr></w:sectPr>"
        body += re.sub(r"<w:sectPr\b.*?</w:sectPr>", fix_sect, sect, flags=re.S)

    document = document[: m.start(2)] + body + document[m.end(2) :]
    if 'xmlns:r="' not in document[:2000]:
        document = document.replace("<w:document ", f'<w:document xmlns:r="{R_NS}" ', 1)
    return document, report


# ---------------------------------------------------------------------------
# Package assembly
# ---------------------------------------------------------------------------
CORE_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
    'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
    'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
    "<dc:title>{title}</dc:title><dc:subject></dc:subject><dc:creator></dc:creator>"
    "<cp:keywords></cp:keywords><dc:description></dc:description><cp:lastModifiedBy></cp:lastModifiedBy>"
    "<cp:revision>1</cp:revision>"
    '<dcterms:created xsi:type="dcterms:W3CDTF">{now}</dcterms:created>'
    '<dcterms:modified xsi:type="dcterms:W3CDTF">{now}</dcterms:modified>'
    "</cp:coreProperties>"
)
APP_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
    'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
    "<Template>Normal.dotm</Template><TotalTime>0</TotalTime><Application></Application>"
    "<DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop><Company></Company>"
    "<LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc>"
    "<HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0000</AppVersion></Properties>"
)


def next_rid(rels: str) -> str:
    ids = [int(x) for x in re.findall(r'Id="rId(\d+)"', rels)]
    return f"rId{(max(ids) if ids else 0) + 1}"


def nativize(
    src: Path,
    dest: Path,
    *,
    language: str = "en-GB",
    page_size: str = "a4",
    toc: str = "auto",
    font: str = "calibri",
    make_title: bool = True,
    update_fields: bool = False,
) -> dict:
    with zipfile.ZipFile(TEMPLATE) as zt:
        t_styles = zt.read("word/styles.xml").decode("utf-8")
        t_theme = zt.read("word/theme/theme1.xml").decode("utf-8")
        t_fonts = zt.read("word/fontTable.xml").decode("utf-8")
        t_settings = zt.read("word/settings.xml").decode("utf-8")
        t_web = zt.read("word/webSettings.xml").decode("utf-8")

    with zipfile.ZipFile(src) as zin:
        parts = {
            info.filename: zin.read(info.filename)
            for info in zin.infolist()
            if not info.filename.endswith("/")
        }

    for required in ("word/document.xml", "word/_rels/document.xml.rels", "[Content_Types].xml"):
        if required not in parts:
            raise SystemExit(f"{required} missing from {src}")

    # Drop parts that never belong in a finished document.
    for name in list(parts):
        low = name.lower()
        if low.startswith(("customxml/", "word/webextensions/")) or low in (
            "docprops/custom.xml",
            "word/comments.xml",
            "word/commentsextended.xml",
            "word/commentsids.xml",
            "word/commentsextensible.xml",
            "word/people.xml",
        ) or low.startswith("docprops/thumbnail"):
            del parts[name]

    rels = parts["word/_rels/document.xml.rels"].decode("utf-8")
    ctypes = parts["[Content_Types].xml"].decode("utf-8")

    # Remove relationships/overrides pointing at removed parts and old footers.
    for rel in re.findall(r"<Relationship\b[^>]*/>", rels):
        target = re.search(r'Target="([^"]+)"', rel).group(1)
        external = 'TargetMode="External"' in rel
        if external:
            continue
        part = "word/" + target.lstrip("/") if not target.startswith("/") else target.lstrip("/")
        if part not in parts or FOOTER_REL in rel:
            rels = rels.replace(rel, "")
            if FOOTER_REL in rel:
                parts.pop(part, None)
                ctypes = re.sub(rf'<Override PartName="/{re.escape(part)}"[^>]*/>', "", ctypes)
    for ov in re.findall(r'<Override PartName="/([^"]+)"[^>]*/>', ctypes):
        if ov not in parts:
            ctypes = re.sub(rf'<Override PartName="/{re.escape(ov)}"[^>]*/>', "", ctypes)

    footer_name = "word/footer1.xml"
    footer_rid = next_rid(rels)
    rels = rels.replace(
        "</Relationships>",
        f'<Relationship Id="{footer_rid}" Type="{FOOTER_REL}" Target="footer1.xml"/></Relationships>',
    )
    ctypes = ctypes.replace(
        "</Types>", f'<Override PartName="/{footer_name}" ContentType="{FOOTER_CT}"/></Types>'
    )
    parts[footer_name] = footer_xml(language).encode("utf-8")

    document, report = transform_document(
        parts["word/document.xml"].decode("utf-8"),
        make_title=make_title,
        toc=toc,
        language=language,
        page_size=page_size,
        footer_rid=footer_rid,
    )
    parts["word/document.xml"] = document.encode("utf-8")
    parts["word/styles.xml"] = build_styles(t_styles, language).encode("utf-8")
    parts["word/theme/theme1.xml"] = build_theme(t_theme, font).encode("utf-8")
    parts["word/fontTable.xml"] = t_fonts.encode("utf-8")
    parts["word/settings.xml"] = build_settings(
        t_settings,
        language,
        update_fields,
        has_footnotes="word/footnotes.xml" in parts,
        has_endnotes="word/endnotes.xml" in parts,
    ).encode("utf-8")
    parts["word/webSettings.xml"] = t_web.encode("utf-8")
    if "word/numbering.xml" in parts:
        parts["word/numbering.xml"] = rewrite_numbering(parts["word/numbering.xml"].decode("utf-8")).encode("utf-8")
    for chart_name in list(parts):
        if re.match(r"^word/charts/chart\d+\.xml$", chart_name, re.I):
            parts[chart_name] = normalize_chart_xml(parts[chart_name].decode("utf-8")).encode("utf-8")

    # Ensure core transplanted parts are referenced in document.xml.rels and [Content_Types].xml.
    for rel_type, target, part_path, ct in (
        (
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
            "theme/theme1.xml",
            "word/theme/theme1.xml",
            "application/vnd.openxmlformats-officedocument.theme+xml",
        ),
        (
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
            "styles.xml",
            "word/styles.xml",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml",
        ),
        (
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings",
            "settings.xml",
            "word/settings.xml",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml",
        ),
        (
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/webSettings",
            "webSettings.xml",
            "word/webSettings.xml",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.webSettings+xml",
        ),
        (
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable",
            "fontTable.xml",
            "word/fontTable.xml",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml",
        ),
    ):
        if f'Target="{target}"' not in rels:
            rid = next_rid(rels)
            rels = rels.replace(
                "</Relationships>",
                f'<Relationship Id="{rid}" Type="{rel_type}" Target="{target}"/></Relationships>',
            )
        if f'PartName="/{part_path}"' not in ctypes:
            ctypes = ctypes.replace("</Types>", f'<Override PartName="/{part_path}" ContentType="{ct}"/></Types>')

    now = dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    parts["docProps/core.xml"] = CORE_XML.format(title=html.escape(report.get("title", "")), now=now).encode("utf-8")
    parts["docProps/app.xml"] = APP_XML.encode("utf-8")
    for name, ct in (
        ("docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml"),
        ("docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml"),
    ):
        if f'PartName="/{name}"' not in ctypes:
            ctypes = ctypes.replace("</Types>", f'<Override PartName="/{name}" ContentType="{ct}"/></Types>')

    parts["word/_rels/document.xml.rels"] = rels.encode("utf-8")
    parts["[Content_Types].xml"] = ctypes.encode("utf-8")

    # Word's own part order: content types first, then rels, then the rest.
    order = ["[Content_Types].xml", "_rels/.rels", "word/document.xml"]
    names = order + sorted(n for n in parts if n not in order)
    dest.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(suffix=".docx", dir=str(dest.parent))
    os.close(fd)
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for name in names:
                if name in parts:
                    zout.writestr(name, parts[name])
        os.replace(tmp, dest)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)

    report.update({"input": str(src), "output": str(dest), "language": language, "page_size": page_size, "font": font})
    return report


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("file", type=Path)
    ap.add_argument("-o", "--output", type=Path)
    ap.add_argument("--language", default="en-GB", help="BCP-47 tag, e.g. en-GB, en-US, de-CH")
    ap.add_argument("--page-size", choices=sorted(PAGE_SIZES), default="a4")
    ap.add_argument("--toc", choices=("auto", "on", "off"), default="auto")
    ap.add_argument("--font", choices=sorted(THEME_FONTS), default="calibri")
    ap.add_argument("--no-title", action="store_true", help="keep the first Heading 1 as a heading")
    ap.add_argument("--update-fields-on-open", action="store_true", help="ask Word to refresh fields on open")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()

    dest = args.output or args.file
    report = nativize(
        args.file,
        dest,
        language=args.language,
        page_size=args.page_size,
        toc=args.toc,
        font=args.font,
        make_title=not args.no_title,
        update_fields=args.update_fields_on_open,
    )
    print(json.dumps(report, indent=2, ensure_ascii=False) if args.json else f"nativized: {dest}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
