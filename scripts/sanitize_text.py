#!/usr/bin/env python3
"""Strict character hygiene and watermark-Unicode sanitizer & checker.

Enforces clean, everyday characters with zero sharp-s (ß/ẞ), zero niche Unicode
symbols (em/en dashes, arrows, emojis, fancy bullets, checkboxes, curly quotes,
ligatures, math glyphs), and zero invisible/homoglyph watermark carriers.

Works on plain text / Markdown files as well as .docx packages (scanning and
cleaning word/document.xml, headers, footers, footnotes, endnotes, and charts).

Usage:
  python scripts/sanitize_text.py FILE --check [--json] [--allow-eszett]
  python scripts/sanitize_text.py FILE -o OUT [--allow-eszett] [--json]
  python scripts/sanitize_text.py FILE --in-place [--allow-eszett] [--json]
"""

from __future__ import annotations

import argparse
import html
import json
import os
import re
import sys
import tempfile
import unicodedata
import zipfile
from collections import Counter
from pathlib import Path

# Invisible / zero-width / format watermark carriers to always strip.
STRIP_CODEPOINTS: frozenset[int] = frozenset(
    {
        0x00AD,  # soft hyphen
        0x034F,  # combining grapheme joiner
        0x061C,  # Arabic letter mark
        0x115F,
        0x1160,
        0x17B4,
        0x17B5,
        0x180B,
        0x180C,
        0x180D,
        0x180E,
        0x180F,
        0x200B,  # zero width space
        0x200C,  # zero width non-joiner
        0x200D,  # zero width joiner
        0x200E,  # LRM
        0x200F,  # RLM
        0x202A,
        0x202B,
        0x202C,
        0x202D,
        0x202E,
        0x2060,  # word joiner
        0x2061,
        0x2062,
        0x2063,
        0x2064,
        0x2065,
        0x2066,
        0x2067,
        0x2068,
        0x2069,
        0x206A,
        0x206B,
        0x206C,
        0x206D,
        0x206E,
        0x206F,
        0x3164,
        0xFEFF,  # BOM / ZWNBSP
        0xFFA0,
        0xFFF9,
        0xFFFA,
        0xFFFB,
        0xFFFC,
    }
    | set(range(0xFE00, 0xFE10))  # variation selectors 1-16
    | set(range(0xE0000, 0xE01F0))  # tag chars & supplementary variation selectors
)

# Exotic whitespace -> standard ASCII space U+0020.
EXOTIC_SPACES: dict[int, str] = {
    0x00A0: " ",  # NBSP
    0x1680: " ",
    0x2000: " ",
    0x2001: " ",
    0x2002: " ",
    0x2003: " ",
    0x2004: " ",
    0x2005: " ",
    0x2006: " ",
    0x2007: " ",
    0x2008: " ",
    0x2009: " ",
    0x200A: " ",
    0x2028: " ",  # line separator
    0x2029: " ",  # paragraph separator
    0x202F: " ",  # narrow NBSP
    0x205F: " ",
    0x3000: " ",
}

# Cyrillic / Greek / fullwidth Latin confusable homoglyphs -> ASCII Latin.
HOMOGLYPHS: dict[int, str] = {
    0x0410: "A",
    0x0412: "B",
    0x0415: "E",
    0x041A: "K",
    0x041C: "M",
    0x041D: "H",
    0x041E: "O",
    0x0420: "P",
    0x0421: "C",
    0x0422: "T",
    0x0425: "X",
    0x0430: "a",
    0x0435: "e",
    0x043E: "o",
    0x0440: "p",
    0x0441: "c",
    0x0443: "y",
    0x0445: "x",
    0x0456: "i",
    0x0391: "A",
    0x0392: "B",
    0x0395: "E",
    0x0396: "Z",
    0x0397: "H",
    0x0399: "I",
    0x039A: "K",
    0x039C: "M",
    0x039D: "N",
    0x039F: "O",
    0x03A1: "P",
    0x03A4: "T",
    0x03A7: "X",
    0x03BF: "o",
    **{0xFF21 + i: chr(ord("A") + i) for i in range(26)},
    **{0xFF41 + i: chr(ord("a") + i) for i in range(26)},
    **{0xFF10 + i: chr(ord("0") + i) for i in range(10)},
}

# Niche punctuation, dashes, quotes, arrows, math, ligatures -> plain ASCII.
NICHE_REPLACEMENTS: dict[int, str] = {
    # Dashes & hyphens
    0x2010: "-",  # hyphen
    0x2011: "-",  # non-breaking hyphen
    0x2012: "-",  # figure dash
    0x2013: "-",  # en dash
    0x2014: " - ",  # em dash (collapsed cleanly later)
    0x2015: " - ",  # horizontal bar
    0x2212: "-",  # minus sign
    0x2043: "-",  # hyphen bullet
    # Quotes & apostrophes
    0x2018: "'",
    0x2019: "'",
    0x201A: "'",
    0x201B: "'",
    0x2032: "'",
    0x00B4: "'",
    0x201C: '"',
    0x201D: '"',
    0x201E: '"',
    0x201F: '"',
    0x2033: '"',
    0x00AB: '"',
    0x00BB: '"',
    0x2039: "'",
    0x203A: "'",
    # Ellipsis
    0x2026: "...",
    # Arrows
    0x2192: "->",
    0x21D2: "->",
    0x2794: "->",
    0x279C: "->",
    0x279D: "->",
    0x279E: "->",
    0x27A1: "->",
    0x27F6: "->",
    0x21A6: "->",
    0x2190: "<-",
    0x21D0: "<-",
    0x27F5: "<-",
    0x2194: "<->",
    0x21D4: "<->",
    # Math / measurement symbols that read as AI/niche in prose
    0x2248: "about ",  # approx
    0x00D7: "x",  # multiplication sign
    0x00F7: "/",  # division sign
    0x00B1: "+/-",  # plus-minus
    0x2264: "<=",
    0x2265: ">=",
    0x2260: "!=",
    0x00BD: "1/2",
    0x00BC: "1/4",
    0x00BE: "3/4",
    0x00B2: "2",
    0x00B3: "3",
    0x00B9: "1",
    0x2030: " per mille",
    # Middle dot / separator bullets in inline prose
    0x00B7: " - ",
    0x2022: "-",
    0x2023: "-",
    0x204C: "-",
    0x204D: "-",
    0x2219: "-",
    0x25AA: "-",
    0x25AB: "-",
    0x25B8: "-",
    0x25B9: "-",
    0x25BA: "-",
    0x25C6: "-",
    0x25C7: "-",
    0x25CB: "-",
    0x25CF: "-",
    0x25E6: "-",
    # Checkboxes & status marks
    0x25A1: "[ ]",
    0x2610: "[ ]",
    0x2611: "[x]",
    0x2612: "[x]",
    0x2713: "Yes",
    0x2714: "Yes",
    0x2717: "No",
    0x2718: "No",
    # Typographic ligatures
    0xFB00: "ff",
    0xFB01: "fi",
    0xFB02: "fl",
    0xFB03: "ffi",
    0xFB04: "ffl",
    0xFB05: "st",
    0xFB06: "st",
}

# Everyday non-ASCII symbols permitted when factual.
ALLOWED_EXTRA_SYMBOLS: frozenset[int] = frozenset(
    {
        0x00A3,  # £
        0x00A7,  # §
        0x00B0,  # °
        0x20AC,  # €
    }
)

ESZETT_REPLACEMENTS: dict[int, str] = {
    0x00DF: "ss",  # ß
    0x1E9E: "SS",  # ẞ
}


def _is_emoji_or_dingbat(cp: int) -> bool:
    return (
        0x1F000 <= cp <= 0x1FAFF
        or 0x2600 <= cp <= 0x27BF
        or 0x2300 <= cp <= 0x23FF
        or 0x2B00 <= cp <= 0x2BFF
        or 0x2500 <= cp <= 0x25FF  # box drawing / geometric shapes
        or 0x2190 <= cp <= 0x21FF  # arrows
    )


def _is_private_or_nonchar(cp: int) -> bool:
    return (
        0xE000 <= cp <= 0xF8FF
        or 0xF0000 <= cp <= 0xFFFFD
        or 0x100000 <= cp <= 0x10FFFD
        or 0xFDD0 <= cp <= 0xFDEF
        or (cp & 0xFFFE) == 0xFFFE
    )


def _is_allowed_latin_letter(ch: str, *, allow_eszett: bool) -> bool:
    cp = ord(ch)
    if cp in ESZETT_REPLACEMENTS:
        return allow_eszett
    if cp < 128:
        return False
    # Latin-1 Supplement, Latin Extended-A/B and Latin Extended Additional only:
    # everyday accented letters (ä, é, ø, ł, ș, ạ). IPA, small capitals,
    # ligatures and fullwidth forms are niche and get normalised.
    if not (0x00C0 <= cp <= 0x024F or 0x1E00 <= cp <= 0x1EFF):
        return False
    if unicodedata.category(ch) not in ("Lu", "Ll"):
        return False
    name = unicodedata.name(ch, "")
    return "LATIN" in name and "LIGATURE" not in name and "SMALL CAPITAL" not in name


def is_allowed_char(ch: str, *, allow_eszett: bool = False) -> bool:
    cp = ord(ch)
    if cp in (0x09, 0x0A, 0x0D) or 0x20 <= cp <= 0x7E:
        return True
    if cp in ALLOWED_EXTRA_SYMBOLS:
        return True
    if _is_allowed_latin_letter(ch, allow_eszett=allow_eszett):
        return True
    return False


def classify_disallowed(ch: str, *, allow_eszett: bool = False) -> str | None:
    if is_allowed_char(ch, allow_eszett=allow_eszett):
        return None
    cp = ord(ch)
    if cp in ESZETT_REPLACEMENTS:
        return "eszett"
    if cp in STRIP_CODEPOINTS or _is_private_or_nonchar(cp) or unicodedata.category(ch) == "Cf":
        return "invisible_watermark"
    if cp in EXOTIC_SPACES:
        return "exotic_space"
    if cp in HOMOGLYPHS:
        return "homoglyph"
    if cp in (0x2013, 0x2014, 0x2015, 0x2012, 0x2010, 0x2011, 0x2212):
        return "niche_dash"
    if cp in (0x2018, 0x2019, 0x201A, 0x201B, 0x201C, 0x201D, 0x201E, 0x201F, 0x00AB, 0x00BB):
        return "curly_quote"
    if _is_emoji_or_dingbat(cp):
        return "emoji_or_symbol"
    return "niche_char"


def inspect_string(text: str, *, allow_eszett: bool = False) -> dict:
    hits: Counter[tuple[str, int, str]] = Counter()
    samples: dict[tuple[str, int, str], list[str]] = {}
    for idx, ch in enumerate(text):
        kind = classify_disallowed(ch, allow_eszett=allow_eszett)
        if kind is None:
            continue
        cp = ord(ch)
        name = unicodedata.name(ch, "UNKNOWN")
        key = (kind, cp, name)
        hits[key] += 1
        if len(samples.setdefault(key, [])) < 3:
            lo = max(0, idx - 18)
            hi = min(len(text), idx + 18)
            snippet = text[lo:hi].replace("\n", " ")
            samples[key].append(snippet)

    findings = [
        {
            "kind": kind,
            "codepoint": f"U+{cp:04X}",
            "char": chr(cp) if unicodedata.category(chr(cp))[0] not in ("C", "Z") else "",
            "name": name,
            "count": count,
            "samples": samples[(kind, cp, name)],
        }
        for (kind, cp, name), count in sorted(hits.items(), key=lambda kv: (-kv[1], kv[0][1]))
    ]
    return {
        "total_issues": sum(hits.values()),
        "findings": findings,
    }


def sanitize_string(text: str, *, allow_eszett: bool = False) -> tuple[str, dict]:
    """Return cleaned text and replacement/removal counts."""
    stats: Counter[str] = Counter()
    out: list[str] = []

    for ch in text:
        if is_allowed_char(ch, allow_eszett=allow_eszett):
            out.append(ch)
            continue
        cp = ord(ch)
        if cp in ESZETT_REPLACEMENTS:
            out.append(ESZETT_REPLACEMENTS[cp])
            stats["eszett_replaced"] += 1
        elif cp in STRIP_CODEPOINTS or _is_private_or_nonchar(cp) or unicodedata.category(ch) == "Cf":
            stats["invisible_stripped"] += 1
        elif cp in EXOTIC_SPACES:
            out.append(EXOTIC_SPACES[cp])
            stats["exotic_space_normalized"] += 1
        elif cp in HOMOGLYPHS:
            out.append(HOMOGLYPHS[cp])
            stats["homoglyph_normalized"] += 1
        elif cp in NICHE_REPLACEMENTS:
            out.append(NICHE_REPLACEMENTS[cp])
            stats["niche_replaced"] += 1
        elif _is_emoji_or_dingbat(cp):
            stats["emoji_or_symbol_stripped"] += 1
        else:
            # Try NFKD decomposition for Latin accents/compat chars; drop unknown symbols.
            decomposed = unicodedata.normalize("NFKD", ch)
            ascii_fallback = "".join(c for c in decomposed if 0x20 <= ord(c) <= 0x7E)
            if ascii_fallback:
                out.append(ascii_fallback)
                stats["niche_decomposed"] += 1
            else:
                stats["niche_stripped"] += 1

    cleaned = "".join(out)
    # Tidy spacing artifacts created by em-dash / middle-dot / emoji stripping,
    # while preserving leading indentation on each line (for Markdown lists/code).
    lines = cleaned.splitlines(keepends=True)
    fixed_lines: list[str] = []
    for line in lines:
        m = re.match(r"^([ \t]*)(.*)$", line, re.S)
        indent, rest = (m.group(1), m.group(2)) if m else ("", line)
        rest = re.sub(r" {2,}- {2,}", " - ", rest)
        rest = re.sub(r" +- +", " - ", rest)
        rest = re.sub(r"[ \t]{2,}", " ", rest)
        rest = re.sub(r" ([.,;:!?])", r"\1", rest)
        rest = re.sub(r"\( ", "(", rest)
        rest = re.sub(r" \)", ")", rest)
        fixed_lines.append(indent + rest)
    cleaned = "".join(fixed_lines)
    return cleaned, dict(stats)



# OOXML text parts to inspect/clean inside a .docx package.
_DOCX_TEXT_PART_RE = re.compile(
    r"^word/(?:document|header\d+|footer\d+|footnotes|endnotes|comments|charts/chart\d+)\.xml$",
    re.I,
)
# Text-bearing nodes. Regex keeps every other byte of the part identical, which
# matters: re-serialising with ElementTree drops unused namespace declarations
# that mc:Ignorable still names, and Word then reports unreadable content.
_TEXT_NODE_RE = re.compile(r"(<(w|a):t\b[^>]*>)(.*?)(</\2:t>)", re.S)


def _xml_unescape(s: str) -> str:
    return html.unescape(s)


def _xml_escape(s: str) -> str:
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _part_texts(xml: str) -> list[str]:
    return [_xml_unescape(m.group(3)) for m in _TEXT_NODE_RE.finditer(xml)]


def inspect_docx_chars(path: Path, *, allow_eszett: bool = False) -> dict:
    per_part: dict[str, dict] = {}
    total = 0
    combined_findings: dict[tuple[str, str], dict] = {}

    with zipfile.ZipFile(path, "r") as zf:
        for name in sorted(zf.namelist()):
            if not _DOCX_TEXT_PART_RE.match(name):
                continue
            xml = zf.read(name).decode("utf-8", errors="replace")
            joined = "\n".join(_part_texts(xml))
            report = inspect_string(joined, allow_eszett=allow_eszett)
            if report["total_issues"]:
                per_part[name] = report
                total += report["total_issues"]
                for f in report["findings"]:
                    key = (f["kind"], f["codepoint"])
                    if key not in combined_findings:
                        combined_findings[key] = dict(f)
                    else:
                        combined_findings[key]["count"] += f["count"]

    return {
        "path": str(path),
        "total_issues": total,
        "findings": sorted(combined_findings.values(), key=lambda x: (-x["count"], x["codepoint"])),
        "parts": per_part,
    }


def _clean_run_text(original: str, *, allow_eszett: bool, stats: Counter) -> str:
    cleaned, st = sanitize_string(original, allow_eszett=allow_eszett)
    # A run's edge spaces separate it from its neighbours; keep exactly one.
    if original[:1] == " " and cleaned and not cleaned.startswith(" "):
        cleaned = " " + cleaned
    if original[-1:] == " " and cleaned and not cleaned.endswith(" "):
        cleaned = cleaned + " "
    if cleaned != original:
        stats.update(st)
    return cleaned


def sanitize_docx_chars(src: Path, dest: Path, *, allow_eszett: bool = False) -> dict:
    """Sanitize all visible text nodes inside a .docx package."""
    total_stats: Counter[str] = Counter()
    parts_changed: list[str] = []

    dest.parent.mkdir(parents=True, exist_ok=True)
    tmp_fd, tmp_name = tempfile.mkstemp(suffix=".docx", dir=str(dest.parent))
    os.close(tmp_fd)
    tmp_path = Path(tmp_name)

    try:
        with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                raw = zin.read(info.filename)
                if _DOCX_TEXT_PART_RE.match(info.filename):
                    xml = raw.decode("utf-8")
                    changed = False

                    def repl(m: re.Match[str]) -> str:
                        nonlocal changed
                        open_tag, _prefix, inner, close_tag = m.groups()
                        original = _xml_unescape(inner)
                        cleaned = _clean_run_text(original, allow_eszett=allow_eszett, stats=total_stats)
                        if cleaned == original:
                            return m.group(0)
                        changed = True
                        if (cleaned[:1].isspace() or cleaned[-1:].isspace()) and "xml:space" not in open_tag:
                            open_tag = open_tag[:-1] + ' xml:space="preserve">'
                        return open_tag + _xml_escape(cleaned) + close_tag

                    new_xml = _TEXT_NODE_RE.sub(repl, xml)
                    if changed:
                        raw = new_xml.encode("utf-8")
                        parts_changed.append(info.filename)
                new_info = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                new_info.compress_type = zipfile.ZIP_DEFLATED
                zout.writestr(new_info, raw)
        os.replace(tmp_path, dest)
    except Exception:
        if tmp_path.exists():
            tmp_path.unlink()
        raise

    return {
        "input": str(src),
        "output": str(dest),
        "parts_changed": parts_changed,
        "stats": dict(total_stats),
        "changed": bool(parts_changed),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("path", type=Path, help="Input text/markdown or .docx file")
    parser.add_argument("-o", "--output", type=Path, help="Output file path")
    parser.add_argument("--in-place", action="store_true", help="Overwrite input file")
    parser.add_argument("--check", action="store_true", help="Audit only; exit 1 if any disallowed chars")
    parser.add_argument("--allow-eszett", action="store_true", help="Allow German sharp-s (ß/ẞ)")
    parser.add_argument("--json", action="store_true", help="Output JSON")
    args = parser.parse_args()

    if not args.path.is_file():
        print(f"not found: {args.path}", file=sys.stderr)
        return 2

    is_docx = args.path.suffix.lower() == ".docx"

    if args.check:
        if is_docx:
            report = inspect_docx_chars(args.path, allow_eszett=args.allow_eszett)
        else:
            text = args.path.read_text(encoding="utf-8")
            report = {"path": str(args.path), **inspect_string(text, allow_eszett=args.allow_eszett)}
        if args.json:
            print(json.dumps(report, indent=2, ensure_ascii=False))
        else:
            print(f"File: {args.path}")
            print(f"Disallowed characters: {report['total_issues']}")
            for f in report["findings"]:
                print(f"  - [{f['kind']}] {f['codepoint']} {f['name']} x{f['count']}")
        return 0 if report["total_issues"] == 0 else 1

    dest = args.path if args.in_place else (args.output or args.path.with_stem(args.path.stem + ".clean"))
    if is_docx:
        result = sanitize_docx_chars(args.path, dest, allow_eszett=args.allow_eszett)
    else:
        text = args.path.read_text(encoding="utf-8")
        cleaned, stats = sanitize_string(text, allow_eszett=args.allow_eszett)
        dest.parent.mkdir(parents=True, exist_ok=True)
        dest.write_text(cleaned, encoding="utf-8", newline="\n")
        result = {
            "input": str(args.path),
            "output": str(dest),
            "stats": stats,
            "changed": cleaned != text,
        }

    if args.json:
        print(json.dumps(result, indent=2, ensure_ascii=False))
    else:
        print(f"wrote {dest} changed={result['changed']} stats={result['stats']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
