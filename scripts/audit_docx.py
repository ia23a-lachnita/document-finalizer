#!/usr/bin/env python3
"""Strict 6-pillar quality, register & provenance audit for finalized .docx files.

Release-gate pillars (all 6 must pass):
  1. OOXML validity (`docx validate`)
  2. Word-native formatting (any style or preset Word ships, tables with a Word
     table design, Word gallery blocks such as cover pages keep their own look,
     no direct fonts/colors/shading elsewhere, no skipped headings, no empty
     spacer paragraphs, no manual bullets, visuals within margins, theme-font
     charts, footer with a PAGE field, compat 15)
  3. Character & sharp-s hygiene (0 sharp s, 0 niche Unicode, 0 invisible chars,
     0 exotic spaces, 0 homoglyphs across body, headers, footers, notes, charts)
  4. Zero watermark & provenance traces (inspect_file.py clean, no customXml,
     no webextensions, clean docProps, no embedded media metadata, no generator
     markers, no unaccepted tracked changes, no Document Inspector hidden data)
  5. Hyperlinks & bookmarks (`check_links.py`)
  6. Written-register hygiene (`check_register.py`: no spoken/colloquial drift
     in formal/policy/academic prose; optional diff against source via --against)

Advisory diagnostics (reported, not a hard release gate unless --strict-writing):
  - `writing_signals` (`score.mjs`: avoid-ai-writing, sloptrim, local neural ensemble)

Usage:
  python scripts/audit_docx.py OUT.docx [--json] [--check-http] [--allow-eszett]
         [--register formal|standard|casual] [--against SOURCE]
         [--skip-scores] [--skip-neural] [--strict-writing]
"""

from __future__ import annotations

import argparse
import html
import json
import os
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
INSPECT_FILE = ROOT / "vendor" / "watermarks-remover" / "service" / "scripts" / "inspect_file.py"
CHECK_LINKS = ROOT / "scripts" / "check_links.py"
SCORE_MJS = ROOT / "scripts" / "score.mjs"

sys.path.insert(0, str(Path(__file__).resolve().parent))
from check_register import check_file as check_register_file  # noqa: E402
from sanitize_text import inspect_docx_chars  # noqa: E402

# Every style and preset Word itself ships (Heading 1, Intense Quote, Grid Table
# 4 Accent 1, List Table 6 Colorful, Table Classic 1, ...), by w:name, from the
# latent style list Word 365 writes into each document. Any of these is native.
WORD_BUILTIN_STYLE_NAMES = frozenset(
    line.strip().lower()
    for line in (Path(__file__).resolve().parent / "word_builtin_styles.txt").read_text(encoding="utf-8").splitlines()
    if line.strip() and not line.startswith("#")
)
# "Normal Table" is a table with no design at all: raw grid-less cells.
RAW_TABLE_STYLE_NAMES = frozenset({"normal table"})
# Word's own building-block galleries (Insert > Cover Page, Page Number, Table of
# Contents, Header, Footer, Text Box, ...). Their formatting ships with Word.
# Quick Parts / AutoText / custom galleries hold user content and stay checked.
NATIVE_GALLERY_BLOCKS = frozenset(
    {
        "Cover Pages",
        "Table of Contents",
        "Bibliographies",
        "Equations",
        "Headers",
        "Footers",
        "Text Boxes",
        "Watermarks",
        "Tables",
        "Page Numbers",
        "Page Numbers (Top of Page)",
        "Page Numbers (Bottom of Page)",
        "Page Numbers (Margins)",
    }
)


def is_word_builtin_style_name(name: str | None) -> bool:
    return bool(name) and name.strip().lower() in WORD_BUILTIN_STYLE_NAMES


def parse_style_defs(styles_xml: str) -> dict[str, dict]:
    """styleId -> {type, name, custom, link} for every style in styles.xml."""
    defs: dict[str, dict] = {}
    for m in re.finditer(r"<w:style\b([^>]*)>(.*?)</w:style>", styles_xml, re.S):
        sid = re.search(r'w:styleId="([^"]+)"', m.group(1))
        if not sid:
            continue
        typ = re.search(r'w:type="([^"]+)"', m.group(1))
        name = re.search(r'<w:name w:val="([^"]+)"', m.group(2))
        link = re.search(r'<w:link w:val="([^"]+)"', m.group(2))
        defs[sid.group(1)] = {
            "type": typ.group(1) if typ else "paragraph",
            "name": html.unescape(name.group(1)) if name else None,
            "custom": 'w:customStyle="1"' in m.group(1),
            "link": link.group(1) if link else None,
        }
    return defs


def is_native_style(style_id: str, defs: dict[str, dict]) -> bool:
    """A Word built-in style or preset, or the character half Word links to one
    (e.g. "Heading 1 Char"). A user-made style is not native."""
    d = defs.get(style_id)
    if d is None:
        return False
    if not d["custom"] and is_word_builtin_style_name(d["name"]):
        return True
    if d["type"] == "character" and d["link"]:
        base = defs.get(d["link"])
        return bool(base) and base["link"] == style_id and not base["custom"] and is_word_builtin_style_name(base["name"])
    return False


def strip_native_gallery_blocks(xml: str) -> str:
    """Remove whole <w:sdt> blocks that hold a native Word gallery item.

    Only blocks whose docPartGallery is listed in NATIVE_GALLERY_BLOCKS are
    removed, so direct formatting anywhere else in the body is still reported.
    """
    out, pos = [], 0
    for m in re.finditer(r'<w:docPartGallery w:val="([^"]+)"/>', xml):
        if m.group(1) not in NATIVE_GALLERY_BLOCKS or m.start() < pos:
            continue
        start = xml.rfind("<w:sdt>", pos, m.start())
        if start < 0:
            continue
        depth, end = 0, None
        for t in re.finditer(r"<w:sdt>|</w:sdt>", xml[start:]):
            depth += 1 if t.group(0) == "<w:sdt>" else -1
            if depth == 0:
                end = start + t.end()
                break
        if end is None:
            continue
        out.append(xml[pos:start])
        pos = end
    out.append(xml[pos:])
    return "".join(out)

MEDIA_AND_META_FORBIDDEN_MARKERS = (
    b"c2pa",
    b"jumb",
    b"trainedalgorithmicmedia",
    b"openai",
    b"chatgpt",
    b"anthropic",
    b"claude",
    b"gemini",
    b"synthid",
    b"midjourney",
    b"dall-e",
    b"stable diffusion",
    b"comfyui",
    b"automatic1111",
    b"pandoc",
    b"python-docx",
    b"bun-docx",
)

MANUAL_BULLET_RE = re.compile(r"^\s*(?:[-*+]\s+\S|\u2022\s*\S)")


def find_exe(name: str) -> str:
    for directory in os.environ.get("PATH", "").split(os.pathsep):
        for cand in (f"{name}.cmd", f"{name}.exe", f"{name}.bat", name):
            p = Path(directory) / cand
            if p.is_file():
                return str(p)
    return shutil.which(name) or name


def run_cmd(cmd: list[str]) -> subprocess.CompletedProcess[str]:
    exe = cmd[0].lower()
    if os.name == "nt" and exe.endswith((".cmd", ".bat")):
        cmd = ["cmd", "/c", *cmd]
    return subprocess.run(cmd, capture_output=True, text=True, cwd=ROOT)


def _strip_tables(body: str) -> str:
    return re.sub(r"<w:tbl\b[^>]*>.*?</w:tbl>", "", body, flags=re.S)


def audit_formatting(path: Path, *, require_footer: bool) -> list[str]:
    errors: list[str] = []
    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        if "word/document.xml" not in names or "word/styles.xml" not in names or "word/settings.xml" not in names:
            return ["missing required OOXML part (document.xml, styles.xml, or settings.xml)"]

        doc_xml = zf.read("word/document.xml").decode("utf-8", errors="replace")
        styles_xml = zf.read("word/styles.xml").decode("utf-8", errors="replace")
        settings_xml = zf.read("word/settings.xml").decode("utf-8", errors="replace")

        # 1. compatibilityMode == 15
        cm = re.search(r'<w:compatSetting\b[^>]*w:name="compatibilityMode"[^>]*w:val="(\d+)"', settings_xml)
        if not cm or cm.group(1) != "15":
            errors.append(f"compatibilityMode is {cm.group(1) if cm else 'missing'} (expected 15)")

        # 2. Native Word styles only: any style or preset Word ships (by name),
        #    defined in styles.xml; user-made styles fail
        style_defs = parse_style_defs(styles_xml)
        used_p = sorted(set(re.findall(r'<w:pStyle\s+w:val="([^"]+)"', doc_xml)))
        used_r = sorted(set(re.findall(r'<w:rStyle\s+w:val="([^"]+)"', doc_xml)))
        used_t = sorted(set(re.findall(r'<w:tblStyle\s+w:val="([^"]+)"', doc_xml)))

        for kind, used in (("paragraph", used_p), ("character", used_r), ("table", used_t)):
            for st in used:
                if st not in style_defs:
                    errors.append(f"{kind} style referenced but undefined in styles.xml: {st}")
                elif not is_native_style(st, style_defs):
                    errors.append(f"non-built-in {kind} style used: {st}")

        # 3. Direct formatting leaks in runs & paragraphs (a native gallery cover
        #    page keeps the formatting Word ships with it; nothing else is exempt)
        body_xml = strip_native_gallery_blocks(doc_xml)
        run_rprs = re.findall(r"(?<=<w:r>)<w:rPr>(.*?)</w:rPr>", body_xml, re.S)
        if any("<w:rFonts" in r for r in run_rprs):
            errors.append("direct custom font (w:rFonts) found in document body runs")
        if any("<w:color" in r for r in run_rprs):
            errors.append("direct custom color (w:color) found in document body runs")
        if any("<w:highlight" in r for r in run_rprs):
            errors.append("direct highlight (w:highlight) found in document body runs")
        if any("<w:shd" in r for r in run_rprs):
            errors.append("direct run shading (w:shd) found in document body runs")
        if any("<w:sz " in r or "<w:szCs " in r for r in run_rprs):
            errors.append("direct font size (w:sz) found in document body runs")

        pprs = re.findall(r"<w:pPr>(.*?)</w:pPr>", body_xml, re.S)
        if any("<w:shd" in p for p in pprs):
            errors.append("direct paragraph shading (w:shd) found in document body")
        if any("<w:pBdr" in p for p in pprs):
            errors.append("direct paragraph border (w:pBdr) found in document body")

        # 4. Tables: any Word table design (Table Grid or a preset such as Grid
        #    Table 4 Accent 1), not the raw "Normal Table"; no direct borders or
        #    shading on top of it; cantSplit, tblHeader
        tables = re.findall(r"<w:tbl\b[^>]*>.*?</w:tbl>", body_xml, re.S)
        for idx, tbl in enumerate(tables, 1):
            ts = re.search(r'<w:tblStyle w:val="([^"]+)"/>', tbl)
            tdef = style_defs.get(ts.group(1)) if ts else None
            if (
                not ts
                or not is_native_style(ts.group(1), style_defs)
                or (tdef["name"] or "").lower() in RAW_TABLE_STYLE_NAMES
            ):
                errors.append(f"table {idx}: no Word table design (Table Grid or a Word table preset)")
            if "<w:tblBorders>" in tbl:
                errors.append(f"table {idx}: direct w:tblBorders override present")
            if "<w:tcBorders>" in tbl:
                errors.append(f"table {idx}: direct w:tcBorders override present")
            if re.search(r"<w:shd\b", tbl):
                errors.append(f"table {idx}: direct cell/table shading (w:shd) present")
            rows = re.findall(r"<w:tr\b[^>]*>.*?</w:tr>", tbl, re.S)
            if len(rows) >= 2 and "<w:tblHeader" not in rows[0]:
                errors.append(f"table {idx}: multi-row table missing repeating w:tblHeader on header row")
            if any("<w:cantSplit" not in row for row in rows):
                errors.append(f"table {idx}: row(s) missing w:cantSplit")

        # 5. Skipped heading levels, empty spacer paragraphs, manual bullets
        body_m = re.search(r"<w:body>(.*)</w:body>", doc_xml, re.S)
        body = body_m.group(1) if body_m else ""
        top_no_tbl = _strip_tables(body)
        paras = re.findall(r"<w:p\b[^>]*>.*?</w:p>|<w:p/>", top_no_tbl, re.S)

        last_hlvl = 0
        empty_count = 0
        manual_bullets = 0
        for p in paras:
            st_m = re.search(r'<w:pStyle w:val="([^"]+)"', p)
            st = st_m.group(1) if st_m else "Normal"
            text = html.unescape("".join(re.findall(r"<w:t\b[^>]*>(.*?)</w:t>", p, re.S)))
            if re.fullmatch(r"Heading[1-9]", st):
                lvl = int(st[-1])
                if last_hlvl > 0 and lvl > last_hlvl + 1:
                    errors.append(f"skipped heading level: Heading{last_hlvl} -> Heading{lvl} ({text.strip()[:40]!r})")
                last_hlvl = lvl
            if not text.strip() and not re.search(
                r"<w:(?:drawing|pict|object|fldChar|fldSimple|sectPr|br|tab|sym|bookmarkStart)\b", p
            ):
                empty_count += 1
            if st == "Normal" and "<w:numPr>" not in p and MANUAL_BULLET_RE.match(text):
                manual_bullets += 1
        if empty_count:
            errors.append(f"{empty_count} empty spacer paragraph(s) found in body")
        if manual_bullets:
            errors.append(f"{manual_bullets} manual bullet paragraph(s) found in Normal style")

        # 6. Drawings within printable width
        pg_sz = re.search(r'<w:pgSz\b[^>]*\bw:w="(\d+)"', doc_xml)
        pg_mar = re.search(r'<w:pgMar\b[^>]*\bw:left="(\d+)"[^>]*\bw:right="(\d+)"', doc_xml)
        if not pg_mar:
            pg_mar = re.search(r'<w:pgMar\b[^>]*\bw:right="(\d+)"[^>]*\bw:left="(\d+)"', doc_xml)
        if pg_sz and pg_mar:
            printable_emu = (int(pg_sz.group(1)) - int(pg_mar.group(1)) - int(pg_mar.group(2))) * 635
            for idx, ext in enumerate(re.finditer(r'<wp:extent\b[^>]*\bcx="(\d+)"', doc_xml), 1):
                if int(ext.group(1)) > printable_emu + 20000:
                    errors.append(f"visual {idx}: width {ext.group(1)} EMU exceeds printable width {printable_emu} EMU")

        # 7. Embedded charts use theme fonts only
        for chart in sorted(n for n in names if re.match(r"^word/charts/chart\d+\.xml$", n, re.I)):
            cxml = zf.read(chart).decode("utf-8", errors="replace")
            custom_fonts = [
                f for f in re.findall(r'<a:latin\b[^>]*\btypeface="([^"]+)"', cxml) if not f.startswith("+m")
            ]
            if custom_fonts:
                errors.append(f"{chart}: custom chart font(s) {sorted(set(custom_fonts))}")

        # 8. Native footer with a real PAGE field (any layout: "3", "3 | Page",
        #    "Page 3 of 9"); a typed page number does not count
        if require_footer:
            footer_parts = [n for n in names if re.match(r"^word/footer\d+\.xml$", n, re.I)]
            if not footer_parts or "<w:footerReference" not in doc_xml:
                errors.append("missing native footer reference")
            else:
                all_footer = "".join(zf.read(f).decode("utf-8", errors="replace") for f in footer_parts)
                if not re.search(r'(?:<w:instrText[^>]*>|w:instr=")\s*PAGE\b', all_footer):
                    errors.append("footer missing native PAGE field")

    return errors


def audit_provenance(path: Path, *, allow_word_rsids: bool = False) -> list[str]:
    errors: list[str] = []

    # 1. vendor inspect_file.py
    proc = run_cmd([sys.executable, str(INSPECT_FILE), str(path), "--json"])
    try:
        insp = json.loads(proc.stdout)
    except json.JSONDecodeError:
        errors.append(f"inspect_file.py failed to parse JSON (exit {proc.returncode})")
        insp = {}
    if insp.get("has_c2pa"):
        errors.append("inspect_file.py detected C2PA metadata")
    if insp.get("has_ai_metadata"):
        errors.append(f"inspect_file.py detected AI metadata: {insp.get('findings')}")
    if insp.get("suspicious_total", 0):
        errors.append(f"inspect_file.py detected {insp['suspicious_total']} Layer-A invisible/exotic char(s)")
    if insp.get("findings"):
        errors.append(f"inspect_file.py findings: {insp['findings']}")

    # 2. Package-level forensic checks
    with zipfile.ZipFile(path, "r") as zf:
        names = zf.namelist()
        for n in names:
            low = n.lower()
            if low.startswith("customxml/"):
                errors.append(f"forbidden customXml part: {n}")
            elif low.startswith("word/webextensions/"):
                errors.append(f"forbidden webextension part: {n}")
            elif low == "docprops/custom.xml":
                errors.append("forbidden docProps/custom.xml present")
            elif low.startswith("docprops/thumbnail"):
                errors.append(f"forbidden thumbnail part: {n}")
            elif low == "word/people.xml":
                errors.append("forbidden word/people.xml present")
            elif low.startswith("word/ink/"):
                errors.append(f"forbidden ink annotation part: {n}")
            elif low.startswith("word/glossary/"):
                errors.append(f"forbidden glossary part: {n}")

        if "docProps/core.xml" in names:
            core = zf.read("docProps/core.xml").decode("utf-8", errors="replace")
            for tag in ("dc:creator", "cp:lastModifiedBy", "dc:description", "cp:keywords", "dc:subject", "cp:category"):
                m = re.search(rf"<{tag}\b[^>]*>(.*?)</{tag}>", core, re.S | re.I)
                if m and m.group(1).strip():
                    errors.append(f"docProps/core.xml non-empty {tag}: {m.group(1).strip()!r}")

        if "docProps/app.xml" in names:
            app = zf.read("docProps/app.xml").decode("utf-8", errors="replace")
            for tag in ("Application", "Company", "Manager", "HyperlinkBase"):
                m = re.search(rf"<{tag}\b[^>]*>(.*?)</{tag}>", app, re.S | re.I)
                if m and m.group(1).strip():
                    errors.append(f"docProps/app.xml non-empty {tag}: {m.group(1).strip()!r}")
            av = re.search(r"<AppVersion\b[^>]*>(.*?)</AppVersion>", app, re.S)
            if av and av.group(1).strip() == "1.0":
                errors.append("docProps/app.xml has synthetic generator AppVersion 1.0")

        # Unaccepted tracked changes & XML comments & forensic rsids
        for n in names:
            low = n.lower()
            raw = zf.read(n)
            if low.endswith(".xml"):
                txt = raw.decode("utf-8", errors="replace")
                if "<!--" in txt:
                    errors.append(f"{n}: contains XML comment(s)")
                if low == "word/document.xml" and re.search(r"<w:(?:ins|del)\b", txt):
                    errors.append("word/document.xml contains unaccepted tracked changes (w:ins/w:del)")
                if low.startswith("word/") and not low.endswith(".rels"):
                    if re.search(r"<w:(?:vanish|webHidden)\b", txt):
                        errors.append(f"{n}: contains Microsoft Document Inspector hidden text (w:vanish/w:webHidden)")
                    if re.search(r'<w:drawing\b[^>]*>(?:(?!</w:drawing>).)*?\bhidden="1"', txt, re.S):
                        errors.append(f"{n}: contains invisible drawing object (hidden=\"1\")")
                    if re.search(r"PowerPlusWaterMarkObject|WordPictureWatermark", txt, re.I):
                        errors.append(f"{n}: contains VML background watermark")
                if not allow_word_rsids and low.startswith("word/") and re.search(r'\bw:rsid[A-Za-z]*="', txt):
                    errors.append(f"{n}: contains forensic w:rsid* attribute(s)")

            # Binary/text scan of docProps/* and word/media/* for generator/AI markers
            if low.startswith(("docprops/", "word/media/")):
                blob_low = raw.lower()
                for marker in MEDIA_AND_META_FORBIDDEN_MARKERS:
                    if marker in blob_low:
                        errors.append(f"{n}: contains provenance/generator marker {marker.decode('ascii')!r}")

    return errors


def audit_docx(
    path: Path,
    *,
    allow_eszett: bool = False,
    allow_word_rsids: bool = False,
    require_footer: bool = True,
    check_http: bool = False,
    register: str = "formal",
    against: Path | None = None,
    skip_scores: bool = False,
    skip_neural: bool = False,
    strict_writing: bool = False,
    max_aaw: int = 15,
    max_sloptrim: int = 20,
    max_neural: float = 35.0,
) -> dict:
    pillars: dict[str, dict] = {}

    # 1. docx validate
    docx_exe = find_exe("docx")
    val = run_cmd([docx_exe, "validate", str(path)])
    pillars["validation"] = {
        "ok": val.returncode == 0,
        "detail": (val.stdout or val.stderr).strip(),
    }

    # 2. Word-native formatting
    fmt_errors = audit_formatting(path, require_footer=require_footer)
    pillars["word_native_formatting"] = {
        "ok": len(fmt_errors) == 0,
        "errors": fmt_errors,
    }

    # 3. Character & sharp-s hygiene
    chars = inspect_docx_chars(path, allow_eszett=allow_eszett)
    pillars["character_hygiene"] = {
        "ok": chars["total_issues"] == 0,
        "total_issues": chars["total_issues"],
        "findings": chars["findings"],
    }

    # 4. Zero watermarks & provenance
    prov_errors = audit_provenance(path, allow_word_rsids=allow_word_rsids)
    pillars["provenance_clean"] = {
        "ok": len(prov_errors) == 0,
        "errors": prov_errors,
    }

    # 5. Hyperlinks & bookmarks
    link_cmd = [sys.executable, str(CHECK_LINKS), str(path)]
    if check_http:
        link_cmd.append("--http")
    lnk = run_cmd(link_cmd)
    pillars["hyperlinks"] = {
        "ok": lnk.returncode == 0,
        "detail": (lnk.stdout or lnk.stderr).strip().splitlines()[-1] if (lnk.stdout or lnk.stderr).strip() else "",
    }

    # 6. Written-register hygiene (deterministic guard against spoken-speech drift)
    reg = check_register_file(path, register=register, against=against)
    pillars["register_hygiene"] = {
        "ok": reg["ok"],
        "language": reg["language"],
        "register": reg["register"],
        "diffMode": reg["diffMode"],
        "errorCount": reg["errorCount"],
        "reviewCount": reg["reviewCount"],
        "errors": [
            f"{e['rule']} @ {e['location']}: {e['match']!r} ({e['message']})"
            for e in reg["errors"]
        ],
        "reviews": [
            f"{r['rule']} @ {r['location']}: {r['match']!r} ({r['message']})"
            for r in reg["reviews"]
        ],
    }

    # Advisory writing diagnostics (regex + local multilingual neural ensemble).
    # Kept advisory by default to avoid Goodhart overfitting into spoken slang;
    # pass --strict-writing only when explicitly gating on numeric thresholds.
    if skip_scores:
        pillars["writing_signals"] = {"ok": True, "advisory": True, "skipped": True}
    else:
        node_exe = find_exe("node")
        score_cmd = [node_exe, str(SCORE_MJS), str(path)]
        if skip_neural:
            score_cmd.append("--no-neural")
        sc = run_cmd(score_cmd)
        try:
            scores = json.loads(sc.stdout)
        except json.JSONDecodeError:
            scores = {"error": (sc.stderr or sc.stdout).strip()[:300]}
        aaw = (scores.get("avoidAiWriting") or {}).get("score")
        st = (scores.get("sloptrim") or {}).get("score")
        neural = scores.get("neural") or {}
        neural_prob = neural.get("aiProbability")
        thresholds_met = (
            isinstance(aaw, (int, float))
            and aaw <= max_aaw
            and isinstance(st, (int, float))
            and st <= max_sloptrim
        )
        if not skip_neural and isinstance(neural_prob, (int, float)):
            thresholds_met = thresholds_met and (neural_prob <= max_neural)
        pillars["writing_signals"] = {
            "ok": thresholds_met if strict_writing else True,
            "advisory": not strict_writing,
            "thresholdsMet": thresholds_met,
            "avoidAiWriting": scores.get("avoidAiWriting"),
            "sloptrim": scores.get("sloptrim"),
            "neural": neural,
            "referenceTargets": {
                "avoidAiWriting": f"<= {max_aaw}",
                "sloptrim": f"<= {max_sloptrim}",
                "neural": f"<= {max_neural}% (advisory)",
            },
        }

    overall_ok = all(p["ok"] for p in pillars.values())
    return {
        "file": str(path),
        "ok": overall_ok,
        "pillars": pillars,
    }


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("docx", type=Path)
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--check-http", action="store_true")
    ap.add_argument("--allow-eszett", action="store_true")
    ap.add_argument("--allow-word-rsids", action="store_true")
    ap.add_argument("--no-footer-check", action="store_true")
    ap.add_argument("--register", choices=("formal", "standard", "casual"), default="formal")
    ap.add_argument("--against", type=Path, default=None, help="Optional source doc for diff-based register check")
    ap.add_argument("--skip-scores", action="store_true")
    ap.add_argument("--skip-neural", action="store_true")
    ap.add_argument("--strict-writing", action="store_true", help="Gate release on numeric detector thresholds")
    ap.add_argument("--max-aaw", type=int, default=15)
    ap.add_argument("--max-sloptrim", type=int, default=20)
    ap.add_argument("--max-neural", type=float, default=35.0)
    args = ap.parse_args()

    if not args.docx.is_file():
        print(f"not found: {args.docx}", file=sys.stderr)
        return 2
    if args.against is not None and not args.against.is_file():
        print(f"source not found: {args.against}", file=sys.stderr)
        return 2

    report = audit_docx(
        args.docx,
        allow_eszett=args.allow_eszett,
        allow_word_rsids=args.allow_word_rsids,
        require_footer=not args.no_footer_check,
        check_http=args.check_http,
        register=args.register,
        against=args.against,
        skip_scores=args.skip_scores,
        skip_neural=args.skip_neural,
        strict_writing=args.strict_writing,
        max_aaw=args.max_aaw,
        max_sloptrim=args.max_sloptrim,
        max_neural=args.max_neural,
    )

    if args.json:
        print(json.dumps(report, indent=2, ensure_ascii=False))
    else:
        print(f"Audit: {args.docx}")
        for name, data in report["pillars"].items():
            if data.get("advisory"):
                tag = "INFO"
            else:
                tag = "PASS" if data["ok"] else "FAIL"
            print(f"  [{tag}] {name}")
            for err in data.get("errors", []):
                print(f"         - {err}")
            for rev in data.get("reviews", [])[:5]:
                print(f"         ~ [review] {rev}")
            for f in data.get("findings", [])[:10]:
                print(f"         - [{f['kind']}] {f['codepoint']} {f['name']} x{f['count']}")
            if name == "writing_signals" and not data.get("skipped"):
                aaw = data.get("avoidAiWriting") or {}
                st = data.get("sloptrim") or {}
                neu = data.get("neural") or {}
                print(
                    f"         avoid-ai-writing={aaw.get('score')} ({aaw.get('label')}), "
                    f"sloptrim={st.get('score')} ({st.get('band')})"
                )
                if isinstance(neu.get("aiProbability"), (int, float)):
                    cov = ""
                    if neu.get("tokensEvaluated") and neu.get("totalTokens"):
                        cov = f" cov={neu.get('tokensEvaluated')}/{neu.get('totalTokens')}tok"
                    print(
                        f"         neural={neu.get('aiProbability')}% ({neu.get('band')}) "
                        f"lang={neu.get('language')} words={neu.get('words')}{cov} votes={neu.get('votes')}"
                    )
        print("\nOVERALL:", "PASS" if report["ok"] else "FAIL")
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
