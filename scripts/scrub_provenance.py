#!/usr/bin/env python3
"""Deep watermark, provenance, and forensic-trace scrubber for .docx files.

Combines vendor/watermarks-remover (embedded media EXIF/XMP/C2PA/PNG-text,
customXml, webextensions, docProps, Layer-A text) with an extra OOXML hygiene
pass (thumbnails, people.xml, comments, XML comments, forensic rsid/paraId
session hashes, AppVersion normalization, and strict character sanitization).

Usage:
  python scripts/scrub_provenance.py IN.docx [-o OUT.docx | --in-place]
         [--allow-eszett] [--keep-comments] [--json]
"""

from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
CLEAN_FILE = ROOT / "vendor" / "watermarks-remover" / "service" / "scripts" / "clean_file.py"
INSPECT_FILE = ROOT / "vendor" / "watermarks-remover" / "service" / "scripts" / "inspect_file.py"

sys.path.insert(0, str(Path(__file__).resolve().parent))
from sanitize_text import sanitize_docx_chars  # noqa: E402

_XML_COMMENT_RE = re.compile(r"<!--.*?-->", re.S)
_RSID_ATTR_RE = re.compile(r'\s+(?:w:rsid[A-Za-z]*|w14:paraId|w14:textId)="[^"]*"')
_RSIDS_BLOCK_RE = re.compile(r"<w:rsids\b.*?</w:rsids>|<w:rsids\b[^>]*/>", re.S)
_ATTACHED_TMPL_RE = re.compile(r"<w:attachedTemplate\b[^>]*/>")
_BACKGROUND_RE = re.compile(r"<w:background\b[^>]*/>|<w:background\b.*?</w:background>", re.S)
_VANISH_RUN_RE = re.compile(
    r"<w:r\b[^>]*>\s*<w:rPr>(?:(?!</w:rPr>).)*?<w:(?:vanish|webHidden)\b[^>]*/>.*?</w:r>",
    re.S,
)
_HIDDEN_DRAWING_RE = re.compile(
    r'<w:drawing\b[^>]*>(?:(?!</w:drawing>).)*?\bhidden="1".*?</w:drawing>',
    re.S,
)
_VML_WATERMARK_RE = re.compile(
    r"<w:pict\b[^>]*>(?:(?!</w:pict>).)*?(?:PowerPlusWaterMarkObject|WordPictureWatermark).*?</w:pict>",
    re.S | re.I,
)

_CORE_SCRUB_TAGS = (
    "dc:creator",
    "cp:lastModifiedBy",
    "dc:description",
    "cp:keywords",
    "dc:subject",
    "cp:category",
    "cp:contentStatus",
)
_APP_SCRUB_TAGS = (
    "Application",
    "Company",
    "Manager",
    "HyperlinkBase",
)

_DROP_COMMENT_PARTS = frozenset(
    {
        "word/comments.xml",
        "word/commentsextended.xml",
        "word/commentsids.xml",
        "word/commentsextensible.xml",
    }
)


def _blank_xml_tag(xml: str, tag: str) -> str:
    return re.sub(
        rf"(<{re.escape(tag)}\b[^>]*>).*?(</{re.escape(tag)}>)",
        r"\1\2",
        xml,
        flags=re.S | re.I,
    )


def _prune_rels(rels_xml: str, part_dir: str, existing_parts: set[str]) -> str:
    def keep_or_drop(m: re.Match[str]) -> str:
        rel = m.group(0)
        if 'TargetMode="External"' in rel:
            return rel
        t = re.search(r'Target="([^"]+)"', rel)
        if not t:
            return rel
        target = t.group(1)
        if target.startswith("/"):
            resolved = target.lstrip("/")
        elif part_dir:
            resolved = f"{part_dir}/{target}"
        else:
            resolved = target
        resolved = os.path.normpath(resolved).replace("\\", "/")
        return rel if resolved in existing_parts else ""

    return re.sub(r"<Relationship\b[^>]*/>", keep_or_drop, rels_xml)


def _deep_ooxml_hygiene(src: Path, dest: Path, *, keep_comments: bool) -> list[str]:
    actions: list[str] = []
    with zipfile.ZipFile(src, "r") as zin:
        entries = [
            (info, zin.read(info.filename))
            for info in zin.infolist()
            if not info.filename.endswith("/")
        ]

    kept: list[tuple[zipfile.ZipInfo, bytes]] = []
    for info, raw in entries:
        name = info.filename
        low = name.lower()

        if (
            low.startswith("docprops/thumbnail")
            or low == "word/people.xml"
            or low.startswith("word/ink/")
            or low.startswith("word/glossary/")
        ):
            actions.append(f"drop {name}")
            continue
        if not keep_comments and low in _DROP_COMMENT_PARTS:
            actions.append(f"drop {name}")
            continue

        if low.endswith(".xml"):
            text = raw.decode("utf-8", errors="replace")
            before = text

            # Strip XML comments (potential generator/LLM notes).
            text, n_cmt = _XML_COMMENT_RE.subn("", text)
            if n_cmt:
                actions.append(f"strip {n_cmt} XML comment(s) in {name}")

            # Strip forensic edit-session rsid/paraId attributes and Microsoft
            # Document Inspector hidden surfaces (vanished text, hidden drawings,
            # VML watermarks, document backgrounds, attached template paths).
            if low.startswith("word/") and not low.endswith(".rels"):
                text, n_rsid = _RSID_ATTR_RE.subn("", text)
                if n_rsid:
                    actions.append(f"strip {n_rsid} rsid/paraId attr(s) in {name}")
                text, n_van = _VANISH_RUN_RE.subn("", text)
                if n_van:
                    actions.append(f"strip {n_van} hidden/vanished text run(s) in {name}")
                text, n_hd = _HIDDEN_DRAWING_RE.subn("", text)
                if n_hd:
                    actions.append(f"strip {n_hd} invisible drawing object(s) in {name}")
                text, n_wm = _VML_WATERMARK_RE.subn("", text)
                if n_wm:
                    actions.append(f"strip {n_wm} VML watermark(s) in {name}")
                if n_van or n_hd or n_wm:
                    # Clean up empty runs/paragraphs left behind after stripping hidden elements
                    text = re.sub(r"<w:r\b[^>]*>(?:\s*<w:rPr>.*?</w:rPr>)?\s*</w:r>", "", text, flags=re.S)
                    if low == "word/document.xml":
                        text = re.sub(r"<w:p\b[^>]*>(?:\s*<w:pPr>(?:(?!</w:pPr>).)*?</w:pPr>)?\s*</w:p>", "", text, flags=re.S)
                if low == "word/document.xml":
                    text, n_bg = _BACKGROUND_RE.subn("", text)
                    if n_bg:
                        actions.append("strip w:background in word/document.xml")
                if low == "word/settings.xml":
                    text, n_rb = _RSIDS_BLOCK_RE.subn("", text)
                    if n_rb:
                        actions.append("strip w:rsids block in word/settings.xml")
                    text, n_at = _ATTACHED_TMPL_RE.subn("", text)
                    if n_at:
                        actions.append("strip w:attachedTemplate in word/settings.xml")

            # Clean docProps/core.xml.
            if low == "docprops/core.xml":
                for tag in _CORE_SCRUB_TAGS:
                    text = _blank_xml_tag(text, tag)
                text = re.sub(
                    r"(<cp:revision\b[^>]*>).*?(</cp:revision>)",
                    r"\g<1>1\g<2>",
                    text,
                    flags=re.S | re.I,
                )

            # Clean docProps/app.xml and normalize AppVersion to modern Word.
            if low == "docprops/app.xml":
                for tag in _APP_SCRUB_TAGS:
                    text = _blank_xml_tag(text, tag)
                text = re.sub(
                    r"(<TotalTime\b[^>]*>).*?(</TotalTime>)",
                    r"\g<1>0\g<2>",
                    text,
                    flags=re.S,
                )
                if "<AppVersion" in text:
                    text = re.sub(
                        r"(<AppVersion\b[^>]*>).*?(</AppVersion>)",
                        r"\g<1>16.0000\g<2>",
                        text,
                        flags=re.S,
                    )
                else:
                    text = text.replace("</Properties>", "<AppVersion>16.0000</AppVersion></Properties>")
                if "<Template" not in text:
                    text = text.replace("</Properties>", "<Template>Normal.dotm</Template></Properties>")

            if text != before:
                raw = text.encode("utf-8")

        kept.append((info, raw))

    existing = {info.filename for info, _ in kept}
    final: list[tuple[zipfile.ZipInfo, bytes]] = []
    for info, raw in kept:
        name = info.filename
        if name == "[Content_Types].xml":
            text = raw.decode("utf-8", errors="replace")

            def keep_override(m: re.Match[str]) -> str:
                part = m.group(1).lstrip("/")
                return m.group(0) if part in existing else ""

            new_text = re.sub(r'<Override\b[^>]*PartName="([^"]+)"[^>]*/>', keep_override, text)
            if new_text != text:
                raw = new_text.encode("utf-8")
        elif name.endswith(".rels"):
            text = raw.decode("utf-8", errors="replace")
            part_dir = "" if name == "_rels/.rels" else name.split("/_rels/", 1)[0]
            new_text = _prune_rels(text, part_dir, existing)
            if new_text != text:
                raw = new_text.encode("utf-8")
        final.append((info, raw))

    dest.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(suffix=".docx", dir=str(dest.parent))
    os.close(fd)
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for info, raw in final:
                zout.writestr(info.filename, raw)
        os.replace(tmp, dest)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)

    return actions


def scrub_docx(
    src: Path,
    dest: Path,
    *,
    allow_eszett: bool = False,
    keep_comments: bool = False,
) -> dict:
    dest.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="df-scrub-") as td:
        step1 = Path(td) / "step1.docx"
        step2 = Path(td) / "step2.docx"

        # Pass 1: vendor watermarks-remover (media EXIF/XMP/C2PA/PNG-tEXt,
        # customXml, webextensions, docProps, Layer-A text).
        proc = subprocess.run(
            [sys.executable, str(CLEAN_FILE), str(src), "-o", str(step1), "--json"],
            capture_output=True,
            text=True,
            cwd=ROOT,
        )
        vendor_report = {}
        if proc.stdout.strip():
            try:
                vendor_report = json.loads(proc.stdout)
            except json.JSONDecodeError:
                vendor_report = {"raw": proc.stdout.strip()}
        if not step1.is_file():
            raise RuntimeError(f"clean_file.py failed (exit {proc.returncode}): {proc.stderr.strip()}")

        # Pass 2: deep OOXML hygiene (thumbnails, people, comments, XML comments,
        # rsid/paraId, core/app normalization).
        hygiene_actions = _deep_ooxml_hygiene(step1, step2, keep_comments=keep_comments)

        # Pass 3: strict character/sharp-s/invisible/homoglyph sanitization.
        char_report = sanitize_docx_chars(step2, dest, allow_eszett=allow_eszett)

    # Verification pass via inspect_file.py
    verify_proc = subprocess.run(
        [sys.executable, str(INSPECT_FILE), str(dest), "--json"],
        capture_output=True,
        text=True,
        cwd=ROOT,
    )
    verify_report = {}
    if verify_proc.stdout.strip():
        try:
            verify_report = json.loads(verify_proc.stdout)
        except json.JSONDecodeError:
            verify_report = {"raw": verify_proc.stdout.strip()}

    return {
        "input": str(src),
        "output": str(dest),
        "vendor_actions": vendor_report.get("actions", []),
        "hygiene_actions": hygiene_actions,
        "char_stats": char_report.get("stats", {}),
        "post_inspect": {
            "exit_code": verify_proc.returncode,
            "has_c2pa": verify_report.get("has_c2pa"),
            "has_ai_metadata": verify_report.get("has_ai_metadata"),
            "suspicious_total": verify_report.get("suspicious_total", 0),
            "findings": verify_report.get("findings", []),
        },
    }


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("file", type=Path)
    ap.add_argument("-o", "--output", type=Path)
    ap.add_argument("--in-place", action="store_true")
    ap.add_argument("--allow-eszett", action="store_true")
    ap.add_argument("--keep-comments", action="store_true")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()

    if not args.file.is_file():
        print(f"not found: {args.file}", file=sys.stderr)
        return 2

    dest = args.file if args.in_place else (args.output or args.file.with_stem(args.file.stem + ".scrubbed"))
    report = scrub_docx(
        args.file,
        dest,
        allow_eszett=args.allow_eszett,
        keep_comments=args.keep_comments,
    )
    if args.json:
        print(json.dumps(report, indent=2, ensure_ascii=False))
    else:
        pi = report["post_inspect"]
        print(
            f"scrubbed: {dest} (c2pa={pi['has_c2pa']} ai_meta={pi['has_ai_metadata']} "
            f"layer_a={pi['suspicious_total']} findings={len(pi['findings'])})"
        )
    return 0 if report["post_inspect"]["exit_code"] == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
