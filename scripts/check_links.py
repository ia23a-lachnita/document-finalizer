"""Check hyperlinks and external relationships in a .docx package.

Usage:
  python scripts/check_links.py FILE.docx
  python scripts/check_links.py FILE.docx --http
  python scripts/check_links.py FILE.docx --http --timeout 30

Without --http this is a structural check: every w:hyperlink must have a
relationship, every external relationship must be used, and no target may be
empty. With --http it also follows each URL and reports the status. A 403/429 is
reported as a warning, not a failure: anti-bot pages are common and do not mean
the link is dead. 404/410 are failures.
"""

from __future__ import annotations

import argparse
import html
import re
import ssl
import sys
import urllib.error
import urllib.request
import zipfile
from pathlib import Path, PurePosixPath

try:
    import certifi
    SSL_CONTEXT = ssl.create_default_context(cafile=certifi.where())
except Exception:
    SSL_CONTEXT = ssl.create_default_context()

HYPERLINK_RE = re.compile(r"<w:hyperlink\b([^>]*)>(.*?)</w:hyperlink>", re.S)
TEXT_RE = re.compile(r"<w:t[^>]*>(.*?)</w:t>", re.S)
REL_RE = re.compile(r"<Relationship\b[^>]*/>")
ATTR_RE = re.compile(r'\b([A-Za-z:]+)="([^"]*)"')


def attributes(tag: str) -> dict[str, str]:
    return {key: html.unescape(value) for key, value in ATTR_RE.findall(tag)}


def rels_name(part: str) -> str:
    path = PurePosixPath(part)
    return str(path.parent / "_rels" / f"{path.name}.rels")


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("docx", type=Path)
    parser.add_argument("--http", action="store_true", help="follow and test each URL")
    parser.add_argument("--timeout", type=int, default=20)
    args = parser.parse_args()

    if not args.docx.is_file():
        print(f"[FAIL] not a file: {args.docx}", file=sys.stderr)
        return 1

    errors: list[str] = []
    warnings: list[str] = []
    checked: list[tuple[str, str, str]] = []

    with zipfile.ZipFile(args.docx) as archive:
        names = set(archive.namelist())
        rels_cache: dict[str, dict[str, dict[str, str]]] = {}

        for part in sorted(name for name in names if name.startswith("word/") and name.endswith(".xml")):
            if "/_rels/" in part:
                continue
            xml = archive.read(part).decode("utf-8")
            links = list(HYPERLINK_RE.finditer(xml))
            rels_part = rels_name(part)
            if not links and rels_part not in names:
                continue

            if links and rels_part not in names:
                errors.append(f"{part}: hyperlinks found but {rels_part} is missing")
                continue

            if rels_part not in rels_cache:
                rels_xml = archive.read(rels_part).decode("utf-8")
                rels_cache[rels_part] = {
                    attrs.get("Id", ""): attrs
                    for tag in REL_RE.findall(rels_xml)
                    if (attrs := attributes(tag))
                }
            rels = rels_cache[rels_part]

            bookmarks = set(re.findall(r'<w:bookmarkStart\b[^>]*\bw:name="([^"]+)"', xml))

            for link in links:
                attrs = attributes(link.group(1))
                rid = attrs.get("r:id", "")
                anchor = attrs.get("w:anchor", "")
                text = html.unescape("".join(TEXT_RE.findall(link.group(2)))).strip()
                if not rid:
                    if anchor:
                        if anchor not in bookmarks:
                            errors.append(f"{part}: internal link to missing bookmark {anchor!r} ({text!r})")
                        else:
                            checked.append((part, text, f"#{anchor}"))
                        continue
                    errors.append(f"{part}: w:hyperlink without r:id or w:anchor ({text!r})")
                    continue
                rel = rels.get(rid)
                if not rel:
                    errors.append(f"{part}: {rid} has no relationship ({text!r})")
                    continue
                target = rel.get("Target", "").strip()
                if not target:
                    errors.append(f"{part}: {rid} has an empty target ({text!r})")
                    continue
                checked.append((part, text, target))

            for rid, rel in rels.items():
                if rel.get("TargetMode") == "External" and f'="{rid}"' not in xml:
                    errors.append(f"{rels_part}: unused external relationship {rid} -> {rel.get('Target', '')}")

    print(f"Package: {args.docx}")
    print(f"Hyperlinks: {len(checked)}")
    for index, (part, text, target) in enumerate(checked, 1):
        print(f"  {index:2}. {target}")
        if text and text != target:
            print(f"      text: {text[:100]}")

    if args.http:
        print("\nHTTP checks")
        for index, (part, text, target) in enumerate(checked, 1):
            if not target.startswith(("http://", "https://")):
                print(f"  {index:2}. [OK] internal target: {target}")
                continue
            request = urllib.request.Request(
                target,
                headers={
                    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124 Safari/537.36",
                    "Accept": "text/html,application/xhtml+xml,application/pdf;q=0.9,*/*;q=0.8",
                },
            )
            try:
                with urllib.request.urlopen(request, timeout=args.timeout, context=SSL_CONTEXT) as response:
                    status = response.status
                    final = response.geturl()
                    response.read(1)
                print(f"  {index:2}. [OK] {status} {final}")
            except urllib.error.HTTPError as exc:
                status = exc.code
                final = exc.geturl()
                if status in (403, 429):
                    warnings.append(f"{target}: HTTP {status} (anti-bot; verify manually)")
                    print(f"  {index:2}. [WARN] {status} {final}")
                else:
                    errors.append(f"{target}: HTTP {status} {final}")
                    print(f"  {index:2}. [FAIL] {status} {final}")
            except Exception as exc:  # noqa: BLE001 - report the network error
                errors.append(f"{target}: {exc}")
                print(f"  {index:2}. [FAIL] {exc}")

    if warnings:
        print("\nWarnings")
        for warning in warnings:
            print(f"  [WARN] {warning}")
    if errors:
        print("\nErrors")
        for error in errors:
            print(f"  [FAIL] {error}")
        return 1

    print("\nOK: hyperlinks and external relationships are structurally sound.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
