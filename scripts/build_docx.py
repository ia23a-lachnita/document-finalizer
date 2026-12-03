"""Build a clean, Word-native, provenance-free modern .docx from any source.

Usage:
  python scripts/build_docx.py SOURCE OUTPUT.docx [--force]
         [--language en-GB|en-US|de-CH|...] [--page-size a4|letter]
         [--toc auto|on|off] [--font calibri|aptos]
         [--no-title] [--allow-eszett] [--keep-comments]
         [--word-refresh]

Supported sources:
  .md/.markdown  built via docx create --from (after character sanitization)
  .txt/.text     built via docx create --text-file (after character sanitization)
  .docx          copied, nativized to built-in Word styles, and scrubbed
  .doc           converted via LibreOffice when available, then nativized & scrubbed

Pipeline stages run automatically:
  1. Character & sharp-s sanitization (temp copy; source untouched)
  2. Package build (`docx create` / copy / LibreOffice convert)
  3. Word-native styling (`scripts/nativize_docx.py`: built-in styles only,
     Table Grid, repeating headers, cantSplit, visuals clamped, native footer,
     auto TOC, compatibilityMode 15)
  4. Optional Microsoft Word COM field refresh (`--word-refresh`)
  5. Deep provenance & watermark scrub (`scripts/scrub_provenance.py`)
  6. Compatibility enforcement (`scripts/upgrade_docx.py`) & `docx validate`
"""

from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SANITIZE = ROOT / "scripts" / "sanitize_text.py"
NATIVIZE = ROOT / "scripts" / "nativize_docx.py"
SCRUB = ROOT / "scripts" / "scrub_provenance.py"
UPGRADE = ROOT / "scripts" / "upgrade_docx.py"
WORD_REFRESH = ROOT / "scripts" / "word_refresh.ps1"


def find_docx() -> str:
    """Locate the global docx shim even when Python's which() misses it."""
    for directory in os.environ.get("PATH", "").split(os.pathsep):
        for name in ("docx.cmd", "docx.exe", "docx.bat", "docx"):
            candidate = Path(directory) / name
            if candidate.is_file():
                return str(candidate)
    found = shutil.which("docx")
    return found or "docx"


DOCX = find_docx()


def run(cmd: list[str], *, cwd: Path = ROOT) -> None:
    exe = cmd[0].lower()
    if os.name == "nt" and exe.endswith((".cmd", ".bat")):
        cmd = ["cmd", "/c", *cmd]
    elif os.name == "nt" and exe.endswith(".ps1"):
        cmd = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", *cmd]
    print("+", " ".join(cmd), file=sys.stderr)
    subprocess.run(cmd, check=True, cwd=cwd)


def find_soffice() -> str | None:
    for name in ("soffice", "soffice.exe", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found
    for path in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ):
        if Path(path).exists():
            return path
    return None


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("source", type=Path)
    ap.add_argument("output", type=Path)
    ap.add_argument("--force", action="store_true", help="overwrite existing output")
    ap.add_argument("--language", default="en-GB", help="BCP-47 tag (e.g. en-GB, en-US, de-CH)")
    ap.add_argument("--page-size", choices=("a4", "letter"), default=None, help="default: letter for en-US, else a4")
    ap.add_argument("--toc", choices=("auto", "on", "off"), default="auto")
    ap.add_argument("--font", choices=("calibri", "aptos"), default="calibri")
    ap.add_argument("--no-title", action="store_true", help="keep first Heading 1 as Heading 1")
    ap.add_argument("--allow-eszett", action="store_true", help="allow German sharp-s (ß/ẞ)")
    ap.add_argument("--keep-comments", action="store_true", help="preserve comments during provenance scrub")
    ap.add_argument("--word-refresh", action="store_true", help="refresh TOC/fields via local Word COM if installed")
    args = ap.parse_args()

    source = args.source.resolve()
    output = args.output.resolve()
    page_size = args.page_size or ("letter" if args.language.lower() == "en-us" else "a4")

    if not source.exists():
        print(f"source not found: {source}", file=sys.stderr)
        return 2
    if output.exists() and not args.force:
        print(f"output exists (pass --force): {output}", file=sys.stderr)
        return 2

    output.parent.mkdir(parents=True, exist_ok=True)
    suffix = source.suffix.lower()

    with tempfile.TemporaryDirectory(prefix="df-build-") as td:
        tmp_dir = Path(td)
        staged_docx = tmp_dir / "staged.docx"

        if suffix == ".docx":
            shutil.copy2(source, staged_docx)
        elif suffix in (".md", ".markdown", ".txt", ".text"):
            # Sanitize a temp copy in the source directory's relative context
            # so relative image paths inside Markdown still resolve!
            clean_src = source.parent / f".df-sanitized-{os.getpid()}{suffix}"
            try:
                san_cmd = [sys.executable, str(SANITIZE), str(source), "-o", str(clean_src)]
                if args.allow_eszett:
                    san_cmd.append("--allow-eszett")
                run(san_cmd)
                flag = "--from" if suffix in (".md", ".markdown") else "--text-file"
                run([DOCX, "create", str(staged_docx), flag, str(clean_src), "--force"], cwd=source.parent)
            finally:
                if clean_src.exists():
                    clean_src.unlink()
        elif suffix == ".doc":
            soffice = find_soffice()
            if not soffice:
                print(
                    "legacy .doc needs LibreOffice or Word to convert. "
                    "Install LibreOffice, or save the file as .docx first.",
                    file=sys.stderr,
                )
                return 2
            run([soffice, "--headless", "--convert-to", "docx", "--outdir", str(tmp_dir), str(source)])
            converted = tmp_dir / (source.stem + ".docx")
            converted.replace(staged_docx)
        else:
            print(f"unsupported source format: {suffix}", file=sys.stderr)
            return 2

        # Step 3: Word-native formatting & styles
        nat_cmd = [
            sys.executable,
            str(NATIVIZE),
            str(staged_docx),
            "-o",
            str(output),
            "--language",
            args.language,
            "--page-size",
            page_size,
            "--toc",
            args.toc,
            "--font",
            args.font,
        ]
        if args.no_title:
            nat_cmd.append("--no-title")
        if args.word_refresh:
            nat_cmd.append("--update-fields-on-open")
        run(nat_cmd)

    # Step 4 (optional): refresh TOC & page fields in Word if requested on Windows
    if args.word_refresh and os.name == "nt" and WORD_REFRESH.is_file():
        pwsh = shutil.which("pwsh") or shutil.which("powershell")
        if pwsh:
            proc = subprocess.run(
                [pwsh, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(WORD_REFRESH), str(output)],
                cwd=ROOT,
            )
            if proc.returncode not in (0, 3):
                print(f"warning: word_refresh exited {proc.returncode}; continuing", file=sys.stderr)

    # Step 5: Deep provenance & watermark scrub (media EXIF/XMP/C2PA, customXml,
    # webextensions, docProps, thumbnails, rsids, strict character sanitization)
    scrub_cmd = [sys.executable, str(SCRUB), str(output), "--in-place"]
    if args.allow_eszett:
        scrub_cmd.append("--allow-eszett")
    if args.keep_comments:
        scrub_cmd.append("--keep-comments")
    run(scrub_cmd)

    # Step 6: Compatibility mode 15 + OOXML schema validation
    run([sys.executable, str(UPGRADE), str(output)])
    run([DOCX, "validate", str(output)])
    print(output)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
