"""Build a modern .docx from a file, then upgrade compatibility mode.

Usage:
  python scripts/build_docx.py SOURCE OUTPUT.docx

Supported sources: .md/.markdown (built as Markdown), .txt (literal text),
.docx (copied and upgraded), .doc (converted via LibreOffice when available).
The script never overwrites an existing output unless --force is passed.
"""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
UPGRADE = ROOT / "scripts" / "upgrade_docx.py"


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


def run(cmd: list[str]) -> None:
    exe = cmd[0].lower()
    if os.name == "nt" and exe.endswith((".cmd", ".bat")):
        cmd = ["cmd", "/c", *cmd]
    elif os.name == "nt" and exe.endswith(".ps1"):
        cmd = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", *cmd]
    print("+", " ".join(cmd), file=sys.stderr)
    subprocess.run(cmd, check=True, cwd=ROOT)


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
    if len(sys.argv) < 3:
        print("usage: build_docx.py SOURCE OUTPUT.docx [--force]", file=sys.stderr)
        return 2

    source = Path(sys.argv[1]).resolve()
    output = Path(sys.argv[2]).resolve()
    force = "--force" in sys.argv[3:]

    if not source.exists():
        print(f"source not found: {source}", file=sys.stderr)
        return 2
    if output.exists() and not force:
        print(f"output exists (pass --force): {output}", file=sys.stderr)
        return 2

    output.parent.mkdir(parents=True, exist_ok=True)
    suffix = source.suffix.lower()

    if suffix == ".docx":
        shutil.copy2(source, output)
    elif suffix in (".md", ".markdown"):
        run([DOCX, "create", str(output), "--from", str(source), "--force"])
    elif suffix in (".txt", ".text"):
        run([DOCX, "create", str(output), "--text-file", str(source), "--force"])
    elif suffix == ".doc":
        soffice = find_soffice()
        if not soffice:
            print(
                "legacy .doc needs LibreOffice or Word to convert. "
                "Install LibreOffice, or save the file as .docx first.",
                file=sys.stderr,
            )
            return 2
        run([soffice, "--headless", "--convert-to", "docx", "--outdir", str(output.parent), str(source)])
        converted = output.parent / (source.stem + ".docx")
        if converted != output:
            converted.replace(output)
    else:
        print(f"unsupported source format: {suffix}", file=sys.stderr)
        return 2

    run([sys.executable, str(UPGRADE), str(output)])
    run([DOCX, "validate", str(output)])
    print(output)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

