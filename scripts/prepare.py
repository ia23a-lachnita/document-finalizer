"""Ingest a path or raw text into working/ and print the working path.

Usage:
  python scripts/prepare.py "C:\\path\\to\\file.docx"
  python scripts/prepare.py "The document text goes here..."

A path that exists is copied (never modified). Anything else is treated as raw
text and written to working/input.md with the extension inferred from content.
Task briefs next to the source (`*PROMPT_TO_AI*.md`, including the misspelled
`*INTIAL*`) are copied too and reported on stderr.
"""

from __future__ import annotations

import shutil
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
WORKING = ROOT / "working"


def copy_task_briefs(source: Path) -> list[Path]:
    """Copy task prompts that sit next to the source into working/."""
    copied: list[Path] = []
    for brief in sorted(source.parent.glob("*PROMPT_TO_AI*.md")):
        if not brief.is_file():
            continue
        dest = WORKING / brief.name
        if brief.resolve() != dest.resolve():
            shutil.copy2(brief, dest)
        copied.append(dest)
    return copied


def main() -> int:
    if len(sys.argv) < 2 or not sys.argv[1].strip():
        print("usage: prepare.py <path-or-text>", file=sys.stderr)
        return 2

    arg = sys.argv[1]
    WORKING.mkdir(parents=True, exist_ok=True)
    candidate = Path(arg)

    try:
        exists = candidate.exists()
    except OSError:
        exists = False

    if exists and candidate.is_file():
        dest = WORKING / candidate.name
        if candidate.resolve() != dest.resolve():
            shutil.copy2(candidate, dest)
        print(dest)
        for brief in copy_task_briefs(candidate):
            print(f"task brief: {brief}", file=sys.stderr)
        return 0

    text = arg.replace("\\n", "\n")
    dest = WORKING / "input.md"
    dest.write_text(text, encoding="utf-8", newline="\n")
    print(dest)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
