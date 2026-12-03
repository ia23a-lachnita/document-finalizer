#!/usr/bin/env python3
"""Parse an exported GPTZero PDF scan report into structured feedback JSON.

Allows human-in-the-loop verification: upload a finalized .docx to gptzero.me
in your own browser, export the PDF report, and feed it into this script to
extract exact AI probability, model version, and Writing Review action items.

Usage:
  .venv\\Scripts\\python.exe scripts\\import_gptzero_pdf.py "path\\to\\GPTZero AI Scan.pdf" [--json]
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path


def parse_gptzero_pdf(path: Path) -> dict:
    try:
        from pypdf import PdfReader
    except ImportError as exc:
        raise SystemExit("pypdf is required (.venv\\Scripts\\python.exe scripts\\import_gptzero_pdf.py)") from exc

    reader = PdfReader(str(path))
    pages = [page.extract_text() or "" for page in reader.pages]
    full = "\n".join(pages)

    ver_m = re.search(r"Version\s+([0-9A-Za-z._-]+)", full)
    prob_m = re.search(r"AI Probability\s+(\d{1,3})%", full)
    verdict_m = re.search(r"We are .*? this text is\s+([^\n]+)", full)
    review_m = re.search(r"Writing Review\s+(\d+/\d+)", full)

    top_fb: list[str] = []
    fb_m = re.search(r"Top Feedback\s*(.*?)(?:Audience & Voice|Clarity & Precision|FAQs|$)", full, re.S)
    if fb_m:
        for line in fb_m.group(1).splitlines():
            s = line.strip()
            if s.startswith("- "):
                top_fb.append(s[2:].strip())
            elif top_fb and s:
                top_fb[-1] += " " + s

    return {
        "reportFile": str(path),
        "gptzeroVersion": ver_m.group(1) if ver_m else None,
        "verdict": verdict_m.group(1).strip() if verdict_m else None,
        "aiProbability": int(prob_m.group(1)) if prob_m else None,
        "writingReviewScore": review_m.group(1) if review_m else None,
        "topFeedback": top_fb,
        "pages": len(pages),
    }


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("pdf", type=Path)
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()

    if not args.pdf.is_file():
        print(f"not found: {args.pdf}", file=sys.stderr)
        return 2

    data = parse_gptzero_pdf(args.pdf)
    if args.json:
        print(json.dumps(data, indent=2, ensure_ascii=False))
    else:
        print(f"GPTZero PDF: {data['reportFile']}")
        print(f"Version: {data['gptzeroVersion']} | Verdict: {data['verdict']} | AI Probability: {data['aiProbability']}%")
        if data["writingReviewScore"]:
            print(f"Writing Review: {data['writingReviewScore']}")
        for item in data["topFeedback"]:
            print(f"  - {item}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
