#!/usr/bin/env python3
"""Optional official commercial AI-detector API adapter (GPTZero & Pangram Labs).

Never scrapes web UIs or bypasses CAPTCHAs. Uses official documented REST APIs
only when API keys are configured via environment variables or local `.env`:

  GPTZERO_API_KEY   -> https://api.gptzero.me/v2/predict/text
  PANGRAM_API_KEY   -> https://text.api.pangramlabs.com

Usage:
  python scripts/detect_external.py FILE [--provider auto|gptzero|pangram] [--json]
"""

from __future__ import annotations

import argparse
import html
import json
import os
import re
import sys
import urllib.error
import urllib.request
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def load_dotenv() -> None:
    env_file = ROOT / ".env"
    if not env_file.is_file():
        return
    for line in env_file.read_text(encoding="utf-8", errors="ignore").splitlines():
        s = line.strip()
        if not s or s.startswith("#") or "=" not in s:
            continue
        k, v = s.split("=", 1)
        k = k.strip()
        v = v.strip().strip('"').strip("'")
        if k and k not in os.environ:
            os.environ[k] = v


def extract_text(path: Path) -> str:
    if path.suffix.lower() == ".docx":
        with zipfile.ZipFile(path, "r") as zf:
            xml = zf.read("word/document.xml").decode("utf-8", errors="replace")
        no_tbl = re.sub(r"<w:tbl\b[^>]*>.*?</w:tbl>", "", xml, flags=re.S)
        paras = []
        for pm in re.finditer(r"<w:p\b[^>]*>.*?</w:p>", no_tbl, re.S):
            txt = html.unescape("".join(re.findall(r"<w:t\b[^>]*>(.*?)</w:t>", pm.group(0), re.S))).strip()
            if txt:
                paras.append(txt)
        return "\n\n".join(paras)
    return path.read_text(encoding="utf-8", errors="replace")


def call_gptzero(text: str, api_key: str) -> dict:
    payload = json.dumps({"document": text, "multilingual": True}).encode("utf-8")
    req = urllib.request.Request(
        "https://api.gptzero.me/v2/predict/text",
        data=payload,
        headers={
            "Content-Type": "application/json",
            "Accept": "application/json",
            "x-api-key": api_key,
        },
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=45) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    doc = (data.get("documents") or [{}])[0]
    ai_prob = round(float(doc.get("completely_generated_prob", 0.0)) * 100.0, 1)
    flagged = [
        {
            "aiProbability": round(float(s.get("generated_prob", 0.0)) * 100.0, 1),
            "text": s.get("sentence", ""),
        }
        for s in doc.get("sentences", [])
        if float(s.get("generated_prob", 0.0)) >= 0.65
    ]
    return {
        "provider": "gptzero",
        "aiProbability": ai_prob,
        "predictedClass": doc.get("predicted_class"),
        "confidence": doc.get("confidence_category"),
        "flaggedSentences": flagged[:15],
    }


def call_pangram(text: str, api_key: str) -> dict:
    payload = json.dumps({"text": text}).encode("utf-8")
    req = urllib.request.Request(
        "https://text.api.pangramlabs.com",
        data=payload,
        headers={
            "Content-Type": "application/json",
            "x-api-key": api_key,
        },
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=45) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    ai_prob = round(float(data.get("ai_likelihood", 0.0)) * 100.0, 1)
    return {
        "provider": "pangram",
        "aiProbability": ai_prob,
        "prediction": data.get("prediction"),
        "predictionShort": data.get("prediction_short"),
        "raw": {k: v for k, v in data.items() if k in ("ai_likelihood", "prediction", "prediction_short", "fraction_ai")},
    }


def main() -> int:
    load_dotenv()
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("file", type=Path)
    ap.add_argument("--provider", choices=("auto", "gptzero", "pangram"), default="auto")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()

    if not args.file.is_file():
        print(f"not found: {args.file}", file=sys.stderr)
        return 2

    text = extract_text(args.file)
    results: dict[str, dict] = {}
    gz_key = os.environ.get("GPTZERO_API_KEY", "").strip()
    pg_key = os.environ.get("PANGRAM_API_KEY", "").strip()

    if args.provider in ("auto", "gptzero") and gz_key:
        try:
            results["gptzero"] = call_gptzero(text, gz_key)
        except Exception as e:
            results["gptzero"] = {"error": str(e)}
    if args.provider in ("auto", "pangram") and pg_key:
        try:
            results["pangram"] = call_pangram(text, pg_key)
        except Exception as e:
            results["pangram"] = {"error": str(e)}

    if not results:
        out = {
            "file": str(args.file),
            "configured": False,
            "note": "No GPTZERO_API_KEY or PANGRAM_API_KEY set in environment or .env.",
        }
        print(json.dumps(out, indent=2) if args.json else out["note"])
        return 0

    out = {"file": str(args.file), "configured": True, "providers": results}
    print(json.dumps(out, indent=2, ensure_ascii=False) if args.json else json.dumps(out, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
