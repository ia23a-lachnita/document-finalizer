#!/usr/bin/env python3
"""Deterministic written-register guard for formal/policy/academic prose.

Catches spoken-speech drift, colloquial idioms, chatty fillers, and emphatic
fragments (e.g. standalone 'Punkt.', 'eh schon', 'ausbaden', 'selber', 'Full
stop.', 'gonna', 'kinda') that can creep in when rewriting AI drafts.

Design rules:
  - Case-insensitive (unless rule requires lowercase) whole-word / sentence-
    boundary patterns organized by locale (de / de-CH and en).
  - Exempts fenced code blocks, inline code, URLs, and verbatim quotes
    ("...", «...», „...").
  - Allows legitimate Swiss Standard German (de-CH) terms such as Offerte,
    draussen, innert, Visum, allfällig, vorgängig, Belegschaft, Weisung.
  - Separates high-confidence 'error' hits (fail formal register) from
    context-dependent 'review' hints (contractions, informal particles).
  - Supports optional --against SOURCE comparison to flag newly introduced
    spoken phrases relative to the source document.

Usage:
  python scripts/check_register.py FILE [--lang auto|de|en]
      [--register formal|standard|casual] [--against SOURCE] [--json]
"""

from __future__ import annotations

import argparse
import html
import json
import re
import sys
import zipfile
from collections import Counter
from dataclasses import dataclass
from pathlib import Path


@dataclass(frozen=True)
class RegisterRule:
    rule_id: str
    locale: str  # "de" or "en"
    severity: str  # "error" (high-confidence) or "review" (context-dependent)
    pattern: re.Pattern[str]
    message: str


# High-confidence spoken/colloquial drift and context-dependent review hints.
# Standard Swiss German (Offerte, draussen, innert, Visum, allfällig, vorgängig,
# Kundschaft, Stelleninserat, Weisung) is intentionally NOT matched.
RULES: tuple[RegisterRule, ...] = (
    # --- German (de / de-CH) high-confidence spoken drift ---
    RegisterRule(
        "de_emphatic_fragment",
        "de",
        "error",
        re.compile(r"(?:^|[.!?]\s+)((?:Punkt|Basta|Fertig|Schluss)\.)(?=\s|$)"),
        "Standalone emphatic fragment belongs to spoken speech, not written prose.",
    ),
    RegisterRule(
        "de_spoken_eh_schon",
        "de",
        "error",
        re.compile(r"\b(?:eh\s+schon|sowieso\s+schon)\b", re.IGNORECASE),
        "Colloquial filler ('eh schon' / 'sowieso schon'); use 'bereits' or 'ohnehin'.",
    ),
    RegisterRule(
        "de_colloquial_ausbaden",
        "de",
        "error",
        re.compile(r"\bausbaden\b", re.IGNORECASE),
        "Spoken idiom ('ausbaden'); use 'verantworten' or 'die Folgen tragen'.",
    ),
    RegisterRule(
        "de_colloquial_geradestehen",
        "de",
        "error",
        re.compile(r"\b(?:geradestehen|gerade\s+stehen|steht\b[^.!?]{0,45}\bgerade(?=[.,;!?]|\s|$))", re.IGNORECASE),
        "Spoken idiom ('geradestehen'); use 'haften' or 'Verantwortung tragen'.",
    ),
    RegisterRule(
        "de_colloquial_selber",
        "de",
        "error",
        re.compile(r"\bselber\b", re.IGNORECASE),
        "Colloquial 'selber'; use written standard 'selbst'.",
    ),
    RegisterRule(
        "de_colloquial_okay",
        "de",
        "error",
        re.compile(r"\b(?:okay|ok)\b", re.IGNORECASE),
        "Informal 'okay'/'ok'; use 'zulässig', 'Freigabe', or 'Visum'.",
    ),
    RegisterRule(
        "de_colloquial_drueber",
        "de",
        "error",
        re.compile(r"\bdrüber\b", re.IGNORECASE),
        "Spoken contraction ('drüber'); use 'darüber' or 'prüfen'.",
    ),
    RegisterRule(
        "de_colloquial_particle_halt",
        "de",
        "error",
        re.compile(r"\bhalt\b"),  # lowercase only so noun 'Halt' is untouched
        "Spoken modal particle ('halt'); omit or state the reason directly.",
    ),
    RegisterRule(
        "de_colloquial_einfach_mal",
        "de",
        "error",
        re.compile(r"\beinfach\s+mal\b", re.IGNORECASE),
        "Conversational filler ('einfach mal'); use direct formal phrasing.",
    ),
    RegisterRule(
        "de_colloquial_irgendwie",
        "de",
        "error",
        re.compile(r"\birgendwie\b", re.IGNORECASE),
        "Vague spoken hedge ('irgendwie'); replace with precise phrasing.",
    ),
    RegisterRule(
        "de_colloquial_flicken",
        "de",
        "error",
        re.compile(r"\bflicken\b", re.IGNORECASE),
        "Colloquial verb ('flicken') in formal prose; use 'korrigieren' or 'überarbeiten'.",
    ),
    RegisterRule(
        "de_colloquial_komplett_schluss",
        "de",
        "error",
        re.compile(r"\bkomplett\s+Schluss\b", re.IGNORECASE),
        "Conversational phrasing ('komplett Schluss'); state the prohibition directly.",
    ),
    RegisterRule(
        "de_colloquial_slang_intensifier",
        "de",
        "error",
        re.compile(r"\b(?:krass|megamässig|super\s+(?:einfach|schnell|gut|klar))\b", re.IGNORECASE),
        "Informal slang intensifier.",
    ),
    RegisterRule(
        "de_colloquial_gratis_tool",
        "de",
        "error",
        re.compile(r"\bGratis-Tools?\b", re.IGNORECASE),
        "Informal compound ('Gratis-Tool'); use 'kostenlose Online-Dienste' or 'öffentliche KI-Dienste'.",
    ),
    # --- German (de / de-CH) context-dependent review hints ---
    RegisterRule(
        "de_review_bloss",
        "de",
        "review",
        re.compile(r"\bbloss\b", re.IGNORECASE),
        "Informal/spoken leaning ('bloss'); prefer 'nur' or 'lediglich' in formal policy prose.",
    ),
    RegisterRule(
        "de_review_informal_pronoun",
        "de",
        "review",
        re.compile(r"\b(?:euch|euer|eure|euren|eurem)\b", re.IGNORECASE),
        "Informal second-person address ('euch'/'euer'); verify register matches audience.",
    ),
    RegisterRule(
        "de_review_conversational_leadin",
        "de",
        "review",
        re.compile(r"\b(?:kurz\s+gesagt|ganz\s+anders|recht\s+(?:verschieden|gut|einfach|schnell))\b", re.IGNORECASE),
        "Conversational transition; check whether direct written phrasing fits better.",
    ),
    # --- English (en) high-confidence spoken drift ---
    RegisterRule(
        "en_emphatic_fragment",
        "en",
        "error",
        re.compile(r"(?:^|[.!?]\s+)((?:Full stop|Period|End of story)\.)(?=\s|$)"),
        "Standalone emphatic fragment belongs to spoken speech, not formal prose.",
    ),
    RegisterRule(
        "en_spoken_slang",
        "en",
        "error",
        re.compile(
            r"\b(?:gonna|kinda|wanna|gotta|sorta|yeah|nope|yep|no[- ]brainer|just\s+ping|"
            r"pretty\s+much|tons\s+of|a\s+bunch\s+of|screw\s+up|mess\s+up)\b",
            re.IGNORECASE,
        ),
        "Spoken/colloquial English expression inappropriate for formal written prose.",
    ),
    RegisterRule(
        "en_slang_intensifier",
        "en",
        "error",
        re.compile(r"\bsuper\s+(?:easy|fast|simple|clear|important|helpful|useful)\b", re.IGNORECASE),
        "Informal intensifier ('super ...'); use precise wording.",
    ),
    # --- English (en) context-dependent review hints ---
    RegisterRule(
        "en_review_contraction",
        "en",
        "review",
        re.compile(
            r"\b(?:don't|can't|won't|isn't|aren't|doesn't|didn't|wasn't|weren't|"
            r"we're|you're|they're|it's|that's|there's|let's)\b",
            re.IGNORECASE,
        ),
        "Contraction in formal prose; verify tone fits target register.",
    ),
)

_DE_STOP = frozenset(
    {
        "der", "die", "das", "und", "ist", "sind", "für", "mit", "nicht", "werden",
        "eine", "ein", "auf", "bei", "von", "zu", "im", "den", "des", "oder", "auch", "alle", "wird",
    }
)
_EN_STOP = frozenset(
    {
        "the", "and", "is", "are", "for", "with", "not", "that", "this", "from",
        "into", "across", "will", "have", "has", "was", "were", "their", "our", "all", "can",
    }
)


def detect_language(text: str) -> str:
    words = re.findall(r"[A-Za-zäöüÄÖÜßéèêàç]+", text.lower())
    if not words:
        return "en"
    de_hits = sum(1 for w in words if w in _DE_STOP)
    en_hits = sum(1 for w in words if w in _EN_STOP)
    if de_hits >= en_hits and de_hits >= 3:
        return "de"
    return "en"


def mask_exempt_spans(text: str) -> str:
    """Replace verbatim quotes, inline code, and URLs with same-length spaces."""
    out = text
    # Inline code
    out = re.sub(r"`[^`\n]+`", lambda m: " " * len(m.group(0)), out)
    # URLs
    out = re.sub(r"https?://\S+", lambda m: " " * len(m.group(0)), out)
    # Verbatim quotes: ASCII "...", Swiss guillemets «...», German „..." / „...“
    out = re.sub(r'"[^"\n]{2,}"', lambda m: " " * len(m.group(0)), out)
    out = re.sub(r"«[^»\n]{2,}»", lambda m: " " * len(m.group(0)), out)
    out = re.sub(r"„[^“\"\n]{2,}[“\"]", lambda m: " " * len(m.group(0)), out)
    return out


def extract_blocks(path: Path) -> list[tuple[str, str]]:
    """Return list of (location_label, prose_text) blocks from .docx, .md, or .txt."""
    ext = path.suffix.lower()
    if ext == ".docx":
        with zipfile.ZipFile(path, "r") as zf:
            xml = zf.read("word/document.xml").decode("utf-8", errors="replace")
        no_tbl = re.sub(r"<w:tbl\b[^>]*>.*?</w:tbl>", "", xml, flags=re.S)
        blocks: list[tuple[str, str]] = []
        idx = 0
        for pm in re.finditer(r"<w:p\b[^>]*>.*?</w:p>", no_tbl, re.S):
            p = pm.group(0)
            st_m = re.search(r'<w:pStyle\s+w:val="([^"]+)"', p)
            st = st_m.group(1) if st_m else "Normal"
            if st in ("TOCHeading", "TOC1", "TOC2", "TOC3", "NoSpacing"):
                continue
            txt = html.unescape("".join(re.findall(r"<w:t\b[^>]*>(.*?)</w:t>", p, re.S))).strip()
            if not txt:
                continue
            idx += 1
            blocks.append((f"paragraph {idx} ({st})", txt))
        return blocks

    raw = path.read_text(encoding="utf-8", errors="replace")
    blocks = []
    in_code = False
    for lineno, line in enumerate(raw.splitlines(), 1):
        s = line.strip()
        if s.startswith("```"):
            in_code = not in_code
            continue
        if in_code or not s:
            continue
        if s.startswith(("|", "![", "---")):
            continue
        s = re.sub(r"^#{1,6}\s+", "", s)
        s = re.sub(r"^>\s*", "", s)
        s = re.sub(r"^[-*+]\s+", "", s)
        s = re.sub(r"^\d+\.\s+", "", s)
        s = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", s)
        s = s.replace("**", "").replace("__", "")
        blocks.append((f"line {lineno}", s))
    return blocks


def scan_blocks(
    blocks: list[tuple[str, str]],
    *,
    locale: str,
) -> list[dict]:
    norm_loc = "de" if locale.lower().startswith("de") else "en"
    active_rules = [r for r in RULES if r.locale == norm_loc]
    findings: list[dict] = []
    for loc_label, raw_text in blocks:
        masked = mask_exempt_spans(raw_text)
        for rule in active_rules:
            for m in rule.pattern.finditer(masked):
                # Capture the original matched text at the same span (preferring group 1 when present)
                span_start, span_end = m.span(1) if m.lastindex else m.span(0)
                matched = raw_text[span_start:span_end].strip()
                snippet_start = max(0, span_start - 35)
                snippet_end = min(len(raw_text), span_end + 45)
                findings.append(
                    {
                        "rule": rule.rule_id,
                        "severity": rule.severity,
                        "location": loc_label,
                        "match": matched,
                        "context": raw_text[snippet_start:snippet_end].strip(),
                        "message": rule.message,
                    }
                )
    return findings


def check_file(
    path: Path,
    *,
    lang: str = "auto",
    register: str = "formal",
    against: Path | None = None,
) -> dict:
    blocks = extract_blocks(path)
    full_text = "\n".join(b[1] for b in blocks)
    resolved_lang = detect_language(full_text) if lang == "auto" else ("de" if lang.lower().startswith("de") else "en")

    findings = scan_blocks(blocks, locale=resolved_lang)

    diff_mode = against is not None
    source_counts: Counter[tuple[str, str]] = Counter()
    if against is not None:
        src_blocks = extract_blocks(against)
        src_findings = scan_blocks(src_blocks, locale=resolved_lang)
        for sf in src_findings:
            source_counts[(sf["rule"], sf["match"].lower())] += 1

        # Keep only newly introduced occurrences (excess over source)
        seen_src = Counter(source_counts)
        newly_introduced: list[dict] = []
        for f in findings:
            key = (f["rule"], f["match"].lower())
            if seen_src[key] > 0:
                seen_src[key] -= 1
                f["status"] = "preexisting"
            else:
                f["status"] = "introduced"
                newly_introduced.append(f)
        evaluated = newly_introduced
    else:
        for f in findings:
            f["status"] = "present"
        evaluated = findings

    errors = [f for f in evaluated if f["severity"] == "error"]
    reviews = [f for f in evaluated if f["severity"] == "review"]

    if register == "casual":
        ok = True
    elif register == "standard":
        # Standard register still rejects emphatic spoken fragments and strong slang
        strong_ids = {
            "de_emphatic_fragment",
            "de_spoken_eh_schon",
            "de_colloquial_ausbaden",
            "de_colloquial_slang_intensifier",
            "en_emphatic_fragment",
            "en_spoken_slang",
        }
        blocking = [f for f in errors if f["rule"] in strong_ids]
        ok = len(blocking) == 0
    else:
        ok = len(errors) == 0

    return {
        "file": str(path),
        "against": str(against) if against else None,
        "language": resolved_lang,
        "register": register,
        "diffMode": diff_mode,
        "ok": ok,
        "errorCount": len(errors),
        "reviewCount": len(reviews),
        "errors": errors,
        "reviews": reviews,
    }


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("file", type=Path, help="Document to check (.docx, .md, .txt)")
    ap.add_argument("--lang", default="auto", help="Language: auto, de, de-CH, en")
    ap.add_argument("--register", choices=("formal", "standard", "casual"), default="formal")
    ap.add_argument("--against", type=Path, default=None, help="Optional source file to flag only newly introduced drift")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()

    if not args.file.is_file():
        print(f"not found: {args.file}", file=sys.stderr)
        return 2
    if args.against is not None and not args.against.is_file():
        print(f"source not found: {args.against}", file=sys.stderr)
        return 2

    res = check_file(args.file, lang=args.lang, register=args.register, against=args.against)
    if args.json:
        print(json.dumps(res, indent=2, ensure_ascii=False))
    else:
        status = "PASS" if res["ok"] else "FAIL"
        mode = f"diff vs {args.against.name}" if args.against else "standalone"
        print(f"Register check [{status}] ({res['language']} / {res['register']} / {mode}): {args.file}")
        for f in res["errors"]:
            print(f"  [ERROR] {f['rule']} @ {f['location']}: {f['match']!r} -- {f['message']}")
        for f in res["reviews"]:
            print(f"  [REVIEW] {f['rule']} @ {f['location']}: {f['match']!r} -- {f['message']}")
        if not res["errors"] and not res["reviews"]:
            print("  No spoken/colloquial register drift detected.")
    return 0 if res["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
