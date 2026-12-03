---
description: Finalize a document or pasted text into a modern, clean .docx with low AI-writing signals.
agent: build
---

Read and follow `.opencode/skills/document-finalizer/SKILL.md` completely.

Input (a file path or raw text): $ARGUMENTS

If the argument is empty, list `input/` and ask which file to finalize.

Then, without asking further questions:

1. Ingest the path or raw text with `python scripts\prepare.py "$ARGUMENTS"`.
2. Score the baseline with `node scripts\score.mjs "<working file>"`.
3. Run the content loop until `avoid-ai-writing` <= 15 and `sloptrim` <= 20, or
   stop at 4 passes / when meaning would be damaged. Re-score after every pass.
4. Enforce character hygiene (0 sharp-s `ß`/`ẞ`, 0 niche Unicode, 0 invisibles)
   and strip every provenance/watermark trace (`scripts/scrub_provenance.py`).
5. Build a **Word-native modern .docx** with built-in styles only (`TableGrid`,
   `Caption`, `Title`/`Subtitle`, native `PAGE`/`NUMPAGES` footer, margin-clamped
   visuals, `compatibilityMode 15`) using `python scripts\build_docx.py ... --force`.
6. Run the strict 6-pillar release gate: `python scripts\audit_docx.py output\<name>.docx`
   (plus `check_links.py --http` when external URLs exist) and `docx render` to visually
   inspect rendered pages.
7. Deliver `output/<name>.docx` and `working/<name>.report.md`.

Never fabricate facts, citations, numbers or quotes. Always deliver a .docx even if
the input was plain text or Markdown.
