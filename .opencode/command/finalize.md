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
4. Strip provenance marks.
5. Build a **modern .docx** with built-in Word styles only. Run
   `python scripts\upgrade_docx.py` so compatibility mode is 15.
6. Verify with `docx validate`, re-score, and render pages if possible.
7. Deliver `output/<name>.docx` and `working/<name>.report.md`.

Never fabricate facts, citations, numbers or quotes. Always deliver a .docx even if
the input was plain text or Markdown.
