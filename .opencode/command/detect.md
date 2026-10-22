---
description: Detect AI-writing signals and provenance marks in a document without rewriting it.
agent: build
---

Read and follow `.opencode/skills/document-finalizer/SKILL.md`, section "Baseline detection" only.

Scan the file at: $ARGUMENTS

Run the free local detectors:
1. `python .opencode/skills/sloptrim/scripts/detect.py "<file>"`
2. For text files: `npx avoid-ai-writing "<file>"`
3. `python vendor/watermarks-remover/service/scripts/inspect_file.py "<file>"`

Report the scores, the top offending spans grouped by pattern, and any provenance
surfaces found. Do not rewrite the file.
