# Project instructions

This project finalizes documents produced by AI. The user runs one command:

```
finalize <path-to-file>
finalize <pasted text>
```

The result is always a modern `.docx`: clean, human-sounding, built from Word's
built-in styles, with AI-writing signals driven as low as the content allows.

## Ground rules

- Never edit files in `input/`. Copy to `working/` first.
- Never invent facts, names, dates, quotes, sources, metrics or citations.
- Preserve numbers, units, proper nouns, technical terms, hedges, attribution,
  placeholders, code, tables and verbatim quotes.
- Detector scores are signals, not proof of authorship. Never report them as a verdict.
- Keep the author's voice. Do not flatten prose into sterile "de-AI'd" text.
- Remove provenance marks only from content the user owns or is authorized to edit.
- Produce one final version, not competing drafts, unless asked.
- Always deliver `.docx`, even when the input was `.md`, `.txt` or pasted text.
- After a major architecture or pipeline change, update the docs and tests,
  commit, and push to `origin/main` without waiting to be asked. Confirm
  `git status -sb` shows neither local commits ahead of nor behind the remote.

## Workflow learnings

These are standing requirements, not optional checks.

- **Read the task brief first.** If `input/*PROMPT_TO_AI*.md` exists (including
  the misspelled `*INTIAL*`), read it before planning or scoring. It defines the
  required sections, scope and constraints. Treat it as context, not as a source
  to cite.
- **Audit sources, not just URLs.** Resolve every DOI/URL, compare authors,
  year, title and venue against the bibliography, and check that the source
  supports the sentence it is attached to. An automated 403/Cloudflare response
  is not a dead link; verify via Crossref or a browser.
- **Test hyperlinks in the package.** Run
  `python scripts\check_links.py OUT.docx --http`. Confirm every `w:hyperlink`
  has a relationship, every external relationship is used, and no stray template
  links remain. Do not report "native links" without this check.
- **Use a small, sourced economic set.** When the brief asks for an economic
  angle, add two or three country examples with real statistics and a clear
  year/PPP basis, not a long country list. Keep the distinction between an
  attention-test proxy and actual workplace productivity.
- **Check task alignment.** If the brief asks for a mix of topics, state which
  part of each topic is covered. Do not silently narrow the scope.
- **Keep source and content in sync.** If you edit the `.docx` in place, update
  the Markdown source and the report too.

## Command

```powershell
python scripts\prepare.py "<path-or-text>"   # ingest + task brief
node scripts\score.mjs "<file>"              # both free detectors
python scripts\build_docx.py SOURCE OUT.docx # create + modernize + validate
python scripts\upgrade_docx.py OUT.docx      # force compatibilityMode 15
python scripts\check_links.py OUT.docx --http # relationships + live URLs
docx validate OUT.docx
docx render OUT.docx                         # if Word/LibreOffice is available
```

## Skills in this repo

All skills live in `.opencode/skills/` and load on startup.

| Skill | Use for |
|---|---|
| `document-finalizer` | Orchestrates the full pipeline. Start here. |
| `no-ai-slop` | Voice-preserving edit of AI slop patterns. |
| `avoid-ai-writing` | Deep audit + rewrite, 74 patterns, bundled free detector. |
| `ai-writing-detector` | Detect-only mode of the above. |
| `sloptrim` | Humanize prose; free detector that reads .docx/.pptx/.xlsx. |
| `remove-ai-marks` | Strip invisible Unicode, metadata, C2PA; service-backed. |
| `clean-user-facing-text` | Self-contained text-only provenance sweep. |
| `docx-master` | Create/standardize .docx: styles, numbering, TOC, captions, cross-refs. |
| `docx-cli` | Surgical .docx edits, tracked changes, comments, visual render. |

## Pipeline

1. Intake: path -> copy to `working/`; text -> `working/input.md`. Also copy any
   `input/*PROMPT_TO_AI*.md` task brief into `working/` and read it before scoring.
2. Baseline: `sloptrim` + `avoid-ai-writing` + `inspect_file.py`, saved to the report.
3. Content loop: `avoid-ai-writing` -> `no-ai-slop` -> `sloptrim`, re-score each pass.
   Target `avoid-ai-writing <= 15` and `sloptrim <= 20`; max 4 passes.
4. Provenance: `clean-user-facing-text` or the watermark service.
5. Format: rebuild from Markdown or edit in place; built-in styles only.
6. Modernize: `compatibilityMode 15`; validate; render; confirm facts unchanged.

Deliver `output/<name>.docx` with `working/<name>.report.md`.

## Formatting rules

- Built-in Word styles only: `Title`, `Subtitle`, `Heading 1-3`, `Normal`,
  `List Bullet`, `List Number`, `Quote`, `Caption`, `Table Grid`.
- Calibri 11pt body, theme heading fonts, no custom fonts or one-off colours.
- Headings carry `OutlineLevel`; lists use real numbering; captions use fields.
- Page footer with native `PAGE`/`NUMPAGES` fields, localized to the document
  language (`Page X of Y`, `Seite X von Y`); TOC for documents over ~3 pages.
- No empty paragraphs as spacing; no typed heading numbers or fake bullets.
- `docx validate` must pass; compatibility mode must be 15.

## Environment

- Node.js 22, Python 3.11+, Bun 1.3+ (the `docx` CLI runs on Bun).
- `docx` CLI installed with `npm i -g bun-docx` (0.27+).
- `avoid-ai-writing-detector` installed locally.
- Watermark service is optional; metadata cleaning of DOCX works without it.
- `gh` CLI installed and authenticated (token in
  `%APPDATA%\GitHub CLI\hosts.yml`; scopes gist/repo/workflow). If org-level
  commands are needed, run `gh auth refresh -h github.com -s read:org`.
- GitHub repo: https://github.com/ia23a-lachnita/document-finalizer (private, `main`).
- No paid API is required.
