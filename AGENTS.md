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
python scripts\prepare.py "<path-or-text>"     # ingest + task brief
node scripts\score.mjs "<file>"                # advisory regex + local GPU neural diagnostics (--external opt-in only)
.venv\Scripts\python.exe scripts\detect_neural.py "<file>" # multilingual PPL/LRR/GLTR + token coverage + heatmap
python scripts\detect_external.py "<file>"     # explicit opt-in GPTZero / Pangram API (via .env keys)
.venv\Scripts\python.exe scripts\import_gptzero_pdf.py "scan.pdf" # ingest exported GPTZero/Copyleaks PDF report
python scripts\check_register.py SOURCE --against ORIG # deterministic written-register guard (no spoken slang drift)
python scripts\sanitize_text.py SOURCE --check # sharp-s, niche Unicode, invisibles
python scripts\build_docx.py SOURCE OUT.docx --force --language en-GB
                                               # sanitize + build + nativize + scrub + validate
python scripts\nativize_docx.py OUT.docx       # Word built-in styles, Table Grid, footer, compat 15
python scripts\scrub_provenance.py OUT.docx --in-place # zero watermarks/C2PA/EXIF/rsids
python scripts\upgrade_docx.py OUT.docx        # force compatibilityMode 15
python scripts\check_links.py OUT.docx --http  # relationships + live URLs
python scripts\audit_docx.py OUT.docx --against ORIG # 6-pillar release gate + advisory writing diagnostics
docx validate OUT.docx
docx render OUT.docx                           # visual verification via Word/LibreOffice
npm test                                       # automated pipeline unit tests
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
2. Baseline: `sloptrim` + `avoid-ai-writing` + `inspect_file.py` + `audit_docx.py`,
   saved to the report.
3. Editorial & register pass: set locale, audience, and genre first; edit by
   section purpose using `avoid-ai-writing`, `no-ai-slop`, and `sloptrim` as
   style guides (not a numeric score loop). Keep clauses that already work,
   preserve modal force (`muss`/`darf nicht`/`sollte`, `must`/`must not`/`should`),
   and run `scripts/check_register.py` (with `--against SOURCE`) to block newly
   introduced spoken slang or emphatic fragments. Keep `scripts/score.mjs`
   (regex + local GPU neural ensemble) as advisory before/after diagnostics in
   the report (reporting text length and token coverage); never chase a numeric
   detector score at the expense of written register. External API checks require
   explicit `--external` opt-in on an approved snapshot only.
4. Character hygiene: `scripts/sanitize_text.py` enforces zero sharp-s (`ß`/`ẞ`,
   unless `--allow-eszett`), zero niche Unicode (em/en dashes, arrows, emojis,
   curly quotes, middle dots, checkboxes, ligatures), and zero invisible/homoglyph chars.
5. Format & nativize: `scripts/build_docx.py` builds on `empty_default_word_template.docx`
   via `scripts/nativize_docx.py` (Word built-in styles only, `TableGrid` with
   repeating header & `cantSplit`, `Caption` for figures/tables, visuals clamped
   to printable width, theme-font charts, localized `PAGE`/`NUMPAGES` footer,
   auto TOC, `compatibilityMode 15`).
6. Zero-trace provenance scrub & audit: `scripts/scrub_provenance.py` removes all
   Microsoft Word Document Inspector surfaces (`w:vanish`/`w:webHidden` hidden text,
   `hidden="1"` invisible drawings, VML background watermarks, `word/ink/`,
   `word/glossary/`, `w:attachedTemplate`, `TotalTime`, `customXml/`,
   `webextensions/`, `docProps/custom.xml`, creator/generator fields, thumbnails,
   XML comments, forensic `w:rsid*` attributes) plus C2PA/EXIF/XMP/PNG-tEXt media
   metadata (and `scripts/word_refresh.ps1` runs Word COM `RemoveDocumentInformation`
   when `--word-refresh` is passed). Finish with `scripts/audit_docx.py` (all 6
   pillars must pass) and `docx render` visual inspection.

Deliver `output/<name>.docx` with `working/<name>.report.md`.

## Formatting rules

- Word-native styles only: any style or preset Word ships is allowed
  (`scripts/word_builtin_styles.txt`, e.g. `Heading 1-9`, `Intense Quote`,
  `Grid Table 4 Accent 1`); pick what fits the content. User-made styles fail.
- Word gallery blocks (cover page, page numbers, table of contents, text box,
  ...) keep the formatting Word ships with them. Elsewhere: Word theme fonts
  (Calibri or Aptos, 11pt body), no custom fonts, no direct run colors, no
  cell/paragraph shading, no fake callout boxes.
- Tables use a Word table design (`Table Grid` or any Word table preset, not the
  raw `Normal Table`) with `w:tblHeader` and `w:cantSplit`; visuals fit within
  printable margins; embedded charts use theme fonts only.
- Headings carry `OutlineLevel` without skipping levels; lists use real numbering;
  figure captions go below, table captions go above (`Caption` style).
- Character hygiene: zero sharp-s (`ß`/`ẞ` -> `ss`/`SS`), zero niche Unicode
  (em/en dashes, arrows, emojis, curly quotes, fancy bullets, checkboxes, ligatures),
  zero invisible Unicode or homoglyphs.
- Page footer with a native `PAGE` field, localized to the document language
  (builder default `Page X of Y` / `Seite X von Y`; a Word page-number block
  such as `3 | Seite` is fine too); TOC for documents over ~1,200 words.
- No empty paragraphs as spacing; no typed heading numbers or fake bullets.
- `scripts/audit_docx.py` and `docx validate` must pass; compatibility mode must be 15.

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
