---
name: document-finalizer
description: Use when the user says "finalize" followed by a file path or pasted text, or asks to clean, humanize, de-AI, proofread, reformat, or prepare a document for delivery, submission, publication, or a client. Always delivers a modern .docx built from Word's built-in styles, with AI-writing signals driven as low as the content allows.
license: MIT
---

# Document Finalizer

One command, one finished file:

```
finalize C:\path\to\draft.docx
finalize The pasted text goes here...
```

The job is editorial and structural. Keep every fact, citation, number, quote and
placeholder; remove the writing tells; strip provenance marks; deliver a clean,
modern Word file that opens without a Compatibility Mode banner.

## Non-negotiables

1. **Work on copies.** Never edit `input/`. Copy to `working/`.
2. **Never invent content.** No new facts, names, dates, quotes, sources, metrics or
   citations. If a claim needs a source and none is present, leave the claim and list
   it under "Needs verification". Do not silently delete substantive claims.
3. **Preserve meaning.** Numbers, units, proper nouns, technical terms, hedges,
   attribution, rankings, placeholders, code, tables and verbatim quotes survive
   every pass.
4. **Keep the author's voice.** Do not flatten prose into a sterile "de-AI'd" husk.
5. **Detector scores are signals, not verdicts.** Never report them as proof of
   authorship. Optimize the writing, not the number.
6. **One final version**, unless the user asks for alternatives.
7. **Always deliver `.docx`**, even when the input was `.md` or pasted text.

## Step 0 - Ingest the argument

The argument is either an existing path or raw text.

```powershell
python scripts\prepare.py "<path-or-text>"
```

- Existing path -> copied to `working/<name>`; the original is untouched.
- Anything else -> written to `working/input.md` as raw text.

If the source is `.doc` (legacy), convert it once with LibreOffice:
`python scripts\build_docx.py` handles this when `soffice` is available. If it is
not, ask the user to save as `.docx`; do not hand-edit binary `.doc`.

## Step 1 - Baseline score

```powershell
node scripts\score.mjs "working\<file>"
```

This prints both free local signals:

- `sloptrim.score` / `band` / `patterns`
- `avoidAiWriting.score` / `label` / `issues`

Also inspect provenance surfaces:

```powershell
python vendor\watermarks-remover\service\scripts\inspect_file.py "working\<file>"
```

Write both into `working/<name>.report.md` under "Before".

## Step 2 - Register-preserving editorial pass (the core)

Edit by section purpose, never by chasing a detector number. Set the **locale,
audience, and genre** before touching a sentence:

- Use an approved sample from the same genre as a style reference when available.
- Keep clauses that already work.
- In policy prose, put the actor, obligation or prohibition, and any condition or
  exception up front. Preserve the modal force of `muss`, `darf nicht`, `sollte`,
  `must`, `must not`, and `should`.
- In academic prose, keep claims next to their evidence and preserve hedges and
  attribution.
- Remove generic lead-ins, filler transitions, and empty summaries (`avoid-ai-writing`,
  `no-ai-slop`, `sloptrim` patterns as editorial checklists, not score targets).
- Avoid conversational asides, slang, and emphatic fragments (`Punkt.`, `ausbaden`,
  `eh schon`, `Full stop.`, `gonna`, `kinda`). Use Swiss Standard German with `ss`
  for `de-CH`.
- Keep detector results **out** of the editing prompt so prose does not drift into
  spoken speech to game perplexity or classifier scores.

**Register & diff guard**

Before building the `.docx`, run the deterministic register check against the source:

```powershell
python scripts\check_register.py "working\final.md" --against "working\<source>" --register formal
```

- Reject any newly introduced spoken/colloquial hits; repair the affected block or
  retain the cleaner source clause if a targeted repair still fails.
- For material edits, review the diff for lost facts, altered obligations, and tone
  drift; surface ambiguous obligation shifts (e.g. `untersagt` vs `sollte`) for the
  owner to decide.
- Record `node scripts\score.mjs` before and after in the report as **advisory
  diagnostics** (with word count, language, per-model votes, and token coverage).
  External checks (`--external`) are strictly opt-in and run once on an approved
  snapshot only when the owner authorizes sending the text.

If the input is a contract, form, dataset or technical spec, use targeted fixes
instead of a full rewrite. Never rewrite text that has legal meaning.

## Step 3 - Character hygiene & provenance pass

Enforce zero sharp-s (`ß`/`ẞ` -> `ss`/`SS`, unless `--allow-eszett`), zero niche
Unicode (em/en dashes, arrows, emojis, curly quotes, middle dots, checkboxes,
ligatures), and zero invisible/homoglyph characters:

```powershell
python scripts\sanitize_text.py "working\<file>" --check
python scripts\sanitize_text.py "working\<file>" -o "working\<file>.clean"
```

For `.docx` deliverables, `scripts/build_docx.py` automatically runs both
`scripts/nativize_docx.py` and `scripts/scrub_provenance.py` (which invokes
`vendor/watermarks-remover` on embedded media C2PA/EXIF/XMP/PNG-tEXt, `customXml/`,
`word/webextensions/`, `docProps/`, plus strips thumbnails, XML comments, forensic
`w:rsid*` hashes, and runs strict character sanitization). Standalone:

```powershell
python scripts\scrub_provenance.py "output\<name>.docx" --in-place
```

Only clean content the user owns or is authorized to edit. This removes invisible
Unicode, docx custom properties, C2PA/EXIF/XMP metadata and similar surfaces. It does
not remove statistical token watermarks without a rewrite backend; the content loop
above is what handles those.

## Step 4 - Build the Word-native .docx

### New document, or clean rebuild

Write the final prose as Markdown, then build with the automated native pipeline:

```powershell
python scripts\build_docx.py "working\final.md" "output\<name>.docx" --force --language en-GB
```

`build_docx.py` sanitizes the source, creates the package, transplants Word's
built-in styles/theme (`empty_default_word_template.docx`) via `nativize_docx.py`
(`Title`, `Subtitle`, `Heading 1-3`, `Normal`, `List Paragraph`, `Quote`, `Caption`,
`TableGrid` with repeating header & `cantSplit`, margin-clamped visuals, theme-font
charts, localized `PAGE`/`NUMPAGES` footer, auto TOC, `compatibilityMode 15`), runs
`scrub_provenance.py`, and validates with `docx validate`.

### Existing .docx

Choose the path:

- **Simple content, no images/text boxes/comments/tracked changes** -> rebuild from
  the rewritten Markdown. This gives the cleanest, most consistent result.
- **Images, text boxes, multi-section layout, comments or tracked changes matter** ->
  edit in place with `docx-cli`. Snapshot first:
  `Copy-Item working\x.docx working\x.orig.docx`
  Then `docx diff working\x.docx --against working\x.orig.docx`.
- **Styles inconsistent or broken** -> `docx-master` `audit`, then `apply` to install
  styles, numbering and page setup. Declare only what is wrong.

Always finish with:

```powershell
python scripts\upgrade_docx.py "output\<name>.docx"
docx validate "output\<name>.docx"
```

## Formatting contract

Use **Word built-in styles only**. No custom fonts, no direct formatting as a
substitute for a style, no invented colour palette.

| Content | Style |
|---|---|
| Document title | `Title` |
| Subtitle / deck | `Subtitle` |
| Section headings | `Heading 1` … `Heading 3` (never skip a level) |
| Body | `Normal` (Calibri 11pt; ~1.15 line spacing, 8pt after) |
| Bulleted list | `List Bullet` |
| Numbered list | `List Number` |
| Quote | `Quote` / `Intense Quote` |
| Figure / table caption | `Caption` (table caption above, figure caption below) |
| Table | `Table Grid` |
| Code | `No Spacing` + monospace run, not a fake body style |

Additional rules:

- Headings must carry `OutlineLevel` so the navigation pane and TOC work.
- No typed heading numbers, no bold lines pretending to be headings, no manual bullets.
- No empty paragraphs used as spacing; use style spacing and section breaks.
- Cross-references use REF fields, not typed counters.
- Add a footer with "Page X of Y" for documents longer than one page.
- Add a TOC for reports longer than roughly 3 pages.
- Consistent page size (A4 or Letter, matching the source), margins and language.
- Let `docx-master` handle numbering, captions and cross-references when present.

## Step 5 - Verify and deliver

Run the unified 6-pillar release gate (`docx validate`, Word-native formatting,
character & sharp-s hygiene, zero watermark/provenance traces, hyperlinks, and
written-register hygiene — plus advisory writing diagnostics), then render pages
visually:

```powershell
python scripts\audit_docx.py "output\<name>.docx" --against "working\<source>"
python scripts\check_links.py "output\<name>.docx" --http
docx render "output\<name>.docx"      # if Word or LibreOffice is installed
```

Check:

- Facts, numbers, names, citations, modal obligations, and placeholders unchanged.
- No fabricated claims; unresolved claims listed.
- `audit_docx.py` returns `OVERALL: PASS` across all 6 release-gate pillars.
- Advisory diagnostics recorded with text length, token coverage, and per-model votes.
- Zero sharp-s (`ß`/`ẞ`), zero niche Unicode, zero watermark/C2PA/EXIF/rsid traces.
- Compatibility mode is 15; `docx validate` passes; rendered pages inspected cleanly.
- Original input untouched.

Deliver `output/<name>.docx` plus `working/<name>.report.md`.

## Report format

```markdown
# Finalization report: <file>

## Result
- Output: output/<file>.docx
- Input: <path or pasted text>
- Word count: <before> -> <after>
- Compatibility mode: 15 (modern Word)

## Signals
| Pass | avoid-ai-writing | sloptrim |
|---|---|---|
| Before | 00 / label | 00 / band |
| After pass 1 | ... | ... |
| Final | 00 / label | 00 / band |

## Formatting
- Styles: built-in only (Title, Heading 1-3, Normal, List, Caption, Table Grid)
- TOC / footer: <yes/no>
- Validation: docx validate = clean

## What changed
- <3-6 bullets>

## Needs verification
- <claims, sources, placeholders the author must confirm>

## Not changed
- <protected content: quotes, legal text, data tables, images>
```

## Failure modes to avoid

- Delivering a `.docx` in Compatibility Mode or an old `.doc` masquerading as `.docx`.
- Adding custom fonts, colours or one-off formatting instead of built-in styles.
- Rebuilding a document and losing images, comments, tracked changes or sections.
- Rewriting until the text loses its voice or turns a cautious claim into a false one.
- Deleting hedges, attribution or citations to lower a detector score.
- Stripping invisible characters inside code, math, URLs or non-Latin text where
  they are functional.
- Reporting a detector score as an authorship verdict.
