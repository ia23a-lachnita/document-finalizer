# Document Finalizer

Turn an AI-drafted document into a clean, human-sounding, modern `.docx` with one
command:

```
finalize C:\path\to\draft.docx
finalize The pasted text goes here...
```

The finished file always lands in `output/`, built from Word's built-in styles, with
`compatibilityMode 15` so Word opens it normally instead of showing "Compatibility
Mode" or asking to convert.

## What it does

1. **Ingest** - copies the file to `working/` or writes pasted text to
   `working/input.md`. Any adjacent `*PROMPT_TO_AI*.md` task brief is copied into
   `working/` as well. The original is never touched.
2. **Detect** - scores the text with two free, local detectors:
   `avoid-ai-writing` and `sloptrim`.
3. **Revise** - runs `avoid-ai-writing` -> `no-ai-slop` -> `sloptrim`, re-scoring
   after every pass, until `avoid-ai-writing <= 15` and `sloptrim <= 20` or four
   passes have run. Facts, citations, numbers and quotes are preserved.
4. **Character hygiene** - `scripts/sanitize_text.py` enforces zero sharp-s
   (`ß`/`ẞ` -> `ss`/`SS`), zero niche Unicode (em/en dashes, arrows, emojis,
   curly quotes, middle dots, checkboxes, ligatures), and zero invisible or
   homoglyph characters.
5. **Build Word-native** - `scripts/build_docx.py` + `scripts/nativize_docx.py`
   builds on Word's native template (`empty_default_word_template.docx`) with
   built-in styles only (`Title`, `Subtitle`, `Heading 1-3`, `Normal`,
   `List Paragraph`, `Quote`, `Caption`, `Table Grid`, `Footer`), repeating
   table headers, `cantSplit` rows, margin-clamped visuals, theme-font charts,
   localized `PAGE`/`NUMPAGES` footers, and `compatibilityMode 15`.
6. **Zero-trace provenance scrub** - `scripts/scrub_provenance.py` strips
   invisible Unicode, `docProps` creator/generator fields, `customXml/`,
   `word/webextensions/`, embedded image C2PA/EXIF/XMP/PNG-tEXt chunks,
   thumbnails, XML comments, and forensic `w:rsid*` hashes.
7. **Audit & verify** - `scripts/audit_docx.py` runs the 6-pillar release gate
   (`docx validate`, Word-native formatting, character hygiene, zero provenance,
   hyperlinks, and detector scores), followed by `docx render` visual review.

See [ARCHITECTURE.md](ARCHITECTURE.md) for the diagram and stage contract.

## Setup

Already configured in this repo. To verify or repair:

```powershell
npm run check
npm install                 # if node_modules is missing
npm i -g bun-docx           # if the docx CLI is missing
```

Requirements:

- Node.js 18+ (for the scoring and env scripts)
- Python 3.10+ (for ingest/build scripts)
- [Bun](https://bun.sh) 1.3+ (`winget install Oven.Bun` or
  `powershell -c "irm bun.sh/install.ps1|iex"`) - the `docx` CLI runs on Bun
- the `docx` CLI: `npm i -g bun-docx`

Word or LibreOffice is optional and enables `docx render` for visual checks.

## Use

```powershell
# in opencode
/finalize input\report.docx
/finalize "Paste the whole document text here"
/finalize input\draft.md

# from a terminal
npm run score -- input\draft.md
npm run build:docx -- input\draft.md output\final.docx --force
npm run upgrade:docx -- output\final.docx
```

Or drive the steps yourself:

```powershell
python scripts\prepare.py "input\report.docx"
node scripts\score.mjs "working\report.docx"
python scripts\build_docx.py "working\final.md" "output\report.docx" --force --language de-CH
python scripts\check_links.py "output\report.docx" --http
python scripts\audit_docx.py "output\report.docx"
docx render "output\report.docx"
npm test
```

## Detector targets

| Signal | Target | Meaning |
|---|---|---|
| `avoid-ai-writing` | <= 15 | minimal English rule/stylometric AI signals |
| `sloptrim` | <= 20 | clean / light tells |
| `neural` (`scripts/detect_neural.py`) | <= 35% | multilingual GPU forensics (`Qwen2.5-1.5B` PPL + DetectLLM LRR + GLTR Top-10% + sentence density + `ModernBERT-MAGE` + DeBERTa/XLM-R specialists) with per-sentence heatmap |

All three run locally (no upload, no API key required; model weights auto-cache to `HF_HOME` or `D:\hf-cache` with a 15 GB free-space guard, Windows `BelowNormal` priority, and sequential `float16` VRAM cleanup). Optional official REST API hooks (`GPTZERO_API_KEY`, `PANGRAM_API_KEY`) are supported in `scripts/detect_external.py`, and exported GPTZero or Copyleaks PDF reports can be ingested with `scripts/import_gptzero_pdf.py`.

```powershell
npx avoid-ai-writing draft.md
python .opencode\skills\sloptrim\scripts\detect.py report.docx
node scripts\score.mjs report.docx     # both at once, JSON
```

`sloptrim` reads `.docx`, `.pptx`, `.xlsx`, `.odt`, `.epub` and plain text.
`avoid-ai-writing` is text-only and returns structured JSON.

## Installed skills

| Skill | Source | License | Purpose |
|---|---|---|---|
| `document-finalizer` | this repo | MIT | Orchestrates the pipeline |
| `no-ai-slop` | [petergyang/no-ai-slop](https://github.com/petergyang/no-ai-slop) | MIT | 20+ slop patterns, voice-preserving |
| `avoid-ai-writing` | [conorbronsdon/avoid-ai-writing](https://github.com/conorbronsdon/avoid-ai-writing) | MIT | 74-pattern audit + rewrite |
| `ai-writing-detector` | same repo | MIT | Detect-only mode |
| `sloptrim` | [seyedehsanhadi/sloptrim](https://github.com/seyedehsanhadi/sloptrim) | Apache-2.0 | 71 patterns, style profiles, docx detector |
| `remove-ai-marks` | [guillaumemeyer/watermarks-remover](https://github.com/guillaumemeyer/watermarks-remover) | MIT | Invisible Unicode, C2PA, metadata |
| `clean-user-facing-text` | same repo | MIT | Self-contained text provenance sweep |
| `docx-master` | [hawa130/docx-master](https://github.com/hawa130/docx-master) | Apache-2.0 | Styles, numbering, TOC, captions, cross-refs |
| `docx-cli` | [kklimuk/docx-cli](https://github.com/kklimuk/docx-cli) | LGPL-3.0 | Tracked changes, comments, surgical edits |

Full attributions: [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).

## Notes

- **Restart opencode** after changing skills or commands. They are read once at startup.
- Detector scores are signals, not an authorship verdict. Optimize the writing,
  not the number.
- The watermark service removes provenance metadata and invisible characters. It
  does not remove statistical token watermarks without a rewrite backend; the
  content loop handles those.
- Only clean provenance marks from content you own or are authorized to edit.

## Not installed on purpose

- **Anthropic's official `docx` skill** is source-available but its license forbids
  copying or retaining it outside Anthropic's services.
- **`minimax-docx`** needs the .NET SDK, which is not installed here.
- **`ai-detect`** is a good optional neural detector (local, MIT), but it downloads a
  ~1.7 GB model plus PyTorch. Install only if you want a model-based second signal.
