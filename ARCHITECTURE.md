# Architecture

The finalizer is a deterministic-gate pipeline wrapped in one command. Editorial
revision preserves written register and factual fidelity; detector scores are
recorded as advisory diagnostics rather than a numeric target to game.

```mermaid
flowchart TD
    A["finalize PATH or TEXT"] --> B{Path exists?}
    B -- Yes --> C["Copy to working/<br/>input/ untouched<br/>+ adjacent task brief"]
    B -- No --> D["Write raw text to<br/>working/input.md"]
    C --> E["Advisory baseline<br/>score.mjs + inspect_file.py"]
    D --> E

    E --> F["Register-preserving editorial pass<br/>locale, audience, genre, modal force"]
    F --> G{"check_register.py --against<br/>clean written register?"}
    G -- No --> F
    G -- Yes --> H["Character hygiene & provenance pass<br/>sanitize_text.py + scrub_provenance.py"]

    H --> I{"Existing .docx with<br/>images, comments, tracked changes?"}
    I -- No --> J["Build & nativize .docx<br/>build_docx.py + nativize_docx.py"]
    I -- Yes --> K["Edit in place<br/>docx-cli / docx-master"]

    J --> L["upgrade_docx.py<br/>compatibilityMode 15"]
    K --> L
    L --> M["audit_docx.py (6-pillar gate)<br/>check_links.py --http"]
    M --> N["Advisory final diagnostics + render"]
    N --> O["output/<name>.docx<br/>working/<name>.report.md"]
```

## Stage contract

| Stage | Owner | Deterministic? | Output |
|---|---|---|---|
| Ingest | `scripts/prepare.py` | yes | working copy, `input.md`, task brief |
| Advisory diagnostics | `scripts/score.mjs` + `scripts/detect_neural.py` | yes | regex + per-model neural votes + token coverage (`--external` opt-in only) |
| Editorial pass | agent + three text skills | no (editorial) | revised written-register prose |
| Register guard | `scripts/check_register.py` | yes | 0 newly introduced spoken slang / emphatic fragments |
| Character hygiene | `scripts/sanitize_text.py` | yes | 0 sharp-s, 0 niche Unicode, 0 invisibles |
| Build & nativize | `scripts/build_docx.py`, `scripts/nativize_docx.py` | yes | Word-native `.docx` (`TableGrid`, built-in styles, theme, footer, TOC, `compatibilityMode=15`) |
| Provenance scrub | `scripts/scrub_provenance.py` + `vendor/watermarks-remover` | yes | 0 C2PA/EXIF/PNG-tEXt, 0 `customXml`/`webextensions`, clean `docProps`, 0 Document Inspector hidden surfaces, 0 rsids |
| Verify & release gate | `scripts/audit_docx.py`, `scripts/check_links.py`, `docx validate`, `docx render` | yes | 6-pillar PASS + advisory diagnostics + visual render + report |

## Why we decouple detector scores from the rewrite loop

Repeatedly rewriting against a local detector score creates a Goodhart loop:
prose drifts into informal, spoken phrasing (`Punkt.`, `ausbaden`, `eh schon`)
that lowers one proxy without reliably transferring to external classifiers or
improving the document. Instead, the release gate enforces deterministic quality
(validity, styles, character hygiene, provenance cleanliness, links, and written
register), while detector scores remain transparent advisory signals.

## Formatting & hygiene contract

- Word built-in styles only: `Title`, `Subtitle`, `Heading 1-3`, `Normal`,
  `List Paragraph` (native bullets/numbers), `Quote`, `Caption`, `Table Grid`,
  `Header`, `Footer`, `TOCHeading`, `TOC 1-3`.
- Word theme fonts (Calibri/Aptos 11pt body), no custom fonts, no direct run
  colors or paragraph/cell shading, no fake callout boxes.
- Tables use `TableGrid` with repeating header rows (`w:tblHeader`) and
  `w:cantSplit`; visuals fit within printable page margins; charts use theme fonts.
- Zero sharp-s (`ß`/`ẞ` -> `ss`/`SS`), zero niche Unicode (em/en dashes, arrows,
  emojis, curly quotes, middle dots, checkboxes, ligatures), zero invisible chars.
- Zero watermark/provenance traces (`C2PA: False`, `AI metadata: False`, clean
  embedded media, no `customXml`/`webextensions`/`docProps/custom.xml`, no rsids).
- `compatibilityMode 15` always, so Word opens the file without a convert prompt.
