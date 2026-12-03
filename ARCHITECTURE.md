# Architecture

The finalizer is a five-stage pipeline wrapped in one command. Detection is a
feedback loop, not a one-shot check.

```mermaid
flowchart TD
    A["finalize PATH or TEXT"] --> B{Path exists?}
    B -- Yes --> C["Copy to working/<br/>input/ untouched<br/>+ adjacent task brief"]
    B -- No --> D["Write raw text to<br/>working/input.md"]
    C --> E["Baseline score<br/>sloptrim + avoid-ai-writing<br/>provenance inspect"]
    D --> E

    E --> F["Content loop<br/>avoid-ai-writing -> no-ai-slop -> sloptrim"]
    F --> G{"avoid-ai-writing <= 15<br/>and sloptrim <= 20?"}
    G -- No, < 4 passes --> F
    G -- Yes, or meaning at risk --> H["Provenance pass<br/>invisible Unicode, docx props, C2PA, EXIF"]

    H --> I{"Existing .docx with<br/>images, comments, tracked changes?"}
    I -- No --> J["Rebuild from final Markdown<br/>docx create --from"]
    I -- Yes --> K["Edit in place<br/>docx-cli / docx-master"]

    J --> L["upgrade_docx.py<br/>compatibilityMode 15"]
    K --> L
    L --> M["docx validate<br/>check_links.py --http"]
    M --> N["Final score + render"]
    N --> O["output/<name>.docx<br/>working/<name>.report.md"]
```

## Stage contract

| Stage | Owner | Deterministic? | Output |
|---|---|---|---|
| Ingest | `scripts/prepare.py` | yes | working copy, `input.md`, task brief |
| Detect | `scripts/score.mjs` | yes | two scores + findings |
| Content loop | agent + three text skills | no (editorial) | revised text |
| Character hygiene | `scripts/sanitize_text.py` | yes | 0 sharp-s, 0 niche Unicode, 0 invisibles |
| Build & nativize | `scripts/build_docx.py`, `scripts/nativize_docx.py` | yes | Word-native `.docx` (`TableGrid`, built-in styles, theme, footer, TOC, `compatibilityMode=15`) |
| Provenance scrub | `scripts/scrub_provenance.py` + `vendor/watermarks-remover` | yes | 0 C2PA/EXIF/PNG-tEXt, 0 `customXml`/`webextensions`, clean `docProps`, 0 rsids |
| Verify & release gate | `scripts/audit_docx.py`, `scripts/check_links.py`, `docx validate`, `docx render` | yes | 6-pillar PASS + visual render + report |

## Why the loop stops

The target is `avoid-ai-writing <= 15` and `sloptrim <= 20`. It stops early when:

- both targets are met, or
- four passes have run, or
- the next edit would remove a fact, hedge, attribution or a real voice marker.

A lower score is never worth a false claim or a flat, machine-sounding rewrite.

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
