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
| Provenance | watermark scripts / skills | yes | cleaned file |
| Build/format | `docx`, `docx-master`, `docx-cli` | mostly | `.docx` |
| Compatibility | `scripts/upgrade_docx.py` | yes | `compatibilityMode=15` |
| Verify | `scripts/score.mjs`, `scripts/check_links.py`, `docx validate`, `docx render` | yes | report |

## Why the loop stops

The target is `avoid-ai-writing <= 15` and `sloptrim <= 20`. It stops early when:

- both targets are met, or
- four passes have run, or
- the next edit would remove a fact, hedge, attribution or a real voice marker.

A lower score is never worth a false claim or a flat, machine-sounding rewrite.

## Formatting contract

- Word built-in styles only: `Title`, `Subtitle`, `Heading 1-3`, `Normal`,
  `List Bullet`, `List Number`, `Quote`, `Caption`, `Table Grid`.
- Calibri 11pt body, theme heading fonts, no custom fonts or one-off colours.
- Headings carry `OutlineLevel`; lists use real numbering; captions and
  cross-references use fields.
- `compatibilityMode 15` always, so Word opens the file without a convert prompt.
