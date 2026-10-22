# Third-party notices

This project vendors agent skills and tools from third parties. Each remains under
its own license. The original repositories are the source of truth for updates.

| Component | Source | License |
|---|---|---|
| `no-ai-slop` | https://github.com/petergyang/no-ai-slop | MIT |
| `avoid-ai-writing`, `ai-writing-detector` | https://github.com/conorbronsdon/avoid-ai-writing | MIT |
| `sloptrim` | https://github.com/seyedehsanhadi/sloptrim | Apache-2.0 |
| `remove-ai-marks`, `clean-user-facing-text`, watermark service | https://github.com/guillaumemeyer/watermarks-remover | MIT |
| `docx-master` | https://github.com/hawa130/docx-master | Apache-2.0 |
| `docx-cli` (`bun-docx`) | https://github.com/kklimuk/docx-cli | LGPL-3.0 |
| `humanizer` (optional, global skill) | https://github.com/0xwilliamortiz/humanizer-cli | MIT |

`docx-cli` is installed as a separate program, not linked into this project's code.
Its LGPL-3.0 license and notices travel with the installed package.

Anthropic's official `docx` skill is **not** included. Its license forbids retaining
copies outside Anthropic's services.

Trademarks and product names belong to their owners. No affiliation is implied.
