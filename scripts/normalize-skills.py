"""Normalize vendored SKILL.md frontmatter to the opencode/agentskills shape.

Keeps only the keys opencode documents: name, description, license,
compatibility, metadata. Ensures name matches the skill folder.
"""

from __future__ import annotations

import sys
from pathlib import Path

import yaml

ALLOWED = {"name", "description", "license", "compatibility", "metadata"}


def main(root: Path) -> int:
    changed = 0
    for skill_md in sorted(root.glob("**/SKILL.md")):
        text = skill_md.read_text(encoding="utf-8")
        if not text.startswith("---"):
            print(f"skip (no frontmatter): {skill_md}")
            continue

        parts = text.split("---", 2)
        if len(parts) < 3:
            print(f"skip (bad frontmatter): {skill_md}")
            continue

        raw_front, body = parts[1], parts[2]
        data = yaml.safe_load(raw_front) or {}
        if not isinstance(data, dict):
            print(f"skip (frontmatter not a mapping): {skill_md}")
            continue

        data["name"] = skill_md.parent.name
        clean = {k: data[k] for k in ALLOWED if k in data and data[k] is not None}

        front = yaml.safe_dump(
            clean,
            sort_keys=False,
            allow_unicode=True,
            default_flow_style=False,
            width=1000,
        ).strip()

        new_text = f"---\n{front}\n---{body}"
        if new_text != text:
            skill_md.write_text(new_text, encoding="utf-8", newline="\n")
            changed += 1
            print(f"normalized: {skill_md}")

    print(f"done, {changed} file(s) changed")
    return 0


if __name__ == "__main__":
    target = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(".opencode/skills")
    raise SystemExit(main(target.resolve()))
