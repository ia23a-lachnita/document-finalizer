"""Ensure a .docx opens in modern Word with no Compatibility Mode banner.

Word treats a document as "Compatibility Mode" when word/settings.xml lacks a
compatibilityMode of 15 (Word 2013+) or carries an older one. This rewrites only
that setting; every other part of the package is copied byte-for-byte.
"""

from __future__ import annotations

import os
import re
import sys
import tempfile
import zipfile

WORD_URI = "http://schemas.microsoft.com/office/word"
COMPAT = (
    '<w:compatSetting w:name="compatibilityMode" '
    f'w:uri="{WORD_URI}" w:val="15"/>'
)
MODE_RE = re.compile(
    r'<w:compatSetting[^>]*w:name="compatibilityMode"[^>]*/>',
    re.DOTALL,
)


def upgrade_settings(xml: str) -> tuple[str, bool]:
    original = xml
    xml = MODE_RE.sub("", xml)

    if "<w:compat/>" in xml:
        xml = xml.replace("<w:compat/>", f"<w:compat>{COMPAT}</w:compat>", 1)
    elif "<w:compat>" in xml:
        if "<w:compatSetting" in xml:
            xml = xml.replace("<w:compatSetting", f"{COMPAT}<w:compatSetting", 1)
        else:
            xml = xml.replace("</w:compat>", f"{COMPAT}</w:compat>", 1)
    else:
        xml = xml.replace("</w:settings>", f"<w:compat>{COMPAT}</w:compat></w:settings>")

    return xml, xml != original


def rewrite(path: str) -> bool:
    tmp_fd, tmp_path = tempfile.mkstemp(suffix=".docx", dir=os.path.dirname(os.path.abspath(path)))
    os.close(tmp_fd)
    changed = False

    try:
        with zipfile.ZipFile(path, "r") as src, zipfile.ZipFile(tmp_path, "w") as dst:
            for info in src.infolist():
                data = src.read(info.filename)
                if info.filename == "word/settings.xml":
                    xml = data.decode("utf-8")
                    xml, changed = upgrade_settings(xml)
                    data = xml.encode("utf-8")
                new_info = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                new_info.compress_type = info.compress_type
                new_info.external_attr = info.external_attr
                new_info.internal_attr = info.internal_attr
                new_info.create_system = info.create_system
                dst.writestr(new_info, data)
        if changed:
            os.replace(tmp_path, path)
        else:
            os.remove(tmp_path)
        return changed
    except Exception:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)
        raise


def main() -> int:
    if len(sys.argv) < 2:
        print("usage: upgrade_docx.py FILE.docx [FILE2.docx ...]", file=sys.stderr)
        return 2

    for path in sys.argv[1:]:
        if not path.lower().endswith(".docx"):
            print(f"skip (not .docx): {path}", file=sys.stderr)
            continue
        changed = rewrite(path)
        print(f"{'updated' if changed else 'already modern'}: {path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
