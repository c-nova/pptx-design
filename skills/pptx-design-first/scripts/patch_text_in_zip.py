# -*- coding: utf-8 -*-
"""Change slide text by editing only the slide XML inside the zip. Every other part stays byte-identical.

Usage: python3 patch_text_in_zip.py in.pptx out.pptx edits.json
edits.json: {"4": [["old text", "new text"], ...], "12": [...]}  (keys are slide numbers in presentation order, from 1)
Each old text must be the whole text of one run (<a:t>old</a:t>) and occur exactly once on its slide, otherwise the script stops
before writing anything. A run that is split in PowerPoint (several <a:t> for one sentence) needs one edit per run.

Why not python-pptx: a save rewrites every part it loaded (slide part names are renumbered, relationships are re-sorted). For a
deck that the user repaired by hand and that opens cleanly, a text-only change should not touch anything else. Check the result
with a part-by-part comparison (only the edited slide XML files may differ), validate.py, lint_pptx.py and lint_titles.py.
The notes are not touched: they live in other parts.
"""
import json
import re
import sys
import zipfile
from xml.sax.saxutils import escape


def slide_parts(z):
    """Slide part names in presentation order."""
    pres = z.read("ppt/presentation.xml").decode("utf8")
    rels = z.read("ppt/_rels/presentation.xml.rels").decode("utf8")
    target = {}
    for rel in re.findall(r"<Relationship\b[^>]*>", rels):
        target[re.search(r'\bId="([^"]+)"', rel).group(1)] = re.search(r'\bTarget="([^"]+)"', rel).group(1)
    order = re.findall(r'<p:sldId\b[^>]*?r:id="([^"]+)"', pres)
    return ["ppt/" + target[r] if not target[r].startswith("/") else target[r][1:] for r in order]


def main():
    src, dst, edits_path = sys.argv[1:4]
    edits = json.load(open(edits_path, encoding="utf8"))
    with zipfile.ZipFile(src) as zin:
        parts = slide_parts(zin)
        new_xml = {}
        for key, pairs in edits.items():
            name = parts[int(key) - 1]
            xml = zin.read(name).decode("utf8")
            for old, new in pairs:
                needle = f"<a:t>{escape(old)}</a:t>"
                count = xml.count(needle)
                if count != 1:
                    sys.exit(f"slide {key}: {old!r} occurs {count} times as one run (need exactly 1). Nothing was written.")
                xml = xml.replace(needle, f"<a:t>{escape(new)}</a:t>")
            new_xml[name] = xml.encode("utf8")
        with zipfile.ZipFile(dst, "w") as zout:
            for info in zin.infolist():
                data = new_xml.get(info.filename)
                if data is None:
                    data = zin.read(info.filename)
                zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                zi.compress_type = info.compress_type
                zi.external_attr = info.external_attr
                zi.create_system = info.create_system
                zout.writestr(zi, data)
    print(f"edited slides {sorted(int(k) for k in edits)} -> {dst}")


if __name__ == "__main__":
    main()
