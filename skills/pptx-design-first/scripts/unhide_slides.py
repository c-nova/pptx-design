# -*- coding: utf-8 -*-
"""Make a QA copy of a deck in which hidden slides are shown.

Usage: python3 unhide_slides.py in.pptx out.pptx
"""
import sys
from zipfile import ZIP_DEFLATED, ZipFile

from defusedxml.minidom import parseString

src, dst = sys.argv[1:3]
count = 0
with ZipFile(src) as zin, ZipFile(dst, "w", ZIP_DEFLATED) as zout:
    for entry in zin.infolist():
        blob = zin.read(entry.filename)
        if entry.filename.startswith("ppt/slides/slide") and entry.filename.endswith(".xml"):
            dom = parseString(blob)
            if dom.documentElement.hasAttribute("show"):
                dom.documentElement.removeAttribute("show")
                blob = dom.toxml(encoding="UTF-8")
                count += 1
        zout.writestr(entry, blob)
print(f"{dst}: {count} hidden slide(s) shown")
