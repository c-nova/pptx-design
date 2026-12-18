# -*- coding: utf-8 -*-
"""Structural lint for a .pptx: finds problems that LibreOffice and python-pptx ignore but PowerPoint reports as "corrupt".

Usage: python3 lint_pptx.py deck.pptx [--font "Yu Gothic UI"] [--lang ja-JP] [--allow-font NAME ...] [--skip-text]
       (exit code 1 when an error is found)

Errors
  - group shape with zero size (ext or chExt = 0) that still has children (python-pptx does not update a group's extents
    when a freeform is added to it; PowerPoint then cannot compute the group transform)
  - empty group shape
  - duplicate shape ids inside one slide
  - negative size on a shape or group
  - text properties (normalize_font_lang.check): a font other than --font (default Yu Gothic UI) in a text, master, layout or theme
    (bullet, symbol and icon fonts are exempt; --allow-font adds more), or a run whose language is missing or is not --lang
    (default ja-JP). A preview-only font such as Noto Sans CJK JP, or English-tagged runs, make PowerPoint on another PC show
    substitute fonts and red wavy lines. Fix with normalize_font_lang.py. --skip-text turns this check off.
Warnings
  - child shape lying outside its group's child extents (more than 1 percent)
  - shape completely outside the slide (top-level shapes only: children of a group use the group's own coordinate space)

validate.py (XSD) does not catch these: a zero extent is schema-valid.
"""
import argparse
import re
import sys
from zipfile import ZipFile

from lxml import etree

import normalize_font_lang as N

NS = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main",
      "a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
SHAPE_TAGS = ("sp", "grpSp", "cxnSp", "pic", "graphicFrame")


def local(el):
    return el.tag.split("}")[1]


def frame(el):
    """(x, y, cx, cy) of a shape element, or None."""
    t = local(el)
    if t == "grpSp":
        x = el.find("p:grpSpPr/a:xfrm", NS)
    elif t == "graphicFrame":
        x = el.find("p:xfrm", NS)
    else:
        x = el.find("p:spPr/a:xfrm", NS)
    if x is None:
        return None
    off, ext = x.find("a:off", NS), x.find("a:ext", NS)
    if off is None or ext is None:
        return None
    return int(off.get("x")), int(off.get("y")), int(ext.get("cx")), int(ext.get("cy"))


def name_of(el):
    """(name, id) of a shape element: the first child (nvSpPr, nvGrpSpPr, nvCxnSpPr, nvPicPr, nvGraphicFramePr) holds cNvPr."""
    c = el[0].find("p:cNvPr", NS) if len(el) else None
    return (c.get("name") if c is not None else "?"), (c.get("id") if c is not None else "?")


def lint(path):
    z = ZipFile(path)
    pres = etree.fromstring(z.read("ppt/presentation.xml"))
    sz = pres.find("p:sldSz", NS)
    sw, sh = int(sz.get("cx")), int(sz.get("cy"))
    slides = sorted((n for n in z.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)),
                    key=lambda n: int(re.findall(r"\d+", n)[0]))
    errors, warnings = [], []
    for n in slides:
        label = n.split("/")[-1]
        root = etree.fromstring(z.read(n))
        ids = {}
        for el in root.iter():
            if not isinstance(el.tag, str) or local(el) not in SHAPE_TAGS:
                continue
            if any(local(a) == "Fallback" for a in el.iterancestors() if isinstance(a.tag, str)):
                continue  # mc:AlternateContent repeats the same shape (same id) in its Choice and Fallback branches
            name, sid = name_of(el)
            ids.setdefault(sid, []).append(name)
            fr = frame(el)
            if fr:
                x, y, cx, cy = fr
                if cx < 0 or cy < 0:
                    errors.append(f"{label}: negative size on {local(el)} '{name}' id={sid}")
                if local(el) in ("sp", "pic") and local(el.getparent()) == "spTree" and (
                        x >= sw or y >= sh or x + cx <= 0 or y + cy <= 0):
                    warnings.append(f"{label}: {local(el)} '{name}' id={sid} is completely outside the slide")
            if local(el) == "grpSp":
                kids = [c for c in el if isinstance(c.tag, str) and local(c) in SHAPE_TAGS]
                if not kids:
                    errors.append(f"{label}: empty group '{name}' id={sid}")
                    continue
                gx = el.find("p:grpSpPr/a:xfrm", NS)
                if gx is None:
                    errors.append(f"{label}: group '{name}' id={sid} has no xfrm")
                    continue
                ext, ch, choff = gx.find("a:ext", NS), gx.find("a:chExt", NS), gx.find("a:chOff", NS)
                cx, cy = int(ext.get("cx")), int(ext.get("cy"))
                chx, chy = int(ch.get("cx")), int(ch.get("cy"))
                if cx == 0 or cy == 0 or chx == 0 or chy == 0:
                    errors.append(f"{label}: group '{name}' id={sid} has zero size "
                                  f"(ext {cx}x{cy}, chExt {chx}x{chy}) but {len(kids)} children")
                    continue
                ox, oy = int(choff.get("x")), int(choff.get("y"))
                for c in kids:
                    f = frame(c)
                    if f and (f[0] < ox - chx * .01 or f[1] < oy - chy * .01
                              or f[0] + f[2] > ox + chx * 1.01 or f[1] + f[3] > oy + chy * 1.01):
                        warnings.append(f"{label}: child {local(c)} '{name_of(c)[0]}' lies outside group '{name}' id={sid}")
                        break
        for sid, names in ids.items():
            if len(names) > 1:
                errors.append(f"{label}: duplicate shape id {sid} used by {names[:3]}")
    return len(slides), errors, warnings


def summarize(items, limit=8):
    """Group repeated messages by their text without the slide label so the output stays short."""
    counts = {}
    for m in items:
        key = re.sub(r"^slide\d+\.xml: ", "", m)
        key = re.sub(r" id=\d+", "", key)
        key = re.sub(r"\(ext .*?\)", "", key)
        counts.setdefault(key, []).append(m)
    lines = []
    for key, ms in sorted(counts.items(), key=lambda kv: -len(kv[1]))[:limit]:
        lines.append(f"  x{len(ms):<3} {key.strip()[:110]}   e.g. {ms[0][:60]}")
    if len(counts) > limit:
        lines.append(f"  ... and {len(counts) - limit} more kinds")
    return lines


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Structural lint for a .pptx.")
    ap.add_argument("deck")
    ap.add_argument("--font", default=N.FONT)
    ap.add_argument("--lang", default=N.LANG)
    ap.add_argument("--allow-font", action="append", default=[], metavar="NAME")
    ap.add_argument("--skip-text", action="store_true", help="do not check fonts and languages")
    args = ap.parse_args()
    n, errors, warnings = lint(args.deck)
    text_problems = [] if args.skip_text else N.check(args.deck, args.font, args.lang, args.allow_font)
    print(f"{args.deck}: {n} slides | errors {len(errors) + len(text_problems)} | warnings {len(warnings)}")
    for line in summarize(errors):
        print("ERROR", line)
    for m in text_problems:
        print("ERROR text:", m)
    for line in summarize(warnings, 4):
        print("WARN ", line)
    sys.exit(1 if errors or text_problems else 0)
