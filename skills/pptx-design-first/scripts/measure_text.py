# -*- coding: utf-8 -*-
"""Measure text width with the real Yu Gothic UI and compare it with the box the text sits in.

Usage:
  python3 measure_text.py --text "wording" [--size 16] [--bold] --box-in 11.70      one or more strings (--text can repeat)
  python3 measure_text.py deck.pptx [--slide N] [--warn 94] [--all]                  every text box on the visible slides

Why: "it fits on one line" must be measured, not estimated by hand. Yu Gothic UI has proportional kana, so counting characters
(lint_titles.py counts a full-width character as 1 and ASCII as 0.5) is off by several percent. On 2026-11-10 a band sentence that I
had quoted to the user as "about 92%" measured 100.5% of its box: the last character dropped to a second line in the render. Cutting
one phrase gave 92.3%, and the render showed 91.7% (right edge of the last glyph). Quote a percentage to the user only after running this tool.

The font is the copy inside PowerPoint for Mac (Yu Gothic UI, second face of YuGothM.ttc / YuGothB.ttc), the one PowerPoint draws with.
Deck mode reads every paragraph (run sizes, bold, a:br line breaks, normAutofit fontScale), sums the advance widths and compares them
with the inner width of the box (width - left/right insets - marL; shapes inside groups are scaled by the group's ext/chExt).
Words are not wrapped the way PowerPoint does (kinsoku, Latin words that do not split), and PowerPoint and LibreOffice differ by 1-2%,
so keep one-line text at or below about 94%. Tables are not measured, and neither is text whose size comes from a layout placeholder
(a run without sz in a placeholder is skipped), so reused source slides with placeholders show less than a built slide does. Reported lines:
  WRAP    the text needs more lines than the box's height holds (an orphan character or an overflow)
  ORPHAN  a paragraph that wraps on purpose ends with one or two characters on its last line
  TIGHT   a single line that uses at least --warn percent (default 94) of the box
Lines that wrap on purpose, in a box tall enough for them, are not reported. Exit code 1 when there is a WRAP.
"""
import argparse
import math
import sys
from pathlib import Path

from PIL import ImageFont

BUNDLE = Path("/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts")
FACES = {False: ("YuGothM.ttc", 1), True: ("YuGothB.ttc", 1)}  # Yu Gothic UI Regular, Bold
UNIT = 200  # measuring size in px; widths are scaled to the real size
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
_faces = {}


def face(bold=False):
    bold = bool(bold)
    if bold not in _faces:
        name, index = FACES[bold]
        path = BUNDLE / name
        if not path.exists():
            sys.exit(f"{path} not found. This tool needs PowerPoint for Mac (its bundled Yu Gothic UI); without it, do not quote a width.")
        font = ImageFont.truetype(str(path), UNIT, index=index)
        if font.getname()[0] != "Yu Gothic UI":
            sys.exit(f"{path}: face {index} is {font.getname()}, not Yu Gothic UI")
        _faces[bold] = font
    return _faces[bold]


def width_pt(text, size_pt, bold=False):
    return face(bold).getlength(text) * size_pt / UNIT


def line_height_factor():
    ascent, descent = face(False).getmetrics()
    return (ascent + descent) / UNIT


def _scale_of(group_el):
    """Width and height scale of a group (its ext over its chExt); 1 when the group has no child frame."""
    ext = group_el.find(f"{P}grpSpPr/{A}xfrm/{A}ext")
    ch = group_el.find(f"{P}grpSpPr/{A}xfrm/{A}chExt")
    if ext is None or ch is None or not int(ch.get("cx")) or not int(ch.get("cy")):
        return 1.0, 1.0
    return int(ext.get("cx")) / int(ch.get("cx")), int(ext.get("cy")) / int(ch.get("cy"))


def text_shapes(shapes, sx=1.0, sy=1.0):
    """Yield (shape, sx, sy) for every shape with a text body, going into groups."""
    for sh in shapes:
        if sh._element.tag == f"{P}grpSp":
            gx, gy = _scale_of(sh._element)
            yield from text_shapes(sh.shapes, sx * gx, sy * gy)
        elif sh._element.find(f"{P}txBody") is not None:
            yield sh, sx, sy


def default_size(el):
    """Size for runs without sz: the shape's own list style, else 18 pt (PowerPoint's default for a text box).
    A placeholder takes its size from the layout, which this tool does not read: None (not measured)."""
    d = el.find(f"{P}txBody/{A}lstStyle/{A}lvl1pPr/{A}defRPr")
    if d is not None and d.get("sz"):
        return float(d.get("sz")) / 100
    return None if el.find(f"{P}nvSpPr/{P}nvPr/{P}ph") is not None else 18.0


def paragraph_lines(p, font_scale, default):
    """Split an a:p at a:br. Each line is a list of (text, size_pt, bold). None when a run has no size and no fallback."""
    end = p.find(f"{A}endParaRPr")
    fallback = float(end.get("sz")) / 100 if end is not None and end.get("sz") else default
    lines, cur = [], []
    for ch in p:
        if ch.tag == f"{A}br":
            lines.append(cur)
            cur = []
        elif ch.tag in (f"{A}r", f"{A}fld"):
            t = ch.find(f"{A}t")
            text = (t.text or "") if t is not None else ""
            rpr = ch.find(f"{A}rPr")
            size = float(rpr.get("sz")) / 100 if rpr is not None and rpr.get("sz") else fallback
            if size is None:
                return None
            bold = rpr is not None and rpr.get("b") in ("1", "true")
            cur.append((text, size * font_scale, bold))
    lines.append(cur)
    return [ln for ln in lines if ln] or None


def analyse(sh, sx, sy, warn):
    """Return a list of (level, percent, text) findings for one shape."""
    el = sh._element
    body = el.find(f"{P}txBody/{A}bodyPr")
    xfrm = el.find(f"{P}spPr/{A}xfrm")
    rotated = xfrm is not None and int(xfrm.get("rot", 0)) % 10800000 != 0
    if rotated or (body is not None and (body.get("wrap") == "none" or body.get("vert", "horz") != "horz")):
        return []

    def inset(name, default):
        return (int(body.get(name, default)) if body is not None else default) / 12700

    box_w = sh.width * sx / 12700 - inset("lIns", 91440) - inset("rIns", 91440)
    box_h = sh.height * sy / 12700 - inset("tIns", 45720) - inset("bIns", 45720)
    fit = body.find(f"{A}normAutofit") if body is not None else None
    font_scale = int(fit.get("fontScale", 100000)) / 100000 if fit is not None else 1.0
    lh = line_height_factor()
    findings, need_h, base_h, singles, wrapped = [], 0.0, 0.0, [], []
    for p in el.findall(f"{P}txBody/{A}p"):
        lines = paragraph_lines(p, font_scale, default_size(el))
        if not lines:
            continue
        ppr = p.find(f"{A}pPr")
        avail = box_w - (int(ppr.get("marL", 0)) / 12700 if ppr is not None else 0)
        pct = ppr.find(f"{A}lnSpc/{A}spcPct") if ppr is not None else None
        spacing = int(pct.get("val")) / 100000 if pct is not None else 1.0
        for ln in lines:
            w = sum(width_pt(t, s, b) for t, s, b in ln)
            size = max(s for _, s, _ in ln)
            n = max(1, math.ceil(w / avail)) if avail > 0 else 1
            base_h += size * lh * spacing
            need_h += n * size * lh * spacing
            text = "".join(t for t, _, _ in ln)
            if n == 1:
                singles.append((100 * w / avail, text))
            else:
                last = w - (n - 1) * avail
                wrapped.append((100 * w / avail, text, last, size))
    if need_h > base_h * 1.001 and box_h < need_h * 0.93:
        for pct, text, _, _ in wrapped:
            findings.append(("WRAP", pct, text))
    else:
        for pct, text, last, size in wrapped:
            if last < 1.6 * size:
                findings.append(("ORPHAN", pct, text))
    findings += [("TIGHT", pct, text) for pct, text in singles if pct >= warn]
    return findings


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("deck", nargs="?")
    ap.add_argument("--text", action="append", help="measure this string (repeatable)")
    ap.add_argument("--size", type=float, default=16.0, help="font size in pt for --text")
    ap.add_argument("--bold", action="store_true")
    ap.add_argument("--box-in", type=float, help="inner width of the box in inches, for --text")
    ap.add_argument("--slide", type=int, help="only this slide (1-based)")
    ap.add_argument("--warn", type=float, default=94.0)
    ap.add_argument("--all", action="store_true", help="include hidden slides")
    a = ap.parse_args()

    if a.text:
        for t in a.text:
            w = width_pt(t, a.size, a.bold)
            if a.box_in:
                pct = 100 * w / (a.box_in * 72)
                verdict = "wraps" if pct > 100 else ("tight" if pct >= a.warn else "fits")
                print(f"{w:7.1f} pt  {pct:5.1f}% of {a.box_in * 72:.1f} pt  {verdict}  {t}")
            else:
                print(f"{w:7.1f} pt  {t}")
        return
    if not a.deck:
        ap.error("give a deck or --text")

    from pptx import Presentation

    prs = Presentation(a.deck)
    measured, wraps = 0, 0
    for i, slide in enumerate(prs.slides, 1):
        if a.slide and i != a.slide:
            continue
        if slide._element.get("show") == "0" and not a.all:
            continue
        for sh, sx, sy in text_shapes(slide.shapes):
            measured += 1
            for level, pct, text in analyse(sh, sx, sy, a.warn):
                wraps += level == "WRAP"
                print(f"slide {i:02d} {level:6} {pct:5.1f}%  {sh.name}: {text[:60]}")
    print(f"{a.deck}: {measured} text boxes measured | WRAP {wraps}")
    sys.exit(1 if wraps else 0)


if __name__ == "__main__":
    main()
