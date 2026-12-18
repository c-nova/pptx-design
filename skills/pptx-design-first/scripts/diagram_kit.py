# -*- coding: utf-8 -*-
"""Native-shape diagram kit for python-pptx (13.333 x 7.5 in slides, inches everywhere).

Everything is drawn with editable PowerPoint shapes. Each icon is one group, so it can
be moved and resized as a unit in PowerPoint.

    import sys
    from pathlib import Path
    sys.path.insert(0, str(Path.home() / ".copilot/skills/pptx-design-first/scripts"))
    import diagram_kit as K

    s = prs.slides.add_slide(prs.slide_layouts[6])      # blank layout
    K.frame(s, "title in one line", "lead in one line", section="03  section", page=6)
    ...draw the diagram between y = 2.3 and y = 6.2...
    K.band(s, "next action, or a caution with color='amberbg'")

Every run gets FONT (latin and East Asian) and LANG (the proofing language). Both are the deliverable's values: Yu Gothic UI
and ja-JP. Never set FONT to a preview-only font such as Noto Sans CJK JP; render.sh supplies Yu Gothic UI to the preview.
Restyle before drawing: K.PAL["teal"] = "0F6CBD".
Connectors from ln() are placed by coordinates, not glued to shapes. After drawing,
render the slide and check that every arrow end touches the edge of its shape.
"""
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE
from pptx.enum.shapes import MSO_CONNECTOR
from pptx.enum.shapes import MSO_SHAPE as S
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

FONT = "Yu Gothic UI"
LANG = "ja-JP"
PAL = dict(
    ink="152C3A", muted="4D6472", teal="00877E", mint="DDF4EE", purple="6856A8",
    purplebg="ECE8F7", pale="F2F6F8", white="FFFFFF", line="D5E1E6", amber="8A5600",
    amberbg="FFF2D8", gold="F5B700", dark="102D36", blue="2F6DB5", bluebg="E3EEF9",
    red="B42318", redbg="FDE8E6", green="1B7F4B", greenbg="DDF3E6", grey="9AA9B3",
    greybg="E6ECEF", orange="D9480F", xl="1D6F42", pdf="C2362B", ppt="C5521F",
)
ALIGN = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}
ANCHOR = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}


# ---------------------------------------------------------------- primitives
def col(value):
    """Palette key or 6-digit hex to RGBColor."""
    return RGBColor.from_string(PAL.get(value, value))


def _style(sh, fill, line, lw, dash):
    if fill is None:
        sh.fill.background()
    else:
        sh.fill.solid()
        sh.fill.fore_color.rgb = col(fill)
    if line is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = col(line)
        sh.line.width = Pt(lw)
        if dash:
            sh.line.dash_style = MSO_LINE.DASH
    # No theme shadow: shadow.inherit=False plus effectRef idx=0.
    sh.shadow.inherit = False
    style = sh._element.find(qn("p:style"))
    if style is not None and style.find(qn("a:effectRef")) is not None:
        style.find(qn("a:effectRef")).set("idx", "0")


def shp(s, kind, x, y, w, h, fill=None, line=None, lw=1.0, dash=False, rot=0, adj=None):
    """Auto shape. `kind` is an MSO_SHAPE (K.S.OVAL ...). adj = list of adjustment values."""
    sh = s.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    _style(sh, fill, line, lw, dash)
    if rot:
        sh.rotation = rot
    for i, v in enumerate(adj or []):
        if v is not None:
            sh.adjustments[i] = v
    return sh


def poly(s, pts, x, y, w, h, fill=None, line=None, lw=1.0):
    """Freeform polygon. pts are (0..1, 0..1) fractions of the w x h box at (x, y)."""
    X, Y, W, H = (int(Inches(v)) for v in (x, y, w, h))
    pp = [(X + round(px * W), Y + round(py * H)) for px, py in pts]
    fb = s.shapes.build_freeform(pp[0][0], pp[0][1], scale=1.0)
    fb.add_line_segments(pp[1:], close=True)
    sh = fb.convert_to_shape()
    _style(sh, fill, line, lw, False)
    return sh


def _run(para, line, size, color, bold):
    run = para.add_run()
    run.text = line
    f = run.font
    f.name = FONT
    f.size = Pt(size)
    f.bold = bold
    f.color.rgb = col(color)
    rpr = run._r.get_or_add_rPr()
    rpr.set("lang", LANG)  # a run without lang is English for PowerPoint
    ea = OxmlElement("a:ea")  # after a:latin, so East Asian text uses the same font
    ea.set("typeface", FONT)
    rpr.append(ea)


def txt(s, value, x, y, w, h, size=16, color="ink", bold=False, align="l", anchor="t", gap=0):
    """Text box without margins. "\\n" starts a new paragraph. align l/c/r, anchor t/m/b."""
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = ANCHOR[anchor]
    for i, line in enumerate(value.split("\n")):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = ALIGN[align]
        para.space_after = Pt(gap)
        _run(para, line, size, color, bold)
    return tb


def put(sh, value, size=14, color="white", bold=True, align="c", anchor="m"):
    """Write text inside an existing shape."""
    tf = sh.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = Inches(.06)
    tf.margin_top = tf.margin_bottom = Inches(.02)
    tf.vertical_anchor = ANCHOR[anchor]
    for i, line in enumerate(value.split("\n")):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = ALIGN[align]
        _run(para, line, size, color, bold)


def pill(s, value, x, y, w, h, fill, color="white", size=14, bold=True, line=None):
    sh = shp(s, S.ROUNDED_RECTANGLE, x, y, w, h, fill, line, 1.5 if line else 1.0, adj=[.5])
    put(sh, value, size, color, bold)
    return sh


def ln(s, x1, y1, x2, y2, color="grey", lw=2.0, dash=False, arrow=False):
    """Straight line or arrow (arrowhead at x2, y2)."""
    c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    c.line.color.rgb = col(color)
    c.line.width = Pt(lw)
    style = c._element.find(qn("p:style"))
    if style is not None and style.find(qn("a:effectRef")) is not None:
        style.find(qn("a:effectRef")).set("idx", "0")  # no theme shadow on lines
    if dash:
        c.line.dash_style = MSO_LINE.DASH
    if arrow:
        tail = OxmlElement("a:tailEnd")  # must come after the fill and dash elements
        tail.set("type", "triangle")
        tail.set("w", "med")
        tail.set("len", "med")
        c.line._get_or_add_ln().append(tail)
    return c


def go(s, x, y, w=.46, h=.34, fill="teal"):
    """Block arrow pointing right."""
    return shp(s, S.RIGHT_ARROW, x, y, w, h, fill)


# ----------------------------------------------------------------- slide frame
def frame(s, title, lead="", section="", page=None, dark=False, accent="teal", chip=False):
    """Background, accent bar, section label, title (29pt, one line), lead (18pt), page number.
    chip=True draws the lead as a 'ひとことで言うと' one-line definition (see lead_chip)."""
    bg = s.background.fill
    bg.solid()
    bg.fore_color.rgb = col("dark" if dark else "white")
    shp(s, S.RECTANGLE, 0, 0, .14, 7.5, accent)
    if section:
        txt(s, section.upper(), .6, .28, 12, .26, 11, "mint" if dark else accent, True)
    txt(s, title, .6, .82, 12.12, .76, 29, "white" if dark else "ink", True)
    if lead and chip:
        lead_chip(s, lead)
    elif lead:
        txt(s, lead, .62, 1.68, 12.0, .88, 18, "mint" if dark else "muted")
    if page is not None:
        txt(s, f"{page:02d}", 12.2, 7.12, .5, .2, 10, "muted")


def band(s, value, color="mint", y=6.36):
    """Bottom band. color 'mint' for the next action, 'amberbg' for a caution."""
    shp(s, S.RECTANGLE, .62, y, 12.08, .55, color)
    txt(s, value, .82, y + .10, 11.7, .37, 16, "amber" if color == "amberbg" else "ink")


def lead_chip(s, value, label="ひとことで言うと"):
    """One-line plain definition under the title: a teal label chip, then the sentence (about 38 characters at most).
    Use it instead of the plain lead on slides that introduce a new term, so beginners get the meaning first."""
    pill(s, label, .62, 1.70, 1.62, .34, "teal", "white", 12)
    txt(s, value, 2.42, 1.70, 10.3, .34, 18, "muted", False, "l", "m")


# --------------------------------------------------------------------- icons
# Every icon fits a d x d square at (x, y). `c` is the icon color and `bg` is the color
# behind it, used for cut-outs such as a keyhole. Each icon becomes one group.
def grouped(fn):
    def wrapper(s, *args, **kwargs):
        g = s.shapes.add_group_shape()
        g.name = fn.__name__
        fn(g, *args, **kwargs)
        # python-pptx does not update a group's extents when a freeform is added to it, which leaves a zero-size group
        # that PowerPoint can report as corrupt. Inner groups finish first, so this is correct for nested icons too.
        g._element.recalculate_extents()
        return g
    wrapper.__name__ = fn.__name__
    return wrapper


def ic_lock(s, x, y, d, c="white", bg="teal"):
    shp(s, S.ROUNDED_RECTANGLE, x + .30 * d, y + .12 * d, .40 * d, .52 * d, None, c, max(2.0, d * 6.2), adj=[.5])
    shp(s, S.ROUNDED_RECTANGLE, x + .18 * d, y + .44 * d, .64 * d, .46 * d, c, adj=[.18])
    shp(s, S.OVAL, x + .45 * d, y + .58 * d, .10 * d, .10 * d, bg)


def ic_tag(s, x, y, d, c="white", bg="purple"):
    shp(s, S.PENTAGON, x + .10 * d, y + .26 * d, .80 * d, .48 * d, c, rot=180, adj=[.45])
    shp(s, S.OVAL, x + .22 * d, y + .44 * d, .12 * d, .12 * d, bg)
    shp(s, S.RECTANGLE, x + .46 * d, y + .40 * d, .30 * d, .05 * d, bg)
    shp(s, S.RECTANGLE, x + .46 * d, y + .52 * d, .22 * d, .05 * d, bg)


def ic_search(s, x, y, d, c="white", bg=None):
    shp(s, S.OVAL, x + .14 * d, y + .12 * d, .54 * d, .54 * d, None, c, max(2.0, d * 6.5))
    hw, hh = .36 * d, .12 * d
    shp(s, S.ROUNDED_RECTANGLE, x + .71 * d - hw / 2, y + .69 * d - hh / 2, hw, hh, c, rot=45, adj=[.5])


def ic_person(s, x, y, d, c="white", edge=None):
    lw = 2.5
    shp(s, S.OVAL, x + .32 * d, y + .08 * d, .36 * d, .36 * d, c, edge, lw)
    shp(s, S.ROUND_2_SAME_RECTANGLE, x + .16 * d, y + .50 * d, .68 * d, .42 * d, c, edge, lw, adj=[.5, 0])


def ic_users(s, x, y, d, c="white", bg=None):
    ic_person(s, x + .30 * d, y + .00 * d, .74 * d, c, bg)
    ic_person(s, x - .04 * d, y + .10 * d, .80 * d, c, bg)


def ic_shield(s, x, y, d, c="white", bg="teal", check=True):
    pts = [(.50, .04), (.86, .16), (.86, .50), (.80, .64), (.70, .77), (.60, .87), (.50, .96),
           (.40, .87), (.30, .77), (.20, .64), (.14, .50), (.14, .16)]
    poly(s, pts, x, y, d, d, c)
    if check:
        ic_check(s, x + .24 * d, y + .22 * d, .52 * d, bg)


def ic_check(s, x, y, d, c="white"):
    pts = [(.12, .52), (.24, .40), (.42, .58), (.76, .22), (.88, .34), (.42, .82)]
    poly(s, pts, x, y, d, d, c)


def ic_funnel(s, x, y, d, c="white", bg=None):
    poly(s, [(.06, .14), (.94, .14), (.60, .54), (.60, .88), (.40, .78), (.40, .54)], x, y, d, d, c)


def ic_bell(s, x, y, d, c="white", bg="orange"):
    shp(s, S.OVAL, x + .45 * d, y + .06 * d, .10 * d, .10 * d, c)
    shp(s, S.ROUND_2_SAME_RECTANGLE, x + .22 * d, y + .14 * d, .56 * d, .52 * d, c, adj=[.5, 0])
    shp(s, S.ROUNDED_RECTANGLE, x + .12 * d, y + .62 * d, .76 * d, .10 * d, c, adj=[.5])
    shp(s, S.OVAL, x + .41 * d, y + .76 * d, .18 * d, .14 * d, c)


def ic_bubble(s, x, y, d, c="white", bg="teal"):
    shp(s, S.ROUNDED_RECTANGULAR_CALLOUT, x + .08 * d, y + .12 * d, .84 * d, .60 * d, c, adj=[-.22, .72, .16667])
    for i in range(3):
        shp(s, S.OVAL, x + (.27 + .18 * i) * d, y + .36 * d, .10 * d, .10 * d, bg)


def ic_bars(s, x, y, d, c="white", bg=None):
    for i, hh in enumerate([.36, .58, .80]):
        shp(s, S.ROUNDED_RECTANGLE, x + (.17 + .26 * i) * d, y + (.88 - hh) * d, .18 * d, hh * d, c, adj=[.2])


def ic_log(s, x, y, d, c="white", bg="teal"):
    shp(s, S.SNIP_1_RECTANGLE, x + .20 * d, y + .08 * d, .60 * d, .84 * d, c, adj=[.25])
    for i, wd in enumerate([.40, .40, .40, .24]):
        shp(s, S.RECTANGLE, x + .30 * d, y + (.30 + .14 * i) * d, wd * d, .05 * d, bg)


def ic_gear(s, x, y, d, c="white", bg="blue"):
    shp(s, S.GEAR_6, x + .06 * d, y + .06 * d, .88 * d, .88 * d, c)
    shp(s, S.OVAL, x + .36 * d, y + .36 * d, .28 * d, .28 * d, bg)


def ic_eye(s, x, y, d, c="white", bg=None):
    shp(s, S.OVAL, x + .06 * d, y + .27 * d, .88 * d, .46 * d, None, c, max(2.0, d * 5))
    shp(s, S.OVAL, x + .37 * d, y + .35 * d, .26 * d, .26 * d, c)


def ic_target(s, x, y, d, c="white", bg=None):
    lw = max(2.0, d * 5)
    shp(s, S.OVAL, x + .10 * d, y + .10 * d, .80 * d, .80 * d, None, c, lw)
    shp(s, S.OVAL, x + .29 * d, y + .29 * d, .42 * d, .42 * d, None, c, lw)
    shp(s, S.OVAL, x + .44 * d, y + .44 * d, .12 * d, .12 * d, c)


def ic_checklist(s, x, y, d, c="white", bg=None):
    shp(s, S.ROUNDED_RECTANGLE, x + .18 * d, y + .08 * d, .64 * d, .84 * d, None, c, max(2.0, d * 4.5), adj=[.1])
    for i in range(3):
        ic_check(s, x + .27 * d, y + (.19 + .21 * i) * d, .18 * d, c)
        shp(s, S.RECTANGLE, x + .50 * d, y + (.29 + .21 * i) * d, .21 * d, .04 * d, c)


def ic_flask(s, x, y, d, c="white", bg=None):
    poly(s, [(.38, .12), (.62, .12), (.62, .42), (.88, .86), (.80, .93), (.20, .93), (.12, .86), (.38, .42)], x, y, d, d, c)
    shp(s, S.RECTANGLE, x + .32 * d, y + .07 * d, .36 * d, .07 * d, c)


def ic_cyl(s, x, y, d, c="white", bg=None):
    shp(s, S.CAN, x + .22 * d, y + .10 * d, .56 * d, .80 * d, c)


def ic_export(s, x, y, d, c="white", bg="teal"):
    ic_log(s, x - .06 * d, y, d, c, bg)
    shp(s, S.DOWN_ARROW, x + .52 * d, y + .52 * d, .40 * d, .44 * d, bg, c, 1.5)


def ic_sparkle(s, x, y, d, c="white", bg=None):
    shp(s, S.STAR_4_POINT, x + .08 * d, y + .26 * d, .60 * d, .60 * d, c, adj=[.16])
    shp(s, S.STAR_4_POINT, x + .58 * d, y + .06 * d, .32 * d, .32 * d, c, adj=[.16])
    shp(s, S.STAR_4_POINT, x + .66 * d, y + .58 * d, .22 * d, .22 * d, c, adj=[.16])


def badge_ok(s, cx, cy, r, fill="green"):
    """Round green check badge centered at (cx, cy)."""
    shp(s, S.OVAL, cx - r, cy - r, 2 * r, 2 * r, fill, "white", 1.5)
    ic_check(s, cx - .62 * r, cy - .62 * r, 1.24 * r, "white")


def badge_no(s, cx, cy, r, fill="red"):
    """Round red cross badge centered at (cx, cy)."""
    shp(s, S.OVAL, cx - r, cy - r, 2 * r, 2 * r, fill, "white", 1.5)
    shp(s, S.MATH_MULTIPLY, cx - .8 * r, cy - .8 * r, 1.6 * r, 1.6 * r, "white")


def file_icon(s, x, y, w, h, ext, color, dim=False, tag=False):
    """Document icon with an extension pill. dim=True is the grey 'not supported' look."""
    edge = "grey" if dim else color
    shp(s, S.SNIP_1_RECTANGLE, x, y, w, h, "white", edge, 1.75, adj=[.24])
    shp(s, S.RECTANGLE, x + .14 * w, y + .20 * h, .46 * w, .05 * h, "greybg" if dim else "line")
    shp(s, S.RECTANGLE, x + .14 * w, y + .33 * h, .62 * w, .05 * h, "greybg" if dim else "line")
    pill(s, ext, x + .08 * w, y + .56 * h, .84 * w, .27 * h, "greybg" if dim else color,
         "muted" if dim else "white", 11)
    if tag:
        shp(s, S.ROUNDED_RECTANGLE, x - .09, y - .07, .42, .17, "gold", "white", 1.0, adj=[.4])


for _name in ("ic_lock", "ic_tag", "ic_search", "ic_person", "ic_users", "ic_shield", "ic_check", "ic_funnel",
              "ic_bell", "ic_bubble", "ic_bars", "ic_log", "ic_gear", "ic_eye", "ic_target", "ic_checklist",
              "ic_flask", "ic_cyl", "ic_export", "ic_sparkle", "badge_ok", "badge_no", "file_icon"):
    globals()[_name] = grouped(globals()[_name])
