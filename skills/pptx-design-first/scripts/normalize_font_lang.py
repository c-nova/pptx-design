# -*- coding: utf-8 -*-
"""Set every text font to one family and every run's proofing language to Japanese, by editing attribute values inside the zip.

Why
  1. A font that exists only on the author's Mac (Noto Sans CJK JP was written into the deck so that the LibreOffice preview looked
     right) is replaced by some other font on the presenter's PC, and a deck that mixes two families looks unfinished.
     The deliverable names the font the audience's PowerPoint has (Yu Gothic UI). The preview gets its own font (see render.sh).
  2. A run without a lang attribute, or with lang="en-US", is English text for PowerPoint: Japanese sentences are proofed as
     English, red wavy lines appear, and glyph variants can differ. Latin-only runs ("Fabric", "AI") are marked Japanese too.
     By hand in PowerPoint: Review > Language > Set Proofing Language > Update: Document > Japanese (the 言語 dialog).

Usage
  python3 normalize_font_lang.py in.pptx out.pptx [--font "Yu Gothic UI"] [--lang ja-JP]
  python3 normalize_font_lang.py deck.pptx --check [--font ...] [--lang ...] [--allow-font NAME ...]     (exit 1 when something is off)

What it changes (attribute values only. Every other byte of every part is kept, and untouched parts stay byte-identical)
  - a:latin, a:ea, a:cs typeface in text properties of slides, notes, layouts, masters, theme and presentation.xml: set to --font.
    Kept: theme references (+mn-lt, +mj-ea ...), bullet fonts (a:buFont), a:sym, symbol and icon fonts (Wingdings, Segoe MDL2 Assets ...).
    A changed latin/ea element also gets the panose, pitchFamily and charset that PowerPoint writes for Yu Gothic UI.
  - theme font scheme: major and minor latin/ea/cs, and the Jpan entry, are set to --font. Hans, Hant and Hang entries that hold a
    preview-only font (Noto Sans CJK JP) go back to the Office defaults.
  - lang on a:rPr, a:endParaRPr, a:defRPr: set to --lang wherever it is present. On slides and notes every run gets it, including runs
    that have no a:rPr (one is added). A bare <a:endParaRPr/> (no attributes) is left alone: it holds no text, PowerPoint writes one per
    paragraph on every save (60 of them on two slides after one save), and check() does not count it. An altLang that equalled the new lang becomes en-US. The err flag (spelling error) of a run
    whose language changed is dropped, because it belongs to the old language.
  - noProof ("do not check spelling") and everything else are not touched.
docProps/app.xml keeps listing the old fonts until PowerPoint saves the file once. Nothing reads it.
"""
import argparse
import re
import sys
import zipfile
from collections import Counter, defaultdict

FONT = "Yu Gothic UI"
LANG = "ja-JP"
ALT_LANG = "en-US"

# Symbol and icon fonts: their glyphs are not text, so replacing the font would draw other characters.
KEEP_FONTS = {
    "Wingdings", "Wingdings 2", "Wingdings 3", "Webdings", "Symbol", "Marlett", "Bookshelf Symbol 7",
    "Segoe MDL2 Assets", "Segoe Fluent Icons", "Segoe UI Emoji", "Segoe UI Symbol", "Cambria Math",
}
# Fonts that were written into a deck only to make a local preview look right. The audience's PC does not have them.
PREVIEW_ONLY = {"Noto Sans CJK JP", "Noto Sans CJK SC", "Noto Sans CJK TC", "Noto Sans CJK KR", "Noto Sans JP"}
# Office defaults of the other East Asian scripts in the theme font scheme: (major, minor).
SCRIPT_DEFAULTS = {"Hans": ("等线 Light", "等线"), "Hant": ("新細明體", "新細明體"), "Hang": ("맑은 고딕", "맑은 고딕")}
# The panose, pitchFamily and charset that PowerPoint writes next to the font. Other fonts get none.
HINTS = {"Yu Gothic UI": {"latin": ("020B0500000000000000", "34", "-128"), "ea": ("020B0500000000000000", "34", "-128")}}

ATTR = re.compile(r'([\w:.-]+)="([^"]*)"')
FONT_EL = re.compile(r"<a:(latin|ea|cs)\b([^>]*?)(/?)>")
SCRIPT_EL = re.compile(r"<a:font\b([^>]*?)(/?)>")
RPR_EL = re.compile(r"<a:(rPr|endParaRPr|defRPr)\b([^>]*?)(/?)>")
SCHEME = re.compile(r"<a:(majorFont|minorFont)>(.*?)</a:\1>", re.S)
RUN_NO_RPR = re.compile(r"<a:r>(?!\s*<a:rPr\b)")
FLD_NO_RPR = re.compile(r"(<a:fld\b[^>]*>)(?!\s*<a:rPr\b)")
TEXT_PART = re.compile(r"ppt/(slides/slide|notesSlides/notesSlide)\d+\.xml$")


def _open(name, pairs, slash):
    return "<a:%s%s%s>" % (name, "".join(' %s="%s"' % p for p in pairs), slash)


def _font_el(m, font, stats, in_scheme=False):
    name, attrs, slash = m.groups()
    pairs = ATTR.findall(attrs)
    face = dict(pairs).get("typeface")
    if face is None or face == font:
        return m.group(0)
    if not in_scheme and (face == "" or face.startswith("+") or face in KEEP_FONTS):
        return m.group(0)
    stats["font"][face or "(empty)"] += 1
    new = [("typeface", font)]
    hint = HINTS.get(font, {}).get(name)
    if hint:
        new += [("panose", hint[0]), ("pitchFamily", hint[1]), ("charset", hint[2])]
    new += [(k, v) for k, v in pairs if k not in ("typeface", "panose", "pitchFamily", "charset")]
    return _open(name, new, slash)


def _scheme(m, font, stats):
    kind, inner = m.groups()
    inner = FONT_EL.sub(lambda mm: _font_el(mm, font, stats, in_scheme=True), inner)

    def script(mm):
        attrs, slash = mm.groups()
        pairs = ATTR.findall(attrs)
        d = dict(pairs)
        sc, face = d.get("script"), d.get("typeface")
        if sc is None or face is None:
            return mm.group(0)
        new = None
        if sc == "Jpan":
            new = font
        elif sc in SCRIPT_DEFAULTS and (face in PREVIEW_ONLY or face == font):
            new = SCRIPT_DEFAULTS[sc][0 if kind == "majorFont" else 1]
        if new is None or new == face:
            return mm.group(0)
        stats["script"]["%s:%s" % (sc, face)] += 1
        return _open("font", [(k, new if k == "typeface" else v) for k, v in pairs], slash)

    inner = SCRIPT_EL.sub(script, inner)
    return "<a:%s>%s</a:%s>" % (kind, inner, kind)


def _rpr(m, lang, add_missing, stats):
    name, attrs, slash = m.groups()
    pairs = ATTR.findall(attrs)
    cur = dict(pairs).get("lang")
    if cur == lang:
        return m.group(0)
    if cur is None:
        if not (add_missing and name in ("rPr", "endParaRPr")):
            return m.group(0)
        if name == "endParaRPr" and not pairs and slash:
            return m.group(0)  # the bare end-of-paragraph mark PowerPoint writes on every save: no text, and check() accepts it
        stats["lang"]["(none)"] += 1
        return _open(name, [("lang", lang)] + pairs, slash)
    stats["lang"][cur] += 1
    out = []
    for k, v in pairs:
        if k == "err":
            continue
        if k == "lang":
            v = lang
        elif k == "altLang" and v == lang:
            v = ALT_LANG
        out.append((k, v))
    return _open(name, out, slash)


def process(name, text, font, lang, stats):
    """New text of one XML part."""
    out = text
    if name.startswith("ppt/theme/"):
        out = SCHEME.sub(lambda m: _scheme(m, font, stats), out)
    out = FONT_EL.sub(lambda m: _font_el(m, font, stats), out)
    text_part = bool(TEXT_PART.match(name))
    if text_part:
        out, n_run = RUN_NO_RPR.subn('<a:r><a:rPr lang="%s"/>' % lang, out)
        out, n_fld = FLD_NO_RPR.subn(lambda m: m.group(1) + '<a:rPr lang="%s"/>' % lang, out)
        stats["rpr_added"] += n_run + n_fld
    return RPR_EL.sub(lambda m: _rpr(m, lang, text_part, stats), out)


def normalize(src, dst, font=FONT, lang=LANG):
    """Write dst: src with every text font set to `font` and every run's language set to `lang`. Returns the change counts."""
    stats = {"font": Counter(), "script": Counter(), "lang": Counter(), "rpr_added": 0, "parts": 0}
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            n = info.filename
            if n.startswith("ppt/") and n.endswith(".xml") and "/_rels/" not in n:
                text = data.decode("utf-8")
                new = process(n, text, font, lang, stats)
                if new != text:
                    data = new.encode("utf-8")
                    stats["parts"] += 1
            zi = zipfile.ZipInfo(n, date_time=info.date_time)
            zi.compress_type = info.compress_type
            zi.external_attr = info.external_attr
            zi.create_system = info.create_system
            zout.writestr(zi, data)
    return stats


def check(path, font=FONT, lang=LANG, allow_fonts=()):
    """Problems found by reading the deck's structure (a different code path from normalize). Returns a list of messages."""
    from lxml import etree
    a = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    found = defaultdict(list)
    allow = set(allow_fonts) | KEEP_FONTS
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if not (n.startswith("ppt/") and n.endswith(".xml")) or "/_rels/" in n:
                continue
            try:
                root = etree.fromstring(z.read(n))
            except etree.XMLSyntaxError:
                continue
            short = n[4:]
            theme = n.startswith("ppt/theme/")
            text_part = bool(TEXT_PART.match(n))
            for el in root.iter(a + "latin", a + "ea", a + "cs"):
                face = el.get("typeface")
                if face is None or face == font or face in allow or face.startswith("+"):
                    continue
                parent = el.getparent().tag
                if face == "" and not (theme and parent in (a + "majorFont", a + "minorFont")):
                    continue
                found["font " + (face or "(empty)")].append(short)
            if theme:
                for el in root.iter(a + "font"):
                    if el.get("script") == "Jpan" and el.get("typeface") != font:
                        found["theme Jpan font " + str(el.get("typeface"))].append(short)
            for el in root.iter(a + "rPr", a + "endParaRPr", a + "defRPr"):
                cur = el.get("lang")
                if cur is not None and cur != lang:
                    found["language " + cur].append(short)
                elif cur is None and text_part and el.tag in (a + "rPr", a + "endParaRPr"):
                    if el.tag == a + "endParaRPr" and not el.attrib and len(el) == 0:
                        continue  # PowerPoint writes a bare end-of-paragraph mark when it saves; it holds no text
                    found["language missing"].append(short)
            if text_part:
                for el in root.iter(a + "r", a + "fld"):
                    if el.find(a + "rPr") is None:
                        found["language missing (run without rPr)"].append(short)
    messages = []
    for key, parts in sorted(found.items()):
        names = sorted(set(parts), key=lambda s: (len(s), s))
        messages.append("%s: %d places in %d parts (e.g. %s)" % (key, len(parts), len(names), ", ".join(names[:3])))
    return messages


def main(argv=None):
    ap = argparse.ArgumentParser(description="Set every text font and every run's proofing language in a .pptx.")
    ap.add_argument("paths", nargs="+", help="in.pptx out.pptx, or deck.pptx with --check")
    ap.add_argument("--font", default=FONT)
    ap.add_argument("--lang", default=LANG)
    ap.add_argument("--check", action="store_true", help="report problems and exit 1 when there are any; write nothing")
    ap.add_argument("--allow-font", action="append", default=[], metavar="NAME", help="font that may stay (icon fonts)")
    args = ap.parse_args(argv)
    if args.check:
        problems = check(args.paths[0], args.font, args.lang, args.allow_font)
        print("%s: font %s, language %s | problems %d" % (args.paths[0], args.font, args.lang, len(problems)))
        for p in problems:
            print("ERROR", p)
        return 1 if problems else 0
    if len(args.paths) != 2:
        ap.error("give in.pptx and out.pptx")
    stats = normalize(args.paths[0], args.paths[1], args.font, args.lang)
    print("fonts changed:", ", ".join("%s x%d" % kv for kv in stats["font"].most_common()) or "none")
    print("theme script fonts changed:", ", ".join("%s x%d" % kv for kv in stats["script"].most_common()) or "none")
    print("language changed (old value):", ", ".join("%s x%d" % kv for kv in stats["lang"].most_common()) or "none")
    print("runs given an a:rPr:", stats["rpr_added"])
    print("parts rewritten:", stats["parts"], "->", args.paths[1])
    return 0


if __name__ == "__main__":
    sys.exit(main())
