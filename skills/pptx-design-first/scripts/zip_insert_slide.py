# -*- coding: utf-8 -*-
"""Insert one slide into a finished .pptx at the zip level (no python-pptx save).

Use it when the saved deck is the user's master (they repaired or edited it in PowerPoint). Re-saving through python-pptx, or
rebuilding the deck, rewrites every part and drops their edits. This adds the new slide and edits only the parts that must
change. Every other part stays byte-identical, with its zip entry info (date, compression, attributes).

Parts the insertion touches, and why:
  new   ppt/slides/slideN.xml (+ _rels)             layout copied from the template slide; relationship to its notes
  new   ppt/notesSlides/notesSlideN.xml (+ _rels)   notesMaster kept; the slide relationship points to the new slide
  edit  [Content_Types].xml                          two Override entries
  edit  ppt/presentation.xml (+ _rels)               <p:sldId> after slide `after` (and <p14:sldId> when sections exist)
  edit  docProps/app.xml                             Slides, Notes, the slide-title count, TitlesOfParts
  edit  docProps/core.xml                            optional text replace (for example the description's slide count)
  edit  every slide after the insertion              static page-number box; cached text of slidenum fields

Library:
    import sys
    from pathlib import Path
    sys.path.insert(0, str(Path.home() / ".copilot/skills/pptx-design-first/scripts"))
    import zip_insert_slide as Z

    def build_slide(template_xml: bytes, new_no: int) -> bytes: ...   # clone the frame of the template slide, add shapes
    def build_notes(template_notes_xml: str) -> str: ...              # Z.set_notes_paragraphs(old_xml, lines)
    def edit(zin, parts, edited, new_no): ...                         # other edits: minutes, pointers (edited[part] = bytes)
    Z.insert_slide("in.pptx", "out.pptx", after=13, build_slide=build_slide, build_notes=build_notes, edit=edit)

Command line (a plain copy of a slide, for a quick wiring check or to edit the copy afterwards):
    python3 zip_insert_slide.py IN.pptx OUT.pptx --duplicate N      # slide N is copied as slide N+1
The copy is refused when the slide has relationships other than its layout and notes (pictures, charts, links).

After inserting: run normalize_font_lang.py, validate.py, lint_pptx.py, and a part-level diff that lists only the intended parts.
A visible slide is assumed. A hidden new slide also needs show="0" on <p:sld> and HiddenSlides + 1 in app.xml.
Custom shows are not updated (the new slide is simply not part of them).
"""
import copy
import re
import sys
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

from lxml import etree

NS = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main",
      "a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
EMU = 914400
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
DEFAULT_TITLE = "PowerPoint プレゼンテーション"


# ----------------------------------------------------------------------------------------- package helpers
def rel_targets(z, rels_part):
    """{rId: Target} of one .rels part."""
    rels = z.read(rels_part).decode("utf8")
    return {re.search(r'\bId="([^"]+)"', r).group(1): re.search(r'\bTarget="([^"]+)"', r).group(1)
            for r in re.findall(r"<Relationship\b[^>]*>", rels)}


def slide_parts(z):
    """(slide part names in presentation order, their rIds in presentation order)."""
    pres = z.read("ppt/presentation.xml").decode("utf8")
    target = rel_targets(z, "ppt/_rels/presentation.xml.rels")
    order = re.findall(r'<p:sldId\b[^>]*?r:id="([^"]+)"', pres)
    return ["ppt/" + target[r] if not target[r].startswith("/") else target[r][1:] for r in order], order


def rels_part_of(part):
    head, name = part.rsplit("/", 1)
    return f"{head}/_rels/{name}.rels"


def notes_part_of(z, slide_part):
    hits = [t for t in rel_targets(z, rels_part_of(slide_part)).values() if "notesSlides/" in t]
    assert len(hits) == 1, (slide_part, hits)
    return "ppt/notesSlides/" + hits[0].split("notesSlides/")[1]


def replace_once(xml, old, new, what):
    """str.replace that insists on exactly one occurrence, so a stale anchor fails loudly instead of silently."""
    assert xml.count(old) == 1, f"{what}: {old!r} occurs {xml.count(old)} times"
    return xml.replace(old, new)


def to_bytes(root):
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


# ------------------------------------------------------------------------------- building the new slide's XML
def top_id(sh):
    return int(sh.xpath(".//p:cNvPr/@id", namespaces=NS)[0])


def set_text(sp, value):
    """Replace the text of a shape and keep the formatting of its first run."""
    paras = sp.findall(".//a:p", NS)
    for extra in paras[1:]:
        extra.getparent().remove(extra)
    runs = paras[0].findall("a:r", NS)
    assert runs, "no run to carry the formatting"
    for extra in runs[1:]:
        paras[0].remove(extra)
    runs[0].find("a:t", NS).text = value


def keep_shapes(xml_bytes, keep_ids):
    """Parse a slide, drop every top-level shape whose first id is not in keep_ids. Returns (root, tree, {id: shape})."""
    root = etree.fromstring(xml_bytes)
    tree = root.find(".//p:spTree", NS)
    shapes = [sh for sh in tree if etree.QName(sh).localname in ("sp", "cxnSp", "grpSp", "pic", "graphicFrame")]
    keep = {top_id(sh): sh for sh in shapes if top_id(sh) in keep_ids}
    assert set(keep) == set(keep_ids), sorted(set(keep_ids) - set(keep))
    for sh in shapes:
        if top_id(sh) not in keep_ids:
            tree.remove(sh)
    return root, tree, keep


def scratch_shapes(draw):
    """Run draw(slide) on a blank 13.333 x 7.5 in scratch slide and return its shape elements (deep copies).

    The drawing code is diagram_kit; the elements are then moved into the cloned frame by add_shapes()."""
    from pptx import Presentation
    from pptx.util import Inches
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6])
    draw(s)
    return [copy.deepcopy(el) for el in list(s.shapes._spTree)[2:]]


def add_shapes(tree, after_shape, elements, first_id):
    """Insert elements after after_shape, renumbering every cNvPr id (groups included) from first_id. Returns the next free id."""
    next_id = first_id
    for el in elements:
        for c in el.iter(f"{{{NS['p']}}}cNvPr"):
            base = re.sub(r"\s*\d+$", "", c.get("name"))
            c.set("id", str(next_id))
            c.set("name", f"{base} {next_id - 1}")
            next_id += 1
    pos = tree.index(after_shape)
    for k, el in enumerate(elements):
        tree.insert(pos + 1 + k, el)
    return next_id


def assert_no_rel_refs(xml_bytes):
    """The new slide's rels hold only the layout and the notes, so no shape may point to another relationship."""
    assert not re.search(rb'\br:(id|embed|link|pict)=', xml_bytes), "a kept shape holds a relationship reference"


def set_notes_paragraphs(old_xml, lines):
    """Replace the body placeholder text of a notes slide. An empty string in lines makes an empty paragraph."""
    paras = []
    for line in lines:
        if line == "":
            paras.append('<a:p><a:endParaRPr lang="ja-JP"/></a:p>')
        else:
            paras.append(f'<a:p><a:r><a:rPr lang="ja-JP"/><a:t>{escape(line)}</a:t></a:r></a:p>')
    pat = re.compile(r'(<p:ph type="body"[^>]*/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>)(.*?)(</p:txBody>)', re.S)
    assert len(pat.findall(old_xml)) == 1, "the notes body placeholder does not have the expected form"
    return pat.sub(lambda m: m.group(1) + "".join(paras) + m.group(3), old_xml)


# --------------------------------------------------------------------------------------------- page numbers
def renumber_page(xml_bytes, old_no, new_no, page_box=(12.2, 7.12), fmt="{:02d}", strict=True):
    """Static page numbers are text boxes, not fields, so they do not follow an insertion.

    Changes the one text box at page_box (inches) whose only text is the old number. A slidenum field renumbers itself, but its
    cached text is kept in step too. strict=False skips a slide that has no such box instead of raising."""
    root = etree.fromstring(xml_bytes)
    hits = []
    for sp in root.iter(f"{{{NS['p']}}}sp"):
        off, t = sp.find(".//a:off", NS), sp.findall(".//a:t", NS)
        if off is None or len(t) != 1:
            continue
        if abs(int(off.get("x")) - round(page_box[0] * EMU)) < 20000 and abs(int(off.get("y")) - round(page_box[1] * EMU)) < 20000 \
                and t[0].text == fmt.format(old_no):
            hits.append(t[0])
    if strict:
        assert len(hits) == 1, f"page number {old_no}: {len(hits)} boxes found"
    for h in hits[:1]:
        h.text = fmt.format(new_no)
    for fld in root.iter(f"{{{NS['a']}}}fld"):
        if fld.get("type") == "slidenum":
            for t in fld.findall("a:t", NS):
                if t.text == str(old_no):
                    t.text = str(new_no)
    return to_bytes(root)


# ---------------------------------------------------------------------------------------------- docProps/app.xml
def edit_app(app, count_before, after, title):
    """Slides and Notes + 1, the slide-title count + 1, and one title inserted among the slide titles (the last entries)."""
    app = replace_once(app, f"<Slides>{count_before}</Slides>", f"<Slides>{count_before + 1}</Slides>", "app Slides")
    if "<Notes>" in app:
        app = replace_once(app, f"<Notes>{count_before}</Notes>", f"<Notes>{count_before + 1}</Notes>", "app Notes")
    pair = re.compile(r"(<vt:lpstr>[^<]*</vt:lpstr></vt:variant><vt:variant><vt:i4>)(\d+)(</vt:i4></vt:variant></vt:vector></HeadingPairs>)")
    m = pair.search(app)
    assert m and int(m.group(2)) == count_before, "the slide-title pair is not the last heading pair"
    app = pair.sub(lambda m: m.group(1) + str(count_before + 1) + m.group(3), app, count=1)
    vec = re.compile(r'(<TitlesOfParts><vt:vector size=")(\d+)(" baseType="lpstr">)(.*?)(</vt:vector></TitlesOfParts>)', re.S)
    m = vec.search(app)
    assert m, "TitlesOfParts not found"
    items = re.findall(r"<vt:lpstr>.*?</vt:lpstr>|<vt:lpstr/>", m.group(4), re.S)
    assert len(items) == int(m.group(2)) and len(items) >= count_before
    items.insert(len(items) - count_before + after, f"<vt:lpstr>{escape(title)}</vt:lpstr>")
    return vec.sub(lambda m: m.group(1) + str(len(items)) + m.group(3) + "".join(items) + m.group(5), app, count=1)


# ------------------------------------------------------------------------------------------------ the insertion
def insert_slide(src, dst, after, build_slide, build_notes, edit=None, core_replace=None, template=None,
                 title=DEFAULT_TITLE, page_box=(12.2, 7.12), page_fmt="{:02d}", renumber=True, strict_pages=True):
    """Insert a slide after slide `after` (1-based); it becomes slide after + 1.

    build_slide(template_xml: bytes, new_no: int) -> bytes   template = slide `template` (default `after`); its layout is reused
    build_notes(template_notes_xml: str) -> str              the notes of the template slide are the starting point
    edit(zin, parts, edited, new_no)                         optional; parts = slide parts in the ORIGINAL order; set edited[part] = bytes
    core_replace = (old, new)                                optional exact text replace in docProps/core.xml
    """
    template = template or after
    with zipfile.ZipFile(src) as zin:
        parts, order = slide_parts(zin)
        count = len(parts)
        assert 1 <= after <= count and 1 <= template <= count
        names = set(zin.namelist())
        n = 1 + max(int(re.search(r"slide(\d+)\.xml$", p).group(1)) for p in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", p))
        new_slide, new_notes = f"ppt/slides/slide{n}.xml", f"ppt/notesSlides/notesSlide{n}.xml"
        assert new_slide not in names and new_notes not in names
        new_no = after + 1
        tpl_part = parts[template - 1]
        tpl_notes = notes_part_of(zin, tpl_part)
        edited, added = {}, {}

        # 1. the new slide and its notes
        added[new_slide] = build_slide(zin.read(tpl_part), new_no)
        layout = re.search(r'Target="(\.\./slideLayouts/[^"]+)"', zin.read(rels_part_of(tpl_part)).decode("utf8")).group(1)
        added[rels_part_of(new_slide)] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId2" Type="{REL}/notesSlide" Target="../notesSlides/notesSlide{n}.xml"/>'
            f'<Relationship Id="rId1" Type="{REL}/slideLayout" Target="{layout}"/>'
            '</Relationships>').encode("utf8")
        added[new_notes] = build_notes(zin.read(tpl_notes).decode("utf8")).encode("utf8")
        nrels = zin.read(rels_part_of(tpl_notes)).decode("utf8")
        nrels = replace_once(nrels, re.search(r'Target="\.\./slides/[^"]+"', nrels).group(0), f'Target="../slides/slide{n}.xml"', "notes rels")
        added[rels_part_of(new_notes)] = nrels.encode("utf8")

        # 2. package wiring
        ct = zin.read("[Content_Types].xml").decode("utf8")
        edited["[Content_Types].xml"] = replace_once(
            ct, "</Types>",
            f'<Override PartName="/{new_slide}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
            f'<Override PartName="/{new_notes}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>'
            "</Types>", "content types").encode("utf8")
        prels = zin.read("ppt/_rels/presentation.xml.rels").decode("utf8")
        rid = "rId" + str(max(int(x) for x in re.findall(r'Id="rId(\d+)"', prels)) + 1)
        edited["ppt/_rels/presentation.xml.rels"] = replace_once(
            prels, "</Relationships>", f'<Relationship Id="{rid}" Type="{REL}/slide" Target="slides/slide{n}.xml"/></Relationships>',
            "presentation rels").encode("utf8")
        pres = zin.read("ppt/presentation.xml").decode("utf8")
        new_id = max(int(x) for x in re.findall(r'<p:sldId\b[^>]*?\bid="(\d+)"', pres)) + 1
        assert new_id < 2147483648, "slide ids are exhausted"
        prev = re.search(rf'<p:sldId\b[^>]*?r:id="{order[after - 1]}"[^>]*/>', pres).group(0)
        prev_id = re.search(r'\bid="(\d+)"', prev).group(1)
        pres = replace_once(pres, prev, prev + f'<p:sldId id="{new_id}" r:id="{rid}"/>', "sldIdLst")
        if "<p14:sectionLst" in pres:  # a slide missing from the sections makes PowerPoint repair the file
            pres = replace_once(pres, f'<p14:sldId id="{prev_id}"/>', f'<p14:sldId id="{prev_id}"/><p14:sldId id="{new_id}"/>', "section list")
        edited["ppt/presentation.xml"] = pres.encode("utf8")
        edited["docProps/app.xml"] = edit_app(zin.read("docProps/app.xml").decode("utf8"), count, after, title).encode("utf8")
        if core_replace:
            edited["docProps/core.xml"] = replace_once(zin.read("docProps/core.xml").decode("utf8"), *core_replace, "core").encode("utf8")

        # 3. the slides that moved back by one
        if renumber:
            for old_no in range(after + 1, count + 1):
                edited[parts[old_no - 1]] = renumber_page(zin.read(parts[old_no - 1]), old_no, old_no + 1, page_box, page_fmt, strict_pages)

        # 4. the caller's own edits (minutes, pointers, source notes)
        if edit:
            edit(zin, parts, edited, new_no)

        # 5. write: existing parts keep their zip entry info; added parts take the date of the template slide
        with zipfile.ZipFile(dst, "w") as zout:
            for info in zin.infolist():
                data = edited.get(info.filename)
                zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                zi.compress_type, zi.external_attr, zi.create_system = info.compress_type, info.external_attr, info.create_system
                zout.writestr(zi, zin.read(info.filename) if data is None else data)
            stamp = zin.getinfo(tpl_part).date_time
            for name, data in added.items():
                zi = zipfile.ZipInfo(name, date_time=stamp)
                zi.compress_type = zipfile.ZIP_DEFLATED
                zout.writestr(zi, data)
    return {"new_slide": new_slide, "new_notes": new_notes, "new_no": new_no, "edited": sorted(edited), "added": sorted(added)}


# ------------------------------------------------------------------------------------------------- duplicate (CLI)
def duplicate(src, dst, n):
    """Copy slide n (and its notes) as slide n + 1."""
    def build_slide(xml, new_no):
        with zipfile.ZipFile(src) as z:
            parts, _ = slide_parts(z)
            rels = z.read(rels_part_of(parts[n - 1])).decode("utf8")
        others = [t for t in re.findall(r'Type="[^"]*/relationships/([^"]+)"', rels) if t not in ("slideLayout", "notesSlide")]
        assert not others, f"slide {n} has other relationships ({others}); duplicate it in PowerPoint instead"
        return renumber_page(xml, n, new_no, strict=False)
    return insert_slide(src, dst, n, build_slide, lambda notes: notes)


if __name__ == "__main__":
    args = sys.argv[1:]
    if len(args) != 4 or args[2] != "--duplicate" or not args[3].isdigit():
        sys.exit("usage: zip_insert_slide.py IN.pptx OUT.pptx --duplicate N")
    info = duplicate(args[0], args[1], int(args[3]))
    print(f"slide {args[3]} copied as slide {info['new_no']}: {info['new_slide']}")
    print("edited parts:", len(info["edited"]))
