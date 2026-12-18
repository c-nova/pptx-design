# -*- coding: utf-8 -*-
"""Redraw one slide of a finished .pptx at the zip level: new body, same slide position, no python-pptx save.

Use it when the saved deck is the user's master and one slide has to be rebuilt in place (its figure was the wrong figure for the
section, for example a solution diagram sitting in the problem section). The slide keeps its part name, its place in the order,
its slide id, and its notes part; only the body is replaced. Every other part stays byte-identical, with its zip entry info.

Parts this touches, and why:
  edit  ppt/slides/slideN.xml           frame cloned from a neighbouring slide (template), texts set, the new figure added
  edit  ppt/slides/_rels/slideN.xml.rels  layout of the template + the slide's own notes relationship; old pictures dropped
  edit  ppt/notesSlides/notesSlideN.xml  the notes body is rewritten (build_notes)
  drop  ppt/media/...                   only a part that no other .rels file points to any more (usually none: the figures
                                         of a family share their pictures), and its Override entry if it has one
  edit  whatever edit() returns         other notes or faces that pointed at the old figure (a term defined on the old slide, a
                                         "reused from p.36" list)

Library (same helpers as zip_insert_slide):
    import zip_replace_slide as R
    def build_slide(template_xml: bytes, slide_no: int) -> bytes: ...   # Z.keep_shapes, Z.set_text, Z.add_shapes(Z.scratch_shapes(draw))
    def build_notes(old_notes_xml: str) -> str: ...                      # Z.set_notes_paragraphs(old_xml, lines)
    def edit(zin, parts, edited): ...                                    # edited[part] = bytes
    R.replace_slide("in.pptx", "out.pptx", slide_no=3, template_no=2, build_slide=..., build_notes=..., edit=...)

After replacing: normalize_font_lang.py, validate.py, lint_pptx.py, lint_titles.py, measure_text.py, and a part-level diff that lists
only the intended parts. The creationId of the template slide is removed from the new slide (two slides must not share it).
"""
import posixpath
import re
import sys
import zipfile
from pathlib import Path

from lxml import etree

sys.path.insert(0, str(Path(__file__).parent))
import zip_insert_slide as Z  # noqa: E402

P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"


def resolve(rels_part, target):
    """Package path of a relationship target (relative to the part that owns the .rels file)."""
    if target.startswith("/"):
        return target[1:]
    owner_dir = posixpath.dirname(posixpath.dirname(rels_part))  # .../_rels/x.rels -> the folder of x
    return posixpath.normpath(posixpath.join(owner_dir, target))


def strip_creation_id(xml_bytes):
    root = etree.fromstring(xml_bytes)
    for el in root.iter(f"{{{P14}}}creationId"):
        ext = el.getparent()
        lst = ext.getparent()
        lst.remove(ext)
        if len(lst) == 0 and lst.getparent() is not None:
            lst.getparent().remove(lst)
    return Z.to_bytes(root)


def replace_slide(src, dst, slide_no, template_no, build_slide, build_notes, edit=None):
    """Replace the body of slide `slide_no` (1-based) with a frame cloned from slide `template_no`.

    build_slide(template_xml: bytes, slide_no: int) -> bytes
    build_notes(old_notes_xml: str) -> str                    the slide's own notes part is the starting point
    edit(zin, parts, edited)                                  optional; parts = slide parts in presentation order
    """
    with zipfile.ZipFile(src) as zin:
        parts, _order = Z.slide_parts(zin)
        assert 1 <= slide_no <= len(parts) and 1 <= template_no <= len(parts) and slide_no != template_no
        tgt, tpl = parts[slide_no - 1], parts[template_no - 1]
        tgt_notes = Z.notes_part_of(zin, tgt)
        rels_tgt = Z.rels_part_of(tgt)
        edited, dropped_parts = {}, set()

        # 1. the new slide (frame of the template + new figure) and its relationships
        edited[tgt] = strip_creation_id(build_slide(zin.read(tpl), slide_no))
        old_rels = zin.read(rels_tgt).decode("utf8")
        tpl_rels = zin.read(Z.rels_part_of(tpl)).decode("utf8")
        layout = re.search(r'Target="(\.\./slideLayouts/[^"]+)"', tpl_rels).group(1)
        notes_target = re.search(r'Target="(\.\./notesSlides/[^"]+)"', old_rels).group(1)
        edited[rels_tgt] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId2" Type="{Z.REL}/notesSlide" Target="{notes_target}"/>'
            f'<Relationship Id="rId1" Type="{Z.REL}/slideLayout" Target="{layout}"/>'
            '</Relationships>').encode("utf8")

        # 2. the notes body
        edited[tgt_notes] = build_notes(zin.read(tgt_notes).decode("utf8")).encode("utf8")

        # 3. parts only the old slide used (pictures of the old figure). Anything another .rels file points to stays.
        old_targets = {resolve(rels_tgt, t) for rid, t in Z.rel_targets(zin, rels_tgt).items()
                       if "slideLayouts/" not in t and "notesSlides/" not in t}
        still_used = set()
        for name in zin.namelist():
            if name.endswith(".rels") and name != rels_tgt:
                for t in Z.rel_targets(zin, name).values():
                    still_used.add(resolve(name, t))
        dropped_parts = {p for p in old_targets if p not in still_used}
        if dropped_parts:
            ct = zin.read("[Content_Types].xml").decode("utf8")
            for p in dropped_parts:
                ct = re.sub(rf'<Override PartName="/{re.escape(p)}"[^>]*/>', "", ct)
            edited["[Content_Types].xml"] = ct.encode("utf8")

        # 4. the caller's other edits
        if edit:
            edit(zin, parts, edited)

        # 5. write: existing parts keep their zip entry info
        with zipfile.ZipFile(dst, "w") as zout:
            for info in zin.infolist():
                if info.filename in dropped_parts:
                    continue
                data = edited.get(info.filename)
                zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                zi.compress_type, zi.external_attr, zi.create_system = info.compress_type, info.external_attr, info.create_system
                zout.writestr(zi, zin.read(info.filename) if data is None else data)
    return {"slide": tgt, "notes": tgt_notes, "edited": sorted(edited), "dropped": sorted(dropped_parts),
            "kept_pictures": sorted(old_targets - dropped_parts)}
