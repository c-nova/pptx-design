# -*- coding: utf-8 -*-
"""Helpers for deriving a new deck from an existing .pptx with python-pptx.

    import sys
    from pathlib import Path
    sys.path.insert(0, str(Path.home() / ".copilot/skills/pptx-design-first/scripts"))
    import deck_tools as T

    src_hash = T.sha256(ORIGINAL)                 # before the build (a hash is fine inside one run)
    prs = Presentation(SOURCE_COPY)               # a local copy, never the original
    kept = T.keep_slides(prs, [36, 47])           # 1-based numbers of source slides to keep
    for s in kept.values():
        T.strip_animations(s)
        T.drop_offcanvas(s, prs)
    ...add new slides, then:
    T.reorder(prs, [s1, kept[36], s2, kept[47]])  # every remaining slide, in the final order
    T.hide(appendix_slide)
    T.drop_deleted_slide_refs(prs)
    prs.save("raw.pptx")
    T.rewrite_fonts("raw.pptx", OUT)               # every font Yu Gothic UI, every run ja-JP (reused slides included)
    assert T.label_info_same(SOURCE_COPY, OUT)
    assert T.sha256(ORIGINAL) == src_hash
    assert T.parts_equal(SOURCE_COPY, ORIGINAL)   # across days, compare parts: sync may change the file hash only

Run the whole build from one script and re-run it after every fix.
"""
import hashlib
import shutil
from pathlib import Path
from zipfile import ZipFile

from normalize_font_lang import FONT, LANG, normalize


def sha256(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def keep_slides(prs, numbers):
    """Delete every slide whose 1-based number is not in `numbers`. Returns {number: slide}."""
    numbers = set(numbers)
    slides = list(prs.slides)
    kept = {n: slides[n - 1] for n in sorted(numbers)}
    for i in reversed(range(len(slides))):
        if i + 1 not in numbers:
            entry = prs.slides._sldIdLst[i]
            prs.part.drop_rel(entry.rId)
            prs.slides._sldIdLst.remove(entry)
    return kept


def reorder(prs, slides):
    """Set the slide order to `slides` (a list of slide objects). Must list every slide."""
    id_list = prs.slides._sldIdLst
    by_part = {prs.slides[i].part: entry for i, entry in enumerate(id_list)}
    assert len(slides) == len(by_part), "reorder() needs every slide exactly once"
    for entry in list(id_list):
        id_list.remove(entry)
    for s in slides:
        id_list.append(by_part[s.part])


def drop_deleted_slide_refs(prs):
    """Remove sections and custom shows (custShowLst, extLst). After slides are deleted they
    still point at the deleted slide IDs. This also drops other presentation-level extensions."""
    for element in list(prs._element):
        if element.tag.endswith(("}custShowLst", "}extLst")):
            prs._element.remove(element)


def strip_animations(slide):
    """Remove animations (p:timing) and slide transitions, including the AlternateContent form."""
    root = slide._element
    for element in list(root):
        tag = element.tag.rsplit("}", 1)[-1]
        if tag in ("timing", "transition"):
            root.remove(element)
        elif tag == "AlternateContent" and any(d.tag.endswith("}transition") for d in element.iter()):
            root.remove(element)


def drop_offcanvas(slide, prs):
    """Remove shapes lying completely outside the slide (leftover authoring notes and drafts)."""
    for sh in list(slide.shapes):
        if None in (sh.left, sh.top, sh.width, sh.height):
            continue
        if (sh.top + sh.height <= 0 or sh.left + sh.width <= 0
                or sh.top >= prs.slide_height or sh.left >= prs.slide_width):
            sh._element.getparent().remove(sh._element)


def hide(slide):
    """Hide the slide in the slide show (it stays editable). Use for the appendix."""
    slide._element.set("show", "0")


def set_notes(slide, text, lang=LANG):
    """Speaker notes. Each run is marked `lang`: python-pptx writes runs without a language, which PowerPoint treats as English."""
    tf = slide.notes_slide.notes_text_frame
    tf.text = text
    for para in tf.paragraphs:
        for run in para.runs:
            run._r.get_or_add_rPr().set("lang", lang)


def rewrite_fonts(src, dst, font=FONT, lang=LANG):
    """Copy src to dst with every text font set to `font` and every run's language set to `lang`. Also fixes the inherited fonts
    of reused source slides, the masters, the layouts and the theme. Edits attribute values only (see normalize_font_lang.py)."""
    return normalize(src, dst, font, lang)


def parts_equal(a, b):
    """True when every zip part has the same CRC and size. Use this, not the file hash, to check that an original
    is unchanged: OneDrive and SharePoint sync can repackage a file (new hash, same content)."""
    with ZipFile(a) as za, ZipFile(b) as zb:
        return ({i.filename: (i.CRC, i.file_size) for i in za.infolist()}
                == {i.filename: (i.CRC, i.file_size) for i in zb.infolist()})


def label_info_same(src, dst):
    """True when the sensitivity label part (docMetadata/LabelInfo.xml) is identical, or absent in src."""
    name = "docMetadata/LabelInfo.xml"
    with ZipFile(src) as a, ZipFile(dst) as b:
        if name not in a.namelist():
            return True
        return name in b.namelist() and a.read(name) == b.read(name)


def publish_copy(out, dest, previous_out_hash=None):
    """Copy out to dest (for example beside the source file). When dest exists, it must still match
    `previous_out_hash` (the hash of the previous output, taken before the build), so that a copy
    the user edited by hand is never overwritten."""
    dest = Path(dest)
    if dest.exists() and previous_out_hash is not None:
        assert sha256(dest) == previous_out_hash, f"{dest} was edited after the last build"
    shutil.copy2(out, dest)
    return dest
