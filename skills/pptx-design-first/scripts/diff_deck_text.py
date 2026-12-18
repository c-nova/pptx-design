# -*- coding: utf-8 -*-
"""Show what a person changed by hand in a deck: compare two decks slide by slide (same order).

Usage: python3 diff_deck_text.py before.pptx after.pptx [--notes]
Prints, per slide: shapes whose text changed (old and new), shapes added or removed, a changed hidden flag, and whether the
speaker notes changed (--notes also prints the first changed line). Shapes are matched by (name, id), then by name.
Use it when the user hands back an edited deck: read the changes, work out the intent, ask if it is ambiguous, then reflect
it in the notes and in the skill (see "手で直された版を受け取ったとき" in SKILL.md).
"""
import sys

from pptx import Presentation


def walk(shapes):
    for sh in shapes:
        yield sh
        if sh.shape_type == 6:
            yield from walk(sh.shapes)


def texts(slide):
    out = {}
    for sh in walk(slide.shapes):
        text = " / ".join(p.text for p in sh.text_frame.paragraphs) if sh.has_text_frame else ""
        out[(sh.name, sh.shape_id)] = (sh.name, text.strip())
    return out


def main():
    a, b = Presentation(sys.argv[1]), Presentation(sys.argv[2])
    show_notes = "--notes" in sys.argv
    sa, sb = list(a.slides), list(b.slides)
    if len(sa) != len(sb):
        print(f"slide count differs: {len(sa)} vs {len(sb)}; comparing the first {min(len(sa), len(sb))}")
    for i, (x, y) in enumerate(zip(sa, sb), 1):
        lines = []
        tx, ty = texts(x), texts(y)
        by_name_y = {}
        for key, (name, text) in ty.items():
            by_name_y.setdefault(name, []).append((key, text))
        used = set()
        for key, (name, text) in tx.items():
            if key in ty:
                other, used_key = ty[key][1], key
            elif by_name_y.get(name):
                used_key, other = next(((k, t) for k, t in by_name_y[name] if k not in used), (None, None))
                if used_key is None:
                    lines.append(f"  removed: {name}: {text[:70]}")
                    continue
            else:
                lines.append(f"  removed: {name}: {text[:70]}")
                continue
            used.add(used_key)
            if text != other:
                lines.append(f"  text   : {name}\n      before: {text}\n      after : {other}")
        for key, (name, text) in ty.items():
            if key not in used and key not in tx and not any(k == key for k in used):
                matched = any(name == n for (n, _t) in tx.values())
                if not matched:
                    lines.append(f"  added  : {name}: {text[:70]}")
        if (x._element.get("show") == "0") != (y._element.get("show") == "0"):
            lines.append("  hidden flag changed")
        na = x.notes_slide.notes_text_frame.text if x.has_notes_slide else ""
        nb = y.notes_slide.notes_text_frame.text if y.has_notes_slide else ""
        if na != nb:
            lines.append("  notes changed")
            if show_notes:
                first = next((l2 for l1, l2 in zip(na.split("\n"), nb.split("\n")) if l1 != l2), "")
                lines.append(f"      first changed line: {first[:120]}")
        if lines:
            added = [l for l in lines if l.startswith("  added")]
            removed = [l for l in lines if l.startswith("  removed")]
            if len(added) + len(removed) > 8:  # a redrawn diagram: summarise instead of listing every shape
                lines = [l for l in lines if l not in added and l not in removed]
                lines.append(f"  diagram redrawn: {len(removed)} shapes removed, {len(added)} added "
                             f"(e.g. removed {removed[0].strip()[9:60] if removed else '-'})")
            print(f"slide {i:02d}")
            print("\n".join(lines))


if __name__ == "__main__":
    main()
