# -*- coding: utf-8 -*-
"""Check slide text against the Japanese deck-writing rules before showing a deck to the user.

Usage: python3 lint_titles.py deck.pptx [--min-size 24] [--allow-kuten]
A title is the largest text (at least --min-size pt) whose top edge is above 2.0 in. Exit code 1 when there is an error.

Errors: a full stop anywhere in the title (including the middle; hidden slides too, and a title placeholder whatever its size), a
polite ending (です、ます), a full stop (。) in any text on a visible slide: leads, chips, cards, bands and tables too, and a full
stop in the places that also read as titles: the document title and subject (File > Info) and the slide-title list in docProps/app.xml.
The speaker notes are not checked (they are a spoken script). Half-width and full-width periods (｡ ．) and a trailing "." count as full stops.
Information (not counted): a full stop on a hidden slide (appendix pages often quote source text), or on any slide with --allow-kuten.
Warnings: the title ends with a particle (no predicate, e.g. "…ところから"), two or more commas, more characters than one
line holds, an exclamation mark or an ellipsis, a contrast form ("〜ではなく〜"). These do not prove a title is good: the real
test stays "can a reader guess the page from the title alone", and a human has to make that call (see references/title_rewrites.md).
"""
import re
import sys
import zipfile

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.util import Inches

STOP = re.compile(r"[。｡．]|\.\s*$")
POLITE = ("です", "ます", "ました", "でした", "でしょう", "ください", "ません")
DANGLING = ("から", "ので", "ため", "ことで", "を", "に", "で", "と", "の", "が", "は", "も", "へ", "や", "て", "、")


def width_in_chars(text):
    """Full-width characters count 1, ASCII counts 0.5 (a 1 em full-width character is the unit)."""
    return sum(.5 if ord(c) < 0x2000 else 1 for c in text)


def slide_texts(shapes):
    """Yield the text of every text frame and table cell, going into groups."""
    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from slide_texts(sh.shapes)
        elif sh.has_text_frame and sh.text_frame.text.strip():
            yield sh.text_frame.text
        elif getattr(sh, "has_table", False) and sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    if cell.text.strip():
                        yield cell.text


def title_of(slide, min_pt):
    best = None
    for sh in slide.shapes:
        if not sh.has_text_frame or sh.top is None or sh.top > Inches(2.0):
            continue
        lines = [" ".join(line.split()) for line in sh.text_frame.text.split("\n") if line.strip()]
        text = " ".join(lines)
        size = max((r.font.size.pt for p in sh.text_frame.paragraphs for r in p.runs if r.font.size), default=0)
        is_title_ph = sh.is_placeholder and sh.placeholder_format.type in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)
        if text and (size >= min_pt or is_title_ph) and (best is None or size > best[0] or is_title_ph):
            best = (size, text, sh.width / 914400, lines)
    return best


def main():
    path = sys.argv[1]
    min_pt = float(sys.argv[sys.argv.index("--min-size") + 1]) if "--min-size" in sys.argv else 24
    prs = Presentation(path)
    errors = warnings = 0
    for i, slide in enumerate(prs.slides, 1):
        found = title_of(slide, min_pt)
        if not found:
            continue
        size, text, width, lines = found
        problems = []
        if STOP.search(text):
            problems.append(("E", "句点が入っている（文中も不可）。2文なら1文にまとめ、片方はチップか帯へ移す"))
        if text.endswith(POLITE):
            problems.append(("E", "敬体で終わっている。常体か体言止めにする"))
        if not text.endswith(("？", "?")) and text.endswith(DANGLING):
            problems.append(("W", "助詞で終わっている。述語がなく、途切れた形になっていないか"))
        if text.count("、") >= 2:
            problems.append(("W", "読点が2つ以上。ためる読点を削れないか"))
        per_line = width / (size / 72) * 0.9
        longest = max(width_in_chars(line) for line in lines)
        if longest > per_line:
            problems.append(("W", f"1行に収まらない可能性（{longest:.0f}文字、1行の目安{per_line:.0f}文字）"))
        if re.search(r"[！!…]", text):
            problems.append(("W", "感嘆符か余韻の記号。事実を言う題名にする"))
        if re.search(r"ではなく", text):
            problems.append(("W", "対比で決める型の疑い。そのページで得るものを書く"))
        for level, message in problems:
            errors += level == "E"
            warnings += level == "W"
            print(f"slide {i:02d} {level}: {message}\n          {text}")
    # A full stop is not allowed anywhere on a visible slide (the user asked for "全部取る" on 2026-11-09).
    # Hidden slides, and every slide with --allow-kuten, only get an information line.
    allow = "--allow-kuten" in sys.argv
    for i, slide in enumerate(prs.slides, 1):
        hidden = slide._element.get("show") == "0"
        for text in slide_texts(slide.shapes):
            if "。" not in text:
                continue
            shown = " ".join(text.split())[:90]
            if hidden or allow:
                print(f"slide {i:02d} i: 句点がある（{'非表示スライド' if hidden else '--allow-kuten'}のため数えない）\n          {shown}")
            else:
                errors += 1
                print(f"slide {i:02d} E: 画面上の文字に句点がある。末尾の句点は取り、2文は「で、」「し、」「：」で1文にする\n          {shown}")
    # the document title, subject and the slide-title list are shown in File > Info, Finder and the outline: they must not carry a full stop either
    props = prs.core_properties
    for label, value in (("文書のタイトル", props.title), ("文書の件名", props.subject)):
        if value and STOP.search(value):
            errors += 1
            print(f"props E: {label}に句点がある（File > Info に出る）\n          {value}")
    with zipfile.ZipFile(path) as z:
        if "docProps/app.xml" in z.namelist():
            for t in re.findall(r"<vt:lpstr>(.*?)</vt:lpstr>", z.read("docProps/app.xml").decode("utf8"), re.S):
                if STOP.search(t):
                    errors += 1
                    print(f"props E: docProps/app.xml のスライド題名の一覧に句点がある\n          {t[:90]}")
    print(f"{path}: errors {errors} | warnings {warnings}")
    sys.exit(1 if errors else 0)


if __name__ == "__main__":
    main()
