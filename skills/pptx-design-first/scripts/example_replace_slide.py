# -*- coding: utf-8 -*-
"""Worked example for zip_replace_slide.py: redraw slide 3 of a finished, hand-edited deck (a 30-minute Learning Hour).

Slide 3 of the Learning Hour deck: the scenes spread from the data platform (problem section, no Fabric).

History: slide 3 reused the original p.36 (Fabric platform, OneLake, Purview band) in the problem section, before slide 4 introduces
the Fabric layer. Round 1 drew three cards joined by arrows (platform -> report -> business -> AI); the user said the scenes do not
follow one another, they all derive from the data platform. This version is a hub with three rays and no arrows between the scenes.

What carries over: clone the frame of the neighbour in the same section (KEEP_IDS), set title, lead and band, draw the figure with
diagram_kit on a scratch slide (hub with rays: the figure type for peers that derive from one source), rebuild the notes, and fix what
the old slide used to carry (a term it defined, a "reused from p.NN" list).

Safe to run again on a deck that already carries the dependent edits (slide 5 notes, slide 23 list): edit() skips what is done.

Usage: python3 example_replace_slide.py IN.pptx OUT.pptx [--title-parallel]
Then:  normalize_font_lang.py OUT, validate.py, lint_pptx.py, lint_titles.py, measure_text.py, part-level diff.
"""
import math
import re
import sys
import zipfile
from pathlib import Path

S_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(S_DIR))
import diagram_kit as K  # noqa: E402
import zip_insert_slide as Z  # noqa: E402
import zip_replace_slide as R  # noqa: E402
from diagram_kit import S  # noqa: E402

CHARS_PER_MIN = 300
MINUTES = 2
SLIDE_NO, TEMPLATE_NO = 3, 2  # slide 2 is the neighbour in the same section: same layout and frame
# frame shapes of slide 2: accent bar, section label, title, lead | band box, band text, footer bar, page number, footer text
KEEP_IDS = {2, 3, 4, 5, 55, 56, 57, 58, 59}

TITLE = "データを使う場面は、レポートから業務とAIへ広がる"
TITLE_PARALLEL = "データを使う場面は、レポートにも業務にもAIにも広がる"
LEAD = "データ基盤を起点に、使う人と場面がそれぞれ広がっていきます"
BAND = "広がるほど、全員に同じ権限は渡せないので、使い方に合わせて見られる人と扱い方を決める必要がある"


# ---------------------------------------------------------------------------------- the diagram
def diagram(s):
    shp, txt, ln = K.shp, K.txt, K.ln

    # hub: the data platform the customer has today. Every scene starts here.
    hx, hy = 1.95, 4.25
    shp(s, S.OVAL, hx - 1.33, hy - 1.33, 2.66, 2.66, "mint")
    shp(s, S.OVAL, hx - 1.08, hy - 1.08, 2.16, 2.16, "white", "teal", 2.25)
    shp(s, S.CAN, hx - .25, 3.38, .50, .64, "teal")
    txt(s, "データ基盤", hx - 1.0, 4.10, 2.0, .36, 19, "ink", True, "c")
    txt(s, "Databricks /\nSnowflake など", hx - 1.0, 4.52, 2.0, .52, 13, "muted", False, "c")

    # three scenes, one under the other, each reached by its own ray from the hub; no arrows between them because they do not follow one another
    rx, rw, rh, gap, y0 = 4.55, 8.15, 1.2, .15, 2.30
    rows = [
        ("teal", "person", "レポートで見る", "データ担当者、アナリスト", "見られる人"),
        ("purple", "users", "業務で使う", "部門、経営層、取引先", "見られる人と、\nファイルの扱い"),
        ("blue", "sparkle", "AIが読む", "AIやAgentが、データを読んで答える", "AIに読ませる範囲"),
    ]
    for i, (color, icon, title, who, decide) in enumerate(rows):
        y = y0 + i * (rh + gap)
        ym = y + rh / 2
        shp(s, S.ROUNDED_RECTANGLE, rx, y, rw, rh, "pale", adj=[.12])
        dx, dy = rx - hx, ym - hy
        d = math.hypot(dx, dy)
        ln(s, hx + dx / d * 1.37, hy + dy / d * 1.37, rx - .01, ym, "teal", 3, arrow=True)
        cx, cy = rx + .22 + .42, ym
        shp(s, S.OVAL, cx - .42, cy - .42, .84, .84, color)
        if icon == "person":
            K.ic_person(s, cx - .27, cy - .27, .54, "white")
        elif icon == "users":
            K.ic_users(s, cx - .28, cy - .27, .56, "white", color)
        else:
            K.ic_sparkle(s, cx - .28, cy - .28, .56, "white", color)
        txt(s, title, rx + 1.28, y + .17, 3.75, .36, 19, "ink", True)
        txt(s, who, rx + 1.28, y + .64, 3.75, .3, 14, "muted")
        # what has to be decided for this scene (dashed = not decided yet)
        bx, bw = 9.78, 2.76
        shp(s, S.ROUNDED_RECTANGLE, bx, y + .14, bw, .92, None, "grey", 1.5, dash=True, adj=[.12])
        txt(s, "決めること", bx, y + .21, bw, .2, 11, "teal", True, "c")
        txt(s, decide, bx, y + .43, bw, .58, 15, "ink", True, "c", "m")


# ---------------------------------------------------------------------------------- the speaker notes
SAY = (
    "前のページで、困りごとは、データが基盤の外に出てから起きる、と見ました。"
    "このページでは、その使われ方が、どう広がるかを見ます。"
    "左の丸が、お客様が今お使いのデータ基盤です。ここを起点に、使う場面が別々の方向に広がります。"
    "1つ目は、データ担当者やアナリストが、レポートで見る場面です。"
    "2つ目は、部門や経営層、取引先が、業務のアプリやExcelなどのファイルで使う場面です。"
    "3つ目は、AIやAgentが、データを読んで答える場面です。"
    "この3つは、順番に進むものではなく、同じデータ基盤から並んで広がります。"
    "広がるほど、使う人が増えるので、全員に同じ権限を渡すわけにはいきません。"
    "使い方に合わせて、見られる人と、扱い方を決める必要があります。"
    "点線の枠が、それぞれの場面で決めることです。"
    "では、その決めごとを、どこに置けばよいのか。次のページで、その考え方を見ます。"
)
LOOK = (
    "左の丸が、今のデータ基盤です。そこから伸びる3本の矢印が、使う場面です。"
    "上から、レポートで見る、業務で使う、AIが読む、の3つで、順番ではなく、並んで広がります。"
    "丸いアイコンは使う人で、1人、複数の人、AIを表します。"
    "各場面の右にある点線の枠が、その場面で決めることです。"
)
ASK = (
    "これは何か：データ基盤を起点に、使う場面が広がる様子を示す概念図。3つの場面は順番ではなく、並んで広がる。"
    "実際の人数や広がり方は、お客様ごとに違う。最初からAIを使うお客様もいる。\n\n"
    "前提：「全員に同じ権限は渡せない」は、お客様に確かめる前提で、今の運用が不十分だと決めつけない。"
    "DatabricksやSnowflakeにも、独自のアクセス制御がある。"
    "まず、お客様の今のアクセス制御を聞いたうえで、まだ決まっていない場面を探す。\n\n"
    "決めること：見られる人（権限）、ファイルの扱い（区分、持ち出し）、AIに読ませる範囲。"
    "区分と記録の話は、4枚目から順に説明する。"
)
assert len(SAY) <= CHARS_PER_MIN * MINUTES * 0.85, len(SAY)


# ---------------------------------------------------------------------------------- slide xml and notes
def make_build_slide(title):
    def build_slide(template_xml, slide_no):
        root, tree, keep = Z.keep_shapes(template_xml, KEEP_IDS)
        Z.set_text(keep[4], title)
        Z.set_text(keep[5], LEAD)
        Z.set_text(keep[56], BAND)
        Z.set_text(keep[58], f"{slide_no:02d}")
        Z.add_shapes(tree, keep[5], Z.scratch_shapes(diagram), first_id=60)
        out = Z.to_bytes(root)
        Z.assert_no_rel_refs(out)
        return out
    return build_slide


def build_notes(old_notes_xml):
    lines = [f"想定時間：{MINUTES}分", "", "【話すこと】", SAY, "", "【図の見方】", LOOK, "", "【質問されたら】", *ASK.split("\n")]
    return Z.set_notes_paragraphs(old_notes_xml, lines)


def spoken_chars(notes_xml):
    t = "\n".join(re.findall(r"<a:t>(.*?)</a:t>", notes_xml, re.S))
    return len(t.split("【話すこと】")[1].split("【図の見方】")[0].strip())


SENT5 = "四角の中のセマンティックモデルは、レポートの元になるデータのことです。"


def edit(zin, parts, edited):
    # the old slide 3 defined 「セマンティックモデル」; slide 5 shows the word first, so the definition lives in its notes
    n5 = Z.notes_part_of(zin, parts[4])
    x = zin.read(n5).decode("utf8")
    if SENT5 not in x:
        x = Z.replace_once(x, "Fabricでは、AI活用、可視化、守りの部分を足します。",
                           "Fabricでは、AI活用、可視化、守りの部分を足します。" + SENT5, "notes of slide 5")
        edited[n5] = x.encode("utf8")
    assert spoken_chars(x) <= 3 * CHARS_PER_MIN * 0.85, spoken_chars(x)  # slide 5 has 3 minutes

    # slide 3 does not reuse the original p.36 any more; the appendix source list must not claim it does
    s23 = zin.read(parts[22]).decode("utf8")
    if "再利用：p.36、" in s23:
        edited[parts[22]] = Z.replace_once(s23, "再利用：p.36、42、43、46、47、57、67", "再利用：p.42、43、46、47、57、67", "slide 23 list").encode("utf8")

    # nothing else may still point at the old figure
    for i, p in enumerate(parts, 1):
        if i == SLIDE_NO:
            continue
        assert b"p.36" not in edited.get(p, zin.read(p)), p
        n = Z.notes_part_of(zin, p)
        assert b"p.36" not in edited.get(n, zin.read(n)), n


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    title = TITLE_PARALLEL if "--title-parallel" in sys.argv else TITLE
    src, dst = args
    info = R.replace_slide(src, dst, SLIDE_NO, TEMPLATE_NO, make_build_slide(title), build_notes, edit)
    print("title:", title)
    print("edited parts:", len(info["edited"]), info["edited"])
    print("dropped parts:", info["dropped"], "| pictures kept (shared with other slides):", len(info["kept_pictures"]))
    with zipfile.ZipFile(dst) as z:
        print("spoken chars (slide 3):", spoken_chars(z.read("ppt/notesSlides/notesSlide3.xml").decode("utf8")),
              "limit", int(CHARS_PER_MIN * MINUTES * 0.85))
        print("spoken chars (slide 5):", spoken_chars(z.read("ppt/notesSlides/notesSlide5.xml").decode("utf8")),
              "limit", int(CHARS_PER_MIN * 3 * 0.85))


if __name__ == "__main__":
    main()
