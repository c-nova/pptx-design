# -*- coding: utf-8 -*-
"""Five example diagram slides built with diagram_kit (generic placeholder text).

Usage: python3 example_diagrams.py [out.pptx]      (default: example.pptx in the current directory)

Copy a function, replace the labels, and keep the geometry while the text length stays similar.
The area for a diagram is y = 2.3 to 6.2 inches; the lead ends near y = 2.5; the band starts at 6.36.
"""
import sys
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches

sys.path.insert(0, str(Path(__file__).parent))
import deck_tools as T
import diagram_kit as K
from diagram_kit import S


def gates(s):
    """Checkpoints on a path from the source to the user. Each checkpoint asks one question."""
    y0 = 4.12
    K.ln(s, 1.95, y0, 11.5, y0, "teal", 5, arrow=True)
    K.shp(s, S.CAN, .78, y0 - .72, 1.12, 1.44, "teal")
    K.txt(s, "データ", .5, y0 + .86, 1.68, .34, 16, "ink", True, "c")
    K.shp(s, S.OVAL, 11.5, y0 - .58, 1.16, 1.16, "dark")
    K.ic_person(s, 11.69, y0 - .43, .78, "white")
    K.txt(s, "利用者", 11.2, y0 + .86, 1.76, .34, 16, "ink", True, "c")
    stations = [
        (3.55, "teal", K.ic_lock, "誰が見られる？", "A 権限", "対象、範囲、ロールを\n決める"),
        (6.75, "purple", K.ic_tag, "どう扱う？", "B 分類", "区分ごとの扱いを\n決める"),
        (9.95, "blue", K.ic_search, "何が起きた？", "C 記録", "利用の記録と\nアラートを確認"),
    ]
    for cx, color, icon, question, tag, caption in stations:
        K.txt(s, question, cx - 1.45, 2.62, 2.9, .5, 22, "ink", True, "c")
        K.shp(s, S.OVAL, cx - .68, y0 - .68, 1.36, 1.36, color, "white", 5)
        icon(s, cx - .42, y0 - .42, .84, "white", color)
        K.pill(s, tag, cx - .7, 5.1, 1.4, .38, color, "white", 15)
        K.txt(s, caption, cx - 1.45, 5.6, 2.9, .6, 14, "muted", False, "c")


def branch(s):
    """One source, two lanes. Check and cross badges show what continues and what does not."""
    K.shp(s, S.ROUNDED_RECTANGLE, .62, 2.3, 2.75, 3.85, "mint", adj=[.06])
    K.txt(s, "元のアイテム", .62, 2.46, 2.75, .3, 15, "teal", True, "c")
    K.shp(s, S.CAN, .97, 2.98, .86, 1.05, "teal")
    K.shp(s, S.ROUNDED_RECTANGLE, 2.08, 3.04, .95, .95, "gold", adj=[.16])
    K.ic_bars(s, 2.1, 3.06, .9, "ink")
    K.shp(s, S.DOWN_ARROW, 1.78, 4.18, .44, .4, "teal")
    K.pill(s, "社外秘", .85, 4.68, 2.3, .62, "gold", "ink", 18)
    K.txt(s, "区分ラベル", .62, 5.45, 2.75, .3, 15, "muted", False, "c")

    for y in (2.3, 4.35):
        K.shp(s, S.ROUNDED_RECTANGLE, 3.95, y, 8.75, 1.8, "pale", adj=[.08])
        K.go(s, 3.42, y + .73, .46, .34)

    # lane 1: access inside the system
    K.shp(s, S.OVAL, 4.15, 2.6, .85, .85, "teal")
    K.ic_shield(s, 4.27, 2.72, .62, "white", "teal")
    K.txt(s, "社内の\nアクセス", 5.15, 2.6, 1.6, .85, 17, "ink", True, "l", "m")
    K.pill(s, "ポリシー", 4.15, 3.58, 1.75, .34, "purple", "white", 13)
    K.go(s, 6.8, 3.03, .46, .34, "grey")
    K.ic_person(s, 7.5, 2.62, .85, "blue")
    K.badge_ok(s, 8.3, 3.42, .19)
    K.txt(s, "指定した人", 8.62, 2.72, 1.75, .35, 16, "ink", True)
    K.txt(s, "権限を維持", 8.62, 3.1, 1.75, .3, 13, "muted")
    K.ic_person(s, 10.45, 2.62, .85, "grey")
    K.badge_no(s, 11.25, 3.42, .19)
    K.txt(s, "それ以外", 11.57, 2.72, 1.1, .35, 16, "ink", True)
    K.txt(s, "アクセス不可", 11.57, 3.1, 1.1, .3, 13, "muted")

    # lane 2: exported files
    K.shp(s, S.OVAL, 4.15, 4.9, .85, .85, "teal")
    K.ic_export(s, 4.34, 5.0, .62, "white", "teal")
    K.txt(s, "出力した\nファイル", 5.15, 4.9, 1.6, .85, 17, "ink", True, "l", "m")
    K.go(s, 6.8, 5.08, .46, .34, "grey")
    for x, ext, color in ((7.5, "xlsx", "xl"), (8.4, "pdf", "pdf"), (9.3, "pptx", "ppt")):
        K.file_icon(s, x, 4.62, .7, .88, ext, color, tag=True)
    K.badge_ok(s, 7.64, 5.82, .15)
    K.txt(s, "区分と保護が続く", 7.88, 5.67, 2.2, .3, 14, "ink")
    K.ln(s, 10.25, 4.55, 10.25, 6.0, "grey", 1.5, dash=True)
    for x, ext in ((10.5, "csv"), (11.4, "txt")):
        K.file_icon(s, x, 4.62, .7, .88, ext, "grey", dim=True)
    K.badge_no(s, 10.64, 5.82, .15)
    K.txt(s, "引き継がれない", 10.88, 5.67, 1.8, .3, 14, "ink")


def process(s):
    """Three chevron steps. The dashed box under each step asks who owns it."""
    xs, w = [.62, 4.74, 8.86], 3.84
    steps = [("1  記録する", "teal", S.PENTAGON), ("2  見極める", "purple", S.CHEVRON),
             ("3  直す", "blue", S.CHEVRON)]
    for x, (label, color, kind) in zip(xs, steps):
        K.put(K.shp(s, kind, x, 2.3, w, .9, color, adj=[.3]), label, 21, "white", True)
    icons = [(K.ic_log, "teal", "mint"), (K.ic_bell, "purple", "purplebg"), (K.ic_gear, "blue", "bluebg")]
    captions = ["誰が何をしたかを残す\n（残す期間も確認）", "アラートから、あやしい動きを調べる\n（専門用語は括弧で添える）",
                "共有や権限を見直す\n判断を記録する"]
    owners = ["記録を見る人は？", "アラートを受ける人は？", "設定を直す人は？"]
    for x, (icon, color, bg), caption, who in zip(xs, icons, captions, owners):
        cx = x + w / 2
        K.shp(s, S.OVAL, cx - .65, 3.4, 1.3, 1.3, bg)
        icon(s, cx - .4, 3.65, .8, color, bg)
        K.txt(s, caption, x, 4.82, w, .62, 15, "muted", False, "c")
        K.shp(s, S.ROUNDED_RECTANGLE, x + .42, 5.6, w - .84, .56, None, "grey", 1.5, dash=True, adj=[.5])
        K.ic_person(s, x + .62, 5.68, .4, "grey")
        K.txt(s, who, x + 1.12, 5.6, w - 1.6, .56, 14, "ink", True, "l", "m")


def equation(s):
    """Three conditions plus signs, then an equals sign and the conclusion."""
    blocks = [
        (.62, "teal", K.ic_cyl, "既存を活かせる", "いまの処理と運用は\nそのまま継続"),
        (3.72, "purple", K.ic_users, "利用経路を整えたい", "利用者まで届く経路で\n共通の管理をしたい"),
        (6.82, "blue", K.ic_target, "検証範囲を絞れる", "対象、権限、出力を\n限定して確認"),
    ]
    y, h = 2.4, 3.5
    for x, color, icon, title, caption in blocks:
        K.shp(s, S.ROUNDED_RECTANGLE, x, y, 2.6, h, "pale", adj=[.08])
        K.shp(s, S.OVAL, x + .65, y + .32, 1.3, 1.3, color)
        icon(s, x + .85, y + .52, .9, "white", color)
        K.txt(s, title, x + .1, y + 1.85, 2.4, .45, 19, "ink", True, "c")
        K.txt(s, caption, x + .1, y + 2.4, 2.4, .8, 14, "muted", False, "c")
    K.shp(s, S.MATH_PLUS, 3.3, 4.0, .34, .34, "grey")
    K.shp(s, S.MATH_PLUS, 6.4, 4.0, .34, .34, "grey")
    K.shp(s, S.MATH_EQUAL, 9.5, 4.0, .34, .34, "grey")
    K.shp(s, S.ROUNDED_RECTANGLE, 9.92, y, 2.78, h, "teal", adj=[.08])
    K.shp(s, S.OVAL, 10.66, y + .32, 1.3, 1.3, "white")
    K.ic_check(s, 10.86, y + .52, .9, "teal")
    K.txt(s, "PoCを提案", 10.0, y + 1.8, 2.62, .5, 21, "white", True, "c")
    K.txt(s, "残るリスクと費用を明示", 10.0, y + 2.4, 2.62, .4, 14, "mint", False, "c")


def fanout(s):
    """One source fans out to three scenes. Each scene card ends with a dashed '?' pill: the question to ask the customer."""
    xs = [.62, 4.74, 8.86]
    cxs = [x + 1.92 for x in xs]
    mid = cxs[1]
    K.shp(s, S.ROUNDED_RECTANGLE, mid - 2.445, 2.3, 4.89, .74, "pale", "line", 1.5, adj=[.2])
    K.shp(s, S.CAN, mid - 2.15, 2.42, .42, .5, "teal")
    K.txt(s, "データ基盤", mid - 1.5, 2.36, 3.8, .36, 19, "ink", True)
    K.txt(s, "製品名や補足を、小さく添える", mid - 1.5, 2.72, 3.8, .26, 13, "muted")
    K.ln(s, mid, 3.04, mid, 3.3, "teal", 3)
    K.ln(s, cxs[0], 3.3, cxs[2], 3.3, "teal", 3)
    cards = [
        ("teal", K.ic_users, "使う人が増える", "データ担当者だけでなく、\n部門や役員も見る", "誰が見ている？"),
        ("purple", K.ic_export, "ファイルで持ち出される", "Excelなどのファイルにして、\n誰かに渡せてしまう", "渡した先を、追える？"),
        ("blue", K.ic_sparkle, "AIがデータを読む", "AIが、データを読んで答える。\n何を読ませるかを決める", "何を読ませる？"),
    ]
    for x, cx, (color, icon, title, desc, q) in zip(xs, cxs, cards):
        K.ln(s, cx, 3.3, cx, 3.66, "teal", 3, arrow=True)
        K.shp(s, S.ROUNDED_RECTANGLE, x, 3.66, 3.84, 2.54, "pale", adj=[.07])
        K.shp(s, S.OVAL, cx - .41, 3.78, .82, .82, color)
        icon(s, cx - .27, 3.92, .54, "white", color)
        K.txt(s, title, x, 4.66, 3.84, .36, 19, "ink", True, "c")
        K.txt(s, desc, x + .1, 5.04, 3.64, .5, 14, "muted", False, "c")
        K.shp(s, S.ROUNDED_RECTANGLE, x + .42, 5.66, 3.0, .4, None, "grey", 1.5, dash=True, adj=[.5])
        K.put(K.shp(s, S.OVAL, x + .52, 5.71, .3, .3, "gold"), "?", 13, "ink", True)
        K.txt(s, q, x + .95, 5.66, 2.4, .4, 14, "ink", True, "l", "m")


EXAMPLES = [
    (gates, "確認点は、見られる人、扱い方、記録の3つ", "入口から出口までの経路に、確認点を順に置きます。",
     "例1  経路上の確認点", "次の行動：確認点ごとに、担当者と設定の有無を埋める", "mint", False),
    (branch, "出力したあとも、保護が続くとは限らない", "社内のアクセスと、持ち出したファイルは、別の条件で決まります。",
     "例2  分岐と可否", "続かない形式があることを、導入前に確認する", "amberbg", False),
    (process, "検知のあとは、記録、見極め、直すの順に進める", "記録して、見極めて、直す。この3段階を、担当者つきで回します。",
     "例3  3段のプロセス", "次の行動：担当者を決めてから運用を始める", "mint", True),
    (equation, "提案する条件は、3つがそろったとき", "どれかが欠ける場合は、追加の提案を急ぎません。",
     "例4  足し算の式", "顧客への一言：「まず1つの経路で確かめませんか」", "mint", False),
    (fanout, "困りごとは、データが基盤の外に出てから起きる", "データ基盤にデータがあっても、使われ方は次の3つに広がります。",
     "例5  1つの起点から3つの場面", "最初の質問：「基盤を出たあとの場面も、管理の対象になっていますか？」", "mint", False),
]


def build(out):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    for page, (draw, title, lead, section, band, color, chip) in enumerate(EXAMPLES, 1):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        K.frame(s, title, lead, section, page, chip=chip)
        draw(s)
        K.band(s, band, color)
        T.set_notes(s, "想定時間：2分\n\n【話すこと】\n（話し言葉の台本）\n\n【図の見方】\n（読む順番と、最初に見る場所）\n\n"
                       "【質問されたら】\n（仕様の制限、対象外、前提など、本編で話さない注意点）")
    raw = str(out) + ".raw"
    prs.save(raw)
    T.rewrite_fonts(raw, out)  # theme fonts and the language of every run: the last step of a real build, too
    Path(raw).unlink()
    return len(prs.slides)


if __name__ == "__main__":
    target = sys.argv[1] if len(sys.argv) > 1 else "example.pptx"
    print("saved", target, build(target), "slides")
