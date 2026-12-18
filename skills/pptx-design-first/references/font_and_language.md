# フォントと校正言語

成果物のフォントは Yu Gothic UI、校正言語は ja-JP にそろえる。2026-11-09、Learning Hour のデッキで、依頼者から2つ指示された。

1. 「フォントを全部 Yu Gothic UI に変更して。スキルにも入れておいて」
2. 「PowerPoint 上のコンテンツが全部英語になっていることがある。全部日本語にして。スキルに反映して」（PowerPoint の言語ダイアログの画面を添えて）

## 何が起きていたか（実測）

- フォント：1回目のビルドの後処理（`deck_tools.rewrite_fonts(..., "Noto Sans CJK JP")`、diagram_kit の既定 FONT）が、全パーツの latin、ea、cs と、テーマの Jpan、Hans、Hant を Noto Sans CJK JP にして納品した。QAの描画（LibreOffice）で見た目をそろえるためだった。Noto は作者の Mac の `~/.fonts` にしか無いので、ほかの PC の PowerPoint では別のフォントに置き換わる。依頼者が手で直したスライド（2、3、5）は Yu Gothic UI、游ゴシック、Segoe UI のままで、デッキの中で不揃いだった。
- 言語：python-pptx が作るラン（図形の文字、台本）には lang が付かない。lang の無いランは、PowerPoint では英語（アプリの既定）として扱われる。実測：スライド11の23か所が lang なし。`a:rPr` の無いランが177（すべてノート。python-pptx で台本を書いたため）。スライド3〜7と19に `lang="en-US" altLang="ja-JP"` のラン（Fabric、AI、OneLake、Purview などの英字の語）。レイアウトとマスターに en-US が約2,500か所。
- 困ること：lang の無いランと en-US のランは、英語の辞書で校正される。依頼者は「PowerPoint 上のコンテンツが全部英語になっていることがある」と指摘した（言語ダイアログの画面付き）。英字の製品名に波線が出るかは、このデッキでは見ていない（未確認）。

## 決まり

- 成果物の全文字を Yu Gothic UI にする（欧文、日本語、テーマ、マスター、レイアウト、ノート）。成果物に、QA用のフォントを書かない。
- 全ランを `lang="ja-JP"` にする。英字だけのラン（Fabric、AI、OneLake）も同じ。`altLang` が ja-JP だったものは en-US にする（既存の日本語のランに多い組み合わせ `lang="ja-JP" altLang="en-US"` にそろえる）。
- 太さは Regular と Bold だけ。Yu Gothic UI Semibold、Light は別名のフォントなので、成果物では使わず、`b="1"` で Bold にする。
- 触らないもの：箇条書きのフォント（`a:buFont`。Arial、Wingdings）、`a:sym`、記号とアイコンのフォント（Wingdings、Segoe MDL2 Assets、Segoe UI Emoji など）、テーマ参照（`+mn-lt` など）、`noProof`（校正しない）、`docProps/app.xml`（PowerPoint が保存し直すと更新される。誰も読まない）。
- 言語ダイアログの「スペル チェックと文章校正を行わない」が「−」（混在）のときは、noProof のランとそうでないランが混ざっている。言語の変更では変わらない。依頼者のデッキは、元資料から引いたスライド（3、5、16〜18）に noProof があり、そのままにした。そろえたいときは、依頼者に聞く。

## 手順

```bash
S=~/.copilot/skills/pptx-design-first/scripts
python3 $S/normalize_font_lang.py in.pptx out.pptx      # 直す（zip 上で、属性値を書き換え、`a:rPr` の無いランに空の `<a:rPr lang="ja-JP"/>` を足す）
python3 $S/normalize_font_lang.py deck.pptx --check     # 検査だけ（問題があれば終了コード1。lint_pptx.py にも入っている）
```

python-pptx で組み立てるときは、diagram_kit が各ランに `lang` と Yu Gothic UI を付け、ノートは `deck_tools.set_notes` で書き、最後に `T.rewrite_fonts(raw, OUT)` を通す（テーマのフォント表、マスター、レイアウト、再利用した元スライドを直す）。

PowerPoint で手で直すとき（言語）：Mac は ツール > 言語、Windows は 校閲 > 言語 > 校正言語の設定（メニュー名は版で違う）。「更新対象」を「ドキュメント」にして、一覧から「日本語」を選ぶ。マスターとレイアウトの文字にも効くかは未確認。normalize_font_lang.py は、そこにある言語も直す。

## 直したあとの確認

1. `normalize_font_lang.py --check` と `lint_pptx.py` が0件。
2. 変わったのが、意図した属性だけか。`lang`、`altLang`、`err`、`typeface`、`panose`、`pitchFamily`、`charset` を除き、中身の無い `a:rPr` も除いて、パーツごとに c14n 比較する（差が出るのは、意図して直したパーツだけ）。
3. 全スライドと全ノートの `a:t` が、直す前と一致する。
4. validate.py（スキーマ）が通る。
5. 全スライドを描画する。フォントが替わると、欧文の幅が変わる。行末から1文字だけ次の行へ落ちた箇所を探す。例：Yu Gothic UI は欧文が Noto より広く、「DirectQuery／ライブ接続は対象外」の「外」が2行目に落ちたので、その枠を0.2インチ広げて直した（補足ページ）。
6. 保存先を差し替える前に、直前の版を退避する。

## 描画

LibreOffice に Yu Gothic UI は無い。PowerPoint for Mac は、アプリの中に持っている（`/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts/` の `YuGothM.ttc` が標準、`YuGothB.ttc` が太字。`YuGothR.ttc`、`YuGothL.ttc` に Semilight、Light。各 ttc の2番目以降の面が Yu Gothic UI。1番目は Yu Gothic）。render.sh は、この4ファイルへのリンクを一時フォルダに置き、fontconfig の設定に足して描画する（コピーしない。PDF にはフォントの一部が埋め込まれるので、PDF は一時フォルダに置いて消す）。確認：PDF のフォント一覧が YuGothicUI-Regular、YuGothicUI-Bold になる（`KEEP_PDF=1` で PDF を残し、`/opt/homebrew/bin/pdffonts` で見る。Homebrew の poppler にあり、miniconda の PATH には無い。2026-11-09 に確認済み）。

同梱フォントが無い環境では、render.sh が、Yu Gothic UI を Noto Sans CJK JP に替えた一時コピーを描画して警告する（折り返しは近似）。成果物を替えるのではなく、一時コピーだけを替える。

## 幅の実測（2026-11-10）

「1行に収まる」は、手計算で言わない。Yu Gothic UI は、かなが詰まる（比例幅）ので、文字数で数えると数%ずれる。scripts/measure_text.py が、PowerPoint 同梱の実物（`YuGothM.ttc` の index 1 が Regular、`YuGothB.ttc` の index 1 が Bold）で各ランの幅を足し、枠の内側の幅に対する割合を出す。

実例（スライド11の帯、16pt、枠の幅 11.70 インチ＝842.4pt）

| 文言 | 実測 | 描画（LibreOffice＋実物のフォント） |
|---|---|---|
| Fabric で秘密度ラベルが設定されていれば、Cowork で…継承される（直す前） | 85.0% | 1行 |
| Fabric のセマンティックモデルに秘密度ラベルが設定されていれば、Cowork で…（最初の案） | 100.5% | 最後の「る」が2行目に落ち、帯の下へはみ出した（1行目の右端は枠の98.5%） |
| 上の文の「設定されていれば」を「あれば」に短くした版（反映した版） | 92.3% | 1行（最後の字の右端が枠の91.7%） |

実測と描画は、0.5%以内で一致した。最初の案を、手計算で「約92%で1行」と案内したのは誤りだった（その数字は、反映した版に近い）。案内する前に、測る。

使い方：`measure_text.py --text "文" --size 16 --box-in 11.70`（提案する文言を測る。`--text` は複数回書ける）、`measure_text.py deck.pptx --slide 11`（スライドの全枠）、`measure_text.py deck.pptx --warn 90`（90%以上も出す）。1行の文は、PowerPoint と LibreOffice の差（1〜2%）を見て、94%以下にする。長さを減らす順序：意味を変えない1か所の言い換え（例：「設定されていれば」→「あれば」）、次に語の削除。字の大きさと枠の幅は、承認済みのデザインを変えるので、先に聞く。

このデッキ（2026-11-10）：見えているスライドは、WRAP が0件。90%以上は、5枚目の吹き出し「Data エンジニアとの」の93.7%と、11枚目の帯の92.3%だけ。14枚目の題名は、lint_titles.py が「28文字、目安27文字」と警告したが、実測は枠の82%だった。非表示の補足では、22枚目の「DirectQuery／ライブ接続は対象外」が98.1%で、余裕が小さい。

測れないもの：表、レイアウトのプレースホルダーから大きさを引く文字、単語の途中で切れない欧文の折り返し、禁則処理。再利用した元スライド（補足ページ）は、プレースホルダーと改行が多いので、`--all` の結果は目安にとどまる（WRAP の多くは誤検出）。

## 実績（2026-11-09、Learning Hour のデッキ）

348パーツを書き換えた（スライド21、ノート22、マスター12、レイアウト278、テーマ13、presentation.xml、ノートマスター）。フォント約5,000か所（Noto 4,919、Segoe UI 系73、游ゴシック22）、言語約2,700か所（en-US 2,607、うち約2,500がレイアウトとマスター。lang なし69、en-GB 26、ja 3、pt-BR 2）、`a:rPr` の無いラン177に `a:rPr` を追加。全スライドと全ノートの文字は一致、validate.py と lint は通った。修復ダイアログは、新しい版で3回の起動で出なかった（旧版も出なかった。間欠的なので証拠にならない）。

## PowerPoint で保存し直したあと（2026-11-09 17:33 の実例）

依頼者が、直した版を PowerPoint で開き、スライド11の文を打ち替えて保存した。保存のあとで `--check` を通すと、次の2つが出た。

- 手で打った英字（Fabric、Cowork）は `lang="en-US"` のランになる（日本語入力の中で英字を打つと、PowerPoint は英語として扱う）。レイアウト4枚にも、en-US が戻っていた。→ normalize_font_lang.py で、反映のたびに直す。
- 触ったスライドの段落末が、属性なしの `<a:endParaRPr/>` で書かれる（41か所）。文字を持たないので、`--check` は報告せず、normalize_font_lang.py も触らない（以前は「language missing」と出ていた。2026-11-10 までは normalize だけが `lang` を足していて、検査との判断が食い違っていた。次の再保存で、13、14枚目の60か所が余計な書き換えの候補になったので、そろえた。対象は、属性も子も無い `<a:endParaRPr/>` だけで、属性や子を持つものは、これまでどおり直す）。

手直しを受け取るたびに、反映の前に normalize_font_lang.py を通す。

## 2回目の保存し直し（2026-11-10 09:12 の実例）

依頼者が、スライド9の文頭に「Fabric の」を足して保存した（11枚目の帯は私の版のまま）。

- 手で打った「Fabric 」のランが `lang="en-US"`（1か所）。非表示スライド（17、18、19、21枚目）のノートにある、文字のない空のランも `lang="en-US"`（4か所）。計5か所を `ja-JP` に直した。書き換えたのは、この5パーツの5タグだけ。
- パーツ名が表示順に振り直され、元の版とパーツ名で比べると76パーツが「変わった」と出た。位置で比べると、変わったのはスライド9と11の文言だけ（図形の位置と大きさ、ノート、非表示は同じ）。
- 足した語の幅は、直したあとに measure_text.py で測った（9枚目の文は、枠の86.4%で1行）。
