# pptx-design

PowerPoint 資料を、承認を挟みながら段階的に作る、エージェント用のスキルのセットです。
GitHub Copilot（CLI とアプリ）で使えます。

資料づくりでよくある失敗は、中身を詰めないまま、体裁から作り込んでしまうことです。
このスキルは、次の順に進め、各段階で承認を取ってから次へ進みます。

1. シナリオ（誰に、何を伝え、どの順で話すか）を決める
2. デザインのプロトタイプを作って確認する
3. 詳細な PPTX を作る
4. 検査する（題名、フォント、言語、折り返し、描画）

## 含まれるスキル

| スキル | 役割 |
|---|---|
| `pptx-design-first` | 上の 4 段階の進め方、図形の部品、検査用のスクリプト |
| `japanese-deck-writing` | 日本語スライドの文章規範（題名、リード、まとめの役割分担、決め台詞の禁止） |
| `japanese-tech-writing` | 日本語の技術文書の文章規範 |
| `cognitive-rhythm-writing` | 説明的な文章の緩急の設計 |

`pptx-design-first` は、日本語のデッキを作るときに `japanese-deck-writing` を読み、そこから他の 2 つを読みます。
そのため、4 つを同じ場所（兄弟のフォルダ）に入れてください。

## 入れ方

GitHub CLI の `gh skill`（プレビュー）で入れます。

```
gh skill install c-nova/pptx-design --all --agent github-copilot --scope user
```

`--scope user` で、自分のすべてのプロジェクトで使えます。更新は `gh skill update` です。

手で入れるときは、`skills/` の中の 4 つのフォルダを、`~/.copilot/skills/` にコピーします。

### Microsoft Scout で使う

Scout は、`~/.copilot/skills/` にあるスキルを「グローバル」のスキルとして読みます。
そのため、上と同じコマンドで入れれば、Scout からも使えます。

```
gh skill install c-nova/pptx-design --all --agent github-copilot --scope user
```

入れたあとは、Scout を再起動するか、新しい会話を開き、スキル一覧に 4 つが出ることを確認してください。
Scout のチャットで「pptx-design-first を使って、○○のデッキのシナリオ案を出して」と頼むと、承認の手前で止まります。

- Scout に、同じ名前のスキル（自分で作った `pptx-design-first` など）が、すでにある場合は、一覧に同名が 2 つ出ます。使わないほうを外してください。
- 標準の `pptx` スキルは、Scout には最初から入っています。
- Scout で orchestrator（モデルの振り分け）と組み合わせるときは、[AI-Router-Local](https://github.com/c-nova/AI-Router-Local) の Scout 版を入れます。Copilot 版の `orca` は、Scout には不要です。

## 前提

次のものが、別に必要です。このリポジトリには含みません。

- 標準の `pptx` スキル（`validate.py` で、出力の検証に使います）
- Python と `python-pptx`
- LibreOffice と `pdftoppm`（描画の確認用。無くても、作成までは動きます）
- Yu Gothic UI（最終の見え方は、Windows の PowerPoint で確認してください）

## 使い方

```
pptx-design-first スキルを使って、「○○」の 10 枚のデッキを作りたい。
まずシナリオ案を出して、承認を求める所で止まって。
```

承認なしに、次の段階へは進みません。
付属のスクリプトは、スキルを読み込んだフォルダの `scripts/` にあります（題名の検査、描画、文字幅の測定など）。

## 動作の確認状況

- GitHub Copilot CLI で、スキルの読み込み、承認の手前での停止、付属スクリプト（部品、描画、lint）の実行を、各 1 回確認しています。
- Scout では、`~/.copilot/skills/` に置いたスキルが、グローバルのスキルとして一覧に出ることを確認しています（`japanese-deck-writing` は、そこから読み込まれます）。
- シナリオ承認から PPTX 完成までの通しと、Copilot アプリの画面での動作は、まだ確認していません。
- 元は、Microsoft Scout 向けに作ったスキルです。環境に依存する記述を、Copilot 向けに直しています。

## ライセンス

MIT
