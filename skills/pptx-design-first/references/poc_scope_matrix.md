# PoC の範囲を決める対応表（実例：Fabric と Purview のラベル）

2026-11-09、Learning Hour のデッキの13枚目（PoC の進め方）で、「始点がレポートだけだと、ラベルの機能を確かめられないのでは」と指摘された。Microsoft Learn で、「確かめたい機能 × 対象」の対応表を作ると、レポートで確かめられるのは、ファイルへの引き継ぎだけだった。

## 対応表（Learn の記載。確認日 2026-11-09）

| 確かめたいこと | 効く対象 | レポートだけで確かめられるか |
|---|---|---|
| ラベルを付ける（手動、既定、必須、API） | Fabric の全項目。必須ラベルは Power BI で完全に対応 | 一部。レポートには付けられるが、レイクハウスなどへの付与は見せられない |
| ラベルが下流に続く（継承） | Power BI から Power BI、Fabric から Fabric、Fabric から Power BI。Power BI から Fabric は非対応 | できない。レポートは末端で、下流が無い |
| 見られる人をラベルで絞る（保護ポリシー） | Fabric のネイティブ項目（レイクハウスなど）と、Power BI のセマンティックモデル。レポートとダッシュボードは対象外 | できない |
| ファイルにしてもラベルと暗号化が続く（エクスポート） | Power BI の項目から、Excel、PDF、PowerPoint、Analyze in Excel、pbix。CSV と TXT は続かない | できる。ただし Power BI の機能で、Fabric が無くても使える |
| 機密情報の検知と通知（DLP） | セマンティックモデル、レイクハウス、ウェアハウス、KQL DB、ミラーリング DB、SQL DB、Cosmos DB。レポートは対象外。DirectQuery とライブ接続は対象外。Delta 形式のみ | 一部。セマンティックモデルを通して。レポートでは不可 |

「権限のない人に見えないか」は、主に Fabric の権限と、行や列の制限の話。ラベルで見られる人を絞る機能（保護ポリシー）は、別の機能で、プレビュー。混ぜて言わない。

## 結果としての始点と範囲

- 始点：ラベルを付けた Fabric のデータ（レイクハウス、ウェアハウス、ミラーリング DB）。Power BI だけの構成でもラベルと保護ポリシーは使えるので、Fabric の層の価値を見せるには、Fabric の項目が要る。
- 今回の対象：Fabric のデータ → Power BI（レポートと元データ）→ ファイル。矢印の上に、確かめることを書く（「ラベルが続くか」「ラベルと守りが続くか」）。
- あとで：AI やエージェント（点線の枠）。
- 確かめる項目（カードに4行）：ラベルが続くか、権限外の人に見えないか、ファイルでも守られるか、通知が届くか。

## 聞かれたときの答え方

1. 先に結論：「レポートだけでは、ほぼ確かめられない」。
2. 理由を、対応表の2列（始点がレポートだけ、始点がデータ）で見せる。
3. Learn の URL と確認日を付ける。プレビューの項目は、開催前に再確認する。

## コピーの権限（EXTRACT）と、AI と画面共有（Learn の記載。確認日 2026-11-09）

社内の検証結果を、本編の1枚にしたときに、ノートの「質問されたら」へ書いた根拠。

| 項目 | Learn の記載 |
|---|---|
| EXTRACT（コピー） | コピー（画面キャプチャを含む）を、同じ項目か別の項目へ行う権限 |
| AI（Microsoft 365 Copilot など） | EXTRACT があると、LLM が内容を取得して要約できる。VIEW だけだと、リンクで参照するだけで、要約はしない |
| Teams など、画面共有のアプリ | 発表者に EXTRACT が無いと、暗号化した資料は、見ている人には黒く表示される |
| 暗号化した人（Rights Management issuer） | その項目に対して、常に Full Control を持つ。試すときは、別のアカウントを使う |

- 確認できたのは、Windows 版 PowerPoint の画面撮影まで。コピーの操作、ほかの撮影ツール、権限のない人が開けないこと、DLP の通知は、未確認として扱う。
- 元の資料の中で、結論が食い違うことがある（「画面撮影のみ確認」と「画面撮影、コピー共に不可」）。慎重な方に合わせる。
- 検証は、セマンティックモデルから始めた。本編の PoC の始点（レイクハウスなど）と違うので、「未確認のこと」に書く。

参照：
- https://learn.microsoft.com/en-us/azure/information-protection/configure-usage-rights
- https://learn.microsoft.com/en-us/fabric/governance/information-protection
- https://learn.microsoft.com/en-us/fabric/governance/protection-policies-overview
- https://learn.microsoft.com/en-us/purview/dlp-powerbi-get-started
