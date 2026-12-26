# TabStopBerth v1.0

[配布ZIPをダウンロード](./TabStopBerth-v1.0.zip)。GitHubの「Code → Download ZIP」ではなく、この配布ZIPを使ってください。


English（配布ZIP内: README.en.md） · 検証詳細（配布ZIP内: docs/VALIDATION.md） · [MIT](LICENSE)

DOCX の段落スタイルを整理したとき、タブで整えた項目・数値・点リーダーの列がずれる問題を、**現在の有効なタブ定義を維持したまま**予防するローカル CLI です。元の段落スタイルと変更先の既存スタイルを明示し、現在のスタイル継承を解決して、変更先に必要な最小の段落直指定を作ります。スタイル自体は編集しません。

Writer実描画による元・素朴な変更・修復（配布ZIP内: examples/overview.png）

## 使い方（オフライン）

Python 3.12.16 と lxml 6.1.1 を検証済み。必要なソフトウェアは自分の端末で既に利用可能なものを使います。API、アカウント、通信、課金は不要です。既存ファイルは上書きしません。

```sh
# 検査・候補の証跡のみ。1始まりの本文直下段落番号を明示。
python3 -B tab_stop.py examples/basic-source.docx --source A --destination B --paragraph 1 --paragraph 2

# 実Writer描画・再保存ゲート（推奨）。Aの明示指定段落をすべて選択。
python3 -B tab_stop.py examples/basic-source.docx --source A --destination B --all --verify-writer --out migrated.docx

# 数学・構造のみの候補（Writer未検証と明示的に選ぶ）
python3 -B tab_stop.py examples/basic-source.docx --source A --destination B --all --model-only --out model.docx
```

`--verify-writer` には既存の LibreOffice Writer、Poppler（pdftoppm）、PyMuPDF、Pillow、python-docx が必要です。別の一時プロファイルを使い、元と候補を実際にPDF出力・DOCX再保存します。元DOCXを上書きしません。生成されるのは Writer の再保存版ではなく、検証した元パッケージの局所修正版です。依存不足・非同値・不明は終了コード2、出力なし。モデルのみの出力は [PASS_MODEL]、実Writerゲート成功時は証跡の native.status が [PASS_NATIVE]。失敗時 [HOLD] または [HOLD_NATIVE]。出力先は新規名のみ。段落番号は本文直下の段落すべて（選択外も含む）の順番。

## 何を証明するか

- WordprocessingML の tabs はスタイル階層で加算されるので、各位置で最後の宣言が効く。同位置の clear は継承したカスタム停止の取り消し。ドキュメント既定・basedOn の根から葉・段落直指定の順に、位置（twip）ごとの有効なマップを解決する。
- 旧有効マップ O と変更先の継承マップ D を比較する。D と O が異なる位置のみ、O に値があればその種類・リーダー、なければ clear。等しい位置は何もしない。1つの宣言は1つの位置にだけ作用するため、差の個数がこの形式における最小宣言数である（全称的な文書描画エンジンの最適化ではない）。
- defaultTabStop、自動停止を決めるページ幅・余白、本文、タブ文字とその他のラン、非タブ直指定、タブ以外のスタイル階層の宣言列は不変。タブを除いたスタイル宣言の**構造的等値**を要求する。等値を証明できない類似スタイルを推測で扱わない。
- `word/document.xml` の選択した pPr の範囲だけ XML を置換。選択範囲外はバイト完全一致。他のすべての ZIP メンバーは展開バイト完全一致。ZIPコンテナの圧縮表現の一致は主張しない。
- 将来のスタイル変更への反応や、Enter で次に適用されるスタイル、スタイル名・所属は同一とは限らない。現在のカスタムタブ状態を保存し、指定したスタイル切替を実現する道具。

## 対応と保留

対応は受動的な Transitional DOCX の単一本文・最終1節・一段組・左揃えの簡素な段落。既存の一意な非既定 paragraph style ID を指定。明示的既定 paragraph style と一意の basedOn 根（欠落/循環/異種スタイルなし）、明示的正の自動タブ間隔、正の本文幅を要求。本文直下に段落のみ。位置は正整数twip、本文幅内、1レベル128件まで一意の昇順。left/right/center/decimal/bar、none/dot/hyphen/underscore/middleDot/heavy リーダーをモデル対象（bar/clear はリーダーなし）。clear は直前までに実在したカスタム停止を消す場合に限る。非タブ書式は許可した単純な文字・段落プロパティに限定し、根→葉の宣言列が完全一致しなければ保留。

表、複数節、ヘッダー/フッター、箇条書き・番号、RTL、段落インデント（暗黙のぶら下げ停止）、ptab、改訂、フィールド、オブジェクト、外部関係、テンプレート、保護、署名、マクロ、未知パーツ/構造/プロパティ、宣言重複、未解決 clear 等は保留。Word の一般的な複雑文書は範囲外。全ての DOCX の対応・Windows Word 実測・編集後の将来の外観・不正ファイルの安全な閲覧を保証しない。信頼できるローカルの文書だけを使用すること。

## 実証結果

- 独立した全列挙：4,096 基底→目標マップ、8,000 操作列の探索で最小宣言数・到達状態一致。
- 合成DOCX 900件のうち818成功、意図した82非タブ差分保留。3,741段落、1,192選択、2,549非選択、23,240 有効停止、8,029 最小宣言（1,962 clear）、4,908 他メンバー 2,940,155 byte と選択pPr外 1,153,333 byte 保存。python-docx 182 ファイルの独立本文/スタイル参照確認。追加31構造/指定保留、XML接頭辞・空pPr例。
- Writer実9件、27 PDF（元・候補・素朴な切替）、18 DOCX再保存。9件すべて元と候補のPDF描画一致、8件で素朴な切替の描画変化が実在。**再保存まで完全一致の6件のみPASS**（11段落、49最小宣言、66抽出単語、MuPDF 14,541,120画素とPoppler 5,170,176画素を比較）。残る3件は見た目が一致しても保留：階層内で全clearの例の未選択段落で停止が落ちる、bar が left に変換される、docDefaults停止が失われ元と候補の再保存で停止集合も異なる。両腕共通の情報欠落を成功に含めていない。
- 実ゲートは全段落の文章とカスタム停止（位置・種類・リーダー）、自動間隔、各腕のスタイル名を元の意図と絶対比較（許容差ゼロ）。実PDFはテキスト/位置・描画命令・2解像度MuPDF RGB・別エンジンPoppler RGBの完全一致を要求。Word自体では未検証。
- CLI成功、既存出力の上書き拒否、native保留・署名パーツ保留時の出力なしを実行確認。合成の書類のみ。実ファイルを外部に送信しない。

`examples/index.json`, `examples/oracle.json`, `examples/native-proof.json` に各結果。保留の native 3例は元と素朴変更のみ同梱し、候補を配布しません（証跡には試験候補の結果あり）。構造保留の合成例は検査器向けで、実アプリに開かせません。

## 既存手段との違い・根拠

Wordのタブ設定・ApplyStyle機能は、既存スタイルと直接書式を操作できるが、変更前の継承マップと変更先の継承マップを照合して最小の補償停止を生成・各ZIPパーツと再保存の情報保全まで機械検証するワークフローとは対象が異なる。python-docx の ParagraphFormat.tab_stops は直接設定を読み書きできるが、本ツールは親階層を明示的に解決し、継承停止の削除も計画する。既存の TabStopReceipt は GNU expand/unexpand のバイト処理でありDOCXは扱わない。世界に同じ方式がないという主張はしない。

一次資料：
- [Microsoft Learn: Tabs](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tabs)（階層で加算）
- [TabStop](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tabstop) / [TabStopValues](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tabstopvalues) / [TabStopLeaderCharValues](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tabstopleadercharvalues)
- [BasedOn](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.basedon) / [DefaultTabStop](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.defaulttabstop) / [NoTabHangIndent](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.notabhangindent) / [PositionalTab](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.positionaltab)
- [Apply a style](https://learn.microsoft.com/en-us/office/open-xml/word/how-to-apply-a-style-to-a-paragraph-in-a-word-processing-document) / [Word TabStops.ClearAll](https://learn.microsoft.com/en-us/office/vba/api/word.tabstops.clearall)
- [python-docx paragraph formatting manual](https://python-docx.readthedocs.io/en/latest/user/text.html#tab-stops) / [LibreOffice headless parameters](https://help.libreoffice.org/latest/en-US/text/shared/guide/start_parameters.html)

`sh tests/verify_release.sh fresh-proof` は独立モデル、実Writer、CLI、証跡図を再現し、全同梱合成例のバイト一致を確認。配布版作成時と同じ実行環境・版を前提とし、他バージョンの同値性は別途検証が必要です。
