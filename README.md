# Document QA

提供元 **ORITAS**  ·  [利用規約](TERMS.md)  ·  [プライバシーポリシー](PRIVACY.md)  ·  [サポート](https://github.com/tacreate/document-qa/issues)

お問い合わせは公開されます。実際の資料や個人情報、機密情報は投稿しないでください。

報告書、予算表、会議スライド、配布PDFの提出前レビューを支援します。Pythonで書式の差を抽出し、共通スキルが要件と実際のページ画像を照合します。日本語・英語など任意の文字列を指定できます。初期版です。最終承認は担当者が行ってください。

## v0.2.0 自動チェック

毎回「検査して」と指定せずに、作成・更新した資料を提出前に点検します。ローカルの [Codex](https://developers.openai.com/codex/hooks) と [Claude Code](https://code.claude.com/docs/en/hooks) では下記の初回設定で実行フックを登録できます。ChatGPT向けZIPは共通の作業手順とスクリプトを含みます。ホスト側がスキルを選択し、コードや画像を扱える場合に動作します。ZIPだけで常時起動は保証されません。

### 初回設定（macOS / Linux）

GitHubのソース一式を展開し、下の「まず試す」で仮想環境と依存関係を準備。使う側のコマンドを選び、パスは信頼できる作業フォルダに変更します。設定時のPython環境は残してください。

~~~sh
python install.py codex "/path/to/trusted-project"
python install.py claude "/path/to/trusted-project"
~~~

ユーザー設定の ~/.codex/hooks.json（CODEX_HOME 指定時はその配下）または ~/.claude/settings.json に起動処理を追加し、下記の各スキルディレクトリへコピーします。再実行は同じホストの対象範囲を置換します。任意で --rules /path/to/rules.json を追加できます。新しいセッションで開始し、ホストが承認を要求したら登録内容を確認してください。解除は同じコマンドに --remove を追加します。スキル本体は残るので、自動選択も止める場合はインストールした document-qa フォルダを外してください。

1. UserPromptSubmit で作業場所が指定範囲内なら、作業直下と outputs 直下の対象ファイル名・更新情報を本人用の一時領域に記録します。サブフォルダの再帰検索、常駐監視はしません。
2. Stop で新規・更新分を検査します。別アプリで同時に変更されたファイルも対象になるため、信頼できる資料専用の場所を使ってください。既存原本は上書きしません。
3. Officeの取得可能なフォント名・サイズ・色は指定ルールに沿ってコピーを修正。指定のないサイズは同じ役割で3件以上、過半数から外れるものが1件だけ、差が2pt以内の場合に限定します。直接設定された太字・斜体・下線、header・TITLE・table は推測修正の対象外です。継承や意図的な例外を完全には判別できません。
4. コピーを開き直して再検査し、work/document-qa-*/review/ に候補、画像、report.json を保存します。before / after が前後の検査結果、resolved / new が解消・新規指摘です。変換失敗や未確認項目を合格扱いしません。機密資料の結果は公開しないでください。
5. 終了を一度だけ保留し、AIに全ページの確認、必要な修正、最終版の再検査を依頼します。PDFは直接編集せず作成元から再生成します。内容の妥当性やレイアウトの最終確認にはAIまたは人の判断が必要です。Officeの再保存で高度な機能が失われる場合があるため、候補は原本と比較してください。

単独実行は `python skills/document-qa/scripts/auto.py report.docx review-auto`。修正候補の生成と再検査まで実行します。目視や作成元の編集は行いません。自動起動は対応するローカル環境に限られ、クラウド実行、タイムアウト、無効化されたフック、対象外の保存場所では動かない場合があります。テストは合成資料と模擬イベントによるもので、各AIでの無人納品を保証するものではありません。

## まず試す

Python 3.10以上を推奨。リポジトリのルートで実行します。Officeの画像化には LibreOffice の soffice が PATH 上に必要です。PDFは単独で画像化できます。

~~~sh
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r skills/document-qa/requirements.txt
python skills/document-qa/scripts/qa.py report.docx review-1 --render
~~~

Windowsでは有効化に .venv\Scripts\activate を使用。入力と出力先は置き換えてください。既存フォルダには上書きしません。画像化不要なら --render を省略。原本は変更しません。

review-1/report.json の findings は「場所・役割・項目・実測値・基準値」の順です。例として ["営業!B7","column-B","size",14,11] は営業シートB7が同列の基準より3pt大きいことを示します。unknown は取得不能や基準未確定、observed は取得件数です。required は指定文字列が抽出範囲にあるかを示します。render_error があれば画像化は未完了です。visual_review は常に未確認で始まります。画像を開いた人または対応エージェントが別途所見を記録します。

## 社内ルール

[rules.example.json](rules.example.json) はWord用の例です。--rules rules.example.json を追加します。まず指定なしで observed の役割名を確認してください。各役割で指定した値を優先し、残りは取得値の過半数と比較します。同数なら未確認です。サイズと距離はpt、Excelのindentはインデント段階。Officeの直接指定色は大文字のRGB 6桁。PDFは抽出器の色表現を使用します。

|形式|役割と場所|主な取得項目|
|---|---|---|
|docx|段落スタイル名、P番号、表の行列、section|フォント、サイズ、色、段落揃え、左インデント、セクション余白|
|xlsx|1行目 header、以降 column-A 等、sheet、シート名とセル|フォント、サイズ、色、横揃え、インデント、印刷余白、エラー型セル|
|pptx|TITLE 等のプレースホルダー、textbox、table、スライド番号と図形ID|直接指定フォント、サイズ、色、揃え、左内余白、x/y はルール指定時のみ比較|
|pdf|16pt以上 heading、他 body、ページと左上基準の座標|フォント、サイズ、色。余白・整列は画像で確認|

例えばExcel用には `{"roles":{"column-B":{"size":11}}}` を使用。同じ列名はシートをまたいで比較します。異なる用途の表や意図した強調は目視で区別してください。

## AIから利用する（手動導入の場合）

- [Codex](https://developers.openai.com/codex/skills) は skills/document-qa ディレクトリごとプロジェクトの .agents/skills/ にコピーし、$document-qa で呼び出します。
- [Claude Code](https://code.claude.com/docs/en/skills) は同じものを .claude/skills/ にコピーし、/document-qa で呼び出します。
- ChatGPT向けには、プラグインのアップロード機能がある環境で配布ZIPを使用します。自分で作る場合はルートで `git archive --format=zip --prefix=document-qa/ -o ../document-qa-plugin.zip HEAD plugin.json skills` を実行。GitHubのソースZIPとは内容が異なります。ストア掲載や各アカウントでの実行は保証していません。コード実行・依存関係・画像閲覧が使えない場合は手順によるレビューに限定されます。

依頼例「部長会議向けに、結論・予算・担当者・期限があるか確認。書式と全ページの印刷画像を見て、重大な順に場所と修正案を出して。未確認も明記して」。修正版は同じルールで review-2 に出力し、指摘と全画像を再確認します。

## 制約と安全性

スキャンPDFのOCR、数式の再計算、事実の真偽、完全なスタイル継承、Wordのヘッダーや入れ子表、グループ図形、画像内の文字は機械検査の対象外です。文字列検索は段落・セル・PDFページ等の単位で行い、改行などで漏れることがあります。LibreOfficeとMicrosoft Officeはフォントや改ページが異なる場合があります。重要な納品物は提出先の環境でも確認してください。

信頼できる資料のみ使用してください。CLIに外部送信処理はありませんが、Office変換はセキュリティ隔離機能ではありません。外部参照や不審な添付は隔離環境で扱ってください。機密資料は会社の規定に従い、AIへの共有可否を確認してください。検査結果やPNGも原本同様に管理し、公開リポジトリに置かないでください。

## 開発

LibreOfficeと上記依存に加え `python -m pip install reportlab` を実行し、`python -m unittest discover -s tests -v` で合成資料を検査します。実際の業務資料は不要です。

[MIT License](LICENSE)
