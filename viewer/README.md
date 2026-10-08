# Office Scripts × PAD 調査結果ビューアー（OsPadViewer）

親フォルダー `officescripts-pad-leasing` の調査結果（**効率化例集 index.html・構築手順書 build-guide.html・Office Scripts 13本・PAD 貼り付け用テキスト 7本・検証ログ**）を、
そのまま読み込んで確認する Windows フォームアプリケーションです。データベースは使いません。

> 成果物 HTML/ts/txt/json を起動時に直接読むため、**元の成果物を書き換えたら［再読み込み］（F5）で最新になります**。

## 1. 動かし方

```cmd
起動.cmd
```

初回は自動でビルド（`publish\OsPadViewer.App.exe` を作成）してから起動します。2 回目以降はそのまま起動します。
デスクトップの **「Office Scripts×PAD 調査結果ビューアー」ショートカット**からも起動できます（作り直す場合は `powershell -ExecutionPolicy Bypass -File tools\create-shortcut.ps1`）。

- 成果物フォルダーは実行ファイルの場所から自動で探します。別の場所にある場合は［ファイル］→［フォルダーを開く］。
- アイコン（波括弧の書類＋歯車）は `build\make-icon.ps1` で生成し、`src\OsPadViewer.App\app.ico` として EXE に埋め込んでいます。
- 開発時は `dotnet run --project src\OsPadViewer.App` でも起動できます。`OsPadViewer.App.exe --shots <出力先>` で全タブを PNG に描画して終了します（`build\screenshots` に実機画像あり）。

## 2. 画面構成

| タブ | 内容 |
| --- | --- |
| ① ホーム | 件数カード（効率化例 20・連携方式 13・スクリプト 13・フロー 7・PAD 実機定義 833）、要旨 3 つの結論、検証の状況、同梱ファイル一覧（ダブルクリックで開く） |
| ② 効率化例 | 20 件の一覧を 評価（◎○△×）／実行形態／成果物あり／キーワード で絞り込み。行を選ぶと下に詳細と **第6章の詳細カード**、関連スクリプト／フローへ飛ぶボタン |
| ③ 連携方式 | A1〜E2 の 13 経路と実行可否。行を選ぶと根拠と出典 URL（クリックで開く） |
| ④ 効率化例集(全文) | index.html の全章を、見出し・注記・手順・表・矢印手順・カードを描き分けて表示。章のテキストコピー、ブラウザーで開く |
| ⑤ Office Scripts | 13 本の一覧。パラメータ、型検査結果、モック実行結果、先頭コメントの説明、ソース全文。**コードをコピー**（Excel「自動化」タブ貼り付け用） |
| ⑥ PADフロー・定義 | 7 本の一覧と PAD 本体パーサ／実機定義突合の結果、使用アクション、本文（**コピーして PAD デザイナーへ貼り付け**）。もう 1 つのタブは PAD 実機から抽出した **833 件のアクション定義**をモジュール／キーワードで検索 |
| ⑦ 構築手順書 | 章と節のツリー＋本文。節を選ぶと該当見出しへスクロール |
| ⑧ 横断検索 | 例・経路・カード・スクリプト・フロー・両 HTML・PAD 定義を串刺し検索（空白区切りは AND）。ダブルクリックで該当タブへ移動 |

［表示］メニューで文字サイズ変更（Ctrl +／Ctrl -／Ctrl 0）、HTML をブラウザーで開く、フォルダーをエクスプローラーで開く。
最後に開いたフォルダーと文字サイズは `%LOCALAPPDATA%\OsPadViewer\settings.json` に保存されます。

## 3. 構成

```
viewer/
  OsPadViewer.slnx
  src/OsPadViewer.Core   HTML のブロック解析(BlockParser)・例/経路/カードの抽出(ReportParser)・成果物と検証ログの読込(ArtifactLoader)・横断検索
  src/OsPadViewer.App    WinForms(.NET 10, 外部パッケージなし)
  tests/OsPadViewer.Tests  xUnit 18 件(HTML 断片の単体テスト + 実データの件数/内容)
  tools/create-shortcut.ps1, build/make-icon.ps1, build/screenshots/
```

テスト: `dotnet test tests\OsPadViewer.Tests`（実データテストは親フォルダーの成果物を読みます）。
