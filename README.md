# Office Scripts × Power Automate for desktop 連携(リース会社 管理部門向け想定)

作成日: 2026-09-09

| ファイル | 内容 |
|---|---|
| `index.html` | 効率化例集 — 連携方式の全列挙と実行可否(A1〜E2)、業務例20件、検証済み12例の詳細、できないこと、費用境界、検証方法と訂正履歴、未確認事項 |
| `build-guide.html` | 構築手順書 — 環境準備、Office Scripts 登録、PAD フロー登録、クラウドフロー配線、実基幹置換・無人化、統制、受入テスト、トラブルシューティング |
| `scripts/` | Office Scripts 13本(TypeScript) |
| `pad/` | PAD 貼り付け用テキスト 7本 |
| `samples/` | ダミー台帳 xlsx、全銀 種別91 結果ファイル、模擬基幹画面 |
| `verification/` | 型検査・モック実行・PAD パーサ/定義突合の結果、PAD 実機から抽出した定義(833件)、公式型定義 |
| `tools/` | 再検証ツール(Python / Node.js / .NET) |

## 検証状況(要点)

- Office Scripts 13本: 公式型定義(OfficeDev/office-scripts-docs-reference)で `tsc --strict` 合格、サンプル台帳でのモック実行 13/13 合格
- PAD フロー 7本: この PC の PAD(ストア版 11.2608.115)の文法パーサで合格、実機アクション定義との突合 73/73 一致
- 未実施: テナント上での実行(Excel「自動化」タブ / Power Automate / PAD デザイナー)。`build-guide.html` 第8章の受入テストで確認する

## 再検証の手順

```
python tools/make_samples.py                      # サンプル生成
python tools/export_fixture.py samples/リース契約台帳_sample.xlsx verification/fixture.json
# tsc で scripts/*.ts を verification/excelscript.d.ts と一緒に型検査し、JS を out/ に出力
node tools/mock_runner.js <out_dir> verification/fixture.json samples
# RobinCheck は PAD インストール先の DLL を参照してビルドする(tools/RobinCheck.csproj の HintPath を変更)
python tools/validate_robin.py pad <RobinCheck.exe> verification/robin_catalog.txt verification/robin_meta.txt verification/robin_ids.txt
```
