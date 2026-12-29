# excel-document2markdown

Excel方眼紙で作成された日本のシステム設計書類を、生成AIが仕様を欠落なく読解できる Markdown へ変換するための 4 段階疎結合 Python パイプラインです。

## パイプライン概要

1. **Stage 1（走査・棚卸し・シート仕分け）**: 対象フォルダ内のブック・シート構成や保有オブジェクト（結合セル・図形・画像・コメント・非表示等）を棚卸しし、処理対象を仕分けします。
2. **Stage 2（ローカル完結の前処理）**: 空白行/列および方眼パディングの圧縮、`rowspan`/`colspan` 再計算、取り消し線（部分リッチテキスト含む）除外、DrawingML XML からのオートシェイプ内テキスト抽出を行い、中間 HTML と検品用正本データを出力します。
3. **Stage 3（LLMによるMarkdown再構成）**: `export_only`（中間出力停止）、`bedrock_claude`（AWS Bedrock 経由の Claude）、`openai_compatible`（ローカル LLM 等の OpenAI 互換 API）を切り替え、1 シート = 1 Markdown + ブック目次 `INDEX.md` を生成します。
4. **Stage 4（変換前後の欠落・省略検品）**: 英数識別子/数値の厳密照合・日本語キーワード網羅率・LLM 省略表現検知の 3 層チェックを行い、元セル/図形への逆引きが可能な検品レポートを出力します。

詳細な設計とデータ契約は [`docs/architecture.md`](docs/architecture.md)、開発・機密保護ルールは [`AGENTS.md`](AGENTS.md) を参照してください。

## 機密データの取り扱いについて

- 実設計書（`*.xlsx`, `*.xlsm`, `*.xls` 等）、中間 HTML、生成 Markdown、実行ログ、`.env` はすべて `.gitignore` により除外されています。
- 開発および自動テストでは実ファイルを使用せず、ダミー Excel 生成スクリプト（`scripts/generate_dummy_excel.py`、Phase 1 で実装予定）による合成データのみを使用します。
