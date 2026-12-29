# excel-document2markdown

Excel方眼紙で作成された日本のシステム設計書類を、生成AIが仕様を欠落なく読解できる Markdown へ変換するための 4 段階疎結合 Python パイプラインです。

## パイプライン概要

1. **Stage 1（走査・棚卸し・シート仕分け）**: 対象フォルダ内のブック・シート構成、保有オブジェクト（結合セル・図形・画像・コメント・非表示等）、および書式・色プロファイルを棚卸しし、処理対象を仕分けします。
2. **Stage 2（ローカル完結の前処理）**: 空白行/列および方眼パディングの圧縮、`rowspan`/`colspan` 再計算、取り消し線（セル全体・部分リッチテキスト・図形内）除外、軽量セマンティック書式正規化、DrawingML XML からのオートシェイプ内テキスト抽出を行い、中間 HTML と検品用正本データ（`source.json`）を出力します。
3. **Stage 3（LLMによるMarkdown再構成）** *(実装予定)*: `export_only`（中間出力停止）、`bedrock_claude`（AWS Bedrock 経由の Claude）、`openai_compatible`（ローカル LLM 等の OpenAI 互換 API）を切り替え、1 シート = 1 Markdown + ブック目次 `INDEX.md` を生成します。
4. **Stage 4（変換前後の欠落・省略検品）** *(実装予定)*: 英数識別子/数値の厳密照合・日本語キーワード網羅率・LLM 省略表現検知の 3 層チェックを行い、元セル/図形への逆引きが可能な検品レポートを出力します。

詳細な設計とデータ契約は [`docs/architecture.md`](docs/architecture.md)、開発・機密保護ルールは [`AGENTS.md`](AGENTS.md) を参照してください。

---

## ローカル検証クイックスタート（Stage 1 & Stage 2）

Python 3.11+ が必要です。Stage 1 / Stage 2 は完全ローカル・オフラインで動作します。

### 1. セットアップ

**`uv` を使う場合（推奨）:**

```bash
uv venv .venv
uv pip install --python .venv/bin/python -e ".[dev]"
```

**標準 `venv` + `pip` を使う場合（Windows PowerShell 例）:**

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -e ".[dev]"
```

### 2. ダミーデータでの動作確認

```bash
# 1. 方眼紙意地悪パターンのダミー Excel 一式を生成（workspace/input 配下・.gitignore 対象）
python scripts/generate_dummy_excel.py --output workspace/input

# 2. Stage 1: 走査・棚卸し・シート仕分け
excel-doc2md stage1 --input workspace/input --output workspace/output/local_test

# 3. Stage 2: 前処理・圧縮・中間 HTML & source.json 出力
excel-doc2md stage2 --output workspace/output/local_test
```

### 3. 実設計書でのローカル検証

1. 実設計書（`.xlsx` / `.xlsm`）を `workspace/input/` に配置します（`workspace/input/*` は `.gitignore` で保護されています）。
2. `excel-doc2md stage1 --input workspace/input --output workspace/output/my_run` を実行し、`workspace/output/my_run/stage1/inventory_summary.md` で以下を確認します：
   - `.xls` / `.xlsb` の非対応警告の有無
   - シート分類（`text_table` / `hybrid` / `diagram_heavy` / `exclude` / `empty`）
   - ブック別の書式・色プロファイル（赤字・黄ハイライト・グレーアウト等の使われ方）
3. 除外ルールや色ラベルを調整したい場合は、`config/project.local.yaml`（`.gitignore` 対象）を作成して `--config config/project.local.yaml` で渡すか、`stage1/inventory.json` の `selected` を直接編集します。
4. `excel-doc2md stage2 --output workspace/output/my_run` を実行し、`workspace/output/my_run/stage2/<book>/sheets/*.html`（ブラウザで開いて表構造・結合・書式を確認可能）および `*.source.json`（取り消し線除外ログ・未キャッシュ数式警告）を確認します。

### 4. 自動テストの実行

```bash
pytest -v
```

---

## 機密データの取り扱いについて

- 実設計書（`*.xlsx`, `*.xlsm`, `*.xls` 等）、中間 HTML、生成 Markdown、実行ログ、`.env`、`config/*.local.yaml` はすべて `.gitignore` により除外されています。
- 開発および自動テストでは実ファイルを使用せず、[`scripts/generate_dummy_excel.py`](scripts/generate_dummy_excel.py) が動的生成する合成データのみを使用します。
