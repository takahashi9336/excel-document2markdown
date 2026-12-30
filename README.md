# excel-document2markdown

Excel方眼紙で作成された日本のシステム設計書類を、生成AIが仕様を欠落なく読解できる Markdown へ変換するための 4 段階疎結合 Python パイプラインです。

## パイプライン概要

1. **Stage 1（走査・棚卸し・シート仕分け）**: 対象フォルダ（または単一ファイル）内のブック・シート構成、保有オブジェクト（結合セル・図形・画像・コメント・非表示等）、および書式・色プロファイルを棚卸しし、処理対象を仕分けします。
2. **Stage 2（ローカル完結の前処理）**: 空白行/列および方眼パディングの圧縮、`rowspan`/`colspan` 再計算、取り消し線（セル全体・部分リッチテキスト・図形内）除外、軽量セマンティック書式正規化、DrawingML XML からのオートシェイプ内テキスト抽出を行い、中間 HTML と検品用正本データ（`source.json`）を出力します。
3. **Stage 3（LLMによるMarkdown再構成）**: `export_only`（中間出力停止・既定）、`bedrock_claude`（AWS Bedrock 経由の Claude）、`openai_compatible`（ローカル LLM 等の OpenAI 互換 API）を切り替え、1 シート = 1 Markdown + ブック目次 `INDEX.md` を生成します。
4. **Stage 4（変換前後の欠落・省略検品）**: 英数識別子/数値の厳密照合・日本語キーワード網羅率（`sudachipy` / regex フォールバック）・LLM 省略表現検知の 3 層チェックを行い、元セル/図形への逆引きが可能な検品レポート（`audit_report.md` / `audit_report.json`）を出力します。

詳細な設計とデータ契約は [`docs/architecture.md`](docs/architecture.md)、開発・機密保護ルールは [`AGENTS.md`](AGENTS.md) を参照してください。

---

## ローカル検証クイックスタート（Stage 1〜4）

Python 3.11+ が必要です。Stage 1 / Stage 2 / Stage 4 および Stage 3 の `export_only` モードは完全ローカル・オフラインで動作します。

### 1. セットアップ

**`uv` を使う場合（推奨）:**

```bash
uv venv .venv
uv pip install --python .venv/bin/python -e ".[dev]"
# AWS Bedrock を使う場合: -e ".[bedrock,dev]"
# ローカルLLM (OpenAI互換) を使う場合: -e ".[openai,dev]"
# ローカル Web UI を使う場合: -e ".[ui,dev]" （Bedrock 併用なら ".[bedrock,ui,dev]"）
# 日本語形態素解析 (sudachipy) も入れる場合: -e ".[ja,dev]" （全部入りは ".[all,dev]"）
```

**標準 `venv` + `pip` を使う場合（Windows PowerShell 例）:**

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -e ".[dev]"
```

### 2. ダミーデータでの動作確認（案件フォルダ方式）

`workspace/input/<案件名>/` 配下に設計書を置くことで、過去の実施済みファイルを削除せずに複数案件・複数回の検証結果を `workspace/output/<案件名>/<YYYYMMDD_HHMMSS>/` へ分離保存できます。

```bash
# 1. 方眼紙意地悪パターンのダミー Excel 一式を workspace/input/dummy 配下に生成
python scripts/generate_dummy_excel.py --output workspace/input/dummy

# 2. Stage 1: workspace/input/dummy を走査 -> workspace/output/dummy/<YYYYMMDD_HHMMSS>/ へ出力
excel-doc2md stage1 --project dummy

# 3. Stage 2: dummy の最新ランを自動解決して続きから前処理実行
excel-doc2md stage2 --project dummy

# 4. Stage 3: 既定は安全な export_only（展開済みプロンプト出力で停止）
excel-doc2md stage3 --project dummy

#    AWS Bedrock Claude で実行する場合（.env / AWS_PROFILE / AWS_BEARER_TOKEN_BEDROCK 設定済みの環境）:
#    excel-doc2md stage3 --project dummy --mode bedrock_claude
#
#    ローカルLLM (OpenAI互換) で実行する場合（.env で LOCAL_LLM_BASE_URL / LOCAL_LLM_MODEL 設定）:
#    excel-doc2md stage3 --project dummy --mode openai_compatible

# 5. Stage 4: Stage 2 正本と Stage 3 Markdown を 3層ハイブリッド検品
excel-doc2md stage4 --project dummy

#    ※ Stage 1〜4 を 1 コマンドで一気通貫実行したい場合:
#    excel-doc2md run --project dummy --mode bedrock_claude

# 6. 実行履歴（run_manifest.json）の一覧確認
excel-doc2md runs
```

### 3. 実設計書でのローカル検証

1. 実設計書（`.xlsx` / `.xlsm`）を任意の案件フォルダ（例：`workspace/input/order_system/`）に配置します（`workspace/input/*`・`workspace/output/*`・`config/*.local.yaml` はすべて `.gitignore` で保護されています）。
2. Stage 1 を実行します：
   ```bash
   excel-doc2md stage1 --project order_system
   ```
   - 単一ファイルだけ試したい場合は直接ファイル指定も可能です（`workspace/output/<ファイル名>/<YYYYMMDD_HHMMSS>/` に出力されます）：
     ```bash
     excel-doc2md stage1 --input "D:\specs\画面設計書.xlsx"
     ```
   - 実行時点の入力ファイルをラン内に隔離コピーしたい場合（将来の UI モード相当）は `--snapshot-input` を付与します。
   - **`.xls` / `.xlsb` / `.ods` を含んでいる場合**は `--convert-legacy` を付けると、元ファイルには触れず `stage1/converted/` へローカル自動変換（LibreOffice または Windows の Microsoft Excel COM を自動検出、`--converter excel_com` / `libreoffice` で明示指定も可能）してそのまま Stage 1〜4 を通せます：
     ```bash
     excel-doc2md stage1 --project order_system --convert-legacy
     # 常時有効にする場合は config/project.local.yaml に stage1.legacy_conversion.enabled: true を記述
     ```
3. 出力された `workspace/output/order_system/<run_id>/stage1/inventory_summary.md` で以下を確認します：
   - `.xls` / `.xlsb` の非対応警告の有無
   - シート分類（`text_table` / `hybrid` / `diagram_heavy` / `exclude` / `empty`）
   - ブック別の書式・色プロファイル（赤字・黄ハイライト・グレーアウト等の使われ方）
4. 除外ルールや色ラベルを調整したい場合は、`config/project.local.yaml`（`.gitignore` 対象）を作成して `--config config/project.local.yaml` で渡すか、`stage1/inventory.json` の `selected` を直接編集します。
5. Stage 2 を実行します（最新ランを自動解決します。過去ランを指定したい場合は `--run-id <run_id>`、特定ブック/シートだけ再実行したい場合は `--book` / `--sheet` を組み合わせて指定できます）：
   ```bash
   excel-doc2md stage2 --project order_system
   ```
6. `workspace/output/order_system/<run_id>/stage2/<相対パス>/sheets/` 配下の `*.html`（ブラウザで開いて表構造・結合・書式・埋め込み画像位置を確認可能）および `*.source.json`（取り消し線除外ログ・未キャッシュ数式警告）を確認します。
7. Stage 3 を実行します（まずは既定の `export_only` で展開済みプロンプトを確認し、問題なければ `--mode bedrock_claude` または `--mode openai_compatible` へ切り替えられます）：
   ```bash
   excel-doc2md stage3 --project order_system --mode bedrock_claude
   ```
   - 特定ブックの特定シートだけ試す場合: `--book <ブック名の一部> --sheet <シート名の一部>`
   - 再生成前に既存出力を掃除する場合: `--clean`
8. Stage 4 を実行し、`stage4/audit_report.md` で欠落識別子・キーワード（元セル座標/図形ID 逆引き付き）や省略表現の有無を検品します：
   ```bash
   excel-doc2md stage4 --project order_system
   ```
   - `FAIL` が 1 件でもあれば終了コード 1 で落としたい場合（CI・自動化向け）は `--strict` を付与します。

### 4. ローカル Web UI ワークベンチで操作する

ブラウザ上で「Excel アップロード → Stage 1 シート仕分け（`右を除外 →` 含む）→ Stage 2 HTML プレビュー＆コメント切替 → Stage 3 実行・Markdown 編集＆画像挿入パレット・ZIP 出力 → Stage 4 検品＆逆引きジャンプ」を一貫して操作できます（完全オフライン・`127.0.0.1` のみバインド）。

```bash
# [ui] 追加パッケージを導入（Bedrock 併用時は ".[bedrock,ui]"）
uv pip install --python .venv/bin/python -e ".[ui]"

# ローカル Web UI を起動（既定: http://127.0.0.1:8765 を自動で開きます）
excel-doc2md ui
```

### 5. 自動テストの実行

```bash
pytest -v
```

---

## 機密データの取り扱いについて

- 実設計書（`*.xlsx`, `*.xlsm`, `*.xls` 等）、中間 HTML、生成 Markdown、実行ログ、`.env`、`config/*.local.yaml` はすべて `.gitignore` により除外されています。
- 開発および自動テストでは実ファイルを使用せず、[`scripts/generate_dummy_excel.py`](scripts/generate_dummy_excel.py) が動的生成する合成データのみを使用します。
