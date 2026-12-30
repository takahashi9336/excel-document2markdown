# excel-document2markdown アーキテクチャ設計書

## 1. 目的と設計原則

本プロジェクトは、日本のシステム開発現場で多く使われる「Excel方眼紙設計書」を、生成AI（RAG・設計レビュー・コード生成等）が構造と仕様を欠落なく理解できる **AI可読なMarkdown** へ変換するPythonパイプラインを構築することを目的とする。

### 基本方針
1. **4段階の疎結合パイプライン**
   - Stage 1〜4 をファイルベースの中間成果物および JSON マニフェスト（データ契約）で分離する。
   - 各 Stage の単独実行・途中再開・Stage 2 止め（中間出力のみ）を可能とする。
2. **ローカル完結・決定論的な前処理（Stage 1 / Stage 2）**
   - LLM 呼び出しを行う前に、方眼紙特有の冗長グリッド・結合セル・取り消し線・オートシェイプをすべてローカルかつ決定論的に処理し、トークン削減と構造保持を両立する。
3. **LLMプロバイダ非依存（Stage 3）**
   - クラウドAPI（想定主軸：**AWS Bedrock 経由の Claude**）、ローカルLLM（ランタイム非依存の **OpenAI 互換API**）、および **中間出力停止モード（`export_only`）** を設定で切り替え可能にする。
4. **高精度な欠落・省略検知（Stage 4）**
   - LLM による暗黙の要約・省略・ID欠落を検知するため、識別子厳密照合・日本語キーワード網羅率・省略表現検知の多層チェックを行い、元セル/図形への逆引きが可能な検品レポートを出力する。
5. **機密保護と実ファイルゼロ検証**
   - 実設計書・中間成果物・生成Markdownを誤ってコミットしない多層 `.gitignore` を維持し、開発・CI・検証はすべて合成ダミーExcel生成スクリプトで完結させる。
6. **クロスプラットフォーム対応**
   - 実務の Windows 環境および Linux / macOS / WSL のいずれでも動作するよう、`pathlib`・UTF-8 明示・ファイル名サニタイズを徹底する。

---

## 2. パイプライン全体像

```mermaid
flowchart TD
    IN["入力ディレクトリ (.xlsx / .xlsm / その他)"] --> S1

    subgraph S1["Stage 1: 走査・棚卸し・シート仕分け (Local)"]
        S1A["ファイル走査・非対応形式検知 (.xls/.xlsb警告)"]
        S1B["シート内オブジェクト集計 (結合セル/図形/画像/コメント/非表示)"]
        S1C["シート分類 (exclude / text_table / hybrid / diagram_heavy / empty)"]
        S1A --> S1B --> S1C
    end

    S1 --> INV["stage1/inventory.json & inventory_summary.md"]
    INV -->|"手動確認 / オーバーライド可能"| S2

    subgraph S2["Stage 2: ローカル前処理・構造抽出 (Local / Deterministic)"]
        S2A["数式表示値取得 & リッチテキスト部分取り消し線除外"]
        S2B["空白行・列 / 方眼パディング圧縮 & rowspan/colspan再計算"]
        S2C["DrawingML XML直接パース (オートシェイプ/グループ図形/コネクタ)"]
        S2D["セマンティックHTML生成 & 検品正本 source.json 生成"]
        S2A --> S2B --> S2D
        S2C --> S2D
    end

    S2 --> HTML["stage2/<book>/sheets/01_<sheet>.html & .source.json"]
    HTML --> S3

    subgraph S3["Stage 3: LLMによるMarkdown再構成"]
        S3M{"実行モード"}
        S3E["export_only: 展開済みプロンプト出力で停止"]
        S3B["bedrock_claude: AWS Bedrock Claude API"]
        S3L["openai_compatible: ローカルLLM / 互換API"]
        S3V["将来拡張: 画像化 + VLM解析 (diagram_heavy)"]
        S3M --> S3E
        S3M --> S3B
        S3M --> S3L
        S3M -.-> S3V
    end

    S3B --> MD["stage3/<book>/01_<sheet>.md & INDEX.md"]
    S3L --> MD
    S3E --> PD["stage3/prompts_dump/<book>/01_<sheet>.prompt.md"]

    HTML -->|"source.json (正本)"| S4
    MD --> S4

    subgraph S4["Stage 4: 変換前後検品・欠落検知 (Local)"]
        S4A["Layer 1: 英数識別子・コード・数値の厳密照合"]
        S4B["Layer 2: 日本語キーワード網羅率 (NFKC + 形態素解析)"]
        S4C["Layer 3: LLM省略表現・ボリューム乖離検知"]
        S4A --> S4R["audit_report.json & audit_report.md (PASS/WARN/FAIL)"]
        S4B --> S4R
        S4C --> S4R
    end
```

---

## 3. 出力ディレクトリ構造と命名規約

### 3.1 出力粒度
- **1シート = 1 Markdown ファイル** を基本出力とする。
- 各ブック配下に全シートの構成・処理ステータス・欠落検品サマリを一覧化した **`INDEX.md`** を生成する。

### 3.2 入出力ディレクトリレイアウト（案件・実行単位の2階層管理）

CLI 運用（複数案件の並行検証）と将来の Web/デスクトップ UI 化（ジョブ単位の隔離・進捗管理・削除）を両立するため、入力は任意の案件フォルダ単位、出力は **`<project>/<run_id>/` の2階層** とする。

```text
workspace/
├── input/
│   ├── <project_a>/                      # 任意の案件・設計書セットフォルダ（実施済み削除不要）
│   │   ├── 画面/order_spec.xlsx
│   │   └── DB/table_def.xlsx
│   └── <project_b>/
│       └── batch_spec.xlsx
└── output/
    └── <project_a>/                      # 案件名でグルーピング（フラット乱立を防止）
        ├── latest_run.json               # 直近 run_id ポインタ（Stage 2以降の自動解決用）
        └── <YYYYMMDD_HHMMSS>/            # 不変の実行ラン（同秒衝突時は _01 等を自動付与）
            ├── run_manifest.json         # CLI/UI共通のジョブ台帳（入力元・各Stage状態・設定）
            ├── input_snapshot/           # (--snapshot-input / UIモード時のみ) 投入ファイルの隔離コピー
            ├── stage1/
            │   ├── inventory.json        # 全ブック・全シートの棚卸し＋仕分け結果（SHA-256含む）
            │   └── inventory_summary.md  # 人間向け棚卸しレポート（対象外拡張子警告含む）
            ├── stage2/
            │   └── <book_slug>/          # 入力相対パスをミラー（例: 画面/order_spec。001_連番なし）
            │       ├── book_meta.json    # ブック単位の前処理メタデータ
            │       └── sheets/
            │           ├── assets/       # 切り出した埋め込み画像（<sheet_slug>_img01.png 等）
            │           ├── 01_<sheet_slug>.html        # 中間HTML（空白圧縮・結合再計算・画像/図形付記済）
            │           └── 01_<sheet_slug>.source.json # Stage 4検品用の抽出正本（セル座標/図形ID/画像情報）
            ├── stage3/
            │   ├── llm_run_log.json      # プロバイダ・モデル・トークン使用量・処理時間・エラー記録
            │   ├── manual_edits.json     # Web UI で手動保存した Markdown の台帳（book_slug/sheet_slug/sha256/saved_at）。再実行時の上書き確認用
            │   ├── prompts_dump/         # export_onlyモード時（またはデバッグ時）の投入プロンプト
            │   │   └── <book_slug>/
            │   │       ├── assets/       # 埋め込み画像コピー（プレビュー・手動編集用）
            │   │       └── 01_<sheet_slug>.prompt.md
            │   └── markdown/
            │       └── <book_slug>/
            │           ├── assets/       # 埋め込み画像コピー（MD内 ./assets/... リンク先）
            │           ├── INDEX.md      # ブック目次（シート一覧・種別・リンク・注意事項）
            │           ├── 01_<sheet_slug>.md
            │           └── 02_<sheet_slug>.md
            └── stage4/
                ├── audit_report.json     # シート別・ブック別の詳細検品結果（欠落語＋逆引き座標）
                └── audit_report.md       # 人間が即座にレビューできる検品レポート
```

### 3.3 ファイル名サニタイズ規約（Windows / Linux 共通）
- Excel のシート名やフォルダ・ファイル名に含まれる禁止文字（`\ / : * ? " < > |` および制御文字・先頭末尾の空白・ピリオド）を `_` に置換し、Windows 予約デバイス名（`CON`, `NUL` 等）を回避する。
- **ブックパス（`<book_slug>`）**: 入力相対パスの階層をそのままミラーし、先頭連番（`001_`）は付与しない（ファイル追加・削除で既存出力パスがズレるのを防ぎ、将来の差分実行に対応しやすくするため）。同一フォルダ内に拡張子違いの同名ファイル（例：`spec.xlsx` と `spec.xlsm`）がある場合は自動的に `_xlsx` / `_xlsm` を付与して衝突回避する。
- **シート名（`01_<sheet_slug>`）**: ブック内タブ順の保持と衝突回避のため、1始まりのゼロ埋め連番プレフィックス（`01_`, `02_`, ...）を付与する。
- パス長上限（Windows MAX_PATH 対策）を考慮し、各セグメント最大 60 文字・ブック相対パス合計 120 文字超の場合は短縮名＋決定的ハッシュへフォールバックする。

---

## 4. 各 Stage の詳細設計とデータ契約

### Stage 1: ファイル走査・棚卸し・シート仕分け (`stage1_inventory`)

#### 対象拡張子とファイル走査
- **入力対象**: ディレクトリ（再帰走査）および**単一ファイル指定**（`.xlsx` / `.xlsm`）の両方に対応。
- **ネイティブ対象**: `.xlsx`, `.xlsm`（マクロコード自体は実行・解釈せず、シートおよび DrawingML XML のみを安全に読み取る）。各ブックの `file_sha256`（SHA-256 ダイジェスト）を記録し、将来の差分実行・変更検知に備える。
- **非対応旧形式・その他形式の検知およびローカル自動変換フック**:
  - 既定では `.xls`, `.xlsb`, `.ods` を処理エラーで落とさず `inventory.json` の `unsupported_files` に記録し、`inventory_summary.md` で一覧警告および変換ガイドを表示する。
  - `--convert-legacy`（または `stage1.legacy_conversion.enabled: true`）を有効にした場合は、元入力ファイルを一切変更せずローカル変換フック（`auto` = LibreOffice headless `soffice` 優先、Windows では Microsoft Excel COM へ自動フォールバック）で `<run_dir>/stage1/converted/` へ `.xlsx` 変換し、`WorkbookInventory` に `converted_from` / `conversion_backend` / `resolved_source_path` を記録して Stage 1〜4 を透過実行する（変換失敗時のみ `unsupported_files` へ記録して他ファイルの処理を継続）。
- Excel 一時ロックファイル（`~$*`）は自動的に無視する。
- **`--snapshot-input` オプション（UI モード対応）**: 指定時は対象入力ファイルを `<run_dir>/input_snapshot/` へコピーし、元フォルダ変更の影響を受けない自己完結ランとして実行する。

#### 棚卸しメトリクス（現行設計書の構成把握）
各シートについて以下を収集する：
- シート基本情報：シート名、シート順、表示状態（`visible` / `hidden` / `veryHidden`）
- グリッド規模：使用行数・列数、非空セル数、結合セル領域数、結合セル占有率（方眼紙度合いの指標）
- オブジェクト保有状況：
  - DrawingML 内のオートシェイプ数、テキストボックス数、グループ図形数、コネクタ（矢印・線）数
  - 埋め込み画像数、チャート数
  - セルコメント（メモ）数、数式セル数、ハイパーリンク数
- 書式・色プロファイル（実設計書の凡例把握用）：
  - 取り消し線セル数（部分リッチテキスト含む）
  - 強調文字色（赤・青・灰等）および背景色（黄ハイライト・灰塗り等）の出現件数分布
  - 太字セル数・インデント設定セル数

#### シート分類（`classification`）
設定ファイル（`config/default.yaml`）のルールに基づき以下へ分類する：
- `exclude`: 非表示シート（設定で有効時）、表紙・改版履歴・目次・メモ等の除外パターン一致シート
- `empty`: 実質的に有効なテキスト・図形が存在しないシート
- `text_table`: テキスト・表が主体で、図形が少ないシート
- `hybrid`: 表とオートシェイプ（注釈・吹き出し・小規模フロー等）が混在するシート
- `diagram_heavy`: 非空セルに対してオートシェイプ/画像/コネクタ比率が高く、画面遷移図・業務フロー・構成図などが主体と判定されたシート

> **運用上のオーバーライド**: `stage1/inventory.json` の `classification`（または `selected: true/false`）や設定の `overrides` を編集して Stage 2 へ渡すことで、特定シートの強制除外・強制対象化が可能。

#### `inventory.json` スキーマ概要
```json
{
  "schema_version": "1.0",
  "generated_at": "2026-12-29T09:00:00Z",
  "input_root": "workspace/input/project_a",
  "unsupported_files": [
    {"path": "legacy/old_spec.xls", "extension": ".xls", "reason": "legacy_binary_excel"}
  ],
  "workbooks": [
    {
      "book_id": "画面/order_spec",
      "book_slug": "画面/order_spec",
      "relative_path": "画面/order_spec.xlsx",
      "extension": ".xlsx",
      "file_sha256": "e3b0c442...",
      "sheets": [
        {
          "sheet_index": 1,
          "sheet_name": "改版履歴",
          "visibility": "visible",
          "metrics": {
            "non_empty_cells": 24,
            "merged_ranges": 8,
            "merged_cell_ratio": 0.65,
            "shapes": 0,
            "group_shapes": 0,
            "connectors": 0,
            "images": 0,
            "comments": 0,
            "formulas": 0
          },
          "style_profile": {
            "strikethrough_cells": 0,
            "bold_cells": 6,
            "indented_cells": 0,
            "font_color_counts": {"red": 2},
            "fill_color_counts": {"header": 6, "highlight": 1}
          },
          "classification": "exclude",
          "classification_reasons": ["matched_exclude_pattern:^改版履歴$"],
          "selected": false
        }
      ]
    }
  ]
}
```

---

### Stage 2: ローカル完結の前処理・構造抽出 (`stage2_preprocess`)

Stage 2 は **完全ローカル・決定論的** であり、LLM 呼び出しや外部ネットワーク通信を一切行わない。

#### 2.1 セル値とリッチテキスト取り消し線の処理
- `openpyxl` でブックを開く際、**表示値**と**リッチテキスト構造（部分取り消し線）**の両方を正確に扱うため、以下の2パス読み込み（または内部XML補完）を行う：
  1. `data_only=True, rich_text=True` でキャッシュ済み表示値および共有文字列のリッチテキスト（`CellRichText` / `TextBlock`）を取得する。
  2. セル全体の `font.strike == True` の場合はセルテキストを除外し、監査ログ `excluded_strikethroughs` に元座標と文字列を記録する。
  3. セル内の一部 `TextBlock` に `font.strike == True` が設定されている場合は、取り消し線ブロックのみを除去し、有効テキストのみ連結して保持する（例：`旧仕様30日 新仕様90日` のうち `旧仕様30日` のみ除去）。
  4. 数式セルでキャッシュ値が `None` の場合のみ、`data_only=False` 側から数式文字列を補助参照し、`warnings` に `uncached_formula` を記録する。

#### 2.2 空白圧縮・ゴミ書式トリミング・結合セル再計算
Excel方眼紙の最大の問題である「大量の1列幅方眼パディング」と「遠方の空書式セル」を以下の手順で論理グリッドへ圧縮する：
1. **有効バウンディングボックス決定**: 値・結合セル・アンカー図形が存在しない末尾の空行/空列（罫線・塗りつぶしのみ残存したゴミ書式行を含む）をトリミング。
2. **結合セル正規化**: すべての結合範囲 `(r1, c1, r2, c2)` を論理テーブルモデルへ展開し、左上セルのみに値を保持。
3. **冗長行・冗長列の圧縮**:
   - **完全空行・完全空列の除去**（ただし、セクション区切りを示す空行は設定により最大1行のセパレータとして保持可能）。
   - **方眼パディング列の統合**: 隣接する2列 `(c, c+1)` について、すべての行で「両方が空」または「同一の結合セル内部に属する」場合、論理的な列境界ではないため1列へ統合する。行方向についても同様に、すべての列で同一の結合セルに吸収されている冗長行を統合する。
4. **`rowspan` / `colspan` 再計算**: 圧縮後の論理行・論理列インデックスに結合範囲を再マッピングし、最小限の `rowspan` / `colspan` を算出する。

#### 2.3 オートシェイプ・グループ図形テキスト抽出（DrawingML XML直接パース）
`openpyxl` は DrawingML 内のテキストボックスやグループ図形のテキスト抽出をネイティブサポートしていないため、`.xlsx`/`.xlsm`（ZIPアーカイブ）から直接 XML を解析する：
1. `xl/workbook.xml` → `xl/_rels/workbook.xml.rels` → `xl/worksheets/_rels/sheet*.xml.rels` を辿り、対象シートに紐づく `xl/drawings/drawing*.xml` を特定する。
2. `lxml.etree` で `xdr:twoCellAnchor` / `xdr:oneCellAnchor` を走査し、以下を抽出する：
   - 図形種別（`sp`: オートシェイプ/テキストボックス、`grpSp`: グループ図形、`cxnSp`: コネクタ、`pic`: 画像）
   - 位置情報（アンカー開始/終了の `row`, `col` 座標）
   - 図形内テキスト（`a:p` 段落 / `a:r` ラン単位で取得。`a:rPr[@strike='sngStrike' or @strike='dblStrike']` の**図形内取り消し線も同様に除外**）
   - グループ図形の場合はネスト構造（親グループID・子要素順）を保持
3. アンカー座標（上→下、左→右）でソートし、中間HTMLの `<aside class="shapes">`（および将来的なインライン近傍参照用メタデータ）として出力する。
4. 埋め込み画像（`xdr:pic` → `a:blip[@r:embed]` → `xl/drawings/_rels/drawing*.rels` → `xl/media/*`）は `sheets/assets/<sheet_slug>_img01.<ext>` として切り出し、行・列の 2D アンカー重なり（`from_row..to_row`, `from_col..to_col`）に基づいて配置する。表のセル内に重なる画像は該当 `<td>` 内へ直接 `<img src="assets/..." alt="図">` として埋め込み（表を分断しない）、セクション間・表外の画像は `<figure class="image">` として出力する。内部的な画像ID・座標・`descr` 等は `source.json` のみに保持し、LLM が不要なテキストを生成しないよう HTML には出力しない。

#### 2.4 書式・色情報のノイズ削減とセマンティック正規化
生の CSS（フォントファミリ・既定サイズ・黒文字・白背景等）は LLM にとってノイズかつトークン浪費になるため一律破棄しつつ、日本の設計書で仕様上の意味を持ち得る差分書式だけを軽量なセマンティック属性として抽出する：
- **太字（Bold）・ヘッダ帯推定**:
  - 背景色付き＋太字等の表見出し行は `<th>` として自動推定する。
  - 本文セル全体またはリッチテキスト内の一部太字は `<strong>` として保持する。
- **大きめフォントによる見出し候補**:
  - 既定サイズより明確に大きいセル（例: 13pt 以上）に `data-heading-level` ヒントを付与する。
- **文字色・背景色の軽量正規化（既定黒・白/無色は一切出力しない）**:
  - RGB / テーマカラー（`theme` + `tint`）/ インデックス色を正規化 RGB へ解決し、意味を持つ色カテゴリのみ属性化する：
    - 文字色: `data-emphasis="red"`（注意・変更点・禁止事項）、`data-emphasis="blue"`（追記・参照）、`data-emphasis="muted"`（灰文字・補足/非活性）。リッチテキスト内の一部色変更は `<span data-emphasis="red">...</span>` として保持。
    - 背景色: `data-bg="highlight"`（黄・桃ハイライト：TBD/要確認/変更箇所）、`data-bg="muted"`（グレーアウト：非活性・対象外候補）。
    - 設定ファイル（`stage2.semantic_styles.custom_fill_labels` / `custom_font_labels`）により、プロジェクト独自の凡例（例: `#FFFF00` → `tbd`）を上書き定義可能とする。
- **セルインデント**:
  - `alignment.indent > 0` のセルに `data-indent="<n>"` を付与し、項目階層を保持する。

#### 2.5 図形主体シート（`diagram_heavy`）の扱いと将来拡張点
- **初期フェーズ**: DrawingML XML からのテキスト・アンカー座標・グループ構造抽出を行い、中間HTMLに `data-classification="diagram_heavy"` および人間・LLM向けの注意メタデータを付与する。
- **将来拡張インターフェース（VLM対応）**:
  - `stage2_preprocess/visual_renderer.py`（抽象インターフェース）を予約し、将来的に LibreOffice + PDF/PNG レンダリングで `sheets/01_<sheet>.png` を生成し、Stage 3 のマルチモーダル LLM（Bedrock Claude Vision 等）へ画像＋抽出テキストを同時投入できる設計とする。

#### 2.6 中間HTML出力規約 (`01_<sheet_slug>.html`)
LLM のトークン消費を抑えつつ表構造・強調意図・注釈を正確に伝えるため、不要な装飾 CSS を排し、意味を持つ書式シグナルだけを軽量付与したセマンティック HTML を出力する：
```html
<section data-book="order_spec.xlsx" data-sheet="受注登録画面仕様" data-classification="hybrid">
  <h1>受注登録画面仕様</h1>
  <table data-grid-summary="rows=28,cols=6,compressed_from=120x45">
    <tr>
      <th colspan="2">項目名</th>
      <th>型</th>
      <th>桁数</th>
      <th colspan="2">仕様・備考</th>
    </tr>
    <tr>
      <td colspan="2"><strong>受注番号</strong> (ORDER_NO)</td>
      <td>VARCHAR</td>
      <td>16</td>
      <td colspan="2">採番ルール: ORD-YYYYMMDD-NNNN <span data-emphasis="red">※重複不可</span></td>
    </tr>
    <tr data-bg="muted">
      <td colspan="2" data-indent="1" data-emphasis="muted">旧管理コード (LEGACY_CD)</td>
      <td>CHAR</td>
      <td>8</td>
      <td colspan="2" data-bg="highlight">画面非活性（Phase2廃止予定・要確認）</td>
    </tr>
  </table>
  <aside class="shapes" data-count="1">
    <h2>図形・テキストボックス注釈</h2>
    <div class="shape" data-shape-id="sp_1" data-anchor="R12C5-R15C10">
      ※バッチ取り込み時は採番せず連携元番号をそのまま保持する
    </div>
  </aside>
  <aside class="comments" data-count="1">
    <h2>セルコメント</h2>
    <div class="comment" data-cell="E14" data-author="Taro">
      2026/04 レビュー指摘: エラーコード ERR-002 を追記済み
    </div>
  </aside>
</section>
```

#### 2.7 Stage 4 検品用正本データ (`01_<sheet_slug>.source.json`)
Stage 2 の出力時点で、取り消し線除外後の有効テキストを**出典元（セル座標 / 図形ID / コメント座標）付き**で構造化保存する：
```json
{
  "schema_version": "1.0",
  "book_name": "order_spec.xlsx",
  "sheet_name": "受注登録画面仕様",
  "classification": "hybrid",
  "entries": [
    {"source_type": "cell", "location": "B4", "text": "受注番号 (ORDER_NO)"},
    {"source_type": "shape", "location": "sp_1@R12C5", "text": "※バッチ取り込み時は採番せず連携元番号をそのまま保持する"},
    {"source_type": "comment", "location": "comment@E14", "text": "エラーコード ERR-002 を追記済み"}
  ],
  "excluded_strikethroughs": [
    {"source_type": "cell_partial", "location": "E10", "text": "旧仕様: 30日保持"}
  ],
  "warnings": []
}
```

---

### Stage 3: LLMによるMarkdown再構成 (`stage3_reconstruct`)

#### 3.1 プロバイダ抽象化と3つの実行モード
`LLMProvider` プロトコル（抽象クラス）を介し、設定（`config/default.yaml` の `stage3.mode`）で以下を切り替える：

1. **`export_only`（既定の安全モード）**
   - 外部/ローカルいずれの LLM にも送信せず、システムプロンプト＋中間HTMLを展開した `prompts_dump/<book>/01_<sheet>.prompt.md` を出力して停止する。
   - セキュリティ制約が厳しい環境での手動コピペ運用や、プロンプト調整時の確認に用いる。
2. **`bedrock_claude`（想定クラウド主軸：AWS Bedrock 経由の Claude）**
   - `anthropic[bedrock]`（`AnthropicBedrock`）または `boto3` Bedrock Runtime（`converse` API）を利用するアダプタを実装。
   - **認証**: AWS 標準の認証チェーン（`AWS_PROFILE` / IAM ロール / `AWS_ACCESS_KEY_ID` 等）を使用。リポジトリ内に認証情報を記述しない。
   - クロスリージョン推論プロファイルID（例：`jp.anthropic.claude-...` / `us.anthropic.claude-...`）や `AWS_REGION` を設定可能にする。
3. **`openai_compatible`（ローカルLLM・汎用互換API）**
   - ランタイム未確定のローカルLLM（Ollama / vLLM / LM Studio / llama.cpp server / LiteLLM 等）に対応するため、`openai` SDK の `base_url` 指定による OpenAI Chat Completions 互換クライアントを標準提供する。
   - ローカルLLM特有の長い応答時間やコンテキスト長制約に対応するため、`timeout_sec`, `max_tokens`, `temperature`, `extra_body` を設定ファイルで調整可能にする。

#### 3.2 大規模シートのチャンク分割と安全性
- 1シートの中間HTMLが設定トークン閾値（`stage3.chunk_char_limit` 等）を超える場合、見出し行・空行セパレータ境界で論理テーブルをチャンク分割し、前後チャンクの見出しコンテキストを引き継ぎながら再構成・結合する。
- API 呼び出しには指数バックオフ付きリトライと実行ログ（`llm_run_log.json`：モデル名、入力/出力トークン数、所要時間、成否）を記録する。
- 各ブックの出力完了時に、全シートのリンク・シート分類・注意事項（`diagram_heavy` 警告など）をまとめた `INDEX.md` を生成する。

---

### Stage 4: 変換前後検品・欠落検知 (`stage4_verify`)

「自動修正まで行わずとも、省略・欠落を高精度に検知して人間が即座に判断できる」ことを最優先とする。

#### 4.1 3層ハイブリッド検知ロジック
Stage 2 の `01_<sheet>.source.json`（取り消し線除外済みの正本テキスト）と Stage 3 の `01_<sheet>.md` を比較する。比較前には全角/半角・改行・空白・Markdown記号を正規化（NFKC）する。

1. **Layer 1: 識別子・コード・数値の厳密照合（最重要・誤検知極小）**
   - 正規表現により以下を抽出し、出力 Markdown 内での出現有無を厳密チェックする：
     - 英数字識別子（テーブル名・カラム名・機能ID・画面ID・定数・エラーコード：`TBL_ORDER`, `ERR-001`, `SCR_010` 等）
     - URL / APIパス / ファイルパス（`/api/v1/orders` 等）
     - 数値・桁数・日付・金額・閾値・バージョン（`90日`, `16桁`, `2026/04/01` 等）
   - Layer 1 の欠落は仕様漏れリスクが極めて高いため、原則 `FAIL`（または高重要度アラート）として最上位に報告する。
2. **Layer 2: 日本語キーワード網羅率（`sudachipy` 形態素解析）**
   - `sudachipy`（`sudachidict_core`）を用いて名詞・固有名詞・複合語を抽出し、ストップワード（一般的助詞・表ヘッダ定型ノイズ等）を除いたキーワード集合で網羅率（Recall）を算出する。
   - `sudachipy` が未導入の軽量環境では、文字種境界（漢字/カタカナ/英数ブロック）抽出によるフォールバックトークナイザで動作継続できるようにする。
3. **Layer 3: LLM省略兆候・ボリューム乖離検知**
   - 元テキスト（`source.json`）には含まれていなかったのに、変換後 Markdown で**新たに増加した省略フレーズ**（例：「以下同様」「…（省略）」「以降省略」「割愛」「etc.」「...」）を検知する。
   - 変換前後の正規化文字数比（`md_chars / source_chars`）が閾値を大きく下回る場合（極端な圧縮・要約）に警告を出す。

#### 4.2 判定と逆引きレポート（`audit_report.md` / `audit_report.json`）
- 各シートを `PASS` / `WARN` / `FAIL` で判定する。
- 欠落が検知された識別子・キーワードごとに、**元シートのどのセル座標・図形IDに由来するか**を `source.json` から逆引きしてレポートへ一覧出力する。

---

## 5. 設定管理アーキテクチャ

設定の優先順位（下が上を上書き）：
1. `config/default.yaml`（リポジトリ管理の標準設定）
2. `--config <path>` で指定したローカル設定（例：`config/project.local.yaml` ※`.gitignore` 対象）
3. 環境変数 / `.env`（AWS認証情報・エンドポイントURL・APIキーなどの環境依存・秘密情報）
4. CLI オプション（`--mode export_only`, `--input ...`, `--output ...` 等）

---

## 6. テスト戦略とダミーExcel生成基盤

実設計書を一切使わず全 Stage を検証するため、最初に `scripts/generate_dummy_excel.py` を構築し、以下の「方眼紙意地悪パターン」を含むマルチシート・マルチブックの合成データを自動生成する。

| パターンカテゴリ | ダミーブックに含める具体的テストケース | 主な検証対象 Stage |
| :--- | :--- | :--- |
| **方眼紙グリッド** | 幅2文字の方眼上に縦横不規則な結合セル・入れ子ヘッダ・項目/値ズレ配置 | Stage 1, 2 |
| **空白・ゴミ書式** | 大量の空行/空列、1000行目に罫線・塗りつぶしだけ残存する空セル | Stage 1, 2 |
| **取り消し線** | セル全体の取り消し線＋**セル内一部だけのリッチテキスト取り消し線**＋図形内取り消し線 | Stage 2, 4 |
| **書式・色シグナル** | 太字ヘッダ・大きめ見出しフォント・部分太字・赤字/青字強調（部分リッチテキスト含む）・黄ハイライト（要確認）・グレーアウト行（非活性）・左インデント階層 | Stage 1, 2, 3 |
| **オートシェイプ** | セル重なり吹き出し注釈、グループ化フロー図、コネクタ矢印、テキストボックス | Stage 1, 2, 4 |
| **シート種別混在** | 表紙・改版履歴・目次、`hidden` / `veryHidden` シート、表主体、混在、図形主体 | Stage 1, 2 |
| **エッジケース** | 数式セル（キャッシュあり/なし）、ゼロ埋めコード（`0001`）、日付、改行、Markdown記号（`|`, `#`, `*`）、セルコメント、識別子群（`TBL_USER`, `ERR-404`, `/api/v1/users`） | Stage 2, 3, 4 |
| **検品検証（負例）** | 意図的にIDや段落を削除・省略語を混入させたモックMarkdown出力 | Stage 4 |

---

## 7. 開発ロードマップ

1. **Phase 0（完了目標：今回）**: リポジトリ構成、`.gitignore`、`docs/architecture.md`、`AGENTS.md`、`config/default.yaml`、`pyproject.toml` 整備
2. **Phase 1**: 共通データモデル（`models.py` / `config.py`）＋ **ダミーExcel生成スクリプト（`scripts/generate_dummy_excel.py`）**
3. **Phase 2**: **Stage 1（走査・棚卸し・シート仕分け）** 実装＋単体テスト
4. **Phase 3**: **Stage 2（ローカル前処理・圧縮・リッチテキスト取り消し線・DrawingML抽出・中間HTML/source.json出力）** 実装＋単体テスト
5. **Phase 4**: **Stage 3（`export_only` / `bedrock_claude` / `openai_compatible` + チャンク分割 + `INDEX.md`）** 実装＋モックテスト
6. **Phase 5**: **Stage 4（3層ハイブリッド検品・逆引きレポート）** ＋ CLI統合・E2Eテスト
7. **Phase 6（将来拡張）**: `diagram_heavy` 向け LibreOffice 画像化＋VLM解析フック、`.xls` 自動変換フック
