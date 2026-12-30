# サンプル Excel ファイル（完全合成ダミーデータ）

このフォルダ内の Excel ファイルは、[`scripts/generate_dummy_excel.py`](../../scripts/generate_dummy_excel.py) で生成した **100% 合成ダミーデータ** です（実設計書・機密情報は一切含みません）。

UI の動作確認・レイアウト改善・他 AI エージェントへのレビュー共有用として配置しています。

## 同梱ファイル

- **`01_sample_system_spec.xlsx`**: 方眼紙設計書の主要パターン網羅ブック
  - `表紙` / `改版履歴`（除外候補）
  - `画面詳細仕様_受注登録`（`hybrid`: 入れ子結合ヘッダ、セル全体／部分リッチテキスト／図形内取り消し線、太字・赤字・青字・黄ハイライト・グレーアウト行・インデント、オートシェイプ・グループ図形・コネクタ、埋め込み画像2枚［セクション間＋表セル内］、セルコメント、キャッシュあり／なし数式、1200行目のゴミ書式セル）
  - `テーブル定義_受注`（`text_table`: 方眼21列→論理4列圧縮）
  - `画面遷移図`（`diagram_heavy`: オートシェイプ・グループ図形・コネクタ主体）
  - `旧設計メモ_非表示`（`hidden`）/ `内部管理_超非表示`（`veryHidden`）/ `空シート`（`empty`）
- **`02_macro_enabled_spec.xlsm`**: マクロ有効ブック（`.xlsm`）読み取り確認用

## 使い方

### CLI で試す場合
```bash
excel-doc2md stage1 --input samples/dummy --project sample_demo
excel-doc2md stage2 --project sample_demo
excel-doc2md stage3 --project sample_demo
```

### Web UI で試す場合
1. `excel-doc2md ui` を起動
2. 左サイドバーのドロップ領域に `samples/dummy/01_sample_system_spec.xlsx`（および `02_macro_enabled_spec.xlsm`）をドラッグ＆ドロップして Stage 1〜4 を実行

## 再生成方法
`scripts/generate_dummy_excel.py` を更新した場合は以下で再生成できます：
```bash
python scripts/generate_dummy_excel.py --output samples/dummy
rm -rf samples/dummy/legacy samples/dummy/'~$'*
```
