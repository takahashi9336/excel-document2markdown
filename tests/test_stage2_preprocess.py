"""Unit tests for Stage 2 (grid compression, strikethrough, semantic HTML, source.json)."""

from __future__ import annotations

from pathlib import Path

from click.testing import CliRunner
from lxml import html as lxml_html

from excel_doc2md.cli import main as cli_main
from excel_doc2md.config import load_config
from excel_doc2md.models import BookMeta, InventoryReport, SheetSourceDocument
from excel_doc2md.stage1_inventory import run_stage1
from excel_doc2md.stage2_preprocess import run_stage2


def test_stage2_preprocess_hybrid_sheet_full_fidelity(dummy_suite, tmp_path: Path) -> None:
    cfg = load_config(dotenv_path=None, env={})
    run_dir = tmp_path / "run_stage2"
    run_stage1(dummy_suite.output_dir, run_dir, cfg)
    metas = run_stage2(run_dir, cfg)

    assert len(metas) == 2
    main_meta = metas[0]
    assert len(main_meta.sheets) == 3  # hybrid, text_table, diagram_heavy

    # Verify book_meta.json round-trips cleanly
    meta_file = run_dir / "stage2" / main_meta.book_slug / "book_meta.json"
    assert BookMeta.model_validate_json(meta_file.read_text(encoding="utf-8")) == main_meta

    by_name = {s.sheet_name: s for s in main_meta.sheets}
    stage2_dir = run_dir / "stage2"

    # --- 1. Hybrid sheet: 画面詳細仕様_受注登録 ---
    hybrid_summary = by_name["画面詳細仕様_受注登録"]
    html_text = (stage2_dir / hybrid_summary.html_path).read_text(encoding="utf-8")
    source_doc = SheetSourceDocument.model_validate_json(
        (stage2_dir / hybrid_summary.source_json_path).read_text(encoding="utf-8")
    )

    # Garbage row 1200 ignored; 24 grid columns heavily compressed
    assert source_doc.original_rows < 30
    assert source_doc.original_cols == 24
    assert source_doc.compressed_cols < source_doc.original_cols
    # Row 4 (1 blank) + rows 6..9 (4 blanks collapsed to 1) = 2 genuine separators;
    # struck-out row 15 must NOT leave a ghost separator row inside the table!
    assert html_text.count('<tr class="separator">') == 2

    # Valid parseable HTML structure with NO raw decorative CSS noise
    doc = lxml_html.fromstring(html_text)
    assert "style=" not in html_text
    assert "Meiryo" not in html_text
    assert doc.xpath("//table")
    assert doc.xpath("//th")

    # Nested 2-row header recalculated with rowspan=2 and colspan on 属性定義
    th_no = doc.xpath("//th[normalize-space(.)='No']")
    assert th_no and th_no[0].get("rowspan") == "2"
    th_attr = doc.xpath("//th[normalize-space(.)='属性定義']")
    assert th_attr and int(th_attr[0].get("colspan", "1")) >= 3

    # Whole-cell strikethrough (OLD_FAX_NO) excluded from HTML & active entries, logged in audit
    assert "OLD_FAX_NO" not in html_text
    assert not any("OLD_FAX_NO" in e.text for e in source_doc.entries)
    assert any(
        ex.source_type == "cell" and "OLD_FAX_NO" in ex.text
        for ex in source_doc.excluded_strikethroughs
    )

    # Partial rich-text strikethrough excluded; active part (新仕様: 90日保持) kept
    assert "旧仕様: 30日保持" not in html_text
    assert "新仕様: 90日保持" in html_text
    assert any("新仕様: 90日保持" in e.text for e in source_doc.entries)
    assert any(
        ex.source_type == "cell_partial" and "旧仕様: 30日保持" in ex.text
        for ex in source_doc.excluded_strikethroughs
    )

    # In-shape strikethrough (旧仮登録ステップ) excluded; active shape text (COMMIT_ORD_02) kept
    assert "旧仮登録ステップ" not in html_text
    assert "COMMIT_ORD_02" in html_text
    assert "BATCH_IMPORT_01" in html_text
    assert "CHK_ORD_01" in html_text
    assert any(
        ex.source_type == "shape_partial" and "旧仮登録ステップ" in ex.text
        for ex in source_doc.excluded_strikethroughs
    )

    # Semantic styling preserved cleanly
    assert "<strong>受注番号</strong>" in html_text
    assert 'data-emphasis="red"' in html_text
    assert 'data-emphasis="blue"' in html_text
    assert '<tr data-bg="muted">' in html_text
    assert 'data-bg="highlight"' in html_text
    assert 'data-indent="1"' in html_text
    assert 'data-indent="2"' in html_text
    assert 'data-heading-level="1"' in html_text

    # Zero-padded code, date, cached formula (1500), uncached formula fallback + warning, comment
    assert "0001" in html_text
    assert "2026/04/01" in html_text
    assert "1500" in html_text
    assert '=CONCAT("ORDER-", "SPEC")' in html_text
    assert any(w.startswith("uncached_formula:Q17:") for w in source_doc.warnings)
    assert "ERR-002" in html_text
    assert '<aside class="comments"' in html_text
    assert '<aside class="shapes"' in html_text
    assert 'data-group="承認フローグループ"' in html_text

    # Embedded image extracted to sheets/assets/ and placed inline between row 5 and row 10!
    assert len(source_doc.images) == 1
    img_meta = source_doc.images[0]
    assert img_meta.name == "画面イメージ_受注登録"
    assert img_meta.relative_path == "assets/03_画面詳細仕様_受注登録_img01.png"
    assert len(hybrid_summary.image_assets) == 1
    saved_img_path = stage2_dir / hybrid_summary.image_assets[0]
    assert saved_img_path.is_file()
    assert saved_img_path.read_bytes().startswith(b"\x89PNG")

    # Inline <figure> appears AFTER 対象API (row 5) and BEFORE 1.1 入力項目一覧 (row 10)
    pos_api = html_text.index("/api/v1/orders")
    pos_img = html_text.index('src="assets/03_画面詳細仕様_受注登録_img01.png"')
    pos_sec = html_text.index("1.1 入力項目一覧")
    assert pos_api < pos_img < pos_sec

    # --- 2. Clean text_table sheet: テーブル定義_受注 (21 grid cols -> 4 logical cols!) ---
    table_summary = by_name["テーブル定義_受注"]
    table_src = SheetSourceDocument.model_validate_json(
        (stage2_dir / table_summary.source_json_path).read_text(encoding="utf-8")
    )
    assert table_src.original_cols == 21
    assert table_src.compressed_cols == 4

    # --- 3. Diagram-heavy sheet: 画面遷移図 ---
    diagram_summary = by_name["画面遷移図"]
    diagram_html = (stage2_dir / diagram_summary.html_path).read_text(encoding="utf-8")
    assert 'data-classification="diagram_heavy"' in diagram_html
    assert 'data-notice="diagram_heavy"' in diagram_html
    for scr_id in ("SCR_LOGIN", "SCR_MENU", "SCR_ORD_010", "SCR_ORD_020", "SCR_ERR_001"):
        assert scr_id in diagram_html


def test_stage2_respects_inventory_manual_override(dummy_suite, tmp_path: Path) -> None:
    cfg = load_config(dotenv_path=None, env={})
    run_dir = tmp_path / "override_run"
    _, inv_json_path, _ = run_stage1(dummy_suite.output_dir, run_dir, cfg)

    # Manually deselect 画面遷移図 in inventory.json
    inv = InventoryReport.model_validate_json(inv_json_path.read_text(encoding="utf-8"))
    for s in inv.workbooks[0].sheets:
        if s.sheet_name == "画面遷移図":
            s.selected = False
    inv_json_path.write_text(inv.model_dump_json(indent=2), encoding="utf-8")

    metas = run_stage2(run_dir, cfg)
    processed_names = [s.sheet_name for s in metas[0].sheets]
    assert "画面遷移図" not in processed_names
    assert "画面詳細仕様_受注登録" in processed_names


def test_stage2_determinism_byte_for_byte(dummy_suite, tmp_path: Path) -> None:
    cfg = load_config(dotenv_path=None, env={})
    run1 = tmp_path / "det1"
    run2 = tmp_path / "det2"

    run_stage1(dummy_suite.output_dir, run1, cfg)
    run_stage1(dummy_suite.output_dir, run2, cfg)
    metas1 = run_stage2(run1, cfg)
    metas2 = run_stage2(run2, cfg)

    assert metas1 == metas2
    for m1, m2 in zip(metas1, metas2, strict=True):
        for s1, s2 in zip(m1.sheets, m2.sheets, strict=True):
            assert (run1 / "stage2" / s1.html_path).read_bytes() == (
                run2 / "stage2" / s2.html_path
            ).read_bytes()
            assert (run1 / "stage2" / s1.source_json_path).read_bytes() == (
                run2 / "stage2" / s2.source_json_path
            ).read_bytes()


def test_stage2_cli_invocation(dummy_suite, tmp_path: Path) -> None:
    runner = CliRunner()
    out_dir = tmp_path / "cli_s2"
    r1 = runner.invoke(
        cli_main,
        ["stage1", "--input", str(dummy_suite.output_dir), "--output", str(out_dir)],
    )
    assert r1.exit_code == 0, r1.output

    r2 = runner.invoke(cli_main, ["stage2", "--output", str(out_dir)])
    assert r2.exit_code == 0, r2.output
    assert "Stage 2 completed: 2 workbooks, 4 sheets preprocessed" in r2.output
