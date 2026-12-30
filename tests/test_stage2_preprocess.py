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

    # Embedded images extracted to sheets/assets/:
    # - img01 sits in blank band between row 5 and row 10 (standalone figure)
    # - img02 sits inside row 14 仕様・備考 cell (embedded directly inside <td>, no table split!)
    assert len(source_doc.images) == 2
    img1_meta, img2_meta = source_doc.images
    assert img1_meta.name == "画面イメージ_受注登録"
    assert img1_meta.relative_path == "assets/03_画面詳細仕様_受注登録_img01.png"
    assert img2_meta.name == "Picture 99"
    assert img2_meta.description == "IMG_INTERNAL_UUID_9999"
    assert img2_meta.from_row == 14 and img2_meta.from_col == 17 and img2_meta.to_col == 25
    assert img2_meta.relative_path == "assets/03_画面詳細仕様_受注登録_img02.png"

    assert len(hybrid_summary.image_assets) == 2
    for asset_rel in hybrid_summary.image_assets:
        saved_img_path = stage2_dir / asset_rel
        assert saved_img_path.is_file()
        assert saved_img_path.read_bytes().startswith(b"\x89PNG")

    # Standalone img01 appears AFTER 対象API (row 5) and BEFORE 1.1 入力項目一覧 (row 10)
    pos_api = html_text.index("/api/v1/orders")
    pos_img1 = html_text.index('src="assets/03_画面詳細仕様_受注登録_img01.png"')
    pos_sec = html_text.index("1.1 入力項目一覧")
    assert pos_api < pos_img1 < pos_sec

    # In-table img02 is embedded directly inside the row 14 仕様・備考 <td> cell, NOT a new <tr>
    assert len(doc.xpath("//tr[@class='embedded-image']")) == 1
    td_with_img2 = doc.xpath("//td[.//img[@src='assets/03_画面詳細仕様_受注登録_img02.png']]")
    assert len(td_with_img2) == 1
    assert "新仕様: 90日保持" in td_with_img2[0].text_content()

    # Noisy internal Excel image IDs / names / UUID descriptions / <figcaption> are NOT in HTML
    assert "IMG_INTERNAL_UUID_9999" not in html_text
    assert "Picture 99" not in html_text
    assert "<figcaption" not in html_text
    assert not doc.xpath("//figure[@data-image-id or @data-anchor or @data-name]")
    assert not doc.xpath("//img[@data-image-id or @data-anchor or @data-name]")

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


def test_stage2_image_2d_placement_edge_cases() -> None:
    """Verify empty image-only table columns, merged cell anchors, and full-width overlays."""
    from excel_doc2md.config import Stage2Config
    from excel_doc2md.models import ImageAsset
    from excel_doc2md.stage2_preprocess.cell_extractor import ExtractedCell
    from excel_doc2md.stage2_preprocess.grid_compressor import compress_grid
    from excel_doc2md.stage2_preprocess.html_renderer import render_sheet_html

    def _cell(r: int, c: int, text: str, bg: str | None = None) -> ExtractedCell:
        return ExtractedCell(
            row=r,
            col=c,
            coord=f"R{r}C{c}",
            plain_text=text,
            inner_html=text,
            bg_label=bg,
        )

    # 3-col table: No (col 1) | 項目 (col 2) | 画面イメージ (cols 3..4, empty in data rows!)
    cells = {
        (1, 1): _cell(1, 1, "No", bg="header"),
        (1, 2): _cell(1, 2, "項目", bg="header"),
        (1, 3): _cell(1, 3, "画面イメージ", bg="header"),
        (2, 1): _cell(2, 1, "1"),
        (2, 2): _cell(2, 2, "ログイン"),
        # (2, 3..4) is empty — ONLY an image sits here!
        (3, 1): _cell(3, 1, "2"),
        (3, 2): _cell(3, 2, "受注登録"),
        # (3, 3..4) is empty — ONLY an image sits here!
    }
    merged_ranges = [(1, 3, 1, 4)]
    cfg = Stage2Config()
    grid = compress_grid(cells, merged_ranges, cfg)
    assert grid.compressed_rows == 3
    assert grid.compressed_cols == 3
    assert grid.col_excel_bounds == [(1, 1), (2, 2), (3, 4)]

    images = [
        # Image in empty cell of row 2, cols 3..4 (slightly grazing row 3 bottom border)
        ImageAsset(
            image_id="img_01",
            name="Picture 1",
            anchor="R2C3-R3C4",
            from_row=2,
            from_col=3,
            to_row=3,
            to_col=4,
            relative_path="assets/icon_login.png",
        ),
        # Image in empty cell of row 3, col 4 (right half of cols 3..4)
        ImageAsset(
            image_id="img_02",
            name="Picture 2",
            anchor="R3C4-R3C4",
            from_row=3,
            from_col=4,
            to_row=3,
            to_col=4,
            relative_path="assets/icon_order.png",
        ),
        # Huge full-width multi-row overlay covering all 3 cols across rows 2..3
        ImageAsset(
            image_id="img_03",
            name="Picture 3",
            anchor="R2C1-R3C4",
            from_row=2,
            from_col=1,
            to_row=3,
            to_col=4,
            relative_path="assets/full_overlay.png",
        ),
    ]

    html_text = render_sheet_html(
        book_name="dummy.xlsx",
        sheet_name="一覧",
        classification="hybrid",
        grid=grid,
        shapes=[],
        comments=[],
        cfg=cfg,
        images=images,
    )
    doc = lxml_html.fromstring(html_text)

    # Zero <tr class="embedded-image"> rows splitting the table!
    assert len(doc.xpath("//tr[@class='embedded-image']")) == 0
    rows = doc.xpath("//table/tr")
    assert len(rows) == 3

    # Row 2 col 3 has icon_login.png directly inside its <td>
    row2_tds = rows[1].xpath("./td")
    assert len(row2_tds) == 3
    assert row2_tds[2].xpath(".//img[@src='assets/icon_login.png']")

    # Row 3 col 3 has icon_order.png directly inside its <td>
    row3_tds = rows[2].xpath("./td")
    assert len(row3_tds) == 3
    assert row3_tds[2].xpath(".//img[@src='assets/icon_order.png']")

    # Huge full-width overlay was deferred cleanly to <figure> AFTER </table>
    after_figs = doc.xpath("//section/figure[@class='image']//img[@src='assets/full_overlay.png']")
    assert len(after_figs) == 1

