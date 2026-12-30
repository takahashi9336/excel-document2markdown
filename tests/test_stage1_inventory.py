"""Unit tests for Stage 1 (inventory scanning, OOXML DrawingML parsing, and classification)."""

from __future__ import annotations

from pathlib import Path

from click.testing import CliRunner

from excel_doc2md.cli import main as cli_main
from excel_doc2md.config import load_config
from excel_doc2md.models import InventoryReport
from excel_doc2md.stage1_inventory import run_stage1, scan_directory
from excel_doc2md.utils.ooxml import extract_workbook_drawings


def test_ooxml_drawing_extraction_details(dummy_suite) -> None:
    drawings = extract_workbook_drawings(
        dummy_suite.main_xlsx,
        exclude_strikethrough=True,
        extract_image_bytes=True,
    )

    hybrid = drawings["画面詳細仕様_受注登録"]
    assert hybrid.counts.shapes == 3
    assert hybrid.counts.textboxes == 1
    assert hybrid.counts.group_shapes == 1
    assert hybrid.counts.connectors == 1
    assert hybrid.counts.images == 2
    assert hybrid.counts.total_visual_objects == 6

    # Verify embedded image binaries resolved via drawing1.xml.rels -> xl/media/image*.png
    pics = [s for s in hybrid.shapes if s.kind == "picture"]
    assert len(pics) == 2
    assert pics[0].name == "画面イメージ_受注登録"
    assert pics[0].image_media_path == "xl/media/image1.png"
    assert pics[0].image_bytes is not None and pics[0].image_bytes.startswith(b"\x89PNG")
    assert pics[1].name == "Picture 99"
    assert pics[1].description == "IMG_INTERNAL_UUID_9999"
    assert pics[1].image_media_path == "xl/media/image2.png"
    assert pics[1].image_bytes is not None and pics[1].image_bytes.startswith(b"\x89PNG")

    # Verify in-shape strikethrough was cleanly separated from active text
    grouped_shapes = [s for s in hybrid.shapes if s.group_path == ["承認フローグループ"]]
    assert len(grouped_shapes) == 2
    step2 = next(s for s in grouped_shapes if "COMMIT_ORD_02" in s.active_text)
    assert "旧仮登録ステップ" not in step2.active_text
    assert any("旧仮登録ステップ" in t for t in step2.excluded_strikethroughs)

    diagram = drawings["画面遷移図"]
    assert diagram.counts.shapes == 6
    assert diagram.counts.group_shapes == 1
    assert diagram.counts.connectors == 3


def test_stage1_scan_dummy_suite_classifications_and_metrics(dummy_suite) -> None:
    cfg = load_config(dotenv_path=None, env={})
    report = scan_directory(dummy_suite.output_dir, cfg)

    # Lock file (~$*) ignored; legacy .xls detected as unsupported
    assert len(report.unsupported_files) == 1
    assert report.unsupported_files[0].path == "legacy/03_old_format.xls"
    assert report.unsupported_files[0].extension == ".xls"
    assert "soffice --headless --convert-to xlsx" in report.unsupported_files[0].conversion_hint

    # Both .xlsx and .xlsm scanned in deterministic sorted order
    assert [wb.relative_path for wb in report.workbooks] == [
        "01_sample_system_spec.xlsx",
        "02_macro_enabled_spec.xlsm",
    ]

    main_wb = report.workbooks[0]
    by_name = {s.sheet_name: s for s in main_wb.sheets}

    assert by_name["表紙"].classification == "exclude"
    assert by_name["表紙"].selected is False

    assert by_name["改版履歴"].classification == "exclude"
    assert by_name["改版履歴"].selected is False

    hybrid = by_name["画面詳細仕様_受注登録"]
    assert hybrid.classification == "hybrid"
    assert hybrid.selected is True
    # Garbage empty cell at row 1200 must NOT inflate used_rows
    assert hybrid.metrics.used_rows < 30
    assert hybrid.metrics.merged_ranges >= 20
    assert hybrid.metrics.merged_cell_ratio > 0.5
    assert hybrid.metrics.shapes == 3
    assert hybrid.metrics.textboxes == 1
    assert hybrid.metrics.group_shapes == 1
    assert hybrid.metrics.connectors == 1
    assert hybrid.metrics.images == 2
    assert hybrid.metrics.comments == 1
    assert hybrid.metrics.formulas == 2

    # Style profile captures meaningful styling signals accurately
    sp = hybrid.style_profile
    assert sp.strikethrough_cells >= 2
    assert sp.bold_cells >= 8
    assert sp.indented_cells >= 2
    assert sp.large_font_cells >= 2
    assert sp.font_color_counts.get("red", 0) >= 2
    assert sp.font_color_counts.get("blue", 0) >= 1
    assert sp.font_color_counts.get("muted", 0) >= 1
    assert sp.fill_color_counts.get("header", 0) >= 6
    assert sp.fill_color_counts.get("highlight", 0) >= 1
    assert sp.fill_color_counts.get("muted", 0) >= 1

    table_sheet = by_name["テーブル定義_受注"]
    assert table_sheet.classification == "text_table"
    assert table_sheet.selected is True

    diagram_sheet = by_name["画面遷移図"]
    assert diagram_sheet.classification == "diagram_heavy"
    assert diagram_sheet.selected is True
    assert diagram_sheet.metrics.shapes == 6
    assert diagram_sheet.metrics.connectors == 3

    hidden_sheet = by_name["旧設計メモ_非表示"]
    assert hidden_sheet.visibility == "hidden"
    assert hidden_sheet.classification == "exclude"
    assert hidden_sheet.selected is False

    very_hidden_sheet = by_name["内部管理_超非表示"]
    assert very_hidden_sheet.visibility == "veryHidden"
    assert very_hidden_sheet.classification == "exclude"
    assert very_hidden_sheet.selected is False

    empty_sheet = by_name["空シート"]
    assert empty_sheet.classification == "empty"
    assert empty_sheet.selected is False

    # Macro workbook (.xlsm) scanned cleanly
    macro_wb = report.workbooks[1]
    assert macro_wb.extension == ".xlsm"
    assert len(macro_wb.sheets) == 1
    assert macro_wb.sheets[0].sheet_name == "バッチ処理仕様"
    assert macro_wb.sheets[0].classification == "text_table"


def test_stage1_determinism_and_outputs(dummy_suite, tmp_path: Path) -> None:
    cfg = load_config(dotenv_path=None, env={})
    out1 = tmp_path / "run1"
    out2 = tmp_path / "run2"

    rep1, json1, md1 = run_stage1(dummy_suite.output_dir, out1, cfg)
    rep2, json2, md2 = run_stage1(dummy_suite.output_dir, out2, cfg)

    assert json1.is_file()
    assert md1.is_file()

    # Deterministic structure & metrics across runs (excluding timestamp)
    assert rep1.workbooks == rep2.workbooks
    assert rep1.unsupported_files == rep2.unsupported_files

    # JSON contract round-trips cleanly
    loaded = InventoryReport.model_validate_json(json1.read_text(encoding="utf-8"))
    assert loaded.workbooks == rep1.workbooks

    md_text = md1.read_text(encoding="utf-8")
    assert "Stage 1 インベントリ・シート仕分けサマリ" in md_text
    assert "legacy/03_old_format.xls" in md_text
    assert "書式・色プロファイル（凡例把握用）" in md_text
    assert "画面遷移図" in md_text
    assert "`diagram_heavy`" in md_text


def test_stage1_cli_invocation(dummy_suite, tmp_path: Path) -> None:
    runner = CliRunner()
    out_dir = tmp_path / "cli_run"
    result = runner.invoke(
        cli_main,
        [
            "stage1",
            "--input",
            str(dummy_suite.output_dir),
            "--output",
            str(out_dir),
        ],
    )
    assert result.exit_code == 0, result.output
    assert "Stage 1 completed: 2 workbooks, 9 sheets (selected: 4), unsupported: 1" in result.output
    assert (out_dir / "stage1" / "inventory.json").is_file()
    assert (out_dir / "stage1" / "inventory_summary.md").is_file()
