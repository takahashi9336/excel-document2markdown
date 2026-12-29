"""Tests verifying the synthetic dummy Excel suite covers all target grid-paper edge cases."""

from __future__ import annotations

import zipfile

from lxml import etree
from openpyxl import load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock

from excel_doc2md.utils.colors import (
    classify_fill_color,
    classify_font_color,
    resolve_openpyxl_color,
)

_XDR_NS = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def test_dummy_suite_files_exist(dummy_suite) -> None:
    assert dummy_suite.main_xlsx.is_file()
    assert dummy_suite.macro_xlsm.is_file()
    assert dummy_suite.legacy_xls.is_file()
    assert dummy_suite.lock_file.is_file()


def test_main_workbook_sheets_and_visibility(dummy_suite) -> None:
    wb = load_workbook(dummy_suite.main_xlsx, data_only=False)
    try:
        assert wb.sheetnames == dummy_suite.expected_sheet_names
        assert wb["表紙"].sheet_state == "visible"
        assert wb["旧設計メモ_非表示"].sheet_state == "hidden"
        assert wb["内部管理_超非表示"].sheet_state == "veryHidden"
    finally:
        wb.close()


def test_hybrid_sheet_rich_text_strikethrough_and_semantic_styles(dummy_suite) -> None:
    wb_rich = load_workbook(dummy_suite.main_xlsx, data_only=True, rich_text=True)
    wb_formula = load_workbook(dummy_suite.main_xlsx, data_only=False)
    try:
        ws = wb_rich["画面詳細仕様_受注登録"]
        ws_f = wb_formula["画面詳細仕様_受注登録"]

        # Garbage formatting cell at row 1200 expands max_row
        assert ws.max_row >= 1200
        assert ws.cell(row=1200, column=28).value is None

        # Merged cells exist (grid-paper layout)
        assert len(ws.merged_cells.ranges) >= 20

        # Zero-padded code preserved as string
        assert ws["B13"].value == "0001"

        # Partial bold rich text in D13
        val_d13 = ws["D13"].value
        assert isinstance(val_d13, CellRichText)
        bold_blocks = [b for b in val_d13 if isinstance(b, TextBlock) and b.font.b]
        assert any("受注番号" in b.text for b in bold_blocks)

        # Partial red rich text in Q13
        val_q13 = ws["Q13"].value
        assert isinstance(val_q13, CellRichText)
        red_blocks = [
            b
            for b in val_q13
            if isinstance(b, TextBlock)
            and classify_font_color(resolve_openpyxl_color(b.font.color)) == "red"
        ]
        assert any("ERR-404" in b.text for b in red_blocks)

        # Partial rich-text strikethrough in Q14
        val_q14 = ws["Q14"].value
        assert isinstance(val_q14, CellRichText)
        struck_blocks = [b.text for b in val_q14 if isinstance(b, TextBlock) and b.font.strike]
        active_blocks = [b.text for b in val_q14 if isinstance(b, TextBlock) and not b.font.strike]
        assert any("旧仕様: 30日保持" in t for t in struck_blocks)
        assert any("新仕様: 90日保持" in t for t in active_blocks)

        # Whole-cell strikethrough in row 15
        assert ws["D15"].font.strike is True
        assert "OLD_FAX_NO" in str(ws["D15"].value)

        # Semantic fill/font/indent checks on row 16 (gray muted + yellow highlight + indent=2)
        assert ws["D16"].alignment.indent == 2
        assert classify_font_color(resolve_openpyxl_color(ws["D16"].font.color)) == "muted"
        assert classify_fill_color(resolve_openpyxl_color(ws["D16"].fill.fgColor)) == "muted"
        assert classify_fill_color(resolve_openpyxl_color(ws["Q16"].fill.fgColor)) == "highlight"

        # Cell comment present on Q14
        assert ws["Q14"].comment is not None
        assert "ERR-002" in ws["Q14"].comment.text

        # Cached formula (M17 -> 1500) vs uncached formula (Q17 -> None in data_only=True)
        assert ws["M17"].value == 1500
        assert ws_f["M17"].value == "=1000+500"
        assert ws["Q17"].value is None
        assert str(ws_f["Q17"].value).startswith("=CONCAT")
    finally:
        wb_rich.close()
        wb_formula.close()


def test_drawingml_shapes_groups_connectors_and_shape_strikethrough(dummy_suite) -> None:
    ns = {"xdr": _XDR_NS, "a": _A_NS}
    with zipfile.ZipFile(dummy_suite.main_xlsx, "r") as zf:
        names = set(zf.namelist())
        assert "xl/drawings/drawing1.xml" in names
        assert "xl/drawings/drawing2.xml" in names
        assert "xl/worksheets/_rels/sheet3.xml.rels" in names
        assert "xl/worksheets/_rels/sheet5.xml.rels" in names

        # Hybrid sheet drawing1.xml: callout + group shape + in-shape strikethrough + connector
        d1 = etree.fromstring(zf.read("xl/drawings/drawing1.xml"))
        assert len(d1.xpath(".//xdr:grpSp", namespaces=ns)) == 1
        assert len(d1.xpath(".//xdr:cxnSp", namespaces=ns)) == 1
        all_texts = "".join(d1.xpath(".//a:t/text()", namespaces=ns))
        assert "BATCH_IMPORT_01" in all_texts
        assert "CHK_ORD_01" in all_texts
        assert "COMMIT_ORD_02" in all_texts

        struck_runs = d1.xpath(".//a:r[a:rPr[@strike='sngStrike']]/a:t/text()", namespaces=ns)
        assert any("旧仮登録ステップ" in t for t in struck_runs)

        # Diagram-heavy sheet drawing2.xml: 5 screen shapes + 1 group (with 1 shape) + 3 connectors
        d2 = etree.fromstring(zf.read("xl/drawings/drawing2.xml"))
        assert len(d2.xpath(".//xdr:sp", namespaces=ns)) == 6
        assert len(d2.xpath(".//xdr:cxnSp", namespaces=ns)) == 3
        assert len(d2.xpath(".//xdr:grpSp", namespaces=ns)) == 1


def test_macro_enabled_xlsm_readable(dummy_suite) -> None:
    wb = load_workbook(dummy_suite.macro_xlsm, data_only=True)
    try:
        assert wb.sheetnames == ["バッチ処理仕様"]
        assert wb["バッチ処理仕様"]["B5"].value == "BAT_ORD_DAILY"
    finally:
        wb.close()
