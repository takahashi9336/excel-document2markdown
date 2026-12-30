"""Generate synthetic Japanese grid-paper (Excel方眼紙) dummy workbooks for testing.

This script creates 100% synthetic system design workbooks covering real-world
edge cases without using any confidential documents:
  - Extreme grid-paper merged cells & nested multi-row headers
  - Excessive empty rows/cols & far-away empty formatting garbage (row 1200)
  - Whole-cell strikethrough, partial rich-text strikethrough, and in-shape strikethrough
  - Semantic styling: bold headers, large heading font, partial bold, red/blue/muted
    font colors (including partial rich-text red), yellow highlight fill, grayed-out
    muted row, and left cell indentation hierarchy
  - Real DrawingML XML AutoShapes, Group Shapes, and Connectors
  - Cell comments, cached & uncached formulas, zero-padded codes, dates, multiline
    Markdown-sensitive characters (|, #, *), and Stage 4 verification identifiers
  - Mixed sheet types: cover/revision (exclude), text_table, hybrid, diagram_heavy,
    hidden, veryHidden, and empty
  - Macro-enabled .xlsm workbook, unsupported .xls placeholder, and ~$ lock file

Usage:
    uv run python scripts/generate_dummy_excel.py --output workspace/input
"""

from __future__ import annotations

import argparse
import datetime
import io
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from lxml import etree
from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

_MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
_DRAWING_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"
)
_DRAWING_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.drawing+xml"

_THIN_SIDE = Side(style="thin", color="808080")
_THIN_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE)

_FILL_HEADER = PatternFill(fill_type="solid", fgColor="D9E1F2")  # Light blue header
_FILL_HIGHLIGHT = PatternFill(fill_type="solid", fgColor="FFFF99")  # Yellow highlight (TBD)
_FILL_MUTED = PatternFill(fill_type="solid", fgColor="D9D9D9")  # Gray muted/disabled
_FILL_GARBAGE = PatternFill(fill_type="solid", fgColor="F2F2F2")  # Empty formatted garbage

_FONT_TITLE = Font(name="Meiryo", size=16, bold=True)
_FONT_SECTION = Font(name="Meiryo", size=13, bold=True)
_FONT_HEADER = Font(name="Meiryo", size=10, bold=True)
_FONT_NORMAL = Font(name="Meiryo", size=10)
_FONT_BOLD = Font(name="Meiryo", size=10, bold=True)
_FONT_RED = Font(name="Meiryo", size=10, color="CC0000")
_FONT_BLUE = Font(name="Meiryo", size=10, color="0055CC")
_FONT_MUTED = Font(name="Meiryo", size=10, color="808080")
_FONT_STRIKE = Font(name="Meiryo", size=10, strike=True)


@dataclass
class DummySuiteResult:
    """Paths and ground-truth expectations for the generated dummy Excel suite."""

    output_dir: Path
    main_xlsx: Path
    macro_xlsm: Path
    legacy_xls: Path
    lock_file: Path
    expected_sheet_names: list[str] = field(default_factory=list)
    expected_identifiers: list[str] = field(default_factory=list)
    expected_excluded_strikethroughs: list[str] = field(default_factory=list)


def _setup_grid_paper(ws: Worksheet, cols: int = 30) -> None:
    """Configure narrow grid-paper columns (width ~2.5 chars) mimicking Japanese specs."""
    for col_idx in range(1, cols + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = 2.8


def _merge_and_write(
    ws: Worksheet,
    start_row: int,
    start_col: int,
    end_row: int,
    end_col: int,
    value: object,
    *,
    font: Font | None = None,
    fill: PatternFill | None = None,
    alignment: Alignment | None = None,
    border: Border | None = _THIN_BORDER,
    number_format: str | None = None,
) -> None:
    """Merge a grid-paper region, assign value to top-left cell, and apply borders/styles."""
    if start_row != end_row or start_col != end_col:
        ws.merge_cells(
            start_row=start_row,
            start_column=start_col,
            end_row=end_row,
            end_column=end_col,
        )
    top_left = ws.cell(row=start_row, column=start_col)
    top_left.value = value
    if font is not None:
        top_left.font = font
    if alignment is not None:
        top_left.alignment = alignment
    if number_format is not None:
        top_left.number_format = number_format

    for r in range(start_row, end_row + 1):
        for c in range(start_col, end_col + 1):
            cell = ws.cell(row=r, column=c)
            if fill is not None:
                cell.fill = fill
            if border is not None:
                cell.border = border


def _build_cover_sheet(ws: Worksheet) -> None:
    ws.title = "表紙"
    _setup_grid_paper(ws, cols=20)
    _merge_and_write(
        ws,
        4,
        3,
        6,
        18,
        "受注管理システム 詳細設計書（ダミー）",
        font=_FONT_TITLE,
        alignment=Alignment(horizontal="center", vertical="center"),
        border=None,
    )
    _merge_and_write(ws, 9, 5, 9, 14, "文書番号: DOC-DUMMY-001", font=_FONT_NORMAL, border=None)
    _merge_and_write(ws, 10, 5, 10, 14, "作成日: 2026/04/01", font=_FONT_NORMAL, border=None)


def _build_revision_sheet(ws: Worksheet) -> None:
    ws.title = "改版履歴"
    _setup_grid_paper(ws, cols=20)
    _merge_and_write(ws, 2, 2, 2, 4, "版数", font=_FONT_HEADER, fill=_FILL_HEADER)
    _merge_and_write(ws, 2, 5, 2, 8, "更新日", font=_FONT_HEADER, fill=_FILL_HEADER)
    _merge_and_write(ws, 2, 9, 2, 18, "変更内容", font=_FONT_HEADER, fill=_FILL_HEADER)
    _merge_and_write(ws, 3, 2, 3, 4, "1.0", font=_FONT_NORMAL)
    _merge_and_write(ws, 3, 5, 3, 8, "2026/04/01", font=_FONT_NORMAL)
    _merge_and_write(ws, 3, 9, 3, 18, "初版作成（テスト用合成データ）", font=_FONT_NORMAL)


def _build_hybrid_screen_spec_sheet(ws: Worksheet) -> None:
    """Build an evil grid-paper hybrid sheet with styling, strikethrough, comments, formulas."""
    ws.title = "画面詳細仕様_受注登録"
    _setup_grid_paper(ws, cols=30)

    # Large title header with leading blank row/col padding
    _merge_and_write(
        ws,
        2,
        2,
        3,
        25,
        "1. 受注登録画面 詳細仕様 (SCR_ORD_010)",
        font=_FONT_TITLE,
        border=None,
    )

    # Key-value summary block with irregular merges and blue emphasis
    _merge_and_write(ws, 5, 2, 5, 6, "画面ID", font=_FONT_HEADER, fill=_FILL_HEADER)
    _merge_and_write(ws, 5, 7, 5, 13, "SCR_ORD_010", font=_FONT_BOLD)
    _merge_and_write(ws, 5, 14, 5, 18, "対象API", font=_FONT_HEADER, fill=_FILL_HEADER)
    _merge_and_write(ws, 5, 19, 5, 25, "/api/v1/orders", font=_FONT_BLUE)

    # Intentionally leave 4 empty rows (rows 6..9) to test consecutive empty-row compression
    _merge_and_write(
        ws,
        10,
        2,
        10,
        25,
        "1.1 入力項目一覧 (TBL_ORDER_HEADER)",
        font=_FONT_SECTION,
        border=None,
    )

    # Nested 2-row table header (rowspan + colspan mix)
    _merge_and_write(ws, 11, 2, 12, 3, "No", font=_FONT_HEADER, fill=_FILL_HEADER)
    _merge_and_write(ws, 11, 4, 12, 9, "項目名", font=_FONT_HEADER, fill=_FILL_HEADER)
    _merge_and_write(ws, 11, 10, 11, 16, "属性定義", font=_FONT_HEADER, fill=_FILL_HEADER)
    _merge_and_write(ws, 12, 10, 12, 12, "型", font=_FONT_HEADER, fill=_FILL_HEADER)
    _merge_and_write(ws, 12, 13, 12, 14, "桁数", font=_FONT_HEADER, fill=_FILL_HEADER)
    _merge_and_write(ws, 12, 15, 12, 16, "必須", font=_FONT_HEADER, fill=_FILL_HEADER)
    _merge_and_write(ws, 11, 17, 12, 25, "仕様・備考", font=_FONT_HEADER, fill=_FILL_HEADER)

    # Row 13: Partial bold + partial red rich text + zero-padded code + Markdown special chars
    _merge_and_write(ws, 13, 2, 13, 3, "0001", font=_FONT_NORMAL, number_format="@")
    rich_item_name = CellRichText(
        TextBlock(InlineFont(rFont="Meiryo", sz=10, b=True), "受注番号"),
        TextBlock(InlineFont(rFont="Meiryo", sz=10), " (ORDER_NO)"),
    )
    _merge_and_write(ws, 13, 4, 13, 9, rich_item_name)
    _merge_and_write(ws, 13, 10, 13, 12, "VARCHAR", font=_FONT_NORMAL)
    _merge_and_write(ws, 13, 13, 13, 14, "16桁", font=_FONT_NORMAL)
    _merge_and_write(ws, 13, 15, 13, 16, "必須", font=_FONT_RED)
    rich_note = CellRichText(
        TextBlock(
            InlineFont(rFont="Meiryo", sz=10),
            "形式: ORD-YYYYMMDD-NNNN\n記号例: A|B #1 *注記 ",
        ),
        TextBlock(
            InlineFont(rFont="Meiryo", sz=10, color="CC0000"),
            "※重複登録不可 (ERR-404)",
        ),
    )
    _merge_and_write(
        ws,
        13,
        17,
        13,
        25,
        rich_note,
        alignment=Alignment(wrap_text=True),
    )

    # Row 14: Partial rich-text strikethrough (old spec struck, new spec active) + cell comment
    _merge_and_write(ws, 14, 2, 14, 3, "0002", font=_FONT_NORMAL, number_format="@")
    _merge_and_write(
        ws,
        14,
        4,
        14,
        9,
        "保持期間 (RETENTION_DAYS)",
        font=_FONT_NORMAL,
        alignment=Alignment(indent=1),
    )
    _merge_and_write(ws, 14, 10, 14, 12, "INT", font=_FONT_NORMAL)
    _merge_and_write(ws, 14, 13, 14, 14, "3", font=_FONT_NORMAL)
    _merge_and_write(ws, 14, 15, 14, 16, "任意", font=_FONT_NORMAL)
    rich_strike_partial = CellRichText(
        TextBlock(InlineFont(rFont="Meiryo", sz=10, strike=True), "旧仕様: 30日保持 "),
        TextBlock(InlineFont(rFont="Meiryo", sz=10), "新仕様: 90日保持"),
    )
    _merge_and_write(ws, 14, 17, 14, 25, rich_strike_partial)
    ws["Q14"].comment = Comment(
        "レビュー指摘: エラーコード ERR-002 の条件を仕様へ反映済み",
        "DummyReviewer",
    )

    # Row 15: Whole-cell strikethrough (completely deprecated entry)
    _merge_and_write(ws, 15, 2, 15, 3, "0003", font=_FONT_STRIKE, number_format="@")
    _merge_and_write(ws, 15, 4, 15, 9, "廃止項目_FAX番号 (OLD_FAX_NO)", font=_FONT_STRIKE)
    _merge_and_write(ws, 15, 10, 15, 12, "CHAR", font=_FONT_STRIKE)
    _merge_and_write(ws, 15, 13, 15, 14, "12", font=_FONT_STRIKE)
    _merge_and_write(ws, 15, 15, 15, 16, "任意", font=_FONT_STRIKE)
    _merge_and_write(ws, 15, 17, 15, 25, "旧FAX連携用（2025年廃止済）", font=_FONT_STRIKE)

    # Row 16: Grayed-out muted row + yellow highlight TBD cell + deeper indent (indent=2)
    _merge_and_write(
        ws, 16, 2, 16, 3, "0004", font=_FONT_MUTED, fill=_FILL_MUTED, number_format="@"
    )
    _merge_and_write(
        ws,
        16,
        4,
        16,
        9,
        "旧管理コード (LEGACY_CD)",
        font=_FONT_MUTED,
        fill=_FILL_MUTED,
        alignment=Alignment(indent=2),
    )
    _merge_and_write(ws, 16, 10, 16, 12, "CHAR", font=_FONT_MUTED, fill=_FILL_MUTED)
    _merge_and_write(ws, 16, 13, 16, 14, "8", font=_FONT_MUTED, fill=_FILL_MUTED)
    _merge_and_write(ws, 16, 15, 16, 16, "非活性", font=_FONT_MUTED, fill=_FILL_MUTED)
    _merge_and_write(
        ws,
        16,
        17,
        16,
        25,
        "画面非活性（移行完了後に削除予定・要確認）",
        font=_FONT_NORMAL,
        fill=_FILL_HIGHLIGHT,
    )

    # Row 17: Date formatting + cached formula + uncached formula
    _merge_and_write(ws, 17, 2, 17, 3, "0005", font=_FONT_NORMAL, number_format="@")
    _merge_and_write(ws, 17, 4, 17, 9, "適用開始日 / 基準金額", font=_FONT_NORMAL)
    _merge_and_write(
        ws,
        17,
        10,
        17,
        12,
        datetime.date(2026, 4, 1),
        font=_FONT_NORMAL,
        number_format="yyyy/mm/dd",
    )
    # Cached formula cell (Q17 gets <v>1500</v> injected in OOXML post-processing)
    _merge_and_write(ws, 17, 13, 17, 16, "=1000+500", font=_FONT_NORMAL)
    # Uncached formula cell (intentionally left without cached <v>)
    _merge_and_write(ws, 17, 17, 17, 25, '=CONCAT("ORDER-", "SPEC")', font=_FONT_NORMAL)

    # Garbage empty formatted cells far away (row 1200, col 28) to test trimming
    garbage_cell = ws.cell(row=1200, column=28)
    garbage_cell.fill = _FILL_GARBAGE
    garbage_cell.border = _THIN_BORDER


def _build_table_def_sheet(ws: Worksheet) -> None:
    """Build a clean text_table grid-paper sheet."""
    ws.title = "テーブル定義_受注"
    _setup_grid_paper(ws, cols=24)

    _merge_and_write(
        ws, 2, 2, 2, 22, "テーブル物理名: TBL_ORDER_DETAIL", font=_FONT_SECTION, border=None
    )
    _merge_and_write(ws, 4, 2, 4, 7, "カラム名", font=_FONT_HEADER, fill=_FILL_HEADER)
    _merge_and_write(ws, 4, 8, 4, 11, "データ型", font=_FONT_HEADER, fill=_FILL_HEADER)
    _merge_and_write(ws, 4, 12, 4, 13, "PK", font=_FONT_HEADER, fill=_FILL_HEADER)
    _merge_and_write(ws, 4, 14, 4, 22, "説明", font=_FONT_HEADER, fill=_FILL_HEADER)

    rows = [
        ("ORDER_DETAIL_ID", "BIGINT", "○", "受注明細ID（自動採番）", 0),
        ("ORDER_NO", "VARCHAR(16)", "", "受注番号（TBL_ORDER_HEADER参照）", 1),
        ("UNIT_PRICE", "DECIMAL(10,2)", "", "単価（税抜）", 1),
        ("TAX_RATE", "DECIMAL(4,2)", "", "適用税率（例: 0.10）", 2),
    ]
    for idx, (col_name, dtype, pk, desc, indent) in enumerate(rows, start=5):
        _merge_and_write(
            ws, idx, 2, idx, 7, col_name, font=_FONT_NORMAL, alignment=Alignment(indent=indent)
        )
        _merge_and_write(ws, idx, 8, idx, 11, dtype, font=_FONT_NORMAL)
        _merge_and_write(ws, idx, 12, idx, 13, pk, font=_FONT_BOLD)
        _merge_and_write(ws, idx, 14, idx, 22, desc, font=_FONT_NORMAL)


def _build_diagram_heavy_sheet(ws: Worksheet) -> None:
    """Build a diagram_heavy sheet with minimal cell text and many DrawingML shapes."""
    ws.title = "画面遷移図"
    _setup_grid_paper(ws, cols=24)
    _merge_and_write(
        ws,
        2,
        2,
        2,
        16,
        "受注管理システム 画面遷移図",
        font=_FONT_TITLE,
        border=None,
    )


def _build_hidden_sheets(wb: Workbook) -> None:
    ws_hidden = wb.create_sheet("旧設計メモ_非表示")
    ws_hidden["B2"] = "非表示シート内のメモ（除外対象）"
    ws_hidden.sheet_state = "hidden"

    ws_very_hidden = wb.create_sheet("内部管理_超非表示")
    ws_very_hidden["B2"] = "veryHiddenシート内の管理情報（除外対象）"
    ws_very_hidden.sheet_state = "veryHidden"

    ws_empty = wb.create_sheet("空シート")
    # Only border formatting on empty cells -> should be classified as empty
    ws_empty["C5"].border = _THIN_BORDER
    ws_empty["D10"].fill = _FILL_GARBAGE


def _drawing_xml_hybrid() -> bytes:
    """Return DrawingML XML for 画面詳細仕様_受注登録 (picture + callout + group + connector)."""
    xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <!-- Embedded screen mockup image placed in blank band between row 5 and row 10 -->
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>15</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:pic>
      <xdr:nvPicPr>
        <xdr:cNvPr id="701" name="画面イメージ_受注登録"
                   descr="受注登録画面レイアウト（ダミーPNG）"/>
        <xdr:cNvPicPr/>
      </xdr:nvPicPr>
      <xdr:blipFill>
        <a:blip r:embed="rId1"/>
        <a:stretch><a:fillRect/></a:stretch>
      </xdr:blipFill>
      <xdr:spPr/>
    </xdr:pic>
    <xdr:clientData/>
  </xdr:twoCellAnchor>

  <!-- Embedded image placed directly inside a table cell (row 14, cols 17..25 = 仕様・備考) -->
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>16</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>13</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>24</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>13</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:pic>
      <xdr:nvPicPr>
        <xdr:cNvPr id="702" name="Picture 99" descr="IMG_INTERNAL_UUID_9999"/>
        <xdr:cNvPicPr/>
      </xdr:nvPicPr>
      <xdr:blipFill>
        <a:blip r:embed="rId2"/>
        <a:stretch><a:fillRect/></a:stretch>
      </xdr:blipFill>
      <xdr:spPr/>
    </xdr:pic>
    <xdr:clientData/>
  </xdr:twoCellAnchor>

  <!-- Standalone callout/textbox shape -->
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>16</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>18</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>24</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>21</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:sp>
      <xdr:nvSpPr>
        <xdr:cNvPr id="101" name="注記吹き出し1"/>
        <xdr:cNvSpPr txBox="1"/>
      </xdr:nvSpPr>
      <xdr:spPr/>
      <xdr:txBody>
        <a:bodyPr/>
        <a:lstStyle/>
        <a:p>
          <a:r>
            <a:rPr lang="ja-JP"/>
            <a:t>※バッチ連携 (BATCH_IMPORT_01) 時は採番せず連携元番号を保持する</a:t>
          </a:r>
        </a:p>
      </xdr:txBody>
    </xdr:sp>
    <xdr:clientData/>
  </xdr:twoCellAnchor>

  <!-- Grouped shape containing 2 child shapes, one with in-shape strikethrough -->
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>19</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>14</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>24</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:grpSp>
      <xdr:nvGrpSpPr>
        <xdr:cNvPr id="200" name="承認フローグループ"/>
        <xdr:cNvGrpSpPr/>
      </xdr:nvGrpSpPr>
      <xdr:grpSpPr/>
      <xdr:sp>
        <xdr:nvSpPr>
          <xdr:cNvPr id="201" name="ステップ1"/>
          <xdr:cNvSpPr/>
        </xdr:nvSpPr>
        <xdr:spPr/>
        <xdr:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p>
            <a:r><a:rPr lang="ja-JP"/><a:t>入力チェック (CHK_ORD_01)</a:t></a:r>
          </a:p>
        </xdr:txBody>
      </xdr:sp>
      <xdr:sp>
        <xdr:nvSpPr>
          <xdr:cNvPr id="202" name="ステップ2"/>
          <xdr:cNvSpPr/>
        </xdr:nvSpPr>
        <xdr:spPr/>
        <xdr:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p>
            <a:r><a:rPr lang="ja-JP" strike="sngStrike"/><a:t>旧仮登録ステップ </a:t></a:r>
            <a:r><a:rPr lang="ja-JP"/><a:t>即時確定登録 (COMMIT_ORD_02)</a:t></a:r>
          </a:p>
        </xdr:txBody>
      </xdr:sp>
    </xdr:grpSp>
    <xdr:clientData/>
  </xdr:twoCellAnchor>

  <!-- Connector arrow -->
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>14</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>20</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>16</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>20</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:cxnSp>
      <xdr:nvCxnSpPr>
        <xdr:cNvPr id="301" name="接続線1"/>
        <xdr:cNvCxnSpPr/>
      </xdr:nvCxnSpPr>
      <xdr:spPr/>
    </xdr:cxnSp>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>
"""
    return xml.encode("utf-8")


def _drawing_xml_diagram_heavy() -> bytes:
    """Return valid DrawingML XML for 画面遷移図 (6 shapes + 1 group + 3 connectors)."""
    nodes = [
        (401, "ログイン画面", "SCR_LOGIN\nログイン画面", 2, 4, 6, 6),
        (402, "メインメニュー", "SCR_MENU\nメインメニュー", 9, 4, 13, 6),
        (403, "受注登録画面", "SCR_ORD_010\n受注登録画面", 16, 4, 20, 6),
        (404, "受注完了画面", "SCR_ORD_020\n受注完了画面", 16, 9, 20, 11),
        (405, "エラー画面", "SCR_ERR_001\n共通エラー画面", 9, 9, 13, 11),
    ]
    parts: list[str] = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"'
        ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">',
    ]
    for shape_id, name, text, c1, r1, c2, r2 in nodes:
        p_xml = "".join(
            f'<a:p><a:r><a:rPr lang="ja-JP"/><a:t>{line}</a:t></a:r></a:p>'
            for line in text.split("\n")
        )
        parts.append(
            f"""  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>{c1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{r1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>{c2}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{r2}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:sp>
      <xdr:nvSpPr><xdr:cNvPr id="{shape_id}" name="{name}"/><xdr:cNvSpPr/></xdr:nvSpPr>
      <xdr:spPr/>
      <xdr:txBody><a:bodyPr/><a:lstStyle/>{p_xml}</xdr:txBody>
    </xdr:sp>
    <xdr:clientData/>
  </xdr:twoCellAnchor>"""
        )

    # Add connectors between screens
    connectors = [(501, 6, 5, 9, 5), (502, 13, 5, 16, 5), (503, 18, 6, 18, 9)]
    for cid, c1, r1, c2, r2 in connectors:
        parts.append(
            f"""  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>{c1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{r1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>{c2}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{r2}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:cxnSp>
      <xdr:nvCxnSpPr><xdr:cNvPr id="{cid}" name="遷移矢印_{cid}"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>
      <xdr:spPr/>
    </xdr:cxnSp>
    <xdr:clientData/>
  </xdr:twoCellAnchor>"""
        )

    # Add a legend group shape
    parts.append(
        """  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>12</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:grpSp>
      <xdr:nvGrpSpPr><xdr:cNvPr id="600" name="凡例グループ"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>
      <xdr:grpSpPr/>
      <xdr:sp>
        <xdr:nvSpPr><xdr:cNvPr id="601" name="凡例ラベル"/><xdr:cNvSpPr/></xdr:nvSpPr>
        <xdr:spPr/>
        <xdr:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="ja-JP"/><a:t>凡例: 実線=正常遷移</a:t></a:r></a:p>
        </xdr:txBody>
      </xdr:sp>
    </xdr:grpSp>
    <xdr:clientData/>
  </xdr:twoCellAnchor>"""
    )

    parts.append("</xdr:wsDr>")
    return "\n".join(parts).encode("utf-8")


def _inject_cached_formula_value(sheet_xml: bytes, cell_ref: str, cached_value: str) -> bytes:
    """Inject a <v> cached result element into a formula cell in worksheet XML."""
    root = etree.fromstring(sheet_xml)
    ns = {"m": _MAIN_NS}
    cell_el = root.find(f".//m:c[@r='{cell_ref}']", namespaces=ns)
    if cell_el is not None:
        v_el = cell_el.find("m:v", namespaces=ns)
        if v_el is None:
            v_el = etree.SubElement(cell_el, f"{{{_MAIN_NS}}}v")
        v_el.text = cached_value
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _attach_drawing_to_sheet(
    zip_entries: dict[str, bytes],
    sheet_path: str,
    drawing_path: str,
    drawing_xml: bytes,
) -> None:
    """Attach a DrawingML XML part cleanly to a worksheet inside an in-memory OOXML package."""
    zip_entries[drawing_path] = drawing_xml

    sheet_dir, sheet_filename = sheet_path.rsplit("/", 1)
    rels_path = f"{sheet_dir}/_rels/{sheet_filename}.rels"

    if rels_path in zip_entries:
        rels_root = etree.fromstring(zip_entries[rels_path])
    else:
        rels_root = etree.Element(f"{{{_PKG_REL_NS}}}Relationships")

    existing_ids = {el.get("Id", "") for el in rels_root}
    next_num = 1
    while f"rId{next_num}" in existing_ids:
        next_num += 1
    new_rid = f"rId{next_num}"

    drawing_filename = drawing_path.rsplit("/", 1)[1]
    rel_el = etree.SubElement(rels_root, f"{{{_PKG_REL_NS}}}Relationship")
    rel_el.set("Id", new_rid)
    rel_el.set("Type", _DRAWING_REL_TYPE)
    rel_el.set("Target", f"../drawings/{drawing_filename}")
    zip_entries[rels_path] = etree.tostring(
        rels_root, xml_declaration=True, encoding="UTF-8", standalone=True
    )

    # Insert <drawing r:id="..."/> into worksheet XML before <legacyDrawing> or <extLst>
    sheet_root = etree.fromstring(zip_entries[sheet_path])
    drawing_el = etree.Element(f"{{{_MAIN_NS}}}drawing")
    drawing_el.set(f"{{{_REL_NS}}}id", new_rid)

    insert_idx = len(sheet_root)
    for idx, child in enumerate(sheet_root):
        local = etree.QName(child).localname
        if local in {"legacyDrawing", "legacyDrawingHF", "picture", "extLst"}:
            insert_idx = idx
            break
    sheet_root.insert(insert_idx, drawing_el)
    zip_entries[sheet_path] = etree.tostring(
        sheet_root, xml_declaration=True, encoding="UTF-8", standalone=True
    )

    # Register drawing part in [Content_Types].xml
    ct_root = etree.fromstring(zip_entries["[Content_Types].xml"])
    part_name = f"/{drawing_path}"
    already = any(el.get("PartName") == part_name for el in ct_root)
    if not already:
        override = etree.SubElement(ct_root, f"{{{_CT_NS}}}Override")
        override.set("PartName", part_name)
        override.set("ContentType", _DRAWING_CONTENT_TYPE)
        zip_entries["[Content_Types].xml"] = etree.tostring(
            ct_root, xml_declaration=True, encoding="UTF-8", standalone=True
        )


_DUMMY_PNG_BYTES = (
    b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01"
    b"\x08\x04\x00\x00\x00\xb5\x1c\x0c\x02\x00\x00\x00\x0bIDATx\xdac\xfc"
    b"\xff\x1f\x00\x03\x03\x02\x00\xeeW\xd9\x99\x00\x00\x00\x00IEND\xaeB`\x82"
)
_IMAGE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"


def _patch_ooxml_zip(
    xlsx_path: Path,
    *,
    drawings: dict[str, tuple[str, bytes]] | None = None,
    drawing_media: dict[str, list[tuple[str, str, bytes]]] | None = None,
    cached_formulas: dict[str, list[tuple[str, str]]] | None = None,
    as_xlsm: bool = False,
) -> None:
    """Post-process an openpyxl-saved workbook ZIP to add drawings, media, or xlsm CT."""
    with zipfile.ZipFile(xlsx_path, "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}

    if cached_formulas:
        for sheet_path, items in cached_formulas.items():
            if sheet_path in entries:
                xml_bytes = entries[sheet_path]
                for cell_ref, val in items:
                    xml_bytes = _inject_cached_formula_value(xml_bytes, cell_ref, val)
                entries[sheet_path] = xml_bytes

    if drawings:
        for sheet_path, (drawing_path, drawing_xml) in drawings.items():
            if sheet_path in entries:
                _attach_drawing_to_sheet(entries, sheet_path, drawing_path, drawing_xml)

    if drawing_media:
        ct_root = etree.fromstring(entries["[Content_Types].xml"])
        has_png_default = any(
            el.get("Extension") == "png" for el in ct_root if el.tag.endswith("Default")
        )
        for drawing_path, media_items in drawing_media.items():
            d_dir, d_file = drawing_path.rsplit("/", 1)
            d_rels_path = f"{d_dir}/_rels/{d_file}.rels"
            rels_root = etree.Element(f"{{{_PKG_REL_NS}}}Relationships")
            for rid, media_filename, raw_bytes in media_items:
                entries[f"xl/media/{media_filename}"] = raw_bytes
                rel_el = etree.SubElement(rels_root, f"{{{_PKG_REL_NS}}}Relationship")
                rel_el.set("Id", rid)
                rel_el.set("Type", _IMAGE_REL_TYPE)
                rel_el.set("Target", f"../media/{media_filename}")
            entries[d_rels_path] = etree.tostring(
                rels_root, xml_declaration=True, encoding="UTF-8", standalone=True
            )
        if not has_png_default:
            default_el = etree.SubElement(ct_root, f"{{{_CT_NS}}}Default")
            default_el.set("Extension", "png")
            default_el.set("ContentType", "image/png")
            entries["[Content_Types].xml"] = etree.tostring(
                ct_root, xml_declaration=True, encoding="UTF-8", standalone=True
            )

    if as_xlsm and "[Content_Types].xml" in entries:
        ct_root = etree.fromstring(entries["[Content_Types].xml"])
        for el in ct_root:
            if el.get("PartName") == "/xl/workbook.xml":
                el.set(
                    "ContentType",
                    "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
                )
        entries["[Content_Types].xml"] = etree.tostring(
            ct_root, xml_declaration=True, encoding="UTF-8", standalone=True
        )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)
    xlsx_path.write_bytes(buf.getvalue())


def _create_main_workbook(path: Path) -> None:
    wb = Workbook()
    ws_cover = wb.active
    assert ws_cover is not None
    _build_cover_sheet(ws_cover)
    _build_revision_sheet(wb.create_sheet())
    _build_hybrid_screen_spec_sheet(wb.create_sheet())
    _build_table_def_sheet(wb.create_sheet())
    _build_diagram_heavy_sheet(wb.create_sheet())
    _build_hidden_sheets(wb)

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)

    _patch_ooxml_zip(
        path,
        drawings={
            "xl/worksheets/sheet3.xml": ("xl/drawings/drawing1.xml", _drawing_xml_hybrid()),
            "xl/worksheets/sheet5.xml": ("xl/drawings/drawing2.xml", _drawing_xml_diagram_heavy()),
        },
        drawing_media={
            "xl/drawings/drawing1.xml": [
                ("rId1", "image1.png", _DUMMY_PNG_BYTES),
                ("rId2", "image2.png", _DUMMY_PNG_BYTES),
            ],
        },
        cached_formulas={
            "xl/worksheets/sheet3.xml": [("M17", "1500")],
        },
    )


def _create_macro_workbook(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "バッチ処理仕様"
    _setup_grid_paper(ws, cols=16)
    _merge_and_write(ws, 2, 2, 2, 14, "日次受注集計バッチ (BAT_ORD_DAILY)", font=_FONT_SECTION)
    _merge_and_write(ws, 4, 2, 4, 5, "処理ID", font=_FONT_HEADER, fill=_FILL_HEADER)
    _merge_and_write(ws, 4, 6, 4, 14, "処理概要", font=_FONT_HEADER, fill=_FILL_HEADER)
    _merge_and_write(ws, 5, 2, 5, 5, "BAT_ORD_DAILY", font=_FONT_NORMAL)
    _merge_and_write(
        ws, 5, 6, 5, 14, "毎日 02:00 に TBL_ORDER_HEADER を集計する", font=_FONT_NORMAL
    )

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    _patch_ooxml_zip(path, as_xlsm=True)


def generate_dummy_suite(output_dir: Path) -> DummySuiteResult:
    """Generate the full dummy Excel test suite under output_dir."""
    output_dir.mkdir(parents=True, exist_ok=True)

    main_xlsx = output_dir / "01_sample_system_spec.xlsx"
    macro_xlsm = output_dir / "02_macro_enabled_spec.xlsm"
    legacy_xls = output_dir / "legacy" / "03_old_format.xls"
    lock_file = output_dir / "~$01_sample_system_spec.xlsx"

    _create_main_workbook(main_xlsx)
    _create_macro_workbook(macro_xlsm)

    legacy_xls.parent.mkdir(parents=True, exist_ok=True)
    legacy_xls.write_bytes(b"DUMMY_LEGACY_XLS_PLACEHOLDER")
    lock_file.write_bytes(b"DUMMY_EXCEL_LOCK_FILE")

    return DummySuiteResult(
        output_dir=output_dir,
        main_xlsx=main_xlsx,
        macro_xlsm=macro_xlsm,
        legacy_xls=legacy_xls,
        lock_file=lock_file,
        expected_sheet_names=[
            "表紙",
            "改版履歴",
            "画面詳細仕様_受注登録",
            "テーブル定義_受注",
            "画面遷移図",
            "旧設計メモ_非表示",
            "内部管理_超非表示",
            "空シート",
        ],
        expected_identifiers=[
            "SCR_ORD_010",
            "/api/v1/orders",
            "TBL_ORDER_HEADER",
            "ORDER_NO",
            "ERR-404",
            "RETENTION_DAYS",
            "ERR-002",
            "LEGACY_CD",
            "BATCH_IMPORT_01",
            "CHK_ORD_01",
            "COMMIT_ORD_02",
            "TBL_ORDER_DETAIL",
            "ORDER_DETAIL_ID",
            "UNIT_PRICE",
            "TAX_RATE",
        ],
        expected_excluded_strikethroughs=[
            "旧仕様: 30日保持 ",
            "廃止項目_FAX番号 (OLD_FAX_NO)",
            "旧FAX連携用（2025年廃止済）",
            "旧仮登録ステップ ",
        ],
    )


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Generate synthetic Japanese grid-paper Excel dummy files for testing."
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("workspace/input"),
        help="Target directory for generated dummy Excel files (default: workspace/input).",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    result = generate_dummy_suite(args.output)
    print(f"Generated dummy suite in: {result.output_dir.resolve()}")
    print(f"  - Main workbook:   {result.main_xlsx.name}")
    print(f"  - Macro workbook:  {result.macro_xlsm.name}")
    print(f"  - Legacy .xls:     {result.legacy_xls.relative_to(result.output_dir)}")
    print(f"  - Lock file:       {result.lock_file.name}")


if __name__ == "__main__":
    main()
