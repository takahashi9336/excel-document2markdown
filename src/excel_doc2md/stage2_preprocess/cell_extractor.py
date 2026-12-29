"""Stage 2 cell extractor: values, formulas, rich-text strikethroughs, comments, and styles."""

from __future__ import annotations

import datetime
import html
from dataclasses import dataclass, field
from typing import Any

from openpyxl.cell.cell import Cell
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.worksheet import Worksheet

from excel_doc2md.config import Stage2Config
from excel_doc2md.models import ExcludedStrikethrough
from excel_doc2md.utils.colors import (
    classify_fill_color,
    classify_font_color,
    resolve_cell_fill_color,
    resolve_openpyxl_color,
)


@dataclass
class ExtractedCell:
    """Normalized active cell data ready for grid compression and HTML rendering."""

    row: int
    col: int
    coord: str
    plain_text: str
    inner_html: str
    is_rich_text: bool = False
    is_bold: bool = False
    font_emphasis: str | None = None
    bg_label: str | None = None
    indent: int = 0
    heading_level: int | None = None
    style_tags: list[str] = field(default_factory=list)


@dataclass
class ExtractedComment:
    """Cell comment/memo extracted from a worksheet."""

    cell_ref: str
    author: str
    text: str


@dataclass
class SheetCellsResult:
    """Complete cell-level extraction result for one worksheet."""

    cells: dict[tuple[int, int], ExtractedCell] = field(default_factory=dict)
    merged_ranges: list[tuple[int, int, int, int]] = field(default_factory=list)
    comments: list[ExtractedComment] = field(default_factory=list)
    excluded_strikethroughs: list[ExcludedStrikethrough] = field(default_factory=list)
    excluded_only_rows: set[int] = field(default_factory=set)
    warnings: list[str] = field(default_factory=list)


def _escape_with_br(text: str) -> str:
    normalized = text.replace("\r\n", "\n").replace("\r", "\n")
    return html.escape(normalized, quote=False).replace("\n", "<br>")


def _format_scalar(value: Any, number_format: str | None) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, datetime.datetime):
        fmt = number_format or ""
        sep = "/" if "/" in fmt else "-"
        if value.hour == 0 and value.minute == 0 and value.second == 0:
            return value.strftime(f"%Y{sep}%m{sep}%d")
        return value.strftime(f"%Y{sep}%m{sep}%d %H:%M:%S")
    if isinstance(value, datetime.date):
        fmt = number_format or ""
        sep = "/" if "/" in fmt else "-"
        return value.strftime(f"%Y{sep}%m{sep}%d")
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return f"{value:g}"
    if isinstance(value, ArrayFormula):
        return (value.text or "").strip()
    return str(value)


def _extract_formula_string(val: Any) -> str | None:
    if isinstance(val, ArrayFormula) and val.text:
        return val.text.strip()
    if isinstance(val, str) and val.startswith("="):
        return val.strip()
    return None


def _render_inline_fragment(
    text: str,
    *,
    bold: bool,
    emphasis: str | None,
) -> str:
    escaped = _escape_with_br(text)
    if bold and emphasis:
        return f'<strong data-emphasis="{html.escape(emphasis, quote=True)}">{escaped}</strong>'
    if bold:
        return f"<strong>{escaped}</strong>"
    if emphasis:
        return f'<span data-emphasis="{html.escape(emphasis, quote=True)}">{escaped}</span>'
    return escaped


def _extract_single_cell(
    cell: Cell,
    formula_cell: Cell | None,
    cfg: Stage2Config,
    excluded: list[ExcludedStrikethrough],
    warnings: list[str],
) -> ExtractedCell | None:
    row = cell.row
    col = cell.column
    assert row is not None and col is not None
    coord = f"{get_column_letter(col)}{row}"
    sem = cfg.semantic_styles

    val = cell.value

    # Fallback to formula string when cached value is missing in data_only=True
    if val is None and formula_cell is not None:
        formula_str = _extract_formula_string(formula_cell.value)
        if formula_str is not None:
            warnings.append(f"uncached_formula:{coord}:{formula_str}")
            if cfg.fallback_to_formula_string:
                val = formula_str
            else:
                return None

    if val is None:
        return None

    # Whole-cell strikethrough check
    if cfg.exclude_strikethrough and cell.font and cell.font.strike:
        raw_plain = str(val) if isinstance(val, CellRichText) else _format_scalar(
            val, cell.number_format
        )
        raw_plain = raw_plain.strip()
        if raw_plain:
            excluded.append(
                ExcludedStrikethrough(source_type="cell", location=coord, text=raw_plain)
            )
        return None

    # Common cell-level style signals
    bg_label: str | None = None
    if sem.enabled and sem.preserve_fill_color:
        fill_rgb = resolve_cell_fill_color(cell.fill)
        bg_label = classify_fill_color(fill_rgb, custom_labels=sem.custom_fill_labels)

    indent = 0
    if sem.enabled and sem.preserve_indent and cell.alignment and cell.alignment.indent:
        indent = int(cell.alignment.indent)

    heading_level: int | None = None
    if (
        sem.enabled
        and sem.detect_font_size_headings
        and cell.font
        and cell.font.size is not None
    ):
        fsize = float(cell.font.size)
        if fsize >= sem.heading_font_size_min_pt + 3.0:
            heading_level = 1
        elif fsize >= sem.heading_font_size_min_pt:
            heading_level = 2

    style_tags: list[str] = []
    if bg_label:
        style_tags.append(f"bg:{bg_label}")
    if indent > 0:
        style_tags.append(f"indent:{indent}")
    if heading_level is not None:
        style_tags.append(f"heading:{heading_level}")

    # Branch 1: Rich-text cell (supports partial strikethrough, partial bold, partial font color)
    if isinstance(val, CellRichText):
        active_plain_parts: list[str] = []
        active_html_parts: list[str] = []
        cell_bold = (
            bool(cell.font and cell.font.bold)
            if (sem.enabled and sem.preserve_bold)
            else False
        )
        cell_emph: str | None = None
        if sem.enabled and sem.preserve_font_color and cell.font and cell.font.color is not None:
            cell_emph = classify_font_color(
                resolve_openpyxl_color(cell.font.color),
                custom_labels=sem.custom_font_labels,
            )

        rich_tags_seen: set[str] = set()
        for item in val:
            if isinstance(item, str):
                if not item:
                    continue
                active_plain_parts.append(item)
                active_html_parts.append(
                    _render_inline_fragment(item, bold=cell_bold, emphasis=cell_emph)
                )
                continue

            if not isinstance(item, TextBlock):
                continue

            text_seg = item.text or ""
            if not text_seg:
                continue

            bfont = item.font
            if cfg.exclude_strikethrough and bfont is not None and bfont.strike:
                excluded.append(
                    ExcludedStrikethrough(
                        source_type="cell_partial",
                        location=coord,
                        text=text_seg,
                    )
                )
                continue

            b_bold = bool(bfont.b) if (sem.enabled and sem.preserve_bold and bfont) else False
            b_emph: str | None = None
            if sem.enabled and sem.preserve_font_color and bfont and bfont.color is not None:
                b_emph = classify_font_color(
                    resolve_openpyxl_color(bfont.color),
                    custom_labels=sem.custom_font_labels,
                )

            if b_bold:
                rich_tags_seen.add("bold")
            if b_emph:
                rich_tags_seen.add(f"font:{b_emph}")

            active_plain_parts.append(text_seg)
            active_html_parts.append(
                _render_inline_fragment(text_seg, bold=b_bold, emphasis=b_emph)
            )

        plain_text = "".join(active_plain_parts).strip()
        if not plain_text:
            return None

        style_tags.extend(sorted(rich_tags_seen))
        inner_html = "".join(active_html_parts).strip()
        return ExtractedCell(
            row=row,
            col=col,
            coord=coord,
            plain_text=plain_text,
            inner_html=inner_html,
            is_rich_text=True,
            is_bold=False,  # Inline <strong> already rendered per TextBlock
            font_emphasis=None,  # Inline <span data-emphasis> already rendered per TextBlock
            bg_label=bg_label,
            indent=indent,
            heading_level=heading_level,
            style_tags=style_tags,
        )

    # Branch 2: Standard scalar / string cell
    plain_text = _format_scalar(val, cell.number_format).strip()
    if not plain_text:
        return None

    is_bold = bool(cell.font and cell.font.bold) if (sem.enabled and sem.preserve_bold) else False
    font_emphasis: str | None = None
    if sem.enabled and sem.preserve_font_color and cell.font and cell.font.color is not None:
        font_emphasis = classify_font_color(
            resolve_openpyxl_color(cell.font.color),
            custom_labels=sem.custom_font_labels,
        )

    if is_bold:
        style_tags.append("bold")
    if font_emphasis:
        style_tags.append(f"font:{font_emphasis}")

    return ExtractedCell(
        row=row,
        col=col,
        coord=coord,
        plain_text=plain_text,
        inner_html=_escape_with_br(plain_text),
        is_rich_text=False,
        is_bold=is_bold,
        font_emphasis=font_emphasis,
        bg_label=bg_label,
        indent=indent,
        heading_level=heading_level,
        style_tags=style_tags,
    )


def extract_sheet_cells(
    ws_values: Worksheet,
    ws_formulas: Worksheet | None,
    cfg: Stage2Config,
) -> SheetCellsResult:
    """Extract normalized cells, merged ranges, comments, and strikethrough logs from a sheet."""
    result = SheetCellsResult()

    # Build set of non-top-left merged coordinates so we never double-read merged slave cells
    merged_slaves: set[tuple[int, int]] = set()
    for mrange in ws_values.merged_cells.ranges:
        result.merged_ranges.append(
            (mrange.min_row, mrange.min_col, mrange.max_row, mrange.max_col)
        )
        for r in range(mrange.min_row, mrange.max_row + 1):
            for c in range(mrange.min_col, mrange.max_col + 1):
                if (r, c) != (mrange.min_row, mrange.min_col):
                    merged_slaves.add((r, c))

    val_cells: dict[tuple[int, int], Cell] = getattr(ws_values, "_cells", {})
    formula_cells: dict[tuple[int, int], Cell] = (
        getattr(ws_formulas, "_cells", {}) if ws_formulas is not None else {}
    )
    all_coords = sorted(set(val_cells.keys()) | set(formula_cells.keys()))

    for coord_tuple in all_coords:
        cell = val_cells.get(coord_tuple)
        f_cell = formula_cells.get(coord_tuple)

        # Collect cell comments (even if cell text itself is empty or struck)
        if cfg.extract_comments:
            comment_obj = (cell.comment if cell is not None else None) or (
                f_cell.comment if f_cell is not None else None
            )
            if comment_obj is not None and (comment_obj.text or "").strip():
                r, c = coord_tuple
                result.comments.append(
                    ExtractedComment(
                        cell_ref=f"{get_column_letter(c)}{r}",
                        author=(comment_obj.author or "").strip(),
                        text=comment_obj.text.strip(),
                    )
                )

        if coord_tuple in merged_slaves:
            continue

        target_cell = cell if cell is not None else f_cell
        if target_cell is None:
            continue

        extracted = _extract_single_cell(
            target_cell,
            f_cell,
            cfg,
            result.excluded_strikethroughs,
            result.warnings,
        )
        if extracted is not None:
            result.cells[coord_tuple] = extracted

    # Record rows that had struck-through cells and zero surviving active cells
    active_rows = {r for r, _ in result.cells}
    for ex in result.excluded_strikethroughs:
        if ex.source_type == "cell":
            digits = "".join(ch for ch in ex.location if ch.isdigit())
            if digits:
                r_num = int(digits)
                if r_num not in active_rows:
                    result.excluded_only_rows.add(r_num)

    return result
