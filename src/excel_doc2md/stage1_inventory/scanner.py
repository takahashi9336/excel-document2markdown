"""Stage 1 recursive workbook scanner and worksheet metrics/style profiler."""

from __future__ import annotations

from collections import Counter
from pathlib import Path
from typing import Any, cast

from openpyxl import load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.worksheet import Worksheet

from excel_doc2md.config import PipelineConfig
from excel_doc2md.models import (
    InventoryReport,
    SheetInventory,
    SheetMetrics,
    SheetVisibility,
    StyleProfile,
    UnsupportedFile,
    WorkbookInventory,
)
from excel_doc2md.stage1_inventory.classifier import classify_sheet
from excel_doc2md.utils.colors import (
    classify_fill_color,
    classify_font_color,
    resolve_cell_fill_color,
    resolve_openpyxl_color,
)
from excel_doc2md.utils.ooxml import SheetDrawingData, extract_workbook_drawings
from excel_doc2md.utils.sanitize import (
    make_indexed_slug,
    sanitize_relative_book_slug,
    sha256_file,
)

_UNSUPPORTED_REASONS: dict[str, str] = {
    ".xls": "legacy_binary_excel",
    ".xlsb": "binary_excel_workbook",
    ".ods": "opendocument_spreadsheet",
}


def _is_non_empty_value(val: Any) -> bool:
    if val is None:
        return False
    if isinstance(val, ArrayFormula):
        return bool((val.text or "").strip())
    if isinstance(val, CellRichText):
        return bool(str(val).strip())
    if isinstance(val, str):
        return bool(val.strip())
    return True


def _is_formula_value(val: Any) -> bool:
    if isinstance(val, ArrayFormula):
        return True
    return isinstance(val, str) and val.startswith("=")


def _normalize_visibility(sheet_state: str | None) -> SheetVisibility:
    if sheet_state == "hidden":
        return "hidden"
    if sheet_state == "veryHidden":
        return "veryHidden"
    return "visible"


def _inspect_worksheet(
    ws: Worksheet,
    drawing_data: SheetDrawingData | None,
    config: PipelineConfig,
) -> tuple[SheetMetrics, StyleProfile]:
    """Collect quantitative metrics and semantic style profile for one worksheet."""
    sem_cfg = config.stage2.semantic_styles
    min_heading_pt = sem_cfg.heading_font_size_min_pt

    non_empty_coords: list[tuple[int, int]] = []
    comments_count = 0
    formulas_count = 0
    hyperlinks_count = 0

    strikethrough_cells = 0
    bold_cells = 0
    indented_cells = 0
    large_font_cells = 0
    font_colors: Counter[str] = Counter()
    fill_colors: Counter[str] = Counter()

    # Iterate sparse cell dict deterministically to avoid scanning empty garbage rows
    raw_cells = getattr(ws, "_cells", {})
    for (row_idx, col_idx), cell in sorted(raw_cells.items()):
        if cell.comment is not None:
            comments_count += 1
        if cell.hyperlink is not None:
            hyperlinks_count += 1

        val = cell.value
        if not _is_non_empty_value(val):
            continue

        non_empty_coords.append((row_idx, col_idx))

        if _is_formula_value(val):
            formulas_count += 1

        # Style profiling on non-empty cells only
        has_strike = bool(cell.font and cell.font.strike)
        has_bold = bool(cell.font and cell.font.bold)
        cell_font_labels: set[str] = set()

        if cell.font and cell.font.color is not None:
            flabel = classify_font_color(
                resolve_openpyxl_color(cell.font.color),
                custom_labels=sem_cfg.custom_font_labels,
            )
            if flabel:
                cell_font_labels.add(flabel)

        if cell.font and cell.font.size is not None and float(cell.font.size) >= min_heading_pt:
            large_font_cells += 1

        if isinstance(val, CellRichText):
            for block in val:
                if not isinstance(block, TextBlock):
                    continue
                bfont = block.font
                if bfont is None:
                    continue
                if bfont.strike:
                    has_strike = True
                if bfont.b:
                    has_bold = True
                if bfont.color is not None:
                    blabel = classify_font_color(
                        resolve_openpyxl_color(bfont.color),
                        custom_labels=sem_cfg.custom_font_labels,
                    )
                    if blabel:
                        cell_font_labels.add(blabel)

        if has_strike:
            strikethrough_cells += 1
        if has_bold:
            bold_cells += 1
        if cell.alignment and (cell.alignment.indent or 0) > 0:
            indented_cells += 1

        for label in cell_font_labels:
            font_colors[label] += 1

        fill_rgb = resolve_cell_fill_color(cell.fill)
        bg_label = classify_fill_color(fill_rgb, custom_labels=sem_cfg.custom_fill_labels)
        if bg_label:
            fill_colors[bg_label] += 1

    # Compute effective used bounding box (ignoring empty garbage formatting cells)
    non_empty_set = set(non_empty_coords)
    merged_ranges = list(ws.merged_cells.ranges)
    active_merged_cells = 0

    min_r: int | None = None
    max_r: int | None = None
    min_c: int | None = None
    max_c: int | None = None

    for r, c in non_empty_coords:
        min_r = r if min_r is None else min(min_r, r)
        max_r = r if max_r is None else max(max_r, r)
        min_c = c if min_c is None else min(min_c, c)
        max_c = c if max_c is None else max(max_c, c)

    for mrange in merged_ranges:
        if (mrange.min_row, mrange.min_col) in non_empty_set:
            min_r = mrange.min_row if min_r is None else min(min_r, mrange.min_row)
            max_r = mrange.max_row if max_r is None else max(max_r, mrange.max_row)
            min_c = mrange.min_col if min_c is None else min(min_c, mrange.min_col)
            max_c = mrange.max_col if max_c is None else max(max_c, mrange.max_col)
            active_merged_cells += (mrange.max_row - mrange.min_row + 1) * (
                mrange.max_col - mrange.min_col + 1
            )

    if min_r is not None and max_r is not None and min_c is not None and max_c is not None:
        used_rows = max_r - min_r + 1
        used_cols = max_c - min_c + 1
        active_area = used_rows * used_cols
        merged_ratio = round(min(1.0, active_merged_cells / max(1, active_area)), 4)
    else:
        used_rows = 0
        used_cols = 0
        merged_ratio = 0.0

    counts = drawing_data.counts if drawing_data is not None else None
    metrics = SheetMetrics(
        used_rows=used_rows,
        used_cols=used_cols,
        non_empty_cells=len(non_empty_coords),
        merged_ranges=len(merged_ranges),
        merged_cell_ratio=merged_ratio,
        shapes=counts.shapes if counts else 0,
        textboxes=counts.textboxes if counts else 0,
        group_shapes=counts.group_shapes if counts else 0,
        connectors=counts.connectors if counts else 0,
        images=counts.images if counts else 0,
        charts=counts.charts if counts else 0,
        comments=comments_count,
        formulas=formulas_count,
        hyperlinks=hyperlinks_count,
    )
    style_profile = StyleProfile(
        strikethrough_cells=strikethrough_cells,
        bold_cells=bold_cells,
        indented_cells=indented_cells,
        large_font_cells=large_font_cells,
        font_color_counts=dict(sorted(font_colors.items())),
        fill_color_counts=dict(sorted(fill_colors.items())),
    )
    return metrics, style_profile


def scan_workbook(
    workbook_path: Path,
    *,
    relative_path: str,
    config: PipelineConfig,
    disambiguate_ext: str | None = None,
) -> WorkbookInventory:
    """Inspect a single .xlsx / .xlsm workbook and classify all its worksheets."""
    max_slug = config.paths.max_slug_length
    book_slug = sanitize_relative_book_slug(
        relative_path,
        max_segment_length=max_slug,
        disambiguate_ext=disambiguate_ext,
    )
    digest = sha256_file(workbook_path)

    drawings_by_sheet = extract_workbook_drawings(
        workbook_path,
        exclude_strikethrough=config.stage2.exclude_strikethrough,
    )

    wb = load_workbook(workbook_path, data_only=False, rich_text=True)
    try:
        sheets: list[SheetInventory] = []
        for sheet_idx, sheet_name in enumerate(wb.sheetnames, start=1):
            ws = cast(Worksheet, wb[sheet_name])
            visibility = _normalize_visibility(ws.sheet_state)
            metrics, style_profile = _inspect_worksheet(
                ws,
                drawings_by_sheet.get(sheet_name),
                config,
            )
            classification, reasons, selected = classify_sheet(
                sheet_name,
                visibility,
                metrics,
                config.stage1,
            )
            sheet_slug = make_indexed_slug(sheet_idx, sheet_name, width=2, max_length=max_slug)
            sheets.append(
                SheetInventory(
                    sheet_index=sheet_idx,
                    sheet_name=sheet_name,
                    sheet_slug=sheet_slug,
                    visibility=visibility,
                    metrics=metrics,
                    style_profile=style_profile,
                    classification=classification,
                    classification_reasons=reasons,
                    selected=selected,
                )
            )
    finally:
        wb.close()

    return WorkbookInventory(
        book_id=book_slug,
        book_slug=book_slug,
        relative_path=relative_path,
        extension=workbook_path.suffix.lower(),
        file_sha256=digest,
        sheets=sheets,
    )


def scan_input(input_path: Path, config: PipelineConfig) -> InventoryReport:
    """Scan a directory recursively or a single Excel file into an InventoryReport."""
    if not input_path.exists():
        raise FileNotFoundError(f"Input path does not exist: {input_path}")

    supported_exts = {ext.lower() for ext in config.stage1.supported_extensions}
    warn_exts = {ext.lower() for ext in config.stage1.warn_extensions}

    if input_path.is_file():
        input_root = input_path.parent
        all_files = [input_path]
    else:
        input_root = input_path
        all_files = sorted(
            (p for p in input_path.rglob("*") if p.is_file()),
            key=lambda p: p.relative_to(input_path).as_posix(),
        )

    supported_paths: list[Path] = []
    unsupported_files: list[UnsupportedFile] = []

    for path in all_files:
        # Always ignore temporary Excel lock files
        if path.name.startswith("~$"):
            continue
        ext = path.suffix.lower()
        rel_posix = path.relative_to(input_root).as_posix()
        if ext in supported_exts:
            supported_paths.append(path)
        elif ext in warn_exts:
            reason = _UNSUPPORTED_REASONS.get(ext, "unsupported_spreadsheet_format")
            unsupported_files.append(
                UnsupportedFile(
                    path=rel_posix,
                    extension=ext,
                    reason=reason,
                    conversion_hint=f'soffice --headless --convert-to xlsx "{rel_posix}"',
                )
            )

    # Detect stem collisions within the same folder (e.g., spec.xlsx + spec.xlsm)
    stem_counts: Counter[tuple[str, str]] = Counter()
    for path in supported_paths:
        rel = path.relative_to(input_root)
        stem_counts[(rel.parent.as_posix(), rel.stem)] += 1

    workbooks: list[WorkbookInventory] = []
    for path in supported_paths:
        rel = path.relative_to(input_root)
        rel_posix = rel.as_posix()
        has_collision = stem_counts[(rel.parent.as_posix(), rel.stem)] > 1
        workbooks.append(
            scan_workbook(
                path,
                relative_path=rel_posix,
                config=config,
                disambiguate_ext=path.suffix if has_collision else None,
            )
        )

    return InventoryReport(
        input_root=input_root.as_posix(),
        unsupported_files=unsupported_files,
        workbooks=workbooks,
    )


def scan_directory(input_dir: Path, config: PipelineConfig) -> InventoryReport:
    """Backward-compatible alias for scan_input()."""
    return scan_input(input_dir, config)
