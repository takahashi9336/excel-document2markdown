"""Stage 2: Deterministic local preprocessing, grid compression, and semantic HTML output."""

from __future__ import annotations

from excel_doc2md.stage2_preprocess.cell_extractor import (
    ExtractedCell,
    ExtractedComment,
    SheetCellsResult,
    extract_sheet_cells,
)
from excel_doc2md.stage2_preprocess.grid_compressor import (
    CompressedGrid,
    LogicalCell,
    compress_grid,
)
from excel_doc2md.stage2_preprocess.html_renderer import render_sheet_html
from excel_doc2md.stage2_preprocess.runner import preprocess_workbook, run_stage2
from excel_doc2md.stage2_preprocess.visual_renderer import NoopVisualRenderer, VisualRenderer

__all__ = [
    "CompressedGrid",
    "ExtractedCell",
    "ExtractedComment",
    "LogicalCell",
    "NoopVisualRenderer",
    "SheetCellsResult",
    "VisualRenderer",
    "compress_grid",
    "extract_sheet_cells",
    "preprocess_workbook",
    "render_sheet_html",
    "run_stage2",
]
