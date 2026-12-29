"""Shared utility helpers for excel-document2markdown."""

from __future__ import annotations

from excel_doc2md.utils.colors import (
    classify_fill_color,
    classify_font_color,
    resolve_cell_fill_color,
    resolve_openpyxl_color,
)
from excel_doc2md.utils.ooxml import (
    DrawingCounts,
    ExtractedShape,
    SheetDrawingData,
    extract_workbook_drawings,
)
from excel_doc2md.utils.sanitize import (
    make_indexed_slug,
    normalize_text_nfkc,
    read_text_utf8,
    sanitize_slug,
    write_text_utf8,
)

__all__ = [
    "DrawingCounts",
    "ExtractedShape",
    "SheetDrawingData",
    "classify_fill_color",
    "classify_font_color",
    "extract_workbook_drawings",
    "make_indexed_slug",
    "normalize_text_nfkc",
    "read_text_utf8",
    "resolve_cell_fill_color",
    "resolve_openpyxl_color",
    "sanitize_slug",
    "write_text_utf8",
]
