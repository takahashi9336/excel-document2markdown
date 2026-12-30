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
    sanitize_relative_book_slug,
    sanitize_slug,
    sha256_file,
    write_text_utf8,
)
from excel_doc2md.utils.workspace import (
    create_run_dir,
    generate_run_id,
    infer_project_name,
    list_runs,
    load_run_manifest,
    resolve_existing_run_dir,
    resolve_latest_run_dir,
    save_run_manifest,
    snapshot_input_files,
    upsert_stage_manifest,
)

__all__ = [
    "DrawingCounts",
    "ExtractedShape",
    "SheetDrawingData",
    "classify_fill_color",
    "classify_font_color",
    "create_run_dir",
    "extract_workbook_drawings",
    "generate_run_id",
    "infer_project_name",
    "list_runs",
    "load_run_manifest",
    "make_indexed_slug",
    "normalize_text_nfkc",
    "read_text_utf8",
    "resolve_cell_fill_color",
    "resolve_existing_run_dir",
    "resolve_latest_run_dir",
    "resolve_openpyxl_color",
    "sanitize_relative_book_slug",
    "sanitize_slug",
    "save_run_manifest",
    "sha256_file",
    "snapshot_input_files",
    "upsert_stage_manifest",
    "write_text_utf8",
]
