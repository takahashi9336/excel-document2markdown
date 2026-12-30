"""Stage 2 runner orchestrating deterministic local preprocessing from Stage 1 inventory."""

from __future__ import annotations

import shutil
from pathlib import Path
from typing import cast

from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet

from excel_doc2md.config import PipelineConfig
from excel_doc2md.models import (
    BookMeta,
    ExcludedStrikethrough,
    ImageAsset,
    InventoryReport,
    SheetInventory,
    SheetPreprocessSummary,
    SheetSourceDocument,
    SourceEntry,
    WorkbookInventory,
)
from excel_doc2md.stage2_preprocess.cell_extractor import extract_sheet_cells
from excel_doc2md.stage2_preprocess.grid_compressor import compress_grid
from excel_doc2md.stage2_preprocess.html_renderer import render_sheet_html
from excel_doc2md.stage2_preprocess.visual_renderer import NoopVisualRenderer, VisualRenderer
from excel_doc2md.utils.ooxml import ExtractedShape, SheetDrawingData, extract_workbook_drawings
from excel_doc2md.utils.sanitize import read_text_utf8, write_text_utf8
from excel_doc2md.utils.workspace import upsert_stage_manifest


def _save_sheet_images(
    shapes: list[ExtractedShape],
    sheets_dir: Path,
    sheet_slug: str,
) -> tuple[list[ImageAsset], list[Path]]:
    """Save extracted picture binaries into sheets/assets/ and return ImageAsset metadata."""
    pic_shapes = [s for s in shapes if s.kind == "picture" and s.image_bytes is not None]
    if not pic_shapes:
        return [], []

    assets_dir = sheets_dir / "assets"
    assets_dir.mkdir(parents=True, exist_ok=True)

    assets: list[ImageAsset] = []
    saved_paths: list[Path] = []
    for idx, pic in enumerate(pic_shapes, start=1):
        assert pic.image_bytes is not None
        ext = Path(pic.image_media_path).suffix.lower() if pic.image_media_path else ".png"
        if not ext or len(ext) > 8:
            ext = ".png"
        filename = f"{sheet_slug}_img{idx:02d}{ext}"
        out_path = assets_dir / filename
        out_path.write_bytes(pic.image_bytes)
        saved_paths.append(out_path)
        assets.append(
            ImageAsset(
                image_id=f"img_{idx:02d}",
                name=pic.name,
                description=pic.description,
                anchor=pic.anchor_label,
                from_row=pic.from_row,
                from_col=pic.from_col,
                to_row=pic.to_row,
                to_col=pic.to_col,
                relative_path=f"assets/{filename}",
                media_source=pic.image_media_path,
                content_ext=ext,
            )
        )
    return assets, saved_paths


def preprocess_workbook(
    workbook_path: Path,
    wb_inv: WorkbookInventory,
    stage2_dir: Path,
    config: PipelineConfig,
    *,
    sheet_filter: str | None = None,
    visual_renderer: VisualRenderer | None = None,
) -> BookMeta:
    """Run deterministic Stage 2 preprocessing for all selected sheets in one workbook."""
    cfg2 = config.stage2
    renderer = visual_renderer or NoopVisualRenderer()
    selected_sheets: list[SheetInventory] = [
        s
        for s in wb_inv.sheets
        if s.selected
        and (sheet_filter is None or sheet_filter in s.sheet_name or sheet_filter == s.sheet_slug)
    ]

    book_dir = stage2_dir / wb_inv.book_slug
    sheets_dir = book_dir / "sheets"
    sheets_dir.mkdir(parents=True, exist_ok=True)

    drawings_by_sheet: dict[str, SheetDrawingData] = {}
    if cfg2.extract_shapes or cfg2.extract_images:
        drawings_by_sheet = extract_workbook_drawings(
            workbook_path,
            exclude_strikethrough=cfg2.exclude_strikethrough,
            extract_image_bytes=cfg2.extract_images,
        )

    summaries: list[SheetPreprocessSummary] = []

    if selected_sheets:
        wb_values = load_workbook(workbook_path, data_only=True, rich_text=True)
        wb_formulas = load_workbook(workbook_path, data_only=False, rich_text=False)
        try:
            for s_inv in selected_sheets:
                ws_val = cast(Worksheet, wb_values[s_inv.sheet_name])
                ws_form = cast(Worksheet, wb_formulas[s_inv.sheet_name])

                cells_res = extract_sheet_cells(ws_val, ws_form, cfg2)
                grid = compress_grid(
                    cells_res.cells,
                    cells_res.merged_ranges,
                    cfg2,
                    excluded_only_rows=cells_res.excluded_only_rows,
                )

                drawing_data = drawings_by_sheet.get(s_inv.sheet_name)
                shapes = drawing_data.shapes if drawing_data is not None else []

                image_assets: list[ImageAsset] = []
                saved_image_paths: list[Path] = []
                if cfg2.extract_images:
                    image_assets, saved_image_paths = _save_sheet_images(
                        shapes, sheets_dir, s_inv.sheet_slug
                    )

                html_str = render_sheet_html(
                    book_name=wb_inv.relative_path,
                    sheet_name=s_inv.sheet_name,
                    classification=s_inv.classification,
                    grid=grid,
                    shapes=shapes,
                    comments=cells_res.comments,
                    cfg=cfg2,
                    images=image_assets,
                )

                # Build provenance ground-truth entries for Stage 4 verification
                entries: list[SourceEntry] = []
                for lcell in grid.cells_by_origin.values():
                    entries.append(
                        SourceEntry(
                            source_type="cell",
                            location=lcell.data.coord,
                            text=lcell.data.plain_text,
                            style_tags=list(lcell.data.style_tags),
                        )
                    )

                excluded_strikes = list(cells_res.excluded_strikethroughs)
                if cfg2.extract_shapes:
                    for shape in shapes:
                        loc = f"{shape.shape_id}@{shape.anchor_label}"
                        if shape.active_text.strip():
                            stags = [f"kind:{shape.kind}"]
                            if shape.group_path:
                                stags.append(f"group:{'/'.join(shape.group_path)}")
                            entries.append(
                                SourceEntry(
                                    source_type="shape",
                                    location=loc,
                                    text=shape.active_text.strip(),
                                    style_tags=stags,
                                )
                            )
                        for struck_frag in shape.excluded_strikethroughs:
                            excluded_strikes.append(
                                ExcludedStrikethrough(
                                    source_type="shape_partial",
                                    location=loc,
                                    text=struck_frag,
                                )
                            )

                if cfg2.extract_comments:
                    for comment in cells_res.comments:
                        entries.append(
                            SourceEntry(
                                source_type="comment",
                                location=f"comment@{comment.cell_ref}",
                                text=comment.text,
                            )
                        )

                source_doc = SheetSourceDocument(
                    book_name=wb_inv.relative_path,
                    sheet_name=s_inv.sheet_name,
                    sheet_slug=s_inv.sheet_slug,
                    classification=s_inv.classification,
                    original_rows=grid.original_rows,
                    original_cols=grid.original_cols,
                    compressed_rows=grid.compressed_rows,
                    compressed_cols=grid.compressed_cols,
                    entries=entries,
                    images=image_assets,
                    excluded_strikethroughs=excluded_strikes,
                    warnings=list(cells_res.warnings),
                )

                html_path = sheets_dir / f"{s_inv.sheet_slug}.html"
                source_path = sheets_dir / f"{s_inv.sheet_slug}.source.json"
                write_text_utf8(html_path, html_str)
                write_text_utf8(source_path, source_doc.model_dump_json(indent=2) + "\n")

                if cfg2.render_diagram_images and s_inv.classification == "diagram_heavy":
                    renderer.render_sheet(
                        workbook_path,
                        s_inv.sheet_name,
                        sheets_dir / f"{s_inv.sheet_slug}.png",
                    )

                summaries.append(
                    SheetPreprocessSummary(
                        sheet_index=s_inv.sheet_index,
                        sheet_name=s_inv.sheet_name,
                        sheet_slug=s_inv.sheet_slug,
                        classification=s_inv.classification,
                        html_path=html_path.relative_to(stage2_dir).as_posix(),
                        source_json_path=source_path.relative_to(stage2_dir).as_posix(),
                        image_assets=[
                            p.relative_to(stage2_dir).as_posix() for p in saved_image_paths
                        ],
                        warning_count=len(source_doc.warnings),
                    )
                )
        finally:
            wb_values.close()
            wb_formulas.close()

    meta = BookMeta(
        book_id=wb_inv.book_id,
        book_slug=wb_inv.book_slug,
        relative_path=wb_inv.relative_path,
        file_sha256=wb_inv.file_sha256,
        sheets=summaries,
    )
    write_text_utf8(book_dir / "book_meta.json", meta.model_dump_json(indent=2) + "\n")
    return meta


def run_stage2(
    output_dir: Path,
    config: PipelineConfig,
    *,
    input_dir: Path | None = None,
    inventory_path: Path | None = None,
    book_filter: str | None = None,
    sheet_filter: str | None = None,
    clean: bool = False,
    visual_renderer: VisualRenderer | None = None,
) -> list[BookMeta]:
    """Run Stage 2 reading the Stage 1 inventory.json contract and emitting HTML + source.json."""
    inv_file = inventory_path or (output_dir / "stage1" / "inventory.json")
    if not inv_file.is_file():
        raise FileNotFoundError(
            f"Stage 1 inventory not found: {inv_file}. Run stage1 first or pass --inventory."
        )

    inventory = InventoryReport.model_validate_json(read_text_utf8(inv_file))
    resolved_input_root = input_dir if input_dir is not None else Path(inventory.input_root)

    stage2_dir = output_dir / "stage2"
    if clean and stage2_dir.exists():
        shutil.rmtree(stage2_dir)
    stage2_dir.mkdir(parents=True, exist_ok=True)

    target_workbooks = [
        wb
        for wb in inventory.workbooks
        if book_filter is None
        or book_filter in wb.relative_path
        or book_filter in wb.book_slug
    ]

    metas: list[BookMeta] = []
    for wb_inv in target_workbooks:
        if wb_inv.resolved_source_path:
            cand = Path(wb_inv.resolved_source_path)
            wb_path = cand if cand.is_absolute() else (inv_file.parent / cand)
        else:
            wb_path = resolved_input_root / wb_inv.relative_path
        if not wb_path.is_file():
            raise FileNotFoundError(f"Workbook listed in inventory not found: {wb_path}")
        metas.append(
            preprocess_workbook(
                wb_path,
                wb_inv,
                stage2_dir,
                config,
                sheet_filter=sheet_filter,
                visual_renderer=visual_renderer,
            )
        )

    total_sheets = sum(len(m.sheets) for m in metas)
    total_warnings = sum(s.warning_count for m in metas for s in m.sheets)
    upsert_stage_manifest(
        output_dir,
        stage_name="stage2",
        status="completed",
        summary={
            "workbooks": len(metas),
            "sheets_preprocessed": total_sheets,
            "warnings": total_warnings,
            "book_filter": book_filter,
            "sheet_filter": sheet_filter,
        },
        config=config,
    )
    return metas
