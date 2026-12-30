"""Stage 1 runner coordinating input scanning, optional snapshotting, and manifest output."""

from __future__ import annotations

from pathlib import Path

from excel_doc2md.config import PipelineConfig
from excel_doc2md.models import InventoryReport
from excel_doc2md.stage1_inventory.reporter import write_inventory_outputs
from excel_doc2md.stage1_inventory.scanner import scan_input
from excel_doc2md.utils.legacy_converter import LegacyExcelConverter
from excel_doc2md.utils.workspace import snapshot_input_files, upsert_stage_manifest


def run_stage1(
    input_path: Path,
    output_dir: Path,
    config: PipelineConfig,
    *,
    snapshot_input: bool = False,
    project_name: str | None = None,
    run_id: str | None = None,
    converter: LegacyExcelConverter | None = None,
) -> tuple[InventoryReport, Path, Path]:
    """Run Stage 1 end-to-end and write stage1/inventory.json, summary.md, and run_manifest.json."""
    output_dir.mkdir(parents=True, exist_ok=True)
    effective_input = input_path

    if snapshot_input:
        allowed_exts = {
            *(ext.lower() for ext in config.stage1.supported_extensions),
            *(ext.lower() for ext in config.stage1.warn_extensions),
        }
        effective_input = snapshot_input_files(
            input_path,
            output_dir,
            allowed_extensions=allowed_exts,
        )

    stage1_dir = output_dir / "stage1"
    report = scan_input(effective_input, config, stage1_dir=stage1_dir, converter=converter)
    json_path, md_path = write_inventory_outputs(report, stage1_dir)

    total_sheets = sum(len(wb.sheets) for wb in report.workbooks)
    selected_sheets = sum(1 for wb in report.workbooks for s in wb.sheets if s.selected)
    converted_books = sum(1 for wb in report.workbooks if wb.converted_from is not None)
    upsert_stage_manifest(
        output_dir,
        stage_name="stage1",
        status="completed",
        summary={
            "workbooks": len(report.workbooks),
            "converted_legacy_books": converted_books,
            "total_sheets": total_sheets,
            "selected_sheets": selected_sheets,
            "unsupported_files": len(report.unsupported_files),
        },
        config=config,
        project_name=project_name,
        run_id=run_id,
        input_source=input_path.as_posix(),
        input_snapshot_used=snapshot_input,
    )
    return report, json_path, md_path
