"""Stage 1 runner coordinating directory scanning and inventory artifact output."""

from __future__ import annotations

from pathlib import Path

from excel_doc2md.config import PipelineConfig
from excel_doc2md.models import InventoryReport
from excel_doc2md.stage1_inventory.reporter import write_inventory_outputs
from excel_doc2md.stage1_inventory.scanner import scan_directory


def run_stage1(
    input_dir: Path,
    output_dir: Path,
    config: PipelineConfig,
) -> tuple[InventoryReport, Path, Path]:
    """Run Stage 1 end-to-end and write stage1/inventory.json + inventory_summary.md."""
    report = scan_directory(input_dir, config)
    stage1_dir = output_dir / "stage1"
    json_path, md_path = write_inventory_outputs(report, stage1_dir)
    return report, json_path, md_path
