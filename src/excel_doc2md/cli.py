"""CLI entry point for excel-document2markdown."""

from __future__ import annotations

import json
from pathlib import Path

import click

from excel_doc2md import __version__
from excel_doc2md.config import load_config
from excel_doc2md.stage1_inventory import run_stage1
from excel_doc2md.stage2_preprocess import run_stage2


@click.group()
@click.version_option(version=__version__, prog_name="excel-doc2md")
def main() -> None:
    """Convert Japanese grid-paper Excel design specs into AI-readable Markdown."""


@main.command("config-check")
@click.option(
    "--config",
    "config_path",
    type=click.Path(exists=True, dir_okay=False, path_type=Path),
    default=None,
    help="Optional local YAML config file overriding config/default.yaml.",
)
def config_check(config_path: Path | None) -> None:
    """Validate configuration and display effective settings with secrets redacted."""
    cfg = load_config(config_path=config_path)
    click.echo(json.dumps(cfg.redacted_dict(), ensure_ascii=False, indent=2))


@main.command("stage1")
@click.option(
    "--input",
    "input_dir",
    type=click.Path(exists=True, file_okay=False, path_type=Path),
    default=None,
    help="Input directory containing Excel workbooks (defaults to config paths.input_dir).",
)
@click.option(
    "--output",
    "output_dir",
    type=click.Path(file_okay=False, path_type=Path),
    default=None,
    help="Run output directory (defaults to config paths.output_dir/latest).",
)
@click.option(
    "--config",
    "config_path",
    type=click.Path(exists=True, dir_okay=False, path_type=Path),
    default=None,
    help="Optional local YAML config file overriding config/default.yaml.",
)
def stage1_cmd(
    input_dir: Path | None,
    output_dir: Path | None,
    config_path: Path | None,
) -> None:
    """Run Stage 1: scan Excel workbooks, profile objects/styles, and classify sheets."""
    cfg = load_config(config_path=config_path)
    resolved_input = input_dir if input_dir is not None else Path(cfg.paths.input_dir)
    resolved_output = (
        output_dir if output_dir is not None else Path(cfg.paths.output_dir) / "latest"
    )

    report, json_path, md_path = run_stage1(resolved_input, resolved_output, cfg)
    total_sheets = sum(len(wb.sheets) for wb in report.workbooks)
    selected_sheets = sum(1 for wb in report.workbooks for s in wb.sheets if s.selected)

    click.echo(
        f"Stage 1 completed: {len(report.workbooks)} workbooks, {total_sheets} sheets "
        f"(selected: {selected_sheets}), unsupported: {len(report.unsupported_files)}"
    )
    click.echo(f"  - JSON:    {json_path}")
    click.echo(f"  - Summary: {md_path}")


@main.command("stage2")
@click.option(
    "--output",
    "output_dir",
    type=click.Path(file_okay=False, path_type=Path),
    default=None,
    help="Run output directory containing stage1/inventory.json.",
)
@click.option(
    "--input",
    "input_dir",
    type=click.Path(exists=True, file_okay=False, path_type=Path),
    default=None,
    help="Optional override for input root directory (defaults to inventory.json input_root).",
)
@click.option(
    "--inventory",
    "inventory_path",
    type=click.Path(exists=True, dir_okay=False, path_type=Path),
    default=None,
    help="Optional explicit path to Stage 1 inventory.json.",
)
@click.option(
    "--config",
    "config_path",
    type=click.Path(exists=True, dir_okay=False, path_type=Path),
    default=None,
    help="Optional local YAML config file overriding config/default.yaml.",
)
def stage2_cmd(
    output_dir: Path | None,
    input_dir: Path | None,
    inventory_path: Path | None,
    config_path: Path | None,
) -> None:
    """Run Stage 2: local preprocessing, grid compression, and semantic HTML output."""
    cfg = load_config(config_path=config_path)
    resolved_output = (
        output_dir if output_dir is not None else Path(cfg.paths.output_dir) / "latest"
    )

    metas = run_stage2(
        resolved_output,
        cfg,
        input_dir=input_dir,
        inventory_path=inventory_path,
    )
    total_sheets = sum(len(m.sheets) for m in metas)
    total_warnings = sum(s.warning_count for m in metas for s in m.sheets)
    click.echo(
        f"Stage 2 completed: {len(metas)} workbooks, {total_sheets} sheets preprocessed "
        f"(warnings: {total_warnings})"
    )
    click.echo(f"  - Output: {resolved_output / 'stage2'}")


if __name__ == "__main__":
    main()
