"""CLI entry point for excel-document2markdown."""

from __future__ import annotations

import json
from pathlib import Path
from typing import cast

import click

from excel_doc2md import __version__
from excel_doc2md.config import load_config
from excel_doc2md.models import LLMMode
from excel_doc2md.stage1_inventory import run_stage1
from excel_doc2md.stage2_preprocess import run_stage2
from excel_doc2md.stage3_reconstruct import run_stage3
from excel_doc2md.stage4_verify import run_stage4
from excel_doc2md.utils.workspace import (
    create_run_dir,
    infer_project_name,
    list_runs,
    resolve_existing_run_dir,
)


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
    "--project",
    "project_name",
    type=str,
    default=None,
    help="Project/batch folder name under paths.input_dir (outputs to output/<project>/<run_id>/).",
)
@click.option(
    "--input",
    "input_path",
    type=click.Path(exists=True, file_okay=True, dir_okay=True, path_type=Path),
    default=None,
    help="Input directory or single .xlsx/.xlsm file (overrides paths.input_dir[/<project>]).",
)
@click.option(
    "--run-id",
    "run_id",
    type=str,
    default=None,
    help="Optional run ID (defaults to local timestamp YYYYMMDD_HHMMSS).",
)
@click.option(
    "--output",
    "output_dir",
    type=click.Path(file_okay=False, path_type=Path),
    default=None,
    help="Explicit run output directory (bypasses output/<project>/<run_id>/ auto-layout).",
)
@click.option(
    "--snapshot-input",
    is_flag=True,
    default=False,
    help=(
        "Copy target input files into <run_dir>/input_snapshot/ "
        "for self-contained runs (UI-ready)."
    ),
)
@click.option(
    "--convert-legacy/--no-convert-legacy",
    "convert_legacy",
    default=None,
    help="Auto-convert legacy .xls/.xlsb/.ods files locally into stage1/converted/*.xlsx.",
)
@click.option(
    "--converter",
    "converter_backend",
    type=click.Choice(["auto", "libreoffice", "excel_com"]),
    default=None,
    help="Legacy conversion backend (auto=LibreOffice or Windows Excel COM).",
)
@click.option(
    "--config",
    "config_path",
    type=click.Path(exists=True, dir_okay=False, path_type=Path),
    default=None,
    help="Optional local YAML config file overriding config/default.yaml.",
)
def stage1_cmd(
    project_name: str | None,
    input_path: Path | None,
    run_id: str | None,
    output_dir: Path | None,
    snapshot_input: bool,
    convert_legacy: bool | None,
    converter_backend: str | None,
    config_path: Path | None,
) -> None:
    """Run Stage 1: scan Excel workbooks, profile objects/styles, and classify sheets."""
    legacy_overrides: dict[str, object] = {}
    if convert_legacy is not None:
        legacy_overrides["enabled"] = convert_legacy
    if converter_backend is not None:
        legacy_overrides["backend"] = converter_backend
        if convert_legacy is None:
            legacy_overrides["enabled"] = True
    overrides = (
        {"stage1": {"legacy_conversion": legacy_overrides}} if legacy_overrides else None
    )
    cfg = load_config(config_path=config_path, overrides=overrides)
    input_root = Path(cfg.paths.input_dir)
    output_root = Path(cfg.paths.output_dir)

    if input_path is not None:
        resolved_input = input_path
    elif project_name is not None:
        resolved_input = input_root / project_name
        if not resolved_input.exists():
            raise click.ClickException(f"Project input directory not found: {resolved_input}")
    else:
        resolved_input = input_root

    effective_project = (
        project_name
        if project_name is not None
        else (
            infer_project_name(resolved_input)
            if input_path is not None
            else "default"
        )
    )

    if output_dir is not None:
        resolved_output = output_dir
        effective_run_id = run_id or output_dir.name
    else:
        resolved_output, effective_project, effective_run_id = create_run_dir(
            output_root,
            effective_project,
            run_id=run_id,
        )

    report, json_path, md_path = run_stage1(
        resolved_input,
        resolved_output,
        cfg,
        snapshot_input=snapshot_input,
        project_name=effective_project,
        run_id=effective_run_id,
    )
    total_sheets = sum(len(wb.sheets) for wb in report.workbooks)
    selected_sheets = sum(1 for wb in report.workbooks for s in wb.sheets if s.selected)
    converted_books = sum(1 for wb in report.workbooks if wb.converted_from is not None)

    click.echo(
        f"Stage 1 completed: {len(report.workbooks)} workbooks, {total_sheets} sheets "
        f"(selected: {selected_sheets}), unsupported: {len(report.unsupported_files)}"
    )
    if converted_books:
        click.echo(f"  - Converted: {converted_books} legacy workbook(s) -> stage1/converted/")
    click.echo(f"  - Project:  {effective_project}")
    click.echo(f"  - Run ID:   {effective_run_id}")
    click.echo(f"  - Run Dir:  {resolved_output}")
    click.echo(f"  - JSON:     {json_path}")
    click.echo(f"  - Summary:  {md_path}")
    if output_dir is None:
        click.echo(f"  - Next:     excel-doc2md stage2 --project {effective_project}")


@main.command("stage2")
@click.option(
    "--project",
    "project_name",
    type=str,
    default=None,
    help="Project name to resolve latest run under paths.output_dir/<project>/.",
)
@click.option(
    "--run-id",
    "run_id",
    type=str,
    default=None,
    help="Specific run ID under --project (defaults to latest run).",
)
@click.option(
    "--output",
    "output_dir",
    type=click.Path(file_okay=False, path_type=Path),
    default=None,
    help="Explicit run output directory containing stage1/inventory.json.",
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
    "--book",
    "book_filter",
    type=str,
    default=None,
    help="Optional substring filter to preprocess only matching workbook(s).",
)
@click.option(
    "--sheet",
    "sheet_filter",
    type=str,
    default=None,
    help="Optional substring filter to preprocess only matching sheet(s).",
)
@click.option(
    "--clean",
    is_flag=True,
    default=False,
    help="Remove existing stage2/ outputs inside the run directory before regenerating.",
)
@click.option(
    "--config",
    "config_path",
    type=click.Path(exists=True, dir_okay=False, path_type=Path),
    default=None,
    help="Optional local YAML config file overriding config/default.yaml.",
)
def stage2_cmd(
    project_name: str | None,
    run_id: str | None,
    output_dir: Path | None,
    input_dir: Path | None,
    inventory_path: Path | None,
    book_filter: str | None,
    sheet_filter: str | None,
    clean: bool,
    config_path: Path | None,
) -> None:
    """Run Stage 2: local preprocessing, grid compression, and semantic HTML output."""
    cfg = load_config(config_path=config_path)
    output_root = Path(cfg.paths.output_dir)

    try:
        resolved_output = resolve_existing_run_dir(
            output_root,
            project_name=project_name or ("default" if output_dir is None else None),
            run_id=run_id,
            explicit_output=output_dir,
        )
    except (FileNotFoundError, ValueError) as exc:
        raise click.ClickException(str(exc)) from exc

    metas = run_stage2(
        resolved_output,
        cfg,
        input_dir=input_dir,
        inventory_path=inventory_path,
        book_filter=book_filter,
        sheet_filter=sheet_filter,
        clean=clean,
    )
    total_sheets = sum(len(m.sheets) for m in metas)
    total_warnings = sum(s.warning_count for m in metas for s in m.sheets)
    click.echo(
        f"Stage 2 completed: {len(metas)} workbooks, {total_sheets} sheets preprocessed "
        f"(warnings: {total_warnings})"
    )
    click.echo(f"  - Run Dir: {resolved_output}")
    click.echo(f"  - Output:  {resolved_output / 'stage2'}")


@main.command("stage3")
@click.option(
    "--project",
    "project_name",
    type=str,
    default=None,
    help="Project name to resolve latest run under paths.output_dir/<project>/.",
)
@click.option(
    "--run-id",
    "run_id",
    type=str,
    default=None,
    help="Specific run ID under --project (defaults to latest run).",
)
@click.option(
    "--output",
    "output_dir",
    type=click.Path(file_okay=False, path_type=Path),
    default=None,
    help="Explicit run output directory containing stage2/ outputs.",
)
@click.option(
    "--mode",
    "mode_override",
    type=click.Choice(["export_only", "bedrock_claude", "openai_compatible"]),
    default=None,
    help="Override stage3.mode (defaults to config setting: export_only).",
)
@click.option(
    "--book",
    "book_filter",
    type=str,
    default=None,
    help="Optional substring filter to reconstruct only matching workbook(s).",
)
@click.option(
    "--sheet",
    "sheet_filter",
    type=str,
    default=None,
    help="Optional substring filter to reconstruct only matching sheet(s).",
)
@click.option(
    "--clean",
    is_flag=True,
    default=False,
    help="Remove existing stage3/ outputs inside the run directory before regenerating.",
)
@click.option(
    "--config",
    "config_path",
    type=click.Path(exists=True, dir_okay=False, path_type=Path),
    default=None,
    help="Optional local YAML config file overriding config/default.yaml.",
)
def stage3_cmd(
    project_name: str | None,
    run_id: str | None,
    output_dir: Path | None,
    mode_override: str | None,
    book_filter: str | None,
    sheet_filter: str | None,
    clean: bool,
    config_path: Path | None,
) -> None:
    """Run Stage 3: reconstruct Markdown via export_only, AWS Bedrock Claude, or local LLM."""
    cfg = load_config(config_path=config_path)
    output_root = Path(cfg.paths.output_dir)

    try:
        resolved_output = resolve_existing_run_dir(
            output_root,
            project_name=project_name or ("default" if output_dir is None else None),
            run_id=run_id,
            explicit_output=output_dir,
        )
    except (FileNotFoundError, ValueError) as exc:
        raise click.ClickException(str(exc)) from exc

    typed_mode = cast(LLMMode | None, mode_override)
    run_log, log_path = run_stage3(
        resolved_output,
        cfg,
        mode_override=typed_mode,
        book_filter=book_filter,
        sheet_filter=sheet_filter,
        clean=clean,
    )
    success = sum(1 for e in run_log.entries if e.status == "success")
    exported = sum(1 for e in run_log.entries if e.status == "exported")
    failed = sum(1 for e in run_log.entries if e.status == "failed")

    click.echo(
        f"Stage 3 completed (mode={run_log.mode}): "
        f"{len(run_log.entries)} sheets (success={success}, exported={exported}, failed={failed})"
    )
    click.echo(f"  - Run Dir: {resolved_output}")
    click.echo(f"  - Log:     {log_path}")
    if run_log.mode == "export_only":
        click.echo(f"  - Prompts: {resolved_output / 'stage3' / 'prompts_dump'}")
    else:
        click.echo(f"  - Output:  {resolved_output / 'stage3' / 'markdown'}")


@main.command("stage4")
@click.option(
    "--project",
    "project_name",
    type=str,
    default=None,
    help="Project name to resolve latest run under paths.output_dir/<project>/.",
)
@click.option(
    "--run-id",
    "run_id",
    type=str,
    default=None,
    help="Specific run ID under --project (defaults to latest run).",
)
@click.option(
    "--output",
    "output_dir",
    type=click.Path(file_okay=False, path_type=Path),
    default=None,
    help="Explicit run output directory containing stage2/ and stage3/markdown/ outputs.",
)
@click.option(
    "--book",
    "book_filter",
    type=str,
    default=None,
    help="Optional substring filter to audit only matching workbook(s).",
)
@click.option(
    "--sheet",
    "sheet_filter",
    type=str,
    default=None,
    help="Optional substring filter to audit only matching sheet(s).",
)
@click.option(
    "--clean",
    is_flag=True,
    default=False,
    help="Remove existing stage4/ outputs inside the run directory before regenerating.",
)
@click.option(
    "--strict",
    is_flag=True,
    default=False,
    help="Exit with non-zero status code if any audited sheet is FAIL.",
)
@click.option(
    "--config",
    "config_path",
    type=click.Path(exists=True, dir_okay=False, path_type=Path),
    default=None,
    help="Optional local YAML config file overriding config/default.yaml.",
)
def stage4_cmd(
    project_name: str | None,
    run_id: str | None,
    output_dir: Path | None,
    book_filter: str | None,
    sheet_filter: str | None,
    clean: bool,
    strict: bool,
    config_path: Path | None,
) -> None:
    """Run Stage 4: 3-layer verification and missing-content audit report."""
    cfg = load_config(config_path=config_path)
    output_root = Path(cfg.paths.output_dir)

    try:
        resolved_output = resolve_existing_run_dir(
            output_root,
            project_name=project_name or ("default" if output_dir is None else None),
            run_id=run_id,
            explicit_output=output_dir,
        )
    except (FileNotFoundError, ValueError) as exc:
        raise click.ClickException(str(exc)) from exc

    report, json_path, md_path = run_stage4(
        resolved_output,
        cfg,
        book_filter=book_filter,
        sheet_filter=sheet_filter,
        clean=clean,
    )
    p_cnt = report.summary_counts.get("PASS", 0)
    w_cnt = report.summary_counts.get("WARN", 0)
    f_cnt = report.summary_counts.get("FAIL", 0)

    click.echo(
        f"Stage 4 completed (tokenizer={report.tokenizer_used}): "
        f"{len(report.sheets)} sheets (PASS={p_cnt}, WARN={w_cnt}, FAIL={f_cnt})"
    )
    click.echo(f"  - Run Dir: {resolved_output}")
    click.echo(f"  - JSON:    {json_path}")
    click.echo(f"  - Report:  {md_path}")

    if strict and f_cnt > 0:
        raise click.ClickException(f"Stage 4 strict check failed: {f_cnt} sheet(s) marked FAIL.")


@main.command("run")
@click.option(
    "--project",
    "project_name",
    type=str,
    default=None,
    help="Project/batch folder name under paths.input_dir (outputs to output/<project>/<run_id>/).",
)
@click.option(
    "--input",
    "input_path",
    type=click.Path(exists=True, file_okay=True, dir_okay=True, path_type=Path),
    default=None,
    help="Input directory or single .xlsx/.xlsm file (overrides paths.input_dir[/<project>]).",
)
@click.option(
    "--run-id",
    "run_id",
    type=str,
    default=None,
    help="Optional run ID (defaults to local timestamp YYYYMMDD_HHMMSS).",
)
@click.option(
    "--output",
    "output_dir",
    type=click.Path(file_okay=False, path_type=Path),
    default=None,
    help="Explicit run output directory (bypasses output/<project>/<run_id>/ auto-layout).",
)
@click.option(
    "--snapshot-input",
    is_flag=True,
    default=False,
    help="Copy target input files into <run_dir>/input_snapshot/ for self-contained runs.",
)
@click.option(
    "--convert-legacy/--no-convert-legacy",
    "convert_legacy",
    default=None,
    help="Auto-convert legacy .xls/.xlsb/.ods files locally into stage1/converted/*.xlsx.",
)
@click.option(
    "--converter",
    "converter_backend",
    type=click.Choice(["auto", "libreoffice", "excel_com"]),
    default=None,
    help="Legacy conversion backend (auto=LibreOffice or Windows Excel COM).",
)
@click.option(
    "--mode",
    "mode_override",
    type=click.Choice(["export_only", "bedrock_claude", "openai_compatible"]),
    default=None,
    help="Override stage3.mode (defaults to config setting: export_only).",
)
@click.option(
    "--book",
    "book_filter",
    type=str,
    default=None,
    help="Optional substring filter applied to Stages 2, 3, and 4.",
)
@click.option(
    "--sheet",
    "sheet_filter",
    type=str,
    default=None,
    help="Optional substring filter applied to Stages 2, 3, and 4.",
)
@click.option(
    "--skip-stage4",
    is_flag=True,
    default=False,
    help="Skip Stage 4 verification even when Stage 3 generates Markdown.",
)
@click.option(
    "--strict",
    is_flag=True,
    default=False,
    help="Exit with non-zero status code if Stage 4 marks any sheet FAIL.",
)
@click.option(
    "--config",
    "config_path",
    type=click.Path(exists=True, dir_okay=False, path_type=Path),
    default=None,
    help="Optional local YAML config file overriding config/default.yaml.",
)
def run_cmd(
    project_name: str | None,
    input_path: Path | None,
    run_id: str | None,
    output_dir: Path | None,
    snapshot_input: bool,
    convert_legacy: bool | None,
    converter_backend: str | None,
    mode_override: str | None,
    book_filter: str | None,
    sheet_filter: str | None,
    skip_stage4: bool,
    strict: bool,
    config_path: Path | None,
) -> None:
    """Run the full pipeline end-to-end (Stage 1 -> Stage 2 -> Stage 3 -> Stage 4)."""
    legacy_overrides: dict[str, object] = {}
    if convert_legacy is not None:
        legacy_overrides["enabled"] = convert_legacy
    if converter_backend is not None:
        legacy_overrides["backend"] = converter_backend
        if convert_legacy is None:
            legacy_overrides["enabled"] = True
    overrides = (
        {"stage1": {"legacy_conversion": legacy_overrides}} if legacy_overrides else None
    )
    cfg = load_config(config_path=config_path, overrides=overrides)
    input_root = Path(cfg.paths.input_dir)
    output_root = Path(cfg.paths.output_dir)

    if input_path is not None:
        resolved_input = input_path
    elif project_name is not None:
        resolved_input = input_root / project_name
        if not resolved_input.exists():
            raise click.ClickException(f"Project input directory not found: {resolved_input}")
    else:
        resolved_input = input_root

    effective_project = (
        project_name
        if project_name is not None
        else (infer_project_name(resolved_input) if input_path is not None else "default")
    )

    if output_dir is not None:
        resolved_output = output_dir
        effective_run_id = run_id or output_dir.name
    else:
        resolved_output, effective_project, effective_run_id = create_run_dir(
            output_root,
            effective_project,
            run_id=run_id,
        )

    # Stage 1
    inv_report, _, _ = run_stage1(
        resolved_input,
        resolved_output,
        cfg,
        snapshot_input=snapshot_input,
        project_name=effective_project,
        run_id=effective_run_id,
    )
    s1_selected = sum(1 for wb in inv_report.workbooks for s in wb.sheets if s.selected)
    click.echo(
        f"[1/4] Stage 1 completed: {len(inv_report.workbooks)} workbooks, "
        f"{s1_selected} selected sheets"
    )

    # Stage 2
    metas = run_stage2(
        resolved_output,
        cfg,
        book_filter=book_filter,
        sheet_filter=sheet_filter,
    )
    s2_sheets = sum(len(m.sheets) for m in metas)
    click.echo(f"[2/4] Stage 2 completed: {len(metas)} workbooks, {s2_sheets} sheets preprocessed")

    # Stage 3
    typed_mode = cast(LLMMode | None, mode_override)
    run_log, _ = run_stage3(
        resolved_output,
        cfg,
        mode_override=typed_mode,
        book_filter=book_filter,
        sheet_filter=sheet_filter,
    )
    s3_ok = sum(1 for e in run_log.entries if e.status == "success")
    s3_exp = sum(1 for e in run_log.entries if e.status == "exported")
    s3_fail = sum(1 for e in run_log.entries if e.status == "failed")
    click.echo(
        f"[3/4] Stage 3 completed (mode={run_log.mode}): "
        f"{len(run_log.entries)} sheets (success={s3_ok}, exported={s3_exp}, failed={s3_fail})"
    )

    # Stage 4 (runs automatically when Markdown was generated)
    if skip_stage4:
        click.echo("[4/4] Stage 4 skipped (--skip-stage4).")
    elif run_log.mode == "export_only":
        click.echo(
            "[4/4] Stage 4 skipped in export_only mode "
            "(no Markdown generated; run stage3 with an LLM mode first)."
        )
    else:
        audit_report, _, audit_md = run_stage4(
            resolved_output,
            cfg,
            book_filter=book_filter,
            sheet_filter=sheet_filter,
        )
        p_cnt = audit_report.summary_counts.get("PASS", 0)
        w_cnt = audit_report.summary_counts.get("WARN", 0)
        f_cnt = audit_report.summary_counts.get("FAIL", 0)
        click.echo(
            f"[4/4] Stage 4 completed (tokenizer={audit_report.tokenizer_used}): "
            f"PASS={p_cnt}, WARN={w_cnt}, FAIL={f_cnt}"
        )
        click.echo(f"  - Audit Report: {audit_md}")
        if strict and f_cnt > 0:
            raise click.ClickException(
                f"Stage 4 strict check failed: {f_cnt} sheet(s) marked FAIL."
            )

    click.echo(f"Pipeline run completed: {resolved_output}")


@main.command("runs")
@click.option(
    "--project",
    "project_name",
    type=str,
    default=None,
    help="Filter runs by project name.",
)
@click.option(
    "--output-root",
    "output_root",
    type=click.Path(file_okay=False, path_type=Path),
    default=None,
    help="Output root directory (defaults to config paths.output_dir).",
)
@click.option(
    "--config",
    "config_path",
    type=click.Path(exists=True, dir_okay=False, path_type=Path),
    default=None,
    help="Optional local YAML config file overriding config/default.yaml.",
)
def runs_cmd(
    project_name: str | None,
    output_root: Path | None,
    config_path: Path | None,
) -> None:
    """List recorded pipeline runs from run_manifest.json."""
    cfg = load_config(config_path=config_path)
    root = output_root if output_root is not None else Path(cfg.paths.output_dir)
    entries = list_runs(root, project_name=project_name)

    if not entries:
        click.echo("No runs found.")
        return

    click.echo(f"{'PROJECT':<20} {'RUN_ID':<20} {'STAGES':<26} {'SNAP':<5} PATH")
    for run_dir, manifest in entries:
        stage_summary = ",".join(
            f"{k}:{v.status}" for k, v in sorted(manifest.stages.items())
        ) or "-"
        snap = "yes" if manifest.input_snapshot_used else "no"
        click.echo(
            f"{manifest.project_name:<20} {manifest.run_id:<20} {stage_summary:<26} "
            f"{snap:<5} {run_dir}"
        )


@main.command("ui")
@click.option(
    "--host",
    type=str,
    default="127.0.0.1",
    show_default=True,
    help="Bind address (defaults to localhost only for confidential design documents).",
)
@click.option(
    "--port",
    type=int,
    default=8765,
    show_default=True,
    help="Local TCP port for the workbench server.",
)
@click.option(
    "--no-browser",
    is_flag=True,
    default=False,
    help="Do not automatically open a web browser on startup.",
)
@click.option(
    "--config",
    "config_path",
    type=click.Path(exists=True, dir_okay=False, path_type=Path),
    default=None,
    help="Optional local YAML config file overriding config/default.yaml.",
)
def ui_cmd(
    host: str,
    port: int,
    no_browser: bool,
    config_path: Path | None,
) -> None:
    """Launch the local offline Web UI workbench (requires optional [ui] dependencies)."""
    try:
        import uvicorn

        from excel_doc2md.ui import create_app
    except ImportError as exc:
        raise click.ClickException(
            'Web UI dependencies are not installed. Install with: uv pip install -e ".[ui]" '
            '(or pip install -e ".[ui]")'
        ) from exc

    app = create_app(config_path=config_path)
    url = f"http://{host}:{port}"
    click.echo(f"Starting excel-document2markdown Local Workbench at {url}")
    click.echo("Press Ctrl+C to stop.")

    if not no_browser:
        import threading
        import webbrowser

        threading.Timer(1.0, lambda: webbrowser.open(url)).start()

    uvicorn.run(app, host=host, port=port, log_level="info")


if __name__ == "__main__":
    main()
