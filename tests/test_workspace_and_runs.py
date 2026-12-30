"""Unit and CLI tests for 2-level project/run workspace, mirroring, snapshotting, and filters."""

from __future__ import annotations

import shutil
from pathlib import Path

from click.testing import CliRunner

from excel_doc2md.cli import main as cli_main
from excel_doc2md.config import load_config
from excel_doc2md.stage1_inventory import run_stage1, scan_input
from excel_doc2md.stage2_preprocess import run_stage2
from excel_doc2md.utils.sanitize import sanitize_relative_book_slug
from excel_doc2md.utils.workspace import create_run_dir, load_run_manifest


def test_create_run_dir_handles_same_second_collisions(tmp_path: Path) -> None:
    out_root = tmp_path / "output"
    d1, p1, id1 = create_run_dir(out_root, "order_sys", run_id="20261230_101500")
    # Explicit run_id creates exact folder; auto run_id collision appends _01, _02
    assert p1 == "order_sys"
    assert id1 == "20261230_101500"
    assert d1 == out_root / "order_sys" / "20261230_101500"

    # Simulate two auto-generated runs in the same second
    d_auto1, _, id_a1 = create_run_dir(out_root, "auto_proj")
    d_auto2, _, id_a2 = create_run_dir(out_root, "auto_proj")
    assert d_auto1 != d_auto2
    assert id_a1 != id_a2


def test_relative_book_slug_mirroring_and_stability(dummy_suite, tmp_path: Path) -> None:
    # Nested directory layout with stem collision (.xlsx + .xlsm)
    proj_in = tmp_path / "input" / "案件A"
    (proj_in / "画面").mkdir(parents=True)
    (proj_in / "バッチ").mkdir(parents=True)

    shutil.copy2(dummy_suite.main_xlsx, proj_in / "画面" / "spec.xlsx")
    shutil.copy2(dummy_suite.macro_xlsm, proj_in / "画面" / "spec.xlsm")
    shutil.copy2(dummy_suite.macro_xlsm, proj_in / "バッチ" / "daily.xlsm")

    cfg = load_config(dotenv_path=None, env={})
    rep1 = scan_input(proj_in, cfg)

    slugs1 = {wb.relative_path: wb.book_slug for wb in rep1.workbooks}
    assert slugs1["画面/spec.xlsx"] == "画面/spec_xlsx"
    assert slugs1["画面/spec.xlsm"] == "画面/spec_xlsm"
    assert slugs1["バッチ/daily.xlsm"] == "バッチ/daily"
    assert all(len(wb.file_sha256) == 64 for wb in rep1.workbooks)

    # Adding another file in a sibling folder must NOT shift existing book_slugs
    (proj_in / "00_new_folder").mkdir()
    shutil.copy2(dummy_suite.macro_xlsm, proj_in / "00_new_folder" / "extra.xlsm")
    rep2 = scan_input(proj_in, cfg)
    slugs2 = {wb.relative_path: wb.book_slug for wb in rep2.workbooks}
    assert slugs2["バッチ/daily.xlsm"] == slugs1["バッチ/daily.xlsm"]
    assert slugs2["画面/spec.xlsx"] == slugs1["画面/spec.xlsx"]

    # Very long nested paths safely bounded for Windows MAX_PATH
    long_rel = "/".join(["とても長いフォルダ名" * 4] * 4) + "/long_spec.xlsx"
    bounded = sanitize_relative_book_slug(long_rel, max_total_length=120)
    assert len(bounded) <= 120


def test_single_file_input_and_snapshot_isolation(dummy_suite, tmp_path: Path) -> None:
    cfg = load_config(dotenv_path=None, env={})
    src_copy = tmp_path / "source" / "single_spec.xlsx"
    src_copy.parent.mkdir(parents=True)
    shutil.copy2(dummy_suite.main_xlsx, src_copy)

    run_dir = tmp_path / "output" / "single_spec" / "20261230_120000"
    report, _, _ = run_stage1(
        src_copy,
        run_dir,
        cfg,
        snapshot_input=True,
        project_name="single_spec",
        run_id="20261230_120000",
    )
    assert len(report.workbooks) == 1
    assert report.workbooks[0].book_slug == "single_spec"
    assert (run_dir / "input_snapshot" / "single_spec.xlsx").is_file()

    # Delete original input file -> Stage 2 MUST still succeed using input_snapshot!
    src_copy.unlink()
    metas = run_stage2(run_dir, cfg)
    assert len(metas) == 1
    assert len(metas[0].sheets) == 3

    manifest = load_run_manifest(run_dir)
    assert manifest is not None
    assert manifest.input_snapshot_used is True
    assert manifest.stages["stage1"].status == "completed"
    assert manifest.stages["stage2"].status == "completed"


def test_cli_project_two_level_workflow_filters_and_runs_list(
    dummy_suite,
    tmp_path: Path,
) -> None:
    # Prepare isolated workspace config pointing to tmp_path
    ws_in = tmp_path / "ws_input"
    ws_out = tmp_path / "ws_output"
    proj_dir = ws_in / "order_proj"
    (proj_dir / "sub").mkdir(parents=True)
    shutil.copy2(dummy_suite.main_xlsx, proj_dir / "sub" / "main_spec.xlsx")
    shutil.copy2(dummy_suite.macro_xlsm, proj_dir / "macro_spec.xlsm")

    local_cfg = tmp_path / "local.yaml"
    local_cfg.write_text(
        f"paths:\n  input_dir: {ws_in.as_posix()}\n  output_dir: {ws_out.as_posix()}\n",
        encoding="utf-8",
    )

    runner = CliRunner()

    # 1. Stage 1 using --project (automatically scans ws_in/order_proj -> ws_out/order_proj/<run>)
    r1 = runner.invoke(
        cli_main,
        ["stage1", "--project", "order_proj", "--config", str(local_cfg)],
    )
    assert r1.exit_code == 0, r1.output
    assert "Project:  order_proj" in r1.output
    assert (ws_out / "order_proj" / "latest_run.json").is_file()

    # 2. Stage 2 using --project with --book and --sheet filters (auto-resolves latest run!)
    r2 = runner.invoke(
        cli_main,
        [
            "stage2",
            "--project",
            "order_proj",
            "--book",
            "main_spec",
            "--sheet",
            "テーブル定義",
            "--config",
            str(local_cfg),
        ],
    )
    assert r2.exit_code == 0, r2.output
    assert "Stage 2 completed: 1 workbooks, 1 sheets preprocessed" in r2.output

    # 3. Single-file CLI invocation
    single_file = proj_dir / "macro_spec.xlsm"
    r_single = runner.invoke(
        cli_main,
        ["stage1", "--input", str(single_file), "--config", str(local_cfg)],
    )
    assert r_single.exit_code == 0, r_single.output
    assert "Project:  macro_spec" in r_single.output

    # 4. List runs via `excel-doc2md runs`
    r_runs = runner.invoke(cli_main, ["runs", "--config", str(local_cfg)])
    assert r_runs.exit_code == 0, r_runs.output
    assert "order_proj" in r_runs.output
    assert "macro_spec" in r_runs.output
    assert "stage1:completed,stage2:completed" in r_runs.output
