"""Unit and pipeline tests for local legacy .xls/.xlsb/.ods -> .xlsx auto-conversion hook."""

from __future__ import annotations

import shutil
from pathlib import Path
from types import SimpleNamespace
from typing import Any

from click.testing import CliRunner
from openpyxl import Workbook

from excel_doc2md.cli import main as cli_main
from excel_doc2md.config import LegacyConversionConfig, load_config
from excel_doc2md.stage1_inventory import run_stage1
from excel_doc2md.stage2_preprocess import run_stage2
from excel_doc2md.stage3_reconstruct import run_stage3
from excel_doc2md.utils.legacy_converter import (
    ConversionResult,
    ExcelComConverter,
    LegacyExcelConverter,
    LibreOfficeConverter,
    resolve_legacy_converter,
)
from excel_doc2md.utils.workspace import load_run_manifest


class _FakeLegacyConverter(LegacyExcelConverter):
    """Offline mock converter creating a valid synthetic .xlsx for any .xls input."""

    backend_name = "mock_libreoffice"

    def __init__(self, *, fail_filename: str | None = None) -> None:
        self.calls: list[tuple[Path, Path]] = []
        self._fail_filename = fail_filename

    def is_available(self) -> bool:
        return True

    def convert_to_xlsx(
        self,
        source_path: Path,
        dest_xlsx_path: Path,
        *,
        timeout_sec: int = 120,
    ) -> ConversionResult:
        self.calls.append((source_path, dest_xlsx_path))
        if self._fail_filename and source_path.name == self._fail_filename:
            return ConversionResult(
                success=False,
                source_path=source_path,
                backend=self.backend_name,
                error="Simulated password-protected .xls failure",
            )

        dest_xlsx_path.parent.mkdir(parents=True, exist_ok=True)
        wb = Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "旧設計仕様"
        ws["A1"] = "機能ID"
        ws["B1"] = "説明"
        ws["A2"] = "LEGACY_FUNC_001"
        ws["B2"] = "旧.xls形式から自動変換された仕様内容"
        wb.save(dest_xlsx_path)
        wb.close()
        return ConversionResult(
            success=True,
            source_path=source_path,
            output_path=dest_xlsx_path,
            backend=self.backend_name,
        )


def test_legacy_conversion_stage1_through_stage3_without_mutating_input(
    dummy_suite,
    tmp_path: Path,
) -> None:
    cfg = load_config(
        dotenv_path=None,
        env={},
        overrides={"stage1": {"legacy_conversion": {"enabled": True}}},
    )
    run_dir = tmp_path / "legacy_run"
    fake_conv = _FakeLegacyConverter()

    # Run Stage 1 with mocked legacy converter
    inv, _, summary_md = run_stage1(
        dummy_suite.output_dir,
        run_dir,
        cfg,
        converter=fake_conv,
    )

    # Original input directory must remain untouched (no .xlsx created next to 03_old_format.xls)
    assert not (dummy_suite.output_dir / "legacy" / "03_old_format.xlsx").exists()
    assert len(fake_conv.calls) == 1
    assert fake_conv.calls[0][0].name == "03_old_format.xls"

    # Legacy file converted into stage1/converted/legacy/03_old_format.xlsx and scanned
    assert inv.unsupported_files == []
    assert len(inv.workbooks) == 3
    converted_wb = next(
        wb for wb in inv.workbooks if wb.relative_path == "legacy/03_old_format.xls"
    )
    assert converted_wb.extension == ".xls"
    assert converted_wb.converted_from == "legacy/03_old_format.xls"
    assert converted_wb.conversion_backend == "mock_libreoffice"
    assert converted_wb.resolved_source_path == "converted/legacy/03_old_format.xlsx"
    assert (run_dir / "stage1" / "converted" / "legacy" / "03_old_format.xlsx").is_file()

    md_summary_text = summary_md.read_text(encoding="utf-8")
    assert "うち旧形式自動変換: 1 件" in md_summary_text
    assert "[自動変換済: `mock_libreoffice`]" in md_summary_text

    manifest = load_run_manifest(run_dir)
    assert manifest is not None
    assert manifest.stages["stage1"].summary["converted_legacy_books"] == 1

    # Stage 2 transparently reads stage1/converted/... and preprocesses the converted workbook!
    metas = run_stage2(run_dir, cfg)
    assert len(metas) == 3
    legacy_meta = next(m for m in metas if m.relative_path == "legacy/03_old_format.xls")
    assert len(legacy_meta.sheets) == 1
    html_text = (run_dir / "stage2" / legacy_meta.sheets[0].html_path).read_text(encoding="utf-8")
    assert "LEGACY_FUNC_001" in html_text

    # Stage 3 (export_only) also processes the converted legacy workbook seamlessly
    run_log, _ = run_stage3(run_dir, cfg)
    assert any(
        e.book_slug == legacy_meta.book_slug and e.status == "exported" for e in run_log.entries
    )


def test_legacy_conversion_failure_and_stem_collision_handled_gracefully(
    dummy_suite,
    tmp_path: Path,
) -> None:
    # Add a same-stem .xls alongside 01_sample_system_spec.xlsx in a copied workspace
    work_in = tmp_path / "in_collision"
    shutil.copytree(dummy_suite.output_dir, work_in)
    (work_in / "01_sample_system_spec.xls").write_bytes(b"DUMMY_SAME_STEM_XLS")

    cfg = load_config(
        dotenv_path=None,
        env={},
        overrides={"stage1": {"legacy_conversion": {"enabled": True}}},
    )
    run_dir = tmp_path / "collision_run"

    # Fail 03_old_format.xls, succeed on 01_sample_system_spec.xls
    fake_conv = _FakeLegacyConverter(fail_filename="03_old_format.xls")
    inv, _, _ = run_stage1(work_in, run_dir, cfg, converter=fake_conv)

    # Failed .xls recorded gracefully in unsupported_files without crashing other workbooks
    assert len(inv.unsupported_files) == 1
    assert inv.unsupported_files[0].path == "legacy/03_old_format.xls"
    assert "legacy_conversion_failed" in inv.unsupported_files[0].reason
    assert "password-protected" in inv.unsupported_files[0].reason

    # Same-stem .xlsx and .xls received disambiguated book slugs!
    slugs = {wb.relative_path: wb.book_slug for wb in inv.workbooks}
    assert slugs["01_sample_system_spec.xlsx"] == "01_sample_system_spec_xlsx"
    assert slugs["01_sample_system_spec.xls"] == "01_sample_system_spec_xls"


def test_libreoffice_and_excel_com_adapters_and_auto_resolution(
    tmp_path: Path,
    monkeypatch: Any,
) -> None:
    # 1. LibreOfficeConverter command invocation with isolated UserInstallation profile
    src_xls = tmp_path / "設計書 (旧).xls"
    src_xls.write_bytes(b"FAKE_XLS")
    dst_xlsx = tmp_path / "out" / "設計書 (旧).xlsx"

    captured_cmd: list[str] = []

    def _fake_lo_run(cmd: list[str], **kwargs: Any) -> Any:
        captured_cmd.extend(cmd)
        outdir = Path(cmd[cmd.index("--outdir") + 1])
        wb = Workbook()
        wb.save(outdir / f"{src_xls.stem}.xlsx")
        wb.close()
        return SimpleNamespace(returncode=0, stdout="", stderr="")

    monkeypatch.setattr(
        "excel_doc2md.utils.legacy_converter.find_soffice_binary",
        lambda _p="": Path("/usr/bin/soffice"),
    )
    monkeypatch.setattr("excel_doc2md.utils.legacy_converter.subprocess.run", _fake_lo_run)

    lo_conv = LibreOfficeConverter()
    assert lo_conv.is_available() is True
    res = lo_conv.convert_to_xlsx(src_xls, dst_xlsx, timeout_sec=60)
    assert res.success is True
    assert dst_xlsx.is_file()
    assert "--headless" in captured_cmd
    assert any(arg.startswith("-env:UserInstallation=") for arg in captured_cmd)

    # 2. ExcelComConverter passes Unicode paths safely via env vars on Windows
    captured_env: dict[str, str] = {}

    def _fake_ps_run(cmd: list[str], **kwargs: Any) -> Any:
        captured_env.update(kwargs["env"])
        wb = Workbook()
        wb.save(Path(kwargs["env"]["EXCEL_DOC2MD_DST"]))
        wb.close()
        return SimpleNamespace(returncode=0, stdout="", stderr="")

    monkeypatch.setattr(
        "excel_doc2md.utils.legacy_converter._find_powershell_binary",
        lambda: Path("C:/Windows/System32/WindowsPowerShell/v1.0/powershell.exe"),
    )
    monkeypatch.setattr("excel_doc2md.utils.legacy_converter.subprocess.run", _fake_ps_run)

    dst_com = tmp_path / "out_com" / "設計書 (旧).xlsx"
    com_conv = ExcelComConverter()
    assert com_conv.is_available() is True
    res_com = com_conv.convert_to_xlsx(src_xls, dst_com, timeout_sec=60)
    assert res_com.success is True
    assert dst_com.is_file()
    assert captured_env["EXCEL_DOC2MD_SRC"] == str(src_xls.resolve())
    assert captured_env["EXCEL_DOC2MD_DST"] == str(dst_com.resolve())

    # 3. Auto resolution prefers LibreOffice when available, else falls back to Excel COM
    resolved_auto = resolve_legacy_converter(LegacyConversionConfig(enabled=True, backend="auto"))
    assert isinstance(resolved_auto, LibreOfficeConverter)

    monkeypatch.setattr(
        "excel_doc2md.utils.legacy_converter.find_soffice_binary",
        lambda _p="": None,
    )
    resolved_fallback = resolve_legacy_converter(
        LegacyConversionConfig(enabled=True, backend="auto")
    )
    assert isinstance(resolved_fallback, ExcelComConverter)


def test_cli_stage1_convert_legacy_flag(
    dummy_suite,
    tmp_path: Path,
    monkeypatch: Any,
) -> None:
    fake_conv = _FakeLegacyConverter()
    monkeypatch.setattr(
        "excel_doc2md.stage1_inventory.scanner.resolve_legacy_converter",
        lambda _cfg: fake_conv,
    )

    runner = CliRunner()
    out_dir = tmp_path / "cli_legacy"
    result = runner.invoke(
        cli_main,
        [
            "stage1",
            "--input",
            str(dummy_suite.output_dir),
            "--output",
            str(out_dir),
            "--convert-legacy",
        ],
    )
    assert result.exit_code == 0, result.output
    assert "3 workbooks" in result.output
    assert "unsupported: 0" in result.output
    assert "Converted: 1 legacy workbook(s)" in result.output


def test_legacy_conversion_with_relative_output_dir_and_absolute_converter_output(
    dummy_suite,
    tmp_path: Path,
    monkeypatch: Any,
) -> None:
    """Regression test: relative stage1_dir vs converter returning .resolve()d absolute path."""

    class _AbsPathConverter(_FakeLegacyConverter):
        def convert_to_xlsx(
            self,
            source_path: Path,
            dest_xlsx_path: Path,
            *,
            timeout_sec: int = 120,
        ) -> ConversionResult:
            res = super().convert_to_xlsx(source_path, dest_xlsx_path, timeout_sec=timeout_sec)
            assert res.output_path is not None
            return ConversionResult(
                success=True,
                source_path=source_path,
                output_path=res.output_path.resolve(),
                backend="excel_com",
            )

    monkeypatch.chdir(tmp_path)
    cfg = load_config(
        dotenv_path=None,
        env={},
        overrides={"stage1": {"legacy_conversion": {"enabled": True}}},
    )
    rel_run_dir = Path("workspace/output/rel_proj/20261230_120000")
    inv, _, _ = run_stage1(
        dummy_suite.output_dir,
        rel_run_dir,
        cfg,
        converter=_AbsPathConverter(),
    )
    converted_wb = next(
        wb for wb in inv.workbooks if wb.relative_path == "legacy/03_old_format.xls"
    )
    assert converted_wb.resolved_source_path == "converted/legacy/03_old_format.xlsx"
    metas = run_stage2(rel_run_dir, cfg)
    assert len(metas) == 3
