"""Local legacy spreadsheet (.xls / .xlsb / .ods -> .xlsx) auto-conversion adapters.

Supports two 100% local backends (zero external network traffic):
  1. LibreOffice headless (`soffice --headless --convert-to xlsx`) on Linux/macOS/Windows,
     using an isolated temporary UserInstallation profile per call to avoid lock collisions.
  2. Microsoft Excel COM automation (`Excel.Application` via PowerShell) on Windows,
     requiring zero extra Python dependencies and passing Unicode paths safely via env vars.
"""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
import zipfile
from abc import ABC, abstractmethod
from dataclasses import dataclass
from pathlib import Path

from excel_doc2md.config import LegacyConversionConfig

_WINDOWS_SOFFICE_CANDIDATES = (
    Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
    Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
)
_MACOS_SOFFICE_CANDIDATES = (
    Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
)

_EXCEL_COM_POWERSHELL_SCRIPT = r"""
$ErrorActionPreference = 'Stop'
$src = $env:EXCEL_DOC2MD_SRC
$dst = $env:EXCEL_DOC2MD_DST
$excel = $null
$wb = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false
    $excel.AskToUpdateLinks = $false
    $wb = $excel.Workbooks.Open($src, 0, $true)
    $wb.SaveAs($dst, 51)
} finally {
    if ($wb -ne $null) {
        try { $wb.Close($false) } catch {}
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb)
    }
    if ($excel -ne $null) {
        try { $excel.Quit() } catch {}
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
""".strip()


@dataclass(frozen=True)
class ConversionResult:
    """Outcome of converting one legacy spreadsheet into .xlsx."""

    success: bool
    source_path: Path
    output_path: Path | None = None
    backend: str = ""
    error: str | None = None


class LegacyExcelConverter(ABC):
    """Abstract local converter interface for legacy Excel/spreadsheet formats."""

    backend_name: str = "custom"

    @abstractmethod
    def is_available(self) -> bool:
        """Return True if this converter backend can execute in the current environment."""

    @abstractmethod
    def convert_to_xlsx(
        self,
        source_path: Path,
        dest_xlsx_path: Path,
        *,
        timeout_sec: int = 120,
    ) -> ConversionResult:
        """Convert source_path to a valid .xlsx file at dest_xlsx_path without mutating source."""


def find_soffice_binary(configured_path: str = "") -> Path | None:
    """Locate LibreOffice `soffice` executable across PATH and standard install directories."""
    if configured_path.strip():
        cand = Path(configured_path.strip())
        if cand.is_file():
            return cand
        found_custom = shutil.which(configured_path.strip())
        if found_custom:
            return Path(found_custom)
        return None

    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return Path(found)

    if sys.platform == "win32":
        for cand in _WINDOWS_SOFFICE_CANDIDATES:
            if cand.is_file():
                return cand
    elif sys.platform == "darwin":
        for cand in _MACOS_SOFFICE_CANDIDATES:
            if cand.is_file():
                return cand

    return None


class LibreOfficeConverter(LegacyExcelConverter):
    """Convert legacy spreadsheets via LibreOffice headless CLI."""

    backend_name = "libreoffice"

    def __init__(self, soffice_path: str = "") -> None:
        self._configured_path = soffice_path

    def _binary(self) -> Path | None:
        return find_soffice_binary(self._configured_path)

    def is_available(self) -> bool:
        return self._binary() is not None

    def convert_to_xlsx(
        self,
        source_path: Path,
        dest_xlsx_path: Path,
        *,
        timeout_sec: int = 120,
    ) -> ConversionResult:
        binary = self._binary()
        if binary is None:
            return ConversionResult(
                success=False,
                source_path=source_path,
                backend=self.backend_name,
                error="LibreOffice (soffice) executable not found",
            )

        src_resolved = source_path.resolve()
        dest_xlsx_path.parent.mkdir(parents=True, exist_ok=True)

        with tempfile.TemporaryDirectory(prefix="excel_doc2md_lo_") as tmp_dir_str:
            tmp_dir = Path(tmp_dir_str)
            profile_dir = tmp_dir / "profile"
            out_dir = tmp_dir / "out"
            profile_dir.mkdir()
            out_dir.mkdir()

            cmd = [
                str(binary),
                "--headless",
                "--nologo",
                "--nodefault",
                "--nofirststartwizard",
                f"-env:UserInstallation={profile_dir.as_uri()}",
                "--convert-to",
                "xlsx",
                "--outdir",
                str(out_dir),
                str(src_resolved),
            ]
            try:
                proc = subprocess.run(
                    cmd,
                    capture_output=True,
                    text=True,
                    timeout=timeout_sec,
                    check=False,
                )
            except subprocess.TimeoutExpired:
                return ConversionResult(
                    success=False,
                    source_path=source_path,
                    backend=self.backend_name,
                    error=f"LibreOffice conversion timed out after {timeout_sec}s",
                )
            except OSError as exc:
                return ConversionResult(
                    success=False,
                    source_path=source_path,
                    backend=self.backend_name,
                    error=f"Failed to invoke LibreOffice: {exc}",
                )

            if proc.returncode != 0:
                stderr = (proc.stderr or proc.stdout or "").strip()
                detail = stderr.splitlines()[-1] if stderr else f"exit code {proc.returncode}"
                return ConversionResult(
                    success=False,
                    source_path=source_path,
                    backend=self.backend_name,
                    error=f"LibreOffice error: {detail}",
                )

            produced = out_dir / f"{src_resolved.stem}.xlsx"
            if not produced.is_file():
                candidates = sorted(out_dir.glob("*.xlsx"))
                produced = candidates[0] if candidates else produced

            if not produced.is_file() or not zipfile.is_zipfile(produced):
                return ConversionResult(
                    success=False,
                    source_path=source_path,
                    backend=self.backend_name,
                    error="LibreOffice did not produce a valid .xlsx archive",
                )

            shutil.copy2(produced, dest_xlsx_path)

        return ConversionResult(
            success=True,
            source_path=source_path,
            output_path=dest_xlsx_path,
            backend=self.backend_name,
        )


def _find_powershell_binary() -> Path | None:
    if sys.platform != "win32":
        return None
    for name in ("powershell.exe", "powershell", "pwsh.exe", "pwsh"):
        found = shutil.which(name)
        if found:
            return Path(found)
    return None


class ExcelComConverter(LegacyExcelConverter):
    """Convert legacy spreadsheets on Windows via native Microsoft Excel COM automation."""

    backend_name = "excel_com"

    def is_available(self) -> bool:
        return _find_powershell_binary() is not None

    def convert_to_xlsx(
        self,
        source_path: Path,
        dest_xlsx_path: Path,
        *,
        timeout_sec: int = 120,
    ) -> ConversionResult:
        ps_bin = _find_powershell_binary()
        if ps_bin is None:
            return ConversionResult(
                success=False,
                source_path=source_path,
                backend=self.backend_name,
                error="Excel COM conversion is only available on Windows with PowerShell",
            )

        src_resolved = source_path.resolve()
        dest_resolved = dest_xlsx_path.resolve()
        dest_resolved.parent.mkdir(parents=True, exist_ok=True)
        if dest_resolved.exists():
            dest_resolved.unlink()

        env = dict(os.environ)
        env["EXCEL_DOC2MD_SRC"] = str(src_resolved)
        env["EXCEL_DOC2MD_DST"] = str(dest_resolved)

        cmd = [
            str(ps_bin),
            "-NoProfile",
            "-NonInteractive",
            "-ExecutionPolicy",
            "Bypass",
            "-Command",
            _EXCEL_COM_POWERSHELL_SCRIPT,
        ]
        try:
            proc = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                timeout=timeout_sec,
                env=env,
                check=False,
            )
        except subprocess.TimeoutExpired:
            return ConversionResult(
                success=False,
                source_path=source_path,
                backend=self.backend_name,
                error=f"Excel COM conversion timed out after {timeout_sec}s",
            )
        except OSError as exc:
            return ConversionResult(
                success=False,
                source_path=source_path,
                backend=self.backend_name,
                error=f"Failed to invoke PowerShell for Excel COM: {exc}",
            )

        if proc.returncode != 0:
            stderr = (proc.stderr or proc.stdout or "").strip()
            detail = stderr.splitlines()[-1] if stderr else f"exit code {proc.returncode}"
            return ConversionResult(
                success=False,
                source_path=source_path,
                backend=self.backend_name,
                error=f"Excel COM error: {detail}",
            )

        if not dest_resolved.is_file() or not zipfile.is_zipfile(dest_resolved):
            return ConversionResult(
                success=False,
                source_path=source_path,
                backend=self.backend_name,
                error="Excel COM did not produce a valid .xlsx archive",
            )

        return ConversionResult(
            success=True,
            source_path=source_path,
            output_path=dest_resolved,
            backend=self.backend_name,
        )


def resolve_legacy_converter(cfg: LegacyConversionConfig) -> LegacyExcelConverter | None:
    """Resolve an available local converter backend according to configuration."""
    if cfg.backend == "libreoffice":
        lo = LibreOfficeConverter(cfg.soffice_path)
        return lo if lo.is_available() else None

    if cfg.backend == "excel_com":
        com = ExcelComConverter()
        return com if com.is_available() else None

    # backend == "auto": prefer headless LibreOffice if present, else Windows Excel COM
    lo = LibreOfficeConverter(cfg.soffice_path)
    if lo.is_available():
        return lo

    com = ExcelComConverter()
    if com.is_available():
        return com

    return None
