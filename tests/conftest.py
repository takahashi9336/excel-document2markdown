"""Shared pytest fixtures dynamically generating synthetic dummy Excel workbooks."""

from __future__ import annotations

import sys
from pathlib import Path

import pytest

# Allow importing scripts/generate_dummy_excel.py directly in tests
_REPO_ROOT = Path(__file__).resolve().parents[1]
_SCRIPTS_DIR = _REPO_ROOT / "scripts"
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

from generate_dummy_excel import DummySuiteResult, generate_dummy_suite  # noqa: E402


@pytest.fixture(scope="session")
def dummy_suite(tmp_path_factory: pytest.TempPathFactory) -> DummySuiteResult:
    """Generate the full synthetic dummy Excel suite once per pytest session."""
    out_dir = tmp_path_factory.mktemp("dummy_excel_suite")
    return generate_dummy_suite(out_dir)
