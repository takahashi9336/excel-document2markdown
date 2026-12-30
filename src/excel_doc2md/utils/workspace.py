"""Project/Run workspace lifecycle, manifest persistence, and optional input snapshotting.

Output layout:
    <output_root>/
      <project_slug>/
        latest_run.json
        <YYYYMMDD_HHMMSS>/         (or <YYYYMMDD_HHMMSS>_01 on same-second collision)
          run_manifest.json
          input_snapshot/          (optional: self-contained copy for UI / archival jobs)
          stage1/
          stage2/
          stage3/
          stage4/
"""

from __future__ import annotations

import json
import shutil
from datetime import datetime
from pathlib import Path
from typing import Any

from excel_doc2md import __version__
from excel_doc2md.config import PipelineConfig
from excel_doc2md.models import (
    RunManifest,
    StageExecutionStatus,
    StageStatusRecord,
    utc_now_iso,
)
from excel_doc2md.utils.sanitize import read_text_utf8, sanitize_slug, write_text_utf8

_LATEST_RUN_FILE = "latest_run.json"
_MANIFEST_FILE = "run_manifest.json"


def generate_run_id(now: datetime | None = None) -> str:
    """Generate a local-time timestamp run ID (YYYYMMDD_HHMMSS)."""
    dt = now or datetime.now()
    return dt.strftime("%Y%m%d_%H%M%S")


def infer_project_name(input_path: Path, *, max_length: int = 40) -> str:
    """Derive a clean default project name from an input directory or single Excel file."""
    raw = input_path.stem if input_path.is_file() else input_path.name
    return sanitize_slug(raw or "default", max_length=max_length, fallback="default")


def create_run_dir(
    output_root: Path,
    project_name: str,
    *,
    run_id: str | None = None,
    max_slug_length: int = 40,
) -> tuple[Path, str, str]:
    """Create a collision-free run directory under <output_root>/<project_slug>/<run_id>/.

    Returns:
        (run_dir, project_slug, effective_run_id)
    """
    project_slug = sanitize_slug(project_name, max_length=max_slug_length, fallback="default")
    project_dir = output_root / project_slug
    project_dir.mkdir(parents=True, exist_ok=True)

    base_run_id = (
        sanitize_slug(run_id, max_length=40, fallback=generate_run_id())
        if run_id
        else generate_run_id()
    )
    candidate_id = base_run_id
    run_dir = project_dir / candidate_id

    # If auto-generated run_id collides (e.g., rapid sequential runs or concurrent UI jobs),
    # append a deterministic numeric suffix instead of overwriting.
    if run_id is None:
        counter = 1
        while run_dir.exists():
            candidate_id = f"{base_run_id}_{counter:02d}"
            run_dir = project_dir / candidate_id
            counter += 1

    run_dir.mkdir(parents=True, exist_ok=True)
    record_latest_run(project_dir, candidate_id)
    return run_dir, project_slug, candidate_id


def record_latest_run(project_dir: Path, run_id: str) -> None:
    """Write latest_run.json pointer inside a project directory."""
    payload = {"latest_run_id": run_id, "updated_at": utc_now_iso()}
    write_text_utf8(
        project_dir / _LATEST_RUN_FILE,
        json.dumps(payload, ensure_ascii=False, indent=2) + "\n",
    )


def resolve_latest_run_dir(
    output_root: Path,
    project_name: str,
    *,
    max_slug_length: int = 40,
) -> Path:
    """Resolve the most recent run directory for a given project."""
    project_slug = sanitize_slug(project_name, max_length=max_slug_length, fallback="default")
    project_dir = output_root / project_slug
    if not project_dir.is_dir():
        raise FileNotFoundError(
            f"No output directory found for project '{project_name}' at: {project_dir}"
        )

    latest_file = project_dir / _LATEST_RUN_FILE
    if latest_file.is_file():
        try:
            data = json.loads(read_text_utf8(latest_file))
            latest_id = data.get("latest_run_id")
            if isinstance(latest_id, str) and (project_dir / latest_id).is_dir():
                return project_dir / latest_id
        except json.JSONDecodeError:
            pass

    # Fallback: pick lexicographically latest subdirectory containing manifest or stage1 output
    candidates = sorted(
        (
            d
            for d in project_dir.iterdir()
            if d.is_dir()
            and ((d / _MANIFEST_FILE).is_file() or (d / "stage1" / "inventory.json").is_file())
        ),
        key=lambda p: p.name,
    )
    if not candidates:
        raise FileNotFoundError(
            f"No completed runs found under project directory: {project_dir}"
        )
    return candidates[-1]


def resolve_existing_run_dir(
    output_root: Path,
    *,
    project_name: str | None = None,
    run_id: str | None = None,
    explicit_output: Path | None = None,
    max_slug_length: int = 40,
) -> Path:
    """Resolve an existing run directory from explicit --output or --project/--run-id."""
    if explicit_output is not None:
        return explicit_output
    if project_name is None:
        raise ValueError("Either --project or --output must be specified.")
    if run_id is not None:
        project_slug = sanitize_slug(project_name, max_length=max_slug_length, fallback="default")
        target = output_root / project_slug / run_id
        if not target.is_dir():
            raise FileNotFoundError(f"Run directory not found: {target}")
        return target
    return resolve_latest_run_dir(output_root, project_name, max_slug_length=max_slug_length)


def snapshot_input_files(
    input_path: Path,
    run_dir: Path,
    *,
    allowed_extensions: set[str],
) -> Path:
    """Copy target input file(s) into <run_dir>/input_snapshot/ for self-contained execution."""
    snapshot_dir = run_dir / "input_snapshot"
    snapshot_dir.mkdir(parents=True, exist_ok=True)

    if input_path.is_file():
        if not input_path.name.startswith("~$"):
            shutil.copy2(input_path, snapshot_dir / input_path.name)
        return snapshot_dir

    for src in sorted(
        (p for p in input_path.rglob("*") if p.is_file()),
        key=lambda p: p.relative_to(input_path).as_posix(),
    ):
        if src.name.startswith("~$"):
            continue
        if src.suffix.lower() not in allowed_extensions:
            continue
        rel = src.relative_to(input_path)
        dst = snapshot_dir / rel
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, dst)

    return snapshot_dir


def load_run_manifest(run_dir: Path) -> RunManifest | None:
    """Load run_manifest.json from a run directory if present."""
    manifest_path = run_dir / _MANIFEST_FILE
    if not manifest_path.is_file():
        return None
    return RunManifest.model_validate_json(read_text_utf8(manifest_path))


def save_run_manifest(run_dir: Path, manifest: RunManifest) -> Path:
    """Persist run_manifest.json with UTF-8 encoding."""
    manifest.updated_at = utc_now_iso()
    manifest_path = run_dir / _MANIFEST_FILE
    write_text_utf8(manifest_path, manifest.model_dump_json(indent=2) + "\n")
    return manifest_path


def upsert_stage_manifest(
    run_dir: Path,
    *,
    stage_name: str,
    status: StageExecutionStatus,
    summary: dict[str, Any],
    config: PipelineConfig,
    project_name: str | None = None,
    run_id: str | None = None,
    input_source: str | None = None,
    input_snapshot_used: bool | None = None,
    error: str | None = None,
) -> RunManifest:
    """Create or update run_manifest.json with the given stage's status and summary."""
    manifest = load_run_manifest(run_dir)
    if manifest is None:
        manifest = RunManifest(
            project_name=project_name or run_dir.parent.name or "default",
            run_id=run_id or run_dir.name,
            app_version=__version__,
            input_source=input_source or "",
            input_snapshot_used=bool(input_snapshot_used),
            config_snapshot=config.redacted_dict(),
        )
    else:
        if input_source:
            manifest.input_source = input_source
        if input_snapshot_used is not None:
            manifest.input_snapshot_used = input_snapshot_used

    manifest.stages[stage_name] = StageStatusRecord(
        status=status,
        summary=summary,
        error=error,
    )
    save_run_manifest(run_dir, manifest)
    return manifest


def list_runs(
    output_root: Path,
    *,
    project_name: str | None = None,
    max_slug_length: int = 40,
) -> list[tuple[Path, RunManifest]]:
    """List recorded runs (newest first) across all projects or within a single project."""
    if not output_root.is_dir():
        return []

    project_dirs: list[Path]
    if project_name is not None:
        slug = sanitize_slug(project_name, max_length=max_slug_length, fallback="default")
        candidate = output_root / slug
        project_dirs = [candidate] if candidate.is_dir() else []
    else:
        project_dirs = sorted(p for p in output_root.iterdir() if p.is_dir())

    runs: list[tuple[Path, RunManifest]] = []
    for pdir in project_dirs:
        # Support both 2-level (<project>/<run_id>/) and flat (<run>/) manifests
        direct_manifest = load_run_manifest(pdir)
        if direct_manifest is not None:
            runs.append((pdir, direct_manifest))
            continue
        for rdir in sorted(pdir.iterdir(), key=lambda p: p.name):
            if not rdir.is_dir():
                continue
            m = load_run_manifest(rdir)
            if m is not None:
                runs.append((rdir, m))

    runs.sort(key=lambda item: (item[1].created_at, item[1].run_id), reverse=True)
    return runs
