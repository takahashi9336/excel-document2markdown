"""Local FastAPI application serving the offline 4-stage Excel-to-Markdown workbench UI."""

from __future__ import annotations

import hashlib
import io
import zipfile
from pathlib import Path
from typing import Any, Literal

from fastapi import FastAPI, File, HTTPException, Query, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field

from excel_doc2md import __version__
from excel_doc2md.config import PipelineConfig, load_config
from excel_doc2md.models import (
    AuditReport,
    BookMeta,
    InventoryReport,
    LLMMode,
    LLMRunLog,
    ManualEditEntry,
    ManualEditLog,
    SheetPreprocessSummary,
    SheetSourceDocument,
)
from excel_doc2md.stage1_inventory import run_stage1
from excel_doc2md.stage1_inventory.reporter import write_inventory_outputs
from excel_doc2md.stage2_preprocess import run_stage2
from excel_doc2md.stage3_reconstruct import run_stage3
from excel_doc2md.stage4_verify import run_stage4
from excel_doc2md.ui.jobs import JobConflictError, JobManager
from excel_doc2md.utils.sanitize import read_text_utf8, sanitize_slug, write_text_utf8
from excel_doc2md.utils.workspace import (
    create_run_dir,
    list_runs,
    load_run_manifest,
    upsert_stage_manifest,
)

_STATIC_DIR = Path(__file__).resolve().parent / "static"
_ALLOWED_UPLOAD_EXTS = frozenset({".xlsx", ".xlsm", ".xls", ".xlsb", ".ods"})


class Stage1Request(BaseModel):
    project: str
    convert_legacy: bool = False
    converter_backend: Literal["auto", "libreoffice", "excel_com"] = "auto"
    snapshot_input: bool = False
    run_id: str | None = None


class SheetSelectionItem(BaseModel):
    book_id: str
    sheet_index: int
    selected: bool


class Stage1SelectionUpdateRequest(BaseModel):
    updates: list[SheetSelectionItem] = Field(default_factory=list)


class Stage2Request(BaseModel):
    extract_comments: bool = True
    exclude_strikethrough: bool = True
    extract_images: bool = True
    book_filter: str | None = None
    sheet_filter: str | None = None
    clean: bool = False


class Stage3Request(BaseModel):
    mode: LLMMode = "export_only"
    book_filter: str | None = None
    sheet_filter: str | None = None
    clean: bool = False
    overwrite_edited: bool = False


class Stage3SaveMarkdownRequest(BaseModel):
    book_slug: str
    sheet_slug: str
    content: str


class Stage4Request(BaseModel):
    book_filter: str | None = None
    sheet_filter: str | None = None
    clean: bool = False


def _safe_child(base: Path, *parts: str) -> Path:
    """Resolve a path strictly inside base, raising HTTP 400 on any traversal attempt."""
    base_res = base.resolve()
    cleaned_parts = [p.strip("/") for p in parts if p and p.strip("/")]
    candidate = base_res.joinpath(*cleaned_parts).resolve()
    if candidate != base_res and base_res not in candidate.parents:
        raise HTTPException(status_code=400, detail="Invalid relative path")
    return candidate


def _list_input_projects(input_root: Path, cfg: PipelineConfig) -> list[dict[str, Any]]:
    if not input_root.is_dir():
        return []
    supported = {e.lower() for e in cfg.stage1.supported_extensions}
    legacy = {e.lower() for e in cfg.stage1.warn_extensions}

    projects: list[dict[str, Any]] = []
    for entry in sorted(input_root.iterdir(), key=lambda p: p.name.lower()):
        if not entry.is_dir() or entry.name.startswith("."):
            continue
        native_count = 0
        legacy_count = 0
        files: list[str] = []
        for f in sorted(entry.rglob("*"), key=lambda p: p.relative_to(entry).as_posix()):
            if not f.is_file() or f.name.startswith("~$"):
                continue
            ext = f.suffix.lower()
            if ext in supported:
                native_count += 1
                files.append(f.relative_to(entry).as_posix())
            elif ext in legacy:
                legacy_count += 1
                files.append(f.relative_to(entry).as_posix())
        projects.append(
            {
                "name": entry.name,
                "native_count": native_count,
                "legacy_count": legacy_count,
                "total_files": native_count + legacy_count,
                "files": files,
            }
        )
    return projects


def _discover_stage2_metas(run_dir: Path) -> list[BookMeta]:
    stage2_dir = run_dir / "stage2"
    if not stage2_dir.is_dir():
        return []
    meta_files = sorted(
        stage2_dir.rglob("book_meta.json"),
        key=lambda p: p.relative_to(stage2_dir).as_posix(),
    )
    return [BookMeta.model_validate_json(read_text_utf8(mf)) for mf in meta_files]


def _select_sheets(
    metas: list[BookMeta],
    book_filter: str | None,
    sheet_filter: str | None,
) -> list[tuple[BookMeta, SheetPreprocessSummary]]:
    """Resolve UI filters with the same matching rules as run_stage3 / run_stage4."""
    return [
        (meta, sheet)
        for meta in metas
        if not book_filter
        or book_filter in meta.relative_path
        or book_filter in meta.book_slug
        or book_filter == meta.book_id
        for sheet in meta.sheets
        if not sheet_filter
        or sheet_filter in sheet.sheet_name
        or sheet_filter == sheet.sheet_slug
    ]


def _manual_edits_path(run_dir: Path) -> Path:
    return run_dir / "stage3" / "manual_edits.json"


def _live_manual_edits(run_dir: Path) -> list[ManualEditEntry]:
    """Return hand edits whose Markdown file has not been regenerated or removed since."""
    path = _manual_edits_path(run_dir)
    if not path.is_file():
        return []
    log = ManualEditLog.model_validate_json(read_text_utf8(path))
    md_root = run_dir / "stage3" / "markdown"
    live: list[ManualEditEntry] = []
    for entry in log.entries:
        md_file = _safe_child(md_root, entry.book_slug, f"{entry.sheet_slug}.md")
        if (
            md_file.is_file()
            and hashlib.sha256(md_file.read_bytes()).hexdigest() == entry.sha256
        ):
            live.append(entry)
    return live


def _record_manual_edit(run_dir: Path, book_slug: str, sheet_slug: str, md_file: Path) -> None:
    entries = [
        e
        for e in _live_manual_edits(run_dir)
        if (e.book_slug, e.sheet_slug) != (book_slug, sheet_slug)
    ]
    entries.append(
        ManualEditEntry(
            book_slug=book_slug,
            sheet_slug=sheet_slug,
            sha256=hashlib.sha256(md_file.read_bytes()).hexdigest(),
        )
    )
    write_text_utf8(
        _manual_edits_path(run_dir),
        ManualEditLog(entries=entries).model_dump_json(indent=2) + "\n",
    )


def _list_book_assets(run_dir: Path, book_slug: str) -> list[str]:
    names: set[str] = set()
    candidates = [
        run_dir / "stage3" / "markdown" / book_slug / "assets",
        run_dir / "stage3" / "prompts_dump" / book_slug / "assets",
        run_dir / "stage2" / book_slug / "sheets" / "assets",
    ]
    for asset_dir in candidates:
        if asset_dir.is_dir():
            for f in asset_dir.iterdir():
                if f.is_file():
                    names.add(f.name)
    return sorted(names)


def create_app(
    *,
    config_path: Path | None = None,
    config_overrides: dict[str, Any] | None = None,
) -> FastAPI:
    """Create the configured FastAPI local workbench application."""
    app = FastAPI(
        title="excel-document2markdown Local UI",
        version=__version__,
        docs_url="/api/docs",
    )
    jobs = JobManager()

    @app.exception_handler(JobConflictError)
    def _job_conflict(_request: Request, exc: JobConflictError) -> JSONResponse:
        return JSONResponse(
            status_code=409,
            content={
                "detail": f"このランでは {exc.active_stage.upper()} を実行中です。"
                "完了してから操作してください。"
            },
        )

    def _load_cfg(extra_overrides: dict[str, Any] | None = None) -> PipelineConfig:
        merged: dict[str, Any] = {}
        if config_overrides:
            merged.update(config_overrides)
        if extra_overrides:
            for k, v in extra_overrides.items():
                if isinstance(v, dict) and isinstance(merged.get(k), dict):
                    merged[k] = {**merged[k], **v}
                else:
                    merged[k] = v
        return load_config(config_path=config_path, overrides=merged or None)

    def _resolve_run(project: str, run_id: str, cfg: PipelineConfig) -> Path:
        output_root = Path(cfg.paths.output_dir)
        run_dir = _safe_child(output_root, project, run_id)
        if not run_dir.is_dir():
            raise HTTPException(
                status_code=404, detail=f"Run directory not found: {project}/{run_id}"
            )
        return run_dir

    app.mount("/static", StaticFiles(directory=str(_STATIC_DIR)), name="static")

    @app.get("/", response_class=HTMLResponse)
    def index_page() -> HTMLResponse:
        html_file = _STATIC_DIR / "index.html"
        return HTMLResponse(content=read_text_utf8(html_file))

    @app.get("/api/overview")
    def get_overview() -> dict[str, Any]:
        cfg = _load_cfg()
        input_root = Path(cfg.paths.input_dir)
        output_root = Path(cfg.paths.output_dir)
        projects = _list_input_projects(input_root, cfg)
        runs_raw = list_runs(output_root)
        runs = [
            {
                "project": manifest.project_name,
                "run_id": manifest.run_id,
                "created_at": manifest.created_at,
                "updated_at": manifest.updated_at,
                "input_snapshot_used": manifest.input_snapshot_used,
                "stages": {k: v.model_dump() for k, v in manifest.stages.items()},
            }
            for _run_dir, manifest in runs_raw
        ]
        redacted = cfg.redacted_dict()
        return {
            "version": __version__,
            "paths": redacted["paths"],
            "defaults": {
                "stage1": {
                    "legacy_conversion": redacted["stage1"]["legacy_conversion"],
                },
                "stage2": {
                    "extract_comments": redacted["stage2"]["extract_comments"],
                    "exclude_strikethrough": redacted["stage2"]["exclude_strikethrough"],
                    "extract_images": redacted["stage2"]["extract_images"],
                },
                "stage3": {
                    "mode": redacted["stage3"]["mode"],
                    "bedrock_region": redacted["stage3"]["bedrock_claude"]["region"],
                    "bedrock_model_id": redacted["stage3"]["bedrock_claude"]["model_id"],
                    "local_base_url": redacted["stage3"]["openai_compatible"]["base_url"],
                    "local_model": redacted["stage3"]["openai_compatible"]["model"],
                },
            },
            "projects": projects,
            "runs": runs,
            "jobs": jobs.list_recent(limit=15),
        }

    @app.post("/api/projects/{project}/upload")
    async def upload_project_files(
        project: str,
        files: list[UploadFile] = File(...),  # noqa: B008
    ) -> dict[str, Any]:
        cfg = _load_cfg()
        safe_project = sanitize_slug(project, max_length=60)
        input_root = Path(cfg.paths.input_dir)
        project_dir = _safe_child(input_root, safe_project)
        project_dir.mkdir(parents=True, exist_ok=True)

        saved: list[str] = []
        skipped: list[dict[str, str]] = []
        for upload in files:
            raw_name = (upload.filename or "").replace("\\", "/")
            # Keep only safe path segments without traversal or drive letters
            parts = [
                p
                for p in raw_name.split("/")
                if p and p not in {".", ".."} and ":" not in p
            ]
            if not parts:
                skipped.append({"filename": raw_name, "reason": "empty_filename"})
                continue
            leaf = parts[-1]
            if leaf.startswith("~$"):
                skipped.append({"filename": raw_name, "reason": "excel_lock_file"})
                continue
            ext = Path(leaf).suffix.lower()
            if ext not in _ALLOWED_UPLOAD_EXTS:
                skipped.append({"filename": raw_name, "reason": f"unsupported_ext:{ext}"})
                continue

            safe_dirs = [sanitize_slug(d, max_length=60) for d in parts[:-1]]
            safe_stem = sanitize_slug(Path(leaf).stem, max_length=80)
            dest = _safe_child(project_dir, *safe_dirs, f"{safe_stem}{ext}")
            dest.parent.mkdir(parents=True, exist_ok=True)
            content = await upload.read()
            dest.write_bytes(content)
            saved.append(dest.relative_to(project_dir).as_posix())

        return {
            "project": safe_project,
            "saved": saved,
            "skipped": skipped,
        }

    @app.post("/api/runs/stage1")
    def trigger_stage1(req: Stage1Request) -> dict[str, Any]:
        overrides = {
            "stage1": {
                "legacy_conversion": {
                    "enabled": req.convert_legacy,
                    "backend": req.converter_backend,
                }
            }
        }
        cfg = _load_cfg(overrides)
        input_root = Path(cfg.paths.input_dir)
        output_root = Path(cfg.paths.output_dir)
        project_dir = _safe_child(input_root, req.project)
        if not project_dir.is_dir():
            raise HTTPException(
                status_code=404, detail=f"Project folder not found: {project_dir}"
            )

        run_dir, eff_project, eff_run_id = create_run_dir(
            output_root,
            req.project,
            run_id=req.run_id,
        )

        def _task() -> dict[str, Any]:
            report, _, _ = run_stage1(
                project_dir,
                run_dir,
                cfg,
                snapshot_input=req.snapshot_input,
                project_name=eff_project,
                run_id=eff_run_id,
            )
            return {
                "project": eff_project,
                "run_id": eff_run_id,
                "workbooks": len(report.workbooks),
                "unsupported_files": len(report.unsupported_files),
                "converted_legacy_books": sum(
                    1 for wb in report.workbooks if wb.converted_from is not None
                ),
            }

        job = jobs.submit(stage="stage1", project=eff_project, run_id=eff_run_id, fn=_task)
        return job.to_dict()

    @app.get("/api/jobs")
    def list_jobs() -> dict[str, Any]:
        return {"jobs": jobs.list_recent(limit=25)}

    @app.get("/api/jobs/{job_id}")
    def get_job(job_id: str) -> dict[str, Any]:
        rec = jobs.get(job_id)
        if rec is None:
            raise HTTPException(status_code=404, detail=f"Job not found: {job_id}")
        return rec.to_dict()

    @app.get("/api/runs/{project}/{run_id}")
    def get_run_detail(project: str, run_id: str) -> dict[str, Any]:
        cfg = _load_cfg()
        run_dir = _resolve_run(project, run_id, cfg)
        manifest = load_run_manifest(run_dir)

        inv_file = run_dir / "stage1" / "inventory.json"
        inventory = (
            InventoryReport.model_validate_json(read_text_utf8(inv_file)).model_dump()
            if inv_file.is_file()
            else None
        )

        stage2_metas = [m.model_dump() for m in _discover_stage2_metas(run_dir)]

        s3_log_file = run_dir / "stage3" / "llm_run_log.json"
        stage3_log = (
            LLMRunLog.model_validate_json(read_text_utf8(s3_log_file)).model_dump()
            if s3_log_file.is_file()
            else None
        )

        # Inventory of existing Markdown & Prompt files per book for Stage 3 editor
        md_root = run_dir / "stage3" / "markdown"
        prompts_root = run_dir / "stage3" / "prompts_dump"
        stage3_files: dict[str, Any] = {"markdown_books": [], "prompt_books": []}
        for book_meta in stage2_metas:
            bslug = book_meta["book_slug"]
            md_book_dir = md_root / bslug
            p_book_dir = prompts_root / bslug
            if md_book_dir.is_dir():
                sheets_present = [
                    {
                        "sheet_slug": s["sheet_slug"],
                        "sheet_name": s["sheet_name"],
                        "exists": (md_book_dir / f"{s['sheet_slug']}.md").is_file(),
                    }
                    for s in book_meta["sheets"]
                ]
                stage3_files["markdown_books"].append(
                    {
                        "book_slug": bslug,
                        "relative_path": book_meta["relative_path"],
                        "has_index": (md_book_dir / "INDEX.md").is_file(),
                        "sheets": sheets_present,
                        "assets": _list_book_assets(run_dir, bslug),
                    }
                )
            if p_book_dir.is_dir():
                prompts_present = [
                    {
                        "sheet_slug": s["sheet_slug"],
                        "sheet_name": s["sheet_name"],
                        "exists": (p_book_dir / f"{s['sheet_slug']}.prompt.md").is_file(),
                    }
                    for s in book_meta["sheets"]
                ]
                stage3_files["prompt_books"].append(
                    {
                        "book_slug": bslug,
                        "relative_path": book_meta["relative_path"],
                        "has_index": (p_book_dir / "INDEX.md").is_file(),
                        "sheets": prompts_present,
                        "assets": _list_book_assets(run_dir, bslug),
                    }
                )

        s4_file = run_dir / "stage4" / "audit_report.json"
        stage4_report = (
            AuditReport.model_validate_json(read_text_utf8(s4_file)).model_dump()
            if s4_file.is_file()
            else None
        )

        return {
            "project": project,
            "run_id": run_id,
            "run_dir": run_dir.as_posix(),
            "manifest": manifest.model_dump() if manifest else None,
            "inventory": inventory,
            "stage2_books": stage2_metas,
            "stage3_log": stage3_log,
            "stage3_files": stage3_files,
            "stage4_report": stage4_report,
        }

    @app.put("/api/runs/{project}/{run_id}/stage1/selection")
    def update_stage1_selection(
        project: str,
        run_id: str,
        req: Stage1SelectionUpdateRequest,
    ) -> dict[str, Any]:
        cfg = _load_cfg()
        run_dir = _resolve_run(project, run_id, cfg)
        stage1_dir = run_dir / "stage1"
        inv_file = stage1_dir / "inventory.json"
        if not inv_file.is_file():
            raise HTTPException(status_code=404, detail="stage1/inventory.json not found")

        inv = InventoryReport.model_validate_json(read_text_utf8(inv_file))
        update_map = {(u.book_id, u.sheet_index): u.selected for u in req.updates}

        changed = 0
        for wb in inv.workbooks:
            for s in wb.sheets:
                key = (wb.book_id, s.sheet_index)
                if key in update_map and s.selected != update_map[key]:
                    s.selected = update_map[key]
                    changed += 1

        write_inventory_outputs(inv, stage1_dir)
        total_sheets = sum(len(wb.sheets) for wb in inv.workbooks)
        selected_sheets = sum(1 for wb in inv.workbooks for s in wb.sheets if s.selected)
        upsert_stage_manifest(
            run_dir,
            stage_name="stage1",
            status="completed",
            summary={
                "workbooks": len(inv.workbooks),
                "converted_legacy_books": sum(
                    1 for wb in inv.workbooks if wb.converted_from is not None
                ),
                "total_sheets": total_sheets,
                "selected_sheets": selected_sheets,
                "unsupported_files": len(inv.unsupported_files),
            },
            config=cfg,
        )
        return {
            "changed": changed,
            "selected_sheets": selected_sheets,
            "total_sheets": total_sheets,
        }

    @app.post("/api/runs/{project}/{run_id}/stage2")
    def trigger_stage2(project: str, run_id: str, req: Stage2Request) -> dict[str, Any]:
        overrides = {
            "stage2": {
                "extract_comments": req.extract_comments,
                "exclude_strikethrough": req.exclude_strikethrough,
                "extract_images": req.extract_images,
            }
        }
        cfg = _load_cfg(overrides)
        run_dir = _resolve_run(project, run_id, cfg)

        def _task() -> dict[str, Any]:
            metas = run_stage2(
                run_dir,
                cfg,
                book_filter=req.book_filter or None,
                sheet_filter=req.sheet_filter or None,
                clean=req.clean,
            )
            return {
                "workbooks": len(metas),
                "sheets_preprocessed": sum(len(m.sheets) for m in metas),
                "warnings": sum(s.warning_count for m in metas for s in m.sheets),
            }

        job = jobs.submit(stage="stage2", project=project, run_id=run_id, fn=_task)
        return job.to_dict()

    @app.get("/api/runs/{project}/{run_id}/stage2/sheet")
    def get_stage2_sheet(
        project: str,
        run_id: str,
        book_slug: str = Query(...),
        sheet_slug: str = Query(...),
    ) -> dict[str, Any]:
        cfg = _load_cfg()
        run_dir = _resolve_run(project, run_id, cfg)
        stage2_dir = run_dir / "stage2"
        html_path = _safe_child(stage2_dir, book_slug, "sheets", f"{sheet_slug}.html")
        src_path = _safe_child(stage2_dir, book_slug, "sheets", f"{sheet_slug}.source.json")
        if not html_path.is_file():
            raise HTTPException(status_code=404, detail="Stage 2 HTML not found")

        html_text = read_text_utf8(html_path)
        source_doc = (
            SheetSourceDocument.model_validate_json(read_text_utf8(src_path)).model_dump()
            if src_path.is_file()
            else None
        )
        return {
            "book_slug": book_slug,
            "sheet_slug": sheet_slug,
            "html": html_text,
            "source": source_doc,
        }

    @app.post("/api/runs/{project}/{run_id}/stage3")
    def trigger_stage3(project: str, run_id: str, req: Stage3Request) -> dict[str, Any]:
        cfg = _load_cfg()
        run_dir = _resolve_run(project, run_id, cfg)

        if not req.overwrite_edited:
            metas = _discover_stage2_metas(run_dir)
            names = {(m.book_slug, s.sheet_slug): s.sheet_name for m in metas for s in m.sheets}
            targets = {
                (m.book_slug, s.sheet_slug)
                for m, s in _select_sheets(metas, req.book_filter, req.sheet_filter)
            }
            # clean wipes stage3/ entirely; otherwise only LLM modes rewrite the targeted Markdown
            at_risk = [
                names.get((e.book_slug, e.sheet_slug), e.sheet_slug)
                for e in _live_manual_edits(run_dir)
                if req.clean
                or (req.mode != "export_only" and (e.book_slug, e.sheet_slug) in targets)
            ]
            if at_risk:
                raise HTTPException(
                    status_code=409,
                    detail={
                        "code": "manual_edits_exist",
                        "message": f"手動で編集した Markdown が {len(at_risk)} 件あります。",
                        "sheets": at_risk,
                    },
                )

        def _task() -> dict[str, Any]:
            run_log, _ = run_stage3(
                run_dir,
                cfg,
                mode_override=req.mode,
                book_filter=req.book_filter or None,
                sheet_filter=req.sheet_filter or None,
                clean=req.clean,
            )
            return {
                "mode": run_log.mode,
                "total": len(run_log.entries),
                "success": sum(1 for e in run_log.entries if e.status == "success"),
                "exported": sum(1 for e in run_log.entries if e.status == "exported"),
                "failed": sum(1 for e in run_log.entries if e.status == "failed"),
                "errors": [
                    {"sheet_name": e.sheet_name, "error": e.error}
                    for e in run_log.entries
                    if e.status == "failed"
                ],
            }

        job = jobs.submit(stage="stage3", project=project, run_id=run_id, fn=_task)
        return job.to_dict()

    @app.get("/api/runs/{project}/{run_id}/stage3/sheet")
    def get_stage3_sheet(
        project: str,
        run_id: str,
        book_slug: str = Query(...),
        sheet_slug: str = Query(...),
        kind: Literal["markdown", "prompt", "index"] = Query("markdown"),
    ) -> dict[str, Any]:
        cfg = _load_cfg()
        run_dir = _resolve_run(project, run_id, cfg)
        stage3_dir = run_dir / "stage3"

        if kind == "index":
            target = _safe_child(stage3_dir, "markdown", book_slug, "INDEX.md")
            if not target.is_file():
                target = _safe_child(stage3_dir, "prompts_dump", book_slug, "INDEX.md")
        elif kind == "prompt":
            target = _safe_child(stage3_dir, "prompts_dump", book_slug, f"{sheet_slug}.prompt.md")
        else:
            target = _safe_child(stage3_dir, "markdown", book_slug, f"{sheet_slug}.md")

        if not target.is_file():
            raise HTTPException(status_code=404, detail=f"Stage 3 file not found ({kind})")

        return {
            "book_slug": book_slug,
            "sheet_slug": sheet_slug,
            "kind": kind,
            "editable": kind == "markdown",
            "content": read_text_utf8(target),
            "assets": _list_book_assets(run_dir, book_slug),
        }

    @app.put("/api/runs/{project}/{run_id}/stage3/sheet")
    def save_stage3_markdown(
        project: str,
        run_id: str,
        req: Stage3SaveMarkdownRequest,
    ) -> dict[str, Any]:
        cfg = _load_cfg()
        run_dir = _resolve_run(project, run_id, cfg)
        if jobs.active_stage(project, run_id) == "stage3":
            raise JobConflictError("stage3")
        md_root = run_dir / "stage3" / "markdown"
        target = _safe_child(md_root, req.book_slug, f"{req.sheet_slug}.md")
        target.parent.mkdir(parents=True, exist_ok=True)
        write_text_utf8(target, req.content)
        _record_manual_edit(run_dir, req.book_slug, req.sheet_slug, target)
        return {
            "saved": True,
            "path": target.relative_to(run_dir).as_posix(),
            "bytes": len(req.content.encode("utf-8")),
        }

    @app.get("/api/runs/{project}/{run_id}/assets/{asset_path:path}")
    def get_run_asset(project: str, run_id: str, asset_path: str) -> FileResponse:
        """Serve extracted sheet images safely for Stage 2 HTML and Stage 3 Markdown previews.

        Expected asset_path format: '<book_slug>/assets/<filename>'
        """
        cfg = _load_cfg()
        run_dir = _resolve_run(project, run_id, cfg)
        marker = "/assets/"
        if marker not in asset_path:
            raise HTTPException(status_code=400, detail="Invalid asset path format")
        book_slug, filename = asset_path.rsplit(marker, 1)

        candidates = [
            _safe_child(run_dir / "stage3" / "markdown", book_slug, "assets", filename),
            _safe_child(run_dir / "stage3" / "prompts_dump", book_slug, "assets", filename),
            _safe_child(run_dir / "stage2", book_slug, "sheets", "assets", filename),
        ]
        for cand in candidates:
            if cand.is_file():
                return FileResponse(cand)
        raise HTTPException(status_code=404, detail="Image asset not found")

    @app.get("/api/runs/{project}/{run_id}/stage3/export.zip")
    def export_stage3_zip(project: str, run_id: str) -> StreamingResponse:
        cfg = _load_cfg()
        run_dir = _resolve_run(project, run_id, cfg)
        md_root = run_dir / "stage3" / "markdown"
        if not md_root.is_dir():
            raise HTTPException(
                status_code=404,
                detail="stage3/markdown directory not found. Run Stage 3 with an LLM mode first.",
            )

        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for f in sorted(md_root.rglob("*"), key=lambda p: p.relative_to(md_root).as_posix()):
                if f.is_file():
                    zf.write(f, arcname=f.relative_to(md_root).as_posix())
            audit_md = run_dir / "stage4" / "audit_report.md"
            if audit_md.is_file():
                zf.write(audit_md, arcname="audit_report.md")
        buf.seek(0)
        safe_zip_name = (
            f"{sanitize_slug(project)}_{sanitize_slug(run_id)}_markdown.zip"
        )
        return StreamingResponse(
            buf,
            media_type="application/zip",
            headers={"Content-Disposition": f'attachment; filename="{safe_zip_name}"'},
        )

    @app.post("/api/runs/{project}/{run_id}/stage4")
    def trigger_stage4(project: str, run_id: str, req: Stage4Request) -> dict[str, Any]:
        cfg = _load_cfg()
        run_dir = _resolve_run(project, run_id, cfg)

        active = jobs.active_stage(project, run_id)
        if active is not None:
            raise JobConflictError(active)
        md_root = run_dir / "stage3" / "markdown"
        targets = _select_sheets(
            _discover_stage2_metas(run_dir), req.book_filter, req.sheet_filter
        )
        if not any(
            (md_root / m.book_slug / f"{s.sheet_slug}.md").is_file() for m, s in targets
        ):
            raise HTTPException(
                status_code=409,
                detail="検品対象の Markdown がありません。Stage 3 を bedrock_claude または "
                "openai_compatible モードで実行してください"
                "（export_only はプロンプトを出力するだけで Markdown を生成しません）。",
            )

        def _task() -> dict[str, Any]:
            report, _, _ = run_stage4(
                run_dir,
                cfg,
                book_filter=req.book_filter or None,
                sheet_filter=req.sheet_filter or None,
                clean=req.clean,
            )
            return {
                "tokenizer_used": report.tokenizer_used,
                "total_sheets": len(report.sheets),
                "summary_counts": report.summary_counts,
            }

        job = jobs.submit(stage="stage4", project=project, run_id=run_id, fn=_task)
        return job.to_dict()

    return app
