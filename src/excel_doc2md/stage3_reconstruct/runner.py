"""Stage 3 runner orchestrating export_only, AWS Bedrock Claude, and OpenAI-compatible runs."""

from __future__ import annotations

import re
import shutil
import time
from collections.abc import Callable
from pathlib import Path

from excel_doc2md.config import PipelineConfig
from excel_doc2md.models import (
    BookMeta,
    LLMMode,
    LLMRunLog,
    SheetLLMRunEntry,
    StageExecutionStatus,
)
from excel_doc2md.stage3_reconstruct.chunker import chunk_sheet_html
from excel_doc2md.stage3_reconstruct.index_builder import render_book_index_markdown
from excel_doc2md.stage3_reconstruct.prompt_builder import (
    format_prompt_dump,
    load_prompt_template,
    render_user_prompt,
)
from excel_doc2md.stage3_reconstruct.providers import (
    LLMProvider,
    LLMResponse,
    call_with_retry,
    create_provider,
)
from excel_doc2md.utils.sanitize import read_text_utf8, write_text_utf8
from excel_doc2md.utils.workspace import upsert_stage_manifest

_OUTER_FENCE_RE = re.compile(
    r"^\s*```(?:markdown|md)?\s*\n(.*?)\n```\s*$",
    re.DOTALL | re.IGNORECASE,
)
_FRONTMATTER_RE = re.compile(r"\A---\s*\n.*?\n---\s*\n+", re.DOTALL)


def strip_outer_markdown_fence(text: str) -> str:
    """Remove accidental outer ```markdown ... ``` fencing emitted by an LLM."""
    match = _OUTER_FENCE_RE.match(text)
    if match:
        return match.group(1).strip()
    return text.strip()


def merge_chunk_markdowns(parts: list[str]) -> str:
    """Merge multi-chunk Markdown responses while removing duplicate YAML frontmatter."""
    cleaned: list[str] = []
    for idx, part in enumerate(parts):
        body = strip_outer_markdown_fence(part)
        if idx > 0:
            body = _FRONTMATTER_RE.sub("", body).strip()
        if body:
            cleaned.append(body)
    return "\n\n".join(cleaned).rstrip() + "\n"


def _discover_book_metas(stage2_dir: Path) -> list[BookMeta]:
    """Discover all Stage 2 book_meta.json files deterministically."""
    if not stage2_dir.is_dir():
        raise FileNotFoundError(
            f"Stage 2 output directory not found: {stage2_dir}. Run stage2 first."
        )
    meta_files = sorted(
        stage2_dir.rglob("book_meta.json"),
        key=lambda p: p.relative_to(stage2_dir).as_posix(),
    )
    return [BookMeta.model_validate_json(read_text_utf8(mf)) for mf in meta_files]


def _copy_sheet_image_assets(
    stage2_dir: Path,
    image_asset_rel_paths: list[str],
    dest_book_dir: Path,
) -> None:
    """Copy extracted Stage 2 image files into <dest_book_dir>/assets/ for working MD links."""
    if not image_asset_rel_paths:
        return
    dest_assets = dest_book_dir / "assets"
    dest_assets.mkdir(parents=True, exist_ok=True)
    for rel_asset in image_asset_rel_paths:
        src = stage2_dir / rel_asset
        if src.is_file():
            shutil.copy2(src, dest_assets / src.name)


def run_stage3(
    output_dir: Path,
    config: PipelineConfig,
    *,
    mode_override: LLMMode | None = None,
    provider: LLMProvider | None = None,
    book_filter: str | None = None,
    sheet_filter: str | None = None,
    clean: bool = False,
    sleep_fn: Callable[[float], None] = time.sleep,
) -> tuple[LLMRunLog, Path]:
    """Run Stage 3 reading Stage 2 book_meta.json contracts and producing prompts or Markdown."""
    cfg3 = config.stage3
    effective_mode: LLMMode = mode_override or cfg3.mode

    stage2_dir = output_dir / "stage2"
    stage3_dir = output_dir / "stage3"
    prompts_dump_dir = stage3_dir / "prompts_dump"
    markdown_dir = stage3_dir / "markdown"
    if clean and stage3_dir.exists():
        shutil.rmtree(stage3_dir)
    stage3_dir.mkdir(parents=True, exist_ok=True)

    template = load_prompt_template(cfg3.prompt_template)
    active_provider: LLMProvider | None = provider
    if active_provider is None and effective_mode != "export_only":
        active_provider = create_provider(cfg3, mode_override=effective_mode)

    all_metas = _discover_book_metas(stage2_dir)
    target_metas = [
        m
        for m in all_metas
        if book_filter is None
        or book_filter in m.relative_path
        or book_filter in m.book_slug
    ]

    log_entries: list[SheetLLMRunEntry] = []

    for meta in target_metas:
        target_sheets = [
            s
            for s in meta.sheets
            if sheet_filter is None
            or sheet_filter in s.sheet_name
            or sheet_filter == s.sheet_slug
        ]
        book_entries_by_slug: dict[str, SheetLLMRunEntry] = {}

        for sheet in target_sheets:
            html_file = stage2_dir / sheet.html_path
            if not html_file.is_file():
                raise FileNotFoundError(f"Stage 2 HTML file missing: {html_file}")

            html_content = read_text_utf8(html_file)
            chunks = chunk_sheet_html(html_content, cfg3.chunk_char_limit)

            # Mode 1: export_only (safe default, zero external/local API calls)
            if effective_mode == "export_only":
                dump_book_dir = prompts_dump_dir / meta.book_slug
                _copy_sheet_image_assets(stage2_dir, sheet.image_assets, dump_book_dir)
                written_paths: list[Path] = []
                for chunk in chunks:
                    user_prompt = render_user_prompt(
                        template,
                        book_name=meta.relative_path,
                        sheet_name=sheet.sheet_name,
                        classification=sheet.classification,
                        chunk_info=chunk.chunk_info,
                        html_content=chunk.html,
                    )
                    dump_content = format_prompt_dump(template.system_prompt, user_prompt)
                    filename = (
                        f"{sheet.sheet_slug}_part{chunk.index:02d}.prompt.md"
                        if chunk.total > 1
                        else f"{sheet.sheet_slug}.prompt.md"
                    )
                    out_file = dump_book_dir / filename
                    write_text_utf8(out_file, dump_content)
                    written_paths.append(out_file)

                entry = SheetLLMRunEntry(
                    book_slug=meta.book_slug,
                    sheet_slug=sheet.sheet_slug,
                    sheet_name=sheet.sheet_name,
                    mode="export_only",
                    provider="export_only",
                    model="",
                    status="exported",
                    chunks=len(chunks),
                    output_path=written_paths[0].relative_to(stage3_dir).as_posix(),
                )
                log_entries.append(entry)
                book_entries_by_slug[sheet.sheet_slug] = entry
                continue

            # Mode 2/3: LLM reconstruction via Bedrock Claude, OpenAI-compatible, or injected mock
            assert active_provider is not None
            _copy_sheet_image_assets(
                stage2_dir, sheet.image_assets, markdown_dir / meta.book_slug
            )
            t0 = time.monotonic()
            total_in_tokens = 0
            total_out_tokens = 0
            has_in_tokens = False
            has_out_tokens = False
            chunk_outputs: list[str] = []
            resolved_model = active_provider.model_name

            try:
                for chunk in chunks:
                    user_prompt = render_user_prompt(
                        template,
                        book_name=meta.relative_path,
                        sheet_name=sheet.sheet_name,
                        classification=sheet.classification,
                        chunk_info=chunk.chunk_info,
                        html_content=chunk.html,
                    )
                    if cfg3.save_prompts_dump:
                        dump_name = (
                            f"{sheet.sheet_slug}_part{chunk.index:02d}.prompt.md"
                            if chunk.total > 1
                            else f"{sheet.sheet_slug}.prompt.md"
                        )
                        write_text_utf8(
                            prompts_dump_dir / meta.book_slug / dump_name,
                            format_prompt_dump(template.system_prompt, user_prompt),
                        )

                    def _invoke(
                        sp: str = template.system_prompt,
                        up: str = user_prompt,
                    ) -> LLMResponse:
                        return active_provider.generate(
                            sp,
                            up,
                            max_output_tokens=cfg3.max_output_tokens,
                            temperature=cfg3.temperature,
                        )

                    resp = call_with_retry(
                        _invoke,
                        max_attempts=cfg3.retry_max_attempts,
                        backoff_sec=cfg3.retry_backoff_sec,
                        sleep_fn=sleep_fn,
                    )
                    chunk_outputs.append(resp.content)
                    if resp.model:
                        resolved_model = resp.model
                    if resp.input_tokens is not None:
                        total_in_tokens += resp.input_tokens
                        has_in_tokens = True
                    if resp.output_tokens is not None:
                        total_out_tokens += resp.output_tokens
                        has_out_tokens = True

                merged_md = merge_chunk_markdowns(chunk_outputs)
                md_path = markdown_dir / meta.book_slug / f"{sheet.sheet_slug}.md"
                write_text_utf8(md_path, merged_md)

                entry = SheetLLMRunEntry(
                    book_slug=meta.book_slug,
                    sheet_slug=sheet.sheet_slug,
                    sheet_name=sheet.sheet_name,
                    mode=effective_mode,
                    provider=active_provider.provider_name,
                    model=resolved_model,
                    status="success",
                    chunks=len(chunks),
                    input_tokens=total_in_tokens if has_in_tokens else None,
                    output_tokens=total_out_tokens if has_out_tokens else None,
                    elapsed_sec=round(time.monotonic() - t0, 3),
                    output_path=md_path.relative_to(stage3_dir).as_posix(),
                )
            except Exception as exc:
                entry = SheetLLMRunEntry(
                    book_slug=meta.book_slug,
                    sheet_slug=sheet.sheet_slug,
                    sheet_name=sheet.sheet_name,
                    mode=effective_mode,
                    provider=active_provider.provider_name,
                    model=resolved_model,
                    status="failed",
                    chunks=len(chunks),
                    elapsed_sec=round(time.monotonic() - t0, 3),
                    error=f"{type(exc).__name__}: {exc}",
                )

            log_entries.append(entry)
            book_entries_by_slug[sheet.sheet_slug] = entry

        # Generate workbook-level INDEX.md
        if target_sheets:
            if effective_mode == "export_only":
                index_content = render_book_index_markdown(
                    meta, book_entries_by_slug, is_prompt_dump=True
                )
                write_text_utf8(prompts_dump_dir / meta.book_slug / "INDEX.md", index_content)
            else:
                index_content = render_book_index_markdown(
                    meta, book_entries_by_slug, is_prompt_dump=False
                )
                write_text_utf8(markdown_dir / meta.book_slug / "INDEX.md", index_content)

    run_log = LLMRunLog(mode=effective_mode, entries=log_entries)
    log_path = stage3_dir / "llm_run_log.json"
    write_text_utf8(log_path, run_log.model_dump_json(indent=2) + "\n")

    success_count = sum(1 for e in log_entries if e.status == "success")
    exported_count = sum(1 for e in log_entries if e.status == "exported")
    failed_count = sum(1 for e in log_entries if e.status == "failed")
    stage_status: StageExecutionStatus = (
        "failed" if (failed_count > 0 and success_count == 0) else "completed"
    )

    upsert_stage_manifest(
        output_dir,
        stage_name="stage3",
        status=stage_status,
        summary={
            "mode": effective_mode,
            "total_sheets": len(log_entries),
            "success": success_count,
            "exported": exported_count,
            "failed": failed_count,
        },
        config=config,
    )
    return run_log, log_path
