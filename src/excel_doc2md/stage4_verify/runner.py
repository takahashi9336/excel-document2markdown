"""Stage 4 runner orchestrating 3-layer verification across preprocessed books and Markdown."""

from __future__ import annotations

import shutil
from pathlib import Path

from excel_doc2md.config import PipelineConfig
from excel_doc2md.models import (
    AuditReport,
    AuditStatus,
    BookMeta,
    SheetAuditResult,
    SheetSourceDocument,
)
from excel_doc2md.stage4_verify.extractors import KeywordTokenizer, build_keyword_tokenizer
from excel_doc2md.stage4_verify.reporter import render_audit_report_markdown
from excel_doc2md.stage4_verify.verifier import verify_sheet
from excel_doc2md.utils.sanitize import read_text_utf8, write_text_utf8
from excel_doc2md.utils.workspace import upsert_stage_manifest


def _discover_book_metas(stage2_dir: Path) -> list[BookMeta]:
    if not stage2_dir.is_dir():
        raise FileNotFoundError(
            f"Stage 2 output directory not found: {stage2_dir}. Run stage2 first."
        )
    meta_files = sorted(
        stage2_dir.rglob("book_meta.json"),
        key=lambda p: p.relative_to(stage2_dir).as_posix(),
    )
    return [BookMeta.model_validate_json(read_text_utf8(mf)) for mf in meta_files]


def run_stage4(
    output_dir: Path,
    config: PipelineConfig,
    *,
    book_filter: str | None = None,
    sheet_filter: str | None = None,
    clean: bool = False,
    tokenizer: KeywordTokenizer | None = None,
) -> tuple[AuditReport, Path, Path]:
    """Run Stage 4 verification reading Stage 2 source.json and Stage 3 Markdown outputs."""
    stage2_dir = output_dir / "stage2"
    markdown_dir = output_dir / "stage3" / "markdown"
    stage4_dir = output_dir / "stage4"

    if clean and stage4_dir.exists():
        shutil.rmtree(stage4_dir)
    stage4_dir.mkdir(parents=True, exist_ok=True)

    active_tokenizer = tokenizer or build_keyword_tokenizer(config.stage4)
    all_metas = _discover_book_metas(stage2_dir)
    target_metas = [
        m
        for m in all_metas
        if book_filter is None
        or book_filter in m.relative_path
        or book_filter in m.book_slug
        or book_filter == m.book_id
    ]

    results: list[SheetAuditResult] = []
    summary_counts: dict[AuditStatus, int] = {"PASS": 0, "WARN": 0, "FAIL": 0}

    for meta in target_metas:
        target_sheets = [
            s
            for s in meta.sheets
            if sheet_filter is None
            or sheet_filter in s.sheet_name
            or sheet_filter == s.sheet_slug
        ]
        for s_sum in target_sheets:
            source_path = stage2_dir / s_sum.source_json_path
            source_doc = SheetSourceDocument.model_validate_json(read_text_utf8(source_path))

            md_path = markdown_dir / meta.book_slug / f"{s_sum.sheet_slug}.md"
            md_text = read_text_utf8(md_path) if md_path.is_file() else None

            audit_res = verify_sheet(
                source_doc,
                md_text,
                config.stage4,
                book_slug=meta.book_slug,
                tokenizer=active_tokenizer,
            )
            results.append(audit_res)
            summary_counts[audit_res.status] += 1

    report = AuditReport(
        tokenizer_used=active_tokenizer.name,
        sheets=results,
        summary_counts=summary_counts,
    )

    json_path = stage4_dir / "audit_report.json"
    md_path = stage4_dir / "audit_report.md"
    write_text_utf8(json_path, report.model_dump_json(indent=2) + "\n")
    write_text_utf8(md_path, render_audit_report_markdown(report))

    upsert_stage_manifest(
        output_dir,
        stage_name="stage4",
        status="completed",
        summary={
            "total_sheets": len(results),
            "PASS": summary_counts["PASS"],
            "WARN": summary_counts["WARN"],
            "FAIL": summary_counts["FAIL"],
            "tokenizer_used": active_tokenizer.name,
        },
        config=config,
    )

    return report, json_path, md_path
