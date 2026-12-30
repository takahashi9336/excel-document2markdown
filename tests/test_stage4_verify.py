"""Unit and E2E tests for Stage 4 (3-layer verification, provenance reports) and unified CLI run."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from click.testing import CliRunner

from excel_doc2md.cli import main as cli_main
from excel_doc2md.config import load_config
from excel_doc2md.models import AuditReport, SheetSourceDocument
from excel_doc2md.stage1_inventory import run_stage1
from excel_doc2md.stage2_preprocess import run_stage2
from excel_doc2md.stage3_reconstruct import LLMProvider, LLMResponse
from excel_doc2md.stage4_verify import (
    RegexKeywordTokenizer,
    build_keyword_tokenizer,
    detect_omission_phrases,
    extract_identifiers,
    run_stage4,
    verify_sheet,
)
from excel_doc2md.utils.workspace import load_run_manifest


def _faithful_markdown_from_source(source_doc: SheetSourceDocument) -> str:
    """Synthesize a faithful Markdown document containing all active entries & image links."""
    lines: list[str] = [
        "---",
        f"book: {source_doc.book_name}",
        f"sheet: {source_doc.sheet_name}",
        f"classification: {source_doc.classification}",
        "---",
        "",
        f"# {source_doc.sheet_name}",
        "",
    ]
    for entry in source_doc.entries:
        lines.append(f"- {entry.text}")
    for img in source_doc.images:
        lines.append(f"![図](./{img.relative_path})")
    return "\n".join(lines) + "\n"


def test_layer1_extractors_and_nfkc_equivalence() -> None:
    src = (
        "画面ID: ＳＣＲ＿ＯＲＤ＿０１０ / 対象API: /api/v1/orders / "
        "エラー: ERR-404 / 日付: 2026/04/01 / 期間: 90日 / 金額: 1,500円 / 税率: 0.10 / 時刻: 02:00"
    )
    ids = extract_identifiers(src, stopwords={"no", "no."})
    assert "SCR_ORD_010" in ids
    assert "/api/v1/orders" in ids
    assert "ERR-404" in ids
    assert "2026/04/01" in ids
    assert "90日" in ids
    assert "1,500円" in ids
    assert "0.10" in ids
    assert "02:00" in ids

    # Omission phrase detection ignores phrases already present in source
    alerts = detect_omission_phrases(
        source_text="正常系は以下同様とする。",
        output_text="正常系は以下同様とする。異常系は以下省略…",
        phrases=["以下同様", "以下省略", "..."],
    )
    phrases_flagged = {a.phrase for a in alerts}
    assert "以下同様" not in phrases_flagged
    assert "以下省略" in phrases_flagged
    assert "..." in phrases_flagged  # Full-width '…' normalizes to '...' via NFKC


def test_stage4_faithful_markdown_passes_and_ignores_excluded_strikethroughs(
    dummy_suite,
    tmp_path: Path,
) -> None:
    cfg = load_config(dotenv_path=None, env={})
    run_dir = tmp_path / "pass_run"
    run_stage1(dummy_suite.output_dir, run_dir, cfg)
    metas = run_stage2(run_dir, cfg)

    # Write faithful Markdown for every sheet (deliberately omitting struck-out OLD_FAX_NO etc.)
    md_root = run_dir / "stage3" / "markdown"
    for meta in metas:
        book_md_dir = md_root / meta.book_slug
        book_md_dir.mkdir(parents=True, exist_ok=True)
        for s_sum in meta.sheets:
            src_doc = SheetSourceDocument.model_validate_json(
                (run_dir / "stage2" / s_sum.source_json_path).read_text(encoding="utf-8")
            )
            md_text = _faithful_markdown_from_source(src_doc)
            assert "OLD_FAX_NO" not in md_text
            assert "旧仕様: 30日保持" not in md_text
            assert "旧仮登録ステップ" not in md_text
            (book_md_dir / f"{s_sum.sheet_slug}.md").write_text(md_text, encoding="utf-8")

    report, json_path, md_path = run_stage4(run_dir, cfg)
    assert json_path.is_file()
    assert md_path.is_file()
    assert AuditReport.model_validate_json(json_path.read_text(encoding="utf-8")) == report

    assert len(report.sheets) == 4
    assert report.summary_counts == {"PASS": 4, "WARN": 0, "FAIL": 0}
    for s in report.sheets:
        assert s.status == "PASS"
        assert s.identifier_recall == 1.0
        assert s.keyword_recall == 1.0
        assert s.omission_alerts == []

    report_md = md_path.read_text(encoding="utf-8")
    assert "Stage 4 検品・欠落検知レポート" in report_md
    assert "PASS" in report_md

    manifest = load_run_manifest(run_dir)
    assert manifest is not None
    assert manifest.stages["stage4"].status == "completed"
    assert manifest.stages["stage4"].summary["PASS"] == 4


def test_stage4_detects_missing_identifiers_keywords_omissions_images_and_provenance(
    dummy_suite,
    tmp_path: Path,
) -> None:
    cfg = load_config(dotenv_path=None, env={})
    run_dir = tmp_path / "neg_run"
    run_stage1(dummy_suite.output_dir, run_dir, cfg)
    metas = run_stage2(run_dir, cfg)

    hybrid_sum = next(s for s in metas[0].sheets if s.sheet_name == "画面詳細仕様_受注登録")
    src_doc = SheetSourceDocument.model_validate_json(
        (run_dir / "stage2" / hybrid_sum.source_json_path).read_text(encoding="utf-8")
    )
    base_md = _faithful_markdown_from_source(src_doc)

    # 1. Negative test: drop cell identifier ERR-404, shape identifier COMMIT_ORD_02,
    #    Japanese keyword 重複登録不可, an image link, and inject LLM omission phrase '以下同様'
    corrupted_md = (
        base_md.replace("ERR-404", "")
        .replace("COMMIT_ORD_02", "")
        .replace("重複登録不可", "")
        .replace("assets/03_画面詳細仕様_受注登録_img02.png", "assets/wrong.png")
        + "\n※他項目は以下同様（割愛）\n"
    )
    res_fail = verify_sheet(
        src_doc,
        corrupted_md,
        cfg.stage4,
        book_slug=metas[0].book_slug,
        tokenizer=RegexKeywordTokenizer(),
    )
    assert res_fail.status == "FAIL"
    missing_id_map = {m.token: m for m in res_fail.missing_identifiers}
    assert "ERR-404" in missing_id_map
    assert missing_id_map["ERR-404"].source_type == "cell"
    assert missing_id_map["ERR-404"].location == "Q13"

    assert "COMMIT_ORD_02" in missing_id_map
    assert missing_id_map["COMMIT_ORD_02"].source_type == "shape"
    assert "@" in missing_id_map["COMMIT_ORD_02"].location

    missing_kw_tokens = {m.token for m in res_fail.missing_keywords}
    assert "重複登録不可" in missing_kw_tokens

    omission_phrases = {a.phrase for a in res_fail.omission_alerts}
    assert "以下同様" in omission_phrases
    assert "割愛" in omission_phrases
    assert any("missing_image_link" in n and "img02.png" in n for n in res_fail.notes)

    # 2. Negative test: omission phrase ONLY (100% ID/keyword recall) -> WARN
    warn_md = base_md + "\n※詳細手順は以下省略。\n"
    res_warn = verify_sheet(src_doc, warn_md, cfg.stage4, book_slug=metas[0].book_slug)
    assert res_warn.status == "WARN"
    assert any(a.phrase == "以下省略" for a in res_warn.omission_alerts)

    # 3. Negative test: missing Markdown file -> FAIL with markdown_missing note
    res_missing = verify_sheet(src_doc, None, cfg.stage4, book_slug=metas[0].book_slug)
    assert res_missing.status == "FAIL"
    assert any("markdown_missing" in n for n in res_missing.notes)


def test_stage4_tokenizer_fallback_without_sudachi(monkeypatch: Any) -> None:
    cfg = load_config(dotenv_path=None, env={})
    # Force sudachipy import failure even if installed in the environment
    import sys

    monkeypatch.setitem(sys.modules, "sudachipy", None)
    tok = build_keyword_tokenizer(cfg.stage4)
    assert isinstance(tok, RegexKeywordTokenizer)
    assert tok.name == "regex"


def test_cli_stage4_and_unified_run_export_only_and_mock_e2e(
    dummy_suite,
    tmp_path: Path,
    monkeypatch: Any,
) -> None:
    ws_out = tmp_path / "ws_out"
    local_cfg = tmp_path / "local.yaml"
    local_cfg.write_text(f"paths:\n  output_dir: {ws_out.as_posix()}\n", encoding="utf-8")

    runner = CliRunner()

    # 1. Unified `run` in safe default mode (export_only): Stage 1 -> 2 -> 3 -> Stage 4 skipped
    r_exp = runner.invoke(
        cli_main,
        [
            "run",
            "--project",
            "e2e_export",
            "--input",
            str(dummy_suite.output_dir),
            "--config",
            str(local_cfg),
        ],
    )
    assert r_exp.exit_code == 0, r_exp.output
    assert "[1/4] Stage 1 completed" in r_exp.output
    assert "[2/4] Stage 2 completed" in r_exp.output
    assert "[3/4] Stage 3 completed (mode=export_only)" in r_exp.output
    assert "[4/4] Stage 4 skipped in export_only mode" in r_exp.output

    # 2. Unified `run` end-to-end with mocked LLM provider (Stage 1 -> 2 -> 3 -> 4 all completed)
    class _EchoLLMProvider(LLMProvider):
        provider_name = "mock_e2e"
        model_name = "mock-model"

        def generate(
            self,
            system_prompt: str,
            user_prompt: str,
            *,
            max_output_tokens: int,
            temperature: float,
        ) -> LLMResponse:
            # Echo the HTML body with tags stripped so all identifiers/keywords survive intact
            import re

            text = re.sub(r"<[^>]+>", " ", user_prompt)
            return LLMResponse(
                content=f"---\ngenerated_by: mock\n---\n\n{text}\n",
                model=self.model_name,
                input_tokens=100,
                output_tokens=100,
            )

    monkeypatch.setattr(
        "excel_doc2md.stage3_reconstruct.runner.create_provider",
        lambda *_args, **_kwargs: _EchoLLMProvider(),
    )

    r_full = runner.invoke(
        cli_main,
        [
            "run",
            "--project",
            "e2e_full",
            "--input",
            str(dummy_suite.output_dir),
            "--mode",
            "bedrock_claude",
            "--config",
            str(local_cfg),
        ],
    )
    assert r_full.exit_code == 0, r_full.output
    assert "[4/4] Stage 4 completed" in r_full.output

    r_runs = runner.invoke(
        cli_main,
        ["runs", "--project", "e2e_full", "--config", str(local_cfg)],
    )
    assert r_runs.exit_code == 0, r_runs.output
    assert "stage1:completed,stage2:completed,stage3:completed,stage4:completed" in r_runs.output

    # 3. Standalone `stage4 --strict` exits non-zero when a Markdown file is corrupted
    # Corrupt one generated Markdown file to trigger FAIL
    md_files = list((ws_out / "e2e_full").rglob("03_画面詳細仕様_受注登録.md"))
    assert len(md_files) == 1
    md_files[0].write_text("# 空のドキュメント\n", encoding="utf-8")

    r_s4_strict = runner.invoke(
        cli_main,
        [
            "stage4",
            "--project",
            "e2e_full",
            "--sheet",
            "受注登録",
            "--strict",
            "--clean",
            "--config",
            str(local_cfg),
        ],
    )
    assert r_s4_strict.exit_code != 0
    assert "Stage 4 strict check failed" in r_s4_strict.output
