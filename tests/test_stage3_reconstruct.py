"""Unit and CLI tests for Stage 3 (export_only, chunking, mock LLM, Bedrock/OpenAI adapters)."""

from __future__ import annotations

from pathlib import Path
from types import SimpleNamespace
from typing import Any

from click.testing import CliRunner

from excel_doc2md.cli import main as cli_main
from excel_doc2md.config import BedrockClaudeConfig, OpenAICompatibleConfig, load_config
from excel_doc2md.models import LLMRunLog
from excel_doc2md.stage1_inventory import run_stage1
from excel_doc2md.stage2_preprocess import run_stage2
from excel_doc2md.stage3_reconstruct import (
    BedrockClaudeProvider,
    LLMProvider,
    LLMResponse,
    OpenAICompatibleProvider,
    chunk_sheet_html,
    merge_chunk_markdowns,
    run_stage3,
    strip_outer_markdown_fence,
)
from excel_doc2md.utils.workspace import load_run_manifest


class _FakeLLMProvider(LLMProvider):
    provider_name = "mock_llm"
    model_name = "mock-claude-v1"

    def __init__(self, *, fail_on_substring: str | None = None, transient_failures: int = 0):
        self.calls: list[tuple[str, str]] = []
        self._fail_on_substring = fail_on_substring
        self._remaining_transient = transient_failures

    def generate(
        self,
        system_prompt: str,
        user_prompt: str,
        *,
        max_output_tokens: int,
        temperature: float,
    ) -> LLMResponse:
        self.calls.append((system_prompt, user_prompt))
        if self._remaining_transient > 0:
            self._remaining_transient -= 1
            raise RuntimeError("Transient 429 rate limit")
        if self._fail_on_substring and self._fail_on_substring in user_prompt:
            raise ValueError("Simulated permanent provider error")

        # Wrap with ```markdown fence on purpose to test automatic fence stripping
        md = (
            "```markdown\n"
            "---\n"
            "generated_by: mock\n"
            "---\n\n"
            "# Reconstructed Sheet\n\n"
            "仕様内容 (SCR_ORD_010 / ORDER_NO)\n"
            "```"
        )
        return LLMResponse(
            content=md,
            model=self.model_name,
            input_tokens=120,
            output_tokens=45,
            stop_reason="end_turn",
        )


def test_strip_fence_and_merge_chunk_markdowns() -> None:
    assert strip_outer_markdown_fence("```markdown\n# Title\nBody\n```") == "# Title\nBody"
    merged = merge_chunk_markdowns(
        [
            "---\ntitle: Sheet\n---\n\n# Section 1\nPart A",
            "---\ntitle: Sheet\n---\n\n## Section 2\nPart B",
        ]
    )
    assert merged.count("title: Sheet") == 1
    assert "# Section 1" in merged
    assert "## Section 2" in merged


def test_chunk_sheet_html_preserves_rowspan_blocks(dummy_suite, tmp_path: Path) -> None:
    cfg = load_config(dotenv_path=None, env={})
    run_dir = tmp_path / "chunk_test"
    run_stage1(dummy_suite.output_dir, run_dir, cfg)
    metas = run_stage2(run_dir, cfg)

    hybrid_summary = next(s for s in metas[0].sheets if s.sheet_name == "画面詳細仕様_受注登録")
    html_text = (run_dir / "stage2" / hybrid_summary.html_path).read_text(encoding="utf-8")

    # Small char limit forces multi-chunk splitting
    chunks = chunk_sheet_html(html_text, char_limit=1200)
    assert len(chunks) >= 2
    assert chunks[0].chunk_info.startswith("1/")
    assert all("<section " in c.html and "</section>" in c.html for c in chunks)

    # Rowspan=2 header ('No') and its second header row ('型') must remain in the same chunk!
    header_chunk = next(c for c in chunks if "属性定義" in c.html)
    assert 'rowspan="2"' in header_chunk.html
    assert "<th>型</th>" in header_chunk.html

    # <aside class="shapes"> and <aside class="comments"> must not be dropped
    combined = "\n".join(c.html for c in chunks)
    assert "BATCH_IMPORT_01" in combined
    assert "ERR-002" in combined


def test_stage3_export_only_default_mode(dummy_suite, tmp_path: Path) -> None:
    cfg = load_config(dotenv_path=None, env={})
    assert cfg.stage3.mode == "export_only"

    run_dir = tmp_path / "export_run"
    run_stage1(dummy_suite.output_dir, run_dir, cfg)
    run_stage2(run_dir, cfg)

    run_log, log_path = run_stage3(run_dir, cfg)
    assert run_log.mode == "export_only"
    assert len(run_log.entries) == 4
    assert all(e.status == "exported" for e in run_log.entries)
    assert LLMRunLog.model_validate_json(log_path.read_text(encoding="utf-8")) == run_log

    # Expanded prompt dumps + INDEX.md + copied image assets created, NO markdown/*.md created
    prompts_dir = run_dir / "stage3" / "prompts_dump"
    assert (prompts_dir / "01_sample_system_spec" / "INDEX.md").is_file()
    assert (
        prompts_dir / "01_sample_system_spec" / "assets" / "03_画面詳細仕様_受注登録_img01.png"
    ).is_file()
    sample_prompt = (
        prompts_dir / "01_sample_system_spec" / "03_画面詳細仕様_受注登録.prompt.md"
    ).read_text(encoding="utf-8")
    assert "# System Prompt" in sample_prompt
    assert "# User Prompt" in sample_prompt
    assert "SCR_ORD_010" in sample_prompt
    assert "assets/03_画面詳細仕様_受注登録_img01.png" in sample_prompt
    assert not (run_dir / "stage3" / "markdown").exists()

    manifest = load_run_manifest(run_dir)
    assert manifest is not None
    assert manifest.stages["stage3"].status == "completed"
    assert manifest.stages["stage3"].summary["exported"] == 4


def test_stage3_mock_provider_reconstruction_retry_and_error_isolation(
    dummy_suite,
    tmp_path: Path,
) -> None:
    cfg = load_config(
        dotenv_path=None,
        env={},
        overrides={
            "stage3": {
                "mode": "bedrock_claude",
                "chunk_char_limit": 1200,  # Force chunking on larger sheets
                "retry_max_attempts": 3,
                "retry_backoff_sec": 0.0,
                "save_prompts_dump": True,
            }
        },
    )
    run_dir = tmp_path / "mock_run"
    run_stage1(dummy_suite.output_dir, run_dir, cfg)
    run_stage2(run_dir, cfg)

    # 1 transient failure (recovered via retry) + 1 permanent error on バッチ処理仕様
    fake_provider = _FakeLLMProvider(fail_on_substring="BAT_ORD_DAILY", transient_failures=1)
    run_log, _ = run_stage3(
        run_dir,
        cfg,
        provider=fake_provider,
        sleep_fn=lambda _: None,
    )

    by_sheet = {e.sheet_name: e for e in run_log.entries}
    assert by_sheet["画面詳細仕様_受注登録"].status == "success"
    assert by_sheet["画面詳細仕様_受注登録"].chunks >= 2
    assert (by_sheet["画面詳細仕様_受注登録"].input_tokens or 0) >= 240
    assert by_sheet["テーブル定義_受注"].status == "success"
    assert by_sheet["画面遷移図"].status == "success"
    # Isolated failure on the macro workbook sheet did not abort other sheets
    assert by_sheet["バッチ処理仕様"].status == "failed"
    assert by_sheet["バッチ処理仕様"].error is not None

    # Verify 1 sheet = 1 Markdown, outer code fences stripped, and image assets copied
    md_book_dir = run_dir / "stage3" / "markdown" / "01_sample_system_spec"
    assert (md_book_dir / "assets" / "03_画面詳細仕様_受注登録_img01.png").is_file()
    assert (md_book_dir / "assets" / "03_画面詳細仕様_受注登録_img02.png").is_file()
    hybrid_md = (md_book_dir / "03_画面詳細仕様_受注登録.md").read_text(encoding="utf-8")
    assert not hybrid_md.startswith("```")
    assert hybrid_md.count("generated_by: mock") == 1

    # Verify INDEX.md links, image count note, and diagram_heavy advisory note
    index_md = (md_book_dir / "INDEX.md").read_text(encoding="utf-8")
    assert "[画面詳細仕様_受注登録](./03_画面詳細仕様_受注登録.md)" in index_md
    assert "埋め込み画像 2枚 (./assets/)" in index_md
    assert "図形主体シート" in index_md


def test_bedrock_claude_provider_anthropic_and_boto3_adapters() -> None:
    cfg = BedrockClaudeConfig(
        region="ap-northeast-1",
        model_id="jp.anthropic.claude-sonnet-4-5-20250929-v1:0",
        profile_name="test-profile",
    )

    # 1. Mock AnthropicBedrock client
    captured_anthropic: dict[str, Any] = {}

    class _FakeAnthropicMessages:
        def create(self, **kwargs: Any) -> Any:
            captured_anthropic.update(kwargs)
            return SimpleNamespace(
                model=kwargs["model"],
                content=[SimpleNamespace(type="text", text="# Anthropic Bedrock OK")],
                usage=SimpleNamespace(input_tokens=300, output_tokens=80),
                stop_reason="end_turn",
            )

    p_anth = BedrockClaudeProvider(
        cfg, anthropic_client=SimpleNamespace(messages=_FakeAnthropicMessages())
    )
    res_anth = p_anth.generate("SYS", "USR", max_output_tokens=1024, temperature=0.0)
    assert res_anth.content == "# Anthropic Bedrock OK"
    assert res_anth.input_tokens == 300
    assert res_anth.output_tokens == 80
    assert captured_anthropic["model"] == cfg.model_id
    assert captured_anthropic["system"] == "SYS"
    assert "temperature" not in captured_anthropic

    # 2. Mock boto3 bedrock-runtime converse client
    captured_boto: dict[str, Any] = {}

    class _FakeBotoClient:
        def converse(self, **kwargs: Any) -> dict[str, Any]:
            captured_boto.update(kwargs)
            return {
                "output": {"message": {"content": [{"text": "# Boto3 Converse OK"}]}},
                "usage": {"inputTokens": 250, "outputTokens": 60},
                "stopReason": "end_turn",
            }

    p_boto = BedrockClaudeProvider(cfg, boto3_client=_FakeBotoClient())
    res_boto = p_boto.generate("SYS", "USR", max_output_tokens=1024, temperature=0.0)
    assert res_boto.content == "# Boto3 Converse OK"
    assert res_boto.input_tokens == 250
    assert res_boto.output_tokens == 60
    assert captured_boto["modelId"] == cfg.model_id
    assert "temperature" not in captured_boto["inferenceConfig"]


def test_bedrock_sanitizes_empty_aws_env_vars(monkeypatch: Any) -> None:
    import os
    import sys

    monkeypatch.setenv("AWS_PROFILE", "")
    monkeypatch.setenv("AWS_DEFAULT_PROFILE", "   ")
    monkeypatch.setenv("AWS_BEARER_TOKEN_BEDROCK", "dummy-bearer-token")

    created_session_kwargs: dict[str, Any] = {}

    class _FakeSession:
        def __init__(self, **kwargs: Any) -> None:
            created_session_kwargs.update(kwargs)

        def client(self, service: str, **kwargs: Any) -> Any:
            return SimpleNamespace(service=service, kwargs=kwargs)

    monkeypatch.setitem(sys.modules, "boto3", SimpleNamespace(Session=_FakeSession))
    monkeypatch.setitem(
        sys.modules,
        "botocore.config",
        SimpleNamespace(Config=lambda **kw: kw),
    )

    cfg = BedrockClaudeConfig(region="ap-northeast-1", model_id="jp.anthropic.claude-test")
    provider = BedrockClaudeProvider(cfg)
    backend, _ = provider._ensure_client()
    assert backend == "boto3"
    assert "AWS_PROFILE" not in os.environ
    assert "AWS_DEFAULT_PROFILE" not in os.environ
    assert created_session_kwargs == {"region_name": "ap-northeast-1"}


def test_openai_compatible_provider_adapter() -> None:
    cfg = OpenAICompatibleConfig(
        base_url="http://localhost:11434/v1",
        api_key="not-needed",
        model="qwen2.5:14b",
        timeout_sec=120,
        extra_body={"num_ctx": 32768},
    )
    captured: dict[str, Any] = {}

    class _FakeCompletions:
        def create(self, **kwargs: Any) -> Any:
            captured.update(kwargs)
            return SimpleNamespace(
                model=kwargs["model"],
                choices=[
                    SimpleNamespace(
                        message=SimpleNamespace(content="# Local LLM OK"),
                        finish_reason="stop",
                    )
                ],
                usage=SimpleNamespace(prompt_tokens=400, completion_tokens=90),
            )

    fake_client = SimpleNamespace(chat=SimpleNamespace(completions=_FakeCompletions()))
    provider = OpenAICompatibleProvider(cfg, client=fake_client)
    res = provider.generate("SYS", "USR", max_output_tokens=2048, temperature=0.0)
    assert res.content == "# Local LLM OK"
    assert res.input_tokens == 400
    assert res.output_tokens == 90
    assert captured["model"] == "qwen2.5:14b"
    assert captured["extra_body"] == {"num_ctx": 32768}


def test_stage3_cli_invocation_export_only(dummy_suite, tmp_path: Path) -> None:
    ws_out = tmp_path / "ws_out"
    local_cfg = tmp_path / "local.yaml"
    local_cfg.write_text(f"paths:\n  output_dir: {ws_out.as_posix()}\n", encoding="utf-8")

    runner = CliRunner()
    r1 = runner.invoke(
        cli_main,
        [
            "stage1",
            "--project",
            "cli_s3",
            "--input",
            str(dummy_suite.output_dir),
            "--config",
            str(local_cfg),
        ],
    )
    assert r1.exit_code == 0, r1.output

    r2 = runner.invoke(cli_main, ["stage2", "--project", "cli_s3", "--config", str(local_cfg)])
    assert r2.exit_code == 0, r2.output

    r3 = runner.invoke(cli_main, ["stage3", "--project", "cli_s3", "--config", str(local_cfg)])
    assert r3.exit_code == 0, r3.output
    assert "Stage 3 completed (mode=export_only): 4 sheets (success=0, exported=4, failed=0)" in (
        r3.output
    )

    r_runs = runner.invoke(cli_main, ["runs", "--project", "cli_s3", "--config", str(local_cfg)])
    assert "stage1:completed,stage2:completed,stage3:completed" in r_runs.output
