"""Unit tests for config loader, Pydantic models, color classifier, and filename sanitizer."""

from __future__ import annotations

from pathlib import Path

from click.testing import CliRunner
from openpyxl.styles.colors import Color

from excel_doc2md.cli import main as cli_main
from excel_doc2md.config import load_config
from excel_doc2md.models import (
    AuditReport,
    InventoryReport,
    SheetInventory,
    SheetSourceDocument,
    SourceEntry,
    StyleProfile,
    WorkbookInventory,
)
from excel_doc2md.utils.colors import (
    classify_fill_color,
    classify_font_color,
    resolve_cell_fill_color,
    resolve_openpyxl_color,
)
from excel_doc2md.utils.sanitize import (
    make_indexed_slug,
    normalize_text_nfkc,
    sanitize_slug,
)


def test_load_default_config_and_env_expansion() -> None:
    cfg = load_config(
        dotenv_path=None,
        env={
            "AWS_REGION": "us-west-2",
            "AWS_PROFILE": "dev-profile",
            "BEDROCK_MODEL_ID": "us.anthropic.claude-sonnet-4-5-20250929-v1:0",
            "LOCAL_LLM_BASE_URL": "http://127.0.0.1:8000/v1",
            "LOCAL_LLM_API_KEY": "secret-token-123",
            "LOCAL_LLM_MODEL": "qwen2.5:14b",
        },
    )
    assert cfg.stage3.mode == "export_only"
    assert cfg.stage2.exclude_strikethrough is True
    assert cfg.stage2.semantic_styles.enabled is True
    assert cfg.stage3.bedrock_claude.region == "us-west-2"
    assert cfg.stage3.bedrock_claude.profile_name == "dev-profile"
    assert cfg.stage3.openai_compatible.base_url == "http://127.0.0.1:8000/v1"
    assert cfg.stage3.openai_compatible.model == "qwen2.5:14b"

    redacted = cfg.redacted_dict()
    assert redacted["stage3"]["openai_compatible"]["api_key"] == "***REDACTED***"


def test_load_config_with_local_override_yaml(tmp_path: Path) -> None:
    override_yaml = tmp_path / "override.local.yaml"
    override_yaml.write_text(
        """
stage2:
  semantic_styles:
    custom_fill_labels:
      "FFFF99": "tbd"
stage3:
  mode: bedrock_claude
""",
        encoding="utf-8",
    )
    cfg = load_config(config_path=override_yaml, dotenv_path=None, env={})
    assert cfg.stage3.mode == "bedrock_claude"
    assert cfg.stage2.semantic_styles.custom_fill_labels == {"FFFF99": "tbd"}
    # Unchanged defaults remain intact
    assert cfg.stage2.semantic_styles.preserve_bold is True
    assert ".xlsm" in cfg.stage1.supported_extensions


def test_sanitize_slug_cross_platform() -> None:
    assert sanitize_slug('画面/仕様:A*B?"<C>|') == "画面_仕様_A_B_C"
    assert sanitize_slug("CON") == "_CON"
    assert sanitize_slug("   ...   ") == "unnamed"
    assert make_indexed_slug(3, "受注登録 画面") == "03_受注登録_画面"

    long_name = "とても長いシート名_" + "あ" * 80
    slug = sanitize_slug(long_name, max_length=30)
    assert len(slug) <= 30
    # Deterministic hash suffix
    assert slug == sanitize_slug(long_name, max_length=30)


def test_normalize_text_nfkc() -> None:
    assert normalize_text_nfkc("ＡＢＣ１２３\r\nテスト") == "ABC123\nテスト"


def test_color_resolution_and_semantic_classification() -> None:
    from openpyxl.styles import PatternFill

    assert resolve_openpyxl_color(Color(rgb="FFCC0000")) == "CC0000"
    # openpyxl left-pads 6-char RGB strings as 00RRGGBB
    assert resolve_openpyxl_color(Color(rgb="00CC0000")) == "CC0000"
    assert resolve_openpyxl_color(Color(theme=4, tint=0.0)) == "4472C4"
    assert resolve_openpyxl_color(Color(indexed=2)) == "FF0000"

    assert resolve_cell_fill_color(PatternFill(fill_type=None)) is None
    assert resolve_cell_fill_color(PatternFill(fill_type="solid", fgColor="FFFF99")) == "FFFF99"

    assert classify_font_color("000000") is None
    assert classify_font_color("CC0000") == "red"
    assert classify_font_color("0055CC") == "blue"
    assert classify_font_color("808080") == "muted"
    assert classify_font_color("CC0000", custom_labels={"#CC0000": "breaking"}) == "breaking"

    assert classify_fill_color("FFFFFF") is None
    assert classify_fill_color("FFFF99") == "highlight"
    assert classify_fill_color("D9D9D9") == "muted"
    assert classify_fill_color("D9E1F2") == "header"
    assert classify_fill_color("FFFF99", custom_labels={"FFFF99": "tbd"}) == "tbd"


def test_models_roundtrip_json() -> None:
    inv = InventoryReport(
        input_root="workspace/input",
        workbooks=[
            WorkbookInventory(
                book_id="001_sample",
                book_slug="001_sample",
                relative_path="sample.xlsx",
                extension=".xlsx",
                sheets=[
                    SheetInventory(
                        sheet_index=1,
                        sheet_name="画面詳細仕様",
                        sheet_slug="01_画面詳細仕様",
                        style_profile=StyleProfile(
                            bold_cells=4,
                            font_color_counts={"red": 2},
                            fill_color_counts={"header": 4, "highlight": 1},
                        ),
                    )
                ],
            )
        ],
    )
    restored = InventoryReport.model_validate_json(inv.model_dump_json())
    assert restored.workbooks[0].sheets[0].style_profile.font_color_counts == {"red": 2}

    src_doc = SheetSourceDocument(
        book_name="sample.xlsx",
        sheet_name="画面詳細仕様",
        sheet_slug="01_画面詳細仕様",
        classification="hybrid",
        entries=[SourceEntry(source_type="cell", location="B4", text="ORDER_NO")],
    )
    assert SheetSourceDocument.model_validate_json(src_doc.model_dump_json()) == src_doc

    audit = AuditReport(tokenizer_used="regex")
    assert audit.summary_counts["PASS"] == 0


def test_cli_config_check() -> None:
    runner = CliRunner()
    result = runner.invoke(cli_main, ["config-check"])
    assert result.exit_code == 0
    assert '"mode": "export_only"' in result.output
