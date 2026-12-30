"""Configuration schema and layered YAML/.env loader for excel-document2markdown."""

from __future__ import annotations

import os
import re
from copy import deepcopy
from pathlib import Path
from typing import Any, Literal

import yaml
from dotenv import load_dotenv
from pydantic import BaseModel, Field

from excel_doc2md.models import LLMMode

_ENV_PLACEHOLDER_RE = re.compile(r"\$\{([A-Za-z_][A-Za-z0-9_]*)(?::-(.*?))?\}")


class PathsConfig(BaseModel):
    input_dir: str = "workspace/input"
    output_dir: str = "workspace/output"
    max_slug_length: int = Field(default=60, ge=12, le=200)


class Stage1ClassificationConfig(BaseModel):
    min_non_empty_cells_for_content: int = Field(default=1, ge=0)
    diagram_min_objects: int = Field(default=5, ge=1)
    diagram_object_to_cell_ratio: float = Field(default=0.3, ge=0.0)
    hybrid_min_objects: int = Field(default=1, ge=1)


class LegacyConversionConfig(BaseModel):
    """Configuration for optional local .xls / .xlsb / .ods -> .xlsx auto-conversion."""

    enabled: bool = False
    backend: Literal["auto", "libreoffice", "excel_com"] = "auto"
    extensions: list[str] = Field(default_factory=lambda: [".xls", ".xlsb", ".ods"])
    soffice_path: str = ""
    timeout_sec: int = Field(default=120, ge=10)


class Stage1Config(BaseModel):
    supported_extensions: list[str] = Field(default_factory=lambda: [".xlsx", ".xlsm"])
    warn_extensions: list[str] = Field(default_factory=lambda: [".xls", ".xlsb", ".ods"])
    exclude_hidden_sheets: bool = True
    exclude_sheet_patterns: list[str] = Field(default_factory=list)
    classification: Stage1ClassificationConfig = Field(default_factory=Stage1ClassificationConfig)
    legacy_conversion: LegacyConversionConfig = Field(default_factory=LegacyConversionConfig)


class SemanticStylesConfig(BaseModel):
    enabled: bool = True
    preserve_bold: bool = True
    preserve_indent: bool = True
    detect_font_size_headings: bool = True
    heading_font_size_min_pt: float = Field(default=13.0, gt=0.0)
    preserve_font_color: bool = True
    preserve_fill_color: bool = True
    infer_table_headers: bool = True
    custom_fill_labels: dict[str, str] = Field(default_factory=dict)
    custom_font_labels: dict[str, str] = Field(default_factory=dict)


class Stage2Config(BaseModel):
    exclude_strikethrough: bool = True
    max_consecutive_empty_rows: int = Field(default=1, ge=0)
    compress_grid_padding: bool = True
    extract_shapes: bool = True
    extract_images: bool = True
    extract_comments: bool = True
    fallback_to_formula_string: bool = True
    semantic_styles: SemanticStylesConfig = Field(default_factory=SemanticStylesConfig)
    render_diagram_images: bool = False


class BedrockClaudeConfig(BaseModel):
    region: str = "ap-northeast-1"
    model_id: str = "jp.anthropic.claude-sonnet-4-5-20250929-v1:0"
    profile_name: str = ""


class OpenAICompatibleConfig(BaseModel):
    base_url: str = "http://localhost:11434/v1"
    api_key: str = "not-needed"
    model: str = ""
    timeout_sec: int = Field(default=300, ge=1)
    extra_body: dict[str, Any] = Field(default_factory=dict)


class Stage3Config(BaseModel):
    mode: LLMMode = "export_only"
    prompt_template: str = "prompts/reconstruct_default.md"
    chunk_char_limit: int = Field(default=24000, ge=1000)
    max_output_tokens: int = Field(default=8192, ge=256)
    temperature: float = Field(default=0.0, ge=0.0, le=2.0)
    retry_max_attempts: int = Field(default=3, ge=1)
    retry_backoff_sec: float = Field(default=2.0, ge=0.0)
    save_prompts_dump: bool = False
    bedrock_claude: BedrockClaudeConfig = Field(default_factory=BedrockClaudeConfig)
    openai_compatible: OpenAICompatibleConfig = Field(default_factory=OpenAICompatibleConfig)


class Stage4ThresholdsConfig(BaseModel):
    identifier_recall_fail: float = Field(default=0.98, ge=0.0, le=1.0)
    identifier_recall_warn: float = Field(default=1.00, ge=0.0, le=1.0)
    keyword_recall_fail: float = Field(default=0.80, ge=0.0, le=1.0)
    keyword_recall_warn: float = Field(default=0.90, ge=0.0, le=1.0)
    min_char_ratio_warn: float = Field(default=0.55, ge=0.0)
    min_char_ratio_fail: float = Field(default=0.35, ge=0.0)


class Stage4Config(BaseModel):
    tokenizer: Literal["sudachi", "regex"] = "sudachi"
    sudachi_split_mode: Literal["A", "B", "C"] = "C"
    thresholds: Stage4ThresholdsConfig = Field(default_factory=Stage4ThresholdsConfig)
    omission_phrases: list[str] = Field(default_factory=list)
    stopwords: list[str] = Field(default_factory=list)


class PipelineConfig(BaseModel):
    """Complete validated pipeline configuration."""

    paths: PathsConfig = Field(default_factory=PathsConfig)
    stage1: Stage1Config = Field(default_factory=Stage1Config)
    stage2: Stage2Config = Field(default_factory=Stage2Config)
    stage3: Stage3Config = Field(default_factory=Stage3Config)
    stage4: Stage4Config = Field(default_factory=Stage4Config)

    def redacted_dict(self) -> dict[str, Any]:
        """Return a config snapshot with secret-like fields masked for safe logging."""
        data = self.model_dump()
        api_key = data.get("stage3", {}).get("openai_compatible", {}).get("api_key", "")
        if api_key and api_key != "not-needed":
            data["stage3"]["openai_compatible"]["api_key"] = "***REDACTED***"
        return data


def _deep_merge(base: dict[str, Any], override: dict[str, Any]) -> dict[str, Any]:
    merged = deepcopy(base)
    for key, val in override.items():
        if isinstance(val, dict) and isinstance(merged.get(key), dict):
            merged[key] = _deep_merge(merged[key], val)
        else:
            merged[key] = deepcopy(val)
    return merged


def _expand_env_vars(value: Any, env: dict[str, str]) -> Any:
    if isinstance(value, str):
        def _replace(match: re.Match[str]) -> str:
            var_name = match.group(1)
            default_val = match.group(2) if match.group(2) is not None else ""
            raw = env.get(var_name)
            if raw is None or raw == "":
                return default_val
            return raw

        return _ENV_PLACEHOLDER_RE.sub(_replace, value)
    if isinstance(value, dict):
        return {k: _expand_env_vars(v, env) for k, v in value.items()}
    if isinstance(value, list):
        return [_expand_env_vars(item, env) for item in value]
    return value


def default_config_path() -> Path:
    """Resolve the repository's default.yaml relative to this package or cwd."""
    pkg_repo_root = Path(__file__).resolve().parents[2]
    candidate = pkg_repo_root / "config" / "default.yaml"
    if candidate.is_file():
        return candidate
    return Path("config/default.yaml")


def load_config(
    config_path: str | Path | None = None,
    *,
    default_path: str | Path | None = None,
    dotenv_path: str | Path | None = ".env",
    overrides: dict[str, Any] | None = None,
    env: dict[str, str] | None = None,
) -> PipelineConfig:
    """Load default YAML, merge optional override YAML, expand env vars, and validate."""
    if dotenv_path is not None and Path(dotenv_path).is_file():
        load_dotenv(dotenv_path=dotenv_path, override=False)

    base_path = Path(default_path) if default_path is not None else default_config_path()
    raw_data: dict[str, Any] = {}
    if base_path.is_file():
        loaded = yaml.safe_load(base_path.read_text(encoding="utf-8"))
        if isinstance(loaded, dict):
            raw_data = loaded

    if config_path is not None:
        custom_path = Path(config_path)
        if not custom_path.is_file():
            raise FileNotFoundError(f"Config file not found: {custom_path}")
        custom_loaded = yaml.safe_load(custom_path.read_text(encoding="utf-8"))
        if isinstance(custom_loaded, dict):
            raw_data = _deep_merge(raw_data, custom_loaded)

    if overrides:
        raw_data = _deep_merge(raw_data, overrides)

    effective_env = dict(os.environ) if env is None else env
    expanded = _expand_env_vars(raw_data, effective_env)
    return PipelineConfig.model_validate(expanded)
