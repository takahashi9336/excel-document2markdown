"""Pydantic v2 data contracts shared across Stages 1 to 4."""

from __future__ import annotations

from datetime import UTC, datetime
from typing import Any, Literal

from pydantic import BaseModel, Field

SCHEMA_VERSION = "1.0"

SheetVisibility = Literal["visible", "hidden", "veryHidden"]
SheetClassification = Literal["exclude", "empty", "text_table", "hybrid", "diagram_heavy"]
SourceEntryType = Literal["cell", "shape", "comment"]
ExcludedSourceType = Literal["cell", "cell_partial", "shape", "shape_partial"]
LLMMode = Literal["export_only", "bedrock_claude", "openai_compatible"]
AuditStatus = Literal["PASS", "WARN", "FAIL"]
AuditLayer = Literal["identifier", "keyword"]


def utc_now_iso() -> str:
    """Return an ISO-8601 UTC timestamp string."""
    return datetime.now(UTC).isoformat().replace("+00:00", "Z")


# =============================================================================
# Stage 1: Inventory & Triage Models
# =============================================================================


class UnsupportedFile(BaseModel):
    """Non-native spreadsheet file detected during Stage 1 scanning."""

    path: str
    extension: str
    reason: str
    conversion_hint: str = "soffice --headless --convert-to xlsx <file>"


class SheetMetrics(BaseModel):
    """Quantitative metrics describing a sheet's grid and embedded objects."""

    used_rows: int = 0
    used_cols: int = 0
    non_empty_cells: int = 0
    merged_ranges: int = 0
    merged_cell_ratio: float = 0.0
    shapes: int = 0
    textboxes: int = 0
    group_shapes: int = 0
    connectors: int = 0
    images: int = 0
    charts: int = 0
    comments: int = 0
    formulas: int = 0
    hyperlinks: int = 0


class StyleProfile(BaseModel):
    """Summary of semantically meaningful formatting signals observed in a sheet."""

    strikethrough_cells: int = 0
    bold_cells: int = 0
    indented_cells: int = 0
    large_font_cells: int = 0
    font_color_counts: dict[str, int] = Field(default_factory=dict)
    fill_color_counts: dict[str, int] = Field(default_factory=dict)


class SheetInventory(BaseModel):
    """Inventory and classification result for a single worksheet."""

    sheet_index: int
    sheet_name: str
    sheet_slug: str
    visibility: SheetVisibility = "visible"
    metrics: SheetMetrics = Field(default_factory=SheetMetrics)
    style_profile: StyleProfile = Field(default_factory=StyleProfile)
    classification: SheetClassification = "text_table"
    classification_reasons: list[str] = Field(default_factory=list)
    selected: bool = True


class WorkbookInventory(BaseModel):
    """Inventory result for a single Excel workbook."""

    book_id: str
    book_slug: str
    relative_path: str
    extension: str
    file_sha256: str = ""
    converted_from: str | None = None
    conversion_backend: str | None = None
    resolved_source_path: str | None = None
    sheets: list[SheetInventory] = Field(default_factory=list)


class InventoryReport(BaseModel):
    """Top-level Stage 1 output contract (stage1/inventory.json)."""

    schema_version: str = SCHEMA_VERSION
    generated_at: str = Field(default_factory=utc_now_iso)
    input_root: str
    unsupported_files: list[UnsupportedFile] = Field(default_factory=list)
    workbooks: list[WorkbookInventory] = Field(default_factory=list)


# =============================================================================
# Stage 2: Preprocessing & Source Ground-Truth Models
# =============================================================================


class SourceEntry(BaseModel):
    """Normalized active text item extracted in Stage 2 with provenance."""

    source_type: SourceEntryType
    location: str
    text: str
    style_tags: list[str] = Field(default_factory=list)


class ExcludedStrikethrough(BaseModel):
    """Audit record of struck-through text removed in Stage 2."""

    source_type: ExcludedSourceType
    location: str
    text: str


class ImageAsset(BaseModel):
    """Embedded worksheet image extracted in Stage 2 with anchor and relative asset path."""

    image_id: str
    name: str
    description: str = ""
    anchor: str = "unknown"
    from_row: int | None = None
    from_col: int | None = None
    to_row: int | None = None
    to_col: int | None = None
    relative_path: str  # Relative to sheets/ or markdown book dir, e.g. "assets/03_sheet_img01.png"
    media_source: str = ""
    content_ext: str = ""


class SheetSourceDocument(BaseModel):
    """Per-sheet Stage 2 provenance document (sheets/01_<sheet>.source.json)."""

    schema_version: str = SCHEMA_VERSION
    book_name: str
    sheet_name: str
    sheet_slug: str
    classification: SheetClassification
    original_rows: int = 0
    original_cols: int = 0
    compressed_rows: int = 0
    compressed_cols: int = 0
    entries: list[SourceEntry] = Field(default_factory=list)
    images: list[ImageAsset] = Field(default_factory=list)
    excluded_strikethroughs: list[ExcludedStrikethrough] = Field(default_factory=list)
    warnings: list[str] = Field(default_factory=list)


class SheetPreprocessSummary(BaseModel):
    """Metadata entry per processed sheet in book_meta.json."""

    sheet_index: int
    sheet_name: str
    sheet_slug: str
    classification: SheetClassification
    html_path: str
    source_json_path: str
    image_assets: list[str] = Field(default_factory=list)  # Paths relative to stage2_dir
    warning_count: int = 0


class BookMeta(BaseModel):
    """Per-workbook Stage 2 manifest (stage2/<book_slug>/book_meta.json)."""

    schema_version: str = SCHEMA_VERSION
    book_id: str
    book_slug: str
    relative_path: str
    file_sha256: str = ""
    sheets: list[SheetPreprocessSummary] = Field(default_factory=list)


# =============================================================================
# Stage 3: LLM Reconstruction Models
# =============================================================================


class SheetLLMRunEntry(BaseModel):
    """Execution record for a single sheet in Stage 3."""

    book_slug: str
    sheet_slug: str
    sheet_name: str
    mode: LLMMode
    provider: str
    model: str = ""
    status: Literal["success", "exported", "failed", "skipped"]
    chunks: int = 1
    input_tokens: int | None = None
    output_tokens: int | None = None
    elapsed_sec: float = 0.0
    output_path: str = ""
    error: str | None = None


class LLMRunLog(BaseModel):
    """Top-level Stage 3 execution log (stage3/llm_run_log.json)."""

    schema_version: str = SCHEMA_VERSION
    generated_at: str = Field(default_factory=utc_now_iso)
    mode: LLMMode
    entries: list[SheetLLMRunEntry] = Field(default_factory=list)


class ManualEditEntry(BaseModel):
    """One Markdown file saved by hand from the Web UI."""

    book_slug: str
    sheet_slug: str
    sha256: str
    saved_at: str = Field(default_factory=utc_now_iso)


class ManualEditLog(BaseModel):
    """Hand-edited Markdown ledger (stage3/manual_edits.json).

    An entry only counts as a live edit while the file still matches ``sha256``;
    regenerating the sheet changes the file and thereby retires the entry.
    """

    schema_version: str = SCHEMA_VERSION
    entries: list[ManualEditEntry] = Field(default_factory=list)


# =============================================================================
# Stage 4: Verification & Quality Audit Models
# =============================================================================


class MissingTokenRecord(BaseModel):
    """Missing identifier or keyword traced back to its original cell/shape."""

    token: str
    layer: AuditLayer
    source_type: SourceEntryType
    location: str
    context_snippet: str = ""


class OmissionPhraseAlert(BaseModel):
    """Alert for LLM-introduced omission phrases not present in source text."""

    phrase: str
    source_count: int
    output_count: int


class SheetAuditResult(BaseModel):
    """Detailed Stage 4 audit metrics and findings for a single sheet."""

    book_slug: str
    sheet_slug: str
    sheet_name: str
    classification: SheetClassification
    status: AuditStatus
    identifier_total: int = 0
    identifier_matched: int = 0
    identifier_recall: float = 1.0
    keyword_total: int = 0
    keyword_matched: int = 0
    keyword_recall: float = 1.0
    source_char_count: int = 0
    output_char_count: int = 0
    char_ratio: float = 1.0
    missing_identifiers: list[MissingTokenRecord] = Field(default_factory=list)
    missing_keywords: list[MissingTokenRecord] = Field(default_factory=list)
    omission_alerts: list[OmissionPhraseAlert] = Field(default_factory=list)
    notes: list[str] = Field(default_factory=list)


def _default_summary_counts() -> dict[AuditStatus, int]:
    return {"PASS": 0, "WARN": 0, "FAIL": 0}


class AuditReport(BaseModel):
    """Top-level Stage 4 audit report (stage4/audit_report.json)."""

    schema_version: str = SCHEMA_VERSION
    generated_at: str = Field(default_factory=utc_now_iso)
    tokenizer_used: str = "regex"
    sheets: list[SheetAuditResult] = Field(default_factory=list)
    summary_counts: dict[AuditStatus, int] = Field(default_factory=_default_summary_counts)


# =============================================================================
# Pipeline Run Manifest (CLI & Future UI Job Registry Contract)
# =============================================================================


StageExecutionStatus = Literal["pending", "running", "completed", "failed"]


class StageStatusRecord(BaseModel):
    """Execution status and summary metrics for one pipeline stage inside a run."""

    status: StageExecutionStatus = "pending"
    updated_at: str = Field(default_factory=utc_now_iso)
    summary: dict[str, Any] = Field(default_factory=dict)
    error: str | None = None


class RunManifest(BaseModel):
    """Top-level run metadata persisted to <run_dir>/run_manifest.json."""

    schema_version: str = SCHEMA_VERSION
    project_name: str
    run_id: str
    created_at: str = Field(default_factory=utc_now_iso)
    updated_at: str = Field(default_factory=utc_now_iso)
    app_version: str
    input_source: str = ""
    input_snapshot_used: bool = False
    stages: dict[str, StageStatusRecord] = Field(default_factory=dict)
    config_snapshot: dict[str, Any] = Field(default_factory=dict)
