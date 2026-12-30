"""Stage 4: 3-layer verification and omission detection."""

from __future__ import annotations

from excel_doc2md.stage4_verify.extractors import (
    KeywordTokenizer,
    RegexKeywordTokenizer,
    SudachiKeywordTokenizer,
    build_keyword_tokenizer,
    detect_omission_phrases,
    extract_identifiers,
)
from excel_doc2md.stage4_verify.normalizer import (
    count_meaningful_chars,
    normalize_text,
    strip_frontmatter,
    strip_markdown_syntax,
)
from excel_doc2md.stage4_verify.reporter import render_audit_report_markdown
from excel_doc2md.stage4_verify.runner import run_stage4
from excel_doc2md.stage4_verify.verifier import verify_sheet

__all__ = [
    "KeywordTokenizer",
    "RegexKeywordTokenizer",
    "SudachiKeywordTokenizer",
    "build_keyword_tokenizer",
    "count_meaningful_chars",
    "detect_omission_phrases",
    "extract_identifiers",
    "normalize_text",
    "render_audit_report_markdown",
    "run_stage4",
    "strip_frontmatter",
    "strip_markdown_syntax",
    "verify_sheet",
]
