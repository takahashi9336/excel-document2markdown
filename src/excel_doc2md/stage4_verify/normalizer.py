"""Text normalization and Markdown stripping helpers for Stage 4 verification."""

from __future__ import annotations

import re
import unicodedata

_FRONTMATTER_RE = re.compile(r"\A---\s*\n.*?\n---\s*(?:\n+|\Z)", re.DOTALL)
_MD_IMAGE_RE = re.compile(r"!\[([^\]]*)\]\([^)]+\)")
_MD_LINK_RE = re.compile(r"\[([^\]]+)\]\(([^)]+)\)")
_MD_TABLE_SEP_RE = re.compile(r"^\s*\|?(?:\s*:?-{3,}:?\s*\|)+\s*:?-{3,}:?\s*\|?\s*$", re.MULTILINE)
_HTML_BR_RE = re.compile(r"<br\s*/?>", re.IGNORECASE)
_HTML_TAG_RE = re.compile(
    r"</?(?:strong|em|b|i|span|code|sub|sup|p|div|table|tr|td|th)[^>]*>",
    re.IGNORECASE,
)
_MD_DECOR_RE = re.compile(r"[`*~#>|]+")
_WHITESPACE_RE = re.compile(r"\s+")
_NON_MEANINGFUL_RE = re.compile(r"[\s|`*~#>\-\[\]()（）「」『』【】、。・,:;!?！？/\\]+")


def normalize_text(text: str) -> str:
    """Apply NFKC normalization and canonical LF line endings."""
    normalized = unicodedata.normalize("NFKC", text)
    return normalized.replace("\r\n", "\n").replace("\r", "\n")


def strip_frontmatter(md_text: str) -> str:
    """Remove leading YAML frontmatter block if present."""
    return _FRONTMATTER_RE.sub("", md_text)


def _replace_md_link(match: re.Match[str]) -> str:
    label, target = match.group(1), match.group(2)
    if target.startswith(("http://", "https://", "/")):
        return f"{label} {target}"
    return label


def strip_markdown_syntax(md_text: str) -> str:
    """Convert Markdown body to plain NFKC-normalized text for fair char-ratio & token checks.

    Preserves all text content, identifiers, URLs, paths, and numbers while removing
    YAML frontmatter, Markdown table separator lines, image links, and formatting punctuation.
    """
    body = normalize_text(strip_frontmatter(md_text))
    body = _HTML_BR_RE.sub("\n", body)
    body = _HTML_TAG_RE.sub("", body)
    body = _MD_IMAGE_RE.sub("", body)
    body = _MD_LINK_RE.sub(_replace_md_link, body)
    body = _MD_TABLE_SEP_RE.sub("", body)
    body = _MD_DECOR_RE.sub(" ", body)
    return body


def count_meaningful_chars(text: str) -> int:
    """Count non-whitespace, non-punctuation characters after NFKC normalization."""
    cleaned = _NON_MEANINGFUL_RE.sub("", normalize_text(text))
    return len(cleaned)


def make_context_snippet(text: str, max_len: int = 80) -> str:
    """Build a compact single-line context snippet for provenance reporting."""
    compact = _WHITESPACE_RE.sub(" ", text).strip()
    if len(compact) <= max_len:
        return compact
    return compact[: max_len - 1] + "…"
