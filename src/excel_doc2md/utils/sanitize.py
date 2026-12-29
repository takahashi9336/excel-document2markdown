"""Cross-platform filename sanitization, NFKC normalization, and UTF-8 I/O helpers."""

from __future__ import annotations

import hashlib
import re
import unicodedata
from pathlib import Path

# Characters disallowed in Windows/POSIX file names plus ASCII control characters
_FORBIDDEN_CHARS_RE = re.compile(r'[\\/:*?"<>|\x00-\x1f\x7f]')
_WHITESPACE_RE = re.compile(r"\s+")
_MULTI_UNDERSCORE_RE = re.compile(r"_+")

# Windows reserved device names (case-insensitive)
_WINDOWS_RESERVED_NAMES = frozenset(
    {
        "CON",
        "PRN",
        "AUX",
        "NUL",
        *(f"COM{i}" for i in range(1, 10)),
        *(f"LPT{i}" for i in range(1, 10)),
    }
)


def normalize_text_nfkc(text: str) -> str:
    """Normalize text with NFKC and unify line endings to LF."""
    normalized = unicodedata.normalize("NFKC", text)
    return normalized.replace("\r\n", "\n").replace("\r", "\n")


def sanitize_slug(name: str, max_length: int = 60, fallback: str = "unnamed") -> str:
    """Convert an arbitrary workbook/sheet name into a safe cross-platform filename slug.

    Preserves readable Japanese characters while removing forbidden Windows/POSIX chars,
    guarding against Windows reserved device names, and capping length with a short
    deterministic hash suffix when truncation occurs.
    """
    if max_length < 12:
        raise ValueError("max_length must be at least 12")

    raw = unicodedata.normalize("NFKC", name).strip()
    cleaned = _FORBIDDEN_CHARS_RE.sub("_", raw)
    cleaned = _WHITESPACE_RE.sub("_", cleaned)
    cleaned = _MULTI_UNDERSCORE_RE.sub("_", cleaned)
    cleaned = cleaned.strip(" ._")

    if not cleaned:
        cleaned = fallback

    if cleaned.upper() in _WINDOWS_RESERVED_NAMES:
        cleaned = f"_{cleaned}"

    if len(cleaned) > max_length:
        digest = hashlib.sha256(name.encode("utf-8")).hexdigest()[:6]
        keep = max_length - 7  # "_" + 6 hex chars
        prefix = cleaned[:keep].rstrip(" ._") or fallback
        cleaned = f"{prefix}_{digest}"

    return cleaned


def make_indexed_slug(
    index: int,
    name: str,
    width: int = 2,
    max_length: int = 60,
    fallback: str = "unnamed",
) -> str:
    """Create a zero-padded indexed slug such as '01_sheet_name'."""
    if index < 1:
        raise ValueError("index must be >= 1")
    slug = sanitize_slug(name, max_length=max_length, fallback=fallback)
    return f"{index:0{width}d}_{slug}"


def write_text_utf8(path: Path, content: str) -> None:
    """Write text to path using UTF-8 encoding, creating parent directories if needed."""
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8", newline="\n")


def read_text_utf8(path: Path) -> str:
    """Read text from path using UTF-8 encoding."""
    return path.read_text(encoding="utf-8")
