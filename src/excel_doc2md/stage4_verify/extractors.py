"""Layer 1 (identifiers/numbers), Layer 2 (Japanese keywords), and Layer 3 (omissions)."""

from __future__ import annotations

import re
from abc import ABC, abstractmethod
from typing import Any

from excel_doc2md.config import Stage4Config
from excel_doc2md.models import OmissionPhraseAlert
from excel_doc2md.stage4_verify.normalizer import normalize_text

# Ordered Layer 1 patterns (highest specificity first so sub-tokens aren't double-extracted)
_L1_PATTERNS: list[tuple[str, re.Pattern[str]]] = [
    ("url", re.compile(r"https?://[^\s<>)\"'\]、。」）】`]+")),
    (
        "path",
        re.compile(r"(?<![A-Za-z0-9._:/-])/[A-Za-z0-9._-]+(?:/[A-Za-z0-9._~:{}-]+)*"),
    ),
    ("date", re.compile(r"(?<![A-Za-z0-9])\d{4}[/-]\d{1,2}[/-]\d{1,2}(?![A-Za-z0-9])")),
    ("time", re.compile(r"(?<![A-Za-z0-9:])\d{1,2}:\d{2}(?::\d{2})?(?![A-Za-z0-9:])")),
    (
        "compound_id",
        re.compile(r"(?<![A-Za-z0-9_-])[A-Za-z][A-Za-z0-9]*(?:[_-][A-Za-z0-9]+)+(?![A-Za-z0-9_-])"),
    ),
    (
        "quantity",
        re.compile(
            r"(?<![A-Za-z0-9._-])\d+(?:,\d{3})*(?:\.\d+)?"
            r"(?:%|円|日|件|桁|文字|バイト|秒|分|時間|ヶ月|か月|週|年|回|行|列|MB|GB|KB|TB|ms|px)"
        ),
    ),
    (
        "version_or_decimal",
        re.compile(r"(?<![A-Za-z0-9._-])v?\d+\.\d+(?:\.\d+)*(?![A-Za-z0-9._-])"),
    ),
    (
        "alnum_id",
        re.compile(
            r"(?<![A-Za-z0-9_-])(?:[A-Z]{3,}[0-9]*|[A-Za-z]+[0-9]+[A-Za-z0-9]*)(?![A-Za-z0-9_-])"
        ),
    ),
    (
        "number",
        re.compile(r"(?<![A-Za-z0-9._-])\d{2,}(?:,\d{3})*(?![A-Za-z0-9._-])"),
    ),
]

_QUANTITY_SPLIT_RE = re.compile(r"^(\d+(?:,\d{3})*(?:\.\d+)?)(.+)$")
_DATE_SPLIT_RE = re.compile(r"^(\d{4})[/-](\d{1,2})[/-](\d{1,2})$")
_COMMA_NUMBER_RE = re.compile(r"^\d{1,3}(?:,\d{3})+(?:\.\d+)?$")
_PLAIN_LONG_INT_RE = re.compile(r"^\d{4,}(?:\.\d+)?$")

# Layer 2 regex fallback: Kanji runs (2+ chars) and Katakana runs (2+ chars)
_JA_KEYWORD_RE = re.compile(r"[\u4E00-\u9FFF々ヶ]{2,}|[ァ-ヶー]{2,}")

# High-frequency generic Japanese noun fragments excluded from Sudachi/regex noise
_BUILTIN_JA_STOPWORDS = frozenset(
    {
        "こと",
        "もの",
        "ため",
        "よう",
        "など",
        "場合",
        "以下",
        "以上",
        "下記",
        "上記",
        "参照",
        "項目",
        "仕様",
        "備考",
        "概要",
        "詳細",
        "内容",
        "説明",
        "一覧",
        "区分",
        "種別",
        "任意",
    }
)


def _normalize_stopwords(stopwords: list[str] | set[str]) -> set[str]:
    result: set[str] = set()
    for w in stopwords:
        nw = normalize_text(w).strip()
        if nw:
            result.add(nw)
            result.add(nw.lower())
    return result


def extract_identifiers(text: str, stopwords: set[str] | None = None) -> list[str]:
    """Extract high-signal Layer 1 identifiers, paths, dates, quantities, and numbers."""
    sw = stopwords or set()
    norm = normalize_text(text)
    working = norm
    extracted: list[str] = []
    seen: set[str] = set()

    for _kind, pattern in _L1_PATTERNS:
        spans: list[tuple[int, int]] = []
        for match in pattern.finditer(working):
            token = match.group(0).rstrip(".,;:)")
            if not token:
                continue
            spans.append(match.span())
            if token in sw or token.lower() in sw:
                continue
            if token not in seen:
                seen.add(token)
                extracted.append(token)
        if spans:
            chars = list(working)
            for s_idx, e_idx in spans:
                for pos in range(s_idx, e_idx):
                    chars[pos] = " "
            working = "".join(chars)

    return extracted


def identifier_present_in_text(token: str, normalized_target: str) -> bool:
    """Check whether a Layer 1 identifier/number is faithfully preserved in normalized Markdown."""
    if token in normalized_target:
        return True

    # Allow optional whitespace between number and unit (e.g. '90日' vs '90 日')
    qty_m = _QUANTITY_SPLIT_RE.match(token)
    if qty_m:
        num_part, unit_part = qty_m.group(1), qty_m.group(2)
        num_alt = num_part.replace(",", "")
        pattern = re.compile(
            rf"(?:{re.escape(num_part)}|{re.escape(num_alt)})\s*{re.escape(unit_part)}"
        )
        if pattern.search(normalized_target):
            return True

    # Allow YYYY/MM/DD <-> YYYY-MM-DD and zero-padding equivalence
    date_m = _DATE_SPLIT_RE.match(token)
    if date_m:
        year, month, day = date_m.group(1), int(date_m.group(2)), int(date_m.group(3))
        date_re = re.compile(rf"{year}[/-]0?{month}[/-]0?{day}(?!\d)")
        if date_re.search(normalized_target):
            return True

    # Allow comma-separated vs plain numbers (e.g. '1,500' <-> '1500')
    if _COMMA_NUMBER_RE.match(token):
        plain = token.replace(",", "")
        if plain in normalized_target:
            return True
    elif _PLAIN_LONG_INT_RE.match(token) and not token.startswith("0"):
        int_part, *frac = token.split(".")
        formatted = f"{int(int_part):,}" + (f".{frac[0]}" if frac else "")
        if formatted in normalized_target:
            return True

    return False


class KeywordTokenizer(ABC):
    """Abstract interface for Layer 2 Japanese keyword extraction."""

    name: str = "regex"

    @abstractmethod
    def extract_keywords(self, text: str, stopwords: set[str]) -> list[str]:
        """Return deduplicated domain keywords extracted from text."""


class RegexKeywordTokenizer(KeywordTokenizer):
    """Zero-dependency fallback tokenizer extracting Kanji and Katakana keyword runs."""

    name = "regex"

    def extract_keywords(self, text: str, stopwords: set[str]) -> list[str]:
        norm = normalize_text(text)
        result: list[str] = []
        seen: set[str] = set()
        for match in _JA_KEYWORD_RE.finditer(norm):
            kw = match.group(0)
            if kw in stopwords or kw in _BUILTIN_JA_STOPWORDS:
                continue
            if kw not in seen:
                seen.add(kw)
                result.append(kw)
        return result


class SudachiKeywordTokenizer(KeywordTokenizer):
    """Morphological keyword extractor powered by optional sudachipy + sudachidict_core."""

    name = "sudachi"

    def __init__(self, split_mode: str = "C") -> None:
        from sudachipy import dictionary, tokenizer

        mode_map = {
            "A": tokenizer.Tokenizer.SplitMode.A,
            "B": tokenizer.Tokenizer.SplitMode.B,
            "C": tokenizer.Tokenizer.SplitMode.C,
        }
        self._mode = mode_map.get(split_mode.upper(), tokenizer.Tokenizer.SplitMode.C)
        self._tokenizer: Any = dictionary.Dictionary().create()

    def extract_keywords(self, text: str, stopwords: set[str]) -> list[str]:
        norm = normalize_text(text)
        result: list[str] = []
        seen: set[str] = set()
        for morph in self._tokenizer.tokenize(norm, self._mode):
            pos = morph.part_of_speech()
            if not pos or pos[0] != "名詞":
                continue
            if len(pos) > 1 and pos[1] in {"数詞", "助数詞可能", "非自立可能", "代名詞"}:
                continue
            surface = normalize_text(morph.surface()).strip()
            if len(surface) < 2:
                continue
            # Skip pure ASCII tokens (already verified strictly in Layer 1)
            if surface.isascii():
                continue
            if surface in stopwords or surface in _BUILTIN_JA_STOPWORDS:
                continue
            if surface not in seen:
                seen.add(surface)
                result.append(surface)
        return result


def build_keyword_tokenizer(cfg: Stage4Config) -> KeywordTokenizer:
    """Create configured keyword tokenizer with automatic fallback when sudachipy is absent."""
    if cfg.tokenizer == "sudachi":
        try:
            return SudachiKeywordTokenizer(split_mode=cfg.sudachi_split_mode)
        except Exception:
            return RegexKeywordTokenizer()
    return RegexKeywordTokenizer()


def detect_omission_phrases(
    source_text: str,
    output_text: str,
    phrases: list[str],
) -> list[OmissionPhraseAlert]:
    """Detect LLM-introduced omission phrases whose frequency increased relative to source."""
    norm_source = normalize_text(source_text)
    norm_output = normalize_text(output_text)
    alerts: list[OmissionPhraseAlert] = []
    seen_norm: set[str] = set()

    for raw_phrase in phrases:
        phrase = normalize_text(raw_phrase).strip()
        if not phrase or phrase in seen_norm:
            continue
        seen_norm.add(phrase)
        src_cnt = norm_source.count(phrase)
        out_cnt = norm_output.count(phrase)
        if out_cnt > src_cnt:
            alerts.append(
                OmissionPhraseAlert(
                    phrase=raw_phrase,
                    source_count=src_cnt,
                    output_count=out_cnt,
                )
            )
    return alerts


def build_stopword_set(cfg: Stage4Config) -> set[str]:
    """Build normalized stopword lookup set from Stage 4 configuration."""
    return _normalize_stopwords(cfg.stopwords)
