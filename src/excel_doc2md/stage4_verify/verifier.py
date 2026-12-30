"""Stage 4 3-layer verification engine comparing Stage 2 source.json against Stage 3 Markdown."""

from __future__ import annotations

from excel_doc2md.config import Stage4Config
from excel_doc2md.models import (
    AuditStatus,
    MissingTokenRecord,
    SheetAuditResult,
    SheetSourceDocument,
    SourceEntry,
)
from excel_doc2md.stage4_verify.extractors import (
    KeywordTokenizer,
    build_keyword_tokenizer,
    build_stopword_set,
    detect_omission_phrases,
    extract_identifiers,
    identifier_present_in_text,
)
from excel_doc2md.stage4_verify.normalizer import (
    count_meaningful_chars,
    make_context_snippet,
    normalize_text,
    strip_frontmatter,
    strip_markdown_syntax,
)

_MIN_CHARS_FOR_RATIO_CHECK = 20


def _collect_provenance_tokens(
    entries: list[SourceEntry],
    extractor: object,
) -> dict[str, SourceEntry]:
    """Map each unique extracted token to its first originating SourceEntry."""
    token_origin: dict[str, SourceEntry] = {}
    assert callable(extractor)
    for entry in entries:
        tokens = extractor(entry.text)
        for tok in tokens:
            if tok not in token_origin:
                token_origin[tok] = entry
    return token_origin


def verify_sheet(
    source_doc: SheetSourceDocument,
    markdown_text: str | None,
    cfg: Stage4Config,
    *,
    book_slug: str,
    tokenizer: KeywordTokenizer | None = None,
) -> SheetAuditResult:
    """Audit a sheet's Markdown output against Stage 2 source.json provenance ground truth."""
    active_tokenizer = tokenizer or build_keyword_tokenizer(cfg)
    stopwords = build_stopword_set(cfg)

    # Layer 1 & Layer 2 source token provenance maps (derived exclusively from active entries;
    # excluded_strikethroughs are intentionally NOT included so removed text never causes alerts)
    id_origins = _collect_provenance_tokens(
        source_doc.entries,
        lambda txt: extract_identifiers(txt, stopwords),
    )
    kw_origins = _collect_provenance_tokens(
        source_doc.entries,
        lambda txt: active_tokenizer.extract_keywords(txt, stopwords),
    )

    source_full_text = "\n".join(e.text for e in source_doc.entries)
    source_char_count = count_meaningful_chars(source_full_text)

    notes: list[str] = []
    if source_doc.classification == "diagram_heavy":
        notes.append(
            "diagram_heavy: 図形主体シートのため矢印・レイアウト詳細は元シートも併せて確認推奨"
        )

    # Handle missing Markdown output (e.g. Stage 3 failed or skipped)
    if markdown_text is None:
        missing_ids = [
            MissingTokenRecord(
                token=tok,
                layer="identifier",
                source_type=origin.source_type,
                location=origin.location,
                context_snippet=make_context_snippet(origin.text),
            )
            for tok, origin in id_origins.items()
        ]
        missing_kws = [
            MissingTokenRecord(
                token=tok,
                layer="keyword",
                source_type=origin.source_type,
                location=origin.location,
                context_snippet=make_context_snippet(origin.text),
            )
            for tok, origin in kw_origins.items()
        ]
        notes.append("markdown_missing: Stage 3 の出力 Markdown ファイルが存在しません")
        return SheetAuditResult(
            book_slug=book_slug,
            sheet_slug=source_doc.sheet_slug,
            sheet_name=source_doc.sheet_name,
            classification=source_doc.classification,
            status="FAIL",
            identifier_total=len(id_origins),
            identifier_matched=0,
            identifier_recall=0.0 if id_origins else 1.0,
            keyword_total=len(kw_origins),
            keyword_matched=0,
            keyword_recall=0.0 if kw_origins else 1.0,
            source_char_count=source_char_count,
            output_char_count=0,
            char_ratio=0.0 if source_char_count > 0 else 1.0,
            missing_identifiers=missing_ids,
            missing_keywords=missing_kws,
            omission_alerts=[],
            notes=notes,
        )

    norm_md_raw = normalize_text(strip_frontmatter(markdown_text))
    plain_md = strip_markdown_syntax(markdown_text)
    output_char_count = count_meaningful_chars(plain_md)
    char_ratio = (
        round(output_char_count / source_char_count, 4) if source_char_count > 0 else 1.0
    )

    # Layer 1: Exact identifier / path / date / number recall
    missing_identifiers: list[MissingTokenRecord] = []
    for tok, origin in id_origins.items():
        if not (
            identifier_present_in_text(tok, norm_md_raw)
            or identifier_present_in_text(tok, plain_md)
        ):
            missing_identifiers.append(
                MissingTokenRecord(
                    token=tok,
                    layer="identifier",
                    source_type=origin.source_type,
                    location=origin.location,
                    context_snippet=make_context_snippet(origin.text),
                )
            )
    id_total = len(id_origins)
    id_matched = id_total - len(missing_identifiers)
    id_recall = round(id_matched / id_total, 4) if id_total > 0 else 1.0

    # Layer 2: Japanese domain keyword recall (substring check against NFKC plain Markdown avoids
    # false positives from compound segmentation differences while catching real omissions)
    missing_keywords: list[MissingTokenRecord] = []
    for kw, origin in kw_origins.items():
        if kw not in plain_md and kw not in norm_md_raw:
            missing_keywords.append(
                MissingTokenRecord(
                    token=kw,
                    layer="keyword",
                    source_type=origin.source_type,
                    location=origin.location,
                    context_snippet=make_context_snippet(origin.text),
                )
            )
    kw_total = len(kw_origins)
    kw_matched = kw_total - len(missing_keywords)
    kw_recall = round(kw_matched / kw_total, 4) if kw_total > 0 else 1.0

    # Layer 3: Newly increased LLM omission phrases + volume drop + image link integrity
    omission_alerts = detect_omission_phrases(source_full_text, plain_md, cfg.omission_phrases)

    missing_image_count = 0
    for img in source_doc.images:
        if img.relative_path not in markdown_text:
            missing_image_count += 1
            notes.append(f"missing_image_link: {img.relative_path} ({img.anchor})")

    # Status determination (FAIL > WARN > PASS)
    th = cfg.thresholds
    status: AuditStatus = "PASS"

    is_fail = (
        (id_total > 0 and id_recall < th.identifier_recall_fail)
        or (kw_total > 0 and kw_recall < th.keyword_recall_fail)
        or (source_char_count >= _MIN_CHARS_FOR_RATIO_CHECK and char_ratio < th.min_char_ratio_fail)
    )
    is_warn = (
        (id_total > 0 and id_recall < th.identifier_recall_warn)
        or (kw_total > 0 and kw_recall < th.keyword_recall_warn)
        or (source_char_count >= _MIN_CHARS_FOR_RATIO_CHECK and char_ratio < th.min_char_ratio_warn)
        or len(omission_alerts) > 0
        or missing_image_count > 0
    )

    if is_fail:
        status = "FAIL"
    elif is_warn:
        status = "WARN"

    if source_char_count >= _MIN_CHARS_FOR_RATIO_CHECK and char_ratio < th.min_char_ratio_warn:
        notes.append(
            "low_char_ratio: 出力文字数比が低下しています "
            f"({output_char_count}/{source_char_count} = {char_ratio:.2%})"
        )

    return SheetAuditResult(
        book_slug=book_slug,
        sheet_slug=source_doc.sheet_slug,
        sheet_name=source_doc.sheet_name,
        classification=source_doc.classification,
        status=status,
        identifier_total=id_total,
        identifier_matched=id_matched,
        identifier_recall=id_recall,
        keyword_total=kw_total,
        keyword_matched=kw_matched,
        keyword_recall=kw_recall,
        source_char_count=source_char_count,
        output_char_count=output_char_count,
        char_ratio=char_ratio,
        missing_identifiers=missing_identifiers,
        missing_keywords=missing_keywords,
        omission_alerts=omission_alerts,
        notes=notes,
    )
