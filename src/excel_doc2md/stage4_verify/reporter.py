"""Human-readable Markdown audit report generator for Stage 4 verification."""

from __future__ import annotations

from excel_doc2md.models import AuditReport, AuditStatus, SheetAuditResult

_STATUS_ORDER: dict[AuditStatus, int] = {"FAIL": 0, "WARN": 1, "PASS": 2}
_STATUS_BADGE: dict[AuditStatus, str] = {
    "PASS": "PASS",
    "WARN": "WARN",
    "FAIL": "FAIL",
}


def _esc_cell(text: str) -> str:
    return text.replace("|", "\\|").replace("\n", " ")


def render_audit_report_markdown(report: AuditReport) -> str:
    """Render stage4/audit_report.md with summary metrics and provenance reverse-lookup tables."""
    total = len(report.sheets)
    pass_cnt = report.summary_counts.get("PASS", 0)
    warn_cnt = report.summary_counts.get("WARN", 0)
    fail_cnt = report.summary_counts.get("FAIL", 0)

    lines: list[str] = [
        "# Stage 4 検品・欠落検知レポート",
        "",
        f"- **生成日時 (UTC)**: `{report.generated_at}`",
        f"- **使用トークナイザ**: `{report.tokenizer_used}`",
        (
            f"- **対象シート数**: {total}"
            f"（`PASS`: {pass_cnt} / `WARN`: {warn_cnt} / `FAIL`: {fail_cnt}）"
        ),
        "",
        "## 1. シート別検品サマリ",
        "",
        (
            "| 判定 | ブック | シート | 分類 | Layer1 識別子網羅率 "
            "| Layer2 キーワード網羅率 | 文字数比 | 省略兆候 |"
        ),
        "| :--- | :--- | :--- | :--- | ---: | ---: | ---: | ---: |",
    ]

    if not report.sheets:
        lines.append("| - | (対象シートなし) | - | - | - | - | - | - |")
    else:
        for s in report.sheets:
            id_col = f"{s.identifier_recall:.1%} ({s.identifier_matched}/{s.identifier_total})"
            kw_col = f"{s.keyword_recall:.1%} ({s.keyword_matched}/{s.keyword_total})"
            ratio_col = f"{s.char_ratio:.1%} ({s.output_char_count}/{s.source_char_count})"
            omit_col = f"{len(s.omission_alerts)}件" if s.omission_alerts else "0"
            lines.append(
                f"| **{_STATUS_BADGE[s.status]}** "
                f"| `{_esc_cell(s.book_slug)}` "
                f"| {_esc_cell(s.sheet_name)} "
                f"| `{s.classification}` "
                f"| {id_col} "
                f"| {kw_col} "
                f"| {ratio_col} "
                f"| {omit_col} |"
            )

    # Detailed provenance findings for FAIL / WARN sheets (and PASS sheets with notes)
    flagged: list[SheetAuditResult] = sorted(
        [s for s in report.sheets if s.status != "PASS" or s.notes],
        key=lambda s: (_STATUS_ORDER[s.status], s.book_slug, s.sheet_slug),
    )

    lines.extend(["", "## 2. 欠落・警告の詳細（元シート座標・図形ID 逆引き）", ""])
    if not flagged:
        lines.append("全シートで欠落・省略兆候は検知されませんでした（全件 `PASS`）。")
        lines.append("")
        return "\n".join(lines)

    for s in flagged:
        lines.append(
            f"### [{s.status}] `{s.book_slug}` / {s.sheet_name} (`{s.sheet_slug}`)"
        )
        lines.append("")

        if s.missing_identifiers:
            lines.append(
                f"#### Layer 1: 欠落した識別子・コード・数値 ({len(s.missing_identifiers)}件)"
            )
            lines.append("")
            lines.append("| 欠落トークン | 由来種別 | 元座標 / 図形ID | 元テキスト抜粋 |")
            lines.append("| :--- | :--- | :--- | :--- |")
            for rec in s.missing_identifiers:
                lines.append(
                    f"| `{_esc_cell(rec.token)}` | `{rec.source_type}` "
                    f"| `{_esc_cell(rec.location)}` | {_esc_cell(rec.context_snippet)} |"
                )
            lines.append("")

        if s.missing_keywords:
            lines.append(f"#### Layer 2: 欠落した日本語キーワード ({len(s.missing_keywords)}件)")
            lines.append("")
            lines.append("| 欠落キーワード | 由来種別 | 元座標 / 図形ID | 元テキスト抜粋 |")
            lines.append("| :--- | :--- | :--- | :--- |")
            for rec in s.missing_keywords:
                lines.append(
                    f"| `{_esc_cell(rec.token)}` | `{rec.source_type}` "
                    f"| `{_esc_cell(rec.location)}` | {_esc_cell(rec.context_snippet)} |"
                )
            lines.append("")

        if s.omission_alerts:
            lines.append(f"#### Layer 3: 新規増加した省略表現 ({len(s.omission_alerts)}件)")
            lines.append("")
            for alert in s.omission_alerts:
                lines.append(
                    f"- `{alert.phrase}`: "
                    f"元テキスト {alert.source_count}回 → 出力MD {alert.output_count}回"
                )
            lines.append("")

        if s.notes:
            lines.append("#### 注記・その他チェック")
            lines.append("")
            for note in s.notes:
                lines.append(f"- {note}")
            lines.append("")

    return "\n".join(lines).rstrip() + "\n"
