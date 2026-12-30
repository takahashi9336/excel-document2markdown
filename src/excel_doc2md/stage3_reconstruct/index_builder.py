"""Stage 3 workbook INDEX.md generator."""

from __future__ import annotations

from excel_doc2md.models import BookMeta, SheetLLMRunEntry


def render_book_index_markdown(
    meta: BookMeta,
    entries_by_slug: dict[str, SheetLLMRunEntry],
    *,
    is_prompt_dump: bool = False,
) -> str:
    """Render a workbook-level INDEX.md summarizing all processed sheets."""
    title_suffix = "プロンプト一覧 (export_only)" if is_prompt_dump else "設計書目次"
    lines: list[str] = [
        f"# {meta.relative_path} — {title_suffix}",
        "",
        f"- **ブック識別子**: `{meta.book_slug}`",
        f"- **元ファイル**: `{meta.relative_path}`",
    ]
    if meta.file_sha256:
        lines.append(f"- **SHA-256**: `{meta.file_sha256[:12]}...`")

    lines.extend(
        [
            f"- **収録シート数**: {len(meta.sheets)}",
            "",
            "| # | シート名 | 分類 | ステータス | チャンク | 注意事項 |",
            "| ---: | :--- | :--- | :--- | ---: | :--- |",
        ]
    )

    for sheet in meta.sheets:
        entry = entries_by_slug.get(sheet.sheet_slug)
        status = entry.status if entry else "skipped"
        chunks = entry.chunks if entry else 0
        safe_name = sheet.sheet_name.replace("|", "\\|")

        if is_prompt_dump:
            target_file = (
                f"./{sheet.sheet_slug}_part01.prompt.md"
                if chunks > 1
                else f"./{sheet.sheet_slug}.prompt.md"
            )
            link = f"[{safe_name}]({target_file})"
        elif status == "success":
            link = f"[{safe_name}](./{sheet.sheet_slug}.md)"
        else:
            link = safe_name

        notes: list[str] = []
        if sheet.classification == "diagram_heavy":
            notes.append("図形主体シート（元シートの矢印・レイアウトも確認推奨）")
        if sheet.image_assets:
            notes.append(f"埋め込み画像 {len(sheet.image_assets)}枚 (./assets/)")
        if sheet.warning_count > 0:
            notes.append(f"Stage2警告 {sheet.warning_count}件")
        if entry and entry.error:
            notes.append(f"エラー: {entry.error}")

        note_str = " / ".join(notes).replace("|", "\\|") if notes else "-"
        lines.append(
            f"| {sheet.sheet_index} | {link} | `{sheet.classification}` "
            f"| `{status}` | {chunks} | {note_str} |"
        )

    lines.append("")
    return "\n".join(lines)
