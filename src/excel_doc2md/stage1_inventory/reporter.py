"""Stage 1 report writers for inventory.json and human-readable inventory_summary.md."""

from __future__ import annotations

from collections import Counter
from pathlib import Path

from excel_doc2md.models import InventoryReport, SheetInventory, WorkbookInventory
from excel_doc2md.utils.sanitize import write_text_utf8


def _format_style_summary(sheet: SheetInventory) -> str:
    sp = sheet.style_profile
    parts: list[str] = []
    if sp.strikethrough_cells:
        parts.append(f"strike:{sp.strikethrough_cells}")
    if sp.bold_cells:
        parts.append(f"bold:{sp.bold_cells}")
    if sp.indented_cells:
        parts.append(f"indent:{sp.indented_cells}")
    if sp.font_color_counts:
        f_str = ",".join(f"{k}={v}" for k, v in sp.font_color_counts.items())
        parts.append(f"font({f_str})")
    if sp.fill_color_counts:
        b_str = ",".join(f"{k}={v}" for k, v in sp.fill_color_counts.items())
        parts.append(f"bg({b_str})")
    return "; ".join(parts) if parts else "-"


def _aggregate_book_styles(book: WorkbookInventory) -> tuple[dict[str, int], dict[str, int]]:
    font_totals: Counter[str] = Counter()
    fill_totals: Counter[str] = Counter()
    for s in book.sheets:
        font_totals.update(s.style_profile.font_color_counts)
        fill_totals.update(s.style_profile.fill_color_counts)
    return dict(sorted(font_totals.items())), dict(sorted(fill_totals.items()))


def render_inventory_markdown(report: InventoryReport) -> str:
    """Render a human-readable Markdown summary report from InventoryReport."""
    total_sheets = sum(len(wb.sheets) for wb in report.workbooks)
    selected_sheets = sum(
        1 for wb in report.workbooks for s in wb.sheets if s.selected
    )
    cls_counts: Counter[str] = Counter(
        s.classification for wb in report.workbooks for s in wb.sheets
    )

    converted_books = sum(1 for wb in report.workbooks if wb.converted_from is not None)
    lines: list[str] = [
        "# Stage 1 インベントリ・シート仕分けサマリ",
        "",
        f"- **入力ルート**: `{report.input_root}`",
        f"- **生成日時 (UTC)**: `{report.generated_at}`",
        f"- **対象ブック数**: {len(report.workbooks)}（うち旧形式自動変換: {converted_books} 件）",
        f"- **総シート数**: {total_sheets}（Stage 2 処理対象: **{selected_sheets}**）",
        f"- **非対応ファイル警告**: {len(report.unsupported_files)} 件",
        "",
        "## シート分類内訳",
        "",
        "| 分類 | 件数 |",
        "| :--- | ---: |",
    ]
    for cls_name in ("text_table", "hybrid", "diagram_heavy", "exclude", "empty"):
        lines.append(f"| `{cls_name}` | {cls_counts.get(cls_name, 0)} |")

    if report.unsupported_files:
        lines.extend(
            [
                "",
                "## 非対応ファイル警告（要事前変換）",
                "",
                "以下のファイルは `.xlsx` / `.xlsm` ではないため自動処理から除外されました。",
                "`--convert-legacy`（または `stage1.legacy_conversion.enabled: true`）を"
                "有効にするか、LibreOffice 等で `.xlsx` へ変換したうえで再実行してください。",
                "",
                "| パス | 拡張子 | 理由 | 変換コマンド例 |",
                "| :--- | :--- | :--- | :--- |",
            ]
        )
        for uf in report.unsupported_files:
            lines.append(
                f"| `{uf.path}` | `{uf.extension}` | `{uf.reason}` | `{uf.conversion_hint}` |"
            )

    lines.extend(["", "## ブック別シート一覧", ""])

    for wb in report.workbooks:
        conv_badge = (
            f" [自動変換済: `{wb.conversion_backend}`]" if wb.converted_from is not None else ""
        )
        lines.append(f"### `{wb.relative_path}` (`{wb.book_id}`){conv_badge}")
        lines.append("")

        font_totals, fill_totals = _aggregate_book_styles(wb)
        if font_totals or fill_totals:
            f_desc = ", ".join(f"{k}: {v}" for k, v in font_totals.items()) or "なし"
            b_desc = ", ".join(f"{k}: {v}" for k, v in fill_totals.items()) or "なし"
            lines.append(
                f"- **書式・色プロファイル（凡例把握用）**: "
                f"文字色=[{f_desc}] / 背景色=[{b_desc}]"
            )
            lines.append("")

        lines.extend(
            [
                "| # | シート名 | 表示 | 分類 | 対象 | 行×列 | 非空セル | 結合数(率) "
                "| 図形/群/線/画 | コメント/数式 | 書式シグナル |",
                "| ---: | :--- | :--- | :--- | :---: | :---: | ---: | :---: "
                "| :---: | :---: | :--- |",
            ]
        )
        for s in wb.sheets:
            m = s.metrics
            sel = "○" if s.selected else "-"
            safe_name = s.sheet_name.replace("|", "\\|")
            obj_str = f"{m.shapes}/{m.group_shapes}/{m.connectors}/{m.images}"
            cf_str = f"{m.comments}/{m.formulas}"
            merge_str = f"{m.merged_ranges} ({m.merged_cell_ratio:.0%})"
            style_str = _format_style_summary(s).replace("|", "\\|")
            lines.append(
                f"| {s.sheet_index} | {safe_name} | `{s.visibility}` | `{s.classification}` "
                f"| {sel} | {m.used_rows}×{m.used_cols} | {m.non_empty_cells} | {merge_str} "
                f"| {obj_str} | {cf_str} | {style_str} |"
            )
        lines.append("")

    return "\n".join(lines).rstrip() + "\n"


def write_inventory_outputs(
    report: InventoryReport,
    stage1_dir: Path,
) -> tuple[Path, Path]:
    """Write stage1/inventory.json and stage1/inventory_summary.md."""
    stage1_dir.mkdir(parents=True, exist_ok=True)
    json_path = stage1_dir / "inventory.json"
    md_path = stage1_dir / "inventory_summary.md"

    write_text_utf8(json_path, report.model_dump_json(indent=2) + "\n")
    write_text_utf8(md_path, render_inventory_markdown(report))
    return json_path, md_path
