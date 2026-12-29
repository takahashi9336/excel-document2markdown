"""Stage 2 lightweight semantic HTML renderer."""

from __future__ import annotations

import html

from excel_doc2md.config import Stage2Config
from excel_doc2md.models import SheetClassification
from excel_doc2md.stage2_preprocess.cell_extractor import ExtractedComment
from excel_doc2md.stage2_preprocess.grid_compressor import CompressedGrid, LogicalCell
from excel_doc2md.utils.ooxml import ExtractedShape


def _attr(name: str, value: str) -> str:
    return f' {name}="{html.escape(value, quote=True)}"'


def _escape_multiline(text: str) -> str:
    normalized = text.replace("\r\n", "\n").replace("\r", "\n")
    return html.escape(normalized, quote=False).replace("\n", "<br>")


def _is_header_cell(cell: LogicalCell, cfg: Stage2Config) -> bool:
    sem = cfg.semantic_styles
    if not (sem.enabled and sem.infer_table_headers):
        return False
    return cell.data.bg_label == "header"


def _render_cell_element(
    lcell: LogicalCell,
    cfg: Stage2Config,
    *,
    row_bg_hoisted: str | None,
) -> str:
    sem = cfg.semantic_styles
    d = lcell.data
    is_th = _is_header_cell(lcell, cfg)
    tag = "th" if is_th else "td"

    attrs: list[str] = []
    if lcell.rowspan > 1:
        attrs.append(_attr("rowspan", str(lcell.rowspan)))
    if lcell.colspan > 1:
        attrs.append(_attr("colspan", str(lcell.colspan)))

    if sem.enabled:
        if d.heading_level is not None and not is_th:
            attrs.append(_attr("data-heading-level", str(d.heading_level)))
        if d.indent > 0:
            attrs.append(_attr("data-indent", str(d.indent)))
        if d.font_emphasis and not d.is_rich_text:
            attrs.append(_attr("data-emphasis", d.font_emphasis))
        # Skip redundant data-bg="header" on <th> and hoisted row-level bg
        if (
            d.bg_label
            and not (is_th and d.bg_label == "header")
            and d.bg_label != row_bg_hoisted
        ):
            attrs.append(_attr("data-bg", d.bg_label))

    content = d.inner_html
    if sem.enabled and d.is_bold and not d.is_rich_text and not is_th:
        content = f"<strong>{content}</strong>"

    return f"      <{tag}{''.join(attrs)}>{content}</{tag}>"


def render_sheet_html(
    *,
    book_name: str,
    sheet_name: str,
    classification: SheetClassification,
    grid: CompressedGrid,
    shapes: list[ExtractedShape],
    comments: list[ExtractedComment],
    cfg: Stage2Config,
) -> str:
    """Render compressed table, DrawingML shapes, and comments as compact semantic HTML."""
    lines: list[str] = [
        f"<section{_attr('data-book', book_name)}"
        f"{_attr('data-sheet', sheet_name)}"
        f"{_attr('data-classification', classification)}>",
        f"  <h1>{html.escape(sheet_name, quote=False)}</h1>",
    ]

    if classification == "diagram_heavy":
        lines.append(
            '  <p class="notice" data-notice="diagram_heavy">'
            "※図形主体シートです。図形内テキストと位置情報を抽出していますが、"
            "矢印・レイアウト詳細は元シートも併せて確認してください。</p>"
        )

    if grid.compressed_rows > 0 and grid.compressed_cols > 0:
        summary = (
            f"rows={grid.compressed_rows},cols={grid.compressed_cols},"
            f"compressed_from={grid.original_rows}x{grid.original_cols}"
        )
        lines.append(f"  <table{_attr('data-grid-summary', summary)}>")

        for r_idx in range(grid.compressed_rows):
            if r_idx in grid.empty_row_indices:
                colspan_attr = (
                    _attr("colspan", str(grid.compressed_cols))
                    if grid.compressed_cols > 1
                    else ""
                )
                lines.append(f'    <tr class="separator"><td{colspan_attr}></td></tr>')
                continue

            # Determine if majority of cells starting on this row share muted background
            row_origin_cells = [
                grid.cells_by_origin[(r_idx, c_idx)]
                for c_idx in range(grid.compressed_cols)
                if (r_idx, c_idx) in grid.cells_by_origin
            ]
            row_bg_hoisted: str | None = None
            if cfg.semantic_styles.enabled and len(row_origin_cells) >= 2:
                muted_count = sum(1 for lc in row_origin_cells if lc.data.bg_label == "muted")
                if muted_count / len(row_origin_cells) >= 0.5:
                    row_bg_hoisted = "muted"

            tr_attr = _attr("data-bg", row_bg_hoisted) if row_bg_hoisted else ""
            lines.append(f"    <tr{tr_attr}>")
            for c_idx in range(grid.compressed_cols):
                pos = (r_idx, c_idx)
                if pos in grid.covered_slots:
                    continue
                lcell = grid.cells_by_origin.get(pos)
                if lcell is None:
                    lines.append("      <td></td>")
                else:
                    lines.append(
                        _render_cell_element(lcell, cfg, row_bg_hoisted=row_bg_hoisted)
                    )
            lines.append("    </tr>")

        lines.append("  </table>")

    text_shapes = [s for s in shapes if s.active_text.strip()] if cfg.extract_shapes else []
    if text_shapes:
        lines.append(f'  <aside class="shapes"{_attr("data-count", str(len(text_shapes)))}>')
        lines.append("    <h2>図形・テキストボックス注釈</h2>")
        for shape in text_shapes:
            s_attrs = [
                _attr("data-shape-id", shape.shape_id),
                _attr("data-kind", shape.kind),
                _attr("data-anchor", shape.anchor_label),
            ]
            if shape.group_path:
                s_attrs.append(_attr("data-group", " / ".join(shape.group_path)))
            lines.append(
                f'    <div class="shape"{"".join(s_attrs)}>'
                f"{_escape_multiline(shape.active_text)}</div>"
            )
        lines.append("  </aside>")

    if cfg.extract_comments and comments:
        lines.append(f'  <aside class="comments"{_attr("data-count", str(len(comments)))}>')
        lines.append("    <h2>セルコメント</h2>")
        for comment in comments:
            c_attrs = [_attr("data-cell", comment.cell_ref)]
            if comment.author:
                c_attrs.append(_attr("data-author", comment.author))
            lines.append(
                f'    <div class="comment"{"".join(c_attrs)}>'
                f"{_escape_multiline(comment.text)}</div>"
            )
        lines.append("  </aside>")

    lines.append("</section>")
    return "\n".join(lines) + "\n"
