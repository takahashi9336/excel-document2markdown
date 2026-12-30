"""Stage 2 lightweight semantic HTML renderer with position-aware embedded image figures."""

from __future__ import annotations

import html

from excel_doc2md.config import Stage2Config
from excel_doc2md.models import ImageAsset, SheetClassification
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


def _render_inline_img_html(img: ImageAsset) -> str:
    """Render a minimal, noise-free inline <img> tag without internal Excel IDs or coordinates."""
    return f'<img{_attr("src", img.relative_path)}{_attr("alt", "図")}>'


def _render_figure_html(img: ImageAsset) -> str:
    """Render a standalone embedded image figure without internal IDs or auto-captions."""
    return f'<figure class="image">{_render_inline_img_html(img)}</figure>'


def _render_cell_element(
    lcell: LogicalCell,
    cfg: Stage2Config,
    *,
    row_bg_hoisted: str | None,
    cell_images: list[ImageAsset] | None = None,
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

    if cell_images:
        imgs_html = "<br>".join(_render_inline_img_html(img) for img in cell_images)
        content = f"{content}<br>{imgs_html}" if content else imgs_html

    return f"      <{tag}{''.join(attrs)}>{content}</{tag}>"


def _interval_overlap(a1: int, a2: int, b1: int, b2: int) -> int:
    """Return inclusive integer overlap count between [a1, a2] and [b1, b2]."""
    start = max(a1, b1)
    end = min(a2, b2)
    return max(0, end - start + 1)


def _find_next_separator_after(
    start_row: int,
    grid: CompressedGrid,
    safe_after_rows: set[int],
) -> int | None:
    """Find the nearest empty separator row at or after start_row that won't split a rowspan."""
    for r_idx in range(start_row, grid.compressed_rows - 1):
        if r_idx in grid.empty_row_indices and r_idx in safe_after_rows:
            return r_idx
    return None


def _assign_image_positions(
    images: list[ImageAsset],
    grid: CompressedGrid,
) -> tuple[
    list[ImageAsset],
    dict[tuple[int, int], list[ImageAsset]],
    dict[int, list[ImageAsset]],
    list[ImageAsset],
]:
    """Map each image in 2D to before-table, inside a table cell, after a separator, or after-table.

    Design invariants:
      - Images anchored on a populated table cell (including empty cells inside a table column)
        are embedded directly inside that <td> so tables are never split mid-row.
      - Images anchored in blank separator bands between sections/tables stay at that separator.
      - Large full-width multi-row overlays or images outside the table's column range are placed
        at the next empty separator row (end of the current table block) or after </table> so
        contiguous tables remain intact.
    """
    before_table: list[ImageAsset] = []
    cell_images: dict[tuple[int, int], list[ImageAsset]] = {}
    after_row: dict[int, list[ImageAsset]] = {}
    after_table: list[ImageAsset] = []

    if not images:
        return before_table, cell_images, after_row, after_table

    if grid.compressed_rows == 0 or not grid.row_excel_bounds:
        return before_table, cell_images, after_row, list(images)

    first_excel_row = grid.row_excel_bounds[0][0]
    last_excel_row = grid.row_excel_bounds[-1][1]

    # Map every occupied slot (including merged spans) to its LogicalCell origin (row_idx, col_idx)
    slot_to_origin: dict[tuple[int, int], tuple[int, int]] = {}
    for origin, lc in grid.cells_by_origin.items():
        for r in range(lc.row_idx, lc.row_idx + lc.rowspan):
            for c in range(lc.col_idx, lc.col_idx + lc.colspan):
                slot_to_origin[(r, c)] = origin

    # Row r_idx is safe to insert after iff no LogicalCell spans vertically across r_idx -> r_idx+1
    safe_after_rows = {
        r_idx
        for r_idx in range(grid.compressed_rows - 1)
        if not any(
            lc.row_idx <= r_idx < lc.row_idx + lc.rowspan - 1
            for lc in grid.cells_by_origin.values()
        )
    }

    for img in images:
        if img.from_row is None or img.from_row > last_excel_row:
            after_table.append(img)
            continue
        if img.from_row < first_excel_row:
            before_table.append(img)
            continue

        img_r1 = img.from_row
        img_r2 = max(img_r1, img.to_row if img.to_row is not None else img_r1)

        pop_overlaps: list[tuple[int, int]] = []
        sep_overlaps: list[tuple[int, int]] = []
        start_row_idx: int | None = None

        for r_idx, (r_min, r_max) in enumerate(grid.row_excel_bounds):
            if r_min <= img_r1 <= r_max:
                start_row_idx = r_idx
            ov = _interval_overlap(img_r1, img_r2, r_min, r_max)
            if ov > 0:
                if r_idx in grid.empty_row_indices:
                    sep_overlaps.append((r_idx, ov))
                else:
                    pop_overlaps.append((r_idx, ov))

        # Case 1: Image sits in a blank separator band (no populated-row overlap, or starts in
        # a separator band whose overlap outweighs a slight graze on a neighboring row).
        max_sep_ov = max((ov for _, ov in sep_overlaps), default=0)
        max_pop_ov = max((ov for _, ov in pop_overlaps), default=0)
        starts_in_sep = start_row_idx is not None and start_row_idx in grid.empty_row_indices
        if not pop_overlaps or (starts_in_sep and max_sep_ov > max_pop_ov):
            if sep_overlaps:
                best_sep = max(sep_overlaps, key=lambda item: (item[1], -item[0]))[0]
                if best_sep in safe_after_rows:
                    after_row.setdefault(best_sep, []).append(img)
                else:
                    next_sep = _find_next_separator_after(best_sep, grid, safe_after_rows)
                    if next_sep is not None:
                        after_row.setdefault(next_sep, []).append(img)
                    else:
                        after_table.append(img)
            else:
                # Image fell on an excluded row (e.g. whole-row strikethrough): defer to next break
                fallback_r = 0
                for r_idx, (r_min, _r_max) in enumerate(grid.row_excel_bounds):
                    if r_min <= img_r1:
                        fallback_r = r_idx
                    else:
                        break
                next_sep = _find_next_separator_after(fallback_r, grid, safe_after_rows)
                if next_sep is not None:
                    after_row.setdefault(next_sep, []).append(img)
                else:
                    after_table.append(img)
            continue

        # Case 2: Image overlaps populated table row(s) — evaluate horizontal placement
        col_overlaps: list[tuple[int, int]] = []
        if img.from_col is not None and grid.col_excel_bounds:
            img_c1 = img.from_col
            img_c2 = max(img_c1, img.to_col if img.to_col is not None else img_c1)
            for c_idx, (c_min, c_max) in enumerate(grid.col_excel_bounds):
                ov = _interval_overlap(img_c1, img_c2, c_min, c_max)
                if ov > 0:
                    col_overlaps.append((c_idx, ov))

        # Pick target populated row: prefer the row where img.from_row begins, else max overlap
        pop_row_set = {r_idx for r_idx, _ in pop_overlaps}
        if start_row_idx is not None and start_row_idx in pop_row_set:
            target_r = start_row_idx
        else:
            target_r = max(pop_overlaps, key=lambda item: (item[1], -item[0]))[0]

        if col_overlaps:
            target_c = max(col_overlaps, key=lambda item: (item[1], -item[0]))[0]

            # Check whether this is a huge full-width multi-row overlay rather than a cell image
            touched_origins = {
                slot_to_origin.get((r_i, c_i), (r_i, c_i))
                for r_i, _ in pop_overlaps
                for c_i, _ in col_overlaps
            }
            is_huge_overlay = (
                len(touched_origins) >= 2
                and len(pop_overlaps) >= 2
                and len(col_overlaps) >= 2
                and grid.compressed_cols > 0
                and (len(col_overlaps) / grid.compressed_cols) >= 0.75
            )
            if not is_huge_overlay:
                target_pos = slot_to_origin.get((target_r, target_c), (target_r, target_c))
                cell_images.setdefault(target_pos, []).append(img)
                continue

        # Horizontally outside the table or huge full-width overlay: defer to end of table block
        next_sep = _find_next_separator_after(target_r, grid, safe_after_rows)
        if next_sep is not None:
            after_row.setdefault(next_sep, []).append(img)
        else:
            after_table.append(img)

    return before_table, cell_images, after_row, after_table


def render_sheet_html(
    *,
    book_name: str,
    sheet_name: str,
    classification: SheetClassification,
    grid: CompressedGrid,
    shapes: list[ExtractedShape],
    comments: list[ExtractedComment],
    cfg: Stage2Config,
    images: list[ImageAsset] | None = None,
) -> str:
    """Render compressed table, in-cell/standalone embedded images, shapes, and comments as HTML."""
    active_images = images or []
    before_imgs, cell_imgs, inline_imgs_after_row, after_imgs = _assign_image_positions(
        active_images, grid
    )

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

    for img in before_imgs:
        lines.append(f"  {_render_figure_html(img)}")

    if grid.compressed_rows > 0 and grid.compressed_cols > 0:
        summary = (
            f"rows={grid.compressed_rows},cols={grid.compressed_cols},"
            f"compressed_from={grid.original_rows}x{grid.original_cols}"
        )
        lines.append(f"  <table{_attr('data-grid-summary', summary)}>")

        colspan_all = (
            _attr("colspan", str(grid.compressed_cols)) if grid.compressed_cols > 1 else ""
        )

        for r_idx in range(grid.compressed_rows):
            if r_idx in grid.empty_row_indices:
                lines.append(f'    <tr class="separator"><td{colspan_all}></td></tr>')
            else:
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
                    slot_imgs = cell_imgs.get(pos)
                    if lcell is None:
                        if slot_imgs:
                            imgs_html = "<br>".join(
                                _render_inline_img_html(img) for img in slot_imgs
                            )
                            lines.append(f"      <td>{imgs_html}</td>")
                        else:
                            lines.append("      <td></td>")
                    else:
                        lines.append(
                            _render_cell_element(
                                lcell,
                                cfg,
                                row_bg_hoisted=row_bg_hoisted,
                                cell_images=slot_imgs,
                            )
                        )
                lines.append("    </tr>")

            # Emit any standalone embedded images anchored on a separator boundary
            for img in inline_imgs_after_row.get(r_idx, []):
                lines.append(
                    f'    <tr class="embedded-image"><td{colspan_all}>'
                    f"{_render_figure_html(img)}</td></tr>"
                )

        lines.append("  </table>")

    for img in after_imgs:
        lines.append(f"  {_render_figure_html(img)}")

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
