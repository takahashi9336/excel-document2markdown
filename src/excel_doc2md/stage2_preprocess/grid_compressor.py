"""Stage 2 grid-paper compression and rowspan/colspan recalculation engine."""

from __future__ import annotations

from dataclasses import dataclass, field

from excel_doc2md.config import Stage2Config
from excel_doc2md.stage2_preprocess.cell_extractor import ExtractedCell


@dataclass
class LogicalCell:
    """A surviving cell positioned on the compressed logical grid with exact spans."""

    row_idx: int  # 0-based index in compressed grid
    col_idx: int  # 0-based index in compressed grid
    rowspan: int
    colspan: int
    data: ExtractedCell


@dataclass
class CompressedGrid:
    """Compressed logical table ready for deterministic HTML rendering."""

    original_rows: int = 0
    original_cols: int = 0
    compressed_rows: int = 0
    compressed_cols: int = 0
    cells_by_origin: dict[tuple[int, int], LogicalCell] = field(default_factory=dict)
    covered_slots: set[tuple[int, int]] = field(default_factory=set)
    empty_row_indices: set[int] = field(default_factory=set)
    row_excel_bounds: list[tuple[int, int]] = field(default_factory=list)
    col_excel_bounds: list[tuple[int, int]] = field(default_factory=list)


def compress_grid(
    cells: dict[tuple[int, int], ExtractedCell],
    merged_ranges: list[tuple[int, int, int, int]],
    cfg: Stage2Config,
    *,
    excluded_only_rows: set[int] | None = None,
) -> CompressedGrid:
    """Trim empty garbage margins, collapse grid-paper padding, and recalculate spans.

    Algorithm:
      1. Retain only active cells and merged ranges anchored on an active cell.
      2. Compute active bounding box [min_r..max_r] x [min_c..max_c].
      3. Populate owner matrix where each (r, c) maps to its anchor (ar, ac) or None.
      4. Drop completely empty columns; if compress_grid_padding is enabled, collapse
         adjacent columns (c, c+1) that share identical owner signatures across all rows.
      5. Drop rows that became empty solely due to strikethrough exclusion, then collapse
         consecutive genuine empty rows to at most max_consecutive_empty_rows; if
         compress_grid_padding is enabled, collapse adjacent non-empty rows (r, r+1)
         that share identical owner signatures across all remaining columns.
      6. Recalculate exact contiguous rowspan and colspan for each surviving cell.
    """
    if not cells:
        return CompressedGrid()

    # Map active anchors to their merged bounds
    span_by_anchor: dict[tuple[int, int], tuple[int, int, int, int]] = {}
    for r1, c1, r2, c2 in merged_ranges:
        if (r1, c1) in cells:
            span_by_anchor[(r1, c1)] = (r1, c1, r2, c2)

    for r, c in cells:
        if (r, c) not in span_by_anchor:
            span_by_anchor[(r, c)] = (r, c, r, c)

    min_r = min(b[0] for b in span_by_anchor.values())
    max_r = max(b[2] for b in span_by_anchor.values())
    min_c = min(b[1] for b in span_by_anchor.values())
    max_c = max(b[3] for b in span_by_anchor.values())

    orig_rows = max_r - min_r + 1
    orig_cols = max_c - min_c + 1

    # Build owner matrix: list[list[tuple[int, int] | None]]
    owner_grid: list[list[tuple[int, int] | None]] = [
        [None for _ in range(orig_cols)] for _ in range(orig_rows)
    ]
    for anchor, (r1, c1, r2, c2) in span_by_anchor.items():
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                owner_grid[r - min_r][c - min_c] = anchor

    # --- Column compression ---
    # 1. Remove completely empty columns
    non_empty_col_indices = [
        ci
        for ci in range(orig_cols)
        if any(owner_grid[ri][ci] is not None for ri in range(orig_rows))
    ]
    if not non_empty_col_indices:
        return CompressedGrid(original_rows=orig_rows, original_cols=orig_cols)

    # 2. Collapse adjacent columns with identical owner signatures across every row,
    #    tracking original Excel (min_col, max_col) per surviving column
    kept_col_indices: list[int] = []
    col_excel_bounds: list[tuple[int, int]] = []
    prev_col_sig: tuple[tuple[int, int] | None, ...] | None = None
    for ci in non_empty_col_indices:
        excel_col = min_c + ci
        col_sig = tuple(owner_grid[ri][ci] for ri in range(orig_rows))
        if cfg.compress_grid_padding and prev_col_sig is not None and col_sig == prev_col_sig:
            prev_c_min, _ = col_excel_bounds[-1]
            col_excel_bounds[-1] = (prev_c_min, excel_col)
            continue
        kept_col_indices.append(ci)
        col_excel_bounds.append((excel_col, excel_col))
        prev_col_sig = col_sig

    # Project owner matrix onto kept columns
    col_compressed: list[list[tuple[int, int] | None]] = [
        [owner_grid[ri][ci] for ci in kept_col_indices] for ri in range(orig_rows)
    ]

    # --- Row compression ---
    # Track original Excel (min_row, max_row) alongside each surviving row
    strike_rows = excluded_only_rows or set()
    row_filtered: list[tuple[list[tuple[int, int] | None], int, int]] = []
    empty_run = 0
    for ri, row_owners in enumerate(col_compressed):
        excel_row = min_r + ri
        is_empty = all(o is None for o in row_owners)
        if is_empty:
            if excel_row in strike_rows:
                continue
            empty_run += 1
            if empty_run <= cfg.max_consecutive_empty_rows:
                row_filtered.append((row_owners, excel_row, excel_row))
            elif row_filtered and all(o is None for o in row_filtered[-1][0]):
                prev_owners, prev_min, _ = row_filtered[-1]
                row_filtered[-1] = (prev_owners, prev_min, excel_row)
        else:
            empty_run = 0
            row_filtered.append((row_owners, excel_row, excel_row))

    # Strip leading/trailing empty separator rows
    while row_filtered and all(o is None for o in row_filtered[0][0]):
        row_filtered.pop(0)
    while row_filtered and all(o is None for o in row_filtered[-1][0]):
        row_filtered.pop()

    # 2. Collapse adjacent non-empty rows with identical owner signatures across all columns
    final_rows: list[tuple[list[tuple[int, int] | None], int, int]] = []
    prev_row_sig: tuple[tuple[int, int] | None, ...] | None = None
    for row_owners, r_start, r_end in row_filtered:
        is_empty = all(o is None for o in row_owners)
        row_sig = tuple(row_owners)
        if (
            cfg.compress_grid_padding
            and not is_empty
            and prev_row_sig is not None
            and row_sig == prev_row_sig
        ):
            prev_owners, prev_start, _ = final_rows[-1]
            final_rows[-1] = (prev_owners, prev_start, r_end)
            continue
        final_rows.append((row_owners, r_start, r_end))
        prev_row_sig = None if is_empty else row_sig

    final_grid = [item[0] for item in final_rows]
    row_excel_bounds = [(item[1], item[2]) for item in final_rows]
    comp_rows = len(final_grid)
    comp_cols = len(kept_col_indices)

    # --- Recalculate exact rowspan/colspan for every surviving owner ---
    bounds_by_owner: dict[tuple[int, int], list[int]] = {}
    empty_row_indices: set[int] = set()

    for r_idx, row_owners in enumerate(final_grid):
        if all(o is None for o in row_owners):
            empty_row_indices.add(r_idx)
            continue
        for c_idx, owner in enumerate(row_owners):
            if owner is None:
                continue
            if owner not in bounds_by_owner:
                bounds_by_owner[owner] = [r_idx, c_idx, r_idx, c_idx]
            else:
                b = bounds_by_owner[owner]
                b[0] = min(b[0], r_idx)
                b[1] = min(b[1], c_idx)
                b[2] = max(b[2], r_idx)
                b[3] = max(b[3], c_idx)

    cells_by_origin: dict[tuple[int, int], LogicalCell] = {}
    covered_slots: set[tuple[int, int]] = set()

    for owner, (r1, c1, r2, c2) in sorted(
        bounds_by_owner.items(), key=lambda kv: (kv[1][0], kv[1][1])
    ):
        rowspan = r2 - r1 + 1
        colspan = c2 - c1 + 1
        lcell = LogicalCell(
            row_idx=r1,
            col_idx=c1,
            rowspan=rowspan,
            colspan=colspan,
            data=cells[owner],
        )
        cells_by_origin[(r1, c1)] = lcell
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                if (r, c) != (r1, c1):
                    covered_slots.add((r, c))

    return CompressedGrid(
        original_rows=orig_rows,
        original_cols=orig_cols,
        compressed_rows=comp_rows,
        compressed_cols=comp_cols,
        cells_by_origin=cells_by_origin,
        covered_slots=covered_slots,
        empty_row_indices=empty_row_indices,
        row_excel_bounds=row_excel_bounds,
        col_excel_bounds=col_excel_bounds,
    )
