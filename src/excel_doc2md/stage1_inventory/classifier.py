"""Deterministic sheet classification logic for Stage 1."""

from __future__ import annotations

import re

from excel_doc2md.config import Stage1Config
from excel_doc2md.models import SheetClassification, SheetMetrics, SheetVisibility


def classify_sheet(
    sheet_name: str,
    visibility: SheetVisibility,
    metrics: SheetMetrics,
    cfg: Stage1Config,
) -> tuple[SheetClassification, list[str], bool]:
    """Classify a worksheet and determine whether it should be selected for Stage 2.

    Returns:
        (classification, reasons, selected)
    """
    reasons: list[str] = []

    # 1. Hidden / veryHidden sheets
    if cfg.exclude_hidden_sheets and visibility != "visible":
        reasons.append(f"hidden_sheet:{visibility}")
        return "exclude", reasons, False

    # 2. Exclude name patterns
    for pattern in cfg.exclude_sheet_patterns:
        if re.search(pattern, sheet_name):
            reasons.append(f"matched_exclude_pattern:{pattern}")
            return "exclude", reasons, False

    # 3. Visual object total (textboxes are a subset of shapes, so do not double-count)
    total_objects = metrics.shapes + metrics.connectors + metrics.images + metrics.charts
    cls_cfg = cfg.classification

    # 4. Empty sheet check
    if metrics.non_empty_cells < cls_cfg.min_non_empty_cells_for_content and total_objects == 0:
        reasons.append("no_content_or_objects")
        return "empty", reasons, False

    # 5. Diagram-heavy check
    if total_objects >= cls_cfg.diagram_min_objects:
        if metrics.non_empty_cells == 0:
            reasons.append(f"objects_only:{total_objects}")
            return "diagram_heavy", reasons, True
        ratio = total_objects / metrics.non_empty_cells
        if ratio >= cls_cfg.diagram_object_to_cell_ratio:
            reasons.append(
                f"high_object_ratio:objects={total_objects},cells={metrics.non_empty_cells},ratio={ratio:.2f}"
            )
            return "diagram_heavy", reasons, True

    # 6. Hybrid (tables/text + visual annotations/shapes)
    if total_objects >= cls_cfg.hybrid_min_objects:
        reasons.append(f"contains_visual_objects:{total_objects}")
        return "hybrid", reasons, True

    # 7. Default: text / table sheet
    reasons.append("text_table_default")
    return "text_table", reasons, True
