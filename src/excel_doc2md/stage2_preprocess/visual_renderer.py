"""Future extension interface for rendering diagram-heavy sheets to images (VLM support)."""

from __future__ import annotations

from abc import ABC, abstractmethod
from pathlib import Path


class VisualRenderer(ABC):
    """Abstract hook for rendering worksheets to raster images (e.g. via LibreOffice)."""

    @abstractmethod
    def render_sheet(
        self,
        workbook_path: Path,
        sheet_name: str,
        output_image_path: Path,
    ) -> Path | None:
        """Render a worksheet to an image file, returning the path or None if skipped."""


class NoopVisualRenderer(VisualRenderer):
    """Default no-op renderer used in the initial local-only phases."""

    def render_sheet(
        self,
        workbook_path: Path,
        sheet_name: str,
        output_image_path: Path,
    ) -> Path | None:
        return None
