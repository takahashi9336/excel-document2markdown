"""OOXML ZIP relationship traversal and DrawingML shape/object parser.

openpyxl does not natively expose DrawingML AutoShapes, Group Shapes, Connectors,
or in-shape text/strikethrough runs. This module parses xl/workbook.xml, worksheet
relationships, and xl/drawings/drawing*.xml directly from .xlsx/.xlsm ZIP archives.
"""

from __future__ import annotations

import posixpath
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Literal

from lxml import etree

_MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_MAIN_STRICT_NS = "http://purl.oclc.org/ooxml/spreadsheetml/main"
_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_REL_STRICT_NS = "http://purl.oclc.org/ooxml/officeDocument/relationships"
_XDR_NS = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
_XDR_STRICT_NS = "http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_A_STRICT_NS = "http://purl.oclc.org/ooxml/drawingml/main"

_DRAWING_REL_TYPES = frozenset(
    {
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing",
        "http://purl.oclc.org/ooxml/officeDocument/relationships/drawing",
    }
)
_STRIKE_VALUES = frozenset({"sngStrike", "dblStrike"})

ShapeKind = Literal["shape", "textbox", "connector", "picture", "chart"]


@dataclass
class DrawingCounts:
    """Aggregated DrawingML object counts for a single worksheet."""

    shapes: int = 0
    textboxes: int = 0
    group_shapes: int = 0
    connectors: int = 0
    images: int = 0
    charts: int = 0

    @property
    def total_visual_objects(self) -> int:
        """Total visual objects without double-counting textboxes (subset of shapes)."""
        return self.shapes + self.connectors + self.images + self.charts


@dataclass
class ExtractedShape:
    """Normalized DrawingML shape or embedded picture with anchor coordinates and provenance."""

    shape_id: str
    name: str
    kind: ShapeKind
    from_row: int | None = None  # 1-based Excel row
    from_col: int | None = None  # 1-based Excel col
    to_row: int | None = None
    to_col: int | None = None
    group_path: list[str] = field(default_factory=list)
    active_text: str = ""
    excluded_strikethroughs: list[str] = field(default_factory=list)
    description: str = ""
    image_media_path: str = ""
    image_bytes: bytes | None = None

    @property
    def anchor_label(self) -> str:
        """Compact coordinate string such as 'R19C17-R22C25'."""
        if self.from_row is None or self.from_col is None:
            return "unknown"
        start = f"R{self.from_row}C{self.from_col}"
        if self.to_row is not None and self.to_col is not None:
            return f"{start}-R{self.to_row}C{self.to_col}"
        return start


@dataclass
class SheetDrawingData:
    """Complete DrawingML inspection result for one worksheet."""

    counts: DrawingCounts = field(default_factory=DrawingCounts)
    shapes: list[ExtractedShape] = field(default_factory=list)


def _local(tag: object) -> str:
    if not isinstance(tag, str):
        return ""
    if "}" in tag:
        return tag.split("}", 1)[1]
    return tag


def _resolve_zip_target(base_part: str, target: str) -> str:
    """Resolve an OOXML relationship Target relative to base_part inside a ZIP archive."""
    if target.startswith("/"):
        return target.lstrip("/")
    base_dir = posixpath.dirname(base_part)
    return posixpath.normpath(posixpath.join(base_dir, target))


def _parse_rels(xml_bytes: bytes) -> dict[str, tuple[str, str]]:
    """Parse a .rels XML file into {Id: (Type, Target)}."""
    root = etree.fromstring(xml_bytes)
    result: dict[str, tuple[str, str]] = {}
    for el in root:
        if _local(el.tag) != "Relationship":
            continue
        rid = el.get("Id", "")
        rtype = el.get("Type", "")
        target = el.get("Target", "")
        if rid and target:
            result[rid] = (rtype, target)
    return result


def _get_rel_id(el: etree._Element) -> str | None:
    return el.get(f"{{{_REL_NS}}}id") or el.get(f"{{{_REL_STRICT_NS}}}id")


def _extract_anchor_coords(
    anchor_el: etree._Element,
) -> tuple[int | None, int | None, int | None, int | None]:
    """Extract 1-based (from_row, from_col, to_row, to_col) from a DrawingML anchor."""
    from_row: int | None = None
    from_col: int | None = None
    to_row: int | None = None
    to_col: int | None = None

    for child in anchor_el:
        lname = _local(child.tag)
        if lname == "from":
            for coord in child:
                cl = _local(coord.tag)
                if cl == "row" and coord.text and coord.text.isdigit():
                    from_row = int(coord.text) + 1
                elif cl == "col" and coord.text and coord.text.isdigit():
                    from_col = int(coord.text) + 1
        elif lname == "to":
            for coord in child:
                cl = _local(coord.tag)
                if cl == "row" and coord.text and coord.text.isdigit():
                    to_row = int(coord.text) + 1
                elif cl == "col" and coord.text and coord.text.isdigit():
                    to_col = int(coord.text) + 1

    return from_row, from_col, to_row, to_col


def _extract_txbody_text(
    txbody_el: etree._Element,
    *,
    exclude_strikethrough: bool = True,
) -> tuple[str, list[str]]:
    """Extract active text and struck-through fragments from a DrawingML txBody element."""
    paragraphs: list[str] = []
    excluded: list[str] = []

    for p_el in txbody_el:
        if _local(p_el.tag) != "p":
            continue
        active_parts: list[str] = []
        for child in p_el:
            lname = _local(child.tag)
            if lname == "br":
                active_parts.append("\n")
                continue
            if lname not in {"r", "fld"}:
                continue

            is_struck = False
            run_texts: list[str] = []
            for r_child in child:
                rl = _local(r_child.tag)
                if rl == "rPr":
                    strike_attr = r_child.get("strike", "")
                    if strike_attr in _STRIKE_VALUES:
                        is_struck = True
                elif rl == "t" and r_child.text:
                    run_texts.append(r_child.text)

            run_text = "".join(run_texts)
            if not run_text:
                continue

            if is_struck and exclude_strikethrough:
                excluded.append(run_text)
            else:
                active_parts.append(run_text)

        para_text = "".join(active_parts).strip()
        if para_text:
            paragraphs.append(para_text)

    return "\n".join(paragraphs), excluded


def _extract_cnvpr(parent_el: etree._Element, nv_tag_name: str) -> tuple[str, str, str, bool]:
    """Return (id, name, descr, is_textbox) from a shape's non-visual properties element."""
    shape_id = ""
    shape_name = ""
    shape_descr = ""
    is_textbox = False

    for child in parent_el:
        if _local(child.tag) != nv_tag_name:
            continue
        for sub in child:
            sl = _local(sub.tag)
            if sl == "cNvPr":
                shape_id = sub.get("id", "")
                shape_name = sub.get("name", "")
                shape_descr = sub.get("descr", "")
            elif sl == "cNvSpPr":
                tx_box = sub.get("txBox", "")
                if tx_box in {"1", "true", "True"}:
                    is_textbox = True
    return shape_id, shape_name, shape_descr, is_textbox


def _extract_pic_embed_rid(pic_el: etree._Element) -> str | None:
    """Extract r:embed (or r:link) relationship ID from a DrawingML <xdr:pic> element."""
    for el in pic_el.iter():
        if _local(el.tag) == "blip":
            rid = (
                el.get(f"{{{_REL_NS}}}embed")
                or el.get(f"{{{_REL_STRICT_NS}}}embed")
                or el.get(f"{{{_REL_NS}}}link")
                or el.get(f"{{{_REL_STRICT_NS}}}link")
            )
            if rid:
                return rid
    return None


def _walk_drawing_node(
    node: etree._Element,
    coords: tuple[int | None, int | None, int | None, int | None],
    group_path: list[str],
    data: SheetDrawingData,
    *,
    exclude_strikethrough: bool,
    image_resolver: dict[str, tuple[str, bytes | None]] | None = None,
) -> None:
    lname = _local(node.tag)
    from_row, from_col, to_row, to_col = coords

    if lname == "grpSp":
        data.counts.group_shapes += 1
        gid, gname, _, _ = _extract_cnvpr(node, "nvGrpSpPr")
        label = gname or f"group_{gid or data.counts.group_shapes}"
        next_group = [*group_path, label]
        for child in node:
            child_local = _local(child.tag)
            if child_local in {"sp", "grpSp", "cxnSp", "pic", "graphicFrame"}:
                _walk_drawing_node(
                    child,
                    coords,
                    next_group,
                    data,
                    exclude_strikethrough=exclude_strikethrough,
                    image_resolver=image_resolver,
                )
        return

    if lname == "sp":
        data.counts.shapes += 1
        sid, sname, sdescr, is_textbox = _extract_cnvpr(node, "nvSpPr")
        if is_textbox:
            data.counts.textboxes += 1
        active_text = ""
        excluded: list[str] = []
        for child in node:
            if _local(child.tag) == "txBody":
                active_text, excluded = _extract_txbody_text(
                    child, exclude_strikethrough=exclude_strikethrough
                )
                break
        data.shapes.append(
            ExtractedShape(
                shape_id=f"sp_{sid or data.counts.shapes}",
                name=sname or f"shape_{sid or data.counts.shapes}",
                kind="textbox" if is_textbox else "shape",
                from_row=from_row,
                from_col=from_col,
                to_row=to_row,
                to_col=to_col,
                group_path=list(group_path),
                active_text=active_text,
                excluded_strikethroughs=excluded,
                description=sdescr,
            )
        )
        return

    if lname == "cxnSp":
        data.counts.connectors += 1
        cid, cname, cdescr, _ = _extract_cnvpr(node, "nvCxnSpPr")
        data.shapes.append(
            ExtractedShape(
                shape_id=f"cxn_{cid or data.counts.connectors}",
                name=cname or f"connector_{cid or data.counts.connectors}",
                kind="connector",
                from_row=from_row,
                from_col=from_col,
                to_row=to_row,
                to_col=to_col,
                group_path=list(group_path),
                description=cdescr,
            )
        )
        return

    if lname == "pic":
        data.counts.images += 1
        pid, pname, pdescr, _ = _extract_cnvpr(node, "nvPicPr")
        embed_rid = _extract_pic_embed_rid(node)
        media_path = ""
        img_bytes: bytes | None = None
        if embed_rid and image_resolver and embed_rid in image_resolver:
            media_path, img_bytes = image_resolver[embed_rid]

        data.shapes.append(
            ExtractedShape(
                shape_id=f"pic_{pid or data.counts.images}",
                name=pname or f"picture_{pid or data.counts.images}",
                kind="picture",
                from_row=from_row,
                from_col=from_col,
                to_row=to_row,
                to_col=to_col,
                group_path=list(group_path),
                description=pdescr,
                image_media_path=media_path,
                image_bytes=img_bytes,
            )
        )
        return

    if lname == "graphicFrame":
        data.counts.charts += 1
        fid, fname, fdescr, _ = _extract_cnvpr(node, "nvGraphicFramePr")
        data.shapes.append(
            ExtractedShape(
                shape_id=f"chart_{fid or data.counts.charts}",
                name=fname or f"chart_{fid or data.counts.charts}",
                kind="chart",
                from_row=from_row,
                from_col=from_col,
                to_row=to_row,
                to_col=to_col,
                group_path=list(group_path),
                description=fdescr,
            )
        )


def parse_drawing_xml(
    drawing_xml: bytes,
    *,
    exclude_strikethrough: bool = True,
    image_resolver: dict[str, tuple[str, bytes | None]] | None = None,
) -> SheetDrawingData:
    """Parse a DrawingML XML part into object counts and extracted shapes/pictures."""
    data = SheetDrawingData()
    root = etree.fromstring(drawing_xml)

    for anchor in root:
        if _local(anchor.tag) not in {"twoCellAnchor", "oneCellAnchor", "absoluteAnchor"}:
            continue
        coords = _extract_anchor_coords(anchor)
        for child in anchor:
            if _local(child.tag) in {"sp", "grpSp", "cxnSp", "pic", "graphicFrame"}:
                _walk_drawing_node(
                    child,
                    coords,
                    [],
                    data,
                    exclude_strikethrough=exclude_strikethrough,
                    image_resolver=image_resolver,
                )

    # Sort deterministically top-to-bottom, left-to-right, then shape_id
    data.shapes.sort(
        key=lambda s: (
            s.from_row if s.from_row is not None else 10**9,
            s.from_col if s.from_col is not None else 10**9,
            s.shape_id,
        )
    )
    return data


def _build_drawing_image_resolver(
    zf: zipfile.ZipFile,
    available: set[str],
    drawing_part: str,
    *,
    extract_image_bytes: bool,
) -> dict[str, tuple[str, bytes | None]]:
    """Build {rId: (media_zip_path, image_bytes | None)} from xl/drawings/_rels/drawing*.rels."""
    d_dir, d_file = posixpath.split(drawing_part)
    d_rels_part = posixpath.join(d_dir, "_rels", f"{d_file}.rels")
    if d_rels_part not in available:
        return {}

    resolver: dict[str, tuple[str, bytes | None]] = {}
    drawing_rels = _parse_rels(zf.read(d_rels_part))
    for rid, (_, target) in drawing_rels.items():
        if target.startswith(("http://", "https://")):
            continue
        media_part = _resolve_zip_target(drawing_part, target)
        if media_part in available:
            raw_bytes = zf.read(media_part) if extract_image_bytes else None
            resolver[rid] = (media_part, raw_bytes)
    return resolver


def extract_workbook_drawings(
    workbook_path: Path,
    *,
    exclude_strikethrough: bool = True,
    extract_image_bytes: bool = False,
) -> dict[str, SheetDrawingData]:
    """Return {sheet_name: SheetDrawingData} for all sheets in an .xlsx/.xlsm archive."""
    results: dict[str, SheetDrawingData] = {}
    with zipfile.ZipFile(workbook_path, "r") as zf:
        available = set(zf.namelist())
        if "xl/workbook.xml" not in available or "xl/_rels/workbook.xml.rels" not in available:
            return results

        wb_rels = _parse_rels(zf.read("xl/_rels/workbook.xml.rels"))
        wb_root = etree.fromstring(zf.read("xl/workbook.xml"))

        # Locate <sheets>/<sheet name="..." r:id="..."/>
        sheet_elements: list[etree._Element] = []
        for el in wb_root.iter():
            if _local(el.tag) == "sheet":
                sheet_elements.append(el)

        for sheet_el in sheet_elements:
            sheet_name = sheet_el.get("name")
            rid = _get_rel_id(sheet_el)
            if not sheet_name or not rid or rid not in wb_rels:
                continue

            _, sheet_target = wb_rels[rid]
            sheet_part = _resolve_zip_target("xl/workbook.xml", sheet_target)
            sheet_dir, sheet_file = posixpath.split(sheet_part)
            sheet_rels_part = posixpath.join(sheet_dir, "_rels", f"{sheet_file}.rels")

            combined = SheetDrawingData()
            if sheet_rels_part in available:
                sheet_rels = _parse_rels(zf.read(sheet_rels_part))
                for _, (rel_type, target) in sorted(sheet_rels.items()):
                    if rel_type not in _DRAWING_REL_TYPES:
                        continue
                    drawing_part = _resolve_zip_target(sheet_part, target)
                    if drawing_part not in available:
                        continue
                    img_resolver = _build_drawing_image_resolver(
                        zf,
                        available,
                        drawing_part,
                        extract_image_bytes=extract_image_bytes,
                    )
                    parsed = parse_drawing_xml(
                        zf.read(drawing_part),
                        exclude_strikethrough=exclude_strikethrough,
                        image_resolver=img_resolver,
                    )
                    combined.counts.shapes += parsed.counts.shapes
                    combined.counts.textboxes += parsed.counts.textboxes
                    combined.counts.group_shapes += parsed.counts.group_shapes
                    combined.counts.connectors += parsed.counts.connectors
                    combined.counts.images += parsed.counts.images
                    combined.counts.charts += parsed.counts.charts
                    combined.shapes.extend(parsed.shapes)

            combined.shapes.sort(
                key=lambda s: (
                    s.from_row if s.from_row is not None else 10**9,
                    s.from_col if s.from_col is not None else 10**9,
                    s.shape_id,
                )
            )
            results[sheet_name] = combined

    return results
