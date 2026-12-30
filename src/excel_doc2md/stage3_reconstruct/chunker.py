"""Stage 3 HTML chunker for oversized worksheets while preserving table & rowspan integrity."""

from __future__ import annotations

from dataclasses import dataclass

from lxml import html as lxml_html


@dataclass(frozen=True)
class HtmlChunk:
    """One self-contained HTML chunk to send to an LLM."""

    index: int  # 1-based
    total: int
    html: str

    @property
    def chunk_info(self) -> str:
        if self.total == 1:
            return "1/1 (全体)"
        return f"{self.index}/{self.total} (分割チャンク)"


def _serialize_node(node: lxml_html.HtmlElement) -> str:
    return lxml_html.tostring(node, encoding="unicode", method="html").strip()


def _max_rowspan_in_row(tr: lxml_html.HtmlElement) -> int:
    max_span = 1
    for cell in tr:
        if cell.tag in ("td", "th"):
            raw = cell.get("rowspan")
            if raw and raw.isdigit():
                max_span = max(max_span, int(raw))
    return max_span


def _group_rows_by_rowspan_blocks(
    rows: list[lxml_html.HtmlElement],
) -> list[list[lxml_html.HtmlElement]]:
    """Group consecutive <tr> rows into indivisible blocks so no split breaks a rowspan."""
    blocks: list[list[lxml_html.HtmlElement]] = []
    current_block: list[lxml_html.HtmlElement] = []
    remaining_span = 0

    for tr in rows:
        current_block.append(tr)
        row_span = _max_rowspan_in_row(tr)
        remaining_span = max(remaining_span - 1, row_span - 1)
        if remaining_span <= 0:
            blocks.append(current_block)
            current_block = []
            remaining_span = 0

    if current_block:
        blocks.append(current_block)
    return blocks


def chunk_sheet_html(html_str: str, char_limit: int) -> list[HtmlChunk]:
    """Split a Stage 2 sheet HTML document into chunks <= char_limit when possible.

    - Returns a single chunk unchanged if len(html_str) <= char_limit.
    - When splitting is needed, groups table rows so rowspan blocks are never torn apart,
      re-wraps each chunk in the original <section>/<table> tags, and appends <aside>
      blocks cleanly.
    """
    if len(html_str) <= char_limit:
        return [HtmlChunk(index=1, total=1, html=html_str)]

    root = lxml_html.fromstring(html_str)
    if root.tag != "section":
        # Fallback: simple line-based chunking for unexpected HTML structure
        raw_chunks = _fallback_line_chunks(html_str, char_limit)
        total = len(raw_chunks)
        return [HtmlChunk(index=i, total=total, html=c) for i, c in enumerate(raw_chunks, start=1)]

    # Build section opening/closing tags and shared preamble (<h1>, notice)
    sec_attrs = "".join(f' {k}="{v}"' for k, v in root.attrib.items())
    sec_open = f"<section{sec_attrs}>"
    sec_close = "</section>"

    preamble_parts: list[str] = []
    leading_figures: list[lxml_html.HtmlElement] = []
    trailing_figures: list[lxml_html.HtmlElement] = []
    tables: list[lxml_html.HtmlElement] = []
    asides: list[lxml_html.HtmlElement] = []

    for child in root:
        if child.tag in ("h1", "p"):
            preamble_parts.append("  " + _serialize_node(child))
        elif child.tag == "table":
            tables.append(child)
        elif child.tag == "figure":
            if not tables:
                leading_figures.append(child)
            else:
                trailing_figures.append(child)
        elif child.tag == "aside":
            asides.append(child)

    preamble = "\n".join(preamble_parts)
    wrapper_overhead = len(sec_open) + len(sec_close) + len(preamble) + 64
    effective_budget = max(400, char_limit - wrapper_overhead)

    # Collect row blocks from table(s)
    chunk_bodies: list[str] = []

    if leading_figures:
        chunk_bodies.append("\n".join("  " + _serialize_node(f) for f in leading_figures))

    for table in tables:
        tbl_attrs = "".join(f' {k}="{v}"' for k, v in table.attrib.items())
        tbl_open = f"  <table{tbl_attrs}>"
        tbl_close = "  </table>"

        rows = [el for el in table.iter("tr")]
        row_blocks = _group_rows_by_rowspan_blocks(rows)

        # Render each atomic row block
        rendered_blocks = [
            "\n".join("    " + _serialize_node(tr) for tr in blk) for blk in row_blocks
        ]

        current_parts: list[str] = []
        current_len = len(tbl_open) + len(tbl_close)

        for block_html in rendered_blocks:
            block_len = len(block_html) + 1
            if current_parts and current_len + block_len > effective_budget:
                chunk_bodies.append(
                    "\n".join([tbl_open, *current_parts, tbl_close])
                )
                current_parts = [block_html]
                current_len = len(tbl_open) + len(tbl_close) + block_len
            else:
                current_parts.append(block_html)
                current_len += block_len

        if current_parts:
            chunk_bodies.append("\n".join([tbl_open, *current_parts, tbl_close]))

    # Attach trailing <figure> and <aside> blocks cleanly without dropping any
    trailing_nodes = [*trailing_figures, *asides]
    if trailing_nodes:
        rendered_trailing = ["  " + _serialize_node(n) for n in trailing_nodes]
        trailing_joined = "\n".join(rendered_trailing)
        if chunk_bodies and len(chunk_bodies[-1]) + len(trailing_joined) + 1 <= effective_budget:
            chunk_bodies[-1] = chunk_bodies[-1] + "\n" + trailing_joined
        else:
            chunk_bodies.append(trailing_joined)

    if not chunk_bodies:
        return [HtmlChunk(index=1, total=1, html=html_str)]

    total = len(chunk_bodies)
    chunks: list[HtmlChunk] = []
    for idx, body in enumerate(chunk_bodies, start=1):
        parts = [sec_open]
        if preamble:
            parts.append(preamble)
        parts.append(body)
        parts.append(sec_close)
        chunks.append(HtmlChunk(index=idx, total=total, html="\n".join(parts) + "\n"))
    return chunks


def _fallback_line_chunks(text: str, char_limit: int) -> list[str]:
    chunks: list[str] = []
    buf: list[str] = []
    size = 0
    for line in text.splitlines(keepends=True):
        if buf and size + len(line) > char_limit:
            chunks.append("".join(buf))
            buf = [line]
            size = len(line)
        else:
            buf.append(line)
            size += len(line)
    if buf:
        chunks.append("".join(buf))
    return chunks or [text]
