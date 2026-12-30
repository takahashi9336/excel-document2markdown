/**
 * Zero-dependency, XSS-safe offline Markdown renderer with GFM tables,
 * YAML frontmatter summary, <br> support, and local ./assets/... image rewriting.
 */
(function (global) {
  "use strict";

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function resolveAssetUrl(rawSrc, assetBaseUrl) {
    const trimmed = String(rawSrc || "").trim();
    if (/^https?:\/\//i.test(trimmed)) {
      return trimmed;
    }
    const cleaned = trimmed.replace(/^\.\//, "");
    if (assetBaseUrl && cleaned.startsWith("assets/")) {
      const filename = cleaned.slice("assets/".length);
      return assetBaseUrl + encodeURIComponent(filename);
    }
    return trimmed;
  }

  function renderInline(text, assetBaseUrl) {
    // Extract inline code spans first so inner syntax isn't processed
    const codeSpans = [];
    let work = String(text).replace(/`([^`]+)`/g, function (_, code) {
      const idx = codeSpans.length;
      codeSpans.push("<code>" + escapeHtml(code) + "</code>");
      return "\u0000CODE" + idx + "\u0000";
    });

    // Preserve explicit <br> tags emitted inside Markdown table cells
    work = work.replace(/<br\s*\/?>/gi, "\u0000BR\u0000");

    // Extract images ![alt](src)
    const images = [];
    work = work.replace(/!\[([^\]]*)\]\(([^)]+)\)/g, function (_, alt, src) {
      const idx = images.length;
      const url = resolveAssetUrl(src, assetBaseUrl);
      images.push(
        '<img src="' +
          escapeHtml(url) +
          '" alt="' +
          escapeHtml(alt) +
          '" loading="lazy">'
      );
      return "\u0000IMG" + idx + "\u0000";
    });

    // Extract links [label](href)
    const links = [];
    work = work.replace(/\[([^\]]+)\]\(([^)]+)\)/g, function (_, label, href) {
      const idx = links.length;
      const safeHref = /^(https?:\/\/|\.?\/|#)/i.test(href.trim()) ? href.trim() : "#";
      links.push(
        '<a href="' +
          escapeHtml(safeHref) +
          '" target="_blank" rel="noopener noreferrer">' +
          escapeHtml(label) +
          "</a>"
      );
      return "\u0000LNK" + idx + "\u0000";
    });

    work = escapeHtml(work);

    // Bold & italic
    work = work.replace(/\*\*([^*]+)\*\*/g, "<strong>$1</strong>");
    work = work.replace(/~~([^~]+)~~/g, "<del>$1</del>");
    work = work.replace(/(^|[^*])\*([^*]+)\*(?!\*)/g, "$1<em>$2</em>");

    // Restore placeholders
    work = work.replace(/\u0000BR\u0000/g, "<br>");
    work = work.replace(/\u0000IMG(\d+)\u0000/g, function (_, i) {
      return images[Number(i)] || "";
    });
    work = work.replace(/\u0000LNK(\d+)\u0000/g, function (_, i) {
      return links[Number(i)] || "";
    });
    work = work.replace(/\u0000CODE(\d+)\u0000/g, function (_, i) {
      return codeSpans[Number(i)] || "";
    });

    return work;
  }

  function splitTableRow(line) {
    let trimmed = line.trim();
    if (trimmed.startsWith("|")) trimmed = trimmed.slice(1);
    if (trimmed.endsWith("|")) trimmed = trimmed.slice(0, -1);
    const cells = [];
    let current = "";
    let escaped = false;
    for (let i = 0; i < trimmed.length; i++) {
      const ch = trimmed[i];
      if (escaped) {
        current += ch;
        escaped = false;
      } else if (ch === "\\") {
        escaped = true;
      } else if (ch === "|") {
        cells.push(current.trim());
        current = "";
      } else {
        current += ch;
      }
    }
    cells.push(current.trim());
    return cells;
  }

  function isTableSeparator(line) {
    const trimmed = line.trim();
    if (!trimmed.includes("-")) return false;
    return /^\|?(\s*:?-{3,}:?\s*\|)+\s*:?-{3,}:?\s*\|?$/.test(trimmed);
  }

  function renderMarkdown(mdText, assetBaseUrl) {
    let text = String(mdText || "").replace(/\r\n/g, "\n").replace(/\r/g, "\n");
    const out = [];

    // Leading YAML Frontmatter
    const fmMatch = text.match(/^---\n([\s\S]*?)\n---\n?/);
    if (fmMatch) {
      out.push(
        '<details class="md-frontmatter-box"><summary>YAML Frontmatter</summary><pre>' +
          escapeHtml(fmMatch[1]) +
          "</pre></details>"
      );
      text = text.slice(fmMatch[0].length);
    }

    const lines = text.split("\n");
    let i = 0;

    while (i < lines.length) {
      const line = lines[i];

      // Blank line or standalone HTML comment
      if (!line.trim() || /^\s*<!--[\s\S]*?-->\s*$/.test(line)) {
        i++;
        continue;
      }

      // Fenced code block
      const fenceMatch = line.match(/^```(\w*)/);
      if (fenceMatch) {
        const codeLines = [];
        i++;
        while (i < lines.length && !lines[i].startsWith("```")) {
          codeLines.push(lines[i]);
          i++;
        }
        if (i < lines.length) i++;
        out.push("<pre><code>" + escapeHtml(codeLines.join("\n")) + "</code></pre>");
        continue;
      }

      // Heading
      const hMatch = line.match(/^(#{1,6})\s+(.+)$/);
      if (hMatch) {
        const level = hMatch[1].length;
        out.push("<h" + level + ">" + renderInline(hMatch[2], assetBaseUrl) + "</h" + level + ">");
        i++;
        continue;
      }

      // Horizontal rule
      if (/^\s*([-*_])\1{2,}\s*$/.test(line)) {
        out.push("<hr>");
        i++;
        continue;
      }

      // GFM Table
      if (line.includes("|") && i + 1 < lines.length && isTableSeparator(lines[i + 1])) {
        const headerCells = splitTableRow(line);
        i += 2;
        const bodyRows = [];
        while (i < lines.length && lines[i].trim() && lines[i].includes("|")) {
          bodyRows.push(splitTableRow(lines[i]));
          i++;
        }
        let html = "<table><thead><tr>";
        headerCells.forEach(function (c) {
          html += "<th>" + renderInline(c, assetBaseUrl) + "</th>";
        });
        html += "</tr></thead><tbody>";
        bodyRows.forEach(function (row) {
          html += "<tr>";
          for (let col = 0; col < Math.max(headerCells.length, row.length); col++) {
            html += "<td>" + renderInline(row[col] || "", assetBaseUrl) + "</td>";
          }
          html += "</tr>";
        });
        html += "</tbody></table>";
        out.push(html);
        continue;
      }

      // Blockquote
      if (line.trim().startsWith(">")) {
        const qLines = [];
        while (i < lines.length && lines[i].trim().startsWith(">")) {
          qLines.push(lines[i].replace(/^\s*>\s?/, ""));
          i++;
        }
        out.push(
          "<blockquote>" +
            qLines.map((l) => renderInline(l, assetBaseUrl)).join("<br>") +
            "</blockquote>"
        );
        continue;
      }

      // Unordered list
      if (/^\s*[-*+]\s+/.test(line)) {
        const items = [];
        while (i < lines.length && /^\s*[-*+]\s+/.test(lines[i])) {
          items.push(lines[i].replace(/^\s*[-*+]\s+/, ""));
          i++;
        }
        out.push(
          "<ul>" +
            items.map((it) => "<li>" + renderInline(it, assetBaseUrl) + "</li>").join("") +
            "</ul>"
        );
        continue;
      }

      // Ordered list
      if (/^\s*\d+\.\s+/.test(line)) {
        const items = [];
        while (i < lines.length && /^\s*\d+\.\s+/.test(lines[i])) {
          items.push(lines[i].replace(/^\s*\d+\.\s+/, ""));
          i++;
        }
        out.push(
          "<ol>" +
            items.map((it) => "<li>" + renderInline(it, assetBaseUrl) + "</li>").join("") +
            "</ol>"
        );
        continue;
      }

      // Paragraph
      const para = [];
      while (
        i < lines.length &&
        lines[i].trim() &&
        !/^#{1,6}\s+/.test(lines[i]) &&
        !lines[i].startsWith("```") &&
        !/^\s*[-*+]\s+/.test(lines[i]) &&
        !/^\s*\d+\.\s+/.test(lines[i]) &&
        !lines[i].trim().startsWith(">")
      ) {
        if (lines[i].includes("|") && i + 1 < lines.length && isTableSeparator(lines[i + 1])) {
          break;
        }
        para.push(lines[i]);
        i++;
      }
      out.push("<p>" + para.map((p) => renderInline(p, assetBaseUrl)).join("<br>") + "</p>");
    }

    return out.join("\n");
  }

  global.ExcelDoc2MdPreview = {
    renderMarkdown: renderMarkdown,
    escapeHtml: escapeHtml,
  };
})(window);
