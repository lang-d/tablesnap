/**
 * TableSnap — Pure Data Cleaning, Matrix Expansion & Cell-Type Inference Utilities
 * Zero dependencies; importable in both browser popup and Node.js tests.
 */

export function normalizeText(val) {
  return String(val ?? "")
    .replace(/\u00a0/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

/**
 * Expand HTML table rows containing colspan & rowspan descriptors into a dense rectangular matrix.
 * Each input cell is either a string or `{ text, colSpan = 1, rowSpan = 1 }`.
 */
export function expandHtmlTableMatrix(rawRows = []) {
  const grid = [];
  const occupied = new Map(); // "r,c" -> value

  for (let r = 0; r < rawRows.length; r++) {
    const row = Array.isArray(rawRows[r]) ? rawRows[r] : [];
    if (!grid[r]) grid[r] = [];
    let c = 0;

    const flushOccupied = () => {
      while (occupied.has(`${r},${c}`)) {
        grid[r][c] = occupied.get(`${r},${c}`);
        occupied.delete(`${r},${c}`);
        c++;
      }
    };

    for (const rawCell of row) {
      flushOccupied();
      const cell = typeof rawCell === "object" && rawCell !== null
        ? rawCell
        : { text: String(rawCell ?? ""), colSpan: 1, rowSpan: 1 };
      const text = normalizeText(cell.text);
      const colSpan = Math.max(1, Math.min(50, Number(cell.colSpan || 1)));
      const rowSpan = Math.max(1, Math.min(100, Number(cell.rowSpan || 1)));

      for (let rs = 0; rs < rowSpan; rs++) {
        for (let cs = 0; cs < colSpan; cs++) {
          const val = (rs === 0 && cs === 0) ? text : text;
          if (rs === 0) {
            grid[r][c + cs] = val;
          } else {
            occupied.set(`${r + rs},${c + cs}`, val);
          }
        }
      }
      c += colSpan;
    }
    flushOccupied();
  }

  // Pad all rows to uniform width
  const maxCols = grid.reduce((m, row) => Math.max(m, row.length), 0);
  return grid.map((row) => {
    const out = row.slice();
    while (out.length < maxCols) out.push("");
    return out;
  });
}

/**
 * Clean a rectangular 2D string array: trim whitespace, drop empty rows, optional exact deduplication.
 */
export function cleanTableRows(rows = [], { deduplicate = false, trimEmpty = true } = {}) {
  const seen = new Set();
  const out = [];

  for (let i = 0; i < rows.length; i++) {
    const cleaned = (rows[i] || []).map(normalizeText);
    const isEmpty = cleaned.every((v) => v === "");
    if (trimEmpty && isEmpty) continue;

    if (deduplicate && out.length > 0) {
      const key = JSON.stringify(cleaned);
      if (seen.has(key)) continue;
      seen.add(key);
    } else if (out.length === 0) {
      seen.add(JSON.stringify(cleaned));
    }
    out.push(cleaned);
  }
  return out;
}

/**
 * Infer Excel cell type with strict leading-zero & long-ID protection.
 * Returns one of:
 * - { type: 'string', value: string }
 * - { type: 'number', value: number, styleIndex: 2 }   // numeric
 * - { type: 'currency', value: number, styleIndex: 3 } // currency ($ / ¥ / € / £)
 * - { type: 'percent', value: number, styleIndex: 4 }  // percent (0..1)
 * - { type: 'image_formula', url: string }
 */
export function inferCellType(
  rawVal,
  { preserveLeadingZeros = true, parseNumbers = true, imageFormulas = false } = {}
) {
  const s = normalizeText(rawVal);
  if (s === "") return { type: "string", value: "" };

  if (imageFormulas && /^https?:\/\/.+\.(png|jpe?g|webp|gif)(\?.*)?$/i.test(s)) {
    return { type: "image_formula", url: s };
  }

  // Protect leading-zero codes (e.g. SKU "004819", zip "02138") & long numeric IDs (>=12 digits, tracking/UPC/bank IDs)
  if (preserveLeadingZeros) {
    if (/^[+-]?0\d+$/.test(s)) return { type: "string", value: s };
    if (/^\d{12,}$/.test(s)) return { type: "string", value: s };
  }

  if (!parseNumbers) return { type: "string", value: s };

  // Percent: e.g. "23.5%", "-4%"
  const pctMatch = s.match(/^([+-]?\d{1,3}(?:,\d{3})*(?:\.\d+)?)\s*%$/);
  if (pctMatch) {
    const num = Number(pctMatch[1].replace(/,/g, ""));
    if (Number.isFinite(num)) {
      return { type: "percent", value: num / 100, styleIndex: 4 };
    }
  }

  // Currency: e.g. "$1,234.50", "-$49.99", "¥199.00", "€12.50", "£88"
  const curMatch = s.match(/^([+-]?)\s*([$¥€£])\s*([+-]?\d{1,3}(?:,\d{3})*(?:\.\d+)?|[+-]?\d+(?:\.\d+)?)$/);
  if (curMatch) {
    const sign = (curMatch[1] === "-" || curMatch[3].startsWith("-")) ? -1 : 1;
    const mag = Number(curMatch[3].replace(/^[+-]/, "").replace(/,/g, ""));
    if (Number.isFinite(mag)) {
      return { type: "currency", value: sign * mag, styleIndex: 3 };
    }
  }

  // Plain integer/decimal with optional thousands commas: e.g. "-1,234.56", "42"
  const numMatch = s.match(/^[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?$/);
  if (numMatch) {
    const cleaned = s.replace(/,/g, "");
    const num = Number(cleaned);
    if (Number.isFinite(num) && Math.abs(num) <= Number.MAX_SAFE_INTEGER) {
      return { type: "number", value: num, styleIndex: 2 };
    }
  }

  return { type: "string", value: s };
}

/**
 * Parse pasted TSV, CSV, or simple HTML <table> text into a 2D array of strings.
 */
export function parsePastedData(rawText = "") {
  const s = String(rawText || "").trim();
  if (!s) return [];

  // HTML table snippet fallback (works without DOM if pasted in Node tests too)
  if (/<tr[\s>]/i.test(s) && /<t[dh][\s>]/i.test(s)) {
    const rows = [];
    const trMatches = s.match(/<tr[\s\S]*?<\/tr>/gi) || [];
    for (const tr of trMatches) {
      const cells = [];
      const cellRegex = /<(th|td)([^>]*)>([\s\S]*?)<\/\1>/gi;
      let m;
      while ((m = cellRegex.exec(tr)) !== null) {
        const attrs = m[2] || "";
        const cs = attrs.match(/colspan\s*=\s*["']?(\d+)/i);
        const rs = attrs.match(/rowspan\s*=\s*["']?(\d+)/i);
        const text = m[3]
          .replace(/<br\s*\/?>/gi, " ")
          .replace(/<[^>]+>/g, " ")
          .replace(/&nbsp;/gi, " ")
          .replace(/&amp;/gi, "&")
          .replace(/&lt;/gi, "<")
          .replace(/&gt;/gi, ">")
          .replace(/&quot;/gi, '"');
        cells.push({
          text: normalizeText(text),
          colSpan: cs ? Number(cs[1]) : 1,
          rowSpan: rs ? Number(rs[1]) : 1,
        });
      }
      if (cells.length) rows.push(cells);
    }
    return expandHtmlTableMatrix(rows);
  }

  // Delimiter detection (Tab vs Comma vs Pipe)
  const lines = s.replace(/\r\n/g, "\n").split("\n").filter((l) => l.trim().length > 0);
  if (!lines.length) return [];

  const first = lines[0];
  if (first.includes("\t")) {
    return lines.map((ln) => ln.split("\t").map(normalizeText));
  }
  if (first.includes("|") && lines.length >= 2 && /^[\s|:-]+$/.test(lines[1])) {
    return lines
      .filter((_, idx) => idx !== 1)
      .map((ln) => ln.trim().replace(/^\|/, "").replace(/\|$/, "").split("|").map(normalizeText));
  }

  // RFC 4180 CSV parser
  const parseCsvLine = (line) => {
    const out = [];
    let cur = "";
    let inQuotes = false;
    for (let i = 0; i < line.length; i++) {
      const ch = line[i];
      if (inQuotes) {
        if (ch === '"') {
          if (line[i + 1] === '"') { cur += '"'; i++; }
          else inQuotes = false;
        } else {
          cur += ch;
        }
      } else {
        if (ch === '"') inQuotes = true;
        else if (ch === ",") { out.push(normalizeText(cur)); cur = ""; }
        else cur += ch;
      }
    }
    out.push(normalizeText(cur));
    return out;
  };
  return lines.map(parseCsvLine);
}
