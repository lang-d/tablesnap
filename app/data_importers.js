/**
 * TableSnap VS Code — Zero-Dependency Data Importers
 * Converts RFC-4180 CSV/TSV, nested JSON / JSONL / NDJSON (relational multi-sheet!),
 * and Markdown pipe tables into clean Sheet arrays for buildXlsxBytes().
 */

function detectDelimiter(sample = "") {
  const firstLine = String(sample).split(/\r?\n/, 1)[0] || "";
  const tabs = (firstLine.match(/\t/g) || []).length;
  const commas = (firstLine.match(/,/g) || []).length;
  const semis = (firstLine.match(/;/g) || []).length;
  if (tabs >= commas && tabs >= semis && tabs > 0) return "\t";
  if (semis > commas && semis > 0) return ";";
  return ",";
}

/**
 * RFC-4180 delimited text parser supporting quoted fields, escaped quotes ("") & embedded newlines.
 */
export function parseDelimitedText(text = "", forcedDelim = null) {
  const src = String(text || "").replace(/^\uFEFF/, "");
  const delim = forcedDelim || detectDelimiter(src);
  const rows = [];
  let row = [];
  let field = "";
  let inQuotes = false;

  for (let i = 0; i < src.length; i++) {
    const ch = src[i];
    if (inQuotes) {
      if (ch === '"') {
        if (src[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === delim) {
      row.push(field);
      field = "";
    } else if (ch === "\n") {
      row.push(field);
      rows.push(row);
      row = [];
      field = "";
    } else if (ch === "\r") {
      if (src[i + 1] === "\n") i++;
      row.push(field);
      rows.push(row);
      row = [];
      field = "";
    } else {
      field += ch;
    }
  }
  if (field.length > 0 || row.length > 0) {
    row.push(field);
    rows.push(row);
  }
  const nonEmpty = rows.filter((r) => r.some((c) => String(c).trim() !== ""));
  const maxCols = nonEmpty.reduce((m, r) => Math.max(m, r.length), 0);
  return nonEmpty.map((r) => {
    const copy = r.slice();
    while (copy.length < maxCols) copy.push("");
    return copy;
  });
}

function flattenObject(obj, prefix = "", parentRowId = null, childBuckets = new Map(), rootName = "Data") {
  const flat = {};
  for (const [k, v] of Object.entries(obj || {})) {
    const key = prefix ? `${prefix}.${k}` : k;
    if (v === null || v === undefined) {
      flat[key] = "";
    } else if (Array.isArray(v)) {
      const hasObjItems = v.some((item) => item && typeof item === "object" && !Array.isArray(item));
      if (hasObjItems && parentRowId !== null) {
        const sheetName = `${rootName}_${k}`.slice(0, 31);
        if (!childBuckets.has(sheetName)) childBuckets.set(sheetName, []);
        const bucket = childBuckets.get(sheetName);
        for (const item of v) {
          if (item && typeof item === "object" && !Array.isArray(item)) {
            const childFlat = flattenObject(item, "", `${parentRowId}`, childBuckets, sheetName);
            bucket.push({ _parentRow: parentRowId, ...childFlat });
          } else {
            bucket.push({ _parentRow: parentRowId, value: item == null ? "" : String(item) });
          }
        }
        flat[key] = `[${v.length} items -> ${sheetName}]`;
      } else {
        flat[key] = v.map((x) => (typeof x === "object" ? JSON.stringify(x) : String(x ?? ""))).join(", ");
      }
    } else if (typeof v === "object") {
      Object.assign(flat, flattenObject(v, key, parentRowId, childBuckets, rootName));
    } else {
      flat[key] = String(v);
    }
  }
  return flat;
}

function recordsToRows(records = []) {
  const keySet = new Set();
  for (const rec of records) {
    for (const k of Object.keys(rec)) keySet.add(k);
  }
  const headers = Array.from(keySet);
  const rows = [headers];
  for (const rec of records) {
    rows.push(headers.map((h) => (rec[h] === undefined || rec[h] === null ? "" : String(rec[h]))));
  }
  return rows;
}

/**
 * Parse JSON array, single JSON object, or JSONL/NDJSON into relational multi-sheet Excel datasets.
 */
export function parseJsonOrJsonlToSheets(raw = "", rootName = "Data") {
  const clean = String(raw || "").replace(/^\uFEFF/, "").trim();
  if (!clean) return [{ name: rootName, rows: [["No Data"]], hasHeader: true }];

  let records = null;
  try {
    const parsed = JSON.parse(clean);
    if (Array.isArray(parsed)) {
      records = parsed;
    } else if (parsed && typeof parsed === "object") {
      // Unwrap common top-level array property (e.g. { "items": [...] }) if single array key
      const keys = Object.keys(parsed);
      const arrKeys = keys.filter((k) => Array.isArray(parsed[k]));
      if (arrKeys.length === 1 && keys.length <= 3) {
        records = parsed[arrKeys[0]];
      } else {
        records = [parsed];
      }
    } else {
      records = [{ value: parsed }];
    }
  } catch {
    // Parse as JSONL / NDJSON line-by-line
    const lines = clean.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
    records = [];
    for (const ln of lines) {
      try {
        records.push(JSON.parse(ln));
      } catch (e) {
        throw new Error(`Invalid JSON/JSONL line: ${ln.slice(0, 60)} (${e.message})`);
      }
    }
  }

  const childBuckets = new Map();
  const rootFlats = records.map((rec, idx) => {
    if (rec && typeof rec === "object" && !Array.isArray(rec)) {
      const rowId = rec.id ?? rec.order_id ?? idx + 1;
      const flat = flattenObject(rec, "", rowId, childBuckets, rootName);
      return childBuckets.size > 0 || rec.id !== undefined ? flat : flat;
    }
    return { value: rec == null ? "" : String(rec) };
  });

  const sheets = [{ name: rootName.slice(0, 31), rows: recordsToRows(rootFlats), hasHeader: true }];
  for (const [childName, childRecs] of childBuckets.entries()) {
    if (childRecs.length) {
      sheets.push({ name: childName, rows: recordsToRows(childRecs), hasHeader: true });
    }
  }
  return sheets;
}

/**
 * Extract all Markdown pipe tables into separate worksheets.
 */
export function parseMarkdownTablesToSheets(md = "") {
  const lines = String(md || "").replace(/\r?\n/g, "\n").split("\n");
  const sheets = [];
  let i = 0;

  while (i < lines.length) {
    const ln = lines[i];
    if (ln.includes("|") && i + 1 < lines.length && /^\s*\|?[\s:-]+\|[\s|:-]*$/.test(lines[i + 1])) {
      const splitRow = (s) =>
        s.trim().replace(/^\|/, "").replace(/\|$/, "").split("|").map((c) => c.trim());
      const rows = [splitRow(ln)];
      i += 2;
      while (i < lines.length && lines[i].includes("|") && lines[i].trim()) {
        rows.push(splitRow(lines[i]));
        i++;
      }
      const maxCols = Math.max(...rows.map((r) => r.length));
      const padded = rows.map((r) => {
        const copy = r.slice();
        while (copy.length < maxCols) copy.push("");
        return copy;
      });
      sheets.push({ name: `Table ${sheets.length + 1}`, rows: padded, hasHeader: true });
      continue;
    }
    i++;
  }
  return sheets;
}

/**
 * Dispatch raw file text into worksheet array based on filename extension.
 */
export function fileToSheets(text = "", filename = "data.csv") {
  const lower = String(filename || "").toLowerCase();
  const base = String(filename || "Data").replace(/\.[^.]+$/, "").replace(/[\\/*?:\[\]]/g, " ").trim() || "Data";

  if (lower.endsWith(".json") || lower.endsWith(".jsonl") || lower.endsWith(".ndjson")) {
    return parseJsonOrJsonlToSheets(text, base);
  }
  if (lower.endsWith(".md") || lower.endsWith(".markdown")) {
    const mdSheets = parseMarkdownTablesToSheets(text);
    if (mdSheets.length) return mdSheets;
  }
  if (lower.endsWith(".tsv")) {
    return [{ name: base.slice(0, 31), rows: parseDelimitedText(text, "\t"), hasHeader: true }];
  }
  return [{ name: base.slice(0, 31), rows: parseDelimitedText(text, null), hasHeader: true }];
}
