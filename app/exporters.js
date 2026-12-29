/**
 * TableSnap — CSV (UTF-8 BOM), TSV (Google Sheets / Excel paste), Markdown & JSON Exporters
 */

export function buildCsvString(rows = []) {
  const esc = (val) => {
    const s = String(val ?? "");
    if (/[",\r\n]/.test(s)) return `"${s.replace(/"/g, '""')}"`;
    return s;
  };
  return "\uFEFF" + rows.map((row) => (row || []).map(esc).join(",")).join("\r\n");
}

export function buildTsvString(rows = []) {
  const clean = (val) => String(val ?? "").replace(/[\t\r\n]+/g, " ").trim();
  return rows.map((row) => (row || []).map(clean).join("\t")).join("\n");
}

export function buildMarkdownTable(rows = []) {
  if (!rows.length) return "";
  const esc = (val) => String(val ?? "").replace(/\|/g, "\\|").replace(/[\r\n]+/g, " ").trim();
  const maxCols = rows.reduce((m, r) => Math.max(m, (r || []).length), 0);
  const pad = (r) => {
    const out = (r || []).map(esc);
    while (out.length < maxCols) out.push("");
    return `| ${out.join(" | ")} |`;
  };
  const header = pad(rows[0]);
  const sep = `| ${Array.from({ length: maxCols }, () => "---").join(" | ")} |`;
  const body = rows.slice(1).map(pad);
  return [header, sep, ...body].join("\n") + "\n";
}

export function buildJsonExport(rows = []) {
  if (!rows.length) return "[]";
  const header = (rows[0] || []).map((h, i) => String(h || "").trim() || `col_${i + 1}`);
  const objs = rows.slice(1).map((row) => {
    const item = {};
    for (let i = 0; i < header.length; i++) {
      item[header[i]] = row[i] ?? "";
    }
    return item;
  });
  return JSON.stringify(objs, null, 2);
}
