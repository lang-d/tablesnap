/**
 * TableSnap — Pure-JS OOXML (.xlsx) Multi-Sheet Workbook Builder (Zero External Dependencies!)
 * Features:
 * - Genuine Microsoft Excel / WPS / Google Sheets / LibreOffice .xlsx archive (CRC-32 STORE ZIP)
 * - Leading-zero SKU & long numeric ID protection (stored as Shared String text t="s")
 * - Smart typing for plain numbers, currency ($/¥/€/£) & percentages
 * - Optional =IMAGE("url") formulas for e-commerce media columns
 * - Frozen bold header row + auto-fitted column widths + unique sanitized sheet names (<=31 chars)
 */

import { inferCellType } from "./data_utils.js";

const CRC_TABLE = new Uint32Array(256);
for (let i = 0; i < 256; i++) {
  let c = i;
  for (let k = 0; k < 8; k++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
  CRC_TABLE[i] = c >>> 0;
}

function crc32(bytes) {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) {
    crc = CRC_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function xmlEscape(str = "") {
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;")
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, "");
}

function buildZipBytes(entries) {
  const enc = new TextEncoder();
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const { name, content } of entries) {
    const nameBytes = enc.encode(name);
    const dataBytes = typeof content === "string" ? enc.encode(content) : content;
    const crc = crc32(dataBytes);
    const size = dataBytes.length;

    const localHeader = new Uint8Array(30 + nameBytes.length);
    const lv = new DataView(localHeader.buffer);
    lv.setUint32(0, 0x04034b50, true);
    lv.setUint16(4, 20, true);
    lv.setUint16(6, 0x0800, true);
    lv.setUint16(8, 0, true);
    lv.setUint16(10, 0, true);
    lv.setUint16(12, 0x5421, true);
    lv.setUint32(14, crc, true);
    lv.setUint32(18, size, true);
    lv.setUint32(22, size, true);
    lv.setUint16(26, nameBytes.length, true);
    lv.setUint16(28, 0, true);
    localHeader.set(nameBytes, 30);

    localParts.push(localHeader, dataBytes);

    const centralHeader = new Uint8Array(46 + nameBytes.length);
    const cv = new DataView(centralHeader.buffer);
    cv.setUint32(0, 0x02014b50, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint16(8, 0x0800, true);
    cv.setUint16(10, 0, true);
    cv.setUint16(12, 0, true);
    cv.setUint16(14, 0x5421, true);
    cv.setUint32(16, crc, true);
    cv.setUint32(20, size, true);
    cv.setUint32(24, size, true);
    cv.setUint16(28, nameBytes.length, true);
    cv.setUint16(30, 0, true);
    cv.setUint16(32, 0, true);
    cv.setUint16(34, 0, true);
    cv.setUint16(36, 0, true);
    cv.setUint32(38, 0, true);
    cv.setUint32(42, offset, true);
    centralHeader.set(nameBytes, 46);

    centralParts.push(centralHeader);
    offset += localHeader.length + dataBytes.length;
  }

  const centralSize = centralParts.reduce((s, p) => s + p.length, 0);
  const eocd = new Uint8Array(22);
  const ev = new DataView(eocd.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(4, 0, true);
  ev.setUint16(6, 0, true);
  ev.setUint16(8, entries.length, true);
  ev.setUint16(10, entries.length, true);
  ev.setUint32(12, centralSize, true);
  ev.setUint32(16, offset, true);
  ev.setUint16(20, 0, true);

  const out = new Uint8Array(offset + centralSize + eocd.length);
  let cursor = 0;
  for (const part of [...localParts, ...centralParts, eocd]) {
    out.set(part, cursor);
    cursor += part.length;
  }
  return out;
}

function colIndexToLetter(idx) {
  let s = "";
  let n = idx + 1;
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function sanitizeSheetNames(sheets) {
  const used = new Set();
  return sheets.map((sh, i) => {
    let base = String(sh.name || `Sheet ${i + 1}`)
      .replace(/[\\/*?:\[\]]/g, " ")
      .replace(/\s+/g, " ")
      .trim();
    if (!base) base = `Sheet ${i + 1}`;
    base = base.slice(0, 31);
    let name = base;
    let suffix = 2;
    while (used.has(name.toLowerCase())) {
      const tag = ` (${suffix++})`;
      name = base.slice(0, 31 - tag.length) + tag;
    }
    used.add(name.toLowerCase());
    return name;
  });
}

/**
 * Build an OOXML .xlsx binary (Uint8Array) from one or more sheets.
 * @param {Array<{name: string, rows: string[][], hasHeader?: boolean}>} sheets
 * @param {Object} options
 */
export function buildXlsxBytes(sheets = [], options = {}) {
  const preserveLeadingZeros = options.preserveLeadingZeros !== false;
  const parseNumbers = options.parseNumbers !== false;
  const freezeHeader = options.freezeHeader !== false;
  const imageFormulas = Boolean(options.imageFormulas);

  const safeSheets = sheets.length ? sheets : [{ name: "Data", rows: [["No Data"]], hasHeader: true }];
  const sheetNames = sanitizeSheetNames(safeSheets);

  // Deduplicated Shared String Table (also guarantees leading-zero & long IDs remain pure text!)
  const sstMap = new Map();
  const sstList = [];
  const internString = (str) => {
    const key = String(str ?? "");
    if (sstMap.has(key)) return sstMap.get(key);
    const id = sstList.length;
    sstMap.set(key, id);
    sstList.push(key);
    return id;
  };

  const worksheetEntries = safeSheets.map((sheet, sIdx) => {
    const rows = Array.isArray(sheet.rows) && sheet.rows.length ? sheet.rows : [[""]];
    const hasHeader = sheet.hasHeader !== false;
    const colWidths = [];
    const rowXmls = [];

    for (let r = 0; r < rows.length; r++) {
      const row = rows[r] || [];
      const isHeader = hasHeader && r === 0;
      const cellXmls = [];

      for (let c = 0; c < row.length; c++) {
        const raw = row[c] ?? "";
        const displayLen = Math.min(54, Math.max(8, String(raw).length + 4));
        colWidths[c] = Math.max(colWidths[c] || 10, displayLen);
        const ref = `${colIndexToLetter(c)}${r + 1}`;

        if (isHeader) {
          const strIdx = internString(String(raw));
          cellXmls.push(`<c r="${ref}" t="s" s="1"><v>${strIdx}</v></c>`);
          continue;
        }

        const inferred = inferCellType(raw, { preserveLeadingZeros, parseNumbers, imageFormulas });
        if (inferred.type === "image_formula") {
          const escapedUrl = xmlEscape(inferred.url.replace(/"/g, '""'));
          cellXmls.push(`<c r="${ref}" s="0"><f>IMAGE(&quot;${escapedUrl}&quot;)</f></c>`);
        } else if (inferred.type === "number" || inferred.type === "currency" || inferred.type === "percent") {
          cellXmls.push(`<c r="${ref}" t="n" s="${inferred.styleIndex}"><v>${inferred.value}</v></c>`);
        } else {
          const strIdx = internString(inferred.value);
          cellXmls.push(`<c r="${ref}" t="s" s="0"><v>${strIdx}</v></c>`);
        }
      }
      rowXmls.push(`<row r="${r + 1}">${cellXmls.join("")}</row>`);
    }

    const colsXml = colWidths.length
      ? `<cols>${colWidths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join("")}</cols>`
      : "";
    const sheetViewXml = freezeHeader && hasHeader
      ? `<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>`
      : `<sheetViews><sheetView workbookViewId="0"/></sheetViews>`;

    const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  ${sheetViewXml}
  ${colsXml}
  <sheetData>${rowXmls.join("")}</sheetData>
</worksheet>`;
    return { name: `xl/worksheets/sheet${sIdx + 1}.xml`, content: xml };
  });

  const sharedStringsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${sstList.length}" uniqueCount="${sstList.length}">
  ${sstList.map((s) => `<si><t xml:space="preserve">${xmlEscape(s)}</t></si>`).join("")}
</sst>`;

  // Styles: 0=normal text, 1=bold teal-tinted header, 2=number (#,##0.##), 3=currency ($#,##0.00), 4=percent (0.0%)
  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="3">
    <numFmt numFmtId="164" formatCode="#,##0.##"/>
    <numFmt numFmtId="165" formatCode="$#,##0.00"/>
    <numFmt numFmtId="166" formatCode="0.0%"/>
  </numFmts>
  <fonts count="2">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF0F4C5C"/><name val="Calibri"/></font>
  </fonts>
  <fills count="3">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE6F4F1"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border><left style="thin"><color rgb="FFCBD5E1"/></left><right style="thin"><color rgb="FFCBD5E1"/></right><top style="thin"><color rgb="FFCBD5E1"/></top><bottom style="medium"><color rgb="FF0F766E"/></bottom><diagonal/></border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="5">
    <xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
  </cellXfs>
</styleSheet>`;

  const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    ${sheetNames.map((n, i) => `<sheet name="${xmlEscape(n)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("")}
  </sheets>
</workbook>`;

  const wbRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${safeSheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join("")}
  <Relationship Id="rId${safeSheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId${safeSheets.length + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>`;

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  ${safeSheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("")}
</Types>`;

  return buildZipBytes([
    { name: "[Content_Types].xml", content: contentTypesXml },
    { name: "_rels/.rels", content: rootRelsXml },
    { name: "xl/workbook.xml", content: workbookXml },
    { name: "xl/_rels/workbook.xml.rels", content: wbRelsXml },
    { name: "xl/styles.xml", content: stylesXml },
    { name: "xl/sharedStrings.xml", content: sharedStringsXml },
    ...worksheetEntries,
  ]);
}
