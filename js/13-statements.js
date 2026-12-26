// ═══ دفتر المقهى ═══ 13-statements.js — كشوفات حساب العمال والشركاء (Excel .xlsx + PDF)
// يدعم كشفاً مستقلاً لكل عامل ولكل شريك، وتقسيم كل موضوع في صفحة مستقلة في Excel،
// وفصل كل شخص في صفحة وتقرير مستقل في PDF.

// ─── 1. مولّد ملفات Excel حقيقية (.xlsx) بدون مكتبات خارجية ───
const XLSX_CRC32_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let i = 0; i < 256; i += 1) {
    let c = i;
    for (let k = 0; k < 8; k += 1) {
      c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
    }
    table[i] = c >>> 0;
  }
  return table;
})();

function xlsxCrc32(bytes) {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i += 1) {
    crc = XLSX_CRC32_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function xlsxEncodeUtf8(str) {
  return new TextEncoder().encode(String(str ?? ""));
}

function xlsxBuildZip(entries) {
  const now = new Date();
  const dosTime = ((now.getHours() & 0x1f) << 11) | ((now.getMinutes() & 0x3f) << 5) | ((now.getSeconds() >> 1) & 0x1f);
  const dosDate = (((Math.max(now.getFullYear(), 1980) - 1980) & 0x7f) << 9) | (((now.getMonth() + 1) & 0x0f) << 5) | (now.getDate() & 0x1f);

  const localParts = [];
  const centralParts = [];
  let offset = 0;

  entries.forEach((entry) => {
    const nameBytes = xlsxEncodeUtf8(entry.name);
    const dataBytes = entry.data instanceof Uint8Array ? entry.data : xlsxEncodeUtf8(entry.data);
    const crc = xlsxCrc32(dataBytes);
    const size = dataBytes.length;

    const localHeader = new Uint8Array(30 + nameBytes.length);
    const lv = new DataView(localHeader.buffer);
    lv.setUint32(0, 0x04034b50, true);
    lv.setUint16(4, 20, true);
    lv.setUint16(6, 0x0800, true);
    lv.setUint16(8, 0, true);
    lv.setUint16(10, dosTime, true);
    lv.setUint16(12, dosDate, true);
    lv.setUint32(14, crc, true);
    lv.setUint32(18, size, true);
    lv.setUint32(22, size, true);
    lv.setUint16(26, nameBytes.length, true);
    lv.setUint16(28, 0, true);
    localHeader.set(nameBytes, 30);

    const centralHeader = new Uint8Array(46 + nameBytes.length);
    const cv = new DataView(centralHeader.buffer);
    cv.setUint32(0, 0x02014b50, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint16(8, 0x0800, true);
    cv.setUint16(10, 0, true);
    cv.setUint16(12, dosTime, true);
    cv.setUint16(14, dosDate, true);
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

    localParts.push(localHeader, dataBytes);
    centralParts.push(centralHeader);
    offset += localHeader.length + dataBytes.length;
  });

  const centralSize = centralParts.reduce((sum, part) => sum + part.length, 0);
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

  const totalBytes = offset + centralSize + eocd.length;
  const output = new Uint8Array(totalBytes);
  let cursor = 0;
  localParts.forEach((part) => { output.set(part, cursor); cursor += part.length; });
  centralParts.forEach((part) => { output.set(part, cursor); cursor += part.length; });
  output.set(eocd, cursor);
  return output;
}

function xlsxEscapeXml(value) {
  return String(value ?? "")
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function xlsxColLetter(index) {
  let n = index + 1;
  let result = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

function xlsxSafeSheetName(name, usedNames) {
  let cleaned = String(name || "ورقة")
    .replace(/[\\/*?:[\]]/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, 31);
  if (!cleaned) cleaned = "ورقة";
  let candidate = cleaned;
  let suffix = 2;
  while (usedNames.has(candidate.toLowerCase())) {
    const tag = ` (${suffix})`;
    candidate = `${cleaned.slice(0, 31 - tag.length)}${tag}`;
    suffix += 1;
  }
  usedNames.add(candidate.toLowerCase());
  return candidate;
}

const XLSX_STYLE = {
  DEFAULT: 0,
  TITLE: 1,
  SUBTITLE: 2,
  SECTION: 3,
  HEADER: 4,
  TEXT: 5,
  TEXT_ALT: 6,
  MONEY: 7,
  MONEY_ALT: 8,
  POS_MONEY: 9,
  NEG_MONEY: 10,
  POS_TEXT: 11,
  NEG_TEXT: 12,
  NEUTRAL_TEXT: 13,
  TOTAL_LABEL: 14,
  TOTAL_MONEY: 15,
  KPI_LABEL: 16,
  KPI_MONEY: 17,
  KPI_TEXT: 18,
  INT: 19,
  INT_ALT: 20,
  PERCENT: 21,
  PERCENT_ALT: 22,
  NOTE: 23,
  CENTER: 24,
  CENTER_ALT: 25
};

function xlsxStylesXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="3">
    <numFmt numFmtId="164" formatCode="#,##0.00"/>
    <numFmt numFmtId="165" formatCode="#,##0"/>
    <numFmt numFmtId="166" formatCode="0.0&quot;%&quot;"/>
  </numFmts>
  <fonts count="9">
    <font><sz val="11"/><color rgb="FF1E293B"/><name val="Tahoma"/></font>
    <font><b/><sz val="15"/><color rgb="FFFFFFFF"/><name val="Tahoma"/></font>
    <font><sz val="10"/><color rgb="FF0F5156"/><name val="Tahoma"/></font>
    <font><b/><sz val="11"/><color rgb="FF0F5156"/><name val="Tahoma"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Tahoma"/></font>
    <font><b/><sz val="11"/><color rgb="FF166534"/><name val="Tahoma"/></font>
    <font><b/><sz val="11"/><color rgb="FF991B1B"/><name val="Tahoma"/></font>
    <font><b/><sz val="11"/><color rgb="FF0F172A"/><name val="Tahoma"/></font>
    <font><i/><sz val="10"/><color rgb="FF475569"/><name val="Tahoma"/></font>
  </fonts>
  <fills count="10">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF0F6B6E"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE6F4F3"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFD5ECEA"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF8FAFC"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFECFDF5"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEF2F2"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF1F5F9"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="6">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFCBD5E1"/></left>
      <right style="thin"><color rgb="FFCBD5E1"/></right>
      <top style="thin"><color rgb="FFCBD5E1"/></top>
      <bottom style="thin"><color rgb="FFCBD5E1"/></bottom>
    </border>
    <border>
      <left style="thin"><color rgb="FF0A4D50"/></left>
      <right style="thin"><color rgb="FF0A4D50"/></right>
      <top style="thin"><color rgb="FF0A4D50"/></top>
      <bottom style="medium"><color rgb="FF0A4D50"/></bottom>
    </border>
    <border>
      <left style="thin"><color rgb="FF94A3B8"/></left>
      <right style="thin"><color rgb="FF94A3B8"/></right>
      <top style="medium"><color rgb="FF0F6B6E"/></top>
      <bottom style="medium"><color rgb="FF0F6B6E"/></bottom>
    </border>
    <border>
      <left style="thin"><color rgb="FFBBF7D0"/></left>
      <right style="thin"><color rgb="FFBBF7D0"/></right>
      <top style="thin"><color rgb="FFBBF7D0"/></top>
      <bottom style="thin"><color rgb="FFBBF7D0"/></bottom>
    </border>
    <border>
      <left style="thin"><color rgb="FFFECACA"/></left>
      <right style="thin"><color rgb="FFFECACA"/></right>
      <top style="thin"><color rgb="FFFECACA"/></top>
      <bottom style="thin"><color rgb="FFFECACA"/></bottom>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="26">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="3" fillId="4" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="4" fillId="2" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="0" fillId="9" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="164" fontId="0" fillId="9" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="5" fillId="6" borderId="4" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="6" fillId="7" borderId="5" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="5" fillId="6" borderId="4" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="6" fillId="7" borderId="5" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="7" fillId="8" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="7" fillId="3" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="164" fontId="7" fillId="3" borderId="3" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="3" fillId="8" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="164" fontId="3" fillId="9" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="3" fillId="9" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="165" fontId="0" fillId="9" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="165" fontId="0" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="166" fontId="0" fillId="9" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="166" fontId="0" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="8" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="0" fillId="9" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1" readingOrder="2"/></xf>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`;
}

function xlsxBuildSheetXml(sheet) {
  const rows = sheet.rows || [];
  const colWidths = (sheet.colWidths || []).slice();

  rows.forEach((row) => {
    if (row.mergeFull || row.skipWidth) return;
    (row.cells || []).forEach((cell, idx) => {
      if (cell == null) return;
      const raw = typeof cell === "object" ? cell.v : cell;
      if (raw == null || raw === "") return;
      const text = typeof raw === "number" ? raw.toFixed(2) : String(raw);
      const longestLine = text.split("\n").reduce((max, line) => Math.max(max, line.length), 0);
      const estimated = Math.min(Math.max(Math.ceil(longestLine * 1.25) + 4, 12), 44);
      colWidths[idx] = Math.max(colWidths[idx] || 12, estimated);
    });
  });

  const colCount = Math.max(
    colWidths.length,
    rows.reduce((max, row) => Math.max(max, (row.cells || []).length), 1)
  );
  for (let i = 0; i < colCount; i += 1) {
    if (!colWidths[i]) colWidths[i] = 14;
  }

  const colsXml = `<cols>${colWidths.map((w, idx) => `<col min="${idx + 1}" max="${idx + 1}" width="${w}" customWidth="1"/>`).join("")}</cols>`;

  const merges = [];
  const rowsXml = rows.map((row, rowIndex) => {
    const r = rowIndex + 1;
    const heightAttr = row.height ? ` ht="${row.height}" customHeight="1"` : "";
    const cells = row.cells || [];

    if (row.mergeFull && colCount > 1) {
      merges.push(`A${r}:${xlsxColLetter(colCount - 1)}${r}`);
    } else if (Array.isArray(row.merges)) {
      row.merges.forEach(([startCol, endCol]) => {
        if (endCol > startCol) merges.push(`${xlsxColLetter(startCol)}${r}:${xlsxColLetter(endCol)}${r}`);
      });
    }

    const totalCellsToWrite = row.mergeFull ? colCount : cells.length;
    const cellsXml = [];
    for (let c = 0; c < totalCellsToWrite; c += 1) {
      const ref = `${xlsxColLetter(c)}${r}`;
      const cell = c < cells.length ? cells[c] : (row.mergeFull ? { v: "", s: typeof cells[0] === "object" ? cells[0]?.s : row.style } : null);
      if (cell == null) continue;
      const isObj = typeof cell === "object";
      const val = isObj ? cell.v : cell;
      const style = isObj && cell.s != null ? cell.s : (row.style != null ? row.style : XLSX_STYLE.TEXT);
      const isNum = typeof val === "number" && Number.isFinite(val);

      if (isNum) {
        const rounded = Math.round(val * 100) / 100;
        cellsXml.push(`<c r="${ref}" s="${style}" t="n"><v>${rounded}</v></c>`);
      } else {
        const str = val == null ? "" : String(val);
        if (str === "") {
          cellsXml.push(`<c r="${ref}" s="${style}"/>`);
        } else {
          cellsXml.push(`<c r="${ref}" s="${style}" t="inlineStr"><is><t xml:space="preserve">${xlsxEscapeXml(str)}</t></is></c>`);
        }
      }
    }
    return `<row r="${r}"${heightAttr}>${cellsXml.join("")}</row>`;
  }).join("");

  const mergeXml = merges.length
    ? `<mergeCells count="${merges.length}">${merges.map((ref) => `<mergeCell ref="${ref}"/>`).join("")}</mergeCells>`
    : "";

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
  <sheetViews><sheetView workbookViewId="0" rightToLeft="1"/></sheetViews>
  <sheetFormatPr defaultRowHeight="21"/>
  ${colsXml}
  <sheetData>${rowsXml}</sheetData>
  ${mergeXml}
  <pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.2" footer="0.2"/>
  <pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>
</worksheet>`;
}

function buildXlsxBytes(sheets) {
  const usedNames = new Set();
  const normalizedSheets = sheets.map((sheet, idx) => ({
    ...sheet,
    sheetName: xlsxSafeSheetName(sheet.name || `ورقة ${idx + 1}`, usedNames)
  }));

  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  ${normalizedSheets.map((_, idx) => `<Override PartName="/xl/worksheets/sheet${idx + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("")}
</Types>`;

  const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;

  const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <bookViews><workbookView xWindow="0" yWindow="0" windowWidth="22000" windowHeight="12000"/></bookViews>
  <sheets>
    ${normalizedSheets.map((s, idx) => `<sheet name="${xlsxEscapeXml(s.sheetName)}" sheetId="${idx + 1}" r:id="rId${idx + 1}"/>`).join("")}
  </sheets>
</workbook>`;

  const workbookRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${normalizedSheets.map((_, idx) => `<Relationship Id="rId${idx + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${idx + 1}.xml"/>`).join("")}
  <Relationship Id="rId${normalizedSheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;

  const zipEntries = [
    { name: "[Content_Types].xml", data: contentTypes },
    { name: "_rels/.rels", data: rootRels },
    { name: "xl/workbook.xml", data: workbookXml },
    { name: "xl/_rels/workbook.xml.rels", data: workbookRels },
    { name: "xl/styles.xml", data: xlsxStylesXml() }
  ];

  normalizedSheets.forEach((sheet, idx) => {
    zipEntries.push({
      name: `xl/worksheets/sheet${idx + 1}.xml`,
      data: xlsxBuildSheetXml(sheet)
    });
  });

  return xlsxBuildZip(zipEntries);
}

function downloadBinaryBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  a.style.display = "none";
  document.body.appendChild(a);
  a.click();
  setTimeout(() => {
    URL.revokeObjectURL(url);
    a.remove();
  }, 1500);
}

// ─── 2. دوال تجهيز بيانات كشف حساب العمال والشركاء (مع تفصيل كل موضوع وكل شخص) ───

function statementCleanNumber(value) {
  const num = Number(value || 0);
  return Number.isFinite(num) ? Math.round(num * 100) / 100 : 0;
}

function statementIsoDay(value) {
  if (!value) return "";
  const str = String(value).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(str)) return str.slice(0, 10);
  const d = new Date(str);
  if (Number.isNaN(d.getTime())) return "";
  return new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10);
}

function statementDateText(value) {
  if (!value) return "-";
  const str = String(value);
  if (/^\d{4}-\d{2}-\d{2}$/.test(str)) return str;
  return formatDate(str);
}

function statementWorkerEarliestDate(worker) {
  const candidates = [];
  const pushDate = (val) => {
    const day = statementIsoDay(val);
    if (day) candidates.push(day);
  };
  pushDate(worker?.periodFrom);
  pushDate(worker?.createdAt);
  workerTransactionsFor(worker).forEach((entry) => pushDate(entry.createdAt));
  workerEntriesFor(worker).forEach((entry) => pushDate(entry.createdAt));
  workerLeavesFor(worker).forEach((entry) => pushDate(entry.from));
  if (!candidates.length) return workerRangeFor(worker).minDate;
  candidates.sort();
  return candidates[0];
}

function statementNormalizeCustomRange(dateFrom, dateTo) {
  const a = String(dateFrom || "").slice(0, 10);
  const b = String(dateTo || "").slice(0, 10);
  if (a && b && a > b) return { minDate: b, maxDate: a };
  return { minDate: a, maxDate: b };
}

function statementWorkerRangeForMode(worker, periodMode, dateFrom, dateTo) {
  const today = todayDateInputValue();
  const activeRange = workerRangeFor(worker);
  if (periodMode === "month") {
    const start = monthStartInputValue();
    const end = worker.periodTo && worker.periodTo < today ? worker.periodTo : today;
    return { minDate: start, maxDate: end < start ? start : end };
  }
  if (periodMode === "all") {
    const start = statementWorkerEarliestDate(worker);
    const end = worker.periodTo && worker.periodTo < today ? worker.periodTo : today;
    return { minDate: start, maxDate: end < start ? start : end };
  }
  if (periodMode === "custom") {
    const custom = statementNormalizeCustomRange(dateFrom, dateTo);
    const start = custom.minDate || statementWorkerEarliestDate(worker);
    const end = custom.maxDate || today;
    return { minDate: start, maxDate: end < start ? start : end };
  }
  return activeRange;
}

function statementPartnerRangeForMode(periodMode, dateFrom, dateTo) {
  const today = todayDateInputValue();
  if (periodMode === "month") {
    return { minDate: monthStartInputValue(), maxDate: today };
  }
  if (periodMode === "current") {
    if (state.reportingStart?.localTime && typeof reportingPeriodRange === "function") {
      return reportingPeriodRange("current");
    }
    return currentPeriodRange();
  }
  if (periodMode === "custom") {
    return statementNormalizeCustomRange(dateFrom, dateTo);
  }
  return { minDate: "", maxDate: "" };
}

function statementPeriodDescription(kind, periodMode, dateFrom, dateTo) {
  if (periodMode === "month") return `هذا الشهر (${monthStartInputValue()} إلى ${todayDateInputValue()})`;
  if (periodMode === "all") return "كل السجل";
  if (periodMode === "custom") {
    const custom = statementNormalizeCustomRange(dateFrom, dateTo);
    return `فترة مخصصة (${custom.minDate || "البداية"} إلى ${custom.maxDate || todayDateInputValue()})`;
  }
  if (kind === "workers") return "فترة الحساب الحالية لكل عامل";
  const r = statementPartnerRangeForMode("current");
  return `الفترة الحالية (${r.minDate ? r.minDate.slice(0, 10) : "البداية"} إلى ${r.maxDate ? r.maxDate.slice(0, 10) : todayDateInputValue()})`;
}

function buildWorkersStatementData(options = {}) {
  const scope = options.scope || "non_partners";
  const periodMode = options.periodMode || "current";
  const partnerWorkerIds = new Set((state.partners || []).map((p) => p.workerId).filter(Boolean));
  const allWorkers = (state.workers || []).slice();

  let workers = [];
  let scopeLabel = "العمال غير الشركاء";
  if (scope === "single") {
    const target = getWorker(options.workerId);
    workers = target ? [target] : [];
    scopeLabel = target ? `العامل: ${target.name}` : "عامل محدد";
  } else if (scope === "all") {
    workers = allWorkers;
    scopeLabel = "جميع العمال (بما فيهم الشركاء المربوطون)";
  } else {
    workers = allWorkers.filter((w) => !partnerWorkerIds.has(w.id));
    scopeLabel = "العمال غير الشركاء فقط";
  }

  const rows = [];
  const ledger = [];

  workers.forEach((worker) => {
    const range = statementWorkerRangeForMode(worker, periodMode, options.dateFrom, options.dateTo);
    const account = workerAccountForRange(worker, range);
    const allWorkerTx = workerTransactionsFor(worker)
      .filter((entry) => dateMatchesRange(entry, range))
      .slice()
      .sort((a, b) => new Date(a.createdAt || 0) - new Date(b.createdAt || 0));
    const cafeFundingPeriod = workerCafeFundingTotals(worker, allWorkerTx);
    const cafeFundingAll = workerCafeFundingTotals(worker);
    const leaves = workerLeavesFor(worker)
      .filter((entry) => entry.from <= range.maxDate && entry.to >= range.minDate)
      .slice()
      .sort((a, b) => String(a.from || "").localeCompare(String(b.from || "")));
    const drinksRaw = account.consumptions
      .slice()
      .sort((a, b) => new Date(a.createdAt || 0) - new Date(b.createdAt || 0));
    const isPartner = partnerWorkerIds.has(worker.id);

    const payrollTx = [];
    const fundingTx = [];
    const drinks = [];
    const leaveItems = [];
    const salaryTimelineRaw = [];

    allWorkerTx.forEach((entry) => {
      const amt = statementCleanNumber(entry.amount);
      const isFunding = [WORKER_CAFE_FUNDING_TYPE, WORKER_CAFE_FUNDING_REFUND_TYPE].includes(entry.type);
      const methodLabel = paymentLabels[entry.method] || entry.method || "-";
      const dateText = statementDateText(entry.createdAt);
      const sortTime = new Date(entry.createdAt || 0).getTime();

      if (isFunding) {
        const isIn = entry.type === WORKER_CAFE_FUNDING_TYPE;
        fundingTx.push({
          sortTime,
          dateText,
          workerName: worker.name,
          typeLabel: workerTransactionTypeLabel(entry.type),
          direction: isIn ? "داخل للكافي (تمويل)" : "خارج للعامل (إرجاع)",
          method: methodLabel,
          amount: amt,
          delta: isIn ? amt : -amt,
          note: entry.note || ""
        });
      } else {
        const isPaymentIn = entry.type === WORKER_PAYMENT_IN_TYPE;
        const delta = isPaymentIn ? amt : -amt;
        const impact =
          entry.type === WORKER_ADVANCE_TYPE ? "خصم سلفة من المستحق"
          : entry.type === WORKER_SALARY_PAYMENT_TYPE ? "دفع من الراتب المستحق"
          : "إضافة دفعة مستلمة من العامل";
        const item = {
          sortTime,
          dateText,
          workerName: worker.name,
          section: "السلف والرواتب",
          typeLabel: workerTransactionTypeLabel(entry.type),
          direction: isPaymentIn ? "داخل من العامل" : "خارج للعامل",
          impact,
          method: methodLabel,
          amount: amt,
          delta,
          note: entry.note || ""
        };
        payrollTx.push(item);
        salaryTimelineRaw.push(item);
      }
    });

    // حساب رصيد التمويل التراكمي داخل الفترة
    let runningFund = 0;
    fundingTx.forEach((item) => {
      runningFund = statementCleanNumber(runningFund + item.delta);
      item.balanceAfter = runningFund;
    });

    drinksRaw.forEach((entry) => {
      const isFree = entry.type === FREE_WORKER_CONSUMPTION_TYPE;
      const isSalary = entry.type === SALARY_WORKER_CONSUMPTION_TYPE;
      const itemDesc = entry.itemId
        ? `${entry.itemName || "صنف"} × ${quantityText(entry.qty)}`
        : `${entry.itemName || "مشروبات"}`;
      const amt = statementCleanNumber(isFree ? entry.costTotal : entry.total);
      const drinkObj = {
        sortTime: new Date(entry.createdAt || 0).getTime(),
        dateText: statementDateText(entry.createdAt),
        workerName: worker.name,
        section: "المشروبات",
        itemDesc,
        typeLabel: workerConsumptionTypeLabel(entry.type),
        fullLabel: `${workerConsumptionTypeLabel(entry.type)} — ${itemDesc}`,
        direction: isFree ? "مجاني (تكلفة)" : isSalary ? "خصم من الراتب" : "مدفوع نقداً",
        impact: isSalary ? "يُخصم من مستحق العامل" : isFree ? "لا يُخصم (تكلفة على الكافي)" : "مدفوع مباشرة",
        method: entry.type === "worker_price" ? (paymentLabels[entry.method] || entry.method || "-") : "-",
        amount: amt,
        delta: isSalary ? -amt : 0,
        affectsSalary: isSalary,
        note: entry.note || ""
      };
      drinks.push(drinkObj);
      if (isSalary) {
        salaryTimelineRaw.push({
          sortTime: drinkObj.sortTime,
          dateText: drinkObj.dateText,
          workerName: worker.name,
          section: "مشروبات مخصومة",
          typeLabel: drinkObj.fullLabel,
          direction: "خصم من الراتب",
          impact: "خصم مشروب من المستحق",
          method: "-",
          amount: amt,
          delta: -amt,
          note: drinkObj.note
        });
      }
    });

    leaves.forEach((entry) => {
      const rangeLabel = entry.from === entry.to ? entry.from : `${entry.from} ← ${entry.to}`;
      leaveItems.push({
        sortTime: new Date(`${entry.from}T00:00:00`).getTime(),
        dateText: rangeLabel,
        from: entry.from,
        to: entry.to,
        days: Number(entry.days || 0),
        workerName: worker.name,
        section: "الإجازات",
        typeLabel: `إجازة بدون راتب (${quantityText(entry.days)} يوم)`,
        note: entry.note || ""
      });
    });

    // حساب الرصيد التراكمي للراتب خطوة بخطوة: البداية = المرحّل + مستحق أيام العمل،
    // وبعد آخر حركة يساوي تماماً account.due (الخلاصة الصافية)
    salaryTimelineRaw.sort((a, b) => a.sortTime - b.sortTime);
    const startingBase = statementCleanNumber(Number(account.openingDue || 0) + Number(account.salary || 0));
    let runningSalaryBalance = startingBase;
    const salaryStatementLines = salaryTimelineRaw.map((item) => {
      runningSalaryBalance = statementCleanNumber(runningSalaryBalance + item.delta);
      return { ...item, balanceAfter: runningSalaryBalance };
    });

    // حساب الرصيد التراكمي داخل جدول السلف والرواتب أيضاً (مفيد عند فتح ورقة السلف والرواتب وحدها)
    let runningPayrollNet = 0;
    payrollTx.forEach((item) => {
      runningPayrollNet = statementCleanNumber(runningPayrollNet + item.delta);
      item.netEffectAfter = runningPayrollNet;
    });

    const movementCount = payrollTx.length + drinks.length + leaveItems.length + fundingTx.length;

    const row = {
      worker,
      isPartner,
      range,
      statusText: workerIsFinished(worker) ? `منتهي (${worker.periodTo})` : "يعمل حالياً",
      periodText: `${range.minDate} ← ${range.maxDate}`,
      periodDays: account.periodDays,
      leaveDays: account.leaveDays,
      payableDays: account.payableDays,
      monthlySalary: statementCleanNumber(account.monthlySalary),
      earnedSalary: statementCleanNumber(account.salary),
      openingDue: statementCleanNumber(account.openingDue),
      startingBase,
      advances: statementCleanNumber(account.advances),
      salaryPaid: statementCleanNumber(account.salaryPaid),
      paymentIn: statementCleanNumber(account.paymentIn),
      drinkDeductions: statementCleanNumber(account.drinkStats.salaryDeductions),
      drinkPaidCash: statementCleanNumber(account.drinkStats.charged - account.drinkStats.salaryDeductions),
      freeDrinksCost: statementCleanNumber(account.drinkStats.freeCost),
      due: statementCleanNumber(account.due),
      dueText: workerBalanceText(account.due),
      cafeFundingDeposited: statementCleanNumber(cafeFundingPeriod.deposited),
      cafeFundingRefunded: statementCleanNumber(cafeFundingPeriod.refunded),
      cafeFundingOutstanding: statementCleanNumber(cafeFundingAll.outstanding),
      payrollTx,
      drinks,
      leaves: leaveItems,
      fundingTx,
      salaryStatementLines,
      movementCount
    };

    rows.push(row);
    ledger.push(...payrollTx, ...drinks, ...leaveItems, ...fundingTx);
  });

  ledger.sort((a, b) => a.sortTime - b.sortTime);

  const totals = rows.reduce((acc, row) => {
    acc.monthlySalary += row.monthlySalary;
    acc.earnedSalary += row.earnedSalary;
    acc.openingDue += row.openingDue;
    acc.advances += row.advances;
    acc.salaryPaid += row.salaryPaid;
    acc.paymentIn += row.paymentIn;
    acc.drinkDeductions += row.drinkDeductions;
    acc.freeDrinksCost += row.freeDrinksCost;
    if (row.due > 0.001) acc.dueToWorkers += row.due;
    if (row.due < -0.001) acc.dueFromWorkers += Math.abs(row.due);
    acc.netDue += row.due;
    acc.cafeFundingOutstanding += row.cafeFundingOutstanding;
    acc.leaveDays += row.leaveDays;
    acc.movementCount += row.movementCount;
    return acc;
  }, {
    monthlySalary: 0,
    earnedSalary: 0,
    openingDue: 0,
    advances: 0,
    salaryPaid: 0,
    paymentIn: 0,
    drinkDeductions: 0,
    freeDrinksCost: 0,
    dueToWorkers: 0,
    dueFromWorkers: 0,
    netDue: 0,
    cafeFundingOutstanding: 0,
    leaveDays: 0,
    movementCount: 0
  });

  const singleRow = scope === "single" && rows.length === 1 ? rows[0] : null;

  return {
    kind: "workers",
    title: singleRow ? `كشف حساب العامل: ${singleRow.worker.name}` : "كشف حساب العمال",
    businessName: typeof businessName === "function" ? businessName() : (state.businessName || "دفتر المقهى"),
    generatedAt: formatDate(new Date().toISOString()),
    scope,
    scopeLabel,
    periodLabel: statementPeriodDescription("workers", periodMode, options.dateFrom, options.dateTo),
    hasAnyFunding: rows.some((r) => r.fundingTx.length > 0 || r.cafeFundingOutstanding > 0.001),
    rows,
    ledger,
    totals
  };
}

function buildPartnersStatementData(options = {}) {
  const scope = options.scope || "all";
  const periodMode = options.periodMode || "all";
  const range = statementPartnerRangeForMode(periodMode, options.dateFrom, options.dateTo);
  const meeting = partnerMeetingData(range);
  const { data, distribution } = meeting;

  let partnerItems = meeting.partners.slice();
  let scopeLabel = "جميع الشركاء";
  if (scope === "single") {
    partnerItems = partnerItems.filter((item) => item.partner.id === options.partnerId);
    const p = getPartner(options.partnerId);
    scopeLabel = p ? `الشريك: ${p.name}` : "شريك محدد";
  }

  const rows = [];
  const ledger = [];

  partnerItems.forEach((entry) => {
    const partner = entry.partner;
    const partnerWithdrawalsRaw = data.ownerWithdrawals
      .filter((w) => w.partnerId === partner.id)
      .slice()
      .sort((a, b) => new Date(a.createdAt || 0) - new Date(b.createdAt || 0));
    const withdrawalTotals = ownerWithdrawalTotals(partnerWithdrawalsRaw);
    const linkedWorker = partner.workerId ? getWorker(partner.workerId) : null;
    const partnerConsumptionsRaw = partner.workerId
      ? data.workerConsumptions
        .filter((c) => c.workerId === partner.workerId)
        .slice()
        .sort((a, b) => new Date(a.createdAt || 0) - new Date(b.createdAt || 0))
      : [];
    const fundingRaw = entry.fundingEntries
      .slice()
      .sort((a, b) => new Date(a.createdAt || 0) - new Date(b.createdAt || 0));
    const workerTxRaw = entry.workerEntries
      .slice()
      .sort((a, b) => new Date(a.createdAt || 0) - new Date(b.createdAt || 0));

    let runningRefundable = 0;
    const fundingItems = fundingRaw.map((item) => {
      const amt = statementCleanNumber(item.amount);
      const isOut = item.type === PARTNER_FUNDING_REFUND;
      const isCap = item.type === PARTNER_FUNDING_CAPITAL;
      if (item.type === PARTNER_FUNDING_REFUNDABLE) runningRefundable = statementCleanNumber(runningRefundable + amt);
      if (item.type === PARTNER_FUNDING_REFUND) runningRefundable = statementCleanNumber(runningRefundable - amt);
      return {
        sortTime: new Date(item.createdAt || 0).getTime(),
        dateText: statementDateText(item.createdAt),
        partnerName: partner.name,
        section: "التمويل ورأس المال",
        typeLabel: partnerFundingTypeLabel(item.type),
        direction: isOut ? "خارج للشريك" : "داخل للكافيه",
        method: paymentLabels[item.method] || item.method || "-",
        amount: amt,
        runningRefundable: isCap ? null : runningRefundable,
        note: item.note || ""
      };
    });

    let runningWithdrawNet = 0;
    const withdrawalItems = partnerWithdrawalsRaw.map((raw) => {
      const item = normalizeOwnerWithdrawal(raw);
      const amt = statementCleanNumber(item.amount);
      const isReturn = item.kind === OWNER_WITHDRAWAL_PERSONAL_RETURN;
      runningWithdrawNet = statementCleanNumber(runningWithdrawNet + (isReturn ? -amt : amt));
      return {
        sortTime: new Date(item.createdAt || 0).getTime(),
        dateText: statementDateText(item.createdAt),
        partnerName: partner.name,
        section: "السحوبات",
        typeLabel: ownerWithdrawalTypeLabel(item.kind),
        direction: isReturn ? "داخل للكافيه (إرجاع)" : "خارج للشريك (سحب)",
        method: paymentLabels[item.method] || item.method || "-",
        amount: amt,
        delta: isReturn ? -amt : amt,
        runningWithdrawNet,
        note: item.note || ""
      };
    });

    const workerActivityItems = [];
    workerTxRaw.forEach((item) => {
      const amt = statementCleanNumber(item.amount);
      const isIn = item.type === WORKER_PAYMENT_IN_TYPE || item.type === WORKER_CAFE_FUNDING_TYPE;
      workerActivityItems.push({
        sortTime: new Date(item.createdAt || 0).getTime(),
        dateText: statementDateText(item.createdAt),
        partnerName: partner.name,
        section: "حركة بحساب العامل",
        typeLabel: workerTransactionTypeLabel(item.type),
        direction: isIn ? "داخل للكافيه" : "خارج للشريك",
        method: paymentLabels[item.method] || item.method || "-",
        amount: amt,
        note: item.note || ""
      });
    });

    partnerConsumptionsRaw.forEach((item) => {
      const isFree = item.type === FREE_WORKER_CONSUMPTION_TYPE;
      const isSalary = item.type === SALARY_WORKER_CONSUMPTION_TYPE;
      const desc = item.itemId ? `${item.itemName || "صنف"} × ${quantityText(item.qty)}` : (item.itemName || "مشروبات");
      workerActivityItems.push({
        sortTime: new Date(item.createdAt || 0).getTime(),
        dateText: statementDateText(item.createdAt),
        partnerName: partner.name,
        section: "مشروبات وأصناف",
        typeLabel: `${workerConsumptionTypeLabel(item.type)} — ${desc}`,
        direction: isSalary ? "محسوب على الحصة" : isFree ? "مجاني" : "مدفوع نقداً",
        method: item.type === "worker_price" ? (paymentLabels[item.method] || item.method || "-") : "-",
        amount: statementCleanNumber(isFree ? item.costTotal : item.total),
        note: item.note || ""
      });
    });
    workerActivityItems.sort((a, b) => a.sortTime - b.sortTime);

    const movementCount = fundingItems.length + withdrawalItems.length + workerActivityItems.length;

    const row = {
      partner,
      linkedWorkerName: linkedWorker ? linkedWorker.name : "غير مربوط بعامل",
      sharePercent: statementCleanNumber(partner.sharePercent),
      capitalPeriod: statementCleanNumber(entry.funding.capital),
      refundableDeposited: statementCleanNumber(entry.funding.refundableDeposited),
      fundingRefunded: statementCleanNumber(entry.funding.refunded),
      currentOutstandingRefundable: statementCleanNumber(entry.currentFunding.outstandingRefundable),
      currentTotalCapital: statementCleanNumber(entry.currentFunding.capital),
      profitWithdrawals: statementCleanNumber(withdrawalTotals.profit),
      personalGross: statementCleanNumber(withdrawalTotals.personalGross),
      personalReturned: statementCleanNumber(withdrawalTotals.personalReturned),
      personalNet: statementCleanNumber(withdrawalTotals.personal),
      workerAdvances: statementCleanNumber(entry.advances),
      workerSalaryPaid: statementCleanNumber(entry.salaryPaid),
      workerReceipts: statementCleanNumber(entry.workerReceipts),
      products: statementCleanNumber(entry.products),
      paidIn: statementCleanNumber(entry.paidIn),
      cashTaken: statementCleanNumber(entry.cashTaken),
      shareDeductions: statementCleanNumber(entry.shareDeductions),
      shareAmount: statementCleanNumber(entry.share?.shareAmount || 0),
      carryInDebt: statementCleanNumber(entry.share?.carryInDebt || 0),
      remaining: statementCleanNumber(entry.share?.remaining || 0),
      boxPayout: statementCleanNumber(entry.share?.boxPayout || 0),
      fundingItems,
      withdrawalItems,
      workerActivityItems,
      movementCount
    };

    rows.push(row);
    ledger.push(...fundingItems, ...withdrawalItems, ...workerActivityItems);
  });

  ledger.sort((a, b) => a.sortTime - b.sortTime);

  const totals = rows.reduce((acc, row) => {
    acc.sharePercent += row.sharePercent;
    acc.capitalPeriod += row.capitalPeriod;
    acc.refundableDeposited += row.refundableDeposited;
    acc.fundingRefunded += row.fundingRefunded;
    acc.currentOutstandingRefundable += row.currentOutstandingRefundable;
    acc.currentTotalCapital += row.currentTotalCapital;
    acc.profitWithdrawals += row.profitWithdrawals;
    acc.personalGross += row.personalGross;
    acc.personalReturned += row.personalReturned;
    acc.personalNet += row.personalNet;
    acc.workerAdvances += row.workerAdvances;
    acc.workerSalaryPaid += row.workerSalaryPaid;
    acc.workerReceipts += row.workerReceipts;
    acc.products += row.products;
    acc.paidIn += row.paidIn;
    acc.cashTaken += row.cashTaken;
    acc.shareDeductions += row.shareDeductions;
    acc.shareAmount += row.shareAmount;
    acc.carryInDebt += row.carryInDebt;
    acc.remaining += row.remaining;
    acc.boxPayout += row.boxPayout;
    acc.movementCount += row.movementCount;
    return acc;
  }, {
    sharePercent: 0,
    capitalPeriod: 0,
    refundableDeposited: 0,
    fundingRefunded: 0,
    currentOutstandingRefundable: 0,
    currentTotalCapital: 0,
    profitWithdrawals: 0,
    personalGross: 0,
    personalReturned: 0,
    personalNet: 0,
    workerAdvances: 0,
    workerSalaryPaid: 0,
    workerReceipts: 0,
    products: 0,
    paidIn: 0,
    cashTaken: 0,
    shareDeductions: 0,
    shareAmount: 0,
    carryInDebt: 0,
    remaining: 0,
    boxPayout: 0,
    movementCount: 0
  });

  const shareBasisLabel = distribution.basis === "profit"
    ? "الربح الصافي للفترة"
    : distribution.source === "onHand"
      ? "كل الفلوس الموجودة حالياً (بعد حماية التمويل)"
      : "صافي حركة صندوق الفترة (بعد فصل التمويل)";

  const singleRow = scope === "single" && rows.length === 1 ? rows[0] : null;

  return {
    kind: "partners",
    title: singleRow ? `كشف حساب الشريك: ${singleRow.partner.name}` : "كشف حساب الشركاء",
    businessName: typeof businessName === "function" ? businessName() : (state.businessName || "دفتر المقهى"),
    generatedAt: formatDate(new Date().toISOString()),
    scope,
    scopeLabel,
    periodLabel: statementPeriodDescription("partners", periodMode, options.dateFrom, options.dateTo),
    shareBasisLabel,
    hasAnyWorkerActivity: rows.some((r) => r.partner.workerId || r.workerActivityItems.length > 0),
    unassignedWithdrawals: scope === "all" ? statementCleanNumber(meeting.unassignedWithdrawals) : 0,
    unassignedFunding: scope === "all" ? statementCleanNumber(meeting.unassignedFunding) : 0,
    rows,
    ledger,
    totals
  };
}

// ─── 3. بناء أوراق Excel (.xlsx): كل موضوع في صفحة + فصل واضح بين كل شخص والآخر + ورقة تقرير لكل شخص ───

function buildSingleWorkerPersonalXlsxSheet(report, row, sheetName) {
  const daysText = row.leaveDays > 0 ? `${row.payableDays} يوم عمل / ${row.leaveDays} إجازة` : `${row.periodDays} يوم`;
  const dueS = row.due > 0.001 ? XLSX_STYLE.POS_MONEY : row.due < -0.001 ? XLSX_STYLE.NEG_MONEY : XLSX_STYLE.NEUTRAL_TEXT;

  const sheetRows = [
    { height: 32, mergeFull: true, cells: [{ v: `${report.businessName} — كشف حساب العامل: ${row.worker.name}`, s: XLSX_STYLE.TITLE }] },
    { height: 22, mergeFull: true, cells: [{ v: `الحالة: ${row.statusText}${row.worker.phone ? `  |  الجوال: ${row.worker.phone}` : ""}  |  الفترة: ${row.periodText} (${daysText})  |  تاريخ الإصدار: ${report.generatedAt}`, s: XLSX_STYLE.SUBTITLE }] },
    { height: 10, skipWidth: true, cells: [] },
    { height: 24, mergeFull: true, cells: [{ v: "أولاً: ملخص حساب الراتب والمستحقات", s: XLSX_STYLE.SECTION }] },
    {
      height: 26,
      merges: [[0, 2], [3, 4], [5, 7]],
      cells: [
        { v: "البند", s: XLSX_STYLE.HEADER }, { v: "", s: XLSX_STYLE.HEADER }, { v: "", s: XLSX_STYLE.HEADER },
        { v: "المبلغ", s: XLSX_STYLE.HEADER }, { v: "", s: XLSX_STYLE.HEADER },
        { v: "توضيح", s: XLSX_STYLE.HEADER }, { v: "", s: XLSX_STYLE.HEADER }, { v: "", s: XLSX_STYLE.HEADER }
      ]
    }
  ];

  const addSummaryLine = (label, value, desc, isAlt, valStyle) => {
    const tS = isAlt ? XLSX_STYLE.TEXT_ALT : XLSX_STYLE.TEXT;
    const mS = valStyle != null ? valStyle : (isAlt ? XLSX_STYLE.MONEY_ALT : XLSX_STYLE.MONEY);
    sheetRows.push({
      height: 22,
      merges: [[0, 2], [3, 4], [5, 7]],
      cells: [
        { v: label, s: tS }, { v: "", s: tS }, { v: "", s: tS },
        { v: value, s: mS }, { v: "", s: mS },
        { v: desc, s: tS }, { v: "", s: tS }, { v: "", s: tS }
      ]
    });
  };

  addSummaryLine("الراتب الشهري المعتمد", row.monthlySalary, "المرجع الشهري لحساب اليومية", false);
  addSummaryLine("مستحق أيام العمل بالفترة (+)", row.earnedSalary, `${daysText}`, true);
  if (Math.abs(row.openingDue) > 0.001) {
    addSummaryLine("رصيد مرحّل من قبل الفترة", row.openingDue, row.openingDue > 0 ? "رصيد سابق له" : "رصيد سابق عليه", false);
  }
  addSummaryLine("مبالغ استلمناها من العامل (+)", row.paymentIn, "تُضاف لحساب العامل", false);
  addSummaryLine("السلف المعطاة (−)", row.advances, "تُخصم من مستحق العامل", true);
  addSummaryLine("مشروبات مخصومة من الراتب (−)", row.drinkDeductions, "المشروبات المسجلة كخصم من الراتب فقط", false);
  addSummaryLine("رواتب مدفوعة له (−)", row.salaryPaid, "ما تم تسليمه له من راتبه", true);

  sheetRows.push({
    height: 26,
    merges: [[0, 2], [3, 4], [5, 7]],
    cells: [
      { v: "الخلاصة الصافية الآن", s: XLSX_STYLE.TOTAL_LABEL }, { v: "", s: XLSX_STYLE.TOTAL_LABEL }, { v: "", s: XLSX_STYLE.TOTAL_LABEL },
      { v: row.due, s: dueS }, { v: "", s: dueS },
      { v: row.dueText, s: XLSX_STYLE.TOTAL_LABEL }, { v: "", s: XLSX_STYLE.TOTAL_LABEL }, { v: "", s: XLSX_STYLE.TOTAL_LABEL }
    ]
  });

  if (row.cafeFundingOutstanding > 0.001 || row.fundingTx.length > 0) {
    sheetRows.push({ height: 8, skipWidth: true, cells: [] });
    addSummaryLine("تمويل الكافي المتبقي للعامل (منفصل)", row.cafeFundingOutstanding, "رصيد خارج الراتب بالكامل", false, XLSX_STYLE.POS_MONEY);
  }

  sheetRows.push({ height: 12, skipWidth: true, cells: [] });
  sheetRows.push({ height: 24, mergeFull: true, cells: [{ v: "ثانياً: كشف حركة الراتب والسلف مع الرصيد التراكمي بعد كل حركة", s: XLSX_STYLE.SECTION }] });
  sheetRows.push({
    height: 27,
    cells: [
      { v: "التاريخ", s: XLSX_STYLE.HEADER },
      { v: "القسم", s: XLSX_STYLE.HEADER },
      { v: "البيان / الحركة", s: XLSX_STYLE.HEADER },
      { v: "طريقة الدفع", s: XLSX_STYLE.HEADER },
      { v: "المبلغ", s: XLSX_STYLE.HEADER },
      { v: "الأثر على الحساب", s: XLSX_STYLE.HEADER },
      { v: "الرصيد بعد الحركة", s: XLSX_STYLE.HEADER },
      { v: "ملاحظة", s: XLSX_STYLE.HEADER }
    ]
  });

  sheetRows.push({
    height: 22,
    cells: [
      { v: row.range.minDate, s: XLSX_STYLE.NEUTRAL_TEXT },
      { v: "بداية الحسبة", s: XLSX_STYLE.NEUTRAL_TEXT },
      { v: "مستحق الفترة + الرصيد المرحّل", s: XLSX_STYLE.TOTAL_LABEL },
      { v: "-", s: XLSX_STYLE.NEUTRAL_TEXT },
      { v: row.startingBase, s: XLSX_STYLE.TOTAL_MONEY },
      { v: "أساس الرصيد", s: XLSX_STYLE.NEUTRAL_TEXT },
      { v: row.startingBase, s: XLSX_STYLE.POS_MONEY },
      { v: daysText, s: XLSX_STYLE.TEXT }
    ]
  });

  if (row.salaryStatementLines.length) {
    row.salaryStatementLines.forEach((item, idx) => {
      const alt = idx % 2 === 1;
      const tS = alt ? XLSX_STYLE.TEXT_ALT : XLSX_STYLE.TEXT;
      const cS = alt ? XLSX_STYLE.CENTER_ALT : XLSX_STYLE.CENTER;
      const mS = alt ? XLSX_STYLE.MONEY_ALT : XLSX_STYLE.MONEY;
      const balS = item.balanceAfter > 0.001 ? XLSX_STYLE.POS_MONEY : item.balanceAfter < -0.001 ? XLSX_STYLE.NEG_MONEY : XLSX_STYLE.NEUTRAL_TEXT;
      sheetRows.push({
        height: 22,
        cells: [
          { v: item.dateText, s: cS },
          { v: item.section, s: cS },
          { v: item.typeLabel, s: tS },
          { v: item.method, s: cS },
          { v: item.amount, s: mS },
          { v: item.delta, s: item.delta >= 0 ? XLSX_STYLE.POS_MONEY : XLSX_STYLE.NEG_MONEY },
          { v: item.balanceAfter, s: balS },
          { v: item.note || "-", s: tS }
        ]
      });
    });
  } else {
    sheetRows.push({
      height: 24,
      mergeFull: true,
      cells: [{ v: "لا توجد سلف أو دفعات رواتب أو مشروبات مخصومة خلال هذه الفترة.", s: XLSX_STYLE.NEUTRAL_TEXT }]
    });
  }

  sheetRows.push({
    height: 25,
    cells: [
      { v: "الرصيد النهائي", s: XLSX_STYLE.TOTAL_LABEL },
      { v: "", s: XLSX_STYLE.TOTAL_LABEL },
      { v: row.dueText, s: XLSX_STYLE.TOTAL_LABEL },
      { v: "", s: XLSX_STYLE.TOTAL_LABEL },
      { v: "", s: XLSX_STYLE.TOTAL_LABEL },
      { v: "", s: XLSX_STYLE.TOTAL_LABEL },
      { v: row.due, s: dueS },
      { v: "", s: XLSX_STYLE.TOTAL_LABEL }
    ]
  });

  return {
    name: sheetName,
    rows: sheetRows,
    colWidths: [17, 16, 26, 13, 14, 15, 17, 24]
  };
}

function buildWorkersTopicSheets(report) {
  const isSingle = report.scope === "single" && report.rows.length === 1;
  const sheets = [];

  // ورقة موضوع: السلف والرواتب والدفعات (مفصولة بين كل عامل والآخر)
  const payrollRows = [
    { height: 32, mergeFull: true, cells: [{ v: `${report.businessName} — موضوع: السلف والرواتب والدفعات`, s: XLSX_STYLE.TITLE }] },
    { height: 22, mergeFull: true, cells: [{ v: `النطاق: ${report.scopeLabel}  |  الفترة: ${report.periodLabel}`, s: XLSX_STYLE.SUBTITLE }] },
    { height: 10, skipWidth: true, cells: [] }
  ];

  let totalPayrollCount = 0;
  let totalAdvancesAll = 0;
  let totalSalaryPaidAll = 0;
  let totalPaymentInAll = 0;

  report.rows.forEach((row, wIdx) => {
    if (!isSingle) {
      if (wIdx > 0) payrollRows.push({ height: 10, skipWidth: true, cells: [] });
      payrollRows.push({
        height: 24,
        mergeFull: true,
        cells: [{ v: `العامل: ${row.worker.name}  —  الفترة: ${row.periodText}  |  الخلاصة: ${row.dueText}`, s: XLSX_STYLE.SECTION }]
      });
    }
    payrollRows.push({
      height: 26,
      cells: [
        { v: "التاريخ", s: XLSX_STYLE.HEADER },
        { v: "العامل", s: XLSX_STYLE.HEADER },
        { v: "نوع الحركة", s: XLSX_STYLE.HEADER },
        { v: "الاتجاه", s: XLSX_STYLE.HEADER },
        { v: "طريقة الدفع", s: XLSX_STYLE.HEADER },
        { v: "المبلغ", s: XLSX_STYLE.HEADER },
        { v: "الأثر على الحساب", s: XLSX_STYLE.HEADER },
        { v: "ملاحظة", s: XLSX_STYLE.HEADER }
      ]
    });

    if (row.payrollTx.length) {
      row.payrollTx.forEach((item, idx) => {
        totalPayrollCount += 1;
        const alt = idx % 2 === 1;
        const tS = alt ? XLSX_STYLE.TEXT_ALT : XLSX_STYLE.TEXT;
        const cS = alt ? XLSX_STYLE.CENTER_ALT : XLSX_STYLE.CENTER;
        const mS = alt ? XLSX_STYLE.MONEY_ALT : XLSX_STYLE.MONEY;
        payrollRows.push({
          height: 22,
          cells: [
            { v: item.dateText, s: cS },
            { v: item.workerName, s: tS },
            { v: item.typeLabel, s: tS },
            { v: item.direction, s: item.delta >= 0 ? XLSX_STYLE.POS_TEXT : XLSX_STYLE.NEG_TEXT },
            { v: item.method, s: cS },
            { v: item.amount, s: mS },
            { v: item.delta, s: item.delta >= 0 ? XLSX_STYLE.POS_MONEY : XLSX_STYLE.NEG_MONEY },
            { v: item.note || "-", s: tS }
          ]
        });
      });
      const workerTotalOut = statementCleanNumber(row.advances + row.salaryPaid);
      payrollRows.push({
        height: 24,
        cells: [
          { v: `إجمالي ${row.worker.name}`, s: XLSX_STYLE.TOTAL_LABEL },
          { v: `${row.payrollTx.length} حركة`, s: XLSX_STYLE.TOTAL_LABEL },
          { v: `سلف: ${money(row.advances)} | رواتب: ${money(row.salaryPaid)}`, s: XLSX_STYLE.TOTAL_LABEL },
          { v: row.paymentIn > 0.001 ? `استلمنا: ${money(row.paymentIn)}` : "-", s: XLSX_STYLE.TOTAL_LABEL },
          { v: "", s: XLSX_STYLE.TOTAL_LABEL },
          { v: statementCleanNumber(workerTotalOut + row.paymentIn), s: XLSX_STYLE.TOTAL_MONEY },
          { v: statementCleanNumber(row.paymentIn - workerTotalOut), s: XLSX_STYLE.TOTAL_MONEY },
          { v: "", s: XLSX_STYLE.TOTAL_LABEL }
        ]
      });
    } else {
      payrollRows.push({
        height: 23,
        mergeFull: true,
        cells: [{ v: `لا توجد سلف أو دفعات رواتب مسجلة لـ ${row.worker.name} خلال هذه الفترة.`, s: XLSX_STYLE.NEUTRAL_TEXT }]
      });
    }
    totalAdvancesAll += row.advances;
    totalSalaryPaidAll += row.salaryPaid;
    totalPaymentInAll += row.paymentIn;
  });

  if (!isSingle && report.rows.length > 1) {
    payrollRows.push({ height: 10, skipWidth: true, cells: [] });
    payrollRows.push({
      height: 26,
      cells: [
        { v: "الإجمالي العام", s: XLSX_STYLE.TOTAL_LABEL },
        { v: `${totalPayrollCount} حركة`, s: XLSX_STYLE.TOTAL_LABEL },
        { v: `سلف: ${money(totalAdvancesAll)}`, s: XLSX_STYLE.TOTAL_LABEL },
        { v: `رواتب: ${money(totalSalaryPaidAll)}`, s: XLSX_STYLE.TOTAL_LABEL },
        { v: `استلمنا: ${money(totalPaymentInAll)}`, s: XLSX_STYLE.TOTAL_LABEL },
        { v: statementCleanNumber(totalAdvancesAll + totalSalaryPaidAll + totalPaymentInAll), s: XLSX_STYLE.TOTAL_MONEY },
        { v: statementCleanNumber(totalPaymentInAll - totalAdvancesAll - totalSalaryPaidAll), s: XLSX_STYLE.TOTAL_MONEY },
        { v: "", s: XLSX_STYLE.TOTAL_LABEL }
      ]
    });
  }
  sheets.push({ name: "السلف والرواتب", rows: payrollRows, colWidths: [17, 18, 22, 16, 13, 14, 15, 24] });

  // ورقة موضوع: المشروبات والاستهلاك (مفصولة بين كل عامل والآخر)
  const drinksRows = [
    { height: 32, mergeFull: true, cells: [{ v: `${report.businessName} — موضوع: مشروبات واستهلاك العمال`, s: XLSX_STYLE.TITLE }] },
    { height: 22, mergeFull: true, cells: [{ v: `النطاق: ${report.scopeLabel}  |  الفترة: ${report.periodLabel}`, s: XLSX_STYLE.SUBTITLE }] },
    { height: 10, skipWidth: true, cells: [] }
  ];

  report.rows.forEach((row, wIdx) => {
    if (!isSingle) {
      if (wIdx > 0) drinksRows.push({ height: 10, skipWidth: true, cells: [] });
      drinksRows.push({
        height: 24,
        mergeFull: true,
        cells: [{ v: `العامل: ${row.worker.name}  —  خصم من الراتب: ${money(row.drinkDeductions)}  |  مجاني (تكلفة): ${money(row.freeDrinksCost)}`, s: XLSX_STYLE.SECTION }]
      });
    }
    drinksRows.push({
      height: 26,
      cells: [
        { v: "التاريخ", s: XLSX_STYLE.HEADER },
        { v: "العامل", s: XLSX_STYLE.HEADER },
        { v: "الصنف والكمية", s: XLSX_STYLE.HEADER },
        { v: "النوع", s: XLSX_STYLE.HEADER },
        { v: "الأثر على الراتب", s: XLSX_STYLE.HEADER },
        { v: "طريقة الدفع", s: XLSX_STYLE.HEADER },
        { v: "المبلغ", s: XLSX_STYLE.HEADER },
        { v: "ملاحظة", s: XLSX_STYLE.HEADER }
      ]
    });

    if (row.drinks.length) {
      let workerDrinksSum = 0;
      row.drinks.forEach((item, idx) => {
        workerDrinksSum += item.amount;
        const alt = idx % 2 === 1;
        const tS = alt ? XLSX_STYLE.TEXT_ALT : XLSX_STYLE.TEXT;
        const cS = alt ? XLSX_STYLE.CENTER_ALT : XLSX_STYLE.CENTER;
        const mS = alt ? XLSX_STYLE.MONEY_ALT : XLSX_STYLE.MONEY;
        drinksRows.push({
          height: 22,
          cells: [
            { v: item.dateText, s: cS },
            { v: item.workerName, s: tS },
            { v: item.itemDesc, s: tS },
            { v: item.direction, s: item.affectsSalary ? XLSX_STYLE.NEG_TEXT : cS },
            { v: item.impact, s: tS },
            { v: item.method, s: cS },
            { v: item.amount, s: mS },
            { v: item.note || "-", s: tS }
          ]
        });
      });
      drinksRows.push({
        height: 24,
        cells: [
          { v: `إجمالي ${row.worker.name}`, s: XLSX_STYLE.TOTAL_LABEL },
          { v: `${row.drinks.length} حركة`, s: XLSX_STYLE.TOTAL_LABEL },
          { v: `مخصوم من الراتب: ${money(row.drinkDeductions)}`, s: XLSX_STYLE.TOTAL_LABEL },
          { v: "", s: XLSX_STYLE.TOTAL_LABEL },
          { v: "", s: XLSX_STYLE.TOTAL_LABEL },
          { v: "", s: XLSX_STYLE.TOTAL_LABEL },
          { v: statementCleanNumber(workerDrinksSum), s: XLSX_STYLE.TOTAL_MONEY },
          { v: "", s: XLSX_STYLE.TOTAL_LABEL }
        ]
      });
    } else {
      drinksRows.push({
        height: 23,
        mergeFull: true,
        cells: [{ v: `لا توجد مشروبات مسجلة لـ ${row.worker.name} خلال هذه الفترة.`, s: XLSX_STYLE.NEUTRAL_TEXT }]
      });
    }
  });
  sheets.push({ name: "المشروبات", rows: drinksRows, colWidths: [17, 18, 24, 15, 22, 13, 14, 22] });

  // ورقة موضوع: الإجازات (مفصولة بين كل عامل والآخر)
  const leavesRows = [
    { height: 32, mergeFull: true, cells: [{ v: `${report.businessName} — موضوع: إجازات العمال (بدون راتب)`, s: XLSX_STYLE.TITLE }] },
    { height: 22, mergeFull: true, cells: [{ v: `النطاق: ${report.scopeLabel}  |  الفترة: ${report.periodLabel}`, s: XLSX_STYLE.SUBTITLE }] },
    { height: 10, skipWidth: true, cells: [] }
  ];

  report.rows.forEach((row, wIdx) => {
    if (!isSingle) {
      if (wIdx > 0) leavesRows.push({ height: 10, skipWidth: true, cells: [] });
      leavesRows.push({
        height: 24,
        mergeFull: true,
        cells: [{ v: `العامل: ${row.worker.name}  —  أيام الإجازة بالفترة: ${quantityText(row.leaveDays)} يوم`, s: XLSX_STYLE.SECTION }]
      });
    }
    leavesRows.push({
      height: 26,
      cells: [
        { v: "العامل", s: XLSX_STYLE.HEADER },
        { v: "من تاريخ", s: XLSX_STYLE.HEADER },
        { v: "إلى تاريخ", s: XLSX_STYLE.HEADER },
        { v: "عدد الأيام", s: XLSX_STYLE.HEADER },
        { v: "الأثر", s: XLSX_STYLE.HEADER },
        { v: "ملاحظة", s: XLSX_STYLE.HEADER }
      ]
    });

    if (row.leaves.length) {
      let workerDays = 0;
      row.leaves.forEach((item, idx) => {
        workerDays += item.days;
        const alt = idx % 2 === 1;
        const tS = alt ? XLSX_STYLE.TEXT_ALT : XLSX_STYLE.TEXT;
        const cS = alt ? XLSX_STYLE.CENTER_ALT : XLSX_STYLE.CENTER;
        const iS = alt ? XLSX_STYLE.INT_ALT : XLSX_STYLE.INT;
        leavesRows.push({
          height: 22,
          cells: [
            { v: item.workerName, s: tS },
            { v: item.from, s: cS },
            { v: item.to, s: cS },
            { v: item.days, s: iS },
            { v: "تُخصم من أيام الراتب", s: cS },
            { v: item.note || "-", s: tS }
          ]
        });
      });
      leavesRows.push({
        height: 24,
        cells: [
          { v: `إجمالي إجازات ${row.worker.name}`, s: XLSX_STYLE.TOTAL_LABEL },
          { v: "", s: XLSX_STYLE.TOTAL_LABEL },
          { v: "", s: XLSX_STYLE.TOTAL_LABEL },
          { v: workerDays, s: XLSX_STYLE.TOTAL_LABEL },
          { v: "يوم", s: XLSX_STYLE.TOTAL_LABEL },
          { v: "", s: XLSX_STYLE.TOTAL_LABEL }
        ]
      });
    } else {
      leavesRows.push({
        height: 23,
        mergeFull: true,
        cells: [{ v: `لا توجد إجازات مسجلة لـ ${row.worker.name} خلال هذه الفترة.`, s: XLSX_STYLE.NEUTRAL_TEXT }]
      });
    }
  });
  sheets.push({ name: "الإجازات", rows: leavesRows, colWidths: [20, 16, 16, 14, 22, 28] });

  // ورقة موضوع: تمويل الكافي (تظهر عند وجود تمويل للعمال)
  if (report.hasAnyFunding) {
    const fundingRows = [
      { height: 32, mergeFull: true, cells: [{ v: `${report.businessName} — موضوع: تمويل العمال للكافي (منفصل عن الراتب)`, s: XLSX_STYLE.TITLE }] },
      { height: 22, mergeFull: true, cells: [{ v: `النطاق: ${report.scopeLabel}  |  الفترة: ${report.periodLabel}`, s: XLSX_STYLE.SUBTITLE }] },
      { height: 10, skipWidth: true, cells: [] }
    ];

    report.rows.filter((r) => isSingle || r.fundingTx.length > 0 || r.cafeFundingOutstanding > 0.001).forEach((row, wIdx) => {
      if (!isSingle) {
        if (wIdx > 0) fundingRows.push({ height: 10, skipWidth: true, cells: [] });
        fundingRows.push({
          height: 24,
          mergeFull: true,
          cells: [{ v: `العامل: ${row.worker.name}  —  التمويل المتبقي له حالياً (الكل): ${money(row.cafeFundingOutstanding)}`, s: XLSX_STYLE.SECTION }]
        });
      }
      fundingRows.push({
        height: 26,
        cells: [
          { v: "التاريخ", s: XLSX_STYLE.HEADER },
          { v: "العامل", s: XLSX_STYLE.HEADER },
          { v: "نوع الحركة", s: XLSX_STYLE.HEADER },
          { v: "الاتجاه", s: XLSX_STYLE.HEADER },
          { v: "طريقة الدفع", s: XLSX_STYLE.HEADER },
          { v: "المبلغ", s: XLSX_STYLE.HEADER },
          { v: "رصيد الفترة بعد الحركة", s: XLSX_STYLE.HEADER },
          { v: "ملاحظة", s: XLSX_STYLE.HEADER }
        ]
      });

      if (row.fundingTx.length) {
        row.fundingTx.forEach((item, idx) => {
          const alt = idx % 2 === 1;
          const tS = alt ? XLSX_STYLE.TEXT_ALT : XLSX_STYLE.TEXT;
          const cS = alt ? XLSX_STYLE.CENTER_ALT : XLSX_STYLE.CENTER;
          const mS = alt ? XLSX_STYLE.MONEY_ALT : XLSX_STYLE.MONEY;
          fundingRows.push({
            height: 22,
            cells: [
              { v: item.dateText, s: cS },
              { v: item.workerName, s: tS },
              { v: item.typeLabel, s: tS },
              { v: item.direction, s: item.delta >= 0 ? XLSX_STYLE.POS_TEXT : XLSX_STYLE.NEG_TEXT },
              { v: item.method, s: cS },
              { v: item.amount, s: mS },
              { v: item.balanceAfter, s: XLSX_STYLE.POS_MONEY },
              { v: item.note || "-", s: tS }
            ]
          });
        });
      } else {
        fundingRows.push({
          height: 23,
          mergeFull: true,
          cells: [{ v: `لا توجد حركات تمويل لـ ${row.worker.name} في الفترة المختارة (الرصيد المتبقي الكلي: ${money(row.cafeFundingOutstanding)}).`, s: XLSX_STYLE.NEUTRAL_TEXT }]
        });
      }
    });
    sheets.push({ name: "تمويل الكافي", rows: fundingRows, colWidths: [17, 18, 24, 18, 13, 14, 18, 24] });
  }

  return sheets;
}

function buildWorkersXlsxSheets(report) {
  // عند اختيار عامل محدد: ورقة ملخص العامل + كل موضوع في ورقة مستقلة
  if (report.scope === "single" && report.rows.length === 1) {
    const row = report.rows[0];
    return [
      buildSingleWorkerPersonalXlsxSheet(report, row, "ملخص العامل"),
      ...buildWorkersTopicSheets(report)
    ];
  }

  // عند اختيار الكل: الملخص العام + أوراق المواضيع مفصولة بين كل عامل والآخر + ورقة تقرير مستقلة لكل عامل
  const { totals, rows } = report;
  const summaryRows = [
    { height: 32, mergeFull: true, cells: [{ v: `${report.businessName} — ${report.title} (الملخص العام)`, s: XLSX_STYLE.TITLE }] },
    { height: 22, mergeFull: true, cells: [{ v: `النطاق: ${report.scopeLabel}  |  الفترة: ${report.periodLabel}  |  تاريخ الإصدار: ${report.generatedAt}`, s: XLSX_STYLE.SUBTITLE }] },
    { height: 10, skipWidth: true, cells: [] },
    {
      height: 22,
      skipWidth: true,
      merges: [[0, 1], [2, 3], [4, 5], [6, 7], [8, 9], [10, 12]],
      cells: [
        { v: "عدد العمال", s: XLSX_STYLE.KPI_LABEL }, { v: "", s: XLSX_STYLE.KPI_LABEL },
        { v: "إجمالي المستحق للعمال", s: XLSX_STYLE.KPI_LABEL }, { v: "", s: XLSX_STYLE.KPI_LABEL },
        { v: "إجمالي ما على العمال", s: XLSX_STYLE.KPI_LABEL }, { v: "", s: XLSX_STYLE.KPI_LABEL },
        { v: "السلف المعطاة", s: XLSX_STYLE.KPI_LABEL }, { v: "", s: XLSX_STYLE.KPI_LABEL },
        { v: "الرواتب المدفوعة", s: XLSX_STYLE.KPI_LABEL }, { v: "", s: XLSX_STYLE.KPI_LABEL },
        { v: "تمويل العمال المتبقي (خارج الراتب)", s: XLSX_STYLE.KPI_LABEL }, { v: "", s: XLSX_STYLE.KPI_LABEL }, { v: "", s: XLSX_STYLE.KPI_LABEL }
      ]
    },
    {
      height: 26,
      skipWidth: true,
      merges: [[0, 1], [2, 3], [4, 5], [6, 7], [8, 9], [10, 12]],
      cells: [
        { v: rows.length, s: XLSX_STYLE.KPI_TEXT }, { v: "", s: XLSX_STYLE.KPI_TEXT },
        { v: totals.dueToWorkers, s: XLSX_STYLE.POS_MONEY }, { v: "", s: XLSX_STYLE.POS_MONEY },
        { v: totals.dueFromWorkers, s: totals.dueFromWorkers > 0.001 ? XLSX_STYLE.NEG_MONEY : XLSX_STYLE.KPI_MONEY }, { v: "", s: totals.dueFromWorkers > 0.001 ? XLSX_STYLE.NEG_MONEY : XLSX_STYLE.KPI_MONEY },
        { v: totals.advances, s: XLSX_STYLE.KPI_MONEY }, { v: "", s: XLSX_STYLE.KPI_MONEY },
        { v: totals.salaryPaid, s: XLSX_STYLE.KPI_MONEY }, { v: "", s: XLSX_STYLE.KPI_MONEY },
        { v: totals.cafeFundingOutstanding, s: XLSX_STYLE.KPI_MONEY }, { v: "", s: XLSX_STYLE.KPI_MONEY }, { v: "", s: XLSX_STYLE.KPI_MONEY }
      ]
    },
    { height: 12, skipWidth: true, cells: [] },
    { height: 24, mergeFull: true, cells: [{ v: "ملخص حسابات العمال (لكل عامل ورقة تقرير مستقلة في أسفل الملف)", s: XLSX_STYLE.SECTION }] },
    {
      height: 28,
      cells: [
        { v: "اسم العامل", s: XLSX_STYLE.HEADER },
        { v: "الحالة", s: XLSX_STYLE.HEADER },
        { v: "فترة الحساب", s: XLSX_STYLE.HEADER },
        { v: "أيام العمل / الإجازة", s: XLSX_STYLE.HEADER },
        { v: "الراتب الشهري", s: XLSX_STYLE.HEADER },
        { v: "مستحق الفترة", s: XLSX_STYLE.HEADER },
        { v: "رصيد مرحّل", s: XLSX_STYLE.HEADER },
        { v: "السلف", s: XLSX_STYLE.HEADER },
        { v: "خصم مشروبات", s: XLSX_STYLE.HEADER },
        { v: "استلمنا منه", s: XLSX_STYLE.HEADER },
        { v: "رواتب مدفوعة", s: XLSX_STYLE.HEADER },
        { v: "الخلاصة الصافية", s: XLSX_STYLE.HEADER },
        { v: "تمويل متبقٍ له", s: XLSX_STYLE.HEADER }
      ]
    }
  ];

  rows.forEach((row, index) => {
    const alt = index % 2 === 1;
    const textS = alt ? XLSX_STYLE.TEXT_ALT : XLSX_STYLE.TEXT;
    const centerS = alt ? XLSX_STYLE.CENTER_ALT : XLSX_STYLE.CENTER;
    const moneyS = alt ? XLSX_STYLE.MONEY_ALT : XLSX_STYLE.MONEY;
    const dueS = row.due > 0.001 ? XLSX_STYLE.POS_MONEY : row.due < -0.001 ? XLSX_STYLE.NEG_MONEY : XLSX_STYLE.NEUTRAL_TEXT;
    const nameLabel = row.isPartner ? `${row.worker.name} (شريك)` : row.worker.name;
    const daysText = row.leaveDays > 0 ? `${row.payableDays} عمل / ${row.leaveDays} إجازة` : `${row.periodDays} يوم`;

    summaryRows.push({
      height: 23,
      cells: [
        { v: nameLabel, s: textS },
        { v: row.statusText, s: centerS },
        { v: row.periodText, s: centerS },
        { v: daysText, s: centerS },
        { v: row.monthlySalary, s: moneyS },
        { v: row.earnedSalary, s: moneyS },
        { v: row.openingDue, s: moneyS },
        { v: row.advances, s: moneyS },
        { v: row.drinkDeductions, s: moneyS },
        { v: row.paymentIn, s: moneyS },
        { v: row.salaryPaid, s: moneyS },
        { v: row.due, s: dueS },
        { v: row.cafeFundingOutstanding, s: moneyS }
      ]
    });
  });

  summaryRows.push({
    height: 26,
    cells: [
      { v: `الإجمالي (${rows.length} عامل)`, s: XLSX_STYLE.TOTAL_LABEL },
      { v: "", s: XLSX_STYLE.TOTAL_LABEL },
      { v: "", s: XLSX_STYLE.TOTAL_LABEL },
      { v: totals.leaveDays > 0 ? `${totals.leaveDays} يوم إجازة` : "-", s: XLSX_STYLE.TOTAL_LABEL },
      { v: totals.monthlySalary, s: XLSX_STYLE.TOTAL_MONEY },
      { v: totals.earnedSalary, s: XLSX_STYLE.TOTAL_MONEY },
      { v: totals.openingDue, s: XLSX_STYLE.TOTAL_MONEY },
      { v: totals.advances, s: XLSX_STYLE.TOTAL_MONEY },
      { v: totals.drinkDeductions, s: XLSX_STYLE.TOTAL_MONEY },
      { v: totals.paymentIn, s: XLSX_STYLE.TOTAL_MONEY },
      { v: totals.salaryPaid, s: XLSX_STYLE.TOTAL_MONEY },
      { v: totals.netDue, s: XLSX_STYLE.TOTAL_MONEY },
      { v: totals.cafeFundingOutstanding, s: XLSX_STYLE.TOTAL_MONEY }
    ]
  });

  summaryRows.push({ height: 10, skipWidth: true, cells: [] });
  summaryRows.push({
    height: 22,
    mergeFull: true,
    cells: [{ v: "تنظيم الملف: كل موضوع في ورقة مستقلة (السلف والرواتب، المشروبات، الإجازات...) مفصولة بين كل عامل والآخر، بالإضافة إلى ورقة تقرير مستقل لكل عامل باسمه.", s: XLSX_STYLE.NOTE }]
  });

  const sheets = [
    { name: "الملخص العام", rows: summaryRows, colWidths: [20, 15, 23, 18, 14, 14, 13, 13, 14, 14, 14, 16, 15] },
    ...buildWorkersTopicSheets(report)
  ];

  // ورقة تقرير مستقل لكل عامل
  rows.forEach((row) => {
    sheets.push(buildSingleWorkerPersonalXlsxSheet(report, row, `تقرير - ${row.worker.name}`));
  });

  return sheets;
}

function buildSinglePartnerPersonalXlsxSheet(report, row, sheetName) {
  const remS = row.remaining > 0.001 ? XLSX_STYLE.POS_MONEY : row.remaining < -0.001 ? XLSX_STYLE.NEG_MONEY : XLSX_STYLE.NEUTRAL_TEXT;
  const remText = row.remaining > 0.001 ? `له ${money(row.remaining)}` : row.remaining < -0.001 ? `أخذ زيادة ${money(Math.abs(row.remaining))}` : "متسوي";

  const sheetRows = [
    { height: 32, mergeFull: true, cells: [{ v: `${report.businessName} — كشف حساب الشريك: ${row.partner.name}`, s: XLSX_STYLE.TITLE }] },
    { height: 22, mergeFull: true, cells: [{ v: `النسبة: ${quantityText(row.sharePercent)}%  |  حساب العامل: ${row.linkedWorkerName}  |  الفترة: ${report.periodLabel}  |  تاريخ الإصدار: ${report.generatedAt}`, s: XLSX_STYLE.SUBTITLE }] },
    { height: 10, skipWidth: true, cells: [] },
    { height: 24, mergeFull: true, cells: [{ v: "أولاً: ملخص موقف الشريك (ما أدخله / ما أخذه / الرصيد والحصة)", s: XLSX_STYLE.SECTION }] },
    {
      height: 26,
      merges: [[0, 2], [3, 4], [5, 7]],
      cells: [
        { v: "البند", s: XLSX_STYLE.HEADER }, { v: "", s: XLSX_STYLE.HEADER }, { v: "", s: XLSX_STYLE.HEADER },
        { v: "المبلغ", s: XLSX_STYLE.HEADER }, { v: "", s: XLSX_STYLE.HEADER },
        { v: "التصنيف / التوضيح", s: XLSX_STYLE.HEADER }, { v: "", s: XLSX_STYLE.HEADER }, { v: "", s: XLSX_STYLE.HEADER }
      ]
    }
  ];

  const addLine = (label, value, desc, isAlt, valStyle) => {
    const tS = isAlt ? XLSX_STYLE.TEXT_ALT : XLSX_STYLE.TEXT;
    const mS = valStyle != null ? valStyle : (isAlt ? XLSX_STYLE.MONEY_ALT : XLSX_STYLE.MONEY);
    sheetRows.push({
      height: 22,
      merges: [[0, 2], [3, 4], [5, 7]],
      cells: [
        { v: label, s: tS }, { v: "", s: tS }, { v: "", s: tS },
        { v: value, s: mS }, { v: "", s: mS },
        { v: desc, s: tS }, { v: "", s: tS }, { v: "", s: tS }
      ]
    });
  };

  addLine("زيادة رأس مال (خلال الفترة)", row.capitalPeriod, "ما أدخله للكافيه — دائم", false);
  addLine("تمويل مسترد دخل (خلال الفترة)", row.refundableDeposited, "ما أدخله للكافيه — مسترد", true);
  if (row.workerReceipts > 0.001) addLine("دفعات بحساب العامل المرتبط", row.workerReceipts, "ما أدخله عبر حساب العامل", false);
  addLine("إجمالي ما أدخله خلال الفترة", row.paidIn, "رأس مال + تمويل مسترد + دفعات عامل", false, XLSX_STYLE.POS_MONEY);

  addLine("سحب أرباح", row.profitWithdrawals, "ما أخذه من حصته في الأرباح", true);
  addLine("صافي السحب الشخصي", row.personalNet, `سحب ${money(row.personalGross)} − أعاد ${money(row.personalReturned)}`, false);
  addLine("رد تمويل مسترد", row.fundingRefunded, "تمويل أُعيد للشريك (خارج خصم الحصة)", true);
  if (row.workerAdvances > 0.001 || row.workerSalaryPaid > 0.001) {
    addLine("سلف وقبضات راتب (بحساب العامل)", statementCleanNumber(row.workerAdvances + row.workerSalaryPaid), `سلف ${money(row.workerAdvances)} | رواتب ${money(row.workerSalaryPaid)}`, false);
  }
  addLine("إجمالي النقد الذي أخذه بالفترة", row.cashTaken, "مجموع كل ما استلمه نقداً", true, XLSX_STYLE.TOTAL_MONEY);
  if (row.products > 0.001) addLine("مشروبات وأصناف محسوبة على حصته", row.products, "غير نقدية — تُخصم من حصته", false);

  sheetRows.push({ height: 8, skipWidth: true, cells: [] });
  addLine("التمويل المسترد المتبقي له الآن (كل الفترات)", row.currentOutstandingRefundable, "مستحق له خارج الأرباح", false, row.currentOutstandingRefundable > 0.001 ? XLSX_STYLE.POS_MONEY : XLSX_STYLE.MONEY);
  addLine("إجمالي رأس ماله المسجل (كل الفترات)", row.currentTotalCapital, "مساهمات رأس المال التراكمية", true);
  addLine("الحصة المحسوبة للفترة (قبل الخصم)", row.shareAmount, `${quantityText(row.sharePercent)}% — ${report.shareBasisLabel}`, false);
  addLine("إجمالي المخصوم من الحصة (+ مرحل سابق)", statementCleanNumber(row.shareDeductions + row.carryInDebt), `بالفترة ${money(row.shareDeductions)}${row.carryInDebt > 0.001 ? ` + مرحل ${money(row.carryInDebt)}` : ""}`, true);

  sheetRows.push({
    height: 26,
    merges: [[0, 2], [3, 4], [5, 7]],
    cells: [
      { v: "صافي الحصة الآن", s: XLSX_STYLE.TOTAL_LABEL }, { v: "", s: XLSX_STYLE.TOTAL_LABEL }, { v: "", s: XLSX_STYLE.TOTAL_LABEL },
      { v: row.remaining, s: remS }, { v: "", s: remS },
      { v: remText, s: XLSX_STYLE.TOTAL_LABEL }, { v: "", s: XLSX_STYLE.TOTAL_LABEL }, { v: "", s: XLSX_STYLE.TOTAL_LABEL }
    ]
  });

  // كل حركات هذا الشريك مرتبة بالتاريخ
  const combined = [
    ...row.fundingItems,
    ...row.withdrawalItems,
    ...row.workerActivityItems
  ].sort((a, b) => a.sortTime - b.sortTime);

  sheetRows.push({ height: 12, skipWidth: true, cells: [] });
  sheetRows.push({ height: 24, mergeFull: true, cells: [{ v: `ثانياً: سجل جميع حركات ${row.partner.name} (${combined.length} حركة)`, s: XLSX_STYLE.SECTION }] });
  sheetRows.push({
    height: 27,
    cells: [
      { v: "التاريخ", s: XLSX_STYLE.HEADER },
      { v: "الموضوع", s: XLSX_STYLE.HEADER },
      { v: "نوع الحركة", s: XLSX_STYLE.HEADER },
      { v: "الاتجاه", s: XLSX_STYLE.HEADER },
      { v: "طريقة الدفع", s: XLSX_STYLE.HEADER },
      { v: "المبلغ", s: XLSX_STYLE.HEADER },
      { v: "ملاحظة", s: XLSX_STYLE.HEADER },
      { v: "", s: XLSX_STYLE.HEADER }
    ]
  });

  if (combined.length) {
    let sumAmt = 0;
    combined.forEach((item, idx) => {
      sumAmt += item.amount;
      const alt = idx % 2 === 1;
      const tS = alt ? XLSX_STYLE.TEXT_ALT : XLSX_STYLE.TEXT;
      const cS = alt ? XLSX_STYLE.CENTER_ALT : XLSX_STYLE.CENTER;
      const mS = alt ? XLSX_STYLE.MONEY_ALT : XLSX_STYLE.MONEY;
      const dS = item.direction.includes("داخل") ? XLSX_STYLE.POS_TEXT : item.direction.includes("خارج") ? XLSX_STYLE.NEG_TEXT : cS;
      sheetRows.push({
        height: 22,
        merges: [[6, 7]],
        cells: [
          { v: item.dateText, s: cS },
          { v: item.section, s: cS },
          { v: item.typeLabel, s: tS },
          { v: item.direction, s: dS },
          { v: item.method, s: cS },
          { v: item.amount, s: mS },
          { v: item.note || "-", s: tS },
          { v: "", s: tS }
        ]
      });
    });
    sheetRows.push({
      height: 25,
      merges: [[6, 7]],
      cells: [
        { v: `إجمالي الحركات (${combined.length})`, s: XLSX_STYLE.TOTAL_LABEL },
        { v: "", s: XLSX_STYLE.TOTAL_LABEL },
        { v: "", s: XLSX_STYLE.TOTAL_LABEL },
        { v: "", s: XLSX_STYLE.TOTAL_LABEL },
        { v: "", s: XLSX_STYLE.TOTAL_LABEL },
        { v: statementCleanNumber(sumAmt), s: XLSX_STYLE.TOTAL_MONEY },
        { v: "", s: XLSX_STYLE.TOTAL_LABEL },
        { v: "", s: XLSX_STYLE.TOTAL_LABEL }
      ]
    });
  } else {
    sheetRows.push({
      height: 24,
      mergeFull: true,
      cells: [{ v: "لا توجد حركات مسجلة لهذا الشريك خلال الفترة المختارة.", s: XLSX_STYLE.NEUTRAL_TEXT }]
    });
  }

  return {
    name: sheetName,
    rows: sheetRows,
    colWidths: [17, 18, 26, 18, 13, 15, 18, 14]
  };
}

function buildPartnersTopicSheets(report) {
  const isSingle = report.scope === "single" && report.rows.length === 1;
  const sheets = [];

  // ورقة موضوع: التمويل ورأس المال (مفصولة بين كل شريك والآخر)
  const fundingRows = [
    { height: 32, mergeFull: true, cells: [{ v: `${report.businessName} — موضوع: التمويل ورأس المال للشركاء`, s: XLSX_STYLE.TITLE }] },
    { height: 22, mergeFull: true, cells: [{ v: `النطاق: ${report.scopeLabel}  |  الفترة: ${report.periodLabel}`, s: XLSX_STYLE.SUBTITLE }] },
    { height: 10, skipWidth: true, cells: [] }
  ];

  report.rows.forEach((row, pIdx) => {
    if (!isSingle) {
      if (pIdx > 0) fundingRows.push({ height: 10, skipWidth: true, cells: [] });
      fundingRows.push({
        height: 24,
        mergeFull: true,
        cells: [{ v: `الشريك: ${row.partner.name} (${quantityText(row.sharePercent)}%)  —  تمويل مسترد متبقٍ له الآن: ${money(row.currentOutstandingRefundable)}  |  إجمالي رأس المال: ${money(row.currentTotalCapital)}`, s: XLSX_STYLE.SECTION }]
      });
    }
    fundingRows.push({
      height: 26,
      cells: [
        { v: "التاريخ", s: XLSX_STYLE.HEADER },
        { v: "الشريك", s: XLSX_STYLE.HEADER },
        { v: "نوع الحركة", s: XLSX_STYLE.HEADER },
        { v: "الاتجاه", s: XLSX_STYLE.HEADER },
        { v: "طريقة الدفع", s: XLSX_STYLE.HEADER },
        { v: "المبلغ", s: XLSX_STYLE.HEADER },
        { v: "رصيد التمويل المسترد بالفترة", s: XLSX_STYLE.HEADER },
        { v: "ملاحظة", s: XLSX_STYLE.HEADER }
      ]
    });

    if (row.fundingItems.length) {
      row.fundingItems.forEach((item, idx) => {
        const alt = idx % 2 === 1;
        const tS = alt ? XLSX_STYLE.TEXT_ALT : XLSX_STYLE.TEXT;
        const cS = alt ? XLSX_STYLE.CENTER_ALT : XLSX_STYLE.CENTER;
        const mS = alt ? XLSX_STYLE.MONEY_ALT : XLSX_STYLE.MONEY;
        fundingRows.push({
          height: 22,
          cells: [
            { v: item.dateText, s: cS },
            { v: item.partnerName, s: tS },
            { v: item.typeLabel, s: tS },
            { v: item.direction, s: item.direction.includes("داخل") ? XLSX_STYLE.POS_TEXT : XLSX_STYLE.NEG_TEXT },
            { v: item.method, s: cS },
            { v: item.amount, s: mS },
            { v: item.runningRefundable == null ? "رأس مال دائم" : item.runningRefundable, s: item.runningRefundable == null ? cS : XLSX_STYLE.POS_MONEY },
            { v: item.note || "-", s: tS }
          ]
        });
      });
      fundingRows.push({
        height: 24,
        cells: [
          { v: `ملخص ${row.partner.name}`, s: XLSX_STYLE.TOTAL_LABEL },
          { v: `${row.fundingItems.length} حركة`, s: XLSX_STYLE.TOTAL_LABEL },
          { v: `رأس مال: ${money(row.capitalPeriod)} | مسترد دخل: ${money(row.refundableDeposited)}`, s: XLSX_STYLE.TOTAL_LABEL },
          { v: `رد تمويل: ${money(row.fundingRefunded)}`, s: XLSX_STYLE.TOTAL_LABEL },
          { v: "", s: XLSX_STYLE.TOTAL_LABEL },
          { v: statementCleanNumber(row.capitalPeriod + row.refundableDeposited), s: XLSX_STYLE.TOTAL_MONEY },
          { v: row.currentOutstandingRefundable, s: XLSX_STYLE.POS_MONEY },
          { v: "المتبقي المسترد حالياً", s: XLSX_STYLE.TOTAL_LABEL }
        ]
      });
    } else {
      fundingRows.push({
        height: 23,
        mergeFull: true,
        cells: [{ v: `لا توجد حركات تمويل أو رأس مال لـ ${row.partner.name} ضمن الفترة المختارة.`, s: XLSX_STYLE.NEUTRAL_TEXT }]
      });
    }
  });
  sheets.push({ name: "التمويل ورأس المال", rows: fundingRows, colWidths: [17, 18, 22, 16, 13, 14, 22, 24] });

  // ورقة موضوع: السحوبات (مفصولة بين كل شريك والآخر)
  const withdrawalRows = [
    { height: 32, mergeFull: true, cells: [{ v: `${report.businessName} — موضوع: سحوبات الشركاء (أرباح وشخصي)`, s: XLSX_STYLE.TITLE }] },
    { height: 22, mergeFull: true, cells: [{ v: `النطاق: ${report.scopeLabel}  |  الفترة: ${report.periodLabel}`, s: XLSX_STYLE.SUBTITLE }] },
    { height: 10, skipWidth: true, cells: [] }
  ];

  report.rows.forEach((row, pIdx) => {
    if (!isSingle) {
      if (pIdx > 0) withdrawalRows.push({ height: 10, skipWidth: true, cells: [] });
      withdrawalRows.push({
        height: 24,
        mergeFull: true,
        cells: [{ v: `الشريك: ${row.partner.name}  —  سحب أرباح: ${money(row.profitWithdrawals)}  |  صافي سحب شخصي: ${money(row.personalNet)}`, s: XLSX_STYLE.SECTION }]
      });
    }
    withdrawalRows.push({
      height: 26,
      cells: [
        { v: "التاريخ", s: XLSX_STYLE.HEADER },
        { v: "الشريك", s: XLSX_STYLE.HEADER },
        { v: "نوع السحب", s: XLSX_STYLE.HEADER },
        { v: "الاتجاه", s: XLSX_STYLE.HEADER },
        { v: "طريقة الدفع", s: XLSX_STYLE.HEADER },
        { v: "المبلغ", s: XLSX_STYLE.HEADER },
        { v: "صافي السحوبات التراكمي", s: XLSX_STYLE.HEADER },
        { v: "ملاحظة", s: XLSX_STYLE.HEADER }
      ]
    });

    if (row.withdrawalItems.length) {
      row.withdrawalItems.forEach((item, idx) => {
        const alt = idx % 2 === 1;
        const tS = alt ? XLSX_STYLE.TEXT_ALT : XLSX_STYLE.TEXT;
        const cS = alt ? XLSX_STYLE.CENTER_ALT : XLSX_STYLE.CENTER;
        const mS = alt ? XLSX_STYLE.MONEY_ALT : XLSX_STYLE.MONEY;
        withdrawalRows.push({
          height: 22,
          cells: [
            { v: item.dateText, s: cS },
            { v: item.partnerName, s: tS },
            { v: item.typeLabel, s: tS },
            { v: item.direction, s: item.delta < 0 ? XLSX_STYLE.POS_TEXT : XLSX_STYLE.NEG_TEXT },
            { v: item.method, s: cS },
            { v: item.amount, s: mS },
            { v: item.runningWithdrawNet, s: mS },
            { v: item.note || "-", s: tS }
          ]
        });
      });
      withdrawalRows.push({
        height: 24,
        cells: [
          { v: `إجمالي سحوبات ${row.partner.name}`, s: XLSX_STYLE.TOTAL_LABEL },
          { v: `${row.withdrawalItems.length} حركة`, s: XLSX_STYLE.TOTAL_LABEL },
          { v: `أرباح: ${money(row.profitWithdrawals)}`, s: XLSX_STYLE.TOTAL_LABEL },
          { v: `شخصي صافي: ${money(row.personalNet)}`, s: XLSX_STYLE.TOTAL_LABEL },
          { v: "", s: XLSX_STYLE.TOTAL_LABEL },
          { v: statementCleanNumber(row.profitWithdrawals + row.personalNet), s: XLSX_STYLE.TOTAL_MONEY },
          { v: statementCleanNumber(row.profitWithdrawals + row.personalNet), s: XLSX_STYLE.TOTAL_MONEY },
          { v: "", s: XLSX_STYLE.TOTAL_LABEL }
        ]
      });
    } else {
      withdrawalRows.push({
        height: 23,
        mergeFull: true,
        cells: [{ v: `لا توجد سحوبات مسجلة لـ ${row.partner.name} ضمن الفترة المختارة.`, s: XLSX_STYLE.NEUTRAL_TEXT }]
      });
    }
  });
  sheets.push({ name: "السحوبات", rows: withdrawalRows, colWidths: [17, 18, 22, 18, 13, 14, 19, 24] });

  // ورقة موضوع: حركات العامل المرتبط والمشروبات (تظهر عند وجود ربط أو حركات)
  if (report.hasAnyWorkerActivity) {
    const workerActRows = [
      { height: 32, mergeFull: true, cells: [{ v: `${report.businessName} — موضوع: حركات العامل والمشروبات للشركاء`, s: XLSX_STYLE.TITLE }] },
      { height: 22, mergeFull: true, cells: [{ v: `النطاق: ${report.scopeLabel}  |  الفترة: ${report.periodLabel}`, s: XLSX_STYLE.SUBTITLE }] },
      { height: 10, skipWidth: true, cells: [] }
    ];

    report.rows.filter((r) => isSingle || r.partner.workerId || r.workerActivityItems.length > 0).forEach((row, pIdx) => {
      if (!isSingle) {
        if (pIdx > 0) workerActRows.push({ height: 10, skipWidth: true, cells: [] });
        workerActRows.push({
          height: 24,
          mergeFull: true,
          cells: [{ v: `الشريك: ${row.partner.name} (العامل: ${row.linkedWorkerName})  —  سلف: ${money(row.workerAdvances)}  |  مشروبات على الحصة: ${money(row.products)}`, s: XLSX_STYLE.SECTION }]
        });
      }
      workerActRows.push({
        height: 26,
        cells: [
          { v: "التاريخ", s: XLSX_STYLE.HEADER },
          { v: "الشريك", s: XLSX_STYLE.HEADER },
          { v: "القسم", s: XLSX_STYLE.HEADER },
          { v: "البيان", s: XLSX_STYLE.HEADER },
          { v: "الاتجاه", s: XLSX_STYLE.HEADER },
          { v: "طريقة الدفع", s: XLSX_STYLE.HEADER },
          { v: "المبلغ", s: XLSX_STYLE.HEADER },
          { v: "ملاحظة", s: XLSX_STYLE.HEADER }
        ]
      });

      if (row.workerActivityItems.length) {
        let sumAct = 0;
        row.workerActivityItems.forEach((item, idx) => {
          sumAct += item.amount;
          const alt = idx % 2 === 1;
          const tS = alt ? XLSX_STYLE.TEXT_ALT : XLSX_STYLE.TEXT;
          const cS = alt ? XLSX_STYLE.CENTER_ALT : XLSX_STYLE.CENTER;
          const mS = alt ? XLSX_STYLE.MONEY_ALT : XLSX_STYLE.MONEY;
          workerActRows.push({
            height: 22,
            cells: [
              { v: item.dateText, s: cS },
              { v: item.partnerName, s: tS },
              { v: item.section, s: cS },
              { v: item.typeLabel, s: tS },
              { v: item.direction, s: cS },
              { v: item.method, s: cS },
              { v: item.amount, s: mS },
              { v: item.note || "-", s: tS }
            ]
          });
        });
        workerActRows.push({
          height: 24,
          cells: [
            { v: `إجمالي ${row.partner.name}`, s: XLSX_STYLE.TOTAL_LABEL },
            { v: `${row.workerActivityItems.length} حركة`, s: XLSX_STYLE.TOTAL_LABEL },
            { v: "", s: XLSX_STYLE.TOTAL_LABEL },
            { v: "", s: XLSX_STYLE.TOTAL_LABEL },
            { v: "", s: XLSX_STYLE.TOTAL_LABEL },
            { v: "", s: XLSX_STYLE.TOTAL_LABEL },
            { v: statementCleanNumber(sumAct), s: XLSX_STYLE.TOTAL_MONEY },
            { v: "", s: XLSX_STYLE.TOTAL_LABEL }
          ]
        });
      } else {
        workerActRows.push({
          height: 23,
          mergeFull: true,
          cells: [{ v: `لا توجد حركات عامل أو مشروبات لـ ${row.partner.name} ضمن الفترة المختارة.`, s: XLSX_STYLE.NEUTRAL_TEXT }]
        });
      }
    });
    sheets.push({ name: "حركات العامل والمشروبات", rows: workerActRows, colWidths: [17, 18, 17, 26, 16, 13, 14, 22] });
  }

  return sheets;
}

function buildPartnersXlsxSheets(report) {
  // عند اختيار شريك محدد: ورقة ملخص الشريك + كل موضوع في ورقة مستقلة
  if (report.scope === "single" && report.rows.length === 1) {
    const row = report.rows[0];
    return [
      buildSinglePartnerPersonalXlsxSheet(report, row, "ملخص الشريك"),
      ...buildPartnersTopicSheets(report)
    ];
  }

  // عند اختيار جميع الشركاء: الملخص العام + أوراق المواضيع مفصولة بين كل شريك والآخر + ورقة تقرير مستقلة لكل شريك
  const { totals, rows } = report;
  const summaryRows = [
    { height: 32, mergeFull: true, cells: [{ v: `${report.businessName} — ${report.title} (الملخص العام)`, s: XLSX_STYLE.TITLE }] },
    { height: 22, mergeFull: true, cells: [{ v: `النطاق: ${report.scopeLabel}  |  الفترة: ${report.periodLabel}  |  تاريخ الإصدار: ${report.generatedAt}`, s: XLSX_STYLE.SUBTITLE }] },
    { height: 10, skipWidth: true, cells: [] },
    {
      height: 22,
      skipWidth: true,
      merges: [[0, 1], [2, 3], [4, 5], [6, 7], [8, 9], [10, 12]],
      cells: [
        { v: "تمويل مسترد متبقٍ لهم (الكل)", s: XLSX_STYLE.KPI_LABEL }, { v: "", s: XLSX_STYLE.KPI_LABEL },
        { v: "إجمالي رأس المال (الكل)", s: XLSX_STYLE.KPI_LABEL }, { v: "", s: XLSX_STYLE.KPI_LABEL },
        { v: "سحوبات الأرباح (بالفترة)", s: XLSX_STYLE.KPI_LABEL }, { v: "", s: XLSX_STYLE.KPI_LABEL },
        { v: "صافي السحب الشخصي", s: XLSX_STYLE.KPI_LABEL }, { v: "", s: XLSX_STYLE.KPI_LABEL },
        { v: "إجمالي النقد الذي أخذوه", s: XLSX_STYLE.KPI_LABEL }, { v: "", s: XLSX_STYLE.KPI_LABEL },
        { v: "إجمالي ما أدخلوه بالفترة", s: XLSX_STYLE.KPI_LABEL }, { v: "", s: XLSX_STYLE.KPI_LABEL }, { v: "", s: XLSX_STYLE.KPI_LABEL }
      ]
    },
    {
      height: 26,
      skipWidth: true,
      merges: [[0, 1], [2, 3], [4, 5], [6, 7], [8, 9], [10, 12]],
      cells: [
        { v: totals.currentOutstandingRefundable, s: XLSX_STYLE.POS_MONEY }, { v: "", s: XLSX_STYLE.POS_MONEY },
        { v: totals.currentTotalCapital, s: XLSX_STYLE.KPI_MONEY }, { v: "", s: XLSX_STYLE.KPI_MONEY },
        { v: totals.profitWithdrawals, s: XLSX_STYLE.KPI_MONEY }, { v: "", s: XLSX_STYLE.KPI_MONEY },
        { v: totals.personalNet, s: totals.personalNet > 0.001 ? XLSX_STYLE.NEG_MONEY : XLSX_STYLE.KPI_MONEY }, { v: "", s: totals.personalNet > 0.001 ? XLSX_STYLE.NEG_MONEY : XLSX_STYLE.KPI_MONEY },
        { v: totals.cashTaken, s: XLSX_STYLE.KPI_MONEY }, { v: "", s: XLSX_STYLE.KPI_MONEY },
        { v: totals.paidIn, s: XLSX_STYLE.POS_MONEY }, { v: "", s: XLSX_STYLE.POS_MONEY }, { v: "", s: XLSX_STYLE.POS_MONEY }
      ]
    },
    { height: 12, skipWidth: true, cells: [] },
    { height: 24, mergeFull: true, cells: [{ v: "ملخص حسابات الشركاء (لكل شريك ورقة تقرير مستقلة في أسفل الملف)", s: XLSX_STYLE.SECTION }] },
    {
      height: 28,
      cells: [
        { v: "اسم الشريك", s: XLSX_STYLE.HEADER },
        { v: "النسبة %", s: XLSX_STYLE.HEADER },
        { v: "رأس مال بالفترة", s: XLSX_STYLE.HEADER },
        { v: "تمويل مسترد دخل", s: XLSX_STYLE.HEADER },
        { v: "رد تمويل", s: XLSX_STYLE.HEADER },
        { v: "تمويل متبقٍ له الآن", s: XLSX_STYLE.HEADER },
        { v: "سحب أرباح", s: XLSX_STYLE.HEADER },
        { v: "صافي سحب شخصي", s: XLSX_STYLE.HEADER },
        { v: "سلف ومنتجات عامل", s: XLSX_STYLE.HEADER },
        { v: "إجمالي النقد المأخوذ", s: XLSX_STYLE.HEADER },
        { v: "الحصة قبل الخصم", s: XLSX_STYLE.HEADER },
        { v: "المخصوم من الحصة", s: XLSX_STYLE.HEADER },
        { v: "صافي الحصة (متبقي / زيادة)", s: XLSX_STYLE.HEADER }
      ]
    }
  ];

  rows.forEach((row, index) => {
    const alt = index % 2 === 1;
    const textS = alt ? XLSX_STYLE.TEXT_ALT : XLSX_STYLE.TEXT;
    const pctS = alt ? XLSX_STYLE.PERCENT_ALT : XLSX_STYLE.PERCENT;
    const moneyS = alt ? XLSX_STYLE.MONEY_ALT : XLSX_STYLE.MONEY;
    const remS = row.remaining > 0.001 ? XLSX_STYLE.POS_MONEY : row.remaining < -0.001 ? XLSX_STYLE.NEG_MONEY : XLSX_STYLE.NEUTRAL_TEXT;

    summaryRows.push({
      height: 23,
      cells: [
        { v: row.partner.name, s: textS },
        { v: row.sharePercent, s: pctS },
        { v: row.capitalPeriod, s: moneyS },
        { v: row.refundableDeposited, s: moneyS },
        { v: row.fundingRefunded, s: moneyS },
        { v: row.currentOutstandingRefundable, s: row.currentOutstandingRefundable > 0.001 ? XLSX_STYLE.POS_MONEY : moneyS },
        { v: row.profitWithdrawals, s: moneyS },
        { v: row.personalNet, s: moneyS },
        { v: statementCleanNumber(row.workerAdvances + row.products), s: moneyS },
        { v: row.cashTaken, s: moneyS },
        { v: row.shareAmount, s: moneyS },
        { v: statementCleanNumber(row.shareDeductions + row.carryInDebt), s: moneyS },
        { v: row.remaining, s: remS }
      ]
    });
  });

  summaryRows.push({
    height: 26,
    cells: [
      { v: `الإجمالي (${rows.length} شريك)`, s: XLSX_STYLE.TOTAL_LABEL },
      { v: `${quantityText(totals.sharePercent)}%`, s: XLSX_STYLE.TOTAL_LABEL },
      { v: totals.capitalPeriod, s: XLSX_STYLE.TOTAL_MONEY },
      { v: totals.refundableDeposited, s: XLSX_STYLE.TOTAL_MONEY },
      { v: totals.fundingRefunded, s: XLSX_STYLE.TOTAL_MONEY },
      { v: totals.currentOutstandingRefundable, s: XLSX_STYLE.TOTAL_MONEY },
      { v: totals.profitWithdrawals, s: XLSX_STYLE.TOTAL_MONEY },
      { v: totals.personalNet, s: XLSX_STYLE.TOTAL_MONEY },
      { v: statementCleanNumber(totals.workerAdvances + totals.products), s: XLSX_STYLE.TOTAL_MONEY },
      { v: totals.cashTaken, s: XLSX_STYLE.TOTAL_MONEY },
      { v: totals.shareAmount, s: XLSX_STYLE.TOTAL_MONEY },
      { v: statementCleanNumber(totals.shareDeductions + totals.carryInDebt), s: XLSX_STYLE.TOTAL_MONEY },
      { v: totals.remaining, s: XLSX_STYLE.TOTAL_MONEY }
    ]
  });

  summaryRows.push({ height: 10, skipWidth: true, cells: [] });
  summaryRows.push({
    height: 22,
    mergeFull: true,
    cells: [{ v: `أساس حساب الحصص: ${report.shareBasisLabel}. تنظيم الملف: كل موضوع في ورقة مستقلة (التمويل ورأس المال، السحوبات...) مفصولة بين كل شريك والآخر، بالإضافة إلى ورقة تقرير مستقل لكل شريك باسمه.`, s: XLSX_STYLE.NOTE }]
  });
  if (report.unassignedWithdrawals > 0.001 || report.unassignedFunding > 0.001) {
    summaryRows.push({
      height: 22,
      mergeFull: true,
      cells: [{ v: `تنبيه: توجد حركات غير منسوبة لشريك — سحوبات: ${money(report.unassignedWithdrawals)} | تمويل: ${money(report.unassignedFunding)}.`, s: XLSX_STYLE.NEG_TEXT }]
    });
  }

  const sheets = [
    { name: "الملخص العام", rows: summaryRows, colWidths: [18, 11, 14, 15, 13, 16, 13, 15, 16, 16, 15, 15, 18] },
    ...buildPartnersTopicSheets(report)
  ];

  // ورقة تقرير مستقل لكل شريك
  rows.forEach((row) => {
    sheets.push(buildSinglePartnerPersonalXlsxSheet(report, row, `تقرير - ${row.partner.name}`));
  });

  return sheets;
}

// ─── 4. بناء مستند PDF احترافي: صفحة وتقرير مستقل لكل شخص مع فصل كامل ───

function buildStatementPdfCss() {
  return `
    @page { size: A4 landscape; margin: 11mm 10mm; }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      padding: 0;
      font-family: "Tajawal", "Segoe UI", Tahoma, Arial, sans-serif;
      color: #0f172a;
      background: #ffffff;
      direction: rtl;
      font-size: 11.5px;
      line-height: 1.5;
      -webkit-print-color-adjust: exact;
      print-color-adjust: exact;
    }
    .stmt-doc { width: 100%; }
    .stmt-person-page { width: 100%; }
    .stmt-page-break { page-break-before: always; break-before: page; }
    .stmt-header {
      background: linear-gradient(135deg, #0f6b6e 0%, #0d5257 100%);
      color: #ffffff;
      padding: 15px 18px;
      border-radius: 10px;
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 16px;
      margin-bottom: 13px;
    }
    .stmt-header.is-partner {
      background: linear-gradient(135deg, #1b4d5c 0%, #0f3a47 100%);
    }
    .stmt-header h1 { margin: 0 0 3px; font-size: 19px; font-weight: 800; }
    .stmt-header .stmt-biz { font-size: 11.5px; opacity: 0.9; font-weight: 600; }
    .stmt-header .stmt-meta {
      text-align: left;
      font-size: 11px;
      background: rgba(255, 255, 255, 0.14);
      padding: 8px 12px;
      border-radius: 8px;
      line-height: 1.6;
    }
    .stmt-kpis {
      display: grid;
      grid-template-columns: repeat(6, minmax(0, 1fr));
      gap: 8px;
      margin-bottom: 14px;
    }
    .stmt-kpis.is-five { grid-template-columns: repeat(5, minmax(0, 1fr)); }
    .stmt-kpis.is-four { grid-template-columns: repeat(4, minmax(0, 1fr)); }
    .stmt-kpi {
      background: #f8fafc;
      border: 1px solid #cbd5e1;
      border-top: 3px solid #0f6b6e;
      border-radius: 8px;
      padding: 8px 10px;
      text-align: center;
    }
    .stmt-kpi.is-pos { border-top-color: #15803d; background: #f0fdf4; }
    .stmt-kpi.is-neg { border-top-color: #b91c1c; background: #fef2f2; }
    .stmt-kpi span { display: block; font-size: 10px; color: #475569; margin-bottom: 2px; font-weight: 600; }
    .stmt-kpi strong { display: block; font-size: 13.5px; font-weight: 800; color: #0f172a; font-variant-numeric: tabular-nums; direction: ltr; unicode-bidi: isolate; }
    .stmt-kpi.is-text strong { direction: rtl; }
    .stmt-kpi.is-pos strong { color: #166534; }
    .stmt-kpi.is-neg strong { color: #991b1b; }
    .stmt-equation-grid {
      display: grid;
      grid-template-columns: repeat(3, minmax(0, 1fr));
      gap: 10px;
      margin-bottom: 12px;
    }
    .stmt-box {
      border: 1px solid #cbd5e1;
      border-radius: 8px;
      overflow: hidden;
      background: #ffffff;
    }
    .stmt-box h3 {
      margin: 0;
      padding: 7px 10px;
      font-size: 11.5px;
      font-weight: 800;
      background: #e6f4f3;
      color: #0f5156;
      border-bottom: 1px solid #cbd5e1;
    }
    .stmt-box-rows { padding: 6px 10px; }
    .stmt-box-line {
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 8px;
      padding: 4px 0;
      border-bottom: 1px dashed #e2e8f0;
      font-size: 11px;
    }
    .stmt-box-line:last-child { border-bottom: none; }
    .stmt-box-line.is-bold { font-weight: 800; border-top: 1.5px solid #0f6b6e; margin-top: 3px; padding-top: 6px; }
    .stmt-box-line b { font-variant-numeric: tabular-nums; direction: ltr; unicode-bidi: isolate; }
    .stmt-box-line b.is-pos { color: #166534; }
    .stmt-box-line b.is-neg { color: #991b1b; }
    .stmt-section-title {
      font-size: 13px;
      font-weight: 800;
      color: #0f5156;
      margin: 12px 0 7px;
      padding: 5px 10px;
      background: #e6f4f3;
      border-right: 4px solid #0f6b6e;
      border-radius: 4px;
      break-after: avoid;
    }
    table.stmt-table {
      width: 100%;
      border-collapse: collapse;
      margin-bottom: 10px;
      font-size: 10.5px;
    }
    table.stmt-table thead { display: table-header-group; }
    table.stmt-table tr { break-inside: avoid; }
    table.stmt-table th {
      background: #0f6b6e;
      color: #ffffff;
      font-weight: 700;
      padding: 6px 6px;
      border: 1px solid #0a4d50;
      text-align: center;
      white-space: nowrap;
    }
    table.stmt-table td {
      padding: 5.5px 6px;
      border: 1px solid #cbd5e1;
      text-align: center;
      vertical-align: middle;
      font-variant-numeric: tabular-nums;
    }
    table.stmt-table td.is-right { text-align: right; }
    table.stmt-table td.is-num { direction: ltr; unicode-bidi: isolate; }
    table.stmt-table tbody tr:nth-child(even) { background: #f8fafc; }
    table.stmt-table tr.stmt-total-row td {
      background: #e2f2f1 !important;
      font-weight: 800;
      color: #0f172a;
      border-top: 2px solid #0f6b6e;
      border-bottom: 2px solid #0f6b6e;
    }
    table.stmt-table tr.stmt-base-row td {
      background: #f1f5f9 !important;
      font-weight: 700;
    }
    .stmt-badge {
      display: inline-block;
      padding: 2px 7px;
      border-radius: 999px;
      font-weight: 700;
      font-size: 10px;
      white-space: nowrap;
    }
    .stmt-badge.is-pos { background: #dcfce7; color: #166534; }
    .stmt-badge.is-neg { background: #fee2e2; color: #991b1b; }
    .stmt-badge.is-neutral { background: #e2e8f0; color: #334155; }
    .stmt-note {
      font-size: 10.5px;
      color: #475569;
      background: #f8fafc;
      border: 1px dashed #cbd5e1;
      border-radius: 6px;
      padding: 7px 11px;
      margin: 7px 0 10px;
    }
    .stmt-warn {
      font-size: 10.5px;
      color: #991b1b;
      background: #fef2f2;
      border: 1px solid #fecaca;
      border-radius: 6px;
      padding: 7px 11px;
      margin: 7px 0 10px;
      font-weight: 700;
    }
    .stmt-empty {
      text-align: center;
      color: #64748b;
      padding: 12px;
      border: 1px solid #e2e8f0;
      border-radius: 8px;
      background: #f8fafc;
      font-size: 11px;
      margin-bottom: 8px;
    }
    .stmt-signatures {
      margin-top: 18px;
      padding-top: 10px;
      border-top: 1px solid #cbd5e1;
      display: grid;
      grid-template-columns: repeat(3, 1fr);
      gap: 20px;
      break-inside: avoid;
      font-size: 11px;
      color: #334155;
    }
    .stmt-signatures div { text-align: center; }
    .stmt-signatures span { display: block; margin-bottom: 22px; font-weight: 700; }
    .stmt-signatures i { display: block; border-bottom: 1px solid #94a3b8; width: 80%; margin: 0 auto; }
  `;
}

function buildSingleWorkerPdfSectionHtml(report, row, startOnNewPage) {
  const daysText = row.leaveDays > 0 ? `${row.payableDays} يوم عمل / ${row.leaveDays} إجازة` : `${row.periodDays} يوم`;
  const dueClass = row.due > 0.001 ? "is-pos" : row.due < -0.001 ? "is-neg" : "";

  const salaryRowsHtml = row.salaryStatementLines.map((item) => {
    const deltaSign = item.delta >= 0 ? "+" : "−";
    const deltaClass = item.delta >= 0 ? "is-pos" : "is-neg";
    const balClass = item.balanceAfter > 0.001 ? "is-pos" : item.balanceAfter < -0.001 ? "is-neg" : "is-neutral";
    return `
      <tr>
        <td>${escapeHtml(item.dateText)}</td>
        <td>${escapeHtml(item.section)}</td>
        <td class="is-right"><strong>${escapeHtml(item.typeLabel)}</strong></td>
        <td>${escapeHtml(item.method)}</td>
        <td class="is-num">${money(item.amount)}</td>
        <td><span class="stmt-badge ${deltaClass}">${deltaSign} ${money(Math.abs(item.delta))}</span></td>
        <td><span class="stmt-badge ${balClass}">${escapeHtml(workerBalanceText(item.balanceAfter))}</span></td>
        <td class="is-right">${escapeHtml(item.note || "-")}</td>
      </tr>`;
  }).join("");

  const otherDrinks = row.drinks.filter((d) => !d.affectsSalary);
  const drinksRowsHtml = row.drinks.map((item) => `
    <tr>
      <td>${escapeHtml(item.dateText)}</td>
      <td class="is-right"><strong>${escapeHtml(item.itemDesc)}</strong></td>
      <td><span class="stmt-badge ${item.affectsSalary ? "is-neg" : "is-neutral"}">${escapeHtml(item.direction)}</span></td>
      <td>${escapeHtml(item.method)}</td>
      <td class="is-num"><strong>${money(item.amount)}</strong></td>
      <td class="is-right">${escapeHtml(item.note || "-")}</td>
    </tr>`).join("");

  const leavesRowsHtml = row.leaves.map((item) => `
    <tr>
      <td>${escapeHtml(item.from)}</td>
      <td>${escapeHtml(item.to)}</td>
      <td><strong>${quantityText(item.days)} يوم</strong></td>
      <td class="is-right">${escapeHtml(item.note || "-")}</td>
    </tr>`).join("");

  const fundingRowsHtml = row.fundingTx.map((item) => `
    <tr>
      <td>${escapeHtml(item.dateText)}</td>
      <td class="is-right"><strong>${escapeHtml(item.typeLabel)}</strong></td>
      <td><span class="stmt-badge ${item.delta >= 0 ? "is-pos" : "is-neg"}">${escapeHtml(item.direction)}</span></td>
      <td>${escapeHtml(item.method)}</td>
      <td class="is-num"><strong>${money(item.amount)}</strong></td>
      <td class="is-num">${money(item.balanceAfter)}</td>
      <td class="is-right">${escapeHtml(item.note || "-")}</td>
    </tr>`).join("");

  return `
    <section class="stmt-person-page ${startOnNewPage ? "stmt-page-break" : ""}">
      <header class="stmt-header">
        <div>
          <div class="stmt-biz">${escapeHtml(report.businessName)} · تقرير عامل مستقل</div>
          <h1>كشف حساب العامل: ${escapeHtml(row.worker.name)}${row.isPartner ? " (شريك)" : ""}</h1>
        </div>
        <div class="stmt-meta">
          <div><strong>الفترة:</strong> ${escapeHtml(row.periodText)} (${escapeHtml(daysText)})</div>
          <div><strong>الحالة:</strong> ${escapeHtml(row.statusText)}${row.worker.phone ? ` · <strong>الجوال:</strong> ${escapeHtml(row.worker.phone)}` : ""}</div>
          <div><strong>تاريخ الإصدار:</strong> ${escapeHtml(report.generatedAt)}</div>
        </div>
      </header>

      <section class="stmt-kpis">
        <article class="stmt-kpi"><span>الراتب الشهري</span><strong>${money(row.monthlySalary)}</strong></article>
        <article class="stmt-kpi"><span>مستحق الفترة</span><strong>${money(row.earnedSalary)}</strong></article>
        <article class="stmt-kpi"><span>السلف المعطاة</span><strong>${money(row.advances)}</strong></article>
        <article class="stmt-kpi"><span>خصم مشروبات</span><strong>${money(row.drinkDeductions)}</strong></article>
        <article class="stmt-kpi"><span>رواتب مدفوعة</span><strong>${money(row.salaryPaid)}</strong></article>
        <article class="stmt-kpi is-text ${dueClass}"><span>الخلاصة الصافية الآن</span><strong>${escapeHtml(row.dueText)}</strong></article>
      </section>

      <div class="stmt-equation-grid">
        <section class="stmt-box">
          <h3>ما له (+)</h3>
          <div class="stmt-box-rows">
            <div class="stmt-box-line"><span>مستحق أيام العمل (${escapeHtml(daysText)})</span><b>${money(row.earnedSalary)}</b></div>
            <div class="stmt-box-line"><span>رصيد مرحّل سابق</span><b>${money(row.openingDue)}</b></div>
            <div class="stmt-box-line"><span>مبالغ استلمناها منه</span><b>${money(row.paymentIn)}</b></div>
          </div>
        </section>
        <section class="stmt-box">
          <h3>المخصوم والمدفوع له (−)</h3>
          <div class="stmt-box-rows">
            <div class="stmt-box-line"><span>السلف المعطاة</span><b class="is-neg">${money(row.advances)}</b></div>
            <div class="stmt-box-line"><span>مشروبات مخصومة من الراتب</span><b class="is-neg">${money(row.drinkDeductions)}</b></div>
            <div class="stmt-box-line"><span>رواتب دُفعت له</span><b>${money(row.salaryPaid)}</b></div>
          </div>
        </section>
        <section class="stmt-box">
          <h3>النتيجة النهائية</h3>
          <div class="stmt-box-rows">
            <div class="stmt-box-line is-bold"><span>الخلاصة الصافية</span><b class="${dueClass}">${escapeHtml(row.dueText)}</b></div>
            ${row.cafeFundingOutstanding > 0.001 ? `<div class="stmt-box-line"><span>تمويل كافي متبقٍ له (منفصل)</span><b class="is-pos">${money(row.cafeFundingOutstanding)}</b></div>` : ""}
            ${otherDrinks.length ? `<div class="stmt-box-line"><span>مشروبات مجانية (تكلفة على الكافي)</span><b>${money(row.freeDrinksCost)}</b></div>` : ""}
          </div>
        </section>
      </div>

      <h2 class="stmt-section-title">1. حركة الراتب والسلف والخصومات مع الرصيد بعد كل حركة</h2>
      <table class="stmt-table">
        <thead>
          <tr>
            <th>التاريخ</th>
            <th>القسم</th>
            <th>البيان / الحركة</th>
            <th>الطريقة</th>
            <th>المبلغ</th>
            <th>الأثر</th>
            <th>الرصيد بعد الحركة</th>
            <th>ملاحظة</th>
          </tr>
        </thead>
        <tbody>
          <tr class="stmt-base-row">
            <td>${escapeHtml(row.range.minDate)}</td>
            <td>بداية الحسبة</td>
            <td class="is-right">مستحق أيام العمل (${escapeHtml(daysText)})${Math.abs(row.openingDue) > 0.001 ? ` + مرحّل (${money(row.openingDue)})` : ""}</td>
            <td>-</td>
            <td class="is-num">${money(row.startingBase)}</td>
            <td>أساس</td>
            <td><span class="stmt-badge ${row.startingBase >= 0 ? "is-pos" : "is-neg"}">${escapeHtml(workerBalanceText(row.startingBase))}</span></td>
            <td class="is-right">-</td>
          </tr>
          ${salaryRowsHtml || '<tr><td colspan="8">لا توجد سلف أو دفعات رواتب أو خصومات مشروبات خلال هذه الفترة.</td></tr>'}
          <tr class="stmt-total-row">
            <td class="is-right" colspan="6">الرصيد الصافي النهائي للعامل ${escapeHtml(row.worker.name)}</td>
            <td>${escapeHtml(row.dueText)}</td>
            <td></td>
          </tr>
        </tbody>
      </table>

      ${row.drinks.length ? `
        <h2 class="stmt-section-title">2. سجل المشروبات والاستهلاك (${quantityText(row.drinks.length)} حركة)</h2>
        <table class="stmt-table">
          <thead>
            <tr><th>التاريخ</th><th>الصنف والكمية</th><th>النوع</th><th>طريقة الدفع</th><th>المبلغ</th><th>ملاحظة</th></tr>
          </thead>
          <tbody>${drinksRowsHtml}</tbody>
        </table>
      ` : ""}

      ${row.leaves.length ? `
        <h2 class="stmt-section-title">الإجازات بدون راتب (${quantityText(row.leaveDays)} يوم)</h2>
        <table class="stmt-table">
          <thead>
            <tr><th>من تاريخ</th><th>إلى تاريخ</th><th>عدد الأيام</th><th>ملاحظة</th></tr>
          </thead>
          <tbody>${leavesRowsHtml}</tbody>
        </table>
      ` : ""}

      ${(row.fundingTx.length > 0 || row.cafeFundingOutstanding > 0.001) ? `
        <h2 class="stmt-section-title">تمويل العامل للكافي (منفصل عن الراتب — المتبقي حالياً: ${money(row.cafeFundingOutstanding)})</h2>
        ${row.fundingTx.length ? `
          <table class="stmt-table">
            <thead>
              <tr><th>التاريخ</th><th>الحركة</th><th>الاتجاه</th><th>الطريقة</th><th>المبلغ</th><th>رصيد الفترة</th><th>ملاحظة</th></tr>
            </thead>
            <tbody>${fundingRowsHtml}</tbody>
          </table>
        ` : `<div class="stmt-empty">لا توجد حركات تمويل ضمن الفترة المختارة. الرصيد المتبقي الكلي له: ${money(row.cafeFundingOutstanding)}.</div>`}
      ` : ""}

      <footer class="stmt-signatures">
        <div><span>إعداد الكشف</span><i></i></div>
        <div><span>توقيع العامل (${escapeHtml(row.worker.name)})</span><i></i></div>
        <div><span>التاريخ والاعتماد</span><i></i></div>
      </footer>
    </section>`;
}

function buildWorkersStatementBodyHtml(report) {
  const { totals, rows } = report;

  if (!rows.length) {
    return `<div class="stmt-doc" dir="rtl"><div class="stmt-empty">لا يوجد عمال ضمن النطاق المختار.</div></div>`;
  }

  // عند اختيار عامل واحد: تقريره الشخصي الكامل مباشرة
  if (report.scope === "single" && rows.length === 1) {
    return `<div class="stmt-doc" dir="rtl">${buildSingleWorkerPdfSectionHtml(report, rows[0], false)}</div>`;
  }

  // عند اختيار الكل: الصفحة الأولى = الملخص العام، ثم تقرير كل عامل في صفحة مستقلة
  const summaryRowsHtml = rows.map((row) => {
    const dueClass = row.due > 0.001 ? "is-pos" : row.due < -0.001 ? "is-neg" : "is-neutral";
    const daysText = row.leaveDays > 0 ? `${row.payableDays} عمل / ${row.leaveDays} إجازة` : `${row.periodDays} يوم`;
    return `
      <tr>
        <td class="is-right"><strong>${escapeHtml(row.worker.name)}</strong>${row.isPartner ? " <small>(شريك)</small>" : ""}${row.worker.phone ? `<br><small>${escapeHtml(row.worker.phone)}</small>` : ""}</td>
        <td>${escapeHtml(row.statusText)}</td>
        <td>${escapeHtml(row.periodText)}<br><small>${escapeHtml(daysText)}</small></td>
        <td class="is-num">${money(row.monthlySalary)}</td>
        <td class="is-num">${money(row.earnedSalary)}</td>
        <td class="is-num">${money(row.openingDue)}</td>
        <td class="is-num">${money(row.advances)}</td>
        <td class="is-num">${money(row.drinkDeductions)}</td>
        <td class="is-num">${money(row.paymentIn)}</td>
        <td class="is-num">${money(row.salaryPaid)}</td>
        <td><span class="stmt-badge ${dueClass}">${escapeHtml(row.dueText)}</span></td>
        <td class="is-num">${money(row.cafeFundingOutstanding)}</td>
      </tr>`;
  }).join("");

  const perWorkerPagesHtml = rows.map((row) => buildSingleWorkerPdfSectionHtml(report, row, true)).join("");

  return `
    <div class="stmt-doc" dir="rtl">
      <section class="stmt-person-page">
        <header class="stmt-header">
          <div>
            <div class="stmt-biz">${escapeHtml(report.businessName)}</div>
            <h1>${escapeHtml(report.title)} — الملخص العام</h1>
          </div>
          <div class="stmt-meta">
            <div><strong>النطاق:</strong> ${escapeHtml(report.scopeLabel)}</div>
            <div><strong>الفترة:</strong> ${escapeHtml(report.periodLabel)}</div>
            <div><strong>تاريخ الإصدار:</strong> ${escapeHtml(report.generatedAt)}</div>
          </div>
        </header>

        <section class="stmt-kpis">
          <article class="stmt-kpi"><span>عدد العمال</span><strong>${quantityText(rows.length)}</strong></article>
          <article class="stmt-kpi is-pos"><span>إجمالي المستحق للعمال</span><strong>${money(totals.dueToWorkers)}</strong></article>
          <article class="stmt-kpi ${totals.dueFromWorkers > 0.001 ? "is-neg" : ""}"><span>إجمالي ما على العمال</span><strong>${money(totals.dueFromWorkers)}</strong></article>
          <article class="stmt-kpi"><span>السلف المعطاة</span><strong>${money(totals.advances)}</strong></article>
          <article class="stmt-kpi"><span>الرواتب المدفوعة</span><strong>${money(totals.salaryPaid)}</strong></article>
          <article class="stmt-kpi"><span>تمويل العمال المتبقي</span><strong>${money(totals.cafeFundingOutstanding)}</strong></article>
        </section>

        <h2 class="stmt-section-title">ملخص حسابات العمال (يلي هذه الصفحة تقرير مستقل لكل عامل في صفحة منفصلة)</h2>
        <table class="stmt-table">
          <thead>
            <tr>
              <th>العامل</th>
              <th>الحالة</th>
              <th>فترة الحساب</th>
              <th>الراتب الشهري</th>
              <th>مستحق الفترة</th>
              <th>مرحل</th>
              <th>السلف</th>
              <th>خصم مشروبات</th>
              <th>استلمنا منه</th>
              <th>رواتب مدفوعة</th>
              <th>الخلاصة الصافية</th>
              <th>تمويل متبقٍ له</th>
            </tr>
          </thead>
          <tbody>
            ${summaryRowsHtml}
            <tr class="stmt-total-row">
              <td class="is-right" colspan="3">الإجمالي (${quantityText(rows.length)} عامل)</td>
              <td class="is-num">${money(totals.monthlySalary)}</td>
              <td class="is-num">${money(totals.earnedSalary)}</td>
              <td class="is-num">${money(totals.openingDue)}</td>
              <td class="is-num">${money(totals.advances)}</td>
              <td class="is-num">${money(totals.drinkDeductions)}</td>
              <td class="is-num">${money(totals.paymentIn)}</td>
              <td class="is-num">${money(totals.salaryPaid)}</td>
              <td>${escapeHtml(workerBalanceText(totals.netDue))}</td>
              <td class="is-num">${money(totals.cafeFundingOutstanding)}</td>
            </tr>
          </tbody>
        </table>
        <p class="stmt-note">كل عامل في هذا الملف له تقرير مستقل يبدأ في صفحة جديدة أدناه لتسهيل المراجعة والطباعة والتسليم الفردي.</p>
      </section>
      ${perWorkerPagesHtml}
    </div>`;
}

function buildSinglePartnerPdfSectionHtml(report, row, startOnNewPage) {
  const remClass = row.remaining > 0.001 ? "is-pos" : row.remaining < -0.001 ? "is-neg" : "";
  const remText = row.remaining > 0.001 ? `له ${money(row.remaining)}` : row.remaining < -0.001 ? `أخذ زيادة ${money(Math.abs(row.remaining))}` : "متسوي";

  const fundingRowsHtml = row.fundingItems.map((item) => `
    <tr>
      <td>${escapeHtml(item.dateText)}</td>
      <td class="is-right"><strong>${escapeHtml(item.typeLabel)}</strong></td>
      <td><span class="stmt-badge ${item.direction.includes("داخل") ? "is-pos" : "is-neg"}">${escapeHtml(item.direction)}</span></td>
      <td>${escapeHtml(item.method)}</td>
      <td class="is-num"><strong>${money(item.amount)}</strong></td>
      <td class="is-num">${item.runningRefundable == null ? "رأس مال دائم" : money(item.runningRefundable)}</td>
      <td class="is-right">${escapeHtml(item.note || "-")}</td>
    </tr>`).join("");

  const withdrawalRowsHtml = row.withdrawalItems.map((item) => `
    <tr>
      <td>${escapeHtml(item.dateText)}</td>
      <td class="is-right"><strong>${escapeHtml(item.typeLabel)}</strong></td>
      <td><span class="stmt-badge ${item.delta < 0 ? "is-pos" : "is-neg"}">${escapeHtml(item.direction)}</span></td>
      <td>${escapeHtml(item.method)}</td>
      <td class="is-num"><strong>${money(item.amount)}</strong></td>
      <td class="is-num">${money(item.runningWithdrawNet)}</td>
      <td class="is-right">${escapeHtml(item.note || "-")}</td>
    </tr>`).join("");

  const workerActRowsHtml = row.workerActivityItems.map((item) => `
    <tr>
      <td>${escapeHtml(item.dateText)}</td>
      <td>${escapeHtml(item.section)}</td>
      <td class="is-right"><strong>${escapeHtml(item.typeLabel)}</strong></td>
      <td><span class="stmt-badge ${item.direction.includes("داخل") ? "is-pos" : item.direction.includes("خارج") ? "is-neg" : "is-neutral"}">${escapeHtml(item.direction)}</span></td>
      <td>${escapeHtml(item.method)}</td>
      <td class="is-num"><strong>${money(item.amount)}</strong></td>
      <td class="is-right">${escapeHtml(item.note || "-")}</td>
    </tr>`).join("");

  return `
    <section class="stmt-person-page ${startOnNewPage ? "stmt-page-break" : ""}">
      <header class="stmt-header is-partner">
        <div>
          <div class="stmt-biz">${escapeHtml(report.businessName)} · تقرير شريك مستقل</div>
          <h1>كشف حساب الشريك: ${escapeHtml(row.partner.name)} (${quantityText(row.sharePercent)}%)</h1>
        </div>
        <div class="stmt-meta">
          <div><strong>الفترة:</strong> ${escapeHtml(report.periodLabel)}</div>
          <div><strong>حساب العامل المرتبط:</strong> ${escapeHtml(row.linkedWorkerName)}</div>
          <div><strong>تاريخ الإصدار:</strong> ${escapeHtml(report.generatedAt)}</div>
        </div>
      </header>

      <section class="stmt-kpis">
        <article class="stmt-kpi is-pos"><span>تمويل مسترد متبقٍ له</span><strong>${money(row.currentOutstandingRefundable)}</strong></article>
        <article class="stmt-kpi"><span>إجمالي رأس ماله (الكل)</span><strong>${money(row.currentTotalCapital)}</strong></article>
        <article class="stmt-kpi is-pos"><span>أدخله خلال الفترة</span><strong>${money(row.paidIn)}</strong></article>
        <article class="stmt-kpi"><span>النقد الذي أخذه</span><strong>${money(row.cashTaken)}</strong></article>
        <article class="stmt-kpi"><span>حصته قبل الخصم</span><strong>${money(row.shareAmount)}</strong></article>
        <article class="stmt-kpi is-text ${remClass}"><span>صافي الحصة الآن</span><strong>${escapeHtml(remText)}</strong></article>
      </section>

      <div class="stmt-equation-grid">
        <section class="stmt-box">
          <h3>ما أدخله للكافيه (بالفترة)</h3>
          <div class="stmt-box-rows">
            <div class="stmt-box-line"><span>زيادة رأس مال</span><b>${money(row.capitalPeriod)}</b></div>
            <div class="stmt-box-line"><span>تمويل مسترد دخل</span><b>${money(row.refundableDeposited)}</b></div>
            <div class="stmt-box-line"><span>إرجاع سحب شخصي</span><b>${money(row.personalReturned)}</b></div>
            <div class="stmt-box-line"><span>دفعات بحساب العامل</span><b>${money(row.workerReceipts)}</b></div>
            <div class="stmt-box-line is-bold"><span>إجمالي ما أدخله</span><b class="is-pos">${money(row.paidIn)}</b></div>
          </div>
        </section>
        <section class="stmt-box">
          <h3>ما أخذه من الكافيه (بالفترة)</h3>
          <div class="stmt-box-rows">
            <div class="stmt-box-line"><span>سحب أرباح</span><b>${money(row.profitWithdrawals)}</b></div>
            <div class="stmt-box-line"><span>صافي السحب الشخصي</span><b>${money(row.personalNet)}</b></div>
            <div class="stmt-box-line"><span>رد تمويل مسترد</span><b>${money(row.fundingRefunded)}</b></div>
            <div class="stmt-box-line"><span>سلف ورواتب بحساب العامل</span><b>${money(row.workerAdvances + row.workerSalaryPaid)}</b></div>
            <div class="stmt-box-line is-bold"><span>إجمالي النقد المأخوذ</span><b>${money(row.cashTaken)}</b></div>
          </div>
        </section>
        <section class="stmt-box">
          <h3>الموقف والحصة</h3>
          <div class="stmt-box-rows">
            <div class="stmt-box-line"><span>الحصة قبل الخصم (${quantityText(row.sharePercent)}%)</span><b>${money(row.shareAmount)}</b></div>
            <div class="stmt-box-line"><span>المخصوم خلال الفترة</span><b class="is-neg">${money(row.shareDeductions)}</b></div>
            ${row.carryInDebt > 0.001 ? `<div class="stmt-box-line"><span>مرحّل سابق</span><b class="is-neg">${money(row.carryInDebt)}</b></div>` : ""}
            <div class="stmt-box-line"><span>مشروبات على الحصة (غير نقدية)</span><b>${money(row.products)}</b></div>
            <div class="stmt-box-line is-bold"><span>صافي الحصة</span><b class="${remClass}">${escapeHtml(remText)}</b></div>
          </div>
        </section>
      </div>

      <h2 class="stmt-section-title">1. التمويل ورأس المال (${quantityText(row.fundingItems.length)} حركة)</h2>
      ${row.fundingItems.length ? `
        <table class="stmt-table">
          <thead>
            <tr><th>التاريخ</th><th>نوع الحركة</th><th>الاتجاه</th><th>الطريقة</th><th>المبلغ</th><th>رصيد التمويل المسترد بالفترة</th><th>ملاحظة</th></tr>
          </thead>
          <tbody>${fundingRowsHtml}</tbody>
        </table>
      ` : '<div class="stmt-empty">لا توجد حركات تمويل أو رأس مال خلال الفترة المختارة.</div>'}

      <h2 class="stmt-section-title">2. سحوبات الشريك — أرباح وشخصي (${quantityText(row.withdrawalItems.length)} حركة)</h2>
      ${row.withdrawalItems.length ? `
        <table class="stmt-table">
          <thead>
            <tr><th>التاريخ</th><th>نوع السحب</th><th>الاتجاه</th><th>الطريقة</th><th>المبلغ</th><th>صافي السحوبات التراكمي</th><th>ملاحظة</th></tr>
          </thead>
          <tbody>${withdrawalRowsHtml}</tbody>
        </table>
      ` : '<div class="stmt-empty">لا توجد سحوبات مسجلة خلال الفترة المختارة.</div>'}

      ${(row.partner.workerId || row.workerActivityItems.length > 0) ? `
        <h2 class="stmt-section-title">3. حركات حساب العامل والمشروبات (${quantityText(row.workerActivityItems.length)} حركة)</h2>
        ${row.workerActivityItems.length ? `
          <table class="stmt-table">
            <thead>
              <tr><th>التاريخ</th><th>القسم</th><th>البيان</th><th>الاتجاه</th><th>الطريقة</th><th>المبلغ</th><th>ملاحظة</th></tr>
            </thead>
            <tbody>${workerActRowsHtml}</tbody>
          </table>
        ` : '<div class="stmt-empty">لا توجد حركات عامل أو مشروبات خلال الفترة المختارة.</div>'}
      ` : ""}

      <footer class="stmt-signatures">
        <div><span>إعداد الكشف</span><i></i></div>
        <div><span>توقيع الشريك (${escapeHtml(row.partner.name)})</span><i></i></div>
        <div><span>التاريخ والاعتماد</span><i></i></div>
      </footer>
    </section>`;
}

function buildPartnersStatementBodyHtml(report) {
  const { totals, rows } = report;

  if (!rows.length) {
    return `<div class="stmt-doc" dir="rtl"><div class="stmt-empty">لا يوجد شركاء مسجلون حالياً.</div></div>`;
  }

  // عند اختيار شريك واحد: تقريره الشخصي الكامل مباشرة
  if (report.scope === "single" && rows.length === 1) {
    return `<div class="stmt-doc" dir="rtl">${buildSinglePartnerPdfSectionHtml(report, rows[0], false)}</div>`;
  }

  // عند اختيار جميع الشركاء: الصفحة الأولى = الملخص العام، ثم تقرير كل شريك في صفحة مستقلة
  const summaryRowsHtml = rows.map((row) => {
    const remClass = row.remaining > 0.001 ? "is-pos" : row.remaining < -0.001 ? "is-neg" : "is-neutral";
    const remText = row.remaining > 0.001 ? `له ${money(row.remaining)}` : row.remaining < -0.001 ? `أخذ زيادة ${money(Math.abs(row.remaining))}` : "متسوي";
    return `
      <tr>
        <td class="is-right"><strong>${escapeHtml(row.partner.name)}</strong>${row.partner.workerId ? `<br><small>العامل: ${escapeHtml(row.linkedWorkerName)}</small>` : ""}</td>
        <td>${quantityText(row.sharePercent)}%</td>
        <td class="is-num">${money(row.capitalPeriod)}</td>
        <td class="is-num">${money(row.refundableDeposited)}</td>
        <td class="is-num">${money(row.fundingRefunded)}</td>
        <td class="is-num"><strong>${money(row.currentOutstandingRefundable)}</strong></td>
        <td class="is-num">${money(row.profitWithdrawals)}</td>
        <td class="is-num">${money(row.personalNet)}</td>
        <td class="is-num">${money(row.workerAdvances + row.products)}</td>
        <td class="is-num"><strong>${money(row.cashTaken)}</strong></td>
        <td class="is-num">${money(row.shareAmount)}</td>
        <td class="is-num">${money(row.shareDeductions + row.carryInDebt)}</td>
        <td><span class="stmt-badge ${remClass}">${escapeHtml(remText)}</span></td>
      </tr>`;
  }).join("");

  const perPartnerPagesHtml = rows.map((row) => buildSinglePartnerPdfSectionHtml(report, row, true)).join("");

  return `
    <div class="stmt-doc" dir="rtl">
      <section class="stmt-person-page">
        <header class="stmt-header is-partner">
          <div>
            <div class="stmt-biz">${escapeHtml(report.businessName)}</div>
            <h1>${escapeHtml(report.title)} — الملخص العام</h1>
          </div>
          <div class="stmt-meta">
            <div><strong>النطاق:</strong> ${escapeHtml(report.scopeLabel)}</div>
            <div><strong>الفترة:</strong> ${escapeHtml(report.periodLabel)}</div>
            <div><strong>تاريخ الإصدار:</strong> ${escapeHtml(report.generatedAt)}</div>
          </div>
        </header>

        <section class="stmt-kpis">
          <article class="stmt-kpi is-pos"><span>تمويل مسترد متبقٍ لهم</span><strong>${money(totals.currentOutstandingRefundable)}</strong></article>
          <article class="stmt-kpi"><span>إجمالي رأس المال (الكل)</span><strong>${money(totals.currentTotalCapital)}</strong></article>
          <article class="stmt-kpi"><span>سحوبات الأرباح بالفترة</span><strong>${money(totals.profitWithdrawals)}</strong></article>
          <article class="stmt-kpi ${totals.personalNet > 0.001 ? "is-neg" : ""}"><span>صافي السحب الشخصي</span><strong>${money(totals.personalNet)}</strong></article>
          <article class="stmt-kpi"><span>إجمالي النقد المأخوذ</span><strong>${money(totals.cashTaken)}</strong></article>
          <article class="stmt-kpi is-pos"><span>إجمالي ما أدخلوه بالفترة</span><strong>${money(totals.paidIn)}</strong></article>
        </section>

        <h2 class="stmt-section-title">ملخص حسابات الشركاء (يلي هذه الصفحة تقرير مستقل لكل شريك في صفحة منفصلة)</h2>
        <table class="stmt-table">
          <thead>
            <tr>
              <th>الشريك</th>
              <th>النسبة</th>
              <th>رأس مال بالفترة</th>
              <th>تمويل مسترد دخل</th>
              <th>رد تمويل</th>
              <th>تمويل متبقٍ له الآن</th>
              <th>سحب أرباح</th>
              <th>صافي سحب شخصي</th>
              <th>سلف ومنتجات</th>
              <th>النقد المأخوذ</th>
              <th>الحصة قبل الخصم</th>
              <th>المخصوم + مرحل</th>
              <th>صافي الحصة</th>
            </tr>
          </thead>
          <tbody>
            ${summaryRowsHtml}
            <tr class="stmt-total-row">
              <td class="is-right">الإجمالي (${quantityText(rows.length)} شريك)</td>
              <td>${quantityText(totals.sharePercent)}%</td>
              <td class="is-num">${money(totals.capitalPeriod)}</td>
              <td class="is-num">${money(totals.refundableDeposited)}</td>
              <td class="is-num">${money(totals.fundingRefunded)}</td>
              <td class="is-num">${money(totals.currentOutstandingRefundable)}</td>
              <td class="is-num">${money(totals.profitWithdrawals)}</td>
              <td class="is-num">${money(totals.personalNet)}</td>
              <td class="is-num">${money(totals.workerAdvances + totals.products)}</td>
              <td class="is-num">${money(totals.cashTaken)}</td>
              <td class="is-num">${money(totals.shareAmount)}</td>
              <td class="is-num">${money(totals.shareDeductions + totals.carryInDebt)}</td>
              <td class="is-num">${money(totals.remaining)}</td>
            </tr>
          </tbody>
        </table>

        <p class="stmt-note">أساس حساب الحصص: ${escapeHtml(report.shareBasisLabel)}. كل شريك في هذا الملف له تقرير مستقل يبدأ في صفحة جديدة أدناه لتسهيل المراجعة والتوقيع الفردي.</p>
        ${(report.unassignedWithdrawals > 0.001 || report.unassignedFunding > 0.001)
          ? `<p class="stmt-warn">تنبيه مراجعة: توجد حركات غير منسوبة لشريك محدد — سحوبات: ${money(report.unassignedWithdrawals)} | تمويل: ${money(report.unassignedFunding)}.</p>`
          : ""}
      </section>
      ${perPartnerPagesHtml}
    </div>`;
}

function buildStatementPdfDocument(report) {
  const body = report.kind === "partners"
    ? buildPartnersStatementBodyHtml(report)
    : buildWorkersStatementBodyHtml(report);
  return `<!doctype html>
<html lang="ar" dir="rtl">
  <head>
    <meta charset="utf-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />
    <title>${escapeHtml(report.title)} - ${escapeHtml(report.businessName)}</title>
    <style>${buildStatementPdfCss()}</style>
  </head>
  <body>${body}</body>
</html>`;
}

// ─── 5. تنفيذ التصدير (Excel .xlsx و PDF حقيقي مع بديل طباعة فوري) ───

function statementFileBaseName(report) {
  const dateStamp = todayDateInputValue();
  if (report.scope === "single" && report.rows.length === 1) {
    const personName = report.kind === "partners" ? report.rows[0].partner.name : report.rows[0].worker.name;
    const prefix = report.kind === "partners" ? "كشف-حساب-الشريك" : "كشف-حساب-العامل";
    const safeName = String(personName || "").replace(/[\\/:*?"<>|]/g, "-").replace(/\s+/g, "-").trim();
    return `${prefix}-${safeName || "محدد"}-${dateStamp}`;
  }
  const prefix = report.kind === "partners" ? "كشف-حساب-الشركاء" : "كشف-حساب-العمال";
  return `${prefix}-${dateStamp}`;
}

function exportStatementExcel(report) {
  const sheets = report.kind === "partners"
    ? buildPartnersXlsxSheets(report)
    : buildWorkersXlsxSheets(report);
  const bytes = buildXlsxBytes(sheets);
  const blob = new Blob([bytes], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
  });
  const filename = `${statementFileBaseName(report)}.xlsx`;
  downloadBinaryBlob(blob, filename);
  return filename;
}

function openStatementPrintFallback(report) {
  const docHtml = buildStatementPdfDocument(report);
  const popup = window.open("", "_blank", "width=1120,height=780");
  if (popup) {
    popup.document.open();
    popup.document.write(docHtml);
    popup.document.close();
    popup.focus();
    setTimeout(() => {
      try { popup.print(); } catch (e) {}
    }, 350);
    return true;
  }
  const body = report.kind === "partners"
    ? buildPartnersStatementBodyHtml(report)
    : buildWorkersStatementBodyHtml(report);
  const host = document.createElement("div");
  host.className = "print-host statement-print-host";
  host.innerHTML = `<style>${buildStatementPdfCss()}</style>${body}`;
  document.body.appendChild(host);
  try {
    window.print();
  } finally {
    host.remove();
  }
  return true;
}

async function exportStatementPdf(report) {
  const filename = `${statementFileBaseName(report)}.pdf`;
  const html = buildStatementPdfDocument(report);

  if (window.location.protocol === "http:" || window.location.protocol === "https:") {
    try {
      const response = await fetch("/api/pdf", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ html, fileName: filename })
      });
      if (response.ok) {
        const contentType = response.headers.get("content-type") || "";
        if (contentType.includes("application/pdf")) {
          const blob = await response.blob();
          downloadBinaryBlob(blob, filename);
          return { mode: "download", filename };
        }
      }
    } catch (error) {
      console.warn("Direct PDF endpoint unavailable, falling back to print dialog:", error);
    }
  }

  openStatementPrintFallback(report);
  return { mode: "print", filename };
}

// ─── 6. واجهة نافذة خيارات الكشوفات بمنسدلة واحدة مباشرة للشخص أو الكل ───

let statementExportModalKind = "workers";
let statementExportBusy = false;

function statementModalOptionsFromUi() {
  const targetVal = document.getElementById("statementExportTargetInput")?.value || (statementExportModalKind === "partners" ? "all:all" : "all:non_partners");
  const periodMode = document.getElementById("statementExportPeriodInput")?.value || (statementExportModalKind === "partners" ? "all" : "current");
  const dateFrom = document.getElementById("statementExportDateFromInput")?.value || "";
  const dateTo = document.getElementById("statementExportDateToInput")?.value || "";

  let scope = statementExportModalKind === "partners" ? "all" : "non_partners";
  let workerId = "";
  let partnerId = "";

  if (targetVal.startsWith("person:")) {
    scope = "single";
    const id = targetVal.slice("person:".length);
    if (statementExportModalKind === "partners") partnerId = id;
    else workerId = id;
  } else if (targetVal === "all:all") {
    scope = "all";
  } else {
    scope = "non_partners";
  }

  return { scope, workerId, partnerId, periodMode, dateFrom, dateTo };
}

function buildActiveModalStatementReport() {
  const options = statementModalOptionsFromUi();
  return statementExportModalKind === "partners"
    ? buildPartnersStatementData(options)
    : buildWorkersStatementData(options);
}

function refreshStatementExportModalUi() {
  const periodSelect = document.getElementById("statementExportPeriodInput");
  const customDatesBox = document.getElementById("statementExportCustomDates");
  const previewBox = document.getElementById("statementExportPreview");
  const hintBox = document.getElementById("statementExportHint");
  if (!periodSelect || !previewBox) return;

  if (customDatesBox) customDatesBox.hidden = periodSelect.value !== "custom";

  const report = buildActiveModalStatementReport();
  const count = report.rows.length;
  const movements = report.ledger.length;
  const isSingle = report.scope === "single" && count === 1;

  if (hintBox) {
    if (report.kind === "workers") {
      hintBox.textContent = isSingle
        ? `سيتم إنشاء كشف خاص بـ (${report.rows[0].worker.name}): في Excel كل موضوع في صفحة مستقلة (ملخص العامل، السلف والرواتب، المشروبات، الإجازات)، وفي PDF تقرير شخصي كامل بالرصيد التراكمي.`
        : `سيتم إنشاء كشف منظم لـ (${quantityText(count)} عامل): في Excel ورقة ملخص عام + أوراق مواضيع مفصولة بين كل عامل والآخر + ورقة تقرير مستقل لكل عامل، وفي PDF صفحة مستقلة لكل عامل.`;
    } else {
      hintBox.textContent = isSingle
        ? `سيتم إنشاء كشف خاص بـ (${report.rows[0].partner.name}): في Excel كل موضوع في صفحة مستقلة (ملخص الشريك، التمويل ورأس المال، السحوبات)، وفي PDF تقرير شخصي كامل.`
        : `سيتم إنشاء كشف منظم لـ (${quantityText(count)} شريك): في Excel ورقة ملخص عام + أوراق مواضيع مفصولة بين كل شريك والآخر + ورقة تقرير مستقل لكل شريك، وفي PDF صفحة مستقلة لكل شريك.`;
    }
  }

  if (report.kind === "workers") {
    if (isSingle) {
      const row = report.rows[0];
      previewBox.innerHTML = `
        <div><span>العامل المختار</span><strong>${escapeHtml(row.worker.name)}</strong></div>
        <div><span>الخلاصة الآن</span><strong class="${row.due > 0.001 ? "is-pos" : ""}">${escapeHtml(row.dueText)}</strong></div>
        <div><span>السلف / الرواتب المدفوعة</span><strong>${money(row.advances)} / ${money(row.salaryPaid)}</strong></div>
        <div><span>عدد الحركات</span><strong>${quantityText(row.movementCount)} حركة</strong></div>
      `;
    } else {
      previewBox.innerHTML = count
        ? `
          <div><span>العمال المشمولون</span><strong>${quantityText(count)} عامل</strong></div>
          <div><span>إجمالي المستحق لهم</span><strong class="is-pos">${money(report.totals.dueToWorkers)}</strong></div>
          <div><span>السلف القائمة</span><strong>${money(report.totals.advances)}</strong></div>
          <div><span>إجمالي الحركات</span><strong>${quantityText(movements)} حركة</strong></div>
        `
        : `<div class="statement-preview-empty">لا يوجد عمال مطابقون لهذا الاختيار.</div>`;
    }
  } else {
    if (isSingle) {
      const row = report.rows[0];
      previewBox.innerHTML = `
        <div><span>الشريك المختار</span><strong>${escapeHtml(row.partner.name)} (${quantityText(row.sharePercent)}%)</strong></div>
        <div><span>تمويل مسترد متبقٍ له</span><strong class="is-pos">${money(row.currentOutstandingRefundable)}</strong></div>
        <div><span>النقد الذي أخذه بالفترة</span><strong>${money(row.cashTaken)}</strong></div>
        <div><span>عدد الحركات</span><strong>${quantityText(row.movementCount)} حركة</strong></div>
      `;
    } else {
      previewBox.innerHTML = count
        ? `
          <div><span>الشركاء المشمولون</span><strong>${quantityText(count)} شريك</strong></div>
          <div><span>تمويل مسترد متبقٍ</span><strong class="is-pos">${money(report.totals.currentOutstandingRefundable)}</strong></div>
          <div><span>النقد المأخوذ بالفترة</span><strong>${money(report.totals.cashTaken)}</strong></div>
          <div><span>إجمالي الحركات</span><strong>${quantityText(movements)} حركة</strong></div>
        `
        : `<div class="statement-preview-empty">لا يوجد شركاء مسجلون بعد. يمكنك تعيين عامل كشريك من القائمة.</div>`;
    }
  }

  const exportButtons = document.querySelectorAll("[data-statement-export-format]");
  exportButtons.forEach((btn) => { btn.disabled = count === 0 || statementExportBusy; });
}

function openStatementExportModal(kind, preselectId = "") {
  statementExportModalKind = kind === "partners" ? "partners" : "workers";
  const modal = document.getElementById("statementExportModal");
  if (!modal) return;

  const isPartners = statementExportModalKind === "partners";
  const titleEl = document.getElementById("statementExportTitle");
  const subtitleEl = document.getElementById("statementExportSubtitle");
  const targetLabel = document.getElementById("statementExportTargetLabel");
  const targetSelect = document.getElementById("statementExportTargetInput");
  const periodSelect = document.getElementById("statementExportPeriodInput");
  const dateFromInput = document.getElementById("statementExportDateFromInput");
  const dateToInput = document.getElementById("statementExportDateToInput");

  if (titleEl) titleEl.textContent = isPartners ? "🤝 كشف حساب الشركاء" : "📊 كشف حساب العمال";
  if (subtitleEl) {
    subtitleEl.textContent = isPartners
      ? "اختر شريكاً محدداً أو جميع الشركاء لتصدير كشف Excel (كل موضوع في صفحة) وملف PDF."
      : "اختر عاملاً محدداً أو جميع العمال لتصدير كشف Excel (كل موضوع في صفحة) وملف PDF.";
  }
  if (targetLabel) targetLabel.textContent = isPartners ? "اختر الشريك أو الجميع" : "اختر العامل أو الجميع";

  if (targetSelect) {
    if (isPartners) {
      const partners = state.partners || [];
      const personOpts = partners.map((p) => `<option value="person:${escapeAttr(p.id)}">👤 ${escapeHtml(p.name)} (${quantityText(p.sharePercent)}%)</option>`).join("");
      targetSelect.innerHTML = `
        <option value="all:all">📋 جميع الشركاء (تقرير مستقل لكل شريك)</option>
        ${personOpts ? `<optgroup label="اختيار شريك محدد">${personOpts}</optgroup>` : ""}
      `;
      if (preselectId && getPartner(preselectId)) {
        targetSelect.value = `person:${preselectId}`;
      }
    } else {
      const workers = state.workers || [];
      const partnerWorkerIds = new Set((state.partners || []).map((p) => p.workerId).filter(Boolean));
      const regularWorkers = workers.filter((w) => !partnerWorkerIds.has(w.id));
      const partnerWorkers = workers.filter((w) => partnerWorkerIds.has(w.id));

      const regularOpts = regularWorkers.map((w) => `<option value="person:${escapeAttr(w.id)}">👤 ${escapeHtml(w.name)}</option>`).join("");
      const partnerOpts = partnerWorkers.map((w) => `<option value="person:${escapeAttr(w.id)}">🤝 ${escapeHtml(w.name)} (شريك)</option>`).join("");

      targetSelect.innerHTML = `
        <option value="all:non_partners">📋 كل العمال غير الشركاء (تقرير مستقل لكل عامل)</option>
        <option value="all:all">📋 جميع العمال مع الشركاء (تقرير مستقل لكل عامل)</option>
        ${regularOpts ? `<optgroup label="اختيار عامل محدد">${regularOpts}</optgroup>` : ""}
        ${partnerOpts ? `<optgroup label="عمال مربوطون بشركاء">${partnerOpts}</optgroup>` : ""}
      `;
      if (preselectId && getWorker(preselectId)) {
        targetSelect.value = `person:${preselectId}`;
      } else if (!regularWorkers.length && workers.length) {
        targetSelect.value = "all:all";
      }
    }
  }

  if (periodSelect) {
    periodSelect.innerHTML = isPartners
      ? `
        <option value="all">كل السجل (موصى به)</option>
        <option value="current">الفترة الحالية</option>
        <option value="month">هذا الشهر</option>
        <option value="custom">فترة مخصصة (من – إلى)</option>
      `
      : `
        <option value="current">فترة الحساب الحالية لكل عامل (موصى به)</option>
        <option value="month">هذا الشهر</option>
        <option value="all">كل السجل</option>
        <option value="custom">فترة مخصصة (من – إلى)</option>
      `;
  }

  if (dateFromInput && !dateFromInput.value) dateFromInput.value = monthStartInputValue();
  if (dateToInput && !dateToInput.value) dateToInput.value = todayDateInputValue();

  modal.hidden = false;
  refreshStatementExportModalUi();
}

function closeStatementExportModal() {
  const modal = document.getElementById("statementExportModal");
  if (modal) modal.hidden = true;
}

async function runStatementExport(format) {
  if (statementExportBusy) return;
  const report = buildActiveModalStatementReport();
  if (!report.rows.length) {
    showToast(report.kind === "partners" ? "لا يوجد شركاء للتصدير." : "لا يوجد عمال للتصدير.");
    return;
  }

  statementExportBusy = true;
  refreshStatementExportModalUi();
  try {
    let excelFile = "";
    let pdfResult = null;

    if (format === "excel" || format === "both") {
      excelFile = exportStatementExcel(report);
    }

    if (format === "pdf" || format === "both") {
      if (format === "both") {
        await new Promise((resolve) => setTimeout(resolve, 250));
      }
      pdfResult = await exportStatementPdf(report);
    }

    closeStatementExportModal();

    if (format === "both") {
      showToast(pdfResult?.mode === "download"
        ? `تم تنزيل ملف Excel وملف PDF لـ ${report.title}.`
        : `تم تنزيل ملف Excel وفتح نافذة حفظ PDF لـ ${report.title}.`);
    } else if (format === "excel") {
      showToast(`تم تنزيل ملف Excel: ${excelFile}`);
    } else {
      showToast(pdfResult?.mode === "download"
        ? `تم تنزيل ملف PDF: ${pdfResult.filename}`
        : `تم تجهيز ${report.title} للحفظ بصيغة PDF.`);
    }
  } catch (error) {
    console.error("Statement export failed:", error);
    showToast("حدث خطأ أثناء تجهيز الكشف. حاول مرة أخرى.");
  } finally {
    statementExportBusy = false;
    refreshStatementExportModalUi();
  }
}

function bindStatementExportEvents() {
  document.getElementById("workersStatementExportButton")?.addEventListener("click", () => openStatementExportModal("workers"));
  document.getElementById("partnersStatementExportButton")?.addEventListener("click", () => openStatementExportModal("partners"));
  document.getElementById("workerQuickStatementButton")?.addEventListener("click", () => {
    const worker = getWorker(selectedWorkerId);
    if (!worker) return;
    const linkedPartner = typeof partnerLinkedToWorker === "function" ? partnerLinkedToWorker(worker.id) : null;
    if (typeof selectedWorkerSection === "string" && selectedWorkerSection === "partner" && linkedPartner) {
      openStatementExportModal("partners", linkedPartner.id);
    } else {
      openStatementExportModal("workers", worker.id);
    }
  });
  document.getElementById("statementExportCloseButton")?.addEventListener("click", closeStatementExportModal);
  document.getElementById("statementExportCancelButton")?.addEventListener("click", closeStatementExportModal);
  document.getElementById("statementExportBackdrop")?.addEventListener("click", closeStatementExportModal);

  ["statementExportTargetInput", "statementExportPeriodInput", "statementExportDateFromInput", "statementExportDateToInput"].forEach((id) => {
    document.getElementById(id)?.addEventListener("change", refreshStatementExportModalUi);
  });

  document.querySelectorAll("[data-statement-export-format]").forEach((button) => {
    button.addEventListener("click", () => runStatementExport(button.dataset.statementExportFormat));
  });

  document.addEventListener("keydown", (event) => {
    if (event.key === "Escape") {
      const modal = document.getElementById("statementExportModal");
      if (modal && !modal.hidden) closeStatementExportModal();
    }
  });
}
