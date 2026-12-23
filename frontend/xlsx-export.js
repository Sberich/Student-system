/**
 * Smart Grade Zero-Dependency Multi-Sheet Excel (.xlsx) Writer
 * สร้างไฟล์ .xlsx มาตรฐาน OOXML ในเบราว์เซอร์โดยไม่ต้องพึ่งไลบรารีภายนอก (รองรับออฟไลน์ 100%)
 */
(function (root) {
  'use strict';

  const encoder = typeof TextEncoder !== 'undefined' ? new TextEncoder() : null;

  function toUtf8Bytes(str) {
    if (encoder) return encoder.encode(str);
    if (typeof Buffer !== 'undefined') return new Uint8Array(Buffer.from(str, 'utf8'));
    throw new Error('ไม่รองรับการเข้ารหัส UTF-8 ในเบราว์เซอร์นี้');
  }

  // IEEE 802.3 CRC-32 table
  const CRC_TABLE = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) {
      c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
    }
    CRC_TABLE[i] = c >>> 0;
  }

  function crc32(bytes) {
    let c = 0xFFFFFFFF;
    for (let i = 0; i < bytes.length; i++) {
      c = CRC_TABLE[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
    }
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  function buildZipBytes(files) {
    const localParts = [];
    const centralParts = [];
    let offset = 0;

    // DOS timestamp (fixed valid date 2026-01-01 00:00:00)
    const dosTime = 0x0000;
    const dosDate = ((2026 - 1980) << 9) | (1 << 5) | 1;

    files.forEach((f) => {
      const nameBytes = toUtf8Bytes(f.name);
      const dataBytes = (f.data instanceof Uint8Array) ? f.data : toUtf8Bytes(String(f.data));
      const crc = crc32(dataBytes);
      const size = dataBytes.length;

      // Local File Header (30 bytes + name)
      const localHdr = new Uint8Array(30 + nameBytes.length);
      const lv = new DataView(localHdr.buffer);
      lv.setUint32(0, 0x04034B50, true);
      lv.setUint16(4, 20, true);        // version needed
      lv.setUint16(6, 0x0800, true);    // UTF-8 filename flag
      lv.setUint16(8, 0, true);         // method: STORE
      lv.setUint16(10, dosTime, true);
      lv.setUint16(12, dosDate, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, size, true);
      lv.setUint32(22, size, true);
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);
      localHdr.set(nameBytes, 30);

      localParts.push(localHdr, dataBytes);

      // Central Directory Header (46 bytes + name)
      const cenHdr = new Uint8Array(46 + nameBytes.length);
      const cv = new DataView(cenHdr.buffer);
      cv.setUint32(0, 0x02014B50, true);
      cv.setUint16(4, 20, true);        // version made by
      cv.setUint16(6, 20, true);        // version needed
      cv.setUint16(8, 0x0800, true);    // UTF-8 flag
      cv.setUint16(10, 0, true);        // method: STORE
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
      cenHdr.set(nameBytes, 46);

      centralParts.push(cenHdr);
      offset += localHdr.length + dataBytes.length;
    });

    const centralSize = centralParts.reduce((s, p) => s + p.length, 0);
    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054B50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, files.length, true);
    ev.setUint16(10, files.length, true);
    ev.setUint32(12, centralSize, true);
    ev.setUint32(16, offset, true);
    ev.setUint16(20, 0, true);

    const totalLen = offset + centralSize + eocd.length;
    const out = new Uint8Array(totalLen);
    let pos = 0;
    localParts.forEach((p) => { out.set(p, pos); pos += p.length; });
    centralParts.forEach((p) => { out.set(p, pos); pos += p.length; });
    out.set(eocd, pos);
    return out;
  }

  function escapeXml(str) {
    return String(str === null || str === undefined ? '' : str)
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }

  function guardFormulaText(str) {
    const s = String(str === null || str === undefined ? '' : str);
    if (/^[=+\-@\t\r]/.test(s)) {
      return "'" + s;
    }
    return s;
  }

  function sanitizeSheetName(raw, usedSet) {
    let base = String(raw || '')
      .replace(/[\\/?*\[\]:']/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
    if (!base) base = 'Sheet';
    if (base.length > 31) base = base.slice(0, 31).trim();

    if (!usedSet || !usedSet.has(base.toLowerCase())) {
      if (usedSet) usedSet.add(base.toLowerCase());
      return base;
    }

    let n = 2;
    while (n < 1000) {
      const suffix = ` (${n})`;
      const candidate = base.slice(0, Math.max(1, 31 - suffix.length)).trim() + suffix;
      if (!usedSet.has(candidate.toLowerCase())) {
        usedSet.add(candidate.toLowerCase());
        return candidate;
      }
      n++;
    }
    return 'Sheet' + Date.now().toString().slice(-4);
  }

  function colIndexToLetter(idx) {
    let n = idx + 1;
    let out = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      out = String.fromCharCode(65 + rem) + out;
      n = Math.floor((n - 1) / 26);
    }
    return out;
  }

  function buildStylesXml() {
    // Styles:
    // 0 = normal text
    // 1 = header (bold, #E6F4F1 fill, centered, thin #CBD5E1 border)
    // 2 = centered cell with thin #E2E8F0 border
    // 3 = left-aligned text cell with thin #E2E8F0 border
    // 4 = bold summary row (#F1F5F9 fill, centered, thin #CBD5E1 border)
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="2">' +
        '<font><sz val="11"/><name val="Sarabun"/></font>' +
        '<font><b/><sz val="11"/><color rgb="FF0F172A"/><name val="Sarabun"/></font>' +
      '</fonts>' +
      '<fills count="4">' +
        '<fill><patternFill patternType="none"/></fill>' +
        '<fill><patternFill patternType="gray125"/></fill>' +
        '<fill><patternFill patternType="solid"><fgColor rgb="FFE6F4F1"/><bgColor indexed="64"/></patternFill></fill>' +
        '<fill><patternFill patternType="solid"><fgColor rgb="FFF1F5F9"/><bgColor indexed="64"/></patternFill></fill>' +
      '</fills>' +
      '<borders count="3">' +
        '<border><left/><right/><top/><bottom/><diagonal/></border>' +
        '<border>' +
          '<left style="thin"><color rgb="FFCBD5E1"/></left>' +
          '<right style="thin"><color rgb="FFCBD5E1"/></right>' +
          '<top style="thin"><color rgb="FFCBD5E1"/></top>' +
          '<bottom style="thin"><color rgb="FFCBD5E1"/></bottom>' +
          '<diagonal/>' +
        '</border>' +
        '<border>' +
          '<left style="thin"><color rgb="FFE2E8F0"/></left>' +
          '<right style="thin"><color rgb="FFE2E8F0"/></right>' +
          '<top style="thin"><color rgb="FFE2E8F0"/></top>' +
          '<bottom style="thin"><color rgb="FFE2E8F0"/></bottom>' +
          '<diagonal/>' +
        '</border>' +
      '</borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="5">' +
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="2" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="2" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>' +
        '<xf numFmtId="0" fontId="1" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
      '</cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
      '</styleSheet>';
  }

  function buildWorksheetXml(sheet, isFirst) {
    const rows = Array.isArray(sheet.rows) ? sheet.rows : [];
    const colWidths = Array.isArray(sheet.colWidths) ? sheet.colWidths : [];

    let colsXml = '';
    if (colWidths.length > 0) {
      colsXml = '<cols>' + colWidths.map((w, i) =>
        `<col min="${i + 1}" max="${i + 1}" width="${Number(w) || 12}" customWidth="1"/>`
      ).join('') + '</cols>';
    }

    const tabSel = isFirst ? ' tabSelected="1"' : '';
    const sheetViewsXml = `<sheetViews><sheetView${tabSel} workbookViewId="0">` +
      '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>' +
      '</sheetView></sheetViews>';

    const rowsXml = rows.map((row, rIdx) => {
      const rNum = rIdx + 1;
      const cells = Array.isArray(row) ? row : [];
      const htAttr = rIdx === 0 ? ' ht="26" customHeight="1"' : '';
      const cellsXml = cells.map((cell, cIdx) => {
        const ref = colIndexToLetter(cIdx) + rNum;
        let val = cell;
        let type = null;
        let styleId = rIdx === 0 ? 1 : 2;

        if (cell !== null && typeof cell === 'object' && !Array.isArray(cell)) {
          val = cell.v;
          if (cell.t) type = cell.t;
          if (typeof cell.s === 'number') styleId = cell.s;
        }

        if (val === null || val === undefined || val === '') {
          return `<c r="${ref}" s="${styleId}"/>`;
        }

        const isNum = type === 'n' || (type === null && typeof val === 'number' && Number.isFinite(val));
        if (isNum) {
          const n = Number(val);
          if (!Number.isFinite(n)) return `<c r="${ref}" s="${styleId}"/>`;
          return `<c r="${ref}" s="${styleId}" t="n"><v>${n}</v></c>`;
        }

        const safeText = escapeXml(guardFormulaText(val));
        return `<c r="${ref}" s="${styleId}" t="inlineStr"><is><t xml:space="preserve">${safeText}</t></is></c>`;
      }).join('');

      return `<row r="${rNum}"${htAttr}>${cellsXml}</row>`;
    }).join('');

    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      sheetViewsXml +
      '<sheetFormatPr defaultRowHeight="19"/>' +
      colsXml +
      '<sheetData>' + rowsXml + '</sheetData>' +
      '</worksheet>';
  }

  function buildWorkbookBytes(sheets) {
    if (!Array.isArray(sheets) || sheets.length === 0) {
      throw new Error('ไม่มีข้อมูลชีทสำหรับสร้างไฟล์ Excel');
    }

    const usedNames = new Set();
    const normalizedSheets = sheets.map((s) => ({
      name: sanitizeSheetName(s && s.name, usedNames),
      rows: (s && s.rows) || [],
      colWidths: (s && s.colWidths) || []
    }));

    const contentTypesXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      normalizedSheets.map((_, i) =>
        `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
      ).join('') +
      '</Types>';

    const rootRelsXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>';

    const workbookXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets>' +
      normalizedSheets.map((s, i) =>
        `<sheet name="${escapeXml(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`
      ).join('') +
      '</sheets></workbook>';

    const workbookRelsXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      normalizedSheets.map((_, i) =>
        `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`
      ).join('') +
      `<Relationship Id="rId${normalizedSheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
      '</Relationships>';

    const zipFiles = [
      { name: '[Content_Types].xml', data: contentTypesXml },
      { name: '_rels/.rels', data: rootRelsXml },
      { name: 'xl/workbook.xml', data: workbookXml },
      { name: 'xl/_rels/workbook.xml.rels', data: workbookRelsXml },
      { name: 'xl/styles.xml', data: buildStylesXml() }
    ];

    normalizedSheets.forEach((s, i) => {
      zipFiles.push({
        name: `xl/worksheets/sheet${i + 1}.xml`,
        data: buildWorksheetXml(s, i === 0)
      });
    });

    return buildZipBytes(zipFiles);
  }

  function buildWorkbookBlob(sheets) {
    const bytes = buildWorkbookBytes(sheets);
    return new Blob([bytes], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
  }

  const api = { buildWorkbookBlob, buildWorkbookBytes, sanitizeSheetName };
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
  if (root) {
    root.SmartGradeXlsx = api;
  }
})(typeof window !== 'undefined' ? window : null);
