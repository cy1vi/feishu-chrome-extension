const XLSX_MIME_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const UTF8_FLAG = 0x0800;
const ZIP_STORE = 0;
const textEncoder = new TextEncoder();
const crc32Table = buildCrc32Table();

function buildCrc32Table() {
  const table = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let j = 0; j < 8; j++) {
      c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
    }
    table[i] = c >>> 0;
  }
  return table;
}

function crc32(bytes) {
  let crc = 0xFFFFFFFF;
  for (const byte of bytes) {
    crc = crc32Table[(crc ^ byte) & 0xFF] ^ (crc >>> 8);
  }
  return (crc ^ 0xFFFFFFFF) >>> 0;
}

function writeUInt16LE(target, offset, value) {
  target[offset] = value & 0xFF;
  target[offset + 1] = (value >>> 8) & 0xFF;
}

function writeUInt32LE(target, offset, value) {
  target[offset] = value & 0xFF;
  target[offset + 1] = (value >>> 8) & 0xFF;
  target[offset + 2] = (value >>> 16) & 0xFF;
  target[offset + 3] = (value >>> 24) & 0xFF;
}

function concatUint8Arrays(chunks) {
  const total = chunks.reduce((sum, chunk) => sum + chunk.length, 0);
  const output = new Uint8Array(total);
  let offset = 0;
  for (const chunk of chunks) {
    output.set(chunk, offset);
    offset += chunk.length;
  }
  return output;
}

function encodeUtf8(text) {
  return textEncoder.encode(text);
}

function escapeXml(value) {
  return String(value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function sanitizeSheetName(rawName = 'Sheet1') {
  const cleaned = String(rawName || '')
    .replace(/\.(xlsx|xls)$/i, '')
    .replace(/[:\\/?*\[\]]/g, '')
    .replace(/^'+|'+$/g, '')
    .trim();
  return (cleaned || 'Sheet1').slice(0, 31);
}

function columnName(columnIndex) {
  let n = columnIndex;
  let name = '';
  while (n > 0) {
    const remainder = (n - 1) % 26;
    name = String.fromCharCode(65 + remainder) + name;
    n = Math.floor((n - 1) / 26);
  }
  return name;
}

function cellRef(rowIndex, columnIndex) {
  return `${columnName(columnIndex)}${rowIndex}`;
}

function isSyntheticLeadingRow(firstRow, secondRow) {
  if (!firstRow || !secondRow) return false;

  const firstValues = firstRow.map(v => String(v ?? '').trim()).filter(Boolean);
  if (firstValues.length < 5) return false;

  const uniqueFirst = [...new Set(firstValues)];
  if (uniqueFirst.length !== 1 || uniqueFirst[0] !== '1') return false;

  const secondValues = secondRow.map(v => String(v ?? '').trim()).filter(Boolean);
  if (secondValues.length < Math.max(3, firstValues.length - 2)) return false;

  const uniqueSecondCount = new Set(secondValues).size;
  const hasHourlyHeaders = secondValues.some(v => /^\d+\s*点$/.test(v));
  const hasTableHeaderText = secondValues.some(v => /月|日|曲线|负荷|工作日|非工作日|星期|节假日/.test(v));
  return uniqueSecondCount >= 3 && (hasHourlyHeaders || hasTableHeaderText);
}

function stripSyntheticLeadingRows(rows) {
  const cleaned = [...rows];
  if (cleaned.length > 1) {
    cleaned.shift();
  }
  return cleaned;
}

function normalizeTableData(tableData) {
  if (!Array.isArray(tableData) || !tableData.length) {
    throw new Error('tableData must contain at least one row');
  }

  const rawRows = tableData.map((row) => {
    if (Array.isArray(row)) {
      return row.map(cell => cell == null ? '' : String(cell));
    }
    return [row == null ? '' : String(row)];
  });

  const rows = stripSyntheticLeadingRows(rawRows);
  if (!rows.length) {
    throw new Error('tableData became empty after cleanup');
  }

  const rowCount = rows.length;
  const colCount = Math.max(1, ...rows.map(row => row.length));
  return { rows, rowCount, colCount };
}

function buildSheetXml(rows, rowCount, colCount) {
  const sheetRows = rows.map((row, rowIndex) => {
    const cells = [];
    for (let colIndex = 0; colIndex < colCount; colIndex++) {
      const value = String(row[colIndex] ?? '');
      if (value === '') continue;
      const ref = cellRef(rowIndex + 1, colIndex + 1);
      cells.push(`<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${escapeXml(value)}</t></is></c>`);
    }
    return `<row r="${rowIndex + 1}">${cells.join('')}</row>`;
  }).join('');

  const lastRef = cellRef(rowCount, colCount);
  return [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
    `<dimension ref="A1:${lastRef}"/>`,
    '<sheetViews><sheetView workbookViewId="0"/></sheetViews>',
    '<sheetFormatPr defaultRowHeight="15"/>',
    `<sheetData>${sheetRows}</sheetData>`,
    '</worksheet>',
  ].join('');
}

function buildZip(entries) {
  const files = entries.map(({ name, data }) => {
    const fileName = encodeUtf8(name);
    const payload = data instanceof Uint8Array ? data : encodeUtf8(String(data));
    return {
      name,
      fileName,
      payload,
      crc: crc32(payload),
    };
  });

  const chunks = [];
  const centralDirectory = [];
  let offset = 0;

  for (const file of files) {
    const localHeader = new Uint8Array(30 + file.fileName.length);
    writeUInt32LE(localHeader, 0, 0x04034B50);
    writeUInt16LE(localHeader, 4, 20);
    writeUInt16LE(localHeader, 6, UTF8_FLAG);
    writeUInt16LE(localHeader, 8, ZIP_STORE);
    writeUInt16LE(localHeader, 10, 0);
    writeUInt16LE(localHeader, 12, 0);
    writeUInt32LE(localHeader, 14, file.crc);
    writeUInt32LE(localHeader, 18, file.payload.length);
    writeUInt32LE(localHeader, 22, file.payload.length);
    writeUInt16LE(localHeader, 26, file.fileName.length);
    writeUInt16LE(localHeader, 28, 0);
    localHeader.set(file.fileName, 30);

    chunks.push(localHeader, file.payload);

    const centralHeader = new Uint8Array(46 + file.fileName.length);
    writeUInt32LE(centralHeader, 0, 0x02014B50);
    writeUInt16LE(centralHeader, 4, 20);
    writeUInt16LE(centralHeader, 6, 20);
    writeUInt16LE(centralHeader, 8, UTF8_FLAG);
    writeUInt16LE(centralHeader, 10, ZIP_STORE);
    writeUInt16LE(centralHeader, 12, 0);
    writeUInt16LE(centralHeader, 14, 0);
    writeUInt32LE(centralHeader, 16, file.crc);
    writeUInt32LE(centralHeader, 20, file.payload.length);
    writeUInt32LE(centralHeader, 24, file.payload.length);
    writeUInt16LE(centralHeader, 28, file.fileName.length);
    writeUInt16LE(centralHeader, 30, 0);
    writeUInt16LE(centralHeader, 32, 0);
    writeUInt16LE(centralHeader, 34, 0);
    writeUInt16LE(centralHeader, 36, 0);
    writeUInt32LE(centralHeader, 38, 0);
    writeUInt32LE(centralHeader, 42, offset);
    centralHeader.set(file.fileName, 46);

    centralDirectory.push(centralHeader);
    offset += localHeader.length + file.payload.length;
  }

  const centralDirectoryBytes = concatUint8Arrays(centralDirectory);
  const endOfCentralDirectory = new Uint8Array(22);
  writeUInt32LE(endOfCentralDirectory, 0, 0x06054B50);
  writeUInt16LE(endOfCentralDirectory, 4, 0);
  writeUInt16LE(endOfCentralDirectory, 6, 0);
  writeUInt16LE(endOfCentralDirectory, 8, files.length);
  writeUInt16LE(endOfCentralDirectory, 10, files.length);
  writeUInt32LE(endOfCentralDirectory, 12, centralDirectoryBytes.length);
  writeUInt32LE(endOfCentralDirectory, 16, offset);
  writeUInt16LE(endOfCentralDirectory, 20, 0);

  return concatUint8Arrays([...chunks, centralDirectoryBytes, endOfCentralDirectory]);
}

export function buildWorkbookXlsx(tableData, options = {}) {
  const { rows, rowCount, colCount } = normalizeTableData(tableData);
  const sheetName = sanitizeSheetName(options.sheetName);
  const nowIso = new Date().toISOString();
  const sheetXml = buildSheetXml(rows, rowCount, colCount);

  return buildZip([
    {
      name: '[Content_Types].xml',
      data: [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>',
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>',
        '</Types>',
      ].join(''),
    },
    {
      name: '_rels/.rels',
      data: [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>',
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>',
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>',
        '</Relationships>',
      ].join(''),
    },
    {
      name: 'docProps/app.xml',
      data: [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">',
        '<Application>Cursor Feishu Downloader</Application>',
        '</Properties>',
      ].join(''),
    },
    {
      name: 'docProps/core.xml',
      data: [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">',
        '<dc:title>Feishu Export</dc:title>',
        '<dc:creator>Cursor</dc:creator>',
        `<dcterms:created xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:created>`,
        `<dcterms:modified xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:modified>`,
        '</cp:coreProperties>',
      ].join(''),
    },
    {
      name: 'xl/workbook.xml',
      data: [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">',
        '<sheets>',
        `<sheet name="${escapeXml(sheetName)}" sheetId="1" r:id="rId1"/>`,
        '</sheets>',
        '</workbook>',
      ].join(''),
    },
    {
      name: 'xl/_rels/workbook.xml.rels',
      data: [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>',
        '</Relationships>',
      ].join(''),
    },
    {
      name: 'xl/worksheets/sheet1.xml',
      data: sheetXml,
    },
  ]);
}

export { XLSX_MIME_TYPE, buildZip };
