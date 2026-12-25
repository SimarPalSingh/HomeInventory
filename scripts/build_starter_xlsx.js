#!/usr/bin/env node
/**
 * Zero-Dependency Styled .xlsx Workbook Builder for Home_Inventory_Master.xlsx
 * Generates a compliant OpenXML 4-sheet Excel workbook ready to upload straight
 * to simarpal1994@gmail.com's Google Drive or open in Microsoft Excel / Apple Numbers.
 */

import fs from 'node:fs';
import path from 'node:path';
import zlib from 'node:zlib';
import { fileURLToPath } from 'node:url';
import {
  DEFAULT_CATEGORIES,
  DEFAULT_LOCATIONS,
  DEFAULT_STORES,
  DEFAULT_UNITS,
  STARTER_ITEMS
} from '../js/defaultCatalog.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const OUTPUT_PATH = path.resolve(__dirname, '../Home_Inventory_Master.xlsx');

const OPEN_LABELS = {
  sealed: 'All Sealed',
  full: '1 Open (Full)',
  half: '1 Open (~Half)',
  low: '1 Open (Nearly Empty)'
};

function computeStatus(item) {
  if (Number(item.qty) <= 0) return 'OUT OF STOCK';
  if (Number(item.qty) <= Number(item.minQty)) return 'RUNNING LOW';
  return 'STOCKED';
}

function buildSheetsData() {
  const invHeaders = [
    'Item ID', 'Item Name', 'Icon', 'Category', 'Location',
    'Current Qty', 'Unit', 'Open Status', 'Min Threshold', 'Target Par',
    'Stock Status', 'Pin To Shop', 'In Cart', 'Preferred Store', 'Target Price ($)',
    'Brand / Notes', 'Barcode', 'Expiry Date', 'Updated At'
  ];

  const invRows = [
    invHeaders,
    ...STARTER_ITEMS.map((it) => [
      it.id,
      it.name,
      it.icon || '📦',
      it.category,
      it.location,
      Number(it.qty),
      it.unit,
      OPEN_LABELS[it.openStatus] || 'All Sealed',
      Number(it.minQty),
      Number(it.targetQty),
      computeStatus(it),
      it.pinnedToShop ? 'TRUE' : 'FALSE',
      it.inCart ? 'TRUE' : 'FALSE',
      it.store,
      it.targetPrice !== '' ? Number(it.targetPrice) : '',
      it.notes || '',
      it.barcode || '',
      it.expiryDate || '',
      it.updatedAt
    ])
  ];

  const shopHeaders = [
    'Priority', 'Item Name', 'Category', 'Location', 'Current Qty',
    'Target Par', 'Suggested Buy Qty', 'Unit', 'Preferred Store',
    'Target Price ($)', 'Est. Subtotal ($)', 'In Cart', 'Brand / Notes'
  ];

  const shopItems = STARTER_ITEMS.filter((it) => computeStatus(it) !== 'STOCKED' || it.pinnedToShop);
  const shopRows = [
    shopHeaders,
    ...shopItems.map((it) => {
      const st = computeStatus(it);
      const buyQty = Math.max(1, Math.ceil(Number(it.targetQty) - Number(it.qty)));
      const price = Number(it.targetPrice) || 0;
      return [
        st === 'OUT OF STOCK' ? '1 - URGENT (OUT)' : '2 - LOW STOCK',
        it.name,
        it.category,
        it.location,
        Number(it.qty),
        Number(it.targetQty),
        buyQty,
        it.unit,
        it.store,
        price > 0 ? price : '',
        price > 0 ? Math.round(price * buyQty * 100) / 100 : '',
        it.inCart ? 'YES' : 'NO',
        it.notes || ''
      ];
    })
  ];

  const actHeaders = [
    'Log ID', 'Timestamp', 'Action', 'Item Name',
    'Previous Qty', 'Change', 'New Qty', 'Location', 'Notes'
  ];
  const actRows = [
    actHeaders,
    [
      'act_init_001',
      '2026-12-25T08:00:00.000Z',
      'Initialized Workbook',
      'Starter Household Catalog',
      0,
      STARTER_ITEMS.length,
      STARTER_ITEMS.length,
      'All Rooms',
      'Uploaded to Google Drive (simarpal1994@gmail.com)'
    ]
  ];

  const metaHeaders = ['Categories', 'Locations', 'Stores', 'Units', 'Sync Revision'];
  const maxMeta = Math.max(
    DEFAULT_CATEGORIES.length,
    DEFAULT_LOCATIONS.length,
    DEFAULT_STORES.length,
    DEFAULT_UNITS.length
  );
  const metaRows = [metaHeaders];
  for (let i = 0; i < maxMeta; i++) {
    metaRows.push([
      DEFAULT_CATEGORIES[i] || '',
      DEFAULT_LOCATIONS[i] || '',
      DEFAULT_STORES[i] || '',
      DEFAULT_UNITS[i] || '',
      i === 0 ? 1 : ''
    ]);
  }

  return [
    {
      name: 'Inventory',
      rows: invRows,
      widths: [20, 30, 7, 25, 22, 13, 11, 20, 14, 12, 16, 12, 10, 19, 15, 42, 16, 14, 24],
      statusColIdx: 10
    },
    {
      name: 'Shopping_List',
      rows: shopRows,
      widths: [19, 30, 24, 20, 13, 12, 17, 11, 19, 15, 16, 10, 40],
      statusColIdx: -1
    },
    {
      name: 'Activity_Log',
      rows: actRows,
      widths: [18, 25, 22, 28, 13, 10, 10, 20, 42],
      statusColIdx: -1
    },
    {
      name: 'Settings_Meta',
      rows: metaRows,
      widths: [26, 22, 20, 14, 15],
      statusColIdx: -1
    }
  ];
}

function xmlEscape(val) {
  return String(val ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function colLetter(colIdx) {
  let n = colIdx + 1;
  let s = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function buildWorksheetXml(sheetSpec) {
  const colsXml = sheetSpec.widths
    .map((w, idx) => `<col min="${idx + 1}" max="${idx + 1}" width="${w}" customWidth="1"/>`)
    .join('');

  const rowsXml = sheetSpec.rows
    .map((row, rIdx) => {
      const rowNum = rIdx + 1;
      const cellsXml = row
        .map((cell, cIdx) => {
          const ref = `${colLetter(cIdx)}${rowNum}`;
          let styleId = rIdx === 0 ? 1 : 0; // 1 = Teal Bold Header
          if (rIdx > 0 && cIdx === sheetSpec.statusColIdx) {
            if (cell === 'OUT OF STOCK') styleId = 2;
            else if (cell === 'RUNNING LOW') styleId = 3;
            else if (cell === 'STOCKED') styleId = 4;
          }

          if (cell === '' || cell === null || cell === undefined) {
            return `<c r="${ref}" s="${styleId}"/>`;
          }
          if (typeof cell === 'number' && Number.isFinite(cell)) {
            return `<c r="${ref}" s="${styleId}"><v>${cell}</v></c>`;
          }
          return `<c r="${ref}" s="${styleId}" t="inlineStr"><is><t>${xmlEscape(cell)}</t></is></c>`;
        })
        .join('');
      const ht = rIdx === 0 ? ' ht="24" customHeight="1"' : '';
      return `<row r="${rowNum}"${ht}>${cellsXml}</row>`;
    })
    .join('');

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetViews>
    <sheetView workbookViewId="0">
      <pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>
    </sheetView>
  </sheetViews>
  <cols>${colsXml}</cols>
  <sheetData>${rowsXml}</sheetData>
</worksheet>`;
}

function buildStylesXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="5">
    <font><sz val="11"/><color rgb="FF0F172A"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FFB91C1C"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FFB45309"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF047857"/><name val="Calibri"/></font>
  </fonts>
  <fills count="6">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF0D9488"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEE2E2"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFD1FAE5"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFE2E8F0"/></left>
      <right style="thin"><color rgb="FFE2E8F0"/></right>
      <top style="thin"><color rgb="FFE2E8F0"/></top>
      <bottom style="thin"><color rgb="FFE2E8F0"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="5">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center"/></xf>
    <xf numFmtId="0" fontId="3" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center"/></xf>
    <xf numFmtId="0" fontId="4" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center"/></xf>
  </cellXfs>
</styleSheet>`;
}

// Minimal pure-Node ZIP builder (CRC32 + DeflateRaw)
const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    t[n] = c >>> 0;
  }
  return t;
})();

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c = CRC_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  }
  return (c ^ 0xffffffff) >>> 0;
}

function createZipArchive(files) {
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const file of files) {
    const nameBuf = Buffer.from(file.path, 'utf8');
    const rawBuf = Buffer.from(file.content, 'utf8');
    const compressed = zlib.deflateRawSync(rawBuf);
    const crc = crc32(rawBuf);

    const localHeader = Buffer.alloc(30);
    localHeader.writeUInt32LE(0x04034b50, 0);
    localHeader.writeUInt16LE(20, 4);
    localHeader.writeUInt16LE(0, 6);
    localHeader.writeUInt16LE(8, 8); // Deflate
    localHeader.writeUInt16LE(0, 10);
    localHeader.writeUInt16LE(0, 12);
    localHeader.writeUInt32LE(crc, 14);
    localHeader.writeUInt32LE(compressed.length, 18);
    localHeader.writeUInt32LE(rawBuf.length, 22);
    localHeader.writeUInt16LE(nameBuf.length, 26);
    localHeader.writeUInt16LE(0, 28);

    localParts.push(localHeader, nameBuf, compressed);

    const centralHeader = Buffer.alloc(46);
    centralHeader.writeUInt32LE(0x02014b50, 0);
    centralHeader.writeUInt16LE(20, 4);
    centralHeader.writeUInt16LE(20, 6);
    centralHeader.writeUInt16LE(0, 8);
    centralHeader.writeUInt16LE(8, 10);
    centralHeader.writeUInt16LE(0, 12);
    centralHeader.writeUInt16LE(0, 14);
    centralHeader.writeUInt32LE(crc, 16);
    centralHeader.writeUInt32LE(compressed.length, 20);
    centralHeader.writeUInt32LE(rawBuf.length, 24);
    centralHeader.writeUInt16LE(nameBuf.length, 28);
    centralHeader.writeUInt16LE(0, 30);
    centralHeader.writeUInt16LE(0, 32);
    centralHeader.writeUInt16LE(0, 34);
    centralHeader.writeUInt16LE(0, 36);
    centralHeader.writeUInt32LE(0, 38);
    centralHeader.writeUInt32LE(offset, 42);

    centralParts.push(centralHeader, nameBuf);
    offset += localHeader.length + nameBuf.length + compressed.length;
  }

  const centralBuf = Buffer.concat(centralParts);
  const endRecord = Buffer.alloc(22);
  endRecord.writeUInt32LE(0x06054b50, 0);
  endRecord.writeUInt16LE(0, 4);
  endRecord.writeUInt16LE(0, 6);
  endRecord.writeUInt16LE(files.length, 8);
  endRecord.writeUInt16LE(files.length, 10);
  endRecord.writeUInt32LE(centralBuf.length, 12);
  endRecord.writeUInt32LE(offset, 16);
  endRecord.writeUInt16LE(0, 20);

  return Buffer.concat([...localParts, centralBuf, endRecord]);
}

function generateWorkbook() {
  const sheets = buildSheetsData();

  const files = [
    {
      path: '[Content_Types].xml',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  ${sheets
    .map(
      (_, i) =>
        `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
    )
    .join('\n  ')}
</Types>`
    },
    {
      path: '_rels/.rels',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`
    },
    {
      path: 'xl/workbook.xml',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    ${sheets
      .map(
        (s, i) => `<sheet name="${xmlEscape(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`
      )
      .join('\n    ')}
  </sheets>
</workbook>`
    },
    {
      path: 'xl/_rels/workbook.xml.rels',
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${sheets
    .map(
      (_, i) =>
        `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`
    )
    .join('\n  ')}
  <Relationship Id="rId${sheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`
    },
    {
      path: 'xl/styles.xml',
      content: buildStylesXml()
    },
    ...sheets.map((s, i) => ({
      path: `xl/worksheets/sheet${i + 1}.xml`,
      content: buildWorksheetXml(s)
    }))
  ];

  const zipBuffer = createZipArchive(files);
  fs.writeFileSync(OUTPUT_PATH, zipBuffer);
  console.log(`Generated ${OUTPUT_PATH} (${zipBuffer.length} bytes, ${STARTER_ITEMS.length} starter items across ${sheets.length} tabs).`);
}

generateWorkbook();
