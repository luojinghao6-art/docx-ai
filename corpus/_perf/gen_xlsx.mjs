// 生成 5 万行 × 20 列的 xlsx（含 5 万条公式，测解析/重算）
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { zip } from '../../server/zip.mjs';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROWS = Number(process.argv[2] || 50000);
const COLS = Number(process.argv[3] || 20);
const OUT = process.argv[4] || path.join(HERE, 'big.xlsx');
const POOL = 500;

const colName = (c) => { let s = ''; c += 1; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; };
function esc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }

// 共享字符串池
let sst = `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${POOL}" uniqueCount="${POOL}">`;
for (let i = 0; i < POOL; i++) sst += `<si><t>数据项 ${i} · 华东区域销售汇总</t></si>`;
sst += '</sst>';

const parts = [];
parts.push('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>');
parts.push(`<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:${colName(COLS - 1)}${ROWS}"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="18"/>`);
parts.push('<cols>');
for (let c = 0; c < COLS; c++) parts.push(`<col min="${c + 1}" max="${c + 1}" width="${c < 10 ? 12 : 20}" customWidth="1"/>`);
parts.push('</cols><sheetData>');
for (let r = 0; r < ROWS; r++) {
  parts.push(`<row r="${r + 1}">`);
  for (let c = 0; c < COLS; c++) {
    const ref = colName(c) + (r + 1);
    if (c === COLS - 1) {
      // 最后一列：公式引用本行前两列
      parts.push(`<c r="${ref}"><f>A${r + 1}+B${r + 1}</f><v>0</v></c>`);
    } else if (c < 10) {
      parts.push(`<c r="${ref}"><v>${(r * 7 + c * 13) % 100000}</v></c>`);
    } else {
      parts.push(`<c r="${ref}" t="s"><v>${(r * 9 + c) % POOL}</v></c>`);
    }
  }
  parts.push('</row>');
}
parts.push('</sheetData><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>');
const sheetXml = parts.join('');

const workbook = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="数据" sheetId="1" r:id="rId1"/></sheets></workbook>`;
const wbRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>`;
const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>`;
const ct = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>`;
const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`;

const files = new Map([
  ['[Content_Types].xml', Buffer.from(ct)],
  ['_rels/.rels', Buffer.from(rootRels)],
  ['xl/workbook.xml', Buffer.from(workbook)],
  ['xl/_rels/workbook.xml.rels', Buffer.from(wbRels)],
  ['xl/styles.xml', Buffer.from(styles)],
  ['xl/sharedStrings.xml', Buffer.from(sst)],
  ['xl/worksheets/sheet1.xml', Buffer.from(sheetXml)],
]);
const buf = zip(files);
fs.writeFileSync(OUT, buf);
console.log(JSON.stringify({ out: OUT, rows: ROWS, cols: COLS, cells: ROWS * COLS, formulas: ROWS, bytes: buf.length, xmlBytes: Buffer.byteLength(sheetXml) }));
