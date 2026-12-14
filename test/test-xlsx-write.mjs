// test/test-xlsx-write.mjs
// 验收 writeXlsx：改动隔离、原字节透传、inlineStr、merges/cols/ht 保留，并用 openpyxl 真打开。
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

import { unzip, zip } from '../server/zip.mjs';
import { readXlsx } from '../server/xlsx-read.mjs';
import { writeXlsx } from '../server/xlsx-write.mjs';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, '..');
const SAMPLE = path.join(ROOT, 'corpus', 'sample1.xlsx');
const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-write-test-'));

let checks = 0;
function ok(cond, msg) {
  if (!cond) throw new Error(msg);
  checks++;
  console.log('  ok  ' + msg);
}
function eq(actual, expected, msg) {
  assert.deepEqual(actual, expected);
  checks++;
  console.log('  ok  ' + msg);
}

function bytes(v) { return Buffer.from(v); }
function sameBytes(a, b) { return !!a && !!b && bytes(a).equals(bytes(b)); }

function entryList(buf) {
  const m = unzip(buf);
  return [...m.keys()];
}

function diffEntries(a, b) {
  const keys = new Set([...a.keys(), ...b.keys()]);
  const out = [];
  for (const k of keys) {
    const x = a.get(k);
    const y = b.get(k);
    if (!x || !y || !bytes(x).equals(bytes(y))) out.push(k);
  }
  return out.sort();
}

function cloneModel(orig) {
  const wb = structuredClone(orig.wb);
  const sheets = new Map();
  for (const [id, sh] of orig.sheets) sheets.set(id, structuredClone(sh));
  return { wb, sheets };
}

function sheetByName(orig, name) {
  const meta = orig.wb.sheets.find((s) => s.name === name);
  if (!meta) throw new Error('sheet not found: ' + name);
  return orig.sheets.get(meta.id);
}

function attr(tag, name) {
  const re = new RegExp(`(?:^|\\s)${name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}="([^"]*)"`);
  const m = re.exec(tag);
  return m ? m[1] : null;
}

function decodeEntities(s) {
  return String(s).replace(/&(#x?[0-9a-fA-F]+|amp|lt|gt|quot|apos);/g, (all, b) => {
    if (b === 'amp') return '&';
    if (b === 'lt') return '<';
    if (b === 'gt') return '>';
    if (b === 'quot') return '"';
    if (b === 'apos') return "'";
    if (b[0] === '#') {
      const cp = b[1] === 'x' || b[1] === 'X'
        ? parseInt(b.slice(2), 16)
        : parseInt(b.slice(1), 10);
      return Number.isFinite(cp) ? String.fromCodePoint(cp) : all;
    }
    return all;
  });
}

function normTarget(t) {
  let s = String(t).replace(/\\/g, '/').replace(/^\.\//, '');
  if (s.startsWith('/')) s = s.slice(1);
  if (!s.startsWith('xl/')) s = 'xl/' + s;
  return s;
}

function sheetPaths(buf) {
  const files = unzip(buf);
  const text = (p) => (files.get(p) ? bytes(files.get(p)).toString('utf8') : '');
  const rels = new Map();
  for (const m of text('xl/_rels/workbook.xml.rels').matchAll(/<Relationship\b[^>]*>/g)) {
    const id = attr(m[0], 'Id');
    const target = attr(m[0], 'Target');
    if (id && target) rels.set(id, normTarget(target));
  }
  const out = new Map();
  for (const m of text('xl/workbook.xml').matchAll(/<sheet\b[^>]*>/g)) {
    const name = decodeEntities(attr(m[0], 'name') || '');
    const rid = attr(m[0], 'r:id') || attr(m[0], 'id');
    out.set(name, rels.get(rid));
  }
  return out;
}

// 用 Python openpyxl 真打开，验证 Excel/WPS 语义，而不是只信自己的 XML。
function pyInspect(file, sheetIndex, cells, extra) {
  const code = [
    'import json,sys,openpyxl',
    'wb=openpyxl.load_workbook(sys.argv[1], data_only=False)',
    'ws=wb.worksheets[int(sys.argv[2])]',
    'out={c: ws[c].value for c in sys.argv[3].split(",") if c}',
    extra || '',
    'print(json.dumps(out, ensure_ascii=True, default=str))',
  ].join('\n');
  const stdout = execFileSync(
    'python',
    ['-I', '-c', code, file, String(sheetIndex), cells.join(',')],
    { encoding: 'utf8' },
  );
  return JSON.parse(stdout.trim());
}

function writeTmp(name, buf) {
  const p = path.join(tmpDir, name);
  fs.writeFileSync(p, buf);
  return p;
}

// 含 sharedStrings.xml 的最小 xlsx，专门验证“不碰 SST”。
function makeSstFixture() {
  const E = new Map();
  E.set('[Content_Types].xml', Buffer.from(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    + '<Default Extension="xml" ContentType="application/xml"/>'
    + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
    + '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
    + '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
    + '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
    + '</Types>', 'utf8'));
  E.set('_rels/.rels', Buffer.from(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
    + '</Relationships>', 'utf8'));
  E.set('xl/workbook.xml', Buffer.from(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
    + 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    + '<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>', 'utf8'));
  E.set('xl/_rels/workbook.xml.rels', Buffer.from(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
    + '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    + '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
    + '</Relationships>', 'utf8'));
  E.set('xl/styles.xml', Buffer.from(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    + '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
    + '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
    + '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
    + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    + '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
    + '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
    + '</styleSheet>', 'utf8'));
  E.set('xl/sharedStrings.xml', Buffer.from(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">'
    + '<si><t>旧值</t></si></sst>', 'utf8'));
  E.set('xl/worksheets/sheet1.xml', Buffer.from(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    + '<dimension ref="A1"/><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData>'
    + '</worksheet>', 'utf8'));
  return new Uint8Array(zip(E));
}

// ---------------------------------------------------------------------------

try {
  const sample = fs.readFileSync(SAMPLE);
  const orig = readXlsx(sample);
  const salesPath = sheetPaths(sample).get('销售');
  const notePath = sheetPaths(sample).get('说明');
  ok(salesPath && notePath, `样例 sheet part 解析: ${salesPath} / ${notePath}`);

  console.log('\n[1] 读 -> 不改 -> 写：逐条目字节一致');
  {
    const out = writeXlsx(orig, orig.wb, orig.sheets);
    const before = unzip(sample);
    const after = unzip(out);
    eq([...after.keys()], [...before.keys()], 'zip 条目名与顺序完全一致');
    const changed = diffEntries(before, after);
    eq(changed, [], '所有条目解压后字节完全一致');
    ok(out instanceof Uint8Array, '返回 Uint8Array');
  }

  console.log('\n[2] 只改 C3：只有 sheet1.xml 变，styles/SST 不动，读回是新值');
  {
    const m = cloneModel(orig);
    const sheet = sheetByName(orig, '销售');
    const modelSheet = m.sheets.get(sheet.id);
    const old = modelSheet.cells['2:2'];
    const oldStyle = old.s;
    modelSheet.cells['2:2'] = { ...old, v: 999999, f: null, t: 'n' };

    const out = writeXlsx(orig, m.wb, m.sheets);
    const before = unzip(sample);
    const after = unzip(out);
    eq(diffEntries(before, after), [salesPath], '只有销售表 part 变化');
    ok(sameBytes(before.get('xl/styles.xml'), after.get('xl/styles.xml')), 'styles.xml 字节不变');
    if (before.has('xl/sharedStrings.xml')) {
      ok(sameBytes(before.get('xl/sharedStrings.xml'), after.get('xl/sharedStrings.xml')),
        'sharedStrings.xml 字节不变');
    } else {
      ok(!after.has('xl/sharedStrings.xml'), '原文件无 SST，输出也不新增 SST');
    }
    ok(sameBytes(before.get(notePath), after.get(notePath)), '说明表 part 字节不变');

    const xml = bytes(after.get(salesPath)).toString('utf8');
    ok(/<c r="C3" s="4"><v>999999<\/v><\/c>/.test(xml), 'C3 写成数字，s=4 保留');
    ok(xml.includes('<mergeCell ref="A1:D1"/>'), '合并区 A1:D1 保留');
    ok(xml.includes('width="12"'), '列宽保留');
    ok(/<row r="1" ht="30"/.test(xml), '第 1 行行高 30pt 保留');

    const reread = readXlsx(out);
    const c3 = reread.sheets.get(sheet.id).cells['2:2'];
    eq(c3.v, 999999, '读回来 C3 是 999999');
    eq(c3.s, oldStyle, '读回来 C3 样式 id 未变');
    eq(c3.t, 'n', '读回来 C3 是数字类型');
    eq(reread.sheets.get(sheet.id).cells['10:2'].f, 'SUM(C3:C10)', '合计公式仍在');
  }

  console.log('\n[3] 改字符串格：输出 inlineStr，openpyxl 能打开');
  {
    const m = cloneModel(orig);
    const sheet = sheetByName(orig, '销售');
    const modelSheet = m.sheets.get(sheet.id);
    modelSheet.cells['2:0'] = { ...modelSheet.cells['2:0'], v: '上海', f: null, t: 's' };

    const out = writeXlsx(orig, m.wb, m.sheets);
    const after = unzip(out);
    const xml = bytes(after.get(salesPath)).toString('utf8');
    ok(/<c r="A3"[^>]*t="inlineStr"[^>]*><is><t>上海<\/t><\/is><\/c>/.test(xml),
      'A3 输出 t="inlineStr" + <is><t>');
    ok(!/<c r="A3"[^>]*t="s"/.test(xml), 'A3 不再引用 sharedStrings 下标');

    const file = writeTmp('test3.xlsx', out);
    const got = pyInspect(file, 0, ['A3', 'C3', 'A1']);
    eq(got.A3, '上海', 'openpyxl 读到 A3 = 上海');
    eq(got.C3, 128000, 'openpyxl 读到 C3 原值 128000');
    eq(got.A1, '2026 年销售数据', 'openpyxl 读到合并标题未坏');

    const r3 = readXlsx(out);
    const resaved = writeXlsx(r3, r3.wb, r3.sheets);
    eq(diffEntries(after, unzip(resaved)), [], '保存后读回再保存，逐条目字节幂等');

    // t 残留成旧类型也不该把字符串格写成空：以 v 的实际类型为准
    const stale = cloneModel(orig);
    const ss = stale.sheets.get(sheet.id);
    ss.cells['2:0'] = { ...ss.cells['2:0'], v: '上海', f: null, t: 'n' };
    const staleOut = writeXlsx(orig, stale.wb, stale.sheets);
    const staleXml = bytes(unzip(staleOut).get(salesPath)).toString('utf8');
    ok(/<c r="A3"[^>]*t="inlineStr"[^>]*><is><t>上海<\/t><\/is><\/c>/.test(staleXml),
      'v 是字符串但 t 残留为 n 时仍按 inlineStr 写');
  }

  console.log('\n[4] 新增合并区 + 改列宽/行高：openpyxl 仍能打开');
  {
    const m = cloneModel(orig);
    const sheet = sheetByName(orig, '销售');
    const modelSheet = m.sheets.get(sheet.id);
    modelSheet.merges.push({ r1: 11, c1: 0, r2: 11, c2: 3 }); // A12:D12
    modelSheet.colWidths['0'] = 200; // px
    modelSheet.rowHeights['11'] = 48; // px -> 36pt

    const out = writeXlsx(orig, m.wb, m.sheets);
    const file = writeTmp('test4.xlsx', out);
    const code = [
      'import json,sys,openpyxl',
      'wb=openpyxl.load_workbook(sys.argv[1], data_only=False)',
      'ws=wb.worksheets[int(sys.argv[2])]',
      'out={',
      ' "merges": [str(r) for r in ws.merged_cells.ranges],',
      ' "wA": ws.column_dimensions["A"].width,',
      ' "h12": ws.row_dimensions[12].height,',
      ' "A1": ws["A1"].value,',
      '}',
      'print(json.dumps(out, ensure_ascii=True, default=str))',
    ].join('\n');
    const stdout = execFileSync('python', ['-I', '-c', code, file, '0'], { encoding: 'utf8' });
    const got = JSON.parse(stdout.trim());
    ok(got.merges.includes('A1:D1'), 'openpyxl 仍看到原合并区 A1:D1');
    ok(got.merges.includes('A12:D12'), 'openpyxl 看到新增合并区 A12:D12');
    ok(Math.abs(got.wA - 27.8571) < 0.02, `A 列宽约 27.86 字符（实际 ${got.wA}）`);
    ok(Math.abs(got.h12 - 36) < 0.01, `第 12 行高 36pt（实际 ${got.h12}）`);

    const reread = readXlsx(out);
    const rs = reread.sheets.get(sheet.id);
    ok(rs.merges.some((x) => x.r1 === 11 && x.c1 === 0 && x.r2 === 11 && x.c2 === 3),
      'readXlsx 读回新增合并区');
    eq(rs.colWidths['0'], 200, 'readXlsx 读回列宽 200px');
    eq(rs.rowHeights['11'], 48, 'readXlsx 读回行高 48px');
  }

  console.log('\n[5] 原始文件带 sharedStrings.xml：修改后 SST 原字节不动');
  {
    const fixture = makeSstFixture();
    const forig = readXlsx(fixture);
    const noop = writeXlsx(forig, forig.wb, forig.sheets);
    const fb = unzip(fixture);
    const fn = unzip(noop);
    eq(diffEntries(fb, fn), [], 'SST 样本不改时逐条目字节一致');

    const m = cloneModel(forig);
    m.sheets.get('s0').cells['0:0'] = { ...m.sheets.get('s0').cells['0:0'], v: '新值', f: null, t: 's' };
    const out = writeXlsx(forig, m.wb, m.sheets);
    const after = unzip(out);
    eq(diffEntries(fb, after), ['xl/worksheets/sheet1.xml'], 'SST 样本只改 sheet1.xml');
    ok(sameBytes(fb.get('xl/sharedStrings.xml'), after.get('xl/sharedStrings.xml')),
      'sharedStrings.xml 字节完全不变');
    ok(bytes(after.get('xl/sharedStrings.xml')).toString('utf8').includes('旧值'),
      'SST 里仍是旧值（没有被写入）');
    const xml = bytes(after.get('xl/worksheets/sheet1.xml')).toString('utf8');
    ok(/<c r="A1"[^>]*t="inlineStr"[^>]*><is><t>新值<\/t><\/is><\/c>/.test(xml),
      '改后的 A1 是 inlineStr 新值');

    const file = writeTmp('test5.xlsx', out);
    const got = pyInspect(file, 0, ['A1']);
    eq(got.A1, '新值', 'openpyxl 读到 A1 = 新值');
  }

  console.log('\n[6] 原地改 Sheet（MCP 的 Object.assign 路径）也能检测到');
  {
    const o = readXlsx(sample);
    const s = o.sheets.get('s0');
    s.cells['2:2'] = { ...s.cells['2:2'], v: 777, f: null, t: 'n' };
    const out = writeXlsx(o, o.wb, o.sheets);
    eq(diffEntries(unzip(sample), unzip(out)), [salesPath], '原地改 C3 仍只重写 sheet1.xml');
    eq(readXlsx(out).sheets.get('s0').cells['2:2'].v, 777, '原地改的值写进去了');

    const plain = {};
    for (const [id, sh] of o.sheets) plain[id] = sh;
    const out2 = writeXlsx(o, o.wb, plain);
    eq(readXlsx(out2).sheets.get('s0').cells['2:2'].v, 777, 'sheets 传普通对象也能写');
  }

  console.log(`\nALL PASS: ${checks} checks`);
} catch (err) {
  console.error('\nFAIL: ' + err.message);
  if (err.stack) console.error(err.stack);
  process.exitCode = 1;
} finally {
  fs.rmSync(tmpDir, { recursive: true, force: true });
}
