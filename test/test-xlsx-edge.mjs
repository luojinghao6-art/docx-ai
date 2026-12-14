// node test/test-xlsx-edge.mjs
// 针对已实测确认的 5 个 xlsx 读写 bug，用内存构造的最小 xlsx 逐条验证：
//   1. 共享/数组公式坍缩
//   2. 隐藏行列属性丢失
//   3. 公式缓存值丢失 / fullCalcOnLoad
//   4. 无 r 属性的 <c> 整格丢失
//   5. t="d" 日期被当数字
import assert from 'node:assert/strict';
import { zip, unzip } from '../server/zip.mjs';
import { readXlsx } from '../server/xlsx-read.mjs';
import { writeXlsx } from '../server/xlsx-write.mjs';

const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

// 内存拼一个最小 xlsx；sheets/rels 固定，worksheet 内容由调用方给。
function makeXlsx(sheetXml, opts = {}) {
  const files = new Map();
  files.set('xl/workbook.xml', Buffer.from(
    XML_HEAD
    + '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
    + 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    + '<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets>'
    + (opts.calcPr || '')
    + '</workbook>', 'utf8'));
  files.set('xl/_rels/workbook.xml.rels', Buffer.from(
    XML_HEAD
    + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    + '<Relationship Id="rId1" '
    + 'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
    + 'Target="worksheets/sheet1.xml"/>'
    + '</Relationships>', 'utf8'));
  files.set('xl/worksheets/sheet1.xml', Buffer.from(
    XML_HEAD
    + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    + sheetXml
    + '</worksheet>', 'utf8'));
  return new Uint8Array(zip(files));
}

function sheetText(pkg) {
  return Buffer.from(unzip(pkg).get('xl/worksheets/sheet1.xml')).toString('utf8');
}
function partText(pkg, path) {
  const b = unzip(pkg).get(path);
  return b ? Buffer.from(b).toString('utf8') : null;
}
function cellOf(out, key) {
  return out.sheets.get('s0').cells[key];
}
function cloneModel(orig) {
  const wb = structuredClone(orig.wb);
  const sheets = new Map();
  for (const [id, sh] of orig.sheets) sheets.set(id, structuredClone(sh));
  return { wb, sheets };
}
function attrOf(tag, name) {
  const re = new RegExp(`(?:^|\\s)${name}="([^"]*)"`);
  const m = re.exec(tag);
  return m ? m[1] : null;
}
// 从 XML 里抠出某个 r= 的 <c>/<row>/<col> 标签文本。
function tagsWith(xml, tag, attrName, attrValue) {
  const re = new RegExp(`<${tag}\\b[^>]*>`, 'g');
  const out = [];
  let m;
  while ((m = re.exec(xml))) {
    if (attrName == null || attrOf(m[0], attrName) === attrValue) out.push(m[0]);
  }
  return out;
}
function diffEntries(a, b) {
  const A = unzip(a);
  const B = unzip(b);
  const changed = [];
  for (const k of new Set([...A.keys(), ...B.keys()])) {
    const x = A.get(k);
    const y = B.get(k);
    if (!x || !y || !Buffer.from(x).equals(Buffer.from(y))) changed.push(k);
  }
  return changed.sort();
}

const checks = [];
function check(name, fn) {
  try {
    fn();
    checks.push({ ok: true, name });
    console.log('ok   - ' + name);
  } catch (err) {
    checks.push({ ok: false, name, err });
    console.log('FAIL - ' + name);
    console.error(err && err.stack ? err.stack : err);
  }
}

// ---------------------------------------------------------------------------
// 1. 共享/数组公式：从属格 f=null 也不能回写成静态值
// ---------------------------------------------------------------------------
check('1. 共享/数组公式保留 <f> 属性与从属关系', () => {
  const pkg = makeXlsx(
    '<dimension ref="A1:C3"/>'
    + '<sheetData>'
    + '<row r="1">'
    + '<c r="A1"><f t="shared" ref="A1:A3" si="0">B1+1</f><v>2</v></c>'
    + '<c r="B1"><v>10</v></c>'
    + '<c r="C1"><f t="array" ref="C1:C3">SUM(B1:B3)</f><v>60</v></c>'
    + '</row>'
    + '<row r="2">'
    + '<c r="A2"><f t="shared" si="0"/><v>3</v></c>'
    + '<c r="B2"><v>20</v></c>'
    + '</row>'
    + '<row r="3">'
    + '<c r="A3"><f t="shared" si="0"/><v>4</v></c>'
    + '<c r="B3"><v>30</v></c>'
    + '</row>'
    + '</sheetData>',
  );
  const orig = readXlsx(pkg);

  const a1 = cellOf(orig, '0:0');
  assert.equal(a1.f, 'B1+1');
  assert.deepEqual(a1.fAttrs, { t: 'shared', ref: 'A1:A3', si: '0' });

  const a2 = cellOf(orig, '1:0');
  assert.equal(a2.f, null, '从属格原文 <f/> 文本应为空');
  assert.deepEqual(a2.fAttrs, { t: 'shared', si: '0' }, '从属格 si 必须保留');
  assert.equal(a2.v, 3);

  const a3 = cellOf(orig, '2:0');
  assert.deepEqual(a3.fAttrs, { t: 'shared', si: '0' });

  const c1 = cellOf(orig, '0:2');
  assert.equal(c1.f, 'SUM(B1:B3)');
  assert.deepEqual(c1.fAttrs, { t: 'array', ref: 'C1:C3' });

  // 改一个无关的格子触发 sheet 重写
  const m = cloneModel(orig);
  m.sheets.get('s0').cells['0:1'] = { ...m.sheets.get('s0').cells['0:1'], v: 11, f: null, t: 'n' };
  const out = writeXlsx(orig, m.wb, m.sheets);
  const xml = sheetText(out);

  assert.ok(xml.includes('<f t="shared" ref="A1:A3" si="0">B1+1</f>'), '共享公式主格原样写回');
  assert.equal((xml.match(/<f t="shared" si="0"\/>/g) || []).length, 2,
    '两个从属格都写成空 <f t="shared" si="0"/>');
  assert.ok(xml.includes('<f t="array" ref="C1:C3">SUM(B1:B3)</f>'), '数组公式原样写回');
  assert.ok(/<c r="A2"[^>]*><f t="shared" si="0"\/><v>3<\/v><\/c>/.test(xml),
    'A2 仍是公式格，不是纯静态值');
  assert.ok(/<c r="A3"[^>]*><f t="shared" si="0"\/><v>4<\/v><\/c>/.test(xml),
    'A3 仍是公式格，不是纯静态值');

  // 读回仍能识别从属公式
  const reread = readXlsx(out);
  assert.equal(cellOf(reread, '1:0').f, null);
  assert.deepEqual(cellOf(reread, '1:0').fAttrs, { t: 'shared', si: '0' });
  assert.equal(cellOf(reread, '0:2').f, 'SUM(B1:B3)');
  assert.deepEqual(cellOf(reread, '0:2').fAttrs, { t: 'array', ref: 'C1:C3' });
});

// ---------------------------------------------------------------------------
// 2. 隐藏行列：col/row 的 hidden/style/outlineLevel/collapsed 不能丢
// ---------------------------------------------------------------------------
check('2. 隐藏行列属性编辑后保留（含无宽度的隐藏列、空隐藏行）', () => {
  const pkg = makeXlsx(
    '<dimension ref="A1:C3"/>'
    + '<cols>'
    + '<col min="2" max="2" hidden="1" style="3" outlineLevel="2" collapsed="1" width="9"/>'
    + '<col min="3" max="3" hidden="1" style="4"/>'
    + '</cols>'
    + '<sheetData>'
    + '<row r="1"><c r="A1"><v>1</v></c></row>'
    + '<row r="2" hidden="1" style="5" customFormat="1" outlineLevel="1" collapsed="1">'
    + '<c r="A2"><v>2</v></c></row>'
    + '<row r="3" hidden="1" collapsed="1"/>'
    + '</sheetData>',
  );
  const orig = readXlsx(pkg);
  const s = orig.sheets.get('s0');

  assert.deepEqual(s.colWidths[1], 68, '宽度 9 字符 -> 68px');
  assert.equal(s.colWidths[2], undefined, '无 width 的隐藏列不进 colWidths');
  assert.equal(s.colMeta.length, 2, '两条 <col> 都进 colMeta');
  assert.equal(s.rowMeta[1].includes('hidden="1"'), true);
  assert.equal(s.rowMeta[2].includes('hidden="1"'), true, '空隐藏行也保留');

  const m = cloneModel(orig);
  m.sheets.get('s0').cells['0:0'] = { ...m.sheets.get('s0').cells['0:0'], v: 100, f: null, t: 'n' };
  const out = writeXlsx(orig, m.wb, m.sheets);
  const xml = sheetText(out);

  const col2 = tagsWith(xml, 'col', 'min', '2')[0];
  assert.ok(col2, '第 2 列 <col> 仍在');
  assert.equal(attrOf(col2, 'hidden'), '1', 'col hidden 保留');
  assert.equal(attrOf(col2, 'style'), '3', 'col style 保留');
  assert.equal(attrOf(col2, 'outlineLevel'), '2', 'col outlineLevel 保留');
  assert.equal(attrOf(col2, 'collapsed'), '1', 'col collapsed 保留');
  assert.equal(attrOf(col2, 'max'), '2', 'col max 保留');
  assert.equal(attrOf(col2, 'width'), '9', 'col width 保留');

  const col3 = tagsWith(xml, 'col', 'min', '3')[0];
  assert.ok(col3, '无宽度的隐藏列仍在');
  assert.equal(attrOf(col3, 'hidden'), '1');
  assert.equal(attrOf(col3, 'style'), '4');

  const row2 = tagsWith(xml, 'row', 'r', '2')[0];
  assert.ok(row2, '第 2 行 <row> 仍在');
  assert.equal(attrOf(row2, 'hidden'), '1');
  assert.equal(attrOf(row2, 'style'), '5');
  assert.equal(attrOf(row2, 'customFormat'), '1');
  assert.equal(attrOf(row2, 'outlineLevel'), '1');
  assert.equal(attrOf(row2, 'collapsed'), '1');

  const row3 = tagsWith(xml, 'row', 'r', '3')[0];
  assert.ok(row3, '无格子的空隐藏行仍在');
  assert.equal(attrOf(row3, 'hidden'), '1');
  assert.equal(attrOf(row3, 'collapsed'), '1');

  const reread = readXlsx(out);
  const rs = reread.sheets.get('s0');
  assert.equal(rs.colMeta.length, 2);
  assert.equal(rs.rowMeta[1].includes('hidden="1"'), true);
  assert.equal(rs.rowMeta[2].includes('hidden="1"'), true);
});

// ---------------------------------------------------------------------------
// 3. 公式缓存：求值失败保留原 <v>；回写公式格带 <v> 且 workbook 置 fullCalcOnLoad
// ---------------------------------------------------------------------------
check('3. 求值失败保留缓存值，回写带 <v> 并置 fullCalcOnLoad', () => {
  const pkg = makeXlsx(
    '<dimension ref="A1:D2"/>'
    + '<sheetData>'
    + '<row r="1">'
    + '<c r="A1"><f>VLOOKUP(B1,X:Y,2,0)</f><v>42</v></c>'
    + '<c r="D1" t="str"><f>CONCAT(A1,B1)</f><v>hello</v></c>'
    + '</row>'
    + '<row r="2">'
    + '<c r="A2"><f>SUM(B1:B2)</f><v>7</v></c>'
    + '<c r="B1"><v>3</v></c>'
    + '<c r="B2"><v>4</v></c>'
    + '</row>'
    + '</sheetData>',
    { calcPr: '<calcPr calcId="99"/>' }, // 有 calcPr 但没有 fullCalcOnLoad
  );
  const orig = readXlsx(pkg);

  assert.equal(cellOf(orig, '0:0').f, 'VLOOKUP(B1,X:Y,2,0)');
  assert.equal(cellOf(orig, '0:0').v, 42, '不支持的公式求值失败后必须保留缓存 42');
  assert.equal(cellOf(orig, '0:0').t, 'n');
  assert.equal(cellOf(orig, '0:3').v, 'hello', '字符串缓存值保留');
  assert.equal(cellOf(orig, '0:3').t, 's');
  assert.equal(cellOf(orig, '1:0').v, 7, '支持的公式正常求值');

  const m = cloneModel(orig);
  // 改一个数据格触发重写
  m.sheets.get('s0').cells['1:1'] = { ...m.sheets.get('s0').cells['1:1'], v: 5, f: null, t: 'n' };
  const out = writeXlsx(orig, m.wb, m.sheets);
  const xml = sheetText(out);

  assert.ok(/<c r="A1"[^>]*><f>VLOOKUP\(B1,X:Y,2,0\)<\/f><v>42<\/v><\/c>/.test(xml),
    '公式格 A1 回写缓存 <v>42</v>');
  assert.ok(/<c r="D1"[^>]*t="str"[^>]*><f>CONCAT\(A1,B1\)<\/f><v>hello<\/v><\/c>/.test(xml),
    '字符串公式缓存回写 t="str" + <v>hello</v>');

  const wbXml = partText(out, 'xl/workbook.xml');
  assert.ok(/<calcPr\b[^>]*fullCalcOnLoad="1"[^>]*\/>/.test(wbXml),
    'workbook.xml 的 calcPr 被置 fullCalcOnLoad="1"');
  assert.ok(/calcId="99"/.test(wbXml), '原有 calcPr 属性不丢');

  const reread = readXlsx(out);
  assert.equal(cellOf(reread, '0:0').v, 42, '读回 A1 缓存仍是 42');
  assert.equal(cellOf(reread, '0:0').f, 'VLOOKUP(B1,X:Y,2,0)');
  assert.equal(cellOf(reread, '0:3').v, 'hello');
});

// ---------------------------------------------------------------------------
// 4. 无 r 属性的 <c>：按行内顺序补位，不能整格丢
// ---------------------------------------------------------------------------
check('4. 无 r 的 <c> 按行内顺序补位', () => {
  const pkg = makeXlsx(
    '<dimension ref="A1:C2"/>'
    + '<sheetData>'
    + '<row r="1">'
    + '<c t="inlineStr"><is><t>a</t></is></c>'
    + '<c><v>1</v></c>'
    + '<c t="inlineStr"><is><t>c</t></is></c>'
    + '</row>'
    + '<row>'
    + '<c><v>2</v></c>'
    + '</row>'
    + '</sheetData>',
  );
  const orig = readXlsx(pkg);

  assert.equal(cellOf(orig, '0:0').v, 'a', '第一个无 r 格子补到 A1');
  assert.equal(cellOf(orig, '0:1').v, 1, '第二个无 r 格子补到 B1');
  assert.equal(cellOf(orig, '0:2').v, 'c', '第三个无 r 格子补到 C1');
  // 行号也缺省时顺序补位
  assert.equal(cellOf(orig, '1:0').v, 2, '无 r 的行补到第 2 行 A2');

  const m = cloneModel(orig);
  m.sheets.get('s0').cells['0:2'] = { ...m.sheets.get('s0').cells['0:2'], v: 'cc', f: null, t: 's' };
  const out = writeXlsx(orig, m.wb, m.sheets);
  const xml = sheetText(out);

  for (const ref of ['A1', 'B1', 'C1', 'A2']) {
    assert.ok(xml.includes(`r="${ref}"`), '补位后输出带 ' + ref);
  }
  assert.ok(/<c r="A1"[^>]*t="inlineStr"[^>]*><is><t>a<\/t><\/is><\/c>/.test(xml));
  assert.ok(/<c r="B1"[^>]*><v>1<\/v><\/c>/.test(xml));
  assert.ok(/<c r="C1"[^>]*t="inlineStr"[^>]*><is><t>cc<\/t><\/is><\/c>/.test(xml));
  assert.ok(/<c r="A2"[^>]*><v>2<\/v><\/c>/.test(xml));

  const reread = readXlsx(out);
  assert.equal(cellOf(reread, '0:2').v, 'cc');
  assert.equal(cellOf(reread, '1:0').v, 2);
});

// ---------------------------------------------------------------------------
// 5. t="d" 日期：按 ISO 字符串处理，不当数字
// ---------------------------------------------------------------------------
check('5. t="d" 日期解析为字符串并原样回写', () => {
  const pkg = makeXlsx(
    '<dimension ref="A1:C1"/>'
    + '<sheetData>'
    + '<row r="1">'
    + '<c r="A1" t="d"><v>2026-01-02T03:04:05Z</v></c>'
    + '<c r="B1" t="d"><v>2026-12-31</v></c>'
    + '</row>'
    + '</sheetData>',
  );
  const orig = readXlsx(pkg);

  const a1 = cellOf(orig, '0:0');
  assert.equal(typeof a1.v, 'string', '日期 v 必须是字符串，不是 number/NaN');
  assert.equal(a1.v, '2026-01-02T03:04:05Z');
  assert.equal(a1.t, 'd');
  assert.equal(cellOf(orig, '0:1').v, '2026-12-31');
  assert.equal(cellOf(orig, '0:1').t, 'd');

  const m = cloneModel(orig);
  m.sheets.get('s0').cells['0:2'] = { v: 1, f: null, s: null, t: 'n' }; // 触发重写
  const out = writeXlsx(orig, m.wb, m.sheets);
  const xml = sheetText(out);

  assert.ok(/<c r="A1"[^>]*t="d"[^>]*><v>2026-01-02T03:04:05Z<\/v><\/c>/.test(xml),
    'A1 回写为 t="d" + ISO 字符串');
  assert.ok(/<c r="B1"[^>]*t="d"[^>]*><v>2026-12-31<\/v><\/c>/.test(xml),
    'B1 回写为 t="d" + ISO 字符串');

  const reread = readXlsx(out);
  assert.equal(cellOf(reread, '0:0').v, '2026-01-02T03:04:05Z');
  assert.equal(cellOf(reread, '0:0').t, 'd');
  assert.equal(cellOf(reread, '0:1').t, 'd');
});

// ---------------------------------------------------------------------------

// 附加：五类内容混在一起，写回 -> 读回 -> 再写回，zip 逐条目必须字节一致。
check('6. 混合场景回写后二次保存逐条目幂等', () => {
  const pkg = makeXlsx(
    '<dimension ref="A1:C3"/>'
    + '<cols><col min="2" max="2" hidden="1" style="3" outlineLevel="2" collapsed="1" width="9"/></cols>'
    + '<sheetData>'
    + '<row r="1" hidden="1"><c r="A1" t="d"><v>2026-01-02</v></c>'
    + '<c r="A2"><f t="shared" ref="A2:A3" si="0">B2+1</f><v>2</v></c>'
    + '<c r="A3"><f t="shared" si="0"/><v>3</v></c></row>'
    + '<row r="2"><c t="inlineStr"><is><t>x</t></is></c><c><v>5</v></c>'
    + '<c r="C2"><f>VLOOKUP(B2,X:Y,2,0)</f><v>42</v></c></row>'
    + '<row r="3" hidden="1" collapsed="1"/>'
    + '</sheetData>',
    { calcPr: '<calcPr calcId="7"/>' },
  );
  const orig = readXlsx(pkg);
  const m = cloneModel(orig);
  m.sheets.get('s0').cells['1:1'] = { ...m.sheets.get('s0').cells['1:1'], v: 6, f: null, t: 'n' };
  const out1 = writeXlsx(orig, m.wb, m.sheets);
  const reread = readXlsx(out1);
  const out2 = writeXlsx(reread, reread.wb, reread.sheets);
  assert.deepEqual(diffEntries(out1, out2), [], '二次保存不能有任何条目变化');
});

// ---------------------------------------------------------------------------

let failed = 0;
for (const c of checks) if (!c.ok) failed++;
console.log('');
console.log((checks.length - failed) + '/' + checks.length + ' edge checks passed');
if (failed) process.exit(1);
