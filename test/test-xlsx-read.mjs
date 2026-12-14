// node test/test-xlsx-read.mjs
// 验收：sheet 名、合并区、表头样式、SUM 求值、百分比 numFmt、列宽。
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { readXlsx } from '../server/xlsx-read.mjs';

const here = path.dirname(fileURLToPath(import.meta.url));
const samplePath = path.join(here, '..', 'corpus', 'sample1.xlsx');
const buf = fs.readFileSync(samplePath);
const out = readXlsx(new Uint8Array(buf));

const checks = [];
function check(name, fn) {
  try {
    fn();
    checks.push({ ok: true, name });
  } catch (err) {
    checks.push({ ok: false, name, err });
  }
}

// 1. sheet 名与基本信息
check('sheet 名是 [销售, 说明]', () => {
  assert.deepEqual(out.wb.sheets.map((s) => s.name), ['销售', '说明']);
});
check('wb.kind / rev / sheets Map 形状正确', () => {
  assert.equal(out.wb.kind, 'xlsx');
  assert.equal(out.wb.rev, 1);
  assert.equal(out.sheets.size, 2);
  assert.deepEqual(out.wb.sheets.map((s) => s.id), ['s0', 's1']);
});

const sheet = out.sheets.get('s0');
const sheet2 = out.sheets.get('s1');
check('销售表存在且索引为 0', () => {
  assert.ok(sheet);
  assert.equal(sheet.name, '销售');
  assert.equal(sheet.index, 0);
  assert.equal(sheet2.name, '说明');
});

// 2. 合并区 A1:D1
check('合并区包含 A1:D1', () => {
  const hit = sheet.merges.some(
    (m) => m.r1 === 0 && m.c1 === 0 && m.r2 === 0 && m.c2 === 3,
  );
  assert.equal(hit, true, 'merges=' + JSON.stringify(sheet.merges));
});

// 3. B2 表头字符串 + bold 样式
check('B2 是字符串「季度」且样式 bold', () => {
  const cell = sheet.cells['1:1'];
  assert.ok(cell, 'B2 不存在');
  assert.equal(cell.v, '季度');
  assert.equal(cell.t, 's');
  assert.equal(typeof cell.s, 'number');
  const style = out.wb.styles[cell.s];
  assert.ok(style, 'styleId ' + cell.s + ' 越界');
  assert.equal(style.font.bold, true, 'B2 style.font.bold=' + style.font.bold);
});

// 4. C11 公式 SUM(C3:C10) 且求值等于 8 行销售额之和
check('C11 公式是 SUM(C3:C10)', () => {
  const cell = sheet.cells['10:2'];
  assert.ok(cell, 'C11 不存在');
  assert.equal(cell.f, 'SUM(C3:C10)');
});

check('C11 求值等于 C3:C10 八行之和', () => {
  let expected = 0;
  for (let r = 2; r <= 9; r++) {
    const c = sheet.cells[r + ':2'];
    assert.ok(c, 'C' + (r + 1) + ' 不存在');
    assert.equal(typeof c.v, 'number', 'C' + (r + 1) + ' 不是数字');
    expected += c.v;
  }
  const c11 = sheet.cells['10:2'];
  assert.equal(c11.v, expected, 'C11=' + c11.v + ' expected=' + expected);
  assert.equal(expected, 874700, '八行和不等于 874700，实际 ' + expected);
});

// 5. D 列百分比格子的 numFmt 含 %
check('D3 的样式 numFmt 含 %', () => {
  const cell = sheet.cells['2:3'];
  assert.ok(cell, 'D3 不存在');
  assert.equal(typeof cell.v, 'number');
  assert.equal(typeof cell.s, 'number');
  const style = out.wb.styles[cell.s];
  assert.ok(style);
  assert.equal(typeof style.numFmt, 'string');
  assert.ok(style.numFmt.includes('%'), 'numFmt=' + style.numFmt);
});

check('D3:D10 所有数据格 numFmt 都含 %', () => {
  for (let r = 2; r <= 9; r++) {
    const cell = sheet.cells[r + ':3'];
    assert.ok(cell, 'D' + (r + 1) + ' 不存在');
    const style = out.wb.styles[cell.s];
    assert.ok(style, 'D' + (r + 1) + ' 无样式');
    assert.ok(
      typeof style.numFmt === 'string' && style.numFmt.includes('%'),
      'D' + (r + 1) + ' numFmt=' + style.numFmt,
    );
  }
});

// 6. 列宽 A = 12*7+5 = 89px
check('A 列宽约 89px（12*7+5）', () => {
  assert.equal(sheet.colWidths[0], 89);
});

// 附带核对一下其他契约字段（不属于用户点名的 6 条，但能暴露解析偏差）
check('行高 1 行 = 30pt -> 40px', () => {
  assert.equal(sheet.rowHeights[0], 40);
});
check('合并区非左上角格子已从 cells 删除', () => {
  for (const key of ['0:1', '0:2', '0:3']) {
    assert.equal(sheet.cells[key], undefined, key + ' 应被删除');
  }
});
check('wb.styles 是 Style[] 且每项形状完整', () => {
  assert.ok(Array.isArray(out.wb.styles));
  for (const st of out.wb.styles) {
    assert.equal(typeof st.font, 'object');
    assert.ok('bold' in st.font && 'size' in st.font && 'color' in st.font);
    assert.equal(typeof st.align, 'object');
    assert.ok(['left', 'center', 'right'].includes(st.align.h));
    assert.ok(['top', 'middle', 'bottom'].includes(st.align.v));
    assert.equal(typeof st.align.wrap, 'boolean');
  }
});

let failed = 0;
for (const c of checks) {
  if (c.ok) {
    console.log('ok   - ' + c.name);
  } else {
    failed++;
    console.log('FAIL - ' + c.name);
    console.error(c.err && c.err.stack ? c.err.stack : c.err);
  }
}

console.log('');
console.log('sheets: ' + out.wb.sheets.map((s) => s.name + '(' + s.id + ')').join(', '));
console.log('销售表: ' + sheet.rowCount + ' 行 x ' + sheet.colCount + ' 列, cells=' + Object.keys(sheet.cells).length + ', merges=' + sheet.merges.length);
console.log('说明表: ' + sheet2.rowCount + ' 行 x ' + sheet2.colCount + ' 列, cells=' + Object.keys(sheet2.cells).length);
console.log('C11 = ' + sheet.cells['10:2'].v + ' (f: ' + sheet.cells['10:2'].f + ')');
console.log('D3 numFmt = ' + out.wb.styles[sheet.cells['2:3'].s].numFmt);
console.log('A 列宽 = ' + sheet.colWidths[0] + 'px');
console.log('');
console.log((checks.length - failed) + '/' + checks.length + ' checks passed');

if (failed) process.exit(1);
