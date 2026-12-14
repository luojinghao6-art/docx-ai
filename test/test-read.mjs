// 模块 1 验收：解析 corpus/sample1.docx 并打印结构。
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import path from 'node:path';
import assert from 'node:assert/strict';
import { readDocx } from '../server/docx-read.mjs';

const here = path.dirname(fileURLToPath(import.meta.url));
const samplePath = path.join(here, '..', 'corpus', 'sample1.docx');
const buf = readFileSync(samplePath);

const result = readDocx(buf);
const { doc, docXml, blockRanges, files, bodyEnd } = result;
const section = doc.sections[0];
const topBlocks = section.blocks;

function blockText(block) {
  if (block.type === 'para') return block.runs.map((r) => r.text).join('');
  if (block.type === 'table') {
    return block.rows
      .map((row) => row.map((cell) => cell.blocks.map(blockText).join('')).join(''))
      .join('');
  }
  return '';
}

function walkBlocks(blocks, fn) {
  for (const block of blocks) {
    fn(block);
    if (block.type === 'table') {
      for (const row of block.rows) {
        for (const cell of row) walkBlocks(cell.blocks, fn);
      }
    }
  }
}

// ---- 基本信息 ----
console.log('=== 文件 ===');
console.log('sample:', samplePath);
console.log('zip 条目:', [...files.keys()].join(', '));
console.log('');
console.log('=== 结构 ===');
console.log('section 数:', doc.sections.length);
console.log('顶层 block 数:', topBlocks.length);

const topStats = { para: 0, table: 0 };
for (const b of topBlocks) topStats[b.type] = (topStats[b.type] || 0) + 1;
console.log('顶层 block 类型统计:', JSON.stringify(topStats));

const allStats = { para: 0, table: 0 };
walkBlocks(topBlocks, (b) => { allStats[b.type] = (allStats[b.type] || 0) + 1; });
console.log('全部 block（含表格单元格）类型统计:', JSON.stringify(allStats));
console.log('blockRanges 条目数:', blockRanges.size);
console.log('bodyEnd:', bodyEnd, '→', JSON.stringify(docXml.slice(bodyEnd, bodyEnd + 10)));
console.log('');

// ---- 每个顶层块 ----
console.log('=== 顶层块 ===');
topBlocks.forEach((block, i) => {
  const text = blockText(block).replace(/\n/g, '\\n');
  const preview = text.slice(0, 40);
  const extra = block.type === 'para' ? ` pStyle=${block.pStyle ?? 'null'} runs=${block.runs.length}` : ` rows=${block.rows.length}`;
  console.log(`[${i}] ${block.id} ${block.type}${extra} | ${preview}`);
});
console.log('');

// ---- 范围样例 ----
console.log('=== blockRanges 样例 ===');
const rangeEntries = [...blockRanges.entries()];
for (const [id, [start, end]] of rangeEntries.slice(0, 3)) {
  console.log(`${id}: [${start}, ${end}) len=${end - start} head=${JSON.stringify(docXml.slice(start, start + 12))}`);
}
const nested = rangeEntries.find(([id]) => id.includes(':r'));
if (nested) {
  const [id, [start, end]] = nested;
  console.log(`${id}: [${start}, ${end}) len=${end - start} head=${JSON.stringify(docXml.slice(start, start + 12))}`);
}
const tableRange = rangeEntries.find(([id]) => id === topBlocks.find((b) => b.type === 'table').id);
if (tableRange) {
  const [id, [start, end]] = tableRange;
  console.log(`${id}: [${start}, ${end}) len=${end - start} head=${JSON.stringify(docXml.slice(start, start + 12))}`);
}
console.log('');

// ---- 断言 ----
const headings = topBlocks.filter((b) => b.type === 'para' && b.pStyle === 'Heading1');
assert.equal(doc.sections.length, 1, 'section 数应为 1');
assert.equal(headings.length, 3, 'Heading1 标题应恰好 3 个');
assert.equal(topBlocks.filter((b) => b.type === 'table').length, 1, '顶层表格应恰好 1 个');

const totalText = topBlocks.map(blockText).join('\n');
assert.ok(totalText.includes('第一章 总则'), '全文应包含「第一章 总则」');
assert.ok(totalText.includes('香蕉'), '全文应包含「香蕉」');

// 确定性 id：再解析一次必须完全一致
const again = readDocx(buf);
const idsA = [...blockRanges.keys()];
const idsB = [...again.blockRanges.keys()];
assert.deepEqual(idsB, idsA, '两次解析的 block id 顺序必须一致');
for (let i = 0; i < idsA.length; i++) {
  assert.deepEqual(again.blockRanges.get(idsA[i]), blockRanges.get(idsA[i]), `范围必须可复现: ${idsA[i]}`);
}
assert.equal(again.doc.sections[0].blocks[0].id, 'b0', '第一个段落 id 应为 b0');
assert.equal(again.doc.sections[0].blocks[0].runs[0].id, 'b0r0', '第一个 run id 应为 b0r0');

// blockRanges 必须覆盖所有块（含表格内段落）
let allBlockCount = 0;
walkBlocks(topBlocks, () => { allBlockCount++; });
assert.equal(blockRanges.size, allBlockCount, 'blockRanges 应覆盖所有块（含嵌套）');

// 每个范围都从 <w:p / <w:tbl 开始，到对应结束标签结束
for (const [id, [start, end]] of rangeEntries) {
  const slice = docXml.slice(start, end);
  const isPara = slice.startsWith('<w:p');
  const isTbl = slice.startsWith('<w:tbl');
  assert.ok(isPara || isTbl, `范围 ${id} 起点不对: ${JSON.stringify(slice.slice(0, 12))}`);
  if (isPara) {
    assert.ok(slice.endsWith('</w:p>') || /\/>$/.test(slice), `段落范围 ${id} 终点不对`);
  } else {
    assert.ok(slice.endsWith('</w:tbl>'), `表格范围 ${id} 终点不对`);
  }
}

// bodyEnd 必须指向 body 末尾的 sectPr
assert.ok(docXml.slice(bodyEnd, bodyEnd + 9) === '<w:sectPr', 'bodyEnd 应指向 <w:sectPr');

// 三态 b/i/u：显式 b 为 true，普通文本继承为 false；红色 run 颜色正确
const h1Run = headings[0].runs[0];
assert.equal(h1Run.bold, true, '标题 run 应为粗体（继承样式）');
assert.equal(h1Run.font, '黑体', '标题 run 字体应为黑体（eastAsia 优先）');
assert.equal(h1Run.size, 32, '标题 run 字号应为 32 半磅');

const mixed = topBlocks.find((b) => blockText(b).startsWith('这是一个'));
const mixedRuns = mixed.runs;
const boldRun = mixedRuns.find((r) => r.text === '加粗');
const italicRun = mixedRuns.find((r) => r.text === '斜体');
const redRun = mixedRuns.find((r) => r.text === '红色文字');
const plainRun = mixedRuns.find((r) => r.text === '这是一个');
assert.equal(boldRun.bold, true, '「加粗」run bold 应为 true');
assert.equal(italicRun.italic, true, '「斜体」run italic 应为 true');
assert.equal(redRun.color, 'FF0000', '「红色文字」run color 应为 FF0000');
assert.equal(plainRun.bold, false, '普通 run 应继承 bold=false 而不是 undefined');
assert.equal(plainRun.italic, false, '普通 run 应继承 italic=false');
assert.equal(plainRun.underline, false, '普通 run 应继承 underline=false');

// 嵌套段落 id 格式与数量：3x3 单元格各 1 段
const nestedIds = idsA.filter((id) => /:r\d+c\d+:p\d+$/.test(id));
assert.equal(nestedIds.length, 9, '表格内应有 9 个嵌套段落');
assert.ok(nestedIds.includes('t0:r0c0:p0'), '嵌套段落 id 应为 t0:r0c0:p0');
assert.ok(nestedIds.includes('t0:r2c2:p0'), '嵌套段落 id 应为 t0:r2c2:p0');

console.log('=== 断言 ===');
console.log('全部通过');
console.log(`摘要: sections=${doc.sections.length} topBlocks=${topBlocks.length} (${JSON.stringify(topStats)}) headings=${headings.length} tables=1 blockRanges=${blockRanges.size}`);
