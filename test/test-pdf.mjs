// test/test-pdf.mjs — PDF 文本提取验收
//
// 验收点：
//   1. 页数 = 2
//   2. 第 1 页文本含「季度经营分析报告」
//   3. 第 2 页文本含「第二章 方法说明」
//   4. extractText 用 \f 分隔两页

import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { resolve, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import { readPdf, extractText } from '../server/pdf-read.mjs';

const HERE = dirname(fileURLToPath(import.meta.url));
const PDF_PATH = resolve(HERE, '../corpus/sample1.pdf');
const buf = readFileSync(PDF_PATH);

const result = await readPdf(buf);

console.log(`file: ${PDF_PATH}`);
console.log(`pageCount: ${result.meta.pageCount} (encrypted=${result.meta.encrypted})`);
for (const page of result.pages) {
  console.log(`page ${page.index + 1}: ${page.width}x${page.height}, ${page.lines.length} 行, ${page.text.length} 字符`);
  console.log(`  first line: ${JSON.stringify(page.lines[0]?.text ?? '')}`);
}

assert.equal(result.meta.pageCount, 2, '页数应为 2');
assert.equal(result.pages.length, 2, 'pages 数组应有两页');
assert.equal(result.meta.encrypted, false, '样本未加密');

assert.ok(
  result.pages[0].text.includes('季度经营分析报告'),
  '第 1 页应包含「季度经营分析报告」',
);
assert.ok(
  result.pages[1].text.includes('第二章 方法说明'),
  '第 2 页应包含「第二章 方法说明」',
);

const text = await extractText(buf);
const chunks = text.split('\f');
assert.equal(chunks.length, 2, 'extractText 应以 \f 分隔出两页');
assert.ok(chunks[0].includes('季度经营分析报告'), 'extractText 第 1 页内容');
assert.ok(chunks[1].includes('第二章 方法说明'), 'extractText 第 2 页内容');

console.log(`extractText: ${text.length} 字符, ${chunks.length} 页`);
console.log('PASS test-pdf');
