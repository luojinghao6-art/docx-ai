// test/roundtrip.mjs
// 模块 2 验收：读 → 写 → 再读。
// 三项必须全 PASS：字节级不变 / 改一处 / 插一段。

import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';

const HERE = dirname(fileURLToPath(import.meta.url));
const ROOT = join(HERE, '..');

// ---------------------------------------------------------------------------
// 模块加载：优先用队友的真模块，缺了才回退到 test/_stub.mjs
// ---------------------------------------------------------------------------
async function loadModules() {
  const notes = [];

  let readDocx;
  try {
    ({ readDocx } = await import('../server/docx-read.mjs'));
    notes.push('readDocx  <- server/docx-read.mjs');
  } catch (err) {
    if (!err || err.code !== 'ERR_MODULE_NOT_FOUND') throw err;
    ({ readDocx } = await import('./_stub.mjs'));
    notes.push('readDocx  <- test/_stub.mjs（队友模块还没落地，自测兜底）');
  }

  let unzip;
  try {
    ({ unzip } = await import('../server/zip.mjs'));
    notes.push('unzip     <- server/zip.mjs');
  } catch (err) {
    if (!err || err.code !== 'ERR_MODULE_NOT_FOUND') throw err;
    ({ unzip } = await import('./_stub.mjs'));
    notes.push('unzip     <- test/_stub.mjs（队友模块还没落地，自测兜底）');
  }

  const { writeDocx, serializeBlock } = await import('../server/docx-write.mjs');
  notes.push('writeDocx <- server/docx-write.mjs');

  return { readDocx, writeDocx, serializeBlock, unzip, notes };
}

// ---------------------------------------------------------------------------
// 小工具
// ---------------------------------------------------------------------------
let passCount = 0;
let failCount = 0;

function check(name, ok, detail) {
  if (ok) {
    passCount++;
    console.log(`PASS  ${name}`);
  } else {
    failCount++;
    console.log(`FAIL  ${name}${detail ? '  -> ' + detail : ''}`);
  }
  return ok;
}

function blockText(b) {
  if (!b) return '';
  if (b.type === 'para') return (b.runs || []).map((r) => r.text || '').join('');
  if (b.type === 'table') {
    return (b.rows || [])
      .map((row) => (row || []).map((cell) => (cell.blocks || []).map(blockText).join(' / ')).join(' | '))
      .join(' ; ');
  }
  return '';
}

function makeInsertedPara(text) {
  const stamp = Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
  return {
    id: 'ins-' + stamp,
    type: 'para',
    pStyle: null,
    align: null,
    indentLeft: null,
    indentFirst: null,
    numId: null,
    ilvl: 0,
    runs: [
      {
        id: 'ins-r-' + stamp,
        text,
        font: null,
        size: null,
        bold: false,
        italic: false,
        underline: false,
        color: null,
        styleId: null,
      },
    ],
  };
}

function findFirstHeading(blocks) {
  return blocks.findIndex(
    (b) => b.type === 'para' && (b.pStyle === 'Heading1' || blockText(b).startsWith('第一章')),
  );
}

function sameKeySets(aMap, bMap) {
  const aKeys = [...aMap.keys()].sort();
  const bKeys = [...bMap.keys()].sort();
  if (aKeys.length !== bKeys.length) return { ok: false, why: `条目数不同 ${aKeys.length} vs ${bKeys.length}` };
  for (let i = 0; i < aKeys.length; i++) {
    if (aKeys[i] !== bKeys[i]) return { ok: false, why: `条目名不同 ${aKeys[i]} vs ${bKeys[i]}` };
  }
  return { ok: true, why: '' };
}

function entriesEqual(aMap, bMap) {
  const keys = [...aMap.keys()].sort();
  for (const k of keys) {
    if (!bMap.has(k)) return { ok: false, why: `缺少条目 ${k}` };
    const a = Buffer.from(aMap.get(k));
    const b = Buffer.from(bMap.get(k));
    if (a.length !== b.length) return { ok: false, why: `${k} 长度不同 ${a.length} vs ${b.length}` };
    if (Buffer.compare(a, b) !== 0) return { ok: false, why: `${k} 内容不同` };
  }
  return { ok: true, why: '' };
}

// ---------------------------------------------------------------------------
// 主流程
// ---------------------------------------------------------------------------
async function main() {
  const { readDocx, writeDocx, serializeBlock, unzip, notes } = await loadModules();

  console.log('== docx-ai roundtrip ==');
  for (const n of notes) console.log('   ' + n);
  console.log('   serializeBlock:', typeof serializeBlock === 'function' ? 'ok' : 'MISSING');

  const samplePath = join(ROOT, 'corpus', 'sample1.docx');
  const origBuf = new Uint8Array(readFileSync(samplePath));

  // =========================================================================
  // [1] 字节级不变
  // =========================================================================
  console.log('\n[1] 读 -> 不改 -> 写，逐条目字节比较');
  const orig1 = readDocx(origBuf);
  const doc1 = structuredClone(orig1.doc);
  const out1 = writeDocx(orig1, doc1);

  const entriesA = unzip(origBuf);
  const entriesB = unzip(out1);

  const keyCmp = sameKeySets(entriesA, entriesB);
  check('zip 条目名集合一致', keyCmp.ok, keyCmp.why);

  const contentCmp = entriesEqual(entriesA, entriesB);
  check('所有条目内容字节完全一致', contentCmp.ok, contentCmp.why);

  const xmlA = Buffer.from(entriesA.get('word/document.xml')).toString('utf8');
  const xmlB = Buffer.from(entriesB.get('word/document.xml')).toString('utf8');
  check('word/document.xml 原文完全一致', xmlA === xmlB, xmlA === xmlB ? '' : '文本不同');
  console.log(`      document.xml: ${xmlA.length} chars, 块数 ${orig1.doc.sections[0].blocks.length}`);

  // =========================================================================
  // [2] 改一处
  // =========================================================================
  console.log('\n[2] 改第一个 Heading 段落文本');
  const orig2 = readDocx(origBuf);
  const doc2 = structuredClone(orig2.doc);
  const blocks2 = doc2.sections[0].blocks;
  const oldTexts2 = blocks2.map(blockText);

  const hIdx = findFirstHeading(blocks2);
  check('找到第一个 Heading 段落', hIdx >= 0, `index=${hIdx}`);

  const TARGET = '第一章 总则（已修改）';
  if (hIdx >= 0) {
    const h = blocks2[hIdx];
    const baseRun = (h.runs && h.runs[0]) || {
      id: 'tmp', text: '', font: null, size: null,
      bold: false, italic: false, underline: false, color: null, styleId: null,
    };
    h.runs = [{ ...baseRun, text: TARGET }];
  }

  const out2 = writeDocx(orig2, doc2);
  const re2 = readDocx(out2);
  const blocks2b = re2.doc.sections[0].blocks;
  const newTexts2 = blocks2b.map(blockText);

  check('块数不变', blocks2b.length === blocks2.length, `${blocks2.length} -> ${blocks2b.length}`);
  check('新文本存在', newTexts2.some((t) => t.includes(TARGET)), '全文中找不到新文本');
  check('修改块文本精确匹配', hIdx >= 0 && newTexts2[hIdx] === TARGET, hIdx >= 0 ? `got="${newTexts2[hIdx]}"` : '无 Heading');

  let otherMismatch = null;
  for (let i = 0; i < oldTexts2.length; i++) {
    if (i === hIdx) continue;
    if (newTexts2[i] !== oldTexts2[i]) {
      otherMismatch = `块#${i}: "${oldTexts2[i]}" -> "${newTexts2[i]}"`;
      break;
    }
  }
  check('其他段落文本未变', otherMismatch === null, otherMismatch || '');

  // 顺带确认改的只是那一块，别他妈把整篇重排了
  const changedXml = Buffer.from(unzip(out2).get('word/document.xml')).toString('utf8');
  check('改动范围收敛（其余块原 XML 保留）', changedXml.includes(TARGET) && changedXml.split(TARGET).length === 2, '');

  // =========================================================================
  // [3] 插一段
  // =========================================================================
  console.log('\n[3] 在第一个块后面插入新段落');
  const orig3 = readDocx(origBuf);
  const doc3 = structuredClone(orig3.doc);
  const blocks3 = doc3.sections[0].blocks;
  const before3 = blocks3.length;
  const oldTexts3 = blocks3.map(blockText);

  const NEW_TEXT = '这是插入的新段落。';
  blocks3.splice(1, 0, makeInsertedPara(NEW_TEXT));

  const out3 = writeDocx(orig3, doc3);
  const re3 = readDocx(out3);
  const blocks3b = re3.doc.sections[0].blocks;

  check('块数 +1', blocks3b.length === before3 + 1, `${before3} -> ${blocks3b.length}`);
  check('新段落落在索引 1', blocks3b[1] && blockText(blocks3b[1]) === NEW_TEXT, `got="${blocks3b[1] ? blockText(blocks3b[1]) : '<none>'}"`);
  check('原第一块未动', blockText(blocks3b[0]) === oldTexts3[0], '');
  check('原第二块顺延到索引 2', blockText(blocks3b[2]) === oldTexts3[1], '');

  // =========================================================================
  // 人工检查文件：改一处 + 插一段
  // =========================================================================
  const orig4 = readDocx(origBuf);
  const doc4 = structuredClone(orig4.doc);
  const blocks4 = doc4.sections[0].blocks;
  const h4 = findFirstHeading(blocks4);
  if (h4 >= 0) {
    const h = blocks4[h4];
    const baseRun = (h.runs && h.runs[0]) || {
      id: 'tmp', text: '', font: null, size: null,
      bold: false, italic: false, underline: false, color: null, styleId: null,
    };
    blocks4[h4] = { ...h, runs: [{ ...baseRun, text: TARGET }] };
  }
  blocks4.splice(1, 0, makeInsertedPara(NEW_TEXT));
  const out4 = writeDocx(orig4, doc4);

  const outPath = join(ROOT, 'corpus', 'roundtrip.docx');
  mkdirSync(join(ROOT, 'corpus'), { recursive: true });
  writeFileSync(outPath, Buffer.from(out4));
  console.log(`\n已写出 corpus/roundtrip.docx (${out4.length} bytes)`);

  // =========================================================================
  // 汇总
  // =========================================================================
  console.log(`\n结果: ${passCount} PASS, ${failCount} FAIL`);
  if (failCount > 0) process.exitCode = 1;
}

main().catch((err) => {
  console.error('\n炸了:', err && err.stack ? err.stack : err);
  process.exitCode = 1;
});
