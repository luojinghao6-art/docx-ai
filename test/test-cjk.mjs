// test/test-cjk.mjs
// 中文排版 + 列表编号验收：
//   1) 中西文间距 0.25em（布局层，不插空格字符，同一 run / 跨 run 都生效）
//   2) 1.0 / 1.15 / 1.5 / 2.0 四档行高贴近 Word（1.5 倍 = 31.2px @16px）
//   3) w:firstLineChars 生效
//   4) 行首禁则补上 ～ ％
//   5) 列表前缀 item 存在、文本正确、右对齐缩进位、光标不落进编号
//   6) 回写保留已有 numId/ilvl
//
// 需要 corpus/sample-list.docx（python-docx 生成：无序 / 有序 / 多级）。

import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

import { readDocx } from '../server/docx-read.mjs';
import { writeDocx } from '../server/docx-write.mjs';
import { layoutDocument, DEFAULT_MEASURE } from '../web/layout.mjs';
import { Editor } from '../web/editor.mjs';
import { makeDoc, makePara, makeRun } from '../core/model.mjs';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, '..');
const SAMPLE = path.join(ROOT, 'corpus', 'sample-list.docx');

let failures = 0;
function check(name, cond, detail = '') {
  const ok = !!cond;
  console.log(`${ok ? 'PASS' : 'FAIL'}  ${name}${detail ? '  ' + detail : ''}`);
  if (!ok) failures += 1;
}
function near(a, b, tol = 0.2) {
  return Math.abs(Number(a) - Number(b)) <= tol;
}
function blockText(b) {
  return ((b && b.runs) || []).map((r) => r.text || '').join('');
}
function blockItems(layout, blockId) {
  const out = [];
  for (const p of layout.pages) {
    for (const it of p.items || []) {
      if (it && it.kind === 'text' && it.blockId === blockId) out.push(it);
    }
  }
  return out;
}
function bodyItems(layout, blockId) {
  return blockItems(layout, blockId).filter((it) => !it.prefix);
}
function prefixItems(layout) {
  const out = [];
  for (const p of layout.pages) {
    for (const it of p.items || []) {
      if (it && it.kind === 'text' && it.prefix) out.push(it);
    }
  }
  return out;
}
function findBlock(doc, text) {
  return doc.sections[0].blocks.find((b) => b && b.type === 'para' && blockText(b) === text);
}

// ---------------------------------------------------------------------------
// 0. 样本
// ---------------------------------------------------------------------------
if (!fs.existsSync(SAMPLE)) {
  console.error(`FAIL  缺少样本 ${SAMPLE}`);
  console.error('先运行 python 脚本生成 corpus/sample-list.docx');
  process.exit(1);
}
const buf = fs.readFileSync(SAMPLE);
const { doc } = readDocx(buf);
const layout = layoutDocument(doc, { measure: DEFAULT_MEASURE });
console.log(`sample: ${path.basename(SAMPLE)}  pages=${layout.pages.length}  blocks=${doc.sections[0].blocks.length}`);

// ---------------------------------------------------------------------------
// 5a. numbering.xml 解析
// ---------------------------------------------------------------------------
const num90 = doc.numbering && doc.numbering.nums && doc.numbering.nums['90'];
check('numbering.xml 解析出 abstractNum -> num -> lvl', !!num90 && !!num90.levels[0] && !!num90.levels[1],
  num90 ? `levels=${Object.keys(num90.levels).join(',')}` : 'missing numId=90');
check('多级编号 ind 取自 w:lvl/w:pPr/w:ind',
  !!num90 && num90.levels[0].indLeft === 720 && num90.levels[1].indLeft === 1440,
  num90 ? `l0=${num90.levels[0].indLeft} l1=${num90.levels[1].indLeft}` : '');

// ---------------------------------------------------------------------------
// 5b. 列表前缀
// ---------------------------------------------------------------------------
const prefixes = prefixItems(layout);
const got = prefixes.map((it) => it.text);
const want = ['•', '•', '1.', '2.', '1.', '1.1.', '1.2.', '2.', '2.1.'];
check('列表前缀 item 存在且文本正确', JSON.stringify(got) === JSON.stringify(want),
  `got=${JSON.stringify(got)}`);

let badPrefix = null;
for (const it of prefixes) {
  if (it.kind !== 'text' || it.prefix !== true || !(it.w > 0) || !Number.isFinite(it.baseline)
    || it.runIndex !== undefined || it.charStart !== undefined) {
    badPrefix = it;
    break;
  }
}
check('prefix item 结构独立（无 runIndex/charStart，w>0）', !badPrefix,
  badPrefix ? JSON.stringify(badPrefix).slice(0, 120) : `count=${prefixes.length}`);

// 编号右对齐到正文缩进位
let misaligned = null;
for (const it of prefixes) {
  const body = blockItems(layout, it.blockId)
    .filter((x) => !x.prefix && Math.abs((x.y || 0) - (it.y || 0)) < 0.5)
    .sort((a, b) => (a.x || 0) - (b.x || 0))[0];
  if (!body || Math.abs((it.x + it.w) - body.x) > 0.05) {
    misaligned = { prefix: it.text, right: it.x + it.w, bodyX: body && body.x };
    break;
  }
}
check('编号右对齐到缩进位（正文从缩进位起）', !misaligned,
  misaligned ? JSON.stringify(misaligned) : '');

// 前缀不能并进正文
let prefixLeak = null;
for (const b of doc.sections[0].blocks) {
  if (!b || b.type !== 'para' || b.numId == null) continue;
  const bodyText = bodyItems(layout, b.id).map((it) => it.text).join('');
  if (bodyText !== blockText(b)) { prefixLeak = { id: b.id, bodyText, text: blockText(b) }; break; }
}
check('正文 text item 不含编号前缀', !prefixLeak,
  prefixLeak ? JSON.stringify(prefixLeak).slice(0, 120) : '');

// ---------------------------------------------------------------------------
// 5c. 编辑器命中/光标跳过 prefix
// ---------------------------------------------------------------------------
const fake = Object.create(Editor.prototype);
fake.measureFn = DEFAULT_MEASURE;
fake.canvas = {};
fake.layout = layout;
fake.pageGap = 32;
fake.zoom = 1;

const editorLines = fake._textLines();
let prefixInLines = 0;
for (const ln of editorLines) for (const e of ln.items) if (e.it.prefix) prefixInLines += 1;
check('编辑器 _textLines 不含 prefix', prefixInLines === 0, `found=${prefixInLines}`);

const bulletBlock = findBlock(doc, '无序项目一');
const bulletAll = blockItems(layout, bulletBlock.id).sort((a, b) => a.x - b.x);
const bulletPrefix = bulletAll.find((it) => it.prefix);
const bulletBody = bulletAll.find((it) => !it.prefix);
const fakeLine = { items: bulletAll.map((it) => ({ it, iw: it.w })) };
const caret = fake._caretInLine(fakeLine, bulletPrefix.x + bulletPrefix.w / 2);
check('光标不落进编号：prefix 区域命中正文行首',
  !!caret && caret.blockId === bulletBlock.id && caret.runIndex === 0 && caret.charIndex === 0,
  caret ? JSON.stringify(caret) : 'null');

const hit = fake._hitTextAt(bulletPrefix.x + bulletPrefix.w / 2, bulletPrefix.y + bulletPrefix.h / 2);
check('_hitTextAt 不返回 prefix（无 runIndex 的光标）',
  !hit || (Number.isInteger(hit.runIndex) && Number.isInteger(hit.charIndex)),
  hit ? JSON.stringify(hit) : 'null');

// ---------------------------------------------------------------------------
// 2. 行高四档
// ---------------------------------------------------------------------------
const lineCases = [
  ['单倍行距测试', 20.8],
  ['一点一五倍行距测试', 23.92],
  ['一点五倍行距测试', 31.2],
  ['两倍行距测试', 41.6],
];
let heightBad = null;
const heightLog = [];
for (const [text, expected] of lineCases) {
  const b = findBlock(doc, text);
  const items = b ? bodyItems(layout, b.id) : [];
  const h = items.length ? items[0].h : NaN;
  heightLog.push(`${text}=${Number(h).toFixed(1)}px`);
  if (!near(h, expected, 0.2)) heightBad = { text, h, expected };
}
check('1.0/1.15/1.5/2.0 四档行高贴近 Word', !heightBad,
  heightBad ? JSON.stringify(heightBad) : heightLog.join('  '));
{
  const b = findBlock(doc, '一点五倍行距测试');
  const h = b ? bodyItems(layout, b.id)[0].h : NaN;
  check('1.5 倍行高实测 31.2px', near(h, 31.2, 0.2), `h=${Number(h).toFixed(2)}px`);
}

// ---------------------------------------------------------------------------
// 3. firstLineChars
// ---------------------------------------------------------------------------
const fpBlock = doc.sections[0].blocks.find((b) => b && b.indentFirstChars === 200);
const fpItems = fpBlock ? bodyItems(layout, fpBlock.id) : [];
const leftMarginPx = (doc.sections[0].margins.left || 1800) / 15;
const firstLineIndent = fpItems.length ? fpItems[0].x - leftMarginPx : NaN;
check('读入 w:firstLineChars（1/100 字符）', !!fpBlock, fpBlock ? `chars=${fpBlock.indentFirstChars}` : 'missing');
check('firstLineChars 200 @16px 缩进 32px', near(firstLineIndent, 32, 0.2),
  `indent=${Number(firstLineIndent).toFixed(2)}px`);

// ---------------------------------------------------------------------------
// 1. 中西文间距
// ---------------------------------------------------------------------------
function gapDoc(blocks) {
  const d = makeDoc();
  d.sections[0].blocks = blocks;
  return layoutDocument(d, { measure: DEFAULT_MEASURE });
}
function gapsOf(L, blockId) {
  const items = bodyItems(L, blockId).sort((a, b) => a.x - b.x);
  const gaps = [];
  for (let i = 1; i < items.length; i += 1) {
    gaps.push({
      from: items[i - 1].text,
      to: items[i].text,
      gap: items[i].x - (items[i - 1].x + items[i - 1].w),
    });
  }
  return { items, gaps };
}

const sameRun = gapDoc([makePara([makeRun('中文WPS与ABC', { size: 24 })])]);
const sr = gapsOf(sameRun, sameRun.pages[0].items.find((it) => it.kind === 'text').blockId);
const srOk = sr.gaps.length === 3 && sr.gaps.every((g) => near(g.gap, 4, 0.01));
check('同一 run 内中西文间距 4px @16px', srOk,
  `gaps=${sr.gaps.map((g) => `${g.from}->${g.to}:${g.gap.toFixed(2)}`).join(',')}`);

const crossRun = gapDoc([makePara([
  makeRun('中文', { size: 24 }),
  makeRun('WPS', { size: 24 }),
  makeRun('与', { size: 24 }),
  makeRun('ABC', { size: 24 }),
])]);
const cr = gapsOf(crossRun, crossRun.pages[0].items.find((it) => it.kind === 'text').blockId);
const crOk = cr.gaps.length === 3 && cr.gaps.every((g) => near(g.gap, 4, 0.01));
check('跨 run 中西文间距 4px @16px', crOk,
  `gaps=${cr.gaps.map((g) => `${g.from}->${g.to}:${g.gap.toFixed(2)}`).join(',')}`);

const mixedBlock = findBlock(doc, '中文WPS与Office 2019混排，ABC和数字123相邻。');
const mixedItems = mixedBlock ? bodyItems(layout, mixedBlock.id).sort((a, b) => a.x - b.x) : [];
const mixedPair = mixedItems.findIndex((it) => it.text === '中文');
const mixedAfter = mixedItems[mixedPair + 1];
check('真实文档 中文->WPS 布局层加 4px 间隙',
  mixedPair >= 0 && mixedAfter && mixedAfter.text === 'WPS'
    && near(mixedAfter.x - (mixedItems[mixedPair].x + mixedItems[mixedPair].w), 4, 0.01),
  mixedAfter ? `gap=${(mixedAfter.x - (mixedItems[mixedPair].x + mixedItems[mixedPair].w)).toFixed(2)}px` : 'missing');
check('间距不靠插空格字符', blockText(mixedBlock) === '中文WPS与Office 2019混排，ABC和数字123相邻。',
  JSON.stringify(blockText(mixedBlock)));

// ---------------------------------------------------------------------------
// 4. 禁则 ～ ％
// ---------------------------------------------------------------------------
function linesOf(L) {
  const byY = new Map();
  for (const p of L.pages) {
    for (const it of p.items || []) {
      if (!it || it.kind !== 'text' || it.prefix || !it.text) continue;
      const key = `${(it.y || 0).toFixed(2)}`;
      if (!byY.has(key)) byY.set(key, []);
      byY.get(key).push(it);
    }
  }
  return [...byY.values()].map((arr) => {
    arr.sort((a, b) => a.x - b.x);
    return arr.map((it) => it.text).join('');
  });
}
for (const ch of ['～', '％']) {
  const d = makeDoc();
  d.sections[0].blocks = [makePara([makeRun(`一二三四五${ch}`.repeat(30))])];
  const L = layoutDocument(d, { measure: DEFAULT_MEASURE, pageW: 320 });
  const lines = linesOf(L);
  const bad = lines.find((ln) => ln.startsWith(ch));
  check(`行首禁则：${ch} 不落行首`, lines.length > 1 && !bad,
    bad ? `"${bad.slice(0, 20)}"` : `lines=${lines.length}`);
}

// ---------------------------------------------------------------------------
// 6. 回写保留 numId/ilvl
// ---------------------------------------------------------------------------
{
  const orig = readDocx(buf);
  const next = structuredClone(orig.doc);
  const target = next.sections[0].blocks.find((b) => b && b.type === 'para' && b.numId != null && b.ilvl === 0);
  target.runs[0].text = '一级条目甲改';
  const out = writeDocx(orig, next);
  const re = readDocx(out);
  const rb = re.doc.sections[0].blocks.find((b) => b.id === target.id);
  check('回写保留已有 numId/ilvl', !!rb && String(rb.numId) === String(target.numId) && Number(rb.ilvl) === Number(target.ilvl),
    rb ? `numId=${rb.numId} ilvl=${rb.ilvl}` : 'block missing');
  check('回写后正文改动生效', !!rb && blockText(rb) === '一级条目甲改',
    rb ? JSON.stringify(blockText(rb)) : '');
  check('回写后 numbering.xml 仍在', !!(re.doc.numbering && re.doc.numbering.nums[String(target.numId)]));
  check('回写 document.xml 仍带 w:numPr',
    /<w:numPr>/.test(re.docXml) && new RegExp(`<w:numId w:val="${target.numId}"/>`).test(re.docXml));
}

console.log('');
if (failures) {
  console.log(`RESULT: ${failures} check(s) FAILED`);
  process.exitCode = 1;
} else {
  console.log('RESULT: ALL CJK/LIST CHECKS PASSED');
}
