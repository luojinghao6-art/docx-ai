// test/test-layout.mjs
// 用 DEFAULT_MEASURE 跑布局引擎。优先用 server/docx-read.mjs 解析 corpus/sample1.docx，
// 解析器不存在/跑不通时默认记 FAIL；只有 ALLOW_SKIP=1 才退回自构造的等价小 Doc
// （2 heading + 3 段中文 + 3x3 表格）。

import fs from 'node:fs';
import { layoutDocument, DEFAULT_MEASURE } from '../web/layout.mjs';
import {
  makeDoc, makeSection, makePara, makeTable, makeRun, DEFAULT_PARA_STYLE,
} from '../core/model.mjs';

const FORBIDDEN_START = new Set([...'，。、；：？！）】」』》〉”’…']);

let failures = 0;
let skipped = 0;
const ALLOW_SKIP = process.env.ALLOW_SKIP === '1';
function check(name, cond, detail = '') {
  const ok = !!cond;
  console.log(`${ok ? 'PASS' : 'FAIL'}  ${name}${detail ? '  ' + detail : ''}`);
  if (!ok) failures += 1;
}
// 真实文档加载失败不能静默退回内置文档：默认记 FAIL，ALLOW_SKIP=1 才允许。
function skipOrFail(name, detail = '') {
  if (ALLOW_SKIP) {
    skipped += 1;
    console.log(`SKIP  ${name}${detail ? '  ' + detail : ''}`);
    return true;
  }
  failures += 1;
  console.log(`FAIL  ${name}${detail ? '  ' + detail : ''}  (依赖缺失；ALLOW_SKIP=1 可临时跳过)`);
  return false;
}

// ---------------------------------------------------------------------------
// 兜底 Docs
// ---------------------------------------------------------------------------
function cell(text) {
  return { blocks: [makePara([makeRun(text)])] };
}
function cellRich(parts) {
  return { blocks: [makePara(parts.map((p) => makeRun(p.text, p)))] };
}

function buildFallbackDoc() {
  const doc = makeDoc();

  doc.styles.Normal = { ...DEFAULT_PARA_STYLE };
  doc.styles.Heading1 = {
    ...DEFAULT_PARA_STYLE,
    font: '黑体', size: 32, bold: true,
    spaceBefore: 240, spaceAfter: 120,
  };
  doc.styles.Heading2 = {
    ...DEFAULT_PARA_STYLE,
    font: '黑体', size: 28, bold: true,
    spaceBefore: 200, spaceAfter: 100,
  };

  const heading = (text, style) => makePara([makeRun(text, { bold: true })], { pStyle: style });

  const sentence =
    '本方案用于验证文档解析、排版与 AI 读写的可行性，这是一个很长的中文段落，需要自动断行。' +
    '中文标点符号必须遵守行首禁则，例如逗号、句号、顿号；问号和感叹号也不能出现在行首。';
  const longText = sentence.repeat(6);

  const pLong = makePara([makeRun(longText)]);

  const pMixed = makePara([
    makeRun('这是'),
    makeRun('加粗', { bold: true }),
    makeRun('、'),
    makeRun('斜体', { italic: true }),
    makeRun('和'),
    makeRun('红色文字', { color: 'FF0000' }),
    makeRun('的混排段落。中文标点、英文 ABC 与数字 12345 必须正确断行。'),
    makeRun('LongEnglishWordThatCannotBeBrokenNormally_0123456789', { bold: false }),
  ]);

  const pPunct = makePara([
    makeRun('括号（例如这样）不能出现在行尾，引号“这样”也一样；问号？感叹号！省略号……都遵守禁则。' +
      '再来一段连续的中文，测试断行时行首不会出现逗号，句号。顿号、分号；冒号：问号？感叹号！'),
  ]);

  const table = makeTable([
    [cellRich([{ text: '项目' }]), cellRich([{ text: '数量' }]), cellRich([{ text: '备注' }])],
    [cellRich([{ text: '苹果' }]), cellRich([{ text: '12' }]), cellRich([{ text: '新鲜' }])],
    [cellRich([{ text: '香蕉' }]), cellRich([{ text: '30' }]), cellRich([{ text: '带皮的' }])],
  ]);

  doc.sections[0].blocks = [
    heading('第一章 总则', 'Heading1'),
    pLong,
    pMixed,
    pPunct,
    heading('第二章 表格', 'Heading2'),
    table,
  ];

  return { doc, source: 'built-in Doc', longId: pLong.id, tableId: table.id };
}

async function tryLoadRealDoc() {
  if (process.env.LAYOUT_TEST_BUILTIN === '1') {
    skipOrFail('LAYOUT_TEST_BUILTIN=1，改用内置文档');
    return null;
  }
  try {
    const mod = await import('../server/docx-read.mjs');
    if (typeof mod.readDocx !== 'function') {
      skipOrFail('server/docx-read.mjs 没有导出 readDocx');
      return null;
    }
    const buf = fs.readFileSync(new URL('../corpus/sample1.docx', import.meta.url));
    const res = mod.readDocx(new Uint8Array(buf));
    const doc = res && res.doc;
    if (!doc || !Array.isArray(doc.sections) || !doc.sections.length) {
      skipOrFail('corpus/sample1.docx 解析结果没有 sections');
      return null;
    }
    const blocks = doc.sections[0].blocks || [];
    if (!blocks.length) {
      skipOrFail('corpus/sample1.docx 解析结果没有 blocks');
      return null;
    }

    // 找最长的中文段落、和表格
    let longId = null;
    let longLen = 0;
    let tableId = null;
    for (const b of blocks) {
      if (b.type === 'para') {
        const text = (b.runs || []).map((r) => r.text || '').join('');
        if (/[一-鿿]/.test(text) && text.length > longLen) {
          longLen = text.length;
          longId = b.id;
        }
      } else if (b.type === 'table') {
        tableId = b.id;
      }
    }
    return { doc, source: 'corpus/sample1.docx (docx-read)', longId, tableId };
  } catch (err) {
    skipOrFail('server/docx-read.mjs 解析 corpus/sample1.docx 失败', err && err.message ? err.message : String(err));
    return null;
  }
}

// ---------------------------------------------------------------------------
// 结果分析工具
// ---------------------------------------------------------------------------
function groupLines(page) {
  const map = new Map();
  for (const it of page.items) {
    if (it.kind !== 'text') continue;
    const key = it.blockId + '|' + Math.round(it.y * 10) / 10;
    let arr = map.get(key);
    if (!arr) {
      arr = [];
      map.set(key, arr);
    }
    arr.push(it);
  }
  const lines = [];
  for (const arr of map.values()) {
    arr.sort((a, b) => a.x - b.x);
    lines.push({
      blockId: arr[0].blockId,
      y: arr[0].y,
      text: arr.map((i) => i.text).join(''),
      width: arr.reduce((s, i) => s + i.w, 0),
    });
  }
  lines.sort((a, b) => a.y - b.y || a.blockId.localeCompare(b.blockId));
  return lines;
}

function clip(s, n = 58) {
  return s.length > n ? s.slice(0, n) + '…' : s;
}

// ---------------------------------------------------------------------------
// main
// ---------------------------------------------------------------------------
const real = await tryLoadRealDoc();
const loaded = real || buildFallbackDoc();
const { doc, source, longId, tableId } = loaded;

const layout = layoutDocument(doc, { measure: DEFAULT_MEASURE });
const { pages, blockMap } = layout;

console.log('='.repeat(72));
console.log('docx-ai layout test');
console.log('source:', source);
console.log('pages:', pages.length, ' blocks in blockMap:', Object.keys(blockMap).length);
console.log('='.repeat(72));

check('页数 >= 1', pages.length >= 1, `pages=${pages.length}`);
check('blockMap 非空', Object.keys(blockMap).length > 0, `blocks=${Object.keys(blockMap).length}`);

// 读取页面几何，算可用宽度
const sec = doc.sections[0] || {};
const pageWpx = (sec.pageW || 11906) / 15;
const margins = sec.margins || {};
const availW =
  pageWpx - (margins.left || 1800) / 15 - (margins.right || 1800) / 15;

// 1) 中文长段落断成多行，且每行宽度 <= 可用宽度
if (longId) {
  const longLines = [];
  for (const p of pages) {
    for (const ln of groupLines(p)) if (ln.blockId === longId) longLines.push(ln);
  }
  let maxW = 0;
  for (const ln of longLines) maxW = Math.max(maxW, ln.width);

  check('中文长段落断成多行', longLines.length > 1, `lines=${longLines.length}`);
  check(
    '每行宽度 <= 可用宽度',
    longLines.length > 0 && longLines.every((ln) => ln.width <= availW + 1.01),
    `maxLine=${maxW.toFixed(1)}px avail=${availW.toFixed(1)}px`,
  );
} else {
  check('中文长段落断成多行', false, '未找到长中文段落');
}

// 2) 行首禁则
let forbiddenHit = null;
let checkedLines = 0;
for (const p of pages) {
  for (const ln of groupLines(p)) {
    if (!ln.text) continue;
    checkedLines += 1;
    if (FORBIDDEN_START.has(ln.text[0])) {
      forbiddenHit = { page: p.index, blockId: ln.blockId, text: clip(ln.text, 30) };
      break;
    }
  }
  if (forbiddenHit) break;
}
check(
  '行首没有禁则字符',
  !forbiddenHit,
  forbiddenHit
    ? `page=${forbiddenHit.page} block=${forbiddenHit.blockId} "${forbiddenHit.text}"`
    : `checked ${checkedLines} lines`,
);

// 3) 表格 rect
let rectCount = 0;
for (const p of pages) for (const it of p.items) if (it.kind === 'rect') rectCount += 1;
check('表格产生了 rect item', rectCount > 0, `rects=${rectCount}`);

// 4) 列宽 / gridSpan / vMerge：文档模型里的字段必须真的进排版
{
  const cellOf = (text, extra = {}) => ({ blocks: [makePara([makeRun(text)])], ...extra });
  const t2 = makeTable([
    [cellOf('A', { gridSpan: 2 }), cellOf('B')],
    [cellOf('C', { vMerge: 'restart' }), cellOf('D'), cellOf('E')],
    [cellOf('F', { vMerge: 'continue' }), cellOf('G'), cellOf('H')],
  ]);
  t2.grid = [1000, 2000, 3000];
  const doc2 = makeDoc([makeSection([t2])]);
  const out2 = layoutDocument(doc2, { measure: DEFAULT_MEASURE });
  const rects = out2.pages.flatMap((p) => p.items)
    .filter((it) => it.kind === 'rect' && it.blockId === t2.id);

  const buckets = new Map();
  for (const it of rects) {
    const k = Math.round(it.y * 10) / 10;
    if (!buckets.has(k)) buckets.set(k, []);
    buckets.get(k).push(it);
  }
  const ys = [...buckets.keys()].sort((a, b) => a - b);
  const r1 = buckets.get(ys[0]) || [];
  const r2 = buckets.get(ys[1]) || [];
  const r3 = buckets.get(ys[2]) || [];

  check('tblGrid 进排版：第二行列宽 1:2:3',
    r2.length === 3
      && Math.abs(r2[1].w / r2[0].w - 2) < 0.05
      && Math.abs(r2[2].w / r2[0].w - 3) < 0.05,
    r2.map((it) => it.w.toFixed(1)).join(','));

  check('gridSpan=2：单元格宽度等于前两列之和',
    r1.length === 2 && Math.abs(r1[0].w - r1[1].w) < 0.5,
    r1.map((it) => it.w.toFixed(1)).join(','));

  check('vMerge continue 不重复绘制：第三行只有 2 个单元格',
    r3.length === 2, `n=${r3.length}`);

  check('vMerge restart 高度覆盖两行',
    r2.length === 3 && r3.length === 2
      && Math.abs(r2[0].h - (r2[1].h + r3[0].h)) < 1.5,
    r2.length === 3 && r3.length === 2
      ? `${r2[0].h.toFixed(1)} vs ${(r2[1].h + r3[0].h).toFixed(1)}`
      : '行数据结构不完整');
}

// 4) 表格 blockMap
if (tableId) {
  check('表格有 blockMap 条目', !!blockMap[tableId], tableId ? `id=${tableId}` : '');
} else {
  check('表格有 blockMap 条目', false, '未找到表格');
}

// 5) text item 带编辑所需字段
let textItems = 0;
let badText = 0;
for (const p of pages) {
  for (const it of p.items) {
    if (it.kind !== 'text') continue;
    textItems += 1;
    if (
      typeof it.blockId !== 'string' ||
      !Number.isInteger(it.runIndex) ||
      !Number.isInteger(it.charStart) ||
      !Number.isInteger(it.charEnd) ||
      !(it.charEnd > it.charStart) ||
      !it.fontSpec ||
      !Number.isFinite(it.baseline)
    ) {
      badText += 1;
    }
  }
}
check(
  'text item 带 blockId/runIndex/charStart/charEnd',
  textItems > 0 && badText === 0,
  `items=${textItems} bad=${badText}`,
);

// ---------------------------------------------------------------------------
// 窄页压力测试：把可用宽度压到约 200px，逼出大量标点断点，验证禁则真的生效
// ---------------------------------------------------------------------------
const NARROW_PAGE_W = 320; // px
const narrow = layoutDocument(doc, { measure: DEFAULT_MEASURE, pageW: NARROW_PAGE_W });
const narrowAvail = NARROW_PAGE_W - (margins.left || 1800) / 15 - (margins.right || 1800) / 15;

let narrowLines = 0;
let narrowBadStart = null;
let narrowBadWidth = null;
for (const p of narrow.pages) {
  for (const ln of groupLines(p)) {
    if (!ln.text) continue;
    narrowLines += 1;
    if (FORBIDDEN_START.has(ln.text[0]) && !narrowBadStart) {
      narrowBadStart = { page: p.index, text: clip(ln.text, 30) };
    }
    if (ln.width > narrowAvail + 1.01 && !narrowBadWidth) {
      narrowBadWidth = { blockId: ln.blockId, w: ln.width };
    }
  }
}
check(
  '窄页下仍然没有行首禁则字符',
  !narrowBadStart,
  narrowBadStart
    ? `page=${narrowBadStart.page} "${narrowBadStart.text}"`
    : `pages=${narrow.pages.length} lines=${narrowLines} avail=${narrowAvail.toFixed(1)}px`,
);
check(
  '窄页下每行宽度 <= 可用宽度',
  !narrowBadWidth,
  narrowBadWidth
    ? `block=${narrowBadWidth.blockId} w=${narrowBadWidth.w.toFixed(1)}`
    : `avail=${narrowAvail.toFixed(1)}px`,
);

// ---------------------------------------------------------------------------
// 行首禁则确定性用例：
// 默认字号 10.5pt = 14px，窄页可用 80px -> 一行正好 5 个汉字。
// “一二三四五，” 的第 6 个字符是逗号，朴素贪心必然让逗号落到行首。
// 引擎必须把 “五” 一起带下去，保证没有一行以逗号开头。
// ---------------------------------------------------------------------------
const punctDoc = makeDoc();
punctDoc.styles.Normal = { ...DEFAULT_PARA_STYLE };
punctDoc.sections[0].blocks = [
  makePara([makeRun('一二三四五，'.repeat(20) + '完。')]),
];
const punctLayout = layoutDocument(punctDoc, { measure: DEFAULT_MEASURE, pageW: 320 });
let punctLines = 0;
let punctBad = null;
for (const p of punctLayout.pages) {
  for (const ln of groupLines(p)) {
    if (!ln.text) continue;
    punctLines += 1;
    if (FORBIDDEN_START.has(ln.text[0]) && !punctBad) punctBad = clip(ln.text, 30);
  }
}
check(
  '确定性禁则用例：逗号不会被甩到行首',
  punctLines > 1 && !punctBad,
  punctBad ? `"${punctBad}"` : `lines=${punctLines}`,
);

// ---------------------------------------------------------------------------
// 打印
// ---------------------------------------------------------------------------
for (let i = 0; i < Math.min(3, pages.length); i += 1) {
  const p = pages[i];
  const lines = groupLines(p);
  console.log(`\n--- page ${i}  size=${p.w.toFixed(0)}x${p.h.toFixed(0)}  items=${p.items.length}  textLines=${lines.length} ---`);
  for (const ln of lines.slice(0, 5)) {
    console.log(`  y=${ln.y.toFixed(1).padStart(6)}  w=${ln.width.toFixed(1).padStart(6)}  ${clip(ln.text)}`);
  }
}

console.log('\n' + '='.repeat(72));
if (failures) {
  console.log(`RESULT: ${failures} check(s) FAILED${skipped ? `（另有 ${skipped} SKIP）` : ''}`);
  process.exitCode = 1;
} else {
  console.log(`RESULT: ALL CHECKS PASSED${skipped ? `（${skipped} SKIP）` : ''}`);
}
