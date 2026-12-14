// test/test-format-ui.mjs — 段落格式 / 行距 / 表格增删行列 的验收。
//
// Node 侧：applyParaFormat 模型变更、layout 行距生效、docx 往返保留
//          w:spacing / w:ind、表格行列增删与撤销、合并单元格拒绝。
// 浏览器侧：Playwright 点工具栏「居中」→ 模型 align=center 且重排；
//          表格里点「插入行」→ 行数 +1。
//
// 运行：node test/test-format-ui.mjs
// 服务需已在 127.0.0.1:7788；服务/Playwright 缺失默认记 FAIL，
// 只有 ALLOW_SKIP=1 时才允许降级为 SKIP（可用 FORMAT_UI_NO_E2E=1 主动跳过）。

import { pathToFileURL } from 'node:url';
import { layoutDocument } from '../web/layout.mjs';
import { readDocx } from '../server/docx-read.mjs';
import { writeDocx } from '../server/docx-write.mjs';
import { zip, unzip } from '../server/zip.mjs';
import {
  makeDoc, makeSection, makePara, makeRun, makeTable,
} from '../core/model.mjs';
import { Editor } from '../web/editor.mjs';

let pass = 0;
let fail = 0;
function check(name, cond, detail = '') {
  if (cond) { pass += 1; console.log(`PASS  ${name}${detail ? `  ${detail}` : ''}`); }
  else { fail += 1; console.log(`FAIL  ${name}${detail ? `  ${detail}` : ''}`); }
  return !!cond;
}

let skipped = 0;
const ALLOW_SKIP = process.env.ALLOW_SKIP === '1';
// 依赖缺失不能静默算通过：默认记 FAIL，只有 ALLOW_SKIP=1 才降级为 SKIP。
function skipOrFail(name, detail = '') {
  if (ALLOW_SKIP) {
    skipped += 1;
    console.log(`SKIP  ${name}${detail ? '  ' + detail : ''}`);
    return true;
  }
  fail += 1;
  console.log(`FAIL  ${name}${detail ? '  ' + detail : ''}  (依赖缺失；ALLOW_SKIP=1 可临时跳过)`);
  return false;
}

// ---------------------------------------------------------------------------
// Editor 测试桩
// ---------------------------------------------------------------------------
function makeCanvas(width = 800, height = 1100) {
  const ctx = {
    font: '', fillStyle: '', strokeStyle: '', lineWidth: 1, textAlign: 'left', textBaseline: 'alphabetic',
    save() {}, restore() {}, clearRect() {}, fillRect() {}, strokeRect() {}, setTransform() {},
    beginPath() {}, moveTo() {}, lineTo() {}, stroke() {}, fill() {}, fillText() {},
    measureText(text) { return { width: String(text).length * 7 }; },
  };
  return {
    width, height, style: {}, clientWidth: width, clientHeight: height, parentElement: null,
    getContext() { return ctx; },
    closest() { return null; },
    getBoundingClientRect() { return { left: 0, top: 0, right: width, bottom: height, width, height }; },
    addEventListener() {}, removeEventListener() {},
  };
}

const measure = (text, fontSpec) =>
  String(text == null ? '' : text).length * ((fontSpec && fontSpec.size) || 16) * 0.7;
const emptyLayout = { pages: [], blockMap: {} };

function makeEditor(doc) {
  return new Editor({
    canvas: makeCanvas(),
    layout: emptyLayout,
    doc,
    onChange() {},
    relayout() { return emptyLayout; },
    render() {},
    measure,
  });
}

function cell(text) {
  return { blocks: [makePara([makeRun(text)])] };
}

// ---------------------------------------------------------------------------
// 1. applyParaFormat：模型变更 / 多段 / 撤销
// ---------------------------------------------------------------------------
console.log('\n=== [1] applyParaFormat 模型 ===');
{
  const doc = makeDoc([makeSection([
    makePara([makeRun('第一段')]),
    makePara([makeRun('第二段')]),
  ])]);
  const editor = makeEditor(doc);
  const [b0, b1] = doc.sections[0].blocks;

  editor.setCaret(b0.id, 0, 0);
  check('对齐：居中返回 true', editor.applyParaFormat({ align: 'center' }) === true);
  check('对齐：block.align=center', b0.align === 'center', `align=${b0.align}`);
  check('对齐：第二段不受影响', b1.align == null, `align=${b1.align}`);
  check('对齐：toolbar 状态读到 center', editor.getFormatState().align === 'center');

  editor.applyParaFormat({ lineRule: 'auto', lineValue: 360 });
  check('行距：block.lineRule=auto', b0.lineRule === 'auto', `rule=${b0.lineRule}`);
  check('行距：block.lineValue=360', b0.lineValue === 360, `value=${b0.lineValue}`);
  check('行距：toolbar 状态读到 1.5', editor.getFormatState().lineValue === 360);

  editor.applyParaFormat({ indentFirst: 420 });
  check('缩进：block.indentFirst=420', b0.indentFirst === 420, `first=${b0.indentFirst}`);
  check('缩进：toolbar 状态为开', Number(editor.getFormatState().indentFirst) > 0);

  // 重复设置同一个值不算变更，不该压历史
  const histBefore = editor.history.length;
  check('重复设置同值返回 false', editor.applyParaFormat({ align: 'center' }) === false);
  check('重复设置不新增历史', editor.history.length === histBefore,
    `${histBefore} -> ${editor.history.length}`);

  // 选区覆盖两段
  editor.sel = {
    anchor: { blockId: b0.id, runIndex: 0, charIndex: 0 },
    focus: { blockId: b1.id, runIndex: 0, charIndex: 2 },
  };
  editor.applyParaFormat({ align: 'right' });
  check('选区：第一段改右对齐', b0.align === 'right', `align=${b0.align}`);
  check('选区：第二段也改右对齐', b1.align === 'right', `align=${b1.align}`);

  // 撤销四次回到最初（_restore 会整体换 doc，局部引用必须重新取）
  editor.undo(); // right -> center/undefined
  editor.undo(); // indent
  editor.undo(); // line
  editor.undo(); // center
  const rb0 = editor.doc.sections[0].blocks[0];
  check('撤销后第一段对齐回 left/null', rb0.align == null, `align=${rb0.align}`);
  check('撤销后第一段行距回空', rb0.lineRule == null && rb0.lineValue == null,
    `rule=${rb0.lineRule} value=${rb0.lineValue}`);
  check('撤销后第一段缩进回空', rb0.indentFirst == null, `first=${rb0.indentFirst}`);
}

// ---------------------------------------------------------------------------
// 2. layout：段落级行距覆盖样式
// ---------------------------------------------------------------------------
console.log('\n=== [2] layout 行距 ===');
{
  const doc = makeDoc([makeSection([
    makePara([makeRun('行距测试')]),
    makePara([makeRun('行距测试')]),
  ])]);
  const [p1, p2] = doc.sections[0].blocks;
  p1.lineRule = 'auto';
  p1.lineValue = 240;      // 1.0
  p2.lineRule = 'auto';
  p2.lineValue = 480;      // 2.0

  const layout = layoutDocument(doc, { measure });
  const h1 = layout.blockMap[p1.id] && layout.blockMap[p1.id].h;
  const h2 = layout.blockMap[p2.id] && layout.blockMap[p2.id].h;
  check('layout 两段都排出来了', !!h1 && !!h2, `h1=${h1} h2=${h2}`);
  check('2.0 行距约为 1.0 的两倍',
    !!h1 && !!h2 && Math.abs(h2 / h1 - 2) < 0.05,
    `ratio=${h1 ? (h2 / h1).toFixed(3) : 'n/a'}`);

  // 段落级值必须压过样式：样式给 2.0，段落覆盖成 1.0
  doc.styles.Normal.lineRule = 'auto';
  doc.styles.Normal.lineValue = 480;
  p1.lineValue = 240;
  const layout2 = layoutDocument(doc, { measure });
  const nh1 = layout2.blockMap[p1.id].h;
  check('段落级 lineValue 优先于样式', Math.abs(nh1 / h1 - 1) < 0.05, `h=${nh1}`);

  // 居中：短行的 x 应大于左对齐
  p1.align = 'left';
  const leftLayout = layoutDocument(doc, { measure });
  const leftItem = leftLayout.pages[0].items.find((it) => it.kind === 'text' && it.blockId === p1.id);
  p1.align = 'center';
  const centerLayout = layoutDocument(doc, { measure });
  const centerItem = centerLayout.pages[0].items.find((it) => it.kind === 'text' && it.blockId === p1.id);
  check('居中后文本 x 右移',
    !!leftItem && !!centerItem && centerItem.x > leftItem.x + 10,
    `left.x=${leftItem && leftItem.x} center.x=${centerItem && centerItem.x}`);
}

// ---------------------------------------------------------------------------
// 3. docx 往返：w:spacing / w:ind / w:jc
// ---------------------------------------------------------------------------
console.log('\n=== [3] docx 往返 ===');
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const enc = (s) => new TextEncoder().encode(s);

function makeDocx(bodyXml) {
  const document =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>${bodyXml}` +
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>';
  const styles =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr>` +
    '<w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman"/><w:sz w:val="21"/>' +
    '</w:rPr></w:rPrDefault></w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>';
  const contentTypes =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
    '</Types>';
  const rootRels =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    `<Relationship Id="rId1" Type="${REL_NS}/officeDocument" Target="word/document.xml"/></Relationships>`;
  const docRels =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    `<Relationship Id="rId1" Type="${REL_NS}/styles" Target="styles.xml"/></Relationships>`;
  return zip(new Map([
    ['[Content_Types].xml', enc(contentTypes)],
    ['_rels/.rels', enc(rootRels)],
    ['word/document.xml', enc(document)],
    ['word/styles.xml', enc(styles)],
    ['word/_rels/document.xml.rels', enc(docRels)],
  ]));
}
function docXmlOf(bytes) {
  return Buffer.from(unzip(bytes).get('word/document.xml')).toString('utf8');
}

{
  const body =
    '<w:p><w:r><w:t xml:space="preserve">第一段</w:t></w:r></w:p>' +
    '<w:p><w:r><w:t xml:space="preserve">第二段</w:t></w:r></w:p>';
  const orig = readDocx(makeDocx(body));
  const doc = structuredClone(orig.doc);
  const block = doc.sections[0].blocks[0];
  const editor = makeEditor(doc);
  editor.setCaret(block.id, 0, 0);
  editor.applyParaFormat({ align: 'justify', lineRule: 'auto', lineValue: 360, indentFirst: 420 });
  check('写前模型：justify/360/420',
    block.align === 'justify' && block.lineValue === 360 && block.indentFirst === 420,
    `align=${block.align} line=${block.lineValue} first=${block.indentFirst}`);

  const out = writeDocx(orig, doc);
  const xml = docXmlOf(out);
  check('写出 w:spacing w:line="360"', /<w:spacing[^>]*w:line="360"/.test(xml), '');
  check('写出 w:lineRule="auto"', /<w:spacing[^>]*w:lineRule="auto"/.test(xml), '');
  check('写出 w:ind w:firstLine="420"', /<w:ind[^>]*w:firstLine="420"/.test(xml), '');
  check('写出 w:jc w:val="both"（justify 的 OOXML 名）', /<w:jc w:val="both"\/>/.test(xml), '');
  check('第二段没被顺手加 spacing', xml.split('<w:spacing').length - 1 === 1,
    `count=${xml.split('<w:spacing').length - 1}`);

  const re = readDocx(out);
  const rb = re.doc.sections[0].blocks[0];
  check('回读 lineRule=auto', rb.lineRule === 'auto', `rule=${rb.lineRule}`);
  check('回读 lineValue=360', rb.lineValue === 360, `value=${rb.lineValue}`);
  check('回读 indentFirst=420', rb.indentFirst === 420, `first=${rb.indentFirst}`);
  check('回读 align=both（Word 的叫法）', rb.align === 'both', `align=${rb.align}`);
}

// ---------------------------------------------------------------------------
// 4. 表格增删行列 + 撤销
// ---------------------------------------------------------------------------
console.log('\n=== [4] 表格增删行列 ===');
{
  const table = makeTable([
    [cell('A1'), cell('B1'), cell('C1')],
    [cell('A2'), cell('B2'), cell('C2')],
    [cell('A3'), cell('B3'), cell('C3')],
  ]);
  const doc = makeDoc([makeSection([table])]);
  const editor = makeEditor(doc);
  const mid = table.rows[1][1].blocks[0].id;
  editor.setCaret(mid, 0, 0);

  check('光标在表格里：inTable=true', editor.getFormatState().inTable === true);
  check('插入行：返回 true', editor.insertRow('below') === true);
  check('插入行：行数 3 -> 4', table.rows.length === 4, `rows=${table.rows.length}`);
  check('插入行：新行是 3 列', table.rows[2].length === 3, `cells=${table.rows[2].length}`);
  check('插入行：插入点在第 2 行之后', table.rows[2][1].blocks[0].runs.length === 0, '新单元格应为空段');
  check('插入行：光标落在新行', editor.getFormatState().inTable === true);

  editor.deleteRow();
  check('删除行：行数回 3', table.rows.length === 3, `rows=${table.rows.length}`);

  editor.setCaret(table.rows[1][1].blocks[0].id, 0, 0);
  const colsBefore = table.rows[0].length;
  check('插入列：返回 true', editor.insertCol('right') === true);
  check('插入列：每行都多一格',
    table.rows.every((r) => r.length === colsBefore + 1),
    `lengths=${table.rows.map((r) => r.length).join(',')}`);
  check('插入列：表格总列数 +1', editor._tableGridCols(table) === colsBefore + 1);

  editor.deleteCol();
  check('删除列：每行都少一格',
    table.rows.every((r) => r.length === colsBefore),
    `lengths=${table.rows.map((r) => r.length).join(',')}`);

  // 撤销：删列 -> 插列 -> 删行 -> 插行（每次恢复都会换 doc，重新取表）
  const curTable = () => editor.doc.sections[0].blocks[0];
  editor.undo();
  check('撤销删列：列数回来', curTable().rows[0].length === colsBefore + 1,
    `cells=${curTable().rows[0].length}`);
  editor.undo();
  check('撤销插列：列数回原值', curTable().rows[0].length === colsBefore,
    `cells=${curTable().rows[0].length}`);
  editor.undo();
  check('撤销删行：行数回 4', curTable().rows.length === 4, `rows=${curTable().rows.length}`);
  editor.undo();
  check('撤销插行：行数回 3', curTable().rows.length === 3, `rows=${curTable().rows.length}`);
}

// ---------------------------------------------------------------------------
// 5. 合并单元格：跨行列操作明确拒绝
// ---------------------------------------------------------------------------
console.log('\n=== [5] 合并单元格拒绝 ===');
{
  const table = makeTable([
    [{ blocks: [makePara([makeRun('合并')])], gridSpan: 2 }, cell('C1')],
    [cell('A2'), cell('B2'), cell('C2')],
  ]);
  const doc = makeDoc([makeSection([table])]);
  const editor = makeEditor(doc);
  editor.setCaret(table.rows[1][0].blocks[0].id, 0, 0); // A2，右边界落在第一行合并格里

  check('插列跨合并格返回 false', editor.insertCol('right') === false);
  check('插列拒绝有提示', /合并/.test(editor.lastTableError), editor.lastTableError);
  check('插列被拒后列数没变', table.rows[0].length === 2 && table.rows[1].length === 3);

  editor.setCaret(table.rows[0][0].blocks[0].id, 0, 0); // 合并格本身
  check('删合并列返回 false', editor.deleteCol() === false);
  check('删除列拒绝有提示', /合并/.test(editor.lastTableError), editor.lastTableError);
}

// ---------------------------------------------------------------------------
// 6. 结构变了的整表重建：gridSpan / vMerge / tcW 全保留
// ---------------------------------------------------------------------------
console.log('\n=== [6] 整表重建兼容性 ===');
{
  const body =
    '<w:tbl>' +
    '<w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="3000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
    '<w:tr>' +
    '<w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/><w:gridSpan w:val="2"/></w:tcPr>' +
    '<w:p><w:r><w:t>合并头</w:t></w:r></w:p></w:tc>' +
    '<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>' +
    '<w:p><w:r><w:t>右</w:t></w:r></w:p></w:tc>' +
    '</w:tr>' +
    '<w:tr>' +
    '<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/><w:vMerge w:val="restart"/></w:tcPr>' +
    '<w:p><w:r><w:t>纵向</w:t></w:r></w:p></w:tc>' +
    '<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>' +
    '<w:p><w:r><w:t>b2</w:t></w:r></w:p></w:tc>' +
    '<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>' +
    '<w:p><w:r><w:t>c2</w:t></w:r></w:p></w:tc>' +
    '</w:tr>' +
    '</w:tbl>';
  const orig = readDocx(makeDocx(body));
  const doc = structuredClone(orig.doc);
  const tbl = doc.sections[0].blocks.find((b) => b.type === 'table');
  const editor = makeEditor(doc);
  check('读回合并表：2 行', !!tbl && tbl.rows.length === 2);
  check('读回合并表：gridSpan=2', !!tbl && tbl.rows[0][0].gridSpan === 2);
  check('读回合并表：vMerge=restart', !!tbl && tbl.rows[1][0].vMerge === 'restart');

  // 在第一行下方插一行 -> 结构变了 -> 整表重写
  // 第一行没有 vMerge（只有 gridSpan），允许插；第二行是纵向合并组，故意不碰
  editor.setCaret(tbl.rows[0][1].blocks[0].id, 0, 0);
  check('合并表里插行成功', editor.insertRow('below') === true, editor.lastTableError);
  const out = writeDocx(orig, doc);
  const xml = docXmlOf(out);
  check('重建后 gridSpan 保留', xml.includes('<w:gridSpan w:val="2"/>'), '');
  check('重建后 vMerge restart 保留', /<w:vMerge w:val="restart"\/>/.test(xml), '');
  check('重建后 tcW=5000 保留', xml.includes('w:w="5000"'), '');
  const re = readDocx(out);
  const rt = re.doc.sections[0].blocks.find((b) => b.type === 'table');
  check('重建后回读 3 行', !!rt && rt.rows.length === 3, rt && String(rt.rows.length));
  check('重建后合并属性仍在',
    !!rt && rt.rows[0][0].gridSpan === 2
      && rt.rows.some((r) => r[0] && r[0].vMerge === 'restart'));
}

// ---------------------------------------------------------------------------
// 7. 浏览器侧（Playwright）：工具栏真的能改模型
// ---------------------------------------------------------------------------
console.log('\n=== [7] 浏览器 e2e ===');

const BASE = (process.env.DOCXAI_URL || 'http://127.0.0.1:7788').replace(/\/+$/, '');
const T = Number(process.env.E2E_TIMEOUT || 8000);

async function loadChromium() {
  try {
    return (await import('playwright')).chromium;
  } catch {
    const fallback = process.env.PLAYWRIGHT_PATH || 'playwright';
    try {
      return (await import(pathToFileURL(fallback).href)).chromium;
    } catch {
      return null;
    }
  }
}

async function browserPart() {
  if (process.env.FORMAT_UI_NO_E2E === '1') {
    skipOrFail('FORMAT_UI_NO_E2E=1 跳过浏览器段');
    return;
  }
  let healthy = false;
  try {
    const res = await fetch(BASE + '/api/health', { signal: AbortSignal.timeout(4000) });
    healthy = res.ok;
  } catch { healthy = false; }
  if (!healthy) {
    skipOrFail(`服务 ${BASE} 不可用，浏览器段无法执行`);
    return;
  }
  const chromium = await loadChromium();
  if (!chromium) {
    skipOrFail('找不到 Playwright，浏览器段无法执行');
    return;
  }

  const browser = await chromium.launch({ headless: process.env.HEADED !== '1' });
  const page = await browser.newPage({ viewport: { width: 1400, height: 1000 } });
  const errors = [];
  page.on('pageerror', (e) => errors.push('pageerror: ' + e.message));
  try {
    await page.goto(BASE + '/docx', { waitUntil: 'domcontentloaded' });
    await page.waitForFunction(() => !!(window.__docxai && window.__docxai.editor), null, { timeout: T });
    await page.waitForTimeout(200);

    // 选中第一段，点「居中」
    const before = await page.evaluate(() => {
      const ed = window.__docxai.editor;
      const b = ed.doc.sections[0].blocks.find((x) => x.type === 'para');
      ed.setCaret(b.id, 0, 0);
      const item = ed.layout.pages[0].items.find((it) => it.kind === 'text' && it.blockId === b.id);
      return { id: b.id, align: b.align || null, x: item ? item.x : null };
    });
    await page.click('#fmt-align-center');
    await page.waitForTimeout(120);
    const after = await page.evaluate((id) => {
      const ed = window.__docxai.editor;
      let target = null;
      for (const sec of ed.doc.sections) {
        const stack = [...(sec.blocks || [])];
        while (stack.length) {
          const b = stack.shift();
          if (b.id === id) { target = b; break; }
          if (b.type === 'table') for (const row of b.rows || []) for (const c of row || []) stack.push(...(c.blocks || []));
        }
      }
      const item = ed.layout.pages[0].items.find((it) => it.kind === 'text' && it.blockId === id);
      return { align: target ? target.align : null, x: item ? item.x : null };
    }, before.id);
    check('e2e 居中：模型 align=center', after.align === 'center', `align=${after.align}`);
    check('e2e 居中：重排后文本 x 右移',
      after.x != null && before.x != null && after.x > before.x + 5,
      `before.x=${before.x} after.x=${after.x}`);

    // 进表格，工具栏出现；点插入行
    const tableBefore = await page.evaluate(() => {
      const ed = window.__docxai.editor;
      let tbl = null;
      for (const sec of ed.doc.sections) {
        tbl = (sec.blocks || []).find((b) => b.type === 'table');
        if (tbl) break;
      }
      if (!tbl) return null;
      ed.setCaret(tbl.rows[1][1].blocks[0].id, 0, 0);
      return { rows: tbl.rows.length, cells: tbl.rows[1].length };
    });
    check('e2e 文档里有表格', !!tableBefore, JSON.stringify(tableBefore));
    if (tableBefore) {
      await page.waitForTimeout(80);
      const visible = await page.evaluate(() => {
        const el = document.getElementById('table-tools');
        return !!el && !el.hidden && el.getBoundingClientRect().width > 0;
      });
      check('e2e 表格工具在表格里可见', visible === true);
      await page.click('#btn-row-insert');
      await page.waitForTimeout(120);
      const tableAfter = await page.evaluate(() => {
        const ed = window.__docxai.editor;
        let tbl = null;
        for (const sec of ed.doc.sections) {
          tbl = (sec.blocks || []).find((b) => b.type === 'table');
          if (tbl) break;
        }
        return tbl ? { rows: tbl.rows.length, inTable: ed.getFormatState().inTable } : null;
      });
      check('e2e 插入行：行数 +1', !!tableAfter && tableAfter.rows === tableBefore.rows + 1,
        `before=${tableBefore.rows} after=${tableAfter && tableAfter.rows}`);
      check('e2e 插入行后光标仍判定在表格里', !!tableAfter && tableAfter.inTable === true);
    }

    check('e2e 无未捕获页面错误', errors.length === 0, errors.join(' | '));
  } finally {
    await browser.close();
  }
}

try {
  await browserPart();
} catch (err) {
  fail += 1;
  console.log(`FAIL  浏览器段异常  ${err && err.stack ? err.stack : err}`);
}

console.log('\n========================================');
console.log(`${pass} PASS, ${fail} FAIL${skipped ? `, ${skipped} SKIP` : ''}`);
if (fail) process.exitCode = 1;
