// test/test-editor-edge.mjs — 编辑内核边界回归（node，无 DOM）
//
// 覆盖已实测确认的 3 个 bug：
//   1. 跨段删除只截 start、不拼 end 余下 runs、也不删 end 块；between 还漏 table。
//   2. 选区格式：先算 eIdx 再切 start，切 start 让 eIdx 后移，漏掉最后一格；
//      同一 run 内 sIdx==eIdx 变成零次。
//   3. 无变化格式先切 run 再算 changed，changed=false 时结构已被切坏。
//
// 运行：node test/test-editor-edge.mjs

import { makeDoc, makeSection, makePara, makeRun, makeTable } from '../core/model.mjs';
import { Editor } from '../web/editor.mjs';

let pass = 0;
let fail = 0;
const failures = [];

function ok(cond, name, detail) {
  if (cond) {
    pass += 1;
    console.log(`PASS  ${name}`);
  } else {
    fail += 1;
    failures.push(name);
    console.log(`FAIL  ${name}${detail ? `  ->  ${detail}` : ''}`);
  }
}

function eq(actual, expected, name) {
  ok(actual === expected, name, `期望 ${JSON.stringify(expected)}，实际 ${JSON.stringify(actual)}`);
}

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
    getBoundingClientRect() { return { left: 0, top: 0, right: width, bottom: height, width, height }; },
    addEventListener() {}, removeEventListener() {},
  };
}

const measure = (text, fontSpec) => String(text == null ? '' : text).length * ((fontSpec && fontSpec.size) || 16) * 0.7;
const emptyLayout = { pages: [], blockMap: {} };

function newEditor(doc) {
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

function blocksOf(editor) {
  return editor.doc.sections[0].blocks;
}

function texts(runs) {
  return (runs || []).map((r) => String(r.text == null ? '' : r.text));
}

function runInfo(runs) {
  return (runs || []).map((r) => ({
    t: String(r.text == null ? '' : r.text),
    b: !!r.bold, i: !!r.italic, u: !!r.underline,
  }));
}

function select(editor, start, end) {
  editor.sel = { anchor: { ...start }, focus: { ...end } };
}

// ---------------------------------------------------------------------------
// A. 同一 run 内选区：中间那段必须真的改到（sIdx==eIdx 零次回归）
// ---------------------------------------------------------------------------
console.log('--- A. 同 run 选区格式 ---');
{
  const doc = makeDoc([makeSection([makePara([makeRun('ABCDE')])])]);
  const b0 = doc.sections[0].blocks[0].id;
  const editor = newEditor(doc);

  select(editor, { blockId: b0, runIndex: 0, charIndex: 1 }, { blockId: b0, runIndex: 0, charIndex: 4 });
  const changed = editor.applyFormat({ bold: true });
  const runs = blocksOf(editor)[0].runs;

  eq(changed, true, '同 run 选区 applyFormat 返回 true');
  eq(JSON.stringify(texts(runs)), JSON.stringify(['A', 'BCD', 'E']), '同 run 选区被切成三段');
  eq(JSON.stringify(runs.map((r) => !!r.bold)), JSON.stringify([false, true, false]), '只有中间 BCD 加粗');
}

// ---------------------------------------------------------------------------
// B. 同段多 run 选区：切 start 后 eIdx 后移，最后一格不能漏
// ---------------------------------------------------------------------------
console.log('--- B. 同段多 run 选区格式 ---');
{
  const doc = makeDoc([makeSection([makePara([makeRun('AAAA'), makeRun('BBBB'), makeRun('CCCC')])])]);
  const b0 = doc.sections[0].blocks[0].id;
  const editor = newEditor(doc);

  select(editor, { blockId: b0, runIndex: 0, charIndex: 2 }, { blockId: b0, runIndex: 2, charIndex: 2 });
  const changed = editor.applyFormat({ bold: true });
  const runs = blocksOf(editor)[0].runs;

  eq(changed, true, '多 run 选区 applyFormat 返回 true');
  eq(JSON.stringify(texts(runs)), JSON.stringify(['AA', 'AA', 'BBBB', 'CC', 'CC']), '选区边界切出 5 段');
  eq(JSON.stringify(runs.map((r) => !!r.bold)), JSON.stringify([false, true, true, true, false]),
    '选区覆盖的 3 段加粗，末尾 CC 没被漏掉');
}

// ---------------------------------------------------------------------------
// C. 跨段格式：每段各自按选区截断
// ---------------------------------------------------------------------------
console.log('--- C. 跨段选区格式 ---');
{
  const doc = makeDoc([makeSection([
    makePara([makeRun('abcd')]),
    makePara([makeRun('efgh')]),
    makePara([makeRun('ijkl')]),
  ])]);
  const [p0, p1, p2] = doc.sections[0].blocks;
  const editor = newEditor(doc);

  select(editor, { blockId: p0.id, runIndex: 0, charIndex: 1 }, { blockId: p1.id, runIndex: 0, charIndex: 2 });
  const changed = editor.applyFormat({ italic: true });

  eq(changed, true, '跨段格式 applyFormat 返回 true');
  eq(JSON.stringify(texts(p0.runs)), JSON.stringify(['a', 'bcd']), '首段只切出 bcd');
  eq(JSON.stringify(p0.runs.map((r) => !!r.italic)), JSON.stringify([false, true]), '首段 bcd 斜体');
  eq(JSON.stringify(texts(p1.runs)), JSON.stringify(['ef', 'gh']), '末段只切出 ef');
  eq(JSON.stringify(p1.runs.map((r) => !!r.italic)), JSON.stringify([true, false]), '末段 ef 斜体');
  eq(JSON.stringify(texts(p2.runs)), JSON.stringify(['ijkl']), '选区外的第三段文本不变');
  eq(!!p2.runs[0].italic, false, '选区外的第三段格式不变');
}

// ---------------------------------------------------------------------------
// D. 无变化格式：不能偷切 run、不能进撤销栈（bug 3）
// ---------------------------------------------------------------------------
console.log('--- D. 无变化格式 ---');
{
  const doc = makeDoc([makeSection([makePara([makeRun('AAAA', { bold: true }), makeRun('BBBB')])])]);
  const b0 = doc.sections[0].blocks[0].id;
  const editor = newEditor(doc);
  const revBefore = editor.doc.rev;
  const histBefore = editor.history.length;

  // 选区完全落在已经加粗的 run 内，再点加粗
  select(editor, { blockId: b0, runIndex: 0, charIndex: 1 }, { blockId: b0, runIndex: 0, charIndex: 3 });
  const changed = editor.applyFormat({ bold: true });
  const runs = blocksOf(editor)[0].runs;

  eq(changed, false, '无变化时 applyFormat 返回 false');
  eq(runs.length, 2, '无变化时 run 数量不变（没有被切开）');
  eq(JSON.stringify(texts(runs)), JSON.stringify(['AAAA', 'BBBB']), '无变化时文本不变');
  eq(editor.history.length, histBefore, '无变化时不进撤销栈');
  eq(editor.doc.rev, revBefore, '无变化时 doc.rev 不变');
}

// 跨多个已经同格式的 run，也不该切
{
  const doc = makeDoc([makeSection([makePara([makeRun('AAAA', { bold: true }), makeRun('BBBB', { bold: true })])])]);
  const b0 = doc.sections[0].blocks[0].id;
  const editor = newEditor(doc);
  const histBefore = editor.history.length;

  select(editor, { blockId: b0, runIndex: 0, charIndex: 1 }, { blockId: b0, runIndex: 1, charIndex: 2 });
  const changed = editor.applyFormat({ bold: true });
  const runs = blocksOf(editor)[0].runs;

  eq(changed, false, '跨 run 但全部已是目标格式：返回 false');
  eq(runs.length, 2, '跨 run 无变化：run 数量不变');
  eq(editor.history.length, histBefore, '跨 run 无变化：不进撤销栈');
}

// ---------------------------------------------------------------------------
// E. 跨段删除：拼上 end 余下 runs，删 end 块（bug 1）
// ---------------------------------------------------------------------------
console.log('--- E. 跨段删除合并 ---');
{
  const doc = makeDoc([makeSection([
    makePara([makeRun('Hello'), makeRun(' World', { bold: true })]),
    makePara([makeRun('Foo', { italic: true }), makeRun('Bar')]),
    makePara([makeRun('Tail')]),
  ])]);
  const [p0, p1, p2] = doc.sections[0].blocks;
  const editor = newEditor(doc);

  select(editor,
    { blockId: p0.id, runIndex: 1, charIndex: 3 },
    { blockId: p1.id, runIndex: 0, charIndex: 1 });
  const changed = editor.deleteBackward();

  eq(changed, true, '跨段删除返回 true');
  eq(blocksOf(editor).length, 2, '跨段删除后少了一个段落');
  eq(blocksOf(editor)[0].id, p0.id, '保留 start 段');
  eq(blocksOf(editor)[1].id, p2.id, 'end 段被删除，第三段还在');
  eq(JSON.stringify(texts(p0.runs)), JSON.stringify(['Hello', ' Wo', 'oo', 'Bar']),
    'start 截断 + end 余下 runs 已拼到 start 末尾');
  eq(p0.runs.map((r) => String(r.text)).join(''), 'Hello WoooBar', '跨段删除后的整段文本正确');
  eq(!!p0.runs[1].bold, true, 'start 原有 run 格式保留');
  eq(!!p0.runs[2].italic, true, 'end 余下的 oo 保留斜体');
  const sel = editor.getSelection();
  eq(sel && sel.focus.blockId, p0.id, '光标落在 start 段');
  eq(sel && sel.focus.runIndex, 1, '光标落在截断点所在 run');
  eq(sel && sel.focus.charIndex, 3, '光标落在截断点');
}

// start 段在 0、end 段在段尾：只删块，不留残余
{
  const doc = makeDoc([makeSection([
    makePara([makeRun('AAA')]),
    makePara([makeRun('BBB')]),
    makePara([makeRun('CCC')]),
  ])]);
  const [p0, p1, p2] = doc.sections[0].blocks;
  const editor = newEditor(doc);

  select(editor, { blockId: p0.id, runIndex: 0, charIndex: 0 }, { blockId: p1.id, runIndex: 0, charIndex: 3 });
  editor.deleteBackward();

  eq(blocksOf(editor).length, 2, 'start=0/end=段尾：只剩两段');
  eq(texts(blocksOf(editor)[0].runs).join(''), '', '首段被清空');
  eq(blocksOf(editor)[1].id, p2.id, '第三段保留');
}

// ---------------------------------------------------------------------------
// F. 跨段删除中间有 table：表格要一起删（bug 1）
// ---------------------------------------------------------------------------
console.log('--- F. 跨段删除含 table ---');
{
  const table = makeTable([[
    { blocks: [makePara([makeRun('TABLE')])] },
  ]]);
  const doc = makeDoc([makeSection([
    makePara([makeRun('AAA')]),
    table,
    makePara([makeRun('BBB')]),
    makePara([makeRun('CCC')]),
    makePara([makeRun('DDD')]),
  ])]);
  const [pA, tbl, pB, pC, pD] = doc.sections[0].blocks;
  const editor = newEditor(doc);

  select(editor, { blockId: pA.id, runIndex: 0, charIndex: 1 }, { blockId: pC.id, runIndex: 0, charIndex: 1 });
  const changed = editor.deleteBackward();

  const out = blocksOf(editor);
  eq(changed, true, '含 table 的跨段删除返回 true');
  eq(out.length, 2, '中间 table、中间段、end 段都被删掉');
  eq(out[0].id, pA.id, 'start 段保留');
  eq(out[1].id, pD.id, 'end 段之后的块保留');
  eq(out.some((b) => b.type === 'table'), false, '表格已从文档里消失');
  eq(texts(out[0].runs).join(''), 'ACC', 'start 截断 + end 余下内容正确');
}

// ---------------------------------------------------------------------------
// G. 跨段删除的撤销能恢复 table 和全部段落
// ---------------------------------------------------------------------------
console.log('--- G. 跨段删除撤销 ---');
{
  const table = makeTable([[
    { blocks: [makePara([makeRun('TABLE')])] },
  ]]);
  const doc = makeDoc([makeSection([
    makePara([makeRun('AAA')]),
    table,
    makePara([makeRun('BBB')]),
    makePara([makeRun('CCC')]),
  ])]);
  const [pA, , , pC] = doc.sections[0].blocks;
  const editor = newEditor(doc);

  select(editor, { blockId: pA.id, runIndex: 0, charIndex: 1 }, { blockId: pC.id, runIndex: 0, charIndex: 1 });
  editor.deleteBackward();
  const afterDelete = blocksOf(editor).length;

  const undone = editor.undo();
  const restored = blocksOf(editor);
  eq(undone, true, '跨段删除后 undo 返回 true');
  ok(afterDelete < restored.length, '删除后块数变少，撤销后恢复', `${afterDelete} -> ${restored.length}`);
  eq(restored.length, 4, '撤销恢复全部 4 个块');
  eq(restored.some((b) => b.type === 'table'), true, '撤销恢复 table');
  eq(texts(restored[0].runs).join(''), 'AAA', '撤销恢复 start 段原文');
  eq(texts(restored[3].runs).join(''), 'CCC', '撤销恢复 end 段原文');
}

// ---------------------------------------------------------------------------

console.log('\n========================================');
console.log(`PASS ${pass}   FAIL ${fail}`);
if (fail) {
  console.log('失败项：');
  for (const f of failures) console.log(`  - ${f}`);
  process.exitCode = 1;
} else {
  console.log('全部通过');
}
console.log('========================================');
