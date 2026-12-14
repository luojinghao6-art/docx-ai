// test/test-editor.mjs — 编辑内核的纯逻辑测试（node，无 DOM）
//
// 覆盖：
//   1. setCaret + insertText 的模型变更与 onChange
//   2. deleteBackward 连续三次
//   3. undo 两次回到初始
//   4. 跨 run 退格合并
//   +  选区替换、hitTest 二分、回车拆段
//
// 说明：IME（composition* / 隐藏 textarea）依赖真实 DOM 与输入法，
// node 里没有 document，这里不测；留到浏览器人工验收。

import { makeDoc, makeSection, makePara, makeRun } from '../core/model.mjs';
import { Editor } from '../web/editor.mjs';

// ---------------------------------------------------------------------------
// 测试脚手架
// ---------------------------------------------------------------------------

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

// 假 canvas：getContext 返回空实现，够构造和调用即可
function makeCanvas(width = 800, height = 1100) {
  const ctx = {
    font: '',
    fillStyle: '',
    strokeStyle: '',
    lineWidth: 1,
    textAlign: 'left',
    textBaseline: 'alphabetic',
    save() {},
    restore() {},
    clearRect() {},
    fillRect() {},
    strokeRect() {},
    setTransform() {},
    beginPath() {},
    moveTo() {},
    lineTo() {},
    stroke() {},
    fill() {},
    fillText() {},
    measureText(text) { return { width: String(text).length * 7 }; },
  };
  return {
    width,
    height,
    style: {},
    clientWidth: width,
    clientHeight: height,
    parentElement: null,
    getContext() { return ctx; },
    getBoundingClientRect() { return { left: 0, top: 0, right: width, bottom: height, width, height }; },
    addEventListener() {},
    removeEventListener() {},
  };
}

// 固定宽度测量：每个字符 0.7em，便于精确断言 hitTest
function makeMeasure() {
  return (text, fontSpec) => String(text == null ? '' : text).length * ((fontSpec && fontSpec.size) || 16) * 0.7;
}

// 假布局：把每个 run 摆成一行里的一个 text item
function buildLayout(doc, measure) {
  const page = { index: 0, w: 800, h: 1100, items: [] };
  const blockMap = {};
  let y = 0;

  const walk = (blocks) => {
    for (const block of blocks || []) {
      if (!block) continue;
      if (block.type === 'table') {
        for (const row of block.rows || []) {
          for (const cell of row || []) if (cell && cell.blocks) walk(cell.blocks);
        }
        continue;
      }
      if (block.type !== 'para') continue;

      const fontSpec = { family: '宋体', size: 10, bold: false, italic: false };
      const runs = block.runs || [];
      let x = 0;

      if (!runs.length) {
        page.items.push({
          kind: 'text', x: 0, y, w: 1, h: 20, baseline: y + 16,
          text: '', fontSpec, color: '#000000', underline: false,
          blockId: block.id, runIndex: 0, charStart: 0, charEnd: 0,
        });
      }

      for (let ri = 0; ri < runs.length; ri += 1) {
        const t = String(runs[ri].text == null ? '' : runs[ri].text);
        const w = measure(t, fontSpec);
        page.items.push({
          kind: 'text', x, y, w, h: 20, baseline: y + 16,
          text: t, fontSpec, color: '#000000', underline: false,
          blockId: block.id, runIndex: ri, charStart: 0, charEnd: t.length,
        });
        x += w;
      }

      blockMap[block.id] = { pageIndex: 0, x: 0, y, w: 800, h: 20 };
      y += 20;
    }
  };

  for (const section of doc.sections || []) walk(section.blocks);
  return { pages: [page], blockMap };
}

function newEditor(doc) {
  const canvas = makeCanvas();
  const measure = makeMeasure();
  const state = { onChanges: 0 };
  const editor = new Editor({
    canvas,
    layout: buildLayout(doc, measure),
    doc,
    onChange() { state.onChanges += 1; },
    relayout(d) { return buildLayout(d, measure); },
    render() {},
    measure,
  });
  return { editor, state, measure };
}

function paraText(editor, blockId) {
  const list = [];
  const walk = (blocks) => {
    for (const b of blocks || []) {
      if (!b) continue;
      if (b.type === 'para') list.push(b);
      if (b.type === 'table') {
        for (const row of b.rows || []) for (const cell of row || []) if (cell) walk(cell.blocks);
      }
    }
  };
  for (const s of editor.doc.sections || []) walk(s.blocks);
  const block = list.find((b) => b.id === blockId);
  return block ? (block.runs || []).map((r) => r.text || '').join('') : null;
}

function findPara(editor, blockId) {
  let found = null;
  const walk = (blocks) => {
    for (const b of blocks || []) {
      if (!b) continue;
      if (b.id === blockId) found = b;
      if (b.type === 'table') {
        for (const row of b.rows || []) for (const cell of row || []) if (cell) walk(cell.blocks);
      }
    }
  };
  for (const s of editor.doc.sections || []) walk(s.blocks);
  return found;
}

// ---------------------------------------------------------------------------
// 1. setCaret + insertText
// ---------------------------------------------------------------------------

console.log('--- 1. setCaret + insertText ---');
{
  const doc = makeDoc([makeSection([makePara([makeRun('Hello世界')])])]);
  const blockId = doc.sections[0].blocks[0].id;
  const { editor, state } = newEditor(doc);

  editor.setCaret(blockId, 0, 'Hello世界'.length);
  const before = state.onChanges;
  const changed = editor.insertText('测试');
  const block = findPara(editor, blockId);
  const text = (block.runs || []).map((r) => r.text || '').join('');

  ok(changed === true, 'insertText 返回 true');
  eq(text, 'Hello世界测试', '文本追加正确');
  ok(block.runs.length >= 1 && block.runs.every((r) => typeof r.id === 'string' && typeof r.text === 'string'),
    'run 结构合理（id/text 齐全）');
  ok(state.onChanges > before, 'onChange 被调用');
  const sel = editor.getSelection();
  eq(sel && sel.focus.charIndex, 'Hello世界测试'.length, '光标停在插入文本之后');
}

// ---------------------------------------------------------------------------
// 2. deleteBackward x3
// ---------------------------------------------------------------------------

console.log('--- 2. deleteBackward 连续三次 ---');
{
  const doc = makeDoc([makeSection([makePara([makeRun('Hello世界')])])]);
  const blockId = doc.sections[0].blocks[0].id;
  const { editor } = newEditor(doc);

  editor.setCaret(blockId, 0, 'Hello世界'.length);
  editor.insertText('测试');
  const afterInsert = paraText(editor, blockId);

  editor.deleteBackward();
  editor.deleteBackward();
  editor.deleteBackward();
  const afterDelete = paraText(editor, blockId);

  eq(afterInsert.length - afterDelete.length, 3, '长度减少 3');
  eq(afterDelete, 'Hello世', '三次退格删掉「试」「测」「界」');
}

// ---------------------------------------------------------------------------
// 3. undo x2
// ---------------------------------------------------------------------------

console.log('--- 3. undo 两次 ---');
{
  const INITIAL = 'Hello世界';
  const doc = makeDoc([makeSection([makePara([makeRun(INITIAL)])])]);
  const blockId = doc.sections[0].blocks[0].id;
  const { editor } = newEditor(doc);

  editor.setCaret(blockId, 0, INITIAL.length);
  editor.insertText('测试');
  eq(paraText(editor, blockId), INITIAL + '测试', '插入后文本正确');

  const u1 = editor.undo();
  eq(u1, true, '第一次 undo 返回 true');
  eq(paraText(editor, blockId), INITIAL, '第一次 undo 回到初始');

  const u2 = editor.undo();
  eq(u2, false, '第二次 undo 无历史可退，返回 false');
  eq(paraText(editor, blockId), INITIAL, '第二次 undo 后仍是初始');

  // 追加：redo 能把插入找回来
  const r1 = editor.redo();
  eq(r1, true, 'redo 返回 true');
  eq(paraText(editor, blockId), INITIAL + '测试', 'redo 恢复插入');
}

// ---------------------------------------------------------------------------
// 4. 跨 run 退格合并
// ---------------------------------------------------------------------------

console.log('--- 4. 跨 run deleteBackward 合并 ---');
{
  const doc = makeDoc([makeSection([
    makePara([makeRun('ABC'), makeRun('DEF')]),
  ])]);
  const blockId = doc.sections[0].blocks[0].id;
  const { editor } = newEditor(doc);

  const before = findPara(editor, blockId);
  eq(before.runs.length, 2, '初始有两个 run');

  editor.setCaret(blockId, 1, 0);
  const changed = editor.deleteBackward();
  const after = findPara(editor, blockId);

  ok(changed === true, 'deleteBackward 返回 true');
  eq(after.runs.length, 1, '两个 run 合并成一个');
  eq(after.runs[0].text, 'ABCDEF', '合并后文本连续');
  const sel = editor.getSelection();
  eq(sel && sel.focus.runIndex, 0, '光标落在合并后的 run');
  eq(sel && sel.focus.charIndex, 3, '光标停在原分界处');
}

// ---------------------------------------------------------------------------
// 5. 选区替换
// ---------------------------------------------------------------------------

console.log('--- 5. shift 扩选 + 插入替换选区 ---');
{
  const doc = makeDoc([makeSection([makePara([makeRun('ABCDEF')])])]);
  const blockId = doc.sections[0].blocks[0].id;
  const { editor } = newEditor(doc);

  editor.setCaret(blockId, 0, 2);          // AB|CDEF
  editor.moveCaret('right', true);          // 扩到 3
  editor.moveCaret('right', true);          // 扩到 4 -> AB[CD]EF
  const range = editor.getSelection();
  eq(range.anchor.charIndex, 2, 'anchor 在 2');
  eq(range.focus.charIndex, 4, 'focus 在 4');

  editor.insertText('XY');
  eq(paraText(editor, blockId), 'ABXYEF', '选区被 XY 替换');
}

// ---------------------------------------------------------------------------
// 6. hitTest 二分
// ---------------------------------------------------------------------------

console.log('--- 6. hitTest 字符二分 ---');
{
  const doc = makeDoc([makeSection([makePara([makeRun('ABCDEF')])])]);
  const blockId = doc.sections[0].blocks[0].id;
  const { editor } = newEditor(doc);

  // 字号 10、每字 7px。x=10 落在第 2 个字符前（7px）与第 3 个前（14px）之间，
  // 离 7px 更近 -> charIndex 1。
  const hit = editor.hitTest(10, 5);
  ok(!!hit, 'hitTest 命中 text item');
  if (hit) {
    eq(hit.blockId, blockId, '命中的 blockId 正确');
    eq(hit.runIndex, 0, '命中的 runIndex 正确');
    eq(hit.charIndex, 1, '二分得到 charIndex=1');
  }

  eq(editor.hitTest(5000, 5000), null, '画布外返回 null');
}

// ---------------------------------------------------------------------------
// 7. Enter 拆段
// ---------------------------------------------------------------------------

console.log('--- 7. splitParagraph 回车拆段 ---');
{
  const doc = makeDoc([makeSection([makePara([makeRun('ABCDEF')])])]);
  const blockId = doc.sections[0].blocks[0].id;
  const { editor } = newEditor(doc);

  editor.setCaret(blockId, 0, 3);   // ABC|DEF
  const changed = editor.splitParagraph();
  const blocks = editor.doc.sections[0].blocks;

  ok(changed === true, 'splitParagraph 返回 true');
  eq(blocks.length, 2, '拆成两个段落');
  eq((blocks[0].runs || []).map((r) => r.text).join(''), 'ABC', '前段文本 ABC');
  eq((blocks[1].runs || []).map((r) => r.text).join(''), 'DEF', '后段文本 DEF');
  const sel = editor.getSelection();
  eq(sel && sel.focus.blockId, blocks[1].id, '光标移到新段落');
  eq(sel && sel.focus.runIndex, 0, '新段落光标 runIndex=0');
  eq(sel && sel.focus.charIndex, 0, '新段落光标 charIndex=0');
}

// ---------------------------------------------------------------------------
// 8. 多页坐标偏移（item.y 是页内坐标）
// ---------------------------------------------------------------------------

console.log('--- 8. 多页坐标偏移 ---');
{
  const doc = makeDoc([makeSection([makePara([makeRun('ABCDEF')])])]);
  const blockId = doc.sections[0].blocks[0].id;
  const fs = { family: '宋体', size: 10, bold: false, italic: false };
  const measure = makeMeasure();
  const layout = {
    pages: [
      { index: 0, w: 800, h: 1100, items: [] },
      {
        index: 1, w: 800, h: 1100, items: [{
          kind: 'text', x: 50, y: 100, w: measure('ABCDEF', fs), h: 20, baseline: 116,
          text: 'ABCDEF', fontSpec: fs, color: '#000000', underline: false,
          blockId, runIndex: 0, charStart: 0, charEnd: 6,
        }],
      },
    ],
    blockMap: { [blockId]: { pageIndex: 1, x: 50, y: 100, w: 100, h: 20 } },
  };
  const editor = new Editor({
    canvas: makeCanvas(),
    layout,
    doc,
    onChange() {},
    relayout() { return layout; },
    render() {},
    measure,
  });

  const PAGE_OFFSET = 1100 + 32; // 页高 + 默认页间距
  editor.setCaret(blockId, 0, 2);
  const r = editor._caretLayoutRect();
  ok(!!r, '拿到光标矩形');
  if (r) {
    eq(Math.round(r.y), PAGE_OFFSET + 100, '光标 y 加上了第二页偏移');
    eq(Math.round(r.x), 50 + 2 * 7, '光标 x 按前缀测量');
  }

  const hit = editor.hitTest(50 + 2 * 7, PAGE_OFFSET + 105);
  ok(!!hit, 'hitTest 在第二页命中');
  if (hit) eq(hit.charIndex, 2, '第二页命中的 charIndex 正确');
}

// ---------------------------------------------------------------------------
// 9. IME 事件序列（假 DOM，只验证 handler 逻辑，不代表真实输入法）
// ---------------------------------------------------------------------------

console.log('--- 9. IME 事件序列（假 DOM）---');
{
  const IPC = '初始文字';
  const doc = makeDoc([makeSection([makePara([makeRun(IPC)])])]);
  const blockId = doc.sections[0].blocks[0].id;
  const canvas = makeCanvas();

  const fakeParent = {
    style: {},
    scrollLeft: 0,
    scrollTop: 0,
    _children: [],
    appendChild(el) { this._children.push(el); el.parentNode = this; return el; },
    removeChild(el) {
      const i = this._children.indexOf(el);
      if (i >= 0) this._children.splice(i, 1);
      el.parentNode = null;
      return el;
    },
    getBoundingClientRect() { return { left: 0, top: 0, width: 800, height: 1100 }; },
  };
  canvas.parentElement = fakeParent;
  const ctx2 = canvas.getContext('2d');

  const prevDoc = globalThis.document;
  const prevWin = globalThis.window;
  const prevGCS = globalThis.getComputedStyle;

  const fakeEl = (tag) => ({
    tagName: tag,
    style: {},
    value: '',
    width: 0,
    height: 0,
    className: '',
    parentNode: null,
    _handlers: {},
    setAttribute() {},
    addEventListener(type, fn) { (this._handlers[type] || (this._handlers[type] = [])).push(fn); },
    removeEventListener(type, fn) {
      const arr = this._handlers[type];
      if (!arr) return;
      const i = arr.indexOf(fn);
      if (i >= 0) arr.splice(i, 1);
    },
    getContext() { return ctx2; },
    focus() {},
  });

  globalThis.document = { createElement: fakeEl, body: fakeEl('body') };
  globalThis.window = { addEventListener() {}, removeEventListener() {} };
  globalThis.getComputedStyle = () => ({ position: 'relative' });

  let ed = null;
  try {
    const measure = makeMeasure();
    ed = new Editor({
      canvas,
      layout: buildLayout(doc, measure),
      doc,
      onChange() {},
      relayout(d) { return buildLayout(d, measure); },
      render() {},
      measure,
    });
    ed.setCaret(blockId, 0, IPC.length);

    const ta = ed._textarea;
    ok(!!ta, '假 DOM 下创建了隐藏 textarea');
    const fire = (type, ev = {}) => {
      for (const fn of (ta._handlers[type] || [])) fn({ preventDefault() {}, ...ev });
    };

    fire('compositionstart', { data: '' });
    fire('compositionupdate', { data: '测试' });
    eq(paraText(ed, blockId), IPC, '预编辑期间不写模型');
    eq(ed.preedit, '测试', 'preedit 被记录');

    // 模拟 Chrome：compositionend 之前先来一次最终 input
    ta.value = '测试';
    fire('input', { isComposing: false, inputType: 'insertCompositionText' });
    eq(paraText(ed, blockId), IPC, '组字最终 input 被忽略，不会先写模型');

    fire('compositionend', { data: '测试' });
    eq(paraText(ed, blockId), IPC + '测试', 'compositionend 一次性提交且不重复');

    await new Promise((r) => setTimeout(r, 10));

    ta.value = 'X';
    fire('input', { isComposing: false, inputType: 'insertText' });
    eq(paraText(ed, blockId), IPC + '测试X', '普通 input 正常插入');

    const before = ed.doc.sections[0].blocks.length;
    fire('keydown', { isComposing: true, key: 'Enter', keyCode: 13 });
    eq(ed.doc.sections[0].blocks.length, before, '组字中的 Enter 不拆段');

    fire('keydown', { isComposing: false, key: 'Enter', keyCode: 13 });
    eq(ed.doc.sections[0].blocks.length, before + 1, '非组字的 Enter 拆段');
  } finally {
    if (ed) ed.destroy();
    if (prevDoc === undefined) delete globalThis.document; else globalThis.document = prevDoc;
    if (prevWin === undefined) delete globalThis.window; else globalThis.window = prevWin;
    if (prevGCS === undefined) delete globalThis.getComputedStyle; else globalThis.getComputedStyle = prevGCS;
  }
}

// ---------------------------------------------------------------------------
// 汇总
// ---------------------------------------------------------------------------

console.log('');
console.log('========================================');
console.log(`PASS ${pass}   FAIL ${fail}`);
if (fail) {
  console.log('失败项：');
  for (const f of failures) console.log(`  - ${f}`);
  process.exitCode = 1;
} else {
  console.log('全部通过');
}
console.log('========================================');
