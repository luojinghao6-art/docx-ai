// test/test-format.mjs — 字符格式（加粗/斜体/下划线/字体/字号/颜色）的纯逻辑测试
//
// 覆盖：
//   1. 有选区：只改选中的字符，前后不受影响
//   2. 无选区：挂 pendingFormat，下一次输入带上格式
//   3. 字体 / 字号 / 颜色
//   4. undo 能撤回格式修改

import { makeDoc, makeSection, makePara, makeRun } from '../core/model.mjs';
import { Editor } from '../web/editor.mjs';

let pass = 0;
let fail = 0;

function ok(cond, name, detail) {
  if (cond) { pass += 1; console.log(`PASS  ${name}`); }
  else { fail += 1; console.log(`FAIL  ${name}${detail ? `  ->  ${detail}` : ''}`); }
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

function setup() {
  const doc = makeDoc([makeSection([
    makePara([makeRun('这是一个测试段落。')]),
    makePara([makeRun('第二段文字。')]),
  ])]);
  const editor = new Editor({
    canvas: makeCanvas(),
    layout: emptyLayout,
    doc,
    onChange() {},
    relayout() { return emptyLayout; },
    render() {},
    measure,
  });
  const b0 = doc.sections[0].blocks[0].id;
  const b1 = doc.sections[0].blocks[1].id;
  return { editor, doc, b0, b1 };
}

// ---------------------------------------------------------------------------
// 1. 有选区：只加粗前两个字
// ---------------------------------------------------------------------------
{
  const { editor, b0 } = setup();
  editor.setCaret(b0, 0, 0);
  editor.sel = { anchor: { blockId: b0, runIndex: 0, charIndex: 0 }, focus: { blockId: b0, runIndex: 0, charIndex: 2 } };
  const changed = editor.applyFormat({ bold: true });
  const runs = editor.doc.sections[0].blocks[0].runs;
  ok(changed, '有选区时 applyFormat 返回 true');
  eq(runs.length, 2, '选区边界把 run 切成两段');
  eq(runs[0].text, '这是', '前半段文字正确');
  eq(runs[0].bold, true, '前半段加粗');
  eq(runs[1].text, '一个测试段落。', '后半段文字未被改动');
  eq(runs[1].bold, false, '后半段没有加粗');
}

// ---------------------------------------------------------------------------
// 2. 无选区：pendingFormat 作用到下一次输入
// ---------------------------------------------------------------------------
{
  const { editor, b1 } = setup();
  editor.setCaret(b1, 0, 0);
  const changed = editor.applyFormat({ underline: true });
  ok(changed === false, '无选区时 applyFormat 不直接改文档');
  eq(editor.pendingFormat && editor.pendingFormat.underline, true, 'pendingFormat 记下了下划线');
  editor.insertText('XY');
  const runs = editor.doc.sections[0].blocks[1].runs;
  eq(runs[0].text, 'XY', '新输入单独成 run');
  eq(runs[0].underline, true, '新输入带下划线');
  eq(runs[1].text, '第二段文字。', '原有文字没被污染');
  eq(runs[1].underline, false, '原有文字没有下划线');
}

// ---------------------------------------------------------------------------
// 3. 字体 / 字号 / 颜色
// ---------------------------------------------------------------------------
{
  const { editor, b0 } = setup();
  editor.setCaret(b0, 0, 0);
  editor.sel = { anchor: { blockId: b0, runIndex: 0, charIndex: 0 }, focus: { blockId: b0, runIndex: 0, charIndex: 4 } };
  editor.applyFormat({ font: '黑体', size: 32, color: 'FF0000' });
  const r = editor.doc.sections[0].blocks[0].runs[0];
  eq(r.font, '黑体', '字体改成黑体');
  eq(r.size, 32, '字号改成 32 半磅');
  eq(r.color, 'FF0000', '颜色改成红色');
}

// ---------------------------------------------------------------------------
// 4. 撤销
// ---------------------------------------------------------------------------
{
  const { editor, b0 } = setup();
  editor.setCaret(b0, 0, 0);
  editor.sel = { anchor: { blockId: b0, runIndex: 0, charIndex: 0 }, focus: { blockId: b0, runIndex: 0, charIndex: 3 } };
  editor.applyFormat({ italic: true });
  eq(editor.doc.sections[0].blocks[0].runs.some((r) => r.italic), true, '斜体已生效');
  editor.undo();
  const runs = editor.doc.sections[0].blocks[0].runs;
  eq(runs.length, 1, '撤销后 run 合并回一段');
  eq(runs[0].italic, false, '撤销后斜体消失');
}

// ---------------------------------------------------------------------------
// 5. getFormatState 读当前格式
// ---------------------------------------------------------------------------
{
  const { editor, b0 } = setup();
  editor.setCaret(b0, 0, 1);
  const st = editor.getFormatState();
  eq(st.font, '宋体', 'getFormatState 读到默认字体');
  eq(st.size, 21, 'getFormatState 读到默认字号');
  eq(st.bold, false, 'getFormatState 默认不加粗');
}

console.log('\n========================================');
console.log(`PASS ${pass}   FAIL ${fail}`);
console.log(fail === 0 ? '全部通过' : '有失败项');
console.log('========================================');
process.exit(fail === 0 ? 0 : 1);
