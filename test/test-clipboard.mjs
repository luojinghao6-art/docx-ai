// test/test-clipboard.mjs — 剪贴板 / 撤销成组 / 表格 Tab
//
// Node 侧（纯模型，不需要 DOM）：
//   1. 选区序列化：纯文本 + HTML（粗体/斜体/下划线/颜色）
//   2. 连续 insert 合并成一条 history，撤销一次退整段
//   3. 表格 Tab 跳格 / 最后一格新建行 / Shift+Tab 反向
// 浏览器侧（Playwright，需要 7788 在跑）：
//   4. Ctrl+C 后 navigator.clipboard.readText() 内容正确
//   5. Ctrl+V 多行粘贴拆成多个段落
//
// 运行：node test/test-clipboard.mjs
//       服务需在 127.0.0.1:7788；Playwright 默认取 上层目录的 node_modules。

import { pathToFileURL } from 'node:url';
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
  return !!cond;
}
function eq(actual, expected, name) {
  return ok(actual === expected, name,
    `期望 ${JSON.stringify(expected)}，实际 ${JSON.stringify(actual)}`);
}
function includes(haystack, needle, name) {
  return ok(String(haystack).includes(needle), name,
    `未找到 ${JSON.stringify(needle)}\n      实际: ${JSON.stringify(haystack)}`);
}

// ---------------------------------------------------------------------------
// 假 canvas / 布局：editor 构造只需要这些接口
// ---------------------------------------------------------------------------
function makeCanvas(width = 800, height = 1100) {
  const ctx = {
    font: '', fillStyle: '', strokeStyle: '', lineWidth: 1,
    textAlign: 'left', textBaseline: 'alphabetic',
    save() {}, restore() {}, clearRect() {}, fillRect() {}, strokeRect() {},
    setTransform() {}, beginPath() {}, moveTo() {}, lineTo() {}, stroke() {},
    fill() {}, fillText() {},
    measureText(text) { return { width: String(text).length * 7 }; },
  };
  return {
    width, height, style: {}, clientWidth: width, clientHeight: height,
    parentElement: null,
    getContext() { return ctx; },
    getBoundingClientRect() { return { left: 0, top: 0, right: width, bottom: height, width, height }; },
    addEventListener() {}, removeEventListener() {},
  };
}

function buildLayout(doc) {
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
      for (let ri = 0; ri < (block.runs || []).length; ri += 1) {
        page.items.push({
          kind: 'text', x: 0, y, w: 1, h: 20, baseline: y + 16,
          text: String(block.runs[ri].text || ''),
          fontSpec: { family: '宋体', size: 10, bold: false, italic: false },
          color: '#000000', underline: false,
          blockId: block.id, runIndex: ri, charStart: 0,
          charEnd: String(block.runs[ri].text || '').length,
        });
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
  const editor = new Editor({
    canvas,
    layout: buildLayout(doc),
    doc,
    onChange() {},
    relayout(d) { return buildLayout(d); },
    render() {},
    measure(text) { return String(text == null ? '' : text).length * 7; },
  });
  return editor;
}

function paraTexts(editor) {
  const out = [];
  for (const section of editor.doc.sections || []) {
    for (const block of section.blocks || []) {
      if (block && block.type === 'para') {
        out.push((block.runs || []).map((r) => r.text || '').join(''));
      }
    }
  }
  return out;
}

function cell(text) {
  return { blocks: [makePara([makeRun(text)])] };
}

console.log('=== [1] 选区序列化：纯文本 + HTML ===');
{
  const r0 = makeRun('Hello ');
  const r1 = makeRun('bold', { bold: true });
  const r2 = makeRun(' red', { color: 'FF0000' });
  const r3 = makeRun(' under', { underline: true });
  const r4 = makeRun(' ital', { italic: true });
  const p0 = makePara([r0, r1, r2, r3, r4]);
  const p1 = makePara([makeRun('第二段')]);
  const doc = makeDoc([makeSection([p0, p1])]);
  const editor = newEditor(doc);

  editor.sel = {
    anchor: { blockId: p0.id, runIndex: 0, charIndex: 0 },
    focus: { blockId: p1.id, runIndex: 0, charIndex: 3 },
  };
  const payload = editor.serializeSelection();
  ok(!!payload, '有选区时返回 payload');
  eq(payload.text, 'Hello bold red under ital\n第二段', '纯文本跨段拼接正确');
  eq(JSON.stringify(payload.paragraphs), JSON.stringify(['Hello bold red under ital', '第二段']),
    'paragraphs 按段拆分');
  includes(payload.html, '<span style="font-weight:bold">bold</span>', 'HTML 保留粗体');
  includes(payload.html, '<span style="color:#FF0000"> red</span>', 'HTML 保留颜色');
  includes(payload.html, '<span style="text-decoration:underline"> under</span>', 'HTML 保留下划线');
  includes(payload.html, '<span style="font-style:italic"> ital</span>', 'HTML 保留斜体');
  includes(payload.html, '<p>Hello ', 'HTML 普通文字不加多余 span');
  includes(payload.html, '</p><p>第二段</p>', 'HTML 段落分隔正确');

  // 同一段内跨 run 的部分选择
  editor.sel = {
    anchor: { blockId: p0.id, runIndex: 1, charIndex: 1 },
    focus: { blockId: p0.id, runIndex: 1, charIndex: 3 },
  };
  const part = editor.serializeSelection();
  eq(part.text, 'ol', '段内部分选区文本正确');
  includes(part.html, '<span style="font-weight:bold">ol</span>', '部分选区保留 run 格式');

  // HTML 转义
  const esc = makePara([makeRun('<b>&"')]);
  const escDoc = makeDoc([makeSection([esc])]);
  const escEditor = newEditor(escDoc);
  escEditor.sel = {
    anchor: { blockId: esc.id, runIndex: 0, charIndex: 0 },
    focus: { blockId: esc.id, runIndex: 0, charIndex: 5 },
  };
  const escPayload = escEditor.serializeSelection();
  eq(escPayload.text, '<b>&"', '纯文本不做 HTML 转义');
  includes(escPayload.html, '&lt;b&gt;&amp;&quot;', 'HTML 正确转义');
  ok(!escPayload.html.includes('<b>'), 'HTML 不残留原始标签');

  // 无选区
  editor.sel = {
    anchor: { blockId: p0.id, runIndex: 0, charIndex: 0 },
    focus: { blockId: p0.id, runIndex: 0, charIndex: 0 },
  };
  eq(editor.serializeSelection(), null, '折叠光标返回 null');
}

console.log('\n=== [2] 连续 insert 合并撤销 ===');
{
  const p = makePara([makeRun('')]);
  const doc = makeDoc([makeSection([p])]);
  const editor = newEditor(doc);
  editor.setCaret(p.id, 0, 0);
  for (const ch of 'abcde') editor.insertText(ch);

  eq(paraTexts(editor)[0], 'abcde', '连打 5 字内容正确');
  eq(editor.history.length, 1, '5 次 insert 只留 1 条 history');
  editor.undo();
  eq(paraTexts(editor)[0], '', '撤销一次退完 5 个字');

  // 间隔超过 800ms：另起一组
  const p2 = makePara([makeRun('')]);
  const doc2 = makeDoc([makeSection([p2])]);
  const ed2 = newEditor(doc2);
  ed2.setCaret(p2.id, 0, 0);
  ed2.insertText('a'); ed2.insertText('b'); ed2.insertText('c');
  eq(ed2.history.length, 1, '连续三次仍是一组');
  ed2.history[ed2.history.length - 1].at = Date.now() - 1000;
  ed2.insertText('d');
  eq(ed2.history.length, 2, '超过 800ms 后新开一组');
  ed2.undo();
  eq(paraTexts(ed2)[0], 'abc', '撤销只退掉新组里的 d');

  // 不同块不合并
  const q0 = makePara([makeRun('')]);
  const q1 = makePara([makeRun('')]);
  const doc3 = makeDoc([makeSection([q0, q1])]);
  const ed3 = newEditor(doc3);
  ed3.setCaret(q0.id, 0, 0);
  ed3.insertText('a'); ed3.insertText('b');
  ed3.setCaret(q1.id, 0, 0);
  ed3.insertText('c');
  eq(ed3.history.length, 2, '换段后不并进上一组');
  ed3.undo();
  eq(paraTexts(ed3)[0], 'ab', '撤销后上一段保留');
  eq(paraTexts(ed3)[1], '', '撤销只退掉当前段的字符');
}

console.log('\n=== [3] 剪切：删除可撤销 ===');
{
  const p = makePara([makeRun('Hello '), makeRun('bold', { bold: true }), makeRun(' end')]);
  const doc = makeDoc([makeSection([p])]);
  const editor = newEditor(doc);
  editor.sel = {
    anchor: { blockId: p.id, runIndex: 1, charIndex: 0 },
    focus: { blockId: p.id, runIndex: 1, charIndex: 4 },
  };
  ok(editor.cutSelection() === true, 'Ctrl+X 返回 true');
  eq(paraTexts(editor)[0], 'Hello  end', '剪切后选区被删掉');
  editor.undo();
  eq(paraTexts(editor)[0], 'Hello bold end', '撤销恢复被剪切的内容');
}

console.log('\n=== [4] 多行粘贴拆段 ===');
{
  const p = makePara([makeRun('')]);
  const doc = makeDoc([makeSection([p])]);
  const editor = newEditor(doc);
  editor.setCaret(p.id, 0, 0);
  ok(editor.pasteMultiline('甲\n乙\n丙') === true, '多行粘贴返回 true');
  eq(JSON.stringify(paraTexts(editor)), JSON.stringify(['甲', '乙', '丙']),
    '三行拆成三个段落');
  eq(editor.history.length, 1, '整次粘贴只占 1 条 history');
  editor.undo();
  eq(JSON.stringify(paraTexts(editor)), JSON.stringify(['']), '一次撤销恢复粘贴前');

  // Windows CRLF
  const p2 = makePara([makeRun('')]);
  const ed2 = newEditor(makeDoc([makeSection([p2])]));
  ed2.setCaret(p2.id, 0, 0);
  ed2.pasteMultiline('A\r\nB');
  eq(JSON.stringify(paraTexts(ed2)), JSON.stringify(['A', 'B']), 'CRLF 也按行拆段');
}

console.log('\n=== [5] 表格 Tab ===');
{
  const table = makeTable([
    [cell('A1'), cell('B1')],
    [cell('A2'), cell('B2')],
  ]);
  const doc = makeDoc([makeSection([table])]);
  const editor = newEditor(doc);
  editor.setCaret(table.rows[0][0].blocks[0].id, 0, 0);

  ok(editor.tabInTable(false) === true, 'Tab 在表格里返回 true');
  eq(editor.sel.focus.blockId, table.rows[0][1].blocks[0].id, 'Tab 跳到下一个单元格');
  eq(editor.sel.focus.charIndex, 0, '落点是段首');

  editor.tabInTable(false);
  eq(editor.sel.focus.blockId, table.rows[1][0].blocks[0].id, '行末 Tab 跳到下一行首格');

  editor.tabInTable(false);
  eq(editor.sel.focus.blockId, table.rows[1][1].blocks[0].id, 'Tab 到达本行最后一格');
  ok(editor.tabInTable(false) === true, '最后一格 Tab 返回 true');
  eq(table.rows.length, 3, '最后一格 Tab 新建一行');
  eq(editor.sel.focus.blockId, table.rows[2][0].blocks[0].id, '新行光标落在首格');
  eq(table.rows[2].length, 2, '新行列数与原行一致');

  // Shift+Tab 反向
  editor.tabInTable(true);
  eq(editor.sel.focus.blockId, table.rows[1][1].blocks[0].id, 'Shift+Tab 回到上一格');
  editor.tabInTable(true);
  eq(editor.sel.focus.blockId, table.rows[1][0].blocks[0].id, 'Shift+Tab 继续向左');
  editor.tabInTable(true);
  eq(editor.sel.focus.blockId, table.rows[0][1].blocks[0].id, '前一行末格反向跳转');

  // 撤销新行
  editor.undo();
  const rowsAfterUndo = editor.doc.sections[0].blocks[0].rows.length;
  eq(rowsAfterUndo, 2, '撤销后新行被移除');

  // 不在表格里
  const solo = makePara([makeRun('x')]);
  const ed2 = newEditor(makeDoc([makeSection([solo])]));
  ed2.setCaret(solo.id, 0, 0);
  eq(ed2.tabInTable(false), false, '普通段落 Tab 不处理');
}

console.log('\n=== [6] 表格 Tab：新行保留 gridSpan ===');
{
  const table = makeTable([
    [{ blocks: [makePara([makeRun('合并')])], gridSpan: 2 }],
  ]);
  const editor = newEditor(makeDoc([makeSection([table])]));
  editor.setCaret(table.rows[0][0].blocks[0].id, 0, 0);
  editor.tabInTable(false);
  eq(table.rows.length, 2, '合并表最后一格也能新建行');
  eq(table.rows[1][0].gridSpan, 2, '新行保留 gridSpan');
}

// ---------------------------------------------------------------------------
// 浏览器侧：真实剪贴板
// ---------------------------------------------------------------------------
async function loadChromium() {
  try {
    return (await import('playwright')).chromium;
  } catch {
    const fallback = process.env.PLAYWRIGHT_PATH || 'playwright';
    return (await import(pathToFileURL(fallback).href)).chromium;
  }
}

async function browserTests() {
  console.log('\n=== [7] Playwright：Ctrl+C / Ctrl+V ===');
  const base = (process.env.DOCXAI_URL || 'http://127.0.0.1:7788').replace(/\/+$/, '');
  const url = /\/docx$/.test(base) ? base : `${base}/docx`;
  let chromium;
  try {
    chromium = await loadChromium();
  } catch (err) {
    ok(false, '加载 Playwright', err && err.message);
    return;
  }

  const browser = await chromium.launch();
  try {
    const context = await browser.newContext({
      permissions: ['clipboard-read', 'clipboard-write'],
      viewport: { width: 1400, height: 1000 },
    });
    const page = await context.newPage();
    const errors = [];
    page.on('pageerror', (err) => errors.push(err && err.message));
    await page.goto(url, { waitUntil: 'load' });
    await page.waitForFunction(
      () => window.__docxai && window.__docxai.editor && window.__docxai.editor.doc,
      null, { timeout: 20000 },
    );

    // Ctrl+C：跨段选区，纯文本内容要一字不差
    await page.evaluate(async () => {
      const m = await import('/model.mjs');
      const ed = window.__docxai.editor;
      const p0 = m.makePara([
        m.makeRun('Hello '),
        m.makeRun('bold', { bold: true }),
        m.makeRun(' red', { color: 'FF0000' }),
      ]);
      const p1 = m.makePara([m.makeRun('第二段')]);
      ed.doc = m.makeDoc([m.makeSection([p0, p1])]);
      ed.history.length = 0;
      ed.redoStack.length = 0;
      ed.relayout();
      ed.sel = {
        anchor: { blockId: p0.id, runIndex: 0, charIndex: 0 },
        focus: { blockId: p1.id, runIndex: 0, charIndex: 3 },
      };
      ed.focus();
    });
    await page.waitForTimeout(60);
    await page.keyboard.press('Control+C');
    await page.waitForTimeout(150);
    const clipText = await page.evaluate(() => navigator.clipboard.readText());
    // Windows 剪贴板读回会把换行规范成 CRLF，比较前统一
    eq(clipText.replace(/\r\n/g, '\n'), 'Hello bold red\n第二段', 'Ctrl+C 写入纯文本正确');

    // Ctrl+V：直接派发 paste 事件（键盘粘贴受系统剪贴板影响，先测处理器）
    await page.evaluate(async () => {
      const m = await import('/model.mjs');
      const ed = window.__docxai.editor;
      const p = m.makePara([m.makeRun('')]);
      ed.doc = m.makeDoc([m.makeSection([p])]);
      ed.history.length = 0;
      ed.redoStack.length = 0;
      ed.relayout();
      ed.setCaret(p.id, 0, 0);
      ed.focus();
      const ta = document.querySelector('.editor-ime');
      const dt = new DataTransfer();
      dt.setData('text/plain', '第一行\n第二行\n第三行');
      ta.dispatchEvent(new ClipboardEvent('paste', {
        clipboardData: dt, bubbles: true, cancelable: true,
      }));
    });
    const afterPaste = await page.evaluate(() => {
      const ed = window.__docxai.editor;
      return {
        texts: ed.doc.sections[0].blocks
          .filter((b) => b.type === 'para')
          .map((b) => (b.runs || []).map((r) => r.text || '').join('')),
        history: ed.history.length,
        sel: ed.sel && ed.sel.focus ? { ...ed.sel.focus } : null,
      };
    });
    eq(JSON.stringify(afterPaste.texts), JSON.stringify(['第一行', '第二行', '第三行']),
      'Ctrl+V 多行变成三个段落');
    eq(afterPaste.history, 1, '一次粘贴只占一条 history');

    const runShell = await page.evaluate(() => document.querySelectorAll('.editor-ime').length);
    eq(runShell, 1, '页面上只有一个编辑 textarea');
    ok(errors.length === 0, '页面无 JS 异常', errors.join(' | '));
  } finally {
    await browser.close();
  }
}

await browserTests();

console.log('\n========================================');
console.log(`PASS ${pass}   FAIL ${fail}`);
if (fail) {
  console.log('失败项：');
  for (const name of failures) console.log(`  - ${name}`);
  process.exitCode = 1;
} else {
  console.log('全部通过');
}
console.log('========================================');
