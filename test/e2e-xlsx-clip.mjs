#!/usr/bin/env node
// docx-ai/test/e2e-xlsx-clip.mjs — XLSX 剪贴板 / 键盘导航 / 列宽自适应 E2E
// 运行：node test/e2e-xlsx-clip.mjs
// 依赖：Playwright；服务需已在 127.0.0.1:7788 运行（本脚本不启动/停止服务）。
//
// 覆盖：
//   1. 选中 2×2 后 Ctrl+C：剪贴板 text/plain 是 TSV，text/html 是 <table>。
//   2. Ctrl+V：把 TSV 字符串按行列铺到以活动格为左上角的区域，单格里的 \t/\n 也拆开。
//   3. Ctrl+↓ / Ctrl+↑ / Shift+Ctrl+↑：跳非空行、扩选。
//   4. 双击列头右边界：colWidths 按内容自适应。
//   5. Ctrl+X：复制并清空选区（走撤销栈），Ctrl+Z 能还原。

import { pathToFileURL } from 'node:url';
import { resetBaseline } from './_baseline.mjs';

const BASE = (process.env.DOCXAI_URL || 'http://127.0.0.1:7788').replace(/\/+$/, '');
const TARGET = BASE + '/xlsx';
const VIEWPORT = { width: 1400, height: 1000 };
const T = Number(process.env.E2E_TIMEOUT || 8000);

async function loadChromium() {
  try {
    return (await import('playwright')).chromium;
  } catch (e1) {
    const fallback = process.env.PLAYWRIGHT_PATH || 'playwright';
    try {
      return (await import(pathToFileURL(fallback).href)).chromium;
    } catch (e2) {
      console.error('无法加载 Playwright：', e1 && e1.message, '/', e2 && e2.message);
      process.exit(2);
    }
  }
}

let pass = 0;
let fail = 0;
const failures = [];
function ok(cond, name, detail) {
  if (cond) { pass += 1; console.log(`PASS  ${name}`); }
  else { fail += 1; failures.push(name); console.log(`FAIL  ${name}${detail ? `\n      -> ${detail}` : ''}`); }
  return !!cond;
}

async function main() {
  try {
    await fetch(BASE + '/api/health', { signal: AbortSignal.timeout(4000) });
  } catch {
    try {
      await fetch(TARGET, { signal: AbortSignal.timeout(4000) });
    } catch (err) {
      console.error(`服务不可用：${BASE}（${(err && err.message) || err}）`);
      console.error('先启动：cd /d/claude/docx-ai && node server/index.mjs');
      process.exit(2);
    }

  // 每个套件开头把服务端重置到基线，别吃前面套件留下的脏状态。
  await resetBaseline(BASE);
  }

  const chromium = await loadChromium();
  const browser = await chromium.launch({ headless: process.env.HEADED !== '1' });
  const context = await browser.newContext({
    viewport: VIEWPORT,
    permissions: ['clipboard-read', 'clipboard-write'],
  });
  const page = await context.newPage();
  const pageErrors = [];
  page.on('pageerror', (e) => pageErrors.push('pageerror: ' + e.message));
  page.on('console', (m) => { if (m.type() === 'error') pageErrors.push('console: ' + m.text()); });

  console.log('=== docx-ai XLSX 剪贴板/导航 E2E ===');
  console.log(`目标 ${TARGET}`);

  let status = 0;
  let navErr = null;
  try {
    const resp = await page.goto(TARGET, { waitUntil: 'domcontentloaded', timeout: 15000 });
    status = resp ? resp.status() : 0;
  } catch (e) {
    navErr = e;
  }
  ok(status === 200, '0 路由 /xlsx 可访问（HTTP 200）',
    navErr ? String(navErr.message || navErr) : `HTTP ${status}`);

  let ready = false;
  try {
    await page.waitForFunction(() => {
      const c = [...document.querySelectorAll('canvas')].find((x) => {
        const r = x.getBoundingClientRect();
        return r.width > 0 && r.height > 0;
      });
      return !!c && !!(window.__xlsx && window.__xlsx.view && window.__xlsx.view.sheet);
    }, null, { timeout: T });
    ready = true;
  } catch { /* 下面统一报 */ }
  if (!ok(ready, '0 XlsxView 实例就绪（window.__xlsx.view.sheet）')) {
    await page.close();
    await browser.close();
    console.log(`\nPASS ${pass}   FAIL ${fail}`);
    process.exitCode = 1;
    return;
  }

  // -------------------------------------------------------------------------
  // 0. 清成可预测的数据集
  //    A1:B2 = 10/20/30/40，A 列 0..4 行 = 10/30/50/60/70
  // -------------------------------------------------------------------------
  const geo = await page.evaluate(() => {
    const view = window.__xlsx.view;
    const sheet = view.sheet;
    sheet.cells = {};
    sheet.merges = [];
    sheet.colWidths = {};
    sheet.rowHeights = {};
    // 标记整片已加载，别让懒加载把服务端旧数据合并回来
    sheet.loadedRanges = [[0, 999999]];
    view.invalidateStructure();
    view.setSheet(view.sheetId);
    view.setZoom(1);
    view.scrollX = 0;
    view.scrollY = 0;

    const put = (r, c, v) => view.setCellText(r, c, v);
    put(0, 0, '10'); put(0, 1, '20');
    put(1, 0, '30'); put(1, 1, '40');
    put(2, 0, '50'); put(3, 0, '60'); put(4, 0, '70');

    view.undoStack.length = 0;
    view.redoStack.length = 0;
    view.anchor = { r: 0, c: 0 };
    view.focus = { r: 1, c: 1 };
    view._afterSelect();
    view.focusInput();

    const rect = view.canvas.getBoundingClientRect();
    const v = view._view();
    return {
      rect: { left: rect.left, top: rect.top },
      viewLeft: v.left,
      viewTop: v.top,
      zoom: view.zoom,
      dataRows: view.dataRows,
      dataCols: view.dataCols,
    };
  });
  ok(geo.dataRows >= 5 && geo.dataCols >= 2, '0 测试数据就绪', JSON.stringify(geo));

  const select = (r1, c1, r2, c2) => page.evaluate(({ r1, c1, r2, c2 }) => {
    const view = window.__xlsx.view;
    view.anchor = { r: r1, c: c1 };
    view.focus = { r: r2, c: c2 };
    view._afterSelect();
    view.focusInput();
  }, { r1, c1, r2, c2 });

  // -------------------------------------------------------------------------
  // 1. Ctrl+C：2×2 -> TSV + text/html <table>
  // -------------------------------------------------------------------------
  await select(0, 0, 1, 1);
  await page.keyboard.press('Control+c');
  await page.waitForTimeout(150);

  const clip = await page.evaluate(async () => {
    const out = { text: '', html: '', types: [] };
    try { out.text = await navigator.clipboard.readText(); } catch (e) { out.text = 'ERR:' + e.message; }
    try {
      const items = await navigator.clipboard.read();
      for (const it of items) {
        out.types.push(...it.types);
        if (it.types.includes('text/html')) {
          out.html = await (await it.getType('text/html')).text();
        }
      }
    } catch (e) { out.html = 'ERR:' + e.message; }
    return out;
  });
  // Windows 剪贴板读出来会把 \n 规范成 \r\n，导出侧本身是 \n；比较前统一。
  const normClip = (s) => String(s == null ? '' : s).replace(/\r\n?/g, '\n');
  ok(normClip(clip.text) === '10\t20\n30\t40', '1 Ctrl+C 复制 2×2 为 TSV（\\t 列 / \\n 行）',
    JSON.stringify(clip.text));
  ok(/<table[\s>]/i.test(clip.html)
    && clip.html.includes('<td>10</td>')
    && clip.html.includes('<td>40</td>'),
  '1 剪贴板同时带 text/html 的 <table> 版本', JSON.stringify(clip.html).slice(0, 160));
  ok(clip.types.includes('text/html'), '1 剪贴板 item 声明了 text/html 类型',
    JSON.stringify(clip.types));

  // -------------------------------------------------------------------------
  // 2. Ctrl+V：TSV 字符串铺到活动格，拆行拆列
  // -------------------------------------------------------------------------
  await page.evaluate(async () => {
    await navigator.clipboard.writeText('甲\t乙\n丙\t丁');
  });
  // Ctrl+V 只有在 view 拿到 clipboard-read 权限时才接管；等权限查询落定
  await page.waitForFunction(() => window.__xlsx.view.canReadClipboard(), null, { timeout: 3000 })
    .catch(() => { /* 下面断言会报 */ });
  await select(6, 6, 6, 6);
  await page.keyboard.press('Control+v');
  try {
    await page.waitForFunction(() => {
      const v = window.__xlsx.view;
      return v._rawText(v._cell(6, 6)) === '甲' && v._rawText(v._cell(7, 7)) === '丁';
    }, null, { timeout: 3000 });
  } catch { /* 下面断言报 */ }

  const pasted = await page.evaluate(() => {
    const v = window.__xlsx.view;
    const at = (r, c) => v._rawText(v._cell(r, c));
    return {
      a: at(6, 6), b: at(6, 7), c: at(7, 6), d: at(7, 7),
      below: at(8, 6),
      sel: v.getSelection(),
    };
  });
  ok(pasted.a === '甲' && pasted.b === '乙' && pasted.c === '丙' && pasted.d === '丁',
    '2 Ctrl+V 把 TSV 拆成 2×2 铺开', JSON.stringify(pasted));
  ok(pasted.below === '', '2 粘贴区域之外没被多写', JSON.stringify(pasted.below));
  ok(pasted.sel.r1 === 6 && pasted.sel.c1 === 6 && pasted.sel.r2 === 7 && pasted.sel.c2 === 7,
    '2 粘贴后选区覆盖粘贴区域', JSON.stringify(pasted.sel));

  // 单格内容里含 \t/\n 也必须拆开（放 D/E 列，别污染 Ctrl+↓ 用的 A 列）
  await select(10, 3, 10, 3);
  await page.evaluate(() => window.__xlsx.view.pasteText('X1\tX2\nX3\tX4'));
  const inline = await page.evaluate(() => {
    const v = window.__xlsx.view;
    return {
      a: v._rawText(v._cell(10, 3)),
      b: v._rawText(v._cell(10, 4)),
      c: v._rawText(v._cell(11, 3)),
      d: v._rawText(v._cell(11, 4)),
    };
  });
  ok(inline.a === 'X1' && inline.b === 'X2' && inline.c === 'X3' && inline.d === 'X4',
    '2 单格内嵌 \\t/\\n 的文本也拆成行列', JSON.stringify(inline));

  // -------------------------------------------------------------------------
  // 3. Ctrl+方向键：跳到非空首/末行，Shift 扩选
  // -------------------------------------------------------------------------
  await select(0, 0, 0, 0);
  await page.keyboard.press('Control+ArrowDown');
  const down = await page.evaluate(() => window.__xlsx.view.getSelection());
  ok(down.active.r === 4 && down.active.c === 0,
    '3 Ctrl+↓ 跳到 A 列最后一个非空行（0 基 row=4）', JSON.stringify(down.active));

  await page.keyboard.press('Control+Shift+ArrowUp');
  const up = await page.evaluate(() => window.__xlsx.view.getSelection());
  ok(up.r1 === 0 && up.r2 === 4 && up.c1 === 0 && up.c2 === 0,
    '3 Shift+Ctrl+↑ 从末行扩选到首个非空行', JSON.stringify(up));
  ok(up.active.r === 4, '3 扩选时活动格留在起始行', JSON.stringify(up.active));

  await page.keyboard.press('Control+ArrowUp');
  const toTop = await page.evaluate(() => window.__xlsx.view.getSelection());
  ok(toTop.active.r === 0, '3 Ctrl+↑ 回到首个非空行', JSON.stringify(toTop.active));

  // -------------------------------------------------------------------------
  // 4. 双击列头右边界：列宽按内容自适应
  // -------------------------------------------------------------------------
  const fit = await page.evaluate(() => {
    const view = window.__xlsx.view;
    view.setZoom(1);
    view.scrollX = 0;
    view.scrollY = 0;
    view.setCellText(0, 8, '这是一个很长的单元格内容');
    view.redraw();
    const rect = view.canvas.getBoundingClientRect();
    const v = view._view();
    const z = view.zoom;
    // 列 8 右边界 = _colStart(9)；落在边界内侧 2px，保证 _colAt 命中列 8
    const edgeX = view._colStart(9) - 2;
    return {
      before: view._colW(8),
      storedBefore: view.sheet.colWidths[8],
      x: rect.left + v.left + (edgeX - view.scrollX) * z,
      y: rect.top + v.top / 2,
      boundary: view._colStart(9),
      colAt: view._colAt(view._colStart(9) - 2),
    };
  });
  await page.mouse.dblclick(fit.x, fit.y);
  await page.waitForTimeout(120);
  const fitted = await page.evaluate(() => {
    const view = window.__xlsx.view;
    return { after: view._colW(8), storedAfter: view.sheet.colWidths[8] };
  });
  ok(fit.colAt === 8, '4 探测点落在列 8 的右边界内侧', JSON.stringify(fit));
  ok(fitted.after > fit.before && fitted.after > 80,
    '4 双击列边界后列宽按内容变宽并写回 colWidths',
    JSON.stringify({ before: fit.before, after: fitted.after, stored: fitted.storedAfter }));

  // -------------------------------------------------------------------------
  // 5. Ctrl+X：复制并清空，Ctrl+Z 还原
  // -------------------------------------------------------------------------
  await select(0, 0, 1, 1);
  await page.keyboard.press('Control+x');
  await page.waitForTimeout(120);
  const cut = await page.evaluate(() => {
    const v = window.__xlsx.view;
    const at = (r, c) => v._rawText(v._cell(r, c));
    return { a: at(0, 0), b: at(0, 1), c: at(1, 0), d: at(1, 1), undo: v.undoStack.length };
  });
  ok(cut.a === '' && cut.b === '' && cut.c === '' && cut.d === '',
    '5 Ctrl+X 清空选区内容', JSON.stringify(cut));
  ok(cut.undo > 0, '5 剪切清空进入了撤销栈', JSON.stringify(cut.undo));

  const cutClip = await page.evaluate(async () => navigator.clipboard.readText().catch((e) => 'ERR:' + e.message));
  ok(normClip(cutClip) === '10\t20\n30\t40', '5 Ctrl+X 同时把原内容放进剪贴板', JSON.stringify(cutClip));

  await page.keyboard.press('Control+z');
  const undone = await page.evaluate(() => {
    const v = window.__xlsx.view;
    const at = (r, c) => v._rawText(v._cell(r, c));
    return { a: at(0, 0), b: at(0, 1), c: at(1, 0), d: at(1, 1) };
  });
  ok(undone.a === '10' && undone.b === '20' && undone.c === '30' && undone.d === '40',
    '5 Ctrl+Z 还原被剪切的内容', JSON.stringify(undone));

  // -------------------------------------------------------------------------

  if (pageErrors.length) {
    console.log('\n页面错误（前 8 条）：');
    for (const e of pageErrors.slice(0, 8)) console.log('  ' + e);
  }

  await page.close();
  await browser.close();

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
}

main().catch((err) => {
  console.error('测试入口异常：', err && err.stack ? err.stack : err);
  process.exit(1);
});
