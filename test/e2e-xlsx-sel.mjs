#!/usr/bin/env node
// docx-ai/test/e2e-xlsx-sel.mjs — XLSX 选择/编辑边界回归（Playwright）
// 运行：cd /d/claude && node docx-ai/test/e2e-xlsx-sel.mjs
// 依赖：上层目录的 node_modules/playwright；服务需已在 127.0.0.1:7788 运行
// 本脚本不会启动/停止服务；连不上直接 exit 2。
//
// 覆盖：
//   1. Esc 取消编辑后公式栏要恢复原值；接着在公式栏按 Enter 不能把单元格清空。
//   2. IME 组字中鼠标点别的单元格：不能把拼音 commit 进去；
//      compositionend 之后才提交最终汉字并移动选区。
//
// IME 部分在无头浏览器里用 compositionstart/update/end + mousedown 事件模拟，
// 真机中文输入法仍建议人工再过一遍（人工步骤见文末）。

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
  const page = await browser.newPage({ viewport: VIEWPORT });
  const pageErrors = [];
  page.on('pageerror', (e) => pageErrors.push('pageerror: ' + e.message));
  page.on('console', (m) => { if (m.type() === 'error') pageErrors.push('console: ' + m.text()); });

  console.log('=== docx-ai XLSX 选择/编辑边界 E2E ===');
  console.log(`目标 ${TARGET}`);

  let status = 0;
  let navErr = null;
  try {
    const resp = await page.goto(TARGET, { waitUntil: 'domcontentloaded', timeout: 15000 });
    status = resp ? resp.status() : 0;
  } catch (e) {
    navErr = e;
  }
  ok(status === 200, '1 路由 /xlsx 可访问（HTTP 200）',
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
  if (!ok(ready, '1 XlsxView 实例就绪（window.__xlsx.view.sheet）')) {
    await page.close();
    await browser.close();
    console.log(`\nPASS ${pass}   FAIL ${fail}`);
    process.exitCode = 1;
    return;
  }

  // -------------------------------------------------------------------------
  // 2. Esc 取消编辑：公式栏恢复原值，Enter 不清格
  // -------------------------------------------------------------------------
  const escSetup = await page.evaluate(() => {
    const view = window.__xlsx.view;
    const r = 2;
    const c = 2;
    view.setCellText(r, c, '原值');
    view.focusInput();
    view.startEdit(false);
    view.ta.value = '改过的值';
    view.editing.text = view.ta.value;
    view.ta.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }));
    const formula = document.getElementById('formulaInput');
    return {
      editing: !!view.editing,
      composing: !!view.composing,
      cellRaw: view._rawText(view._cell(r, c)),
      formula: formula ? formula.value : null,
      ref: (document.getElementById('cellRef') || {}).textContent || null,
      r,
      c,
    };
  });

  ok(escSetup.editing === false, '2 Esc 后退出编辑态', JSON.stringify(escSetup));
  ok(escSetup.cellRaw === '原值', '2 Esc 后单元格仍是原值', `cell=${JSON.stringify(escSetup.cellRaw)}`);
  ok(escSetup.formula === '原值', '2 Esc 后公式栏恢复原值（不是空）', `formula=${JSON.stringify(escSetup.formula)}`);

  await page.focus('#formulaInput');
  await page.keyboard.press('Enter');
  await page.waitForTimeout(120);
  const afterEnter = await page.evaluate(({ r, c }) => {
    const view = window.__xlsx.view;
    return {
      cellRaw: view._rawText(view._cell(r, c)),
      formula: (document.getElementById('formulaInput') || {}).value ?? null,
    };
  }, escSetup);
  ok(afterEnter.cellRaw === '原值', '2 Esc 后在公式栏按 Enter 不清空单元格',
    `cell=${JSON.stringify(afterEnter.cellRaw)} formula=${JSON.stringify(afterEnter.formula)}`);

  // -------------------------------------------------------------------------
  // 3. IME 组字中点击：不能 commit 拼音；compositionend 后提交汉字并移动
  // -------------------------------------------------------------------------
  const ime = await page.evaluate(() => {
    const view = window.__xlsx.view;
    const from = { r: 2, c: 2 };
    const to = { r: 4, c: 3 };
    view.setCellText(from.r, from.c, '起点');
    view.focusInput();

    const ta = view.ta;
    const fire = (type, data) => ta.dispatchEvent(new CompositionEvent(type, { bubbles: true, data }));

    // 进入组字
    fire('compositionstart', '');
    view.ta.value = 'nihao';
    fire('compositionupdate', 'nihao');
    const during = {
      editing: !!view.editing,
      composing: !!view.composing,
      preedit: view.preedit,
    };

    // 组字中点另一个单元格：只挂起，不能立刻 commit
    const rect = view.canvas.getBoundingClientRect();
    const v = view._view();
    const z = view.zoom;
    const x = rect.left + v.left + (view._colStart(to.c) + view._colW(to.c) / 2 - view.scrollX) * z;
    const y = rect.top + v.top + (view._rowStart(to.r) + view._rowH(to.r) / 2 - view.scrollY) * z;
    view.canvas.dispatchEvent(new MouseEvent('mousedown', {
      bubbles: true, cancelable: true, button: 0, clientX: x, clientY: y,
    }));

    const afterDown = {
      editing: !!view.editing,
      composing: !!view.composing,
      pending: !!view._pendingMove,
      cellRaw: view._rawText(view._cell(from.r, from.c)),
      anchor: { ...view.anchor },
    };

    // compositionend：此时 ta.value 才是最终汉字
    view.ta.value = '你好';
    fire('compositionend', '你好');

    const afterEnd = {
      editing: !!view.editing,
      composing: !!view.composing,
      pending: !!view._pendingMove,
      cellRaw: view._rawText(view._cell(from.r, from.c)),
      anchor: { ...view.anchor },
      focus: { ...view.focus },
    };

    return { from, to, during, afterDown, afterEnd };
  });

  ok(ime.during.editing && ime.during.composing, '3 组字中处于编辑+composing 状态',
    JSON.stringify(ime.during));
  ok(ime.afterDown.editing === true && ime.afterDown.composing === true,
    '3 组字中 mousedown 不立即结束编辑（没有把拼音 commit 进去）',
    JSON.stringify(ime.afterDown));
  ok(ime.afterDown.pending === true, '3 组字中 mousedown 挂起了 pendingMove',
    JSON.stringify(ime.afterDown));
  ok(ime.afterDown.cellRaw === '起点', '3 组字中 mousedown 后单元格没有被写入拼音',
    `cell=${JSON.stringify(ime.afterDown.cellRaw)}`);
  ok(ime.afterDown.anchor.r === ime.from.r && ime.afterDown.anchor.c === ime.from.c,
    '3 组字中 mousedown 后选区没有提前跳到目标格', JSON.stringify(ime.afterDown.anchor));

  ok(ime.afterEnd.editing === false, '3 compositionend 后提交并退出编辑',
    JSON.stringify(ime.afterEnd));
  ok(ime.afterEnd.cellRaw === '你好', '3 提交的是最终汉字「你好」而不是拼音 nihao',
    `cell=${JSON.stringify(ime.afterEnd.cellRaw)}`);
  ok(ime.afterEnd.anchor.r === ime.to.r && ime.afterEnd.anchor.c === ime.to.c,
    '3 compositionend 后选区移动到点击的目标格', JSON.stringify(ime.afterEnd.anchor));
  ok(ime.afterEnd.pending === false, '3 pendingMove 已消费清空', JSON.stringify(ime.afterEnd));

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
  console.log('\n人工补充（真机中文输入法）：');
  console.log('  1) 双击单元格，用拼音输入「你好」但不选词，直接点另一个单元格；');
  console.log('     期望：原单元格保存「你好」，选区跳到点击的格子，不能出现 nihao。');
  console.log('  2) 双击单元格改值后按 Esc；期望：公式栏立即恢复成单元格原值，再按 Enter 单元格不变。');
}

main().catch((err) => {
  console.error('测试入口异常：', err && err.stack ? err.stack : err);
  process.exit(1);
});
