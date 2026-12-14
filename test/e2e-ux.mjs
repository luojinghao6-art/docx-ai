#!/usr/bin/env node
// docx-ai/test/e2e-ux.mjs — 交互回归：返回入口、保存后焦点、撤销、接口失败态。
// 运行：cd /d/claude && node docx-ai/test/e2e-ux.mjs
// 依赖：上层目录的 node_modules/playwright；服务需已在 127.0.0.1:7788 运行。

import { pathToFileURL } from 'node:url';
import { resetBaseline } from './_baseline.mjs';

const BASE = (process.env.DOCXAI_URL || 'http://127.0.0.1:7788').replace(/\/+$/, '');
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

let skipped = 0;
const ALLOW_SKIP = process.env.ALLOW_SKIP === '1';
function skipOrFail(name, detail = '') {
  if (ALLOW_SKIP) {
    skipped += 1;
    console.log(`SKIP  ${name}${detail ? '  ' + detail : ''}`);
    return true;
  }
  fail += 1;
  failures.push(name);
  console.log(`FAIL  ${name}${detail ? '  ' + detail : ''}  (环境不满足；ALLOW_SKIP=1 可临时跳过)`);
  return false;
}

async function waitReady(page, expression) {
  await page.waitForFunction(expression, null, { timeout: T });
}

async function backLink(page, selector, label) {
  const info = await page.evaluate((sel) => {
    const a = document.querySelector(sel);
    if (!a) return null;
    const r = a.getBoundingClientRect();
    return {
      text: (a.textContent || '').trim(),
      href: a.getAttribute('href'),
      visible: r.width > 0 && r.height > 0,
    };
  }, selector);
  ok(!!info && info.visible, `${label} 有可见的返回工作台链接`, JSON.stringify(info));
  ok(!!info && info.href === '/', `${label} 返回链接指向 /`, info ? `href=${info.href}` : '链接不存在');
  ok(!!info && /工作台/.test(info.text), `${label} 返回链接文案含「工作台」`, info ? `text=${info.text}` : '链接不存在');
}

async function topbarHeight(page, selector, label) {
  const h = await page.evaluate((sel) => {
    const el = document.querySelector(sel);
    return el ? el.getBoundingClientRect().height : null;
  }, selector);
  ok(h != null && Math.abs(h - 48) < 1.5, `${label} 顶栏高度 48px`, h == null ? '找不到顶栏' : `height=${h}`);
}

function isInputTag(tag) {
  return tag === 'TEXTAREA' || tag === 'INPUT';
}

async function primaryOnRight(page, barSel, btnSel, label) {
  const info = await page.evaluate(({ barSel, btnSel }) => {
    const bar = document.querySelector(barSel);
    const btn = document.querySelector(btnSel);
    if (!bar || !btn) return null;
    const b = bar.getBoundingClientRect();
    const r = btn.getBoundingClientRect();
    return {
      inside: btn.closest(barSel) === bar,
      gap: b.right - r.right,
      visible: r.width > 0 && r.height > 0,
    };
  }, { barSel, btnSel });
  ok(!!info && info.visible && info.inside && info.gap >= 0 && info.gap <= 20,
    `${label} 主按钮在顶栏右侧`, JSON.stringify(info));
}

async function main() {
  try {
    await fetch(BASE + '/api/health', { signal: AbortSignal.timeout(4000) });
  } catch (err) {
    console.error(`服务不可用：${BASE}（${(err && err.message) || err}）`);
    console.error('先启动：cd /d/claude/docx-ai && node server/index.mjs');
    process.exit(2);
  }

  // 每个套件开头把服务端重置到基线，别吃前面套件留下的脏状态。
  await resetBaseline(BASE);

  const chromium = await loadChromium();
  const browser = await chromium.launch({ headless: process.env.HEADED !== '1' });
  const page = await browser.newPage({ viewport: VIEWPORT });
  const pageErrors = [];
  page.on('pageerror', (e) => pageErrors.push('pageerror: ' + e.message));
  page.on('console', (m) => { if (m.type() === 'error') pageErrors.push('console: ' + m.text()); });

  console.log('=== docx-ai 交互 UX E2E ===');
  console.log(`目标 ${BASE}`);

  // ---------------------------------------------------------------- docx
  await page.goto(BASE + '/docx', { waitUntil: 'domcontentloaded' });
  await waitReady(page, () => !!(window.__docxai && window.__docxai.editor));
  await page.waitForTimeout(200);

  await backLink(page, '.topbar a.back', 'docx');
  await topbarHeight(page, '.topbar', 'docx');
  await primaryOnRight(page, '.topbar', '#btn-save', 'docx');

  await page.evaluate(() => { const ed = window.__docxai.editor; if (ed && ed.focus) ed.focus(); });
  const beforeSaveTag = await page.evaluate(() => document.activeElement && document.activeElement.tagName);
  ok(isInputTag(beforeSaveTag), 'docx 保存前焦点在编辑器输入框', `activeElement=${beforeSaveTag}`);

  await page.click('#btn-save');
  await page.waitForFunction(() => /已保存/.test((document.getElementById('status') || {}).textContent || ''),
    null, { timeout: 6000 }).catch(() => {});
  await page.waitForTimeout(150);
  const docxAfter = await page.evaluate(() => {
    const el = document.activeElement;
    return { tag: el ? el.tagName : null, status: (document.getElementById('status') || {}).textContent || '' };
  });
  ok(isInputTag(docxAfter.tag), 'docx 点保存后 activeElement 是输入框',
    `activeElement=${docxAfter.tag} status=${JSON.stringify(docxAfter.status)}`);

  // ---------------------------------------------------------------- xlsx
  await page.goto(BASE + '/xlsx', { waitUntil: 'domcontentloaded' });
  await waitReady(page, () => {
    const l = document.getElementById('loading');
    return !!(window.__xlsx && window.__xlsx.view && window.__xlsx.view.sheet
      && l && l.hidden);
  });
  await page.waitForTimeout(200);

  await backLink(page, '.toolbar a.back', 'xlsx');
  await topbarHeight(page, '.toolbar', 'xlsx');
  await primaryOnRight(page, '.toolbar', '#saveBtn', 'xlsx');

  // 点状态栏后焦点不能掉到 BODY
  await page.click('.statusbar');
  await page.waitForTimeout(100);
  const statusFocus = await page.evaluate(() => document.activeElement && document.activeElement.tagName);
  ok(statusFocus === 'TEXTAREA', 'xlsx 点状态栏后焦点仍在隐藏输入框', `activeElement=${statusFocus}`);

  // 切换 sheet 后焦点不能掉
  const tabCount = await page.locator('#tabs .tab').count();
  if (tabCount > 1) {
    await page.locator('#tabs .tab').nth(1).click();
    await page.waitForTimeout(150);
    const tabFocus = await page.evaluate(() => document.activeElement && document.activeElement.tagName);
    ok(tabFocus === 'TEXTAREA', 'xlsx 切换 sheet 后焦点仍在隐藏输入框', `activeElement=${tabFocus}`);
    await page.locator('#tabs .tab').nth(0).click();
    await page.waitForTimeout(120);
  } else {
    skipOrFail('xlsx 只有一个 sheet，无法执行切换 sheet 焦点用例');
  }

  // 保存后焦点回到输入框
  await page.evaluate(() => window.__xlsx.view.focusInput());
  await page.click('#saveBtn');
  await page.waitForFunction(() => /已保存/.test((document.getElementById('status') || {}).textContent || ''),
    null, { timeout: 6000 }).catch(() => {});
  await page.waitForTimeout(150);
  const xlsxAfter = await page.evaluate(() => {
    const el = document.activeElement;
    return { tag: el ? el.tagName : null, status: (document.getElementById('status') || {}).textContent || '' };
  });
  ok(isInputTag(xlsxAfter.tag), 'xlsx 点保存后 activeElement 是输入框',
    `activeElement=${xlsxAfter.tag} status=${JSON.stringify(xlsxAfter.status)}`);

  // Ctrl+Z / Ctrl+Shift+Z
  await page.evaluate(() => window.__xlsx.view.focusInput());
  const readA1 = 'window.__xlsx.view._rawText(window.__xlsx.view._cell(0, 0))';
  const before = await page.evaluate(readA1);
  await page.keyboard.type('abc');
  await page.keyboard.press('Enter');
  await page.waitForTimeout(120);
  const typed = await page.evaluate(readA1);
  ok(typed === 'abc', 'xlsx 键盘输入写入当前单元格', `raw=${JSON.stringify(typed)}`);

  await page.keyboard.press('Control+z');
  await page.waitForTimeout(150);
  const undone = await page.evaluate(() => ({
    raw: window.__xlsx.view._rawText(window.__xlsx.view._cell(0, 0)),
    formula: (document.getElementById('formulaInput') || {}).value,
    undo: window.__xlsx.view.undoStack.length,
    redo: window.__xlsx.view.redoStack.length,
  }));
  ok(undone.raw === before, 'xlsx Ctrl+Z 撤回单元格修改',
    `期望 ${JSON.stringify(before)}，实际 ${JSON.stringify(undone.raw)} (redo=${undone.redo})`);
  ok(undone.formula === before, 'xlsx 撤销后公式栏同步为撤消后的值',
    `期望 ${JSON.stringify(before)}，实际 ${JSON.stringify(undone.formula)}`);

  await page.keyboard.press('Control+Shift+z');
  await page.waitForTimeout(150);
  const redone = await page.evaluate('window.__xlsx.view._rawText(window.__xlsx.view._cell(0, 0))');
  ok(redone === 'abc', 'xlsx Ctrl+Shift+Z 重做单元格修改',
    `期望 "abc"，实际 ${JSON.stringify(redone)}`);

  await page.keyboard.press('Control+z');
  await page.waitForTimeout(120);
  await page.keyboard.press('Control+y');
  await page.waitForTimeout(150);
  const redoneY = await page.evaluate('window.__xlsx.view._rawText(window.__xlsx.view._cell(0, 0))');
  ok(redoneY === 'abc', 'xlsx Ctrl+Y 重做单元格修改',
    `期望 "abc"，实际 ${JSON.stringify(redoneY)}`);

  // 焦点丢到 BODY 时键盘仍能落到单元格（打印字符转发）
  await page.evaluate(() => { window.__xlsx.view.focusInput(); document.activeElement.blur(); });
  await page.waitForTimeout(80);
  const bodyActive = await page.evaluate(() => document.activeElement === document.body);
  ok(bodyActive, 'xlsx 已把焦点丢到 BODY', `activeElement=${bodyActive}`);
  await page.keyboard.press('x');
  await page.waitForTimeout(100);
  const forward = await page.evaluate(() => ({
    tag: document.activeElement && document.activeElement.tagName,
    editing: window.__xlsx.view.isEditing(),
    value: window.__xlsx.view.isEditing() ? window.__xlsx.view.ta.value : '',
  }));
  ok(forward.editing && forward.value === 'x', 'xlsx BODY 焦点时打印字符转发到单元格',
    JSON.stringify(forward));
  await page.keyboard.press('Escape');

  // ---------------------------------------------------------------- pdf
  await page.goto(BASE + '/pdf', { waitUntil: 'domcontentloaded' });
  await page.waitForTimeout(300);
  await backLink(page, '.topbar a.back', 'pdf');
  await topbarHeight(page, '.topbar', 'pdf');
  await primaryOnRight(page, '.topbar', '#download', 'pdf');

  // ---------------------------------------------------------------- 接口失败态
  const failPage = await browser.newPage({ viewport: VIEWPORT });
  const failErrors = [];
  failPage.on('pageerror', (e) => failErrors.push('pageerror: ' + e.message));
  await failPage.route('**/api/xlsx', (route) => route.fulfill({
    status: 503,
    contentType: 'application/json',
    body: JSON.stringify({ error: 'mock upstream down' }),
  }));
  await failPage.goto(BASE + '/xlsx', { waitUntil: 'domcontentloaded' });

  const errorVisible = await failPage.waitForSelector('#loadError:not([hidden])', { timeout: T })
    .then(() => true).catch(() => false);
  ok(errorVisible, 'xlsx 接口失败时显示错误层', '未出现 #loadError');
  const errText = await failPage.textContent('#loadErrorText').catch(() => '');
  ok(/失败|HTTP 503|mock upstream/.test(errText), 'xlsx 错误层带失败原因', `text=${JSON.stringify(errText)}`);
  ok(await failPage.isVisible('#retryLoad'), 'xlsx 错误层有重试按钮', '找不到 #retryLoad');

  // 重试仍连不上时错误层要回来，不能假装加载成功
  await failPage.click('#retryLoad');
  await failPage.waitForTimeout(500);
  ok(await failPage.isVisible('#loadError'), 'xlsx 重试失败后错误层仍在', '重试后错误层消失');

  // 降级到演示数据时必须是只读横幅
  await failPage.click('#demoLoad');
  const bannerVisible = await failPage.waitForSelector('#demoBanner:not([hidden])', { timeout: T })
    .then(() => true).catch(() => false);
  ok(bannerVisible, 'xlsx 演示数据顶部出现红色横幅', '未出现 #demoBanner');
  const bannerText = await failPage.textContent('#demoBanner').catch(() => '');
  ok(/演示数据/.test(bannerText) && /只读/.test(bannerText), 'xlsx 横幅标明演示数据 · 只读',
    `text=${JSON.stringify(bannerText)}`);
  ok(await failPage.isDisabled('#saveBtn'), 'xlsx 演示数据禁用保存按钮', '保存按钮未禁用');
  await failPage.close();

  if (pageErrors.length) {
    console.log('\n页面错误（前 8 条）：');
    for (const e of pageErrors.slice(0, 8)) console.log('  ' + e);
  }
  if (failErrors.length) {
    console.log('\n失败态页面错误（前 8 条）：');
    for (const e of failErrors.slice(0, 8)) console.log('  ' + e);
  }

  await page.close();
  await browser.close();

  console.log('\n========================================');
  console.log(`PASS ${pass}   FAIL ${fail}${skipped ? `   SKIP ${skipped}` : ''}`);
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
