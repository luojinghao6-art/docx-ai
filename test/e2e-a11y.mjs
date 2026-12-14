#!/usr/bin/env node
// docx-ai/test/e2e-a11y.mjs — 错误态、读屏文本层、Ctrl+F、对比度回归。
// 运行：cd /d/claude && node docx-ai/test/e2e-a11y.mjs
// 依赖：上层目录的 node_modules/playwright；服务需已在 127.0.0.1:7788 运行。
// 不启动/停止 7788 上的服务；连不上直接 exit 2。

import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { resetBaseline } from './_baseline.mjs';

const HERE = dirname(fileURLToPath(import.meta.url));
const ROOT = resolve(HERE, '..');
const BASE = (process.env.DOCXAI_URL || 'http://127.0.0.1:7788').replace(/\/+$/, '');
const VIEWPORT = { width: 1400, height: 1000 };
const T = Number(process.env.E2E_TIMEOUT || 20000);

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

// 把服务端当前文档固定到样本，避免前面用例留下的状态影响关键字断言。
async function openSample(type) {
  const file = resolve(ROOT, 'corpus', type === 'xlsx' ? 'sample1.xlsx' : 'sample1.docx');
  const dataBase64 = readFileSync(file).toString('base64');
  const res = await fetch(`${BASE}/api/open`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({
      type,
      name: type === 'xlsx' ? 'sample1.xlsx' : 'sample1.docx',
      dataBase64,
    }),
  });
  const body = await res.json().catch(() => ({}));
  if (!res.ok || body.ok !== true) throw new Error(`open ${type} failed: HTTP ${res.status}`);
}

async function checkMuted(page, label) {
  const value = await page.evaluate(() =>
    getComputedStyle(document.documentElement).getPropertyValue('--muted').trim());
  ok(value.toLowerCase() === '#5c6773', `${label} --muted = #5c6773`, value);
}

async function checkSr(page, label, selector, keyword, waitExpr) {
  try {
    await page.waitForFunction(waitExpr, null, { timeout: T });
  } catch (err) {
    ok(false, `${label} 读屏层就绪`, err && err.message);
    return;
  }
  const info = await page.evaluate((sel) => {
    const el = document.querySelector(sel);
    if (!el) return null;
    const cs = getComputedStyle(el);
    return {
      display: cs.display,
      visibility: cs.visibility,
      width: el.getBoundingClientRect().width,
      text: el.textContent || '',
    };
  }, selector);
  ok(!!info, `${label} 存在 .sr-only`, selector);
  if (!info) return;
  ok(info.display !== 'none' && info.visibility !== 'hidden',
    `${label} .sr-only 不是 display:none / visibility:hidden`,
    `display=${info.display} visibility=${info.visibility}`);
  ok(info.width <= 2, `${label} .sr-only 视觉隐藏（1px 量级）`, `width=${info.width}`);
  ok(info.text.includes(keyword), `${label} .sr-only 含「${keyword}」`,
    `text=${info.text.slice(0, 120)}`);

  // window.find 走的就是浏览器页内查找那套文本可命中判断。
  const found = await page.evaluate((kw) => {
    try { return window.find(kw, false, false, true); } catch { return false; }
  }, keyword);
  ok(found, `${label} 浏览器查找命中「${keyword}」`);

  // 真实 Ctrl+F 流程跑一遍，确保页面不吞快捷键、不崩。
  let ctrlfOk = true;
  try {
    await page.keyboard.press('Control+f');
    await page.keyboard.type(keyword);
    await page.keyboard.press('Escape');
  } catch (err) {
    ctrlfOk = false;
  }
  ok(ctrlfOk, `${label} Ctrl+F 流程可执行`);
}

async function checkErrorLayer(page, label, { pattern, url, layer, retry, readyExpr }) {
  await page.route(pattern, (route) => route.abort());
  await page.goto(url, { waitUntil: 'domcontentloaded' });
  try {
    await page.waitForSelector(`${layer}:not([hidden])`, { timeout: T });
  } catch (err) {
    ok(false, `${label} 加载失败时出现错误层`, err && err.message);
    await page.unroute(pattern).catch(() => {});
    return;
  }

  const info = await page.evaluate((sel) => {
    const el = document.querySelector(sel);
    const title = el && el.querySelector('.error-title');
    const retryBtn = el && el.querySelector('button');
    return {
      text: el ? el.textContent.replace(/\s+/g, ' ').trim() : '',
      title: title ? title.textContent.trim() : '',
      hasRetryButton: !!retryBtn,
    };
  }, layer);
  ok(info.text.length > 10, `${label} 错误层有标题和原因`, info.text.slice(0, 80));
  ok(/失败/.test(info.title), `${label} 错误层是人话标题`, `title=${info.title}`);
  ok(!/at boot|\.mjs:/i.test(info.text), `${label} 错误层不显示 JS 堆栈`, info.text.slice(0, 120));
  ok(info.hasRetryButton, `${label} 错误层带重试按钮`);

  // 排掉故障后点「重试」，页面要自己恢复。
  await page.unroute(pattern);
  await page.click(retry);
  try {
    await page.waitForFunction(readyExpr, null, { timeout: T });
    const hidden = await page.$eval(layer, (el) => el.hidden);
    ok(hidden, `${label} 重试后错误层消失`);
  } catch (err) {
    ok(false, `${label} 重试后恢复正文`, err && err.message);
  }
}

async function main() {
  try {
    const res = await fetch(`${BASE}/api/health`);
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
  } catch (err) {
    console.error(`服务不可用：${BASE}（${err && err.message}）`);
    console.error('先启动：node server/index.mjs');
    process.exit(2);
  }

  // 每个套件开头把服务端重置到基线，别吃前面套件留下的脏状态。
  await resetBaseline(BASE);

  const chromium = await loadChromium();
  const browser = await chromium.launch({ headless: true });

  try {
    // ---------------- docx ----------------
    await openSample('docx');
    {
      const page = await browser.newPage({ viewport: VIEWPORT });
      await page.goto(`${BASE}/docx`, { waitUntil: 'domcontentloaded' });
      await checkMuted(page, 'docx');
      await checkSr(page, 'docx', '#docSr', '第一章',
        () => window.__docxai && window.__docxai.doc
          && document.querySelector('#docSr')
          && document.querySelector('#docSr').textContent.includes('第一章'));
      const canvasHidden = await page.evaluate(() =>
        document.querySelector('#doc')?.getAttribute('aria-hidden'));
      ok(canvasHidden === 'true', 'docx 画布 aria-hidden', `aria-hidden=${canvasHidden}`);

      // 保存失败：状态栏里必须是可点的「保存失败，点此重试」。
      await page.route('**/api/save', (route) => route.abort());
      await page.click('#btn-save');
      await page.waitForSelector('#status .status-retry', { timeout: T });
      const retryText = await page.$eval('#status .status-retry', (el) => el.textContent.trim());
      ok(retryText === '保存失败，点此重试', 'docx 保存失败状态栏可重试', retryText);
      await page.unroute('**/api/save');
      await page.click('#status .status-retry');
      await page.waitForFunction(
        () => /已保存|已存服务器/.test(document.getElementById('status').textContent),
        null,
        { timeout: T },
      );
      ok(true, 'docx 点状态栏重试后保存成功');
      await page.close();
    }

    // ---------------- xlsx ----------------
    await openSample('xlsx');
    {
      const page = await browser.newPage({ viewport: VIEWPORT });
      await page.goto(`${BASE}/xlsx`, { waitUntil: 'domcontentloaded' });
      await checkMuted(page, 'xlsx');
      await checkSr(page, 'xlsx', '#xlsxSr', '华东',
        () => window.__xlsx && window.__xlsx.state.wb
          && document.querySelector('#xlsxSr')
          && document.querySelector('#xlsxSr').textContent.includes('华东'));
      const tableInfo = await page.evaluate(() => {
        const table = document.querySelector('#xlsxSr table');
        return table ? { rows: table.querySelectorAll('tbody tr').length } : null;
      });
      ok(!!tableInfo && tableInfo.rows > 0 && tableInfo.rows <= 200,
        'xlsx 读屏层是限 200 行的 <table>', JSON.stringify(tableInfo));
      const canvasHidden = await page.evaluate(() =>
        document.querySelector('#grid')?.getAttribute('aria-hidden'));
      ok(canvasHidden === 'true', 'xlsx 画布 aria-hidden', `aria-hidden=${canvasHidden}`);
      await page.close();
    }

    // ---------------- pdf ----------------
    {
      const page = await browser.newPage({ viewport: VIEWPORT });
      await page.goto(`${BASE}/pdf`, { waitUntil: 'domcontentloaded' });
      await checkMuted(page, 'pdf');
      await checkSr(page, 'pdf', '.page .sr-only', '季度经营分析报告',
        () => Array.from(document.querySelectorAll('.page .sr-only'))
          .some((el) => el.textContent.includes('季度经营分析报告')));
      const canvasHidden = await page.evaluate(() =>
        document.querySelector('.page canvas')?.getAttribute('aria-hidden'));
      ok(canvasHidden === 'true', 'pdf 页画布 aria-hidden', `aria-hidden=${canvasHidden}`);
      await page.close();
    }

    // ---------------- 统一错误态 + 重试 ----------------
    {
      const page = await browser.newPage({ viewport: VIEWPORT });
      await checkErrorLayer(page, 'docx', {
        pattern: '**/api/doc',
        url: `${BASE}/docx`,
        layer: '#docError',
        retry: '#docErrorRetry',
        readyExpr: () => window.__docxai && window.__docxai.doc
          && document.querySelector('#docSr')
          && document.querySelector('#docSr').textContent.includes('第一章'),
      });
      await page.close();
    }
    {
      const page = await browser.newPage({ viewport: VIEWPORT });
      await checkErrorLayer(page, 'xlsx', {
        pattern: '**/api/xlsx',
        url: `${BASE}/xlsx`,
        layer: '#loadError',
        retry: '#retryLoad',
        readyExpr: () => window.__xlsx && window.__xlsx.state.wb
          && document.querySelector('#xlsxSr')
          && document.querySelector('#xlsxSr').textContent.includes('华东'),
      });
      await page.close();
    }
    {
      const page = await browser.newPage({ viewport: VIEWPORT });
      await checkErrorLayer(page, 'pdf', {
        pattern: '**/api/pdf/file',
        url: `${BASE}/pdf`,
        layer: '#pdfError',
        retry: '#pdfRetry',
        readyExpr: () => Array.from(document.querySelectorAll('.page .sr-only'))
          .some((el) => el.textContent.includes('季度经营分析报告')),
      });
      await page.close();
    }
  } finally {
    await browser.close();
  }

  console.log('');
  console.log(`PASS ${pass}  FAIL ${fail}`);
  if (failures.length) console.log('failed:', failures.join(' | '));
  process.exitCode = fail ? 1 : 0;
}

main().catch((err) => {
  console.error('e2e-a11y 崩溃：', err);
  process.exitCode = 1;
});
