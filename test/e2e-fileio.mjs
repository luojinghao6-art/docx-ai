#!/usr/bin/env node
// docx-ai/test/e2e-fileio.mjs — 文件 IO 端到端：上传 docx/xlsx、下载、新建空白。
// 运行：node test/e2e-fileio.mjs
// 依赖：上层目录的 node_modules/playwright；服务需在 127.0.0.1:7788 运行。
// 本脚本不会启动/停止 7788 上的服务；连不上直接 exit 2。

import path from 'node:path';
import fs from 'node:fs/promises';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { resetBaseline } from './_baseline.mjs';

const BASE = (process.env.DOCXAI_URL || 'http://127.0.0.1:7788').replace(/\/+$/, '');
const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, '..');
const CORPUS = path.join(ROOT, 'corpus');
const VIEWPORT = { width: 1400, height: 1000 };
const T = Number(process.env.E2E_TIMEOUT || 12000);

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

async function waitReady(page, fn, label) {
  try {
    await page.waitForFunction(fn, null, { timeout: T });
    return true;
  } catch (err) {
    ok(false, label, err && err.message ? err.message : String(err));
    return false;
  }
}

async function apiNew(type) {
  const res = await fetch(`${BASE}/api/new`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ type }),
  });
  if (!res.ok) throw new Error(`POST /api/new ${type} -> HTTP ${res.status}`);
}

async function apiOpen(type, file) {
  const bytes = await fs.readFile(path.join(CORPUS, file));
  const res = await fetch(`${BASE}/api/open`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ type, name: file, dataBase64: bytes.toString('base64') }),
  });
  if (!res.ok) throw new Error(`POST /api/open ${file} -> HTTP ${res.status}`);
}

function countDocxBlocks() {
  const walk = (list) => {
    let n = 0;
    for (const b of list || []) {
      if (!b) continue;
      n += 1;
      if (b.type === 'table') {
        for (const row of b.rows || []) {
          for (const cell of row || []) n += walk(cell && cell.blocks);
        }
      }
    }
    return n;
  };
  const doc = window.__docxai && window.__docxai.doc;
  let n = 0;
  for (const section of (doc && doc.sections) || []) n += walk(section.blocks);
  return n;
}

function countXlsxCells() {
  const st = window.__xlsx && window.__xlsx.state;
  if (!st || !st.sheets) return 0;
  let n = 0;
  for (const sheet of Object.values(st.sheets)) {
    n += Object.keys((sheet && sheet.cells) || {}).length;
  }
  return n;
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
  const browser = await chromium.launch({ headless: process.env.HEADED !== '1' });
  const context = await browser.newContext({ viewport: VIEWPORT, acceptDownloads: true });
  const page = await context.newPage();
  const pageErrors = [];
  page.on('pageerror', (e) => pageErrors.push('pageerror: ' + e.message));
  page.on('console', (m) => { if (m.type() === 'error') pageErrors.push('console: ' + m.text()); });

  console.log('=== docx-ai 文件 IO E2E ===');
  console.log(`目标 ${BASE}`);

  try {
    // ------------------------------------------------------------ docx 上传
    await apiNew('docx');
    await page.goto(`${BASE}/docx`, { waitUntil: 'domcontentloaded' });
    if (await waitReady(page, () => !!(window.__docxai && window.__docxai.editor),
      'docx 空白页编辑器就绪')) {
      ok(await page.evaluate(countDocxBlocks) === 0, '新建后 docx 页面是空文档');

      await page.setInputFiles('#open-input', path.join(CORPUS, 'sample1.docx'));
      const opened = await waitReady(page,
        () => /已打开/.test((document.getElementById('status') || {}).textContent || ''),
        'docx 上传后状态变为已打开');
      const docxStats = await page.evaluate(countDocxBlocks);
      ok(opened && docxStats > 0, 'docx 上传 sample1.docx 后页面加载成功',
        `blocks=${docxStats}`);
      ok(/sample1\.docx/.test(await page.title()), 'docx 打开后标题更新为文件名',
        await page.title());

      // ---------------------------------------------------------- docx 下载
      try {
        const [download] = await Promise.all([
          page.waitForEvent('download', { timeout: T }),
          page.click('#btn-download'),
        ]);
        const name = download.suggestedFilename();
        ok(name === 'sample1.docx', 'docx 下载触发 download 事件且文件名正确', `got=${name}`);
        await download.delete().catch(() => {});
      } catch (err) {
        ok(false, 'docx 下载触发 download 事件且文件名正确', err && err.message);
      }
    }

    // ------------------------------------------------------------ xlsx 上传
    await apiNew('xlsx');
    await page.goto(`${BASE}/xlsx`, { waitUntil: 'domcontentloaded' });
    if (await waitReady(page, () => {
      const l = document.getElementById('loading');
      return !!(window.__xlsx && window.__xlsx.view && window.__xlsx.view.sheet
        && l && l.hidden);
    }, 'xlsx 空白页加载完成')) {
      await page.setInputFiles('#openInput', path.join(CORPUS, 'sample1.xlsx'));
      const opened = await waitReady(page,
        () => /已打开/.test((document.getElementById('status') || {}).textContent || ''),
        'xlsx 上传后状态变为已打开');
      const cells = await page.evaluate(countXlsxCells);
      ok(opened && cells > 0, 'xlsx 上传 sample1.xlsx 后页面加载成功', `cells=${cells}`);
      ok(/sample1\.xlsx/.test(await page.title()), 'xlsx 打开后标题更新为文件名',
        await page.title());

      // ---------------------------------------------------------- xlsx 下载
      try {
        const [download] = await Promise.all([
          page.waitForEvent('download', { timeout: T }),
          page.click('#downloadBtn'),
        ]);
        const name = download.suggestedFilename();
        ok(name === 'sample1.xlsx', 'xlsx 下载触发 download 事件且文件名正确', `got=${name}`);
        await download.delete().catch(() => {});
      } catch (err) {
        ok(false, 'xlsx 下载触发 download 事件且文件名正确', err && err.message);
      }
    }

    // ------------------------------------------------------------ 首页新建空白
    await page.goto(`${BASE}/`, { waitUntil: 'domcontentloaded' });
    await Promise.all([
      page.waitForURL('**/docx', { timeout: T }),
      page.click('.new-blank[data-type="docx"]'),
    ]);
    if (await waitReady(page, () => !!(window.__docxai && window.__docxai.editor),
      '首页新建 docx 后编辑器就绪')) {
      ok(await page.evaluate(countDocxBlocks) === 0, '首页新建空白后 docx 页面是空文档');
      ok(/未命名\.docx/.test(await page.title()), '新建空白 docx 标题为未命名',
        await page.title());
    }

    await page.goto(`${BASE}/`, { waitUntil: 'domcontentloaded' });
    await Promise.all([
      page.waitForURL('**/xlsx', { timeout: T }),
      page.click('.new-blank[data-type="xlsx"]'),
    ]);
    if (await waitReady(page, () => {
      const l = document.getElementById('loading');
      return !!(window.__xlsx && window.__xlsx.view && window.__xlsx.view.sheet
        && l && l.hidden);
    }, '首页新建 xlsx 后加载完成')) {
      ok(await page.evaluate(countXlsxCells) === 0, '首页新建空白后 xlsx 页面是空表格');
      ok(/未命名\.xlsx/.test(await page.title()), '新建空白 xlsx 标题为未命名',
        await page.title());
    }

    ok(pageErrors.length === 0, '页面没有 JS 报错', pageErrors.join(' | ').slice(0, 500));
  } finally {
    // 把服务端内存恢复成样例文件，别给后面的测试留一份空表。
    try { await apiOpen('docx', 'sample1.docx'); } catch { /* ignore */ }
    try { await apiOpen('xlsx', 'sample1.xlsx'); } catch { /* ignore */ }
    await browser.close();
  }

  console.log(`\n${pass} PASS, ${fail} FAIL`);
  if (fail) console.log('FAILED: ' + failures.join(' / '));
  process.exitCode = fail ? 1 : 0;
}

main().catch((err) => {
  console.error(err && err.stack ? err.stack : err);
  process.exit(1);
});
