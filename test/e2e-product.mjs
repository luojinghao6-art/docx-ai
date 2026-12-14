#!/usr/bin/env node
// test/e2e-product.mjs — R9 产品终评四项修复的端到端验收。
//
// 覆盖：
//   1. Ctrl+S 的诚实提示：状态栏「已存服务器 · 点下载取回原文件」、下载高亮、
//      pendingDownload 语义、下载后清除；File System Access 句柄写回。
//   2. 上传自己的 PDF：POST /api/pdf/open 后 /api/pdf/file 返回同一份字节，
//      /pdf 页面拿到的也是这份。
//   3. 扫描件（没有文本层）：/pdf 顶部出现提示横幅。
//   4. MCP 改 docx 后 3 秒内页面自动同步。
//   5. xlsx_write 越界返回 RANGE_OUT_OF_BOUNDS。
//
// 运行：node test/e2e-product.mjs（DOCXAI_URL 指向已启动实例）
// 依赖 上层目录的 node_modules/playwright（与其它 e2e 一致）。

import path from 'node:path';
import fs from 'node:fs/promises';
import crypto from 'node:crypto';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { resetBaseline } from './_baseline.mjs';

const BASE = (process.env.DOCXAI_URL || 'http://127.0.0.1:7788').replace(/\/+$/, '');
const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, '..');
const CORPUS = path.join(ROOT, 'corpus');
const VIEWPORT = { width: 1400, height: 1000 };
const T = Number(process.env.E2E_TIMEOUT || 15000);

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

async function postJson(pathname, body) {
  const res = await fetch(BASE + pathname, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify(body),
    signal: AbortSignal.timeout(30000),
  });
  const text = await res.text();
  let payload = null;
  try { payload = text ? JSON.parse(text) : null; } catch { payload = null; }
  return { res, payload, text };
}

async function getJson(pathname) {
  const res = await fetch(BASE + pathname, { cache: 'no-store' });
  const text = await res.text();
  let payload = null;
  try { payload = JSON.parse(text); } catch { payload = null; }
  return { res, payload, text };
}

async function waitReady(page, fn, label, timeout = T) {
  try {
    await page.waitForFunction(fn, null, { timeout });
    return true;
  } catch (err) {
    ok(false, label, err && err.message ? err.message : String(err));
    return false;
  }
}

// 生成一份只有空白页、没有文本层的 PDF（扫描件模拟）。
function makeBlankPdf() {
  const objs = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << >> /Contents 4 0 R >>',
    '<< /Length 0 >>\nstream\n\nendstream',
  ];
  let out = '%PDF-1.4\n';
  const offsets = [0];
  for (let i = 0; i < objs.length; i += 1) {
    offsets.push(Buffer.byteLength(out, 'latin1'));
    out += `${i + 1} 0 obj\n${objs[i]}\nendobj\n`;
  }
  const xrefAt = Buffer.byteLength(out, 'latin1');
  out += `xref\n0 ${objs.length + 1}\n0000000000 65535 f \n`;
  for (let i = 1; i <= objs.length; i += 1) {
    out += `${String(offsets[i]).padStart(10, '0')} 00000 n \n`;
  }
  out += `trailer\n<< /Size ${objs.length + 1} /Root 1 0 R >>\nstartxref\n${xrefAt}\n%%EOF\n`;
  return Buffer.from(out, 'latin1');
}

function sha256(buf) {
  return crypto.createHash('sha256').update(buf).digest('hex');
}

async function main() {
  try {
    const res = await fetch(`${BASE}/api/health`, { signal: AbortSignal.timeout(4000) });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
  } catch (err) {
    console.error(`服务不可用：${BASE}（${err && err.message}）`);
    console.error('先启动：node server/index.mjs');
    process.exit(2);
  }

  await resetBaseline(BASE);

  const chromium = await loadChromium();
  const browser = await chromium.launch({ headless: process.env.HEADED !== '1' });
  const context = await browser.newContext({ viewport: VIEWPORT, acceptDownloads: true });
  const page = await context.newPage();
  const pageErrors = [];
  page.on('pageerror', (e) => pageErrors.push('pageerror: ' + e.message));
  page.on('console', (m) => { if (m.type() === 'error') pageErrors.push('console: ' + m.text()); });

  console.log('=== docx-ai 产品终评 E2E ===');
  console.log(`目标 ${BASE}`);

  try {
    // ------------------------------------------------------------------
    // 1. 保存诚实 + 下载高亮 + pendingDownload + File System Access
    // ------------------------------------------------------------------
    await page.goto(`${BASE}/docx`, { waitUntil: 'domcontentloaded' });
    if (await waitReady(page, () => !!(window.__docxai && window.__docxai.editor),
      'docx 页面编辑器就绪')) {
      const saved = await page.evaluate(async () => {
        await window.__docxai.save();
        return {
          status: (document.getElementById('status') || {}).textContent || '',
          pending: window.__docxai.pendingDownload,
          dirty: window.__docxai.dirty,
          attention: !!document.querySelector('#btn-download[data-attention="1"], #btn-download.attention'),
        };
      });
      ok(/已存服务器/.test(saved.status) && /点下载取回原文件/.test(saved.status),
        '1 保存后状态栏提示「已存服务器 · 点下载取回原文件」', JSON.stringify(saved));
      ok(saved.pending === true, '1 保存成功但仍标记 pendingDownload=true', JSON.stringify(saved));
      ok(saved.dirty === false, '1 保存后 dirty=false（未保存与未取回分开）', JSON.stringify(saved));
      ok(saved.attention, '1 保存后下载按钮高亮', JSON.stringify(saved));

      // 下载后 pending 清掉、高亮消失。
      try {
        const [download] = await Promise.all([
          page.waitForEvent('download', { timeout: T }),
          page.click('#btn-download'),
        ]);
        ok(!!download, '1 点下载触发下载事件');
        await download.delete().catch(() => {});
      } catch (err) {
        ok(false, '1 点下载触发下载事件', err && err.message);
      }
      const afterDownload = await page.evaluate(() => ({
        status: (document.getElementById('status') || {}).textContent || '',
        pending: window.__docxai.pendingDownload,
        attention: !!document.querySelector('#btn-download[data-attention="1"], #btn-download.attention'),
      }));
      ok(afterDownload.pending === false && !afterDownload.attention,
        '1 下载后 pendingDownload=false 且高亮清除', JSON.stringify(afterDownload));

      // File System Access：注入一个假 picker，验证「另存后保存直接写回」。
      const fsAccess = await page.evaluate(async () => {
        const writes = [];
        window.showSaveFilePicker = async () => ({
          name: 'chosen-by-user.docx',
          createWritable: async () => ({
            write: async (blob) => { writes.push(blob.size); },
            close: async () => {},
          }),
        });
        await window.__docxai.saveAs();
        await window.__docxai.save(); // 下一次保存仍应写回同一句柄
        return {
          writes,
          status: (document.getElementById('status') || {}).textContent || '',
          pending: window.__docxai.pendingDownload,
          handleName: window.__docxai.fileHandle && window.__docxai.fileHandle.name,
        };
      });
      ok(fsAccess.writes.length === 2 && fsAccess.writes.every((n) => n > 0),
        '1 另存拿到句柄后，后续保存直接写回原文件（无重复下载）', JSON.stringify(fsAccess));
      ok(fsAccess.pending === false && fsAccess.handleName === 'chosen-by-user.docx',
        '1 写回成功后 pendingDownload=false，句柄保留', JSON.stringify(fsAccess));

      // 清掉句柄，避免影响后续保存语义。
      await page.evaluate(() => { window.__docxai.fileHandle = null; }).catch(() => {});
    }

    // ------------------------------------------------------------------
    // 2. 打开自己的 PDF：上传后 /api/pdf/file 与页面拿到同一份
    // ------------------------------------------------------------------
    const ownName = 'my-own-upload.pdf';
    const ownBytes = await fs.readFile(path.join(CORPUS, 'sample1.pdf'));
    const openRes = await postJson('/api/pdf/open', {
      name: ownName,
      dataBase64: ownBytes.toString('base64'),
    });
    ok(openRes.res.ok && openRes.payload && openRes.payload.ok === true,
      '2 POST /api/pdf/open 接受上传的 PDF', openRes.text.slice(0, 300));
    ok(openRes.payload && openRes.payload.pageCount === 2,
      '2 上传后解析出 2 页', JSON.stringify(openRes.payload));

    const fileRes = await fetch(`${BASE}/api/pdf/file`, { cache: 'no-store' });
    const servedBytes = Buffer.from(await fileRes.arrayBuffer());
    ok(fileRes.ok && sha256(servedBytes) === sha256(ownBytes),
      '2 /api/pdf/file 返回当前 pdfState（字节与上传一致）',
      `served=${sha256(servedBytes)} upload=${sha256(ownBytes)}`);

    const info = await getJson('/api/pdf/info');
    ok(info.payload && info.payload.name === ownName && info.payload.pageCount === 2
      && info.payload.scanned === false,
    '2 pdf_info 反映上传的这份 PDF（名称/页数/非扫描件）', info.text.slice(0, 300));

    await page.goto(`${BASE}/pdf`, { waitUntil: 'domcontentloaded' });
    if (await waitReady(page, () => {
      const banner = document.getElementById('scan-banner');
      return !!(window.__pdf && window.__pdf.pages.length > 0 && banner);
    }, 'pdf 页面加载上传的 PDF')) {
      const pdfView = await page.evaluate(() => ({
        status: (document.getElementById('status') || {}).textContent || '',
        pages: window.__pdf.pages.length,
        scanHidden: document.getElementById('scan-banner').hidden,
      }));
      ok(pdfView.pages === 2, '2 页面渲染上传 PDF 的 2 页', JSON.stringify(pdfView));
      ok(pdfView.scanHidden === true, '2 有文本层的 PDF 不显示扫描件横幅', JSON.stringify(pdfView));
      ok(/my-own-upload\.pdf/.test(pdfView.status),
        '2 页面状态栏显示上传文件名（不是写死 sample1）', JSON.stringify(pdfView));
    }

    // ------------------------------------------------------------------
    // 3. 扫描件横幅
    // ------------------------------------------------------------------
    const blank = makeBlankPdf();
    const blankRes = await postJson('/api/pdf/open', {
      name: 'scanned-no-text.pdf',
      dataBase64: blank.toString('base64'),
    });
    ok(blankRes.res.ok && blankRes.payload && blankRes.payload.pageCount === 1
      && blankRes.payload.scanned === true,
    '3 上传无文本层 PDF 后标记 scanned=true', blankRes.text.slice(0, 300));

    await page.goto(`${BASE}/pdf`, { waitUntil: 'domcontentloaded' });
    const bannerShown = await waitReady(page, () => {
      const banner = document.getElementById('scan-banner');
      return !!(banner && !banner.hidden && /没有文本层/.test(banner.textContent || ''));
    }, '扫描件横幅出现', 12000);
    const bannerText = await page.evaluate(() => {
      const banner = document.getElementById('scan-banner');
      return banner ? { hidden: banner.hidden, text: banner.textContent.trim() } : null;
    });
    ok(bannerShown, '3 页顶横幅出现：没有文本层，无法搜索/选中，仅可查看',
      JSON.stringify(bannerText));
    ok(!!bannerText && bannerText.text === '这份 PDF 没有文本层，无法搜索/选中，仅可查看',
      '3 横幅文案与要求一致', JSON.stringify(bannerText));

    // ------------------------------------------------------------------
    // 4. MCP 改 docx，页面 3 秒内自动同步
    // ------------------------------------------------------------------
    await page.goto(`${BASE}/docx`, { waitUntil: 'domcontentloaded' });
    if (await waitReady(page, () => !!(window.__docxai && window.__docxai.editor),
      'docx 页面为 AI 同步测试就绪')) {
      const anchor = await page.evaluate(() => {
        const walk = (list) => {
          for (const b of list || []) {
            if (b && b.type === 'para') return b.id;
            if (b && b.type === 'table') {
              for (const row of b.rows || []) {
                for (const cell of row || []) {
                  const found = walk(cell && cell.blocks);
                  if (found) return found;
                }
              }
            }
          }
          return null;
        };
        for (const s of (window.__docxai.doc && window.__docxai.doc.sections) || []) {
          const found = walk(s.blocks);
          if (found) return found;
        }
        return null;
      });
      const marker = `AI-REFRESH-${Date.now()}`;
      const mcpRes = await postJson('/api/mcp', {
        name: 'doc_insert_paragraph',
        args: { afterBlockId: anchor, text: marker },
      });
      ok(mcpRes.res.ok && mcpRes.payload && mcpRes.payload.ok === true,
        '4 MCP doc_insert_paragraph 写入成功', mcpRes.text.slice(0, 300));
      const t0 = Date.now();
      let synced = false;
      try {
        await page.waitForFunction((m) => {
          const d = window.__docxai && window.__docxai.doc;
          return !!d && JSON.stringify(d).includes(m);
        }, marker, { timeout: 3000 });
        synced = true;
      } catch { /* 下面报 */ }
      ok(synced, '4 MCP 改 doc 后 3 秒内页面内容自动更新',
        `耗时 ${Date.now() - t0}ms，状态=${await page.evaluate(() => (document.getElementById('status') || {}).textContent || '')}`);
      const syncStatus = await page.evaluate(() => (document.getElementById('status') || {}).textContent || '');
      ok(/已同步 AI 的修改/.test(syncStatus), '4 同步后提示「已同步 AI 的修改」', syncStatus);
    }

    // ------------------------------------------------------------------
    // 5. xlsx_write 越界 -> RANGE_OUT_OF_BOUNDS
    // ------------------------------------------------------------------
    const xlsx = await getJson('/api/xlsx');
    const sheetMap = xlsx.payload && xlsx.payload.sheets ? xlsx.payload.sheets : null;
    const sheet = sheetMap
      ? (Object.values(sheetMap)[0] && (Object.values(sheetMap)[0].id || Object.keys(sheetMap)[0]))
      : null;
    if (!sheet) {
      ok(false, '5 拿到 xlsx 工作表用于越界测试', xlsx.text.slice(0, 200));
    } else {
      const rowBad = await postJson('/api/mcp', {
        name: 'xlsx_write',
        args: { sheet, cell: 'A1048577', value: 'x' },
      });
      ok(!rowBad.res.ok && rowBad.payload && rowBad.payload.code === 'RANGE_OUT_OF_BOUNDS',
        '5 xlsx_write 行越界返回 code=RANGE_OUT_OF_BOUNDS',
        `HTTP ${rowBad.res.status} ${rowBad.text.slice(0, 300)}`);
      const colBad = await postJson('/api/mcp', {
        name: 'xlsx_write',
        args: { sheet, cell: 'XFE1', value: 'x' },
      });
      ok(!colBad.res.ok && colBad.payload && colBad.payload.code === 'RANGE_OUT_OF_BOUNDS',
        '5 xlsx_write 列越界返回 code=RANGE_OUT_OF_BOUNDS',
        `HTTP ${colBad.res.status} ${colBad.text.slice(0, 300)}`);

      // 边界内仍可写，护栏不能误伤正常格子。
      const good = await postJson('/api/mcp', {
        name: 'xlsx_write',
        args: { sheet, cell: 'A1', value: 'guard-ok' },
      });
      ok(good.res.ok && good.payload && good.payload.ok === true,
        '5 边界内 xlsx_write 正常成功', good.text.slice(0, 300));
    }

    ok(pageErrors.length === 0, '页面没有 JS 报错', pageErrors.join(' | ').slice(0, 600));
  } finally {
    // 恢复基线，别给后面的测试留扫描件/改过的表格。
    try { await resetBaseline(BASE); } catch { /* ignore */ }
    await page.close().catch(() => {});
    await context.close().catch(() => {});
    await browser.close().catch(() => {});
  }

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
