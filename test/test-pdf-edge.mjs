#!/usr/bin/env node
// docx-ai/test/test-pdf-edge.mjs — PDF 边界回归（临时构造 PDF + 首屏重渲计数）
//
// 覆盖：
//   1. 首屏只 renderAll 一次（Playwright 数 #pages.replaceChildren 次数）
//   2. 双栏文本按「左栏自上而下 → 右栏自上而下」输出，不把同 y 的左右栏拼一行
//   3. 上下标（基线偏移 3~4pt、字号更小）并回正文行，不被 2pt 绝对阈值拆行
//   4. /Rotate 90 页的行坐标落在 viewport 的 width/height 内，顺序按旋转后视觉顺序
//
// 运行：cd /d/claude/docx-ai && node test/test-pdf-edge.mjs
// 自测服务起在随机空闲端口（不用 7788），跑完自动关闭。

import assert from 'node:assert/strict';
import { spawn, execFileSync } from 'node:child_process';
import net from 'node:net';
import { dirname, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { readPdf } from '../server/pdf-read.mjs';

const HERE = dirname(fileURLToPath(import.meta.url));
const ROOT = resolve(HERE, '..');
const SERVER = resolve(ROOT, 'server/index.mjs');

// ---------------------------------------------------------------------------
// 最小 PDF 构造器：单页、Helvetica、ASCII 文本，不依赖任何外部库。
// ---------------------------------------------------------------------------
function makePdf({ width = 200, height = 100, rotate = 0, items = [] }) {
  const content = `${items
    .map((it) => `BT\n/F1 ${it.size} Tf\n1 0 0 1 ${it.x} ${it.y} Tm\n(${it.text}) Tj\nET`)
    .join('\n')}\n`;

  const chunks = ['%PDF-1.4\n'];
  const offsets = [0];
  const byteLen = () => Buffer.byteLength(chunks.join(''), 'latin1');
  const addObj = (n, body) => {
    offsets[n] = byteLen();
    chunks.push(`${n} 0 obj\n${body}\nendobj\n`);
  };

  addObj(1, '<< /Type /Catalog /Pages 2 0 R >>');
  addObj(2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>');
  const rotation = rotate ? ` /Rotate ${rotate}` : '';
  addObj(3, `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${width} ${height}]${rotation}`
    + ' /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>');
  addObj(4, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>');
  addObj(5, `<< /Length ${Buffer.byteLength(content, 'latin1')} >>\nstream\n${content}endstream`);

  const xref = byteLen();
  chunks.push('xref\n0 6\n0000000000 65535 f \n');
  for (let i = 1; i <= 5; i += 1) {
    chunks.push(`${String(offsets[i]).padStart(10, '0')} 00000 n \n`);
  }
  chunks.push(`trailer\n<< /Size 6 /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`);
  return Buffer.from(chunks.join(''), 'latin1');
}

async function linesOf(pdf) {
  const result = await readPdf(pdf);
  assert.equal(result.pages.length, 1, '构造的 PDF 应只有 1 页');
  return result.pages[0];
}

// ---------------------------------------------------------------------------
// 2. 双栏：左栏两行、右栏两行，y 完全对齐。
// ---------------------------------------------------------------------------
async function testTwoColumns() {
  const pdf = makePdf({
    width: 240,
    height: 200,
    items: [
      { x: 20, y: 160, size: 12, text: 'L1' },
      { x: 20, y: 140, size: 12, text: 'L2' },
      { x: 150, y: 160, size: 12, text: 'R1' },
      { x: 150, y: 140, size: 12, text: 'R2' },
    ],
  });
  const page = await linesOf(pdf);
  const texts = page.lines.map((l) => l.text);
  console.log('  双栏行序:', JSON.stringify(texts));
  assert.deepEqual(texts, ['L1', 'L2', 'R1', 'R2'], '双栏应先左栏后右栏');
  assert.ok(
    !texts.some((t) => /L\d/.test(t) && /R\d/.test(t)),
    '同一 y 的左右栏不应被拼进同一行',
  );
}

// ---------------------------------------------------------------------------
// 3. 上下标：X² 与 H₂，基线偏移 4pt / 3pt，字号 8 vs 12。
// ---------------------------------------------------------------------------
async function testScripts() {
  const pdf = makePdf({
    width: 240,
    height: 100,
    items: [
      { x: 20, y: 60, size: 12, text: 'X' },
      { x: 32, y: 64, size: 8, text: '2' }, // 上标：基线 +4pt
      { x: 20, y: 30, size: 12, text: 'H' },
      { x: 32, y: 27, size: 8, text: '2' }, // 下标：基线 -3pt
    ],
  });
  const page = await linesOf(pdf);
  const texts = page.lines.map((l) => l.text);
  console.log('  上下标行:', JSON.stringify(texts));
  assert.equal(page.lines.length, 2, '上下标不应各拆成独立行');
  assert.equal(texts[0].replace(/\s+/g, ''), 'X2', '上标应并回 X 所在行');
  assert.equal(texts[1].replace(/\s+/g, ''), 'H2', '下标应并回 H 所在行');
}

// ---------------------------------------------------------------------------
// 4. /Rotate 90：MediaBox 200x100，旋转后 viewport 应为 100x200。
//    LEFT(10,50) / RIGHT(110,50) 映射后 x 都在 0..100，y 不同。
// ---------------------------------------------------------------------------
async function testRotatedPage() {
  const pdf = makePdf({
    width: 200,
    height: 100,
    rotate: 90,
    items: [
      { x: 10, y: 50, size: 12, text: 'LEFT' },
      { x: 110, y: 50, size: 12, text: 'RIGHT' },
    ],
  });
  const page = await linesOf(pdf);
  const texts = page.lines.map((l) => l.text);
  console.log(`  旋转页 viewport: ${page.width}x${page.height}`);
  console.log('  旋转页行序:', JSON.stringify(texts), '坐标:',
    JSON.stringify(page.lines.map((l) => ({ x: +l.x.toFixed(1), y: +l.y.toFixed(1) }))));

  assert.equal(page.width, 100, '旋转后页宽应为 100');
  assert.equal(page.height, 200, '旋转后页高应为 200');
  for (const line of page.lines) {
    assert.ok(line.x >= -0.5 && line.x <= page.width + 0.5,
      `行 x 越出页面坐标系: ${line.x}`);
    assert.ok(line.y >= -0.5 && line.y <= page.height + 0.5,
      `行 y 越出页面坐标系: ${line.y}`);
  }
  assert.deepEqual(texts, ['LEFT', 'RIGHT'], '旋转页应按视觉顺序输出两行');
}

// ---------------------------------------------------------------------------
// 1. 首屏重渲：用 Playwright 数 #pages 的 replaceChildren 次数。
// ---------------------------------------------------------------------------
function getFreePort() {
  return new Promise((resolvePort, reject) => {
    const srv = net.createServer();
    srv.once('error', reject);
    srv.listen(0, '127.0.0.1', () => {
      const { port } = srv.address();
      srv.close(() => resolvePort(port));
    });
  });
}

async function waitHealth(port, timeoutMs = 15000) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    try {
      const res = await fetch(`http://127.0.0.1:${port}/api/health`, {
        signal: AbortSignal.timeout(1000),
      });
      if (res.ok) return;
    } catch {
      // 服务还没起来
    }
    await new Promise((r) => setTimeout(r, 150));
  }
  throw new Error(`临时服务未在 ${timeoutMs}ms 内就绪（port ${port}）`);
}

async function loadChromium() {
  try {
    return (await import('playwright')).chromium;
  } catch {
    const fallback = process.env.PLAYWRIGHT_PATH
      || 'playwright';
    return (await import(pathToFileURL(fallback).href)).chromium;
  }
}

function killServer(child) {
  if (!child || child.exitCode != null) return;
  try {
    if (process.platform === 'win32') {
      execFileSync('taskkill', ['/pid', String(child.pid), '/T', '/F'], { stdio: 'ignore' });
    } else {
      child.kill('SIGTERM');
    }
  } catch {
    // 已经退出
  }
}

async function testSingleFirstRender() {
  const port = await getFreePort();
  const child = spawn(process.execPath, [SERVER], {
    cwd: ROOT,
    env: { ...process.env, PORT: String(port), DOCX_AI_MCP: '0' },
    stdio: 'ignore',
    windowsHide: true,
  });

  try {
    await waitHealth(port);
    const chromium = await loadChromium();
    const browser = await chromium.launch({
      headless: true,
      // Playwright 默认带 --hide-scrollbars；去掉它滚动条才占布局宽度，
      // 才能复现「加入页面后 1385 → 清空后 1400」这个触发重渲的条件。
      ignoreDefaultArgs: ['--hide-scrollbars'],
    });
    try {
      const page = await browser.newPage({ viewport: { width: 1400, height: 1000 } });
      await page.addInitScript(() => {
        window.__pagesReplaceCount = 0;
        const original = Element.prototype.replaceChildren;
        Element.prototype.replaceChildren = function (...args) {
          if (this && this.id === 'pages') window.__pagesReplaceCount += 1;
          return original.apply(this, args);
        };
      });

      await page.goto(`http://127.0.0.1:${port}/pdf`, {
        waitUntil: 'domcontentloaded',
        timeout: 15000,
      });
      await page.waitForFunction(() => {
        return [...document.querySelectorAll('#pages canvas')]
          .filter((c) => c.getBoundingClientRect().width > 0).length >= 2;
      }, null, { timeout: 15000 });

      // 等过 ResizeObserver 的 160ms 防抖窗口，确认没有第二次整篇重渲。
      await page.waitForTimeout(700);
      const count = await page.evaluate(() => window.__pagesReplaceCount);
      console.log(`  #pages.replaceChildren 次数: ${count}`);
      assert.equal(count, 1, `首屏应只整篇渲染一次，实际 ${count} 次`);
    } finally {
      await browser.close();
    }
  } finally {
    killServer(child);
  }
}

// ---------------------------------------------------------------------------
const CASES = [
  ['2 双栏文本顺序', testTwoColumns],
  ['3 上下标不拆行', testScripts],
  ['4 旋转页坐标', testRotatedPage],
  ['1 首屏只渲染一次', testSingleFirstRender],
];

let pass = 0;
let fail = 0;
for (const [name, fn] of CASES) {
  try {
    await fn();
    pass += 1;
    console.log(`PASS  ${name}`);
  } catch (err) {
    fail += 1;
    console.log(`FAIL  ${name}`);
    console.log(`      -> ${err && err.message ? err.message : err}`);
  }
}

console.log(`\n${pass} passed, ${fail} failed`);
if (fail) process.exitCode = 1;
