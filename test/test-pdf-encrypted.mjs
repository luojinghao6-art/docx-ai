#!/usr/bin/env node
// docx-ai/test/test-pdf-encrypted.mjs — 加密 PDF 的统一失败语义回归
//
// 覆盖：
//   1. pdf_open 对加密件返回 encrypted:true、0 页，字段形状与明文一致
//   2. pdf_text / pdf_search / pdf_outline 三条入口同一 code/文案/isError
//   3. 无书签的正常 PDF：pdf_outline 返回 []（不是 error）
//   4. 正常 PDF 的 pdf_text 不被加密分支误伤
//   5. HTTP：POST /api/pdf/open + GET /api/pdf/text 返回 422 + PDF_ENCRYPTED
//
// 夹具：test/fixtures/encrypted.pdf（MuPDF AES-256）、test/fixtures/plain.pdf
// 运行：cd /d/claude/docx-ai && node test/test-pdf-encrypted.mjs
// MCP 每次起干净进程（临时 DOCXAI_SESSION_DIR + DOCX_AI_PROXY=0）。

import assert from 'node:assert/strict';
import { spawn, execFileSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import net from 'node:net';
import readline from 'node:readline';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, '..');
const MCP = path.join(ROOT, 'server', 'mcp.mjs');
const SERVER = path.join(ROOT, 'server', 'index.mjs');
const FIX = path.join(ROOT, 'test', 'fixtures');
const ENC_REL = 'test/fixtures/encrypted.pdf';
const PLAIN_REL = 'test/fixtures/plain.pdf';
const MSG = 'PDF 已加密，需要密码才能读取；当前未提供密码，无法提取文本、搜索或读取书签。';

let assertions = 0;
function ok(cond, message) {
  assertions += 1;
  assert.ok(cond, message);
}

// ---------------------------------------------------------------------------
// 干净 MCP 子进程
// ---------------------------------------------------------------------------
async function startMcp() {
  const sessionDir = fs.mkdtempSync(path.join(os.tmpdir(), 'docxai-t4pdf-'));
  const child = spawn(process.execPath, [MCP], {
    cwd: ROOT,
    env: {
      ...process.env,
      DOCXAI_SESSION_DIR: sessionDir,
      DOCX_AI_PROXY: '0',
    },
    stdio: ['pipe', 'pipe', 'pipe'],
    windowsHide: true,
  });
  const waiters = new Map();
  const rl = readline.createInterface({ input: child.stdout });
  rl.on('line', (line) => {
    let msg;
    try { msg = JSON.parse(line); } catch { return; }
    if (msg && msg.id != null && waiters.has(msg.id)) {
      const done = waiters.get(msg.id);
      waiters.delete(msg.id);
      done(msg);
    }
  });
  child.stderr.on('data', () => { /* 服务端日志不参与断言 */ });
  let seq = 1;
  function request(method, params, timeoutMs = 30000) {
    const id = seq++;
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => {
        waiters.delete(id);
        reject(new Error(`timeout: ${method}`));
      }, timeoutMs);
      waiters.set(id, (msg) => { clearTimeout(timer); resolve(msg); });
      child.stdin.write(`${JSON.stringify({ jsonrpc: '2.0', id, method, params })}\n`);
    });
  }
  async function tool(name, args = {}) {
    const msg = await request('tools/call', { name, arguments: args });
    const result = msg.result || {};
    const text = result.content && result.content[0] ? result.content[0].text : undefined;
    let payload = null;
    try { payload = text == null ? null : JSON.parse(text); } catch { payload = null; }
    return { isError: result.isError === true, payload, text };
  }
  function stop() {
    try { child.stdin.end(); } catch { /* ignore */ }
    try {
      if (process.platform === 'win32' && child.pid) {
        execFileSync('taskkill', ['/pid', String(child.pid), '/T', '/F'], { stdio: 'ignore' });
      } else {
        child.kill();
      }
    } catch { /* ignore */ }
    rl.close();
    try { fs.rmSync(sessionDir, { recursive: true, force: true }); } catch { /* ignore */ }
  }
  await request('initialize', {
    protocolVersion: '2024-11-05',
    capabilities: {},
    clientInfo: { name: 't4-pdf-encrypted', version: '1' },
  });
  child.stdin.write(`${JSON.stringify({ jsonrpc: '2.0', method: 'notifications/initialized' })}\n`);
  return { request, tool, stop };
}

function freePort() {
  return new Promise((resolve, reject) => {
    const srv = net.createServer();
    srv.once('error', reject);
    srv.listen(0, '127.0.0.1', () => {
      const { port } = srv.address();
      srv.close(() => resolve(port));
    });
  });
}

async function waitHealth(port, timeoutMs = 20000) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    try {
      const res = await fetch(`http://127.0.0.1:${port}/api/health`, {
        signal: AbortSignal.timeout(1000),
      });
      if (res.ok) return;
    } catch { /* 还没起来 */ }
    await new Promise((r) => setTimeout(r, 150));
  }
  throw new Error(`HTTP 服务未在 ${timeoutMs}ms 内就绪（port ${port}）`);
}

function kill(child) {
  if (!child || child.exitCode != null) return;
  try {
    if (process.platform === 'win32') {
      execFileSync('taskkill', ['/pid', String(child.pid), '/T', '/F'], { stdio: 'ignore' });
    } else {
      child.kill();
    }
  } catch { /* 已退出 */ }
}

// ---------------------------------------------------------------------------
// 1-4：MCP 子进程内一次性验证
// ---------------------------------------------------------------------------
async function mcpCases() {
  const m = await startMcp();
  try {
    // 1. 加密件 pdf_open
    const encOpen = await m.tool('pdf_open', { path: ENC_REL });
    ok(encOpen.isError === false, `pdf_open 加密件不应报错: ${encOpen.text}`);
    ok(encOpen.payload.encrypted === true, 'pdf_open 应标 encrypted:true');
    ok(encOpen.payload.pageCount === 0, 'pdf_open 加密件 pageCount 应为 0');
    ok(encOpen.payload.title === null, 'pdf_open 加密件 title 应为 null');
    ok(encOpen.payload.name === 'encrypted.pdf', 'pdf_open 返回夹具文件名');
    ok(encOpen.payload.textChars === 0, '加密件 textChars 应为 0');
    ok(encOpen.payload.pagesWithText === 0, '加密件 pagesWithText 应为 0');
    ok(Array.isArray(encOpen.payload.emptyPages) && encOpen.payload.emptyPages.length === 0,
      '加密件 emptyPages 应为 []');
    ok(encOpen.payload.scanned === false, '加密件不是扫描件');

    // 2. 三入口同一失败语义
    const text = await m.tool('pdf_text', {});
    const search = await m.tool('pdf_search', { q: 'quarter' });
    const outline = await m.tool('pdf_outline', {});
    for (const [name, r] of [['pdf_text', text], ['pdf_search', search], ['pdf_outline', outline]]) {
      ok(r.isError === true, `${name} 对加密件应 isError:true`);
      ok(r.payload && r.payload.code === 'PDF_ENCRYPTED', `${name} code 应为 PDF_ENCRYPTED`);
      ok(r.payload && r.payload.error === MSG, `${name} 应返回统一中文文案`);
    }

    // 3-4. 正常 PDF 不误伤
    const plainOpen = await m.tool('pdf_open', { path: PLAIN_REL });
    ok(plainOpen.isError === false, `pdf_open 明文件不应报错: ${plainOpen.text}`);
    ok(plainOpen.payload.encrypted === false, '明文件 encrypted 应为 false');
    ok(plainOpen.payload.pageCount === 2, '明文件应有 2 页');
    // 字段形状：加密件与明文件顶层 key 集合一致
    const encKeys = Object.keys(encOpen.payload).sort();
    const plainKeys = Object.keys(plainOpen.payload).sort();
    ok(JSON.stringify(encKeys) === JSON.stringify(plainKeys),
      `pdf_open 字段形状应一致: enc=${encKeys} plain=${plainKeys}`);

    const plainOutline = await m.tool('pdf_outline', {});
    ok(plainOutline.isError === false, `无书签 PDF 的 pdf_outline 不应报错: ${plainOutline.text}`);
    ok(Array.isArray(plainOutline.payload), '无书签 PDF 的 pdf_outline 应返回数组');
    ok(plainOutline.payload.length === 0, '无书签 PDF 的 pdf_outline 应返回 []');

    const plainText = await m.tool('pdf_text', { page: 0 });
    ok(plainText.isError === false, `明文件 pdf_text 不应报错: ${plainText.text}`);
    ok(typeof plainText.payload.text === 'string' && plainText.payload.text.length > 0,
      '明文件 pdf_text 应返回非空文本');
    ok(plainText.payload.charCount > 0, '明文件 pdf_text charCount 应 > 0');
    ok(plainText.payload.hasText === true, '明文件 pdf_text hasText 应为 true');
  } finally {
    m.stop();
  }
}

// ---------------------------------------------------------------------------
// 5：HTTP 入口（便宜地起一个实例）
// ---------------------------------------------------------------------------
async function httpCase() {
  const port = await freePort();
  const child = spawn(process.execPath, [SERVER], {
    cwd: ROOT,
    env: { ...process.env, PORT: String(port), DOCX_AI_MCP: '0', DOCX_AI_PROXY: '0' },
    stdio: 'ignore',
    windowsHide: true,
  });
  try {
    await waitHealth(port);
    const base64 = fs.readFileSync(path.join(FIX, 'encrypted.pdf')).toString('base64');
    const opened = await fetch(`http://127.0.0.1:${port}/api/pdf/open`, {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ dataBase64: base64, name: 'encrypted.pdf' }),
      signal: AbortSignal.timeout(20000),
    });
    ok(opened.status === 200, `POST /api/pdf/open 应 200，实际 ${opened.status}`);
    const openBody = await opened.json();
    ok(openBody.ok === true, 'POST /api/pdf/open 应 ok:true');
    ok(openBody.encrypted === true, 'POST /api/pdf/open 应回 encrypted:true');
    ok(openBody.pageCount === 0, 'POST /api/pdf/open 应回 pageCount:0');

    const res = await fetch(`http://127.0.0.1:${port}/api/pdf/text?page=0`, {
      signal: AbortSignal.timeout(20000),
    });
    ok(res.status === 422, `GET /api/pdf/text 对加密件应 422，实际 ${res.status}`);
    const body = await res.json();
    ok(body.ok === false, 'GET /api/pdf/text 失败体应 ok:false');
    ok(body.code === 'PDF_ENCRYPTED', `GET /api/pdf/text code 应为 PDF_ENCRYPTED，实际 ${body.code}`);
    ok(body.error === MSG, 'GET /api/pdf/text 应与 MCP 返回同一中文文案');
  } finally {
    kill(child);
  }
}

// ---------------------------------------------------------------------------
const CASES = [
  ['1-4 加密 MCP 三入口 + 明文不误伤', mcpCases],
  ['5 HTTP /api/pdf/text 422 + PDF_ENCRYPTED', httpCase],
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

console.log(`\n${pass} passed, ${fail} failed (${assertions} assertions)`);
if (fail) process.exitCode = 1;
