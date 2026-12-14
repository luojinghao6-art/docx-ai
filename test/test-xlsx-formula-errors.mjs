#!/usr/bin/env node
// docx-ai/test/test-xlsx-formula-errors.mjs — 公式求值/错误传播/引用语义回归
//
// 覆盖：
//   1. COUNT(A1:A3) 区域含错误格 -> 数值 2（COUNT 忽略错误）
//   2. SUM(A1:A3) 区域含错误格 -> #DIV/0!（SUM 传播错误）
//   3. 区域里的 TRUE/FALSE 不被 SUM/COUNT/AVERAGE 当 1/0；字面量 SUM(TRUE)=1
//   4. COUNTA/COUNTBLANK 有真实结果，且不回文件里故意写错的缓存 999
//   5. SUM(S!A1:'S'!A2) 双表前缀能解析 -> 30
//   6. 文本字面量：SUM("5")=5、COUNT("5")=1
//   7. t="d" 日期格：COUNT(E1)=1、SUM(E1)=45306（Excel 序列号）
//   8. 未实现函数 VLOOKUP 回缓存值 42 且不报错
//
// 夹具：test/fixtures/formula-errors.xlsx（三表 E/S/T，公式缓存故意写成 999）
// 运行：cd /d/claude/docx-ai && node test/test-xlsx-formula-errors.mjs
// MCP 每次起干净进程（临时 DOCXAI_SESSION_DIR + DOCX_AI_PROXY=0）。

import assert from 'node:assert/strict';
import { spawn, execFileSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import readline from 'node:readline';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, '..');
const MCP = path.join(ROOT, 'server', 'mcp.mjs');
const FIXTURE_REL = 'test/fixtures/formula-errors.xlsx';

let assertions = 0;
function ok(cond, message) {
  assertions += 1;
  assert.ok(cond, message);
}

// ---------------------------------------------------------------------------
// 干净 MCP 子进程
// ---------------------------------------------------------------------------
async function startMcp() {
  const sessionDir = fs.mkdtempSync(path.join(os.tmpdir(), 'docxai-t4xlsx-'));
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
    clientInfo: { name: 't4-xlsx-formula', version: '1' },
  });
  child.stdin.write(`${JSON.stringify({ jsonrpc: '2.0', method: 'notifications/initialized' })}\n`);
  return { tool, stop };
}

// A1 -> { r, c }（0 基）
function cellRef(ref) {
  const m = /^([A-Z]+)(\d+)$/.exec(ref);
  if (!m) throw new Error('bad ref ' + ref);
  let c = 0;
  for (const ch of m[1]) c = c * 26 + (ch.charCodeAt(0) - 64);
  return { r: Number(m[2]) - 1, c: c - 1 };
}
function val(payload, ref) {
  const { r, c } = cellRef(ref);
  const row = payload.cells[r];
  return row ? row[c] : undefined;
}
function formulaEntry(payload, ref) {
  const list = Array.isArray(payload.formulas) ? payload.formulas : [];
  return list.find((f) => f.cell === ref) || null;
}

// ---------------------------------------------------------------------------
const checks = [];
function check(name, fn) {
  try {
    fn();
    checks.push({ ok: true, name });
    console.log('ok   - ' + name);
  } catch (err) {
    checks.push({ ok: false, name, err });
    console.log('FAIL - ' + name);
    console.log('       -> ' + (err && err.message ? err.message : err));
  }
}

// ---------------------------------------------------------------------------
let E;
let T;
let open;

const m = await startMcp();
try {
  open = await m.tool('xlsx_open', { path: FIXTURE_REL });
  if (open.isError) throw new Error('xlsx_open 失败: ' + open.text);
  E = await m.tool('xlsx_read', { sheet: 'E', range: 'A1:F12' });
  if (E.isError) throw new Error('xlsx_read(E) 失败: ' + E.text);
  T = await m.tool('xlsx_read', { sheet: 'T', range: 'A1:B1' });
  if (T.isError) throw new Error('xlsx_read(T) 失败: ' + T.text);
} finally {
  m.stop();
}

check('夹具打开：三表 E/S/T', () => {
  ok(open.payload.sheetCount === 3, `sheetCount 应为 3，实际 ${open.payload.sheetCount}`);
  ok(JSON.stringify(open.payload.names) === JSON.stringify(['E', 'S', 'T']),
    `sheet 名应为 E/S/T，实际 ${JSON.stringify(open.payload.names)}`);
});

check('1. COUNT 区域含错误格 -> 数值 2', () => {
  const v = val(E.payload, 'C1');
  ok(typeof v === 'number', `COUNT(A1:A3) 应是数值，实际 ${JSON.stringify(v)}`);
  ok(v === 2, `COUNT(A1:A3) 应忽略错误格得到 2，实际 ${JSON.stringify(v)}`);
  ok(v !== '#DIV/0!', 'COUNT 不应传播 #DIV/0!');
  ok(formulaEntry(E.payload, 'C1') === null, 'COUNT 有真实结果，不应标 formulaOnly');
});

check('2. SUM 区域含错误格 -> #DIV/0!', () => {
  const v = val(E.payload, 'C2');
  ok(v === '#DIV/0!', `SUM(A1:A3) 应传播错误，实际 ${JSON.stringify(v)}`);
  ok(formulaEntry(E.payload, 'C2') === null, '错误值是可靠结果，不应标 formulaOnly');
});

check('3. 引用里 TRUE/FALSE 不参与，字面量 TRUE=1', () => {
  const sum = val(E.payload, 'C3');
  const count = val(E.payload, 'C4');
  const avg = val(E.payload, 'C5');
  const lit = val(E.payload, 'C6');
  ok(sum === 5, `SUM(B1:B3) 应忽略逻辑值得到 5，实际 ${JSON.stringify(sum)}`);
  ok(count === 1, `COUNT(B1:B3) 应只数数值 1，实际 ${JSON.stringify(count)}`);
  ok(avg === 5, `AVERAGE(B1:B3) 应只算数值 5，实际 ${JSON.stringify(avg)}`);
  ok(lit === 1, `SUM(TRUE) 字面量应为 1，实际 ${JSON.stringify(lit)}`);
});

check('4. COUNTA/COUNTBLANK 真算，不回缓存 999', () => {
  const ca = val(E.payload, 'C7');
  const cb = val(E.payload, 'C8');
  ok(ca === 2, `COUNTA(D1:D4) 应为 2，实际 ${JSON.stringify(ca)}`);
  ok(cb === 2, `COUNTBLANK(D1:D4) 应为 2，实际 ${JSON.stringify(cb)}`);
  ok(ca !== 999 && cb !== 999, 'COUNTA/COUNTBLANK 不能回文件里的错误缓存 999');
  ok(formulaEntry(E.payload, 'C7') === null, 'COUNTA 结果可靠，不应标 formulaOnly');
  ok(formulaEntry(E.payload, 'C8') === null, 'COUNTBLANK 结果可靠，不应标 formulaOnly');
});

check("5. SUM(S!A1:'S'!A2) 双表前缀 -> 30", () => {
  ok(T.isError === false, `T 表读取失败: ${T.text}`);
  const v = val(T.payload, 'B1');
  ok(typeof v === 'number', `跨表求和应是数值，实际 ${JSON.stringify(v)}`);
  ok(v === 30, `SUM(S!A1:'S'!A2) 应为 30（缓存 999），实际 ${JSON.stringify(v)}`);
  ok(v !== 999, '跨表公式不能被未知错误回退到缓存 999');
});

check('6. 文本字面量 SUM("5")=5、COUNT("5")=1', () => {
  const sum = val(E.payload, 'C9');
  const count = val(E.payload, 'C10');
  ok(sum === 5, `SUM("5") 应为 5，实际 ${JSON.stringify(sum)}`);
  ok(count === 1, `COUNT("5") 应为 1，实际 ${JSON.stringify(count)}`);
});

check('7. t="d" 日期：COUNT=1、SUM=序列号 45306', () => {
  const display = val(E.payload, 'E1');
  const count = val(E.payload, 'C11');
  const sum = val(E.payload, 'C12');
  ok(display === '2024-01-15', `日期格应显示 ISO 字符串，实际 ${JSON.stringify(display)}`);
  ok(count === 1, `COUNT(E1) 应为 1，实际 ${JSON.stringify(count)}`);
  ok(sum === 45306, `SUM(E1) 应为 Excel 序列号 45306，实际 ${JSON.stringify(sum)}`);
});

check('8. 未实现函数 VLOOKUP 回缓存 42 且不报错', () => {
  ok(E.isError === false, 'xlsx_read 整体不应报错');
  const v = val(E.payload, 'F1');
  ok(v === 42, `VLOOKUP 应回缓存值 42，实际 ${JSON.stringify(v)}`);
  const f = formulaEntry(E.payload, 'F1');
  ok(f !== null, 'formulaOnly 应把 VLOOKUP 标出来');
  ok(f.formulaOnly === true, 'VLOOKUP 条目应 formulaOnly:true');
  ok(typeof f.formula === 'string' && /VLOOKUP/.test(f.formula),
    `formulaOnly 条目应保留原公式，实际 ${JSON.stringify(f.formula)}`);
});

// ---------------------------------------------------------------------------
let failed = 0;
for (const c of checks) if (!c.ok) failed += 1;
console.log(`\n${checks.length - failed} passed, ${failed} failed (${assertions} assertions)`);
if (failed) process.exitCode = 1;
