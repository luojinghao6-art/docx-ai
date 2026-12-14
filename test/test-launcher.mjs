#!/usr/bin/env node
// test/test-launcher.mjs — 便携启动器 / 端口回退 / MCP 工作区白名单回归。
// 用法：node test/test-launcher.mjs
// 默认占 7788 再启动，断言回退到 7789；可用 DOCXAI_TEST_PORT 换一组临时端口。
// 不会碰已经在跑的 7788 服务：端口已被占用时直接沿用该占用作为前置条件。
import net from 'node:net';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawn } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, '..');
const BASE = Number(process.env.DOCXAI_TEST_PORT) || 7788;
const EXPECTED = BASE + 1;

let pass = 0;
let fail = 0;
function check(name, ok, detail = '') {
  if (ok) {
    pass += 1;
    console.log(`PASS  ${name}`);
  } else {
    fail += 1;
    console.log(`FAIL  ${name}${detail ? '  -> ' + detail : ''}`);
  }
  return !!ok;
}

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

function bindPort(port) {
  return new Promise((resolve) => {
    const srv = net.createServer();
    srv.once('error', (err) => resolve({ ok: false, err, server: null }));
    srv.listen(port, '127.0.0.1', () => resolve({ ok: true, server: srv }));
  });
}

async function freePort() {
  const res = await bindPort(0);
  const port = res.server.address().port;
  await new Promise((resolve) => res.server.close(resolve));
  return port;
}

function startServer(port, extraEnv = {}) {
  const proc = spawn(process.execPath, [path.join(ROOT, 'server', 'index.mjs')], {
    cwd: ROOT,
    env: {
      ...process.env,
      PORT: String(port),
      HOST: '127.0.0.1',
      DOCX_AI_MCP: '0',
      DOCXAI_NO_OPEN: '1',
      ...extraEnv,
    },
    stdio: ['ignore', 'pipe', 'pipe'],
  });
  let output = '';
  proc.stdout.on('data', (d) => { output += d.toString(); });
  proc.stderr.on('data', (d) => { output += d.toString(); });
  return { proc, output: () => output };
}

async function waitHealth(port, timeoutMs = 20000) {
  const t0 = Date.now();
  while (Date.now() - t0 < timeoutMs) {
    try {
      const res = await fetch(`http://127.0.0.1:${port}/api/health`, {
        signal: AbortSignal.timeout(1500),
      });
      if (res.ok) {
        const body = await res.json().catch(() => null);
        if (body && body.ok === true) return body;
      }
    } catch { /* 还没起来 */ }
    await sleep(150);
  }
  return null;
}

async function stopServer(child) {
  if (!child || child.exitCode != null) return;
  const exited = new Promise((resolve) => child.once('exit', resolve));
  if (process.platform === 'win32') {
    // Windows 上 child.kill() 偶尔留孤儿，taskkill /T 连子进程一起收。
    try {
      spawn('taskkill', ['/PID', String(child.pid), '/T', '/F'], { stdio: 'ignore' });
    } catch { /* ignore */ }
  } else {
    try { child.kill('SIGKILL'); } catch { /* ignore */ }
  }
  await Promise.race([exited, sleep(4000)]);
  if (child.exitCode == null) {
    try { child.kill('SIGKILL'); } catch { /* ignore */ }
    await Promise.race([exited, sleep(2000)]);
  }
}

async function postJson(port, obj) {
  const res = await fetch(`http://127.0.0.1:${port}/api/mcp`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify(obj),
    signal: AbortSignal.timeout(30000),
  });
  let body = null;
  try { body = await res.json(); } catch { /* ignore */ }
  return { status: res.status, body };
}

let occupier = null;
let s1 = null;
let s2 = null;
const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'docx-ai-launcher-'));

try {
  // ---------------------------------------------------------------- 端口占用
  const occupied = await bindPort(BASE);
  if (occupied.ok) {
    occupier = occupied.server;
    check(`测试先占住 ${BASE}`, true);
  } else {
    check(`${BASE} 已被占用（沿用现有占用）`, occupied.err && occupied.err.code === 'EADDRINUSE',
      occupied.err && occupied.err.message);
  }

  // ---------------------------------------------------------------- 回退 + 健康
  s1 = startServer(BASE, { DOCXAI_ALLOW_DIRS: '' });
  const health = await waitHealth(EXPECTED);
  check(`${BASE} 被占用时自动回退到 ${EXPECTED}`, !!health, `期望 ${EXPECTED} 的 /api/health`);
  check('回退后健康检查来自新进程',
    !!health && health.pid === s1.proc.pid,
    health ? `health.pid=${health.pid}, child.pid=${s1.proc.pid}` : 'no health');
  await sleep(150);
  check('启动日志打印实际端口', s1.output().includes(`:${EXPECTED}`), s1.output().slice(0, 200));

  // ---------------------------------------------------------------- 白名单未设置
  const docxPath = path.join(tmpDir, 'allowed.docx');
  fs.copyFileSync(path.join(ROOT, 'corpus', 'sample1.docx'), docxPath);

  const denied = await postJson(EXPECTED, { name: 'doc_open', args: { path: docxPath } });
  check('未设置 DOCXAI_ALLOW_DIRS 时越界 docx 被拒（403）', denied.status === 403,
    JSON.stringify(denied.body));
  check('403 文案是「无权限访问该路径」',
    !!denied.body && denied.body.error === '无权限访问该路径', JSON.stringify(denied.body));

  await stopServer(s1.proc);
  s1 = null;

  // ---------------------------------------------------------------- 白名单设置后
  const allowPort = await freePort();
  s2 = startServer(allowPort, { DOCXAI_ALLOW_DIRS: tmpDir });
  const health2 = await waitHealth(allowPort);
  check('设置 DOCXAI_ALLOW_DIRS 后服务正常', !!health2, `health on ${allowPort}`);

  const allowed = await postJson(allowPort, { name: 'doc_open', args: { path: docxPath } });
  check('白名单目录下的 docx 能打开',
    allowed.status === 200 && !!allowed.body && allowed.body.ok === true
      && allowed.body.result && typeof allowed.body.result.docId === 'string',
    JSON.stringify(allowed.body));
} catch (err) {
  fail += 1;
  console.log('FAIL  测试自身异常  -> ' + (err && err.stack ? err.stack : err));
} finally {
  await stopServer(s1 && s1.proc);
  await stopServer(s2 && s2.proc);
  if (occupier) {
    await new Promise((resolve) => occupier.close(resolve));
  }
  try { fs.rmSync(tmpDir, { recursive: true, force: true }); } catch { /* ignore */ }
}

console.log('');
console.log(`LAUNCHER: ${pass} PASS, ${fail} FAIL`);
process.exit(fail ? 1 : 0);
