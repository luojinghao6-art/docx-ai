#!/usr/bin/env node
// test/all.mjs — 全量回归，自带隔离服务实例。
//
// 以前这里默认连 127.0.0.1:7788，长跑后服务端单例被前面的套件换过文档，
// e2e-input / e2e-pdf / xlsx 系列就随机抖。现在改成：
//   1. 自己挑一个临时端口，拉起独立 server/index.mjs 进程；
//   2. 用独立的临时 DOCXAI_SESSION_DIR，不碰 corpus/.session；
//   3. 所有子测试通过 DOCXAI_URL 指向这个实例；
//   4. 跑完自动杀掉进程、删临时目录；--keep 可保留调试；
//   5. 总超时 10 分钟（DOCXAI_TEST_TIMEOUT_MS 可调），到点杀进程退出。
//
// 用法：node test/all.mjs
//       node test/all.mjs --keep          # 保留实例，打印 URL/pid/会话目录
//       node test/all.mjs --port 7820     # 指定起始端口（被占用会自动往后找）
//       ALLOW_SKIP=1 node test/all.mjs    # 临时允许 SKIP；默认任何 SKIP 都让退出码为 1

import { spawn, spawnSync } from 'node:child_process';
import net from 'node:net';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import fs from 'node:fs/promises';
import crypto from 'node:crypto';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, '..');
const ALLOW_SKIP = process.env.ALLOW_SKIP === '1';
const KEEP = process.argv.includes('--keep');
const TOTAL_TIMEOUT_MS = Number(process.env.DOCXAI_TEST_TIMEOUT_MS) || 10 * 60 * 1000;
const PER_TEST_TIMEOUT_MS = 5 * 60 * 1000;

function argValue(flag) {
  const i = process.argv.indexOf(flag);
  return i >= 0 && i + 1 < process.argv.length ? process.argv[i + 1] : null;
}
const START_PORT = Number(argValue('--port') || process.env.DOCXAI_TEST_PORT) || 7820;

// --only a,b：只跑指定套件（调试/探针用），仍使用隔离实例。
const ONLY = (argValue('--only') || '').split(',').map((x) => x.trim()).filter(Boolean);

// 纯 Node 的套件（不需要浏览器）。标注 [PW] 的需要 Playwright，见 UNIT_BROWSER。
const UNIT = [
  'test-read', 'roundtrip', 'test-layout', 'test-editor', 'test-format',
  'test-compat',
  'test-image', 'test-docx-edge', 'test-pdf',
  'test-xlsx-read', 'test-xlsx-write', 'test-xlsx-edge',
  'test-editor-edge', 'test-save-safe', 'test-security', 'test-read-security', 'test-mcp-quality',
  'test-rich-preserve', 'test-rich-render', 'test-header-footer', 'test-state-hygiene',
  'test-editor-perf', 'test-xlsx-perf', 'test-xlsx-api-perf',
  'test-api-routes',
  // 第 5 轮新增：把第 3–5 轮的修复钉成永久回归
  'test-mcp-safety', 'test-save-lock', 'test-path-guard',
  'test-pdf-encrypted', 'test-xlsx-formula-errors',
  // 此前未挂进全量的套件（单独跑均通过）
  'test-cjk', 'test-launcher',
];

// 需要 Playwright（浏览器）的套件：和 UNIT 用同一套隔离实例与 env，
// 单独列出来是为了依赖缺失时一眼能看出是哪一类失败。
const UNIT_BROWSER = [
  'test-format-ui', 'test-pdf-edge', 'test-docx-large', 'test-pdf-large',
  'test-persist', 'test-clipboard',
];

const E2E = ['e2e-input', 'e2e-pdf', 'e2e-xlsx', 'e2e-xlsx-sel', 'e2e-xlsx-format', 'e2e-xlsx-clip', 'e2e-ux', 'e2e-fileio', 'e2e-a11y', 'e2e-conflict', 'e2e-product'];

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

// ---------------------------------------------------------------------------
// 进程清理：Windows 用 taskkill /T 连子进程一起收；POSIX 用进程组。
// ---------------------------------------------------------------------------
function killTree(child) {
  if (!child || child.exitCode != null || child.signalCode != null) return;
  try {
    if (process.platform === 'win32') {
      const r = spawnSync('taskkill', ['/pid', String(child.pid), '/T', '/F'], {
        windowsHide: true,
        encoding: 'utf8',
      });
      if (r.error) child.kill();
    } else {
      try { process.kill(-child.pid, 'SIGKILL'); } catch { child.kill('SIGKILL'); }
    }
  } catch {
    try { child.kill(); } catch { /* ignore */ }
  }
}

// ---------------------------------------------------------------------------
// 端口探测：先确认端口真的空闲，避免服务端 EADDRINUSE 回退到别的端口后
// 测试还傻等在原端口上。
// ---------------------------------------------------------------------------
function portFree(port) {
  return new Promise((resolve) => {
    const srv = net.createServer();
    srv.once('error', () => resolve(false));
    srv.once('listening', () => {
      try { srv.close(() => resolve(true)); } catch { resolve(true); }
    });
    srv.listen(port, '127.0.0.1');
  });
}

async function pickPort(start) {
  for (let port = start; port < start + 100; port += 1) {
    if (await portFree(port)) return port;
  }
  throw new Error(`从 ${start} 起连续 100 个端口都被占用`);
}

// ---------------------------------------------------------------------------
// 启动隔离实例
// ---------------------------------------------------------------------------
let serverChild = null;
let sessionDir = null;
let currentTestChild = null;
let hardTimer = null;
let hardAborted = false;
let cleaned = false;

// 跨进程互斥：同一份仓库同时跑两个 all.mjs 会共用 corpus/out.xlsx、out.docx，
// test-xlsx-api-perf 读盘那一下会被另一轮写走。锁放系统临时目录，按 ROOT 区分。
const LOCK_FILE = path.join(os.tmpdir(),
  `docxai-all-${crypto.createHash('sha1').update(ROOT).digest('hex').slice(0, 12)}.lock`);
let lockHeld = false;

async function pidAlive(pid) {
  if (!Number.isInteger(pid) || pid <= 0) return false;
  try { process.kill(pid, 0); return true; } catch (err) { return !!(err && err.code === 'EPERM'); }
}

async function acquireLock() {
  const deadline = Date.now() + TOTAL_TIMEOUT_MS;
  let warned = false;
  for (;;) {
    try {
      const fh = await fs.open(LOCK_FILE, 'wx');
      try { await fh.writeFile(String(process.pid)); } finally { await fh.close(); }
      lockHeld = true;
      return;
    } catch (err) {
      if (!err || err.code !== 'EEXIST') throw err;
    }
    // 持锁进程死了或锁太老：清掉重抢。
    let stale = false;
    try {
      const pid = Number((await fs.readFile(LOCK_FILE, 'utf8')).trim());
      const st = await fs.stat(LOCK_FILE);
      if (!(await pidAlive(pid))) stale = true;
      else if (Date.now() - st.mtimeMs > TOTAL_TIMEOUT_MS + 120000) stale = true;
    } catch (err) {
      if (err && err.code === 'ENOENT') continue;
      stale = true;
    }
    if (stale) {
      await fs.rm(LOCK_FILE, { force: true }).catch(() => {});
      continue;
    }
    if (!warned) {
      console.log(`[all] 另一个回归进程持锁（${LOCK_FILE}），等它跑完…`);
      warned = true;
    }
    if (Date.now() > deadline) throw new Error(`等待回归互斥锁超时（${LOCK_FILE}）`);
    await sleep(1000);
  }
}

async function releaseLock() {
  if (!lockHeld) return;
  lockHeld = false;
  try {
    const txt = (await fs.readFile(LOCK_FILE, 'utf8')).trim();
    if (txt === String(process.pid)) await fs.rm(LOCK_FILE, { force: true });
  } catch { /* ignore */ }
}

async function startServer() {
  const port = await pickPort(START_PORT);
  sessionDir = await fs.mkdtemp(path.join(os.tmpdir(), 'docxai-e2e-'));
  const env = {
    ...process.env,
    PORT: String(port),
    HOST: '127.0.0.1',
    DOCX_AI_MCP: '0',        // 别让 HTTP 服务顺带起 stdio MCP
    DOCXAI_NO_OPEN: '1',     // 别弹浏览器
    DOCXAI_SESSION_DIR: sessionDir,
  };
  const child = spawn(process.execPath, [path.join(ROOT, 'server', 'index.mjs')], {
    cwd: ROOT,
    env,
    stdio: ['ignore', 'pipe', 'pipe'],
    detached: true,
    windowsHide: true,
  });
  let log = '';
  child.stdout.on('data', (d) => { log += d; });
  child.stderr.on('data', (d) => { log += d; });

  const base = `http://127.0.0.1:${port}`;
  const deadline = Date.now() + 30000;
  let health = null;
  while (Date.now() < deadline) {
    if (child.exitCode != null) {
      throw new Error(`隔离实例提前退出（code=${child.exitCode}）\n${log}`);
    }
    try {
      const res = await fetch(`${base}/api/health`, { signal: AbortSignal.timeout(1500) });
      if (res.ok) {
        const h = await res.json().catch(() => null);
        if (h && h.ok === true) {
          if (Number(h.pid) !== child.pid) {
            throw new Error(`端口 ${port} 上是别的服务（pid=${h.pid}），不是本次实例（pid=${child.pid}）`);
          }
          health = h;
          break;
        }
      }
    } catch (err) {
      if (/不是本次实例/.test(String(err && err.message))) throw err;
      // 还没起来，继续等
    }
    await sleep(200);
  }
  if (!health) {
    throw new Error(`隔离实例 30s 内未就绪：${base}\n${log}`);
  }
  serverChild = child;
  if (KEEP) {
    // --keep: 子进程要活过父进程。ChildProcess 和它的 stdio 管道都要 unref，
    // 否则父进程事件循环被吊住，node test/all.mjs --keep 永远不退出。
    child.unref();
    if (child.stdout && typeof child.stdout.unref === 'function') child.stdout.unref();
    if (child.stderr && typeof child.stderr.unref === 'function') child.stderr.unref();
  }
  return { base, child, sessionDir, health, log };
}

async function cleanup() {
  if (cleaned) return;
  cleaned = true;
  if (hardTimer) clearTimeout(hardTimer);
  await releaseLock();
  if (KEEP) {
    console.log(`[all] --keep：保留实例 pid=${serverChild ? serverChild.pid : '?'}，未杀进程、未删会话目录`);
    return;
  }
  if (currentTestChild) killTree(currentTestChild);
  if (serverChild) {
    const child = serverChild;
    killTree(child);
    await new Promise((resolve) => {
      if (child.exitCode != null || child.signalCode != null) return resolve();
      const t = setTimeout(resolve, 4000);
      child.once('close', () => { clearTimeout(t); resolve(); });
    });
  }
  if (sessionDir) {
    await fs.rm(sessionDir, { recursive: true, force: true }).catch(() => {});
  }
}

process.on('SIGINT', async () => {
  console.error('\n[all] 收到 SIGINT，清理隔离实例…');
  await cleanup();
  process.exit(130);
});
process.on('SIGTERM', async () => {
  await cleanup();
  process.exit(143);
});

// ---------------------------------------------------------------------------
// 跑单个套件：异步 spawn，这样总超时定时器才有机会触发（spawnSync 会堵死事件循环）。
// ---------------------------------------------------------------------------
function runTest(file, cwd, env, budgetMs) {
  return new Promise((resolve) => {
    const child = spawn(process.execPath, [file], {
      cwd,
      env,
      stdio: ['ignore', 'pipe', 'pipe'],
      windowsHide: true,
    });
    currentTestChild = child;
    let out = '';
    let timedOut = false;
    child.stdout.on('data', (d) => { out += d; });
    child.stderr.on('data', (d) => { out += d; });

    const timer = setTimeout(() => {
      timedOut = true;
      killTree(child);
    }, Math.max(1000, Math.min(budgetMs, PER_TEST_TIMEOUT_MS)));

    const finish = (code) => {
      clearTimeout(timer);
      if (currentTestChild === child) currentTestChild = null;
      resolve({ code: timedOut ? 124 : (code == null ? 1 : code), out, timedOut });
    };
    child.on('error', (err) => {
      out += `\n[spawn error] ${err && err.message ? err.message : err}`;
      finish(1);
    });
    child.on('close', (code) => finish(code));
  });
}

function classify(code, out, timedOut) {
  if (timedOut) return 'FAIL';
  if (code !== 0) return 'FAIL';
  // 只认行首 SKIP，避免正文里出现 SKIP 造成误判。
  if (/^\s*SKIP\b/m.test(out)) return 'SKIP';
  return 'PASS';
}

function summarize(name, out) {
  const lines = out.split('\n').map((l) => l.trimEnd()).filter(Boolean);
  const pick = [...lines].reverse().find((l) =>
    /PASS \d+.*FAIL|PASS \d+, FAIL \d+|结果:|checks passed|ALL CHECKS|ALL PASS|SECURITY:|SAVE-SAFE:|EXIT=/.test(l));
  if (pick) return pick.trim().slice(0, 90);
  const skip = lines.find((l) => /^\s*SKIP\b/.test(l));
  return (skip || lines[lines.length - 1] || '').trim().slice(0, 90);
}

async function main() {
  const started = Date.now();
  const hardDeadline = started + TOTAL_TIMEOUT_MS;
  hardTimer = setTimeout(() => {
    hardAborted = true;
    console.error(`\n[all] 总超时 ${(TOTAL_TIMEOUT_MS / 1000).toFixed(0)}s，杀掉当前套件和隔离实例`);
    if (currentTestChild) killTree(currentTestChild);
    if (serverChild) killTree(serverChild);
  }, TOTAL_TIMEOUT_MS);

  let inst;
  try {
    await acquireLock();
    inst = await startServer();
  } catch (err) {
    console.error(`无法启动隔离实例：${err && err.message ? err.message : err}`);
    await cleanup();
    process.exit(2);
  }

  console.log(`[all] 隔离实例 ${inst.base}（pid ${inst.child.pid}，health pid ${inst.health.pid}）`);
  console.log(`[all] 临时会话目录 ${inst.sessionDir}`);
  console.log(`[all] 总超时 ${(TOTAL_TIMEOUT_MS / 1000).toFixed(0)}s${KEEP ? '，--keep 保留实例' : ''}`);

  const baseEnv = {
    ...process.env,
    DOCXAI_URL: inst.base,
    DOCXAI_SESSION_DIR: inst.sessionDir,
  };
  // 别让子测试里自起服务时误继承我们这个 PORT。
  delete baseEnv.PORT;

  const rows = [];
  try {
    const unitNames = ONLY.length
      ? [...UNIT, ...UNIT_BROWSER].filter((n) => ONLY.includes(n))
      : [...UNIT, ...UNIT_BROWSER];
    for (const t of unitNames) {
      if (hardAborted || Date.now() >= hardDeadline) {
        rows.push({ name: t, status: 'FAIL', line: '总超时，未执行' });
        continue;
      }
      const remaining = hardDeadline - Date.now();
      const r = await runTest(path.join(HERE, `${t}.mjs`), ROOT, baseEnv, remaining);
      rows.push({
        name: t,
        status: classify(r.code, r.out, r.timedOut),
        line: r.timedOut ? '[超时] ' + summarize(t, r.out) : summarize(t, r.out),
      });
    }

    for (const e of (ONLY.length ? E2E.filter((n) => ONLY.includes(n)) : E2E)) {
      if (hardAborted || Date.now() >= hardDeadline) {
        rows.push({ name: e, status: 'FAIL', line: '总超时，未执行' });
        continue;
      }
      const env = { ...baseEnv };
      // e2e-input 把 DOCXAI_URL 当完整页面地址，其它 e2e 当基址。
      if (e === 'e2e-input') {
        const base = inst.base.replace(/\/+$/, '');
        env.DOCXAI_URL = /\/docx$/.test(base) ? base : `${base}/docx`;
      }
      const remaining = hardDeadline - Date.now();
      // e2e 依赖 Playwright，cwd 保持历史约定在项目上一级。
      const r = await runTest(path.join(HERE, `${e}.mjs`), path.resolve(ROOT, '..'), env, remaining);
      rows.push({
        name: e,
        status: classify(r.code, r.out, r.timedOut),
        line: r.timedOut ? '[超时] ' + summarize(e, r.out) : summarize(e, r.out),
      });
    }
  } finally {
    await cleanup();
  }

  const counts = { PASS: 0, FAIL: 0, SKIP: 0 };
  for (const row of rows) counts[row.status] += 1;

  const w = Math.max(...rows.map((r) => r.name.length));
  console.log('');
  for (const row of rows) {
    const tag = row.status === 'PASS' ? 'OK  ' : row.status === 'SKIP' ? 'SKIP' : 'FAIL';
    console.log(`${tag}  ${row.name.padEnd(w)}  ${row.line}`);
  }

  const elapsed = ((Date.now() - started) / 1000).toFixed(2);
  console.log('');
  console.log(`${counts.PASS} PASS, ${counts.FAIL} FAIL, ${counts.SKIP} SKIP / ${rows.length} 套，总耗时 ${elapsed}s`);
  if (counts.SKIP && !ALLOW_SKIP) {
    console.log('存在 SKIP：默认视为失败。确认要临时跳过请设 ALLOW_SKIP=1。');
  }
  const bad = counts.FAIL + (ALLOW_SKIP ? 0 : counts.SKIP);
  process.exitCode = bad ? 1 : 0;
}

main().catch(async (err) => {
  console.error('测试入口异常：', err && err.stack ? err.stack : err);
  await cleanup();
  process.exit(1);
});
