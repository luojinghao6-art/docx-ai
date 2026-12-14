// test/test-save-lock.mjs — 跨进程保存锁 + 版本凭据（.meta.json）回归。
// 覆盖：双进程 lost update、先后保存冲突、首次写其它目标不误报、同进程连写、
//       锁清理 / meta rev、stale 锁（mtime + 活 pid）、死 pid 锁、空锁、活进程持锁 SAVE_BUSY。
//
// 为什么不直接用 corpus/out.docx：MCP 工具的默认落盘目标写死在 <ROOT>/corpus/out.docx，
// 测试不能覆盖用户文件。这里 spawn 干净 worker 进程 import server/mcp.mjs（和
// mcp-call.mjs 起 server/mcp.mjs 是同一份模块代码），再把 state.outPath 指向临时目录
// 里的 out.docx 副本；跨进程文件锁 / meta 看到的仍是真实目标路径，行为与生产一致。
//
// 源文档同样用 sample1.docx 的临时副本（源≠目标，覆盖上一轮的误报回归）。

import fs from 'node:fs';
import crypto from 'node:crypto';
import path from 'node:path';
import { spawn } from 'node:child_process';
import readline from 'node:readline';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { readDocx } from '../server/docx-read.mjs';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, '..');
const CORPUS = path.join(ROOT, 'corpus');
const SAMPLE = path.join(CORPUS, 'sample1.docx');
const MCP = path.join(ROOT, 'server', 'mcp.mjs');
const SCRATCH = path.join(CORPUS, '_gauntlet', 'round5', 'scratch', `T2-lock-${process.pid}-${Date.now()}`);

let pass = 0;
let fail = 0;
function check(name, ok, detail) {
  if (ok) {
    pass += 1;
    console.log(`PASS  ${name}`);
  } else {
    fail += 1;
    console.log(`FAIL  ${name}${detail ? '\n      ' + detail : ''}`);
  }
  return !!ok;
}
function j(v) {
  try { return JSON.stringify(v); } catch { return String(v); }
}
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

function sha256File(p) {
  return crypto.createHash('sha256').update(fs.readFileSync(p)).digest('hex');
}

function blockTextAll(doc) {
  let out = '';
  const walk = (blocks) => {
    for (const b of blocks || []) {
      if (!b) continue;
      if (b.type === 'para') out += (b.runs || []).map((r) => r.text || '').join('');
      if (b.type === 'table') {
        for (const row of b.rows || []) {
          for (const cell of row || []) walk(cell && cell.blocks);
        }
      }
    }
  };
  for (const sec of (doc && doc.sections) || []) walk(sec.blocks);
  return out;
}

function corpusRootSnapshot() {
  const out = {};
  for (const ent of fs.readdirSync(CORPUS, { withFileTypes: true })) {
    if (!ent.isFile()) continue;
    out[ent.name] = sha256File(path.join(CORPUS, ent.name));
  }
  return out;
}

// ---------------------------------------------------------------- worker 源码
// 一个干净的 node 进程：import server/mcp.mjs -> 打开源/目标 -> 把 outPath 指到
// 临时目标 -> 等 go -> 连续 doc_insert_paragraph（每个工具调用内部会保存一次）。
const WORKER_SRC = String.raw`
import fs from 'node:fs';
import readline from 'node:readline';
import { pathToFileURL } from 'node:url';

const job = JSON.parse(process.argv[2]);
const m = await import(pathToFileURL(job.mcp).href);

function emit(msg, done) {
  const line = JSON.stringify(msg) + '\n';
  if (done) process.stdout.write(line, () => process.exit(0));
  else process.stdout.write(line);
}

let goResolve;
const goPromise = new Promise((r) => { goResolve = r; });
const rl = readline.createInterface({ input: process.stdin });
rl.once('line', () => {
  rl.close();
  try { process.stdin.pause(); } catch {}
  goResolve();
});

try {
  // 生产里 openDocument(source) 会顺带采样 state.outPath 的磁盘身份。这里 outPath
  // 是临时目标、在 import 之后才覆盖，所以先显式打开一次已存在的目标来建立基线，
  // 等价于「打开时目标已经存在」。目标不存在时没有基线 = 首次写。
  if (job.sampleTarget) {
    try {
      const st = fs.statSync(job.target);
      if (st.isFile() && st.size > 0) await m.openDocument(job.target);
    } catch { /* 目标不存在：没有基线，按首次写处理 */ }
  }
  const opened = await m.openDocument(job.source);
  const st = m.getState();
  st.outPath = job.target;
  const blocks = (st.doc && st.doc.sections && st.doc.sections[0] && st.doc.sections[0].blocks) || [];
  let anchor = blocks[0] && blocks[0].id;
  if (!anchor) throw new Error('no block to anchor insert');
  emit({ type: 'ready', pid: process.pid, rev: opened.rev, anchor });
  await goPromise;
  const results = [];
  for (let i = 0; i < job.iterations; i += 1) {
    const r = await m.callTool('doc_insert_paragraph', {
      afterBlockId: anchor,
      text: job.text + '#' + i,
    });
    results.push(r);
    anchor = r && r.blockId ? r.blockId : anchor;
  }
  emit({ type: 'result', ok: true, results }, true);
} catch (err) {
  emit({
    type: 'result',
    ok: false,
    error: {
      message: err && err.message,
      code: err && err.code,
      reason: err && err.reason,
      statusCode: err && err.statusCode,
      currentRev: err && err.currentRev,
      currentDocId: err && err.currentDocId,
    },
  }, true);
}
`;

fs.mkdirSync(SCRATCH, { recursive: true });
const WORKER_FILE = path.join(SCRATCH, 'T2-worker.mjs');
fs.writeFileSync(WORKER_FILE, WORKER_SRC, 'utf8');

// ---------------------------------------------------------------- worker 驱动器
const workers = [];
const holders = [];

class WorkerProc {
  constructor(job) {
    this.job = job;
    this.queue = [];
    this.waiters = [];
    this.stderr = '';
    this.exited = null;
    this.done = false;
  }

  async start() {
    this.sessionDir = fs.mkdtempSync(path.join(SCRATCH, 'sess-'));
    this.child = spawn(process.execPath, [WORKER_FILE, JSON.stringify(this.job)], {
      cwd: ROOT,
      env: { ...process.env, DOCX_AI_PROXY: '0', DOCXAI_SESSION_DIR: this.sessionDir },
      stdio: ['pipe', 'pipe', 'pipe'],
      windowsHide: true,
    });
    workers.push(this);
    this.child.stderr.on('data', (d) => {
      this.stderr += String(d);
      if (this.stderr.length > 8000) this.stderr = this.stderr.slice(-8000);
    });
    this.child.on('error', (err) => this.rejectAll(err));
    this.child.on('exit', (code, signal) => {
      this.exited = { code, signal };
      if (!this.done) this.rejectAll(new Error(`worker exited early code=${code} signal=${signal}`));
    });
    this.rl = readline.createInterface({ input: this.child.stdout });
    this.rl.on('line', (line) => {
      let msg;
      try { msg = JSON.parse(line); } catch { return; }
      this.push(msg);
    });
    return this.next('ready', 20000);
  }

  push(msg) {
    if (msg.type === 'result') this.done = true;
    const i = this.waiters.findIndex((w) => w.type === msg.type);
    if (i >= 0) {
      const w = this.waiters.splice(i, 1)[0];
      clearTimeout(w.timer);
      w.resolve(msg);
      return;
    }
    this.queue.push(msg);
  }

  rejectAll(err) {
    for (const w of this.waiters.splice(0)) {
      clearTimeout(w.timer);
      w.reject(err);
    }
  }

  next(type, timeoutMs = 40000) {
    const i = this.queue.findIndex((m) => m.type === type);
    if (i >= 0) return Promise.resolve(this.queue.splice(i, 1)[0]);
    return new Promise((resolve, reject) => {
      const w = { type, resolve, reject };
      w.timer = setTimeout(() => {
        this.waiters = this.waiters.filter((x) => x !== w);
        reject(new Error(`worker timeout waiting ${type}`));
      }, timeoutMs);
      this.waiters.push(w);
    });
  }

  go() {
    this.child.stdin.write('{"go":true}\n');
  }

  async stop() {
    try { this.child.kill(); } catch { /* ignore */ }
    try { this.rl && this.rl.close(); } catch { /* ignore */ }
    try { fs.rmSync(this.sessionDir, { recursive: true, force: true }); } catch { /* ignore */ }
  }
}

function newRun(name) {
  const dir = path.join(SCRATCH, name);
  fs.mkdirSync(dir, { recursive: true });
  return dir;
}
function copySample(dest) {
  fs.copyFileSync(SAMPLE, dest);
}
function makeJob(dir, overrides = {}) {
  return {
    mcp: MCP,
    source: path.join(dir, 'sample1.docx'),
    target: path.join(dir, 'out.docx'),
    sampleTarget: true,
    iterations: 1,
    text: 'LOCK',
    ...overrides,
  };
}
function lockPath(target) { return `${target}.lock`; }
function metaPath(target) { return `${target}.meta.json`; }
function staleLeftovers(dir) {
  try {
    return fs.readdirSync(dir).filter((n) => n.includes('.lock.stale-'));
  } catch {
    return [];
  }
}
function spawnHolder() {
  const child = spawn(process.execPath, ['-e', 'setTimeout(() => {}, 120000)'], {
    stdio: 'ignore',
    windowsHide: true,
  });
  holders.push(child);
  return child;
}

async function scenario(name, fn) {
  try {
    await fn();
  } catch (err) {
    check(`${name}: 测试自身异常`, false, err && err.stack ? err.stack : String(err));
  }
}

// ================================================================ 用例
async function testConcurrentLostUpdate() {
  const dir = newRun('concurrent');
  const jobA = makeJob(dir, { text: 'LOCK-A' });
  const jobB = makeJob(dir, { text: 'LOCK-B' });
  copySample(jobA.source);
  copySample(jobA.target); // 目标已存在：两边 open 时都采样到同一基线

  const a = new WorkerProc(jobA);
  const b = new WorkerProc(jobB);
  try {
    await Promise.all([a.start(), b.start()]);
    a.go();
    b.go();
    const [ra, rb] = await Promise.all([a.next('result', 30000), b.next('result', 30000)]);
    const all = [ra, rb];

    const winners = all.filter((r) => r.ok && r.results && r.results[0] && r.results[0].saved === true);
    const losers = all.filter((r) => !r.ok);
    check('并发保存：恰好一方 saved:true', winners.length === 1, j(all));
    check('并发保存：恰好一方返回错误', losers.length === 1, j(all));

    const lost = losers[0];
    const cerr = lost && lost.error;
    check('并发冲突：code=CONFLICT / reason=document-changed',
      !!cerr && cerr.code === 'CONFLICT' && cerr.reason === 'document-changed', j(lost));
    check('并发冲突：带 currentRev 与 currentDocId',
      !!cerr && cerr.currentRev != null
        && typeof cerr.currentDocId === 'string' && cerr.currentDocId.length > 0, j(lost));

    const text = winners.length ? blockTextAll(readDocx(new Uint8Array(fs.readFileSync(jobA.target))).doc) : '';
    const winTag = text.includes('LOCK-A#0') ? 'A' : (text.includes('LOCK-B#0') ? 'B' : null);
    const loseTag = winTag === 'A' ? 'B' : 'A';
    check('落盘内容属于成功的那一方',
      winTag !== null && !text.includes(`LOCK-${loseTag}#0`),
      j({ winTag, tail: text.slice(-160) }));

    if (winners.length === 1) {
      const meta = JSON.parse(fs.readFileSync(metaPath(jobA.target), 'utf8'));
      check('成功后目标旁无 .lock', !fs.existsSync(lockPath(jobA.target)));
      check('.meta.json rev 与最后一次成功保存一致',
        meta.rev === winners[0].results[0].rev, j({ metaRev: meta.rev, saveRev: winners[0].results[0].rev }));
    }
    check('成功后无 .lock.stale-* 残留', staleLeftovers(dir).length === 0, j(staleLeftovers(dir)));
  } finally {
    await a.stop();
    await b.stop();
  }
}

async function testSequentialConflict() {
  const dir = newRun('sequential');
  const jobA = makeJob(dir, { text: 'SEQ-A' });
  const jobB = makeJob(dir, { text: 'SEQ-B' });
  copySample(jobA.source);
  copySample(jobA.target);

  const a = new WorkerProc(jobA);
  const b = new WorkerProc(jobB);
  try {
    await Promise.all([a.start(), b.start()]); // B 在 A 写之前就 open 过同一目标
    a.go();
    const ra = await a.next('result', 30000);
    check('先后保存：A 先写成功',
      ra.ok && ra.results[0] && ra.results[0].saved === true, j(ra));

    b.go();
    const rb = await b.next('result', 30000);
    const cerr = rb && rb.error;
    check('先后保存：B 必须 CONFLICT/document-changed',
      !rb.ok && !!cerr && cerr.code === 'CONFLICT' && cerr.reason === 'document-changed', j(rb));
    check('先后保存：B 的冲突带 currentRev/currentDocId',
      !!cerr && cerr.currentRev != null
        && typeof cerr.currentDocId === 'string' && cerr.currentDocId.length > 0, j(rb));

    const text = blockTextAll(readDocx(new Uint8Array(fs.readFileSync(jobA.target))).doc);
    check('先后保存：落盘仍是 A 的内容',
      text.includes('SEQ-A#0') && !text.includes('SEQ-B#0'), text.slice(-160));
    check('先后保存：成功后没有 .lock', !fs.existsSync(lockPath(jobA.target)));
  } finally {
    await a.stop();
    await b.stop();
  }
}

async function testFirstWriteOtherTargetNoFalseConflict() {
  const dir = newRun('first-write');
  const job = makeJob(dir, { text: 'FIRST' });
  copySample(job.source);
  // 目标刻意不创建：源≠目标，第一次写另一个路径不应被误报 CONFLICT。

  const p1 = new WorkerProc(job);
  try {
    await p1.start();
    p1.go();
    const r1 = await p1.next('result', 30000);
    check('首次写其它目标：P1 成功 saved:true',
      r1.ok && r1.results[0] && r1.results[0].saved === true, j(r1));
    check('首次写其它目标：目标文件已生成', fs.existsSync(job.target));
  } finally {
    await p1.stop();
  }

  // 新进程同样流程：目标已存在，open 时采样到 P1 的版本，不应误报冲突。
  const p2 = new WorkerProc({ ...job, text: 'SECOND' });
  try {
    await p2.start();
    p2.go();
    const r2 = await p2.next('result', 30000);
    check('首次写其它目标：新进程第二次仍成功（上一轮误报回归钉）',
      r2.ok && r2.results[0] && r2.results[0].saved === true, j(r2));
    check('首次写其它目标：成功后无 .lock', !fs.existsSync(lockPath(job.target)));
  } finally {
    await p2.stop();
  }
}

async function testSameProcessTwentySaves() {
  const dir = newRun('loop20');
  const job = makeJob(dir, { text: 'LOOP', iterations: 20 });
  copySample(job.source);

  const w = new WorkerProc(job);
  try {
    await w.start();
    w.go();
    const r = await w.next('result', 45000);
    check('同进程连写：20 次全部 saved:true',
      r.ok && Array.isArray(r.results) && r.results.length === 20
        && r.results.every((x) => x && x.saved === true),
      j(r.ok ? { count: r.results && r.results.length, saved: r.results && r.results.map((x) => x && x.saved) } : r));

    if (r.ok && r.results.length === 20) {
      const last = r.results[19];
      const meta = JSON.parse(fs.readFileSync(metaPath(job.target), 'utf8'));
      check('同进程连写：无 .lock 残留', !fs.existsSync(lockPath(job.target)));
      check('同进程连写：.meta.json 存在且 rev = 最后一次保存',
        meta.rev === last.rev, j({ metaRev: meta.rev, lastRev: last.rev }));
    }
  } finally {
    await w.stop();
  }
}

async function testStaleLockByMtime() {
  const dir = newRun('stale-mtime');
  const job = makeJob(dir, { text: 'STALE' });
  copySample(job.source);
  copySample(job.target);

  const holder = spawnHolder(); // 活 pid：证明陈旧判定优先看 mtime
  await sleep(150);
  const lock = lockPath(job.target);
  fs.writeFileSync(lock, JSON.stringify({ pid: holder.pid, token: 'stale-fixed' }), 'utf8');
  const old = new Date(Date.now() - 40000);
  fs.utimesSync(lock, old, old);

  const w = new WorkerProc(job);
  try {
    await w.start();
    const t0 = Date.now();
    w.go();
    const r = await w.next('result', 15000);
    const ms = Date.now() - t0;
    check('stale 锁(mtime 40s + 活 pid)：保存成功',
      r.ok && r.results[0] && r.results[0].saved === true, j(r));
    check('stale 锁：2s 内完成', ms < 2000, j({ ms }));
    check('stale 锁：已被清掉', !fs.existsSync(lock), j({ lockExists: fs.existsSync(lock) }));
    check('stale 锁：无 .lock.stale-* 残留', staleLeftovers(dir).length === 0, j(staleLeftovers(dir)));
  } finally {
    await w.stop();
    try { holder.kill(); } catch { /* ignore */ }
  }
}

async function testDeadPidLock() {
  const dir = newRun('dead-pid');
  const job = makeJob(dir, { text: 'DEAD' });
  copySample(job.source);
  copySample(job.target);

  const lock = lockPath(job.target);
  fs.writeFileSync(lock, JSON.stringify({ pid: 999999, ts: Date.now(), token: 'dead' }), 'utf8');

  const w = new WorkerProc(job);
  try {
    await w.start();
    const t0 = Date.now();
    w.go();
    const r = await w.next('result', 15000);
    const ms = Date.now() - t0;
    check('死 pid 锁：保存成功', r.ok && r.results[0] && r.results[0].saved === true, j(r));
    check('死 pid 锁：2s 内完成', ms < 2000, j({ ms }));
    check('死 pid 锁：已被清掉', !fs.existsSync(lock), j({ lockExists: fs.existsSync(lock) }));
  } finally {
    await w.stop();
  }
}

async function testEmptyStaleLock() {
  const dir = newRun('empty-lock');
  const job = makeJob(dir, { text: 'EMPTY' });
  copySample(job.source);
  copySample(job.target);

  const lock = lockPath(job.target);
  fs.writeFileSync(lock, '', 'utf8');
  const old = new Date(Date.now() - 6000);
  fs.utimesSync(lock, old, old);

  const w = new WorkerProc(job);
  try {
    await w.start();
    const t0 = Date.now();
    w.go();
    const r = await w.next('result', 15000);
    const ms = Date.now() - t0;
    check('空锁(mtime 6s)：保存成功而不是 SAVE_BUSY',
      r.ok && r.results[0] && r.results[0].saved === true, j(r));
    check('空锁：2s 内完成', ms < 2000, j({ ms }));
    check('空锁：已被清掉', !fs.existsSync(lock), j({ lockExists: fs.existsSync(lock) }));
  } finally {
    await w.stop();
  }
}

async function testSaveBusyOnLiveLock() {
  const dir = newRun('save-busy');
  const job = makeJob(dir, { text: 'BUSY' });
  copySample(job.source);
  copySample(job.target);

  const holder = spawnHolder(); // 真实活进程持锁
  await sleep(200);
  const lock = lockPath(job.target);
  fs.writeFileSync(lock, JSON.stringify({ pid: holder.pid, ts: Date.now(), token: 'live' }), 'utf8');

  const w = new WorkerProc(job);
  try {
    await w.start();
    const t0 = Date.now();
    w.go();
    const r = await w.next('result', 20000);
    const ms = Date.now() - t0;
    const cerr = r && r.error;
    check('活进程持锁：返回 SAVE_BUSY（不是静默覆盖）',
      !r.ok && !!cerr && cerr.code === 'SAVE_BUSY', j(r));
    check('活进程持锁：等待接近 10s 锁上限', ms >= 8000 && ms < 15000, j({ ms }));
  } finally {
    await w.stop();
    try { holder.kill(); } catch { /* ignore */ }
    try { fs.rmSync(lock, { force: true }); } catch { /* ignore */ }
  }
}

// ================================================================ 主流程
const before = corpusRootSnapshot();
try {
  await scenario('1 跨进程 lost update', testConcurrentLostUpdate);
  await scenario('2 先后保存', testSequentialConflict);
  await scenario('3 首次写其它目标不误报', testFirstWriteOtherTargetNoFalseConflict);
  await scenario('4 同进程连写 20 次', testSameProcessTwentySaves);
  await scenario('6 stale 锁(mtime)', testStaleLockByMtime);
  await scenario('7 死 pid 锁', testDeadPidLock);
  await scenario('8 空锁', testEmptyStaleLock);
  await scenario('9 活进程持锁 SAVE_BUSY', testSaveBusyOnLiveLock);

  const after = corpusRootSnapshot();
  const changed = [];
  for (const [name, hash] of Object.entries(before)) {
    if (after[name] !== hash) changed.push(name);
  }
  const missing = Object.keys(before).filter((name) => !(name in after));
  check('corpus 根目录文件 sha256 前后一致',
    changed.length === 0 && missing.length === 0, j({ changed, missing }));
} finally {
  for (const w of workers) {
    try { await w.stop(); } catch { /* ignore */ }
  }
  for (const h of holders) {
    try { h.kill(); } catch { /* ignore */ }
  }
  try { fs.rmSync(SCRATCH, { recursive: true, force: true }); } catch { /* ignore */ }
}

console.log(`\n${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
