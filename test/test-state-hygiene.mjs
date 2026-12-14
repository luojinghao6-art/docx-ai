#!/usr/bin/env node
// test/test-state-hygiene.mjs — R7 状态卫生验收。
//
// 覆盖：
//   1. docx A→B 之后，旧标签（A 的 docId/nonce）保存被 409 拒绝。
//   2. 409 分码：docId/nonce 不符 => reason:'document-changed'；
//      rev 落后 => reason:'conflict'。
//   3. 超过 body 上限的请求返回 413，而不是被 destroy 成 RST。
//   4. 打开新 xlsx 会删掉 state-xlsx.bin；重启后恢复的是新表，不是旧表。
//   5. xlsx.json 的 sourceHash 对不上时整份会话丢弃，回落 sample1。
//
// 用临时端口 + 临时会话目录自测，不碰 7788，也不污染它的 corpus/.session。
// 跑法：node test/test-state-hygiene.mjs

import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import net from 'node:net';
import http from 'node:http';
import crypto from 'node:crypto';
import { spawn } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, '..');
const CORPUS = path.join(ROOT, 'corpus');

const BODY_LIMIT = 32 * 1024 * 1024;   // 测试实例用 32MB，40MB 请求必定超限
const HUGE_BODY = 40 * 1024 * 1024;

let pass = 0;
let fail = 0;
const failures = [];

function check(name, cond, detail) {
  if (cond) {
    pass += 1;
    console.log(`PASS  ${name}`);
  } else {
    fail += 1;
    failures.push(name);
    console.log(`FAIL  ${name}${detail ? `\n      -> ${detail}` : ''}`);
  }
  return !!cond;
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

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

function sha16(buf) {
  return crypto.createHash('sha256').update(buf).digest('hex').slice(0, 16);
}

let child = null;
let serverLog = '';
let PORT = 0;
let SESSION = '';

function startServer() {
  return new Promise((resolve, reject) => {
    const proc = spawn(process.execPath, [path.join(ROOT, 'server', 'index.mjs')], {
      cwd: ROOT,
      env: {
        ...process.env,
        PORT: String(PORT),
        HOST: '127.0.0.1',
        DOCX_AI_MCP: '0',
        DOCXAI_NO_OPEN: '1',
        DOCXAI_SESSION_DIR: SESSION,
        DOCXAI_BODY_LIMIT: String(BODY_LIMIT),
      },
      stdio: ['ignore', 'pipe', 'pipe'],
    });
    child = proc;
    serverLog = '';
    proc.stdout.on('data', (d) => { serverLog += d.toString(); });
    proc.stderr.on('data', (d) => { serverLog += d.toString(); });
    proc.once('exit', (code) => {
      if (child === proc) child = null;
      serverLog += `\n[child exit ${code}]\n`;
    });

    const t0 = Date.now();
    (async function poll() {
      while (Date.now() - t0 < 20000) {
        if (child !== proc) return reject(new Error(`服务提前退出\n${serverLog}`));
        try {
          const res = await fetch(`http://127.0.0.1:${PORT}/api/health`);
          if (res.ok) {
            const health = await res.json();
            if (health && health.ok === true && health.pid === proc.pid) return resolve(health);
          }
        } catch { /* 还没起来 */ }
        await sleep(80);
      }
      return reject(new Error(`服务 20s 内没起来\n${serverLog}`));
    })();
  });
}

function stopServer() {
  return new Promise((resolve) => {
    const proc = child;
    if (!proc) return resolve();
    const done = () => resolve();
    proc.once('exit', done);
    try { proc.kill(); } catch { /* ignore */ }
    setTimeout(() => { if (child === proc) { try { proc.kill('SIGKILL'); } catch { /* ignore */ } } }, 3000);
  });
}

const BASE = () => `http://127.0.0.1:${PORT}`;

async function getJson(urlPath) {
  const res = await fetch(BASE() + urlPath, { cache: 'no-store' });
  const body = await res.json().catch(() => null);
  return { status: res.status, ok: res.ok, body };
}

async function postJson(urlPath, obj) {
  const res = await fetch(BASE() + urlPath, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify(obj),
  });
  const text = await res.text();
  let body = null;
  try { body = JSON.parse(text); } catch { /* ignore */ }
  return { status: res.status, ok: res.ok, body, text };
}

// 用 node:http 手工发大 body：如果服务端中途 destroy，会触发 ECONNRESET，
// 我们就拿不到 statusCode === 413。
function postHuge(urlPath, totalBytes) {
  return new Promise((resolve, reject) => {
    const prefix = '{"pad":"';
    const suffix = '"}';
    const head = Buffer.from(prefix, 'utf8');
    const tail = Buffer.from(suffix, 'utf8');
    const body = Buffer.alloc(totalBytes, 0x61 /* 'a' */);
    head.copy(body, 0);
    tail.copy(body, totalBytes - tail.length);

    const req = http.request({
      host: '127.0.0.1',
      port: PORT,
      path: urlPath,
      method: 'POST',
      headers: {
        'content-type': 'application/json',
        'content-length': String(body.length),
      },
    }, (res) => {
      let data = '';
      res.setEncoding('utf8');
      res.on('data', (c) => { data += c; });
      res.on('end', () => resolve({ status: res.statusCode, body: data }));
    });
    req.setTimeout(30000, () => req.destroy(new Error('client timeout')));
    req.on('error', reject);

    // 分块写，别一次性把 40MB 塞进同一个 write。
    const CHUNK = 1024 * 1024;
    let off = 0;
    const pump = () => {
      while (off < body.length) {
        const end = Math.min(off + CHUNK, body.length);
        const piece = body.subarray(off, end);
        off = end;
        if (!req.write(piece)) {
          req.once('drain', pump);
          return;
        }
      }
      req.end();
    };
    pump();
  });
}

async function main() {
  PORT = await freePort();
  SESSION = fs.mkdtempSync(path.join(os.tmpdir(), 'docxai-hygiene-'));
  await startServer();

  // ------------------------------------------------------------------ docx A→B
  const docxABytes = fs.readFileSync(path.join(CORPUS, 'sample1.docx'));
  const docxBBytes = fs.readFileSync(path.join(CORPUS, 'sample-list.docx'));

  const openA = await postJson('/api/open', {
    type: 'docx', name: 'A.docx', dataBase64: docxABytes.toString('base64'),
  });
  const a = openA.body || {};
  check('打开 docx A 成功', openA.status === 200 && a.ok === true && a.doc,
    `${openA.status} ${(openA.text || '').slice(0, 160)}`);
  check('docx docId 是 16 位 hex（内容派生，服务端 HMAC）',
    !!a.doc && /^[0-9a-f]{16}$/.test(a.doc.docId),
    `docId=${a.doc && a.doc.docId}`);
  check('打开响应带 openNonce', typeof a.openNonce === 'string' && a.openNonce.length >= 8,
    JSON.stringify(a.openNonce));

  const openB = await postJson('/api/open', {
    type: 'docx', name: 'B.docx', dataBase64: docxBBytes.toString('base64'),
  });
  const b = openB.body || {};
  check('打开 docx B 成功', openB.status === 200 && b.ok === true && b.doc,
    `${openB.status} ${(openB.text || '').slice(0, 160)}`);
  check('A/B 的 docId 不同（内容哈希）',
    !!a.doc && !!b.doc && a.doc.docId !== b.doc.docId,
    `${a.doc && a.doc.docId} vs ${b.doc && b.doc.docId}`);
  check('换文档后 openNonce 也换了',
    a.openNonce !== b.openNonce, `${a.openNonce} vs ${b.openNonce}`);

  // 旧标签：拿着 A 的 doc 去保存
  const stale = await postJson('/api/save', {
    doc: a.doc, baseRev: a.serverRev, baseNonce: a.openNonce,
  });
  check('A→B 后旧标签保存被 409 拒绝',
    stale.status === 409, `${stale.status} ${(stale.text || '').slice(0, 200)}`);
  check('旧标签 409 的 reason 是 document-changed',
    !!stale.body && stale.body.reason === 'document-changed', JSON.stringify(stale.body));

  // nonce 不符（docId 正确、rev 正确）
  const badNonce = await postJson('/api/save', {
    doc: b.doc, baseRev: b.serverRev, baseNonce: '0'.repeat(16),
  });
  check('nonce 不符返回 409 document-changed',
    badNonce.status === 409 && badNonce.body && badNonce.body.reason === 'document-changed',
    `${badNonce.status} ${(badNonce.text || '').slice(0, 200)}`);

  // rev 落后（docId/nonce 正确）
  const badRev = await postJson('/api/save', {
    doc: b.doc, baseRev: Number(b.serverRev) - 1, baseNonce: b.openNonce,
  });
  check('rev 落后返回 409 conflict',
    badRev.status === 409 && badRev.body && badRev.body.reason === 'conflict',
    `${badRev.status} ${(badRev.text || '').slice(0, 200)}`);

  const goodSave = await postJson('/api/save', {
    doc: b.doc, baseRev: b.serverRev, baseNonce: b.openNonce,
  });
  check('当前标签带正确 docId/nonce/rev 保存成功',
    goodSave.status === 200 && goodSave.body && goodSave.body.ok === true,
    `${goodSave.status} ${(goodSave.text || '').slice(0, 200)}`);
  check('保存后 rev 递增',
    !!goodSave.body && Number(goodSave.body.rev) === Number(b.serverRev) + 1,
    JSON.stringify(goodSave.body && goodSave.body.rev));

  // ------------------------------------------------------------------ 大 body → 413
  let huge = null;
  let hugeErr = null;
  try {
    huge = await postHuge('/api/save', HUGE_BODY);
  } catch (err) {
    hugeErr = err;
  }
  check('40MB body 收到 413 而不是连接被重置',
    !hugeErr && !!huge && huge.status === 413,
    hugeErr ? `connection error: ${hugeErr.code || hugeErr.message}` : JSON.stringify(huge && huge.status));
  let hugeBody = null;
  try { hugeBody = huge && JSON.parse(huge.body); } catch { /* ignore */ }
  check('413 响应是 JSON 人话「文件太大」',
    !!hugeBody && hugeBody.error === '文件太大', huge && huge.body);

  // ------------------------------------------------- 新建 docx 的重启身份
  const openNewDocx = await postJson('/api/new', { type: 'docx' });
  const newDocx = openNewDocx.body || {};
  const newDocxId = newDocx.doc ? newDocx.doc.docId : null;
  check('新建 docx 有一次性 16 位 hex docId',
    openNewDocx.status === 200 && typeof newDocxId === 'string' && /^[0-9a-f]{16}$/.test(newDocxId),
    `${openNewDocx.status} ${JSON.stringify(newDocxId)}`);

  // ------------------------------------------------------------------ xlsx 旧状态
  const xlsxABytes = fs.readFileSync(path.join(CORPUS, 'sample1.xlsx'));
  const openXa = await postJson('/api/open', {
    type: 'xlsx', name: 'A.xlsx', dataBase64: xlsxABytes.toString('base64'),
  });
  const xa = openXa.body || {};
  check('打开 xlsx A 成功', openXa.status === 200 && xa.ok === true && xa.wb && xa.sheets,
    `${openXa.status} ${(openXa.text || '').slice(0, 160)}`);
  check('xlsx 打开响应带 openNonce',
    typeof xa.openNonce === 'string' && xa.openNonce.length >= 8, JSON.stringify(xa.openNonce));
  const aSheetIds = Object.keys(xa.sheets || {});
  const aCells = aSheetIds.reduce((n, id) => n + (Number(xa.sheets[id] && xa.sheets[id].cellCount) || 0), 0);
  check('xlsx A 有实际内容（用于区分旧表）', aCells > 0, `cells=${aCells}`);

  const saveXa = await postJson('/api/xlsx/save', {
    wb: xa.wb, sheets: xa.sheets, baseRev: xa.serverRev, baseNonce: xa.openNonce,
  });
  check('保存 xlsx A 成功',
    saveXa.status === 200 && saveXa.body && saveXa.body.ok === true,
    `${saveXa.status} ${(saveXa.text || '').slice(0, 200)}`);

  const stateBin = path.join(SESSION, 'state-xlsx.bin');
  const metaPath = path.join(SESSION, 'xlsx.json');
  check('保存后写了 state-xlsx.bin', fs.existsSync(stateBin));
  let meta = null;
  try { meta = JSON.parse(fs.readFileSync(metaPath, 'utf8')); } catch { /* ignore */ }
  check('xlsx.json 带 64 位 sourceHash',
    !!meta && typeof meta.sourceHash === 'string' && /^[0-9a-f]{64}$/.test(meta.sourceHash),
    JSON.stringify(meta && meta.sourceHash));

  // 打开新工作簿：必须删掉上一份 state 字节
  const openNew = await postJson('/api/new', { type: 'xlsx' });
  const nb = openNew.body || {};
  check('新建 xlsx 成功',
    openNew.status === 200 && nb.ok === true && nb.wb && nb.sheets,
    `${openNew.status} ${(openNew.text || '').slice(0, 160)}`);
  check('打开新 xlsx 后 state-xlsx.bin 被删除', !fs.existsSync(stateBin));
  check('新工作簿只有一个空表',
    Object.keys(nb.sheets || {}).length === 1
      && Object.values(nb.sheets || {}).every((s) => (Number(s.cellCount) || 0) === 0),
    JSON.stringify(Object.values(nb.sheets || {}).map((s) => s.cellCount)));
  check('新建 xlsx 也换了 openNonce', nb.openNonce && nb.openNonce !== xa.openNonce,
    `${xa.openNonce} vs ${nb.openNonce}`);

  // 重启：恢复的必须是新表，不是 A
  await stopServer();
  await startServer();
  const afterDocx = await getJson('/api/doc');
  const ad = afterDocx.body || {};
  check('重启后新建 docx 的 docId 保持不变（不会变成 sample1 的内容哈希）',
    !!ad.doc && ad.doc.docId === newDocxId && ad.doc.docId !== sha16(docxABytes),
    `${ad.doc && ad.doc.docId} vs new=${newDocxId} sampleHash=${sha16(docxABytes)}`);

  const afterRestart = await getJson('/api/xlsx');
  const ar = afterRestart.body || {};
  check('重启后 xlsx 可用', afterRestart.status === 200 && ar.ok === true,
    `${afterRestart.status}`);
  check('重启后恢复的是新工作簿，不是旧表 A',
    ar.name === '未命名.xlsx'
      && Object.keys(ar.sheets || {}).length === 1
      && Object.values(ar.sheets || {}).every((s) => (Number(s.cellCount) || 0) === 0),
    `name=${ar.name} sheets=${JSON.stringify(Object.values(ar.sheets || {}).map((s) => s.cellCount))}`);
  check('重启后 openNonce 是新生成的',
    typeof ar.openNonce === 'string' && ar.openNonce.length >= 8 && ar.openNonce !== nb.openNonce,
    JSON.stringify(ar.openNonce));

  // 把 sourceHash 改坏：恢复时必须丢弃整份会话，回落 sample1
  let brokenMeta = null;
  try { brokenMeta = JSON.parse(fs.readFileSync(metaPath, 'utf8')); } catch { /* ignore */ }
  if (brokenMeta) {
    brokenMeta.sourceHash = '0'.repeat(64);
    fs.writeFileSync(metaPath, JSON.stringify(brokenMeta));
  }
  await stopServer();
  await startServer();
  const fallback = await getJson('/api/xlsx');
  const fb = fallback.body || {};
  check('sourceHash 不匹配时丢弃会话并回落 sample1',
    fb.name === 'sample1.xlsx' && Object.keys(fb.sheets || {}).length === 2,
    `name=${fb.name} sheets=${Object.keys(fb.sheets || {}).length}`);
}

try {
  await main();
} catch (err) {
  fail += 1;
  failures.push('测试自身异常');
  console.log('FAIL  测试自身异常  -> ' + (err && err.stack ? err.stack : err));
} finally {
  await stopServer();
  try { fs.rmSync(SESSION, { recursive: true, force: true }); } catch { /* ignore */ }
}

console.log('');
console.log(`STATE-HYGIENE: ${pass} PASS, ${fail} FAIL`);
if (fail) {
  console.log(`失败项：${failures.join(' / ')}`);
  process.exitCode = 1;
} else {
  console.log('ALL STATE-HYGIENE CHECKS PASSED');
}
