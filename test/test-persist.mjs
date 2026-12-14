#!/usr/bin/env node
// test/test-persist.mjs — 持久化 / 并发 / 崩溃恢复验收。
//
// 覆盖：
//   1. 上传自定义 docx → 保存 → 重启服务 → 再保存，styles/media 不能被
//      sample1 静默替换（orig 必须重新来自上传字节）。
//   2. 两个并发保存带同一 baseRev：一个 200，另一个 409 + currentRev。
//   3. corpus 下残留 *.tmp-<pid> 启动清理（pid 不存或 mtime > 1h）。
//   4. IndexedDB 草稿写入/读取，以及 boot 时的“恢复未保存修改”提示。
//
// 默认挑空闲端口起临时实例，不碰 7788；DOCXAI_PERSIST_PORT 或 PORT 可指定端口。
// 跑法：node test/test-persist.mjs
// 依赖：Playwright（草稿测试）；找不到就跳过该段，其余照跑。

import fs from 'node:fs';
import fsp from 'node:fs/promises';
import net from 'node:net';
import os from 'node:os';
import path from 'node:path';
import { spawn } from 'node:child_process';
import { fileURLToPath, pathToFileURL } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, '..');
const CORPUS = path.join(ROOT, 'corpus');
// 会话目录默认用临时目录：本套件会删/写 .session，直接指向 corpus/.session
// 会和同时在跑的实例抢文件。DOCXAI_SESSION_DIR 显式给了就尊重它。
const SESSION = process.env.DOCXAI_SESSION_DIR
  ? path.resolve(process.env.DOCXAI_SESSION_DIR)
  : await fsp.mkdtemp(path.join(os.tmpdir(), 'docx-persist-session-'));
const OWN_SESSION = !process.env.DOCXAI_SESSION_DIR;
// 端口：显式 DOCXAI_PERSIST_PORT / PORT 优先；没给就挑一个空闲端口，
// 单独跑时不再和别的套件死磕 7794。重启复用同一个 PORT。
const PORT = Number(process.env.DOCXAI_PERSIST_PORT || process.env.PORT) || await freePort();
const BASE = `http://127.0.0.1:${PORT}`;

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

let child = null;
let serverLog = '';

async function getJson(urlPath) {
  const res = await fetch(BASE + urlPath, { cache: 'no-store' });
  const body = await res.json().catch(() => null);
  return { status: res.status, ok: res.ok, body };
}

async function postJson(urlPath, obj) {
  const res = await fetch(BASE + urlPath, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify(obj),
  });
  const text = await res.text();
  let body = null;
  try { body = JSON.parse(text); } catch { /* ignore */ }
  return { status: res.status, ok: res.ok, body, text };
}

function startServer() {
  return new Promise((resolve, reject) => {
    const proc = spawn(process.execPath, [path.join(ROOT, 'server', 'index.mjs')], {
      cwd: ROOT,
      env: {
        ...process.env,
        PORT: String(PORT),
        HOST: '127.0.0.1',
        DOCX_AI_MCP: '0',
        DOCXAI_SESSION_DIR: SESSION,
      },
      stdio: ['ignore', 'pipe', 'pipe'],
    });
    child = proc;
    proc.stdout.on('data', (d) => { serverLog += d.toString(); });
    proc.stderr.on('data', (d) => { serverLog += d.toString(); });
    proc.once('exit', (code) => {
      if (child === proc) child = null;
      serverLog += `\n[child exit ${code}]\n`;
    });

    const t0 = Date.now();
    (async function poll() {
      while (Date.now() - t0 < 20000) {
        if (child !== proc) {
          return reject(new Error(`服务提前退出\n${serverLog}`));
        }
        try {
          const res = await fetch(`${BASE}/api/health`);
          if (res.ok) {
            const health = await res.json();
            // 必须是我们刚起的那个进程，防止 7794 上已有别的实例。
            if (health && health.ok === true && health.pid === proc.pid) {
              return resolve(health);
            }
          }
        } catch { /* 还没起来 */ }
        await sleep(150);
      }
      return reject(new Error(`服务 20s 内没就绪\n${serverLog}`));
    })();
  });
}

async function stopServer() {
  const proc = child;
  if (!proc) return;
  child = null;
  await new Promise((resolve) => {
    let done = false;
    const fin = () => { if (!done) { done = true; resolve(); } };
    proc.once('exit', fin);
    try { proc.kill(); } catch { fin(); }
    setTimeout(() => {
      try { proc.kill('SIGKILL'); } catch { /* ignore */ }
      fin();
    }, 6000);
  });
  // 等端口真正释放。
  for (let i = 0; i < 40; i += 1) {
    try { await fetch(`${BASE}/api/health`); await sleep(100); } catch { break; }
  }
}

// ---------------------------------------------------------------------------
// corpus 现场备份 / 还原：测试结束不能把别人正在用的 out.* 和 .session 带走。
// ---------------------------------------------------------------------------
let backupDir = null;
let hadSession = false;

async function backupCorpus() {
  backupDir = await fsp.mkdtemp(path.join(os.tmpdir(), 'docx-persist-'));
  for (const name of ['out.docx', 'out.docx.bak', 'out.xlsx', 'out.xlsx.bak']) {
    const src = path.join(CORPUS, name);
    try { await fsp.copyFile(src, path.join(backupDir, name)); } catch { /* 不存在 */ }
  }
  hadSession = fs.existsSync(SESSION);
  if (hadSession) {
    await fsp.cp(SESSION, path.join(backupDir, 'session'), { recursive: true });
    await fsp.rm(SESSION, { recursive: true, force: true });
  }
}

async function restoreCorpus() {
  if (!backupDir) return;
  for (const name of ['out.docx', 'out.docx.bak', 'out.xlsx', 'out.xlsx.bak']) {
    const dst = path.join(CORPUS, name);
    const src = path.join(backupDir, name);
    try {
      await fsp.copyFile(src, dst);
    } catch {
      await fsp.rm(dst, { force: true }).catch(() => {});
    }
  }
  await fsp.rm(SESSION, { recursive: true, force: true }).catch(() => {});
  if (hadSession) {
    await fsp.cp(path.join(backupDir, 'session'), SESSION, { recursive: true }).catch(() => {});
  }
  await fsp.rm(backupDir, { recursive: true, force: true }).catch(() => {});
  backupDir = null;
}

// ---------------------------------------------------------------------------
// 构造/uploads 一份带独特 styles/media 标记的 docx。
// ---------------------------------------------------------------------------
async function buildCustomDocx() {
  const { unzip, zip } = await import('../server/zip.mjs');
  const raw = await fsp.readFile(path.join(CORPUS, 'sample1.docx'));
  const files = unzip(new Uint8Array(raw));

  const stylesKey = 'word/styles.xml';
  const stylesBytes = files.get(stylesKey);
  if (!stylesBytes) throw new Error('sample1.docx 缺 word/styles.xml');
  const styles = Buffer.from(stylesBytes).toString('utf8');
  const marker = '<!-- PERSIST-MARKER-STYLES -->';
  const marked = styles.includes('</w:styles>')
    ? styles.replace('</w:styles>', `${marker}</w:styles>`)
    : styles + marker;
  files.set(stylesKey, new Uint8Array(Buffer.from(marked, 'utf8')));
  files.set('word/media/persist-marker.bin', new Uint8Array(Buffer.from('PERSIST-MEDIA-PAYLOAD')));

  return Buffer.from(zip(files));
}

function docText(doc) {
  let out = '';
  const walk = (blocks) => {
    for (const b of blocks || []) {
      if (!b) continue;
      if (b.type === 'para') out += (b.runs || []).map((r) => r.text || '').join('');
      if (b.type === 'table') {
        for (const row of b.rows || []) for (const cell of row || []) walk(cell && cell.blocks);
      }
    }
  };
  for (const sec of (doc && doc.sections) || []) walk(sec.blocks);
  return out;
}

function firstPara(doc) {
  for (const sec of (doc && doc.sections) || []) {
    for (const b of sec.blocks || []) {
      if (b && b.type === 'para' && Array.isArray(b.runs) && b.runs.length) return b;
    }
  }
  return null;
}

async function loadChromium() {
  try {
    return (await import('playwright')).chromium;
  } catch {
    const fallback = process.env.PLAYWRIGHT_PATH || 'playwright';
    try {
      return (await import(pathToFileURL(fallback).href)).chromium;
    } catch {
      return null;
    }
  }
}

// ---------------------------------------------------------------------------

async function main() {
  await backupCorpus();
  await startServer();

  const custom = await buildCustomDocx();
  const openRes = await postJson('/api/open', {
    type: 'docx',
    name: 'custom-persist.docx',
    dataBase64: custom.toString('base64'),
  });
  check('打开上传的 docx 返回 200', openRes.status === 200 && openRes.body && openRes.body.ok === true,
    openRes.status + ' ' + (openRes.text || '').slice(0, 160));
  const opened = openRes.body || {};
  check('打开响应带 serverRev', Number.isInteger(opened.serverRev), JSON.stringify(opened.serverRev));

  const edited = structuredClone(opened.doc);
  const para = firstPara(edited);
  if (para) {
    if (!para.runs.length) para.runs.push({ id: 'persist-run', text: '' });
    para.runs[0].text = (para.runs[0].text || '') + ' PERSIST-EDIT';
  } else {
    edited.sections[0].blocks = edited.sections[0].blocks || [];
    edited.sections[0].blocks.push({
      id: 'persist-para',
      type: 'para',
      pStyle: null,
      align: null,
      indentLeft: null,
      indentFirst: null,
      numId: null,
      ilvl: 0,
      runs: [{ id: 'persist-r', text: 'PERSIST-EDIT', font: null, size: null, bold: false, italic: false, underline: false, color: null, styleId: null }],
    });
  }

  const save1 = await postJson('/api/save', { doc: edited, baseRev: opened.serverRev });
  check('首次保存成功并返回新 rev',
    save1.status === 200 && save1.body && save1.body.ok === true && Number.isInteger(save1.body.rev),
    save1.status + ' ' + (save1.text || '').slice(0, 160));

  check('会话目录写了 source-docx.bin', fs.existsSync(path.join(SESSION, 'source-docx.bin')));
  check('会话目录写了 doc.json', fs.existsSync(path.join(SESSION, 'doc.json')));

  // ---------------------------------------------------------------- 重启
  await stopServer();
  await startServer();

  const afterRestart = await getJson('/api/doc');
  check('重启后 /api/doc 可用', afterRestart.status === 200 && afterRestart.body && afterRestart.body.doc);
  check('重启后模型快照生效（PERSIST-EDIT 还在）',
    docText(afterRestart.body && afterRestart.body.doc).includes('PERSIST-EDIT'),
    docText(afterRestart.body && afterRestart.body.doc).slice(0, 120));
  check('重启后 serverRev 延续',
    Number(afterRestart.body && afterRestart.body.serverRev) === Number(save1.body && save1.body.rev),
    `${afterRestart.body && afterRestart.body.serverRev} vs ${save1.body && save1.body.rev}`);

  // 用恢复出来的 orig 再保存一次，检查落盘包里的 styles/media 没被换成 sample1。
  const save2 = await postJson('/api/save', {
    doc: afterRestart.body.doc,
    baseRev: afterRestart.body.serverRev,
  });
  check('重启后再次保存成功', save2.status === 200 && save2.body && save2.body.ok === true,
    save2.status + ' ' + (save2.text || '').slice(0, 160));

  // /api/export 有 nonce 闸：裸 GET 一定 403 JSON。nonce 跟当前打开身份走，
  // 每次 doc_open / 重启恢复都会换，所以这里从 /api/doc 现取再带上。
  const { unzip } = await import('../server/zip.mjs');
  const exportState = await getJson('/api/doc');
  const exportNonce = exportState.body && exportState.body.openNonce;
  check('导出前拿到当前 openNonce', typeof exportNonce === 'string' && exportNonce.length > 0,
    JSON.stringify(exportNonce));
  const exportUrl = `${BASE}/api/export?type=docx${exportNonce ? `&nonce=${encodeURIComponent(exportNonce)}` : ''}`;
  const exportRes = await fetch(exportUrl, { cache: 'no-store' });
  const exportBuf = Buffer.from(await exportRes.arrayBuffer());
  let outFiles = null;
  if (exportRes.status === 200) {
    try {
      outFiles = unzip(new Uint8Array(exportBuf));
      check('导出 docx 可解包', true);
    } catch (err) {
      check('导出 docx 可解包', false, err && err.message);
    }
  } else {
    check('导出 docx 可解包', false,
      `导出请求被拒 status=${exportRes.status}: ${exportBuf.toString('utf8').slice(0, 160)}`);
  }
  if (outFiles) {
    const stylesOut = outFiles.get('word/styles.xml');
    const stylesText = stylesOut ? Buffer.from(stylesOut).toString('utf8') : '';
    check('重启后保存保留了上传文档的 styles.xml 标记',
      stylesText.includes('PERSIST-MARKER-STYLES'),
      stylesText.includes('PERSIST-MARKER-STYLES') ? '' : 'styles.xml 里没有标记，orig 很可能回落成 sample1');
    check('重启后保存保留了上传文档的 media 资源',
      !!outFiles.get('word/media/persist-marker.bin'),
      [...outFiles.keys()].join(','));
  }

  // ---------------------------------------------------------------- 并发 baseRev
  const current = await getJson('/api/doc');
  const rev = Number(current.body && current.body.serverRev);
  const docForRace = current.body.doc;
  const race = await Promise.all([
    postJson('/api/save', { doc: docForRace, baseRev: rev }),
    postJson('/api/save', { doc: docForRace, baseRev: rev }),
  ]);
  const statuses = race.map((r) => r.status).sort((a, b) => a - b);
  check('并发同 baseRev 保存：一个 200、一个 409',
    statuses[0] === 200 && statuses[1] === 409, JSON.stringify(statuses));
  const conflict = race.find((r) => r.status === 409);
  check('409 响应带 currentRev',
    !!conflict && conflict.body && Number(conflict.body.currentRev) === rev + 1,
    JSON.stringify(conflict && conflict.body));

  // ---------------------------------------------------------------- tmp 清理
  const stalePid = 999999;
  const stalePath = path.join(CORPUS, `zz-persist-stale.tmp-${stalePid}`);
  const oldLivePath = path.join(CORPUS, `zz-persist-old.tmp-${process.pid}`);
  const freshLivePath = path.join(CORPUS, `zz-persist-fresh.tmp-${process.pid}`);
  fs.writeFileSync(stalePath, 'stale');
  fs.writeFileSync(oldLivePath, 'old');
  fs.writeFileSync(freshLivePath, 'fresh');
  const twoHoursAgo = new Date(Date.now() - 2 * 60 * 60 * 1000);
  fs.utimesSync(oldLivePath, twoHoursAgo, twoHoursAgo);

  await stopServer();
  await startServer();

  check('启动清理删掉了 pid 不存在的 tmp', !fs.existsSync(stalePath));
  check('启动清理删掉了 mtime 超过 1 小时的 tmp', !fs.existsSync(oldLivePath));
  check('启动清理保留活进程的新鲜 tmp', fs.existsSync(freshLivePath));
  fs.rmSync(freshLivePath, { force: true });

  // ---------------------------------------------------------------- 草稿
  const chromium = await loadChromium();
  if (!chromium) {
    console.log('SKIP  草稿测试（没有 Playwright）');
  } else {
    let browser = null;
    try {
      browser = await chromium.launch({ headless: true });
      const page = await browser.newPage();
      await page.goto(`${BASE}/docx`, { waitUntil: 'domcontentloaded' });
      await page.waitForFunction(() => !!(window.__docxai && window.__docxai.draft), null, { timeout: 15000 });
      await page.waitForFunction(() => !!(window.__docxai && window.__docxai.doc), null, { timeout: 15000 });

      // 写入 / 读取
      const probe = await page.evaluate(async () => {
        const value = {
          doc: { docId: 'draft-probe', rev: 1, sections: [] },
          savedAt: Date.now(),
          serverRev: 1,
          name: 'probe.docx',
        };
        await window.__docxai.draft.put(value);
        return await window.__docxai.draft.get();
      });
      check('草稿写入 IndexedDB 并可读回',
        !!probe && probe.name === 'probe.docx' && probe.doc && probe.doc.docId === 'draft-probe',
        JSON.stringify(probe && { name: probe.name, docId: probe.doc && probe.doc.docId }));
      await page.evaluate(() => window.__docxai.draft.clear());

      // boot 恢复提示：放一份比服务端新的草稿，刷新页面应弹提示。
      const seeded = await page.evaluate(async () => {
        const cur = window.__docxai.doc;
        const copy = JSON.parse(JSON.stringify(cur));
        const blocks = [];
        for (const sec of copy.sections || []) for (const b of sec.blocks || []) blocks.push(b);
        const para = blocks.find((b) => b && b.type === 'para' && Array.isArray(b.runs) && b.runs.length);
        if (para) para.runs[0].text = (para.runs[0].text || '') + ' DRAFT-MARK';
        await window.__docxai.draft.put({
          doc: copy,
          savedAt: Date.now() + 3600000,
          serverRev: window.__docxai.baseRev,
          name: 'draft-probe.docx',
        });
        return true;
      });
      check('草稿探针写入成功', seeded === true);

      await page.reload({ waitUntil: 'domcontentloaded' });
      let prompted = false;
      try {
        await page.waitForSelector('#docxDraftPrompt', { timeout: 12000 });
        prompted = true;
      } catch { prompted = false; }
      check('刷新后弹出“发现未保存的修改”', prompted);

      if (prompted) {
        await page.locator('#docxDraftPrompt button', { hasText: '恢复' }).click();
        await sleep(300);
        const restored = await page.evaluate(() => ({
          hasMark: JSON.stringify(window.__docxai.doc || {}).includes('DRAFT-MARK'),
          dirty: window.__docxai.dirty,
        }));
        check('点“恢复”后草稿内容回到编辑器', restored.hasMark, JSON.stringify(restored));
        check('恢复后文档标记为已修改', restored.dirty === true, JSON.stringify(restored));
      }

      // xlsx 的草稿也验证一次写入/读取
      await page.goto(`${BASE}/xlsx`, { waitUntil: 'domcontentloaded' });
      await page.waitForFunction(() => !!(window.__xlsx && window.__xlsx.draft), null, { timeout: 15000 });
      const xprobe = await page.evaluate(async () => {
        const value = { wb: { sheets: [] }, sheets: {}, savedAt: Date.now(), serverRev: 1, fileName: 'probe.xlsx' };
        await window.__xlsx.draft.put(value);
        return await window.__xlsx.draft.get();
      });
      check('xlsx 草稿写入 IndexedDB 并可读回',
        !!xprobe && xprobe.fileName === 'probe.xlsx',
        JSON.stringify(xprobe && xprobe.fileName));
      await page.evaluate(() => window.__xlsx.draft.clear());
    } catch (err) {
      check('草稿测试执行', false, err && err.stack ? err.stack : String(err));
    } finally {
      if (browser) await browser.close().catch(() => {});
    }
  }
}

let fatal = null;
try {
  await main();
} catch (err) {
  fatal = err;
} finally {
  await stopServer().catch(() => {});
  await restoreCorpus().catch((err) => console.error('还原 corpus 失败:', err));
  // 自建的临时会话目录收尾删掉；外部显式指定的目录不动。
  if (OWN_SESSION) await fsp.rm(SESSION, { recursive: true, force: true }).catch(() => {});
}

if (fatal) {
  fail += 1;
  console.log('FAIL  测试自身异常  -> ' + (fatal && fatal.stack ? fatal.stack : fatal));
}

console.log(`\nPERSIST: ${pass} PASS, ${fail} FAIL${fatal ? ' (fatal)' : ''}`);
if (fail) console.log('失败项：' + failures.join(', '));
process.exit(fail ? 1 : 0);
