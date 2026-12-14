#!/usr/bin/env node
// docx-ai/test/e2e-conflict.mjs — 多标签 nonce / 409 冲突端到端。
//
// 场景：
//   1) 两个标签同时打开 /docx，基线 nonce 一致，保存时都带 baseNonce/baseRev。
//   2) B 先弄脏（脏标签不会自动同步别人的广播）。
//   3) A 保存成功 -> rev +1；B 收到广播但保持自己的修改。
//   4) B 再保存 -> 409 reason=conflict，界面提示「内容已被其他标签修改」。
//   5) 点「强制覆盖」-> force:true 重发，保存成功。
//   6) 服务端换文档（openNonce 变化）后 B 再保存 -> 409 reason=document-changed，
//      界面提示「文档已被其他标签或会话替换，请重新加载」，点重新加载能刷新。
//
// 运行：node test/e2e-conflict.mjs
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

// 等 #status 文案匹配。返回是否匹配，不直接记 FAIL，方便调用方组合断言。
async function waitStatus(page, re) {
  try {
    await page.waitForFunction(
      (src) => new RegExp(src).test((document.getElementById('status') || {}).textContent || ''),
      re.source,
      { timeout: T },
    );
    return true;
  } catch {
    return false;
  }
}

async function apiOpen(type, file) {
  const bytes = await fs.readFile(path.join(CORPUS, file));
  const res = await fetch(`${BASE}/api/open`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ type, name: file, dataBase64: bytes.toString('base64') }),
  });
  if (!res.ok) throw new Error(`POST /api/open ${file} -> HTTP ${res.status}`);
  return res.json().catch(() => ({}));
}

// 让一个标签变脏。优先走 Editor.insertText（同步触发 onChange），
// 失败时退回键盘输入。返回最终是否 dirty。
async function makeDirty(page, label) {
  const inserted = await page.evaluate(() => {
    const ed = window.__docxai && window.__docxai.editor;
    if (!ed) return false;
    try { if (ed._textarea) ed._textarea.focus({ preventScroll: true }); } catch { /* ignore */ }
    try { return !!ed.insertText('X'); } catch { return false; }
  });
  if (!inserted) {
    await page.keyboard.type('X');
  }
  try {
    await page.waitForFunction(() => !!(window.__docxai && window.__docxai.dirty), null, { timeout: T });
    return true;
  } catch (err) {
    ok(false, `${label} 能进入脏状态`, err && err.message ? err.message : String(err));
    return false;
  }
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
  const context = await browser.newContext({ viewport: VIEWPORT });
  const pageA = await context.newPage();
  const pageB = await context.newPage();

  const pageErrors = [];
  for (const [tag, page] of [['A', pageA], ['B', pageB]]) {
    page.on('pageerror', (e) => pageErrors.push(`${tag} pageerror: ${e.message}`));
    page.on('console', (m) => {
      if (m.type() !== 'error') return;
      const text = m.text();
      // 本测试故意制造 409：Chromium 会把非 2xx 响应记成 console error，
      // 这是预期噪声，不算页面 JS 报错。
      if (/Failed to load resource.*409|409 \(Conflict\)/.test(text)) return;
      pageErrors.push(`${tag} console: ${text}`);
    });
  }

  console.log('=== docx-ai 多标签 nonce / 409 冲突 E2E ===');
  console.log(`目标 ${BASE}`);

  try {
    // 服务端重置成已知文档，两个标签从同一份 nonce/rev 出发。
    await apiOpen('docx', 'sample1.docx');

    for (const [tag, page] of [['A', pageA], ['B', pageB]]) {
      await page.goto(`${BASE}/docx`, { waitUntil: 'domcontentloaded' });
      await waitReady(page, () => !!(window.__docxai && window.__docxai.editor), `${tag} 页编辑器就绪`);
    }

    const nonceA = await pageA.evaluate(() => window.__docxai.baseNonce);
    const nonceB = await pageB.evaluate(() => window.__docxai.baseNonce);
    ok(typeof nonceA === 'string' && nonceA.length >= 8, 'A 页拿到 baseNonce', String(nonceA));
    ok(typeof nonceB === 'string' && nonceB.length >= 8, 'B 页拿到 baseNonce', String(nonceB));
    ok(nonceA === nonceB, '两个标签的 baseNonce 一致（同一份文档）', `${nonceA} vs ${nonceB}`);

    // ---------------------------------------------------------- 冲突 / 强制覆盖
    const bDirty = await makeDirty(pageB, 'B');
    ok(bDirty && await pageB.evaluate(() => window.__docxai.dirty) === true,
      'B 页变脏（后续广播不会自动覆盖它）');

    const aRevBefore = await pageA.evaluate(() => window.__docxai.baseRev);
    await pageA.evaluate(() => window.__docxai.save());
    ok(await waitStatus(pageA, /已保存|已存服务器/), 'A 保存成功',
      await pageA.evaluate(() => (document.getElementById('status') || {}).textContent || ''));
    const aRevAfter = await pageA.evaluate(() => window.__docxai.baseRev);
    ok(aRevAfter === aRevBefore + 1, 'A 保存后 baseRev 递增', `${aRevBefore} -> ${aRevAfter}`);
    ok(await pageA.evaluate(() => window.__docxai.baseNonce) === nonceA,
      'A 保存后 baseNonce 未变（同一份文档）');

    // B 脏，所以广播只提示，不自动 reload。
    const gotBroadcast = await waitStatus(pageB, /其他标签已保存/);
    ok(gotBroadcast, 'B 收到 A 的保存广播并提示（未自动覆盖脏内容）',
      await pageB.evaluate(() => (document.getElementById('status') || {}).textContent || ''));
    ok(await pageB.evaluate(() => window.__docxai.dirty) === true,
      '广播后 B 的修改仍然保留（dirty 仍为 true）');

    // B 拿旧 baseRev 保存 -> 409 conflict。
    await pageB.evaluate(() => window.__docxai.save());
    await pageB.waitForSelector('#docxConflict', { timeout: T });
    const conflictText = await pageB.evaluate(() =>
      (document.getElementById('docxConflict') || {}).textContent || '');
    ok(/内容已被其他标签修改/.test(conflictText),
      'B 保存收到 409 并提示「内容已被其他标签修改」', conflictText.slice(0, 160));
    ok(await pageB.evaluate(() => window.__docxai.dirty) === true,
      '冲突提示后 B 的修改没有丢（仍为脏）');
    ok(await pageB.evaluate(() => window.__docxai.baseRev) === aRevBefore,
      '冲突后 B 仍持有旧 baseRev（未被悄悄改掉）');

    // 点「强制覆盖」-> force:true，保存成功。
    await pageB.locator('#docxConflict button').filter({ hasText: '强制覆盖' }).click();
    ok(await waitStatus(pageB, /已保存|已存服务器/), '点「强制覆盖」后 B 保存成功',
      await pageB.evaluate(() => (document.getElementById('status') || {}).textContent || ''));
    const bRevAfter = await pageB.evaluate(() => window.__docxai.baseRev);
    ok(bRevAfter === aRevAfter + 1, '强制覆盖后 baseRev 继续递增', `${aRevAfter} -> ${bRevAfter}`);
    ok(await pageB.evaluate(() => window.__docxai.dirty) === false, '强制覆盖后 B 转为干净');
    ok(await pageB.evaluate(() => !document.getElementById('docxConflict')),
      '强制覆盖成功后冲突横幅消失');

    // ------------------------------------------------- document-changed 分支
    // 服务端换文档 -> openNonce 变了；B 手里的 nonce 已过期。
    await apiOpen('docx', 'sample-list.docx');
    await pageB.evaluate(() => window.__docxai.save());
    await pageB.waitForSelector('#docxConflict', { timeout: T });
    const changedText = await pageB.evaluate(() =>
      (document.getElementById('docxConflict') || {}).textContent || '');
    ok(/文档已被其他标签或会话替换/.test(changedText),
      '换文档后 B 保存收到 409 并提示「文档已被其他标签或会话替换，请重新加载」',
      changedText.slice(0, 180));

    // 点「重新加载」-> 刷新后拿到新文档的新 nonce。
    await Promise.all([
      pageB.waitForEvent('load', { timeout: T }),
      pageB.locator('#docxConflict button').filter({ hasText: '重新加载' }).click(),
    ]);
    await waitReady(pageB, () => !!(window.__docxai && window.__docxai.editor), '重新加载后 B 编辑器就绪');
    const nonceAfterReload = await pageB.evaluate(() => window.__docxai.baseNonce);
    ok(typeof nonceAfterReload === 'string' && nonceAfterReload !== nonceA,
      '重新加载后 B 拿到新文档的 baseNonce', `${nonceA} -> ${nonceAfterReload}`);

    ok(pageErrors.length === 0, '页面没有 JS 报错', pageErrors.join(' | ').slice(0, 500));
  } finally {
    // 把服务端内存恢复成样例文件，别给后面的测试留一份被改过的文档。
    try { await apiOpen('docx', 'sample1.docx'); } catch { /* ignore */ }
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
