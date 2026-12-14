// test/test-mcp-safety.mjs — 第 4/5 轮安全收紧的永久回归（真实 stdio 子进程）。
// 覆盖：
//   1. 公式注入闸的零宽/控制字符归一化（P0 绕过已修）：NUL、ZWSP、VS16、
//      word-joiner、HYPERLINK 带空格 全部 INVALID_ARGUMENT，且 out.xlsx 字节不变
//   2. 正常公式 =SUM / 引号内 cmd| 放行；真实 HYPERLINK( 按当前契约也拒
//   3. rawValue:true 时注入公式可写入，且磁盘里确实是公式（不是文本）
//   4. 必填参数缺失 → INVALID_ARGUMENT，不得 saved:true
//   5. 参数类型错误（page:"0" / find:123 / text:123 / find:""）→ INVALID_ARGUMENT
//   6. 未知 id（afterBlockId / sheet）→ NOT_FOUND
//   7. 写合并格非锚点 → 错误信封带 cell / mergedRange / anchor
//   8. blockIds 语义：未知 id 不算 truncated，真块被 limit 裁才算
//   9. 零宽扩展集抽样：U+2060 / U+00AD / U+034F
//
// 自包含：自己 spawn server/mcp.mjs，DOCX_AI_PROXY=0，DOCXAI_SESSION_DIR 指向
// 临时目录。写盘目标固定是 corpus/out.xlsx（服务端硬编码），跑前备份、跑后还原。
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, '..');
const SERVER = path.join(ROOT, 'server', 'mcp.mjs');
const SAMPLE_XLSX = path.join(ROOT, 'corpus', 'sample1.xlsx');
const OUT_XLSX = path.join(ROOT, 'corpus', 'out.xlsx');

let pass = 0;
let fail = 0;
function check(name, fn) {
  try {
    fn();
    pass += 1;
    console.log(`PASS  ${name}`);
    return true;
  } catch (err) {
    fail += 1;
    console.log(`FAIL  ${name}  -> ${err && err.message ? err.message : err}`);
    return false;
  }
}
async function checkAsync(name, fn) {
  try {
    await fn();
    pass += 1;
    console.log(`PASS  ${name}`);
    return true;
  } catch (err) {
    fail += 1;
    console.log(`FAIL  ${name}  -> ${err && err.message ? err.message : err}`);
    return false;
  }
}

function startServer(env = {}) {
  const child = spawn(process.execPath, [SERVER], {
    cwd: ROOT,
    env: { ...process.env, DOCX_AI_PROXY: '0', ...env },
    stdio: ['pipe', 'pipe', 'pipe'],
  });
  const state = { badLines: [], stderr: '', waiters: new Map(), nextId: 1 };
  let buf = '';
  child.stdout.on('data', (chunk) => {
    buf += chunk.toString('utf8');
    for (;;) {
      const nl = buf.indexOf('\n');
      if (nl < 0) return;
      const line = buf.slice(0, nl).replace(/\r$/, '');
      buf = buf.slice(nl + 1);
      if (!line.trim()) continue;
      let msg;
      try { msg = JSON.parse(line); } catch { state.badLines.push(line); continue; }
      if (msg && msg.id != null && state.waiters.has(msg.id)) {
        const resolve = state.waiters.get(msg.id);
        state.waiters.delete(msg.id);
        resolve(msg);
      }
    }
  });
  child.stderr.on('data', (chunk) => { state.stderr += chunk.toString('utf8'); });

  const request = (method, params) => new Promise((resolve, reject) => {
    const id = state.nextId++;
    const timer = setTimeout(() => {
      state.waiters.delete(id);
      reject(new Error(`timeout: ${method} id=${id}`));
    }, 20000);
    state.waiters.set(id, (msg) => { clearTimeout(timer); resolve(msg); });
    child.stdin.write(`${JSON.stringify({ jsonrpc: '2.0', id, method, params })}\n`);
  });

  const tool = async (name, args = {}) => {
    const msg = await request('tools/call', { name, arguments: args });
    const result = msg.result || {};
    const text = result.content && result.content[0] ? result.content[0].text : undefined;
    let payload = null;
    try { payload = text == null ? null : JSON.parse(text); } catch { /* keep null */ }
    return { msg, isError: !!result.isError, text, payload, args };
  };

  const stop = () => new Promise((resolve) => {
    if (child.exitCode != null) return resolve();
    child.once('exit', resolve);
    try { child.stdin.end(); } catch { /* ignore */ }
    setTimeout(() => { try { child.kill(); } catch { /* ignore */ } }, 2000).unref();
  });

  return { child, state, request, tool, stop };
}

function sha256File(file) {
  if (!fs.existsSync(file)) return null;
  return crypto.createHash('sha256').update(fs.readFileSync(file)).digest('hex');
}

function colLetters(c) {
  let n = c + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}
const refOf = (r, c) => `${colLetters(c)}${r + 1}`;

function detail(res, expected) {
  return `input=${JSON.stringify(res.args)} expected=${expected} actual=${res.text}`;
}

async function expectCode(res, code, label) {
  await checkAsync(label, () => {
    assert.equal(res.isError, true, detail(res, `isError with code ${code}`));
    assert.ok(res.payload, `错误信封不是 JSON：${res.text}`);
    assert.equal(res.payload.code, code, detail(res, `code ${code}`));
  });
}

// ---------------------------------------------------------------------------
// 共享目标文件的备份（out.xlsx 由服务端硬编码，测试无法改落盘路径）
// ---------------------------------------------------------------------------
const sidecarFiles = [OUT_XLSX, `${OUT_XLSX}.bak`, `${OUT_XLSX}.meta.json`];
const saveDir = fs.mkdtempSync(path.join(os.tmpdir(), 't1-safety-out-'));
const saved = sidecarFiles.map((file) => {
  const existed = fs.existsSync(file);
  const copy = path.join(saveDir, path.basename(file));
  if (existed) fs.copyFileSync(file, copy);
  return { file, existed, copy };
});
const restoreOut = () => {
  for (const s of saved) {
    try {
      if (s.existed) fs.copyFileSync(s.copy, s.file);
      else if (fs.existsSync(s.file)) fs.unlinkSync(s.file);
    } catch { /* 尽力还原 */ }
  }
};

const sessionDir = fs.mkdtempSync(path.join(os.tmpdir(), 't1-safety-session-'));
const clients = [];

try {
  const local = startServer({ DOCXAI_SESSION_DIR: sessionDir });
  clients.push(local);
  await local.request('initialize', {
    protocolVersion: '2024-11-05',
    capabilities: {},
    clientInfo: { name: 'mcp-safety-test', version: '1.0.0' },
  });

  // ---------------------------------------------------------------- 夹具
  const docOpen = await local.tool('doc_open', { path: 'corpus/sample1.docx' });
  await checkAsync('doc_open sample1.docx 成功', () => {
    assert.equal(docOpen.isError, false, detail(docOpen, 'success'));
  });
  const firstBlocks = await local.tool('doc_read', { limit: 5 });
  await checkAsync('doc_read 拿到用于 blockIds 的真实块 id', () => {
    assert.equal(firstBlocks.isError, false, detail(firstBlocks, 'success'));
    assert.ok(firstBlocks.payload.blocks.length >= 2, firstBlocks.text);
  });
  const firstId = firstBlocks.payload && firstBlocks.payload.blocks[0]
    ? firstBlocks.payload.blocks[0].blockId : null;
  const secondId = firstBlocks.payload && firstBlocks.payload.blocks[1]
    ? firstBlocks.payload.blocks[1].blockId : null;

  const { readXlsx } = await import('../server/xlsx-read.mjs');
  const fixture = readXlsx(new Uint8Array(fs.readFileSync(SAMPLE_XLSX)));
  const fixtureSheets = [...fixture.sheets.values()];
  const sheet = fixtureSheets.find((s) => Array.isArray(s.merges) && s.merges.length) || fixtureSheets[0];
  const merge = sheet && Array.isArray(sheet.merges) ? sheet.merges[0] : null;
  await checkAsync('夹具 sample1.xlsx 含合并区（合并格断言的前提）', () => {
    assert.ok(merge, 'sample1.xlsx 没有合并区');
    assert.ok(merge.c2 > merge.c1 || merge.r2 > merge.r1, `合并区退化：${JSON.stringify(merge)}`);
  });
  // 合并区内、非左上角锚点的一格
  const nonAnchor = merge
    ? (merge.c2 > merge.c1 ? refOf(merge.r1, merge.c1 + 1) : refOf(merge.r1 + 1, merge.c1))
    : 'B1';
  const anchorRef = merge ? refOf(merge.r1, merge.c1) : 'A1';
  const mergeRange = merge ? `${refOf(merge.r1, merge.c1)}:${refOf(merge.r2, merge.c2)}` : null;

  const xlsxOpen = await local.tool('xlsx_open', { path: 'corpus/sample1.xlsx' });
  await checkAsync('xlsx_open sample1.xlsx 成功且工作表名与夹具一致', () => {
    assert.equal(xlsxOpen.isError, false, detail(xlsxOpen, 'success'));
    assert.deepEqual([...xlsxOpen.payload.names].sort(), fixtureSheets.map((s) => s.name).sort());
  });
  const sheetName = sheet.name;

  // 基线：此后所有「应被拒」的写入都不能改变 out.xlsx 字节
  const baselineSha = sha256File(OUT_XLSX);
  const expectDiskUnchanged = (label) => {
    const now = sha256File(OUT_XLSX);
    assert.equal(now, baselineSha,
      `${label}: corpus/out.xlsx 变化了（before=${baselineSha} after=${now}）`);
  };

  // ---------------------------------------------------------------- 1. 注入闸
  const injectPayloads = [
    { label: 'NUL 前缀 + cmd|', value: '\u0000=cmd|\' /C calc\'!A0' },
    { label: 'ZWSP(U+200B) 绕过', value: '=​cmd|\' /C calc\'!A0' },
    { label: 'VS16(U+FE0F) 插进 HYPERLINK', value: '=️HYPERLINK("http://x")' },
    { label: 'word-joiner(U+2060) 拆 DDE', value: '=D⁠DE("cmd")' },
    { label: 'HYPERLINK 与括号间加空格', value: '=HYPERLINK ("http://x")' },
    // 当前契约：真实 HYPERLINK 函数也按注入面拦（formulaScanText 去引号后仍命中 HYPERLINK(）
    { label: '真实 HYPERLINK 函数也拒（当前契约）', value: '=HYPERLINK("https://example.com")' },
  ];
  for (const p of injectPayloads) {
    // 每次都先重新打开，避免前面任何状态影响；打开不写盘
    await local.tool('xlsx_open', { path: 'corpus/sample1.xlsx' });
    const res = await local.tool('xlsx_write', { sheet: sheetName, cell: 'E14', value: p.value });
    await expectCode(res, 'INVALID_ARGUMENT', `注入闸拒绝：${p.label}`);
    await checkAsync(`注入闸拒绝后 out.xlsx 未变：${p.label}`, () => {
      assert.ok(res.payload && typeof res.payload.matched === 'string' && res.payload.matched,
        `错误信封缺 matched：${res.text}`);
      expectDiskUnchanged(p.label);
      assert.notEqual(res.payload.saved, true, `被拒却返回 saved:true：${res.text}`);
    });
  }

  for (const p of [
    { label: 'U+2060 word joiner', value: '=⁠cmd|\' /C calc\'!A0' },
    { label: 'U+00AD 软连字符', value: '=­DDE("cmd")' },
    { label: 'U+034F 组合字形连接符', value: '=͏HYPERLINK("http://x")' },
  ]) {
    const res = await local.tool('xlsx_write', { sheet: sheetName, cell: 'E14', value: p.value });
    await expectCode(res, 'INVALID_ARGUMENT', `零宽扩展集拒绝：${p.label}`);
    await checkAsync(`零宽扩展集拒绝后 out.xlsx 未变：${p.label}`, () => {
      expectDiskUnchanged(p.label);
    });
  }

  // 正常公式：放行（真正写盘，所以放在所有「未变」断言之后）
  const safeSum = await local.tool('xlsx_write', { sheet: sheetName, cell: 'E10', value: '=SUM(B1:B3)' });
  await checkAsync('正常公式 =SUM(B1:B3) 放行并 saved', () => {
    assert.equal(safeSum.isError, false, detail(safeSum, 'success'));
    assert.equal(safeSum.payload.saved, true, safeSum.text);
    assert.equal(safeSum.payload.formula, 'SUM(B1:B3)', safeSum.text);
  });
  const safeText = await local.tool('xlsx_write', { sheet: sheetName, cell: 'E11', value: '=TEXT(A1,"cmd|")' });
  await checkAsync('引号内 cmd|（=TEXT(A1,"cmd|")）放行并 saved', () => {
    assert.equal(safeText.isError, false, detail(safeText, 'success'));
    assert.equal(safeText.payload.saved, true, safeText.text);
    assert.equal(safeText.payload.formula, 'TEXT(A1,"cmd|")', safeText.text);
  });

  // rawValue:true：注入公式可写入，且磁盘里确实是公式
  const rawFormula = 'cmd|\' /C calc\'!A0';
  const rawWrite = await local.tool('xlsx_write', {
    sheet: sheetName, cell: 'E13', value: `=${rawFormula}`, rawValue: true,
  });
  await checkAsync('rawValue:true 时注入公式可写入', () => {
    assert.equal(rawWrite.isError, false, detail(rawWrite, 'success'));
    assert.equal(rawWrite.payload.saved, true, rawWrite.text);
    assert.equal(rawWrite.payload.formula, rawFormula, rawWrite.text);
  });
  await checkAsync('rawValue:true 写入后磁盘里确实是公式（不是文本）', () => {
    const disk = readXlsx(new Uint8Array(fs.readFileSync(OUT_XLSX)));
    const sh = [...disk.sheets.values()].find((s) => s.name === sheetName);
    assert.ok(sh, `磁盘上没有工作表 ${sheetName}`);
    const cell = sh.cells['12:4']; // E13
    assert.ok(cell, '磁盘上没有 E13');
    assert.equal(cell.f, rawFormula, `磁盘 cell.f=${JSON.stringify(cell.f)}`);
    assert.equal(cell.v, null, `公式格的缓存值应为 null，实际 ${JSON.stringify(cell.v)}`);
  });
  await checkAsync('放行的 SUM/TEXT 公式也确实落盘', () => {
    const disk = readXlsx(new Uint8Array(fs.readFileSync(OUT_XLSX)));
    const sh = [...disk.sheets.values()].find((s) => s.name === sheetName);
    assert.equal(sh.cells['9:4'] && sh.cells['9:4'].f, 'SUM(B1:B3)', 'E10 不是 SUM 公式');
    assert.equal(sh.cells['10:4'] && sh.cells['10:4'].f, 'TEXT(A1,"cmd|")', 'E11 不是 TEXT 公式');
  });

  // ---------------------------------------------------------------- 2. 必填参数
  const missingReplace = await local.tool('doc_replace_text', { find: 'MARKER' });
  await expectCode(missingReplace, 'INVALID_ARGUMENT', 'doc_replace_text 缺 replace → INVALID_ARGUMENT');
  await checkAsync('缺 replace 不得 saved:true', () => {
    assert.notEqual(missingReplace.payload && missingReplace.payload.saved, true, missingReplace.text);
  });

  const missingText = await local.tool('doc_insert_paragraph', { afterBlockId: 'b0' });
  await expectCode(missingText, 'INVALID_ARGUMENT', 'doc_insert_paragraph 缺 text → INVALID_ARGUMENT');
  await checkAsync('缺 text 不得 saved:true', () => {
    assert.notEqual(missingText.payload && missingText.payload.saved, true, missingText.text);
  });

  const missingSheet = await local.tool('xlsx_write', { cell: 'A14', value: 'x' });
  await expectCode(missingSheet, 'INVALID_ARGUMENT', 'xlsx_write 缺 sheet → INVALID_ARGUMENT');
  await checkAsync('缺 sheet 不得 saved:true', () => {
    assert.notEqual(missingSheet.payload && missingSheet.payload.saved, true, missingSheet.text);
  });

  // ---------------------------------------------------------------- 3. 类型
  const pageString = await local.tool('pdf_text', { page: '0' });
  await expectCode(pageString, 'INVALID_ARGUMENT', 'pdf_text page:"0" → INVALID_ARGUMENT');

  const findNumber = await local.tool('doc_replace_text', { find: 123, replace: 'x' });
  await expectCode(findNumber, 'INVALID_ARGUMENT', 'doc_replace_text find:123 → INVALID_ARGUMENT');

  const textNumber = await local.tool('doc_insert_paragraph', { afterBlockId: 'b0', text: 123 });
  await expectCode(textNumber, 'INVALID_ARGUMENT', 'doc_insert_paragraph text:123 → INVALID_ARGUMENT');

  const emptyFind = await local.tool('doc_replace_text', { find: '', replace: 'x' });
  await expectCode(emptyFind, 'INVALID_ARGUMENT', 'doc_replace_text find:"" → INVALID_ARGUMENT');

  // ---------------------------------------------------------------- 4. 未知 id
  const badAnchor = await local.tool('doc_insert_paragraph', { afterBlockId: 'bogus', text: 'x' });
  await expectCode(badAnchor, 'NOT_FOUND', 'afterBlockId:"bogus" → NOT_FOUND');

  const badSheet = await local.tool('xlsx_write', { sheet: 'nope', cell: 'A14', value: 'x' });
  await expectCode(badSheet, 'NOT_FOUND', 'sheet:"nope" → NOT_FOUND');
  await checkAsync('未知 sheet 错误信封回显 sheet', () => {
    assert.equal(badSheet.payload.sheet, 'nope', badSheet.text);
  });

  // ---------------------------------------------------------------- 5. 合并格结构化错误
  const mergeWrite = await local.tool('xlsx_write', { sheet: sheetName, cell: nonAnchor, value: 'PROBE' });
  await expectCode(mergeWrite, 'INVALID_ARGUMENT', `写合并格非锚点 ${nonAnchor} → INVALID_ARGUMENT`);
  await checkAsync('合并格错误带 cell/mergedRange/anchor 结构化字段', () => {
    const p = mergeWrite.payload;
    assert.ok(p, `错误信封不是 JSON：${mergeWrite.text}`);
    assert.equal(p.cell, nonAnchor, `cell=${p.cell}`);
    assert.equal(p.mergedRange, mergeRange, `mergedRange=${p.mergedRange}`);
    assert.equal(p.anchor, anchorRef, `anchor=${p.anchor}`);
    assert.notEqual(p.saved, true, `被拒却 saved:true：${mergeWrite.text}`);
  });

  // ---------------------------------------------------------------- 6. blockIds 语义
  const cutUnknown = await local.tool('doc_read', { blockIds: [firstId, 'bogus'], limit: 1 });
  await checkAsync('["真块","bogus"]+limit:1 → truncated:false、notFound:["bogus"]', () => {
    assert.equal(cutUnknown.isError, false, detail(cutUnknown, 'success'));
    assert.equal(cutUnknown.payload.returned, 1, cutUnknown.text);
    assert.equal(cutUnknown.payload.truncated, false, `truncated=${cutUnknown.payload.truncated}`);
    assert.deepEqual(cutUnknown.payload.notFound, ['bogus'], JSON.stringify(cutUnknown.payload.notFound));
  });

  const cutReal = await local.tool('doc_read', { blockIds: [firstId, secondId], limit: 1 });
  await checkAsync('两个真块 + limit:1 → truncated:true', () => {
    assert.equal(cutReal.isError, false, detail(cutReal, 'success'));
    assert.equal(cutReal.payload.returned, 1, cutReal.text);
    assert.equal(cutReal.payload.truncated, true, `truncated=${cutReal.payload.truncated}`);
    assert.deepEqual(cutReal.payload.notFound, [], JSON.stringify(cutReal.payload.notFound));
  });
} catch (err) {
  fail += 1;
  console.log('FAIL  测试自身异常  -> ' + (err && err.stack ? err.stack : err));
} finally {
  for (const c of clients) {
    try { await c.stop(); } catch { /* ignore */ }
  }
  restoreOut();
  try { fs.rmSync(sessionDir, { recursive: true, force: true }); } catch { /* ignore */ }
  try { fs.rmSync(saveDir, { recursive: true, force: true }); } catch { /* ignore */ }
}

console.log(`\n${pass} passed, ${fail} failed`);
process.exitCode = fail ? 1 : 0;
