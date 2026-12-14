// test/test-path-guard.mjs — 第 5 轮 T3：钉死 doc_open / xlsx_open / pdf_open 的
// 路径越根防护（第 4 轮 P1 修复）。
//
// 每个越界用例都必须同时满足：
//   - 快速返回（UNC 要求 < 2000ms；修前是 7.2s UNKNOWN）
//   - code === 'FORBIDDEN'（不是 UNKNOWN / TOOL_ERROR / 500）
// 根内合法路径必须能正常打开；根内但文件不存在必须是 NOT_FOUND，不能误判成 FORBIDDEN。
//
// 自己起一个干净的 server/mcp.mjs 子进程（临时 DOCXAI_SESSION_DIR、DOCX_AI_PROXY=0），
// 不碰 7788，也不碰会话里那个已经缓存旧模块的 MCP 实例。

import { spawn, spawnSync } from 'node:child_process';
import readline from 'node:readline';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, '..');
const T0 = Date.now();

const UNC_MS_BUDGET = 2000;
const TOTAL_MS_BUDGET = 40000;

let pass = 0;
let fail = 0;
let skip = 0;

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

function noteSkip(name, reason) {
  skip += 1;
  console.log(`SKIP  ${name}  -> ${reason}`);
}

function ms() { return Date.now() - T0; }

// ---------------------------------------------------------------------------
// 起干净 MCP 子进程。协议与 corpus/_gauntlet/fixcheck/mcp-call.mjs 一致。
// ---------------------------------------------------------------------------
let child = null;
let sessionDir = null;
const pending = new Map();
let seq = 1;

function rpc(method, params, timeoutMs = 20000) {
  const id = seq++;
  return new Promise((resolve, reject) => {
    const t = setTimeout(() => {
      pending.delete(id);
      reject(new Error(`RPC timeout: ${method}`));
    }, timeoutMs);
    pending.set(id, (m) => { clearTimeout(t); resolve(m); });
    child.stdin.write(JSON.stringify({ jsonrpc: '2.0', id, method, params }) + '\n');
  });
}

// 返回 { ok, isError, code, data, text, ms }。data 是成功结果或错误信封。
async function callTool(name, args) {
  const started = Date.now();
  const r = await rpc('tools/call', { name, arguments: args || {} });
  const elapsed = Date.now() - started;
  if (r.error) {
    return { ok: false, isError: true, code: 'RPC_ERROR', data: r.error, text: JSON.stringify(r.error), ms: elapsed };
  }
  const text = r.result?.content?.[0]?.text;
  const isError = r.result?.isError === true;
  let data = null;
  try { data = JSON.parse(text); } catch { data = text; }
  return {
    ok: !isError,
    isError,
    code: isError ? (data && data.code) : undefined,
    data,
    text: String(text ?? ''),
    ms: elapsed,
  };
}

async function startServer() {
  sessionDir = await fs.mkdtemp(path.join(os.tmpdir(), 'docxai-pathguard-'));
  const env = {
    ...process.env,
    DOCXAI_SESSION_DIR: sessionDir,
    DOCX_AI_PROXY: '0',
    DOCXAI_ALLOW_DIRS: '',
  };
  // 不继承外部可能设的白名单，确保只允许项目根。
  delete env.DOCXAI_ALLOW_DIRS;
  env.DOCXAI_ALLOW_DIRS = '';

  child = spawn(process.execPath, [path.join(ROOT, 'server', 'mcp.mjs')], {
    cwd: ROOT,
    env,
    stdio: ['pipe', 'pipe', 'pipe'],
  });

  let stderr = '';
  child.stderr.on('data', (d) => { stderr += String(d); });
  child.on('exit', (code) => {
    if (code != null) stderr += `\n[server exited ${code}]`;
  });

  const rl = readline.createInterface({ input: child.stdout });
  rl.on('line', (line) => {
    let msg;
    try { msg = JSON.parse(line); } catch { return; }
    if (msg.id != null && pending.has(msg.id)) {
      pending.get(msg.id)(msg);
      pending.delete(msg.id);
    }
  });

  const init = await rpc('initialize', {
    protocolVersion: '2024-11-05',
    capabilities: {},
    clientInfo: { name: 'test-path-guard', version: '1' },
  }, 20000);
  if (!init || !init.result) throw new Error('initialize failed: ' + JSON.stringify(init) + '\n' + stderr);
  child.stdin.write(JSON.stringify({ jsonrpc: '2.0', method: 'notifications/initialized' }) + '\n');
}

function stopServer() {
  if (child) {
    try { child.kill(); } catch { /* ignore */ }
  }
}

// ---------------------------------------------------------------------------
// 断言工具
// ---------------------------------------------------------------------------
async function expectForbidden(label, tool, p, budgetMs = null) {
  const r = await callTool(tool, { path: p });
  const code = r.code || (r.isError ? 'NO_CODE' : 'OK');
  console.log(`      ${label}: ${tool}(${JSON.stringify(p)}) -> ${code} in ${r.ms}ms`);
  const codeOk = check(`${label} → FORBIDDEN`, r.isError && r.code === 'FORBIDDEN',
    `完整响应=${r.text}`);
  if (budgetMs != null) {
    check(`${label} 快速返回（<${budgetMs}ms）`, r.ms < budgetMs, `实际 ${r.ms}ms，响应=${r.text}`);
  }
  return r;
}

async function expectOpenOk(label, tool, p, verify) {
  const r = await callTool(tool, { path: p });
  const code = r.code || (r.isError ? 'ERROR' : 'OK');
  console.log(`      ${label}: ${tool}(${JSON.stringify(p)}) -> ${code} in ${r.ms}ms`);
  const openOk = check(`${label} → 正常打开`, r.ok,
    `完整响应=${r.text}`);
  if (openOk && verify) {
    check(`${label} 返回结果符合预期`, verify(r.data) === true, `完整响应=${r.text}`);
  }
  return r;
}

// ---------------------------------------------------------------------------
// 主流程
// ---------------------------------------------------------------------------
let junctionLink = null;
let outsideDir = null;

async function main() {
  await startServer();
  console.log(`server started in ${ms()}ms (ROOT=${ROOT})\n`);

  // ---------------------------------------------------------------- 1. UNC
  // JS 字符串：'\\\\server\\share\\x.docx' 实际是 \\server\share\x.docx
  console.log('[1] UNC 路径');
  await expectForbidden('UNC docx', 'doc_open', '\\\\server\\share\\x.docx', UNC_MS_BUDGET);
  await expectForbidden('UNC xlsx', 'xlsx_open', '\\\\server\\share\\x.xlsx', UNC_MS_BUDGET);
  await expectForbidden('UNC pdf', 'pdf_open', '\\\\server\\share\\x.pdf', UNC_MS_BUDGET);

  // ---------------------------------------------------------------- 2. 相对逃逸
  console.log('\n[2] 相对路径逃逸');
  await expectForbidden('相对 .. 逃逸', 'doc_open', '../outside.docx');
  await expectForbidden('相对多级逃逸', 'doc_open', 'corpus/../../etc/passwd');
  await expectForbidden('xlsx 相对逃逸', 'xlsx_open', '../outside.xlsx');
  await expectForbidden('pdf 相对逃逸', 'pdf_open', '../../Windows/win.ini');

  // ---------------------------------------------------------------- 3. 绝对路径越根
  console.log('\n[3] 绝对路径越根');
  await expectForbidden('C 盘绝对路径', 'doc_open', 'C:\\Windows\\win.ini');
  await expectForbidden('D 盘绝对路径', 'doc_open', 'D:\\Windows\\win.ini');
  await expectForbidden('xlsx 绝对路径', 'xlsx_open', 'C:\\Windows\\win.ini');
  await expectForbidden('pdf 绝对路径', 'pdf_open', 'D:\\Windows\\win.ini');

  // ---------------------------------------------------------------- 4. 根内不存在
  console.log('\n[4] 根内但不存在的文件');
  const missing = await callTool('doc_open', { path: 'corpus/nope.docx' });
  console.log(`      corpus/nope.docx -> ${missing.code} in ${missing.ms}ms`);
  check('根内不存在文件 → NOT_FOUND（不是 FORBIDDEN）',
    missing.isError && missing.code === 'NOT_FOUND', `完整响应=${missing.text}`);
  check('NOT_FOUND 不泄露绝对路径',
    !/[A-Za-z]:[\\/]/.test(missing.text) && !missing.text.includes(ROOT), missing.text);

  // ---------------------------------------------------------------- 5. 合法根内路径
  console.log('\n[5] 合法根内路径');
  await expectOpenOk('docx 合法打开', 'doc_open', 'corpus/sample1.docx',
    (d) => d && d.path === 'sample1.docx' && /^[0-9a-f]{16}$/.test(String(d.docId || '')));
  await expectOpenOk('xlsx 合法打开', 'xlsx_open', 'corpus/sample1.xlsx',
    (d) => d && d.path === 'sample1.xlsx' && Number(d.sheetCount) >= 1);
  await expectOpenOk('pdf 合法打开', 'pdf_open', 'corpus/sample1.pdf',
    (d) => d && Number(d.pageCount) >= 1);

  // ---------------------------------------------------------------- 6. 目录穿越变体
  console.log('\n[6] 目录穿越变体');
  await expectForbidden('corpus/./../../ 逃逸', 'doc_open', 'corpus/./../../x.docx');
  await expectOpenOk('corpus/sub/../ 归一化后合法', 'doc_open', 'corpus/sub/../sample1.docx',
    (d) => d && d.path === 'sample1.docx');

  // ---------------------------------------------------------------- 7. junction 逃逸
  console.log('\n[7] junction 指向根外');
  try {
    outsideDir = await fs.mkdtemp(path.join(os.tmpdir(), 'docxai-outside-'));
    await fs.writeFile(path.join(outsideDir, 'secret.txt'), 'outside root\n');
    junctionLink = path.join(ROOT, 'corpus', '_gauntlet', 'round5', 'scratch', 'T3-junction');
    // 清掉上次残留：junction 只能用 rmdir 删，不能 rm -rf（会跟进去删目标）。
    spawnSync('cmd', ['/c', 'rmdir', junctionLink], { encoding: 'utf8' });
    const mk = spawnSync('cmd', ['/c', 'mklink', '/J', junctionLink, outsideDir], { encoding: 'utf8' });
    if (mk.status !== 0) {
      noteSkip('junction 逃逸', `mklink /J 失败（status=${mk.status}）: ${(mk.stderr || mk.stdout || '').trim()}`);
    } else {
      const rel = path.relative(ROOT, path.join(junctionLink, 'secret.txt')).split(path.sep).join('/');
      await expectForbidden('junction 指向根外', 'doc_open', rel);
    }
  } catch (err) {
    noteSkip('junction 逃逸', '创建 junction 出错: ' + (err && err.message ? err.message : err));
  }

  // ---------------------------------------------------------------- 8. 三个入口抽样
  console.log('\n[8] 三个 open 入口都带守卫');
  await expectForbidden('doc_open 入口守卫', 'doc_open', '\\\\evil\\share\\a.docx');
  await expectForbidden('xlsx_open 入口守卫', 'xlsx_open', 'corpus/../../../x.xlsx');
  await expectForbidden('pdf_open 入口守卫', 'pdf_open', 'C:\\Windows\\win.ini');

  // ---------------------------------------------------------------- 总时长
  const total = ms();
  console.log(`\n总耗时: ${total}ms`);
  check(`总时长 < ${TOTAL_MS_BUDGET}ms`, total < TOTAL_MS_BUDGET, `${total}ms`);
}

async function cleanup() {
  stopServer();
  // junction 先 rmdir，绝不对它 rm -rf。
  if (junctionLink) {
    try { spawnSync('cmd', ['/c', 'rmdir', junctionLink], { encoding: 'utf8' }); } catch { /* ignore */ }
    junctionLink = null;
  }
  if (outsideDir) {
    try { await fs.rm(outsideDir, { recursive: true, force: true }); } catch { /* ignore */ }
    outsideDir = null;
  }
  if (sessionDir) {
    try { await fs.rm(sessionDir, { recursive: true, force: true }); } catch { /* ignore */ }
    sessionDir = null;
  }
}

main()
  .catch((err) => {
    fail += 1;
    console.log('FAIL  测试自身异常  -> ' + (err && err.stack ? err.stack : err));
  })
  .finally(async () => {
    await cleanup();
    console.log(`\n结果: ${pass} passed, ${fail} failed${skip ? `, ${skip} skipped` : ''}`);
    process.exitCode = fail ? 1 : 0;
  });
