// test/test-security.mjs — 安全回归。
// 覆盖：默认监听回环、越界路径被拒、ZIP 炸弹被拒、超限合并被拒、
//       非 JSON content-type 被拒、跨源 Origin 被拒、正常请求仍成功。
import fs from 'node:fs';
import net from 'node:net';
import os from 'node:os';
import path from 'node:path';
import zlib from 'node:zlib';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, '..');
const SAMPLE_XLSX = path.join(ROOT, 'corpus', 'sample1.xlsx');

let pass = 0;
let fail = 0;
function check(name, ok, detail) {
  if (ok) {
    pass += 1;
    console.log(`PASS  ${name}`);
  } else {
    fail += 1;
    console.log(`FAIL  ${name}${detail ? '  -> ' + detail : ''}`);
  }
  return !!ok;
}

async function freePort() {
  return new Promise((resolve, reject) => {
    const srv = net.createServer();
    srv.once('error', reject);
    srv.listen(0, '127.0.0.1', () => {
      const port = srv.address().port;
      srv.close(() => resolve(port));
    });
  });
}

// 手工拼一个单条目 ZIP：中央目录谎报 1KB，实际 deflate 流解压后是 64MB+。
// 这样能绕过“声明大小”预检，专门测 inflateRawSync 的 maxOutputLength 硬闸。
function buildBombZip() {
  const raw = zlib.deflateRawSync(Buffer.alloc(65 * 1024 * 1024, 0x41));
  const name = Buffer.from('bomb.bin', 'utf8');
  const declared = 1024;

  const local = Buffer.alloc(30);
  local.writeUInt32LE(0x04034b50, 0);
  local.writeUInt16LE(20, 4);
  local.writeUInt16LE(0x800, 6);
  local.writeUInt16LE(8, 8);
  local.writeUInt16LE(0, 10);
  local.writeUInt16LE(0, 12);
  local.writeUInt32LE(0, 14);
  local.writeUInt32LE(raw.length, 18);
  local.writeUInt32LE(declared, 22);
  local.writeUInt16LE(name.length, 26);
  local.writeUInt16LE(0, 28);

  const central = Buffer.alloc(46);
  central.writeUInt32LE(0x02014b50, 0);
  central.writeUInt16LE(20, 4);
  central.writeUInt16LE(20, 6);
  central.writeUInt16LE(0x800, 8);
  central.writeUInt16LE(8, 10);
  central.writeUInt16LE(0, 12);
  central.writeUInt16LE(0, 14);
  central.writeUInt32LE(0, 16);
  central.writeUInt32LE(raw.length, 20);
  central.writeUInt32LE(declared, 24);
  central.writeUInt16LE(name.length, 28);
  central.writeUInt16LE(0, 30);
  central.writeUInt16LE(0, 32);
  central.writeUInt16LE(0, 34);
  central.writeUInt16LE(0, 36);
  central.writeUInt32LE(0, 38);
  central.writeUInt32LE(0, 42);

  const localBlob = Buffer.concat([local, name, raw]);
  const centralBlob = Buffer.concat([central, name]);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(1, 8);
  eocd.writeUInt16LE(1, 10);
  eocd.writeUInt32LE(centralBlob.length, 12);
  eocd.writeUInt32LE(localBlob.length, 16);

  return Buffer.concat([localBlob, centralBlob, eocd]);
}

const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'docx-ai-sec-'));
const outsideFile = path.join(tmpDir, 'outside.docx');
fs.writeFileSync(outsideFile, Buffer.from('outside the project root'));

const port = await freePort();
process.env.DOCX_AI_MCP = '0';
process.env.PORT = String(port);
// 会话目录隔离：mcp.mjs import 时就定下 SESSION_DIR，必须在 import 之前设，
// 否则单独跑本套件会写 corpus/.session（tmpDir 收尾时整棵删掉）。
process.env.DOCXAI_SESSION_DIR = path.join(tmpDir, 'session');
// 不设 HOST，验证默认值就是回环地址。
delete process.env.HOST;

const mcp = await import('../server/mcp.mjs');
const { unzip, zip } = await import('../server/zip.mjs');
const { readXlsx } = await import('../server/xlsx-read.mjs');
const { writeXlsx } = await import('../server/xlsx-write.mjs');
const { server } = await import('../server/index.mjs');
if (!server.listening) await new Promise((r) => server.once('listening', r));
const base = `http://127.0.0.1:${port}`;

function postJson(url, obj, extraHeaders = {}) {
  return fetch(url, {
    method: 'POST',
    headers: { 'content-type': 'application/json', ...extraHeaders },
    body: JSON.stringify(obj),
  }).then(async (res) => {
    let body = null;
    try { body = await res.json(); } catch { /* ignore */ }
    return { status: res.status, body };
  });
}

try {
  // ---------------------------------------------------------------- 1. 监听地址
  const addr = server.address();
  check('默认只监听 127.0.0.1（不是 0.0.0.0）',
    !!addr && addr.address === '127.0.0.1', JSON.stringify(addr));

  // ---------------------------------------------------------------- 2. 越界路径
  for (const tool of ['doc_open', 'xlsx_open', 'pdf_open']) {
    let err = null;
    try { await mcp.callTool(tool, { path: outsideFile }); } catch (e) { err = e; }
    check(`${tool} 越界绝对路径被拒`, !!err && err.statusCode === 403
      && /outside project root/.test(err.message), err ? err.message : 'no error');
  }

  let relOk = null;
  try { relOk = await mcp.callTool('doc_open', { path: 'corpus/sample1.docx' }); } catch (e) { relOk = e; }
  check('相对路径按项目根解析且正常打开',
    !!relOk && typeof relOk.docId === 'string', relOk && relOk.message);

  const outsideHttp = await postJson(`${base}/api/mcp`, { name: 'doc_open', args: { path: outsideFile } });
  check('HTTP 越界路径返回 403', outsideHttp.status === 403, JSON.stringify(outsideHttp));
  check('错误响应不泄露原始 message/路径',
    !!outsideHttp.body && outsideHttp.body.error === '无权限访问该路径', JSON.stringify(outsideHttp.body));

  // ---------------------------------------------------------------- 3. ZIP 炸弹
  let zipErr = null;
  try { unzip(buildBombZip()); } catch (e) { zipErr = e; }
  check('ZIP 炸弹被拒（解压输出上限）',
    !!zipErr && /zip bomb|too large|exceeds/i.test(zipErr.message),
    zipErr ? zipErr.message : 'no error');

  const normalZip = unzip(zip({ 'a.txt': new Uint8Array(Buffer.from('hello')) }));
  check('正常 ZIP 仍可解压', normalZip.get('a.txt').toString() === 'hello');

  // ---------------------------------------------------------------- 4. 合并区边界
  const orig = readXlsx(new Uint8Array(fs.readFileSync(SAMPLE_XLSX)));
  const sheetId = [...orig.sheets.keys()][0];
  function tryMerge(merges) {
    const wb = structuredClone(orig.wb);
    const sheets = new Map();
    for (const [id, sh] of orig.sheets) sheets.set(id, structuredClone(sh));
    sheets.get(sheetId).merges = merges;
    try {
      writeXlsx(orig, wb, sheets);
      return null;
    } catch (e) {
      return e;
    }
  }

  const areaErr = tryMerge([{ r1: 0, c1: 0, r2: 1048575, c2: 16383 }]);
  check('单次合并面积 > 1,000,000 格被拒（400）', !!areaErr
    && areaErr.statusCode === 400 && /merge range too large/.test(areaErr.message),
    areaErr ? areaErr.message : 'no error');

  const boundsErr = tryMerge([{ r1: 0, c1: 0, r2: 1048576, c2: 0 }]);
  check('合并行号越出 Excel 上限被拒（400）', !!boundsErr
    && boundsErr.statusCode === 400 && /outside Excel bounds/.test(boundsErr.message),
    boundsErr ? boundsErr.message : 'no error');

  const api = await fetch(`${base}/api/xlsx`).then((r) => r.json());
  const apiSheetId = Object.keys(api.sheets)[0];
  const mergeHttp = await postJson(`${base}/api/xlsx/save`, {
    sheets: { [apiSheetId]: { merges: [{ r1: 0, c1: 0, r2: 1048575, c2: 16383 }] } },
  });
  check('超限合并走 HTTP 返回 400', mergeHttp.status === 400, JSON.stringify(mergeHttp));

  // ---------------------------------------------------------------- 5. content-type
  for (const ep of ['/api/save', '/api/xlsx/save', '/api/mcp']) {
    const res = await fetch(base + ep, {
      method: 'POST',
      headers: { 'content-type': 'text/plain' },
      body: '{}',
    });
    check(`非 JSON content-type 被拒 ${ep}`, res.status === 415, `status=${res.status}`);
  }
  const formRes = await fetch(`${base}/api/save`, {
    method: 'POST',
    headers: { 'content-type': 'application/x-www-form-urlencoded' },
    body: 'a=1',
  });
  check('表单 content-type 同样被拒 415', formRes.status === 415, `status=${formRes.status}`);

  // ---------------------------------------------------------------- 6. Origin
  const evil = await postJson(`${base}/api/mcp`, { name: 'doc_outline' },
    { origin: 'http://evil.example' });
  check('跨源 Origin 被拒（403）',
    evil.status === 403 && !!evil.body && evil.body.error === '无权限访问该路径', JSON.stringify(evil));

  // 端口回退后，别的端口上的 Origin 不能被放行（那可能是另一个实例）。
  const otherPort = port === 7788 ? 7790 : 7788;
  const ok127 = await postJson(`${base}/api/mcp`, { name: 'doc_outline' },
    { origin: `http://127.0.0.1:${port}` });
  check('允许的 Origin（本实例端口）放行',
    ok127.status === 200 && !!ok127.body && ok127.body.ok === true, JSON.stringify(ok127));

  const okLocal = await postJson(`${base}/api/mcp`, { name: 'doc_outline' },
    { origin: `http://localhost:${port}` });
  check('允许的 Origin localhost（本实例端口）放行',
    okLocal.status === 200 && !!okLocal.body && okLocal.body.ok === true, JSON.stringify(okLocal));

  const wrongPort = await postJson(`${base}/api/mcp`, { name: 'doc_outline' },
    { origin: `http://127.0.0.1:${otherPort}` });
  check('非本实例端口的 Origin 被拒（403）',
    wrongPort.status === 403, JSON.stringify(wrongPort));

  const noOrigin = await postJson(`${base}/api/mcp`, { name: 'doc_outline' });
  check('不带 Origin（curl）放行',
    noOrigin.status === 200 && !!noOrigin.body && noOrigin.body.ok === true, JSON.stringify(noOrigin));

  // ---------------------------------------------------------------- 7. 正常请求
  const health = await fetch(`${base}/api/health`);
  check('GET /api/health 正常', health.status === 200, `status=${health.status}`);

  await mcp.callTool('doc_open', { path: 'corpus/sample1.docx' });
  const docOut = path.join(tmpDir, 'http-out.docx');
  mcp.getState().outPath = docOut;
  const saveOk = await postJson(`${base}/api/save`, {});
  check('正常 POST /api/save 成功（JSON、无 Origin）',
    saveOk.status === 200 && !!saveOk.body && saveOk.body.ok === true && fs.existsSync(docOut),
    JSON.stringify(saveOk));

  await mcp.callTool('xlsx_open', { path: 'corpus/sample1.xlsx' });
  const xlsxOut = path.join(tmpDir, 'http-out.xlsx');
  mcp.getXlsxState().outPath = xlsxOut;
  const xlsxOk = await postJson(`${base}/api/xlsx/save`, {});
  check('正常 POST /api/xlsx/save 成功',
    xlsxOk.status === 200 && !!xlsxOk.body && xlsxOk.body.ok === true && fs.existsSync(xlsxOut),
    JSON.stringify(xlsxOk));
} catch (err) {
  fail += 1;
  console.log('FAIL  测试自身异常  -> ' + (err && err.stack ? err.stack : err));
} finally {
  try {
    if (typeof server.closeAllConnections === 'function') server.closeAllConnections();
    await new Promise((resolve) => server.close(resolve));
  } catch { /* ignore */ }
  try { fs.rmSync(tmpDir, { recursive: true, force: true }); } catch { /* ignore */ }
}

console.log(`\nSECURITY: ${pass} PASS, ${fail} FAIL`);
process.exit(fail ? 1 : 0);
