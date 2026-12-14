// test/test-read-security.mjs — R8 复查：读接口安全回归。
//
// 覆盖：
//   1. Host 不是 127.0.0.1:<port> / localhost:<port> 的 /api/* 一律 403（DNS rebinding）
//   2. 跨站 Origin、Sec-Fetch-Site: cross-site 的读请求 403
//   3. GET /api/export 必须带 nonce（query 或同源 HttpOnly cookie），裸 GET 403
//   4. MCP 成功响应里的 path 只回 basename；409 不回 currentNonce
//   5. 响应/错误信息里不出现项目根或盘符绝对路径
//   6. docId 是 HMAC 指纹（16 位 hex），不再等于源字节 sha256 前 16 位
//
// 自己起一个临时端口的 server，不碰 7788。

import http from 'node:http';
import net from 'node:net';
import fs from 'node:fs';
import fsp from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import crypto from 'node:crypto';
import { spawn } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, '..');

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

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function freePort() {
  return new Promise((resolve, reject) => {
    const srv = net.createServer();
    srv.once('error', reject);
    srv.listen(0, '127.0.0.1', () => {
      const port = srv.address().port;
      srv.close(() => resolve(port));
    });
  });
}

// 手工发 HTTP：需要能伪造 Host / Origin / Sec-Fetch-Site 这些 fetch 不让改的头。
function httpReq(port, urlPath, { method = 'GET', headers = {}, body = null } = {}) {
  return new Promise((resolve, reject) => {
    const h = { ...headers };
    let payload = null;
    if (body != null) {
      payload = Buffer.isBuffer(body) ? body : Buffer.from(String(body));
      h['content-length'] = String(payload.length);
    }
    const req = http.request({
      host: '127.0.0.1',
      port,
      path: urlPath,
      method,
      headers: h,
    }, (res) => {
      const chunks = [];
      res.on('data', (c) => chunks.push(c));
      res.on('end', () => {
        const buf = Buffer.concat(chunks);
        resolve({
          status: res.statusCode,
          headers: res.headers,
          buf,
          text: buf.toString('utf8'),
        });
      });
    });
    req.on('error', reject);
    if (payload) req.write(payload);
    req.end();
  });
}

function postJson(port, urlPath, obj, headers = {}) {
  return httpReq(port, urlPath, {
    method: 'POST',
    headers: { 'content-type': 'application/json', ...headers },
    body: JSON.stringify(obj),
  });
}

function jsonOf(res) {
  try { return JSON.parse(res.text); } catch { return null; }
}

// 绝对路径检查：项目根、盘符路径（D:\ 或 D:/）都算泄露。
function leaksAbsolutePath(text) {
  const s = String(text == null ? '' : text);
  if (s.includes(ROOT)) return true;
  return /[A-Za-z]:[\\/]/.test(s);
}

async function waitHealth(port, child, stderrRef) {
  const deadline = Date.now() + 20000;
  while (Date.now() < deadline) {
    if (child.exitCode != null) {
      throw new Error(`server exited ${child.exitCode}: ${stderrRef.value}`);
    }
    try {
      const res = await httpReq(port, '/api/health');
      if (res.status === 200) {
        const body = jsonOf(res);
        if (body && body.ok === true) return;
      }
    } catch { /* 还没监听上，继续等 */ }
    await sleep(150);
  }
  throw new Error(`server not healthy: ${stderrRef.value}`);
}

let child = null;
let tmpDir = null;

async function main() {
  tmpDir = await fsp.mkdtemp(path.join(os.tmpdir(), 'docxai-readsec-'));
  const port = await freePort();
  const stderrRef = { value: '' };

  child = spawn(process.execPath, [path.join(ROOT, 'server', 'index.mjs')], {
    cwd: ROOT,
    env: {
      ...process.env,
      PORT: String(port),
      HOST: '127.0.0.1',
      DOCXAI_NO_OPEN: '1',
      DOCX_AI_MCP: '0',
      DOCXAI_SESSION_DIR: path.join(tmpDir, 'session'),
    },
    stdio: ['ignore', 'pipe', 'pipe'],
  });
  child.stderr.on('data', (c) => { stderrRef.value += c.toString('utf8'); });
  await waitHealth(port, child, stderrRef);

  // ---------------------------------------------------------------- 1. Host
  const evilHost = await httpReq(port, '/api/doc', { headers: { host: 'evil.com' } });
  check('Host: evil.com 的 GET /api/doc 被 403',
    evilHost.status === 403, `status=${evilHost.status}, body=${evilHost.text.slice(0, 120)}`);
  check('Host 拒绝响应不泄露绝对路径',
    !leaksAbsolutePath(evilHost.text), evilHost.text.slice(0, 200));

  const evilHostPort = await httpReq(port, '/api/doc', {
    headers: { host: `evil.com:${port}` },
  });
  check('Host: evil.com:<port> 也被 403',
    evilHostPort.status === 403, `status=${evilHostPort.status}`);

  // ---------------------------------------------------------------- 2. Origin
  const evilOrigin = await httpReq(port, '/api/doc', {
    headers: { origin: 'https://evil.example' },
  });
  check('跨站 Origin 的 GET /api/doc 被 403',
    evilOrigin.status === 403, `status=${evilOrigin.status}`);

  const crossSite = await httpReq(port, '/api/doc', {
    headers: { 'sec-fetch-site': 'cross-site' },
  });
  check('Sec-Fetch-Site: cross-site 的 GET /api/doc 被 403',
    crossSite.status === 403, `status=${crossSite.status}`);

  // ---------------------------------------------------------------- 3. 正常读
  const docRes = await httpReq(port, '/api/doc');
  const docBody = jsonOf(docRes);
  check('正常 Host 的 GET /api/doc 返回 200',
    docRes.status === 200 && !!docBody && docBody.ok !== false,
    `status=${docRes.status}`);
  check('GET /api/doc 响应不含绝对路径',
    !leaksAbsolutePath(docRes.text), docRes.text.slice(0, 240));

  const localhostRes = await httpReq(port, '/api/doc', {
    headers: { host: `localhost:${port}` },
  });
  check('Host: localhost:<port> 正常通过',
    localhostRes.status === 200, `status=${localhostRes.status}`);

  // ---------------------------------------------------------------- 4. docId
  const docId = docBody && docBody.doc && docBody.doc.docId;
  check('docId 是 16 位 hex',
    /^[0-9a-f]{16}$/.test(String(docId || '')), `docId=${docId}`);
  const sourceBytes = fs.readFileSync(path.join(ROOT, 'corpus', 'sample1.docx'));
  const contentHash16 = crypto.createHash('sha256').update(sourceBytes).digest('hex').slice(0, 16);
  check('docId 与源字节 sha256 前 16 位解耦（HMAC 指纹）',
    docId !== contentHash16, `docId=${docId}, sha256[:16]=${contentHash16}`);

  // ---------------------------------------------------------------- 5. export nonce
  const exportBare = await httpReq(port, '/api/export?type=docx');
  check('export 裸 GET（无 nonce / 无 cookie）被 403',
    exportBare.status === 403, `status=${exportBare.status}`);
  check('export 拒绝响应不泄露绝对路径',
    !leaksAbsolutePath(exportBare.text), exportBare.text.slice(0, 200));

  const exportBad = await httpReq(port, '/api/export?type=docx&nonce=deadbeefdeadbeef');
  check('export 错误 nonce 被 403',
    exportBad.status === 403, `status=${exportBad.status}`);

  const nonce = docBody && docBody.openNonce;
  check('GET /api/doc 返回 openNonce（给同源页面拿 nonce）',
    typeof nonce === 'string' && nonce.length > 0, `openNonce=${nonce}`);

  const exportOk = await httpReq(port,
    `/api/export?type=docx&nonce=${encodeURIComponent(String(nonce || ''))}`);
  check('export 带正确 ?nonce= 返回 200 且是 docx（PK 头）',
    exportOk.status === 200 && exportOk.buf.slice(0, 2).toString('latin1') === 'PK',
    `status=${exportOk.status}, head=${exportOk.buf.slice(0, 4).toString('hex')}`);

  // 前端不改也能下载：/api/doc 下发的 HttpOnly cookie 就是能力凭证。
  const setCookieRaw = docRes.headers['set-cookie'];
  const setCookie = Array.isArray(setCookieRaw) ? setCookieRaw.join('; ') : String(setCookieRaw || '');
  const cookieMatch = /docxai_nonce_docx=([^;]+)/.exec(setCookie);
  check('GET /api/doc 下发 HttpOnly + SameSite=Strict 的 nonce cookie',
    !!cookieMatch && /HttpOnly/i.test(setCookie) && /SameSite=Strict/i.test(setCookie),
    setCookie.slice(0, 160));

  if (cookieMatch) {
    const exportCookie = await httpReq(port, '/api/export?type=docx', {
      headers: { cookie: `docxai_nonce_docx=${cookieMatch[1]}` },
    });
    check('export 仅凭同源下发 cookie 也能下载（前端无需改）',
      exportCookie.status === 200, `status=${exportCookie.status}`);

    const forced = await httpReq(port, '/api/export?type=docx', {
      headers: {
        cookie: `docxai_nonce_docx=${cookieMatch[1]}`,
        'sec-fetch-site': 'cross-site',
      },
    });
    check('即使带 cookie，Sec-Fetch-Site: cross-site 的强制下载仍被 403',
      forced.status === 403, `status=${forced.status}`);
  }

  // ---------------------------------------------------------------- 6. MCP 脱敏
  const mcpOpen = await postJson(port, '/api/mcp', {
    name: 'doc_open', args: { path: 'corpus/sample1.docx' },
  });
  const mcpBody = jsonOf(mcpOpen);
  const openResult = mcpBody && mcpBody.result;
  check('POST /api/mcp doc_open 成功',
    mcpOpen.status === 200 && !!openResult, `status=${mcpOpen.status}`);
  check('MCP 成功响应 path 只回 basename',
    openResult && openResult.path === 'sample1.docx',
    `path=${openResult && openResult.path}`);
  check('MCP 成功响应不含绝对路径',
    !leaksAbsolutePath(mcpOpen.text), mcpOpen.text.slice(0, 240));

  // 越界路径：写接口的 403 行为保持，错误也不带绝对路径。
  const outside = await postJson(port, '/api/mcp', {
    name: 'doc_open', args: { path: '..\\..\\Windows\\win.ini' },
  });
  check('越界路径仍被 403（原有路径围栏不变）',
    outside.status === 403, `status=${outside.status}`);
  check('越界错误不泄露绝对路径',
    !leaksAbsolutePath(outside.text), outside.text.slice(0, 200));

  // ---------------------------------------------------------------- 7. 409 不带 currentNonce
  // doc 身份用刚才 /api/doc 拿到的模型；nonce 故意给旧值，触发 document-changed。
  const staleSave = await postJson(port, '/api/save', {
    doc: docBody.doc,
    baseNonce: 'deadbeefdeadbeef',
  });
  const staleBody = jsonOf(staleSave);
  check('旧 openNonce 保存返回 409',
    staleSave.status === 409, `status=${staleSave.status}`);
  check('409 响应不再回 currentNonce',
    !!staleBody && !('currentNonce' in staleBody),
    staleSave.text.slice(0, 200));
  check('409 响应不含绝对路径',
    !leaksAbsolutePath(staleSave.text), staleSave.text.slice(0, 200));

  // ---------------------------------------------------------------- 8. 错误擦路径
  const { scrubErrorMessage } = await import('../server/mcp.mjs');
  const dirty = `ENOENT: no such file or directory, open '${path.join(ROOT, 'corpus', 'nope.docx')}'`;
  const cleaned = scrubErrorMessage(dirty);
  check('scrubErrorMessage 去掉项目根与盘符绝对路径',
    !cleaned.includes(ROOT) && !/[A-Za-z]:[\\/]/.test(cleaned), cleaned);
}

main()
  .catch((err) => {
    fail += 1;
    console.log('FAIL  测试自身异常  -> ' + (err && err.stack ? err.stack : err));
  })
  .finally(async () => {
    if (child) {
      try { child.kill(); } catch { /* ignore */ }
    }
    if (tmpDir) {
      try { await fsp.rm(tmpDir, { recursive: true, force: true }); } catch { /* ignore */ }
    }
    console.log(`\n结果: ${pass} PASS, ${fail} FAIL`);
    process.exitCode = fail ? 1 : 0;
  });
