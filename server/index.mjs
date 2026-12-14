// server/index.mjs — 纯 node:http 服务，端口 7788（可用 PORT 环境变量覆盖）。
//
// PAGE
// GET  /            -> web/index.html（文档 / 表格 / PDF 入口）
// GET  /docx        -> web/docx.html
// GET  /xlsx        -> web/xlsx.html
// GET  /pdf         -> web/pdf.html
//
// DOCX API
// GET  /api/health  -> { ok:true }
// GET  /api/doc     -> { doc, layoutInput }
// POST /api/save    -> { doc } => { ok:true, bytes, path }
// POST /api/mcp     -> { name, args } => { ok:true, result }（给独立 MCP 进程代理用）
//
// XLSX API
// GET  /api/xlsx       -> { ok:true, wb, sheets: { id: Sheet } }
// POST /api/xlsx/save  -> { wb, sheets } => 写 corpus/out.xlsx
//
// PDF API
// POST /api/pdf/open        -> { dataBase64, name } 打开上传的 PDF，存进 pdfState
// GET  /api/pdf/file        -> 当前 PDF（上传过就是上传的那份，否则 sample1.pdf）
// GET  /api/pdf/info        -> { pageCount, textChars, scanned, pages:[{index,width,height,chars}] }
// GET  /api/pdf/text?page=n -> { page, text }（0 基）
//
// 静态资源：/app.mjs /layout.mjs /render.mjs /editor.mjs /xlsx-*.mjs /pdf-app.mjs
// 以及 /core/*.mjs、/vendor/*（pdf.js 等）。
//
// 文档 / 表格 / PDF 状态都来自 mcp.mjs 里的进程内单例：HTTP 与内嵌 MCP 共用同一份内存。

import http from 'node:http';
import zlib from 'node:zlib';
import { spawn } from 'node:child_process';
import fs from 'node:fs/promises';
import path from 'node:path';
import {
  ROOT,
  getState,
  getXlsxState,
  openDocument,
  saveDocument,
  callTool,
  startStdio,
  apiXlsx,
  xlsxRows,
  saveXlsx,
  pdfInfo,
  pdfText,
  pdfFile,
  openPdfBytes,
  openDocxBytes,
  openXlsxBytes,
  newDocxDocument,
  newXlsxWorkbook,
  exportDocx,
  exportXlsx,
  MAX_OPEN_BYTES,
  restoreSession,
  cleanupTempFiles,
  scrubErrorMessage,
} from './mcp.mjs';
import { countDocStats } from '../core/model.mjs';

const PORT = Number(process.env.PORT) || 7788;
// 默认只监听回环，别把没有鉴权的写接口暴露到局域网/公网。要对外可用 HOST=0.0.0.0。
const HOST = process.env.HOST || '127.0.0.1';
// 4.5MB 工作簿整表 JSON 能到 60MB+，32MB 上限会把正常保存打死。
// 默认抬到 128MB；DOCXAI_BODY_LIMIT（字节）给测试传小值用。
const BODY_LIMIT = (() => {
  const v = Number(process.env.DOCXAI_BODY_LIMIT);
  return Number.isFinite(v) && v > 0 ? v : 128 * 1024 * 1024;
})();
const STARTED_AT = new Date().toISOString();

// 版本号给 /api/health 和排障用，读不到就退回 package.json 的约定值。
let VERSION = '0.0.0';
try {
  const pkg = JSON.parse(await fs.readFile(path.join(ROOT, 'package.json'), 'utf8'));
  if (pkg && pkg.version) VERSION = String(pkg.version);
} catch { /* ignore: 缺 package.json 不影响服务 */ }

// ---------------------------------------------------------------------------
// PDF 首开预热。
//
// pdfjs 的 legacy build 是懒加载：pdf.mjs 顶层只有 ~2ms，真正的成本在第一次
// getDocument 时才付——动态 import pdf.worker.mjs、搭 fake worker、初始化字体/
// cMap 支持。冷进程解析哪怕一页也要多花 ~90~120ms（实测 sample1.pdf：首次
// 122ms，第二次 35ms），正好压在 test-pdf-large「打开 < 400ms」的线上。
// 启动时先把这份固定成本付掉，第一个真实请求就只剩解析本身的增量。
//
// 约束：异步、不阻塞 listen；预热失败只 warn，不影响服务启动。
// 预热用 readPdf 直接解析，不碰 mcp.mjs 的 pdfState（不能被一次启动预热
// 覆盖掉用户已上传的 PDF）。
// ---------------------------------------------------------------------------
let pdfWarmupPromise = null;

// 兜底用的 1 页最小 PDF（sample1.pdf 读不到时才用）。内容含一段 Helvetica
// 文本，能把字体处理路径也一并走一遍；偏移量按实际字节串算，不写死。
function minimalWarmupPdf() {
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Contents 4 0 R '
      + '/Resources << /Font << /F1 5 0 R >> >> >>',
    null, // 4 0 obj：内容流，长度按 stream 实际字节数填
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
  ];
  const stream = 'BT /F1 12 Tf 20 100 Td (docx-ai pdf warmup) Tj ET';
  objects[3] = `<< /Length ${stream.length} >>\nstream\n${stream}\nendstream`;
  let out = '%PDF-1.4\n';
  const offsets = [];
  objects.forEach((body, i) => {
    offsets.push(out.length);
    out += `${i + 1} 0 obj\n${body}\nendobj\n`;
  });
  const xref = out.length;
  out += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`;
  for (const off of offsets) out += `${String(off).padStart(10, '0')} 00000 n \n`;
  out += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\n`
    + `startxref\n${xref}\n%%EOF\n`;
  return Buffer.from(out, 'latin1');
}

async function warmupPdfBytes() {
  try {
    const raw = await fs.readFile(path.join(ROOT, 'corpus', 'sample1.pdf'));
    if (raw.length) return new Uint8Array(raw);
  } catch { /* 读不到就用内存里拼的最小 PDF */ }
  return new Uint8Array(minimalWarmupPdf());
}

function warmPdfjs() {
  if (pdfWarmupPromise) return pdfWarmupPromise;
  pdfWarmupPromise = (async () => {
    const t0 = Date.now();
    // stdio(MCP) 模式下 stdout 是 JSON-RPC 帧：pdf.js first-parse 会往
    // console.log 打 Warning（缺 @napi-rs/canvas 等）。预热可能早于
    // startStdio 的改道，这里先兜一层，保证启动预热不污染协议流。
    // 不还原：startStdio 之后会覆盖成等价实现，HTTP 模式不会进这里。
    if (embedMcp) {
      console.log = (...args) => {
        const text = args.map((v) => (typeof v === 'string' ? v : String(v))).join(' ');
        process.stderr.write(text + '\n');
      };
    }
    try {
      const { readPdf } = await import('./pdf-read.mjs');
      const parsed = await readPdf(await warmupPdfBytes());
      const pages = parsed && Array.isArray(parsed.pages) ? parsed.pages.length : 0;
      process.stderr.write(`[startup] pdfjs warmup ok (${pages} page(s), ${Date.now() - t0}ms)\n`);
    } catch (err) {
      // 预热只是性能优化，失败不影响任何 API；留一行 warn 方便排障。
      process.stderr.write(`[startup] pdfjs warmup failed: ${err && err.message ? err.message : err}\n`);
    }
  })();
  return pdfWarmupPromise;
}

// 第一个 PDF 请求等预热收尾再往下走：正常情况下预热早已完成（await 已 resolve
// 的 promise 开销接近 0）；万一请求来得比预热早，也只等剩余的那点时间，不会
// 出现「预热和首请求各付一遍」的重复开销。warmPdfjs 内部吞异常，不会 reject。
async function awaitPdfWarmup() {
  if (!pdfWarmupPromise) return;
  await pdfWarmupPromise;
}

// 写接口的 CSRF 闸：带 Origin 的请求必须来自本机页面；curl 这类不带
// Origin 的放行。content-type 必须是 application/json，挡住跨站表单/文本请求。
// 端口可能因为 EADDRINUSE 回退，所以允许列表在请求时按实际端口动态判断；
// 7788 是默认端口，保留是为了兼容已有的固定写法。
let boundPort = PORT;
function originAllowed(origin) {
  const value = String(origin || '');
  if (!value) return true;
  return value === `http://127.0.0.1:${boundPort}`
    || value === `http://localhost:${boundPort}`
    || value === 'http://127.0.0.1:7788'
    || value === 'http://localhost:7788';
}

// 读接口的 Host/Origin 闸。写接口另有 assertWriteRequest（CSRF + JSON）。
// - Host 必须是本机回环 + 实际监听端口：挡住 DNS rebinding（Host 仍是 evil.com）。
// - Sec-Fetch-Site: cross-site 直接拒，浏览器侧的跨站读取/强制下载到此为止。
// - 带 Origin 时必须是同源页面（保留 7788 兼容已有测试/旧标签）。
function assertReadRequest(req) {
  const host = String(req.headers.host || '').trim().toLowerCase();
  const okHost = host === `127.0.0.1:${boundPort}` || host === `localhost:${boundPort}`;
  if (!okHost) throw httpError(403, 'host not allowed');
  const site = String(req.headers['sec-fetch-site'] || '').trim().toLowerCase();
  if (site === 'cross-site') throw httpError(403, 'cross-site request blocked');
  const origin = req.headers.origin;
  if (origin && !originAllowed(origin)) throw httpError(403, 'origin not allowed');
}

// 下载 nonce 的能力 cookie：export 必须带 ?nonce= 或带上这里下发的 HttpOnly
// cookie。前端（web/）不改也能下载：打开/上传文档的同源响应会刷新 cookie；
// 跨站页面既拿不到 cookie，SameSite=Strict 也不会替它带上。
const NONCE_COOKIES = { docx: 'docxai_nonce_docx', xlsx: 'docxai_nonce_xlsx' };
function setNonceCookie(res, type, nonce) {
  const name = NONCE_COOKIES[type];
  if (!name || !nonce) return;
  const value = `${name}=${nonce}; Path=/; HttpOnly; SameSite=Strict`;
  const prev = res.getHeader('set-cookie');
  const next = prev == null ? [value] : (Array.isArray(prev) ? [...prev, value] : [prev, value]);
  res.setHeader('set-cookie', next);
}
function cookieValue(header, name) {
  for (const part of String(header || '').split(';')) {
    const eq = part.indexOf('=');
    if (eq < 0) continue;
    if (part.slice(0, eq).trim() === name) return part.slice(eq + 1).trim();
  }
  return null;
}
function exportNonceOk(req, url, type) {
  const expected = type === 'docx' ? getState().openNonce : getXlsxState().openNonce;
  if (!expected) return false;
  const given = url.searchParams.get('nonce');
  if (given != null) return given === expected;
  return cookieValue(req.headers.cookie, NONCE_COOKIES[type]) === expected;
}

const MIME = {
  '.html': 'text/html; charset=utf-8',
  '.htm': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.mjs': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.map': 'application/json; charset=utf-8',
  '.txt': 'text/plain; charset=utf-8',
  '.md': 'text/markdown; charset=utf-8',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.ico': 'image/x-icon',
  '.woff': 'font/woff',
  '.woff2': 'font/woff2',
  '.ttf': 'font/ttf',
  '.otf': 'font/otf',
  '.pfb': 'application/octet-stream',
  '.bcmap': 'application/octet-stream',
  '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  '.pdf': 'application/pdf',
  '.zip': 'application/zip',
};

// 根路径显式映射。浏览器里模块的相对 import 会落到 /font.mjs、/units.mjs 这类
// 根路径，所以这里必须一一对上。
const STATIC_MAP = new Map([
  ['/', 'web/index.html'],
  ['/index.html', 'web/index.html'],
  ['/docx', 'web/docx.html'],
  ['/docx.html', 'web/docx.html'],
  ['/xlsx', 'web/xlsx.html'],
  ['/xlsx.html', 'web/xlsx.html'],
  ['/pdf', 'web/pdf.html'],
  ['/pdf.html', 'web/pdf.html'],
  ['/app.mjs', 'web/app.mjs'],
  ['/layout.mjs', 'web/layout.mjs'],
  ['/render.mjs', 'web/render.mjs'],
  ['/editor.mjs', 'web/editor.mjs'],
  ['/xlsx-app.mjs', 'web/xlsx-app.mjs'],
  ['/xlsx-view.mjs', 'web/xlsx-view.mjs'],
  ['/pdf-app.mjs', 'web/pdf-app.mjs'],
  ['/font.mjs', 'core/font.mjs'],
  ['/units.mjs', 'core/units.mjs'],
  ['/model.mjs', 'core/model.mjs'],
]);

function mimeFor(file) {
  return MIME[path.extname(file).toLowerCase()] || 'application/octet-stream';
}

function isInside(root, abs) {
  const rel = path.relative(root, abs);
  return !!rel && !rel.startsWith('..') && !path.isAbsolute(rel);
}

function resolveStatic(pathname) {
  let p;
  try {
    p = decodeURIComponent(pathname);
  } catch {
    return null;
  }
  if (STATIC_MAP.has(p)) {
    const abs = path.join(ROOT, STATIC_MAP.get(p));
    return isInside(ROOT, abs) ? abs : null;
  }
  // /vendor/*：pdf.js 的 build/legacy/standard_fonts/cmaps 都是嵌套路径，
  // 统一从 vendor/ 根下解析。注意拒绝 ..、空段和反斜杠，别让人拿 URL 穿越目录。
  if (p.startsWith('/vendor/')) {
    const rel = p.slice('/vendor/'.length);
    if (!rel || rel.includes('\0') || rel.includes('\\')) return null;
    const segs = rel.split('/');
    if (segs.some((seg) => seg === '..' || seg === '')) return null;
    const base = path.join(ROOT, 'vendor');
    const abs = path.resolve(base, rel);
    return isInside(base, abs) ? abs : null;
  }
  // 允许直接取 web/、core/ 下的文件（例如某个模块 import '../core/units.mjs'）。
  if (/^\/(?:web|core)\/[A-Za-z0-9._-]+$/.test(p)) {
    const abs = path.resolve(ROOT, p.slice(1));
    return isInside(ROOT, abs) ? abs : null;
  }
  return null;
}

function sendJson(res, status, obj) {
  const data = Buffer.from(JSON.stringify(obj), 'utf8');
  // 1MB+ 的工作表 JSON gzip 后只有一成左右；按 Accept-Encoding 协商。
  // res.req 是 Node 自带的请求引用，不用把所有调用点都改一遍。
  const req = res.req;
  const accept = req && req.headers ? String(req.headers['accept-encoding'] || '') : '';
  const useGzip = data.length > 1024 && /\bgzip\b/i.test(accept);
  const body = useGzip ? zlib.gzipSync(data) : data;
  const headers = {
    'content-type': 'application/json; charset=utf-8',
    'content-length': body.length,
    'cache-control': 'no-store',
    vary: 'accept-encoding',
  };
  if (useGzip) headers['content-encoding'] = 'gzip';
  res.writeHead(status, headers);
  res.end(body);
}

function httpError(statusCode, message, extra) {
  const err = new Error(message);
  err.statusCode = statusCode;
  if (extra && typeof extra === 'object') Object.assign(err, extra);
  return err;
}

function assertWriteRequest(req) {
  const rawCt = req.headers['content-type'];
  const mime = rawCt ? String(rawCt).split(';', 1)[0].trim().toLowerCase() : '';
  if (mime !== 'application/json') {
    throw httpError(415, 'content-type must be application/json');
  }
  const origin = req.headers.origin;
  if (origin && !originAllowed(origin)) {
    throw httpError(403, 'origin not allowed');
  }
}

// 对外只给人话；原始 message（可能带路径/堆栈）只写 stderr。
function publicErrorMessage(status) {
  switch (status) {
    case 400: return '参数不对';
    case 403: return '无权限访问该路径';
    case 404: return '找不到';
    case 405: return '方法不允许';
    case 409: return '版本冲突';
    case 413: return '文件太大';
    case 415: return '需要 JSON';
    default: return status >= 400 && status < 500 ? '请求有误' : '服务内部错误';
  }
}

// scrubErrorMessage 只认反斜杠盘符；客户端传 D:/... 或 UNC 时再补一层。
function scrubPublicMessage(message) {
  const BS = String.fromCharCode(92);
  let out = scrubErrorMessage(message);
  out = out.split(ROOT.split(BS).join('/') + '/').join('');
  const isWord = (c) => /[A-Za-z0-9_]/.test(c);
  let res = '';
  let i = 0;
  while (i < out.length) {
    const drive = i + 2 < out.length && /[A-Za-z]/.test(out[i])
      && out[i + 1] === ':' && (out[i + 2] === '/' || out[i + 2] === BS)
      && (i === 0 || !isWord(out[i - 1]));
    const unc = out[i] === BS && out[i + 1] === BS;
    if (!drive && !unc) { res += out[i]; i += 1; continue; }
    let j = i;
    while (j < out.length) {
      const c = out[j];
      if (c === String.fromCharCode(39) || c === '"' || c.charCodeAt(0) <= 32) break;
      j += 1;
    }
    const token = out.slice(i, j);
    const parts = token.split('/').join(BS).split(BS).filter(Boolean);
    res += parts.length ? parts[parts.length - 1] : token;
    i = j;
  }
  return res;
}

async function readJson(req) {
  const chunks = [];
  let size = 0;
  let tooLarge = false;
  // 超限时不能在流中途 throw：for-await 的 return() 会 destroy 请求流，
  // 客户端只看到 RST，收不到我们写回的 413。这里继续排空整个请求体，
  // 循环正常结束后再统一抛错（socket 还活着，413 才发得出去）。
  await new Promise((resolve, reject) => {
    req.on('data', (chunk) => {
      size += chunk.length;
      if (size > BODY_LIMIT) {
        if (!tooLarge) {
          tooLarge = true;
          chunks.length = 0; // 丢掉已缓存的半截 body
          req.resume();      // 显式排空剩余字节，别 destroy
        }
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', resolve);
    req.on('error', reject);
    req.on('aborted', () => reject(httpError(400, 'request aborted')));
  });
  if (tooLarge) {
    throw httpError(413, `request body too large (limit ${BODY_LIMIT} bytes)`);
  }
  if (!size) return {};
  const text = Buffer.concat(chunks).toString('utf8').trim();
  if (!text) return {};
  try {
    return JSON.parse(text);
  } catch {
    throw httpError(400, 'invalid JSON body');
  }
}

async function ensureLoaded() {
  const s = getState();
  // 重启后优先恢复上传文档的 orig + 模型快照；没有会话才回落 sample1。
  if (!s.doc) await restoreSession();
  if (!s.doc) await openDocument();
  return s;
}

// 上传体：base64（允许带 data: URL 前缀）。解码后上限 20MB，超了 413。
function decodeUploadBase64(raw) {
  if (typeof raw !== 'string' || !raw.trim()) throw httpError(400, 'dataBase64 is required');
  let b64 = raw.trim();
  const dataUrl = /^data:[^,]*;base64,([\s\S]*)$/i.exec(b64);
  if (dataUrl) b64 = dataUrl[1];
  b64 = b64.replace(/\s+/g, '');
  if (!b64 || b64.length % 4 === 1 || !/^[A-Za-z0-9+/]*={0,2}$/.test(b64)) {
    throw httpError(400, 'invalid base64');
  }
  const bytes = Buffer.from(b64, 'base64');
  if (!bytes.length) throw httpError(400, 'empty payload');
  if (bytes.length > MAX_OPEN_BYTES) throw httpError(413, 'payload too large');
  return new Uint8Array(bytes.buffer, bytes.byteOffset, bytes.byteLength);
}

// 409 document-changed 的统一补齐。saveDocument / saveXlsx 的 nonce 分支只挂
// reason；前端要 currentRev/currentDocId 才能判断「服务端现在是哪一份」。
// docx 用 docId；xlsx 没有 docId 概念，用本次打开的 openNonce（GET /api/xlsx
// 已经下发给客户端，可直接比对是否需要重开）。
function conflictIdentity(kind) {
  if (kind === 'xlsx') {
    const st = getXlsxState();
    return { currentRev: st.serverRev, currentDocId: st.openNonce || null };
  }
  const st = getState();
  return { currentRev: st.serverRev, currentDocId: st.doc ? st.doc.docId : null };
}

function enrichDocumentChanged(err, kind) {
  if (!err || err.statusCode !== 409 || err.reason !== 'document-changed') return err;
  const id = conflictIdentity(kind);
  if (err.currentRev == null) err.currentRev = id.currentRev;
  if (err.currentDocId == null) err.currentDocId = id.currentDocId;
  return err;
}

// doc_* 工具改的是 docx 单例，xlsx_* 改工作簿；PDF 不会 409。
function toolStateKind(name) {
  return String(name || '').startsWith('xlsx') ? 'xlsx' : 'doc';
}

// "r:c"（契约）或 "A1"（兼容 xlsx-write 的宽松写法）→ 0 基坐标。
function parseSheetCellKey(key) {
  const s = String(key == null ? '' : key).trim();
  const rc = /^(\d+):(\d+)$/.exec(s);
  if (rc) return { r: Number(rc[1]), c: Number(rc[2]) };
  const a1 = /^\$?([A-Za-z]+)\$?(\d+)$/.exec(s);
  if (!a1) return null;
  let c = 0;
  for (const ch of a1[1].toUpperCase()) {
    const code = ch.charCodeAt(0) - 64;
    if (code < 1 || code > 26) return null;
    c = c * 26 + code;
  }
  return { r: Number(a1[2]) - 1, c: c - 1 };
}

function sheetColLetters(c) {
  let n = Number(c) + 1;
  let s = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function sheetCellRef(r, c) {
  return sheetColLetters(c) + (Number(r) + 1);
}

function sheetMergeRef(m) {
  return `${sheetCellRef(m.r1, m.c1)}:${sheetCellRef(m.r2, m.c2)}`;
}

function sameCellPayload(a, b) {
  if (a === b) return true;
  if (!a || !b || typeof a !== 'object' || typeof b !== 'object') return false;
  return a.v === b.v && a.f === b.f && a.s === b.s && a.t === b.t;
}

// /api/xlsx/save 直接吃整张 sheet；xlsx-write 落盘时会把合并区非锚点格
// （coveredCells）整段跳过，过去 HTTP 保存是 200 但值静默消失。这里在写盘前
// 按与 MCP xlsx_write 相同的语义拒绝：INVALID_ARGUMENT + cell/mergedRange/anchor。
// 只算「提交值与当前模型不同」的格，避免老会话里已有的覆盖格导致整表存不了。
function assertNoCoveredCellWrites(incomingSheets, currentSheets) {
  if (!incomingSheets || typeof incomingSheets !== 'object') return;
  for (const [id, incoming] of Object.entries(incomingSheets)) {
    if (!incoming || typeof incoming !== 'object') continue;
    const cells = incoming.cells;
    if (!cells || typeof cells !== 'object') continue;
    const current = currentSheets && typeof currentSheets.get === 'function'
      ? currentSheets.get(id)
      : null;
    const merges = Array.isArray(incoming.merges)
      ? incoming.merges
      : (current && Array.isArray(current.merges) ? current.merges : []);
    if (!merges.length) continue;

    const incomingByPos = new Map();
    for (const key of Object.keys(cells)) {
      const pos = parseSheetCellKey(key);
      if (pos) incomingByPos.set(`${pos.r}:${pos.c}`, key);
    }
    if (!incomingByPos.size) continue;

    // 枚举合并区覆盖格的上限与 xlsx-write 的 MAX_COVERED_CELLS 同量级；
    // 超限的畸形合并区交给 xlsx-write 自己报错，别在这里先跑十亿次循环。
    let enumerated = 0;
    for (const raw of merges) {
      if (!raw || typeof raw !== 'object') continue;
      const m = {
        r1: Math.floor(Number(raw.r1)),
        c1: Math.floor(Number(raw.c1)),
        r2: Math.floor(Number(raw.r2)),
        c2: Math.floor(Number(raw.c2)),
      };
      if (![m.r1, m.c1, m.r2, m.c2].every(Number.isFinite)) continue;
      if (m.r1 < 0 || m.c1 < 0 || m.r2 < m.r1 || m.c2 < m.c1) continue;
      const area = (m.r2 - m.r1 + 1) * (m.c2 - m.c1 + 1);
      if (enumerated + area > 1000000) return;
      enumerated += area;
      for (let r = m.r1; r <= m.r2; r += 1) {
        for (let c = m.c1; c <= m.c2; c += 1) {
          if (r === m.r1 && c === m.c1) continue; // 锚点可写
          const posKey = `${r}:${c}`;
          const incomingKey = incomingByPos.get(posKey);
          if (incomingKey == null) continue;
          const before = current && current.cells ? current.cells[posKey] : undefined;
          if (sameCellPayload(cells[incomingKey], before)) continue;
          const cell = sheetCellRef(r, c);
          const mergedRange = sheetMergeRef(m);
          const anchor = sheetCellRef(m.r1, m.c1);
          throw httpError(400,
            `${cell} 属于合并单元格区域 ${mergedRange}，写入会被丢弃；请写左上角格 ${anchor}`,
            { code: 'INVALID_ARGUMENT', cell, mergedRange, anchor });
        }
      }
    }
  }
}

function contentDisposition(name, fallback) {
  const safe = String(name == null ? '' : name)
    .replace(/[\\/\r\n"]/g, '_')
    .trim() || fallback;
  const ascii = safe.replace(/[^\x20-\x7e]/g, '_') || fallback;
  return `attachment; filename="${ascii}"; filename*=UTF-8''${encodeURIComponent(safe)}`;
}

function sendBytes(res, status, bytes, headers) {
  const body = Buffer.isBuffer(bytes) ? bytes : Buffer.from(bytes);
  res.writeHead(status, {
    ...headers,
    'content-length': body.length,
    'cache-control': 'no-store',
  });
  res.end(body);
}

async function serveFile(req, res, abs) {
  let stat;
  try {
    stat = await fs.stat(abs);
  } catch {
    return false;
  }
  if (!stat.isFile()) return false;
  const data = await fs.readFile(abs);
  res.writeHead(200, {
    // pdf.worker 这类 .mjs 必须是 text/javascript，否则浏览器 module worker 会拒绝。
    'content-type': mimeFor(abs),
    'content-length': data.length,
    'cache-control': 'no-store',
  });
  if (req.method === 'HEAD') {
    res.end();
    return true;
  }
  res.end(data);
  return true;
}

async function servePdf(req, res) {
  // 当前打开的是哪一份就返回哪一份：上传过的 PDF 存在进程内 pdfState 里，
  // 没打开过才由 pdfFile() 回落 corpus/sample1.pdf。
  const file = await pdfFile();
  const data = Buffer.isBuffer(file.bytes) ? file.bytes : Buffer.from(file.bytes);
  const name = file.name || 'sample1.pdf';
  res.writeHead(200, {
    'content-type': 'application/pdf',
    'content-length': data.length,
    'content-disposition': contentDisposition(name, 'sample1.pdf').replace('attachment', 'inline'),
    'cache-control': 'no-store',
  });
  if (req.method === 'HEAD') {
    res.end();
    return;
  }
  res.end(data);
}

async function handle(req, res) {
  const url = new URL(req.url || '/', `http://${req.headers.host || 'localhost'}`);
  const { pathname } = url;

  // 所有 /api/* 先过读闸：Host/Origin/Sec-Fetch-Site。写接口后面还有 CSRF 闸。
  if (pathname === '/api' || pathname.startsWith('/api/')) assertReadRequest(req);

  // ---------------------------------------------------------------- DOCX
  if (req.method === 'GET' && pathname === '/api/health') {
    return sendJson(res, 200, {
      ok: true,
      pid: process.pid,
      startedAt: STARTED_AT,
      version: VERSION,
    });
  }

  if (req.method === 'GET' && pathname === '/api/doc') {
    const s = await ensureLoaded();
    setNonceCookie(res, 'docx', s.openNonce);
    // 契约要求 { doc, layoutInput }；layoutInput 就是布局引擎的输入文档。
    // serverRev/lastSaveAt 给多标签并发与草稿恢复判断用。
    return sendJson(res, 200, {
      doc: s.doc,
      layoutInput: s.doc,
      name: s.fileName || 'sample1.docx',
      serverRev: s.serverRev,
      openNonce: s.openNonce,
      lastSaveAt: s.lastSaveAt,
    });
  }

  if (req.method === 'POST' && pathname === '/api/open') {
    assertWriteRequest(req);
    const body = await readJson(req);
    const type = body && body.type;
    if (type !== 'docx' && type !== 'xlsx') {
      throw httpError(400, 'body.type must be docx or xlsx');
    }
    const bytes = decodeUploadBase64(body.dataBase64);
    const result = type === 'docx'
      ? await openDocxBytes(bytes, body.name)
      : await openXlsxBytes(bytes, body.name);
    setNonceCookie(res, type, (type === 'docx' ? getState() : getXlsxState()).openNonce);
    return sendJson(res, 200, { ok: true, ...result });
  }

  if (req.method === 'POST' && pathname === '/api/new') {
    assertWriteRequest(req);
    const body = await readJson(req);
    const type = body && body.type;
    if (type !== 'docx' && type !== 'xlsx') {
      throw httpError(400, 'body.type must be docx or xlsx');
    }
    const result = type === 'docx'
      ? await newDocxDocument()
      : await newXlsxWorkbook();
    setNonceCookie(res, type, (type === 'docx' ? getState() : getXlsxState()).openNonce);
    return sendJson(res, 200, { ok: true, ...result });
  }

  if ((req.method === 'GET' || req.method === 'HEAD') && pathname === '/api/export') {
    const type = url.searchParams.get('type');
    if (type !== 'docx' && type !== 'xlsx') {
      throw httpError(400, 'type must be docx or xlsx');
    }
    if (!exportNonceOk(req, url, type)) {
      throw httpError(403, 'export nonce required');
    }
    const out = type === 'docx' ? await exportDocx() : await exportXlsx();
    const fallback = type === 'docx' ? 'document.docx' : 'workbook.xlsx';
    const mime = type === 'docx'
      ? 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    const body = Buffer.isBuffer(out.bytes) ? out.bytes : Buffer.from(out.bytes);
    res.writeHead(200, {
      'content-type': mime,
      'content-length': body.length,
      'content-disposition': contentDisposition(out.name || fallback, fallback),
      'cache-control': 'no-store',
    });
    if (req.method === 'HEAD') return res.end();
    return res.end(body);
  }

  if (pathname === '/api/save') {
    // GET/HEAD 不能落到静态 404：路由存在、只是方法不对，给 405 + Allow。
    if (req.method !== 'POST') {
      res.setHeader('allow', 'POST');
      return sendJson(res, 405, { ok: false, error: publicErrorMessage(405) });
    }
    assertWriteRequest(req);
    const body = await readJson(req);
    const s = await ensureLoaded();
    const incoming = body && body.doc != null ? body.doc : null;

    if (incoming != null) {
      if (typeof incoming !== 'object' || !Array.isArray(incoming.sections)) {
        throw httpError(400, 'body.doc must be a Doc with sections[]');
      }
      // 文档身份：必须等于当前打开的那一份。A→B 之后旧标签手里的 docId
      // 是 A 的内容哈希，必然对不上，保存被拒。
      const currentDocId = s.doc ? s.doc.docId : null;
      if (incoming.docId !== currentDocId) {
        // 统一信封（与 MCP 写工具一致）：中文人话 + 稳定 code，
        // 调用方靠 code/reason 分支，别再正则匹配英文文案。
        throw httpError(409,
          '文档已被其他窗口替换（本窗口打开后文件已被换掉），请重新打开后再写',
          { code: 'CONFLICT', reason: 'document-changed', currentRev: s.serverRev, currentDocId });
      }
      // 空文档防护：原文档有块、新文档 0 块时，除非显式 force，否则拒写。
      if (!body.force && countDocStats(incoming).blocks === 0 && countDocStats(s.doc).blocks > 0) {
        throw httpError(400, 'refusing to replace a non-empty document with 0 blocks; send force:true to override');
      }
    }

    let saved;
    try {
      saved = incoming != null
        ? await saveDocument(undefined, incoming, {
          baseRev: body.baseRev,
          baseNonce: body.baseNonce,
          force: body.force,
        })
        : await saveDocument();
    } catch (err) {
      // baseNonce 对不上（旧标签）时 saveDocument 只挂了 reason；补当前身份，
      // 让前端能和服务端对齐（docId 分支上面已经自带这两个字段）。
      enrichDocumentChanged(err, 'doc');
      throw err;
    }
    return sendJson(res, 200, {
      ok: true,
      bytes: saved.bytes,
      path: saved.path,
      rev: saved.rev,
      openNonce: s.openNonce,
      savedAt: saved.savedAt,
    });
  }

  if (req.method === 'POST' && pathname === '/api/mcp') {
    assertWriteRequest(req);
    const body = await readJson(req);
    if (!body || typeof body.name !== 'string' || !body.name) {
      throw httpError(400, 'body.name is required');
    }
    let result;
    const toolKind = toolStateKind(body.name);
    try {
      result = await callTool(body.name, body.args || {});
    } catch (err) {
      // 未知工具是调用方写错名字，不是服务崩了：归 400，文案中文化，
      // code 仍用稳定的 TOOL_ERROR（与 stdio 侧一致）。
      if (!err.statusCode && err.code === 'TOOL_ERROR' && /^unknown tool: /.test(err.message)) {
        err.statusCode = 400;
        err.message = `未知工具：${body.name}（请检查 name 拼写，可用工具见 MCP tools/list）`;
        err.tool = body.name;
      }
      // doc_replace_text / doc_insert_paragraph 等旧 openNonce 只有 reason，
      // 这里按工具前缀补当前 docId/rev 或工作簿身份；xlsx_write 同样受益。
      enrichDocumentChanged(err, toolKind);
      throw err;
    }
    // MCP 工具可能刚换过文档（doc_open / xlsx_open），顺手刷新下载 nonce。
    setNonceCookie(res, 'docx', getState().openNonce);
    setNonceCookie(res, 'xlsx', getXlsxState().openNonce);
    return sendJson(res, 200, { ok: true, result });
  }

  // ---------------------------------------------------------------- XLSX
  if (pathname === '/api/xlsx') {
    if (req.method !== 'GET' && req.method !== 'HEAD') {
      res.setHeader('allow', 'GET, HEAD');
      return sendJson(res, 405, { ok: false, error: publicErrorMessage(405) });
    }
    const data = await apiXlsx();
    const st = getXlsxState();
    setNonceCookie(res, 'xlsx', st.openNonce);
    return sendJson(res, 200, {
      ok: true,
      ...data,
      name: st.fileName || 'sample1.xlsx',
      serverRev: st.serverRev,
      openNonce: st.openNonce,
      lastSaveAt: st.lastSaveAt,
    });
  }

  if (pathname === '/api/xlsx/rows') {
    if (req.method !== 'GET' && req.method !== 'HEAD') {
      res.setHeader('allow', 'GET, HEAD');
      return sendJson(res, 405, { ok: false, error: publicErrorMessage(405) });
    }
    const rawStart = url.searchParams.get('start');
    const rawCount = url.searchParams.get('count');
    const start = rawStart == null || rawStart === '' ? 0 : Number(rawStart);
    if (!Number.isInteger(start) || start < 0) {
      throw httpError(400, 'start must be a non-negative integer');
    }
    const count = rawCount == null || rawCount === '' ? 1000 : Number(rawCount);
    if (!Number.isInteger(count) || count <= 0) {
      throw httpError(400, 'count must be a positive integer');
    }
    const data = await xlsxRows(url.searchParams.get('sheet'), start, count);
    return sendJson(res, 200, { ok: true, ...data });
  }

  if (pathname === '/api/xlsx/save') {
    if (req.method !== 'POST') {
      res.setHeader('allow', 'POST');
      return sendJson(res, 405, { ok: false, error: publicErrorMessage(405) });
    }
    assertWriteRequest(req);
    const body = await readJson(req);
    // 通用保存路径也必须守住合并区：非锚点格在落盘时会被 xlsx-write 的
    // coveredCells 裁掉，以前是 200 但值静默消失。口径对齐 MCP xlsx_write：
    // INVALID_ARGUMENT + cell/mergedRange/anchor。只拦「新写入/改值」，
    // 把旧值原样带回来的 roundtrip 不算（老会话里可能残留覆盖格）。
    if (body && body.sheets && typeof body.sheets === 'object') {
      assertNoCoveredCellWrites(body.sheets, getXlsxState().sheets);
    }
    let saved;
    try {
      saved = await saveXlsx(body || {});
    } catch (err) {
      // 旧 wb（sheet id 集合不符）与旧 openNonce 都只有 reason，补当前身份。
      enrichDocumentChanged(err, 'xlsx');
      throw err;
    }
    return sendJson(res, 200, { ok: true, ...saved });
  }

  // ---------------------------------------------------------------- PDF
  if (req.method === 'POST' && pathname === '/api/pdf/open') {
    assertWriteRequest(req);
    const body = await readJson(req);
    const bytes = decodeUploadBase64(body && body.dataBase64);
    const name = body && typeof body.name === 'string' && body.name.trim()
      ? body.name.trim().slice(0, 255)
      : 'document.pdf';
    const result = await openPdfBytes(bytes, name);
    return sendJson(res, 200, { ok: true, ...result });
  }

  if ((req.method === 'GET' || req.method === 'HEAD') && pathname === '/api/pdf/file') {
    await awaitPdfWarmup();
    return servePdf(req, res);
  }

  if (req.method === 'GET' && pathname === '/api/pdf/info') {
    await awaitPdfWarmup();
    const info = await pdfInfo();
    return sendJson(res, 200, { ok: true, ...info });
  }

  if (req.method === 'GET' && pathname === '/api/pdf/text') {
    await awaitPdfWarmup();
    const raw = url.searchParams.get('page');
    const page = raw == null || raw === '' ? 0 : Number(raw);
    if (!Number.isInteger(page) || page < 0) {
      throw httpError(400, 'page must be a non-negative integer');
    }
    const result = await pdfText(page);
    return sendJson(res, 200, { ok: true, ...result });
  }

  // ---------------------------------------------------------------- STATIC
  if (req.method === 'GET' || req.method === 'HEAD') {
    if (pathname === '/favicon.ico') {
      res.writeHead(204);
      return res.end();
    }
    const abs = resolveStatic(pathname);
    if (abs) {
      const ok = await serveFile(req, res, abs);
      if (ok) return;
    }
    return sendJson(res, 404, { ok: false, error: publicErrorMessage(404) });
  }

  return sendJson(res, 405, { ok: false, error: publicErrorMessage(405) });
}

const server = http.createServer((req, res) => {
  handle(req, res).catch((err) => {
    // PDF 加密是调用方可处理的输入问题（要密码），不是服务崩溃。pdfjs 的
    // encrypted 占位页在取 .text 时抛 PDF_ENCRYPTED 且不带 statusCode；
    // 这里统一映射 422，四个 PDF 入口（/api/pdf/text 与 /api/mcp 的三工具）
    // 拿到同一个中文文案和 code。
    const status = err && err.statusCode
      ? err.statusCode
      : (err && err.code === 'PDF_ENCRYPTED' ? 422 : 500);
    const message = err && err.message ? err.message : String(err);
    process.stderr.write(`[http] ${req.method} ${req.url}: ${message}\n`);
    if (!res.headersSent) {
      const payload = { ok: false, error: publicErrorMessage(status) };
      // 4xx 优先透出具体原因（先洗掉路径）；403/413/415 仍用泛化文案：
      // 403 不能暴露"外面有没有这个文件"，413/415 也别回显体积/类型细节。
      // 5xx 一律泛化，别拿内部异常/堆栈当文案。
      if (status >= 400 && status < 500
          && status !== 403 && status !== 413 && status !== 415 && err) {
        const detail = scrubPublicMessage(err.message ? err.message : String(err)).trim();
        if (detail) payload.error = detail;
      }
      // 工具错误给稳定 code（RANGE_OUT_OF_BOUNDS 等），AI 客户端不用猜 message。
      if (err && err.code != null) payload.code = err.code;
      // 体积上限也走稳定 code：/api/save、上传、PDF base64 都可能是 413。
      if (status === 413 && payload.code == null) payload.code = 'PAYLOAD_TOO_LARGE';
      // 所有 409 都有稳定 code；具体是哪种冲突看 reason。
      if (status === 409 && payload.code == null) payload.code = 'CONFLICT';
      // 409 分三种：document-changed（docId/nonce 对不上）、conflict（rev 落后）、
      // 以及 wb 身份不符。前端靠 reason 决定重载还是提示冲突。
      // reason/currentRev/currentDocId 有就带，不限定 409：/api/mcp 代理回来的
      // 工具错误可能把这些字段挂在其它的 4xx 上，调用方只认字段、不认状态码。
      if (err) {
        if (err.reason) payload.reason = err.reason;
        if (err.currentRev != null) payload.currentRev = err.currentRev;
        if (err.currentDocId != null) payload.currentDocId = err.currentDocId;
        // 合并区拒绝的结构化定位（和 MCP xlsx_write 的字段同名）。
        if (err.cell != null) payload.cell = err.cell;
        if (err.mergedRange != null) payload.mergedRange = err.mergedRange;
        if (err.anchor != null) payload.anchor = err.anchor;
        // 未知工具回显调用方传的 name，方便一眼看出拼写错。
        if (err.tool != null) payload.tool = err.tool;
      }
      sendJson(res, status, payload);
    } else res.end();
  });
});

// 端口回退：默认 7788 被占用时依次试 PORT+1，最多到 7800。
// 只在还没监听成功时（server.listening=false）回退，运行期错误照常报错退出。
const MAX_PORT = 7800;
let lastTriedPort = null;

function listenAt(port) {
  lastTriedPort = port;
  server.listen(port, HOST, onListening);
}

function onListening() {
  const addr = server.address();
  if (addr && typeof addr === 'object' && addr.port) boundPort = addr.port;
  const displayHost = HOST === '0.0.0.0' || HOST === '::' ? 'localhost' : HOST;
  const url = `http://${displayHost}:${boundPort}`;
  if (embedMcp) {
    // MCP 的 stdout 是 JSON-RPC 流，URL 和日志一律走 stderr。
    process.stderr.write(`[docx-ai] listening on ${url}\n`);
    startStdio({ proxy: false });
  } else {
    console.log(`[docx-ai] listening on ${url}`);
    openBrowser(url);
  }
}

// 交互式启动（双击 start.bat/start.sh 或终端里跑）才自动开浏览器；
// 测试/被管道拉起时不劫持用户的浏览器。DOCXAI_NO_OPEN=1 强制关闭。
function openBrowser(url) {
  if (process.env.DOCXAI_NO_OPEN === '1') return;
  if (embedMcp || !process.stdin.isTTY) return;
  let cmd;
  let args;
  if (process.platform === 'win32') {
    // cmd 的 start 是内建命令；第一个空参数是窗口标题，别省。
    cmd = 'cmd';
    args = ['/c', 'start', '', url];
  } else if (process.platform === 'darwin') {
    cmd = 'open';
    args = [url];
  } else {
    cmd = 'xdg-open';
    args = [url];
  }
  try {
    const child = spawn(cmd, args, { detached: true, stdio: 'ignore', windowsHide: true });
    child.on('error', () => { /* 没装浏览器/没桌面环境就算了 */ });
    child.unref();
  } catch { /* 打不开浏览器不影响服务 */ }
}

server.on('error', (err) => {
  if (!server.listening && err && err.code === 'EADDRINUSE'
      && lastTriedPort != null && lastTriedPort < MAX_PORT) {
    const next = lastTriedPort + 1;
    process.stderr.write(`[startup] port ${lastTriedPort} is in use, retrying on ${next}\n`);
    setImmediate(() => listenAt(next));
    return;
  }
  process.stderr.write(`[http] ${err && err.message ? err.message : err}\n`);
  process.exitCode = 1;
});

// 判断是否要以「MCP + HTTP 同进程」模式跑：
//   - DOCX_AI_MCP=1 强制开启；DOCX_AI_MCP=0 强制关闭
//   - 否则 stdin 不是 TTY（Claude Code 用管道启动）就自动开 MCP
// 开启时 URL 打到 stderr，避免污染 MCP 的 stdout JSON-RPC 流。
const embedMcp = process.env.DOCX_AI_MCP === '1'
  || (process.env.DOCX_AI_MCP !== '0' && !process.stdin.isTTY);

// 启动清理：进程崩溃留下的 .tmp-<pid> 在这里收掉；清理完再监听，
// 这样 /api/health 一可用就代表清理已经做过了。
try {
  const removed = await cleanupTempFiles();
  if (removed.length) {
    process.stderr.write(`[startup] removed ${removed.length} stale temp file(s): ${removed.join(', ')}\n`);
  }
} catch (err) {
  process.stderr.write(`[startup] temp cleanup failed: ${err && err.message ? err.message : err}\n`);
}

// 预热在 listen 之前点火、但不 await：listen 立即开始接连接，预热在后台
// 把 pdfjs 的模块初始化/首次解析成本付掉。实测放在 listen 之前比放在
// onListening 里早启动 1~3ms（同一 tick 内，差异在噪声级），选前者。
warmPdfjs();
listenAt(PORT);

export { server };
