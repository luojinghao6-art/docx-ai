// server/mcp.mjs — MCP stdio JSON-RPC 2.0 服务 + 进程内文档 store。
//
// 设计要点：
// 1) 本模块在模块顶层持有唯一一份 state = { orig, doc }，index.mjs 直接 import
//    这里导出的 openDocument/saveDocument/callTool，所以 HTTP 与 MCP 共享同一份
//    内存文档（同一进程）。
// 2) 作为独立进程启动时（Claude Code 常见的 `node server/mcp.mjs`），默认把
//    tools/call 代理到 http://127.0.0.1:7788/api/mcp，保证与 HTTP 服务看到同一份
//    文档；HTTP 没起来才退回本地 store，并在 stderr 警告。
// 3) stdout 只允许输出 JSON-RPC 帧，所有日志走 stderr。

import fs from 'node:fs/promises';
import path from 'node:path';
import crypto from 'node:crypto';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { readDocx } from './docx-read.mjs';
import { writeDocx } from './docx-write.mjs';
import { zip, unzip } from './zip.mjs';
import { makePara, makeRun, makeDoc, DEFAULT_PARA_STYLE, countDocStats } from '../core/model.mjs';
import { twipToPx, halfPtToPx, ptToPx, emuToPx } from '../core/units.mjs';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
export const ROOT = path.resolve(__dirname, '..');
export const DEFAULT_DOCX = path.join(ROOT, 'corpus', 'sample1.docx');
export const OUT_DOCX = path.join(ROOT, 'corpus', 'out.docx');

// 服务重启后的会话恢复目录。上传文档时把原始字节落盘（source-<type>.bin），
// 保存后再写一份模型快照（doc.json）。重启时先读 source 重建 orig，再套快照，
// 否则 orig 会回落成 sample1，保存时 styles/numbering/media 会被静默换掉。
// 会话目录可被测试覆盖，避免污染正在运行实例的 corpus/.session。
const SESSION_DIR = process.env.DOCXAI_SESSION_DIR
  ? path.resolve(process.env.DOCXAI_SESSION_DIR)
  : path.join(ROOT, 'corpus', '.session');
const SESSION_DOCX_SOURCE = path.join(SESSION_DIR, 'source-docx.bin');
const SESSION_DOCX_MODEL = path.join(SESSION_DIR, 'doc.json');
const SESSION_XLSX_SOURCE = path.join(SESSION_DIR, 'source-xlsx.bin');
const SESSION_XLSX_STATE = path.join(SESSION_DIR, 'state-xlsx.bin');
const SESSION_XLSX_MODEL = path.join(SESSION_DIR, 'xlsx.json');

// 进程内唯一文档状态。orig 永远保留最初 readDocx 的结果，writeDocx 靠它做
// 字节级 diff；不要在保存后重新 readDocx 覆盖它，否则 block.id 会全部换掉。
const state = {
  orig: null,
  doc: null,
  sourcePath: null,
  outPath: OUT_DOCX,
  fileName: 'sample1.docx',   // 只用于显示与下载文件名，不参与落盘路径
  dirty: false,
  lastSave: null,
  // 多标签并发控制：每次成功保存 +1；请求带 baseRev 与当前值不符就 409。
  serverRev: 0,
  // 本次「打开」的随机标识。换文档/重启都会换，旧标签拿旧 nonce 保存会被拒。
  openNonce: null,
  lastSaveAt: null,
  // 源字节哈希：doc.json 里记一份，重启时校验快照确实属于这份 source，
  // 避免“换了 source、快照还没换”的崩溃窗口把两份文档拼在一起。
  sourceHash: null,
};

export function getState() {
  return state;
}

export const DEFAULT_XLSX = path.join(ROOT, 'corpus', 'sample1.xlsx');
export const OUT_XLSX = path.join(ROOT, 'corpus', 'out.xlsx');
export const DEFAULT_PDF = path.join(ROOT, 'corpus', 'sample1.pdf');

// 表格与 PDF 也各有一份进程内单例；HTTP /api/* 与 MCP 工具读写的是同一份。
const xlsxState = {
  orig: null,   // readXlsx 的原始返回（回写时做字节透传）
  wb: null,
  sheets: null, // Map<id, Sheet>
  sourcePath: null,
  outPath: OUT_XLSX,
  fileName: 'sample1.xlsx',   // 只用于显示与下载文件名
  preview: null, // /api/xlsx 首屏缓存，open/save 后失效
  serverRev: 0,  // 多标签并发控制，语义同 docx 的 state.serverRev
  openNonce: null, // 本次打开的随机标识，语义同 docx 的 state.openNonce
  sourceHash: null, // 当前会话权威字节（保存后是 state 字节）的 sha256
  lastSaveAt: null,
};

const pdfState = {
  buf: null,
  parsed: null,
  sourcePath: null,
  fileName: 'sample1.pdf',
};

export function getXlsxState() {
  return xlsxState;
}

function resolvePath(p) {
  if (!p) return DEFAULT_DOCX;
  return path.isAbsolute(p) ? p : path.resolve(ROOT, p);
}

// ---------------------------------------------------------------------------
// 路径边界：对外的 doc_open/xlsx_open/pdf_open 只允许读「项目根 + 白名单目录」。
// 白名单来自 DOCXAI_ALLOW_DIRS，多个目录用 ';' 分隔（相对路径按 ROOT 解析）。
// 先 path.resolve，再 fs.realpath 消掉符号链接，最后确认结果仍落在任一白名单根内；
// 越界抛 403。边界卡在 callTool 这个对外入口，内部直接调用 openDocument() 的代码不受影响。
// ---------------------------------------------------------------------------
let rootRealPromise = null;
function rootReal() {
  if (!rootRealPromise) rootRealPromise = fs.realpath(ROOT);
  return rootRealPromise;
}

async function allowedRoots() {
  const raw = String(process.env.DOCXAI_ALLOW_DIRS || '');
  const roots = [await rootReal()];
  for (const entry of raw.split(';')) {
    const trimmed = entry.trim();
    if (!trimmed) continue;
    const abs = path.isAbsolute(trimmed) ? path.resolve(trimmed) : path.resolve(ROOT, trimmed);
    try {
      roots.push(await fs.realpath(abs));
    } catch {
      // 不存在的白名单目录直接忽略：它本来也打不开文件，
      // 更不能因为它而放开词法上的越界路径。
    }
  }
  return roots;
}

function isInsideRoot(rootRealPath, target) {
  const rel = path.relative(rootRealPath, target);
  if (rel === '') return true;
  if (path.isAbsolute(rel)) return false;
  return rel.split(path.sep)[0] !== '..';
}

function isInsideAnyRoot(roots, target) {
  return roots.some((root) => isInsideRoot(root, target));
}

function forbiddenPath() {
  const err = new Error('path is outside project root');
  err.statusCode = 403;
  return err;
}

// Windows 扩展长度前缀 \\?\ 只是 Win32 API 的标记，不属于真实路径；先剥掉再做
// realpath 与根内判断，否则 \\?\D:\...\corpus\x.docx 会被词法判断误杀成 FORBIDDEN。
// UNC 形式 \\?\UNC\server\share 转回标准 \\server\share（Node 的路径函数不认扩展 UNC 前缀）。
function stripExtendedPath(p) {
  if (typeof p !== 'string') return p;
  if (/^[\\/]{2}\?[\\/]UNC[\\/]/i.test(p)) return '\\\\' + p.slice(8);
  if (/^[\\/]{2}\?[\\/]/.test(p)) return p.slice(4);
  return p;
}

async function resolveInsideRoot(rawPath) {
  const p = stripExtendedPath(rawPath);
  const abs = path.isAbsolute(p) ? path.resolve(p) : path.resolve(ROOT, p);
  const roots = await allowedRoots();
  // UNC（\\server\share\...）的 realpath 在 Windows 上会抛 UNKNOWN/EACCES，甚至卡几秒。
  // 没有 UNC 白名单根时直接按越根处理，口径与 ...\..\ 逃逸一致（403），不落到 UNKNOWN。
  if (/^[\\/]{2}[^\\/?]/.test(abs)
    && !roots.some((root) => /^[\\/]{2}[^\\/?]/.test(root) && isInsideRoot(root, abs))) {
    throw forbiddenPath();
  }
  let real;
  try {
    real = await fs.realpath(abs);
  } catch (err) {
    if (!err || err.code !== 'ENOENT') {
      // 盘符外/UNC 等拿不到 realpath 的路径：词法上就在根外，统一 403。
      if (!isInsideAnyRoot(roots, abs)) throw forbiddenPath();
      throw err;
    }
    // 文件不存在时也先按词法挡掉越界路径，避免泄露“外面有没有这个文件”。
    if (!isInsideAnyRoot(roots, abs)) throw forbiddenPath();
    // 回显用户传进来的原始路径（相对路径保留 corpus/ 前缀），不要只给 basename。
    const notFound = new Error('file not found: ' + String(rawPath == null ? '' : rawPath));
    notFound.statusCode = 404;
    throw notFound;
  }
  if (!isInsideAnyRoot(roots, real)) throw forbiddenPath();
  return real;
}

// 把 unzip 抛出的 ZIP:... 统一带上文件类型前缀，读坏包时错误一眼能看出是炸弹/截断。
function wrapOpenError(kind, err) {
  const msg = err && err.message ? err.message : String(err);
  if (!/^ZIP:/.test(msg)) return err;
  const wrapped = new Error(kind + ': ' + msg);
  wrapped.statusCode = err && err.statusCode ? err.statusCode : 400;
  return wrapped;
}

// ---------------------------------------------------------------------------
// 打开前的错误映射：目录 / 文件不存在 / 魔数与工具类型不符。
// 只做“人话”判断，真正的解析仍交给底层 readDocx/readXlsx/readPdf，不在这里解析内容。
// ---------------------------------------------------------------------------
const OFFICE_LABEL = {
  docx: 'Word 文档（.docx）',
  xlsx: 'Excel 工作簿（.xlsx）',
  pptx: 'PowerPoint 演示文稿（.pptx）',
};

function openKindError(message) {
  const err = new Error(message);
  err.statusCode = 400;
  return err;
}

function zipOfficeKind(bytes) {
  try {
    const files = unzip(new Uint8Array(bytes));
    if (files.has('word/document.xml')) return 'docx';
    if (files.has('xl/workbook.xml')) return 'xlsx';
    if (files.has('ppt/presentation.xml')) return 'pptx';
    return null;
  } catch {
    // 坏包/加密包交给底层解析器报它自己的错，这里不抢话。
    return null;
  }
}

// PDF 规范允许 %PDF- 出现在文件前 1024 字节内（前面可能有 BOM/垃圾字节）。
const PDF_HEAD_BYTES = 1024;
const PDF_MAGIC = Buffer.from('%PDF-', 'latin1');

// 只读文件头：认魔数不需要把 19MB 的 PDF 整份读进内存。
async function readHead(file, n) {
  const fh = await fs.open(file, 'r');
  try {
    const buf = Buffer.alloc(n);
    const { bytesRead } = await fh.read(buf, 0, n, 0);
    return buf.subarray(0, bytesRead);
  } finally {
    await fh.close();
  }
}

async function assertOpenable(kind, originalPath, resolved) {
  let st;
  try {
    st = await fs.stat(resolved);
  } catch (err) {
    if (err && err.code === 'ENOENT') {
      const e = new Error('file not found: ' + String(originalPath));
      e.statusCode = 404;
      throw e;
    }
    throw err;
  }
  if (st.isDirectory()) {
    throw openKindError(`不是文件，是个目录：${originalPath}`);
  }
  if (!st.isFile()) {
    throw openKindError(`不是普通文件：${originalPath}`);
  }

  // 魔数只看文件头：PDF 在前 1024 字节内找 %PDF-（容忍前导垃圾/BOM），
  // ZIP/OOXML 前面不会有杂物，前 4 字节判断就够。只有需要进一步区分 Office
  // 类型（要给“这是 Word 不是 PDF”这类人话错误）时才把整份文件读进来解包。
  let head;
  try {
    head = await readHead(resolved, PDF_HEAD_BYTES);
  } catch {
    return; // 读失败让底层 readFile 抛原始错误
  }
  const isPdf = head.indexOf(PDF_MAGIC) >= 0;
  const isZip = head.length >= 4
    && head[0] === 0x50 && head[1] === 0x4b
    && ((head[2] === 0x03 && head[3] === 0x04)
      || (head[2] === 0x05 && head[3] === 0x06)
      || (head[2] === 0x07 && head[3] === 0x08));

  if (kind === 'pdf') {
    if (isPdf) return;
    if (isZip) {
      const office = zipOfficeKind(await fs.readFile(resolved));
      throw openKindError(`这个文件看起来是 ${OFFICE_LABEL[office] || 'Office 压缩包'}，不是 PDF`);
    }
    throw openKindError(`这个文件不是 PDF（前 1024 字节内没有 %PDF-）：${originalPath}`);
  }

  const wanted = kind === 'xlsx' ? 'xlsx' : 'docx';
  if (isPdf) {
    throw openKindError(`这个文件看起来是 PDF，不是 ${wanted}`);
  }
  if (!isZip) {
    const format = kind === 'xlsx' ? 'Excel 工作簿' : 'Word 文档';
    throw openKindError(`这个文件不是有效的 ${format}（文件头不是 ZIP/OOXML）：${originalPath}`);
  }
  const office = zipOfficeKind(await fs.readFile(resolved));
  if (office && office !== wanted) {
    throw openKindError(`这个文件看起来是 ${OFFICE_LABEL[office]}，不是 ${wanted}`);
  }
}


// ---------------------------------------------------------------------------
// 保存队列 + 原子写盘
// ---------------------------------------------------------------------------
// 同一目标路径的保存必须串行：后一个等前一个 rename 完再动，否则两个异步写会
// 互相交叉覆盖。不同路径互不阻塞。队列里存的是永不 reject 的 tail，调用者拿到
// 的仍是原始 Promise，失败照常抛给上层。
//
// 进程内队列挡不住另一个 node 进程同时写同一个 out.docx/out.xlsx；再加一层
// 跨进程文件锁：目标同目录 <target>.lock，用 fs.open('wx') 原子抢占。
// 持锁进程崩溃/被杀后锁会残留，靠内容里的 pid+时间戳或 mtime 超过 30s 判 stale 夺锁。
const saveQueues = new Map();

// 每个保存目标路径在本会话里的「已知远端状态」：Map<queueKey(target), docId>。
// 只有在两种情况下才会写入基线：(a) 本会话打开过这个目标路径（读过它的字节）；
// (b) 本会话成功写过这个目标（写后新 docId）。源文件与目标是两个文件时
// （默认 sample1.docx → out.docx），打开的源不能拿来当目标的基线，否则第一次
// 正常覆盖会被误报成 CONFLICT。
const knownTargetDocIds = new Map();

const SAVE_LOCK_STALE_MS = 30000;
const SAVE_LOCK_EMPTY_STALE_MS = 5000;
const SAVE_LOCK_WAIT_MS = 10000;
const SAVE_LOCK_POLL_MS = 40;
// 代理超时必须大于保存锁等待上限（SAVE_LOCK_WAIT_MS）+ 余量，否则：
// 服务端还在等锁/落盘，客户端已经放弃并退回本地 store，重试就可能双写。
// 锁本身在 index.mjs 之外的同一模块，这里按常量联动，改锁等待时自动跟进。
const PROXY_TIMEOUT_MS = Math.max(SAVE_LOCK_WAIT_MS + 5000, 15000);

function queueKey(target) {
  const abs = path.resolve(target);
  return process.platform === 'win32' ? abs.toLowerCase() : abs;
}

function setKnownTargetDocId(target, docId) {
  knownTargetDocIds.set(queueKey(target), docId);
}

function forgetKnownTargetDocId(target) {
  knownTargetDocIds.delete(queueKey(target));
}

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function pidIsAlive(pid) {
  if (!Number.isInteger(pid) || pid <= 0) return false;
  try {
    process.kill(pid, 0);
    return true;
  } catch (err) {
    return !!(err && err.code === 'EPERM'); // 进程在，只是没权限发信号
  }
}

function saveBusyError(target) {
  const busy = new Error(
    `保存目标正被其他进程占用（等待 ${SAVE_LOCK_WAIT_MS}ms 仍未释放）：${target}`,
  );
  busy.code = 'SAVE_BUSY';
  busy.statusCode = 409;
  return busy;
}

async function readLockSnapshot(lockPath) {
  try {
    const st = await fs.stat(lockPath);
    const raw = await fs.readFile(lockPath, 'utf8');
    return { raw, mtimeMs: st.mtimeMs, size: st.size, ino: st.ino };
  } catch (err) {
    if (err && err.code === 'ENOENT') return null;
    throw err;
  }
}

function snapshotLooksStale(snap) {
  if (!snap) return true; // 已经释放
  // 崩溃在 open('wx') 与 writeFile 之间会留下空锁。空内容且 mtime 超过 5s
  // 就夺锁；刚建的空锁属于正在写入的活进程，继续等它，别把它的锁删了。
  if (snap.raw.trim() === '' && Date.now() - snap.mtimeMs > SAVE_LOCK_EMPTY_STALE_MS) return true;
  let info = null;
  try { info = JSON.parse(snap.raw); } catch { /* 半截写入：只看 mtime */ }
  const ts = info && Number(info.ts) > 0 ? Number(info.ts) : snap.mtimeMs;
  if (!ts || Date.now() - ts > SAVE_LOCK_STALE_MS) return true;
  if (info && info.pid != null && !pidIsAlive(Number(info.pid))) return true;
  return false;
}

// stale 夺锁的 TOCTOU：判定 stale 到 unlink 之间，原持有者可能刚好释放、
// 另一个进程马上 open('wx') 建了新锁；无条件 unlink 会删掉新锁。
// 这里先把锁 rename 成唯一名字（原子摘下），再核对内容/大小/ino 是否还是
// 刚才判定 stale 的那把：是才删除；不是就尽量 link 回原路径（目标已存在时
// link 失败，不会覆盖别人的新锁）。残余窗口只剩“摘下后、核对前别人又建锁”
// 且 link 回退失败，实践里可忽略，但注释留档。
async function reapStaleLock(lockPath, snap) {
  const stalePath = `${lockPath}.stale-${process.pid}-${Date.now()}-${Math.random().toString(16).slice(2)}`;
  try {
    await fs.rename(lockPath, stalePath);
  } catch (err) {
    if (err && err.code === 'ENOENT') return true; // 别人先清掉了
    if (err && (err.code === 'EPERM' || err.code === 'EBUSY' || err.code === 'EACCES')) return false;
    throw err;
  }
  let same = false;
  try {
    const st2 = await fs.stat(stalePath);
    const raw2 = await fs.readFile(stalePath, 'utf8');
    const inoSame = !snap.ino || !st2.ino || snap.ino === st2.ino;
    same = raw2 === snap.raw && st2.size === snap.size && inoSame;
  } catch { /* 读不到就当不是同一把 */ }
  if (same) {
    try { await fs.unlink(stalePath); } catch { /* ignore */ }
    return true;
  }
  // 摘到的是新锁：尽量放回去（link 在目标已存在时失败，不会覆盖）。
  try { await fs.link(stalePath, lockPath); } catch { /* 原路径已被占：保留对方那把 */ }
  try { await fs.unlink(stalePath); } catch { /* ignore */ }
  return false;
}

async function acquireFileLock(target) {
  const lockPath = `${target}.lock`;
  const token = `${process.pid}-${Date.now()}-${Math.random().toString(16).slice(2)}`;
  const deadline = Date.now() + SAVE_LOCK_WAIT_MS;
  for (;;) {
    try {
      const handle = await fs.open(lockPath, 'wx');
      try {
        await handle.writeFile(JSON.stringify({ pid: process.pid, ts: Date.now(), token }));
      } finally {
        await handle.close();
      }
      return { lockPath, token };
    } catch (err) {
      if (!err || err.code !== 'EEXIST') throw err;
      let snap = null;
      try { snap = await readLockSnapshot(lockPath); } catch { snap = null; }
      if (!snap) continue; // 刚好被释放，立刻重试 open('wx')
      if (snapshotLooksStale(snap)) {
        // 夺锁可能和另一个进程撞车；夺不到就歇一下再试，避免热循环。
        if (await reapStaleLock(lockPath, snap)) continue;
        await sleep(SAVE_LOCK_POLL_MS);
        if (Date.now() >= deadline) throw saveBusyError(target);
        continue;
      }
      if (Date.now() >= deadline) throw saveBusyError(target);
      await sleep(SAVE_LOCK_POLL_MS + Math.floor(Math.random() * 11));
    }
  }
}

async function releaseFileLock(lock) {
  if (!lock) return;
  try {
    const raw = await fs.readFile(lock.lockPath, 'utf8');
    let token = null;
    try { token = JSON.parse(raw).token; } catch { /* ignore */ }
    // 只删自己那把；被别人当 stale 夺走后不能误删人家的锁。
    if (token === lock.token) await fs.unlink(lock.lockPath);
  } catch { /* 已释放/被接管，忽略 */ }
}

function withSaveLock(target, task) {
  const key = queueKey(target);
  const prev = saveQueues.get(key) || Promise.resolve();
  const run = prev.then(async () => {
    // 进程内已串行，这里再抢跨进程文件锁；finally 保证任何结果都释放。
    const lock = await acquireFileLock(target);
    try {
      return await task();
    } finally {
      await releaseFileLock(lock);
    }
  });
  const tail = run.then(() => undefined, () => undefined);
  saveQueues.set(key, tail);
  tail.then(() => {
    if (saveQueues.get(key) === tail) saveQueues.delete(key);
  });
  return run;
}

// 写临时文件 -> fsync -> 备份旧文件 -> rename 覆盖。
// 中断最多留下 .tmp-<pid>，原件还在；rename 是原子替换，不会写到一半毁文件。
async function atomicWriteFile(target, bytes) {
  const tmp = `${target}.tmp-${process.pid}`;
  let handle = null;
  try {
    handle = await fs.open(tmp, 'w');
    await handle.writeFile(bytes);
    await handle.sync();
    await handle.close();
    handle = null;

    // rename 前把上一版留成 .bak；首次保存没有旧文件，跳过。
    try {
      await fs.copyFile(target, `${target}.bak`);
    } catch (err) {
      if (!err || err.code !== 'ENOENT') throw err;
    }

    await fs.rename(tmp, target);
  } catch (err) {
    try { if (handle) await handle.close(); } catch { /* ignore */ }
    try { await fs.unlink(tmp); } catch { /* ignore */ }
    throw err;
  }
}

// session 文件不需要 .bak（每次打开都会覆盖，留备份只会越堆越多）。
async function atomicWriteNoBackup(target, bytes) {
  const tmp = `${target}.tmp-${process.pid}`;
  let handle = null;
  try {
    handle = await fs.open(tmp, 'w');
    await handle.writeFile(bytes);
    await handle.sync();
    await handle.close();
    handle = null;
    await fs.rename(tmp, target);
  } catch (err) {
    try { if (handle) await handle.close(); } catch { /* ignore */ }
    try { await fs.unlink(tmp); } catch { /* ignore */ }
    throw err;
  }
}

async function writeSessionFile(target, bytes) {
  await fs.mkdir(SESSION_DIR, { recursive: true });
  await atomicWriteNoBackup(target, Buffer.isBuffer(bytes) ? bytes : Buffer.from(bytes));
}

function sessionLog(message) {
  process.stderr.write(`[session] ${message}\n`);
}

function sha256Hex(bytes) {
  return crypto.createHash('sha256').update(bytes).digest('hex');
}

// 文档身份与内容哈希解耦：HMAC(进程随机密钥, 源字节) 前 16 位。
// 同一进程内同一份字节稳定不变；重启后密钥换掉、id 跟着换（可接受）。
// 这样外部拿到 docId 也无法反推/比对文件内容哈希。
const DOC_ID_KEY = crypto.randomBytes(32);
function contentDocId(bytes) {
  return crypto.createHmac('sha256', DOC_ID_KEY).update(bytes).digest('hex').slice(0, 16);
}

// ---------------------------------------------------------------------------
// 跨进程保存凭据：<target>.meta.json
//
// 进程内锁/rev 管不住另一个 node 进程：两边各自 open、各自 rev=2，最后写的人
// 静默覆盖前一个人（lost update）。这里在目标文件旁落一份“磁盘上这一版”的
// 内容身份，持锁保存时先比对再决定写不写。
//
// docId 用内容哈希前 16 位，必须跨进程稳定；不能复用 contentDocId 的 HMAC
// （key 每进程随机，两个进程算同一份文件永远对不上）。sha256 留全量便于核对。
//
// 写入顺序：先 rename 数据、后写 meta。若在两者之间崩溃，meta 仍是上一版：
//   本会话基线会被忘掉，下次保存按“首次写”处理并补写 meta（不误报）；
//   其他打开过该目标的进程会看到旧 meta 报 document-changed（宁可多报冲突）。
// ---------------------------------------------------------------------------
const SAVE_META_SUFFIX = '.meta.json';

function diskDocId(bytes) {
  return sha256Hex(bytes).slice(0, 16);
}

function saveMetaPath(target) {
  return `${target}${SAVE_META_SUFFIX}`;
}

async function readSaveMeta(target) {
  try {
    const parsed = JSON.parse(await fs.readFile(saveMetaPath(target), 'utf8'));
    return parsed && typeof parsed === 'object' ? parsed : null;
  } catch {
    return null; // 不存在/半截写入都当作没有凭据
  }
}

async function writeSaveMeta(target, bytes, rev) {
  const meta = {
    docId: diskDocId(bytes),
    rev,
    sha256: sha256Hex(bytes),
    savedAt: Date.now(),
    pid: process.pid,
  };
  await atomicWriteNoBackup(saveMetaPath(target), Buffer.from(JSON.stringify(meta), 'utf8'));
  return meta;
}

// 目标路径当前内容的身份；不存在或暂时读不到都返回 null。
// open 时用它记录「当前保存目标」的远端状态，作为该路径的基线。
async function readDiskDocId(target) {
  try {
    return diskDocId(await fs.readFile(target));
  } catch {
    return null;
  }
}

function documentChangedOnDiskError(meta) {
  const e = new Error('文档已被其他进程或窗口修改，请重新打开后再写');
  e.statusCode = 409;
  e.code = 'CONFLICT';
  e.reason = 'document-changed';
  if (meta && meta.rev != null) e.currentRev = meta.rev;
  if (meta && meta.docId != null) e.currentDocId = meta.docId;
  return e;
}

// 只有本会话「打开过 / 成功写过」这个目标路径时才做比对：
//   - 没有基线 = 首次写这个目标（源是别的文件）→ 正常覆盖，允许；
//     写完把本会话新 docId 记成基线。
//   - 有基线且 meta.docId 与之不同 = 期间有别的进程/窗口写过这个目标 → 拒绝。
// 还要区分「meta 过期」：目标文件被外部整份替换（恢复备份、测试收尾还原）时，
// 磁盘内容会回到基线而 meta 仍是旧版本的。此时 current === base，说明文件没被
// 并发改写，只是 meta 落后，允许覆盖并顺手修正。
async function assertDiskVersionUnchanged(target) {
  const key = queueKey(target);
  if (!knownTargetDocIds.has(key)) return; // 没打开/写过该目标：首次写，不拦
  const meta = await readSaveMeta(target);
  if (!meta || meta.docId == null) return; // 从没通过本工具保存过：不拦
  const baseDocId = knownTargetDocIds.get(key);
  if (meta.docId === baseDocId) return;
  const currentDocId = await readDiskDocId(target);
  if (baseDocId != null && currentDocId === baseDocId) return; // meta 过期，文件没变
  if (baseDocId == null && currentDocId == null) {
    // 打开时目标不存在、现在仍不存在，只剩一份孤儿 meta：允许建立新文件。
    return;
  }
  throw documentChangedOnDiskError(meta);
}

// 对外错误只给人话：项目根路径整段去掉，其他盘符绝对路径只留 basename。
export function scrubErrorMessage(message) {
  let out = String(message == null ? '' : message);
  out = out.split(ROOT + path.sep).join('');
  out = out.split(ROOT).join('');
  // 扫掉 C:\... 这类盘符路径，只保留最后一段文件名。
  const sep = String.fromCharCode(92);
  let cleaned = '';
  for (let i = 0; i < out.length; i += 1) {
    const drive = i + 2 < out.length
      && /[A-Za-z]/.test(out[i]) && out[i + 1] === ':' && out[i + 2] === sep;
    if (!drive) { cleaned += out[i]; continue; }
    let j = i;
    while (j < out.length) {
      const c = out[j];
      if (c === "'" || c === '"' || c.charCodeAt(0) <= 32) break;
      j += 1;
    }
    const token = out.slice(i, j);
    cleaned += token.split(sep).pop() || token;
    i = j - 1;
  }
  return cleaned;
}

// 每次打开生成新 nonce：换文档或进程重启都会换，旧标签必须重新拿。
function newOpenNonce() {
  return crypto.randomBytes(8).toString('hex');
}

// 打开新工作簿前清掉上一份保存留下的 state 字节，避免重启翻出旧表。
async function clearXlsxStateBytes() {
  try {
    await fs.unlink(SESSION_XLSX_STATE);
  } catch (err) {
    if (err && err.code !== 'ENOENT') sessionLog(`xlsx state cleanup failed: ${err.message}`);
  }
}

async function persistDocxSession(rawSource) {
  try {
    if (rawSource) await writeSessionFile(SESSION_DOCX_SOURCE, rawSource);
    if (state.doc) {
      await writeSessionFile(SESSION_DOCX_MODEL, JSON.stringify({
        version: 1,
        name: state.fileName,
        serverRev: state.serverRev,
        savedAt: state.lastSaveAt || Date.now(),
        sourceHash: state.sourceHash,
        doc: state.doc,
      }));
    }
  } catch (err) {
    // 会话持久化失败不能影响编辑/保存主流程，只记 stderr。
    sessionLog(`docx session write failed: ${err && err.message ? err.message : err}`);
  }
}

async function persistXlsxSession(rawSource) {
  try {
    if (rawSource) {
      await writeSessionFile(SESSION_XLSX_SOURCE, rawSource);
      xlsxState.sourceHash = sha256Hex(rawSource);
    }
    await writeSessionFile(SESSION_XLSX_MODEL, JSON.stringify({
      version: 2,
      name: xlsxState.fileName,
      serverRev: xlsxState.serverRev,
      savedAt: xlsxState.lastSaveAt || Date.now(),
      // 恢复时用它对 state/source 字节做校验；对不上整份会话丢弃。
      sourceHash: xlsxState.sourceHash || null,
    }));
  } catch (err) {
    sessionLog(`xlsx session write failed: ${err && err.message ? err.message : err}`);
  }
}

// 保存成功后把写出的字节留一份，重启时优先用它恢复（比整表 JSON 快得多）。
async function persistXlsxStateBytes(bytes) {
  try {
    await writeSessionFile(SESSION_XLSX_STATE, bytes);
    // state 字节现在是这份会话的权威内容，sourceHash 跟着更新。
    xlsxState.sourceHash = sha256Hex(bytes);
  } catch (err) {
    sessionLog(`xlsx state write failed: ${err && err.message ? err.message : err}`);
  }
}

// ---------------------------------------------------------------------------
// 启动清理：删 corpus 下残留的 *.tmp-<pid>。
// 判据：mtime 超过 1 小时，或 pid 已经不存在（进程崩了留下的）。
// .bak 固定单文件名，atomicWriteFile 每次覆盖同名，所以每目标天然只有一份。
// ---------------------------------------------------------------------------
function pidAlive(pid) {
  if (!Number.isInteger(pid) || pid <= 0) return false;
  if (pid === process.pid) return true;
  try {
    process.kill(pid, 0);
    return true;
  } catch (err) {
    // EPERM 说明进程存在但没权限发信号，照样算活着。
    return !!err && err.code === 'EPERM';
  }
}

export async function cleanupTempFiles(maxAgeMs = 60 * 60 * 1000) {
  const removed = [];
  const now = Date.now();

  async function walk(dir) {
    let entries;
    try {
      entries = await fs.readdir(dir, { withFileTypes: true });
    } catch {
      return;
    }
    for (const entry of entries) {
      const abs = path.join(dir, entry.name);
      if (entry.isDirectory()) {
        await walk(abs);
        continue;
      }
      const m = /\.tmp-(\d+)$/.exec(entry.name);
      if (!m) continue;
      let stat;
      try {
        stat = await fs.stat(abs);
      } catch {
        continue;
      }
      const tooOld = now - stat.mtimeMs > maxAgeMs;
      if (tooOld || !pidAlive(Number(m[1]))) {
        try {
          await fs.unlink(abs);
          removed.push(path.relative(ROOT, abs));
        } catch { /* 被占用/已删掉都无所谓 */ }
      }
    }
  }

  await walk(path.join(ROOT, 'corpus'));
  return removed;
}

export async function openDocument(filePath = DEFAULT_DOCX) {
  const resolved = resolvePath(filePath);
  const raw = await fs.readFile(resolved);
  // readDocx 约定吃 Uint8Array；Buffer 本身就是 Uint8Array，复制一份避免外部修改。
  let parsed;
  try {
    parsed = readDocx(new Uint8Array(raw));
  } catch (err) {
    throw wrapOpenError('docx', err);
  }

  state.orig = parsed;
  state.doc = structuredClone(parsed.doc); // 必须克隆：否则 state.orig.doc 与 state.doc 同引用，回写比对永远"无变化"
  // docId 用源字节内容哈希，不再固定 'doc1'：换文档后旧标签的 docId 对不上。
  state.doc.docId = contentDocId(raw);
  state.openNonce = newOpenNonce();
  state.sourcePath = resolved;
  state.outPath = OUT_DOCX;
  state.fileName = path.basename(resolved);
  state.dirty = false;
  state.lastSave = null;
  state.serverRev = 1;
  state.lastSaveAt = null;
  state.sourceHash = sha256Hex(raw);
  // 打开过的路径：记下磁盘身份，之后 saveDocument(该路径) 以此做基线。
  setKnownTargetDocId(resolved, diskDocId(raw));
  // 默认保存目标此刻的远端状态。源与目标是两个文件（sample1→out）时，
  // 也以目标自身的内容为基线：否则并发进程在我们 open 之后改了 out.docx
  // 仍会被静默覆盖。首次写一个从未采样过的目标依然允许（见 assert...）。
  setKnownTargetDocId(state.outPath, await readDiskDocId(state.outPath));

  // 记下当前文档的源字节与模型，服务重启后还能拿回这一份，而不是 sample1。
  await persistDocxSession(raw);

  const doc = state.doc;
  return {
    docId: doc.docId,
    rev: doc.rev,
    serverRev: state.serverRev,
    openNonce: state.openNonce,
    lastSaveAt: state.lastSaveAt,
    pages: await estimatePages(doc),
    ...countDocStats(doc),
    path: path.basename(resolved),
    outPath: path.basename(state.outPath || OUT_DOCX),
  };
}

export async function saveDocument(filePath, docOverride = null, options = {}) {
  if (!state.orig) throw new Error('original parse result missing');
  const doc = docOverride || state.doc;
  if (!doc) throw new Error('document not loaded; call doc_open first');
  const out = filePath ? resolvePath(filePath) : (state.outPath || OUT_DOCX);
  const opts = options || {};

  return withSaveLock(out, async () => {
    // nonce 闸：这个标签打开时看到的是哪一份文档？服务端已经换过就拒。
    if (!opts.force && opts.baseNonce != null && opts.baseNonce !== state.openNonce) {
      const err = new Error('文档已被其他窗口替换（本窗口打开后文件已被换掉），请重新打开后再写');
      err.statusCode = 409;
      err.reason = 'document-changed';
      throw err;
    }
    // 版本闸放在锁内：两个请求同时进来时，后一个拿到锁后必然看到已 +1 的 serverRev。
    if (!opts.force && opts.baseRev != null && Number(opts.baseRev) !== state.serverRev) {
      const err = new Error('文档已被其他窗口修改，请重新打开后再写');
      err.statusCode = 409;
      err.reason = 'conflict';
      err.currentRev = state.serverRev;
      throw err;
    }
    // 直接调用 saveDocument 的旧脚本可能没带 docId，沿用当前身份，别把状态写丢。
    if (doc.docId == null && state.doc && state.doc.docId != null) {
      doc.docId = state.doc.docId;
    }
    // 跨进程闸：只在本会话打开过/写过这个目标时才比对（见 assertDiskVersionUnchanged）。
    // force 只跳过 rev/nonce 闸，不跳过这道内容闸（force 是“同进程强制”，
    // 不该把另一个进程已经落盘的内容静默盖掉）。
    await assertDiskVersionUnchanged(out);
    const bytes = writeDocx(state.orig, doc);
    await atomicWriteFile(out, bytes);
    // 数据先 rename、meta 后写（崩溃顺序见 diskDocId 上方注释）。
    const nextRev = state.serverRev + 1;
    try {
      await writeSaveMeta(out, bytes, nextRev);
      setKnownTargetDocId(out, diskDocId(bytes));
    } catch (err) {
      // 凭据没写成：忘掉基线，本进程下次保存按“首次写”处理并补写 meta。
      forgetKnownTargetDocId(out);
      sessionLog(`save meta write failed (${path.basename(out)}): ${err && err.message}`);
    }
    state.doc = doc;
    state.dirty = false;
    state.lastSave = out;
    state.serverRev = nextRev;
    state.lastSaveAt = Date.now();
    await persistDocxSession(null);
    return { bytes: bytes.byteLength, path: path.basename(out), rev: state.serverRev, savedAt: state.lastSaveAt };
  });
}

async function ensureDoc() {
  if (!state.doc) await openDocument();
  return state.doc;
}

// ---------------------------------------------------------------------------
// 会话恢复：服务重启后把上传文档的 orig 和最近的模型拿回来。
// 顺序很重要——先 readDocx(source) 建 orig（styles/numbering/media 全在
// orig.files 里），再套 doc.json 的模型；失败就返回 false 让上层回落 sample1。
// ---------------------------------------------------------------------------
let docxRestoreTried = false;
let xlsxRestoreTried = false;

async function restoreDocxSession() {
  if (docxRestoreTried) return !!state.doc;
  docxRestoreTried = true;

  let raw;
  try {
    raw = await fs.readFile(SESSION_DOCX_SOURCE);
  } catch (err) {
    if (!err || err.code !== 'ENOENT') sessionLog(`docx source read failed: ${err && err.message}`);
    return false;
  }

  let parsed;
  try {
    parsed = readDocx(new Uint8Array(raw));
  } catch (err) {
    sessionLog(`docx source unreadable, fallback to sample: ${err && err.message ? err.message : err}`);
    return false;
  }

  let snapshot = null;
  try {
    snapshot = JSON.parse(await fs.readFile(SESSION_DOCX_MODEL, 'utf8'));
  } catch (err) {
    if (err && err.code !== 'ENOENT') sessionLog(`doc.json unreadable: ${err.message}`);
  }

  const hash = sha256Hex(raw);
  // 只接受确实属于这份 source 的快照；哈希对不上说明两份文件来自不同文档。
  const hashOk = !!(snapshot && snapshot.sourceHash && snapshot.sourceHash === hash);
  if (snapshot && !hashOk) {
    sessionLog('doc.json/source hash mismatch, ignoring model snapshot');
  }
  const model = hashOk && snapshot.doc && Array.isArray(snapshot.doc.sections)
    ? snapshot.doc
    : parsed.doc;

  state.orig = parsed;
  state.doc = structuredClone(model);
  // 快照里已经是 16 位 hex（上传文档=内容哈希，新建文档=一次性 id）就保留；
  // 老快照的 'doc1'/'D1' 没有身份含义，退回按 source 字节算内容哈希。
  const snapId = hashOk && snapshot && snapshot.doc ? snapshot.doc.docId : null;
  state.doc.docId = typeof snapId === 'string' && /^[0-9a-f]{16}$/.test(snapId)
    ? snapId
    : contentDocId(raw);
  state.openNonce = newOpenNonce();
  state.sourcePath = null;
  state.outPath = OUT_DOCX;
  state.fileName = hashOk && snapshot.name ? snapshot.name : 'document.docx';
  state.dirty = false;
  state.lastSave = null;
  state.serverRev = hashOk && Number.isFinite(Number(snapshot.serverRev))
    ? Number(snapshot.serverRev) : 1;
  state.lastSaveAt = hashOk && snapshot.savedAt ? snapshot.savedAt : null;
  state.sourceHash = hash;
  // 恢复的会话没有“打开的源路径”，但默认保存目标仍是 out.docx：采样其当前状态。
  setKnownTargetDocId(state.outPath, await readDiskDocId(state.outPath));
  return true;
}

async function restoreXlsxSession() {
  if (xlsxRestoreTried) return !!(xlsxState.wb && xlsxState.sheets);
  xlsxRestoreTried = true;

  // 优先用最近一次保存写出的字节（完整内容 + 样式），否则退回上传原始字节。
  let raw = null;
  let origin = 'state';
  try {
    raw = await fs.readFile(SESSION_XLSX_STATE);
  } catch (err) {
    if (err && err.code !== 'ENOENT') sessionLog(`xlsx state read failed: ${err.message}`);
  }
  if (!raw) {
    origin = 'source';
    try {
      raw = await fs.readFile(SESSION_XLSX_SOURCE);
    } catch (err) {
      if (!err || err.code !== 'ENOENT') sessionLog(`xlsx source read failed: ${err && err.message}`);
      return false;
    }
  }

  const hash = sha256Hex(raw);

  let parsed;
  try {
    parsed = await parseXlsxBytes(new Uint8Array(raw), 'xlsx');
  } catch (err) {
    sessionLog(`xlsx session unreadable, fallback to sample: ${err && err.message ? err.message : err}`);
    return false;
  }

  let meta = null;
  try {
    meta = JSON.parse(await fs.readFile(SESSION_XLSX_MODEL, 'utf8'));
  } catch (err) {
    if (err && err.code !== 'ENOENT') sessionLog(`xlsx.json unreadable: ${err.message}`);
  }

  // 没有 sourceHash 或与将要恢复的字节对不上，说明是上一份文档的旧状态：
  // 宁可丢弃回落到样例，也不能把 A 的表当成 B 恢复出来。
  if (!meta || !meta.sourceHash || meta.sourceHash !== hash) {
    sessionLog(`xlsx.json/source hash mismatch (${origin}), ignoring session`);
    return false;
  }

  xlsxState.orig = parsed;
  xlsxState.wb = parsed.wb;
  xlsxState.sheets = parsed.sheets;
  xlsxState.sourcePath = null;
  xlsxState.outPath = OUT_XLSX;
  xlsxState.fileName = (meta && meta.name) || 'workbook.xlsx';
  xlsxState.serverRev = meta && Number.isFinite(Number(meta.serverRev))
    ? Number(meta.serverRev) : 1;
  xlsxState.lastSaveAt = meta && meta.savedAt ? meta.savedAt : null;
  xlsxState.openNonce = newOpenNonce();
  xlsxState.sourceHash = hash;
  setKnownTargetDocId(xlsxState.outPath, await readDiskDocId(xlsxState.outPath));
  xlsxState.preview = buildXlsxPreview(xlsxState);
  return true;
}

// index.mjs 的 ensureLoaded / ensureXlsx 在回落样品前先调这个。
export async function restoreSession() {
  const [docx, xlsx] = await Promise.all([restoreDocxSession(), restoreXlsxSession()]);
  return { docx, xlsx };
}

// ---------------------------------------------------------------------------
// 浏览器文件 IO：按字节打开 / 新建空白 / 导出当前内存状态
// ---------------------------------------------------------------------------

export const MAX_OPEN_BYTES = 20 * 1024 * 1024;

// 文件名只用于显示和 Content-Disposition，绝不拼进磁盘路径。
export function displayFileName(raw, fallback) {
  const base = String(raw == null ? '' : raw)
    .replace(/[\\/]/g, '_')
    .replace(/[\u0000-\u001f\u007f]/g, '')
    .trim();
  return base || fallback;
}

export async function openDocxBytes(bytes, name) {
  if (!(bytes instanceof Uint8Array) || bytes.byteLength === 0) {
    const e = new Error('empty document bytes');
    e.statusCode = 400;
    throw e;
  }
  if (bytes.byteLength > MAX_OPEN_BYTES) {
    const e = new Error('document exceeds 20MB');
    e.statusCode = 413;
    throw e;
  }
  let parsed;
  try {
    parsed = readDocx(bytes);
  } catch (err) {
    const e = wrapOpenError('docx', err);
    if (e.statusCode == null) e.statusCode = 400;
    throw e;
  }

  state.orig = parsed;
  state.doc = structuredClone(parsed.doc);
  state.doc.docId = contentDocId(bytes);
  state.openNonce = newOpenNonce();
  state.sourcePath = null;
  state.outPath = OUT_DOCX;
  state.fileName = displayFileName(name, 'document.docx');
  state.dirty = false;
  state.lastSave = null;
  state.serverRev = 1;
  state.lastSaveAt = null;
  state.sourceHash = sha256Hex(bytes);
  setKnownTargetDocId(state.outPath, await readDiskDocId(state.outPath));

  // 原始字节落盘：重启后 readDocx 重建的 orig 才是这份文档，不是 sample1。
  await persistDocxSession(bytes);

  return {
    type: 'docx',
    name: state.fileName,
    doc: state.doc,
    layoutInput: state.doc,
    serverRev: state.serverRev,
    openNonce: state.openNonce,
    lastSaveAt: state.lastSaveAt,
  };
}

export async function newDocxDocument() {
  // writeDocx 需要一份 orig 做 XML 差分；拿样例文件当结构模板，
  // 再把文档模型换成 makeDoc() 的空文档，保存时会把样例块全部删掉。
  const raw = await fs.readFile(DEFAULT_DOCX);
  const orig = readDocx(new Uint8Array(raw));
  const doc = makeDoc();

  state.orig = orig;
  // 空白文档没有有意义的源字节哈希，给个一次性 id 即可；重点是别和样例撞。
  doc.docId = crypto.randomBytes(8).toString('hex');
  state.doc = doc;
  state.openNonce = newOpenNonce();
  state.sourcePath = null;
  state.outPath = OUT_DOCX;
  state.fileName = '未命名.docx';
  state.dirty = false;
  state.lastSave = null;
  state.serverRev = 1;
  state.lastSaveAt = null;
  state.sourceHash = sha256Hex(raw);
  setKnownTargetDocId(state.outPath, await readDiskDocId(state.outPath));

  // 新建文档也记会话：重启后恢复成这份空文档，而不是把旧上传文档翻出来。
  await persistDocxSession(raw);

  return {
    type: 'docx',
    name: state.fileName,
    doc,
    layoutInput: doc,
    serverRev: state.serverRev,
    openNonce: state.openNonce,
    lastSaveAt: state.lastSaveAt,
  };
}

export async function exportDocx() {
  const s = getState();
  if (!s.orig || !s.doc) await openDocument();
  if (!s.orig || !s.doc) throw new Error('document not loaded');
  return {
    bytes: writeDocx(s.orig, s.doc),
    name: s.fileName || 'document.docx',
  };
}

// ---------------------------------------------------------------------------
// 遍历 / 文本工具
// ---------------------------------------------------------------------------

function walkContainer(blocks, fn) {
  for (const b of blocks || []) {
    fn(b);
    if (b && b.type === 'table') {
      for (const row of b.rows || []) {
        for (const cell of row || []) walkContainer(cell && cell.blocks, fn);
      }
    }
  }
}

function walkBlocks(doc, fn) {
  for (const section of doc.sections || []) walkContainer(section.blocks, fn);
}

function blockText(block) {
  if (!block) return '';
  if (block.type === 'para') return (block.runs || []).map((r) => r.text || '').join('');
  if (block.type === 'image') return '[image]';
  if (block.type === 'table') {
    return (block.rows || [])
      .map((row) => (row || [])
        .map((cell) => (cell && cell.blocks ? cell.blocks.map(blockText).join('\n') : ''))
        .join('\t'))
      .join('\n');
  }
  return '';
}

// 页数估算：优先用真正的 layout.mjs（契约要求它必须在 node + 假 measure 下能跑），
// 模块还没就绪时退回一个粗略的行高估算。
// ---------------------------------------------------------------------------

const WIDE_RE = /[⺀-鿿　-〿豈-﫿＀-￯]/;
const isWide = (ch) => WIDE_RE.test(ch);

function approxMeasure(text, fontSpec) {
  const size = fontSpec && fontSpec.size ? fontSpec.size : 14;
  let w = 0;
  for (const ch of String(text)) w += isWide(ch) ? size : size * 0.55;
  return w;
}

async function estimatePages(doc) {
  try {
    const mod = await import(pathToFileURL(path.join(ROOT, 'web', 'layout.mjs')).href);
    if (typeof mod.layoutDocument === 'function') {
      const res = mod.layoutDocument(doc, { measure: approxMeasure });
      if (res && Array.isArray(res.pages) && res.pages.length) return res.pages.length;
    }
  } catch {
    // layout.mjs 还没写 / 依赖浏览器 API：忽略，用下面的粗略估算。
  }
  return roughPages(doc);
}

function roughPages(doc) {
  let pages = 0;
  for (const sec of doc.sections || []) {
    const m = sec.margins || { top: 1440, right: 1800, bottom: 1440, left: 1800 };
    const usableH = Math.max(1, twipToPx((sec.pageH || 16838) - (m.top || 0) - (m.bottom || 0)));
    const usableW = Math.max(1, twipToPx((sec.pageW || 11906) - (m.left || 0) - (m.right || 0)));
    let h = 0;

    const measurePara = (b) => {
      const st = (b.pStyle && doc.styles && doc.styles[b.pStyle]) || DEFAULT_PARA_STYLE;
      const text = blockText(b);
      let sizeHalf = st.size || 21;
      for (const run of b.runs || []) if (run.size) sizeHalf = run.size;
      const sizePx = halfPtToPx(sizeHalf);
      const indentL = twipToPx((b.indentLeft != null ? b.indentLeft : st.indentLeft) || 0);
      const indentF = twipToPx((b.indentFirst != null ? b.indentFirst : st.indentFirst) || 0);
      const width = Math.max(20, usableW - indentL - Math.max(0, indentF));
      let lines = 1;
      let w = 0;
      for (const ch of text) {
        const cw = isWide(ch) ? sizePx : sizePx * 0.55;
        if (w + cw > width) { lines += 1; w = cw; } else { w += cw; }
      }
      const lv = st.lineValue || 240;
      let lineH;
      if (st.lineRule === 'exact') lineH = ptToPx(lv / 20);
      else if (st.lineRule === 'atLeast') lineH = Math.max(ptToPx(lv / 20), sizePx * 1.2);
      else lineH = (lv / 240) * sizePx * 1.2;
      h += twipToPx((st.spaceBefore || 0) + (st.spaceAfter || 0)) + lines * lineH;
    };

    const walk = (blocks) => {
      for (const b of blocks || []) {
        if (!b) continue;
        if (b.type === 'para') {
          measurePara(b);
        } else if (b.type === 'image') {
          h += emuToPx(b.height || 0);
        } else if (b.type === 'table') {
          let tableH = 0;
          for (const row of b.rows || []) {
            let rowH = 0;
            for (const cell of row || []) {
              const saved = h;
              h = 0;
              walk(cell && cell.blocks);
              rowH = Math.max(rowH, h);
              h = saved;
            }
            tableH += rowH || halfPtToPx(21) * 1.2;
          }
          h += tableH;
        }
      }
    };

    walk(sec.blocks);
    pages += Math.max(1, Math.ceil(h / usableH));
  }
  return Math.max(1, pages);
}

// ---------------------------------------------------------------------------
// 只读工具
// ---------------------------------------------------------------------------

function headingLevel(block, doc) {
  const st = block.pStyle && doc.styles ? doc.styles[block.pStyle] : null;
  const raw = block.outlineLvl != null ? block.outlineLvl : (st && st.outlineLvl);
  if (raw != null && raw !== '') {
    const n = Number(raw);
    if (Number.isFinite(n)) return n + 1; // OOXML outlineLvl 是 0-based
  }
  const ids = [block.pStyle, st && st.name].filter(Boolean).map(String);
  for (const id of ids) {
    const m = /(?:heading|标题)\s*([1-9])/i.exec(id);
    if (m) return Number(m[1]);
  }
  return null;
}

function outline(doc) {
  const out = [];
  walkBlocks(doc, (b) => {
    if (!b || b.type !== 'para') return;
    const level = headingLevel(b, doc);
    if (!level) return;
    out.push({ blockId: b.id, level, text: blockText(b).trim() });
  });
  return out;
}

const MAX_BLOCK_CHARS = 4000;

function readableBlock(b) {
  const text = blockText(b);
  const truncated = text.length > MAX_BLOCK_CHARS;
  // 公式在 docx 里是 inline atom：doc_read 只能给出占位，拿不到计算结果。
  // formulaOnly 明确告诉 AI「这里只有公式对象，没有可直接引用的值」。
  const hasFormula = Array.isArray(b.inlineAtoms)
    && b.inlineAtoms.some((atom) => atom && atom.kind === 'formula');
  const numbered = b.type === 'para' && b.numId != null;
  return {
    blockId: b.id,
    type: b.type,
    ...(b.type === 'para' && b.pStyle ? { pStyle: b.pStyle } : {}),
    // 多级编号：只有真的有编号（numId 非空）才带整套字段，普通段落一个都不带。
    // 曾经 ilvl 独立判断，导致所有普通段落都挂着 ilvl:0，误导调用方。
    ...(numbered ? { numId: b.numId } : {}),
    ...(numbered && b.ilvl != null ? { ilvl: b.ilvl } : {}),
    ...(numbered && b.numFmt != null ? { numFmt: b.numFmt } : {}),
    ...(numbered && b.lvlText != null ? { lvlText: b.lvlText } : {}),
    ...(numbered && b.numberingText != null ? { numberingText: b.numberingText } : {}),
    text: truncated ? text.slice(0, MAX_BLOCK_CHARS) : text,
    ...(truncated ? { truncated: true } : {}),
    ...(hasFormula ? { formulaOnly: true } : {}),
  };
}

function readBlocks(doc, blockIds, limit) {
  const all = [];
  walkBlocks(doc, (b) => all.push(b));
  const total = all.length;

  // blockIds: [] 是明确的「一块都不要」，不能当成没传而回落成读前 limit 块。
  if (Array.isArray(blockIds)) {
    // 去重保序：同一个 id 传 30 遍也只回一块。
    const unique = [];
    const seen = new Set();
    for (const id of blockIds) {
      if (seen.has(id)) continue;
      seen.add(id);
      unique.push(id);
    }
    const byId = new Map(all.map((b) => [b.id, b]));
    // limit 是 Infinity 时 slice 会原样返回全部（blockIds 模式不给默认 20）。
    const ids = limit === 0 ? [] : unique.slice(0, limit);
    const picked = [];
    for (const id of ids) {
      const b = byId.get(id);
      if (b) picked.push(b);
    }
    const blocks = picked.map(readableBlock);
    // 未知 id 一律校验并报告，limit:0 把返回块砍光时也不能吞掉 notFound。
    const notFound = unique.filter((id) => !byId.has(id));
    // 两种模式统一：truncated 既表示被 limit 砍，也表示某块文本超长被截。
    // 未知 id 不算“被 limit 砍掉的块”：只有真正存在的块因 limit 没返回时才 true。
    const dropped = unique.slice(ids.length);
    const cutByLimit = limit !== 0 && dropped.some((id) => byId.has(id));
    const truncated = cutByLimit || blocks.some((b) => b.truncated);
    return { blocks, total, returned: blocks.length, truncated, notFound };
  }

  const picked = all.slice(0, limit);
  const blocks = picked.map(readableBlock);
  // limit=0 是合法调用：明确回 0 块，且不标 truncated（契约要求）。
  const truncated = limit > 0 && (total > limit || blocks.some((b) => b.truncated));
  return { blocks, total, returned: blocks.length, truncated };
}

const MAX_SEARCH_HITS = 200;

function searchDoc(doc, q, caseSensitive = false) {
  const needle = caseSensitive ? String(q == null ? '' : q) : String(q == null ? '' : q).toLowerCase();
  if (!needle) return { hits: [], total: 0, returned: 0, truncated: false };
  const hits = [];
  let total = 0;
  walkBlocks(doc, (b) => {
    if (!b || b.type !== 'para') return;
    // 按整段拼接文本搜索，命中跨 run 的词也能找到；再把起点映射回 run。
    const { full, spans } = concatRuns(b.runs || []);
    const hay = caseSensitive ? full : full.toLowerCase();
    let from = 0;
    for (;;) {
      const at = hay.indexOf(needle, from);
      if (at < 0) break;
      total += 1;
      if (hits.length < MAX_SEARCH_HITS) {
        const loc = locate(spans, at);
        const runIndex = loc ? loc.ri : 0;
        const charIndex = loc ? loc.off : 0;
        const snippet = full
          .slice(Math.max(0, at - 24), Math.min(full.length, at + needle.length + 24))
          .replace(/\s+/g, ' ')
          .trim();
        hits.push({ blockId: b.id, runIndex, charIndex, snippet });
      }
      from = at + Math.max(1, needle.length);
    }
  });
  return { hits, total, returned: hits.length, truncated: total > hits.length };
}

// ---------------------------------------------------------------------------
// 写工具：跨 run 的文本替换（保留第一个命中 run 的格式）
// ---------------------------------------------------------------------------

function concatRuns(runs) {
  let full = '';
  const spans = [];
  runs.forEach((run, ri) => {
    const t = run.text || '';
    spans.push({ start: full.length, end: full.length + t.length, ri });
    full += t;
  });
  return { full, spans };
}

function locate(spans, pos) {
  for (const s of spans) {
    if (pos >= s.start && pos < s.end) return { ri: s.ri, off: pos - s.start };
  }
  return null;
}

function replaceInRuns(runs, find, replace, remaining) {
  if (!find || remaining <= 0) return 0;
  let count = 0;
  let searchFrom = 0;
  while (count < remaining) {
    const { full, spans } = concatRuns(runs);
    const at = full.indexOf(find, searchFrom);
    if (at < 0) break;
    const a = locate(spans, at);
    const b = locate(spans, at + find.length - 1);
    if (!a || !b) break;

    const first = a.ri;
    const last = b.ri;
    const prefix = (runs[first].text || '').slice(0, a.off);
    const suffix = (runs[last].text || '').slice(b.off + 1);

    if (first === last) {
      runs[first].text = prefix + replace + suffix;
    } else {
      runs[first].text = prefix + replace;
      for (let k = first + 1; k < last; k += 1) runs[k].text = '';
      runs[last].text = suffix;
    }
    count += 1;
    searchFrom = at + replace.length;
  }
  return count;
}

function replaceDocText(doc, find, replace, limit) {
  let total = 0;
  const visit = (blocks) => {
    for (const b of blocks || []) {
      if (total >= limit) return;
      if (!b) continue;
      if (b.type === 'para') {
        total += replaceInRuns(b.runs || [], find, replace, limit - total);
      } else if (b.type === 'table') {
        for (const row of b.rows || []) {
          for (const cell of row || []) visit(cell && cell.blocks);
        }
      }
    }
  };
  for (const sec of doc.sections || []) {
    visit(sec.blocks);
    if (total >= limit) break;
  }
  return total;
}

function findContainer(blocks, id) {
  for (let i = 0; i < (blocks || []).length; i += 1) {
    const b = blocks[i];
    if (b.id === id) return { list: blocks, index: i, block: b };
    if (b && b.type === 'table') {
      for (const row of b.rows || []) {
        for (const cell of row || []) {
          const found = findContainer(cell && cell.blocks, id);
          if (found) return found;
        }
      }
    }
  }
  return null;
}

function insertAfter(doc, afterId, text, styleId) {
  const para = makePara(
    [makeRun(text == null ? '' : String(text))],
    styleId ? { pStyle: styleId } : {},
  );
  for (const sec of doc.sections || []) {
    const loc = findContainer(sec.blocks, afterId);
    if (loc) {
      loc.list.splice(loc.index + 1, 0, para);
      return para;
    }
  }
  // 锚点必须存在：以前找不到就悄悄追加到文末，调用方以为插对了位置。
  if (!doc.sections || !doc.sections.length) {
    throw toolError('INVALID_ARGUMENT', '文档没有可插入的 section', { field: 'afterBlockId' });
  }
  throw toolError('NOT_FOUND', `找不到 afterBlockId（afterBlockId not found）：${afterId}`,
    { afterBlockId: afterId, statusCode: 404 });
}


// ---------------------------------------------------------------------------
// 可选依赖模块：xlsx / pdf 模块可能还没落地。
// 动态 import + try/catch，缺模块时只让对应工具返回明确错误，MCP server 照常启动。
// ---------------------------------------------------------------------------

async function loadOptionalModule(rel) {
  try {
    return await import(pathToFileURL(path.join(ROOT, rel)).href);
  } catch (err) {
    const e = new Error(
      `依赖模块 ${rel} 尚未就绪：${err && err.message ? err.message : String(err)}`,
    );
    e.statusCode = 503;
    throw e;
  }
}

// ---------------------------------------------------------------------------
// XLSX：state 生命周期 + 只读/写工具
// ---------------------------------------------------------------------------

function firstSheet(sheets) {
  const it = sheets && sheets.values ? sheets.values().next() : { done: true };
  return it.done ? null : it.value;
}

export async function openXlsx(filePath = DEFAULT_XLSX) {
  const mod = await loadOptionalModule('server/xlsx-read.mjs');
  if (typeof mod.readXlsx !== 'function') {
    throw new Error('server/xlsx-read.mjs 没有导出 readXlsx');
  }
  const resolved = path.isAbsolute(filePath) ? filePath : path.resolve(ROOT, filePath);
  const raw = await fs.readFile(resolved);
  let parsed;
  try {
    parsed = mod.readXlsx(new Uint8Array(raw));
  } catch (err) {
    throw wrapOpenError('xlsx', err);
  }
  if (!parsed || !parsed.wb || !(parsed.sheets instanceof Map)) {
    throw new Error('readXlsx 返回结构不对：需要 { wb, sheets: Map }');
  }
  // 打开新工作簿：先清掉上一份保存留下的 state 字节，重启才不会翻出旧表。
  await clearXlsxStateBytes();
  xlsxState.orig = parsed;
  xlsxState.wb = parsed.wb;
  xlsxState.sheets = parsed.sheets;
  xlsxState.sourcePath = resolved;
  xlsxState.outPath = OUT_XLSX;
  xlsxState.fileName = path.basename(resolved);
  xlsxState.serverRev = 1;
  xlsxState.openNonce = newOpenNonce();
  xlsxState.sourceHash = sha256Hex(raw);
  // 打开过这个路径才建立该路径的基线（源与 out.xlsx 不同则分别采样）。
  setKnownTargetDocId(resolved, diskDocId(raw));
  setKnownTargetDocId(xlsxState.outPath, await readDiskDocId(xlsxState.outPath));
  xlsxState.lastSaveAt = null;
  xlsxState.preview = buildXlsxPreview(xlsxState);

  await persistXlsxSession(raw);

  const sh = firstSheet(parsed.sheets);
  return {
    sheetCount: parsed.sheets.size,
    names: [...parsed.sheets.values()].map((s) => s.name),
    rows: sh ? sh.rowCount || 0 : 0,
    cols: sh ? sh.colCount || 0 : 0,
    path: path.basename(resolved),
    outPath: path.basename(xlsxState.outPath || OUT_XLSX),
    serverRev: xlsxState.serverRev,
    openNonce: xlsxState.openNonce,
    lastSaveAt: xlsxState.lastSaveAt,
  };
}

async function ensureXlsx() {
  if (xlsxState.wb && xlsxState.sheets) return xlsxState;
  // 重启后先尝试恢复上传/最近保存的工作簿，失败才回落 sample1。
  if (!xlsxRestoreTried) await restoreXlsxSession();
  if (!xlsxState.wb || !xlsxState.sheets) await openXlsx(DEFAULT_XLSX);
  return xlsxState;
}

// 首屏只回前 XLSX_PREVIEW_ROWS 行。5 万行 x 20 列的整表 JSON 有 60MB+，
// 浏览器光解析和布局就能卡几秒；其余行走 GET /api/xlsx/rows 按需拉。
const XLSX_PREVIEW_ROWS = 1000;
const XLSX_ROWS_MAX = 2000;

function rowIndexOf(key) {
  const colon = key.indexOf(':');
  const r = colon > 0 ? Number(key.slice(0, colon)) : NaN;
  return Number.isFinite(r) ? r : -1;
}

function previewSheet(sh) {
  const cells = {};
  let previewCells = 0;
  let cellCount = 0;
  for (const [key, cell] of Object.entries(sh.cells || {})) {
    cellCount += 1;
    const r = rowIndexOf(key);
    if (r >= 0 && r < XLSX_PREVIEW_ROWS) {
      cells[key] = cell;
      previewCells += 1;
    }
  }
  const rowHeights = {};
  for (const [r, h] of Object.entries(sh.rowHeights || {})) {
    if (Number(r) < XLSX_PREVIEW_ROWS) rowHeights[r] = h;
  }
  return {
    ...sh,
    cells,
    rowHeights,
    // rowMeta 只有回写用得上，留在服务端；别让 5 万行的属性串跟着首屏走。
    rowMeta: {},
    loadedRanges: [[0, XLSX_PREVIEW_ROWS - 1]],
    cellCount,
    previewCells,
  };
}

function buildXlsxPreview(st) {
  const sheets = {};
  for (const [id, sh] of st.sheets) sheets[id] = previewSheet(sh);
  return { wb: st.wb, sheets };
}

export async function apiXlsx() {
  const st = await ensureXlsx();
  // 过滤 100 万个格子约 55ms，每次 GET 都重算会吃掉 300ms 预算的一大半；
  // 缓存到下一次 open/save 为止。
  if (!st.preview) st.preview = buildXlsxPreview(st);
  return st.preview;
}

// 按行拉取：sheet 可以是 id / name / 0 基 index。返回该区间的稀疏 cells。
export async function xlsxRows(sheetKey, start, count) {
  const st = await ensureXlsx();
  let sh;
  try {
    sh = findSheet(st.sheets, sheetKey);
  } catch (err) {
    if (err && err.statusCode == null) err.statusCode = 404;
    throw err;
  }
  let s = Number(start);
  let n = Number(count);
  if (!Number.isFinite(s) || s < 0) s = 0;
  s = Math.floor(s);
  if (!Number.isFinite(n) || n <= 0) n = XLSX_PREVIEW_ROWS;
  n = Math.min(Math.floor(n), XLSX_ROWS_MAX);
  const end = s + n;
  const cells = {};
  for (const [key, cell] of Object.entries(sh.cells || {})) {
    const r = rowIndexOf(key);
    if (r >= s && r < end) cells[key] = cell;
  }
  const rowHeights = {};
  for (const [r, h] of Object.entries(sh.rowHeights || {})) {
    const rn = Number(r);
    if (rn >= s && rn < end) rowHeights[r] = h;
  }
  return {
    sheet: sh.id,
    name: sh.name,
    start: s,
    count: n,
    end,
    rowCount: Number(sh.rowCount) || 0,
    colCount: Number(sh.colCount) || 0,
    cells,
    rowHeights,
  };
}

function cloneSheets(sheets) {
  const out = new Map();
  for (const [id, sh] of sheets || []) out.set(id, structuredClone(sh));
  return out;
}

function normalizeLoadedRanges(ranges) {
  if (!Array.isArray(ranges)) return [];
  const out = [];
  for (const r of ranges) {
    if (!Array.isArray(r) || r.length < 2) continue;
    const a = Math.floor(Number(r[0]));
    const b = Math.floor(Number(r[1]));
    if (Number.isFinite(a) && Number.isFinite(b) && b >= 0) {
      out.push([Math.min(a, b), Math.max(a, b)]);
    }
  }
  return out;
}

function workbookSheetIds(wb) {
  return (wb && Array.isArray(wb.sheets) ? wb.sheets : [])
    .map((sh) => (sh && sh.id != null ? String(sh.id) : ''))
    .join('\u0000');
}

export async function saveXlsx(body = {}) {
  const st = await ensureXlsx();
  const out = st.outPath || OUT_XLSX;

  return withSaveLock(out, async () => {
    // nonce 闸：这个标签打开时看到的是哪一份工作簿？服务端已经换过就拒。
    if (!body.force && body.baseNonce != null && body.baseNonce !== xlsxState.openNonce) {
      const e = new Error('工作簿已被其他窗口替换（本窗口打开后文件已被换掉），请重新打开后再写');
      e.statusCode = 409;
      e.reason = 'document-changed';
      throw e;
    }
    // 版本闸：两个标签用同一 baseRev 保存时，只有先拿到锁的那个成功。
    if (!body.force && body.baseRev != null
      && Number(body.baseRev) !== xlsxState.serverRev) {
      const e = new Error('工作簿已被其他窗口修改，请重新打开后再写');
      e.statusCode = 409;
      e.reason = 'conflict';
      e.currentRev = xlsxState.serverRev;
      throw e;
    }
    const mod = await loadOptionalModule('server/xlsx-write.mjs');
    if (typeof mod.writeXlsx !== 'function') {
      throw new Error('server/xlsx-write.mjs 没有导出 writeXlsx');
    }

    let wb = st.wb;
    if (body && body.wb != null) {
      if (typeof body.wb !== 'object' || !Array.isArray(body.wb.sheets)) {
        const e = new Error('body.wb must be a Workbook with sheets[]');
        e.statusCode = 400;
        throw e;
      }
      if (!st.wb) {
        const e = new Error('工作簿尚未打开，请先调用 xlsx_open');
        e.statusCode = 409;
        throw e;
      }
      // 工作表 id 集合必须和当前工作簿一致，防止把别的 wb 写进来。
      if (workbookSheetIds(body.wb) !== workbookSheetIds(st.wb)) {
        const e = new Error('工作簿不匹配：提交的 sheet 不属于当前打开的工作簿，请重新打开后再写');
        e.statusCode = 409;
        e.reason = 'document-changed';
        throw e;
      }
      wb = body.wb;
    }

    let sheets = st.sheets;
    if (body && body.sheets && typeof body.sheets === 'object') {
      if (body.sheets instanceof Map) {
        sheets = body.sheets;
      } else {
        // 前端只持有首屏 + 按需拉过的行。带 loadedRanges 的 sheet 必须按行
        // 合并：没加载的行原样保留，不然一次保存就把 60MB 表覆盖成半张空表。
        // 只浅拷被改动的 sheet，整表 structuredClone 一千万格要好几秒。
        sheets = new Map(st.sheets);
        for (const [id, incoming] of Object.entries(body.sheets)) {
          if (!incoming || typeof incoming !== 'object') continue;
          const cur = sheets.get(id);
          if (!cur) { sheets.set(id, incoming); continue; }
          // rowMeta 是服务端的原始 <row> 属性串，前端预览里没有真实内容；
          // 不能被空对象盖掉，否则回写会丢隐藏行/样式等属性。
          const { cells, loadedRanges, rowMeta, ...rest } = incoming;
          const next = { ...cur, ...rest };
          const ranges = normalizeLoadedRanges(loadedRanges);
          if (ranges.length && cells && typeof cells === 'object') {
            const mergedCells = {};
            for (const [key, cell] of Object.entries(cur.cells || {})) {
              const r = rowIndexOf(key);
              if (!(r >= 0 && ranges.some(([a, b]) => r >= a && r <= b))) {
                mergedCells[key] = cell;
              }
            }
            for (const [key, cell] of Object.entries(cells || {})) mergedCells[key] = cell;
            next.cells = mergedCells;
          } else if (cells && typeof cells === 'object') {
            next.cells = cells;
          }
          sheets.set(id, next);
        }
      }
    }

    await assertDiskVersionUnchanged(out);
    const bytes = mod.writeXlsx(st.orig, wb, sheets);
    await atomicWriteFile(out, bytes);
    // 数据先 rename、meta 后写（同 docx）。
    const nextRev = st.serverRev + 1;
    try {
      await writeSaveMeta(out, bytes, nextRev);
      setKnownTargetDocId(out, diskDocId(bytes));
    } catch (err) {
      forgetKnownTargetDocId(out);
      sessionLog(`save meta write failed (${path.basename(out)}): ${err && err.message}`);
    }
    st.wb = wb;
    st.sheets = sheets;
    st.preview = null;
    st.serverRev = nextRev;
    st.lastSaveAt = Date.now();
    // 留一份刚写出的字节，重启后直接恢复完整工作簿（比整表 JSON 省得多）。
    await persistXlsxStateBytes(bytes);
    await persistXlsxSession(null);
    return {
      bytes: bytes.byteLength != null ? bytes.byteLength : bytes.length,
      path: path.basename(out),
      rev: st.serverRev,
      savedAt: st.lastSaveAt,
    };
  });
}

// 最小可用 xlsx：1 个空工作表。手写 OOXML 包再用 readXlsx 读回来，
// 这样 orig.files 完整，后续 writeXlsx 回写不需要任何磁盘模板。
function emptyXlsxBytes() {
  const enc = (s) => Buffer.from(s, 'utf8');
  const files = new Map();
  files.set('[Content_Types].xml', enc(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`));
  files.set('_rels/.rels', enc(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`));
  files.set('xl/workbook.xml', enc(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`));
  files.set('xl/_rels/workbook.xml.rels', enc(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`));
  files.set('xl/worksheets/sheet1.xml', enc(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>`));
  files.set('xl/styles.xml', enc(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>`));
  return new Uint8Array(zip(files));
}

async function parseXlsxBytes(bytes, label) {
  const mod = await loadOptionalModule('server/xlsx-read.mjs');
  if (typeof mod.readXlsx !== 'function') {
    throw new Error('server/xlsx-read.mjs 没有导出 readXlsx');
  }
  if (!(bytes instanceof Uint8Array) || bytes.byteLength === 0) {
    const e = new Error('empty workbook bytes');
    e.statusCode = 400;
    throw e;
  }
  if (bytes.byteLength > MAX_OPEN_BYTES) {
    const e = new Error('workbook exceeds 20MB');
    e.statusCode = 413;
    throw e;
  }
  let parsed;
  try {
    parsed = mod.readXlsx(bytes);
  } catch (err) {
    const e = wrapOpenError('xlsx', err);
    if (e.statusCode == null) e.statusCode = 400;
    throw e;
  }
  if (!parsed || !parsed.wb || !(parsed.sheets instanceof Map)) {
    const e = new Error('readXlsx returned unexpected shape');
    e.statusCode = 400;
    throw e;
  }
  return parsed;
}

async function installXlsxParsed(parsed, name, rawSource) {
  // 新文档先清掉旧 state 字节；xlsx.json 的 sourceHash 随后指向新 source。
  await clearXlsxStateBytes();
  xlsxState.orig = parsed;
  xlsxState.wb = parsed.wb;
  xlsxState.sheets = parsed.sheets;
  xlsxState.sourcePath = null;
  xlsxState.outPath = OUT_XLSX;
  xlsxState.fileName = displayFileName(name, 'workbook.xlsx');
  xlsxState.serverRev = 1;
  xlsxState.openNonce = newOpenNonce();
  xlsxState.sourceHash = rawSource ? sha256Hex(rawSource) : null;
  setKnownTargetDocId(xlsxState.outPath, await readDiskDocId(xlsxState.outPath));
  xlsxState.lastSaveAt = null;
  xlsxState.preview = buildXlsxPreview(xlsxState);
  await persistXlsxSession(rawSource || null);
  return {
    type: 'xlsx',
    name: xlsxState.fileName,
    wb: xlsxState.preview.wb,
    sheets: xlsxState.preview.sheets,
    serverRev: xlsxState.serverRev,
    openNonce: xlsxState.openNonce,
    lastSaveAt: xlsxState.lastSaveAt,
  };
}

export async function openXlsxBytes(bytes, name) {
  const parsed = await parseXlsxBytes(bytes, 'xlsx');
  return installXlsxParsed(parsed, name, bytes);
}

export async function newXlsxWorkbook() {
  const empty = emptyXlsxBytes();
  const parsed = await parseXlsxBytes(empty, 'xlsx');
  return installXlsxParsed(parsed, '未命名.xlsx', empty);
}

export async function exportXlsx() {
  const st = await ensureXlsx();
  const mod = await loadOptionalModule('server/xlsx-write.mjs');
  if (typeof mod.writeXlsx !== 'function') {
    throw new Error('server/xlsx-write.mjs 没有导出 writeXlsx');
  }
  return {
    bytes: mod.writeXlsx(st.orig, st.wb, st.sheets),
    name: st.fileName || 'workbook.xlsx',
  };
}

function findSheet(sheets, key) {
  if (key == null || key === '') {
    const sh = firstSheet(sheets);
    if (!sh) throw toolError('NOT_FOUND', '工作簿没有工作表', { statusCode: 404 });
    return sh;
  }
  const text = String(key);
  for (const sh of sheets.values()) {
    if (sh.id === text || sh.name === text) return sh;
  }
  const n = Number(text);
  if (Number.isInteger(n)) {
    for (const sh of sheets.values()) if (sh.index === n) return sh;
  }
  throw toolError('NOT_FOUND', `找不到工作表（sheet not found）：${text}`,
    { sheet: key, statusCode: 404 });
}

function colToIndex(letters) {
  let n = 0;
  for (const ch of String(letters).toUpperCase()) {
    const v = ch.charCodeAt(0) - 64;
    if (v < 1 || v > 26) {
      throw toolError('INVALID_ARGUMENT', `列字母不合法：${describeArg(letters)}`,
        { columnName: letters });
    }
    n = n * 26 + v;
  }
  return n - 1;
}

function indexToCol(index) {
  let i = index + 1;
  let s = '';
  while (i > 0) {
    const r = (i - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    i = Math.floor((i - 1) / 26);
  }
  return s;
}

function parseA1(ref) {
  const m = /^\$?([A-Za-z]+)\$?(\d+)$/.exec(String(ref == null ? '' : ref).trim());
  if (!m) {
    throw toolError('INVALID_ARGUMENT', `单元格地址不合法：${describeArg(ref)}`, { cell: ref });
  }
  return { c: colToIndex(m[1]), r: Number(m[2]) - 1 };
}

function refOf(r, c) {
  return `${indexToCol(c)}${r + 1}`;
}

function parseRange(range) {
  const text = String(range == null ? '' : range).trim();
  if (!text) return null;
  const parts = text.split(':');
  if (parts.length > 2 || parts.some((part) => !part.trim())) {
    throw toolError('INVALID_ARGUMENT', `区域地址不合法：${describeArg(range)}`, { range });
  }
  const a = parseA1(parts[0]);
  const b = parts.length > 1 ? parseA1(parts[1]) : a;
  return {
    r1: Math.min(a.r, b.r),
    c1: Math.min(a.c, b.c),
    r2: Math.max(a.r, b.r),
    c2: Math.max(a.c, b.c),
  };
}

function cellText(cell) {
  if (!cell) return null;
  if (cell.v != null) return cell.v;
  if (cell.f != null) return `=${cell.f}`;
  return null;
}

const XLSX_READ_MAX_ROWS = 200;
const XLSX_READ_MAX_COLS = 60;
// Excel 的硬边界（XFD1048576）。写入前必须先挡，否则 1e12 行这种引用会让
// rowCount/colCount 直接写到越界值，保存出来的 xlsx 连 Excel 都打不开。
const XLSX_MAX_ROWS = 1048576;
const XLSX_MAX_COLS = 16384;
// 单次 xlsx_read 的 JSON 输出硬上限：200x60 个长字符串也能撑到几 MB，
// MCP 客户端和模型上下文都吃不消。超了从尾部砍行/列并标 truncated。
const XLSX_READ_MAX_BYTES = 256 * 1024;

function capReadBytes(result, box) {
  if (Buffer.byteLength(JSON.stringify(result), 'utf8') <= XLSX_READ_MAX_BYTES) return result;

  const out = {
    ...result,
    cells: result.cells.map((row) => row.slice()),
    truncated: true,
  };
  // formulas[] 由 cells 派生，先摘出来不参与 size 计算：否则被砍掉的行里的公式
  // 会把截断推得更狠。等最终范围定下来再按范围过滤，保证 formulas 全部落在 cells 内。
  const formulas = Array.isArray(result.formulas) ? result.formulas : null;
  if (formulas) delete out.formulas;
  const size = () => Buffer.byteLength(JSON.stringify(out), 'utf8');

  // 先砍行，再砍列，至少留 1x1。
  while (out.cells.length > 1 && size() > XLSX_READ_MAX_BYTES) out.cells.pop();
  while (out.cells.some((row) => row.length > 1) && size() > XLSX_READ_MAX_BYTES) {
    for (const row of out.cells) row.pop();
  }
  // 单个超长单元格仍可能越界，直接把字符串截到 1KB。
  if (size() > XLSX_READ_MAX_BYTES) {
    for (const row of out.cells) {
      for (let i = 0; i < row.length; i += 1) {
        if (typeof row[i] === 'string' && row[i].length > 1024) row[i] = row[i].slice(0, 1024);
      }
    }
  }

  const r2 = box.r1 + Math.max(0, out.cells.length - 1);
  const c2 = box.c1 + Math.max(0, (out.cells[0] || []).length - 1);
  out.range = `${refOf(box.r1, box.c1)}:${refOf(r2, c2)}`;

  if (formulas) {
    // 只保留仍存在于最终 cells 范围内的公式，避免指向已被砍掉的格子。
    const kept = formulas.filter((f) => {
      let p;
      try { p = parseA1(f.cell); } catch { return false; }
      return p.r >= box.r1 && p.r <= r2 && p.c >= box.c1 && p.c <= c2;
    }).map((f) => ({
      ...f,
      ...(typeof f.formula === 'string' && f.formula.length > 1024
        ? { formula: f.formula.slice(0, 1024) } : {}),
      ...(typeof f.value === 'string' && f.value.length > 1024
        ? { value: f.value.slice(0, 1024) } : {}),
    }));
    // 极端情况下 formulas 自身也可能撑爆上限：从尾部丢，仍保持范围子集。
    while (kept.length > 1 && Buffer.byteLength(JSON.stringify({ ...out, formulas: kept }), 'utf8') > XLSX_READ_MAX_BYTES) {
      kept.pop();
    }
    if (kept.length && Buffer.byteLength(JSON.stringify({ ...out, formulas: kept }), 'utf8') > XLSX_READ_MAX_BYTES) {
      kept.length = 0;
    }
    if (kept.length) out.formulas = kept;
  }
  return out;
}

function readSheet(sheets, sheetKey, range) {
  const sheet = findSheet(sheets, sheetKey);
  let box = parseRange(range);
  if (!box) {
    box = {
      r1: 0,
      c1: 0,
      r2: Math.max(0, (sheet.rowCount || 1) - 1),
      c2: Math.max(0, (sheet.colCount || 1) - 1),
    };
  }
  let truncated = false;
  if (box.r2 - box.r1 + 1 > XLSX_READ_MAX_ROWS) {
    box.r2 = box.r1 + XLSX_READ_MAX_ROWS - 1;
    truncated = true;
  }
  if (box.c2 - box.c1 + 1 > XLSX_READ_MAX_COLS) {
    box.c2 = box.c1 + XLSX_READ_MAX_COLS - 1;
    truncated = true;
  }
  const cells = [];
  const formulas = [];
  const store = sheet.cells || {};
  for (let r = box.r1; r <= box.r2; r += 1) {
    const row = [];
    for (let c = box.c1; c <= box.c2; c += 1) {
      const cell = store[`${r}:${c}`];
      const text = cellText(cell);
      row.push(text);
      // 只有两类要标：底层明确打了 cell.formulaOnly（求值失败、缓存不可靠），
      // 或没拿到缓存值、只能把公式本身当文本返回（=f）。#DIV/0!/#VALUE! 这类
      // 错误值是可靠的计算结果，不能当 formulaOnly 标。
      const isFormulaText = typeof text === 'string' && text.startsWith('=');
      if (cell && (cell.formulaOnly === true || isFormulaText)) {
        formulas.push({
          cell: refOf(r, c),
          formula: cell.f != null ? `=${cell.f}` : null,
          value: text,
          formulaOnly: true,
        });
      }
    }
    cells.push(row);
  }
  return capReadBytes({
    sheet: sheet.name,
    range: `${refOf(box.r1, box.c1)}:${refOf(box.r2, box.c2)}`,
    cells,
    ...(formulas.length ? { formulas } : {}),
    truncated,
  }, box);
}

const XLSX_SEARCH_MAX = 200;

function searchSheet(sheets, sheetKey, q, caseSensitive = false) {
  const rawNeedle = String(q == null ? '' : q);
  const needle = caseSensitive ? rawNeedle : rawNeedle.toLowerCase();
  if (!needle) return { hits: [], total: 0, returned: 0, truncated: false };
  const targets = sheetKey == null || sheetKey === ''
    ? [...sheets.values()]
    : [findSheet(sheets, sheetKey)];
  const hits = [];
  let total = 0;
  for (const sheet of targets) {
    for (const [key, cell] of Object.entries(sheet.cells || {})) {
      const text = cellText(cell);
      if (text == null) continue;
      const str = String(text);
      const hay = caseSensitive ? str : str.toLowerCase();
      if (!hay.includes(needle)) continue;
      total += 1;
      if (hits.length < XLSX_SEARCH_MAX) {
        const [r, c] = key.split(':').map(Number);
        hits.push({ sheet: sheet.name, cell: refOf(r, c), text: str });
      }
    }
  }
  return { hits, total, returned: hits.length, truncated: total > hits.length };
}

// 与 xlsx-write.mjs 的 escapeXml 同一套规则：剥掉 XML 1.0 非法 C0 控制字符，
// 保留 \t(09) \n(0A) \r(0D)。写入时就清洗内存值，避免 xlsx_read 回显原字符
// 而落盘已被剥离，造成内存/磁盘不一致。公式文本也按同一规则清洗（writeSheetCell）。
const INVALID_XML_CTRL_RE = /[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g;
function stripInvalidXmlChars(text) {
  return String(text).replace(INVALID_XML_CTRL_RE, '');
}

// 公式注入：= 开头的值若带 cmd| / DDE( / HYPERLINK( 默认拒绝，可用 rawValue:true 放行。
//
// 判定分两步：
//   1) 先把整串归一化（剥 XML 非法 C0 + 扩展零宽 + 首尾空白）再判断是否以 =
//      开头。否则 "\u0000=cmd|'!A0" 因为首字符不是 = 直接跳过。
//   2) 只保留字符串字面量之外的字符再匹配函数名/命令。=TEXT(A1,"cmd|") 里的
//      cmd| 是普通字符串，不该误拦；=DDE("cmd|") 的 DDE( 在引号外，仍会命中。
// 注意：判定用归一化结果，真正写进内存/落盘的公式文本在 writeSheetCell 里清洗。
const FORMULA_INJECTION_RE = /cmd\||DDE\(|HYPERLINK\(/i;
// 现有 200B-200D/FEFF 之外，补上 Word/Unicode 常见的不可见字符：
// 2060-2064（word joiner 等）、00AD（软连字符）、034F（组合用字形连接符）、
// 200E/200F（LRM/RLM）、180B/180E（蒙古文格式符）、FE00-FE0F（变体选择符）。
const ZERO_WIDTH_RE = /[\u200B-\u200D\uFEFF\u2060-\u2064\u00AD\u034F\u200E\u200F\u180B\u180E\uFE00-\uFE0F]/g;
function normalizeForFormulaInspection(value) {
  return String(value)
    .replace(INVALID_XML_CTRL_RE, '')
    .replace(ZERO_WIDTH_RE, '')
    .trim();
}

// 只留引号外的字符，并压缩引号外空白。Excel 用 "" 表示字符串里的一个引号，
// 连续两次翻转后状态不变，所以直接 toggle 即可。
function formulaScanText(normalized) {
  let out = '';
  let quoted = false;
  for (let i = 0; i < normalized.length; i += 1) {
    const ch = normalized[i];
    if (ch === '"') { quoted = !quoted; continue; }
    if (quoted) continue;
    if (/\s/.test(ch)) continue;
    out += ch;
  }
  return out;
}

function assertSafeFormulaValue(value, rawValue) {
  if (rawValue === true) return;
  if (typeof value !== 'string') return;
  const normalized = normalizeForFormulaInspection(value);
  if (!normalized.startsWith('=')) return;
  const m = FORMULA_INJECTION_RE.exec(formulaScanText(normalized));
  if (!m) return;
  throw toolError('INVALID_ARGUMENT',
    `value 疑似公式注入（命中 ${m[0]}），已拒绝写入；如确认可信，请传 rawValue: true 强制按公式写入`,
    { matched: m[0], hint: 'rawValue' });
}

async function writeSheetCell(sheets, sheetKey, cellRef, value) {
  const sheet = findSheet(sheets, sheetKey);
  const { r, c } = parseA1(cellRef);
  if (r < 0 || r >= XLSX_MAX_ROWS) {
    throw toolError('RANGE_OUT_OF_BOUNDS',
      `row out of bounds: ${r + 1} (valid 1..${XLSX_MAX_ROWS})`,
      { row: r + 1, maxRows: XLSX_MAX_ROWS });
  }
  if (c < 0 || c >= XLSX_MAX_COLS) {
    throw toolError('RANGE_OUT_OF_BOUNDS',
      `column out of bounds: ${refOf(0, c).replace(/\d+/g, '')} (valid A..XFD, max ${XLSX_MAX_COLS})`,
      { column: c + 1, maxCols: XLSX_MAX_COLS });
  }
  // 合并区只能写左上角锚点：写其它被覆盖的格子会在落盘时被 merge 裁掉，
  // 以前是 saved:true 但内容静默消失。这里明确拒绝并给出锚点地址。
  const merge = Array.isArray(sheet.merges)
    ? sheet.merges.find((m) => m && r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2)
    : null;
  if (merge && !(r === merge.r1 && c === merge.c1)) {
    const range = `${refOf(merge.r1, merge.c1)}:${refOf(merge.r2, merge.c2)}`;
    const anchor = refOf(merge.r1, merge.c1);
    throw toolError('INVALID_ARGUMENT',
      `${refOf(r, c)} 属于合并单元格区域 ${range}，写入会被丢弃；请写左上角格 ${anchor}`,
      { cell: refOf(r, c), mergedRange: range, anchor });
  }
  if (!sheet.cells) sheet.cells = {};
  const key = `${r}:${c}`;
  const old = sheet.cells[key];
  const styleId = old && old.s != null ? old.s : null;

  let v = value;
  let f = null;
  let t = 's';
  if (typeof value === 'number' && Number.isFinite(value)) {
    t = 'n';
  } else if (typeof value === 'boolean') {
    t = 'b';
  } else if (value == null) {
    v = null;
    t = 's';
  } else {
    const text = String(value);
    if (text.startsWith('=')) {
      v = null;
      // 内存里的公式文本必须和落盘同一口径清洗：=A1\u0000+B1 以前内存留 NUL、
      // 磁盘被 escapeXml 剥掉，读回来两份不一致。
      f = stripInvalidXmlChars(text.slice(1));
      t = 'n';
    } else {
      v = stripInvalidXmlChars(text);
      t = 's';
    }
  }

  sheet.cells[key] = { v, f, s: styleId, t };
  // 契约：rowCount/colCount 是已用区域 + 1 行/列余量。
  sheet.rowCount = Math.max(sheet.rowCount || 0, r + 2);
  sheet.colCount = Math.max(sheet.colCount || 0, c + 2);
  return { sheet: sheet.name, cell: refOf(r, c), value: v, formula: f };
}

// ---------------------------------------------------------------------------
// PDF：state 生命周期 + 工具
// ---------------------------------------------------------------------------

export function getPdfState() {
  return pdfState;
}

function pdfSummary(parsed, fileName) {
  const pages = parsed.pages || [];
  const textChars = pages.reduce((n, p) => n + String(p && p.text || '').length, 0);
  const pageCount = parsed.meta && parsed.meta.pageCount != null
    ? parsed.meta.pageCount
    : pages.length;
  // 文本层汇总：调用方不用逐页试就知道哪些页是纯图片/扫描页。
  const emptyPages = [];
  let pagesWithText = 0;
  pages.forEach((p, i) => {
    const chars = p && p.charCount != null ? p.charCount : String(p && p.text || '').length;
    const has = p && p.hasText != null ? p.hasText === true : chars > 0;
    if (has) pagesWithText += 1;
    else emptyPages.push(p && p.index != null ? p.index : i);
  });
  return {
    pageCount,
    encrypted: !!(parsed.meta && parsed.meta.encrypted),
    title: (parsed.meta && parsed.meta.title) || null,
    path: fileName,
    name: fileName,
    textChars,
    pagesWithText,
    emptyPages,
    // 扫描件：有页面但整份 PDF 提取不到任何字符，搜索/选中都不可能。
    scanned: pageCount > 0 && textChars === 0,
  };
}

async function parsePdfBytes(raw) {
  const mod = await loadOptionalModule('server/pdf-read.mjs');
  if (typeof mod.readPdf !== 'function') {
    throw new Error('server/pdf-read.mjs 没有导出 readPdf');
  }
  const parsed = await mod.readPdf(new Uint8Array(raw));
  if (!parsed || !Array.isArray(parsed.pages)) {
    throw new Error('readPdf 返回结构不对：需要 { pages: [] }');
  }
  return parsed;
}

// 上传/内存打开：字节直接进 pdfState，GET /api/pdf/file 之后读到的就是这一份。
export async function openPdfBytes(bytes, name = 'document.pdf') {
  const raw = bytes instanceof Uint8Array
    ? bytes
    : new Uint8Array(Buffer.isBuffer(bytes) ? bytes : Buffer.from(bytes));
  const parsed = await parsePdfBytes(raw);
  pdfState.buf = new Uint8Array(raw);
  pdfState.parsed = parsed;
  pdfState.sourcePath = null;
  pdfState.fileName = String(name || 'document.pdf');
  return pdfSummary(parsed, pdfState.fileName);
}

export async function openPdf(filePath = DEFAULT_PDF) {
  const resolved = path.isAbsolute(filePath) ? filePath : path.resolve(ROOT, filePath);
  const raw = await fs.readFile(resolved);
  const parsed = await parsePdfBytes(raw);
  pdfState.buf = new Uint8Array(raw);
  pdfState.parsed = parsed;
  pdfState.sourcePath = resolved;
  pdfState.fileName = path.basename(resolved);
  return pdfSummary(parsed, pdfState.fileName);
}

async function ensurePdf() {
  if (pdfState.parsed && pdfState.buf) return pdfState;
  await openPdf(DEFAULT_PDF);
  return pdfState;
}

// /api/pdf/file 只能返回当前打开的这份；还没打开过才回落 sample1。
export async function pdfFile() {
  const st = await ensurePdf();
  return {
    bytes: st.buf,
    name: st.fileName || 'sample1.pdf',
  };
}

export async function pdfInfo() {
  const st = await ensurePdf();
  const pages = (st.parsed.pages || []).map((p) => ({
    index: p.index,
    width: p.width,
    height: p.height,
    chars: String(p.text || '').length,
  }));
  const textChars = pages.reduce((n, p) => n + (Number(p.chars) || 0), 0);
  return {
    pageCount: st.parsed.meta && st.parsed.meta.pageCount != null
      ? st.parsed.meta.pageCount
      : pages.length,
    pages,
    textChars,
    scanned: pages.length > 0 && textChars === 0,
    name: st.fileName || 'sample1.pdf',
  };
}

export async function pdfText(page = 0) {
  const st = await ensurePdf();
  const pages = st.parsed.pages || [];
  const n = Number(page);
  if (!Number.isInteger(n) || n < 0 || n >= pages.length) {
    throw toolError('INVALID_ARGUMENT',
      `page out of range: ${page} (0..${Math.max(0, pages.length - 1)})`,
      { page });
  }
  const text = String(pages[n].text || '');
  const charCount = pages[n].charCount != null ? pages[n].charCount : text.length;
  const hasText = pages[n].hasText != null ? pages[n].hasText === true : charCount > 0;
  return { page: n, text, charCount, hasText };
}

const PDF_SEARCH_MAX = 200;

function pdfPageCount() {
  const parsed = pdfState.parsed;
  if (!parsed) return 0;
  if (parsed.meta && parsed.meta.pageCount != null) return parsed.meta.pageCount;
  return Array.isArray(parsed.pages) ? parsed.pages.length : 0;
}

function pdfSearch(q, caseSensitive = false) {
  const rawNeedle = String(q == null ? '' : q);
  const needle = caseSensitive ? rawNeedle : rawNeedle.toLowerCase();
  if (!needle) {
    return Promise.resolve({ hits: [], total: 0, returned: 0, truncated: false });
  }
  return ensurePdf().then((st) => {
    const hits = [];
    let total = 0;
    const pages = st.parsed.pages || [];
    for (let i = 0; i < pages.length; i += 1) {
      const text = String(pages[i].text || '');
      const hay = caseSensitive ? text : text.toLowerCase();
      let from = 0;
      for (;;) {
        const at = hay.indexOf(needle, from);
        if (at < 0) break;
        total += 1;
        if (hits.length < PDF_SEARCH_MAX) {
          const snippet = text
            .slice(Math.max(0, at - 40), Math.min(text.length, at + needle.length + 40))
            .replace(/\s+/g, ' ')
            .trim();
          hits.push({ page: i, snippet });
        }
        from = at + Math.max(1, needle.length);
      }
    }
    return { hits, total, returned: hits.length, truncated: total > hits.length };
  });
}

async function pdfOutline() {
  const st = await ensurePdf();
  if (!st.buf) return { error: 'pdf buffer is empty; call pdf_open first' };
  // 加密 PDF 和 pdf_text/pdf_search 走同一条错误语义：pdf-read 的 readPdf 会返回
  // meta.encrypted=true 的占位文档，这里不能再用 st.buf 重新 getDocument 然后
  // 把 "No password given" 吞成 {error}。passwordRequiredError 未从 pdf-read 导出，
  // 按同一份 code/文案在这里构造。
  if (st.parsed && st.parsed.meta && st.parsed.meta.encrypted) {
    const err = new Error('PDF 已加密，需要密码才能读取；当前未提供密码，无法提取文本、搜索或读取书签。');
    err.name = 'PDFEncryptedError';
    err.code = 'PDF_ENCRYPTED';
    err.encrypted = true;
    throw err;
  }
  let pdfjs;
  try {
    const rel = path.join('vendor', 'pdfjs', 'legacy', 'build', 'pdf.mjs');
    pdfjs = await import(pathToFileURL(path.join(ROOT, rel)).href);
  } catch (err) {
    return { error: `pdfjs module unavailable: ${err && err.message ? err.message : String(err)}` };
  }
  const base = path.join(ROOT, 'vendor', 'pdfjs') + path.sep;
  let doc = null;
  try {
    doc = await pdfjs.getDocument({
      data: st.buf.slice(),
      isEvalSupported: false,
      useSystemFonts: false,
      disableFontFace: true,
      standardFontDataUrl: `${base}standard_fonts${path.sep}`,
      cMapUrl: `${base}cmaps${path.sep}`,
      cMapPacked: true,
    }).promise;
    const raw = await doc.getOutline();
    // 只有「确实没有书签」才返回 []；其余异常一律把错误交回去。
    if (!raw || !raw.length) return [];
    const out = [];
    const collect = (items, depth) => {
      for (const it of items || []) {
        out.push({ title: it.title, depth, page: null, items: null });
        if (it.items) collect(it.items, depth + 1);
      }
    };
    collect(raw, 0);

    // 有 dest 的条目补上 0 基页号；解析失败就留 null。
    let cursor = 0;
    const assign = async (items) => {
      for (const it of items || []) {
        if (it.dest) {
          try {
            const dest = typeof it.dest === 'string' ? await doc.getDestination(it.dest) : it.dest;
            if (Array.isArray(dest) && dest[0]) out[cursor].page = await doc.getPageIndex(dest[0]);
          } catch { /* 忽略单个书签的 dest 解析失败 */ }
        }
        cursor += 1;
        if (it.items) await assign(it.items);
      }
    };
    await assign(raw);
    return out.map(({ title, depth, page }) => ({ title, depth, page }));
  } catch (err) {
    return { error: err && err.message ? err.message : String(err) };
  } finally {
    try { await (doc && doc.destroy()); } catch { /* ignore */ }
  }
}

// ---------------------------------------------------------------------------
// 工具分发
// ---------------------------------------------------------------------------

function clampInt(value, dflt, lo, hi) {
  const n = Number(value);
  if (!Number.isFinite(n)) return dflt;
  return Math.max(lo, Math.min(hi, Math.trunc(n)));
}

// 错误信息里回显调用方实际传了什么，别只说“参数错误”。
function describeArg(value) {
  if (typeof value === 'string') return JSON.stringify(value);
  try {
    const text = JSON.stringify(value);
    return text === undefined ? String(value) : text;
  } catch {
    return String(value);
  }
}

// doc_read 的 limit 严格校验：只接受 >=0 的整数。
// 不传时：普通模式默认 20；blockIds 模式返回全部（默认不砍）。null/字符串/浮点/负数一律报错。
function parseReadLimit(raw, limitGiven, blockIdsMode) {
  if (!limitGiven) return blockIdsMode ? Infinity : 20;
  if (typeof raw !== 'number' || !Number.isInteger(raw) || raw < 0) {
    throw toolError('INVALID_ARGUMENT',
      `limit must be an integer >= 0 (got ${describeArg(raw)})`, { value: raw });
  }
  return raw;
}

function isBlockIdsArg(value) {
  return Array.isArray(value) && value.length > 0;
}

// 三个 search 工具统一要求 q 是字符串：缺参/传错键会静默 0 命中，很容易被
// 当成“真的没有”。q:"" 仍是合法的空查询（按契约返回空结果）。
function requireSearchQuery(tool, q) {
  if (typeof q !== 'string') {
    throw toolError('INVALID_ARGUMENT',
      `${tool}: q 必须是字符串（q must be a string，收到 ${describeArg(q)}）`,
      { field: 'q', value: q });
  }
}

// 必填/可选字符串参数的统一校验：不做隐式强转。find:123、text:123、page:"0"
// 这类以前会被 String()/Number() 悄悄接受，现在明确 INVALID_ARGUMENT。
function requireStringArg(tool, field, value, { allowEmpty = true } = {}) {
  if (typeof value !== 'string') {
    throw toolError('INVALID_ARGUMENT',
      `${tool}: ${field} 必须是字符串（收到 ${describeArg(value)}）`,
      { field, [field]: value });
  }
  if (!allowEmpty && value === '') {
    throw toolError('INVALID_ARGUMENT',
      `${tool}: ${field} 不能为空字符串`, { field });
  }
  return value;
}

// 读结果的身份字段：单例状态下调用方靠它确认读到的是哪份文件。
// path 固定表示「打开的源文件」，outPath 才表示落盘目标；写前写后语义一致。
function docIdentity(doc) {
  return {
    docId: doc && doc.docId != null ? doc.docId : null,
    path: state.fileName || null,
    outPath: state.outPath ? path.basename(state.outPath) : null,
    rev: state.serverRev,
  };
}

function xlsxIdentity() {
  return {
    path: xlsxState.fileName || null,
    outPath: xlsxState.outPath ? path.basename(xlsxState.outPath) : null,
  };
}

// 写工具的并发闸参数（全部可选）：baseRev 对齐 serverRev，openNonce 对齐 openNonce。
// 不传 = 保持旧行为；传了且对不上 = 409，沿用 saveDocument/saveXlsx 的文案与 reason。
// 单独 baseRev 没有意义：serverRev 每次 doc_open 都从 1 开始，A/B 两份文档的 rev
// 完全可能相同，只凭 rev 无法判断这次写的是不是当初打开的那份。因此 baseRev 必须
// 配 openNonce 一起传。顺带把字符串 "2" 这种强转挡在参数层（INVALID_ARGUMENT），
// 不要让它落到 CONFLICT。
function writeGuards(args) {
  const guards = {};
  if (args.baseRev != null) {
    if (typeof args.baseRev !== 'number' || !Number.isFinite(args.baseRev)) {
      throw toolError('INVALID_ARGUMENT',
        `baseRev must be a number (got ${describeArg(args.baseRev)})`, { value: args.baseRev });
    }
    if (args.openNonce == null) {
      throw toolError('INVALID_ARGUMENT',
        'baseRev 需要配 openNonce，否则无法区分文档（不同文档的 rev 可能相同）',
        { baseRev: args.baseRev });
    }
    guards.baseRev = args.baseRev;
  }
  if (args.openNonce != null) guards.baseNonce = args.openNonce;
  return guards;
}

function assertWriteGuards(kind, guards) {
  const st = kind === 'xlsx' ? xlsxState : state;
  const label = kind === 'xlsx' ? '工作簿' : '文档';
  if (guards.baseNonce != null && guards.baseNonce !== st.openNonce) {
    const e = new Error(`${label}已被其他窗口替换（本窗口打开后文件已被换掉），请重新打开后再写`);
    e.statusCode = 409;
    e.reason = 'document-changed';
    throw e;
  }
  if (guards.baseRev != null && Number(guards.baseRev) !== st.serverRev) {
    const e = new Error(`${label}已被其他窗口修改，请重新打开后再写`);
    e.statusCode = 409;
    e.reason = 'conflict';
    e.currentRev = st.serverRev;
    throw e;
  }
}

// 工具错误统一带 code：AI 客户端靠 code 做程序化分支，靠 message 给人看。
// statusCode 仍走原来的 HTTP 映射，code 是稳定的机器可读标识。
function toolError(code, message, extra) {
  const err = new Error(message);
  err.statusCode = (extra && extra.statusCode) || 400;
  err.code = code;
  if (extra && typeof extra === 'object') {
    for (const [k, v] of Object.entries(extra)) {
      if (k !== 'statusCode') err[k] = v;
    }
  }
  return err;
}

function codeForToolError(err) {
  if (err && typeof err.code === 'string') return err.code;
  const status = err && err.statusCode;
  if (status === 400) return 'INVALID_ARGUMENT';
  if (status === 403) return 'FORBIDDEN';
  if (status === 404) return 'NOT_FOUND';
  if (status === 409) return 'CONFLICT';
  if (status === 413) return 'PAYLOAD_TOO_LARGE';
  return 'TOOL_ERROR';
}

// 结构化错误字段：调用方（尤其合并格拒绝）需要程序化消费 cell/mergedRange/
// anchor 等信息。以前这些挂在 Error 上，但 MCP 错误信封只留 error/code，全丢了。
const STRUCTURED_ERROR_KEYS = [
  'reason', 'currentRev', 'currentDocId',
  'cell', 'mergedRange', 'anchor',
  'matched', 'hint', 'value',
  'row', 'column', 'maxRows', 'maxCols',
  'sheet', 'page', 'field', 'afterBlockId', 'range', 'columnName',
];
function structuredErrorData(err) {
  const out = {};
  if (!err || typeof err !== 'object') return out;
  for (const key of STRUCTURED_ERROR_KEYS) {
    if (err[key] !== undefined) out[key] = err[key];
  }
  return out;
}

async function callToolRaw(name, args = {}) {
  const a = args || {};
  switch (name) {
    case 'doc_open': {
      const original = a.path || DEFAULT_DOCX;
      const resolved = await resolveInsideRoot(original);
      await assertOpenable('doc', original, resolved);
      return openDocument(resolved);
    }

    case 'doc_outline': {
      const doc = await ensureDoc();
      return { ...docIdentity(doc), outline: outline(doc) };
    }

    case 'doc_read': {
      const doc = await ensureDoc();
      const blockIdsMode = isBlockIdsArg(a.blockIds);
      const limit = parseReadLimit(a.limit, a.limit !== undefined, blockIdsMode);
      let blockIds;
      if (a.blockIds !== undefined) {
        if (!Array.isArray(a.blockIds)
          || a.blockIds.some((id) => typeof id !== 'string')) {
          throw toolError('INVALID_ARGUMENT',
            'blockIds 必须是字符串数组（array of strings）', { field: 'blockIds' });
        }
        blockIds = a.blockIds;
      }
      return { ...docIdentity(doc), ...readBlocks(doc, blockIds, limit) };
    }

    case 'doc_search': {
      requireSearchQuery('doc_search', a.q);
      const doc = await ensureDoc();
      return {
        ...docIdentity(doc),
        ...searchDoc(doc, a.q, a.caseSensitive === true),
      };
    }

    case 'doc_replace_text': {
      // 先校验参数再碰文档：缺 replace / 类型不对都不该落到 saved:true。
      const find = requireStringArg('doc_replace_text', 'find', a.find, { allowEmpty: false });
      const replace = requireStringArg('doc_replace_text', 'replace', a.replace, { allowEmpty: true });
      const guards = writeGuards(a);
      const doc = await ensureDoc();
      assertWriteGuards('doc', guards);
      const limit = clampInt(a.limit, 10, 1, 10000);
      const replaced = replaceDocText(doc, find, replace, limit);
      let saved = null;
      if (replaced > 0) {
        doc.rev = (doc.rev || 1) + 1;
        state.dirty = true;
        saved = await saveDocument(undefined, null, guards);
      }
      // path 固定是打开的源文件；落盘目标单独给 outPath，避免写前写后 path 打架。
      const sourcePath = state.fileName || null;
      const outPath = saved ? saved.path : path.basename(state.outPath || OUT_DOCX);
      return {
        replaced,
        saved: !!saved,
        docId: doc.docId,
        path: sourcePath,
        sourcePath,
        outPath,
        rev: saved ? saved.rev : state.serverRev,
        ...(saved ? { bytes: saved.bytes } : {}),
      };
    }

    case 'doc_insert_paragraph': {
      const afterBlockId = requireStringArg('doc_insert_paragraph', 'afterBlockId', a.afterBlockId,
        { allowEmpty: false });
      const text = requireStringArg('doc_insert_paragraph', 'text', a.text, { allowEmpty: true });
      if (a.styleId != null) {
        requireStringArg('doc_insert_paragraph', 'styleId', a.styleId, { allowEmpty: false });
      }
      const guards = writeGuards(a);
      const doc = await ensureDoc();
      assertWriteGuards('doc', guards);
      const para = insertAfter(doc, afterBlockId, text, a.styleId);
      doc.rev = (doc.rev || 1) + 1;
      state.dirty = true;
      const saved = await saveDocument(undefined, null, guards);
      const sourcePath = state.fileName || null;
      return {
        blockId: para.id,
        saved: true,
        docId: doc.docId,
        bytes: saved.bytes,
        path: sourcePath,
        sourcePath,
        outPath: saved.path,
        rev: saved.rev,
      };
    }

    case 'xlsx_open': {
      const original = a.path || DEFAULT_XLSX;
      const resolved = await resolveInsideRoot(original);
      await assertOpenable('xlsx', original, resolved);
      return openXlsx(resolved);
    }

    case 'xlsx_sheets': {
      const st = await ensureXlsx();
      return {
        ...xlsxIdentity(),
        sheets: [...st.sheets.values()].map((s) => ({
          id: s.id,
          name: s.name,
          rowCount: s.rowCount || 0,
          colCount: s.colCount || 0,
        })),
      };
    }

    case 'xlsx_read': {
      if (a.sheet != null) requireStringArg('xlsx_read', 'sheet', a.sheet, { allowEmpty: true });
      if (a.range != null) requireStringArg('xlsx_read', 'range', a.range, { allowEmpty: false });
      const st = await ensureXlsx();
      return { ...xlsxIdentity(), ...readSheet(st.sheets, a.sheet, a.range) };
    }

    case 'xlsx_search': {
      requireSearchQuery('xlsx_search', a.q);
      if (a.sheet != null) requireStringArg('xlsx_search', 'sheet', a.sheet, { allowEmpty: true });
      const st = await ensureXlsx();
      return {
        ...xlsxIdentity(),
        ...searchSheet(st.sheets, a.sheet, a.q, a.caseSensitive === true),
      };
    }

    case 'xlsx_write': {
      const sheet = requireStringArg('xlsx_write', 'sheet', a.sheet, { allowEmpty: false });
      const cell = requireStringArg('xlsx_write', 'cell', a.cell, { allowEmpty: false });
      const value = a.value;
      const vt = typeof value;
      if (!(value === null || vt === 'string' || vt === 'number' || vt === 'boolean')) {
        throw toolError('INVALID_ARGUMENT',
          'value 必须是字符串、数字、布尔或 null（value must be a string, number, boolean or null）',
          { field: 'value', value });
      }
      assertSafeFormulaValue(value, a.rawValue);
      const st = await ensureXlsx();
      const guards = writeGuards(a);
      assertWriteGuards('xlsx', guards);
      const wrote = await writeSheetCell(st.sheets, sheet, cell, value);
      const saved = await saveXlsx({ wb: st.wb, sheets: st.sheets, ...guards });
      const sourcePath = xlsxState.fileName || null;
      return {
        ...wrote,
        saved: true,
        bytes: saved.bytes,
        path: sourcePath,
        sourcePath,
        outPath: saved.path,
        rev: saved.rev,
      };
    }

    case 'pdf_open': {
      const original = a.path || DEFAULT_PDF;
      const resolved = await resolveInsideRoot(original);
      await assertOpenable('pdf', original, resolved);
      return openPdf(resolved);
    }

    case 'pdf_text': {
      const page = a.page == null ? 0 : a.page;
      if (typeof page !== 'number' || !Number.isInteger(page)) {
        throw toolError('INVALID_ARGUMENT',
          `pdf_text: page 必须是整数（收到 ${describeArg(page)}）`, { field: 'page', page });
      }
      const result = await pdfText(page);
      return { path: pdfState.fileName || null, pageCount: pdfPageCount(), ...result };
    }

    case 'pdf_search': {
      requireSearchQuery('pdf_search', a.q);
      const result = await pdfSearch(a.q, a.caseSensitive === true);
      return { path: pdfState.fileName || null, pageCount: pdfPageCount(), ...result };
    }

    case 'pdf_outline':
      return pdfOutline();

    default:
      throw new Error(`unknown tool: ${name}`);
  }
}

export async function callTool(name, args = {}) {
  try {
    return await callToolRaw(name, args);
  } catch (err) {
    if (err && err.code == null) err.code = codeForToolError(err);
    throw err;
  }
}

export const TOOLS = [
  {
    name: 'doc_open',
    description: '打开并解析一个 .docx（默认 corpus/sample1.docx），替换当前内存文档。返回 { docId, rev, serverRev, openNonce, pages, blocks, words, path, outPath, lastSaveAt }；path 是打开的源文件，outPath 是写回目标。',
    inputSchema: {
      type: 'object',
      properties: {
        path: { type: 'string', description: 'docx 文件路径，相对路径按项目根目录解析' },
      },
    },
  },
  {
    name: 'doc_outline',
    description: '返回 { docId, path, outPath, rev, outline:[{blockId, level, text}] }（标题 = pStyle 以 Heading 开头或带 outlineLvl 的段落）。path 是打开的源文件，outPath 是写回目标。',
    inputSchema: { type: 'object', properties: {} },
  },
  {
    name: 'doc_read',
    description: '读取块文本，返回 { docId, path, outPath, rev, blocks, total, returned, truncated, notFound? }。path 是打开的源文件，outPath 是写回目标。不传 blockIds 时按文档顺序读前 limit 块（默认 20）；传 blockIds 时不传 limit 则返回全部请求块（去重后），未知 id 进 notFound 且不算 truncated；blockIds:[] 明确返回 0 块。truncated 表示被 limit 砍或单块文本超长。只有编号段落带 numId/ilvl/numFmt/lvlText/numberingText。',
    inputSchema: {
      type: 'object',
      properties: {
        blockIds: { type: 'array', items: { type: 'string' }, description: '要读取的 blockId 列表；重复 id 会去重，未知 id 进返回的 notFound' },
        limit: { type: 'number', description: '非负整数。省略时：普通模式默认 20，blockIds 模式返回全部。limit:0 合法，返回 0 块且 truncated:false' },
      },
    },
  },
  {
    name: 'doc_search',
    description: '全文本搜索，返回 { docId, path, outPath, rev, hits:[{ blockId, runIndex, charIndex, snippet }], total, returned, truncated }。q 必须是字符串，缺参/非字符串返回 INVALID_ARGUMENT，q:"" 返回空结果。默认不区分大小写，total 是截断前的真实命中数。',
    inputSchema: {
      type: 'object',
      properties: {
        q: { type: 'string', description: '要搜索的字符串' },
        caseSensitive: { type: 'boolean', description: '是否区分大小写，默认 false' },
      },
      required: ['q'],
    },
  },
  {
    name: 'doc_replace_text',
    description: '把文档中的 find 替换成 replace（跨 run），写回 outPath，返回 { replaced, saved, docId, path, sourcePath, outPath, rev, bytes? }（path/sourcePath 固定是打开的源文件）。可选 baseRev/openNonce 用于并发冲突检测：baseRev 必须配 openNonce 一起传，否则 INVALID_ARGUMENT；两者都不传保持旧行为。',
    inputSchema: {
      type: 'object',
      properties: {
        find: { type: 'string', description: '要查找的原文（非空）' },
        replace: { type: 'string', description: '替换成的文本' },
        limit: { type: 'number', description: '最多替换处数，默认 10', default: 10 },
        baseRev: { type: 'number', description: '可选。期望的当前 rev；必须与 openNonce 一起传（单独传无法区分文档，返回 INVALID_ARGUMENT），与服务器不一致时返回 CONFLICT' },
        openNonce: { type: 'string', description: '可选。打开文档时拿到的 openNonce；文档已被换掉时返回 document-changed' },
      },
      required: ['find', 'replace'],
    },
  },
  {
    name: 'doc_insert_paragraph',
    description: '在 afterBlockId 之后插入一个新段落并写回 outPath，返回 { blockId, saved, docId, path, sourcePath, outPath, rev, bytes }（path/sourcePath 固定是打开的源文件）。可选 baseRev/openNonce 用于并发冲突检测：baseRev 必须配 openNonce 一起传，否则 INVALID_ARGUMENT。',
    inputSchema: {
      type: 'object',
      properties: {
        afterBlockId: { type: 'string', description: '新段落插在这个 blockId 之后（必须存在）' },
        text: { type: 'string', description: '新段落的文本' },
        styleId: { type: 'string', description: '可选，段落样式 id' },
        baseRev: { type: 'number', description: '可选。期望的当前 rev；必须与 openNonce 一起传（单独传无法区分文档，返回 INVALID_ARGUMENT），与服务器不一致时返回 CONFLICT' },
        openNonce: { type: 'string', description: '可选。打开文档时拿到的 openNonce；文档已被换掉时返回 document-changed' },
      },
      required: ['afterBlockId', 'text'],
    },
  },
  {
    name: 'xlsx_open',
    description: '打开并解析一个 .xlsx（默认 corpus/sample1.xlsx），返回 { sheetCount, names, rows, cols, path, outPath, serverRev, openNonce, lastSaveAt }；path 是打开的源文件，outPath 是写回目标。',
    inputSchema: {
      type: 'object',
      properties: {
        path: { type: 'string', description: 'xlsx 文件路径，相对路径按项目根目录解析' },
      },
    },
  },
  {
    name: 'xlsx_sheets',
    description: '列出当前工作簿的所有工作表及已用行/列数，返回 { path, outPath, sheets:[{ id, name, rowCount, colCount }] }。',
    inputSchema: { type: 'object', properties: {} },
  },
  {
    name: 'xlsx_read',
    description: '读取工作表区域，返回 { path, outPath, sheet, range, cells:[[...]], truncated, formulas? }。cells 是二维值数组；range 如 "A1:D20"，省略则读已用区域（最多 200x60，超出标记 truncated）。#DIV/0! 等错误值是可靠结果，正常返回且不标 formulaOnly；只有底层求值失败（cell.formulaOnly）或只能返回 =公式 文本的格才在 formulas[] 标 formulaOnly:true。',
    inputSchema: {
      type: 'object',
      properties: {
        sheet: { type: 'string', description: '工作表 id 或名称；省略用第一张表' },
        range: { type: 'string', description: 'A1 记法的区域，如 "A1:D20"' },
      },
    },
  },
  {
    name: 'xlsx_search',
    description: '在工作表中搜索文本，返回 { path, outPath, hits:[{ sheet, cell, text }], total, returned, truncated }。q 必须是字符串，缺参/非字符串返回 INVALID_ARGUMENT，q:"" 返回空结果。默认不区分大小写，total 是截断前的真实命中数。',
    inputSchema: {
      type: 'object',
      properties: {
        sheet: { type: 'string', description: '工作表 id 或名称；省略搜全部表' },
        q: { type: 'string', description: '要搜索的字符串' },
        caseSensitive: { type: 'boolean', description: '是否区分大小写，默认 false' },
      },
      required: ['q'],
    },
  },
  {
    name: 'xlsx_write',
    description: '写入一个单元格并保存到 outPath，返回 { ...wrote, saved, path, sourcePath, outPath, rev, bytes }（path/sourcePath 固定是打开的源文件）。value 以 = 开头时按公式写入（不求值）；但命中 cmd| / DDE( / HYPERLINK( 的注入形态默认拒绝（INVALID_ARGUMENT），确认可信可传 rawValue:true 强制写入。行列硬上限 1,048,576 / 16,384，越界返回 RANGE_OUT_OF_BOUNDS。可选 baseRev/openNonce：baseRev 必须配 openNonce 一起传，否则 INVALID_ARGUMENT。',
    inputSchema: {
      type: 'object',
      properties: {
        sheet: { type: 'string', description: '工作表 id 或名称' },
        cell: { type: 'string', description: '单元格，如 "B3"' },
        value: {
          type: ['string', 'number', 'boolean', 'null'],
          description: '字符串 / 数字 / 布尔 / null；以 = 开头的字符串按公式写入',
        },
        rawValue: {
          type: 'boolean',
          description: '可选。默认 false：value 以 = 开头且命中 cmd| / DDE( / HYPERLINK( 时按公式注入拒绝（INVALID_ARGUMENT）；确认可信时传 true 强制写入',
        },
        baseRev: { type: 'number', description: '可选。期望的当前 rev；必须与 openNonce 一起传（单独传无法区分文档，返回 INVALID_ARGUMENT），与服务器不一致时返回 CONFLICT' },
        openNonce: { type: 'string', description: '可选。打开工作簿时拿到的 openNonce；工作簿已被换掉时返回 document-changed' },
      },
      required: ['sheet', 'cell', 'value'],
    },
  },
  {
    name: 'pdf_open',
    description: '打开一个 PDF（默认 corpus/sample1.pdf），返回 pageCount/encrypted/title，以及文本层汇总 pagesWithText、emptyPages（没有文本层的页号，纯图片/扫描页）。',
    inputSchema: {
      type: 'object',
      properties: {
        path: { type: 'string', description: 'pdf 文件路径，相对路径按项目根目录解析' },
      },
    },
  },
  {
    name: 'pdf_text',
    description: '返回 { path, pageCount, page, text, charCount, hasText }：指定页（0 基，默认 0）的纯文本。hasText:false 表示这一页是纯图片/扫描页，不是“真的没字”。页号越界返回 INVALID_ARGUMENT。',
    inputSchema: {
      type: 'object',
      properties: {
        page: { type: 'number', description: '0 基页号，默认 0', default: 0 },
      },
    },
  },
  {
    name: 'pdf_search',
    description: '全文搜索 PDF，返回 { path, pageCount, hits:[{ page, snippet }], total, returned, truncated }。q 必须是字符串，缺参/非字符串返回 INVALID_ARGUMENT，q:"" 返回空结果。默认不区分大小写，total 是截断前的真实命中数。',
    inputSchema: {
      type: 'object',
      properties: {
        q: { type: 'string', description: '要搜索的字符串' },
        caseSensitive: { type: 'boolean', description: '是否区分大小写，默认 false' },
      },
      required: ['q'],
    },
  },
  {
    name: 'pdf_outline',
    description: '返回 PDF 书签树；没有书签返回 []。',
    inputSchema: { type: 'object', properties: {} },
  },
];

// ---------------------------------------------------------------------------
// stdio JSON-RPC 2.0
// ---------------------------------------------------------------------------

function send(msg) {
  process.stdout.write(`${JSON.stringify(msg)}\n`);
}

function rpcError(id, code, message, data) {
  const error = { code, message };
  if (data && Object.keys(data).length) error.data = data;
  send({ jsonrpc: '2.0', id: id == null ? null : id, error });
}

async function handleToolCall(params, useProxy) {
  const name = params && params.name;
  const args = (params && params.arguments) || {};
  if (!name) {
    const err = new Error('tools/call requires a tool name');
    err.code = -32602;
    throw err;
  }
  try {
    const result = await dispatchTool(name, args, useProxy);
    return { content: [{ type: 'text', text: JSON.stringify(result) }] };
  } catch (err) {
    const message = scrubErrorMessage(err && err.message ? err.message : String(err));
    const code = err && err.code != null ? err.code : codeForToolError(err);
    // 结构化字段（reason/currentRev/currentDocId/cell/mergedRange/anchor...）
    // 原样挂在工具信封上，别只剩一句人话。
    const payload = { error: message, code, ...structuredErrorData(err) };
    return {
      content: [{ type: 'text', text: JSON.stringify(payload) }],
      isError: true,
    };
  }
}

// 代理跑不通时退回本地 store。但本地从未 open 过的文档/表格/PDF 不能偷偷
// 读 sample1 冒充用户要的那份：明确报错，并带上 degraded 语义。
const DOC_STATE_TOOLS = new Set([
  'doc_outline', 'doc_read', 'doc_search', 'doc_replace_text', 'doc_insert_paragraph',
]);
const XLSX_STATE_TOOLS = new Set(['xlsx_sheets', 'xlsx_read', 'xlsx_search', 'xlsx_write']);
const PDF_STATE_TOOLS = new Set(['pdf_text', 'pdf_search', 'pdf_outline']);

function stateKindForTool(name) {
  if (DOC_STATE_TOOLS.has(name)) return 'doc';
  if (XLSX_STATE_TOOLS.has(name)) return 'xlsx';
  if (PDF_STATE_TOOLS.has(name)) return 'pdf';
  return null;
}

function hasLocalState(kind) {
  if (kind === 'doc') return !!state.doc;
  if (kind === 'xlsx') return !!(xlsxState.wb && xlsxState.sheets);
  if (kind === 'pdf') return !!(pdfState.parsed && pdfState.buf);
  return false;
}

async function localFallback(name, args, reason) {
  const kind = stateKindForTool(name);
  if (kind && !hasLocalState(kind)) {
    const label = kind === 'doc' ? '文档' : kind === 'xlsx' ? '表格' : 'PDF';
    const openTool = kind === 'doc' ? 'doc_open' : kind === 'xlsx' ? 'xlsx_open' : 'pdf_open';
    const e = new Error(
      `HTTP 代理不可用（${reason}），本地也没有打开过${label}：`
      + `请先调用 ${openTool}，或启动 node server/index.mjs 后再试`,
    );
    e.code = 'PROXY_UNAVAILABLE';
    e.rpcCode = -32000;
    e.degraded = true;
    throw e;
  }
  const result = await callTool(name, args);
  if (result && typeof result === 'object' && !Array.isArray(result)) {
    return { ...result, degraded: true };
  }
  return result;
}

async function dispatchTool(name, args, useProxy) {
  if (!useProxy) return callTool(name, args);

  const base = (process.env.DOCX_AI_BASE || 'http://127.0.0.1:7788').replace(/\/+$/, '');
  let res;
  try {
    res = await fetch(`${base}/api/mcp`, {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ name, args }),
      signal: AbortSignal.timeout(PROXY_TIMEOUT_MS),
    });
  } catch (err) {
    // 超时 ≠ 服务端没在跑：它可能正等保存锁/落盘。此时退回本地 store 会再写
    // 一次同一目标（双写），所以超时单独报 PROXY_TIMEOUT，不落 fallback。
    const timedOut = !!(err && (
      err.name === 'TimeoutError' || err.name === 'AbortError'
      || err.code === 'ABORT_ERR' || /timed? ?out/i.test(err.message || '')
    ));
    if (timedOut) {
      const e = new Error(
        `HTTP 代理超时（${PROXY_TIMEOUT_MS}ms）：服务端可能仍在等锁或落盘，`
        + '请稍后重试，不要立即重复写入',
      );
      e.code = 'PROXY_TIMEOUT';
      e.rpcCode = -32000;
      throw e;
    }
    const reason = `cannot reach ${base}: ${err.message}`;
    process.stderr.write(`[mcp] ${reason}; using local document\n`);
    return localFallback(name, args, reason);
  }

  if (res.status === 404) {
    const reason = `${base} has no /api/mcp`;
    process.stderr.write(`[mcp] ${reason}; using local document\n`);
    return localFallback(name, args, reason);
  }

  let payload = null;
  try { payload = await res.json(); } catch { /* ignore */ }
  if (!res.ok || !payload || payload.ok !== true) {
    const message = payload && payload.error ? payload.error : `HTTP ${res.status}`;
    const err = new Error(message);
    if (payload && payload.code != null) err.code = payload.code;
    else err.code = res.status === 400 ? 'INVALID_ARGUMENT' : 'TOOL_ERROR';
    // 机器可读字段以前在代理链路被吞掉，调用方只看到 error/code。
    // 原样透传（HTTP 端新增字段时这里自动跟上，不影响本地 fallback）。
    for (const key of STRUCTURED_ERROR_KEYS) {
      if (payload && payload[key] !== undefined) err[key] = payload[key];
    }
    throw err;
  }
  return payload.result;
}

async function dispatchMethod(method, params, useProxy) {
  switch (method) {
    case 'initialize':
      return {
        protocolVersion: params && typeof params.protocolVersion === 'string'
          ? params.protocolVersion
          : '2024-11-05',
        capabilities: { tools: { listChanged: false } },
        serverInfo: { name: 'docx-ai', version: '0.1.0' },
        instructions: 'docx-ai: 先 doc_open 打开文档并用 doc_outline 看结构（读结果都带 docId/path/rev），再用 doc_read 按 blockId 精确读取（默认读前 20 块；blockIds 模式不传 limit 返回全部，重复 id 去重，未知 id 列在 notFound，truncated 表示被 limit 砍或单块超长截断；blockIds:[] 明确回 0 块；编号段落带 numberingText）。doc_search 默认不区分大小写，可用 caseSensitive:true，返回 { hits, total, returned, truncated }。doc_replace_text/doc_insert_paragraph 会直接落盘到 corpus/out.docx，xlsx_write 会落盘到 corpus/out.xlsx，写之前先确认内容；写工具可带 baseRev/openNonce 做并发冲突检测（baseRev 必须配 openNonce，否则 INVALID_ARGUMENT）；三个 search 工具都要求 q 是字符串，q:"" 返回空结果。表格用 xlsx_open/xlsx_sheets/xlsx_read/xlsx_search/xlsx_write（xlsx_read 超过 256KB 会截断并标 truncated），PDF 用 pdf_open/pdf_text/pdf_search/pdf_outline；pdf_outline 出错时返回 {error}，没有书签才返回 []。',
      };
    case 'ping':
      return {};
    case 'tools/list':
      return { tools: TOOLS };
    case 'tools/call':
      return handleToolCall(params, useProxy);
    case 'resources/list':
      return { resources: [] };
    case 'resources/templates/list':
      return { resourceTemplates: [] };
    case 'prompts/list':
      return { prompts: [] };
    default: {
      const err = new Error(`Method not found: ${method}`);
      err.code = -32601;
      throw err;
    }
  }
}

async function handleMessage(msg, useProxy) {
  if (!msg || typeof msg !== 'object' || Array.isArray(msg)) return;
  if (typeof msg.method !== 'string') return; // 客户端发来的 response，忽略
  if (!Object.prototype.hasOwnProperty.call(msg, 'id')) {
    // notification（notifications/initialized、notifications/cancelled 等）不回包
    return;
  }
  try {
    const result = await dispatchMethod(msg.method, msg.params, useProxy);
    send({ jsonrpc: '2.0', id: msg.id, result });
  } catch (err) {
    const code = err && Number.isInteger(err.code) ? err.code : -32603;
    const data = structuredErrorData(err);
    rpcError(msg.id, code, scrubErrorMessage(err && err.message ? err.message : String(err)),
      Object.keys(data).length ? data : undefined);
  }
}

export function startStdio({ proxy = false } = {}) {
  const useProxy = !!proxy;
  // pdf.js 加载时用 console.log 打 Warning（例如缺 @napi-rs/canvas），直接污染
  // JSON-RPC 帧。stdio 模式下把 console.log 全部改道 stderr；协议输出只走
  // send() 里的 process.stdout.write。HTTP 模式不会进这个函数，不受影响。
  console.log = (...args) => {
    const text = args
      .map((v) => (typeof v === 'string' ? v : String(v)))
      .join(' ');
    process.stderr.write(text + '\n');
  };
  process.stderr.write(`[mcp] stdio ready (${useProxy ? 'http-proxy' : 'in-process'})\n`);

  let buf = Buffer.alloc(0);
  let chain = Promise.resolve();

  const enqueue = (text) => {
    chain = chain
      .then(async () => {
        let msg;
        try {
          msg = JSON.parse(text);
        } catch {
          rpcError(null, -32700, 'Parse error');
          return;
        }
        if (Array.isArray(msg)) {
          for (const m of msg) await handleMessage(m, useProxy);
        } else {
          await handleMessage(msg, useProxy);
        }
      })
      .catch((err) => process.stderr.write(`[mcp] ${err && err.message ? err.message : err}\n`));
  };

  const feed = () => {
    for (;;) {
      while (buf.length && (buf[0] === 10 || buf[0] === 13)) buf = buf.subarray(1);
      if (!buf.length) return;

      const head = buf.subarray(0, Math.min(32, buf.length)).toString('latin1').toLowerCase();
      if (head.startsWith('content-length:')) {
        const crlf = buf.indexOf('\r\n\r\n');
        const lf = buf.indexOf('\n\n');
        const headerEnd = crlf >= 0 ? crlf : lf;
        const sepLen = crlf >= 0 ? 4 : 2;
        if (headerEnd < 0) return;
        const header = buf.subarray(0, headerEnd).toString('latin1');
        const m = /content-length:\s*(\d+)/i.exec(header);
        const bodyStart = headerEnd + sepLen;
        if (!m) { buf = buf.subarray(bodyStart); continue; }
        const len = Number(m[1]);
        if (buf.length < bodyStart + len) return;
        const body = buf.subarray(bodyStart, bodyStart + len).toString('utf8');
        buf = buf.subarray(bodyStart + len);
        enqueue(body);
      } else {
        const nl = buf.indexOf(10);
        if (nl < 0) return;
        const line = buf.subarray(0, nl).toString('utf8').replace(/\r$/, '').trim();
        buf = buf.subarray(nl + 1);
        if (line) enqueue(line);
      }
    }
  };

  process.stdin.on('data', (chunk) => {
    buf = Buffer.concat([buf, chunk]);
    feed();
  });
  process.stdin.on('error', (err) => {
    process.stderr.write(`[mcp] stdin error: ${err.message}\n`);
  });
  process.stdin.resume();
}

function isMainModule() {
  if (!process.argv[1]) return false;
  const self = path.resolve(fileURLToPath(import.meta.url));
  const argv1 = path.resolve(process.argv[1]);
  return process.platform === 'win32'
    ? self.toLowerCase() === argv1.toLowerCase()
    : self === argv1;
}

if (isMainModule()) {
  // 独立进程默认走 HTTP 代理，保证和 `node server/index.mjs` 是同一份文档。
  // 设 DOCX_AI_PROXY=0 可强制本地模式（不推荐，会和 HTTP 服务脱节）。
  startStdio({ proxy: process.env.DOCX_AI_PROXY !== '0' });
}
