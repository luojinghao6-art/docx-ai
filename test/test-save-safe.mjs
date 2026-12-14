// test/test-save-safe.mjs — 保存链路数据丢失防护回归。
// 覆盖：同路径并发保存不写坏、空 doc 被拒、docId 不匹配被拒、临时文件不残留、
//       原子写产生 .bak、xlsx_write 失败必须抛错而不是返回 ok。

import fs from 'node:fs';
import net from 'node:net';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, '..');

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

function sameBytes(a, b) {
  if (!a || !b) return a === b;
  return Buffer.from(a).equals(Buffer.from(b));
}

function markerPara(id, text) {
  return {
    id,
    type: 'para',
    pStyle: null,
    align: null,
    indentLeft: null,
    indentFirst: null,
    numId: null,
    ilvl: 0,
    runs: [{
      id: `${id}-r`,
      text,
      font: null,
      size: null,
      bold: false,
      italic: false,
      underline: false,
      color: null,
      styleId: null,
    }],
  };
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

function tmpLeftovers(dir) {
  try {
    return fs.readdirSync(dir).filter((n) => n.includes('.tmp-'));
  } catch {
    return [];
  }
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

async function postJson(url, obj) {
  const res = await fetch(url, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify(obj),
  });
  let body = null;
  try { body = await res.json(); } catch { /* ignore */ }
  return { status: res.status, ok: res.ok, body };
}

const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'save-safe-'));
const sampleDocx = path.join(ROOT, 'corpus', 'sample1.docx');
const sampleXlsx = path.join(ROOT, 'corpus', 'sample1.xlsx');
const docTarget = path.join(tmpDir, 'doc.docx');
const httpTarget = path.join(tmpDir, 'http-out.docx');
const xlsxTarget = path.join(tmpDir, 'out.xlsx');

fs.copyFileSync(sampleDocx, docTarget);

const port = await freePort();
process.env.DOCX_AI_MCP = '0';
process.env.PORT = String(port);
// 会话目录必须隔离：mcp.mjs 在 import 时读取 DOCXAI_SESSION_DIR，晚设无效。
// 否则单独跑本套件会写 corpus/.session，污染正在运行的实例。
process.env.DOCXAI_SESSION_DIR = path.join(tmpDir, 'session');

const mcp = await import('../server/mcp.mjs');
const { readDocx } = await import('../server/docx-read.mjs');
const { server } = await import('../server/index.mjs');
if (!server.listening) await new Promise((r) => server.once('listening', r));
const base = `http://127.0.0.1:${port}`;

try {
  // ------------------------------------------------------------------ 打开
  const info = await mcp.openDocument(docTarget);
  const state = mcp.getState();
  state.outPath = httpTarget;
  check('openDocument 返回 docId', typeof info.docId === 'string' && info.docId.length > 0);

  // ------------------------------------------------- 1) 并发保存同一路径
  const baseDoc = structuredClone(state.doc);
  const docA = structuredClone(baseDoc);
  docA.rev = (docA.rev || 1) + 1;
  docA.sections[0].blocks.push(markerPara('marker-a', 'MARKER-A'));
  const docB = structuredClone(baseDoc);
  docB.rev = (docB.rev || 1) + 1;
  docB.sections[0].blocks.push(markerPara('marker-b', 'MARKER-B'));

  const [ra, rb] = await Promise.all([
    mcp.saveDocument(docTarget, docA),
    mcp.saveDocument(docTarget, docB),
  ]);
  check('并发两次保存都成功返回字节数',
    ra && ra.bytes > 0 && rb && rb.bytes > 0,
    JSON.stringify({ ra, rb }));

  const parsedConc = readDocx(new Uint8Array(fs.readFileSync(docTarget)));
  const textConc = blockTextAll(parsedConc.doc);
  check('并发保存结果完整（后写内容在、前一份没写一半）',
    textConc.includes('MARKER-B') && !textConc.includes('MARKER-A'),
    textConc.slice(-120));
  check('原子写保留了 .bak 上一版', fs.existsSync(`${docTarget}.bak`));
  check('并发保存后无 .tmp 残留', tmpLeftovers(tmpDir).length === 0, tmpLeftovers(tmpDir).join(','));

  // ------------------------------------------------- 2) 空 doc 被拒
  const emptyDoc = {
    docId: state.doc.docId,
    rev: (state.doc.rev || 1) + 1,
    meta: state.doc.meta || {},
    styles: state.doc.styles || {},
    sections: [],
  };
  const emptyRes = await postJson(`${base}/api/save`, { doc: emptyDoc });
  check('空 sections[] 被 400 拒绝', emptyRes.status === 400, JSON.stringify(emptyRes));
  check('空 doc 被拒后没有写出目标文件', !fs.existsSync(httpTarget));

  // ------------------------------------------------- 3) force 显式放行
  const forceRes = await postJson(`${base}/api/save`, { doc: emptyDoc, force: true });
  check('force:true 显式允许清空', forceRes.status === 200 && forceRes.body && forceRes.body.ok === true,
    JSON.stringify(forceRes));
  check('force 保存后目标文件存在', fs.existsSync(httpTarget));

  // ------------------------------------------------- 4) docId 不匹配 409
  await mcp.openDocument(docTarget);
  mcp.getState().outPath = httpTarget;
  const beforeBytes = fs.existsSync(httpTarget) ? fs.readFileSync(httpTarget) : null;
  const badDoc = structuredClone(mcp.getState().doc);
  badDoc.docId = 'some-other-doc';
  badDoc.rev = (badDoc.rev || 1) + 1;
  const badRes = await postJson(`${base}/api/save`, { doc: badDoc });
  check('docId 不匹配返回 409', badRes.status === 409, JSON.stringify(badRes));
  const afterBadBytes = fs.existsSync(httpTarget) ? fs.readFileSync(httpTarget) : null;
  check('409 之后目标文件字节未变', sameBytes(beforeBytes, afterBadBytes));

  const goodDoc = structuredClone(mcp.getState().doc);
  goodDoc.rev = (goodDoc.rev || 1) + 1;
  const goodRes = await postJson(`${base}/api/save`, { doc: goodDoc });
  check('docId 匹配时正常保存 200', goodRes.status === 200 && goodRes.body && goodRes.body.ok === true,
    JSON.stringify(goodRes));
  const parsedHttp = readDocx(new Uint8Array(fs.readFileSync(httpTarget)));
  check('HTTP 保存落盘内容完整', blockTextAll(parsedHttp.doc).includes('MARKER-B'));
  check('HTTP 保存后无 .tmp 残留', tmpLeftovers(tmpDir).length === 0, tmpLeftovers(tmpDir).join(','));

  // ------------------------------------------------- 5) xlsx 保存 / 失败
  await mcp.openXlsx(sampleXlsx);
  mcp.getXlsxState().outPath = xlsxTarget;
  const firstSheet = [...mcp.getXlsxState().sheets.values()][0];
  const xlsxOk = await mcp.callTool('xlsx_write', {
    sheet: firstSheet.id,
    cell: 'A1',
    value: 'SAFE-XLSX',
  });
  check('xlsx_write 成功时返回 saved 且落盘',
    xlsxOk && xlsxOk.saved === true && fs.existsSync(xlsxTarget));
  check('xlsx 原子写后无 .tmp 残留', tmpLeftovers(tmpDir).length === 0, tmpLeftovers(tmpDir).join(','));

  let xlsxErr = null;
  try {
    await mcp.callTool('xlsx_write', { sheet: '__no_such_sheet__', cell: 'A1', value: 'x' });
  } catch (err) {
    xlsxErr = err;
  }
  check('xlsx_write 失败必须抛错而不是返回 ok',
    !!xlsxErr && /sheet not found/.test(String(xlsxErr.message)),
    xlsxErr ? xlsxErr.message : 'no error thrown');
} catch (err) {
  fail += 1;
  console.log('FAIL  测试自身异常  -> ' + (err && err.stack ? err.stack : err));
} finally {
  check('收尾：无 .tmp 残留', tmpLeftovers(tmpDir).length === 0, tmpLeftovers(tmpDir).join(','));
  try {
    if (typeof server.closeAllConnections === 'function') server.closeAllConnections();
    await new Promise((resolve) => server.close(resolve));
  } catch { /* ignore */ }
  try { fs.rmSync(tmpDir, { recursive: true, force: true }); } catch { /* ignore */ }
}

console.log(`\nSAVE-SAFE: ${pass} PASS, ${fail} FAIL`);
process.exit(fail ? 1 : 0);
