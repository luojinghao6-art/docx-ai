#!/usr/bin/env node
// test/test-api-routes.mjs — HTTP 路由契约：PDF 查询、静态 worker 的 MIME/内容、health。
// 运行：node test/test-api-routes.mjs（服务需在 127.0.0.1:7788，可用 DOCXAI_URL 覆盖）
//
// 断言的是“路由真的按契约返回”，不是“页面能打开”：
//   /api/pdf/info                 JSON + pageCount/pages 形状
//   /api/pdf/text?page=0          JSON + page/text；非法 page 返回 400
//   /vendor/pdfjs/...worker.mjs   200 + text/javascript + 1MB 级 JS 内容
//   /api/health                   ok=true；T2 的 pid/version 若已实现则校验类型

const BASE = (process.env.DOCXAI_URL || 'http://127.0.0.1:7788').replace(/\/+$/, '');
const TIMEOUT = Number(process.env.API_TIMEOUT || 10000);

let pass = 0;
let fail = 0;
function check(name, cond, detail = '') {
  if (cond) {
    pass += 1;
    console.log(`PASS  ${name}`);
  } else {
    fail += 1;
    console.log(`FAIL  ${name}${detail ? '  ' + detail : ''}`);
  }
  return !!cond;
}

async function get(pathname, init = {}) {
  const res = await fetch(BASE + pathname, { signal: AbortSignal.timeout(TIMEOUT), ...init });
  const buf = Buffer.from(await res.arrayBuffer());
  return { res, buf, text: buf.toString('utf8') };
}

function jsonOf(r) {
  try { return JSON.parse(r.text); } catch { return null; }
}

async function main() {
  // ---------------------------------------------------------------- health
  const h = await get('/api/health');
  check('GET /api/health 返回 200', h.res.status === 200, `status=${h.res.status}`);
  check('health content-type 是 JSON',
    /application\/json/.test(h.res.headers.get('content-type') || ''),
    h.res.headers.get('content-type') || '');
  const hj = jsonOf(h);
  check('health JSON ok=true', !!hj && hj.ok === true, h.text.slice(0, 120));

  // T2 还没实现 pid/version 时不判失败；一旦字段出现就必须类型正确。
  if (hj && ('pid' in hj || 'version' in hj)) {
    check('health pid 是整数（若存在）', !('pid' in hj) || Number.isInteger(hj.pid), `pid=${hj.pid}`);
    check('health version 是字符串（若存在）',
      !('version' in hj) || typeof hj.version === 'string', `version=${hj.version}`);
  } else {
    console.log('INFO  /api/health 暂无 pid/version（T2 未实现，宽松断言）');
  }

  // ---------------------------------------------------------------- pdf/info
  const info = await get('/api/pdf/info');
  check('GET /api/pdf/info 返回 200', info.res.status === 200, `status=${info.res.status}`);
  check('pdf/info content-type 是 JSON',
    /application\/json/.test(info.res.headers.get('content-type') || ''),
    info.res.headers.get('content-type') || '');
  const ij = jsonOf(info);
  check('pdf/info ok=true 且 pageCount >= 1',
    !!ij && ij.ok === true && Number.isInteger(ij.pageCount) && ij.pageCount >= 1,
    info.text.slice(0, 160));
  check('pdf/info pages 数量与 pageCount 一致',
    !!ij && Array.isArray(ij.pages) && ij.pages.length === ij.pageCount,
    `pages=${ij && ij.pages && ij.pages.length}, pageCount=${ij && ij.pageCount}`);
  check('pdf/info 每页有 index/width/height/chars',
    !!ij && Array.isArray(ij.pages) && ij.pages.every((p) =>
      Number.isInteger(p.index) && typeof p.width === 'number'
      && typeof p.height === 'number' && Number.isInteger(p.chars)),
    JSON.stringify(ij && ij.pages));

  // ---------------------------------------------------------------- pdf/text
  const txt = await get('/api/pdf/text?page=0');
  check('GET /api/pdf/text?page=0 返回 200', txt.res.status === 200, `status=${txt.res.status}`);
  check('pdf/text content-type 是 JSON',
    /application\/json/.test(txt.res.headers.get('content-type') || ''),
    txt.res.headers.get('content-type') || '');
  const tj = jsonOf(txt);
  check('pdf/text ok=true、page=0、text 非空',
    !!tj && tj.ok === true && tj.page === 0 && typeof tj.text === 'string' && tj.text.length > 0,
    txt.text.slice(0, 160));

  const bad = await get('/api/pdf/text?page=-1');
  check('pdf/text?page=-1 返回 400', bad.res.status === 400, `status=${bad.res.status}`);
  const badType = await get('/api/pdf/text?page=abc');
  check('pdf/text?page=abc 返回 400', badType.res.status === 400, `status=${badType.res.status}`);

  // ---------------------------------------------------------------- pdf.worker
  const wp = '/vendor/pdfjs/build/pdf.worker.min.mjs';
  const w = await get(wp);
  check('worker 返回 200', w.res.status === 200, `status=${w.res.status}`);
  const wct = w.res.headers.get('content-type') || '';
  check('worker MIME 是 text/javascript', /^text\/javascript\b/i.test(wct), wct);
  check('worker 内容是真实 JS 且非空',
    w.buf.length > 1024 * 100 && !/^\s*<(!doctype|html)/i.test(w.text)
    && /(function|var |import|export|class )/.test(w.text.slice(0, 4000)),
    `bytes=${w.buf.length}, head=${JSON.stringify(w.text.slice(0, 40))}`);

  const wh = await fetch(BASE + wp, { method: 'HEAD', signal: AbortSignal.timeout(TIMEOUT) });
  check('worker HEAD 返回 200 且 content-length > 0',
    wh.status === 200 && Number(wh.headers.get('content-length')) > 0,
    `status=${wh.status}, length=${wh.headers.get('content-length')}`);

  console.log(`\n结果: ${pass} PASS, ${fail} FAIL`);
  if (fail) process.exit(1);
}

main().catch((err) => {
  console.error('测试入口异常：', err && err.stack ? err.stack : err);
  process.exit(1);
});
