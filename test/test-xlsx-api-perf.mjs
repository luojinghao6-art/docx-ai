#!/usr/bin/env node
// test-xlsx-api-perf.mjs — /api/xlsx 首屏体积/耗时 + 行分页 + 保存不丢未加载行。
//
// 用法：node test/test-xlsx-api-perf.mjs
// 依赖：7788（或 DOCXAI_URL）上的服务；corpus/_perf/big.xlsx（5 万行 x 20 列）。
// 会临时把服务切到 big.xlsx 并写 corpus/out.xlsx，结束后恢复 sample1.xlsx。

import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { readXlsx } from '../server/xlsx-read.mjs';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, '..');
const BASE = (process.env.DOCXAI_URL || 'http://127.0.0.1:7788').replace(/\/+$/, '');

const BIG = path.join(ROOT, 'corpus', '_perf', 'big.xlsx');
const OUT = path.join(ROOT, 'corpus', 'out.xlsx');
const PREVIEW_LIMIT = 2 * 1024 * 1024;
const TIME_LIMIT_MS = 300;
const PREVIEW_ROWS = 1000;

let passed = 0;
let failed = 0;
function check(name, ok, detail) {
  if (ok) { passed += 1; console.log('  ok   ' + name); }
  else { failed += 1; console.log('  FAIL ' + name + (detail ? '  [' + detail + ']' : '')); }
}
function median(xs) {
  const a = xs.slice().sort((x, y) => x - y);
  return a[Math.floor(a.length / 2)];
}
function rowOf(key) {
  const i = key.indexOf(':');
  return i > 0 ? Number(key.slice(0, i)) : -1;
}
function cellsInRange(sheet, start, end) {
  const out = {};
  for (const key of Object.keys(sheet.cells || {})) {
    const r = rowOf(key);
    if (r >= start && r < end) out[key] = sheet.cells[key];
  }
  return out;
}
function cellSetDiff(a, b) {
  const ka = Object.keys(a);
  const kb = Object.keys(b);
  if (ka.length !== kb.length) return `key count ${ka.length} vs ${kb.length}`;
  for (const k of ka) {
    if (!(k in b)) return 'missing ' + k;
    if (JSON.stringify(a[k]) !== JSON.stringify(b[k])) {
      return k + ' = ' + JSON.stringify(a[k]) + ' vs ' + JSON.stringify(b[k]);
    }
  }
  return null;
}
async function getJson(p, headers) {
  const res = await fetch(BASE + p, { headers, cache: 'no-store' });
  const text = await res.text();
  let json = null;
  try { json = JSON.parse(text); } catch { /* keep null */ }
  return { res, json, text };
}
async function postJson(p, body) {
  const res = await fetch(BASE + p, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify(body),
  });
  const text = await res.text();
  let json = null;
  try { json = JSON.parse(text); } catch { /* keep null */ }
  return { res, json, text };
}
async function timedPreview() {
  const t = performance.now();
  const res = await fetch(BASE + '/api/xlsx', {
    headers: { 'accept-encoding': 'gzip' },
    cache: 'no-store',
  });
  const buf = await res.arrayBuffer();
  return {
    status: res.status,
    ms: performance.now() - t,
    decoded: buf.byteLength,
    encoding: res.headers.get('content-encoding'),
    compressed: Number(res.headers.get('content-length')) || 0,
    json: JSON.parse(Buffer.from(buf).toString('utf8')),
  };
}

async function main() {
  if (!fs.existsSync(BIG)) {
    console.error('缺少 ' + BIG + '（5 万行 x 20 列的性能样本）');
    process.exit(1);
  }

  console.log('服务: ' + BASE);
  console.log('读取本地样本做对照…');
  const local = readXlsx(new Uint8Array(fs.readFileSync(BIG)));
  const localSheet = [...local.sheets.values()][0];
  const localCells = localSheet.cells;

  // ---------------------------------------------------------------- 1. 打开
  const opened = await postJson('/api/mcp', {
    name: 'xlsx_open',
    args: { path: 'corpus/_perf/big.xlsx' },
  });
  check('xlsx_open 打开 5 万行样本',
    opened.res.ok && opened.json && opened.json.ok,
    opened.res.status + ' ' + opened.text.slice(0, 120));
  if (!opened.res.ok) {
    console.log(`\nPASS ${passed} / ${passed + failed}`);
    process.exitCode = 1;
    return;
  }

  let preview = null;
  try {
    // ---------------------------------------------------------------- 2. 首屏
    const runs = [];
    for (let i = 0; i < 4; i += 1) runs.push(await timedPreview());
    const durations = runs.map((r) => r.ms);
    const sizes = runs.map((r) => r.decoded);
    const compressed = runs.map((r) => r.compressed);
    console.log('首屏耗时 ms: ' + durations.map((x) => x.toFixed(1)).join(', '));
    console.log('首屏体积: ' + (Math.max(...sizes) / 1048576).toFixed(2)
      + ' MB 原始 / ' + (Math.max(...compressed) / 1024).toFixed(0) + ' KB gzip');

    check('首屏全部 200', runs.every((r) => r.status === 200));
    check('首屏解码后 < 2MB', Math.max(...sizes) < PREVIEW_LIMIT,
      (Math.max(...sizes) / 1048576).toFixed(2) + ' MB');
    check('首屏耗时中位数 < 300ms', median(durations) < TIME_LIMIT_MS,
      median(durations).toFixed(1) + ' ms');
    check('首屏走 gzip', runs.every((r) => r.encoding === 'gzip'));
    check('gzip 后 < 1/5 原始体积',
      Math.max(...compressed) > 0 && Math.max(...compressed) < Math.max(...sizes) / 5,
      Math.max(...compressed) + ' B');

    preview = runs[0].json;
    check('返回 { ok, wb, sheets }',
      !!preview && preview.ok === true && !!preview.wb
        && preview.sheets && typeof preview.sheets === 'object');
    const id = Object.keys(preview.sheets)[0];
    const sh = preview.sheets[id];
    check('首屏 sheet 带 rowCount/colCount',
      sh && sh.rowCount === localSheet.rowCount && sh.colCount === localSheet.colCount,
      sh ? sh.rowCount + 'x' + sh.colCount : 'no sheet');

    const previewKeys = Object.keys(sh.cells || {});
    const badRow = previewKeys.find((k) => !(rowOf(k) < PREVIEW_ROWS));
    check('首屏只含前 ' + PREVIEW_ROWS + ' 行', !badRow, badRow);
    const expectPreview = Object.keys(cellsInRange(localSheet, 0, PREVIEW_ROWS)).length;
    check('首屏格子数与本地一致', previewKeys.length === expectPreview,
      previewKeys.length + ' vs ' + expectPreview);
    check('首屏 loadedRanges 从第 0 行开始',
      Array.isArray(sh.loadedRanges) && sh.loadedRanges[0]
        && sh.loadedRanges[0][0] === 0);

    // ---------------------------------------------------------------- 3. 分页
    const page = await getJson('/api/xlsx/rows?sheet=' + encodeURIComponent(id)
      + '&start=25000&count=100');
    check('rows 返回 200', page.res.status === 200, page.res.status);
    const pg = page.json || {};
    check('rows 区间正确', pg.start === 25000 && pg.end === 25100 && pg.count === 100,
      JSON.stringify({ start: pg.start, end: pg.end, count: pg.count }));
    const expectPage = cellsInRange(localSheet, 25000, 25100);
    const diff = pg.cells ? cellSetDiff(expectPage, pg.cells) : 'no cells';
    check('rows 内容与本地逐格一致', !diff, diff);

    const tail = await getJson('/api/xlsx/rows?sheet=' + encodeURIComponent(id)
      + '&start=49900&count=200');
    const tailDiff = tail.json && tail.json.cells
      ? cellSetDiff(cellsInRange(localSheet, 49900, 50100), tail.json.cells)
      : 'no cells';
    check('rows 拉表尾正确', !tailDiff, tailDiff);

    const capped = await getJson('/api/xlsx/rows?sheet=' + encodeURIComponent(id)
      + '&start=0&count=99999');
    check('rows 单次最多 2000 行',
      capped.res.status === 200 && capped.json && capped.json.count === 2000,
      capped.json ? String(capped.json.count) : String(capped.res.status));

    const neg = await getJson('/api/xlsx/rows?sheet=' + encodeURIComponent(id) + '&start=-1&count=10');
    check('rows 拒绝负数 start（400）', neg.res.status === 400, neg.res.status);
    const zero = await getJson('/api/xlsx/rows?sheet=' + encodeURIComponent(id) + '&start=0&count=0');
    check('rows 拒绝 count=0（400）', zero.res.status === 400, zero.res.status);
    const missing = await getJson('/api/xlsx/rows?sheet=__nope__&start=0&count=10');
    check('rows 未知 sheet 返回 404', missing.res.status === 404, missing.res.status);

    // ---------------------------------------------------------------- 4. 保存
    // 模拟前端：只有首屏 + 25000-25099 这一页，改两个格子后保存。
    const sheet = JSON.parse(JSON.stringify(preview.sheets[id]));
    const loaded = await getJson('/api/xlsx/rows?sheet=' + encodeURIComponent(id)
      + '&start=25000&count=100');
    Object.assign(sheet.cells, loaded.json.cells);
    sheet.cells['0:0'] = { v: 'PERF-MARK-0', t: 's' };
    sheet.cells['25050:0'] = { v: 'PERF-MARK-25050', t: 's' };
    sheet.loadedRanges = [[0, PREVIEW_ROWS - 1], [25000, 25099]];

    const tSave = performance.now();
    const saved = await postJson('/api/xlsx/save', {
      wb: preview.wb,
      sheets: { [id]: sheet },
    });
    const saveMs = performance.now() - tSave;
    console.log('保存耗时: ' + (saveMs / 1000).toFixed(1) + ' s');
    console.log('保存结果: ' + saved.text.slice(0, 200));
    check('保存成功', saved.res.ok && saved.json && saved.json.ok === true,
      saved.res.status + ' ' + saved.text.slice(0, 120));
    console.log('out.xlsx 大小: ' + (fs.existsSync(OUT) ? fs.statSync(OUT).size : -1));

    const m0 = await getJson('/api/xlsx/rows?sheet=' + encodeURIComponent(id) + '&start=0&count=1');
    check('已加载区的编辑落盘（A1）',
      m0.json && m0.json.cells && m0.json.cells['0:0']
        && m0.json.cells['0:0'].v === 'PERF-MARK-0',
      JSON.stringify(m0.json && m0.json.cells && m0.json.cells['0:0']));
    const m1 = await getJson('/api/xlsx/rows?sheet=' + encodeURIComponent(id) + '&start=25050&count=1');
    check('分页区的编辑落盘（A25051）',
      m1.json && m1.json.cells && m1.json.cells['25050:0']
        && m1.json.cells['25050:0'].v === 'PERF-MARK-25050',
      JSON.stringify(m1.json && m1.json.cells && m1.json.cells['25050:0']));

    // 未加载的 40000 / 49999 行必须原样保留
    for (const r of [40000, 49999]) {
      const rowRes = await getJson('/api/xlsx/rows?sheet=' + encodeURIComponent(id)
        + '&start=' + r + '&count=1');
      const rowDiff = rowRes.json && rowRes.json.cells
        ? cellSetDiff(cellsInRange(localSheet, r, r + 1), rowRes.json.cells)
        : 'no cells';
      check('未加载的第 ' + r + ' 行未被覆盖', !rowDiff, rowDiff);
    }

    // 直接读保存出来的 xlsx：磁盘上也不能丢行
    check('已写入 corpus/out.xlsx', fs.existsSync(OUT));
    if (fs.existsSync(OUT)) {
      console.log('磁盘读取前 out.xlsx 大小: ' + fs.statSync(OUT).size);
      const savedBook = readXlsx(new Uint8Array(fs.readFileSync(OUT)));
      const savedSheet = [...savedBook.sheets.values()][0];
      let diskDiff = null;
      for (const r of [40000, 49999]) {
        diskDiff = cellSetDiff(cellsInRange(localSheet, r, r + 1), cellsInRange(savedSheet, r, r + 1));
        if (diskDiff) { diskDiff = 'row ' + r + ': ' + diskDiff; break; }
      }
      check('磁盘文件保留未加载行', !diskDiff, diskDiff);
      check('磁盘文件写了新值',
        savedSheet.cells['0:0'] && savedSheet.cells['0:0'].v === 'PERF-MARK-0'
          && savedSheet.cells['25050:0'] && savedSheet.cells['25050:0'].v === 'PERF-MARK-25050');
      check('磁盘文件总格子数未缩水',
        Object.keys(savedSheet.cells).length === Object.keys(localCells).length,
        Object.keys(savedSheet.cells).length + ' vs ' + Object.keys(localCells).length);
    }
  } finally {
    // 恢复环境：后面的 e2e 默认期望 sample1.xlsx。
    try {
      await postJson('/api/mcp', { name: 'xlsx_open', args: { path: 'corpus/sample1.xlsx' } });
      await postJson('/api/xlsx/save', {});
    } catch { /* ignore */ }
  }

  console.log(`\nPASS ${passed} / ${passed + failed}`);
  process.exitCode = failed ? 1 : 0;
}

main().catch((err) => {
  console.error(err && err.stack ? err.stack : err);
  process.exit(1);
});
