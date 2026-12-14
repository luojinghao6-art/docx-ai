#!/usr/bin/env node
// docx-ai/test/e2e-xlsx-format.mjs — XLSX 格式工具栏 / 插入行列 / 冻结窗格 E2E
// 运行：node test/e2e-xlsx-format.mjs
//      DOCXAI_URL=http://127.0.0.1:7788 node test/e2e-xlsx-format.mjs   # 复用已有服务
// 不设 DOCXAI_URL 时自己拉起一个隔离实例，跑完杀掉；不会碰 7788。
//
// 覆盖：
//   1. 选中 E20:F21 点加粗/填充/数字格式/外框 -> 模型 cell.s 变化。
//   2. 保存 -> openpyxl 读回 bold=True、fill、number_format、border。
//   3. 工具栏插入行 -> rowCount +1、下方内容下移；Ctrl+Z 还原。
//   4. 视图菜单冻结到当前行/列 -> 滚动后冻结区坐标不动，滚动区移动。

import { spawn, spawnSync } from 'node:child_process';
import net from 'node:net';
import os from 'node:os';
import path from 'node:path';
import fs from 'node:fs/promises';
import { readFileSync } from 'node:fs';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { readXlsx } from '../server/xlsx-read.mjs';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, '..');
const VIEWPORT = { width: 1400, height: 1000 };
const T = Number(process.env.E2E_TIMEOUT || 15000);

let BASE = (process.env.DOCXAI_URL || '').replace(/\/+$/, '');
let TARGET = BASE ? BASE + '/xlsx' : '';
let serverChild = null;
let sessionDir = null;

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

function portFree(port) {
  return new Promise((resolve) => {
    const srv = net.createServer();
    srv.once('error', () => resolve(false));
    srv.once('listening', () => { try { srv.close(() => resolve(true)); } catch { resolve(true); } });
    srv.listen(port, '127.0.0.1');
  });
}

async function pickPort(start) {
  for (let p = start; p < start + 60; p += 1) {
    if (await portFree(p)) return p;
  }
  throw new Error('找不到空闲端口');
}

function killTree(child) {
  if (!child || child.exitCode != null || child.signalCode != null) return;
  try {
    if (process.platform === 'win32') {
      spawnSync('taskkill', ['/pid', String(child.pid), '/T', '/F'], { windowsHide: true });
    } else {
      try { process.kill(-child.pid, 'SIGKILL'); } catch { child.kill('SIGKILL'); }
    }
  } catch { try { child.kill(); } catch { /* ignore */ } }
}

async function startServer() {
  const port = await pickPort(7920);
  sessionDir = await fs.mkdtemp(path.join(os.tmpdir(), 'docxai-xlsx-fmt-'));
  const child = spawn(process.execPath, [path.join(ROOT, 'server', 'index.mjs')], {
    cwd: ROOT,
    env: {
      ...process.env,
      PORT: String(port),
      HOST: '127.0.0.1',
      DOCX_AI_MCP: '0',
      DOCXAI_NO_OPEN: '1',
      DOCXAI_SESSION_DIR: sessionDir,
    },
    stdio: ['ignore', 'pipe', 'pipe'],
    detached: true,
    windowsHide: true,
  });
  let log = '';
  child.stdout.on('data', (d) => { log += d; });
  child.stderr.on('data', (d) => { log += d; });
  const base = `http://127.0.0.1:${port}`;
  const deadline = Date.now() + 30000;
  while (Date.now() < deadline) {
    if (child.exitCode != null) throw new Error(`隔离实例提前退出\n${log}`);
    try {
      const res = await fetch(`${base}/api/health`, { signal: AbortSignal.timeout(1200) });
      const h = await res.json().catch(() => null);
      if (res.ok && h && h.ok === true && Number(h.pid) === child.pid) {
        serverChild = child;
        return base;
      }
    } catch { /* 还没起来 */ }
    await new Promise((r) => setTimeout(r, 200));
  }
  throw new Error(`隔离实例 30s 未就绪\n${log}`);
}

async function cleanup() {
  if (serverChild) killTree(serverChild);
  if (sessionDir) await fs.rm(sessionDir, { recursive: true, force: true }).catch(() => {});
}

let pass = 0;
let fail = 0;
const failures = [];
function ok(cond, name, detail) {
  if (cond) { pass += 1; console.log(`PASS  ${name}`); }
  else { fail += 1; failures.push(name); console.log(`FAIL  ${name}${detail ? `\n      -> ${detail}` : ''}`); }
  return !!cond;
}

function readWithOpenpyxl(file, sheetName) {
  const py = [
    'import json, sys, openpyxl',
    'wb = openpyxl.load_workbook(sys.argv[1], data_only=False)',
    'ws = wb[sys.argv[2]] if sys.argv[2] in wb.sheetnames else wb[wb.sheetnames[0]]',
    'out = {}',
    'for ref in ("E20", "F20", "E21", "F21"):',
    '    c = ws[ref]',
    '    out[ref] = {',
    '        "bold": bool(c.font.b),',
    '        "fill": (c.fill.fgColor.rgb if c.fill and c.fill.patternType else None),',
    '        "fmt": c.number_format,',
    '        "border": {s: getattr(c.border, s).style for s in ("left", "right", "top", "bottom")},',
    '        "value": c.value,',
    '    }',
    'print(json.dumps(out, ensure_ascii=False))',
  ].join('\n');
  const r = spawnSync(process.env.PYTHON || 'python', ['-c', py, file, sheetName || ''], {
    encoding: 'utf8',
  });
  if (r.status !== 0) throw new Error(`openpyxl 失败：${r.stderr || r.stdout}`);
  return JSON.parse(String(r.stdout).trim());
}

async function main() {
  const chromium = await loadChromium();

  if (!BASE) {
    BASE = await startServer();
    TARGET = BASE + '/xlsx';
  } else {
    let healthy = false;
    try {
      const res = await fetch(BASE + '/api/health', { signal: AbortSignal.timeout(4000) });
      healthy = res.ok;
    } catch { /* fallthrough */ }
    if (!healthy) {
      console.error(`服务不可用：${BASE}`);
      process.exit(2);
    }
  }

  const browser = await chromium.launch({ headless: process.env.HEADED !== '1' });
  const context = await browser.newContext({ viewport: VIEWPORT });
  const page = await context.newPage();
  const pageErrors = [];
  page.on('pageerror', (e) => pageErrors.push('pageerror: ' + e.message));
  page.on('console', (m) => { if (m.type() === 'error') pageErrors.push('console: ' + m.text()); });

  let savedPath = null;
  page.on('response', async (resp) => {
    try {
      if (resp.request().method() === 'POST' && /\/api\/xlsx\/save$/.test(new URL(resp.url()).pathname)) {
        const body = await resp.json().catch(() => null);
        if (body && body.path) savedPath = body.path;
      }
    } catch { /* ignore */ }
  });

  console.log('=== docx-ai XLSX 格式/插入行列/冻结 E2E ===');
  console.log(`目标 ${TARGET}`);

  try {
    const resp = await page.goto(TARGET, { waitUntil: 'domcontentloaded', timeout: 15000 });
    ok(resp && resp.status() === 200, '路由 /xlsx 可访问（HTTP 200）', resp ? `HTTP ${resp.status()}` : 'no response');

    let ready = false;
    try {
      await page.waitForFunction(() => !!(
        window.__xlsx && window.__xlsx.view && window.__xlsx.view.sheet
        && document.getElementById('fmtBold')
      ), null, { timeout: T });
      ready = true;
    } catch { /* 下面统一报 */ }
    if (!ok(ready, '页面与格式工具栏就绪')) throw new Error('页面未就绪');

    // ---------------------------------------------------------------------
    // 0. 清成可预测的数据集：E20:F21 写 1..4，作为格式作用区。
    // ---------------------------------------------------------------------
    const setup = await page.evaluate(() => {
      const v = window.__xlsx.view;
      const s = v.sheet;
      s.cells = {};
      s.merges = [];
      s.colWidths = {};
      s.rowHeights = {};
      s.loadedRanges = [[0, 999999]];
      delete s.frozen;
      v.invalidateStructure();
      v.setSheet(v.sheetId);
      v.setZoom(1);
      v.scrollX = 0;
      v.scrollY = 0;
      const put = (r, c, val) => v.setCellText(r, c, val);
      put(19, 4, '1'); put(19, 5, '2');
      put(20, 4, '3'); put(20, 5, '4');
      put(22, 4, 'MOVE');
      put(200, 60, 'FAR');
      v.undoStack.length = 0;
      v.redoStack.length = 0;
      v.anchor = { r: 19, c: 4 };
      v.focus = { r: 20, c: 5 };
      v._afterSelect();
      v.focusInput();
      const before = {};
      for (const k of ['19:4', '19:5', '20:4', '20:5']) before[k] = s.cells[k].s ?? null;
      return { before, styles: v.wb.styles.length, rowCount: s.rowCount };
    });
    ok(Object.values(setup.before).every((v) => v == null), '格式作用区初始无显式样式');

    // ---------------------------------------------------------------------
    // 1. 选中 E20:F21 -> 加粗 / 填充 / 数字格式 / 外框
    // ---------------------------------------------------------------------
    await page.click('#fmtBold');
    const afterBold = await page.evaluate(() => {
      const v = window.__xlsx.view;
      const ids = ['19:4', '19:5', '20:4', '20:5'].map((k) => v.sheet.cells[k].s);
      return {
        ids,
        styles: v.wb.styles.length,
        bold: ids.map((id) => v.wb.styles[id] && v.wb.styles[id].font && v.wb.styles[id].font.bold),
        pressed: document.getElementById('fmtBold').getAttribute('aria-pressed'),
      };
    });
    ok(afterBold.ids.every((id) => id != null), '点击加粗后模型 cell.s 全部有值', JSON.stringify(afterBold.ids));
    ok(afterBold.bold.every(Boolean), '新样式 font.bold 全部为 true', JSON.stringify(afterBold.bold));
    ok(afterBold.pressed === 'true', '加粗按钮状态跟随活动格');
    ok(afterBold.styles > setup.styles, '样式表新增了 Style 条目', `${setup.styles} -> ${afterBold.styles}`);

    // 填充色（取色器 input 事件）
    await page.evaluate(() => {
      const el = document.getElementById('fmtFill');
      el.value = '#fff2cc';
      el.dispatchEvent(new Event('input', { bubbles: true }));
    });
    // 数字格式 0.0%
    await page.selectOption('#fmtNum', '0.0%');
    // 外框
    await page.click('#fmtBorderOuter');

    const afterMore = await page.evaluate(() => {
      const v = window.__xlsx.view;
      const id = v.sheet.cells['19:4'].s;
      const st = v.wb.styles[id];
      return {
        fill: st.fill,
        numFmt: st.numFmt,
        border: st.border,
        allSame: ['19:4', '19:5', '20:4', '20:5']
          .every((k) => v.sheet.cells[k].s === id),
        numSel: document.getElementById('fmtNum').value,
      };
    });
    ok(afterMore.fill === 'FFF2CC', '填充色写入样式', String(afterMore.fill));
    ok(afterMore.numFmt === '0.0%', '数字格式写入样式', String(afterMore.numFmt));
    const corner = await page.evaluate(() => {
      const v = window.__xlsx.view;
      const st = v.wb.styles[v.sheet.cells['20:5'].s];
      return st && st.border ? st.border : null;
    });
    ok(!!afterMore.border && !!afterMore.border.top && !!afterMore.border.left
      && !afterMore.border.right && !afterMore.border.bottom,
    '外框左上角只写 top+left', JSON.stringify(afterMore.border));
    ok(!!corner && !!corner.right && !!corner.bottom,
      '外框右下角只写 right+bottom', JSON.stringify(corner));
    ok(afterMore.numSel === '0.0%', '数字格式下拉跟随活动格');

    // ---------------------------------------------------------------------
    // 2. 保存 -> openpyxl 读回
    // ---------------------------------------------------------------------
    await page.click('#saveBtn');
    let saved = false;
    try {
      await page.waitForFunction(() => {
        const el = document.getElementById('status');
        return el && /已保存/.test(el.textContent || '');
      }, null, { timeout: 15000 });
      saved = true;
    } catch { /* 下面报 */ }
    ok(saved, '保存返回成功状态',
      await page.evaluate(() => (document.getElementById('status') || {}).textContent || ''));
    // /api/xlsx/save 只回 basename；按工程里的固定输出位置兜底。
    const candidates = [
      savedPath,
      path.join(ROOT, 'corpus', 'out.xlsx'),
      path.join(ROOT, 'out.xlsx'),
    ].filter(Boolean);
    let resolved = null;
    for (const cand of candidates) {
      try {
        const st = await fs.stat(cand);
        if (st.isFile()) { resolved = cand; break; }
      } catch { /* try next */ }
    }
    savedPath = resolved || candidates[0];
    ok(!!resolved, '定位到保存后的文件', String(savedPath));

    let py = null;
    try {
      py = readWithOpenpyxl(savedPath, '销售');
      ok(true, 'openpyxl 能打开保存后的文件');
    } catch (err) {
      ok(false, 'openpyxl 能打开保存后的文件', String(err && err.message));
    }
    if (py) {
      const e20 = py.E20 || py['E20'];
      ok(e20 && e20.bold === true, 'openpyxl 读回 E20 bold=True', JSON.stringify(e20));
      ok(e20 && String(e20.fill || '').toUpperCase().endsWith('FFF2CC'), 'openpyxl 读回填充色', String(e20 && e20.fill));
      ok(e20 && e20.fmt === '0.0%', 'openpyxl 读回数字格式 0.0%', String(e20 && e20.fmt));
      ok(e20 && e20.border && e20.border.left === 'thin' && e20.border.top === 'thin',
        'openpyxl 读回外框边框', JSON.stringify(e20 && e20.border));
      ok(e20 && String(e20.value) === '1', 'openpyxl 读回原值未丢', String(e20 && e20.value));
      const f21 = py.F21 || py['F21'];
      ok(f21 && f21.bold === true, 'openpyxl 读回 F21 bold=True', JSON.stringify(f21));

      // 写侧 styles.xml 只允许 append：原有 style 索引必须原样保留。
      try {
        const origWb = readXlsx(readFileSync(path.join(ROOT, 'corpus', 'sample1.xlsx'))).wb;
        const savedWb = readXlsx(readFileSync(savedPath)).wb;
        const n = origWb.styles.length;
        const samePrefix = JSON.stringify(origWb.styles)
          === JSON.stringify(savedWb.styles.slice(0, n));
        ok(samePrefix, 'styles.xml 原有 cellXfs 索引未重排，只追加',
          `orig ${n} / saved ${savedWb.styles.length}`);
        ok(savedWb.styles.length > n, '保存文件里 styles 数量增加',
          `${n} -> ${savedWb.styles.length}`);
      } catch (err) {
        ok(false, 'styles.xml 原有 cellXfs 索引未重排，只追加', String(err && err.message));
      }
    }

    // ---------------------------------------------------------------------
    // 3. 插入行 -> 行数 +1、内容下移；Ctrl+Z 还原
    // ---------------------------------------------------------------------
    const beforeInsert = await page.evaluate(() => {
      const v = window.__xlsx.view;
      v.anchor = { r: 22, c: 4 }; // E23 = MOVE
      v.focus = { r: 22, c: 4 };
      v._afterSelect();
      return { rowCount: Number(v.sheet.rowCount) || 0, move: v.sheet.cells['22:4']?.v };
    });
    await page.click('#insertRowBtn');
    const afterInsert = await page.evaluate(() => {
      const v = window.__xlsx.view;
      return { rowCount: Number(v.sheet.rowCount) || 0, moveDown: v.sheet.cells['23:4']?.v };
    });
    ok(afterInsert.rowCount === beforeInsert.rowCount + 1, '插入行后 rowCount +1',
      `${beforeInsert.rowCount} -> ${afterInsert.rowCount}`);
    ok(afterInsert.moveDown === beforeInsert.move, '下方单元格内容下移一行',
      `${beforeInsert.move} -> ${afterInsert.moveDown}`);

    await page.keyboard.press('Control+z');
    const afterUndo = await page.evaluate(() => {
      const v = window.__xlsx.view;
      return { rowCount: Number(v.sheet.rowCount) || 0, move: v.sheet.cells['22:4']?.v };
    });
    ok(afterUndo.rowCount === beforeInsert.rowCount, 'Ctrl+Z 撤销后 rowCount 还原',
      `${afterInsert.rowCount} -> ${afterUndo.rowCount}`);
    ok(afterUndo.move === beforeInsert.move, 'Ctrl+Z 撤销后内容回原位', String(afterUndo.move));

    // ---------------------------------------------------------------------
    // 4. 冻结到当前行/列 -> 滚动后冻结区坐标不动
    // ---------------------------------------------------------------------
    const freezeSetup = await page.evaluate(() => {
      const v = window.__xlsx.view;
      v.anchor = { r: 2, c: 1 }; // B3
      v.focus = { r: 2, c: 1 };
      v._afterSelect();
      return true;
    });
    await page.click('#viewBtn');
    await page.click('#freezeRowBtn');
    await page.click('#viewBtn');
    await page.click('#freezeColBtn');
    const frozen = await page.evaluate(() => window.__xlsx.view.getFrozen());
    ok(frozen.row === 3 && frozen.col === 2, '冻结到当前行/列（3 行 / 2 列）', JSON.stringify(frozen));

    const beforeScroll = await page.evaluate(() => {
      const v = window.__xlsx.view;
      v.scrollX = 0;
      v.scrollY = 0;
      v.redraw();
      const view = v._view();
      const r0 = v._rectOf(view, 0, 0, 0, 0);
      const r5 = v._rectOf(view, 5, 0, 5, 0);
      const c5 = v._rectOf(view, 0, 5, 0, 5);
      return {
        r0: { x: r0.x, y: r0.y },
        r5y: r5.y,
        c5x: c5.x,
        headerY0: v._yOfRow(view, 0),
        headerX0: v._xOfCol(view, 0),
        bodyTop: view.bodyTop,
        bodyLeft: view.bodyLeft,
      };
    });
    const afterScroll = await page.evaluate(() => {
      const v = window.__xlsx.view;
      v.scrollX = 220;
      v.scrollY = 220;
      v.redraw();
      const view = v._view();
      const r0 = v._rectOf(view, 0, 0, 0, 0);
      const r5 = v._rectOf(view, 5, 0, 5, 0);
      const c5 = v._rectOf(view, 0, 5, 0, 5);
      return {
        r0: { x: r0.x, y: r0.y },
        r5y: r5.y,
        c5x: c5.x,
        headerY0: v._yOfRow(view, 0),
        headerX0: v._xOfCol(view, 0),
        scrollX: v.scrollX,
        scrollY: v.scrollY,
      };
    });
    ok(afterScroll.r0.y === beforeScroll.r0.y && afterScroll.r0.x === beforeScroll.r0.x,
      '滚动后冻结角 A1 屏幕坐标不动',
      `${JSON.stringify(beforeScroll.r0)} -> ${JSON.stringify(afterScroll.r0)}`);
    ok(afterScroll.headerY0 === beforeScroll.headerY0, '滚动后冻结行表头 Y 不动',
      `${beforeScroll.headerY0} -> ${afterScroll.headerY0}`);
    ok(afterScroll.headerX0 === beforeScroll.headerX0, '滚动后冻结列表头 X 不动',
      `${beforeScroll.headerX0} -> ${afterScroll.headerX0}`);
    ok(afterScroll.r5y < beforeScroll.r5y, '滚动区行坐标随 scrollY 上移',
      `${beforeScroll.r5y} -> ${afterScroll.r5y}`);
    ok(afterScroll.c5x < beforeScroll.c5x, '滚动区列坐标随 scrollX 左移',
      `${beforeScroll.c5x} -> ${afterScroll.c5x}`);
    ok(afterScroll.scrollX > 0 && afterScroll.scrollY > 0, '滚动量生效');

    ok(pageErrors.length === 0, '页面无 JS 运行时错误', pageErrors.slice(0, 4).join(' | '));
  } finally {
    await page.close();
    await browser.close();
    await cleanup();
  }

  console.log(`\nPASS ${pass}   FAIL ${fail}`);
  if (fail) console.log('失败项：\n  - ' + failures.join('\n  - '));
  process.exitCode = fail ? 1 : 0;
}

main().catch(async (err) => {
  console.error('E2E 异常：', err && err.stack ? err.stack : err);
  await cleanup();
  process.exit(1);
});
