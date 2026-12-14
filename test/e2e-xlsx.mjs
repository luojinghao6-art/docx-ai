#!/usr/bin/env node
// docx-ai/test/e2e-xlsx.mjs — XLSX 表格端到端回归
// 运行：cd /d/claude && node docx-ai/test/e2e-xlsx.mjs
// 依赖：上层目录的 node_modules/playwright；服务需已在 127.0.0.1:7788 运行
// 本脚本不会启动/停止 7788 上的服务；连不上直接 exit 2。
//
// 调试对象约定（有则优先用，没有就退回 DOM/canvas）：
//   window.__xlsx（或 __xlsxApp / xlsxApp / xlsx）
//     可选字段：wb/workbook、sheets(Map|Object)、activeSheet/sheet、sel/selection、
//               canvas、zoom、getCell(r,c)、selectCell(r,c)、setSheet(id|index)
//   契约里的固定尺寸：列表头 56px、行表头 28px、默认列宽 64px、行高 20px。

import { pathToFileURL } from 'node:url';
import { resetBaseline } from './_baseline.mjs';

const BASE = (process.env.DOCXAI_URL || 'http://127.0.0.1:7788').replace(/\/+$/, '');
const TARGET = BASE + '/xlsx';
const VIEWPORT = { width: 1400, height: 1000 };
const T = Number(process.env.E2E_TIMEOUT || 8000);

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

let pass = 0;
let fail = 0;
const failures = [];
function ok(cond, name, detail) {
  if (cond) { pass += 1; console.log(`PASS  ${name}`); }
  else { fail += 1; failures.push(name); console.log(`FAIL  ${name}${detail ? `\n      -> ${detail}` : ''}`); }
  return !!cond;
}

// 页面内探针（会被序列化，不能引用外部变量）
function installHelpers() {
  const GLOBALS = ['__xlsx', '__xlsxApp', '__sheetApp', 'xlsxApp', 'xlsx'];
  const HDR_W = 56;   // 契约：列头宽
  const HDR_H = 28;   // 契约：行头高
  const DEF_CW = 64;  // 契约：默认列宽
  const DEF_RH = 20;  // 契约：默认行高

  function findApp() {
    for (const k of GLOBALS) {
      let v;
      try { v = window[k]; } catch { continue; }
      if (!v || typeof v !== 'object') continue;
      if (v.app && typeof v.app === 'object') return v.app;
      if (v.view && typeof v.view === 'object' && (v.view.sheet || v.view.selectCell || v.view.cells)) return v.view;
      if (v.editor && typeof v.editor === 'object' && (v.editor.sheet || v.editor.cells || v.editor.canvas)) return v.editor;
      return v;
    }
    return null;
  }

  function pickSheet(app, which) {
    if (!app) return null;
    let s = which == null
      ? (app.activeSheet || app.sheet || app.currentSheet || app.curSheet || app.activeSheetObj)
      : which;
    if (typeof s === 'number') {
      const meta = ((app.wb || app.workbook || {}).sheets || [])[s];
      if (meta) s = meta.id;
    }
    if (typeof s === 'string') {
      const sheets = app.sheets;
      if (sheets instanceof Map) s = sheets.get(s);
      else if (sheets && typeof sheets === 'object') s = sheets[s];
      else s = null;
    }
    if (s && typeof s === 'object' && s.cells) return s;
    const sheets = app.sheets;
    const arr = sheets instanceof Map ? [...sheets.values()]
      : Array.isArray(sheets) ? sheets
        : sheets && typeof sheets === 'object' ? Object.values(sheets) : [];
    return arr.find((x) => x && x.cells) || null;
  }

  function activeSheetId(app) {
    if (!app) return null;
    const v = app.activeSheetId ?? app.sheetId ?? app.currentSheetId ?? app.activeId
      ?? (typeof app.activeSheet === 'string' ? app.activeSheet : null);
    return v == null ? null : v;
  }

  function sheetInfo() {
    const app = findApp();
    if (!app) return null;
    const sheet = pickSheet(app);
    const wb = app.wb || app.workbook || (app.doc && app.doc.wb) || null;
    return {
      id: activeSheetId(app) ?? (sheet && sheet.id) ?? null,
      name: (sheet && sheet.name) || null,
      index: sheet && Number.isFinite(sheet.index) ? sheet.index : null,
      names: wb && Array.isArray(wb.sheets) ? wb.sheets.map((x) => x && x.name) : null,
    };
  }

  function normCell(v) {
    if (!v) return null;
    if (Array.isArray(v) && v.length >= 2 && typeof v[0] === 'number' && typeof v[1] === 'number') {
      return { r: v[0], c: v[1] };
    }
    if (typeof v === 'string') {
      const m = /^([A-Za-z]{1,3})(\d{1,7})$/.exec(v.trim());
      if (!m) return null;
      let c = 0;
      for (const ch of m[1].toUpperCase()) c = c * 26 + (ch.charCodeAt(0) - 64);
      return { r: Number(m[2]) - 1, c: c - 1 };
    }
    if (typeof v === 'object') {
      if (v.anchor) return normCell(v.anchor) || normCell(v.focus) || normCell(v.active);
      if (v.active) return normCell(v.active);
      if (v.start) return normCell(v.start) || normCell(v.end);
      const r = v.r ?? v.row ?? v.rowIndex ?? v.r1 ?? v.y;
      const c = v.c ?? v.col ?? v.colIndex ?? v.c1 ?? v.x;
      if (Number.isFinite(r) && Number.isFinite(c)) return { r, c };
    }
    return null;
  }

  function getSel() {
    const app = findApp();
    if (!app) return null;
    const cands = [app.sel, app.selection, app.activeCell, app.selectedCell, app.cursor,
      app.selected, app.focus, app.currentCell];
    for (const v of cands) {
      const n = normCell(v);
      if (n) return n;
    }
    return null;
  }

  function refText() {
    const cands = [...document.querySelectorAll('input,[contenteditable="true"],[data-cell-ref],#cellRef,.name-box,.cell-ref')];
    for (const el of cands) {
      const v = String(el.value ?? el.textContent ?? '').trim();
      if (/^[A-Za-z]{1,3}\d{1,7}$/.test(v)) return v.toUpperCase();
    }
    const m = /(?:^|\s)([A-Za-z]{1,3}\d{1,7})(?:\s|$)/.exec(document.body.innerText || '');
    return m ? m[1].toUpperCase() : null;
  }

  function formulaText() {
    const sels = ['#formula-bar', '#formulaBar', '.formula-bar input', '.formula-bar textarea',
      '[data-role="formula"] textarea', '[data-role="formula"] input',
      '[data-formula-bar] input', '[data-formula-bar] textarea'];
    for (const s of sels) {
      const el = document.querySelector(s);
      if (el) return String(el.value ?? el.textContent ?? '');
    }
    const inputs = [...document.querySelectorAll('input[type="text"],textarea,[contenteditable="true"]')]
      .filter((el) => {
        const r = el.getBoundingClientRect();
        return r.width > 300 && r.height > 0 && r.top < 160;
      });
    return inputs.length ? String(inputs[0].value ?? inputs[0].textContent ?? '') : null;
  }

  function cellValue(r, c) {
    const app = findApp();
    if (!app) return undefined;
    const sheet = pickSheet(app);
    if (sheet && sheet.cells) {
      const cell = sheet.cells[`${r}:${c}`] ?? sheet.cells[`${r},${c}`];
      if (cell && typeof cell === 'object' && 'v' in cell) return cell.v;
      if (cell !== undefined) return cell;
    }
    for (const f of ['getCell', 'getCellValue', 'cellValue', 'getValue']) {
      if (typeof app[f] === 'function') {
        try {
          const out = app[f](r, c);
          if (out && typeof out === 'object' && 'v' in out) return out.v;
          return out;
        } catch { /* next */ }
      }
    }
    return undefined;
  }

  function visible(el) {
    if (!el) return false;
    const r = el.getBoundingClientRect();
    return r.width > 0 && r.height > 0;
  }

  function findCanvases() {
    const app = findApp();
    const out = [];
    const push = (c) => { if (c && c.getBoundingClientRect && !out.includes(c)) out.push(c); };
    if (app) {
      push(app.canvas);
      if (app.layer) push(app.layer.canvas);
      if (app.canvases) for (const c of app.canvases) push(c);
    }
    for (const c of document.querySelectorAll('canvas')) push(c);
    return out.filter(visible).sort((a, b) => {
      const ra = a.getBoundingClientRect();
      const rb = b.getBoundingClientRect();
      return rb.width * rb.height - ra.width * ra.height;
    });
  }

  function statsFor(c) {
    if (!c) return null;
    const rect = c.getBoundingClientRect();
    const dpr = window.devicePixelRatio || 1;
    let nonWhite = null;
    let hash = null;
    let sampled = 0;
    let ctxType = 'none';
    let error = null;
    try {
      const g = c.getContext('2d');
      if (g) {
        ctxType = '2d';
        const w = c.width;
        const h = c.height;
        const step = Math.max(1, Math.floor(Math.sqrt((w * h) / 40000)));
        const data = g.getImageData(0, 0, w, h).data;
        let nw = 0;
        let cnt = 0;
        let hh = 2166136261 >>> 0;
        for (let y = 0; y < h; y += step) {
          for (let x = 0; x < w; x += step) {
            const i = (y * w + x) * 4;
            const r = data[i];
            const gg = data[i + 1];
            const b = data[i + 2];
            const a = data[i + 3];
            cnt += 1;
            if (a > 8 && (r < 245 || gg < 245 || b < 245)) nw += 1;
            hh ^= (r << 16) ^ (gg << 8) ^ b;
            hh = Math.imul(hh, 16777619) >>> 0;
          }
        }
        sampled = cnt;
        nonWhite = cnt ? nw / cnt : 0;
        hash = hh.toString(16);
      } else {
        ctxType = 'non-2d';
        try { hash = 'len:' + c.toDataURL().length; } catch (e) { error = String((e && e.message) || e); }
      }
    } catch (e) {
      error = String((e && e.message) || e);
    }
    return {
      width: c.width,
      height: c.height,
      cssWidth: Math.round(rect.width),
      cssHeight: Math.round(rect.height),
      dpr,
      nonWhite,
      sampled,
      hash,
      ctxType,
      error,
    };
  }

  function stats() {
    const list = findCanvases();
    return {
      count: list.length,
      main: statsFor(list[0]),
      all: list.slice(0, 4).map(statsFor),
    };
  }

  function zoom() {
    const app = findApp();
    let z = app && (app.zoom ?? app.scale ?? app.zoomFactor ?? app.zoomScale);
    if (app && app.view && app.view.zoom != null) z = app.view.zoom;
    if (!Number.isFinite(z) || z <= 0) return 1;
    if (z > 3) z /= 100; // 120 -> 1.2
    return z;
  }

  function dimAt(obj, key, idx, def) {
    if (!obj) return def;
    let v;
    if (obj instanceof Map) v = obj.get(idx) ?? obj.get(String(idx)) ?? obj.get(Number(idx));
    else v = obj[idx] ?? obj[String(idx)];
    return Number.isFinite(v) && v > 0 ? v : def;
  }

  function cellPoint(r, c) {
    const canvas = findCanvases()[0];
    if (!canvas) return null;
    const rect = canvas.getBoundingClientRect();
    const z = zoom();
    const app = findApp();
    const sheet = pickSheet(app);
    let x = HDR_W;
    let y = HDR_H;
    for (let i = 0; i < c; i += 1) x += dimAt(sheet && sheet.colWidths, 'colWidths', i, DEF_CW);
    for (let i = 0; i < r; i += 1) y += dimAt(sheet && sheet.rowHeights, 'rowHeights', i, DEF_RH);
    x += dimAt(sheet && sheet.colWidths, 'colWidths', c, DEF_CW) / 2;
    y += dimAt(sheet && sheet.rowHeights, 'rowHeights', r, DEF_RH) / 2;
    return { x: rect.left + x * z, y: rect.top + y * z, gx: x, gy: y, zoom: z };
  }

  function selectCell(r, c) {
    const app = findApp();
    if (app) {
      for (const f of ['selectCell', 'setActiveCell', 'setSelection', 'select', 'setCursor']) {
        if (typeof app[f] === 'function') {
          try { app[f](r, c); return 'api:' + f; } catch { /* try object */ }
          try { app[f]({ r, c }); return 'api:' + f; } catch { /* next */ }
        }
      }
    }
    return cellPoint(r, c) ? 'point' : null;
  }

  function tabNodes() {
    const sel = '[role="tab"],.sheet-tab,.sheet-tabs button,.tabs button,[data-sheet-id],[data-sheet]';
    const all = [...document.querySelectorAll(sel)].filter((el) => {
      const t = (el.textContent || '').trim();
      return t.length > 0 && t.length <= 24 && visible(el) && el.tagName !== 'CANVAS';
    });
    return all.filter((el) => !all.some((o) => o !== el && el.contains(o)));
  }

  function sheetTabs() {
    return tabNodes().map((el, i) => ({ i, text: (el.textContent || '').trim() }));
  }

  function clickTab(i) {
    const el = tabNodes()[i];
    if (!el) return false;
    el.click();
    return true;
  }

  function nextSheet() {
    const app = findApp();
    const info = sheetInfo();
    const wb = app && (app.wb || app.workbook);
    const metas = wb && Array.isArray(wb.sheets) ? wb.sheets : null;
    const idx = info && Number.isFinite(info.index) ? info.index : 0;
    const targetIdx = metas && metas.length > 1 ? (idx + 1) % metas.length : null;
    const target = targetIdx != null ? metas[targetIdx] : null;
    if (app && target) {
      for (const f of ['activateSheet', 'setSheet', 'selectSheet', 'showSheet', 'setActiveSheet']) {
        if (typeof app[f] === 'function') {
          try { app[f](target.id); return { ok: true, via: 'api:' + f, target }; } catch { /* try idx */ }
          try { app[f](targetIdx); return { ok: true, via: 'api:' + f, target }; } catch { /* next */ }
        }
      }
    }
    const tabs = sheetTabs();
    if (tabs.length > 1) {
      const pick = target && target.name ? tabs.find((t) => t.text === target.name) : null;
      const i = pick ? pick.i : (targetIdx != null && targetIdx < tabs.length ? targetIdx : 1 % tabs.length);
      if (clickTab(i)) return { ok: true, via: 'dom', target, tab: tabs[i] };
    }
    return { ok: false, via: null, target, tabs };
  }

  function diag() {
    const body = (document.body && document.body.innerText) || '';
    const app = findApp();
    return {
      url: location.href,
      title: document.title,
      bodySnippet: body.replace(/\s+/g, ' ').slice(0, 260),
      canvasCount: findCanvases().length,
      htmlCanvasCount: document.querySelectorAll('canvas').length,
      globals: GLOBALS.filter((k) => { try { return window[k] != null; } catch { return false; } }),
      appKeys: app ? Object.keys(app).slice(0, 30) : [],
      hasSelApi: !!getSel(),
    };
  }

  window.__e2eX = {
    stats, cellPoint, selectCell, getSel, refText, formulaText, cellValue,
    sheetInfo, sheetTabs, clickTab, nextSheet, diag,
  };
}

async function selectCell(page, r, c) {
  const via = await page.evaluate(({ r, c }) => window.__e2eX.selectCell(r, c), { r, c });
  if (via && via.startsWith('api')) return { via };
  const pt = await page.evaluate(({ r, c }) => window.__e2eX.cellPoint(r, c), { r, c });
  if (!pt) return { via: null };
  await page.mouse.click(pt.x, pt.y);
  return { via: 'mouse', pt };
}

async function main() {
  // 只探测服务，不启动/不关闭
  try {
    await fetch(BASE + '/api/health', { signal: AbortSignal.timeout(4000) });
  } catch {
    try {
      await fetch(TARGET, { signal: AbortSignal.timeout(4000) });
    } catch (err) {
      console.error(`服务不可用：${BASE}（${(err && err.message) || err}）`);
      console.error('先启动：cd /d/claude/docx-ai && node server/index.mjs');
      process.exit(2);
    }

  // 每个套件开头把服务端重置到基线，别吃前面套件留下的脏状态。
  await resetBaseline(BASE);
  }

  const chromium = await loadChromium();
  const browser = await chromium.launch({ headless: process.env.HEADED !== '1' });
  const page = await browser.newPage({ viewport: VIEWPORT });
  const pageErrors = [];
  page.on('pageerror', (e) => pageErrors.push('pageerror: ' + e.message));
  page.on('console', (m) => { if (m.type() === 'error') pageErrors.push('console: ' + m.text()); });

  console.log('=== docx-ai XLSX E2E ===');
  console.log(`目标 ${TARGET}`);

  let status = 0;
  let navErr = null;
  try {
    const resp = await page.goto(TARGET, { waitUntil: 'domcontentloaded', timeout: 15000 });
    status = resp ? resp.status() : 0;
  } catch (e) {
    navErr = e;
  }
  ok(status === 200, '1 路由 /xlsx 可访问（HTTP 200）',
    navErr ? String(navErr.message || navErr) : `HTTP ${status}`);

  let hasCanvas = false;
  try {
    await page.waitForFunction(() => {
      const cs = [...document.querySelectorAll('canvas')];
      return cs.some((c) => {
        const r = c.getBoundingClientRect();
        return r.width > 0 && r.height > 0;
      });
    }, null, { timeout: T });
    hasCanvas = true;
  } catch { /* 下面统一报 */ }

  let diag = null;
  try {
    await page.evaluate(installHelpers);
    diag = await page.evaluate(() => window.__e2eX.diag());
  } catch (e) {
    diag = { error: String((e && e.message) || e) };
  }

  ok(hasCanvas, '1 Canvas 出现', `canvasCount=${diag && diag.canvasCount} 页面=${JSON.stringify(diag && diag.bodySnippet)}`);

  if (!diag || diag.error) {
    ok(false, '1 页面内探针安装', JSON.stringify(diag));
  }

  const target = { r: 1, c: 1 }; // B2

  if (!hasCanvas) {
    const why = status !== 200
      ? `HTTP ${status}（${TARGET} 未实现或未路由）`
      : `页面无可见 canvas；body=${JSON.stringify((diag && diag.bodySnippet) || '')}`;
    ok(false, '2 网格渲染：canvas 宽高 > 0', why);
    ok(false, '2 画布上有非白像素', why);
    ok(false, '3 单击选中 B2', why);
    ok(false, '4 双击编辑并输入 12345', why);
    ok(false, '5 切换到下一个 sheet 标签', why);
    ok(false, '6 状态栏出现「已保存」', why);
  } else {
    // 2. 网格渲染
    const st = await page.evaluate(() => window.__e2eX.stats());
    const main = st && st.main;
    ok(!!main && main.width > 0 && main.height > 0, '2 网格渲染：canvas 宽高 > 0',
      JSON.stringify(main));
    const nw = main && main.nonWhite;
    ok(Number.isFinite(nw) && nw > 0.001, '2 画布上有非白像素（网格已渲染）',
      main
        ? `nonWhite=${nw == null ? '无法读取' : (nw * 100).toFixed(2) + '%'} ctx=${main.ctxType} sampled=${main.sampled}${main.error ? ' error=' + main.error : ''}`
        : '无 canvas');

    // 3. 点选：canvas 网格的命中依赖上一帧绘制完成，全量跑时偶发第一次点击落空。
    //    最多重试 3 次，每次都真的读一遍选区再判定，不靠固定等待赌时序。
    let selRes = null;
    let sel = null;
    let ref = null;
    let selOk = false;
    for (let attempt = 1; attempt <= 3 && !selOk; attempt += 1) {
      selRes = await selectCell(page, target.r, target.c);
      await page.waitForTimeout(150 + attempt * 120);
      sel = await page.evaluate(() => window.__e2eX.getSel());
      ref = await page.evaluate(() => window.__e2eX.refText());
      selOk = sel
        ? (sel.r === target.r && sel.c === target.c)
        : ref === 'B2';
      if (!selOk && attempt < 3) {
        console.log(`      第 ${attempt} 次点选未生效（via=${selRes && selRes.via}），重试`);
      }
    }
    ok(selOk, '3 单击选中 B2',
      sel ? `via=${selRes && selRes.via} sel=${JSON.stringify(sel)}`
        : `via=${selRes && selRes.via}；页面未暴露选择状态，名称框=${JSON.stringify(ref)}`);

    // 4. 双击编辑
    let pt = selRes.pt;
    if (!pt) pt = await page.evaluate(({ r, c }) => window.__e2eX.cellPoint(r, c), target);
    if (!pt) {
      ok(false, '4 双击编辑并输入 12345', '无法计算 B2 的屏幕坐标');
    } else {
      const readActive = () => page.evaluate(() => {
        const el = document.activeElement;
        return el ? { tag: el.tagName, type: el.type || null, value: el.value ?? null } : null;
      });
      // 双击没打开发编辑器时再点一次：canvas 命中同样依赖渲染时序。
      let active = null;
      for (let attempt = 1; attempt <= 3; attempt += 1) {
        await page.mouse.dblclick(pt.x, pt.y);
        await page.waitForTimeout(180 + attempt * 100);
        active = await readActive();
        if (active && /^(INPUT|TEXTAREA)$/.test(active.tag)) break;
      }
      if (active && /^(INPUT|TEXTAREA)$/.test(active.tag)) {
        await page.keyboard.press('Control+A');
      }
      await page.keyboard.type('12345');
      await page.keyboard.press('Enter');
      await page.waitForTimeout(250);
      const val = await page.evaluate(({ r, c }) => window.__e2eX.cellValue(r, c), target);
      let fb = null;
      if (!(val !== undefined && String(val) === '12345')) {
        await selectCell(page, target.r, target.c);
        await page.waitForTimeout(100);
        fb = await page.evaluate(() => window.__e2eX.formulaText());
      }
      const modelOk = val !== undefined && String(val) === '12345';
      const fbOk = String(fb == null ? '' : fb).trim() === '12345';
      ok(modelOk || fbOk, '4 双击编辑 B2 输入 12345，模型值变为 12345',
        `model=${JSON.stringify(val)} formula=${JSON.stringify(fb)} active=${JSON.stringify(active)}`);
    }

    // 5. 切 sheet
    const beforeInfo = await page.evaluate(() => window.__e2eX.sheetInfo());
    const beforeStats = await page.evaluate(() => window.__e2eX.stats());
    const sw = await page.evaluate(() => window.__e2eX.nextSheet());
    let switched = !!(sw && sw.ok);
    if (!switched) {
      const tabs = await page.evaluate(() => window.__e2eX.sheetTabs());
      if (tabs && tabs.length > 1) switched = await page.evaluate((i) => window.__e2eX.clickTab(i), 1);
      sw.tabs = tabs;
    }
    let afterInfo = null;
    let afterStats = null;
    if (switched) {
      for (let i = 0; i < 25; i += 1) {
        await page.waitForTimeout(100);
        afterStats = await page.evaluate(() => window.__e2eX.stats());
        afterInfo = await page.evaluate(() => window.__e2eX.sheetInfo());
        const h1 = beforeStats && beforeStats.main && beforeStats.main.hash;
        const h2 = afterStats && afterStats.main && afterStats.main.hash;
        const idChanged = beforeInfo && afterInfo
          && (beforeInfo.id !== afterInfo.id || beforeInfo.name !== afterInfo.name || beforeInfo.index !== afterInfo.index);
        if ((h1 && h2 && h1 !== h2) || idChanged) break;
      }
    }
    ok(switched, '5 切换到下一个 sheet 标签', JSON.stringify(sw));
    const h1 = beforeStats && beforeStats.main && beforeStats.main.hash;
    const h2 = afterStats && afterStats.main && afterStats.main.hash;
    const idChanged = !!(beforeInfo && afterInfo
      && (beforeInfo.id !== afterInfo.id || beforeInfo.name !== afterInfo.name || beforeInfo.index !== afterInfo.index));
    const hashChanged = !!(h1 && h2 && h1 !== h2);
    ok(idChanged || hashChanged, '5 切换后表头/内容变化',
      `before=${JSON.stringify(beforeInfo)} after=${JSON.stringify(afterInfo)} hash ${h1} -> ${h2}`);

    // 6. 保存
    let clicked = false;
    let btnInfo = '';
    try {
      const btn = page.getByRole('button', { name: /保存/ }).first();
      const n = await btn.count();
      if (n > 0) {
        await btn.click();
        clicked = true;
        btnInfo = `role=button 匹配 ${n}`;
      }
    } catch { /* fallback */ }
    if (!clicked) {
      clicked = await page.evaluate(() => {
        const els = [...document.querySelectorAll('button,a,[role="button"]')];
        const el = els.find((e) => /保存/.test((e.textContent || '').trim())
          && e.getBoundingClientRect().width > 0);
        if (!el) return false;
        el.click();
        return true;
      });
      btnInfo = clicked ? '文本匹配「保存」' : '找不到保存按钮';
    }
    ok(clicked, '6 找到并点击保存按钮', btnInfo);

    let saved = false;
    let statusText = '';
    if (clicked) {
      try {
        await page.waitForFunction(() => /已保存/.test(document.body.innerText || ''),
          null, { timeout: 6000 });
        saved = true;
      } catch { /* 下面读状态 */ }
      statusText = await page.evaluate(() => {
        const sels = ['[role="status"]', '#status', '.status', '.status-bar', '[data-status]'];
        for (const s of sels) {
          const el = document.querySelector(s);
          if (el) return (el.textContent || '').trim();
        }
        const m = /(已保存|保存中|保存失败)[^\n]{0,60}/.exec(document.body.innerText || '');
        return m ? m[0] : '';
      });
    }
    ok(saved, '6 状态栏出现「已保存」',
      statusText ? `status=${JSON.stringify(statusText)}` : '页面中未出现「已保存」');
  }

  if (pageErrors.length) {
    console.log('\n页面错误（前 8 条）：');
    for (const e of pageErrors.slice(0, 8)) console.log('  ' + e);
  }

  await page.close();
  await browser.close();

  console.log('\n========================================');
  console.log(`PASS ${pass}   FAIL ${fail}`);
  if (fail) {
    console.log('失败项：');
    for (const f of failures) console.log(`  - ${f}`);
    process.exitCode = 1;
  } else {
    console.log('全部通过');
  }
  console.log('========================================');
}

main().catch((err) => {
  console.error('测试入口异常：', err && err.stack ? err.stack : err);
  process.exit(1);
});
