#!/usr/bin/env node
// docx-ai/test/e2e-pdf.mjs — PDF 阅读器端到端回归
// 运行：cd /d/claude && node docx-ai/test/e2e-pdf.mjs
// 依赖：上层目录的 node_modules/playwright；服务需已在 127.0.0.1:7788 运行
// 本脚本不会启动/停止 7788 上的服务；连不上直接 exit 2。
//
// 调试对象约定（有则优先用，没有就退回 DOM/canvas）：
//   window.__pdf（或 __pdfApp / pdfApp / __pdfViewer）
//     可选字段：pages[{canvas}]、viewer.pages、canvas、zoom、
//               nextPage()、setZoom(z|percent)

import { pathToFileURL } from 'node:url';
import { resetBaseline } from './_baseline.mjs';

const BASE = (process.env.DOCXAI_URL || 'http://127.0.0.1:7788').replace(/\/+$/, '');
const TARGET = BASE + '/pdf';
const VIEWPORT = { width: 1400, height: 1000 };
const T = Number(process.env.E2E_TIMEOUT || 20000);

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
  const GLOBALS = ['__pdf', '__pdfApp', 'pdfApp', '__pdfViewer', 'pdfViewer'];

  function visible(el) {
    if (!el) return false;
    const r = el.getBoundingClientRect();
    return r.width > 0 && r.height > 0;
  }

  function findApp() {
    for (const k of GLOBALS) {
      let v;
      try { v = window[k]; } catch { continue; }
      if (!v || typeof v !== 'object') continue;
      if (v.app && typeof v.app === 'object') return v.app;
      return v;
    }
    return null;
  }

  function pageCanvases() {
    const app = findApp();
    const out = [];
    const push = (c) => {
      if (c && c.getBoundingClientRect && !out.includes(c) && visible(c)) out.push(c);
    };
    if (app) {
      const pages = app.pages || (app.viewer && app.viewer.pages);
      if (Array.isArray(pages)) {
        for (const p of pages) {
          if (!p) continue;
          push(p.canvas);
          if (p.el && typeof p.el.querySelector === 'function') push(p.el.querySelector('canvas'));
          if (p.div && typeof p.div.querySelector === 'function') push(p.div.querySelector('canvas'));
        }
      }
      push(app.canvas);
      if (app.canvases) for (const c of app.canvases) push(c);
    }
    if (!out.length) {
      const sels = ['[data-page-number] canvas', '.page canvas', '.pdf-page canvas',
        '#viewer canvas', '#pages canvas', '.pages canvas', '.pdf-viewer canvas'];
      for (const s of sels) {
        const arr = [...document.querySelectorAll(s)].filter(visible);
        if (arr.length) { out.push(...arr); break; }
      }
    }
    if (!out.length) out.push(...[...document.querySelectorAll('canvas')].filter(visible));
    return [...new Set(out)];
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
        const step = Math.max(1, Math.floor(Math.sqrt((w * h) / 30000)));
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
    const list = pageCanvases();
    return { count: list.length, canvases: list.map(statsFor) };
  }

  function indicator() {
    const els = [...document.querySelectorAll('body *')].filter((el) => {
      if (el.children.length > 0) return false;
      const t = (el.textContent || '').trim();
      return t.length > 0 && t.length <= 40 && /\d+\s*\/\s*\d+/.test(t);
    });
    for (const el of els) {
      const t = (el.textContent || '').trim();
      const m = /(?:第\s*)?(\d+)\s*\/\s*(\d+)(?:\s*页)?/.exec(t);
      if (m) {
        return {
          text: t,
          current: Number(m[1]),
          total: Number(m[2]),
          tag: el.tagName,
          id: el.id || null,
          cls: typeof el.className === 'string' ? el.className : null,
        };
      }
    }
    const body = (document.body && document.body.innerText) || '';
    const m = /(?:第\s*)?(\d+)\s*\/\s*(\d+)(?:\s*页)?/.exec(body);
    return m
      ? { text: m[0], current: Number(m[1]), total: Number(m[2]), tag: null, id: null, cls: null }
      : null;
  }

  function scrollParent(el) {
    let n = el && el.parentElement;
    while (n && n !== document.body) {
      const s = getComputedStyle(n);
      if (/(auto|scroll)/.test(s.overflowY) && n.scrollHeight > n.clientHeight + 4) return n;
      n = n.parentElement;
    }
    return null;
  }

  function nextPage() {
    const app = findApp();
    if (app) {
      for (const f of ['nextPage', 'goNextPage', 'next', 'goToNextPage']) {
        if (typeof app[f] === 'function') {
          try { app[f](); return 'api:' + f; } catch { /* next */ }
        }
      }
    }
    const els = [...document.querySelectorAll('button,a,[role="button"]')];
    const el = els.find((e) => {
      if (!visible(e)) return false;
      const t = ((e.textContent || '') + ' ' + (e.getAttribute('aria-label') || '') + ' ' + (e.title || '')).trim();
      return /下一页|下页|next/i.test(t);
    });
    if (el) { el.click(); return 'dom:button'; }
    const list = pageCanvases();
    const sc = scrollParent(list[0] || document.body);
    if (sc) { sc.scrollTop = sc.scrollHeight; return 'dom:scroll'; }
    window.scrollTo(0, document.body.scrollHeight);
    return 'window:scroll';
  }

  function zoom120() {
    const app = findApp();
    if (app) {
      for (const f of ['setZoom', 'zoomTo', 'setScale', 'applyZoom']) {
        if (typeof app[f] === 'function') {
          try { app[f](1.2); return 'api:' + f + '(1.2)'; } catch { /* percent */ }
          try { app[f](120); return 'api:' + f + '(120)'; } catch { /* next */ }
        }
      }
    }
    const els = [...document.querySelectorAll('button,a,[role="button"],[data-zoom],[data-scale]')];
    const el = els.find((e) => {
      if (!visible(e)) return false;
      const t = ((e.textContent || '') + ' ' + (e.getAttribute('data-zoom') || '') + ' '
        + (e.getAttribute('data-scale') || '') + ' ' + (e.getAttribute('aria-label') || '')
        + ' ' + (e.getAttribute('title') || '')).trim();
      return /(^|\D)1\.2(\D|$)|120\s*%/.test(t);
    });
    if (el) { el.click(); return 'dom:button'; }
    for (const s of document.querySelectorAll('select')) {
      const opt = [...s.options].find((o) => /120/.test(o.textContent || '')
        || o.value === '1.2' || o.value === '120');
      if (opt) {
        s.value = opt.value;
        s.dispatchEvent(new Event('change', { bubbles: true }));
        return 'dom:select';
      }
    }
    return null;
  }

  function diag() {
    const body = (document.body && document.body.innerText) || '';
    const app = findApp();
    return {
      url: location.href,
      title: document.title,
      bodySnippet: body.replace(/\s+/g, ' ').slice(0, 260),
      canvasCount: pageCanvases().length,
      htmlCanvasCount: document.querySelectorAll('canvas').length,
      globals: GLOBALS.filter((k) => { try { return window[k] != null; } catch { return false; } }),
      appKeys: app ? Object.keys(app).slice(0, 30) : [],
      indicator: indicator(),
    };
  }

  window.__e2eP = { stats, indicator, nextPage, zoom120, diag, pageCanvases };
}

function maxWidth(stats) {
  if (!stats || !stats.canvases || !stats.canvases.length) return 0;
  return Math.max(...stats.canvases.map((s) => s.width || 0));
}
function maxCssWidth(stats) {
  if (!stats || !stats.canvases || !stats.canvases.length) return 0;
  return Math.max(...stats.canvases.map((s) => s.cssWidth || 0));
}

async function waitIndicator(page, current, total, timeout) {
  try {
    await page.waitForFunction(({ c, t }) => {
      const ind = window.__e2eP && window.__e2eP.indicator();
      return !!ind && ind.current === c && ind.total === t;
    }, { c: current, t: total }, { timeout });
    return true;
  } catch {
    return false;
  }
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

  console.log('=== docx-ai PDF E2E ===');
  console.log(`目标 ${TARGET}`);

  let status = 0;
  let navErr = null;
  try {
    const resp = await page.goto(TARGET, { waitUntil: 'domcontentloaded', timeout: 15000 });
    status = resp ? resp.status() : 0;
  } catch (e) {
    navErr = e;
  }
  ok(status === 200, '1 路由 /pdf 可访问（HTTP 200）',
    navErr ? String(navErr.message || navErr) : `HTTP ${status}`);

  let ready = false;
  try {
    await page.waitForFunction(() => {
      const cs = [...document.querySelectorAll('canvas')].filter((c) => {
        const r = c.getBoundingClientRect();
        return r.width > 0 && r.height > 0;
      });
      return cs.length >= 2;
    }, null, { timeout: T });
    ready = true;
  } catch { /* 下面统一报 */ }

  let diag = null;
  try {
    await page.evaluate(installHelpers);
    diag = await page.evaluate(() => window.__e2eP.diag());
  } catch (e) {
    diag = { error: String((e && e.message) || e) };
  }

  // 宽高 > 0 只能证明 canvas 挂上了，白板也一样。这里等真正画出非白像素。
  let inked = false;
  if (ready) {
    try {
      await page.waitForFunction(() => {
        const s = window.__e2eP && window.__e2eP.stats();
        return !!s && s.count > 0 && s.canvases.every((c) => c.nonWhite > 0);
      }, null, { timeout: T });
      inked = true;
    } catch { /* 下面统一报 */ }
  }

  if (!ready) {
    const why = status !== 200
      ? `HTTP ${status}（${TARGET} 未实现或未路由）`
      : `等不到 2 个可见 canvas；body=${JSON.stringify((diag && diag.bodySnippet) || '')}`;
    ok(false, '1 渲染出 2 个 page canvas', why);
    ok(false, '1 每个 page canvas 宽高 > 0', why);
    ok(false, '2 页码显示 1 / 2', why);
    ok(false, '3 点下一页后页码变 2 / 2', why);
    ok(false, '4 120% 缩放后 canvas 宽度变大', why);
    ok(false, '5 每页 canvas 画出非白像素（不是白板）', why);
  } else {
    const st0 = await page.evaluate(() => window.__e2eP.stats());
    const count = st0 ? st0.count : 0;
    ok(count === 2, '1 渲染出 2 个 page canvas', `实际 ${count} 个：${JSON.stringify(st0 && st0.canvases)}`);

    const bad = (st0 && st0.canvases || []).filter((s) => !(s.width > 0 && s.height > 0));
    ok(count > 0 && bad.length === 0, '1 每个 page canvas 宽高 > 0',
      bad.length ? `异常 canvas：${JSON.stringify(bad)}` : JSON.stringify(st0 && st0.canvases));

    // 5. 非白像素：canvas 宽高正常但整片白的“假渲染”会被这一项抓住。
    const blank = (st0 && st0.canvases || []).filter((s) => !(s.nonWhite > 0));
    ok(count > 0 && blank.length === 0, '5 每页 canvas 画出非白像素（不是白板）',
      inked
        ? JSON.stringify((st0 && st0.canvases || []).map((s) => ({
          nonWhite: s.nonWhite, sampled: s.sampled,
        })))
        : `等不到非白像素；canvas=${JSON.stringify(st0 && st0.canvases || [])}`);

    // 2. 页码 1 / 2
    const ind0 = await page.evaluate(() => window.__e2eP.indicator());
    ok(!!ind0 && ind0.current === 1 && ind0.total === 2, '2 页码显示 1 / 2',
      ind0 ? `实际 ${JSON.stringify(ind0)}` : `页面未找到页码；body=${JSON.stringify(diag && diag.bodySnippet)}`);

    // 3. 下一页
    const action = await page.evaluate(() => window.__e2eP.nextPage());
    ok(!!action, '3 找到下一页入口', `nextPage -> ${JSON.stringify(action)}`);
    const bumped = await waitIndicator(page, 2, 2, 5000);
    const ind1 = await page.evaluate(() => window.__e2eP.indicator());
    ok(bumped, '3 点下一页后页码变 2 / 2',
      `action=${JSON.stringify(action)} indicator=${JSON.stringify(ind1)}`);

    // 4. 120% 缩放
    const before = await page.evaluate(() => window.__e2eP.stats());
    const w0 = maxWidth(before);
    const cw0 = maxCssWidth(before);
    const zoomAction = await page.evaluate(() => window.__e2eP.zoom120());
    ok(!!zoomAction, '4 找到 120% 缩放入口', `zoom120 -> ${JSON.stringify(zoomAction)}`);
    let after = before;
    let grew = false;
    if (zoomAction) {
      for (let i = 0; i < 40; i += 1) {
        await page.waitForTimeout(100);
        after = await page.evaluate(() => window.__e2eP.stats());
        const w1 = maxWidth(after);
        const cw1 = maxCssWidth(after);
        if ((w0 > 0 && w1 > w0 * 1.05) || (cw0 > 0 && cw1 > cw0 * 1.05)) {
          grew = true;
          break;
        }
      }
    }
    ok(grew, '4 120% 缩放后 canvas 宽度变大',
      `action=${JSON.stringify(zoomAction)} backing ${w0} -> ${maxWidth(after)}，css ${cw0} -> ${maxCssWidth(after)}`);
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
