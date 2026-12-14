#!/usr/bin/env node
// docx-ai/test/e2e-input.mjs — 输入/光标/选区 端到端回归
// 运行：cd /d/claude && node docx-ai/test/e2e-input.mjs
// 依赖：上层目录的 node_modules/playwright；服务需在 127.0.0.1:7788 运行

import { pathToFileURL } from 'node:url';
import { resetBaseline } from './_baseline.mjs';

const URL = process.env.DOCXAI_URL || 'http://127.0.0.1:7788/docx';
const VIEWPORT = { width: 1400, height: 1000 };
const IME_TEXT = '中文';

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
function eq(a, b, name) { return ok(a === b, name, `期望 ${JSON.stringify(b)}，实际 ${JSON.stringify(a)}`); }
function posEq(a, b) {
  return !!a && !!b && a.blockId === b.blockId && a.runIndex === b.runIndex && a.charIndex === b.charIndex;
}
const posText = (p) => (p ? `{${p.blockId},run:${p.runIndex},char:${p.charIndex}}` : 'null');

// 页面内探针（会被序列化，不能引用外部变量）
function installHelpers() {
  const IME_T = '中文';
  const E = () => window.__docxai.editor;
  const D = () => window.__docxai.doc;

  const findBlock = (id) => {
    const walk = (blocks) => {
      for (const b of blocks || []) {
        if (!b) continue;
        if (b.id === id) return b;
        if (b.type === 'table') {
          for (const row of b.rows || []) for (const cell of row || []) {
            const hit = walk(cell && cell.blocks); if (hit) return hit;
          }
        }
      }
      return null;
    };
    for (const s of (D().sections || [])) { const hit = walk(s.blocks); if (hit) return hit; }
    return null;
  };
  const textItems = (pg) => ((pg && pg.items) || []).filter((it) => it && it.kind === 'text' && it.text);
  const canvasRect = () => E().canvas.getBoundingClientRect();
  const toClient = (x, y) => {
    const r = canvasRect(); const z = E().zoom || 1;
    return { x: r.left + x * z, y: r.top + y * z };
  };
  const lineBands = () => {
    const out = [];
    E().layout.pages.forEach((pg, pi) => {
      const byY = new Map();
      for (const it of textItems(pg)) {
        const key = Math.round(it.y * 10);
        let ln = byY.get(key);
        if (!ln) { ln = { page: pi, y: it.y, h: it.h, items: [], pageW: pg.w }; byY.set(key, ln); }
        ln.items.push(it);
      }
      out.push(...byY.values());
    });
    return out.sort((a, b) => a.page - b.page || a.y - b.y);
  };
  const state = () => {
    const ed = E();
    return {
      sel: ed.sel ? { anchor: { ...ed.sel.anchor }, focus: { ...ed.sel.focus } } : null,
      focused: !!ed.focused,
      activeIsTextarea: document.activeElement === ed._textarea,
      activeTag: document.activeElement ? document.activeElement.tagName : null,
      zoom: ed.zoom, preedit: ed.preedit, composing: !!ed.composing,
    };
  };
  const blockText = (id) => {
    const b = findBlock(id);
    return b && b.type === 'para' ? (b.runs || []).map((r) => String((r && r.text) || '')).join('') : '';
  };
  const setEnd = () => {
    const ed = E();
    const bs = ((D().sections[0] && D().sections[0].blocks) || [])
      .filter((b) => b && b.type === 'para' && b.runs && b.runs.length);
    if (!bs.length) return null;
    const b = bs[bs.length - 1]; const ri = b.runs.length - 1;
    ed.setCaret(b.id, ri, String(b.runs[ri].text || '').length);
    return ed.sel ? { ...ed.sel.focus } : null;
  };
  const sliceRange = (a, b) => {
    const block = findBlock(a.blockId);
    if (!block || a.blockId !== b.blockId) return null;
    const runs = block.runs || [];
    let out = '';
    for (let i = a.runIndex; i <= b.runIndex; i += 1) {
      const t = String((runs[i] && runs[i].text) || '');
      const from = i === a.runIndex ? a.charIndex : 0;
      const to = i === b.runIndex ? b.charIndex : t.length;
      out += t.slice(from, to);
    }
    return out;
  };
  const measure = (text, spec) => E()._measure(text, spec);

  const fixtures = {
    lineEnd() {
      const bands = lineBands();
      let best = null;
      for (const ln of bands) {
        const items = ln.items.slice().sort((a, b) => a.x - b.x);
        const last = items[items.length - 1];
        if (!last) continue;
        const free = ln.pageW - (last.x + last.w);
        if (free < 2) continue;
        const wrapped = bands.some((o) => o.page === ln.page && o.y > ln.y + 2
          && o.items.some((it) => it.blockId === last.blockId));
        const score = (wrapped ? 10 : 0) + Math.min(free, 100) / 100;
        if (!best || score > best.score) best = { ln, last, free, wrapped, score };
      }
      if (!best) return null;
      const clickX = best.last.x + best.last.w + Math.min(2, best.free / 2);
      const pt = toClient(clickX, best.ln.y + best.ln.h / 2);
      return { x: pt.x, y: pt.y, free: best.free, hasNextLineInBlock: best.wrapped,
        itemText: best.last.text,
        expected: { blockId: best.last.blockId, runIndex: best.last.runIndex, charIndex: best.last.charEnd } };
    },
    betweenLines() {
      const bands = lineBands();
      for (let i = 0; i + 1 < bands.length; i += 1) {
        const a = bands[i]; const b = bands[i + 1];
        if (a.page !== b.page) continue;
        const gap = b.y - (a.y + a.h);
        if (gap < 6) continue;
        const aItems = a.items.slice().sort((x, y) => x.x - y.x);
        const bItems = b.items.slice().sort((x, y) => x.x - y.x);
        const first = aItems[0];
        const lowerFirst = bItems[0];
        if (!first || !lowerFirst || first.w < 4) continue;
        const x = first.x + 1;
        return {
          x,
          yUpper: a.y + a.h + gap * 0.25,
          yLower: b.y - gap * 0.25,
          gap,
          // 靠上：落到上一段最后一行末尾（Word 语义）
          upperExpected: { blockId: aItems[aItems.length - 1].blockId,
            runIndex: aItems[aItems.length - 1].runIndex,
            charIndex: aItems[aItems.length - 1].charEnd },
          // 靠下：落到下一段首行行首
          lowerExpected: { blockId: lowerFirst.blockId, runIndex: lowerFirst.runIndex,
            charIndex: lowerFirst.charStart },
        };
      }
      return null;
    },
    dragRange() {
      for (const pg of E().layout.pages) {
        for (const it of textItems(pg)) {
          if (it.text.length < 8) continue;
          const x1 = it.x + measure(it.text.slice(0, 2), it.fontSpec) + 1;
          const x2 = it.x + measure(it.text.slice(0, 8), it.fontSpec) + 1;
          const y = it.y + it.h / 2;
          const p1 = toClient(x1, y); const p2 = toClient(x2, y);
          return { x1: p1.x, y1: p1.y, x2: p2.x, y2: p2.y,
            start: { blockId: it.blockId, runIndex: it.runIndex, charIndex: it.charStart + 2 },
            end: { blockId: it.blockId, runIndex: it.runIndex, charIndex: it.charStart + 8 },
            expectText: it.text.slice(2, 8), itemText: it.text };
        }
      }
      return null;
    },
    blankPoint() {
      const ed = E(); const pg = ed.layout.pages[0]; const r = canvasRect();
      const items = textItems(pg);
      const maxBottom = items.reduce((m, it) => Math.max(m, it.y + it.h), 0);
      const maxViewY = (window.innerHeight - r.top) / (ed.zoom || 1) - 24;
      const y = Math.min(pg.h - 20, maxBottom + 60, maxViewY);
      if (y <= maxBottom + 8) return null;
      const pt = toClient(pg.w * 0.72, y);
      return { x: pt.x, y: pt.y, layoutY: y, maxBottom };
    },
    word() {
      for (const pg of E().layout.pages) {
        for (const it of textItems(pg)) {
          const m = /(?<![A-Za-z0-9_])[A-Za-z]{3,}(?![A-Za-z0-9_])/.exec(it.text);
          if (!m) continue;
          const idx = m.index;
          const cx = it.x + measure(it.text.slice(0, idx + m[0].length / 2), it.fontSpec);
          const pt = toClient(cx, it.y + it.h / 2);
          return { x: pt.x, y: pt.y, word: m[0], itemText: it.text,
            start: { blockId: it.blockId, runIndex: it.runIndex, charIndex: it.charStart + idx },
            end: { blockId: it.blockId, runIndex: it.runIndex, charIndex: it.charStart + idx + m[0].length } };
        }
      }
      return null;
    },
    paragraph() {
      const bs = ((D().sections[0] && D().sections[0].blocks) || [])
        .filter((b) => b && b.type === 'para' && b.runs && b.runs.length);
      const b = bs.find((x) => x.runs.length > 1) || bs[0];
      if (!b) return null;
      let item = null;
      for (const pg of E().layout.pages) { item = textItems(pg).find((it) => it.blockId === b.id); if (item) break; }
      if (!item) return null;
      const pt = toClient(item.x + 2, item.y + item.h / 2);
      const last = b.runs.length - 1;
      return { x: pt.x, y: pt.y, blockId: b.id,
        text: (b.runs || []).map((r) => String((r && r.text) || '')).join(''),
        expectedAnchor: { blockId: b.id, runIndex: 0, charIndex: 0 },
        expectedFocus: { blockId: b.id, runIndex: last, charIndex: String(b.runs[last].text || '').length } };
    },
    firstChar() {
      const pg = E().layout.pages[0]; const it = textItems(pg)[0];
      if (!it) return null;
      const pt = toClient(it.x + 1, it.y + it.h / 2);
      return { x: pt.x, y: pt.y, itemText: it.text,
        expected: { blockId: it.blockId, runIndex: it.runIndex, charIndex: it.charStart } };
    },
    imeSequence() {
      const ed = E();
      const bs = ((D().sections[0] && D().sections[0].blocks) || [])
        .filter((b) => b && b.type === 'para' && b.runs && b.runs.length);
      if (!bs.length) return null;
      const target = bs[bs.length - 1]; const id = target.id;
      const ri = target.runs.length - 1;
      const beforeLastLen = String(target.runs[ri].text || '').length;
      const cur = () => findBlock(id) || target;
      const textOf = (b) => (b.runs || []).map((r) => String((r && r.text) || '')).join('');
      ed.setCaret(id, ri, beforeLastLen);
      const before = textOf(cur());
      const ta = ed._textarea;
      if (!ta) return null;
      const comp = (type, data) => ta.dispatchEvent(new CompositionEvent(type, { bubbles: true, data }));
      const input = (data, isComposing) => ta.dispatchEvent(
        new InputEvent('input', { bubbles: true, data, inputType: 'insertCompositionText', isComposing }));
      comp('compositionstart', '');
      comp('compositionupdate', IME_T);
      const mid = { text: textOf(cur()), preedit: ed.preedit, composing: !!ed.composing };
      ta.value = IME_T;
      input(IME_T, true);
      const mid2 = { text: textOf(cur()), preedit: ed.preedit, composing: !!ed.composing };
      comp('compositionend', IME_T);
      const after = { text: textOf(cur()), preedit: ed.preedit, composing: !!ed.composing,
        focus: ed.sel ? { ...ed.sel.focus } : null, active: document.activeElement === ta };
      ta.value = IME_T;
      input(IME_T, false);
      const late = { text: textOf(cur()) };
      return { blockId: id, before, mid, mid2, after, late,
        expectedFocus: { blockId: id, runIndex: ri, charIndex: beforeLastLen + IME_T.length } };
    },
  };

  window.__e2e = { state, actions: { setEnd, blockText, sliceRange, measure }, fixtures };
}

async function caseLineEnd(page) {
  const fx = await page.evaluate(() => window.__e2e.fixtures.lineEnd());
  if (!fx) return ok(false, '1 行末空白：fixture 可用', '所有行右侧都没有 >=2px 空白');
  const sentinel = await page.evaluate(() => window.__e2e.actions.setEnd());
  await page.mouse.click(fx.x, fx.y);
  const st = await page.evaluate(() => window.__e2e.state());
  const focus = st.sel && st.sel.focus;
  ok(posEq(focus, fx.expected), '1 行末空白：光标落到该行末尾',
    `期望 ${posText(fx.expected)}，实际 ${posText(focus)}，点击前 ${posText(sentinel)}`);
}

async function caseBetweenLines(page) {
  const fx = await page.evaluate(() => window.__e2e.fixtures.betweenLines());
  if (!fx) return ok(false, '2 两行之间：fixture 可用', '找不到 >=6px 的行间空隙');
  const geo = await page.evaluate(() => {
    const ed = window.__docxai.editor;
    const r = ed.canvas.getBoundingClientRect();
    const z = ed.zoom || 1;
    return { left: r.left, top: r.top, z };
  });

  // 靠上 → 上一段末尾
  await page.evaluate(() => window.__e2e.actions.setEnd());
  await page.mouse.click(geo.left + fx.x * geo.z, geo.top + fx.yUpper * geo.z);
  let st = await page.evaluate(() => window.__e2e.state());
  let focus = st.sel && st.sel.focus;
  ok(posEq(focus, fx.upperExpected), '2 两行之间（靠上）：落到上一行末尾',
    `期望 ${posText(fx.upperExpected)}，实际 ${posText(focus)}，gap=${fx.gap.toFixed(1)}`);

  // 靠下 → 下一段首行行首
  await page.evaluate(() => window.__e2e.actions.setEnd());
  await page.mouse.click(geo.left + fx.x * geo.z, geo.top + fx.yLower * geo.z);
  st = await page.evaluate(() => window.__e2e.state());
  focus = st.sel && st.sel.focus;
  ok(posEq(focus, fx.lowerExpected), '2 两行之间（靠下）：吸附到下一行行首',
    `期望 ${posText(fx.lowerExpected)}，实际 ${posText(focus)}，gap=${fx.gap.toFixed(1)}`);
}

async function caseDrag(page) {
  const fx = await page.evaluate(() => window.__e2e.fixtures.dragRange());
  if (!fx) return ok(false, '3 拖拽选择：fixture 可用', '找不到 >=8 字符的 text item');
  await page.evaluate(() => window.__e2e.actions.setEnd());
  await page.mouse.move(fx.x1, fx.y1);
  await page.mouse.down();
  await page.mouse.move(fx.x2, fx.y2, { steps: 8 });
  await page.mouse.up();
  const st = await page.evaluate(() => window.__e2e.state());
  const anchor = st.sel && st.sel.anchor;
  const focus = st.sel && st.sel.focus;
  const selected = await page.evaluate(
    ({ start, end }) => window.__e2e.actions.sliceRange(start, end), fx);
  ok(posEq(anchor, fx.start), '3 拖拽选择：anchor 是按下点',
    `期望 ${posText(fx.start)}，实际 ${posText(anchor)}`);
  ok(posEq(focus, fx.end), '3 拖拽选择：focus 是松开点',
    `期望 ${posText(fx.end)}，实际 ${posText(focus)}`);
  eq(selected, fx.expectText, '3 拖拽选择：选区文本覆盖拖拽区间');
}

async function caseBlankFocus(page) {
  const fx = await page.evaluate(() => window.__e2e.fixtures.blankPoint());
  if (!fx) return ok(false, '4 点空白后焦点：fixture 可用', '找不到视口内正文下方空白');
  await page.evaluate(() => window.__e2e.actions.setEnd());
  await page.mouse.click(fx.x, fx.y);
  const st = await page.evaluate(() => window.__e2e.state());
  ok(st.activeIsTextarea && st.focused, '4 点空白后 textarea 仍有焦点',
    `activeElement=${st.activeTag}，editor.focused=${st.focused}`);
  if (!st.sel || !st.sel.focus) return ok(false, '4 点空白后键盘输入可用', 'sel 为空');
  const blockId = st.sel.focus.blockId;
  const before = await page.evaluate((id) => window.__e2e.actions.blockText(id), blockId);
  await page.keyboard.type('Z');
  const after = await page.evaluate((id) => window.__e2e.actions.blockText(id), blockId);
  ok(after.length === before.length + 1 && after.includes('Z'), '4 点空白后键盘输入可用',
    `before=${JSON.stringify(before)}，after=${JSON.stringify(after)}`);
}

async function caseDoubleClick(page) {
  const fx = await page.evaluate(() => window.__e2e.fixtures.word());
  if (!fx) return ok(false, '5a 双击选词：fixture 可用', '文中找不到独立英文单词');
  await page.evaluate(() => window.__e2e.actions.setEnd());
  await page.mouse.dblclick(fx.x, fx.y);
  const st = await page.evaluate(() => window.__e2e.state());
  const anchor = st.sel && st.sel.anchor;
  const focus = st.sel && st.sel.focus;
  const selected = await page.evaluate(
    ({ start, end }) => window.__e2e.actions.sliceRange(start, end), fx);
  ok(posEq(anchor, fx.start) && posEq(focus, fx.end), '5a 双击选词：选中整个单词',
    `期望 ${posText(fx.start)}..${posText(fx.end)}，实际 ${posText(anchor)}..${posText(focus)}，word=${fx.word}`);
  eq(selected, fx.word, '5a 双击选词：选区文本等于单词');
}

async function caseTripleClick(page) {
  const fx = await page.evaluate(() => window.__e2e.fixtures.paragraph());
  if (!fx) return ok(false, '5b 三击选段：fixture 可用', '找不到可用段落');
  await page.evaluate(() => window.__e2e.actions.setEnd());
  await page.mouse.click(fx.x, fx.y, { clickCount: 1 });
  await page.mouse.click(fx.x, fx.y, { clickCount: 2 });
  await page.mouse.click(fx.x, fx.y, { clickCount: 3 });
  const st = await page.evaluate(() => window.__e2e.state());
  const anchor = st.sel && st.sel.anchor;
  const focus = st.sel && st.sel.focus;
  const selected = await page.evaluate(
    ({ start, end }) => window.__e2e.actions.sliceRange(start, end),
    { start: fx.expectedAnchor, end: fx.expectedFocus });
  ok(posEq(anchor, fx.expectedAnchor), '5b 三击选段：anchor 在段首', posText(anchor));
  ok(posEq(focus, fx.expectedFocus), '5b 三击选段：focus 在段尾', posText(focus));
  eq(selected, fx.text, '5b 三击选段：选区覆盖整段（跨 run）');
}

async function clickZoomAndWait(page, z) {
  // 慢机重试：点一次不够就再点，最多 3 轮；每轮等 zoom 与画布 CSS 宽度同步。
  let lastErr = null;
  for (let attempt = 1; attempt <= 3; attempt += 1) {
    await page.click(`button[data-zoom="${z}"]`).catch((e) => { lastErr = e; });
    try {
      await page.waitForFunction((zz) => {
        const ed = window.__docxai && window.__docxai.editor;
        if (!ed || Math.abs(ed.zoom - zz) > 1e-6) return false;
        const r = ed.canvas.getBoundingClientRect();
        return Math.abs(r.width - ed._layoutWidth() * zz) <= 1.5;
      }, z, { timeout: 5000 });
      return true;
    } catch (e) {
      lastErr = e;
      await page.waitForTimeout(150);
    }
  }
  throw lastErr || new Error('zoom 未同步');
}

async function caseZoom(page) {
  for (const z of [0.8, 1.2]) {
    const label = `${Math.round(z * 100)}%`;
    try {
      await clickZoomAndWait(page, z);
      ok(true, `6 缩放 ${label}：画布尺寸随 zoom 同步`);
    } catch (e) {
      ok(false, `6 缩放 ${label}：画布尺寸随 zoom 同步`,
        `重试 3 次仍超时：${e && e.message ? e.message : e}`);
      continue;
    }
    const fx = await page.evaluate(() => window.__e2e.fixtures.firstChar());
    if (!fx) { ok(false, `6 缩放 ${label}：fixture 可用`, '没有 text item'); continue; }
    await page.evaluate(() => window.__e2e.actions.setEnd());
    await page.mouse.click(fx.x, fx.y);
    const st = await page.evaluate(() => window.__e2e.state());
    const focus = st.sel && st.sel.focus;
    ok(posEq(focus, fx.expected), `6 缩放 ${label}：点击坐标映射正确`,
      `期望 ${posText(fx.expected)}，实际 ${posText(focus)}`);
  }
}

async function caseIME(page) {
  const fx = await page.evaluate(() => window.__e2e.fixtures.imeSequence());
  if (!fx) return ok(false, '7 中文 IME：fixture 可用', '找不到段落或隐藏 textarea');
  ok(fx.mid.text === fx.before && fx.mid.preedit === IME_TEXT && fx.mid.composing,
    '7 组字中：预编辑不写入模型', `mid.text=${JSON.stringify(fx.mid.text)}`);
  ok(fx.mid2.text === fx.before, '7 组字中：input 事件被忽略，不重复写');
  eq(fx.after.text, fx.before + IME_TEXT, '7 compositionend：一次性提交且只提交一次');
  ok(posEq(fx.after.focus, fx.expectedFocus), '7 compositionend：光标推进到提交文本之后',
    `期望 ${posText(fx.expectedFocus)}，实际 ${posText(fx.after.focus)}`);
  ok(!fx.after.composing && fx.after.preedit === '', '7 compositionend：组字状态清理干净');
  eq(fx.late.text, fx.before + IME_TEXT, '7 compositionend 后补发的 input：不重复字符');
  const st = await page.evaluate(() => window.__e2e.state());
  ok(st.activeIsTextarea && st.focused, '7 组字后 textarea 仍有焦点');
  await page.keyboard.type('X');
  const afterKey = await page.evaluate((id) => window.__e2e.actions.blockText(id), fx.blockId);
  eq(afterKey, fx.before + IME_TEXT + 'X', '7 组字后继续键盘输入正常');
}

async function withPage(browser, name, fn) {
  const page = await browser.newPage({ viewport: VIEWPORT });
  try {
    await page.goto(URL, { waitUntil: 'domcontentloaded', timeout: 15000 });
    await page.waitForFunction(() => {
      const x = window.__docxai;
      return !!(x && x.editor && x.editor.layout && Array.isArray(x.editor.layout.pages)
        && x.editor.layout.pages.length > 0);
    }, null, { timeout: 15000 });
    await page.evaluate(installHelpers);
    await fn(page);
  } catch (err) {
    ok(false, `${name}：执行异常`, err && err.message ? err.message : String(err));
  } finally {
    await page.close();
  }
}

async function caseFirstTyping(page) {
  // 首屏不点任何地方，直接打字
  const before = await page.evaluate(() => window.__docxai.editor._blockList()
    .map((b) => (b.runs || []).map((r) => r.text || '').join('')).join('\n'));
  await page.keyboard.type('ZQ');
  const after = await page.evaluate(() => window.__docxai.editor._blockList()
    .map((b) => (b.runs || []).map((r) => r.text || '').join('')).join('\n'));
  ok(after.length === before.length + 2 && after.includes('ZQ'),
    '8 首屏不点击直接打字', `before=${before.length}，after=${after.length}`);
}

async function caseOutsideFocus(page) {
  const geo = await page.evaluate(() => {
    const wrap = document.querySelector('.canvas-wrap');
    const r = wrap.getBoundingClientRect();
    return { x: r.left + 4, y: r.top + 4 };
  });
  await page.mouse.click(geo.x, geo.y);
  const st = await page.evaluate(() => window.__e2e.state());
  ok(st.activeIsTextarea && st.focused, '9 点画布外 padding：焦点回到 textarea',
    `activeElement=${st.activeTag}`);
  const before = await page.evaluate(() => window.__docxai.editor._blockList()
    .map((b) => (b.runs || []).map((r) => r.text || '').join('')).join('\n'));
  await page.keyboard.type('ZQ9');
  const after = await page.evaluate(() => window.__docxai.editor._blockList()
    .map((b) => (b.runs || []).map((r) => r.text || '').join('')).join('\n'));
  ok(after.includes('ZQ9'), '9 点画布外之后仍能打字');
}

async function caseButtonFocus(page) {
  await page.click('button[data-zoom="1.2"]');
  await page.waitForTimeout(120);
  const st = await page.evaluate(() => window.__e2e.state());
  ok(st.activeIsTextarea && st.focused, '10 点缩放按钮后焦点回到 textarea',
    `activeElement=${st.activeTag}`);
  const before = await page.evaluate(() => window.__docxai.editor._blockList()
    .map((b) => (b.runs || []).map((r) => r.text || '').join('')).join('\n'));
  await page.keyboard.type('ZQ10');
  const after = await page.evaluate(() => window.__docxai.editor._blockList()
    .map((b) => (b.runs || []).map((r) => r.text || '').join('')).join('\n'));
  ok(after.includes('ZQ10'), '10 点缩放按钮之后仍能打字');
}

async function caseCancelComposition(page) {
  const r = await page.evaluate(() => {
    const ed = window.__docxai.editor;
    const ta = ed._textarea;
    const bs = ed._blockList();
    const b = bs[bs.length - 1];
    const ri = Math.max(0, (b.runs || []).length - 1);
    const before = (b.runs || []).map((x) => x.text || '').join('');
    ed.setCaret(b.id, ri, String((b.runs[ri] && b.runs[ri].text) || '').length);
    ta.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '' }));
    ta.dispatchEvent(new CompositionEvent('compositionupdate', { bubbles: true, data: 'CANCELX' }));
    ta.value = 'CANCELX';
    ta.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '' }));
    const nb = ed._blockList().find((x) => x.id === b.id);
    const after = (nb.runs || []).map((x) => x.text || '').join('');
    return { before, after, composing: !!ed.composing, preedit: ed.preedit };
  });
  eq(r.after, r.before, '11 输入法取消组字：不把残留 value 提交');
  ok(!r.composing && r.preedit === '', '11 取消后组字状态清空');
}

async function caseLateInput(page) {
  const r = await page.evaluate(async () => {
    const ed = window.__docxai.editor;
    const ta = ed._textarea;
    const bs = ed._blockList();
    const b = bs[bs.length - 1];
    const ri = Math.max(0, (b.runs || []).length - 1);
    const before = (b.runs || []).map((x) => x.text || '').join('');
    ed.setCaret(b.id, ri, String((b.runs[ri] && b.runs[ri].text) || '').length);
    ta.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '' }));
    ta.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: 'DUPX' }));
    await new Promise((res) => setTimeout(res, 25));
    ta.value = 'DUPX';
    ta.dispatchEvent(new InputEvent('input', { bubbles: true, data: 'DUPX', inputType: 'insertText', isComposing: false }));
    const nb = ed._blockList().find((x) => x.id === b.id);
    const after = (nb.runs || []).map((x) => x.text || '').join('');
    return { before, after, count: (after.split('DUPX').length - 1) };
  });
  eq(r.count, 1, '12 compositionend 后 20ms 补发 input：只插入一次');
}

async function main() {
  try {
    const res = await fetch(URL);
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
  } catch (err) {
    console.error(`服务不可用：${URL}（${err && err.message}）`);
    console.error('先启动：cd /d/claude/docx-ai && node server/index.mjs');
    process.exit(2);
  }
  // 每个套件开头把服务端重置到基线，别吃前面套件留下的脏状态。
  await resetBaseline(URL);
  const chromium = await loadChromium();
  const browser = await chromium.launch({ headless: process.env.HEADED !== '1' });
  console.log('=== docx-ai 输入/光标/选区 E2E ===');
  const cases = [
    ['1 行末空白', caseLineEnd],
    ['2 两行之间', caseBetweenLines],
    ['3 拖拽选择', caseDrag],
    ['4 点击空白后的焦点与输入', caseBlankFocus],
    ['5a 双击选词', caseDoubleClick],
    ['5b 三击选段', caseTripleClick],
    ['6 缩放下的点击', caseZoom],
    ['7 中文输入法（事件模拟）', caseIME],
    ['8 首屏直接打字', caseFirstTyping],
    ['9 点画布外之后打字', caseOutsideFocus],
    ['10 点缩放按钮之后打字', caseButtonFocus],
    ['11 输入法取消组字', caseCancelComposition],
    ['12 晚到的补发 input', caseLateInput],
  ];
  try {
    for (const [name, fn] of cases) await withPage(browser, name, fn);
  } finally {
    await browser.close();
  }
  console.log('\n========================================');
  console.log(`PASS ${pass}   FAIL ${fail}`);
  if (fail) { console.log('失败项：'); for (const f of failures) console.log(`  - ${f}`); process.exitCode = 1; }
  else console.log('全部通过');
  console.log('========================================');
}

main().catch((err) => { console.error('测试入口异常：', err && err.stack ? err.stack : err); process.exit(1); });
