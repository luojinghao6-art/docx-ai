// web/editor.mjs — 编辑内核（模块 5）
//
// 模型编辑 + 命中测试 + 隐藏 textarea(IME) + overlay 光标/选区 + 撤销重做。
//
// 依赖注入（避免和 layout/render 互相 import）：
//   new Editor({ canvas, layout, doc, onChange,
//                relayout(doc)->LayoutResult, render(canvas, layout, opts),
//                measure(text, fontSpec)->px, zoom, dpr, pageGap })
// 若 app.mjs 没注入 relayout/render，则在浏览器里懒加载同目录模块兜底
// （模块级不 import，避免循环依赖；node 测试不会触发）。

import { makeRun, makePara, nextId, DEFAULT_PARA_STYLE } from '../core/model.mjs';
import { halfPtToPx } from '../core/units.mjs';
import { fontSpecToCss } from '../core/font.mjs';

const HISTORY_LIMIT = 200;
const DEFAULT_PAGE_GAP = 32; // 与 web/render.mjs 的 gap 默认值一致
const CARET_WIDTH = 2;                          // CSS px，绘制时除以 zoom，视觉宽度恒定
const CARET_COLOR_FOCUS = '#111827';            // 聚焦：近黑
const CARET_COLOR_BLUR = 'rgba(17,24,39,0.35)'; // 失焦：浅灰
const SELECTION_FILL = 'rgba(37,99,235,0.22)';  // 选区：统一蓝

// 同一块连续 insert 的合并窗口：小于这个间隔算一次输入，撤销一次退整段。
const INSERT_GROUP_MS = 800;

// ---------------------------------------------------------------------------
// 剪贴板工具
// ---------------------------------------------------------------------------

function escapeHtml(text) {
  return String(text == null ? '' : text)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function normalizeClipboardText(text) {
  return String(text == null ? '' : text).replace(/\r\n?/g, '\n');
}

// 统一入口：{ text, html } -> 系统剪贴板。
// 优先 Clipboard API；没权限 / 没 ClipboardItem / 老浏览器退回隐藏 textarea + execCommand。
function writeClipboardPayload(payload) {
  const text = payload && payload.text != null ? String(payload.text) : '';
  const html = payload && payload.html != null ? String(payload.html) : '';
  if (typeof navigator !== 'undefined' && navigator.clipboard
    && typeof navigator.clipboard.write === 'function'
    && typeof ClipboardItem !== 'undefined' && typeof Blob !== 'undefined') {
    try {
      const item = new ClipboardItem({
        'text/plain': new Blob([text], { type: 'text/plain' }),
        'text/html': new Blob([html], { type: 'text/html' }),
      });
      return navigator.clipboard.write([item]).then(
        () => true,
        () => legacyCopyPayload(text, html),
      );
    } catch { /* ClipboardItem 构造失败，走退路 */ }
  }
  return Promise.resolve(legacyCopyPayload(text, html));
}

function legacyCopyPayload(text, html) {
  if (typeof document === 'undefined' || !document.body) return false;
  const ta = document.createElement('textarea');
  ta.value = text;
  ta.setAttribute('readonly', '');
  ta.style.cssText = 'position:fixed;left:-9999px;top:0;width:1px;height:1px;opacity:0;';
  document.body.appendChild(ta);
  let ok = false;
  const onCopy = (ev) => {
    if (!ev || !ev.clipboardData) return;
    try {
      ev.clipboardData.setData('text/plain', text);
      if (html) ev.clipboardData.setData('text/html', html);
      ev.preventDefault();
      ok = true;
    } catch { /* ignore */ }
  };
  document.addEventListener('copy', onCopy, true);
  try {
    ta.select();
    ta.setSelectionRange(0, text.length);
    ok = document.execCommand('copy') || ok;
  } catch { /* ignore */ }
  document.removeEventListener('copy', onCopy, true);
  if (typeof ta.remove === 'function') ta.remove();
  else if (ta.parentNode) ta.parentNode.removeChild(ta);
  return ok;
}

// ---------------------------------------------------------------------------
// 小工具
// ---------------------------------------------------------------------------

function clone(value) {
  if (value == null || typeof value !== 'object') return value;
  if (typeof structuredClone === 'function') {
    try { return structuredClone(value); } catch { /* fall through */ }
  }
  return JSON.parse(JSON.stringify(value));
}

function clamp(n, lo, hi) {
  n = Number(n);
  if (!Number.isFinite(n)) n = lo;
  return Math.max(lo, Math.min(hi, n));
}

// 光标左边的“一个字符”占几个 UTF-16 单元（不要劈开代理对）
function cpLenBefore(text, index) {
  if (index >= 2) {
    const lo = text.charCodeAt(index - 1);
    if (lo >= 0xdc00 && lo <= 0xdfff) {
      const hi = text.charCodeAt(index - 2);
      if (hi >= 0xd800 && hi <= 0xdbff) return 2;
    }
  }
  return 1;
}

function cpLenAt(text, index) {
  if (index + 1 < text.length) {
    const hi = text.charCodeAt(index);
    if (hi >= 0xd800 && hi <= 0xdbff) return 2;
  }
  return 1;
}

function samePos(a, b) {
  return !!a && !!b && a.blockId === b.blockId
    && a.runIndex === b.runIndex && a.charIndex === b.charIndex;
}

// 模型里的对齐只有四种；OOXML 的 both/distribute 都归到两端对齐
function normalizeAlignValue(value) {
  if (value === 'both' || value === 'distribute') return 'justify';
  if (value === 'center' || value === 'right') return value;
  return 'left';
}

// 段落级可改的属性（applyParaFormat 只认这些键）
const PARA_FORMAT_KEYS = new Set([
  'align', 'indentLeft', 'indentRight', 'indentFirst',
  'lineRule', 'lineValue', 'spaceBefore', 'spaceAfter',
]);

// ---------------------------------------------------------------------------
// Editor
// ---------------------------------------------------------------------------

export class Editor {
  constructor({ canvas, layout, doc, onChange, onFormatChange, relayout, render, measure,
    zoom = 1, dpr = 1, pageGap = DEFAULT_PAGE_GAP, pageRenderer = null }) {
    if (!canvas) throw new Error('Editor: canvas is required');
    if (!doc) throw new Error('Editor: doc is required');

    this.canvas = canvas;
    this.pageRenderer = pageRenderer || null;
    // 滚动容器：canvas 现在在 .doc-stage 里，textarea/滚动条/overlay 都要对齐它
    this._scrollHost = (canvas && typeof canvas.closest === 'function'
      && canvas.closest('.canvas-wrap')) || (canvas && canvas.parentElement) || null;
    this.doc = doc;
    this.layout = layout || { pages: [], blockMap: {} };
    this.onChange = typeof onChange === 'function' ? onChange : null;
    this.onFormatChange = typeof onFormatChange === 'function' ? onFormatChange : null;
    this.pendingFormat = null;   // 无选区时点工具栏，格式挂在这里，下一次输入生效
    this.lastTableError = '';    // 表格操作被拒绝时给 UI 的提示

    this.relayoutFn = typeof relayout === 'function' ? relayout : null;
    this.renderFn = typeof render === 'function' ? render : null;
    this.measureFn = typeof measure === 'function' ? measure : null;

    this.zoom = Number(zoom) || 1;
    this.dpr = Number(dpr) || (typeof window !== 'undefined'
      ? Math.min(window.devicePixelRatio || 1, 3) : 1);
    this.pageGap = Number(pageGap) >= 0 ? Number(pageGap) : DEFAULT_PAGE_GAP;

    this.sel = null;              // { anchor, focus }
    this.history = [];            // [{ label, before }]，after 在 undo 时按需截取
    this.redoStack = [];
    this.composing = false;
    this.preedit = '';
    this._compositionActive = false;
    // 输入法提交去重：同一串 + 400ms 窗口
    this._lastCommittedText = '';
    this._lastCommittedAt = 0;
    this._focusOnMouseUp = false;
    this._resizeObserver = null;
    this.blinkOn = true;
    this.focused = false;
    this.destroyed = false;

    this._overlay = null;
    this._textarea = null;
    this._blinkTimer = null;
    this._measureCtx = null;
    this._overlayRaf = null;
    this._boundHandlers = [];
    this._modsLoading = false;
    this._modsLoaded = false;
    this._pendingRelayout = false;

    // 拖拽 / 自动滚动状态
    this.dragging = false;
    this._dragMoved = false;
    this._dragStartX = 0;
    this._dragStartY = 0;
    this._dragClientX = 0;
    this._dragClientY = 0;
    this._scrollDir = 0;
    this._scrollTimer = null;

    // 默认光标放在第一段开头，方便直接打字。
    const first = this._firstPara();
    if (first) this.sel = { anchor: first, focus: { ...first } };

    // app.mjs 的 reload 会直接丢掉旧 Editor（不调 destroy），
    // 这里用全局注册表把旧实例收掉，避免两套监听同时改文档。
    if (typeof window !== 'undefined') {
      const prev = window.__docxaiActiveEditor;
      if (prev && prev !== this && typeof prev.destroy === 'function') {
        try { prev.destroy(); } catch { /* ignore */ }
      }
      window.__docxaiActiveEditor = this;
    }

    this._setupDom();
    this._syncTextarea();   // 首屏不对齐的话 textarea 停在 0,0，输入法候选窗会飞
    this._ensureModules();

    // 注入式构造（app.mjs 传了 relayout/render）不会触发 relayout，
    // 首帧必须自己画一次，否则 overlay 一直是空的 —— 就是"加载后看不到光标"。
    this._drawOverlays();
    if (typeof requestAnimationFrame === 'function') {
      requestAnimationFrame(() => { if (!this.destroyed) this._drawOverlays(); });
    }
  }

  // =========================================================================
  // 文档结构辅助
  // =========================================================================

  _walkBlocks(fn) {
    const sections = (this.doc && this.doc.sections) || [];
    const walk = (blocks) => {
      for (const block of blocks || []) {
        if (!block) continue;
        fn(block);
        if (block.type === 'table') {
          for (const row of block.rows || []) {
            for (const cell of row || []) {
              if (cell && Array.isArray(cell.blocks)) walk(cell.blocks);
            }
          }
        }
      }
    };
    for (const section of sections) walk(section.blocks);
  }

  // 按文档顺序列出所有 para 块（含表格单元格里的）
  _blockList() {
    const out = [];
    this._walkBlocks((b) => { if (b.type === 'para') out.push(b); });
    return out;
  }

  _firstPara() {
    const list = this._blockList();
    if (!list.length) return null;
    return { blockId: list[0].id, runIndex: 0, charIndex: 0 };
  }

  // 找到块以及它所在的数组（同一数组内才能做跨段合并/删除）
  _findBlock(blockId) {
    const sections = (this.doc && this.doc.sections) || [];
    const search = (blocks) => {
      if (!Array.isArray(blocks)) return null;
      for (let i = 0; i < blocks.length; i += 1) {
        const block = blocks[i];
        if (!block) continue;
        if (block.id === blockId) return { block, arr: blocks, index: i };
        if (block.type === 'table') {
          for (const row of block.rows || []) {
            for (const cell of row || []) {
              const hit = search(cell && cell.blocks);
              if (hit) return hit;
            }
          }
        }
      }
      return null;
    };
    for (const section of sections) {
      const hit = search(section.blocks);
      if (hit) return hit;
    }
    return null;
  }

  _paraBlock(blockId) {
    const found = this._findBlock(blockId);
    if (!found || !found.block || found.block.type !== 'para') return null;
    return found;
  }

  // 文档顺序的扁平块列表（含 table 与单元格里的块）
  _flatBlocks() {
    const out = [];
    const walk = (blocks) => {
      for (const block of blocks || []) {
        if (!block) continue;
        out.push(block);
        if (block.type === 'table') {
          for (const row of block.rows || []) {
            for (const cell of row || []) {
              if (cell && Array.isArray(cell.blocks)) walk(cell.blocks);
            }
          }
        }
      }
    };
    for (const section of (this.doc && this.doc.sections) || []) walk(section.blocks);
    return out;
  }

  _removeBlockById(blockId) {
    const found = this._findBlock(blockId);
    if (!found) return false;
    found.arr.splice(found.index, 1);
    return true;
  }

  _blockOrdinalMap() {
    const map = new Map();
    const list = this._blockList();
    list.forEach((b, i) => map.set(b.id, i));
    return map;
  }

  _styleFor(block) {
    const styles = (this.doc && this.doc.styles) || {};
    return styles[block && block.pStyle] || styles.Normal || DEFAULT_PARA_STYLE;
  }

  // 段落级生效样式：块上的覆盖优先，其次段落样式，最后 Normal
  _paraStateForBlock(block) {
    const st = this._styleFor(block) || DEFAULT_PARA_STYLE;
    const pick = (key) => (block && block[key] != null ? block[key] : st[key]);
    return {
      align: normalizeAlignValue(pick('align')),
      indentFirst: Number(pick('indentFirst')) || 0,
      indentLeft: Number(pick('indentLeft')) || 0,
      lineRule: pick('lineRule') || 'auto',
      lineValue: Number(pick('lineValue')) || 240,
    };
  }

  // 找光标段落所在的表格：返回 { table, rowIndex, cellIndex, cell, row }
  _findTableForBlock(blockId) {
    const sections = (this.doc && this.doc.sections) || [];
    const walk = (blocks) => {
      for (const block of blocks || []) {
        if (!block || block.type !== 'table') continue;
        const rows = Array.isArray(block.rows) ? block.rows : [];
        for (let r = 0; r < rows.length; r += 1) {
          const row = Array.isArray(rows[r]) ? rows[r] : [];
          for (let c = 0; c < row.length; c += 1) {
            const cell = row[c];
            const cellBlocks = cell && Array.isArray(cell.blocks) ? cell.blocks : [];
            if (cellBlocks.some((b) => b && b.id === blockId)) {
              return { table: block, rowIndex: r, cellIndex: c, cell, row };
            }
            const deep = walk(cellBlocks);
            if (deep) return deep;
          }
        }
      }
      return null;
    };
    for (const section of sections) {
      const hit = walk(section.blocks);
      if (hit) return hit;
    }
    return null;
  }

  _tableContext() {
    if (!this._ensureCaret()) return null;
    const caret = this._clampCaret(this.sel.focus);
    if (!caret) return null;
    return this._findTableForBlock(caret.blockId);
  }

  _cellSpan(cell) {
    const n = Number(cell && cell.gridSpan);
    return Number.isFinite(n) && n > 1 ? Math.round(n) : 1;
  }

  _cellGridStart(row, cellIndex) {
    let start = 0;
    for (let i = 0; i < cellIndex; i += 1) start += this._cellSpan(row[i]);
    return start;
  }

  _tableGridCols(table) {
    let cols = 1;
    for (const row of (table && table.rows) || []) {
      let sum = 0;
      for (const cell of (Array.isArray(row) ? row : [])) sum += this._cellSpan(cell);
      if (sum > cols) cols = sum;
    }
    return cols;
  }

  _setCaretInCell(cell) {
    if (!cell) return false;
    if (!Array.isArray(cell.blocks)) cell.blocks = [];
    let para = cell.blocks.find((b) => b && b.type === 'para');
    if (!para) {
      para = makePara([]);
      cell.blocks.unshift(para);
    }
    const pos = { blockId: para.id, runIndex: 0, charIndex: 0 };
    this.sel = { anchor: { ...pos }, focus: { ...pos } };
    this.blinkOn = true;
    return true;
  }

  _effectiveFont(block, run) {
    const st = this._styleFor(block);
    const sizeHalf = run && run.size != null ? run.size
      : (st.size != null ? st.size : 21);
    return {
      family: (run && run.font != null ? run.font : st.font) || '宋体',
      size: halfPtToPx(Number(sizeHalf) || 21),
      bold: !!(run && run.bold),
      italic: !!(run && run.italic),
    };
  }

  // 把任意 caret 夹到合法位置（runIndex 超界时落到最后 run 末尾）
  _clampCaret(pos) {
    if (!pos) return null;
    const found = this._paraBlock(pos.blockId);
    if (!found) return null;
    const block = found.block;
    const runs = block.runs || [];
    if (!runs.length) {
      return { blockId: block.id, runIndex: 0, charIndex: 0 };
    }
    let runIndex = Math.trunc(Number(pos.runIndex));
    if (!Number.isFinite(runIndex)) runIndex = 0;
    if (runIndex >= runs.length) runIndex = runs.length - 1;
    if (runIndex < 0) runIndex = 0;
    const text = runs[runIndex].text == null ? '' : String(runs[runIndex].text);
    const charIndex = clamp(pos.charIndex, 0, text.length);
    return { blockId: block.id, runIndex, charIndex: Math.trunc(charIndex) };
  }

  _ensureCaret() {
    if (!this.sel) {
      const first = this._firstPara();
      if (first) this.sel = { anchor: first, focus: { ...first } };
      return !!first;
    }
    const f = this._clampCaret(this.sel.focus);
    const a = this._clampCaret(this.sel.anchor) || f;
    if (!f) return false;
    this.sel = { anchor: a, focus: f };
    return true;
  }

  // =========================================================================
  // 选区
  // =========================================================================

  _cmpPos(a, b) {
    const ord = this._blockOrdinalMap();
    const oa = ord.has(a.blockId) ? ord.get(a.blockId) : 1e9;
    const ob = ord.has(b.blockId) ? ord.get(b.blockId) : 1e9;
    if (oa !== ob) return oa - ob;
    if (a.runIndex !== b.runIndex) return a.runIndex - b.runIndex;
    return a.charIndex - b.charIndex;
  }

  _selRange() {
    if (!this.sel || !this.sel.anchor || !this.sel.focus) return null;
    const c = this._cmpPos(this.sel.anchor, this.sel.focus);
    if (c === 0) return null;
    return c < 0
      ? { start: this.sel.anchor, end: this.sel.focus }
      : { start: this.sel.focus, end: this.sel.anchor };
  }

  getSelection() {
    if (!this.sel) return null;
    return { anchor: { ...this.sel.anchor }, focus: { ...this.sel.focus } };
  }

  selectAll() {
    const list = this._blockList();
    if (!list.length) return false;
    const first = { blockId: list[0].id, runIndex: 0, charIndex: 0 };
    const lastBlock = list[list.length - 1];
    const runs = lastBlock.runs || [];
    const last = runs.length
      ? { blockId: lastBlock.id, runIndex: runs.length - 1, charIndex: String(runs[runs.length - 1].text == null ? '' : runs[runs.length - 1].text).length }
      : { blockId: lastBlock.id, runIndex: 0, charIndex: 0 };
    this.sel = { anchor: first, focus: last };
    this.blinkOn = true;
    this._drawOverlays();
    this._syncTextarea();
    return true;
  }

  setCaret(blockId, runIndex, charIndex) {
    let pos;
    if (blockId && typeof blockId === 'object') pos = { ...blockId };
    else pos = { blockId, runIndex, charIndex };
    pos = this._clampCaret(pos);
    if (!pos) return false;
    this.sel = { anchor: { ...pos }, focus: { ...pos } };
    this.blinkOn = true;
    this.pendingFormat = null;
    if (this._textarea) {
      try { this._textarea.focus({ preventScroll: true }); } catch { /* ignore */ }
    }
    this._drawOverlays();
    this._syncTextarea();
    this._notifyFormat();
    return true;
  }

  // =========================================================================
  // 变更 + 撤销
  // =========================================================================

  _snapshot() {
    return {
      doc: clone(this.doc),
      sel: this.sel ? clone(this.sel) : null,
    };
  }

  _mutate(label, fn, opts) {
    // 先判定能不能并进上一组，再决定要不要复制前像。
    // 并组时组首快照已经代表整组之前的状态，逐键 structuredClone 全文档
    // 纯属把内存和 GC 往死里造（大文档 6-9ms/键，还会周期性地卡 2-4 秒）。
    const now = Date.now();
    const focusBlock = this.sel && this.sel.focus ? this.sel.focus.blockId : null;
    const prev = this.history[this.history.length - 1];
    const canGroup = !(opts && opts.breakGroup)
      && label === 'insert'
      && prev && prev.label === 'insert'
      && prev.blockId && prev.blockId === focusBlock
      && (now - (Number(prev.at) || 0)) < INSERT_GROUP_MS;

    // 只有开新组才取全量前像；并组复用组首快照，撤销一次退整段。
    const before = canGroup ? null : this._snapshot();
    const changed = fn();
    if (!changed) return false;

    this.doc.rev = (Number(this.doc.rev) || 0) + 1;
    if (canGroup) {
      prev.at = now;
    } else {
      this.history.push({ label, before, at: now, blockId: focusBlock });
    }
    const limit = this._historyLimit();
    while (this.history.length > limit) this.history.shift();
    this.redoStack.length = 0;
    this._fireChange();
    return true;
  }

  _historyLimit() {
    return this._blockList().length > 2000 ? 30 : HISTORY_LIMIT;
  }

  _fireChange() {
    // 先重排，再通知 —— 这样 onChange 里读 editor.layout 拿到的是新布局。
    this.relayout();
    if (this.onChange) {
      try { this.onChange(this.doc); } catch (err) { console.error('Editor.onChange 出错', err); }
    }
    this._notifyFormat();
  }

  relayout() {
    if (this.destroyed) return;
    this._ensureModules();
    if (this.relayoutFn) {
      try {
        const next = this.relayoutFn(this.doc);
        if (next && Array.isArray(next.pages)) this.layout = next;
      } catch (err) {
        console.error('Editor.relayout 失败', err);
      }
    }
    if (this.pageRenderer) {
      // 分页虚拟渲染：stage 尺寸、每页 canvas 和可见页绘制都在这里同步完成。
      try {
        this.pageRenderer.setLayout(this.layout, {
          zoom: this.zoom, dpr: this.dpr, gap: this.pageGap,
        });
      } catch (err) {
        console.error('Editor.pageRenderer 失败', err);
      }
    } else if (this.renderFn) {
      try {
        this.renderFn(this.canvas, this.layout, {
          zoom: this.zoom, dpr: this.dpr, gap: this.pageGap,
        });
      } catch (err) {
        console.error('Editor.render 失败', err);
      }
      // 单画布兜底：renderAll 只改 canvas.width/height（设备像素），不改 CSS 尺寸。
      if (this.canvas && this.canvas.style) {
        const dpr = this.dpr > 0 ? this.dpr : 1;
        if (this.canvas.width) this.canvas.style.width = `${this.canvas.width / dpr}px`;
        if (this.canvas.height) this.canvas.style.height = `${this.canvas.height / dpr}px`;
      }
    }
    this._drawOverlays();
    this._syncTextarea();
  }

  undo() {
    const entry = this.history.pop();
    if (!entry) return false;
    // 撤销前的当前状态就是重做目标，此时才截快照
    this.redoStack.push({ label: entry.label, snap: this._snapshot() });
    const limit = this._historyLimit();
    while (this.redoStack.length > limit) this.redoStack.shift();
    this._restore(entry.before);
    return true;
  }

  redo() {
    const entry = this.redoStack.pop();
    if (!entry) return false;
    this.history.push({ label: entry.label, before: this._snapshot() });
    const limit = this._historyLimit();
    while (this.history.length > limit) this.history.shift();
    this._restore(entry.snap);
    return true;
  }

  _restore(snap) {
    this.doc = clone(snap.doc);
    this.sel = snap.sel ? clone(snap.sel) : null;
    if (this.sel) {
      const f = this._clampCaret(this.sel.focus);
      const a = this._clampCaret(this.sel.anchor) || f;
      this.sel = f ? { anchor: a, focus: f } : null;
    }
    this.doc.rev = (Number(this.doc.rev) || 0) + 1;
    this.composing = false;
    this.preedit = '';
    this._compositionActive = false;
    this._fireChange();
  }

  serialize() {
    return this.doc;
  }

  // =========================================================================
  // 字符格式（加粗 / 斜体 / 下划线 / 字体 / 字号 / 颜色）
  // =========================================================================

  getFormatState() {
    const base = {
      bold: false, italic: false, underline: false, font: '宋体', size: 21, color: '000000',
      align: 'left', indentFirst: 0, lineRule: 'auto', lineValue: 240, inTable: false,
    };
    if (!this._ensureCaret()) return base;
    const caret = this._clampCaret(this.sel.focus);
    if (!caret) return base;
    const found = this._paraBlock(caret.blockId);
    if (!found) return base;
    const block = found.block;
    const runs = block.runs || [];
    const run = runs.length ? runs[Math.min(caret.runIndex, runs.length - 1)] : null;
    const st = this._styleFor(block);
    const state = {
      bold: !!(run && run.bold),
      italic: !!(run && run.italic),
      underline: !!(run && run.underline),
      font: (run && run.font != null ? run.font : st.font) || '宋体',
      size: run && run.size != null ? Number(run.size) : Number(st.size) || 21,
      color: (run && run.color != null ? run.color : (st.color || '000000')),
      ...this._paraStateForBlock(block),
      inTable: !!this._findTableForBlock(block.id),
    };
    if (this.pendingFormat) Object.assign(state, this.pendingFormat);
    return state;
  }

  // 段落格式：光标在段内就改这一段；有选区就改选中的所有段落。
  // 和字符格式不同，段落格式没有 pending 状态，点了立即生效。
  applyParaFormat(patch) {
    if (!patch || typeof patch !== 'object') return false;
    const keys = Object.keys(patch).filter((k) => PARA_FORMAT_KEYS.has(k));
    if (!keys.length) return false;
    if (!this._ensureCaret()) return false;

    const range = this._selRange();
    const targets = [];
    if (range) {
      const ord = this._blockOrdinalMap();
      const list = this._blockList();
      const si = ord.has(range.start.blockId) ? ord.get(range.start.blockId) : -1;
      const ei = ord.has(range.end.blockId) ? ord.get(range.end.blockId) : -1;
      if (si < 0 || ei < 0) return false;
      for (let i = si; i <= ei && i < list.length; i += 1) {
        if (list[i] && list[i].type === 'para') targets.push(list[i]);
      }
    } else {
      const caret = this._clampCaret(this.sel.focus);
      const found = caret && this._paraBlock(caret.blockId);
      if (found) targets.push(found.block);
    }
    if (!targets.length) return false;

    return this._mutate('para-format', () => {
      let changed = false;
      for (const block of targets) {
        for (const key of keys) {
          if (block[key] !== patch[key]) {
            block[key] = patch[key];
            changed = true;
          }
        }
      }
      return changed;
    });
  }

  // 有选区：直接改选中的 run；无选区：挂到 pendingFormat，下一次输入生效（Word 的行为）
  applyFormat(patch) {
    if (!patch || typeof patch !== 'object') return false;
    const keys = Object.keys(patch);
    if (!keys.length) return false;

    const range = this._selRange();
    if (!range) {
      this.pendingFormat = { ...(this.pendingFormat || {}), ...patch };
      this._notifyFormat();
      return false;
    }

    return this._mutate('format', () => {
      const ord = this._blockOrdinalMap();
      const list = this._blockList();
      const si = ord.has(range.start.blockId) ? ord.get(range.start.blockId) : -1;
      const ei = ord.has(range.end.blockId) ? ord.get(range.end.blockId) : -1;
      if (si < 0 || ei < 0) return false;

      // 1) 探测阶段：不切 run，只判断这次格式是否真的会改变任何选中的 run。
      //    否则 changed=false 时 run 已经被切开，_mutate 丢掉快照却留下结构改动。
      let changed = false;
      for (let i = si; i <= ei && !changed; i++) {
        const block = list[i];
        if (!block || block.type !== 'para' || !Array.isArray(block.runs)) continue;
        const runs = block.runs;
        if (!runs.length) continue;
        const isStart = block.id === range.start.blockId;
        const isEnd = block.id === range.end.blockId;
        let fromRi = 0, fromChar = 0, toRi = runs.length - 1, toChar = 0;
        if (isStart) {
          const sp = this._clampCaret(range.start);
          if (!sp) continue;
          fromRi = sp.runIndex; fromChar = sp.charIndex;
        }
        if (isEnd) {
          const ep = this._clampCaret(range.end);
          if (!ep) continue;
          toRi = ep.runIndex; toChar = ep.charIndex;
        } else {
          toChar = String(runs[toRi].text == null ? '' : runs[toRi].text).length;
        }
        for (let ri = fromRi; ri <= toRi && ri < runs.length; ri++) {
          const t = String(runs[ri].text == null ? '' : runs[ri].text);
          let overlaps;
          if (ri === fromRi && ri === toRi) overlaps = toChar > fromChar && fromChar < t.length;
          else if (ri === fromRi) overlaps = fromChar < t.length;
          else if (ri === toRi) overlaps = toChar > 0;
          else overlaps = true;
          if (overlaps && this._runNeedsPatch(runs[ri], patch)) { changed = true; break; }
        }
      }
      if (!changed) return false;

      // 2) 落改阶段：先切 end 再切 start；start 切出来的新 run 会把 eIdx 顶后一格。
      for (let i = si; i <= ei; i++) {
        const block = list[i];
        if (!block || block.type !== 'para' || !Array.isArray(block.runs)) continue;
        let sRun = 0, sChar = 0, eRun = block.runs.length, eChar = 0;
        if (block.id === range.start.blockId) {
          const sp = this._clampCaret(range.start);
          if (sp) { sRun = sp.runIndex; sChar = sp.charIndex; }
        }
        if (block.id === range.end.blockId) {
          const ep = this._clampCaret(range.end);
          if (ep) { eRun = ep.runIndex; eChar = ep.charIndex; }
        }
        const eIdx = this._splitRunAt(block, eRun, eChar);
        const lenBeforeStart = block.runs.length;
        const sIdx = this._splitRunAt(block, sRun, sChar);
        const eBound = eIdx + (block.runs.length > lenBeforeStart ? 1 : 0);
        for (let k = sIdx; k < eBound && k < block.runs.length; k++) {
          this._applyPatchToRun(block.runs[k], patch);
        }
      }
      this.pendingFormat = null;
      return true;
    });
  }

  // =========================================================================
  // 表格结构：增删行列
  //
  // 合并单元格（gridSpan / vMerge）跨过要动的行列时直接拒绝并留提示，
  // 不做半吊子拆分 —— 拆坏了 Word 打开就是一堆错位格子。
  // =========================================================================

  insertRow(where = 'below') {
    this.lastTableError = '';
    const ctx = this._tableContext();
    if (!ctx) { this.lastTableError = '光标不在表格里'; return false; }
    const anchorRow = ctx.table.rows[ctx.rowIndex];
    if (!anchorRow) { this.lastTableError = '找不到当前行'; return false; }
    if (anchorRow.some((cell) => cell && cell.vMerge)) {
      this.lastTableError = '当前行在合并单元格区域里，不能插入行';
      return false;
    }

    return this._mutate('insert-row', () => {
      const newRow = anchorRow.map((cell) => {
        const out = { blocks: [makePara([])] };
        if (cell && this._cellSpan(cell) > 1) out.gridSpan = this._cellSpan(cell);
        if (cell && cell.tcW != null) out.tcW = cell.tcW;
        if (cell && cell.tcWType) out.tcWType = cell.tcWType;
        return out;
      });
      const at = where === 'above' ? ctx.rowIndex : ctx.rowIndex + 1;
      ctx.table.rows.splice(at, 0, newRow);
      const cellIdx = Math.min(ctx.cellIndex, newRow.length - 1);
      this._setCaretInCell(newRow[cellIdx]);
      return true;
    });
  }

  deleteRow() {
    this.lastTableError = '';
    const ctx = this._tableContext();
    if (!ctx) { this.lastTableError = '光标不在表格里'; return false; }
    if (ctx.table.rows.length <= 1) {
      this.lastTableError = '表格至少要保留一行';
      return false;
    }
    const row = ctx.table.rows[ctx.rowIndex] || [];
    if (row.some((cell) => cell && cell.vMerge)) {
      this.lastTableError = '当前行在合并单元格区域里，不能删除行';
      return false;
    }

    return this._mutate('delete-row', () => {
      ctx.table.rows.splice(ctx.rowIndex, 1);
      const targetRowIndex = Math.min(ctx.rowIndex, ctx.table.rows.length - 1);
      const targetRow = ctx.table.rows[targetRowIndex] || [];
      const cellIdx = Math.min(ctx.cellIndex, Math.max(0, targetRow.length - 1));
      this._setCaretInCell(targetRow[cellIdx]);
      return true;
    });
  }

  // 找某一行的第 col 个网格列被哪个单元格占着；返回 { index, start, span }
  _cellCoveringCol(row, col) {
    let start = 0;
    for (let i = 0; i < row.length; i += 1) {
      const span = this._cellSpan(row[i]);
      if (col >= start && col < start + span) return { index: i, start, span };
      start += span;
    }
    return null;
  }

  insertCol(where = 'right') {
    this.lastTableError = '';
    const ctx = this._tableContext();
    if (!ctx) { this.lastTableError = '光标不在表格里'; return false; }
    const row = ctx.row;
    const startCol = this._cellGridStart(row, ctx.cellIndex);
    const endCol = startCol + this._cellSpan(row[ctx.cellIndex]);
    const boundary = where === 'left' ? startCol : endCol;

    // 边界不能落在任何合并单元格内部（否则等于把合并格劈开）
    for (const r of ctx.table.rows || []) {
      let cursor = 0;
      for (const cell of (Array.isArray(r) ? r : [])) {
        const span = this._cellSpan(cell);
        if (cursor < boundary && boundary < cursor + span) {
          this.lastTableError = '插入位置落在合并单元格里，先拆分合并再插列';
          return false;
        }
        cursor += span;
      }
    }

    const refCell = ctx.cell;
    const refWidth = Number(refCell && refCell.tcW);
    const newWidth = Number.isFinite(refWidth) && refWidth > 0
      ? Math.max(600, Math.round(refWidth / this._cellSpan(refCell)))
      : 2400;

    return this._mutate('insert-col', () => {
      let caretCell = null;
      for (const r of ctx.table.rows || []) {
        const cells = Array.isArray(r) ? r : [];
        let at = cells.length;
        let cursor = 0;
        for (let i = 0; i < cells.length; i += 1) {
          const span = this._cellSpan(cells[i]);
          if (where === 'left' ? cursor === boundary : cursor + span === boundary) {
            at = where === 'left' ? i : i + 1;
            break;
          }
          cursor += span;
        }
        const fresh = { blocks: [makePara([])], tcW: newWidth };
        cells.splice(at, 0, fresh);
        if (r === row) caretCell = fresh;
      }
      this._setCaretInCell(caretCell || row[Math.min(ctx.cellIndex, row.length - 1)]);
      return true;
    });
  }

  deleteCol() {
    this.lastTableError = '';
    const ctx = this._tableContext();
    if (!ctx) { this.lastTableError = '光标不在表格里'; return false; }
    const totalCols = this._tableGridCols(ctx.table);
    if (totalCols <= 1) {
      this.lastTableError = '表格至少要保留一列';
      return false;
    }
    const row = ctx.row;
    const col = this._cellGridStart(row, ctx.cellIndex);

    // 每行被删的那一列都必须是独立单元格，跨列格一律拒绝
    for (const r of ctx.table.rows || []) {
      const cells = Array.isArray(r) ? r : [];
      const cover = this._cellCoveringCol(cells, col);
      if (!cover) {
        this.lastTableError = '表格网格不规整，找不到要删的列';
        return false;
      }
      if (cover.span > 1) {
        this.lastTableError = '要删的列在合并单元格里，先拆分合并再删列';
        return false;
      }
      if (cells.length <= 1) {
        this.lastTableError = '表格网格不规整，删完这一列会有空行';
        return false;
      }
    }

    return this._mutate('delete-col', () => {
      let caretCell = null;
      for (const r of ctx.table.rows || []) {
        const cells = Array.isArray(r) ? r : [];
        const cover = this._cellCoveringCol(cells, col);
        if (!cover) continue;
        cells.splice(cover.index, 1);
        if (r === row) {
          const idx = Math.min(cover.index, Math.max(0, cells.length - 1));
          caretCell = cells[idx] || null;
        }
      }
      this._setCaretInCell(caretCell);
      return true;
    });
  }

  _runNeedsPatch(run, patch) {    if (!run || !patch) return false;
    for (const key of ['bold', 'italic', 'underline']) {
      if (!(key in patch)) continue;
      const want = !!patch[key];
      // 目标为 true 但当前还挂着 Off，也算要改（要把 Off 清掉）。
      if (want && run[key + 'Off']) return true;
      if (!!run[key] !== want) return true;
    }
    for (const key of ['font', 'size', 'color', 'styleId']) {
      if (key in patch && run[key] !== patch[key]) return true;
    }
    return false;
  }

  _applyPatchToRun(run, patch) {
    if (!this._runNeedsPatch(run, patch)) return false;
    for (const key of ['bold', 'italic', 'underline']) {
      if (!(key in patch)) continue;
      const on = !!patch[key];
      run[key] = on;
      // 显式关闭语义：样式/继承里可能带这个格式，只把 run[key] 设 false
      // 写回 OOXML 时什么都不写，Word 仍然按样式显示。<w:b w:val="0"/> /
      // <w:u w:val="none"/> 才是「这个 run 明确不要」。
      run[key + 'Off'] = !on;
    }
    for (const key of ['font', 'size', 'color', 'styleId']) {
      if (key in patch) run[key] = patch[key];
    }
    return true;
  }

  // 在指定位置把 run 切开，返回该位置所在（新）run 的下标；runIndex>=length 返回 length
  _splitRunAt(block, runIndex, charIndex) {
    const runs = (block && block.runs) || [];
    if (!runs.length) return 0;
    let ri = Math.trunc(Number(runIndex));
    if (!Number.isFinite(ri)) ri = 0;
    if (ri >= runs.length) return runs.length;
    if (ri < 0) return 0;
    const run = runs[ri];
    const t = run.text == null ? '' : String(run.text);
    let ci = Math.trunc(Number(charIndex));
    if (!Number.isFinite(ci)) ci = 0;
    if (ci <= 0) return ri;
    if (ci >= t.length) return ri + 1;
    const right = this._newRunLike(run);
    right.text = t.slice(ci);
    run.text = t.slice(0, ci);
    runs.splice(ri + 1, 0, right);
    return ri + 1;
  }

  _notifyFormat() {
    if (!this.onFormatChange) return;
    try { this.onFormatChange(this.getFormatState()); } catch (err) {
      console.error('Editor.onFormatChange 出错', err);
    }
  }

  // =========================================================================
  // 文本编辑
  // =========================================================================

  insertText(text) {
    if (text == null) return false;
    const str = String(text);
    if (!str) return false;
    // 替换选区或刚挂上工具栏格式时，不并进上一组输入。
    const breakGroup = !!this._selRange()
      || !!(this.pendingFormat && Object.keys(this.pendingFormat).length);
    return this._mutate('insert', () => this._insertTextCore(str), { breakGroup });
  }

  // insertText 的无历史版本：批量粘贴时多次调用，只留一条 history
  _insertTextCore(str) {
    if (this._selRange()) this._deleteRangeInternal(this._selRange());
    if (!this._ensureCaret()) return false;

    let caret = this._clampCaret(this.sel.focus);
    if (!caret) return false;
    const found = this._paraBlock(caret.blockId);
    const block = found.block;

    if (!block.runs || block.runs.length === 0) {
      block.runs = [makeRun('')];
      caret = { blockId: block.id, runIndex: 0, charIndex: 0 };
    }

    const runs = block.runs;

    // 工具栏挂了格式：新输入单独成 run，不污染前面的文字
    const pending = this.pendingFormat;
    if (pending && Object.keys(pending).length) {
      let ri = caret.runIndex;
      const cur = runs[ri];
      const ct = cur && cur.text != null ? String(cur.text) : '';
      const ci = caret.charIndex;
      if (ci > 0 && ci < ct.length) {
        const right = this._newRunLike(cur);
        right.text = ct.slice(ci);
        cur.text = ct.slice(0, ci);
        runs.splice(ri + 1, 0, right);
      } else if (ci >= ct.length && ct.length > 0) {
        ri += 1;
      }
      const nr = this._newRunLike(cur);
      this._applyPatchToRun(nr, pending);
      nr.text = str;
      runs.splice(ri, 0, nr);
      const pos = { blockId: block.id, runIndex: ri, charIndex: str.length };
      this.sel = { anchor: { ...pos }, focus: { ...pos } };
      return true;
    }

    const run = runs[caret.runIndex];
    if (!run) return false;

    const t = run.text == null ? '' : String(run.text);
    const ci = caret.charIndex;

    if (ci <= 0) {
      // 插到 run 首：继承该 run 格式
      run.text = str + t;
      caret = { blockId: block.id, runIndex: caret.runIndex, charIndex: str.length };
    } else if (ci >= t.length) {
      run.text = t + str;
      caret = { blockId: block.id, runIndex: caret.runIndex, charIndex: t.length + str.length };
    } else {
      // 从中间切开，插入部分继承左 run 格式
      const right = this._newRunLike(run);
      right.text = t.slice(ci);
      run.text = t.slice(0, ci) + str;
      runs.splice(caret.runIndex + 1, 0, right);
      caret = { blockId: block.id, runIndex: caret.runIndex, charIndex: ci + str.length };
    }

    this.sel = { anchor: { ...caret }, focus: { ...caret } };
    return true;
  }

  // -------------------------------------------------------------------------
  // 剪贴板：选区序列化 / 复制 / 剪切 / 多行粘贴
  // -------------------------------------------------------------------------

  // 纯模型实现，不碰 DOM —— node 测试直接调这个。
  // 返回 { text, html, paragraphs }；没有选区返回 null。
  serializeSelection() {
    const range = this._selRange();
    if (!range) return null;

    const list = this._blockList();
    const ord = new Map();
    list.forEach((b, idx) => ord.set(b.id, idx));
    const si = ord.has(range.start.blockId) ? ord.get(range.start.blockId) : -1;
    const ei = ord.has(range.end.blockId) ? ord.get(range.end.blockId) : -1;
    if (si < 0 || ei < 0 || ei < si) return null;

    const paragraphs = [];
    for (let i = si; i <= ei; i += 1) {
      const block = list[i];
      const info = this._paraTextInfo(block.id);
      if (!info) continue;
      let startG = 0;
      let endG = info.text.length;
      if (i === si) startG = this._posToGlobal(info, range.start);
      if (i === ei) endG = this._posToGlobal(info, range.end);
      startG = clamp(startG, 0, info.text.length);
      endG = clamp(endG, 0, info.text.length);
      if (endG < startG) endG = startG;

      const style = this._styleFor(block) || DEFAULT_PARA_STYLE;
      const segments = [];
      for (let ri = 0; ri < info.runs.length; ri += 1) {
        const run = info.runs[ri];
        const rt = String(run.text == null ? '' : run.text);
        const rs = info.offsets[ri] || 0;
        const a = Math.max(startG, rs);
        const b = Math.min(endG, rs + rt.length);
        if (b > a) segments.push({ run, text: rt.slice(a - rs, b - rs) });
      }
      paragraphs.push({
        block,
        style,
        text: info.text.slice(startG, endG),
        segments,
      });
    }

    const text = paragraphs.map((p) => p.text).join('\n');
    const html = paragraphs.map((p) => {
      const body = p.segments.map((seg) => this._runHtml(seg.text, seg.run, p.style)).join('');
      return `<p>${body || '<br>'}</p>`;
    }).join('');
    return { text, html, paragraphs: paragraphs.map((p) => p.text) };
  }

  getSelectionText() {
    const payload = this.serializeSelection();
    return payload ? payload.text : '';
  }

  _runHtml(text, run, style) {
    if (!text) return '';
    const st = style || DEFAULT_PARA_STYLE;
    const bold = (run && run.bold === true) || ((!run || run.bold == null) && st.bold === true);
    const italic = (run && run.italic === true) || ((!run || run.italic == null) && st.italic === true);
    const underline = (run && run.underline === true)
      || ((!run || run.underline == null) && st.underline === true);
    const rawColor = run && run.color != null ? run.color : st.color;
    const color = rawColor == null ? '' : String(rawColor).replace(/^#/, '');
    const css = [];
    if (bold) css.push('font-weight:bold');
    if (italic) css.push('font-style:italic');
    if (underline) css.push('text-decoration:underline');
    // 默认黑色不写，避免纯文本也被包一层无意义的 span
    if (/^[0-9a-fA-F]{6}$/.test(color) && color.toUpperCase() !== '000000') {
      css.push(`color:#${color}`);
    }
    const body = escapeHtml(text);
    return css.length ? `<span style="${css.join(';')}">${body}</span>` : body;
  }

  copySelection() {
    const payload = this.serializeSelection();
    if (!payload || (!payload.text && !payload.html)) return false;
    writeClipboardPayload(payload);
    return true;
  }

  // 先取快照再删，剪贴板写入失败也不影响撤销。
  cutSelection() {
    const payload = this.serializeSelection();
    if (!payload) return false;
    const changed = this._mutate('cut', () => {
      const range = this._selRange();
      if (!range) return false;
      this._deleteRangeInternal(range);
      return true;
    });
    if (!changed) return false;
    writeClipboardPayload(payload);
    return true;
  }

  // 多行粘贴：按 \n 拆成多个段落；整次粘贴只占一条 history。
  pasteMultiline(text) {
    const str = normalizeClipboardText(text);
    if (!str) return false;
    const lines = str.split('\n');
    if (lines.length === 1) return lines[0] ? this.insertText(lines[0]) : false;

    const breakGroup = !!this._selRange();
    return this._mutate('paste', () => {
      let changed = false;
      for (let i = 0; i < lines.length; i += 1) {
        if (i > 0 && this._splitParagraphCore()) changed = true;
        if (lines[i] && this._insertTextCore(lines[i])) changed = true;
      }
      return changed;
    }, { breakGroup });
  }

  // -------------------------------------------------------------------------
  // 表格 Tab：单元格间跳转；最后一格新建一行并落到新行首格
  // -------------------------------------------------------------------------

  tabInTable(shift = false) {
    const ctx = this._tableContext();
    if (!ctx) return false;
    const { table, rowIndex, cellIndex, row } = ctx;

    if (shift) {
      if (cellIndex > 0) return this._focusCell(row[cellIndex - 1]);
      if (rowIndex > 0) {
        const prevRow = table.rows[rowIndex - 1] || [];
        if (prevRow.length) return this._focusCell(prevRow[prevRow.length - 1]);
      }
      return false;
    }

    if (cellIndex + 1 < row.length) return this._focusCell(row[cellIndex + 1]);
    if (rowIndex + 1 < table.rows.length) {
      const nextRow = table.rows[rowIndex + 1] || [];
      if (nextRow.length) return this._focusCell(nextRow[0]);
    }
    // 最后一格：按当前行形状补一行，光标落到新行第一格
    return this._appendTableRow(table, row);
  }

  _focusCell(cell) {
    if (!this._setCaretInCell(cell)) return false;
    this._drawOverlays();
    this._syncTextarea();
    this._notifyFormat();
    return true;
  }

  _appendTableRow(table, likeRow) {
    const src = Array.isArray(likeRow) ? likeRow : [];
    return this._mutate('insert-row', () => {
      const newRow = src.map((cell) => {
        const out = { blocks: [makePara([])] };
        const span = this._cellSpan(cell);
        if (span > 1) out.gridSpan = span;
        if (cell && cell.tcW != null) out.tcW = cell.tcW;
        if (cell && cell.tcWType) out.tcWType = cell.tcWType;
        return out;
      });
      if (!newRow.length) newRow.push({ blocks: [makePara([])] });
      table.rows.push(newRow);
      this._setCaretInCell(newRow[0]);
      return true;
    });
  }

  // 在当前段落块后面插入一个图片块
  insertImage(block) {
    if (!block || block.type !== 'image') return false;
    return this._mutate('insert-image', () => {
      if (!this._ensureCaret()) return false;
      const caret = this._clampCaret(this.sel.focus);
      if (!caret) return false;
      const found = this._findBlock(caret.blockId);
      if (!found) return false;
      const img = {
        id: block.id || nextId('img'),
        type: 'image',
        relId: block.relId || null,
        width: Number(block.width) || 0,
        height: Number(block.height) || 0,
        src: block.src || null,
      };
      found.arr.splice(found.index + 1, 0, img);
      return true;
    });
  }

  _newRunLike(run) {
    const out = makeRun('', {
      font: run ? run.font : null,
      size: run ? run.size : null,
      bold: run ? run.bold : false,
      italic: run ? run.italic : false,
      underline: run ? run.underline : false,
      color: run ? run.color : null,
      styleId: run ? run.styleId : null,
    });
    // 切 run 时显式关闭标记必须跟着走，否则右半段会重新继承样式里的格式。
    if (run) {
      if (run.boldOff) out.boldOff = true;
      if (run.italicOff) out.italicOff = true;
      if (run.underlineOff) out.underlineOff = true;
    }
    return out;
  }

  deleteBackward() {
    return this._mutate('delete', () => {
      const range = this._selRange();
      if (range) {
        this._deleteRangeInternal(range);
        return true;
      }
      if (!this._ensureCaret()) return false;

      let caret = this._clampCaret(this.sel.focus);
      if (!caret) return false;
      const found = this._paraBlock(caret.blockId);
      const block = found.block;
      const runs = block.runs || [];

      // 1) run 内退格
      if (caret.charIndex > 0 && runs[caret.runIndex]) {
        const run = runs[caret.runIndex];
        const t = String(run.text == null ? '' : run.text);
        const n = cpLenBefore(t, caret.charIndex);
        run.text = t.slice(0, caret.charIndex - n) + t.slice(caret.charIndex);
        caret.charIndex -= n;

        // run 空了就删掉（保底留一个空 run）
        if (run.text === '' && runs.length > 1) {
          runs.splice(caret.runIndex, 1);
          if (caret.runIndex > 0) {
            caret.runIndex -= 1;
            caret.charIndex = String(runs[caret.runIndex].text == null ? '' : runs[caret.runIndex].text).length;
          } else {
            caret.runIndex = 0;
            caret.charIndex = 0;
          }
        }
        this.sel = { anchor: { ...caret }, focus: { ...caret } };
        return true;
      }

      // 2) run 首：和上一个 run 合并
      if (caret.runIndex > 0 && runs[caret.runIndex - 1] && runs[caret.runIndex]) {
        const prev = runs[caret.runIndex - 1];
        const cur = runs[caret.runIndex];
        const prevLen = String(prev.text == null ? '' : prev.text).length;
        prev.text = String(prev.text == null ? '' : prev.text) + String(cur.text == null ? '' : cur.text);
        runs.splice(caret.runIndex, 1);
        const pos = { blockId: block.id, runIndex: caret.runIndex - 1, charIndex: prevLen };
        this.sel = { anchor: { ...pos }, focus: { ...pos } };
        return true;
      }

      // 3) 段首：和同一数组里的上一段合并
      if (found.index > 0) {
        const prevBlock = found.arr[found.index - 1];
        if (prevBlock && prevBlock.type === 'para') {
          if (!Array.isArray(prevBlock.runs)) prevBlock.runs = [];
          const insertIndex = prevBlock.runs.length;
          prevBlock.runs.push(...(block.runs || []));
          found.arr.splice(found.index, 1);
          const pos = { blockId: prevBlock.id, runIndex: Math.min(insertIndex, Math.max(0, prevBlock.runs.length - 1)), charIndex: 0 };
          this.sel = { anchor: { ...pos }, focus: { ...pos } };
          return true;
        }
      }
      return false;
    });
  }

  deleteForward() {
    return this._mutate('delete', () => {
      const range = this._selRange();
      if (range) {
        this._deleteRangeInternal(range);
        return true;
      }
      if (!this._ensureCaret()) return false;

      let caret = this._clampCaret(this.sel.focus);
      if (!caret) return false;
      const found = this._paraBlock(caret.blockId);
      const block = found.block;
      const runs = block.runs || [];

      // 1) run 内删一个字符
      if (runs[caret.runIndex]) {
        const run = runs[caret.runIndex];
        const t = String(run.text == null ? '' : run.text);
        if (caret.charIndex < t.length) {
          const n = cpLenAt(t, caret.charIndex);
          run.text = t.slice(0, caret.charIndex) + t.slice(caret.charIndex + n);
          if (run.text === '' && runs.length > 1) {
            runs.splice(caret.runIndex, 1);
            caret = this._clampCaret({ blockId: block.id, runIndex: caret.runIndex, charIndex: 0 });
          }
          this.sel = { anchor: { ...caret }, focus: { ...caret } };
          return true;
        }
      }

      // 2) run 尾：吃掉下一个 run
      if (caret.runIndex < runs.length - 1 && runs[caret.runIndex] && runs[caret.runIndex + 1]) {
        const cur = runs[caret.runIndex];
        const next = runs[caret.runIndex + 1];
        cur.text = String(cur.text == null ? '' : cur.text) + String(next.text == null ? '' : next.text);
        runs.splice(caret.runIndex + 1, 1);
        return true;
      }

      // 3) 段尾：吃掉同一数组里的下一段
      if (found.index < found.arr.length - 1) {
        const nextBlock = found.arr[found.index + 1];
        if (nextBlock && nextBlock.type === 'para') {
          const at = (block.runs || []).length;
          block.runs.push(...(nextBlock.runs || []));
          found.arr.splice(found.index + 1, 1);
          const pos = { blockId: block.id, runIndex: Math.min(at, Math.max(0, block.runs.length - 1)), charIndex: 0 };
          this.sel = { anchor: { ...pos }, focus: { ...pos } };
          return true;
        }
      }
      return false;
    });
  }

  // 删除 [start,end) 区间；调用方保证已进入 _mutate
  _deleteRangeInternal(range) {
    const { start, end } = range;
    const sf = this._paraBlock(start.blockId);
    const ef = this._paraBlock(end.blockId);
    if (!sf || !ef) return false;

    const sBlock = sf.block;
    const eBlock = ef.block;
    const sRuns = sBlock.runs || [];
    const eRuns = eBlock.runs || [];

    if (sBlock === eBlock) {
      const s = this._clampCaret(start);
      const e = this._clampCaret(end);
      if (!s || !e) return false;

      if (s.runIndex === e.runIndex) {
        const run = sRuns[s.runIndex];
        if (!run) return false;
        const t = String(run.text == null ? '' : run.text);
        run.text = t.slice(0, s.charIndex) + t.slice(e.charIndex);
        const pos = { blockId: sBlock.id, runIndex: s.runIndex, charIndex: s.charIndex };
        this.sel = { anchor: { ...pos }, focus: { ...pos } };
        return true;
      }

      const first = sRuns[s.runIndex];
      const last = sRuns[e.runIndex];
      if (!first || !last) return false;
      const ft = String(first.text == null ? '' : first.text);
      const lt = String(last.text == null ? '' : last.text);
      first.text = ft.slice(0, s.charIndex);
      last.text = lt.slice(e.charIndex);
      // 删掉中间 run
      sRuns.splice(s.runIndex + 1, e.runIndex - s.runIndex - 1);

      let pos = { blockId: sBlock.id, runIndex: s.runIndex, charIndex: s.charIndex };
      if (first.text === '' && sRuns.length > 1) {
        sRuns.splice(s.runIndex, 1);
        pos = { blockId: sBlock.id, runIndex: Math.min(s.runIndex, sRuns.length - 1), charIndex: 0 };
      } else if (last.text === '' && sRuns.length > 1) {
        sRuns.splice(s.runIndex + 1, 1);
      }
      this.sel = { anchor: { ...pos }, focus: { ...pos } };
      return true;
    }

    // 跨段：截断 start、把 end 的剩余 runs 接到 start 末尾，再删中间块和 end 块。
    const ord = this._blockOrdinalMap();
    const so = ord.has(start.blockId) ? ord.get(start.blockId) : -1;
    const eo = ord.has(end.blockId) ? ord.get(end.blockId) : -1;
    if (so < 0 || eo < 0 || so >= eo) {
      // 顺序异常时退化为只删 start 段内文本
      const pos = { blockId: sBlock.id, runIndex: sRuns.length ? sRuns.length - 1 : 0, charIndex: 0 };
      this.sel = { anchor: { ...pos }, focus: { ...pos } };
      return false;
    }

    // end 段：留下 end 之后的内容，作为要拼到 start 末尾的 run
    const endRemain = [];
    if (eRuns.length) {
      const eC = this._clampCaret(end);
      if (!eC) return false;
      const ei = Math.min(eC.runIndex, eRuns.length - 1);
      const t = String(eRuns[ei].text == null ? '' : eRuns[ei].text);
      eRuns[ei].text = t.slice(eC.charIndex);
      for (let i = ei; i < eRuns.length; i += 1) {
        const rt = String(eRuns[i].text == null ? '' : eRuns[i].text);
        if (rt !== '') endRemain.push(eRuns[i]);
      }
    }

    // start 段：从 start 位置截断到段尾
    const sCaret = this._clampCaret(start);
    if (!sCaret) return false;
    const si = sRuns.length ? Math.min(sCaret.runIndex, sRuns.length - 1) : 0;
    if (sRuns.length) {
      const t = String(sRuns[si].text == null ? '' : sRuns[si].text);
      sRuns[si].text = t.slice(0, sCaret.charIndex);
      sRuns.splice(si + 1);
    }
    // end 的剩余 runs 接到 start 末尾（保留各自格式，不压成一个 run）
    for (const run of endRemain) sRuns.push(run);

    // 删除中间所有块（含 table）和 end 块；按扁平文档顺序倒着删，表格连同单元格内容一起没
    const flat = this._flatBlocks();
    const sFlat = flat.findIndex((b) => b && b.id === sBlock.id);
    const eFlat = flat.findIndex((b) => b && b.id === eBlock.id);
    if (sFlat >= 0 && eFlat > sFlat) {
      const doomed = flat.slice(sFlat + 1, eFlat);
      for (let i = doomed.length - 1; i >= 0; i -= 1) this._removeBlockById(doomed[i].id);
    }
    this._removeBlockById(eBlock.id);

    const pos = { blockId: sBlock.id, runIndex: si, charIndex: sCaret.charIndex };
    this.sel = { anchor: { ...pos }, focus: { ...pos } };
    return true;
  }

  // =========================================================================
  // 回车拆段
  // =========================================================================

  splitParagraph() {
    return this._mutate('split', () => this._splitParagraphCore());
  }

  // splitParagraph 的无历史版本：多行粘贴时批量拆段
  _splitParagraphCore() {
    const range = this._selRange();
    if (range) this._deleteRangeInternal(range);
    if (!this._ensureCaret()) return false;

    const caret = this._clampCaret(this.sel.focus);
    if (!caret) return false;
    const found = this._paraBlock(caret.blockId);
    const block = found.block;
    const runs = block.runs || [];
    let left;
    let right;

    if (!runs.length) {
      left = [];
      right = [];
    } else {
      const ri = Math.min(caret.runIndex, runs.length - 1);
      const ci = caret.charIndex;
      const run = runs[ri];
      const t = String(run.text == null ? '' : run.text);

      if (ci > 0 && ci < t.length) {
        const rightRun = this._newRunLike(run);
        rightRun.text = t.slice(ci);
        run.text = t.slice(0, ci);
        left = runs.slice(0, ri + 1);
        right = runs.slice(ri + 1);
        right.unshift(rightRun);
      } else if (ci <= 0) {
        left = runs.slice(0, ri);
        right = runs.slice(ri);
      } else {
        left = runs.slice(0, ri + 1);
        right = runs.slice(ri + 1);
      }
  }

  const newPara = makePara(right, this._paraProps(block));
  // makePara 只管基础段落属性，行距覆盖得手动跟着分出去的新段走
  if (block.lineRule != null) newPara.lineRule = block.lineRule;
  if (block.lineValue != null) newPara.lineValue = block.lineValue;
  block.runs = left;
  found.arr.splice(found.index + 1, 0, newPara);

  const pos = { blockId: newPara.id, runIndex: 0, charIndex: 0 };
  this.sel = { anchor: { ...pos }, focus: { ...pos } };
  return true;
  }

  _paraProps(block) {
    return {
      pStyle: block.pStyle,
      align: block.align,
      indentLeft: block.indentLeft,
      indentFirst: block.indentFirst,
      numId: block.numId,
      ilvl: block.ilvl,
    };
  }

  // =========================================================================
  // 光标移动
  // =========================================================================

  moveCaret(dir, extend = false) {
    dir = String(dir || '').toLowerCase();
    if (!this.sel && !this._ensureCaret()) return false;

    // 有选区且不带 shift：方向键先折叠选区
    const range = this._selRange();
    if (range && !extend) {
      const collapse = (dir === 'left' || dir === 'up') ? range.start : range.end;
      this.sel = { anchor: { ...collapse }, focus: { ...collapse } };
      this.blinkOn = true;
      this._drawOverlays();
      this._syncTextarea();
      return true;
    }

    const ord = this.moveCaret._dirMap || (this.moveCaret._dirMap = {
      left: 'h', right: 'h', up: 'v', down: 'v',
    });
    const kind = ord[dir];
    if (!kind) return false;

    const from = this.sel ? this.sel.focus : null;
    if (!from) return false;
    const next = kind === 'h' ? this._horizontalTarget(from, dir) : this._verticalTarget(from, dir);
    if (!next) return false;

    if (extend) this.sel.focus = next;
    else this.sel = { anchor: { ...next }, focus: { ...next } };

    this.blinkOn = true;
    this._drawOverlays();
    this._syncTextarea();
    return true;
  }

  _horizontalTarget(from, dir) {
    const caret = this._clampCaret(from);
    if (!caret) return null;
    const found = this._paraBlock(caret.blockId);
    const runs = found.block.runs || [];

    if (dir === 'left') {
      if (caret.charIndex > 0) {
        const t = String(runs[caret.runIndex].text == null ? '' : runs[caret.runIndex].text);
        return { blockId: caret.blockId, runIndex: caret.runIndex, charIndex: caret.charIndex - cpLenBefore(t, caret.charIndex) };
      }
      if (caret.runIndex > 0) {
        const t = String(runs[caret.runIndex - 1].text == null ? '' : runs[caret.runIndex - 1].text);
        return { blockId: caret.blockId, runIndex: caret.runIndex - 1, charIndex: t.length };
      }
      const list = this._blockList();
      const idx = list.findIndex((b) => b.id === caret.blockId);
      if (idx > 0) {
        const prev = list[idx - 1];
        const pruns = prev.runs || [];
        if (!pruns.length) return { blockId: prev.id, runIndex: 0, charIndex: 0 };
        const t = String(pruns[pruns.length - 1].text == null ? '' : pruns[pruns.length - 1].text);
        return { blockId: prev.id, runIndex: pruns.length - 1, charIndex: t.length };
      }
      return null;
    }

    // right
    const run = runs[caret.runIndex];
    const t = run ? String(run.text == null ? '' : run.text) : '';
    if (caret.charIndex < t.length) {
      return { blockId: caret.blockId, runIndex: caret.runIndex, charIndex: caret.charIndex + cpLenAt(t, caret.charIndex) };
    }
    if (caret.runIndex < runs.length - 1) {
      return { blockId: caret.blockId, runIndex: caret.runIndex + 1, charIndex: 0 };
    }
    const list = this._blockList();
    const idx = list.findIndex((b) => b.id === caret.blockId);
    if (idx >= 0 && idx < list.length - 1) {
      return { blockId: list[idx + 1].id, runIndex: 0, charIndex: 0 };
    }
    return null;
  }

  _blockItems(blockId) {
    const out = [];
    const pages = (this.layout && this.layout.pages) || [];
    for (let p = 0; p < pages.length; p += 1) {
      const oy = this._pageOffsetY(p);
      for (const it of pages[p].items || []) {
        if (it && it.kind === 'text' && !it.prefix && it.blockId === blockId) out.push({ it, oy });
      }
    }
    return out;
  }

  _verticalTarget(from, dir) {
    const caret = this._clampCaret(from);
    if (!caret) return null;
    const entries = this._blockItems(caret.blockId);
    if (!entries.length) {
      // 空段落：退化成水平移动
      return this._horizontalTarget(from, dir === 'up' ? 'left' : 'right');
    }

    // 按“画布坐标 y”归行（item.y 是页内坐标，要加页偏移）
    const lines = [];
    for (const entry of entries) {
      const it = entry.it;
      const ly = entry.oy + (it.y || 0);
      let line = lines.find((l) => Math.abs(l.y - ly) < 0.5);
      if (!line) { line = { y: ly, h: it.h || 0, items: [] }; lines.push(line); }
      line.items.push(entry);
      if ((it.h || 0) > line.h) line.h = it.h;
    }
    lines.sort((a, b) => a.y - b.y);
    for (const line of lines) line.items.sort((a, b) => (a.it.x || 0) - (b.it.x || 0));

    // 当前光标属于哪一行
    let curLine = -1;
    let curEntry = null;
    outer: for (let li = 0; li < lines.length; li += 1) {
      for (const entry of lines[li].items) {
        const it = entry.it;
        if (it.runIndex === caret.runIndex
          && caret.charIndex >= it.charStart && caret.charIndex <= it.charEnd) {
          curLine = li;
          curEntry = entry;
          break outer;
        }
      }
    }
    if (curLine < 0) {
      curLine = 0;
      curEntry = lines[0].items[0];
    }

    const targetLine = curLine + (dir === 'up' ? -1 : 1);
    if (targetLine < 0 || targetLine >= lines.length) return null;

    // 当前 x（相对本行文字起点）
    const curIt = curEntry.it;
    const curX = (curIt.x || 0)
      + this._measure(curIt.text.slice(0, Math.max(0, caret.charIndex - curIt.charStart)), curIt.fontSpec);

    // 在目标行里找最接近 x 的字符边界
    let best = null;
    for (const entry of lines[targetLine].items) {
      const it = entry.it;
      const ix = it.x || 0;
      const iw = it.w != null ? it.w : this._measure(it.text, it.fontSpec);
      const rel = clamp(curX - ix, 0, iw);
      const local = this._binaryCharIn(it, rel);
      const dist = Math.abs(ix + this._measure(it.text.slice(0, local), it.fontSpec) - curX);
      if (!best || dist < best.dist) best = { it, local, dist };
      if (curX >= ix - 0.5 && curX <= ix + iw + 0.5) break;
    }
    if (!best) return null;

    return {
      blockId: best.it.blockId,
      runIndex: best.it.runIndex,
      charIndex: clamp(best.it.charStart + best.local, best.it.charStart, best.it.charEnd),
    };
  }

  // =========================================================================
  // 命中测试
  // =========================================================================

  _measure(text, fontSpec) {
    const s = String(text == null ? '' : text);
    if (!s) return 0;
    if (this.measureFn) {
      try {
        const w = this.measureFn(s, fontSpec);
        if (Number.isFinite(w)) return w;
      } catch { /* fall through */ }
    }
    if (!this._measureCtx) {
      try { this._measureCtx = this.canvas.getContext('2d'); } catch { this._measureCtx = null; }
    }
    const ctx = this._measureCtx;
    if (ctx && typeof ctx.measureText === 'function') {
      try {
        ctx.font = fontSpecToCss(fontSpec || {});
        const w = ctx.measureText(s).width;
        if (Number.isFinite(w)) return w;
      } catch { /* fall through */ }
    }
    const size = (fontSpec && fontSpec.size) || 12;
    let w = 0;
    for (const ch of s) w += ch === ' ' ? size * 0.25 : size * (ch.charCodeAt(0) < 128 ? 0.5 : 1);
    return w;
  }

  _binaryCharIn(item, relX) {
    const text = String(item.text == null ? '' : item.text);
    if (!text) return 0;
    let lo = 0;
    let hi = text.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      const w = this._measure(text.slice(0, mid), item.fontSpec);
      if (w < relX) lo = mid + 1;
      else hi = mid;
    }
    // lo 是第一个右边界 >= relX 的位置，比较 lo-1 和 lo 谁更近。
    // lo === text.length 时也必须比较，否则短 run 的最后四分之一会整段跳到行末。
    if (lo <= 0) return 0;
    const wPrev = this._measure(text.slice(0, lo - 1), item.fontSpec);
    const wHere = this._measure(text.slice(0, lo), item.fontSpec);
    return Math.abs(relX - wPrev) <= Math.abs(wHere - relX) ? lo - 1 : lo;
  }

  hitTest(clientX, clientY) {
    if (!this.layout || !Array.isArray(this.layout.pages)) return null;
    if (!this.canvas || typeof this.canvas.getBoundingClientRect !== 'function') return null;

    const { x, y, layoutW, layoutH } = this._clientToLayout(clientX, clientY);
    if (!Number.isFinite(x) || !Number.isFinite(y)) return null;
    // 画布外面（含侧栏、工具栏）一律不吸附，返回 null
    if (x < -2 || y < -2 || x > layoutW + 2 || y > layoutH + 2) return null;

    // 顺序：字形精确命中 → 空段落/段后空白 → 最近行（含行末吸附）
    return this._hitTextAt(x, y)
      || this._hitParagraphBlank(x, y)
      || this._hitNearestLine(x, y);
  }

  // 客户端坐标 → 布局坐标。
  // 正常情况 canvas CSS 尺寸 = backing store/dpr = 布局尺寸 × zoom，直接除 zoom。
  // 但 relayout 会重设 canvas.width/height，CSS 尺寸可能还是旧的；这时用实际 rect 反推。
  _clientToLayout(clientX, clientY) {
    const rect = this.canvas.getBoundingClientRect();
    const layoutW = this._layoutWidth();
    const layoutH = this._totalLayoutHeight();
    const zoom = this.zoom || 1;
    const dpr = this.dpr > 0 ? this.dpr : 1;
    const backingW = (this.canvas.width || 0) / dpr;
    const backingH = (this.canvas.height || 0) / dpr;

    const fittedX = backingW > 0 && rect.width > 0 && Math.abs(backingW - rect.width) <= 1.5;
    const fittedY = backingH > 0 && rect.height > 0 && Math.abs(backingH - rect.height) <= 1.5;
    const sx = fittedX ? 1 / zoom : (rect.width > 0 ? layoutW / rect.width : 1 / zoom);
    const sy = fittedY ? 1 / zoom : (rect.height > 0 ? layoutH / rect.height : 1 / zoom);
    return {
      x: (clientX - rect.left) * sx,
      y: (clientY - rect.top) * sy,
      layoutW,
      layoutH,
    };
  }

  _hitTextAt(x, y) {
    const pages = this.layout.pages;
    for (let p = pages.length - 1; p >= 0; p -= 1) {
      const page = pages[p];
      if (!page) continue;
      const oy = this._pageOffsetY(p);
      const localY = y - oy;
      if (localY < 0 || localY > (page.h || 0)) continue;

      const items = page.items || [];
      for (let i = items.length - 1; i >= 0; i -= 1) {
        const it = items[i];
        if (!it || it.kind !== 'text' || it.prefix) continue;
        const iw = it.w != null ? it.w : this._measure(it.text, it.fontSpec);
        if (x < (it.x || 0) - 0.5 || x > (it.x || 0) + iw + 0.5) continue;
        if (localY < (it.y || 0) - 0.5 || localY > (it.y || 0) + (it.h || 0) + 0.5) continue;

        const rel = clamp(x - (it.x || 0), 0, iw);
        const local = this._binaryCharIn(it, rel);
        return {
          blockId: it.blockId,
          runIndex: it.runIndex,
          charIndex: clamp(it.charStart + local, it.charStart, it.charEnd),
        };
      }
    }
    return null;
  }

  // 点空白时吸附到最近一行：行末右侧 → 行末；行间空隙 → 最近的一行。
  // 按画布坐标跨页统一找最近行，不能先选页再选行（页间距两侧空白不一定对称）。
  _hitNearestLine(x, y) {
    const lines = this._textLines();
    if (!lines.length) return null;

    let line = null;
    let best = Infinity;
    for (const l of lines) {
      const d = y < l.top ? l.top - y : (y > l.bottom ? y - l.bottom : 0);
      if (d < best - 1e-6 || (Math.abs(d - best) <= 1e-6 && line && l.top > line.top)) {
        best = d;
        line = l;
      }
    }
    if (!line) return null;

    // 点在本段最后一行下方：落到段末，而不是按 x 插到这一行中间
    if (line.blockId && y > line.bottom + 0.5 && this._isLastLineOfBlock(line)) {
      const end = this._blockEndCaret(line.blockId);
      if (end) return end;
    }
    return this._caretInLine(line, x);
  }

  // 把所有页的 text item 归成行，坐标换成画布坐标（含页偏移）
  _textLines() {
    const pages = (this.layout && this.layout.pages) || [];
    const lines = [];
    const byKey = new Map();
    for (let p = 0; p < pages.length; p += 1) {
      const page = pages[p];
      if (!page) continue;
      const oy = this._pageOffsetY(p);
      for (const it of page.items || []) {
        if (!it || it.kind !== 'text' || it.prefix || !it.text) continue;
        const top = oy + (it.y || 0);
        const key = `${p}:${top.toFixed(2)}`;
        let line = byKey.get(key);
        if (!line) {
          line = {
            pageIndex: p,
            top,
            bottom: top + (it.h || 0),
            blockId: it.blockId,
            items: [],
          };
          byKey.set(key, line);
          lines.push(line);
        }
        line.bottom = Math.max(line.bottom, top + (it.h || 0));
        if (line.blockId !== it.blockId) line.blockId = null;
        line.items.push({
          it,
          iw: it.w != null ? it.w : this._measure(it.text, it.fontSpec),
        });
      }
    }
    for (const line of lines) {
      line.items.sort((a, b) => (a.it.x || 0) - (b.it.x || 0));
    }
    return lines;
  }

  // 在一行里按 x 找光标：精确 item → 行末 → item 间空隙按最近边界
  _caretInLine(line, x) {
    // 编号前缀不是正文，光标绝不能落进去
    const items = ((line && line.items) || []).filter((e) => e && e.it && !e.it.prefix);
    if (!items.length) return null;
    const first = items[0];
    const last = items[items.length - 1];

    if (x <= (first.it.x || 0)) return this._caretOf(first.it, first.it.charStart);

    for (let i = 0; i < items.length; i += 1) {
      const cur = items[i];
      const ix = cur.it.x || 0;
      const right = ix + cur.iw;
      if (x >= ix - 0.5 && x <= right + 0.5) {
        const local = this._binaryCharIn(cur.it, clamp(x - ix, 0, cur.iw));
        return this._caretOf(cur.it, cur.it.charStart + local);
      }
      if (x < ix) {
        const prev = items[i - 1];
        const prevRight = (prev.it.x || 0) + prev.iw;
        return (x - prevRight <= ix - x)
          ? this._caretOf(prev.it, prev.it.charEnd)
          : this._caretOf(cur.it, cur.it.charStart);
      }
    }
    return this._caretOf(last.it, last.it.charEnd);
  }

  _caretOf(it, charIndex) {
    return {
      blockId: it.blockId,
      runIndex: it.runIndex,
      charIndex: clamp(charIndex, it.charStart, it.charEnd),
    };
  }

  // 段落矩形内、但没落在字形上：空段落 → 段首；最后一行下方 → 段末
  _hitParagraphBlank(x, y) {
    const blockMap = (this.layout && this.layout.blockMap) || {};
    const pages = (this.layout && this.layout.pages) || [];
    for (const blockId of Object.keys(blockMap)) {
      const bm = blockMap[blockId];
      if (!bm) continue;
      const pageIndex = bm.pageIndex || 0;
      const page = pages[pageIndex];
      if (!page) continue;

      const oy = this._pageOffsetY(pageIndex);
      const top = oy + (bm.y || 0);
      const bottom = top + (bm.h || 0);
      if (bottom <= top) continue;
      if (y < top - 0.5 || y > bottom + 0.5) continue;
      if (x < (bm.x || 0) - 0.5 || x > (bm.x || 0) + (bm.w || 0) + 0.5) continue;
      if (!this._paraBlock(blockId)) continue;

      const items = (page.items || []).filter((it) => it && it.kind === 'text'
        && !it.prefix && it.blockId === blockId && it.text);
      if (!items.length) return this._blockStartCaret(blockId);

      let continues = false;
      for (let p = pageIndex + 1; p < pages.length && !continues; p += 1) {
        continues = ((pages[p] && pages[p].items) || []).some((it) =>
          it && it.kind === 'text' && !it.prefix && it.blockId === blockId && it.text);
      }
      if (continues) continue;

      let lastBottom = -Infinity;
      for (const it of items) {
        lastBottom = Math.max(lastBottom, oy + (it.y || 0) + (it.h || 0));
      }
      if (y > lastBottom + 0.5) {
        // 只有点在最后一行文字右侧的空白，才算"到段末"；
        // 靠左点应交给最近行吸附，落到那一行的行首（Word 的手感）。
        const sorted = items.slice().sort((a, b) => (a.x || 0) - (b.x || 0));
        const lastItem = sorted[sorted.length - 1];
        const lastRight = (lastItem.x || 0) + (lastItem.w != null
          ? lastItem.w : this._measure(lastItem.text, lastItem.fontSpec));
        if (x >= lastRight - 2) return this._blockEndCaret(blockId);
        return null;
      }
    }
    return null;
  }

  _isLastLineOfBlock(line) {
    if (!line || !line.blockId) return false;
    const entries = this._blockItems(line.blockId);
    if (!entries.length) return false;
    let maxBottom = -Infinity;
    for (const entry of entries) {
      maxBottom = Math.max(maxBottom,
        entry.oy + (entry.it.y || 0) + (entry.it.h || 0));
    }
    return line.bottom >= maxBottom - 0.5;
  }

  _blockStartCaret(blockId) {
    const para = this._paraBlock(blockId);
    if (!para) return null;
    return { blockId, runIndex: 0, charIndex: 0 };
  }

  _blockEndCaret(blockId) {
    const para = this._paraBlock(blockId);
    if (!para) return null;
    const runs = para.block.runs || [];
    if (!runs.length) return { blockId, runIndex: 0, charIndex: 0 };
    const runIndex = runs.length - 1;
    const text = runs[runIndex].text == null ? '' : String(runs[runIndex].text);
    return { blockId, runIndex, charIndex: text.length };
  }

  // 页面在画布 layout 坐标系里的纵向偏移（布局 px，不含 zoom）
  _pageOffsetY(index) {
    const pages = (this.layout && this.layout.pages) || [];
    let y = 0;
    for (let i = 0; i < index && i < pages.length; i += 1) {
      y += (pages[i].h || 0) + this.pageGap;
    }
    return y;
  }

  _layoutWidth() {
    const pages = (this.layout && this.layout.pages) || [];
    let w = 0;
    for (const p of pages) w = Math.max(w, p.w || 0);
    return w || 1;
  }

  _totalLayoutHeight() {
    const pages = (this.layout && this.layout.pages) || [];
    if (!pages.length) return 1;
    let h = 0;
    for (let i = 0; i < pages.length; i += 1) {
      h += pages[i].h || 0;
      if (i > 0) h += this.pageGap;
    }
    return h || 1;
  }

  // =========================================================================
  // DOM：overlay + hidden textarea + 事件
  // =========================================================================

  _setupDom() {
    if (typeof document === 'undefined') return;

    // 滚动容器：canvas 现在在 .doc-stage 里，textarea 要挂在真正滚动的祖先上
    const scrollHost = this._scrollHost
      || (this.canvas && typeof this.canvas.closest === 'function'
        && this.canvas.closest('.canvas-wrap'))
      || this.canvas.parentElement;
    this._scrollHost = scrollHost || null;
    if (scrollHost) {
      try {
        const cs = (typeof getComputedStyle === 'function') ? getComputedStyle(scrollHost) : null;
        if (!cs || cs.position === 'static') scrollHost.style.position = 'relative';
      } catch { /* ignore */ }
    }

    // 1) overlay canvas：固定覆盖滚动视口，不随内容滚动。
    //    尺寸只和视口有关，不再是"整篇高度"的超高画布。
    const overlay = document.createElement('canvas');
    overlay.className = 'editor-overlay';
    overlay.style.cssText = 'position:fixed;pointer-events:none;left:0;top:0;z-index:5;';
    const overlayHost = (document.body && typeof document.body.appendChild === 'function')
      ? document.body : scrollHost;
    (overlayHost || this.canvas.parentElement).appendChild(overlay);
    this._overlay = overlay;

    // 内容在滚，光标/选区是固定层：滚动时重画
    if (scrollHost) {
      this._listen(scrollHost, 'scroll', () => this._scheduleOverlay(), { passive: true });
    }

    // 2) 隐藏 textarea 接键盘和 IME（必须保持可聚焦，不能用 display:none）
    const ta = document.createElement('textarea');
    ta.className = 'editor-ime';
    ta.setAttribute('autocomplete', 'off');
    ta.setAttribute('autocorrect', 'off');
    ta.setAttribute('autocapitalize', 'off');
    ta.setAttribute('spellcheck', 'false');
    ta.setAttribute('aria-label', '文档编辑输入');
    ta.style.cssText = [
      'position:absolute', 'left:0', 'top:0', 'width:1px', 'height:1em',
      'padding:0', 'margin:0', 'border:0', 'outline:none', 'resize:none',
      'overflow:hidden', 'opacity:0', 'background:transparent', 'color:transparent',
      'caret-color:transparent', 'z-index:10', 'white-space:pre', 'word-break:normal',
      'pointer-events:none',
    ].join(';');
    const taHost = (scrollHost && typeof scrollHost.appendChild === 'function')
      ? scrollHost : document.body;
    taHost.appendChild(ta);
    this._textarea = ta;

    this._listen(ta, 'compositionstart', (e) => this._onCompositionStart(e));
    this._listen(ta, 'compositionupdate', (e) => this._onCompositionUpdate(e));
    this._listen(ta, 'compositionend', (e) => this._onCompositionEnd(e));
    this._listen(ta, 'keydown', (e) => this._onKeyDown(e));
    this._listen(ta, 'input', (e) => this._onInput(e));
    this._listen(ta, 'paste', (e) => this._onPaste(e));
    this._listen(ta, 'focus', () => {
      this.focused = true;
      this.blinkOn = true;
      this._drawOverlays();
      this._syncTextarea();
    });
    this._listen(ta, 'blur', () => {
      this.focused = false;
      this.blinkOn = true;   // 必须重置，否则失焦恰逢"灭"相位时光标永久消失
      this._resetComposition(); // 失焦=本次组字作废，否则 composing 会永久 true
      this._drawOverlays();
    });

    this._listen(this.canvas, 'mousedown', (e) => this._onMouseDown(e));

    // 画布外（padding / 侧栏 / 工具栏空白）也要把焦点钉在 textarea
    if (typeof document !== 'undefined' && document.addEventListener) {
      this._listen(document, 'mousedown', (e) => this._onDocMouseDown(e), true);
      this._listen(document, 'visibilitychange', () => {
        if (document.visibilityState === 'hidden') this._resetComposition();
      });
    }

    // 拖拽选择：必须绑 window，鼠标拖出画布后还要继续跟随
    if (typeof window !== 'undefined' && window.addEventListener) {
      this._listen(window, 'mousemove', (e) => this._onMouseMove(e));
      this._listen(window, 'mouseup', (e) => this._onMouseUp(e));
      this._listen(window, 'resize', () => {
        this._drawOverlays();
        this._syncTextarea();   // 画布 margin:auto 重新居中后，textarea 必须跟着挪
      });
    }

    if (typeof ResizeObserver !== 'undefined' && this.canvas) {
      try {
        this._resizeObserver = new ResizeObserver(() => {
          this._drawOverlays();
          this._syncTextarea();
        });
        this._resizeObserver.observe(this.canvas);
        if (scrollHost && scrollHost !== this.canvas) this._resizeObserver.observe(scrollHost);
      } catch { /* ignore */ }
    }

    if (this._blinkTimer == null) {
      this._blinkTimer = setInterval(() => {
        if (!this.focused) return;
        this.blinkOn = !this.blinkOn;
        this._drawOverlays();
      }, 530);
    }
  }

  _listen(target, type, fn, options) {
    if (!target || typeof target.addEventListener !== 'function') return;
    target.addEventListener(type, fn, options);
    this._boundHandlers.push([target, type, fn, options]);
  }

  focus() {
    const ta = this._textarea;
    if (!ta) return false;
    try { ta.focus({ preventScroll: true }); }
    catch { try { ta.focus(); } catch { return false; } }
    return true;
  }

  _resetComposition() {
    this.composing = false;
    this._compositionActive = false;
    this.preedit = '';
    this._lastCommittedText = '';
    this._lastCommittedAt = 0;
    if (this._textarea) this._textarea.value = '';
  }

  // 画布外点击：把焦点拿回来；但控件和原生滚动条要放行
  _onDocMouseDown(e) {
    const ta = this._textarea;
    if (!ta || this.destroyed || !e) return;
    if (e.button != null && e.button !== 0) return;   // 中键自动滚动 / 右键菜单放行
    const t = e.target;
    if (!t || t === ta) return;

    // 控件自己要焦点；按钮由 app 的全局 mousedown 负责还焦点
    if (t.closest && t.closest('input, select, textarea, button, a, label, summary, [contenteditable="true"]')) {
      return;
    }

    // 原生滚动条：绝不能 preventDefault，否则拖不动；松手后再还焦点
    const wrap = this._scrollHost || this.canvas.parentElement;
    if (wrap && t === wrap) {
      const r = wrap.getBoundingClientRect();
      const BAND = 16;
      const hasV = (wrap.scrollHeight || 0) > (wrap.clientHeight || 0);
      const hasH = (wrap.scrollWidth || 0) > (wrap.clientWidth || 0);
      const inV = hasV && e.clientX >= r.left + wrap.clientWidth - BAND;
      const inH = hasH && e.clientY >= r.top + wrap.clientHeight - BAND;
      if (inV || inH) { this._focusOnMouseUp = true; return; }
    }

    this.focus();
    e.preventDefault();
    this.blinkOn = true;
    this._drawOverlays();
  }

  // 视觉行的行首/行尾（不是 run 边界）
  _lineBoundaryPos(caret, side) {
    const entries = this._blockItems(caret.blockId);
    if (!entries.length) {
      const found = this._paraBlock(caret.blockId);
      const runs = (found && found.block.runs) || [];
      const ri = side === 'start' ? 0 : Math.max(0, runs.length - 1);
      const text = runs[ri] ? String(runs[ri].text == null ? '' : runs[ri].text) : '';
      return { blockId: caret.blockId, runIndex: ri, charIndex: side === 'start' ? 0 : text.length };
    }

    const lines = [];
    for (const entry of entries) {
      const it = entry.it;
      const y = entry.oy + (it.y || 0);
      let line = lines.find((l) => Math.abs(l.y - y) < 0.5);
      if (!line) { line = { y, items: [] }; lines.push(line); }
      line.items.push(it);
    }
    lines.sort((a, b) => a.y - b.y);
    for (const line of lines) line.items.sort((a, b) => (a.x || 0) - (b.x || 0));

    let line = lines.find((l) => l.items.some((it) => it.runIndex === caret.runIndex
      && caret.charIndex >= it.charStart && caret.charIndex <= it.charEnd));
    if (!line) line = lines[0];
    const it = side === 'start' ? line.items[0] : line.items[line.items.length - 1];
    return {
      blockId: caret.blockId,
      runIndex: it.runIndex,
      charIndex: side === 'start' ? it.charStart : it.charEnd,
    };
  }

  _onMouseDown(e) {
    if (!e || (e.button != null && e.button !== 0)) return; // 只认左键，右键别抢上下文菜单
    // 先 preventDefault 再 focus：阻止浏览器把焦点从隐藏 textarea 挪回 body
    e.preventDefault();
    if (this._textarea) {
      try { this._textarea.focus({ preventScroll: true }); } catch { /* ignore */ }
    }

    const hit = this.hitTest(e.clientX, e.clientY);
    if (!hit) {
      // 点在画布外/页间空白：不开始拖拽，保留原选区
      this._endDrag(false);
      this._drawOverlays();
      return;
    }

    const clicks = Number(e.detail) || 1;

    // 三击：选中整段
    if (clicks >= 3) {
      this._endDrag(false);
      const found = this._paraBlock(hit.blockId);
      if (found) {
        const runs = found.block.runs || [];
        const last = runs.length ? runs.length - 1 : 0;
        const lastLen = runs.length
          ? String(runs[last].text == null ? '' : runs[last].text).length : 0;
        this.sel = {
          anchor: { blockId: hit.blockId, runIndex: 0, charIndex: 0 },
          focus: { blockId: hit.blockId, runIndex: last, charIndex: lastLen },
        };
      } else {
        this.sel = { anchor: { ...hit }, focus: { ...hit } };
      }
      this.blinkOn = true;
      this.pendingFormat = null;
      this._drawOverlays(); this._syncTextarea(); this._notifyFormat();
      return;
    }

    // 双击：选词
    if (clicks === 2) {
      this._endDrag(false);
      const range = this._wordRangeAt(hit);
      if (range) this.sel = { anchor: { ...range.start }, focus: { ...range.end } };
      else this.sel = { anchor: { ...hit }, focus: { ...hit } };
      this.blinkOn = true;
      this.pendingFormat = null;
      this._drawOverlays(); this._syncTextarea(); this._notifyFormat();
      return;
    }

    // 单击 / shift+单击：anchor 落点，focus 同步，进入拖拽
    if (e.shiftKey && this.sel) {
      this.sel.focus = { ...hit };
    } else {
      this.sel = { anchor: { ...hit }, focus: { ...hit } };
    }
    this._stopAutoScroll();
    this.dragging = true;
    this._dragMoved = false;
    this._dragStartX = e.clientX;
    this._dragStartY = e.clientY;
    this._dragClientX = e.clientX;
    this._dragClientY = e.clientY;
    this.blinkOn = true;
    this.pendingFormat = null;
    this._drawOverlays();
    this._syncTextarea();
    this._notifyFormat();
  }

  _onMouseMove(e) {
    if (!this.dragging) return;
    // 在浏览器窗口外松手收不到 mouseup，用 buttons 兜底收尾
    if ((e.buttons & 1) === 0) { this._endDrag(true); return; }

    const dx = e.clientX - this._dragStartX;
    const dy = e.clientY - this._dragStartY;
    this._dragClientX = e.clientX;
    this._dragClientY = e.clientY;

    if (!this._dragMoved && dx * dx + dy * dy < 9) return; // 3px 死区
    this._dragMoved = true;

    this._autoScrollNearEdge(e.clientY);
    this._extendSelectionFromDrag();
    e.preventDefault();
  }

  // 拖拽 / 自动滚动的唯一 focus 更新入口；命中不到就保持上一次
  _extendSelectionFromDrag() {
    if (!this.dragging || !this.sel) return;
    const hit = this.hitTest(this._dragClientX, this._dragClientY);
    if (!hit) return;
    const f = this.sel.focus;
    if (f && f.blockId === hit.blockId && f.runIndex === hit.runIndex
      && f.charIndex === hit.charIndex) return;
    this.sel.focus = hit;
    this.blinkOn = true;
    this._drawOverlays();
    this._syncTextarea();
    this._notifyFormat();
  }

  _onMouseUp(e) {
    if (e && e.button != null && e.button !== 0) return; // 右键抬起不结束左键拖拽
    this._endDrag(true);
    if (this._focusOnMouseUp) {
      this._focusOnMouseUp = false;
      this.focus();
    }
  }

  _endDrag(restoreFocus = true) {
    const wasDragging = this.dragging;
    this.dragging = false;
    this._dragMoved = false;
    this._stopAutoScroll();
    if (wasDragging && restoreFocus && this._textarea && !this.focused) {
      try { this._textarea.focus({ preventScroll: true }); } catch { /* ignore */ }
    }
  }

  _autoScrollNearEdge(clientY) {
    let wrap = null;
    try { wrap = this.canvas.closest ? this.canvas.closest('.canvas-wrap') : null; } catch { /* ignore */ }
    if (!wrap) wrap = this.canvas.parentElement;
    if (!wrap) return;

    const r = wrap.getBoundingClientRect();
    const EDGE = 48;
    let dir = 0;
    if (clientY < r.top + EDGE) dir = -1;
    else if (clientY > r.bottom - EDGE) dir = 1;

    if (!dir) { this._stopAutoScroll(); return; }
    this._scrollDir = dir;
    if (this._scrollTimer != null) return;

    const maxTop = () => Math.max(0, (wrap.scrollHeight || 0) - (wrap.clientHeight || 0));
    const step = () => {
      this._scrollTimer = null;
      if (!this.dragging || !this._scrollDir) return;
      if (typeof requestAnimationFrame !== 'function') return;

      const before = wrap.scrollTop || 0;
      const next = clamp(before + this._scrollDir * 14, 0, maxTop());
      if (next === before) { this._scrollDir = 0; return; } // 到顶/到底，停

      wrap.scrollTop = next;
      // 关键：内容滚到指针底下了，必须重新 hitTest，否则只是画面在滚、focus 不动
      this._extendSelectionFromDrag();
      this._scrollTimer = requestAnimationFrame(step);
    };
    this._scrollTimer = requestAnimationFrame(step);
  }

  _stopAutoScroll() {
    this._scrollDir = 0;
    if (this._scrollTimer != null && typeof cancelAnimationFrame === 'function') {
      try { cancelAnimationFrame(this._scrollTimer); } catch { /* ignore */ }
    }
    this._scrollTimer = null;
  }

  // 段落所有 run 拼成一条串，offsets[ri] = 第 ri 个 run 在串里的起点
  _paraTextInfo(blockId) {
    const found = this._paraBlock(blockId);
    if (!found) return null;
    const runs = found.block.runs || [];
    const offsets = [];
    let text = '';
    for (let ri = 0; ri < runs.length; ri += 1) {
      offsets.push(text.length);
      text += String(runs[ri].text == null ? '' : runs[ri].text);
    }
    return { block: found.block, runs, offsets, text };
  }

  _posToGlobal(info, pos) {
    if (!info || !info.runs.length) return 0;
    const ri = clamp(pos.runIndex, 0, info.runs.length - 1);
    const len = String(info.runs[ri].text == null ? '' : info.runs[ri].text).length;
    return (info.offsets[ri] || 0) + clamp(pos.charIndex, 0, len);
  }

  _globalToPos(info, g) {
    const { block, runs, offsets, text } = info;
    if (!runs.length) return { blockId: block.id, runIndex: 0, charIndex: 0 };
    const gi = clamp(g, 0, text.length);
    for (let ri = 0; ri < runs.length; ri += 1) {
      const len = String(runs[ri].text == null ? '' : runs[ri].text).length;
      const start = offsets[ri];
      if (gi < start + len || ri === runs.length - 1) {
        return { blockId: block.id, runIndex: ri, charIndex: clamp(gi - start, 0, len) };
      }
    }
    const ri = runs.length - 1;
    return {
      blockId: block.id,
      runIndex: ri,
      charIndex: String(runs[ri].text == null ? '' : runs[ri].text).length,
    };
  }

  // 双击选词：连续汉字 / 连续字母数字串，标点与空白断开；跨 run 也成立
  _wordRangeAt(pos) {
    const info = this._paraTextInfo(pos.blockId);
    if (!info || !info.text) return null;
    const text = info.text;

    const HAN = /\p{Script=Han}/u;
    const WORD = /[\p{L}\p{N}_]/u;
    const SPACE = /\s/u;
    // 0=段外 1=空白 2=汉字 3=字母数字 4=标点
    const klass = (i) => {
      if (i < 0 || i >= text.length) return 0;
      const ch = text[i];
      if (SPACE.test(ch)) return 1;
      if (HAN.test(ch)) return 2;
      if (WORD.test(ch)) return 3;
      return 4;
    };

    let i = clamp(this._posToGlobal(info, pos), 0, text.length);
    let k = klass(i);
    // 点在词尾右边界/空白/段尾时退回左边字符，双击词尾也能选中词
    if (k === 0 || k === 1) {
      const pk = klass(i - 1);
      if (pk >= 2) { i -= 1; k = pk; }
    }
    if (k < 2) return null;

    let s = i;
    let e = i + 1;
    while (klass(s - 1) === k) s -= 1;
    while (klass(e) === k) e += 1;
    return { start: this._globalToPos(info, s), end: this._globalToPos(info, e) };
  }

  _onKeyDown(e) {
    if (!e) return;
    // 内部组字标志也必须算：浏览器失配时 keydown 可能报 isComposing=false
    if (this.composing || this._compositionActive || e.isComposing || e.keyCode === 229) return;

    // 新的真实按键：后面来的 input 不再当成 composition 补发
    this._lastCommittedText = '';
    this._lastCommittedAt = 0;

    const key = e.key;
    const mod = e.ctrlKey || e.metaKey;
    const shift = !!e.shiftKey;

    if (mod && (key === 'z' || key === 'Z')) {
      e.preventDefault();
      if (shift) this.redo(); else this.undo();
      return;
    }
    if (mod && (key === 'y' || key === 'Y')) {
      e.preventDefault();
      this.redo();
      return;
    }
    if (mod && (key === 'c' || key === 'C')) {
      if (this._selRange()) {
        e.preventDefault();
        this.copySelection();
      }
      return;
    }
    if (mod && (key === 'x' || key === 'X')) {
      if (this._selRange()) {
        e.preventDefault();
        this.cutSelection();
      }
      return;
    }
    if (mod && (key === 'a' || key === 'A')) {
      e.preventDefault();
      this.selectAll();
      return;
    }
    if (mod && (key === 'b' || key === 'B')) {
      e.preventDefault();
      this.applyFormat({ bold: !this.getFormatState().bold });
      return;
    }
    if (mod && (key === 'i' || key === 'I')) {
      e.preventDefault();
      this.applyFormat({ italic: !this.getFormatState().italic });
      return;
    }
    if (mod && (key === 'u' || key === 'U')) {
      e.preventDefault();
      this.applyFormat({ underline: !this.getFormatState().underline });
      return;
    }
    if (mod && (key === 'Backspace' || key === 'Delete')) {
      e.preventDefault();
      // 模型还没有词级删除；至少别落回浏览器默认（textarea 是空的，等于没反应）
      if (key === 'Backspace') this.deleteBackward();
      else this.deleteForward();
      return;
    }
    if (mod && key === 'Home') {
      e.preventDefault();
      const first = this._firstPara();
      if (first) {
        this.sel = { anchor: { ...first }, focus: { ...first } };
        this._drawOverlays(); this._syncTextarea();
      }
      return;
    }
    if (mod && key === 'End') {
      e.preventDefault();
      const list = this._blockList();
      const last = list[list.length - 1];
      if (last) {
        const runs = last.runs || [];
        const ri = Math.max(0, runs.length - 1);
        const text = runs[ri] ? String(runs[ri].text == null ? '' : runs[ri].text) : '';
        const pos = { blockId: last.id, runIndex: ri, charIndex: text.length };
        this.sel = { anchor: { ...pos }, focus: { ...pos } };
        this._drawOverlays(); this._syncTextarea();
      }
      return;
    }
    if (mod && e.altKey) {
      const k = e.key;
      if (k === 'ArrowUp') { e.preventDefault(); this.insertRow('above'); return; }
      if (k === 'ArrowDown') { e.preventDefault(); this.insertRow('below'); return; }
      if (k === 'ArrowLeft') { e.preventDefault(); this.insertCol('left'); return; }
      if (k === 'ArrowRight') { e.preventDefault(); this.insertCol('right'); return; }
    }
    if (mod) return; // 其它快捷键交给浏览器

    switch (key) {
      case 'Backspace':
        e.preventDefault();
        this.deleteBackward();
        break;
      case 'Delete':
        e.preventDefault();
        this.deleteForward();
        break;
      case 'Enter':
        // 中文输入法下 Enter 是选候选，isComposing 已在上游拦掉
        e.preventDefault();
        this.splitParagraph();
        break;
      case 'ArrowLeft':
        e.preventDefault();
        this.moveCaret('left', shift);
        break;
      case 'ArrowRight':
        e.preventDefault();
        this.moveCaret('right', shift);
        break;
      case 'ArrowUp':
        e.preventDefault();
        this.moveCaret('up', shift);
        break;
      case 'ArrowDown':
        e.preventDefault();
        this.moveCaret('down', shift);
        break;
      case 'Tab':
        e.preventDefault();   // 焦点不许跑出编辑器
        this.tabInTable(shift);
        break;
      case 'Home':
      case 'End': {
        e.preventDefault();
        if (!this._ensureCaret()) break;
        const caret = this._clampCaret(this.sel.focus);
        if (!caret) break;
        const pos = this._lineBoundaryPos(caret, key === 'Home' ? 'start' : 'end');
        if (shift) this.sel.focus = pos;
        else this.sel = { anchor: { ...pos }, focus: { ...pos } };
        this._drawOverlays(); this._syncTextarea();
        break;
      }
      default:
        break;
    }
  }

  _onInput(e) {
    const ta = this._textarea;
    if (!ta) return;
    const inputType = (e && e.inputType) || '';
    // 只有"确实还在组字"才忽略；compositionend 之后补发的 insertCompositionText
    // 不能再当成组字，否则它的 value 会残留，和下一次输入拼成一串重复插入。
    const composing = this.composing || this._compositionActive || (e && e.isComposing);
    if (composing) return;

    const raw = ta.value || '';
    ta.value = '';   // 先消费，任何分支都不会把同一串留到下一次 input

    // 某些内核在 compositionend 之后才补发一次 insertText。
    // 用"同一串 + 400ms 窗口"只吞这一次；setTimeout(0) 会漏掉晚到的。
    if (raw && this._lastCommittedText && raw === this._lastCommittedText
      && (Date.now() - (this._lastCommittedAt || 0)) < 400) {
      this._lastCommittedText = '';
      return;
    }

    if (inputType === 'insertLineBreak' || inputType === 'insertParagraph') {
      this.splitParagraph();
      return;
    }
    if (inputType.startsWith('delete')) {
      // 软键盘不一定走 keydown，这里兜住
      if (inputType.indexOf('Forward') >= 0) this.deleteForward();
      else this.deleteBackward();
      return;
    }
    if (!raw) return;
    this.insertText(raw);
  }

  _onPaste(e) {
    try {
      const text = e.clipboardData && e.clipboardData.getData('text/plain');
      if (text) {
        e.preventDefault();
        // 多行按 \n 拆成多个段落，不再整坨塞进一个 run
        this.pasteMultiline(text);
      }
    } catch { /* ignore */ }
  }

  _onCompositionStart() {
    this.composing = true;
    this._compositionActive = true;
    this.preedit = '';
    this._lastCommittedText = '';
    this._lastCommittedAt = 0;
    this.blinkOn = true;
    // 不要在这里清 value：Android 输入法会被打断；统一在 end/blur 清
    this._drawOverlays();
  }

  _onCompositionUpdate(e) {
    this.composing = true;
    this._compositionActive = true;
    const data = e && e.data;
    this.preedit = (typeof data === 'string' && data)
      ? data
      : ((this._textarea && this._textarea.value) || '');
    this._drawOverlays();
  }

  _onCompositionEnd(e) {
    const ta = this._textarea;
    const data = e && e.data;
    // data 是字符串时以它为准：'' 表示取消组字，不能把残留 value 当提交
    const text = typeof data === 'string'
      ? data
      : ((ta && ta.value) || this.preedit || '');

    this.composing = false;
    this._compositionActive = false;
    this.preedit = '';
    if (ta) ta.value = '';

    if (text) {
      this._lastCommittedText = text;
      this._lastCommittedAt = Date.now();
      this.insertText(text);
    }

    // 提交后布局/光标都变了，立刻对齐 textarea；rAF 再兜一次 CSS 尺寸变化
    this._drawOverlays();
    this._syncTextarea();
    if (typeof requestAnimationFrame === 'function') {
      requestAnimationFrame(() => {
        if (!this.destroyed) { this._drawOverlays(); this._syncTextarea(); }
      });
    }
  }

  // =========================================================================
  // 绘制
  // =========================================================================

  _scheduleOverlay() {
    if (this.destroyed) return;
    if (this._overlayRaf != null) return;
    if (typeof requestAnimationFrame !== 'function') { this._drawOverlays(); return; }
    this._overlayRaf = requestAnimationFrame(() => {
      this._overlayRaf = null;
      if (!this.destroyed) this._drawOverlays();
    });
  }

  _drawOverlays() {
    const overlay = this._overlay;
    if (!overlay) return;

    const ctx = (() => { try { return overlay.getContext('2d'); } catch { return null; } })();
    if (!ctx) return;

    this._syncOverlaySize(overlay);
    if (!overlay.width || !overlay.height) return;

    ctx.setTransform(1, 0, 0, 1, 0, 0);
    ctx.clearRect(0, 0, overlay.width, overlay.height);
    if (!this.layout || !Array.isArray(this.layout.pages) || !this.layout.pages.length) return;

    // 固定 overlay 覆盖滚动视口：layout 坐标 → 设备像素的变换是
    //   scale = zoom × dpr，平移量 = stage 相对 overlay 的 CSS 偏移 × dpr。
    // stage 的 client rect 已含滚动偏移，滚动时自动跟随。
    const dpr = this.dpr > 0 ? this.dpr : 1;
    const scale = (this.zoom || 1) * dpr;
    const dx = Number(this._overlayDx) || 0;
    const dy = Number(this._overlayDy) || 0;
    ctx.setTransform(scale, 0, 0, scale, dx * dpr, dy * dpr);

    this._drawSelection(ctx);
    this._drawPreedit(ctx);
    // 聚焦：按 blinkOn 闪；失焦：常亮浅灰，永远让用户看得见插入点。
    if (!this.composing && (this.focused ? this.blinkOn : true)) this._drawCaret(ctx);
  }

  _syncOverlaySize(overlay) {
    if (!overlay || !this.canvas) return;
    if (typeof document === 'undefined') return;
    const host = this._scrollHost || this.canvas.parentElement;
    const hostRect = host && typeof host.getBoundingClientRect === 'function'
      ? host.getBoundingClientRect() : { left: 0, top: 0, width: 0, height: 0 };

    let borderL = 0;
    let borderT = 0;
    try {
      if (host) {
        const cs = getComputedStyle(host);
        borderL = parseFloat(cs.borderLeftWidth) || 0;
        borderT = parseFloat(cs.borderTopWidth) || 0;
      }
    } catch { /* ignore */ }

    const cssW = (host && host.clientWidth) || hostRect.width || 0;
    const cssH = (host && host.clientHeight) || hostRect.height || 0;
    const left = (hostRect.left || 0) + borderL;
    const top = (hostRect.top || 0) + borderT;
    overlay.style.left = `${left}px`;
    overlay.style.top = `${top}px`;
    overlay.style.width = `${cssW}px`;
    overlay.style.height = `${cssH}px`;

    const dpr = this.dpr > 0 ? this.dpr : 1;
    const devW = Math.max(1, Math.round(cssW * dpr));
    const devH = Math.max(1, Math.round(cssH * dpr));
    if (overlay.width !== devW) overlay.width = devW;
    if (overlay.height !== devH) overlay.height = devH;

    // stage 在 overlay 坐标系里的左上角（CSS px，含滚动偏移）
    const cr = typeof this.canvas.getBoundingClientRect === 'function'
      ? this.canvas.getBoundingClientRect() : { left, top };
    this._overlayDx = (cr.left || 0) - left;
    this._overlayDy = (cr.top || 0) - top;
  }

  _itemForCaret(pos) {
    const pages = (this.layout && this.layout.pages) || [];
    let fallback = null;
    for (let p = 0; p < pages.length; p += 1) {
      const page = pages[p];
      for (const it of page.items || []) {
        if (!it || it.kind !== 'text' || it.prefix) continue;
        if (it.blockId !== pos.blockId || it.runIndex !== pos.runIndex) continue;
        if (pos.charIndex < it.charStart || pos.charIndex > it.charEnd) continue;
        // 边界处优先"新行/新页的起点"，否则续行行首的光标会被画到上一行行尾
        if (pos.charIndex === it.charStart) return { it, pageIndex: p };
        fallback = { it, pageIndex: p };
      }
    }
    return fallback;
  }

  _caretLayoutRect() {
    if (!this.sel) return null;
    const caret = this._clampCaret(this.sel.focus);
    if (!caret) return null;
    const found = this._itemForCaret(caret);
    if (found) {
      const it = found.it;
      const oy = this._pageOffsetY(found.pageIndex);
      const prefix = it.text.slice(0, Math.max(0, caret.charIndex - it.charStart));
      const localBaseline = it.baseline == null
        ? (it.y || 0) + (it.h || 0) * 0.8
        : it.baseline;
      return {
        x: (it.x || 0) + this._measure(prefix, it.fontSpec),
        y: oy + (it.y || 0),
        h: it.h || (it.fontSpec ? it.fontSpec.size * 1.3 : 16),
        baseline: oy + localBaseline,
        fontSpec: it.fontSpec,
      };
    }

    // 空段落兜底：用 blockMap
    const bm = this.layout && this.layout.blockMap && this.layout.blockMap[caret.blockId];
    if (bm) {
      const pageY = this._pageOffsetY(bm.pageIndex || 0);
      const block = this._paraBlock(caret.blockId).block;
      const font = this._effectiveFont(block, (block.runs || [])[caret.runIndex]);
      const st = this._styleFor(block);
      const lh = this._lineHeightFor(st, font.size);
      return {
        x: bm.x || 0,
        y: pageY + (bm.y || 0),
        h: Math.min(bm.h || lh, lh) || lh,
        baseline: pageY + (bm.y || 0) + font.size * 0.8,
        fontSpec: font,
      };
    }
    return null;
  }

  _lineHeightFor(style, fontPx) {
    const sr = style || {};
    const base = fontPx * 1.3;
    if (sr.lineRule === 'exact') return halfPtToPx(Number(sr.lineValue) || 0) || base;
    const auto = (Number(sr.lineValue) || 240) / 240 * fontPx * 1.3;
    if (sr.lineRule === 'atLeast') return Math.max(auto, base);
    return auto || base;
  }

  _drawCaret(ctx) {
    const r = this._caretLayoutRect();
    if (!r) return;

    const fontPx = (r.fontSpec && r.fontSpec.size) || 14;
    // 贴字形画，别用整行高（行高默认 1.3×字号，一根 16.8px 的细线像边框不像光标）
    const h = Math.max(8, Math.min(r.h, fontPx * 1.05));
    const top = Math.max(r.y, Math.min(r.y + r.h - h, r.baseline - fontPx * 0.85));
    // CARET_WIDTH 是 CSS px，固定视觉宽度就要把 zoom 除掉
    const w = CARET_WIDTH / Math.max(0.25, this.zoom);

    let scale = this.zoom * (this.dpr || 1);
    try {
      if (ctx.getTransform) {
        const t = ctx.getTransform();
        if (t && t.a) scale = t.a;
      }
    } catch { /* ignore */ }
    const x = Math.round(r.x * scale) / scale;

    ctx.save();
    ctx.fillStyle = this.focused ? CARET_COLOR_FOCUS : CARET_COLOR_BLUR;
    ctx.fillRect(x, top, w, h);
    ctx.restore();
  }

  _drawPreedit(ctx) {
    if (!this.composing || !this.preedit) return;
    const r = this._caretLayoutRect();
    if (!r) return;
    const font = r.fontSpec || { family: '宋体', size: 14, bold: false, italic: false };
    ctx.save();
    ctx.font = fontSpecToCss(font);
    ctx.textAlign = 'left';
    ctx.textBaseline = 'alphabetic';
    ctx.fillStyle = '#1a1a1a';
    ctx.fillText(this.preedit, r.x, r.baseline);
    const w = this._measure(this.preedit, font);
    ctx.strokeStyle = '#1a1a1a';
    ctx.lineWidth = 1;
    ctx.beginPath();
    ctx.moveTo(r.x, r.baseline + Math.max(1, font.size * 0.08));
    ctx.lineTo(r.x + w, r.baseline + Math.max(1, font.size * 0.08));
    ctx.stroke();
    ctx.restore();
  }

  _drawSelection(ctx) {
    const range = this._selRange();
    if (!range) return;
    const ord = this._blockOrdinalMap();
    const so = ord.has(range.start.blockId) ? ord.get(range.start.blockId) : -1;
    const eo = ord.has(range.end.blockId) ? ord.get(range.end.blockId) : -1;
    if (so < 0 || eo < 0) return;

    ctx.save();
    ctx.fillStyle = SELECTION_FILL;
    const pages = this.layout.pages;
    // 只画视口附近的页：overlay 是固定层，整篇遍历会白白拖慢每次闪烁
    let visTop = -Infinity;
    let visBottom = Infinity;
    if (this._scrollHost && this.zoom > 0) {
      const hostH = this._scrollHost.clientHeight || 0;
      visTop = (-(Number(this._overlayDy) || 0)) / this.zoom;
      visBottom = visTop + hostH / this.zoom;
    }
    for (let p = 0; p < pages.length; p += 1) {
      const page = pages[p];
      if (!page) continue;
      const oy = this._pageOffsetY(p);
      const pageH = page.h || 0;
      if (oy > visBottom || oy + pageH < visTop) continue;
      for (const it of page.items || []) {
        if (!it || it.kind !== 'text' || it.prefix) continue;
        const bo = ord.has(it.blockId) ? ord.get(it.blockId) : -1;
        if (bo < so || bo > eo) continue;

        const len = it.text.length;
        let localS = 0;
        let localE = len;

        if (bo === so && it.runIndex < range.start.runIndex) continue;
        if (bo === eo && it.runIndex > range.end.runIndex) continue;

        if (bo === so && it.runIndex === range.start.runIndex) {
          localS = clamp(range.start.charIndex - it.charStart, 0, len);
        }
        if (bo === eo && it.runIndex === range.end.runIndex) {
          localE = clamp(range.end.charIndex - it.charStart, 0, len);
        }
        if (localE <= localS) continue;

        const x1 = (it.x || 0) + this._measure(it.text.slice(0, localS), it.fontSpec);
        const x2 = (it.x || 0) + this._measure(it.text.slice(0, localE), it.fontSpec);
        const h = it.h || ((it.fontSpec && it.fontSpec.size ? it.fontSpec.size : 14) * 1.3);
        if (x2 - x1 <= 0.25 || h <= 0) continue;
        ctx.fillRect(x1, oy + (it.y || 0), x2 - x1, h);
      }
    }
    ctx.restore();
  }

  _syncTextarea() {
    const ta = this._textarea;
    if (!ta) return;
    const r = this._caretLayoutRect();
    if (!r) return;

    const canvasRect = this.canvas.getBoundingClientRect
      ? this.canvas.getBoundingClientRect() : { left: 0, top: 0, width: 0, height: 0 };
    const parent = this._scrollHost || this.canvas.parentElement;
    const parentRect = parent && typeof parent.getBoundingClientRect === 'function'
      ? parent.getBoundingClientRect() : { left: 0, top: 0 };
    const scrollX = parent ? (parent.scrollLeft || 0) : 0;
    const scrollY = parent ? (parent.scrollTop || 0) : 0;

    // 缩放以实际显示框反推，不依赖 this.zoom 与 CSS 尺寸是否同步
    const layoutW = this._layoutWidth();
    const layoutH = this._totalLayoutHeight();
    const sx = canvasRect.width > 0 && layoutW > 0 ? canvasRect.width / layoutW : (this.zoom || 1);
    const sy = canvasRect.height > 0 && layoutH > 0 ? canvasRect.height / layoutH : (this.zoom || 1);

    const cssX = r.x * sx;
    const cssY = r.y * sy;
    ta.style.left = `${canvasRect.left - parentRect.left + scrollX + cssX}px`;
    ta.style.top = `${canvasRect.top - parentRect.top + scrollY + cssY}px`;
    const h = Math.max(12, r.h * sy);
    ta.style.height = `${h}px`;
    ta.style.lineHeight = `${h}px`;

    const font = r.fontSpec;
    if (font) {
      try {
        ta.style.font = fontSpecToCss({ ...font, size: font.size * sy });
      } catch { /* ignore */ }
    }
  }

  // =========================================================================
  // 可选扩展 + 兜底懒加载
  // =========================================================================

  setZoom(z) {
    this.zoom = Number(z) || 1;
    this.relayout();
    // app.mjs 会在 setZoom 之后才调整 canvas 的 CSS 尺寸，等一帧再对齐 overlay
    if (typeof requestAnimationFrame === 'function') {
      requestAnimationFrame(() => {
        this._drawOverlays();
        this._syncTextarea();
        if (this._overlay) this._syncOverlaySize(this._overlay);
      });
    }
    return this.zoom;
  }

  getCaretRect() {
    return this._caretLayoutRect();
  }

  _ensureModules() {
    if (this._modsLoaded || this._modsLoading) {
      if (this._modsLoading) this._pendingRelayout = true;
      return;
    }
    if (this.relayoutFn && this.renderFn) { this._modsLoaded = true; return; }
    if (typeof window === 'undefined') return; // node 测试环境

    this._modsLoading = true;
    Promise.all([import('./layout.mjs'), import('./render.mjs')])
      .then(([layoutMod, renderMod]) => {
        if (this.destroyed) return;
        if (!this.relayoutFn && layoutMod && typeof layoutMod.layoutDocument === 'function') {
          this.relayoutFn = (d) => layoutMod.layoutDocument(d, { measure: (t, f) => this._measure(t, f) });
        }
        if (!this.renderFn && renderMod && typeof renderMod.renderAll === 'function') {
          this.renderFn = renderMod.renderAll;
        }
        this._modsLoaded = true;
        this._modsLoading = false;
        this._pendingRelayout = false;
        if (this.relayoutFn) this.relayout();
      })
      .catch((err) => {
        this._modsLoading = false;
        console.warn('Editor: 懒加载 layout/render 失败，请通过构造函数注入', err);
      });
  }

  destroy() {
    this.destroyed = true;
    this.dragging = false;
    this._stopAutoScroll();
    if (this._resizeObserver) {
      try { this._resizeObserver.disconnect(); } catch { /* ignore */ }
      this._resizeObserver = null;
    }
    if (this._blinkTimer != null) {
      clearInterval(this._blinkTimer);
      this._blinkTimer = null;
    }
    for (const [target, type, fn, options] of this._boundHandlers) {
      try { target.removeEventListener(type, fn, options); } catch { /* ignore */ }
    }
    this._boundHandlers.length = 0;
    if (this._textarea && this._textarea.parentNode) this._textarea.parentNode.removeChild(this._textarea);
    if (this._overlay && this._overlay.parentNode) this._overlay.parentNode.removeChild(this._overlay);
    this._textarea = null;
    this._overlay = null;
    if (typeof window !== 'undefined' && window.__docxaiActiveEditor === this) {
      window.__docxaiActiveEditor = null;
    }
  }
}

export default Editor;

// 测试/调试辅助：不改变行为，只是把纯函数暴露出来。
export { cpLenBefore, cpLenAt };
