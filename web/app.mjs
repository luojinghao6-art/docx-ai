// web/app.mjs — 浏览器端入口：拿 doc、动态加载 layout/render/editor、画页面、接编辑与保存。
//
// 对 CONTRACT 的调用签名：
//   layoutDocument(doc, { measure })            -> LayoutResult
//   renderAll(canvas, layoutResult, { zoom, dpr })
//   new Editor({ canvas, layout, doc, onChange })
//   editor.serialize() -> Doc
//   editor.setZoom(z)  是额外探测的可选扩展（契约里没有）。

import { fontSpecToCss } from './font.mjs';
import { countDocStats } from './model.mjs';

const $ = (id) => document.getElementById(id);

const canvas = $('doc');
const docStage = $('docStage');
const docLayer = $('docLayer');
const canvasWrap = $('canvasWrap');
const loading = $('loading');
const statusEl = $('status');

const els = {
  pages: $('stat-pages'),
  blocks: $('stat-blocks'),
  words: $('stat-words'),
  rev: $('stat-rev'),
  zoom: $('stat-zoom'),
  mcpOut: $('mcp-out'),
  save: $('btn-save'),
  mcp: $('btn-mcp'),
  reload: $('btn-reload'),
  open: $('btn-open'),
  download: $('btn-download'),
  openInput: $('open-input'),
  zoomGroup: $('zoomGroup'),
  toolbar: $('toolbar'),
  bold: $('fmt-bold'),
  italic: $('fmt-italic'),
  underline: $('fmt-underline'),
  fontFamily: $('font-family'),
  fontSize: $('font-size'),
  fontColor: $('font-color'),
  colorDot: $('color-dot'),
  btnImage: $('btn-image'),
  imageInput: $('image-input'),
  btnColor: $('btn-color'),
  alignLeft: $('fmt-align-left'),
  alignCenter: $('fmt-align-center'),
  alignRight: $('fmt-align-right'),
  alignJustify: $('fmt-align-justify'),
  lineSpacing: $('line-spacing'),
  indentFirst: $('fmt-indent-first'),
  tableTools: $('table-tools'),
  rowInsert: $('btn-row-insert'),
  rowDelete: $('btn-row-delete'),
  colInsert: $('btn-col-insert'),
  colDelete: $('btn-col-delete'),
  error: $('docError'),
  errorTitle: $('docErrorTitle'),
  errorReason: $('docErrorReason'),
  errorRetry: $('docErrorRetry'),
  sr: $('docSr'),
};

const dpr = Math.min(window.devicePixelRatio || 1, 3);
const measureCanvas = document.createElement('canvas');
const measureCtx = measureCanvas.getContext('2d');

let doc = null;
let layout = null;
let editor = null;
let renderFn = null;
let pageRenderer = null;
let zoom = 1;
let currentLayout = null;
let dirty = false;
let layoutModRef = null;
let renderModRef = null;
let editorModRef = null;

// 多标签并发：baseRev 是本标签最后一次与服务端同步的版本号，
// baseNonce 是打开文档时服务端给的标识（换文档就会变）。
// 保存时两个都带上去，服务端发现对不上就 409：nonce 不符=文档被换，
// rev 落后=内容被别的标签改过。
let baseRev = 0;
let baseNonce = null;
let lastSaveAt = 0;
let docName = 'sample1.docx';

// Ctrl+S 只把内容写进服务器 corpus/out.docx，用户打开的原文件没变。
// pendingDownload 表示「已存服务器、但还没取回原文件」，和 dirty（未保存）
// 是两件事：保存成功仍要提示下载，下载成功才清。
let pendingDownload = false;
// File System Access API 的句柄：另存过一次后，后续 Ctrl+S 直接写回这个文件。
let fileHandle = null;
// 服务端 serverRev 轮询：MCP/AI 改完文档后页面要自己醒过来。
let lastObservedRev = 0;
let revWatchTimer = null;
let revPollBusy = false;
// 广播通道处理过的 rev：轮询看到同一个 rev 时不要再改状态文案，
// 否则「其他标签已保存」会被「AI 改了文档」覆盖。
let lastBroadcastRev = 0;

// 草稿（IndexedDB）：handleChange 后 1.5s 防抖落盘，崩溃/误关页面后能恢复。
const DRAFT_KEY = 'docx-ai-draft-docx';
let draftTimer = null;

// ---------------------------------------------------------------------------
// IndexedDB 草稿存储。隐私模式/配额满都可能抛错，全部吞掉，绝不影响编辑。
// ---------------------------------------------------------------------------
const DRAFT_DB = 'docx-ai';
const DRAFT_STORE = 'drafts';

function openDraftDb() {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('IndexedDB unavailable'));
      return;
    }
    const req = indexedDB.open(DRAFT_DB, 1);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(DRAFT_STORE)) db.createObjectStore(DRAFT_STORE);
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error || new Error('indexedDB open failed'));
  });
}

async function draftPut(key, value) {
  try {
    const db = await openDraftDb();
    try {
      await new Promise((resolve, reject) => {
        const tx = db.transaction(DRAFT_STORE, 'readwrite');
        tx.objectStore(DRAFT_STORE).put(value, key);
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
        tx.onabort = () => reject(tx.error);
      });
    } finally {
      db.close();
    }
  } catch (err) {
    console.warn('草稿写入失败（已忽略）', err);
  }
}

async function draftGet(key) {
  try {
    const db = await openDraftDb();
    try {
      return await new Promise((resolve, reject) => {
        const tx = db.transaction(DRAFT_STORE, 'readonly');
        const req = tx.objectStore(DRAFT_STORE).get(key);
        req.onsuccess = () => resolve(req.result == null ? null : req.result);
        req.onerror = () => reject(req.error);
      });
    } finally {
      db.close();
    }
  } catch {
    return null;
  }
}

async function draftDelete(key) {
  try {
    const db = await openDraftDb();
    try {
      await new Promise((resolve, reject) => {
        const tx = db.transaction(DRAFT_STORE, 'readwrite');
        tx.objectStore(DRAFT_STORE).delete(key);
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
        tx.onabort = () => reject(tx.error);
      });
    } finally {
      db.close();
    }
  } catch { /* ignore */ }
}

function scheduleDraftSave() {
  if (draftTimer) clearTimeout(draftTimer);
  draftTimer = setTimeout(() => {
    draftTimer = null;
    saveDraftNow();
  }, 1500);
}

function saveDraftNow() {
  if (!dirty || !doc) return;
  // 不 await：草稿是尽力而为的旁路，不能卡住编辑。
  draftPut(DRAFT_KEY, {
    doc,
    savedAt: Date.now(),
    serverRev: baseRev,
    serverNonce: baseNonce,
    name: docName,
  });
}

// ---------------------------------------------------------------------------
// 其他标签保存后广播，收到后：本地干净就同步，脏就提示冲突。
// ---------------------------------------------------------------------------
let saveChannel = null;
try {
  if (typeof BroadcastChannel === 'function') {
    saveChannel = new BroadcastChannel('docx-ai-save');
    saveChannel.onmessage = (event) => {
      const msg = event.data || {};
      if (msg.kind && msg.kind !== 'docx') return;
      onRemoteSave(msg);
    };
  }
} catch { /* 老浏览器没有 BroadcastChannel */ }

function broadcastSaved(rev) {
  try {
    if (saveChannel) saveChannel.postMessage({ kind: 'docx', rev, t: Date.now() });
  } catch { /* ignore */ }
}

async function onRemoteSave(msg) {
  if (!msg || msg.rev == null) return;
  lastBroadcastRev = Math.max(lastBroadcastRev, Number(msg.rev) || 0);
  if (Number(msg.rev) <= baseRev) return;
  if (dirty) {
    setStatus('其他标签已保存了文档，你的本地修改尚未保存', true);
    return;
  }
  try {
    const res = await fetch('/api/doc', { cache: 'no-store' });
    if (!res.ok) return;
    const payload = await res.json();
    const next = payload.doc || payload.layoutInput;
    if (!next) return;
    baseRev = Number(payload.serverRev) || baseRev;
    lastObservedRev = baseRev;
    if (payload.openNonce != null) baseNonce = String(payload.openNonce);
    lastSaveAt = Number(payload.lastSaveAt) || lastSaveAt;
    applyDocument(next, payload.name);
    setStatus('已同步其他标签的保存');
  } catch (err) {
    console.warn('同步其他标签保存失败', err);
  }
}

// 图片是异步解码的：第一次画占位框，加载完再整体重绘一次。
let imageRedrawTimer = null;
function onImageLoad() {
  if (pageRenderer) {
    pageRenderer.schedule();
    return;
  }
  if (imageRedrawTimer) return;
  imageRedrawTimer = setTimeout(() => {
    imageRedrawTimer = null;
    if (renderFn && currentLayout) {
      try {
        renderFn(canvas, currentLayout, { zoom, dpr, onImageLoad });
        fitCanvasCss();
        if (editor && typeof editor._drawOverlays === 'function') editor._drawOverlays();
      } catch (err) { console.error('图片加载后重绘失败', err); }
    }
  }, 30);
}

// 契约要求 measure(text, fontSpec) 返回 CSS px 宽度。
// 字宽缓存：排版和命中测试会对同一个字反复调用 measureText，按
// 「字符 + 字体规格」缓存，避免几万次重复光栅化量宽。
const measureCache = new Map();
function measure(text, fontSpec) {
  const str = String(text == null ? '' : text);
  if (!str) return 0;
  const spec = fontSpec || {};
  const key = `${spec.family || ''}|${spec.size || ''}|${spec.bold ? 1 : 0}|${spec.italic ? 1 : 0}\u0000${str}`;
  if (measureCache.has(key)) return measureCache.get(key);
  measureCtx.font = fontSpecToCss(fontSpec || {});
  const w = measureCtx.measureText(str).width;
  if (measureCache.size > 200000) measureCache.clear();
  measureCache.set(key, w);
  return w;
}

// ---------------------------------------------------------------------------
// UI 状态
// ---------------------------------------------------------------------------

function setStatus(message, isError = false) {
  statusEl.textContent = message;
  statusEl.style.color = isError ? '#b42318' : '';
}

// 保存失败时状态栏给一个真正能点的重试入口，而不是只甩一行红字。
function setStatusRetry(message, onRetry) {
  statusEl.textContent = '';
  statusEl.style.color = '#b42318';
  const btn = document.createElement('button');
  btn.type = 'button';
  btn.className = 'status-retry';
  btn.textContent = message;
  btn.title = '点击重试保存';
  btn.addEventListener('click', () => { onRetry(); });
  statusEl.appendChild(btn);
}

function showLoading(message) {
  hideError();
  loading.style.display = 'flex';
  loading.className = 'loading';
  loading.textContent = message;
}

function hideLoading() {
  loading.style.display = 'none';
}

// 下载按钮高亮：告诉用户「内容已经在服务器，点这里才拿到原文件」。
function setDownloadAttention(on) {
  if (!els.download) return;
  els.download.classList.toggle('attention', !!on);
  if (on) {
    els.download.dataset.attention = '1';
    els.download.style.background = '#2563eb';
    els.download.style.borderColor = '#2563eb';
    els.download.style.color = '#fff';
    els.download.style.fontWeight = '600';
    els.download.style.boxShadow = '0 0 0 3px rgba(37,99,235,.22)';
    els.download.title = '内容已保存到服务器，点击下载取回原文件';
  } else {
    delete els.download.dataset.attention;
    els.download.style.background = '';
    els.download.style.borderColor = '';
    els.download.style.color = '';
    els.download.style.fontWeight = '';
    els.download.style.boxShadow = '';
    els.download.title = '下载 docx';
  }
}

function setPendingDownload(on) {
  pendingDownload = !!on;
  setDownloadAttention(pendingDownload);
}

function closeWarningText() {
  if (dirty) return '有未保存的修改，确定离开？';
  if (pendingDownload) return '文档已保存到服务器，但还没取回原文件，确定离开？';
  return '';
}

function hideError() {
  if (els.error) els.error.hidden = true;
}

// 给用户看的原因只保留人话；原始 message / stack 一律只进 console。
function humanizeError(err) {
  const msg = err && err.message ? err.message : String(err || '');
  if (/Failed to fetch|NetworkError|Load failed|fetch failed|ERR_/i.test(msg)) {
    return '连不上服务端，请确认服务还在运行。';
  }
  const http = /HTTP\s*(\d{3})/i.exec(msg);
  if (http) return `服务端返回了 HTTP ${http[1]}，请稍后重试。`;
  if (/还没就绪|Failed to (?:fetch|resolve)|import|module|Importing/i.test(msg)) {
    return '编辑器组件没有加载成功，请重试。';
  }
  if (/没有 doc|响应里|格式不符合|not found/i.test(msg)) {
    return '服务端返回的数据不完整。';
  }
  return '发生了一个错误，请重试；详细信息已输出到控制台。';
}

function showError(title, err) {
  console.error(err);
  if (els.errorTitle) els.errorTitle.textContent = title || '文档加载失败';
  if (els.errorReason) els.errorReason.textContent = humanizeError(err);
  if (els.error) els.error.hidden = false;
  hideLoading();
  setStatus(title || '文档加载失败', true);
}

// ---------------------------------------------------------------------------
// 统计
// ---------------------------------------------------------------------------

let lastSrText = null;

function paragraphText(block) {
  if (!block || !Array.isArray(block.runs)) return '';
  return block.runs.map((run) => (run && run.text) || '').join('');
}

function collectDocText(documentModel) {
  if (!documentModel) return '';
  const lines = [];
  for (const section of documentModel.sections || []) {
    for (const block of section.blocks || []) {
      if (!block) continue;
      if (block.type === 'table' && Array.isArray(block.rows)) {
        for (const row of block.rows) {
          const cells = Array.isArray(row) ? row : [];
          const cellText = cells.map((cell) => {
            const blocks = cell && Array.isArray(cell.blocks) ? cell.blocks : [];
            return blocks.map(paragraphText).join(' ');
          }).join(' | ');
          if (cellText.trim()) lines.push(cellText);
        }
        continue;
      }
      const text = paragraphText(block);
      if (text) lines.push(text);
    }
  }
  return lines.join('\n');
}

// 视觉上隐藏、但读屏和浏览器 Ctrl+F 都能用的正文层。
function syncSrText() {
  if (!els.sr) return;
  const text = collectDocText(doc);
  if (text === lastSrText) return;
  lastSrText = text;
  els.sr.textContent = text;
}

// 整篇重建成一个字符串对大文档不便宜：等输入停顿后再做，
// 别让读屏层同步跟打字抢主线程。
let srSyncTimer = null;
function scheduleSrSync(delay = 300) {
  if (srSyncTimer) return;
  srSyncTimer = setTimeout(() => {
    srSyncTimer = null;
    syncSrText();
  }, delay);
}

function updateStats() {
  const currentLayout = (editor && editor.layout) || layout;
  const pages = currentLayout && Array.isArray(currentLayout.pages) ? currentLayout.pages.length : 0;
  els.pages.textContent = pages ? String(pages) : '-';
  const stats = doc ? countDocStats(doc) : null;
  els.blocks.textContent = stats ? String(stats.blocks) : '-';
  els.words.textContent = stats ? String(stats.words) : '-';
  els.rev.textContent = doc && doc.rev != null ? String(doc.rev) : '-';
  els.zoom.textContent = `${Math.round(zoom * 100)}%`;
  scheduleSrSync();
}

function fitCanvasCss() {
  // 分页渲染时 #doc 只是命中测试用的透明层，尺寸由 PageRenderer 的 stage 决定。
  if (pageRenderer) return;
  if (!canvas.width || !canvas.height) return;
  canvas.style.width = `${canvas.width / dpr}px`;
  canvas.style.height = `${canvas.height / dpr}px`;
}

// ---------------------------------------------------------------------------
// 启动
// ---------------------------------------------------------------------------

// ---------------------------------------------------------------------------
// 文档热替换：打开 / 新建后不刷新页面，直接换模型、重排版、重建编辑器。
// Editor 自带 destroy()，旧 textarea / window 监听会一并摘干净。
// ---------------------------------------------------------------------------

function setDocTitle(name) {
  const title = String(name || '未命名.docx');
  docName = title;
  document.title = `${title} · 文档`;
  const el = $('docName');
  if (el) el.textContent = title;
}

function renderCurrentLayout() {
  if (!layoutModRef || !doc) return;
  layout = layoutModRef.layoutDocument(doc, { measure });
  currentLayout = layout;
  if (pageRenderer) {
    pageRenderer.setLayout(layout, { zoom, dpr });
  } else if (renderFn) {
    renderFn(canvas, layout, { zoom, dpr, onImageLoad });
    fitCanvasCss();
  }
}

function createEditor() {
  if (editor && typeof editor.destroy === 'function') {
    try { editor.destroy(); } catch { /* ignore */ }
  }
  editor = null;
  if (!editorModRef || !doc) return;
  editor = new editorModRef.Editor({
    canvas,
    layout,
    doc,
    onChange: handleChange,
    onFormatChange: refreshToolbar,
    pageRenderer,
    relayout: (nextDoc) => {
      const next = layoutModRef.layoutDocument(nextDoc, { measure });
      currentLayout = next;
      return next;
    },
    render: (target, result, opts) => {
      currentLayout = result;
      if (pageRenderer) {
        pageRenderer.setLayout(result, { ...opts, onImageLoad });
      } else {
        renderModRef.renderAll(target, result, { ...opts, onImageLoad });
      }
    },
    measure,
    zoom,
    dpr,
  });
  // 首屏也把工具栏状态对齐一次（对齐/行距/表格按钮的显隐）
  try { refreshToolbar(editor.getFormatState()); } catch { /* ignore */ }
}

function applyDocument(nextDoc, name) {
  doc = nextDoc;
  dirty = false;
  setPendingDownload(false);
  measureCache.clear();   // 新文档的字体度量重新来过，别吃旧缓存
  if (name) setDocTitle(name);
  renderCurrentLayout();
  createEditor();
  // 换文档后撤销栈必须清空：新编辑器本身是空的，这里再显式清一次，
  // 防止旧编辑器被复用的实现把上一份文档的操作带过来。
  if (editor) {
    if (Array.isArray(editor.history)) editor.history.length = 0;
    if (Array.isArray(editor.redoStack)) editor.redoStack.length = 0;
  }
  hideLoading();
  updateStats();
  keepEditorFocus();
}

const REV_POLL_MS = 2000;

function startRevWatch() {
  if (revWatchTimer) clearInterval(revWatchTimer);
  revWatchTimer = setInterval(() => {
    pollServerRev().catch(() => { /* 轮询失败不打扰用户，下一轮再试 */ });
  }, REV_POLL_MS);
}

async function pollServerRev() {
  if (revPollBusy || !doc) return;
  revPollBusy = true;
  try {
    const res = await fetch('/api/doc', { cache: 'no-store' });
    if (!res.ok) return;
    const payload = await res.json();
    const rev = Number(payload.serverRev) || 0;
    if (!rev || rev === lastObservedRev) return;
    const firstObservation = !lastObservedRev;
    lastObservedRev = rev;
    if (firstObservation) return;

    const next = payload.doc || payload.layoutInput;
    if (!next) return;
    if (dirty) {
      // 广播可能是刚刚才到的，给它一个短暂窗口，避免把「其他标签保存」
      // 误报成「AI 改了文档」。
      await new Promise((resolve) => setTimeout(resolve, 250));
      if (rev <= lastBroadcastRev) return;
      // 不偷偷覆盖用户正在改的内容；保存时会因为 baseRev 落后走冲突提示。
      setStatus('AI 改了文档，你的修改尚未保存', true);
      return;
    }
    if (rev <= lastBroadcastRev) return;
    baseRev = rev;
    if (payload.openNonce != null) baseNonce = String(payload.openNonce);
    lastSaveAt = Number(payload.lastSaveAt) || lastSaveAt;
    applyDocument(next, payload.name);
    setStatus('已同步 AI 的修改');
  } finally {
    revPollBusy = false;
  }
}

async function boot() {
  showLoading('加载文档中…');
  setStatus('加载中…');

  try {
    const res = await fetch('/api/doc', { cache: 'no-store' });
    if (!res.ok) throw new Error(`GET /api/doc -> HTTP ${res.status}`);
    const payload = await res.json();
    doc = payload.doc || payload.layoutInput;
    if (!doc) throw new Error('响应里没有 doc');
    baseRev = Number(payload.serverRev) || 0;
    baseNonce = payload.openNonce != null ? String(payload.openNonce) : null;
    lastSaveAt = Number(payload.lastSaveAt) || 0;

    setStatus('加载模块…');
    let layoutMod;
    let renderMod;
    let editorMod;
    try {
      [layoutMod, renderMod, editorMod] = await Promise.all([
        import('./layout.mjs'),
        import('./render.mjs'),
        import('./editor.mjs'),
      ]);
    } catch (err) {
      throw new Error(
        'web/layout.mjs、web/render.mjs、web/editor.mjs 还没就绪（别人正在写）：\n'
        + (err && err.message ? err.message : String(err)),
      );
    }

    if (typeof layoutMod.layoutDocument !== 'function') throw new Error('web/layout.mjs 未导出 layoutDocument');
    if (typeof renderMod.renderAll !== 'function') throw new Error('web/render.mjs 未导出 renderAll');
    if (typeof editorMod.Editor !== 'function') throw new Error('web/editor.mjs 未导出 Editor');
    layoutModRef = layoutMod;
    renderModRef = renderMod;
    editorModRef = editorMod;
    renderFn = renderMod.renderAll;
    setDocTitle(payload.name || (doc.meta && doc.meta.title) || 'sample1.docx');

    // 等字体就绪再 measure，否则首屏断行会偏。
    if (document.fonts && document.fonts.ready) {
      try { await document.fonts.ready; } catch { /* ignore */ }
    }

    setStatus('排版中…');
    if (typeof renderMod.PageRenderer === 'function') {
      pageRenderer = new renderMod.PageRenderer({
        container: canvasWrap,
        stage: docStage,
        layer: docLayer,
        onImageLoad,
      });
      // 命中测试层保持 1×1 位图，CSS 尺寸铺满 stage，getBoundingClientRect
      // 与旧单画布一致；真正的像素都画在分页 canvas 上。
      canvas.width = 1;
      canvas.height = 1;
    }

    renderCurrentLayout();
    createEditor();

    hideLoading();
    updateStats();
    setStatus('就绪');
    // 首屏直接就能打字
    keepEditorFocus();
    lastObservedRev = baseRev;
    startRevWatch();
    // 有比服务端新的草稿就提示恢复；不阻塞首屏。
    maybeOfferDraft(payload).catch((err) => console.warn('草稿检查失败', err));
  } catch (err) {
    showError('文档加载失败', err);
  }
}

function handleChange(nextDoc) {
  if (nextDoc && typeof nextDoc === 'object') {
    doc = nextDoc;
  } else if (editor && typeof editor.serialize === 'function') {
    doc = editor.serialize();
  }
  dirty = true;
  setStatus('已修改');
  // 1.5s 防抖写 IndexedDB，崩溃/误关后还能把这份未保存内容捞回来。
  scheduleDraftSave();

  // Editor 是先回调 onChange、再 relayout，所以页数要等下一帧再取。
  // 统计会遍历整篇文档，按键时别同步算，攒到空闲再刷新。
  if (typeof requestAnimationFrame === 'function') {
    requestAnimationFrame(() => {
      if (editor && editor.layout) layout = editor.layout;
      fitCanvasCss();
      scheduleStats();
    });
  } else {
    scheduleStats();
  }
}

let statsTimer = null;
function scheduleStats() {
  if (statsTimer) return;
  statsTimer = setTimeout(() => {
    statsTimer = null;
    updateStats();
  }, 120);
}

// ---------------------------------------------------------------------------
// 动作
// ---------------------------------------------------------------------------

async function fetchExportBlob() {
  const res = await fetch('/api/export?type=docx', { cache: 'no-store' });
  if (!res.ok) {
    const payload = await res.json().catch(() => ({}));
    throw new Error(payload.error || `HTTP ${res.status}`);
  }
  const blob = await res.blob();
  const fallback = doc && doc.meta && doc.meta.title ? `${doc.meta.title}.docx` : 'document.docx';
  const name = fileNameFromDisposition(res.headers.get('content-disposition'), fallback);
  return { blob, name };
}

// 另存过（拿到了 File System Access 句柄）就直接写回原文件；没有句柄的
// 普通保存只保证服务器上有，要用户点下载才拿得到本地文件。
async function writeBackToHandle() {
  if (!fileHandle) return false;
  const { blob } = await fetchExportBlob();
  const writable = await fileHandle.createWritable();
  try {
    await writable.write(blob);
  } finally {
    await writable.close();
  }
  return true;
}

async function save(force = false) {
  if (!doc && !editor) {
    setStatus('文档还没加载', true);
    return;
  }
  els.save.disabled = true;
  setStatus('保存中…');
  try {
    const current = editor && typeof editor.serialize === 'function' ? editor.serialize() : doc;
    const body = { doc: current, baseRev, baseNonce };
    if (force) body.force = true;
    const res = await fetch('/api/save', {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify(body),
    });
    const payload = await res.json().catch(() => ({}));
    if (res.status === 409) {
      // 409 有两种：document-changed（文档被换）和 conflict（内容被别人改）。
      // 统一交给 showConflict 按 reason 给不同的文案和两个动作。
      showConflict(payload);
      return;
    }
    if (!res.ok || payload.ok !== true) throw new Error(payload.error || `HTTP ${res.status}`);
    doc = current;
    dirty = false;
    baseRev = Number(payload.rev) || baseRev + 1;
    lastObservedRev = baseRev;
    // 强制覆盖时服务端用的是它当前的 nonce；以后续保存别再拿旧 nonce 撞 409。
    if (payload.openNonce != null) baseNonce = String(payload.openNonce);
    lastSaveAt = Number(payload.savedAt) || Date.now();
    if (draftTimer) { clearTimeout(draftTimer); draftTimer = null; }
    draftDelete(DRAFT_KEY);
    updateStats();

    if (fileHandle) {
      let exported = null;
      try {
        exported = await fetchExportBlob();
        const writable = await fileHandle.createWritable();
        try {
          await writable.write(exported.blob);
        } finally {
          await writable.close();
        }
        setPendingDownload(false);
        setStatus(`已保存并写回 ${fileHandle.name || '原文件'}`);
      } catch (err) {
        // 句柄失效/没权限：静默回落到下载，不再让用户看到一个失败的保存。
        console.warn('写回原文件失败，回落下载', err);
        if (exported) {
          triggerDownload(exported.blob, exported.name);
          setPendingDownload(false);
          setStatus(`已存服务器 · 写回失败，已回落到下载 ${exported.name}`);
        } else {
          setPendingDownload(true);
          setStatus('已存服务器 · 点下载取回原文件（已保存）');
        }
      }
    } else {
      // 服务器保存成功 ≠ 用户原文件更新。保持 pending，关闭页面时也要提醒。
      setPendingDownload(true);
      setStatus('已存服务器 · 点下载取回原文件（已保存）');
    }
    // 通知其他标签刷新，避免它们拿着过期内容继续编辑。
    broadcastSaved(baseRev);
  } catch (err) {
    console.error(err);
    setStatusRetry('保存失败，点此重试', save);
  } finally {
    els.save.disabled = false;
  }
}

// 版本冲突横幅：重新加载拿服务端版本，或强制覆盖把本地写回去。
// payload.reason 决定文案：document-changed=文档被换，conflict=内容被改。
function showConflict(payload) {
  const info = payload || {};
  const currentRev = info.currentRev;
  const message = info.reason === 'document-changed'
    ? '文档已被其他标签或会话替换，请重新加载'
    : '内容已被其他标签修改';
  const old = document.getElementById('docxConflict');
  if (old) old.remove();
  const box = document.createElement('div');
  box.id = 'docxConflict';
  box.setAttribute('role', 'alertdialog');
  box.style.cssText = [
    'position:fixed', 'right:24px', 'bottom:24px', 'z-index:9999',
    'max-width:340px', 'padding:14px 16px', 'border-radius:10px',
    'background:#fff7ed', 'border:1px solid #fdba74', 'color:#7c2d12',
    'box-shadow:0 10px 30px rgba(0,0,0,.18)', 'font-size:13px', 'line-height:1.6',
  ].join(';');
  const text = document.createElement('div');
  text.textContent = message
    + (currentRev != null ? `（服务端版本 ${currentRev}）` : '')
    + '，请选择处理方式：';
  const row = document.createElement('div');
  row.style.cssText = 'display:flex;gap:8px;margin-top:10px;justify-content:flex-end';
  const reloadBtn = document.createElement('button');
  reloadBtn.type = 'button';
  reloadBtn.textContent = '重新加载';
  reloadBtn.style.cssText = 'padding:6px 12px;border-radius:6px;border:1px solid #d6d3d1;background:#fff;cursor:pointer';
  reloadBtn.addEventListener('click', () => { window.location.reload(); });
  const forceBtn = document.createElement('button');
  forceBtn.type = 'button';
  forceBtn.textContent = '强制覆盖';
  forceBtn.style.cssText = 'padding:6px 12px;border-radius:6px;border:1px solid #ea580c;background:#ea580c;color:#fff;cursor:pointer';
  forceBtn.addEventListener('click', () => {
    box.remove();
    setStatus('强制覆盖中…');
    save(true);
  });
  row.appendChild(reloadBtn);
  row.appendChild(forceBtn);
  box.appendChild(text);
  box.appendChild(row);
  document.body.appendChild(box);
  setStatus(message, true);
}

// 草稿恢复提示：恢复后标脏，等用户主动保存或自动保存。
function showDraftPrompt(draft) {
  const old = document.getElementById('docxDraftPrompt');
  if (old) old.remove();
  const box = document.createElement('div');
  box.id = 'docxDraftPrompt';
  box.setAttribute('role', 'alertdialog');
  box.style.cssText = [
    'position:fixed', 'right:24px', 'bottom:24px', 'z-index:9999',
    'max-width:340px', 'padding:14px 16px', 'border-radius:10px',
    'background:#eff6ff', 'border:1px solid #93c5fd', 'color:#1e3a8a',
    'box-shadow:0 10px 30px rgba(0,0,0,.18)', 'font-size:13px', 'line-height:1.6',
  ].join(';');
  const when = draft && draft.savedAt ? new Date(draft.savedAt).toLocaleString() : '';
  const text = document.createElement('div');
  text.textContent = `发现未保存的修改${when ? `（${when}）` : ''}，是否恢复？`;
  const row = document.createElement('div');
  row.style.cssText = 'display:flex;gap:8px;margin-top:10px;justify-content:flex-end';
  const restoreBtn = document.createElement('button');
  restoreBtn.type = 'button';
  restoreBtn.textContent = '恢复';
  restoreBtn.style.cssText = 'padding:6px 12px;border-radius:6px;border:1px solid #2563eb;background:#2563eb;color:#fff;cursor:pointer';
  const discardBtn = document.createElement('button');
  discardBtn.type = 'button';
  discardBtn.textContent = '丢弃';
  discardBtn.style.cssText = 'padding:6px 12px;border-radius:6px;border:1px solid #d6d3d1;background:#fff;cursor:pointer';
  restoreBtn.addEventListener('click', () => {
    box.remove();
    const restored = draft && draft.doc;
    if (!restored) return;
    applyDocument(restored, (draft && draft.name) || docName);
    dirty = true;
    baseRev = Number(draft.serverRev) || baseRev;
    if (draft.serverNonce != null) baseNonce = String(draft.serverNonce);
    lastObservedRev = baseRev;
    updateStats();
    setStatus('已恢复未保存的修改');
  });
  discardBtn.addEventListener('click', () => {
    box.remove();
    draftDelete(DRAFT_KEY);
    setStatus('已丢弃未保存的修改');
  });
  row.appendChild(discardBtn);
  row.appendChild(restoreBtn);
  box.appendChild(text);
  box.appendChild(row);
  document.body.appendChild(box);
}

async function maybeOfferDraft(payload) {
  const draft = await draftGet(DRAFT_KEY);
  if (!draft || !draft.doc) return;
  const draftRev = Number(draft.serverRev) || 0;
  const serverRev = Number(payload && payload.serverRev) || 0;
  const serverSavedAt = Number(payload && payload.lastSaveAt) || 0;
  const draftSavedAt = Number(draft.savedAt) || 0;
  // 草稿基于当前版本、且比服务端最后一次保存更晚，才算“比服务端新”。
  const newer = draftRev >= serverRev && draftSavedAt > serverSavedAt;
  if (!newer) return;
  showDraftPrompt(draft);
}

// ---------------------------------------------------------------------------
// 打开 / 下载 / 最近文件
// ---------------------------------------------------------------------------

const RECENT_KEY = 'docxai.recent.v1';

function rememberRecent(name, type) {
  if (!name) return;
  try {
    const raw = localStorage.getItem(RECENT_KEY);
    const list = Array.isArray(JSON.parse(raw || '[]')) ? JSON.parse(raw || '[]') : [];
    const next = [{ name: String(name), type }, ...list.filter((it) =>
      it && !(it.name === name && it.type === type))].slice(0, 5);
    localStorage.setItem(RECENT_KEY, JSON.stringify(next));
  } catch { /* 隐私模式 / 配额满都不影响主流程 */ }
}

async function fileToBase64(file) {
  const url = await fileToDataUrl(file);
  const text = String(url || '');
  const comma = text.indexOf(',');
  return comma >= 0 ? text.slice(comma + 1) : '';
}

async function openFile(file) {
  if (!file) return;
  const lower = String(file.name || '').toLowerCase();
  if (!lower.endsWith('.docx')) {
    setStatus('只支持 .docx 文件', true);
    return;
  }
  if (file.size > 20 * 1024 * 1024) {
    setStatus('文件超过 20MB，打不开', true);
    return;
  }
  els.open.disabled = true;
  setStatus(`正在打开 ${file.name}…`);
  try {
    const dataBase64 = await fileToBase64(file);
    const res = await fetch('/api/open', {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ type: 'docx', name: file.name, dataBase64 }),
    });
    const payload = await res.json().catch(() => ({}));
    if (!res.ok || payload.ok !== true) throw new Error(payload.error || `HTTP ${res.status}`);
    const nextDoc = payload.doc || payload.layoutInput;
    if (!nextDoc) throw new Error('响应里没有 doc');
    // 打开新文件：baseNonce/baseRev 换成新文档的值，dirty 与撤销栈在 applyDocument 里清。
    baseRev = Number(payload.serverRev) || 0;
    baseNonce = payload.openNonce != null ? String(payload.openNonce) : null;
    lastSaveAt = Number(payload.lastSaveAt) || 0;
    lastObservedRev = baseRev;
    fileHandle = null;   // 换了文档，旧的原文件句柄不能再写
    dirty = false;
    if (draftTimer) { clearTimeout(draftTimer); draftTimer = null; }
    draftDelete(DRAFT_KEY);   // 换了文档，旧草稿作废
    applyDocument(nextDoc, payload.name || file.name);
    rememberRecent(payload.name || file.name, 'docx');
    setStatus(`已打开 ${payload.name || file.name}`);
  } catch (err) {
    console.error(err);
    setStatus(`打开失败：${err && err.message ? err.message : err}`, true);
    hideLoading();
  } finally {
    els.open.disabled = false;
    if (els.openInput) els.openInput.value = '';
  }
}

function fileNameFromDisposition(value, fallback) {
  const text = String(value || '');
  const star = /filename\*=UTF-8''([^;]+)/i.exec(text);
  if (star) {
    try { return decodeURIComponent(star[1].trim()); } catch { /* ignore */ }
  }
  const plain = /filename="?([^";]+)"?/i.exec(text);
  return plain ? plain[1].trim() : fallback;
}

function triggerDownload(blob, name) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = name;
  a.style.display = 'none';
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => { try { URL.revokeObjectURL(url); } catch { /* ignore */ } }, 30000);
}

async function downloadDocx() {
  els.download.disabled = true;
  setStatus('准备下载…');
  try {
    if (dirty) {
      await save();
      if (dirty) throw new Error('保存失败，未下载');
    }
    const { blob, name } = await fetchExportBlob();
    triggerDownload(blob, name);
    setPendingDownload(false);
    setStatus(`已下载 ${name}（原文件已取回）`);
  } catch (err) {
    console.error(err);
    setStatus(`下载失败：${err && err.message ? err.message : err}`, true);
  } finally {
    els.download.disabled = false;
  }
}

// 「另存」：优先用 File System Access API 拿原文件句柄，之后每次保存都直接
// 写回那个文件，不再让用户反复点下载。浏览器不支持/拒绝授权就回落下载。
async function saveAs() {
  if (typeof window.showSaveFilePicker !== 'function') {
    setStatus('当前浏览器不支持直接另存，改为下载');
    return downloadDocx();
  }
  const suggested = /\.docx$/i.test(docName || '')
    ? docName
    : `${(doc && doc.meta && doc.meta.title) || 'document'}.docx`;
  try {
    const handle = await window.showSaveFilePicker({
      suggestedName: suggested,
      types: [{
        description: 'Word 文档',
        accept: { 'application/vnd.openxmlformats-officedocument.wordprocessingml.document': ['.docx'] },
      }],
    });
    fileHandle = handle;
    await save();
  } catch (err) {
    if (err && (err.name === 'AbortError' || /abort/i.test(String(err.name || '')))) {
      setStatus('已取消另存');
      return;
    }
    // 权限/API 崩了也要给出路：静默回落下载。
    console.warn('另存失败，回落下载', err);
    fileHandle = null;
    await downloadDocx();
  }
}

async function checkMcp() {
  els.mcpOut.textContent = '调用中…';
  try {
    const res = await fetch('/api/mcp', {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ name: 'doc_outline', args: {} }),
    });
    const payload = await res.json().catch(() => ({}));
    if (!res.ok || payload.ok !== true) throw new Error(payload.error || `HTTP ${res.status}`);
    els.mcpOut.textContent = JSON.stringify(payload.result, null, 2);
    setStatus('MCP doc_outline 正常');
  } catch (err) {
    els.mcpOut.textContent = `MCP 检查失败：${err && err.message ? err.message : err}`;
    setStatus('MCP 检查失败', true);
  }
}

function applyZoom(next) {
  zoom = Number(next) || 1;
  els.zoom.textContent = `${Math.round(zoom * 100)}%`;
  for (const btn of els.zoomGroup.querySelectorAll('button[data-zoom]')) {
    btn.classList.toggle('active', Number(btn.dataset.zoom) === zoom);
  }

  if (editor && typeof editor.setZoom === 'function') {
    editor.setZoom(zoom);
    if (editor.layout) layout = editor.layout;
    fitCanvasCss();
  } else if (renderFn && layout) {
    // 编辑器没有 zoom 扩展时，至少把静态画面按新比例重绘一次。
    // 注意：此时 Editor 的命中测试仍按原比例工作，点击定位可能在非 100% 下偏移。
    renderFn(canvas, layout, { zoom, dpr });
    fitCanvasCss();
  }

  updateStats();
  setStatus(`缩放 ${Math.round(zoom * 100)}%`);
}

function reload() {
  // 直接刷页面最稳：契约里的 Editor 没有 dispose()，复用同一块 canvas 重建
  // 编辑器会留下旧的事件监听。
  window.location.reload();
}

// ---------------------------------------------------------------------------
// 事件
// ---------------------------------------------------------------------------

function retryBoot() {
  hideError();
  if (editor && typeof editor.destroy === 'function') { try { editor.destroy(); } catch { /* ignore */ } }
  editor = null;
  if (pageRenderer && typeof pageRenderer.destroy === 'function') { try { pageRenderer.destroy(); } catch { /* ignore */ } }
  pageRenderer = null;
  layout = null;
  currentLayout = null;
  renderFn = null;
  layoutModRef = null;
  renderModRef = null;
  editorModRef = null;
  measureCache.clear();
  lastSrText = null;
  if (srSyncTimer) { clearTimeout(srSyncTimer); srSyncTimer = null; }
  if (els.sr) els.sr.textContent = '';
  if (docStage) {
    docStage.style.width = '';
    docStage.style.height = '';
  }
  boot();
}

els.save.addEventListener('click', () => save(false));
els.mcp.addEventListener('click', checkMcp);

// 工具栏 HTML 不在本轮改动范围，另存按钮在这里挂上去。
let saveAsBtn = null;
try {
  const actions = document.querySelector('.topbar .actions');
  saveAsBtn = document.createElement('button');
  saveAsBtn.type = 'button';
  saveAsBtn.id = 'btn-save-as';
  saveAsBtn.textContent = '另存';
  saveAsBtn.title = '另存到本地文件；之后保存会直接写回该文件';
  saveAsBtn.addEventListener('click', () => { saveAs(); });
  if (actions && els.save) actions.insertBefore(saveAsBtn, els.save);
  else if (actions) actions.appendChild(saveAsBtn);
} catch { /* 没有工具栏也不影响 Ctrl+S */ }

if (els.errorRetry) els.errorRetry.addEventListener('click', retryBoot);
els.reload.addEventListener('click', reload);

if (els.open) {
  els.open.addEventListener('click', () => {
    if (els.openInput) {
      els.openInput.value = '';
      els.openInput.click();
    }
  });
}
if (els.openInput) {
  els.openInput.addEventListener('change', () => {
    const file = els.openInput.files && els.openInput.files[0];
    openFile(file);
  });
}
if (els.download) els.download.addEventListener('click', downloadDocx);

// 画布区域拖拽打开文件
canvasWrap.addEventListener('dragover', (event) => {
  if (!event.dataTransfer) return;
  event.preventDefault();
  event.dataTransfer.dropEffect = 'copy';
  canvasWrap.classList.add('drop-active');
});
canvasWrap.addEventListener('dragleave', (event) => {
  if (event.target === canvasWrap) canvasWrap.classList.remove('drop-active');
});
canvasWrap.addEventListener('drop', (event) => {
  event.preventDefault();
  canvasWrap.classList.remove('drop-active');
  const file = event.dataTransfer && event.dataTransfer.files
    ? event.dataTransfer.files[0] : null;
  openFile(file);
});

// ---------------------------------------------------------------------------
// 格式工具栏
// ---------------------------------------------------------------------------

function toDocxColor(hex) {
  return String(hex || '#000000').replace('#', '').toUpperCase().padEnd(6, '0').slice(0, 6);
}

function setSelectValue(sel, value, labelFn) {
  if (!sel) return;
  if (!Array.from(sel.options).some((o) => o.value === value)) {
    const opt = document.createElement('option');
    opt.value = value;
    opt.textContent = labelFn ? labelFn(value) : value;
    sel.appendChild(opt);
  }
  sel.value = value;
}

const LINE_SPACING_LABEL = { 240: '1.0', 276: '1.15', 360: '1.5', 480: '2.0' };

function refreshToolbar(state) {
  if (!state) return;
  els.bold.classList.toggle('active', !!state.bold);
  els.italic.classList.toggle('active', !!state.italic);
  els.underline.classList.toggle('active', !!state.underline);
  if (state.font) setSelectValue(els.fontFamily, String(state.font));
  if (state.size != null) setSelectValue(els.fontSize, String(state.size), (v) => `${Number(v) / 2}pt`);
  if (state.color) {
    const hex = '#' + toDocxColor(state.color);
    els.fontColor.value = hex;
    els.colorDot.style.borderBottomColor = hex;
  }

  // 段落对齐：模型只有 left/center/right/justify
  const align = state.align === 'center' || state.align === 'right'
    ? state.align : (state.align === 'justify' ? 'justify' : 'left');
  els.alignLeft.classList.toggle('active', align === 'left');
  els.alignCenter.classList.toggle('active', align === 'center');
  els.alignRight.classList.toggle('active', align === 'right');
  els.alignJustify.classList.toggle('active', align === 'justify');

  // 行距下拉：只列 1.0/1.15/1.5/2.0，遇到别的值临时补一项
  if (els.lineSpacing) {
    const lv = String(Number(state.lineValue) || 240);
    if (!Array.from(els.lineSpacing.options).some((o) => o.value === lv)) {
      const opt = document.createElement('option');
      opt.value = lv;
      opt.textContent = LINE_SPACING_LABEL[lv] || `${(Number(lv) / 240).toFixed(2)}`;
      els.lineSpacing.appendChild(opt);
    }
    els.lineSpacing.value = lv;
  }

  els.indentFirst.classList.toggle('active', Number(state.indentFirst) > 0);

  // 表格工具只在光标进表格时出现
  if (els.tableTools) els.tableTools.hidden = !state.inTable;
}

// 点按钮别把输入焦点从隐藏 textarea 上抢走；所有按钮统一处理
function keepEditorFocus() {
  if (editor && typeof editor.focus === 'function') editor.focus();
}

document.addEventListener('mousedown', (event) => {
  const btn = event.target && event.target.closest && event.target.closest('button');
  if (!btn) return;
  event.preventDefault();
  keepEditorFocus();
}, true);

els.bold.addEventListener('click', () => {
  if (editor) editor.applyFormat({ bold: !editor.getFormatState().bold });
});
els.italic.addEventListener('click', () => {
  if (editor) editor.applyFormat({ italic: !editor.getFormatState().italic });
});
els.underline.addEventListener('click', () => {
  if (editor) editor.applyFormat({ underline: !editor.getFormatState().underline });
});

// 段落格式：对齐 / 行距 / 首行缩进
for (const [el, value] of [
  [els.alignLeft, 'left'], [els.alignCenter, 'center'],
  [els.alignRight, 'right'], [els.alignJustify, 'justify'],
]) {
  if (!el) continue;
  el.addEventListener('click', () => {
    if (editor) editor.applyParaFormat({ align: value });
    setStatus(`段落对齐：${value}`);
  });
}
if (els.lineSpacing) {
  els.lineSpacing.addEventListener('change', () => {
    const lineValue = Number(els.lineSpacing.value) || 240;
    if (editor) editor.applyParaFormat({ lineRule: 'auto', lineValue });
    setStatus(`行距 ${LINE_SPACING_LABEL[lineValue] || (lineValue / 240).toFixed(2)}`);
    setTimeout(keepEditorFocus, 0);
  });
}
if (els.indentFirst) {
  els.indentFirst.addEventListener('click', () => {
    if (!editor) return;
    const state = editor.getFormatState();
    const on = Number(state.indentFirst) > 0;
    // 2 字符 = 2 × 字号(pt)；size 是半磅，所以 twips = size × 20
    const sizeHalfPt = Number(state.size) || 21;
    editor.applyParaFormat({ indentFirst: on ? 0 : sizeHalfPt * 20 });
    setStatus(on ? '取消首行缩进' : '首行缩进 2 字符');
  });
}

// 表格结构：增删行列
function runTableOp(fn, okText) {
  if (!editor) return;
  const ok = fn();
  if (!ok) {
    setStatus(editor.lastTableError || '表格操作失败', true);
  } else {
    setStatus(okText);
  }
  setTimeout(keepEditorFocus, 0);
}
if (els.rowInsert) {
  els.rowInsert.addEventListener('click', () => runTableOp(() => editor.insertRow('below'), '已在下方插入一行'));
}
if (els.rowDelete) {
  els.rowDelete.addEventListener('click', () => runTableOp(() => editor.deleteRow(), '已删除当前行'));
}
if (els.colInsert) {
  els.colInsert.addEventListener('click', () => runTableOp(() => editor.insertCol('right'), '已在右侧插入一列'));
}
if (els.colDelete) {
  els.colDelete.addEventListener('click', () => runTableOp(() => editor.deleteCol(), '已删除当前列'));
}
els.fontFamily.addEventListener('change', () => {
  if (editor) editor.applyFormat({ font: els.fontFamily.value });
  setTimeout(keepEditorFocus, 0);
});
els.fontSize.addEventListener('change', () => {
  if (editor) editor.applyFormat({ size: Number(els.fontSize.value) });
  setTimeout(keepEditorFocus, 0);
});
// 取色器：用独立按钮程序化打开。不要用 <label> 包 input —— 点 label 会把 click
// 转发给 input，取色盘会开了又立刻关，表现就是"点了没反应"。
els.btnColor.addEventListener('click', () => {
  try { els.fontColor.click(); } catch { /* ignore */ }
});

els.fontColor.addEventListener('input', () => {
  if (!editor) return;
  const sel = editor.getSelection && editor.getSelection();
  const hasRange = !!sel && (sel.anchor.blockId !== sel.focus.blockId
    || sel.anchor.runIndex !== sel.focus.runIndex
    || sel.anchor.charIndex !== sel.focus.charIndex);
  editor.applyFormat({ color: toDocxColor(els.fontColor.value) });
  setStatus(hasRange ? `已改字体颜色 #${toDocxColor(els.fontColor.value)}` : '颜色已选，接下来输入的字生效');
});
els.fontColor.addEventListener('change', () => setTimeout(keepEditorFocus, 0));

// ---------------------------------------------------------------------------
// 插入图片
// ---------------------------------------------------------------------------

function fileToDataUrl(file) {
  return new Promise((resolve, reject) => {
    const fr = new FileReader();
    fr.onload = () => resolve(String(fr.result));
    fr.onerror = () => reject(fr.error || new Error('读取文件失败'));
    fr.readAsDataURL(file);
  });
}

function loadImageEl(src) {
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => resolve(null);
    img.src = src;
  });
}

els.btnImage.addEventListener('click', () => els.imageInput.click());
els.imageInput.addEventListener('change', async () => {
  const file = els.imageInput.files && els.imageInput.files[0];
  els.imageInput.value = '';
  if (!file || !editor) return;
  if (file.size > 8 * 1024 * 1024) {
    setStatus('图片太大（上限 8MB）', true);
    return;
  }
  setStatus('插入图片…');
  try {
    const src = await fileToDataUrl(file);
    const img = await loadImageEl(src);
    const TEXT_WIDTH_PX = 553;   // A4 宽 793.5px 减左右边距各 120px
    let w = img && img.naturalWidth ? img.naturalWidth : 300;
    let h = img && img.naturalHeight ? img.naturalHeight : 200;
    if (w > TEXT_WIDTH_PX) { h = Math.round(h * TEXT_WIDTH_PX / w); w = TEXT_WIDTH_PX; }
    const EMU_PER_PX = 9525;
    editor.insertImage({
      type: 'image',
      relId: null,
      width: Math.round(w * EMU_PER_PX),
      height: Math.round(h * EMU_PER_PX),
      src,
    });
    setStatus(`已插入图片 ${w}×${h}px`);
    setTimeout(keepEditorFocus, 0);
  } catch (err) {
    setStatus('插入图片失败：' + (err && err.message ? err.message : err), true);
    setTimeout(keepEditorFocus, 0);
  }
});

els.zoomGroup.addEventListener('click', (event) => {
  const btn = event.target.closest('button[data-zoom]');
  if (!btn) return;
  applyZoom(Number(btn.dataset.zoom));
});

document.addEventListener('keydown', (event) => {
  if ((event.ctrlKey || event.metaKey) && String(event.key).toLowerCase() === 's') {
    event.preventDefault();
    if (event.shiftKey) saveAs();
    else save();
  }
});

window.addEventListener('beforeunload', (event) => {
  // 浏览器不展示自定义文案，但 returnValue 保留区分：未保存 vs 已存服务器未取回。
  const warning = closeWarningText();
  if (!warning) return;
  event.preventDefault();
  event.returnValue = warning;
});

boot();
window.__docxai = {
  get doc() { return doc; },
  get layout() { return layout; },
  get editor() { return editor; },
  get pageRenderer() { return pageRenderer; },
  get baseRev() { return baseRev; },
  get baseNonce() { return baseNonce; },
  get dirty() { return dirty; },
  get pendingDownload() { return pendingDownload; },
  get fileHandle() { return fileHandle; },
  get lastObservedRev() { return lastObservedRev; },
  closeWarningText,
  draft: {
    key: DRAFT_KEY,
    get: () => draftGet(DRAFT_KEY),
    put: (value) => draftPut(DRAFT_KEY, value),
    clear: () => draftDelete(DRAFT_KEY),
  },
  boot,
  save,
  saveAs,
  openFile,
  download: downloadDocx,
};
