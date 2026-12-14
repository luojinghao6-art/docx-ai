// web/pdf-app.mjs — /pdf 页面：按需渲染 canvas + 缩放 + 页码导航。
//
// 依赖服务端：
//   GET /api/pdf/file -> application/pdf
//   GET /vendor/pdfjs/...（pdf.js 与字体/CMap 资源）
//
// 性能策略（100 页文档）：
//   * 打开时只量页尺寸、建占位 div，渲染首屏附近 1~3 页；
//   * IntersectionObserver 在距视口 1 屏内触发按页渲染；
//   * 离视口超过 2 屏的页把 canvas 缩成 1×1 释放位图，回到附近重渲；
//   * 缩放/窗口宽度变化只重渲可见页，其余页标记 stale。
//
// v1 只做 canvas 渲染，不做可选中文本层。

const $ = (id) => document.getElementById(id);

const els = {
  viewer: $('viewer'),
  pages: $('pages'),
  loading: $('loading'),
  status: $('status'),
  pageNum: $('page-num'),
  pageCount: $('page-count'),
  prev: $('prev'),
  next: $('next'),
  zoomGroup: $('zoom-group'),
  download: $('download'),
  open: $('open'),
  openInput: $('open-input'),
  scanBanner: $('scan-banner'),
  error: $('pdfError'),
  errorReason: $('pdfErrorReason'),
  retry: $('pdfRetry'),
};

// 仓库实际的 vendored 布局在 /vendor/pdfjs/ 根下；build/ 是部分 pdf.js
// 发行包的布局，作为兼容回退。顺序按存在性优先，避免无谓的 404。
const PDFJS_CANDIDATES = [
  '/vendor/pdfjs/pdf.min.mjs',
  '/vendor/pdfjs/build/pdf.min.mjs',
];

// 渲染/释放窗口（单位：视口高度）。
const RENDER_AHEAD_SCREENS = 1.5;
const RELEASE_BEHIND_SCREENS = 2;
const MAX_DPR = 2;
const FIRST_RENDER_TIMEOUT = 8000;
const MODULE_T0 = performance.now();

let pdfjsLib = null;
let pdfDoc = null;
let zoom = 1;
let currentPage = 1;
let generation = 0;
let activeTasks = new Set();
let lastViewerWidth = 0;
let resizeTimer = 0;
let scrollRaf = 0;
let renderBusy = 0;
let passwordCancelled = false;

// 每页的 DOM/渲染状态。index 0 对应第 1 页。
let pageInfos = [];
let defaultBase = { width: 595.2756, height: 841.8898 };
let observer = null;
let queue = [];
let pumping = false;
let openMs = null;
let lastZoomMs = null;
let lastPruneAt = 0;
let currentPdfName = 'sample1.pdf';

async function importPdfjs() {
  let lastErr = null;
  for (const url of PDFJS_CANDIDATES) {
    try {
      const lib = await import(url);
      const base = url.slice(0, url.lastIndexOf('/') + 1);
      lib.GlobalWorkerOptions.workerSrc = `${base}pdf.worker.min.mjs`;
      return lib;
    } catch (err) {
      lastErr = err;
    }
  }
  throw new Error(`pdf.js 加载失败：${lastErr?.message || lastErr || 'unknown'}`);
}

function hideLoading() {
  if (els.loading) els.loading.hidden = true;
}

function showLoading() {
  hideError();
  if (!els.loading) return;
  els.loading.hidden = false;
  els.loading.classList.remove('error');
  els.loading.textContent = '加载 PDF…';
}

function hideError() {
  if (els.error) els.error.hidden = true;
}

// 给用户看的只有人话；原始 message / stack 一律只进 console。
function humanizeError(err) {
  const msg = err && err.message ? err.message : String(err || '');
  if (err && (err.name === 'PasswordException' || err.code === 1)) {
    return '该 PDF 已加密，需要密码才能打开。';
  }
  if (/取消输入密码/.test(msg)) return '已取消输入密码，PDF 未打开。';
  const http = /HTTP\s*(\d{3})/i.exec(msg);
  if (http) return `服务端返回了 HTTP ${http[1]}，请稍后重试。`;
  if (/Failed to fetch|NetworkError|Load failed|pdf\.js 加载失败/i.test(msg)) {
    return '连不上服务端或 pdf.js 没加载成功，请重试。';
  }
  return '发生了一个错误，请重试；详细信息已输出到控制台。';
}

function showError(err) {
  console.error(err);
  if (els.errorReason) els.errorReason.textContent = humanizeError(err);
  if (els.error) els.error.hidden = false;
  hideLoading();
  els.status.textContent = '加载失败';
}

function paperWidth() {
  const gutter = window.innerWidth <= 620 ? 20 : 40;
  return Math.max(120, Math.floor(els.viewer.clientWidth - gutter));
}

function setCurrentPage(n, force = false) {
  const total = pdfDoc?.numPages || 0;
  if (!total) return;
  const clamped = Math.min(Math.max(1, n), total);
  if (!force && clamped === currentPage) return;
  currentPage = clamped;
  els.pageNum.textContent = String(clamped);
  els.prev.disabled = clamped <= 1;
  els.next.disabled = clamped >= total;
}

function updateCurrentPage(force = false) {
  const total = pdfDoc?.numPages || 0;
  if (!total) return;
  const children = els.pages.children;
  if (!children.length) return;

  const viewerRect = els.viewer.getBoundingClientRect();
  const probe = viewerRect.top + Math.min(160, els.viewer.clientHeight * 0.3);
  let n = 1;
  for (let i = 0; i < children.length; i += 1) {
    if (children[i].getBoundingClientRect().top <= probe) n = i + 1;
    else break;
  }

  // 滚到底时强制显示最后一页，避免页高不足时判断滞后。
  const atBottom = els.viewer.scrollTop + els.viewer.clientHeight
    >= els.viewer.scrollHeight - 4;
  if (atBottom) n = total;

  setCurrentPage(n, force);
}

function scrollToPage(n, smooth = true) {
  const el = els.pages.children[n - 1];
  if (!el) return;
  const viewerRect = els.viewer.getBoundingClientRect();
  const elRect = el.getBoundingClientRect();
  const top = els.viewer.scrollTop + (elRect.top - viewerRect.top) - 24;
  if (smooth) {
    els.viewer.scrollTo({ top, behavior: 'smooth' });
  } else {
    const previous = els.viewer.style.scrollBehavior;
    els.viewer.style.scrollBehavior = 'auto';
    els.viewer.scrollTo({ top });
    els.viewer.style.scrollBehavior = previous;
  }
}

// ---------------------------------------------------------------------------
// 尺寸计算 / 占位
// ---------------------------------------------------------------------------

function pageSize(info, width) {
  const base = info.base || defaultBase;
  const scale = (width / base.width) * zoom;
  return {
    scale,
    cssW: Math.max(1, Math.floor(base.width * scale)),
    cssH: Math.max(1, Math.floor(base.height * scale)),
  };
}

function applySize(info, width) {
  const m = pageSize(info, width);
  info.el.style.width = `${m.cssW}px`;
  info.el.style.height = `${m.cssH}px`;
  if (info.canvas) {
    info.canvas.style.width = `${m.cssW}px`;
    info.canvas.style.height = `${m.cssH}px`;
  }
  return m;
}

function distanceFromViewport(info) {
  const viewerRect = els.viewer.getBoundingClientRect();
  const rect = info.el.getBoundingClientRect();
  if (rect.bottom < viewerRect.top) return viewerRect.top - rect.bottom;
  if (rect.top > viewerRect.bottom) return rect.top - viewerRect.bottom;
  return 0;
}

function isWanted(info) {
  const vh = els.viewer.clientHeight || 1;
  return distanceFromViewport(info) <= vh * RENDER_AHEAD_SCREENS;
}

// ---------------------------------------------------------------------------
// 位图生命周期
// ---------------------------------------------------------------------------

function releaseBitmap(info) {
  if (!info) return;
  if (info.task) {
    try { info.task.cancel(); } catch { /* 已结束 */ }
  }
  if (info.canvas) {
    // 缩到 1×1 会立刻释放该 canvas 的 backing store；隐藏起来避免拉伸的
    // 单像素被画到页面上，回来时 renderPage 会把尺寸和像素一起补回。
    info.canvas.width = 1;
    info.canvas.height = 1;
    info.canvas.style.display = 'none';
  }
  info.rendered = false;
  info.stale = true;
}

function pruneFarPages() {
  const vh = els.viewer.clientHeight || 1;
  const limit = vh * RELEASE_BEHIND_SCREENS;
  for (const info of pageInfos) {
    if (!info.rendered && !info.task) continue;
    if (distanceFromViewport(info) > limit) releaseBitmap(info);
  }
}

function cancelAll() {
  for (const info of pageInfos) {
    if (info.task) {
      try { info.task.cancel(); } catch { /* 已结束 */ }
    }
    info.queued = false;
  }
  queue.length = 0;
  for (const task of activeTasks) {
    try { task.cancel(); } catch { /* 已结束 */ }
  }
  activeTasks.clear();
}

// ---------------------------------------------------------------------------
// 渲染队列：串行喂给 pdf.js，避免同时抢 worker；同一页在当前代只渲一次。
// ---------------------------------------------------------------------------

function enqueue(info, gen) {
  if (!info || gen !== generation) return;
  if (info.rendered || info.queued || info.task) return;
  info.queued = true;
  queue.push({ info, gen });
  pump();
}

function enqueueVisible(gen) {
  for (const info of pageInfos) {
    if (info.rendered || info.queued || info.task) continue;
    if (isWanted(info)) enqueue(info, gen);
  }
}

function pump() {
  if (pumping) return;
  pumping = true;
  renderBusy += 1;
  (async () => {
    try {
      while (queue.length) {
        const { info, gen } = queue.shift();
        info.queued = false;
        if (gen !== generation || info.rendered || info.task) continue;
        if (!isWanted(info)) continue;
        try {
          await renderPage(info, gen);
        } catch (err) {
          if (err?.name !== 'RenderingCancelledException' && gen === generation) {
            console.error(`[pdf] 第 ${info.num} 页渲染失败`, err);
          }
        }
      }
    } finally {
      pumping = false;
      renderBusy -= 1;
      // 期间若又入队（滚动/缩放/重排），继续消化。
      if (queue.length) pump();
    }
  })();
}

async function renderPage(info, gen) {
  if (!pdfDoc || gen !== generation) return;
  if (info.rendered || info.task) return;

  const page = await pdfDoc.getPage(info.num);
  if (gen !== generation) return;

  const baseViewport = page.getViewport({ scale: 1 });
  info.base = { width: baseViewport.width, height: baseViewport.height };

  const m = applySize(info, paperWidth());
  const dpr = Math.min(window.devicePixelRatio || 1, MAX_DPR);

  let canvas = info.canvas;
  if (!canvas) {
    canvas = document.createElement('canvas');
    canvas.setAttribute('aria-hidden', 'true');
    info.canvas = canvas;
    info.el.appendChild(canvas);
  }
  canvas.style.display = 'block';
  canvas.style.width = `${m.cssW}px`;
  canvas.style.height = `${m.cssH}px`;

  const viewport = page.getViewport({ scale: m.scale });
  canvas.width = Math.max(1, Math.floor(viewport.width * dpr));
  canvas.height = Math.max(1, Math.floor(viewport.height * dpr));

  const ctx = canvas.getContext('2d', { alpha: false });
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, canvas.width, canvas.height);

  const renderParams = { canvasContext: ctx, viewport };
  // 注意：transform 不能传 null —— pdf.js 会静默画空白（实测 ink=0），
  // 要么不传这个字段，要么传完整数组。
  if (dpr !== 1) renderParams.transform = [dpr, 0, 0, dpr, 0, 0];

  const task = page.render(renderParams);
  info.task = task;
  activeTasks.add(task);
  try {
    await task.promise;
    if (gen === generation) {
      info.rendered = true;
      info.stale = false;
      fillSrText(info);
    }
  } catch (err) {
    if (err?.name !== 'RenderingCancelledException') throw err;
  } finally {
    info.task = null;
    activeTasks.delete(task);
  }
}

// 每页渲染完成后把文本层塞进该页的 .sr-only：读屏可读、Ctrl+F 可搜，
// canvas 本身已经 aria-hidden。
async function fillSrText(info) {
  if (!info || !info.srEl || !pdfDoc) return;
  try {
    const page = await pdfDoc.getPage(info.num);
    const content = await page.getTextContent();
    const parts = [];
    for (const item of content.items || []) {
      if (typeof item.str !== 'string') continue;
      parts.push(item.str);
      if (item.hasEOL) parts.push('\n');
    }
    const text = parts.join('')
      .replace(/[ \t]+\n/g, '\n')
      .replace(/\n{3,}/g, '\n\n')
      .trim();
    if (text && info.srEl.textContent !== text) info.srEl.textContent = text;
  } catch {
    /* 文本层是增强项，失败不影响页面渲染 */
  }
}

function waitForFirstRender(gen) {
  return new Promise((resolve) => {
    const started = performance.now();
    const tick = () => {
      if (gen !== generation) { resolve(false); return; }
      if (pageInfos.some((info) => info.rendered)) { resolve(true); return; }
      if (performance.now() - started > FIRST_RENDER_TIMEOUT) { resolve(false); return; }
      setTimeout(tick, 8);
    };
    tick();
  });
}

function waitIdle(timeout = 8000) {
  return new Promise((resolve) => {
    const started = performance.now();
    const tick = () => {
      if ((!pumping && queue.length === 0) || performance.now() - started > timeout) {
        resolve(!pumping && queue.length === 0);
        return;
      }
      setTimeout(tick, 8);
    };
    tick();
  });
}

// ---------------------------------------------------------------------------
// 首屏构建 / 重排
// ---------------------------------------------------------------------------

async function buildPages() {
  const gen = ++generation;
  cancelAll();
  if (observer) { observer.disconnect(); observer = null; }

  const width = paperWidth();
  lastViewerWidth = els.viewer.clientWidth;
  els.pages.replaceChildren();

  const total = pdfDoc.numPages;
  const dims = new Array(total + 1);
  for (let i = 1; i <= total; i += 1) {
    try {
      const page = await pdfDoc.getPage(i);
      const viewport = page.getViewport({ scale: 1 });
      dims[i] = { width: viewport.width, height: viewport.height };
    } catch {
      dims[i] = null;
    }
    if (gen !== generation) return;
  }
  defaultBase = dims[1] || defaultBase;

  const infos = [];
  const frag = document.createDocumentFragment();
  for (let i = 1; i <= total; i += 1) {
    const el = document.createElement('div');
    el.className = 'page';
    el.dataset.page = String(i);
    const sr = document.createElement('div');
    sr.className = 'sr-only';
    sr.dataset.pageSr = String(i);
    el.appendChild(sr);
    const info = {
      num: i,
      el,
      srEl: sr,
      canvas: null,
      base: dims[i] || defaultBase,
      rendered: false,
      stale: true,
      queued: false,
      task: null,
    };
    const m = pageSize(info, width);
    el.style.width = `${m.cssW}px`;
    el.style.height = `${m.cssH}px`;
    frag.appendChild(el);
    infos.push(info);
  }
  pageInfos = infos;
  els.pages.appendChild(frag);

  // 视口上下各 1 屏内触发渲染；离得远的页不建 canvas。
  observer = new IntersectionObserver((entries) => {
    for (const entry of entries) {
      if (!entry.isIntersecting) continue;
      const info = pageInfos[Number(entry.target.dataset.page) - 1];
      if (info) enqueue(info, generation);
    }
  }, {
    root: els.viewer,
    rootMargin: `${RENDER_AHEAD_SCREENS * 100}% 0px ${RENDER_AHEAD_SCREENS * 100}% 0px`,
    threshold: 0,
  });
  for (const info of pageInfos) observer.observe(info.el);

  enqueueVisible(gen);
  await waitForFirstRender(gen);
  // 滚动条出现会改变 clientWidth；把它当作新基线，避免 ResizeObserver
  // 误判为用户缩放而再重排一遍。
  lastViewerWidth = els.viewer.clientWidth;
}

async function reflow(anchor = currentPage) {
  if (!pdfDoc || !pageInfos.length) return;
  const gen = ++generation;
  cancelAll();

  const width = paperWidth();
  const vh = els.viewer.clientHeight || 1;
  const releaseLimit = vh * RELEASE_BEHIND_SCREENS;
  for (const info of pageInfos) {
    applySize(info, width);
    if (info.canvas && info.rendered) {
      // 内容尺寸变了：近处的 canvas 先拉伸显示（避免白闪），标记未渲染；
      // 远处的直接释放位图。
      info.rendered = false;
      info.stale = true;
      if (distanceFromViewport(info) > releaseLimit) releaseBitmap(info);
    }
  }

  scrollToPage(anchor, false);
  setCurrentPage(anchor, true);
  enqueueVisible(gen);
  pump();
  await waitIdle();
  lastViewerWidth = els.viewer.clientWidth;
}

// ---------------------------------------------------------------------------
// 交互
// ---------------------------------------------------------------------------

function prevPage() {
  if (!pdfDoc || currentPage <= 1) return;
  const target = currentPage - 1;
  setCurrentPage(target, true);
  scrollToPage(target, true);
}

function nextPage() {
  if (!pdfDoc || currentPage >= pdfDoc.numPages) return;
  const target = currentPage + 1;
  setCurrentPage(target, true);
  scrollToPage(target, true);
}

function normalizeZoom(value) {
  const n = Number(value);
  if (!Number.isFinite(n) || n <= 0) return null;
  return n > 10 ? n / 100 : n;
}

async function setZoom(value) {
  const next = normalizeZoom(value);
  if (!next || !pdfDoc || next === zoom) return zoom;
  zoom = next;
  for (const b of els.zoomGroup.querySelectorAll('[data-zoom]')) {
    b.classList.toggle('active', Math.abs(Number(b.dataset.zoom) - zoom) < 1e-6);
  }
  const started = performance.now();
  await reflow(currentPage);
  lastZoomMs = performance.now() - started;
  return lastZoomMs;
}

function bindUi() {
  els.prev.addEventListener('click', prevPage);
  els.next.addEventListener('click', nextPage);
  if (els.retry) els.retry.addEventListener('click', () => { retryLoad(); });

  if (els.open && els.openInput) {
    els.open.addEventListener('click', () => {
      els.openInput.value = '';
      els.openInput.click();
    });
    els.openInput.addEventListener('change', () => {
      const file = els.openInput.files && els.openInput.files[0];
      openLocalFile(file);
    });
  }

  // 拖拽打开：拖进整个 viewer 都算，别让浏览器把 PDF 当导航打开。
  let dragDepth = 0;
  const clearDrag = () => {
    dragDepth = 0;
    els.viewer.style.outline = '';
    els.viewer.style.outlineOffset = '';
  };
  els.viewer.addEventListener('dragenter', (event) => {
    if (!event.dataTransfer) return;
    event.preventDefault();
    dragDepth += 1;
    els.viewer.style.outline = '3px dashed #2563eb';
    els.viewer.style.outlineOffset = '-10px';
  });
  els.viewer.addEventListener('dragover', (event) => {
    if (!event.dataTransfer) return;
    event.preventDefault();
    event.dataTransfer.dropEffect = 'copy';
  });
  els.viewer.addEventListener('dragleave', (event) => {
    if (!event.dataTransfer) return;
    dragDepth = Math.max(0, dragDepth - 1);
    if (!dragDepth) clearDrag();
  });
  els.viewer.addEventListener('drop', (event) => {
    event.preventDefault();
    clearDrag();
    const file = event.dataTransfer && event.dataTransfer.files
      ? event.dataTransfer.files[0] : null;
    openLocalFile(file);
  });

  els.zoomGroup.addEventListener('click', async (event) => {
    const btn = event.target.closest('[data-zoom]');
    if (!btn || !pdfDoc) return;
    const next = Number(btn.dataset.zoom);
    if (!Number.isFinite(next) || next === zoom) return;
    await setZoom(next);
  });

  els.download.addEventListener('click', async () => {
    const label = els.download.textContent;
    els.download.disabled = true;
    els.download.textContent = '下载中…';
    try {
      const res = await fetch('/api/pdf/file', { cache: 'no-store' });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const blob = await res.blob();
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = currentPdfName || 'sample1.pdf';
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 10000);
    } catch (err) {
      els.status.textContent = `下载失败：${err?.message || err}`;
    } finally {
      els.download.disabled = false;
      els.download.textContent = label;
    }
  });

  els.viewer.addEventListener('scroll', () => {
    if (scrollRaf) return;
    scrollRaf = requestAnimationFrame(() => {
      scrollRaf = 0;
      updateCurrentPage();
      const now = performance.now();
      if (now - lastPruneAt > 250) {
        lastPruneAt = now;
        pruneFarPages();
      }
    });
  }, { passive: true });

  document.addEventListener('keydown', (event) => {
    if (event.altKey || event.ctrlKey || event.metaKey) return;
    const tag = document.activeElement?.tagName;
    if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return;
    if (event.key === 'ArrowLeft' || event.key === 'PageUp') {
      event.preventDefault();
      prevPage();
    } else if (event.key === 'ArrowRight' || event.key === 'PageDown') {
      event.preventDefault();
      nextPage();
    } else if (event.key === 'Home') {
      event.preventDefault();
      setCurrentPage(1, true);
      scrollToPage(1, true);
    } else if (event.key === 'End') {
      event.preventDefault();
      if (pdfDoc) {
        setCurrentPage(pdfDoc.numPages, true);
        scrollToPage(pdfDoc.numPages, true);
      }
    }
  });

  // 容器宽度变化（窗口缩放、侧栏开合）后按当前页重排，不重建 DOM。
  const ro = new ResizeObserver(() => {
    if (!pdfDoc) return;
    clearTimeout(resizeTimer);
    resizeTimer = setTimeout(checkViewerWidth, 160);
  });
  ro.observe(els.viewer);
}

function checkViewerWidth() {
  if (!pdfDoc) return;
  if (pumping || queue.length) {
    resizeTimer = setTimeout(checkViewerWidth, 120);
    return;
  }
  // 滚动条出现/消失只会让 clientWidth 变 1~15px，超过 1px 才算真正的窗口缩放。
  if (Math.abs(els.viewer.clientWidth - lastViewerWidth) <= 1) return;
  const anchor = currentPage;
  reflow(anchor).catch(showError);
}

async function describeDoc() {
  let title = '';
  try {
    const info = (await pdfDoc.getMetadata())?.info || {};
    title = typeof info.Title === 'string' ? info.Title.trim() : '';
  } catch { /* 元数据可选 */ }
  return title ? `${title} · ${pdfDoc.numPages} 页` : `${pdfDoc.numPages} 页`;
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

// 扫描件判定：有页面但提取不到任何字符，搜索/选中都不存在，只能看。
async function updateScanBanner() {
  if (!els.scanBanner) return;
  try {
    const res = await fetch('/api/pdf/info', { cache: 'no-store' });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const info = await res.json();
    if (info && typeof info.name === 'string' && info.name) currentPdfName = info.name;
    const chars = Number(info && info.textChars) || 0;
    const pages = Number(info && info.pageCount) || 0;
    els.scanBanner.hidden = !(pages > 0 && chars === 0);
  } catch {
    els.scanBanner.hidden = true;
  }
}

function fileToBase64(file) {
  return new Promise((resolve, reject) => {
    const fr = new FileReader();
    fr.onload = () => {
      const text = String(fr.result || '');
      const comma = text.indexOf(',');
      resolve(comma >= 0 ? text.slice(comma + 1) : text);
    };
    fr.onerror = () => reject(fr.error || new Error('读取文件失败'));
    fr.readAsDataURL(file);
  });
}

async function openLocalFile(file) {
  if (!file) return;
  if (!/\.pdf$/i.test(String(file.name || ''))) {
    els.status.textContent = '只支持 .pdf 文件';
    return;
  }
  if (file.size > 20 * 1024 * 1024) {
    els.status.textContent = '文件超过 20MB，打不开';
    return;
  }
  showLoading();
  els.loading.textContent = `正在打开 ${file.name}…`;
  els.status.textContent = `正在打开 ${file.name}…`;
  try {
    const dataBase64 = await fileToBase64(file);
    const res = await fetch('/api/pdf/open', {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ name: file.name, dataBase64 }),
    });
    const payload = await res.json().catch(() => ({}));
    if (!res.ok || payload.ok !== true) {
      throw new Error(payload.error || `HTTP ${res.status}`);
    }
    currentPdfName = payload.name || file.name;
    // 服务端 pdfState 已经换成这一份，重新走 loadPdf 从 /api/pdf/file 取。
    await retryLoad();
    if (pdfDoc) {
      els.status.textContent = `${currentPdfName} · ${pdfDoc.numPages} 页`;
    }
  } catch (err) {
    showError(err);
  }
}

// ---------------------------------------------------------------------------
// 调试/测试探针（只读为主）
// ---------------------------------------------------------------------------

function stats() {
  let bitmapBytes = 0;
  let canvasCount = 0;
  let rendered = 0;
  for (const info of pageInfos) {
    const c = info.canvas;
    if (c && c.width > 1 && c.height > 1) {
      canvasCount += 1;
      bitmapBytes += c.width * c.height * 4;
    }
    if (info.rendered) rendered += 1;
  }
  return {
    pages: pageInfos.length,
    canvasCount,
    rendered,
    bitmapBytes,
    bitmapMB: Math.round((bitmapBytes / 1048576) * 10) / 10,
    zoom,
    currentPage,
    openMs,
    lastZoomMs,
    scrollTop: els.viewer.scrollTop,
    viewerH: els.viewer.clientHeight,
  };
}

window.__pdf = {
  get pages() {
    return pageInfos.map((info) => ({
      num: info.num,
      el: info.el,
      canvas: info.canvas,
      rendered: info.rendered,
      stale: info.stale,
    }));
  },
  get viewer() { return els.viewer; },
  get zoom() { return zoom; },
  get currentPage() { return currentPage; },
  get openMs() { return openMs; },
  get lastZoomMs() { return lastZoomMs; },
  set lastZoomMs(v) { lastZoomMs = v; },
  stats,
  setZoom,
  nextPage,
  prevPage,
  scrollToPage,
  openLocalFile,
  reload: retryLoad,
};

async function loadPdf() {
  showLoading();
  els.status.textContent = '加载中…';
  try {
    if (!pdfjsLib) pdfjsLib = await importPdfjs();

    const res = await fetch('/api/pdf/file', { cache: 'no-store' });
    if (!res.ok) throw new Error(`/api/pdf/file -> HTTP ${res.status}`);
    const contentType = res.headers.get('content-type') || '';
    if (contentType.includes('application/json')) {
      const body = await res.json().catch(() => null);
      throw new Error(body?.error || '服务端没有返回 PDF');
    }
    currentPdfName = fileNameFromDisposition(
      res.headers.get('content-disposition'),
      currentPdfName || 'sample1.pdf',
    );

    const data = new Uint8Array(await res.arrayBuffer());
    passwordCancelled = false;
    let task = null;
    task = pdfjsLib.getDocument({
      data,
      isEvalSupported: false,
      // 不要传 disableFontFace:true —— 这份 PDF 用 CID 字体，
      // 禁用字体渲染后 canvas 会静默空白（实测 ink=0）。
      standardFontDataUrl: '/vendor/pdfjs/standard_fonts/',
      cMapUrl: '/vendor/pdfjs/cmaps/',
      cMapPacked: true,
      // 加密 PDF 的入口：reason=1 需要密码，2 密码错误；都给用户一次重试机会。
      onPassword: (updatePassword, reason) => {
        if (passwordCancelled) return;
        const hint = reason === 2 ? '密码错误，请重试。\n' : '';
        const pwd = window.prompt(`${hint}该 PDF 已加密，请输入打开密码：`);
        if (pwd == null) {
          passwordCancelled = true;
          try { task?.destroy(); } catch { /* worker 已关闭 */ }
          return;
        }
        updatePassword(pwd);
      },
    });
    pdfDoc = await task.promise;

    els.pageCount.textContent = String(pdfDoc.numPages);
    // 状态栏先给用户能认出来的文件名，PDF 内部 Title 放 title 提示里，别盖掉文件名。
    const described = await describeDoc();
    els.status.textContent = `${currentPdfName} · ${pdfDoc.numPages} 页`;
    els.status.title = described;

    await buildPages();
    hideLoading();
    await updateScanBanner();
    updateCurrentPage(true);

    const t0 = typeof window.__pdfOpenT0 === 'number' ? window.__pdfOpenT0 : MODULE_T0;
    openMs = performance.now() - t0;
  } catch (err) {
    showError(passwordCancelled ? new Error('已取消输入密码，PDF 未打开。') : err);
  }
}

async function retryLoad() {
  hideError();
  if (els.scanBanner) els.scanBanner.hidden = true;
  generation += 1;
  cancelAll();
  try { if (pdfDoc) await pdfDoc.destroy(); } catch { /* ignore */ }
  pdfDoc = null;
  if (observer) { observer.disconnect(); observer = null; }
  pageInfos = [];
  els.pages.replaceChildren();
  currentPage = 1;
  els.pageNum.textContent = '–';
  els.pageCount.textContent = '–';
  els.prev.disabled = true;
  els.next.disabled = true;
  passwordCancelled = false;
  await loadPdf();
}

function init() {
  bindUi();
  loadPdf();
}

init();
