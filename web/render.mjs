// web/render.mjs — Canvas 渲染器（模块 4）
//
// 职责：只把布局层（web/layout.mjs）产出的 Item 画出来。
// 不做断行、不量段落、不碰 Doc —— 布局算好啥就画啥。
//
// 坐标策略：不用 ctx.scale 图省事。所有坐标先乘 zoom 再乘 dpr，
// 直接落到设备像素上绘制；字号也按 zoom × dpr 重新算，交给浏览器按目标
// 字号光栅化，这样任意缩放下文字都是清晰的，不会被位图放大糊掉。
//
// 本文件是浏览器模块，但顶层不碰 document / canvas / window，
// 所以 node --check 和 node 里 import 都不会执行任何 DOM 逻辑。

import { fontSpecToCss } from '../core/font.mjs';

const DEFAULT_OPTS = {
  zoom: 1,
  dpr: 1,
  gap: 32,
  background: '#f0f0f0',
  pageColor: '#ffffff',
  showGrid: false,
  shadow: true,
};

function normOpts(opts) {
  const o = opts || {};
  return {
    zoom: o.zoom != null ? o.zoom : DEFAULT_OPTS.zoom,
    dpr: o.dpr != null ? o.dpr : DEFAULT_OPTS.dpr,
    gap: o.gap != null ? o.gap : DEFAULT_OPTS.gap,
    background: o.background != null ? o.background : DEFAULT_OPTS.background,
    pageColor: o.pageColor != null ? o.pageColor : DEFAULT_OPTS.pageColor,
    showGrid: o.showGrid != null ? o.showGrid : DEFAULT_OPTS.showGrid,
    shadow: o.shadow != null ? o.shadow : DEFAULT_OPTS.shadow,
    // 页面在整张画布上的原点，单位是"已乘过 zoom 的 CSS px"。
    // 单页直接调 renderPage 时默认 0,0。
    originX: o.originX != null ? o.originX : 0,
    originY: o.originY != null ? o.originY : 0,
    // 图片异步加载完成后的重绘通知，必须原样透传
    onImageLoad: o.onImageLoad,
  };
}

// item.color 约定是不带 '#' 的十六进制（如 'FF0000'）；
// 但 rect 的 fill/stroke 可能是已带 '#' 的 CSS 颜色，也可能直接是颜色名。
// 这里统一兜住，别把 'red' 拼成 '#red'。
const HEX_RE = /^(?:[0-9a-fA-F]{3}|[0-9a-fA-F]{6}|[0-9a-fA-F]{8})$/;

function colorToCss(c, fallback) {
  if (c == null) return fallback != null ? fallback : null;
  const s = String(c).trim();
  if (!s) return fallback != null ? fallback : null;
  if (s[0] === '#') return s;
  if (HEX_RE.test(s)) return '#' + s;
  return s; // 'red'、'rgb(...)' 之类原样交给 canvas
}

// 某页在整张画布上的矩形（CSS px，已乘 zoom，未乘 dpr）。
// 所有页面纵向堆叠，页间距 gap；x 统一从 0 开始。
export function pageRect(layoutResult, index, opts) {
  const o = normOpts(opts);
  const pages = layoutResult && Array.isArray(layoutResult.pages) ? layoutResult.pages : [];
  const page = pages[index];
  if (!page) return { x: 0, y: 0, w: 0, h: 0 };

  const z = o.zoom;
  let y = 0;
  for (let i = 0; i < index && i < pages.length; i++) {
    y += (pages[i].h || 0) * z;
    y += o.gap * z;
  }
  return {
    x: 0,
    y,
    w: (page.w || 0) * z,
    h: (page.h || 0) * z,
  };
}

// 图片缓存：key = data URL，value = { img, ok, failed }
// 渲染器是同步的，第一次遇到新图片先画占位，onload 后由调用方重绘。
const imgCache = new Map();

function loadImage(src, opts) {
  if (!src || typeof src !== 'string') return null;
  const hit = imgCache.get(src);
  if (hit) return hit.ok ? hit.img : null;

  const ImageCtor = typeof Image !== 'undefined' ? Image : null;
  if (!ImageCtor) return null;

  const entry = { img: null, ok: false, failed: false };
  imgCache.set(src, entry);
  try {
    const img = new ImageCtor();
    img.onload = () => {
      entry.img = img;
      entry.ok = true;
      if (opts && typeof opts.onImageLoad === 'function') {
        try { opts.onImageLoad(); } catch { /* 调用方自己炸去 */ }
      }
    };
    img.onerror = () => {
      entry.ok = false;
      entry.failed = true;
    };
    img.src = src;
  } catch {
    imgCache.delete(src);
    return null;
  }
  return null;
}

// 画一页。ctx 需处于设备像素空间（renderAll 会 setTransform 成单位矩阵）。
// opts.originX/originY 是页面左上角在画布上的位置，单位是 zoom 后的 CSS px。
export function renderPage(ctx, page, opts) {
  if (!ctx || !page) return;

  const o = normOpts(opts);
  const S = o.zoom * o.dpr;      // 每个布局 CSS px 对应的设备像素
  const ox = o.originX * o.dpr;  // 页面原点换算成设备像素
  const oy = o.originY * o.dpr;
  const pw = (page.w || 0) * S;
  const ph = (page.h || 0) * S;

  ctx.save();

  // 1) 页面底色 + 投影
  //    分页虚拟渲染时每页 canvas 只有页面大小，画布内投影会被裁掉，
  //    所以这时关掉画布阴影，由 page canvas 的 CSS box-shadow 负责。
  ctx.save();
  if (o.shadow !== false) {
    ctx.shadowColor = 'rgba(0, 0, 0, 0.18)';
    ctx.shadowBlur = 10 * o.dpr;
    ctx.shadowOffsetY = 2 * o.dpr;
  }
  ctx.fillStyle = o.pageColor;
  ctx.fillRect(ox, oy, pw, ph);
  ctx.restore();

  // 2) 页边界浅灰描边
  ctx.save();
  ctx.strokeStyle = '#c9ced4';
  ctx.lineWidth = Math.max(1, o.dpr);
  ctx.strokeRect(ox, oy, pw, ph);
  ctx.restore();

  // 3) 可选网格（垫在内容下面）
  if (o.showGrid) {
    ctx.save();
    ctx.beginPath();
    ctx.strokeStyle = 'rgba(0, 0, 0, 0.08)';
    ctx.lineWidth = 1;
    const step = 10 * S; // 每 10 个布局 px 一条
    for (let gx = step; gx < pw; gx += step) {
      ctx.moveTo(ox + gx, oy);
      ctx.lineTo(ox + gx, oy + ph);
    }
    for (let gy = step; gy < ph; gy += step) {
      ctx.moveTo(ox, oy + gy);
      ctx.lineTo(ox + pw, oy + gy);
    }
    ctx.stroke();
    ctx.restore();
  }

  // 4) 正文
  drawItemList(ctx, page.items || [], ox, oy, S, o.dpr, o);

  // 5) 页眉/页脚：布局层单独产出的数组，坐标和正文同一页面坐标系。
  //    画在正文之后，不参与正文命中/断行。
  drawItemList(ctx, page.headerItems || [], ox, oy, S, o.dpr, o);
  drawItemList(ctx, page.footerItems || [], ox, oy, S, o.dpr, o);

  ctx.restore();
}

// 画一组 item。正文/页眉/页脚共用，别复制三份。
function drawItemList(ctx, items, ox, oy, S, dpr, o) {
  for (let i = 0; i < items.length; i++) {
    const item = items[i];
    if (!item) continue;
    if (item.marker === 'comment') {
      drawCommentMarker(ctx, item, ox, oy, S, dpr);
    } else if (item.kind === 'text') {
      drawTextItem(ctx, item, ox, oy, S, dpr);
    } else if (item.kind === 'rect') {
      drawRectItem(ctx, item, ox, oy, S);
    } else if (item.kind === 'image') {
      drawImageItem(ctx, item, ox, oy, S, dpr, o);
    }
  }
}

// 批注引用点：右上角一个小三角，不做侧栏。
function drawCommentMarker(ctx, item, ox, oy, S, dpr) {
  const size = Math.max(5 * dpr, 6 * S);
  const x = ox + (item.x || 0) * S;
  const y = oy + (item.y || 0) * S;
  ctx.save();
  ctx.fillStyle = colorToCss(item.color, '#E8A33D');
  ctx.beginPath();
  ctx.moveTo(x, y);
  ctx.lineTo(x + size, y);
  ctx.lineTo(x + size, y + size);
  ctx.closePath();
  ctx.fill();
  ctx.restore();
}

function drawTextItem(ctx, item, ox, oy, S, dpr) {
  const text = item.text == null ? '' : String(item.text);
  if (!text) return;

  const spec = item.fontSpec || {};
  const baseSize = spec.size != null && spec.size > 0 ? spec.size : 12;
  const fontSize = baseSize * S; // 设备像素字号，重新光栅化

  ctx.save();
  ctx.font = fontSpecToCss({
    family: spec.family,
    size: fontSize,
    bold: !!spec.bold,
    italic: !!spec.italic,
  });
  ctx.textBaseline = 'alphabetic';
  ctx.fillStyle = colorToCss(item.color, '#000000');

  const x = ox + (item.x || 0) * S;
  const y = oy + ((item.y || 0) + (item.baseline || 0)) * S;
  const w = (item.w || 0) * S;
  const align = item.align || 'left';

  const measured = ctx.measureText(text).width;
  let ux0 = x;
  let ux1 = x + measured;

  if (align === 'center' || align === 'right') {
    if (align === 'center') {
      ctx.textAlign = 'center';
      const cx = x + w / 2;
      ctx.fillText(text, cx, y);
      ux0 = cx - measured / 2;
      ux1 = cx + measured / 2;
    } else {
      ctx.textAlign = 'right';
      const rx = x + w;
      ctx.fillText(text, rx, y);
      ux0 = rx - measured;
      ux1 = rx;
    }
  } else if (align === 'justify') {
    ctx.textAlign = 'left';
    drawJustified(ctx, text, x, y, w);
    ux0 = x;
    ux1 = w > 0 ? x + w : x + measured;
  } else {
    ctx.textAlign = 'left';
    ctx.fillText(text, x, y);
  }

  // 公式占位：灰色描边，告诉用户这里有个没排版的对象
  if (item.decor && item.placeholder === 'formula') {
    ctx.save();
    ctx.strokeStyle = colorToCss('#9aa0a6');
    ctx.lineWidth = Math.max(1, dpr);
    ctx.strokeRect(x, oy + (item.y || 0) * S, w, (item.h || 0) * S);
    ctx.restore();
  }

  // 下划线
  if (item.underline) {
    ctx.save();
    ctx.strokeStyle = ctx.fillStyle;
    ctx.lineWidth = Math.max(1, fontSize * 0.06);
    const uy = y + Math.max(1.5 * dpr, fontSize * 0.12);
    ctx.beginPath();
    ctx.moveTo(ux0, uy);
    ctx.lineTo(ux1, uy);
    ctx.stroke();
    ctx.restore();
  }

  ctx.restore();
}

// 两端对齐：布局层若没把字距摊开，这里按 w 把字符均匀撑满一行。
// 只做对齐，不参与断行。
function drawJustified(ctx, text, x, y, w) {
  const chars = Array.from(text);
  if (chars.length < 2 || w <= 0) {
    ctx.fillText(text, x, y);
    return;
  }

  const widths = [];
  let natural = 0;
  for (let i = 0; i < chars.length; i++) {
    const cw = ctx.measureText(chars[i]).width;
    widths.push(cw);
    natural += cw;
  }

  if (w <= natural + 0.5) {
    ctx.fillText(text, x, y);
    return;
  }

  const extra = (w - natural) / (chars.length - 1);
  let cx = x;
  ctx.textAlign = 'left';
  for (let i = 0; i < chars.length; i++) {
    ctx.fillText(chars[i], cx, y);
    cx += widths[i] + extra;
  }
}

function drawRectItem(ctx, item, ox, oy, S) {
  const x = ox + (item.x || 0) * S;
  const y = oy + (item.y || 0) * S;
  const w = (item.w || 0) * S;
  const h = (item.h || 0) * S;
  if (w <= 0 || h <= 0) return;

  const fill = colorToCss(item.fill, null);
  const stroke = colorToCss(item.stroke, null);
  const strokeWidth = item.strokeWidth != null ? item.strokeWidth : 1;

  ctx.save();
  if (fill) {
    ctx.fillStyle = fill;
    ctx.fillRect(x, y, w, h);
  }
  if (stroke) {
    ctx.strokeStyle = stroke;
    ctx.lineWidth = Math.max(0.5, strokeWidth * S);
    ctx.strokeRect(x, y, w, h);
  }
  ctx.restore();
}

function drawImageItem(ctx, item, ox, oy, S, dpr, opts) {
  const x = ox + (item.x || 0) * S;
  const y = oy + (item.y || 0) * S;
  const w = (item.w || 0) * S;
  const h = (item.h || 0) * S;
  if (w <= 0 || h <= 0) return;

  // 文本框/图表不是位图，直接画标签，别去 loadImage 覆盖成 IMG。
  const labeled = item.placeholder === 'textbox' || item.placeholder === 'chart';
  // 图片已加载就直接画；没加载完或失败，下面走占位框
  const img = labeled ? null : loadImage(item.src, opts);
  if (img) {
    ctx.save();
    try {
      ctx.drawImage(img, x, y, w, h);
      ctx.restore();
      return;
    } catch {
      ctx.restore();
    }
  }

  ctx.save();

  // 占位底
  ctx.fillStyle = '#f4f5f6';
  ctx.fillRect(x, y, w, h);

  // 边框
  ctx.strokeStyle = '#b9bec4';
  ctx.lineWidth = Math.max(1, dpr);
  ctx.strokeRect(x, y, w, h);

  // 普通图片占位保留斜线 + IMG；文本框/图表只印标签和摘要。
  if (!labeled) {
    ctx.beginPath();
    ctx.moveTo(x, y);
    ctx.lineTo(x + w, y + h);
    ctx.moveTo(x + w, y);
    ctx.lineTo(x, y + h);
    ctx.stroke();
  }

  const label = item.label || 'IMG';
  const summary = item.summary ? String(item.summary) : '';
  const fontSize = Math.max(10 * dpr, Math.min(w, h) * 0.16);
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  ctx.fillStyle = '#6b7280';
  ctx.font = 'bold ' + fontSize + 'px sans-serif';
  if (summary && labeled) {
    ctx.fillText(label, x + w / 2, y + h / 2 - fontSize * 0.5);
    const sumFont = Math.max(9 * dpr, fontSize * 0.72);
    ctx.font = sumFont + 'px sans-serif';
    ctx.fillStyle = '#8a9199';
    ctx.fillText(clipText(ctx, summary, w - 12 * dpr), x + w / 2, y + h / 2 + fontSize * 0.65);
  } else {
    ctx.fillText(label, x + w / 2, y + h / 2);
  }

  ctx.restore();
}

// 占位框里的摘要：超宽就加省略号，别让 canvas 自己裁一半。
function clipText(ctx, text, maxW) {
  if (!text || maxW <= 0) return '';
  if (ctx.measureText(text).width <= maxW) return text;
  let s = text;
  while (s.length > 1 && ctx.measureText(s + '…').width > maxW) s = s.slice(0, -1);
  return s + '…';
}

// 清空整张画布并画所有页。
// canvas.width/height 按总尺寸 × dpr 设置；CSS 显示尺寸由调用方自己管。
export function renderAll(canvas, layoutResult, opts) {
  if (!canvas) throw new Error('renderAll: canvas is required');
  const ctx = canvas.getContext('2d');
  if (!ctx) throw new Error('renderAll: 2d context unavailable');

  const o = normOpts(opts);
  const pages = layoutResult && Array.isArray(layoutResult.pages) ? layoutResult.pages : [];
  const z = o.zoom;

  // 先算总尺寸（CSS px，已乘 zoom）
  let totalW = 0;
  let totalH = 0;
  for (let i = 0; i < pages.length; i++) {
    const pw = (pages[i].w || 0) * z;
    const ph = (pages[i].h || 0) * z;
    if (pw > totalW) totalW = pw;
    totalH += ph;
    if (i > 0) totalH += o.gap * z;
  }

  // 设备像素尺寸
  canvas.width = Math.max(0, Math.round(totalW * o.dpr));
  canvas.height = Math.max(0, Math.round(totalH * o.dpr));

  // 设尺寸会重置上下文状态，这里显式回到设备像素坐标系
  ctx.setTransform(1, 0, 0, 1, 0, 0);
  ctx.clearRect(0, 0, canvas.width, canvas.height);

  if (canvas.width === 0 || canvas.height === 0) return;

  // 画布底色（页间 gap 露出这层）
  ctx.fillStyle = o.background;
  ctx.fillRect(0, 0, canvas.width, canvas.height);

  for (let i = 0; i < pages.length; i++) {
    const r = pageRect(layoutResult, i, o);
    renderPage(ctx, pages[i], {
      ...o,
      originX: r.x,
      originY: r.y,
    });
  }
}

// ---------------------------------------------------------------------------
// 分页虚拟渲染器
//
// 单张 canvas 把所有页竖着拼起来，高度 = 页数 × 1123px，300 页就是 33 万 px，
// 超过 Chrome 的 65535px 上限后整篇变白。这里改成每页一块 canvas，只给视口
// 附近（上下各一页）的页面分配位图并绘制，离屏页把 backing store 收成 1×1。
//
// 坐标约定：
//   - stage（滚动内容）的 CSS 尺寸 = 整篇布局尺寸 × zoom，命中测试用的
//     #doc canvas 铺满 stage，getBoundingClientRect() 与旧单画布完全一致。
//   - 每页 canvas 绝对定位在 stage 里，top = 该页布局偏移 × zoom。
// ---------------------------------------------------------------------------
export class PageRenderer {
  constructor({ container, stage, layer, onImageLoad } = {}) {
    this.container = container || null;
    this.stage = stage || null;
    this.layer = layer || null;
    this.onImageLoad = typeof onImageLoad === 'function' ? onImageLoad : null;

    this.layout = null;
    this.zoom = 1;
    this.dpr = 1;
    this.gap = 32;
    this.offsets = [];        // 每页顶部在布局坐标里的偏移（CSS px，不含 zoom）
    this.totalH = 0;
    this.layoutW = 1;
    this.entries = new Map(); // index -> { canvas, rendered, gen, css:{...} }
    this.gen = 0;

    this._raf = null;
    this._scrollBound = false;
    this._resizeBound = false;
    this._onScroll = () => this.schedule();
    this._onResize = () => this.schedule();
  }

  setLayout(layout, opts = {}) {
    this.layout = layout || { pages: [] };
    this.zoom = Number(opts.zoom) > 0 ? Number(opts.zoom) : 1;
    this.dpr = Number(opts.dpr) > 0 ? Number(opts.dpr) : 1;
    this.gap = opts.gap != null && Number(opts.gap) >= 0 ? Number(opts.gap) : 32;
    this.gen += 1;

    this._recompute();
    this._syncStage();
    this._syncPageElements();
    this._bind();
    // 编辑路径同步画可见页，键下立刻能看到结果；滚动路径由 rAF 合并。
    this.updateView();
    return this;
  }

  _recompute() {
    const pages = (this.layout && this.layout.pages) || [];
    const offsets = new Array(pages.length);
    let y = 0;
    let w = 0;
    for (let i = 0; i < pages.length; i += 1) {
      offsets[i] = y;
      if ((pages[i].w || 0) > w) w = pages[i].w || 0;
      y += (pages[i].h || 0);
      if (i < pages.length - 1) y += this.gap;
    }
    this.offsets = offsets;
    this.totalH = y;
    this.layoutW = w || 1;
  }

  _syncStage() {
    if (!this.stage) return;
    this.stage.style.width = `${this.layoutW * this.zoom}px`;
    this.stage.style.height = `${this.totalH * this.zoom}px`;
  }

  _getEntry(i) {
    let e = this.entries.get(i);
    if (e) return e;
    if (!this.layer || typeof document === 'undefined') return null;
    const canvas = document.createElement('canvas');
    canvas.className = 'page-canvas';
    canvas.setAttribute('aria-hidden', 'true');
    canvas.dataset.page = String(i);
    canvas.style.cssText = [
      'position:absolute', 'left:0', 'top:0', 'display:block',
      'box-shadow:0 2px 10px rgba(0,0,0,0.18)',
      'pointer-events:none',
    ].join(';');
    this.layer.appendChild(canvas);
    e = { canvas, rendered: false, gen: -1, css: {} };
    this.entries.set(i, e);
    return e;
  }

  _syncPageElements() {
    const pages = (this.layout && this.layout.pages) || [];
    for (let i = 0; i < pages.length; i += 1) {
      const e = this._getEntry(i);
      if (!e) continue;
      const page = pages[i] || {};
      const cssW = (page.w || 0) * this.zoom;
      const cssH = (page.h || 0) * this.zoom;
      const top = this.offsets[i] * this.zoom;
      const css = e.css;
      if (css.w !== cssW) { e.canvas.style.width = `${cssW}px`; css.w = cssW; }
      if (css.h !== cssH) { e.canvas.style.height = `${cssH}px`; css.h = cssH; }
      if (css.top !== top) { e.canvas.style.top = `${top}px`; css.top = top; }
      // 布局变了，旧像素作废；真正要画的页马上按新尺寸重建位图。
      if (e.gen !== this.gen) {
        if (e.canvas.width > 1 || e.canvas.height > 1) {
          e.canvas.width = 1;
          e.canvas.height = 1;
        }
        e.rendered = false;
      }
    }
    // 切到更短的文档时，多出来的页 canvas 必须删掉，否则 DOM 高水位常驻
    for (const [i, e] of this.entries) {
      if (i >= pages.length) {
        if (e.canvas && e.canvas.parentNode) e.canvas.parentNode.removeChild(e.canvas);
        this.entries.delete(i);
      }
    }
  }

  _bind() {
    if (!this._scrollBound && this.container && this.container.addEventListener) {
      this.container.addEventListener('scroll', this._onScroll, { passive: true });
      this._scrollBound = true;
    }
    if (!this._resizeBound && typeof window !== 'undefined' && window.addEventListener) {
      window.addEventListener('resize', this._onResize);
      this._resizeBound = true;
    }
  }

  // 视口在布局坐标中的 [top, bottom]
  _viewRange() {
    const z = this.zoom || 1;
    const scrollTop = (this.container && this.container.scrollTop) || 0;
    const stageTop = (this.stage && this.stage.offsetTop) || 0;
    const viewH = (this.container && this.container.clientHeight) || 0;
    const top = (scrollTop - stageTop) / z;
    return { top, bottom: top + viewH / z };
  }

  _indexAtY(y) {
    const offsets = this.offsets;
    const n = offsets.length;
    if (!n) return -1;
    if (y <= offsets[0]) return 0;
    if (y >= offsets[n - 1]) return n - 1;
    let lo = 0;
    let hi = n - 1;
    let ans = 0;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      if (offsets[mid] <= y) { ans = mid; lo = mid + 1; }
      else hi = mid - 1;
    }
    return ans;
  }

  visibleIndexRange() {
    const pages = (this.layout && this.layout.pages) || [];
    const n = pages.length;
    if (!n) return { first: -1, last: -1 };
    const { top, bottom } = this._viewRange();
    let first = this._indexAtY(Math.max(0, top));
    let last = this._indexAtY(Math.max(0, bottom));
    // 上下各多留一页，滚动时少一次空白
    first = Math.max(0, first - 1);
    last = Math.min(n - 1, last + 1);
    return { first, last };
  }

  _renderPage(i, e) {
    const pages = (this.layout && this.layout.pages) || [];
    const page = pages[i];
    if (!page || !e) return;
    const z = this.zoom || 1;
    const dpr = this.dpr || 1;
    const devW = Math.max(1, Math.round((page.w || 0) * z * dpr));
    const devH = Math.max(1, Math.round((page.h || 0) * z * dpr));
    // 单页位图上限 256MB，别让异常页码把标签页打爆
    if (devW * devH * 4 > 256 * 1024 * 1024) return;

    if (e.canvas.width !== devW) e.canvas.width = devW;
    if (e.canvas.height !== devH) e.canvas.height = devH;
    let ctx = null;
    try { ctx = e.canvas.getContext('2d'); } catch { ctx = null; }
    if (!ctx) return;

    ctx.setTransform(1, 0, 0, 1, 0, 0);
    ctx.clearRect(0, 0, devW, devH);
    try {
      renderPage(ctx, page, {
        zoom: z,
        dpr,
        pageColor: '#ffffff',
        showGrid: false,
        shadow: false,
        onImageLoad: () => this._onImageLoaded(i),
      });
    } catch (err) {
      console.error('PageRenderer: 绘制第', i, '页失败', err);
    }
    e.rendered = true;
    e.gen = this.gen;
  }

  updateView() {
    if (!this.layout || typeof document === 'undefined') return;
    const pages = this.layout.pages || [];
    if (!pages.length) return;
    const { first, last } = this.visibleIndexRange();

    // 离屏页释放位图（保留 DOM 节点和 CSS 尺寸，滚动回来再重建）
    for (const [i, e] of this.entries) {
      if (i < first || i > last) {
        if (e.rendered || e.canvas.width > 1 || e.canvas.height > 1) {
          e.canvas.width = 1;
          e.canvas.height = 1;
        }
        e.rendered = false;
      }
    }

    for (let i = first; i <= last; i += 1) {
      const e = this.entries.get(i);
      if (!e) continue;
      if (e.rendered && e.gen === this.gen) continue;
      this._renderPage(i, e);
    }
  }

  _onImageLoaded(i) {
    const e = this.entries.get(i);
    if (e) { e.rendered = false; e.gen = -1; }
    this.schedule();
    if (this.onImageLoad) {
      try { this.onImageLoad(); } catch { /* ignore */ }
    }
  }

  schedule() {
    if (typeof requestAnimationFrame !== 'function') {
      this.updateView();
      return;
    }
    if (this._raf != null) return;
    this._raf = requestAnimationFrame(() => {
      this._raf = null;
      this.updateView();
    });
  }

  pageOffsetCss(i) {
    const off = this.offsets[i];
    return (off == null ? 0 : off) * this.zoom;
  }

  renderedIndices() {
    const out = [];
    for (const [i, e] of this.entries) if (e.rendered && e.gen === this.gen) out.push(i);
    return out.sort((a, b) => a - b);
  }

  getPageCanvas(i) {
    const e = this.entries.get(i);
    return e ? e.canvas : null;
  }

  destroy() {
    if (this._raf != null) {
      try { cancelAnimationFrame(this._raf); } catch { /* ignore */ }
      this._raf = null;
    }
    if (this._scrollBound && this.container) {
      try { this.container.removeEventListener('scroll', this._onScroll); } catch { /* ignore */ }
      this._scrollBound = false;
    }
    if (this._resizeBound && typeof window !== 'undefined') {
      try { window.removeEventListener('resize', this._onResize); } catch { /* ignore */ }
      this._resizeBound = false;
    }
    for (const [, e] of this.entries) {
      if (e.canvas && e.canvas.parentNode) e.canvas.parentNode.removeChild(e.canvas);
    }
    this.entries.clear();
  }
}
