// server/pdf-read.mjs — PDF 解析（基于 vendored pdf.js legacy build）。
//
// 只导出函数，不打印日志、不调用 process.exit，便于 HTTP / MCP / 测试复用。
//
//   readPdf(buf)    -> { pages:[...], meta:{...} }
//                      加密 PDF：meta.encrypted=true，pages 是「占位文档」——
//                      一取任何页的 text 就抛 code='PDF_ENCRYPTED' 的 Error；
//                      pdf_open 的汇总（reduce/forEach）仍能正常返回 0 页 + encrypted:true，
//                      浏览器端继续拿原始字节自己弹密码框。
//   extractText(buf)-> string（页与页之间用 \f 分隔；加密 PDF 抛 PDF_ENCRYPTED）
//
// 阅读顺序重建（v4）：
//   1. getTextContent() 的 transform 位于「未旋转的 PDF 用户坐标」，/Rotate 页
//      会和 viewport 的 width/height 对不上。这里先用 page.getViewport({scale:1})
//      的 transform 把每个字形的基线点映射到页面坐标系（原点左上、y 向下）。
//   2. 先把所有非空白字形的 x 区间并起来，间隔 > 2×字号 的地方视为纵向区块。
//      但这只是「有多个区块」，不等于多栏正文：3 个及以上区块默认按表格逐行拼接；
//      恰好 2 个区块时，只有两侧各自都有 >=2 行连续文本才按双栏正文读。
//      判据见 isTwoColumnBody()，第 8 页三行三列表是回归用例。
//      3 个区块另有「双栏正文 + 右缘边注」情形：两条宽带各自成栏、第三条窄带填充稀疏
//      行数少且纵向范围短（页边注），见 findMarginBand()；命中时按带顺序
//      （带内 y 从上到下，带间按栏序）输出，而不是把三带逐行交错拼接。
//   3. 行聚类阈值取 0.5×字号（自适应），用 y 均值聚类，上下标不会被拆行。
//   4. 行内相邻文本块没有空白时，按水平间距决定是否补一个空格：
//      正常词间空隙与重叠文本层都补，紧贴的同一词/URL 不补（见 JOIN_GAP_EM）。
//   5. 同一 y 上若画出多份近乎整行重叠的文本（重复水印/二次叠加的版权层），
//      按内容流顺序分层，每层单独成行，层与层之间留空行（见 overlapsAcrossLayers）。
//
// 每页新增 charCount（归一化后 text 的 UTF-16 长度）与 hasText（是否有非空白文本），
// 纯图片页 hasText=false，调用方不必再把图片页当空白页。

import { fileURLToPath, pathToFileURL } from 'node:url';
import path from 'node:path';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const PDFJS_ROOT = path.resolve(HERE, '../vendor/pdfjs');
const LEGACY_ENTRY = pathToFileURL(path.join(PDFJS_ROOT, 'legacy/build/pdf.mjs')).href;

const STANDARD_FONTS = `${PDFJS_ROOT}${path.sep}standard_fonts${path.sep}`;
const CMAPS = `${PDFJS_ROOT}${path.sep}cmaps${path.sep}`;

// 行聚类阈值：基线差不超过 0.5×字号就并进同一行。
// 上下标的基线偏移通常在 0.2~0.4em，这个比例能把它们和正文留在同一行；
// 正文行距一般 >= 1.5em，不会误并。
const LINE_Y_RATIO = 0.5;

// 行内相邻文本块补空格的阈值（单位：em，按两块中较大的字号归一）：
//   gap >= 0.1em   正常词间空隙/表格列间距 → 补一个空格
//   gap <= -1.5em  重叠文本层（同一内容被重复绘制，两块几乎整行重叠）→ 补一个空格
//   中间区间       紧贴的同一词、URL 分段（"https:/" + "/..."）、逐字 CJK → 不补
const JOIN_GAP_EM = 0.1;
const JOIN_OVERLAP_EM = 1.5;

// 微型空白（合成 space item）：pdf.js 偶尔在两个相邻文本块之间插入宽度近乎 0 的
// 纯空白项，它不是真实排版空白，只是抽取器的定位伪影。manual.pdf 第 25 页
// "Intel" 与上标 "®" 之间实测 0.02pt；若当普通空白处理就会拼成 "Intel ®"，
// 精确短语搜索 "Intel®" 失效。
// 真实空白远大于这个量级：正文词间空格约 0.25em（11pt ≈ 2.8pt），表格列间
// 空白 3~8pt。绝对阈值取 0.5pt（11pt 下约 0.045em）；字号 >= 25pt 时绝对阈值
// 可能偏松，再用 0.02em 相对阈值兜底。
const MICRO_SPACE_PT = 0.5;
const MICRO_SPACE_EM = 0.02;

// 重叠文本层判定（同一 y 上多份互相覆盖的文本，如重复水印/二次叠加的版权声明）：
// 两块非空白文本的 x 区间交叠长度 >= 较窄块宽度的 50%，且较窄块宽度 > 1.5pt
// （后者滤掉字距/上下标造成的亚像素毛刺）。满足即视为「不同层」，不能拼一行。
const LAYER_OVERLAP_RATIO = 0.5;
const LAYER_OVERLAP_MIN_PT = 1.5;

// 拼接边界是否已经有空白（含 NBSP、全角空格、零宽分隔符、软连字符）。
const BOUNDARY_SPACE = /[\s\u0080-\u009f\u00ad\u200b-\u200d\u2060\ufeff]/;

// 微型空白两侧都是 token 字符时保留一个空格（如目录点线 "…… 4"），避免删掉
// 合成空白后两个 token 粘连；字符类与 token 判定一致（见 pdf-zerowidth 验收）。
const TOKEN_EDGE = /[A-Za-z0-9.&'’_-]/;

let pdfjsPromise = null;
function loadPdfjs() {
  if (!pdfjsPromise) pdfjsPromise = import(LEGACY_ENTRY);
  return pdfjsPromise;
}

function toBytes(buf) {
  if (buf instanceof Uint8Array) {
    // 复制一份，避免 pdf.js 处理期间把调用方 Buffer 的底层 ArrayBuffer 改掉。
    return new Uint8Array(buf);
  }
  if (buf instanceof ArrayBuffer) return new Uint8Array(buf.slice(0));
  if (ArrayBuffer.isView(buf)) {
    return new Uint8Array(buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength));
  }
  throw new TypeError('readPdf: expected Uint8Array/Buffer/ArrayBuffer');
}

function normalizeText(value) {
  if (typeof value !== 'string') return null;
  const s = value.replace(/\s+/g, ' ').trim();
  return s || null;
}

function isPasswordException(err) {
  return !!err && (err.name === 'PasswordException' || err.code === 1);
}

// 加密 PDF 的统一错误：文本、搜索、书签三条入口只认这一种失败语义，
// 不再用「0 页」冒充成功——那会让上层分别误报成越界、0 命中或 "No password given"。
// code 供 HTTP / MCP 做程序化分支，message 用中文说明为什么读不了。
function passwordRequiredError(cause) {
  const err = new Error('PDF 已加密，需要密码才能读取；当前未提供密码，无法提取文本、搜索或读取书签。');
  err.name = 'PDFEncryptedError';
  err.code = 'PDF_ENCRYPTED';
  err.encrypted = true;
  if (cause) err.cause = cause;
  return err;
}

// 加密 PDF 的占位文档：pdf_open 需要 { encrypted:true } + 原始字节（浏览器端
// 自己弹密码框），所以这里不能直接抛错；但 pdf_text / pdf_search 会把空页列表
// 误读成「越界」和「0 命中」，所以把 pages 做成「一访问页面就抛 PDF_ENCRYPTED」：
//   - 任意整数下标都返回同一个占位页，页号再大也不会先撞上 INVALID_ARGUMENT；
//   - length 给一个足够大的值让页号检查通过（真实页数由 meta.pageCount=0 表达）；
//   - 其余数组方法按「空数组」执行：pdf_open 汇总的 reduce/forEach 返回 0 页，
//     /api/pdf/info 的 map 返回 []，打开结果与修前逐字段一致（仍是 encrypted:true）。
// 这样 pdf_text / pdf_search / extractText 都走同一条错误路径（见 passwordRequiredError）。
const PAGE_INDEX = /^\d+$/;

function encryptedPdfDocument(cause) {
  const error = passwordRequiredError(cause);
  const page = Object.create(null);
  Object.defineProperty(page, 'text', { get() { throw error; } });
  const pages = new Proxy([], {
    get(target, prop, receiver) {
      // 页号检查读 length：给一个足够大的值，任意页号都先落到下面的下标陷阱，
      // 不会退化成 INVALID_ARGUMENT（真实页数由 meta.pageCount=0 表达）。
      if (prop === 'length') return Number.MAX_SAFE_INTEGER;
      if (typeof prop === 'string' && PAGE_INDEX.test(prop)) return page;
      // 其余数组方法按「空数组」执行：pdf_open 的 reduce/forEach、/api/pdf/info
      // 的 map 都还能拿到旧形状（0 页 / []），不会被假的 length 拖去遍历。
      if (typeof target[prop] === 'function') return target[prop].bind(target);
      return Reflect.get(target, prop, receiver);
    },
  });
  return {
    pages,
    meta: { title: null, author: null, pageCount: 0, encrypted: true },
  };
}

// viewport.transform 是 [a,b,c,d,e,f]，把 PDF 用户坐标映射到页面坐标。
function applyTransform(m, x, y) {
  return {
    x: m[0] * x + m[2] * y + m[4],
    y: m[1] * x + m[3] * y + m[5],
  };
}

function medianSize(glyphs) {
  const sizes = glyphs.filter((g) => !g.space).map((g) => g.size).sort((a, b) => a - b);
  if (!sizes.length) return 0;
  return sizes[Math.floor(sizes.length / 2)];
}

// 把 textContent.items 变成页面坐标系下的字形。
function collectGlyphs(items, m) {
  const glyphs = [];
  for (const item of items) {
    if (!item || typeof item.str !== 'string' || item.str.length === 0) continue;
    const t = item.transform;
    if (!Array.isArray(t) || t.length < 6) continue;
    const px = Number(t[4]);
    const py = Number(t[5]);
    if (!Number.isFinite(px) || !Number.isFinite(py)) continue;

    const rawSize = Number(item.height) > 0
      ? Number(item.height)
      : Math.abs(Number(t[3])) || 0;
    const size = rawSize > 0 ? rawSize : 1;
    const advance = Number(item.width) > 0 ? Number(item.width) : 0;
    const p0 = applyTransform(m, px, py);
    const p1 = applyTransform(m, px + advance, py);
    if (!Number.isFinite(p0.x) || !Number.isFinite(p0.y)) continue;

    glyphs.push({
      text: item.str,
      // seq 是内容流顺序（绘制顺序）。重叠文本层按层连续绘制，靠它做层匹配。
      seq: glyphs.length,
      x: p0.x,
      y: p0.y,
      x0: Math.min(p0.x, p1.x),
      x1: Math.max(p0.x, p1.x),
      size,
      advance,
      space: item.str.trim() === '',
    });
  }
  return glyphs;
}

// 按 x 方向的全局空隙切栏：非空白字形的 x 区间并集里，
// 相邻两段间隔 > 2×字号 就认为跨过了栏间距。
// 返回各栏的 [x0, x1]；只有一栏（或没有可用区间）时返回 null。
function detectColumns(glyphs) {
  const unit = medianSize(glyphs);
  const gapLimit = Math.max(1, 2 * unit);
  const intervals = [];
  for (const g of glyphs) {
    if (g.space || !(g.x1 > g.x0)) continue;
    intervals.push([g.x0, g.x1]);
  }
  if (!intervals.length) return null;
  intervals.sort((a, b) => a[0] - b[0]);

  const bands = [];
  for (const [a, b] of intervals) {
    const last = bands[bands.length - 1];
    if (last && a - last[1] <= gapLimit) {
      if (b > last[1]) last[1] = b;
    } else {
      bands.push([a, b]);
    }
  }
  return bands.length >= 2 ? bands : null;
}

function bandIndexOf(x, bands) {
  for (let i = 0; i < bands.length; i += 1) {
    if (x <= bands[i][1]) return i;
  }
  return bands.length - 1;
}

// 纯空白且宽度可忽略的 space item：不参与边界间距判断；除非会导致两个 token
// 粘连，否则不产生空格（见 joinRowGlyphs 里的 token 边界保护）。
function isMicroSpace(g) {
  if (!g.space) return false;
  const w = Number(g.advance) || 0;
  return w < MICRO_SPACE_PT || w < MICRO_SPACE_EM * g.size;
}

// 行内按 x 顺序拼接文本块。两块都没带空白时，只有水平间距明显才补空格：
// 这样 "trademarks of" + "Train..." 不再粘成 "ofTrain"，
// 而 "www.steampowered.com" + ")." 或 URL 分段仍然保持原样。
function joinRowGlyphs(glyphs) {
  let out = '';
  let prev = null;
  let microGap = false;
  for (const g of glyphs) {
    // 微型空白是抽取伪影：跳过，不当边界空白，也不由它直接产生空格。
    if (isMicroSpace(g)) { microGap = true; continue; }
    if (out && prev) {
      const left = out[out.length - 1];
      const right = g.text[0];
      if (!BOUNDARY_SPACE.test(left) && !BOUNDARY_SPACE.test(right)) {
        const gap = g.x0 - prev.x1;
        const em = gap / Math.max(1, g.size, prev.size);
        if (em >= JOIN_GAP_EM || em <= -JOIN_OVERLAP_EM) out += ' ';
        // 两侧都是 token 字符时仍保留一个空格，保证 token 集合与修前一致；
        // "Intel" + "®" 的右侧不是 token 字符，因此不会重新拆开。
        else if (microGap && TOKEN_EDGE.test(left) && TOKEN_EDGE.test(right)) out += ' ';
      }
    }
    out += g.text;
    prev = g;
    microGap = false;
  }
  return out;
}

// 是否含非空白文本（零宽字符/软连字符不算内容）。
function hasVisibleText(value) {
  return typeof value === 'string'
    && value.replace(/[\s\u0080-\u009f\u00ad\u200b-\u200d\u2060\ufeff]/g, '').length > 0;
}

// 同一 y 行内两块非空白文本是否算「不同层」：近乎整行重叠。
function overlapsAcrossLayers(a, b) {
  if (a.space || b.space) return false;
  const inter = Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0);
  if (inter <= 0) return false;
  const minWidth = Math.min(a.x1 - a.x0, b.x1 - b.x0);
  return minWidth > LAYER_OVERLAP_MIN_PT
    && inter / minWidth >= LAYER_OVERLAP_RATIO;
}

function rowHasLayerOverlap(glyphs) {
  const solid = glyphs.filter((g) => !g.space);
  for (let i = 0; i < solid.length; i += 1) {
    for (let j = i + 1; j < solid.length; j += 1) {
      if (overlapsAcrossLayers(solid[i], solid[j])) return true;
    }
  }
  return false;
}

// 按内容流顺序（seq）做「第一适配」分层：同一层内不允许有显著重叠的文本块。
// 内容流是「先整层 A、再整层 B」连续绘制的，同一层的块在 seq 上连续出现，
// 第一适配会自然把同一层的块放回同一层，而把覆盖在它上面的层拆出去。
function splitRowLayers(glyphs) {
  const ordered = glyphs.slice().sort((a, b) => a.seq - b.seq);
  const layers = [];
  for (const g of ordered) {
    let target = null;
    for (const layer of layers) {
      let conflict = false;
      for (const other of layer) {
        if (overlapsAcrossLayers(g, other)) { conflict = true; break; }
      }
      if (!conflict) { target = layer; break; }
    }
    if (!target) {
      target = [];
      layers.push(target);
    }
    target.push(g);
  }
  return layers;
}

function seqSpan(glyphs) {
  let min = Infinity;
  let max = -Infinity;
  for (const g of glyphs) {
    if (g.seq < min) min = g.seq;
    if (g.seq > max) max = g.seq;
  }
  return { min, max };
}

// 把本行的某一层匹配到跨行的全局层：
//   1) seq 区间有重叠 -> 同一层；
//   2) 区间首尾相邻（gap <= 1）-> 同一层（逐行绘制时 seq 连续递增）；
//   3) 都不满足 -> 新层（该层到本行才第一次出现）。
// 这样即使某一行只剩一两个层（例如正文层已经结束），也不会把同一个绘制层
// 拆成多个输出块。
function matchGlobalLayer(globalLayers, span) {
  let overlapIndex = -1;
  let overlapLen = 0;
  let gapIndex = -1;
  let gapLen = Infinity;
  for (let i = 0; i < globalLayers.length; i += 1) {
    const g = globalLayers[i];
    const overlap = Math.min(span.max, g.max) - Math.max(span.min, g.min) + 1;
    if (overlap > overlapLen) { overlapLen = overlap; overlapIndex = i; }
    const gap = Math.max(g.min - span.max, span.min - g.max);
    if (gap >= 0 && gap <= 1 && gap < gapLen) { gapLen = gap; gapIndex = i; }
  }
  const index = overlapLen > 0 ? overlapIndex : gapIndex;
  if (index >= 0) {
    const g = globalLayers[index];
    if (span.min < g.min) g.min = span.min;
    if (span.max > g.max) g.max = span.max;
    return index;
  }
  globalLayers.push({ min: span.min, max: span.max });
  return globalLayers.length - 1;
}

// 数一个纵向区块里有多少个独立文本行（阈值与 glyphsToLines 一致）。
function countTextRows(glyphs) {
  const rows = [];
  for (const g of glyphs.slice().sort((a, b) => a.y - b.y)) {
    let matched = false;
    for (const row of rows) {
      const d = Math.abs(row.meanY - g.y);
      if (d <= LINE_Y_RATIO * Math.max(row.size, g.size)) {
        row.meanY = (row.meanY * row.count + g.y) / (row.count + 1);
        row.count += 1;
        if (g.size > row.size) row.size = g.size;
        matched = true;
        break;
      }
    }
    if (!matched) rows.push({ meanY: g.y, size: g.size, count: 1 });
  }
  return rows.length;
}

// 同一栏内：按 y 均值聚类成行（阈值 0.5×字号）。
// 普通行按 x 拼接；若同一行画出多份互相覆盖的文本（重叠文本层），则按内容流
// 分层，每层单独成行，并按全局层编号把同一层的各行聚成块、块间留空行。
function glyphsToLines(glyphs) {
  const rows = [];
  const sorted = glyphs.slice().sort((a, b) => a.y - b.y);

  for (const g of sorted) {
    let row = null;
    let best = Infinity;
    for (const candidate of rows) {
      const d = Math.abs(candidate.meanY - g.y);
      const limit = LINE_Y_RATIO * Math.max(g.size, candidate.size);
      if (d <= limit && d < best) {
        best = d;
        row = candidate;
      }
    }
    if (!row) {
      row = { glyphs: [], sumY: 0, meanY: g.y, size: g.size };
      rows.push(row);
    }
    row.glyphs.push(g);
    row.sumY += g.y;
    row.meanY = row.sumY / row.glyphs.length;
    if (g.size > row.size) row.size = g.size;
  }

  rows.sort((a, b) => a.meanY - b.meanY);

  const globalLayers = [];
  const lines = [];
  let layered = false;

  for (const row of rows) {
    row.glyphs.sort((a, b) => a.x - b.x);
    const hasOverlap = rowHasLayerOverlap(row.glyphs);
    const rowLayers = hasOverlap ? splitRowLayers(row.glyphs) : [row.glyphs];
    if (rowLayers.length > 1) layered = true;

    for (const layerGlyphs of rowLayers) {
      layerGlyphs.sort((a, b) => a.x - b.x);
      const text = joinRowGlyphs(layerGlyphs).replace(/\s+$/, '');
      if (!text.trim()) continue;
      // 没有重叠的普通行统一归到第 0 层；重叠行按 seq 匹配全局层。
      const layerId = hasOverlap
        ? matchGlobalLayer(globalLayers, seqSpan(layerGlyphs))
        : 0;
      lines.push({
        text,
        x: layerGlyphs[0].x,
        y: row.meanY,
        size: row.size,
        layer: layerId,
      });
    }
  }

  if (!layered) {
    // 普通页保持旧输出形状：不带 layer 字段。
    return {
      lines: lines.map(({ text, x, y, size }) => ({ text, x, y, size })),
      layered: false,
    };
  }

  // 按层分块输出：层内保持 y 顺序，层与层之间插入空行。
  // 这样三层重叠的版权文本不会按 y 交替拼成一句读不通的话。
  const byLayer = new Map();
  for (const line of lines) {
    if (!byLayer.has(line.layer)) byLayer.set(line.layer, []);
    byLayer.get(line.layer).push(line);
  }
  const out = [];
  for (const layerId of [...byLayer.keys()].sort((a, b) => a - b)) {
    const group = byLayer.get(layerId);
    if (!group || !group.length) continue;
    if (out.length) out.push({ text: '', x: 0, y: 0, size: 0, layerBoundary: true });
    out.push(...group);
  }
  return { lines: out, layered: true };
}

// 判断 x 方向的多个区块是「表格/栅格」还是「双栏正文」。判据：
//   - 3 个及以上区块：按表格处理，逐行拼接。真三栏正文极罕见，而表格一旦按列
//     读就会把同一行数据拆成多行（第 8 页三行三列表的回归用例）。
//   - 恰好 2 个区块：只有左右两块各自都包含 >= 2 行连续文本，才按双栏正文
//     （左栏自上而下 -> 右栏自上而下）读；否则视为同一行的左右并排内容，
//     按行拼接。
// 注意：2 列、2 行以上的表格在纯几何上与双栏正文不可区分，仍按双栏读；
// 这是有意的取舍（真正的双栏正文更常见，且改按行读会打乱整篇文章）。
function isTwoColumnBody(glyphs, bands) {
  if (bands.length !== 2) return false;
  const groups = bands.map(() => []);
  for (const g of glyphs) {
    if (g.space) continue;
    groups[bandIndexOf((g.x0 + g.x1) / 2, bands)].push(g);
  }
  return groups.every((group) => countTextRows(group) >= 2);
}

// 「双栏正文 + 页边注」的判据（仅在 x 方向恰好 3 个带时启用）：
// 三条带里，若最左或最右一条同时满足下面四条，就把它当作页边注，其余两条按正文栏读：
//   1. 行数至少 1、且不超过正文带行数的 30%（边注是极稀疏的少数几行；稀疏表右列会有 40%~50% 的填充）；
//   2. 纵向跨度不超过正文带跨度的 60%（边注只覆盖正文的一小段高度）；
//   3. 横向宽度不超过较窄正文带宽度的 40%（边注是窄条，不是第三栏正文）；
//   4. 另外两条带各自都有 >= 2 行（确实是正文，而不是同行的零散标注）。
// 三行三列表（每带 3 行、跨度相同）不满足 1/2，仍按表格行优先；
// 真三栏正文（三带行数接近、跨度相同）同样不满足 1/2，保持第 3 轮「三栏按表格」
// 的取舍；只有「两条正文宽带 + 一条窄短边注」才会按栏读。
const MARGIN_ROWS_RATIO = 0.3;
const MARGIN_SPAN_RATIO = 0.6;
const MARGIN_WIDTH_RATIO = 0.4;

function bandStats(glyphs) {
  const solid = [];
  let minX = Infinity;
  let maxX = -Infinity;
  let minY = Infinity;
  let maxY = -Infinity;
  for (const g of glyphs) {
    if (g.space) continue;
    solid.push(g);
    if (g.x0 < minX) minX = g.x0;
    if (g.x1 > maxX) maxX = g.x1;
    if (g.y < minY) minY = g.y;
    if (g.y > maxY) maxY = g.y;
  }
  return {
    rows: solid.length ? countTextRows(solid) : 0,
    total: solid.length,
    minX,
    maxX,
    minY,
    maxY,
  };
}

function findMarginBand(groups) {
  if (groups.length !== 3) return -1;
  const stats = groups.map(bandStats);
  for (const margin of [0, groups.length - 1]) {
    const others = stats.filter((_, i) => i !== margin);
    if (!others.every((s) => s.rows >= 2)) continue;
    const m = stats[margin];
    if (m.rows < 1) continue;
    const bodyRows = Math.max(...others.map((s) => s.rows));
    const bodySpan = Math.max(...others.map((s) => s.maxY - s.minY));
    const bodyWidth = Math.min(...others.map((s) => s.maxX - s.minX));
    const span = m.maxY - m.minY;
    const width = m.maxX - m.minX;
    if (m.rows > bodyRows * MARGIN_ROWS_RATIO) continue;
    if (span > bodySpan * MARGIN_SPAN_RATIO) continue;
    if (width > bodyWidth * MARGIN_WIDTH_RATIO) continue;
    return margin;
  }
  return -1;
}

// 把一页 getTextContent() 的 items 按坐标重建成阅读顺序。
// viewportTransform 来自 page.getViewport({scale:1}).transform：旋转页也先映射到页面坐标。
function itemsToLines(items, viewportTransform) {
  const m = Array.isArray(viewportTransform) && viewportTransform.length >= 6
    ? viewportTransform.map(Number)
    : [1, 0, 0, 1, 0, 0];
  const glyphs = collectGlyphs(items, m);
  if (!glyphs.length) return [];

  const bands = detectColumns(glyphs);
  if (!bands) return glyphsToLines(glyphs).lines;

  // 表格行优先：同一行内多个不同 x 的文本块是「列」，不是页面分栏。
  // 只有确认是双栏正文 / 双栏正文 + 页边注时才按栏读（判据见上）。
  const groups = groupByBands(glyphs, bands);
  if (bands.length === 2 && isTwoColumnBody(glyphs, bands)) {
    return readBandsInOrder(groups);
  }
  if (findMarginBand(groups) >= 0) {
    return readBandsInOrder(groups);
  }
  return glyphsToLines(glyphs).lines;
}

// 按 x 带分组：文本块用中心点归带，避免跨带边界的宽块被误分。
// 纯空白项（pdf.js 为跨栏空隙合成了一个很宽的 space item，x0 在前一栏末尾、
// x1 在后一栏开头）按左边缘归带：它属于前一栏的行尾空隙，行尾空白会被去掉；
// 若按中心点归带，它会被塞进下一栏行首，产生 " Value1" 这种前导空格。
function groupByBands(glyphs, bands) {
  const groups = bands.map(() => []);
  for (const g of glyphs) {
    const key = g.space ? g.x0 : (g.x0 + g.x1) / 2;
    groups[bandIndexOf(key, bands)].push(g);
  }
  return groups;
}

// 按栏序输出：带内先按 y 从上到下成行（重用 glyphsToLines，含重叠层分块），
// 带与带之间直接续接；某一栏内部有重叠层时，块间仍留 layerBoundary 空行。
function readBandsInOrder(groups) {
  const out = [];
  for (const group of groups) {
    if (!group.length) continue;
    const result = glyphsToLines(group);
    if (result.layered) {
      if (out.length) out.push({ text: '', x: 0, y: 0, size: 0, layerBoundary: true });
      out.push(...result.lines);
    } else {
      out.push(...result.lines);
    }
  }
  return out;
}

async function loadDocument(bytes) {
  const pdfjs = await loadPdfjs();
  return pdfjs.getDocument({
    data: bytes,
    isEvalSupported: false,
    useSystemFonts: false,
    disableFontFace: true,
    standardFontDataUrl: STANDARD_FONTS,
    cMapUrl: CMAPS,
    cMapPacked: true,
  }).promise;
}

export async function readPdf(buf) {
  const bytes = toBytes(buf);

  let doc = null;
  try {
    try {
      doc = await loadDocument(bytes);
    } catch (err) {
      if (isPasswordException(err)) return encryptedPdfDocument(err);
      throw err;
    }

    const meta = {
      title: null,
      author: null,
      pageCount: doc.numPages,
      encrypted: false,
    };
    try {
      const info = (await doc.getMetadata())?.info || {};
      meta.title = normalizeText(info.Title);
      meta.author = normalizeText(info.Author);
    } catch {
      // 元数据可有可无，读不到不影响正文。
    }

    const pages = [];
    for (let i = 1; i <= doc.numPages; i += 1) {
      const page = await doc.getPage(i);
      const viewport = page.getViewport({ scale: 1 });
      const textContent = await page.getTextContent();
      const lines = itemsToLines(textContent.items || [], viewport.transform);
      // text 是归一化后的行文本：行内已按间距补空格、行尾空白已去掉，行间用 \n。
      // charCount 是这个归一化字符串的 UTF-16 长度，不是 PDF 原始字形/字节数。
      const text = lines.map((line) => line.text).join('\n');
      pages.push({
        index: i - 1,
        width: viewport.width,
        height: viewport.height,
        text,
        lines,
        charCount: text.length,
        // 纯图片页抽不到任何字符，这里为 false；调用方据此区分「无文本层」与真空白。
        hasText: hasVisibleText(text),
      });
      page.cleanup();
    }

    return { pages, meta };
  } finally {
    if (doc) {
      try {
        await doc.destroy();
      } catch {
        // destroy 失败不该盖掉上面的真实结果。
      }
    }
  }
}

export async function extractText(buf) {
  const { pages, meta } = await readPdf(buf);
  if (meta && meta.encrypted) throw passwordRequiredError();
  return pages.map((page) => page.text).join('\f');
}
