// server/docx-write.mjs
// 模块 2：docx 回写。
// 老子只改该改的块，没变的块一个字节都不许动。

import { zip } from './zip.mjs';



// ---------------------------------------------------------------------------
// XML 工具
// ---------------------------------------------------------------------------

function esc(s) {
  return String(s ?? '')
    // XML 1.0 非法控制字符。\t \n \r 合法，必须保留（emitText 会把 \t/\n 变成标签）
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function attrSuffix(name, value) {
  return ` ${name}="${esc(value)}"`;
}

// 结构化深比较，忽略对象字段顺序
function deepEqual(a, b) {
  if (a === b) return true;
  if (a === null || b === null) return false;
  if (typeof a !== typeof b) return false;
  if (typeof a !== 'object') return false;

  const aArr = Array.isArray(a);
  const bArr = Array.isArray(b);
  if (aArr !== bArr) return false;

  if (aArr) {
    if (a.length !== b.length) return false;
    for (let i = 0; i < a.length; i++) {
      if (!deepEqual(a[i], b[i])) return false;
    }
    return true;
  }

  const ka = Object.keys(a);
  const kb = Object.keys(b);
  if (ka.length !== kb.length) return false;
  ka.sort();
  kb.sort();
  for (let i = 0; i < ka.length; i++) {
    if (ka[i] !== kb[i]) return false;
    if (!deepEqual(a[ka[i]], b[kb[i]])) return false;
  }
  return true;
}

// ---------------------------------------------------------------------------
// 序列化
// ---------------------------------------------------------------------------

// 文本节点里的 \t / \n 是从 <w:tab/> / <w:br/> 解析回来的，写回去时要还原
function emitText(text) {
  let out = '';
  let buf = '';
  const flush = () => {
    if (buf.length) {
      out += `<w:t xml:space="preserve">${esc(buf)}</w:t>`;
      buf = '';
    }
  };
  for (const ch of String(text ?? '')) {
    if (ch === '\t') {
      flush();
      out += '<w:tab/>';
    } else if (ch === '\n') {
      flush();
      out += '<w:br/>';
    } else {
      buf += ch;
    }
  }
  flush();
  if (!out) out = '<w:t xml:space="preserve"></w:t>';
  return out;
}

function serializeRun(run) {
  let rPr = '';
  if (run.styleId) rPr += `<w:rStyle w:val="${esc(run.styleId)}"/>`;
  if (run.font) {
    rPr += `<w:rFonts${attrSuffix('w:ascii', run.font)}${attrSuffix('w:hAnsi', run.font)}${attrSuffix('w:eastAsia', run.font)}/>`;
  }
  if (run.bold) rPr += '<w:b/>';
  else if (run.boldOff) rPr += '<w:b w:val="0"/>';
  if (run.italic) rPr += '<w:i/>';
  else if (run.italicOff) rPr += '<w:i w:val="0"/>';
  if (run.color != null && run.color !== '') rPr += `<w:color w:val="${esc(run.color)}"/>`;
  if (run.size != null) rPr += `<w:sz w:val="${esc(run.size)}"/>`;
  if (run.underline) rPr += '<w:u w:val="single"/>';
  // ST_Underline 只认 none，"0" 会让 python-docx 抛 ValueError
  else if (run.underlineOff) rPr += '<w:u w:val="none"/>';

  const rPrXml = rPr ? `<w:rPr>${rPr}</w:rPr>` : '';
  const inner = `<w:r>${rPrXml}${emitText(run.text)}</w:r>`;

  // fldSimple 的页码域：run 就是域的结果，包回 <w:fldSimple> 保持语义。
  // fldChar 三件套的结果 run（source=chars）不能包，begin/instr/separate/end
  // 还在 keepInline 里，这里只输出结果文字。
  if (run.field && run.field.source === 'simple') {
    const instr = run.field.instr != null && String(run.field.instr).trim()
      ? run.field.instr
      : (run.field.kind === 'NUMPAGES' ? ' NUMPAGES ' : ' PAGE ');
    return `<w:fldSimple w:instr="${esc(instr)}">${inner}</w:fldSimple>`;
  }

  // 超链接 run 写回时包回 <w:hyperlink>。优先复用解析出来的 rId，
  // 内部锚点走 w:anchor；两个都没有就保留一个裸容器，至少文字不丢。
  const link = run.link;
  if (link && typeof link === 'object') {
    let attrs = '';
    if (link.relId) attrs += ` r:id="${esc(link.relId)}"`;
    if (link.anchor) attrs += ` w:anchor="${esc(link.anchor)}"`;
    return `<w:hyperlink${attrs}>${inner}</w:hyperlink>`;
  }
  return inner;
}

// drawing/pict/object 是 run 的子元素，插回段落时必须包一层 w:r
function inlineFragmentXml(item) {
  const xml = String((item && item.xml) || '');
  if (xml.startsWith('<w:drawing') || xml.startsWith('<w:pict') || xml.startsWith('<w:object')) {
    return `<w:r>${xml}</w:r>`;
  }
  return xml;
}

// 按 afterRunIndex 把不建模的 inline 片段插回 runs 之间；位置越界就放段末
function serializeInlineItems(items, runs) {
  const count = runs.length;
  const buckets = new Map();
  for (const it of items) {
    // 超链接已经下钻成模型 run，原文只留给读侧兼容，写回时不能再吐一遍。
    if (it && it.modeled) continue;
    let pos = Number(it && it.afterRunIndex);
    if (!Number.isFinite(pos) || pos > count - 1) pos = count - 1;
    if (pos < -1) pos = -1;
    if (!buckets.has(pos)) buckets.set(pos, []);
    buckets.get(pos).push(it);
  }
  let out = '';
  for (const it of buckets.get(-1) || []) out += inlineFragmentXml(it);
  for (let i = 0; i < count; i++) {
    out += runs[i];
    for (const it of buckets.get(i) || []) out += inlineFragmentXml(it);
  }
  return out;
}

// 从一段 run XML 里剥掉 drawing / pict / object（删图保文时用）。
function stripDrawingXml(xml) {
  return String(xml || '')
    .replace(/<w:drawing\b[\s\S]*?<\/w:drawing>/g, '')
    .replace(/<w:pict\b[\s\S]*?<\/w:pict>/g, '')
    .replace(/<w:object\b[\s\S]*?<\/w:object>/g, '');
}

function serializePara(block, ctx) {
  let pPr = '';
  if (block.pStyle) pPr += `<w:pStyle w:val="${esc(block.pStyle)}"/>`;
  if (block.numId != null) {
    const ilvl = Number(block.ilvl ?? 0) || 0;
    pPr += `<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${esc(block.numId)}"/></w:numPr>`;
  }
  if (block.spaceBefore != null || block.spaceAfter != null
    || block.lineValue != null || block.lineRule != null) {
    let a = '';
    if (block.spaceBefore != null) a += attrSuffix('w:before', block.spaceBefore);
    if (block.spaceAfter != null) a += attrSuffix('w:after', block.spaceAfter);
    if (block.lineValue != null) a += attrSuffix('w:line', block.lineValue);
    if (block.lineRule != null) a += attrSuffix('w:lineRule', block.lineRule);
    if (a) pPr += `<w:spacing${a}/>`;
  }
  if (block.indentLeft != null || block.indentFirst != null) {
    let a = '';
    if (block.indentLeft != null) a += attrSuffix('w:left', block.indentLeft);
    if (block.indentFirst != null) {
      // 负数来自 <w:hanging>，写回必须是 w:hanging，w:firstLine 不允许负值
      const v = Number(block.indentFirst);
      if (Number.isFinite(v) && v < 0) a += attrSuffix('w:hanging', -v);
      else a += attrSuffix('w:firstLine', block.indentFirst);
    }
    pPr += `<w:ind${a}/>`;
  }
  if (block.align) {
    // OOXML 的两端对齐叫 both，模型里统一叫 justify
    const jc = block.align === 'justify' ? 'both' : block.align;
    pPr += `<w:jc w:val="${esc(jc)}"/>`;
  }

  const pPrXml = pPr ? `<w:pPr>${pPr}</w:pPr>` : '';
  const runs = (block.runs || []).map(serializeRun);
  // 同段改图：只有新图确实拿得到 r:embed 才替换；否则保留原 drawing
  const keepImage = block.__keepImage;
  const canKeepImage = !!(keepImage && ctx && imageRelId(keepImage, ctx));

  const dropImages = block.__dropImages === true;
  let body;
  if (Array.isArray(block.keepInline)) {
    let items = block.keepInline;
    if (dropImages) {
      items = items.filter((it) => !/^<w:(drawing|pict|object)\b/.test(String(it && it.xml)));
    } else if (canKeepImage) {
      items = items.filter((it) => !String(it && it.xml).startsWith('<w:drawing'));
    }
    body = serializeInlineItems(items, runs);
    if (canKeepImage) body += `<w:r>${imageDrawingXml(keepImage, ctx)}</w:r>`;
  } else {
    body = runs.join('');
    const keep = block.keepXml ? (dropImages ? stripDrawingXml(block.keepXml) : block.keepXml) : '';
    if (keep) body += `<w:r>${keep}</w:r>`;
    if (canKeepImage) body += `<w:r>${imageDrawingXml(keepImage, ctx)}</w:r>`;
  }
  return `<w:p>${pPrXml}${body}</w:p>`;
}

function cellSpan(cell) {
  const n = cell && Number(cell.gridSpan);
  return Number.isFinite(n) && n > 1 ? Math.round(n) : 1;
}

function cellWidthDxa(cell) {
  if (!cell) return null;
  const type = cell.tcWType ? String(cell.tcWType).toLowerCase() : 'dxa';
  if (type !== 'dxa') return null;
  const n = Number(cell.tcW);
  return Number.isFinite(n) && n > 0 ? Math.round(n) : null;
}

// 列宽：单跨格优先用 tcW，跨列格按跨度摊，剩下的按表宽均分，兜底 2400。
function computeTableGrid(block, rows) {
  let cols = 1;
  for (const row of rows) {
    let sum = 0;
    for (const c of (Array.isArray(row) ? row : [])) sum += cellSpan(c);
    if (sum > cols) cols = sum;
  }

  const widths = new Array(cols).fill(null);
  for (const row of rows) {
    let col = 0;
    for (const cell of (Array.isArray(row) ? row : [])) {
      const span = cellSpan(cell);
      const n = cellWidthDxa(cell);
      if (span === 1 && col < cols && widths[col] == null && n != null) widths[col] = n;
      col += span;
    }
  }
  for (const row of rows) {
    let col = 0;
    for (const cell of (Array.isArray(row) ? row : [])) {
      const span = cellSpan(cell);
      const n = cellWidthDxa(cell);
      if (span > 1 && n != null && col + span <= cols) {
        let allNull = true;
        for (let i = col; i < col + span; i++) {
          if (widths[i] != null) { allNull = false; break; }
        }
        if (allNull) {
          const each = Math.max(1, Math.round(n / span));
          for (let i = col; i < col + span; i++) widths[i] = each;
        }
      }
      col += span;
    }
  }

  const nulls = widths.filter((n) => n == null).length;
  if (nulls) {
    const known = widths.reduce((s, n) => s + (n || 0), 0);
    const tblW = Number(block && block.tblW);
    let total = Number.isFinite(tblW) && tblW > 0 ? tblW : 2400 * cols;
    if (total <= known) total = known + 2400 * nulls;
    const each = Math.max(1, Math.round((total - known) / nulls));
    for (let i = 0; i < cols; i++) if (widths[i] == null) widths[i] = each;
  }
  return widths;
}

function tableGridXml(block, widthsIn) {
  const rows = Array.isArray(block && block.rows) ? block.rows : [];
  const widths = widthsIn || computeTableGrid(block || {}, rows);
  let grid = '';
  for (const n of widths) grid += `<w:gridCol w:w="${n}"/>`;
  return `<w:tblGrid>${grid}</w:tblGrid>`;
}

function serializeTable(block, styles, ctx) {
  const rows = Array.isArray(block.rows) ? block.rows : [];
  const widths = computeTableGrid(block, rows);
  const cols = widths.length;

  const borders =
    '<w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>' +
    '<w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/>' +
    '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/>' +
    '<w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/>' +
    '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/>' +
    '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/>';

  let trs = '';
  for (const row of rows) {
    const cells = Array.isArray(row) ? row : [];
    let tcs = '';
    let col = 0;
    for (const cell of cells) {
      const span = cellSpan(cell);
      const startCol = col;
      col += span;

      const blocks = Array.isArray(cell && cell.blocks) ? cell.blocks : [];
      const inner = blocks.length
        ? blocks.map((b) => serializeBlock(b, styles, ctx)).join('')
        : '<w:p></w:p>';

      let width = cell && Number(cell.tcW);
      if (!Number.isFinite(width) || width <= 0) {
        width = 0;
        for (let i = startCol; i < startCol + span && i < cols; i++) width += widths[i];
        if (!width) width = 2400;
      }
      const widthType = (cell && cell.tcWType) || 'dxa';

      let tcPr = `<w:tcW w:w="${Math.round(width)}" w:type="${esc(widthType)}"/>`;
      if (span > 1) tcPr += `<w:gridSpan w:val="${span}"/>`;
      if (cell && cell.vMerge === 'restart') tcPr += '<w:vMerge w:val="restart"/>';
      else if (cell && cell.vMerge === 'continue') tcPr += '<w:vMerge/>';

      tcs += `<w:tc><w:tcPr>${tcPr}</w:tcPr>${inner}</w:tc>`;
    }
    // 行没铺满网格就补空格，保证 tblGrid 与 tc 覆盖一致
    for (; col < cols; col++) {
      tcs += `<w:tc><w:tcPr><w:tcW w:w="${widths[col]}" w:type="dxa"/></w:tcPr><w:p></w:p></w:tc>`;
    }
    trs += `<w:tr>${tcs}</w:tr>`;
  }

  return (
    '<w:tbl>' +
    '<w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>' + borders + '</w:tblBorders></w:tblPr>' +
    tableGridXml(block, widths) +
    trs +
    '</w:tbl>'
  );
}
// block.id 稳定哈希，用来给 docPr/cNvPr 造独一无二的 id
function stableId(block) {
  let h = 2166136261;
  const s = String(block && block.id != null ? block.id : 'image');
  for (let i = 0; i < s.length; i++) h = Math.imul(h ^ s.charCodeAt(i), 16777619) >>> 0;
  return (h % 2147483000) + 1;
}

function imageRelId(block, ctx) {
  if (ctx && ctx.imageRel && ctx.imageRel.has(block)) return ctx.imageRel.get(block);
  return block.relId || '';
}

function imageDocPrId(block, ctx) {
  if (ctx && ctx.imageIds && ctx.imageIds.has(block)) return ctx.imageIds.get(block);
  return stableId(block);
}

function imageDrawingXml(block, ctx) {
  const cx = Math.max(0, Math.round(Number(block.width) || 0));
  const cy = Math.max(0, Math.round(Number(block.height) || 0));
  const rId = imageRelId(block, ctx);
  const uid = imageDocPrId(block, ctx);

  return (
    '<w:drawing>' +
    '<wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0">' +
    `<wp:extent cx="${cx}" cy="${cy}"/>` +
    `<wp:docPr id="${uid}" name="Picture ${uid}"/>` +
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
    '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    `<pic:nvPicPr><pic:cNvPr id="${uid}" name="img${uid}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    '<pic:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="' + esc(rId) + '"/>' +
    '<a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
    '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>' +
    '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>'
  );
}

function serializeImage(block, ctx) {
  const rId = imageRelId(block, ctx);
  // 拿不到 r:embed 就别硬造空图；有原 XML 就原样吐回去
  if (!rId) {
    if (block.keepXml) return `<w:p><w:r>${block.keepXml}</w:r></w:p>`;
    throw new Error('serializeImage: 图片块没有 r:embed，拒绝重建');
  }
  return `<w:p><w:r>${imageDrawingXml(block, ctx)}</w:r></w:p>`;
}

export function serializeBlock(block, styles = {}, ctx = null) {
  if (!block || typeof block !== 'object') {
    throw new Error('serializeBlock: block 不是对象');
  }
  switch (block.type) {
    case 'para':
      return serializePara(block, ctx);
    case 'table':
      return serializeTable(block, styles || {}, ctx);
    case 'image':
      return serializeImage(block, ctx);
    default:
      throw new Error(`serializeBlock: 不认识的 block.type=${block.type}`);
  }
}

// ---------------------------------------------------------------------------
// 区间补丁
// ---------------------------------------------------------------------------

// 从后往前替换，否则前面修改会让后面的下标失效。
// start 相同的情况下，end 大的（替换/删除）先做，插入后做。
function applyEdits(xml, edits) {
  if (!edits || !edits.length) return xml;
  const sorted = edits.slice().sort((a, b) => b.start - a.start || b.end - a.end);
  let out = xml;
  let guard = Infinity;
  for (const ed of sorted) {
    if (ed.end > guard) {
      throw new Error(`patchPart: 区间重叠 start=${ed.start} end=${ed.end} guard=${guard}`);
    }
    out = out.slice(0, ed.start) + ed.text + out.slice(ed.end);
    guard = ed.start;
  }
  return out;
}

// 某个 part 根节点（w:body / w:hdr / w:ftr）内容开始的位置，新增块插这里。
function partContentStart(xml) {
  const m = /<w:(?:body|hdr|ftr)\b[^>]*>/.exec(xml);
  return m ? m.index + m[0].length : 0;
}

// 通用块级差分：同一套 oldBlocks/ranges 只切自己那个 part。
// 页眉 part 的 ranges 和 document.xml 的 ranges 必须分表，绝不许混用。
// ctx 是图片上下文（可为 null）；没图时传 null 即可。
function patchPart(xml, ranges, oldBlocks, newBlocks, styles = {}, ctx = null) {
  const oldList = Array.isArray(oldBlocks) ? oldBlocks : [];
  const newList = Array.isArray(newBlocks) ? newBlocks : [];
  const newById = new Map();
  for (const b of newList) if (b && b.id != null) newById.set(b.id, b);

  const edits = [];
  for (const ob of oldList) {
    if (!ob || ob.id == null) continue;
    const range = getRange(ranges, ob.id);
    if (!range) continue;
    const [start, end] = range;
    const nb = newById.get(ob.id);
    if (!nb) {
      edits.push({ start, end, text: '' });
      continue;
    }
    if (deepEqual(ob, nb)) continue;

    let placed = false;
    if (ob.type === 'table' && nb.type === 'table') {
      const gridCtx = { xml, ranges, fixes: [], seen: new Set() };
      const nested = tryDiffTable(ob, nb, ranges, gridCtx);
      if (nested) {
        for (const ed of nested) {
          edits.push({ start: ed.start, end: ed.end, text: serializeBlock(ed.block, styles, ctx) });
        }
        for (const fix of gridCtx.fixes) edits.push(fix);
        placed = true;
      }
    }
    if (!placed) {
      edits.push({ start, end, text: serializeBlock(nb, styles, ctx) });
    }
  }

  // 新增块挂到文档顺序里前一个老块的 end 后面
  const contentStart = partContentStart(xml);
  let anchor = null;
  const groups = new Map();
  for (const nb of newList) {
    if (!nb || nb.id == null) continue;
    const range = getRange(ranges, nb.id);
    if (range) {
      anchor = range[1];
      continue;
    }
    const pos = anchor == null ? contentStart : anchor;
    groups.set(pos, (groups.get(pos) || '') + serializeBlock(nb, styles, ctx));
  }
  for (const [pos, text] of groups) edits.push({ start: pos, end: pos, text });

  if (!edits.length) return { xml, changed: false };
  const out = applyEdits(xml, edits);
  return { xml: out, changed: out !== xml };
}

// 页眉/页脚 part 独立补丁：正文改了也一个字节不动，只有页眉块变了才写 headerN.xml。
function patchDecorParts(orig, doc, styles, files) {
  const parts = orig && orig.decorParts;
  const oldSecs = orig && orig.doc && orig.doc.sections;
  if (!parts || !oldSecs || !oldSecs.length) return false;

  const newSecs = doc && doc.sections;
  let changed = false;
  for (const kind of ['header', 'footer']) {
    const part = parts[kind];
    if (!part) continue;
    const oldBlocks = oldSecs[0] && oldSecs[0][kind] ? oldSecs[0][kind].blocks : [];
    const newBlocks = newSecs && newSecs[0] && newSecs[0][kind] ? newSecs[0][kind].blocks : [];
    const res = patchPart(part.xml, part.ranges, oldBlocks, newBlocks, styles, null);
    if (res.changed) {
      files.set(part.partName, new TextEncoder().encode(res.xml));
      changed = true;
    }
  }
  return changed;
}

// ---------------------------------------------------------------------------
// 回写
// ---------------------------------------------------------------------------

function toFilesMap(files) {
  const out = new Map();
  if (files instanceof Map) {
    for (const [k, v] of files) out.set(k, toBytes(v));
    return out;
  }
  if (files && typeof files === 'object') {
    for (const [k, v] of Object.entries(files)) out.set(k, toBytes(v));
  }
  return out;
}

function toBytes(v) {
  if (v instanceof Uint8Array) return v;
  if (typeof v === 'string') return new TextEncoder().encode(v);
  if (v && typeof v === 'object' && typeof v.length === 'number') return new Uint8Array(v);
  throw new Error('docx-write: 文件条目不是字节数组');
}

function getRange(ranges, id) {
  if (!ranges) return undefined;
  if (ranges instanceof Map) return ranges.get(id);
  return ranges[id];
}

function flattenTopBlocks(doc) {
  if (!doc || !Array.isArray(doc.sections)) return [];
  const out = [];
  for (const sec of doc.sections) {
    if (sec && Array.isArray(sec.blocks)) out.push(...sec.blocks);
  }
  return out;
}

function findBodyContentStart(xml) {
  const m = /<w:body\b[^>]*>/.exec(xml);
  return m ? m.index + m[0].length : 0;
}

// ---------------------------------------------------------------------------
// 图片资源准备：data URL -> media 文件 + 关系 id
// ---------------------------------------------------------------------------

const EXT_MIME = {
  png: 'image/png', jpeg: 'image/jpeg', jpg: 'image/jpeg',
  gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml',
  webp: 'image/webp', tif: 'image/tiff', tiff: 'image/tiff',
  emf: 'image/x-emf', wmf: 'image/x-wmf',
};

function extToMime(ext) {
  return EXT_MIME[String(ext).toLowerCase()] || 'application/octet-stream';
}

function sameBytes(a, b) {
  if (!a || !b || a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return false;
  return true;
}

function decodeDataUrl(src) {
  const m = /^data:([^,]*?),(.*)$/s.exec(String(src));
  if (!m) return null;
  const meta = m[1] || '';
  const isBase64 = /;base64/i.test(meta);
  const mime = (meta.split(';')[0] || '').trim().toLowerCase();
  let bytes;
  if (isBase64) {
    bytes = Buffer.from(m[2], 'base64');
  } else {
    try { bytes = Buffer.from(decodeURIComponent(m[2]), 'utf8'); }
    catch { bytes = Buffer.from(m[2], 'utf8'); }
  }
  if (!bytes.length) return null;
  return { bytes, mime };
}

// 不信 mime，先看魔数，再看 svg 文本特征，最后才退回 mime
function sniffExt(bytes, mime) {
  const b = bytes;
  if (b.length >= 4 && b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) return 'png';
  if (b.length >= 3 && b[0] === 0xff && b[1] === 0xd8 && b[2] === 0xff) return 'jpeg';
  if (b.length >= 3 && b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) return 'gif';
  if (b.length >= 2 && b[0] === 0x42 && b[1] === 0x4d) return 'bmp';
  if (b.length >= 12 &&
      b[0] === 0x52 && b[1] === 0x49 && b[2] === 0x46 && b[3] === 0x46 &&
      b[8] === 0x57 && b[9] === 0x45 && b[10] === 0x42 && b[11] === 0x50) return 'webp';
  // EMF：header type=1，偏移 40 处是 " EMF"
  if (b.length >= 44 && b[0] === 1 && b[1] === 0 && b[2] === 0 && b[3] === 0 &&
      b[40] === 0x20 && b[41] === 0x45 && b[42] === 0x4d && b[43] === 0x46) return 'emf';
  // WMF：placeable 头 D7 CD C6 9A，或标准头 01 00 09 00
  if (b.length >= 4 &&
      ((b[0] === 0xd7 && b[1] === 0xcd && b[2] === 0xc6 && b[3] === 0x9a) ||
       (b[0] === 0x01 && b[1] === 0x00 && b[2] === 0x09 && b[3] === 0x00))) return 'wmf';
  // TIFF：II*\0 或 MM\0*
  if (b.length >= 4 &&
      ((b[0] === 0x49 && b[1] === 0x49 && b[2] === 0x2a && b[3] === 0x00) ||
       (b[0] === 0x4d && b[1] === 0x4d && b[2] === 0x00 && b[3] === 0x2a))) return 'tiff';
  const head = Buffer.from(b.subarray(0, Math.min(b.length, 256))).toString('utf8').trim().toLowerCase();
  if (head.startsWith('<?xml') || head.startsWith('<svg') || head.includes('<svg')) return 'svg';
  const byMime = {
    'image/png': 'png', 'image/jpeg': 'jpeg', 'image/jpg': 'jpeg', 'image/gif': 'gif',
    'image/bmp': 'bmp', 'image/svg+xml': 'svg', 'image/webp': 'webp',
    'image/tiff': 'tiff', 'image/x-emf': 'emf', 'image/x-wmf': 'wmf',
  };
  return byMime[mime] || 'png';
}

function resolveRelTarget(target) {
  let t = String(target).replace(/\\/g, '/');
  try { t = decodeURIComponent(t); } catch { /* keep */ }
  if (t.startsWith('/')) return t.replace(/^\/+/, '');
  const out = [];
  for (const part of ('word/' + t).split('/')) {
    if (!part || part === '.') continue;
    if (part === '..') out.pop();
    else out.push(part);
  }
  return out.join('/');
}

function scanRels(xml) {
  const ids = new Set();
  const targets = new Map();
  let max = 0;
  const re = /<Relationship\b([^>]*?)\/?>/g;
  let m;
  while ((m = re.exec(xml))) {
    const attrs = m[1];
    const id = /\bId="([^"]*)"/.exec(attrs);
    if (!id) continue;
    ids.add(id[1]);
    const num = /^rId(\d+)$/.exec(id[1]);
    if (num) max = Math.max(max, Number(num[1]));
    const target = /\bTarget="([^"]*)"/.exec(attrs);
    if (target) targets.set(id[1], target[1]);
  }
  return { ids, targets, max };
}

// 表格单元格里的图片也要收，不然 serializeTable 里嵌 image 就没 rId
function collectImageBlocks(block, out) {
  if (!block || typeof block !== 'object') return;
  if (block.type === 'image') { out.push(block); return; }
  if (block.type === 'table' && Array.isArray(block.rows)) {
    for (const row of block.rows) {
      if (!Array.isArray(row)) continue;
      for (const cell of row) {
        const blocks = cell && Array.isArray(cell.blocks) ? cell.blocks : [];
        for (const b of blocks) collectImageBlocks(b, out);
      }
    }
  }
}

// 只处理「这次真的要重新序列化」的图片块。没改的块走字节透传，别动它的 rels。
function prepareImages(imageBlocks, files) {
  const ctx = { imageRel: new Map(), imageIds: new Map() };
  if (!imageBlocks.length) return ctx;

  // docPr id 从 100000 起，本次写回的图片块之间绝不重复
  for (let i = 0; i < imageBlocks.length; i++) ctx.imageIds.set(imageBlocks[i], 100000 + i);

  let relsXml = files.has('word/_rels/document.xml.rels')
    ? Buffer.from(files.get('word/_rels/document.xml.rels')).toString('utf8')
    : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';

  const { ids, targets, max } = scanRels(relsXml);
  let ridCounter = max;
  const nextRid = () => {
    let id;
    do { ridCounter += 1; id = `rId${ridCounter}`; } while (ids.has(id));
    ids.add(id);
    return id;
  };

  const existingMedia = new Set();
  for (const key of files.keys()) if (key.startsWith('word/media/')) existingMedia.add(key);
  let mediaCounter = 0;
  const nextMediaName = (ext) => {
    let name;
    do {
      mediaCounter += 1;
      name = `image${mediaCounter}.${ext}`;
    } while (existingMedia.has('word/media/' + name));
    existingMedia.add('word/media/' + name);
    return name;
  };

  const srcMap = new Map();       // 同一个 data URL 只落一份文件、一个 rId
  const newRels = [];
  const newExts = new Set();

  const existingBytesMatch = (rid, bytes) => {
    const target = targets.get(rid);
    if (!target) return false;
    const data = files.get(resolveRelTarget(target));
    return data ? sameBytes(data, bytes) : false;
  };

  for (const block of imageBlocks) {
    if (block.src) {
      const dec = decodeDataUrl(block.src);
      if (!dec) {
        if (block.relId) ctx.imageRel.set(block, block.relId);
        continue;
      }
      // 已有 rId 且指向的字节一模一样：复用，别造重复 media
      if (block.relId && existingBytesMatch(block.relId, dec.bytes)) {
        ctx.imageRel.set(block, block.relId);
        continue;
      }
      let rid = srcMap.get(block.src);
      if (!rid) {
        const ext = sniffExt(dec.bytes, dec.mime);
        const name = nextMediaName(ext);
        files.set('word/media/' + name, dec.bytes);
        rid = nextRid();
        newRels.push(
          `<Relationship Id="${esc(rid)}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${esc(name)}"/>`
        );
        newExts.add(ext);
        srcMap.set(block.src, rid);
      }
      ctx.imageRel.set(block, rid);
    } else if (block.relId) {
      ctx.imageRel.set(block, block.relId);
    }
  }

  if (newRels.length) {
    const marker = '</Relationships>';
    if (relsXml.includes(marker)) relsXml = relsXml.replace(marker, newRels.join('') + marker);
    else relsXml += newRels.join('');
    files.set('word/_rels/document.xml.rels', new TextEncoder().encode(relsXml));
  }

  if (newExts.size) {
    let ctXml = files.has('[Content_Types].xml')
      ? Buffer.from(files.get('[Content_Types].xml')).toString('utf8')
      : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>';
    let add = '';
    for (const ext of newExts) {
      const escExt = ext.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      if (!new RegExp(`<Default\\b[^>]*\\bExtension="${escExt}"`, 'i').test(ctXml)) {
        add += `<Default Extension="${esc(ext)}" ContentType="${esc(extToMime(ext))}"/>`;
      }
    }
    if (add) {
      // OPC 要求所有 <Default> 必须排在 <Override> 之前
      const firstOverride = ctXml.search(/<Override\b/);
      if (firstOverride >= 0) {
        ctXml = ctXml.slice(0, firstOverride) + add + ctXml.slice(firstOverride);
      } else {
        const marker = '</Types>';
        if (ctXml.includes(marker)) ctXml = ctXml.replace(marker, add + marker);
        else ctXml += add;
      }
      files.set('[Content_Types].xml', new TextEncoder().encode(ctXml));
    }
  }

  return ctx;
}

function normBlocks(cell) {
  return cell && Array.isArray(cell.blocks) ? cell.blocks : [];
}

// 表格结构必须逐格对得上（行列数、每格块数、块 id/type）。
// 对不上就是新增/删除行列，只能整表重建。
function sameTableShape(ob, nb) {
  const oRows = Array.isArray(ob.rows) ? ob.rows : [];
  const nRows = Array.isArray(nb.rows) ? nb.rows : [];
  if (oRows.length !== nRows.length) return false;
  for (let r = 0; r < oRows.length; r++) {
    const oCells = Array.isArray(oRows[r]) ? oRows[r] : [];
    const nCells = Array.isArray(nRows[r]) ? nRows[r] : [];
    if (oCells.length !== nCells.length) return false;
    for (let c = 0; c < oCells.length; c++) {
      const oBlocks = normBlocks(oCells[c]);
      const nBlocks = normBlocks(nCells[c]);
      if (oBlocks.length !== nBlocks.length) return false;
      for (let i = 0; i < oBlocks.length; i++) {
        const a = oBlocks[i];
        const b = nBlocks[i];
        if (!a || !b || a.id !== b.id || a.type !== b.type) return false;
      }
    }
  }
  return true;
}

// 只改单元格里的嵌套段落区间；<w:tcPr>(gridSpan/vMerge)、<w:tblGrid>(列宽)、
// <w:trPr>(行高) 都在区间外面，一个字节不动。返回 null 表示没法局部改。
function tableHasGrid(xml, range) {
  const [s, e] = range;
  let slice = xml.slice(s, e);
  // 只看本表头（第一行之前），避免把嵌套表的 tblGrid 当成自己的
  const tr = slice.search(/<w:tr\b/);
  if (tr >= 0) slice = slice.slice(0, tr);
  return /<w:tblGrid\b/.test(slice);
}

function tblPrInsertPos(xml, range) {
  const [s, e] = range;
  const slice = xml.slice(s, e);
  const pr = /<w:tblPr\b[^>]*>[\s\S]*?<\/w:tblPr>/.exec(slice);
  if (pr) return s + pr.index + pr[0].length;
  const prSelf = /<w:tblPr\b[^>]*\/>/.exec(slice);
  if (prSelf) return s + prSelf.index + prSelf[0].length;
  const open = /<w:tbl\b[^>]*>/.exec(slice);
  return open ? s + open.index + open[0].length : s;
}

// 局部补丁只替换单元格里的段落，不会碰 tblGrid；原表缺就补一个
function ensureTableGrid(block, ctx) {
  const range = getRange(ctx.ranges, block.id);
  if (!range) return;
  const key = `${range[0]}:${range[1]}`;
  if (ctx.seen.has(key)) return;
  if (tableHasGrid(ctx.xml, range)) return;
  ctx.seen.add(key);
  const pos = tblPrInsertPos(ctx.xml, range);
  ctx.fixes.push({ start: pos, end: pos, text: tableGridXml(block) });
}

function diffTableBlocks(ob, nb, ranges, ctx) {
  const out = [];
  const oRows = ob.rows;
  const nRows = nb.rows;
  for (let r = 0; r < oRows.length; r++) {
    const oCells = oRows[r];
    const nCells = nRows[r];
    for (let c = 0; c < oCells.length; c++) {
      const oBlocks = normBlocks(oCells[c]);
      const nBlocks = normBlocks(nCells[c]);
      for (let i = 0; i < oBlocks.length; i++) {
        const a = oBlocks[i];
        const b = nBlocks[i];
        if (deepEqual(a, b)) continue;
        if (a.type === 'para') {
          const range = getRange(ranges, a.id);
          if (!range) return null;
          out.push({ start: range[0], end: range[1], block: b });
        } else if (a.type === 'table' && sameTableShape(a, b)) {
          const sub = diffTableBlocks(a, b, ranges, ctx);
          if (!sub) {
            const range = getRange(ranges, a.id);
            if (!range) return null;
            out.push({ start: range[0], end: range[1], block: b });
          } else {
            ensureTableGrid(a, ctx);
            out.push(...sub);
          }
        } else {
          return null;
        }
      }
    }
  }
  return out;
}

function tryDiffTable(ob, nb, ranges, ctx) {
  if (!sameTableShape(ob, nb)) return null;
  const out = diffTableBlocks(ob, nb, ranges, ctx);
  if (out) ensureTableGrid(ob, ctx);
  return out;
}
function countDrawings(xml) {
  let n = 0;
  let i = 0;
  const s = String(xml || '');
  while ((i = s.indexOf('<w:drawing', i)) >= 0) { n++; i += 10; }
  return n;
}

export function writeDocx(orig, doc) {
  if (!orig || typeof orig.docXml !== 'string') {
    throw new Error('writeDocx: orig.docXml 缺失（需要 readDocx 的返回值）');
  }
  if (!doc) throw new Error('writeDocx: doc 缺失');

  const xml = orig.docXml;
  const ranges = orig.blockRanges;
  const styles = (doc && doc.styles) || {};

  const oldBlocks = flattenTopBlocks(orig.doc);
  const newBlocks = flattenTopBlocks(doc);

  const newById = new Map();
  for (const b of newBlocks) if (b && b.id != null) newById.set(b.id, b);

  const deletions = [];
  const replacements = [];   // { start, end, block }
  const addEntries = [];     // { pos, block }
  const paraByKey = new Map(); // "start:end" -> 带 drawing 的段落新块
  const origByKey = new Map(); // "start:end" -> 原文档里共用该区间的块（图文混排是两块）
  const gridCtx = { xml, ranges, fixes: [], seen: new Set() }; // 局部补丁缺 tblGrid 的表

  // 1) 删除 / 修改：按老块自己的区间来
  for (const ob of oldBlocks) {
    if (!ob || ob.id == null) continue;
    const range = getRange(ranges, ob.id);
    if (!range) continue; // 没区间没法补，跳过（理论上顶层都有）
    const [s, e] = range;
    {
      const rangeKey = `${s}:${e}`;
      let list = origByKey.get(rangeKey);
      if (!list) { list = []; origByKey.set(rangeKey, list); }
      list.push(ob);
    }
    const nb = newById.get(ob.id);
    if (!nb) {
      deletions.push({ start: s, end: e });
      continue;
    }
    // 带图段落和图片块共用同一个 <w:p> 区间，记下来供合并
    if (ob.type === 'para' && nb.type === 'para' && ob.keepXml) {
      paraByKey.set(`${s}:${e}`, nb);
    }
    if (deepEqual(ob, nb)) continue;

    if (ob.type === 'table' && nb.type === 'table') {
      // 结构没变：只替换改过的嵌套段落，别整表重建
      const nested = tryDiffTable(ob, nb, ranges, gridCtx);
      if (nested) {
        for (const ed of nested) replacements.push(ed);
        continue;
      }
    }
    replacements.push({ start: s, end: e, block: nb });
  }

  // 2) 新增：挂到新文档里它前面最近一个「老块」的 end 后面
  const bodyStart = findBodyContentStart(xml);
  let anchorPos = null;
  for (const nb of newBlocks) {
    if (!nb || nb.id == null) continue;
    const range = getRange(ranges, nb.id);
    if (range) {
      anchorPos = range[1];
      continue;
    }
    addEntries.push({ pos: anchorPos == null ? bodyStart : anchorPos, block: nb });
  }

  // 3) 按 start:end 合并去重。带图段落优先，图片改动并回段落，避免同区间重叠。
  const repMap = new Map();
  for (const r of replacements) {
    const key = `${r.start}:${r.end}`;
    let g = repMap.get(key);
    if (!g) {
      g = { start: r.start, end: r.end, blocks: [] };
      repMap.set(key, g);
    }
    g.blocks.push(r.block);
  }
  const delMap = new Map();
  for (const d of deletions) delMap.set(`${d.start}:${d.end}`, { start: d.start, end: d.end });

  const merged = [];
  const allKeys = new Set([...repMap.keys(), ...delMap.keys()]);
  for (const key of allKeys) {
    const rep = repMap.get(key);
    const del = delMap.get(key);
    if (!rep) {
      // 同一个 <w:p> 可能拆成了「正文 para + 图片 image」两个块，共用一段区间。
      // 只删其中一个时，整段抹掉会连另一个块的内容一起丢。这里先看同区间还有
      // 哪些块在新文档里活着，按幸存者重建，不能幸存才真正删掉整个区间。
      const alive = (origByKey.get(key) || []).filter((b) => b && newById.get(b.id));
      const alivePara = alive.find((b) => b.type === 'para');
      const aliveImage = alive.find((b) => b.type === 'image' || b.type === 'textbox');
      if (alivePara) {
        // 只删了图：保留正文，序列化时去掉段落里的 drawing / pict
        merged.push({ start: del.start, end: del.end, block: { ...alivePara, __dropImages: true } });
        continue;
      }
      if (aliveImage) {
        // 只删了正文：保留图片段落
        merged.push({ start: del.start, end: del.end, block: aliveImage });
        continue;
      }
      merged.push({ start: del.start, end: del.end, block: null });
      continue;
    }
    let chosen = rep.blocks.find((b) => b && b.type === 'para') || rep.blocks[0];
    const imgs = rep.blocks.filter((b) => b && b.type === 'image');
    const para = paraByKey.get(key);
    if (para) {
      // 同段改图：用新图替换段落里原来的 drawing，文字和格式一起重排
      let paraBlock = chosen && chosen.type === 'para' ? chosen : para;
      if (imgs.length === 1 && countDrawings(paraBlock.keepXml) <= 1) {
        // 旧图先留着；serializePara 里只有新图拿得到 r:embed 才会真正替换
        paraBlock = { ...paraBlock, __keepImage: imgs[0] };
      }
      chosen = paraBlock;
    }
    merged.push({ start: rep.start, end: rep.end, block: chosen });
  }

  const files = toFilesMap(orig.files);

  // 4) 图片资源先落地：rId、media、rels、Content_Types
  const imageBlocks = [];
  for (const m of merged) {
    if (!m.block) continue;
    collectImageBlocks(m.block, imageBlocks);
    if (m.block.__keepImage) imageBlocks.push(m.block.__keepImage);
  }
  for (const a of addEntries) collectImageBlocks(a.block, imageBlocks);
  const imgCtx = prepareImages(imageBlocks, files);

  // 5) 序列化。同一插入点的新块按文档顺序拼
  const edits = [];
  for (const m of merged) {
    edits.push({
      start: m.start,
      end: m.end,
      text: m.block ? serializeBlock(m.block, styles, imgCtx) : '',
    });
  }
  const groups = new Map();
  for (const a of addEntries) {
    if (!groups.has(a.pos)) groups.set(a.pos, []);
    groups.get(a.pos).push(a.block);
  }
  // 4.5) 局部补丁保留的无 tblGrid 老表，补一个（插在 tblPr 之后）
  for (const fix of gridCtx.fixes) edits.push(fix);

  for (const [pos, blocks] of groups) {
    edits.push({
      start: pos,
      end: pos,
      text: blocks.map((b) => serializeBlock(b, styles, imgCtx)).join(''),
    });
  }

  // 正文有改动才重编码 document.xml；没改就原样透传。
  if (edits.length) {
    const out = applyEdits(xml, edits);
    const docEntry = files.get('word/document.xml');
    if (!docEntry) {
      throw new Error('writeDocx: 原始文件里没有 word/document.xml');
    }
    files.set('word/document.xml', new TextEncoder().encode(out));
  }

  // 页眉/页脚各自打补丁；没有改动时对应 part 字节完全不变。
  patchDecorParts(orig, doc, styles, files);

  return zip(files);
}
