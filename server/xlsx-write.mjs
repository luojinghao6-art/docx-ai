// XLSX 回写：只重写真正改过的 sheet part，其余 zip 条目原字节透传。
// 只用标准库 + server/zip.mjs，不碰 sharedStrings，不引第三方依赖。
import { zip } from './zip.mjs';

// Excel 工作表硬边界（和 Excel 自身一致）：1,048,576 行 x 16,384 列。
// 单次合并区再限 1,000,000 格：一个 A1:XFD1048576 的 merge 会在 coveredCells
// 里循环约 170 亿次，不设闸就是一行 XML 打挂进程。
const MAX_ROWS = 1048576;
const MAX_COLS = 16384;
const MAX_MERGE_CELLS = 1000000;
// 兜底：多个合法合并区叠加后的覆盖枚举总量，也给它一个上限。
const MAX_COVERED_CELLS = 8 * 1024 * 1024;

function mergeRangeError(message) {
  const err = new Error(message);
  err.statusCode = 400;
  err.code = 'EXCEL_MERGE_LIMIT';
  return err;
}

function assertMergeRange(range) {
  const rows = range.r2 - range.r1 + 1;
  const cols = range.c2 - range.c1 + 1;
  if (range.r1 < 0 || range.c1 < 0 || range.r2 >= MAX_ROWS || range.c2 >= MAX_COLS) {
    throw mergeRangeError('merge range outside Excel bounds (' + MAX_ROWS + ' rows x '
      + MAX_COLS + ' cols): ' + rangeRef(range));
  }
  const area = rows * cols;
  if (!Number.isSafeInteger(area) || area > MAX_MERGE_CELLS) {
    throw mergeRangeError('merge range too large: ' + area + ' cells (max '
      + MAX_MERGE_CELLS + '): ' + rangeRef(range));
  }
  return range;
}

// ---------------------------------------------------------------------------
// 入口
// ---------------------------------------------------------------------------

export function writeXlsx(orig, wb, sheets) {
  if (!orig || !orig.files) throw new TypeError('writeXlsx: orig.files is required');
  const files = orig.files instanceof Map ? orig.files : new Map(Object.entries(orig.files));
  const out = new Map(files);
  const list = normalizeSheets(wb, sheets);
  const metas = resolveSheetMetas(files);
  const sst = parseSharedStrings(textOf(files.get('xl/sharedStrings.xml')));

  // 客户端新增的 Style 追加进 styles.xml；已有 cellXfs 索引绝不重排。
  // remap: 模型 styleId -> 写回后真正使用的 styleId（命中已有 xf 时会回指）。
  const styleInfo = ensureStylesXml(files, out, wb);
  const styleRemap = styleInfo ? styleInfo.remap : null;

  const byName = new Map();
  for (const m of metas) if (m.name && m.target && !byName.has(m.name)) byName.set(m.name, m.target);

  let changed = 0;
  let wroteFormula = false;
  list.forEach((item, i) => {
    const sheet = item.sheet;
    if (!sheet) return;

    let path = sheet.path || item.path || null;
    if (!path && item.name) path = byName.get(item.name) || null;
    if (!path && metas[i] && metas[i].target) path = metas[i].target;
    if (!path || !files.has(path)) return;

    const originalXml = textOf(files.get(path));
    if (originalXml == null) return;

    // 语义级比较：模型和原始 XML 都归一化成同一份 canonical 串。
    // 公式的缓存值不参与比较，否则 reader 的公式求值会被误判成“用户改了格子”。
    if (canonicalOriginalSheet(originalXml, sst) === canonicalModelSheet(sheet)) return;

    const built = buildSheetXml(originalXml, sheet, styleRemap);
    if (/<f\b/.test(built)) wroteFormula = true;
    out.set(path, Buffer.from(built, 'utf8'));
    changed++;
  });

  // 回写了公式缓存值时，让 Excel/WPS 打开后强制重算（不信任旧缓存）。
  // 原文件已经有 fullCalcOnLoad="1" 时不改 workbook.xml，避免无谓的条目变化。
  if (changed > 0 && wroteFormula) ensureFullCalcOnLoad(files, out);

  // 一个格子都没动：如果调用方保留了原始字节，直接吐回去，连 zip 都不重打。
  if (changed === 0) {
    const raw = orig.raw || orig.buffer || orig.original || orig.source;
    if (raw instanceof Uint8Array) return new Uint8Array(raw);
  }
  return new Uint8Array(zip(out));
}

// ---------------------------------------------------------------------------
// sheets / zip part 定位
// ---------------------------------------------------------------------------

// 在 xl/workbook.xml 的 <calcPr> 上置 fullCalcOnLoad="1"；没有就按 schema 顺序插一个。
function ensureFullCalcOnLoad(files, out) {
  const path = 'xl/workbook.xml';
  const buf = files.get(path);
  if (!buf) return;
  const xml = Buffer.from(buf).toString('utf8');

  const m = /<calcPr\b[^>]*?\/?>/.exec(xml);
  let next;
  if (m) {
    if (/\bfullCalcOnLoad\s*=\s*["']1["']/.test(m[0])) return;
    const selfClose = /\/>$/.test(m[0]);
    let body = m[0].replace(/\s*\/?>$/, '');
    body = setAttr(body, 'fullCalcOnLoad', '1');
    const tag = body + (selfClose ? '/>' : '>');
    next = xml.slice(0, m.index) + tag + xml.slice(m.index + m[0].length);
  } else {
    const insert = '<calcPr fullCalcOnLoad="1"/>';
    // calcPr 在 definedNames 之后、oleSize/customWorkbookViews/…/extLst 之前。
    const sibling = /<(?:oleSize|customWorkbookViews|pivotCaches|smartTagPr|smartTagTypes|webPublishing|fileRecoveryPr|webPublishObjects|extLst)\b/.exec(xml);
    if (sibling) {
      next = xml.slice(0, sibling.index) + insert + xml.slice(sibling.index);
    } else {
      const close = /<\/workbook>\s*$/.exec(xml);
      if (!close) return;
      next = xml.slice(0, close.index) + insert + xml.slice(close.index);
    }
  }
  out.set(path, Buffer.from(next, 'utf8'));
}

function normalizeSheets(wb, sheets) {
  const map = sheets instanceof Map ? sheets : new Map(Object.entries(sheets || {}));
  const order = Array.isArray(wb && wb.sheets)
    ? wb.sheets
    : [...map.entries()].map(([id, s]) => ({ id, name: s && s.name, index: s && s.index }));

  return order.map((meta, i) => {
    const id = meta.id != null ? meta.id : (map.has('s' + i) ? 's' + i : null);
    let sheet = id != null ? map.get(id) : undefined;
    if (!sheet && map.size === 1) sheet = [...map.values()][0];
    return {
      id,
      name: meta.name != null ? meta.name : (sheet && sheet.name) || null,
      index: meta.index != null ? meta.index : i,
      sheet,
      path: sheet && sheet.path,
    };
  });
}

function resolveSheetMetas(files) {
  const wbXml = textOf(files.get('xl/workbook.xml')) || '';
  const relsXml = textOf(files.get('xl/_rels/workbook.xml.rels')) || '';
  const rels = new Map();
  for (const m of relsXml.matchAll(/<Relationship\b[^>]*>/g)) {
    const id = getAttr(m[0], 'Id');
    const target = getAttr(m[0], 'Target');
    if (id && target) rels.set(id, normalizePart(target));
  }

  const metas = [];
  for (const m of wbXml.matchAll(/<sheet\b[^>]*>/g)) {
    const tag = m[0];
    const name = decodeXml(getAttr(tag, 'name') || '');
    const rid = getAttr(tag, 'r:id') || getAttr(tag, 'id');
    const target = rid ? rels.get(rid) : null;
    metas.push({
      name,
      target: target && /^xl\/worksheets\//.test(target) ? target : null,
    });
  }
  return metas;
}

function normalizePart(target) {
  let t = String(target).replace(/\\/g, '/').replace(/^\.\//, '');
  try { t = decodeURIComponent(t); } catch { /* 保持原样 */ }
  if (t.startsWith('/')) t = t.slice(1);
  if (!t.startsWith('xl/')) t = 'xl/' + t;
  return normPath(t);
}

function normPath(p) {
  const parts = [];
  for (const seg of p.split('/')) {
    if (!seg || seg === '.') continue;
    if (seg === '..') { parts.pop(); continue; }
    parts.push(seg);
  }
  return parts.join('/');
}

// ---------------------------------------------------------------------------
// 原始 sheet -> canonical
// ---------------------------------------------------------------------------

function canonicalOriginalSheet(xml, sst) {
  const merges = [];
  for (const m of xml.matchAll(/<mergeCell\b[^>]*>/g)) {
    const r = parseRange(getAttr(m[0], 'ref'));
    if (r) merges.push(r);
  }
  const covered = coveredCells(merges);
  const cells = {};
  const rows = {};

  // 逐行扫，和 reader 保持一致：<c> 缺 r 时按行内顺序补位；公式保留 <f> 的原始属性。
  let lastRow = -1;
  for (const rm of xml.matchAll(/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)) {
    const rowAttrsRaw = rm[1] || '';
    const rowBody = rm[2] || '';
    const rowAttrs = parseAttrsRaw(rowAttrsRaw);
    let r = Number(rowAttrs.r) - 1;
    if (!Number.isFinite(r) || r < 0) r = lastRow + 1;
    lastRow = r;
    const rawTrimmed = rowAttrsRaw.trim();
    if (rawTrimmed) rows[r] = rawTrimmed;

    let prevC = -1;
    for (const cm of rowBody.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const attrsRaw = cm[1] || '';
      const body = cm[2] || '';
      const ca = parseAttrsRaw(attrsRaw);
      const ref = parseRef(ca.r);
      let rr;
      let cc;
      if (ref) {
        rr = ref.r;
        cc = ref.c;
      } else {
        rr = r;
        cc = prevC + 1;
      }
      prevC = cc;
      const key = rr + ':' + cc;
      if (covered.has(key)) continue;

      const tAttr = ca.t;
      const sAttr = ca.s;
      const s = sAttr != null && Number.isFinite(Number(sAttr)) ? Number(sAttr) : 0;

      let f = null;
      let fAttrs = null;
      const fm = /<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/.exec(body);
      if (fm) {
        const fa = parseAttrsRaw(fm[1] || '');
        if (Object.keys(fa).length) fAttrs = fa;
        const raw = fm[2] != null ? decodeXml(fm[2]).trim() : '';
        if (raw) f = raw.replace(/^=/, '');
      }

      const vm = /<v\b[^>]*>([\s\S]*?)<\/v>/.exec(body);
      const vRaw = vm ? decodeXml(vm[1]) : '';
      let t = 'n';
      let v = null;

      if (tAttr === 's') {
        t = 's';
        const idx = parseInt(vRaw, 10);
        v = Number.isInteger(idx) && idx >= 0 && idx < sst.length ? sst[idx] : null;
      } else if (tAttr === 'inlineStr') {
        t = 's';
        const im = /<is\b[^>]*>([\s\S]*?)<\/is>/.exec(body);
        v = im ? inlineText(im[1]) : null;
      } else if (tAttr === 'str') {
        t = 's';
        v = vRaw;
      } else if (tAttr === 'b') {
        t = 'b';
        v = vRaw.trim() === '1' || /^true$/i.test(vRaw.trim());
      } else if (tAttr === 'e') {
        t = 'e';
        v = vRaw;
      } else if (tAttr === 'd') {
        // 日期按字符串比，和 reader 的 t='d'/canonical t='s' 对齐。
        t = 's';
        v = vRaw.trim();
      } else {
        t = 'n';
        const trimmed = vRaw.trim();
        if (trimmed !== '') {
          const n = Number(trimmed);
          if (Number.isFinite(n)) v = n;
          else { t = 's'; v = trimmed; }
        }
      }

      const item = canonCell({ v, f, fAttrs, s, t });
      if (item) cells[key] = item;
    }
  }

  const colWidths = {};
  const cols = [];
  for (const m of xml.matchAll(/<col\b([^>]*?)\/?>/g)) {
    const ca = parseAttrsRaw(m[1] || '');
    const min = Number(ca.min);
    const max = Number(ca.max);
    const attrs = String(m[1] || '').trim();
    if (Number.isInteger(min) && Number.isInteger(max) && min >= 1 && max >= min) {
      cols.push({ min, max, attrs });
    }
    const w = Number(ca.width);
    if (!Number.isInteger(min) || !Number.isInteger(max) || !Number.isFinite(w)) continue;
    if (min < 1 || max < min) continue;
    const px = Math.round(w * 7 + 5);
    for (let c = min; c <= max; c++) colWidths[c - 1] = px;
  }

  const rowHeights = {};
  for (const m of xml.matchAll(/<row\b[^>]*>/g)) {
    const r = Number(getAttr(m[0], 'r'));
    const ht = getAttr(m[0], 'ht');
    if (!Number.isInteger(r) || r < 1 || ht == null) continue;
    const pt = Number(ht);
    if (!Number.isFinite(pt)) continue;
    rowHeights[r - 1] = Math.round(pt * 96 / 72);
  }

  return canonicalString({ cells, merges, colWidths, rowHeights, cols, rows });
}

// ---------------------------------------------------------------------------
// 模型 Sheet -> canonical
// ---------------------------------------------------------------------------

function canonicalModelSheet(sheet) {
  const merges = (sheet.merges || []).map(normalizeRange).filter(Boolean);
  const covered = coveredCells(merges);
  const cells = {};

  for (const [key, cell] of Object.entries(sheet.cells || {})) {
    const rc = parseKey(key);
    if (!rc || !cell) continue;
    const k = rc.r + ':' + rc.c;
    if (covered.has(k)) continue;
    const item = canonCell(cell);
    if (item) cells[k] = item;
  }

  const colWidths = {};
  for (const [c, px] of Object.entries(sheet.colWidths || {})) {
    const n = Number(px);
    if (Number.isFinite(n)) colWidths[c] = Math.round(n);
  }

  const rowHeights = {};
  for (const [r, px] of Object.entries(sheet.rowHeights || {})) {
    const n = Number(px);
    if (Number.isFinite(n)) rowHeights[r] = Math.round(n);
  }

  const cols = (Array.isArray(sheet.colMeta) ? sheet.colMeta : [])
    .map((c) => ({
      min: Number(c && c.min),
      max: Number(c && c.max),
      attrs: String((c && c.attrs) || '').trim(),
    }))
    .filter((c) => Number.isInteger(c.min) && Number.isInteger(c.max) && c.min >= 1 && c.max >= c.min);

  const rows = {};
  for (const [r, attrs] of Object.entries(sheet.rowMeta || {})) {
    const n = Number(r);
    if (Number.isInteger(n) && n >= 0) rows[n] = String(attrs || '').trim();
  }

  return canonicalString({ cells, merges, colWidths, rowHeights, cols, rows });
}

function canonCell(cell) {
  if (!cell) return null;
  const f = cell.f != null && String(cell.f).trim() !== ''
    ? String(cell.f).trim().replace(/^=/, '')
    : '';

  const hasV = cell.v !== null && cell.v !== undefined;
  // 公式格比较时忽略 t（回写只写 <f>，不写 t，避免反复保存永远判定为“变了”）。
  const t = f ? '' : (!hasV ? 'n' : inferT(cell));

  const s = cell.s != null && Number.isFinite(Number(cell.s)) ? Number(cell.s) : 0;
  const fAttrs = normalizeFormulaAttrs(cell.fAttrs);
  if (!hasV && !f && !fAttrs.length && s === 0) return null;

  let v = '';
  if (f) {
    v = ''; // 公式格只比公式，缓存值不算用户改动
  } else if (hasV) {
    if (t === 'n') {
      const n = typeof cell.v === 'number' ? cell.v : Number(cell.v);
      v = Number.isFinite(n) ? numKey(n) : String(cell.v);
    } else if (t === 'b') {
      v = cell.v === true || cell.v === 1 || cell.v === '1' || /^true$/i.test(String(cell.v)) ? '1' : '0';
    } else {
      v = String(cell.v);
    }
  }

  return { f, fAttrs, s, t, v };
}

// 公式属性（t/ref/si…）按 key 排序成稳定数组，避免属性顺序影响“是否改动”的判断。
function normalizeFormulaAttrs(attrs) {
  if (!attrs || typeof attrs !== 'object') return [];
  return Object.keys(attrs)
    .filter((k) => attrs[k] != null)
    .sort()
    .map((k) => [k, String(attrs[k])]);
}

function inferT(cell) {
  const v = cell.v;
  if (typeof v === 'number') return Number.isFinite(v) ? 'n' : 's';
  if (typeof v === 'boolean') return 'b';
  if (cell.t === 'e') return 'e';
  return 's';
}

function canonicalString(o) {
  const cellKeys = Object.keys(o.cells).sort((a, b) => {
    const A = parseKey(a), B = parseKey(b);
    return A.r - B.r || A.c - B.c;
  });
  return JSON.stringify({
    cells: cellKeys.map((k) => [k, o.cells[k]]),
    merges: o.merges
      .map((r) => [r.r1, r.c1, r.r2, r.c2])
      .sort((a, b) => a[0] - b[0] || a[1] - b[1] || a[2] - b[2] || a[3] - b[3]),
    colWidths: Object.keys(o.colWidths).map(Number).sort((a, b) => a - b)
      .map((c) => [c, o.colWidths[c]]),
    rowHeights: Object.keys(o.rowHeights).map(Number).sort((a, b) => a - b)
      .map((r) => [r, o.rowHeights[r]]),
    cols: (o.cols || [])
      .map((c) => [c.min, c.max, c.attrs])
      .sort((a, b) => a[0] - b[0] || a[1] - b[1] || String(a[2]).localeCompare(String(b[2]))),
    rows: Object.keys(o.rows || {}).map(Number).sort((a, b) => a - b)
      .map((r) => [r, o.rows[r]]),
  });
}

function numKey(n) {
  if (Object.is(n, -0)) return '0';
  return String(n);
}

// ---------------------------------------------------------------------------
// 生成 sheet XML
// ---------------------------------------------------------------------------

function buildSheetXml(originalXml, sheet, styleRemap) {
  const m = /^([\s\S]*?)(<worksheet\b[^>]*>)([\s\S]*)(<\/worksheet>\s*)$/.exec(originalXml);
  let prolog = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  let openTag = '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">';
  let inner = '';
  let closeTag = '</worksheet>';
  if (m) {
    prolog = m[1];
    openTag = m[2];
    inner = m[3];
    closeTag = m[4];
  }

  inner = stripElement(inner, 'dimension');
  inner = stripElement(inner, 'cols');
  inner = stripElement(inner, 'sheetData');
  inner = stripElement(inner, 'mergeCells');

  const merges = (sheet.merges || []).map(normalizeRange).filter(Boolean);
  const covered = coveredCells(merges);
  const { cells, heightRows } = collectCells(sheet, covered);

  const dimension = dimRef(cells, merges);
  const colsXml = buildCols(sheet);
  const dataXml = buildSheetData(sheet, cells, heightRows, styleRemap);
  const mergesXml = buildMerges(merges);

  // dimension 必须紧跟 sheetPr（如果有）
  let pos = 0;
  const sp = /<sheetPr\b[^>]*\/>|<sheetPr\b[^>]*>[\s\S]*?<\/sheetPr>/.exec(inner);
  if (sp) pos = sp.index + sp[0].length;
  inner = inner.slice(0, pos) + `<dimension ref="${dimension}"/>` + inner.slice(pos);

  // cols + sheetData 放在 sheetData 该在的位置（autoFilter 等之前）
  const afterData = [
    'sheetCalcPr', 'sheetProtection', 'protectedRanges', 'scenarios', 'autoFilter',
    'sortState', 'dataConsolidate', 'customSheetViews', 'phoneticPr',
    'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions',
    'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks',
    'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing',
    'legacyDrawing', 'legacyDrawingHF', 'picture', 'oleObjects', 'controls',
    'webPublishItems', 'tableParts', 'extLst',
  ];
  const at = earliestTag(inner, afterData);
  const dataBlock = colsXml + dataXml;
  inner = at < 0 ? inner + dataBlock : inner.slice(0, at) + dataBlock + inner.slice(at);

  // mergeCells 在 autoFilter 之后、conditionalFormatting/pageMargins 之前
  if (mergesXml) {
    const afterMerge = [
      'phoneticPr', 'conditionalFormatting', 'dataValidations', 'hyperlinks',
      'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks',
      'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags',
      'drawing', 'legacyDrawing', 'legacyDrawingHF', 'picture', 'oleObjects',
      'controls', 'webPublishItems', 'tableParts', 'extLst',
    ];
    const mt = earliestTag(inner, afterMerge);
    inner = mt < 0 ? inner + mergesXml : inner.slice(0, mt) + mergesXml + inner.slice(mt);
  }

  return prolog + openTag + inner + closeTag;
}

function collectCells(sheet, covered) {
  const cells = new Map();
  const heightRows = new Set();
  for (const [key, cell] of Object.entries(sheet.cells || {})) {
    const rc = parseKey(key);
    if (!rc || !cell) continue;
    const k = rc.r + ':' + rc.c;
    if (covered.has(k)) continue;
    cells.set(k, { r: rc.r, c: rc.c, cell });
  }
  for (const r of Object.keys(sheet.rowHeights || {})) {
    const n = Number(r);
    if (Number.isInteger(n) && n >= 0) heightRows.add(n);
  }
  // 只有属性（hidden/outlineLevel/…）没有格子也没有行高的行也必须照写。
  for (const r of Object.keys(sheet.rowMeta || {})) {
    const n = Number(r);
    if (Number.isInteger(n) && n >= 0) heightRows.add(n);
  }
  return { cells, heightRows };
}

function buildSheetData(sheet, cells, heightRows, styleRemap) {
  const rows = new Set(heightRows);
  const byRow = new Map();
  for (const item of cells.values()) {
    rows.add(item.r);
    let a = byRow.get(item.r);
    if (!a) { a = []; byRow.set(item.r, a); }
    a.push(item);
  }
  const rowMeta = sheet.rowMeta || {};
  for (const k of Object.keys(rowMeta)) {
    const n = Number(k);
    if (Number.isInteger(n) && n >= 0) rows.add(n);
  }
  const sorted = [...rows].sort((a, b) => a - b);
  if (!sorted.length) return '<sheetData/>';

  let out = '<sheetData>';
  for (const r of sorted) {
    const list = (byRow.get(r) || []).sort((a, b) => a.c - b.c);
    // 克隆原始 <row> 属性，只改 r/ht，hidden/style/outlineLevel/collapsed 全保留。
    let attrs = rowMeta[r] != null ? String(rowMeta[r]).trim() : '';
    attrs = setAttr(attrs, 'r', String(r + 1));
    const h = (sheet.rowHeights || {})[r];
    if (h != null && Number.isFinite(Number(h))) {
      attrs = setAttr(attrs, 'ht', fmtNum(Number(h) * 72 / 96));
      attrs = setAttr(attrs, 'customHeight', '1');
    }
    const attrText = attrs ? ' ' + attrs : '';
    const body = list.map((x) => buildCell(x.r, x.c, x.cell, styleRemap)).filter(Boolean).join('');
    out += body ? `<row${attrText}>${body}</row>` : `<row${attrText}/>`;
  }
  out += '</sheetData>';
  return out;
}

function buildCell(r, c, cell, styleRemap) {
  const ref = colName(c) + (r + 1);
  const attrs = [` r="${ref}"`];
  let styleId = cell.s != null && Number.isFinite(Number(cell.s)) ? Number(cell.s) : null;
  if (styleId != null && Array.isArray(styleRemap) && styleRemap[styleId] != null) {
    styleId = styleRemap[styleId];
  }
  const hasStyle = styleId != null;
  if (hasStyle) attrs.push(` s="${styleId}"`);

  const fText = cell.f != null && String(cell.f).trim() !== ''
    ? String(cell.f).replace(/^=/, '')
    : '';
  const fAttrs = cell.fAttrs && typeof cell.fAttrs === 'object' ? cell.fAttrs : null;
  const hasFormula = fText !== ''
    || (fAttrs != null && Object.keys(fAttrs).length > 0);

  const v = cell.v;
  const hasV = v !== null && v !== undefined;
  let body = '';

  if (hasFormula) {
    // 共享/数组公式：<f> 的属性原样写回，从属格保持空 <f/>，绝不坍缩成静态值。
    let fa = '';
    if (fAttrs) {
      for (const [k, val] of Object.entries(fAttrs)) {
        if (val == null) continue;
        fa += ` ${k}="${escapeXml(String(val))}"`;
      }
    }
    body = fText
      ? `<f${fa}>${escapeXml(fText)}</f>`
      : `<f${fa}/>`;
    // 缓存值继续写成 <v>，并交给 workbook 的 fullCalcOnLoad 让 Excel 重算。
    if (hasV) {
      const kind = (cell.t === 'e' && typeof v === 'string') ? 'e'
        : (cell.t === 'd' && typeof v === 'string') ? 'd'
          : typeof v === 'boolean' ? 'b'
            : (typeof v === 'number' && Number.isFinite(v)) ? 'n'
              : 's';
      if (kind === 'n') {
        body += `<v>${fmtNumber(Number(v))}</v>`;
      } else if (kind === 'b') {
        attrs.push(' t="b"');
        body += `<v>${v === true || v === 1 || v === '1' ? '1' : '0'}</v>`;
      } else if (kind === 'e') {
        attrs.push(' t="e"');
        body += `<v>${escapeXml(String(v))}</v>`;
      } else if (kind === 'd') {
        attrs.push(' t="d"');
        body += `<v>${escapeXml(String(v))}</v>`;
      } else {
        attrs.push(' t="str"');
        body += `<v>${escapeXml(String(v))}</v>`;
      }
    }
  } else if (!hasV) {
    if (!hasStyle) return '';
  } else if (cell.t === 'd' && typeof v === 'string') {
    // t="d" 日期：<v> 里放 ISO 字符串，不当数字。
    attrs.push(' t="d"');
    body = `<v>${escapeXml(String(v))}</v>`;
  } else {
    // 类型以 v 的实际值为准，残留的 t 不背锅。
    const kind = (cell.t === 'e' && typeof v === 'string') ? 'e'
      : typeof v === 'boolean' ? 'b'
        : (typeof v === 'number' && Number.isFinite(v)) ? 'n'
          : 's';

    if (kind === 'b') {
      attrs.push(' t="b"');
      body = `<v>${v === true || v === 1 || v === '1' ? '1' : '0'}</v>`;
    } else if (kind === 'e') {
      attrs.push(' t="e"');
      body = `<v>${escapeXml(String(v))}</v>`;
    } else if (kind === 'n') {
      body = `<v>${fmtNumber(Number(v))}</v>`;
    } else {
      const s = String(v);
      attrs.push(' t="inlineStr"');
      const keep = /^[\s]|[\s]$/.test(s) || /[\n\r\t]/.test(s) ? ' xml:space="preserve"' : '';
      body = `<is><t${keep}>${escapeXml(s)}</t></is>`;
    }
  }

  if (!body && !hasStyle) return '';
  return `<c${attrs.join('')}>${body}</c>`;
}

function buildCols(sheet) {
  const metas = Array.isArray(sheet.colMeta) ? sheet.colMeta : [];
  const widths = sheet.colWidths || {};
  const covered = new Set();
  let out = '';

  for (const meta of metas) {
    const min = Math.max(1, Number(meta && meta.min) || 1);
    const max = Math.max(min, Number(meta && meta.max) || min);
    const base = String((meta && meta.attrs) || '').trim();

    const vals = [];
    let any = false;
    let uniform = true;
    let first = null;
    for (let i = min; i <= max; i++) {
      covered.add(i - 1);
      const raw = widths[i - 1];
      const px = raw == null || raw === '' ? null : Number(raw);
      const ok = Number.isFinite(px) && px >= 0;
      if (ok) {
        any = true;
        if (first == null) first = px;
        else if (Math.round(px) !== Math.round(first)) uniform = false;
      }
      vals.push(ok ? px : null);
    }

    if (!any) {
      // 没有模型宽度：原样克隆（hidden/style/outlineLevel/collapsed/min/max 都不动）。
      out += `<col${attrJoin(base)}/>`;
      continue;
    }

    if (max === min || uniform) {
      let a = setAttr(base, 'min', String(min));
      a = setAttr(a, 'max', String(max));
      a = setAttr(a, 'width', fmtNum(pxToChars(first)));
      a = setAttr(a, 'customWidth', '1');
      out += `<col${attrJoin(a)}/>`;
      continue;
    }

    // 同一原始 <col> 覆盖多列且模型宽度不一致：拆成单列，其余属性全部继承。
    for (let i = min; i <= max; i++) {
      let a = setAttr(base, 'min', String(i));
      a = setAttr(a, 'max', String(i));
      if (vals[i - min] != null) {
        a = setAttr(a, 'width', fmtNum(pxToChars(vals[i - min])));
        a = setAttr(a, 'customWidth', '1');
      }
      out += `<col${attrJoin(a)}/>`;
    }
  }

  // 原文件没有 <col> 记录、但模型里新增的列宽。
  const keys = Object.keys(widths).map(Number)
    .filter((c) => Number.isInteger(c) && c >= 0 && !covered.has(c))
    .sort((a, b) => a - b);
  for (const c of keys) {
    const px = Number(widths[c]);
    if (!Number.isFinite(px) || px < 0) continue;
    out += `<col min="${c + 1}" max="${c + 1}" width="${fmtNum(pxToChars(px))}" customWidth="1"/>`;
  }

  return out ? '<cols>' + out + '</cols>' : '';
}

function pxToChars(px) {
  const w = (Number(px) - 5) / 7;
  return w < 0 ? 0 : w;
}

function attrJoin(raw) {
  const s = String(raw || '').trim();
  return s ? ' ' + s : '';
}

// 在原始属性串里替换/追加一个属性，其余属性（hidden/style/outlineLevel…）原样保留。
function setAttr(raw, name, value) {
  const s = String(raw || '').trim();
  const re = new RegExp(`(^|\\s)${name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\s*=\\s*(?:"[^"]*"|'[^']*')`);
  const token = `${name}="${escapeXml(String(value))}"`;
  if (re.test(s)) return s.replace(re, `$1${token}`);
  return (s ? s + ' ' : '') + token;
}

function buildMerges(merges) {
  if (!merges.length) return '';
  let out = `<mergeCells count="${merges.length}">`;
  for (const r of merges) out += `<mergeCell ref="${rangeRef(r)}"/>`;
  return out + '</mergeCells>';
}

function dimRef(cells, merges) {
  let minR = Infinity, minC = Infinity, maxR = -1, maxC = -1;
  for (const { r, c } of cells.values()) {
    if (r < minR) minR = r;
    if (c < minC) minC = c;
    if (r > maxR) maxR = r;
    if (c > maxC) maxC = c;
  }
  for (const m of merges) {
    if (m.r1 < minR) minR = m.r1;
    if (m.c1 < minC) minC = m.c1;
    if (m.r2 > maxR) maxR = m.r2;
    if (m.c2 > maxC) maxC = m.c2;
  }
  if (maxR < 0) return 'A1';
  const a = colName(minC) + (minR + 1);
  const b = colName(maxC) + (maxR + 1);
  return a === b ? a : a + ':' + b;
}

function stripElement(s, tag) {
  const re = new RegExp(`<${tag}\\b[^>]*\\/>|<${tag}\\b[^>]*>[\\s\\S]*?<\\/${tag}>`, 'g');
  return s.replace(re, '');
}

function earliestTag(s, tags) {
  const m = new RegExp(`<(${tags.join('|')})\\b`).exec(s);
  return m ? m.index : -1;
}

// ---------------------------------------------------------------------------
// styles.xml：把客户端新增的 Style 追加进去
// ---------------------------------------------------------------------------
// 规则：font/fill/border/numFmt/align 各自去重；cellXfs 只 append 不重排。
// 新 style 如果和已有 xf 完全等价，就直接 remap 回已有索引，连 append 都省。
// 返回 { remap, changed }：remap[模型 styleId] = 写回后实际使用的 styleId。

const WRITE_BUILTIN_NUMFMT = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  37: '#,##0 ;(#,##0)',
  38: '#,##0 ;[Red](#,##0)',
  39: '#,##0.00;(#,##0.00)',
  40: '#,##0.00;[Red](#,##0.00)',
  48: '##0.0E+0',
  49: '@',
};

function ensureStylesXml(files, out, wb) {
  const path = 'xl/styles.xml';
  const buf = files.get(path);
  if (!buf) return null;
  const xml = textOf(buf);
  if (xml == null) return null;
  const styles = Array.isArray(wb && wb.styles) ? wb.styles : [];
  const parsed = parseStyleSheet(xml);
  const baseCount = parsed.xfs.length;
  if (styles.length <= baseCount) return null;

  const remap = new Array(styles.length).fill(null);
  for (let i = 0; i < baseCount; i++) remap[i] = i;

  const fonts = parsed.fonts.slice();
  const fills = parsed.fills.slice();
  const borders = parsed.borders.slice();
  const byKey = new Map();
  for (let i = 0; i < parsed.xfs.length; i++) {
    if (!byKey.has(parsed.xfs[i].key)) byKey.set(parsed.xfs[i].key, i);
  }

  const fmtCodeToId = new Map();
  for (const [id, code] of Object.entries(WRITE_BUILTIN_NUMFMT)) {
    if (!fmtCodeToId.has(code)) fmtCodeToId.set(code, Number(id));
  }
  let maxCustomId = 163;
  for (const [id, code] of Object.entries(parsed.numFmts)) {
    if (!fmtCodeToId.has(code)) fmtCodeToId.set(code, Number(id));
    const n = Number(id);
    if (Number.isFinite(n) && n > maxCustomId) maxCustomId = n;
  }
  let nextFmtId = Math.max(164, maxCustomId + 1);

  const fontPieces = [];
  const fillPieces = [];
  const borderPieces = [];
  const fmtPieces = [];
  const xfPieces = [];

  for (let i = baseCount; i < styles.length; i++) {
    const target = styleShape(styles[i]);
    const key = styleKeyFromShape(target);
    if (byKey.has(key)) { remap[i] = byKey.get(key); continue; }

    let fontId = fonts.findIndex((f) => fontKey(f) === fontKey(target.font));
    if (fontId < 0) {
      fontId = fonts.length;
      fonts.push(target.font);
      fontPieces.push(fontXml(target.font));
    }

    let fillId;
    if (target.fill == null) {
      fillId = fills.findIndex((f) => f == null);
    } else {
      fillId = fills.findIndex((f) => f === target.fill);
    }
    if (fillId < 0) {
      if (target.fill == null) {
        fillId = 0;
      } else {
        fillId = fills.length;
        fills.push(target.fill);
        fillPieces.push(fillXml(target.fill));
      }
    }

    let borderId;
    if (!target.border) {
      borderId = borders.findIndex((b) => b == null);
    } else {
      borderId = borders.findIndex((b) => b && borderKey(b) === borderKey(target.border));
    }
    if (borderId < 0) {
      if (!target.border) {
        borderId = 0;
      } else {
        borderId = borders.length;
        borders.push(target.border);
        borderPieces.push(borderXml(target.border));
      }
    }

    let numFmtId = 0;
    if (target.numFmt) {
      const found = fmtCodeToId.get(target.numFmt);
      if (found != null) {
        numFmtId = found;
      } else {
        numFmtId = nextFmtId++;
        fmtCodeToId.set(target.numFmt, numFmtId);
        fmtPieces.push(`<numFmt numFmtId="${numFmtId}" formatCode="${escapeXml(target.numFmt)}"/>`);
      }
    }

    const newId = baseCount + xfPieces.length;
    xfPieces.push(xfXml({ numFmtId, fontId, fillId, borderId }, target.align));
    byKey.set(key, newId);
    remap[i] = newId;
  }

  if (!xfPieces.length) return { remap, changed: false };

  let next = xml;
  if (fmtPieces.length) next = appendContainer(next, 'numFmts', 'numFmt', fmtPieces);
  if (fontPieces.length) next = appendContainer(next, 'fonts', 'font', fontPieces);
  if (fillPieces.length) next = appendContainer(next, 'fills', 'fill', fillPieces);
  if (borderPieces.length) next = appendContainer(next, 'borders', 'border', borderPieces);
  next = appendContainer(next, 'cellXfs', 'xf', xfPieces);

  out.set(path, Buffer.from(next, 'utf8'));
  return { remap, changed: true };
}

function styleShape(style) {
  const src = style && typeof style === 'object' ? style : {};
  const f = src.font && typeof src.font === 'object' ? src.font : {};
  const a = src.align && typeof src.align === 'object' ? src.align : {};
  const size = Number(f.size);
  const numFmt = src.numFmt == null || src.numFmt === '' || src.numFmt === 'General'
    ? null
    : String(src.numFmt);
  return {
    font: {
      family: f.family != null && f.family !== '' ? String(f.family) : null,
      size: Number.isFinite(size) && size > 0 ? size : 11,
      bold: !!f.bold,
      italic: !!f.italic,
      underline: !!f.underline,
      color: normColor6(f.color),
    },
    fill: normColor6(src.fill),
    align: {
      h: normH(a.h),
      v: normV(a.v),
      wrap: !!a.wrap,
    },
    numFmt,
    border: normBorderShape(src.border),
  };
}

function styleKeyFromShape(s) {
  return JSON.stringify([
    fontKey(s.font), s.fill, s.align.h, s.align.v, s.align.wrap, s.numFmt,
    borderKey(s.border),
  ]);
}

function fontKey(f) {
  const x = f || {};
  return JSON.stringify([
    x.family != null ? x.family : null,
    Number.isFinite(Number(x.size)) && Number(x.size) > 0 ? Number(x.size) : 11,
    !!x.bold, !!x.italic, !!x.underline, normColor6(x.color),
  ]);
}

function borderKey(b) {
  if (!b) return null;
  const side = (s) => (s ? `${String(s.style || 'thin').toLowerCase()}|${normColor6(s.color) || '000000'}` : null);
  return JSON.stringify([side(b.top), side(b.right), side(b.bottom), side(b.left)]);
}

function normH(v) {
  switch (String(v || '').toLowerCase()) {
    case 'center': case 'centercontinuous': case 'distributed': return 'center';
    case 'right': return 'right';
    default: return 'left';
  }
}

function normV(v) {
  switch (String(v || '').toLowerCase()) {
    case 'center': case 'middle': return 'middle';
    case 'top': return 'top';
    default: return 'bottom';
  }
}

function normColor6(v) {
  if (v == null || v === '') return null;
  let s = String(v).trim().replace(/^#/, '');
  if (s.length === 8) s = s.slice(2);
  return /^[0-9a-fA-F]{6}$/.test(s) ? s.toUpperCase() : null;
}

function normBorderShape(border) {
  if (!border || typeof border !== 'object') return null;
  const all = border.all;
  const one = (s) => {
    if (s == null || s === false) return null;
    if (s === true) return { style: 'thin', color: '000000' };
    if (typeof s === 'string') return { style: 'thin', color: normColor6(s) || '000000' };
    if (typeof s !== 'object') return null;
    return {
      style: s.style ? String(s.style).toLowerCase() : 'thin',
      color: normColor6(s.color) || '000000',
    };
  };
  const out = {
    top: one(border.top != null ? border.top : all),
    right: one(border.right != null ? border.right : all),
    bottom: one(border.bottom != null ? border.bottom : all),
    left: one(border.left != null ? border.left : all),
  };
  if (!out.top && !out.right && !out.bottom && !out.left) return null;
  return out;
}

function fontXml(f) {
  let out = '<font>';
  if (f.family) out += `<name val="${escapeXml(f.family)}"/>`;
  if (f.bold) out += '<b/>';
  if (f.italic) out += '<i/>';
  if (f.underline) out += '<u/>';
  out += `<sz val="${fmtNum(f.size)}"/>`;
  if (f.color) out += `<color rgb="FF${f.color}"/>`;
  out += '</font>';
  return out;
}

function fillXml(color) {
  return '<fill><patternFill patternType="solid"><fgColor rgb="FF' + color
    + '"/><bgColor indexed="64"/></patternFill></fill>';
}

function borderXml(b) {
  const side = (tag, s) => {
    if (!s) return `<${tag}/>`;
    return `<${tag} style="${escapeXml(s.style || 'thin')}"><color rgb="FF${s.color || '000000'}"/></${tag}>`;
  };
  return '<border>' + side('left', b.left) + side('right', b.right)
    + side('top', b.top) + side('bottom', b.bottom) + '<diagonal/></border>';
}

function xfXml(ids, align) {
  let alignXml = '';
  if (align) {
    const attrs = [
      `horizontal="${align.h}"`,
      `vertical="${align.v === 'middle' ? 'center' : align.v}"`,
    ];
    if (align.wrap) attrs.push('wrapText="1"');
    alignXml = `<alignment ${attrs.join(' ')}/>`;
  }
  return `<xf numFmtId="${ids.numFmtId}" fontId="${ids.fontId}" fillId="${ids.fillId}"`
    + ` borderId="${ids.borderId}" xfId="0" applyNumberFormat="1" applyFont="1"`
    + ` applyFill="1" applyBorder="1"${alignXml ? ' applyAlignment="1"' : ''}>`
    + alignXml + '</xf>';
}

function findContainer(xml, tag) {
  const open = new RegExp(`<${tag}\\b[^>]*>`).exec(xml);
  if (!open) return null;
  const close = `</${tag}>`;
  const closeAt = xml.indexOf(close, open.index + open[0].length);
  if (closeAt < 0) return null;
  return {
    openStart: open.index,
    openTag: open[0],
    inner: xml.slice(open.index + open[0].length, closeAt),
    innerEnd: closeAt,
  };
}

function childElements(inner, tag) {
  const re = new RegExp(`<${tag}\\b[^>]*\\/>|<${tag}\\b[^>]*>[\\s\\S]*?<\\/${tag}>`, 'g');
  return [...String(inner || '').matchAll(re)].map((m) => m[0]);
}

function appendContainer(xml, tag, child, pieces) {
  if (!pieces.length) return xml;
  const box = findContainer(xml, tag);
  if (!box) {
    const block = `<${tag} count="${pieces.length}">${pieces.join('')}</${tag}>`;
    const order = ['numFmts', 'fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs',
      'cellStyles', 'dxfs', 'tableStyles', 'colors', 'extLst'];
    let at = xml.lastIndexOf('</styleSheet>');
    const idx = order.indexOf(tag);
    for (let j = idx + 1; j < order.length; j++) {
      const m = new RegExp(`<${order[j]}\\b`).exec(xml);
      if (m && (at < 0 || m.index < at)) at = m.index;
    }
    if (at < 0) return xml;
    return xml.slice(0, at) + block + xml.slice(at);
  }
  const count = childElements(box.inner, child).length + pieces.length;
  const openTag = setAttr(box.openTag, 'count', String(count));
  return xml.slice(0, box.openStart) + openTag + box.inner + pieces.join('')
    + `</${tag}>` + xml.slice(box.innerEnd + `</${tag}>`.length);
}

function parseStyleSheet(xml) {
  const numFmts = {};
  const nfBox = findContainer(xml, 'numFmts');
  if (nfBox) {
    for (const el of childElements(nfBox.inner, 'numFmt')) {
      const a = tagAttrs(el);
      const id = Number(a.numFmtId);
      if (Number.isFinite(id) && a.formatCode != null) numFmts[id] = decodeXml(a.formatCode);
    }
  }

  const fonts = [];
  const fBox = findContainer(xml, 'fonts');
  if (fBox) for (const el of childElements(fBox.inner, 'font')) fonts.push(parseFontEl(el));

  const fills = [];
  const flBox = findContainer(xml, 'fills');
  if (flBox) for (const el of childElements(flBox.inner, 'fill')) fills.push(parseFillEl(el));

  const borders = [];
  const bBox = findContainer(xml, 'borders');
  if (bBox) for (const el of childElements(bBox.inner, 'border')) borders.push(parseBorderEl(el));

  const xfs = [];
  const xBox = findContainer(xml, 'cellXfs');
  if (xBox) {
    for (const el of childElements(xBox.inner, 'xf')) {
      const a = tagAttrs(el);
      const alEl = firstTagIn(el, 'alignment');
      const al = alEl ? tagAttrs(alEl) : {};
      const fontId = Number(a.fontId) || 0;
      const fillId = Number(a.fillId) || 0;
      const borderId = Number(a.borderId) || 0;
      const numFmtId = Number(a.numFmtId) || 0;
      const shape = {
        font: fonts[fontId] || { family: null, size: 11, bold: false, italic: false, underline: false, color: null },
        fill: Object.prototype.hasOwnProperty.call(fills, fillId) ? fills[fillId] : null,
        align: {
          h: normH(al.horizontal),
          v: normV(al.vertical),
          wrap: String(al.wrapText || '').toLowerCase() === '1'
            || String(al.wrapText || '').toLowerCase() === 'true',
        },
        numFmt: numFmtId === 0 ? null
          : (numFmts[numFmtId] != null ? numFmts[numFmtId]
            : (WRITE_BUILTIN_NUMFMT[numFmtId] != null ? WRITE_BUILTIN_NUMFMT[numFmtId] : null)),
        border: borders[borderId] || null,
      };
      if (shape.numFmt === 'General') shape.numFmt = null;
      xfs.push({ key: styleKeyFromShape(shape), shape });
    }
  }
  return { numFmts, fonts, fills, borders, xfs };
}

function tagAttrs(tag) {
  const m = /^<[^\s/>]+([^>]*)>/.exec(String(tag || '').trim());
  return parseAttrsRaw(m ? m[1] : '');
}

function elementInner(el) {
  const s = String(el || '');
  const open = s.indexOf('>');
  const close = s.lastIndexOf('</');
  if (open < 0) return '';
  if (close <= open) return '';
  return s.slice(open + 1, close);
}

function firstTagIn(html, tag) {
  const re = new RegExp(`<${tag}\\b[^>]*\\/?>`);
  const m = re.exec(String(html || ''));
  return m ? m[0] : null;
}

function parseFontEl(el) {
  const inner = elementInner(el);
  const name = tagAttrs(firstTagIn(inner, 'name') || '');
  const sz = tagAttrs(firstTagIn(inner, 'sz') || '');
  const color = tagAttrs(firstTagIn(inner, 'color') || '');
  const size = Number(sz.val);
  const flag = (tag) => {
    const raw = firstTagIn(inner, tag);
    if (!raw) return false;
    const a = tagAttrs(raw);
    if (Object.prototype.hasOwnProperty.call(a, 'val')) {
      const v = String(a.val).toLowerCase();
      return v !== '0' && v !== 'false' && v !== 'none';
    }
    return true;
  };
  return {
    family: name.val != null ? decodeXml(name.val) : null,
    size: Number.isFinite(size) && size > 0 ? size : 11,
    bold: flag('b'),
    italic: flag('i'),
    underline: flag('u'),
    color: normColor6(color.rgb),
  };
}

function parseFillEl(el) {
  const inner = elementInner(el);
  const pf = firstTagIn(inner, 'patternFill');
  if (!pf) return null;
  const pa = tagAttrs(pf);
  if (String(pa.patternType || '').toLowerCase() !== 'solid') return null;
  const fg = tagAttrs(firstTagIn(inner, 'fgColor') || '');
  return normColor6(fg.rgb);
}

function parseBorderEl(el) {
  const inner = elementInner(el);
  const side = (tag) => {
    const raw = firstTagIn(inner, tag);
    if (!raw) return null;
    const a = tagAttrs(raw);
    if (!a.style) return null;
    const color = tagAttrs(firstTagIn(raw, 'color') || '');
    return { style: String(a.style).toLowerCase(), color: normColor6(color.rgb) || '000000' };
  };
  const out = {
    top: side('top'),
    right: side('right'),
    bottom: side('bottom'),
    left: side('left'),
  };
  if (!out.top && !out.right && !out.bottom && !out.left) return null;
  return out;
}

// ---------------------------------------------------------------------------
// 小工具
// ---------------------------------------------------------------------------

function parseSharedStrings(xml) {
  if (!xml) return [];
  const out = [];
  const siRe = /<si\b[^>]*>([\s\S]*?)<\/si>|<si\b[^>]*\/>/g;
  let m;
  while ((m = siRe.exec(xml))) out.push(inlineText(m[1] || ''));
  return out;
}

function inlineText(body) {
  const clean = body.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '');
  let text = '';
  const re = /<t\b[^>]*>([\s\S]*?)<\/t>|<t\b[^>]*\/>/g;
  let m;
  while ((m = re.exec(clean))) text += m[1] ? decodeXml(m[1]) : '';
  return text;
}

function parseRef(ref) {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(String(ref || '').trim());
  if (!m) return null;
  return { r: parseInt(m[2], 10) - 1, c: lettersToCol(m[1]) };
}

function parseRange(ref) {
  const parts = String(ref || '').trim().split(':');
  const a = parseRef(parts[0]);
  const b = parts.length > 1 ? parseRef(parts[1]) : a;
  if (!a || !b) return null;
  return assertMergeRange({
    r1: Math.min(a.r, b.r), c1: Math.min(a.c, b.c),
    r2: Math.max(a.r, b.r), c2: Math.max(a.c, b.c),
  });
}

function normalizeRange(r) {
  if (!r) return null;
  const n = (x) => (Number.isInteger(Number(x)) ? Number(x) : NaN);
  const r1 = n(r.r1), c1 = n(r.c1), r2 = n(r.r2), c2 = n(r.c2);
  if (![r1, c1, r2, c2].every(Number.isFinite)) return null;
  if (r1 < 0 || c1 < 0) return null;
  return assertMergeRange({
    r1: Math.min(r1, r2), c1: Math.min(c1, c2),
    r2: Math.max(r1, r2), c2: Math.max(c1, c2),
  });
}

function parseKey(key) {
  const m = /^(\d+):(\d+)$/.exec(String(key));
  if (m) return { r: Number(m[1]), c: Number(m[2]) };
  return parseRef(key);
}

function coveredCells(merges) {
  const set = new Set();
  let total = 0;
  for (const m of merges) {
    for (let r = m.r1; r <= m.r2; r++) {
      for (let c = m.c1; c <= m.c2; c++) {
        if (r === m.r1 && c === m.c1) continue;
        set.add(r + ':' + c);
        total += 1;
        if (total > MAX_COVERED_CELLS) {
          throw mergeRangeError('merged cells too many: over ' + MAX_COVERED_CELLS
            + ' covered cells');
        }
      }
    }
  }
  return set;
}

function lettersToCol(letters) {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

function colName(c) {
  let n = Number(c) + 1;
  let s = '';
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function rangeRef(r) {
  const a = colName(r.c1) + (r.r1 + 1);
  const b = colName(r.c2) + (r.r2 + 1);
  return a === b ? a : a + ':' + b;
}

function getAttr(tag, name) {
  const re = new RegExp(`(?:^|\\s)${name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`);
  const m = re.exec(tag);
  return m ? (m[1] !== undefined ? m[1] : m[2]) : null;
}

// 双/单引号都支持，和 reader 的 parseAttrs 对齐。
function parseAttrsRaw(raw) {
  const out = {};
  const re = /([A-Za-z_][\w:.\-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  let m;
  while ((m = re.exec(String(raw || '')))) {
    out[m[1]] = decodeXml(m[2] !== undefined ? m[2] : m[3]);
  }
  return out;
}

function decodeXml(s) {
  return String(s).replace(/&(#x?[0-9a-fA-F]+|amp|lt|gt|quot|apos);/g, (all, body) => {
    if (body === 'amp') return '&';
    if (body === 'lt') return '<';
    if (body === 'gt') return '>';
    if (body === 'quot') return '"';
    if (body === 'apos') return "'";
    if (body[0] === '#') {
      const cp = body[1] === 'x' || body[1] === 'X'
        ? parseInt(body.slice(2), 16)
        : parseInt(body.slice(1), 10);
      if (Number.isFinite(cp) && cp >= 0 && cp <= 0x10ffff) {
        try { return String.fromCodePoint(cp); } catch { return all; }
      }
    }
    return all;
  });
}

function escapeXml(s) {
  return String(s)
    // XML 1.0 非法控制字符；\t \n \r 合法必须保留。文本节点与属性值共用这里。
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function textOf(buf) {
  if (buf == null) return null;
  return Buffer.from(buf).toString('utf8');
}

function fmtNumber(n) {
  if (!Number.isFinite(n)) return '0';
  if (Object.is(n, -0)) return '0';
  return String(n);
}

function fmtNum(n) {
  if (!Number.isFinite(n)) return '0';
  return String(Math.round(n * 10000) / 10000);
}
