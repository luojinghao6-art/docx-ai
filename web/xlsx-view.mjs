// web/xlsx-view.mjs — XLSX 表格 Canvas 视图
//
// 只负责：几何换算、绘制、选择/滚动/编辑交互。
// 数据模型完全按 CONTRACT-XLSX.md：Sheet.cells 是 "r:c" 稀疏表，下标 0 基。
// 本文件顶层不碰 document/window，node --check 和 node 里 import 都不会执行 DOM 逻辑。

import { fontSpecToCss } from '../core/font.mjs';

export const DEFAULT_COL_W = 64;   // CSS px @96dpi
export const DEFAULT_ROW_H = 20;
export const HEADER_W = 56;        // 行头宽（基准 px）
export const HEADER_H = 28;        // 列头高（基准 px）
export const SCROLLBAR = 10;

// =========================================================================
// 基础工具
// =========================================================================

export function colName(c) {
  let n = Math.max(0, Math.floor(Number(c) || 0)) + 1;
  let s = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function colIndex(letters) {
  let n = 0;
  const s = String(letters || '').toUpperCase();
  for (let i = 0; i < s.length; i += 1) {
    const code = s.charCodeAt(i);
    if (code < 65 || code > 90) return -1;
    n = n * 26 + (code - 64);
  }
  return n - 1;
}

// "A1" / "$B$3" -> { r:0, c:0 }（0 基）
export function parseRef(ref) {
  const s = String(ref == null ? '' : ref).replace(/\$/g, '').trim();
  const m = /^([A-Za-z]+)(\d+)$/.exec(s);
  if (!m) return null;
  const c = colIndex(m[1]);
  const r = Number(m[2]) - 1;
  if (c < 0 || !Number.isFinite(r) || r < 0) return null;
  return { r, c };
}

export function formatRef(r, c) {
  return colName(c) + (Math.max(0, Math.floor(r)) + 1);
}

export function cellKey(r, c) {
  return `${Math.floor(r)}:${Math.floor(c)}`;
}

function splitKey(key) {
  const i = String(key).indexOf(':');
  if (i < 0) return null;
  const r = Number(key.slice(0, i));
  const c = Number(key.slice(i + 1));
  if (!Number.isFinite(r) || !Number.isFinite(c) || r < 0 || c < 0) return null;
  return { r: Math.floor(r), c: Math.floor(c) };
}

function clamp(v, lo, hi) {
  return v < lo ? lo : v > hi ? hi : v;
}

// 颜色统一成 canvas 能吃的 CSS 颜色。8 位 ARGB（styles.xml 常见）取后 6 位。
function cssColor(c, fallback) {
  if (c == null || c === '') return fallback == null ? null : fallback;
  let s = String(c).trim();
  if (!s) return fallback == null ? null : fallback;
  if (s[0] === '#') s = s.slice(1);
  if (/^[0-9a-fA-F]{8}$/.test(s)) s = s.slice(2);
  if (/^[0-9a-fA-F]{3,6}$/.test(s)) return '#' + s;
  return s; // 'red'、'rgb(...)' 等原样交给 canvas
}

// =========================================================================
// 数字格式化（numFmt 简化：千分位 / 百分比一位小数 / 小数位）
// =========================================================================

export function formatNumber(v, fmt) {
  if (typeof v !== 'number' || !Number.isFinite(v)) return v == null ? '' : String(v);
  if (!fmt) return String(v);
  const f = String(fmt);

  // 百分比：任务要求一位小数
  if (f.indexOf('%') >= 0) {
    return (v * 100).toFixed(1) + '%';
  }

  // 没有 0/# 占位符的格式（General、@、日期等）原样显示，别四舍五入
  if (!/[0#]/.test(f)) return String(v);

  // 小数位：取格式里 '.' 后面的 0/# 个数，最多 6 位
  let dec = 0;
  const dm = /\.([0#]+)/.exec(f);
  if (dm) dec = Math.min(6, dm[1].length);

  const neg = v < 0;
  let body = Math.abs(v).toFixed(dec);
  if (f.indexOf(',') >= 0) {
    const parts = body.split('.');
    parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',');
    body = parts.join('.');
  }

  let prefix = '';
  if (f.indexOf('¥') >= 0 || f.indexOf('￥') >= 0) prefix = '¥';
  else if (f.indexOf('$') >= 0) prefix = '$';

  return prefix + (neg ? '-' : '') + body;
}

// 单元格显示文本。公式未求值（v=null）就显示空，不要把 f 画出来。
export function formatCellText(cell, style) {
  if (!cell) return '';
  if (cell.f != null && (cell.v == null || cell.v === '')) return '';
  const v = cell.v;
  if (v == null || v === '') return '';
  if (cell.t === 'b') return v ? 'TRUE' : 'FALSE';
  if (cell.t === 'e') return String(v);
  if (typeof v === 'number') {
    return formatNumber(v, style && style.numFmt ? style.numFmt : null);
  }
  return String(v);
}

// =========================================================================
// 剪贴板：TSV/CSV 解析、TSV/HTML 生成
// =========================================================================

// 把一段文本按分隔符切成二维表。引号里的分隔符和换行不拆，"" 表示一个 "。
function parseDelimited(src, delim) {
  const s = String(src == null ? '' : src);
  const rows = [];
  let row = [];
  let field = '';
  let inQuotes = false;
  for (let i = 0; i < s.length; i += 1) {
    const ch = s[i];
    if (inQuotes) {
      if (ch === '"') {
        if (s[i + 1] === '"') { field += '"'; i += 1; }
        else inQuotes = false;
      } else {
        field += ch;
      }
      continue;
    }
    if (ch === '"') {
      inQuotes = true;
    } else if (ch === delim) {
      row.push(field);
      field = '';
    } else if (ch === '\n') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else {
      field += ch;
    }
  }
  row.push(field);
  rows.push(row);
  return rows;
}

// 剪贴板文本 -> 二维字符串数组。
// 有 \t 就一定走 TSV；没有 \t 但有多行就走 CSV；单行单值原样当一个格。
// 单格内容里带 \t/\n 也会被拆开，不会整块塞进一格。
export function parseClipboardTable(text) {
  const raw = String(text == null ? '' : text);
  if (!raw) return [];
  const src = raw.replace(/\r\n?/g, '\n');
  let delim = null;
  if (src.indexOf('\t') >= 0) delim = '\t';
  else if (src.indexOf('\n') >= 0) delim = ',';
  if (delim == null) return [[src]];

  const grid = parseDelimited(src, delim);
  // 复制出来常带一个结尾换行，别把它当成额外的一行空格。
  while (grid.length > 1) {
    const last = grid[grid.length - 1];
    if (last.length === 1 && last[0] === '') grid.pop();
    else break;
  }
  return grid.length ? grid : [['']];
}

function escapeHtmlText(value) {
  return String(value == null ? '' : value).replace(/[&<>"']/g, (m) => (
    m === '&' ? '&amp;'
      : m === '<' ? '&lt;'
        : m === '>' ? '&gt;'
          : m === '"' ? '&quot;'
            : '&#39;'
  ));
}

// 给 Excel / WPS 识别的 <table> 版本。
export function gridToHtmlTable(grid) {
  const rows = Array.isArray(grid) ? grid : [];
  const body = rows.map((row) => {
    const tds = (row || []).map((v) => `<td>${escapeHtmlText(v)}</td>`).join('');
    return `<tr>${tds}</tr>`;
  }).join('');
  return `<table><tbody>${body}</tbody></table>`;
}

export function gridToTsv(grid) {
  const rows = Array.isArray(grid) ? grid : [];
  return rows.map((row) => (row || []).join('\t')).join('\n');
}

// =========================================================================
// 公式求值：SUM/AVERAGE/MIN/MAX/COUNT + 四则运算 + 单元格/区域引用
// =========================================================================

function tokenizeFormula(src) {
  const s = String(src == null ? '' : src);
  const out = [];
  let i = 0;
  while (i < s.length) {
    const ch = s[i];
    if (ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r') { i += 1; continue; }
    if ((ch >= '0' && ch <= '9') || ch === '.') {
      const m = /^\d*\.?\d+(?:[eE][+-]?\d+)?/.exec(s.slice(i));
      if (!m) throw new Error('bad number');
      out.push({ t: 'num', v: Number(m[0]) });
      i += m[0].length;
      continue;
    }
    if (/[A-Za-z_$]/.test(ch)) {
      const m = /^[A-Za-z_$][A-Za-z0-9_$.]*/.exec(s.slice(i));
      out.push({ t: 'id', v: m[0] });
      i += m[0].length;
      continue;
    }
    if ('+-*/(),:'.indexOf(ch) >= 0) {
      out.push({ t: 'op', v: ch });
      i += 1;
      continue;
    }
    throw new Error('bad char: ' + ch);
  }
  return out;
}

function parseRefToken(tok) {
  const s = String(tok || '').replace(/\$/g, '').toUpperCase();
  const m = /^([A-Z]+)(\d+)$/.exec(s);
  if (!m) return null;
  const c = colIndex(m[1]);
  const r = Number(m[2]) - 1;
  if (c < 0 || !Number.isFinite(r) || r < 0) return null;
  return { r, c };
}

class FormulaParser {
  constructor(tokens) { this.tokens = tokens; this.i = 0; }

  peek() { return this.tokens[this.i]; }

  eatOp(v) {
    const tok = this.peek();
    if (!tok || tok.t !== 'op' || tok.v !== v) return null;
    this.i += 1;
    return tok;
  }

  parse() {
    const node = this.parseExpr();
    if (this.i !== this.tokens.length) throw new Error('trailing token');
    return node;
  }

  parseExpr() {
    let a = this.parseTerm();
    for (;;) {
      const tok = this.peek();
      if (tok && tok.t === 'op' && (tok.v === '+' || tok.v === '-')) {
        this.i += 1;
        a = { t: 'bin', op: tok.v, a, b: this.parseTerm() };
      } else break;
    }
    return a;
  }

  parseTerm() {
    let a = this.parseFactor();
    for (;;) {
      const tok = this.peek();
      if (tok && tok.t === 'op' && (tok.v === '*' || tok.v === '/')) {
        this.i += 1;
        a = { t: 'bin', op: tok.v, a, b: this.parseFactor() };
      } else break;
    }
    return a;
  }

  parseFactor() {
    const tok = this.peek();
    if (tok && tok.t === 'op' && (tok.v === '+' || tok.v === '-')) {
      this.i += 1;
      return { t: 'neg', sign: tok.v, a: this.parseFactor() };
    }
    return this.parsePrimary();
  }

  parsePrimary() {
    const tok = this.peek();
    if (!tok) throw new Error('unexpected end');
    if (tok.t === 'num') { this.i += 1; return { t: 'num', v: tok.v }; }
    if (tok.t === 'op' && tok.v === '(') {
      this.i += 1;
      const node = this.parseExpr();
      if (!this.eatOp(')')) throw new Error('missing )');
      return node;
    }
    if (tok.t === 'id') {
      this.i += 1;
      const next = this.peek();
      if (next && next.t === 'op' && next.v === '(') {
        this.i += 1;
        const args = [];
        if (!(this.peek() && this.peek().t === 'op' && this.peek().v === ')')) {
          for (;;) {
            args.push(this.parseExpr());
            const sep = this.peek();
            if (sep && sep.t === 'op' && sep.v === ',') { this.i += 1; continue; }
            break;
          }
        }
        if (!this.eatOp(')')) throw new Error('missing )');
        return { t: 'fn', name: tok.v.toUpperCase(), args };
      }
      const ref = parseRefToken(tok.v);
      if (!ref) throw new Error('bad ref: ' + tok.v);
      if (next && next.t === 'op' && next.v === ':') {
        this.i += 1;
        const tok2 = this.peek();
        if (!tok2 || tok2.t !== 'id') throw new Error('bad range');
        this.i += 1;
        const ref2 = parseRefToken(tok2.v);
        if (!ref2) throw new Error('bad range end');
        return {
          t: 'range',
          r1: Math.min(ref.r, ref2.r), c1: Math.min(ref.c, ref2.c),
          r2: Math.max(ref.r, ref2.r), c2: Math.max(ref.c, ref2.c),
        };
      }
      return { t: 'ref', r: ref.r, c: ref.c };
    }
    throw new Error('unexpected token');
  }
}

function toNumber(v) {
  if (v == null || v === '') return 0;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (v && v.range) throw new Error('range in arithmetic');
  const n = Number(v);
  return Number.isFinite(n) ? n : 0;
}

// =========================================================================
// 公式求值 + 依赖索引（增量重算）
//
// 老实现每次编辑都遍历全表公式并从头求值，5 万公式就是 600ms 级别。
// 这里建一张反向依赖图，编辑一个普通格时只沿图走受影响的公式：
//   formulaKeys : Set<formulaKey>                 所有公式格
//   deps        : Map<cellKey, Set<formulaKey>>   单格引用 -> 公式格
//   rangeBuckets: Map<col, entry[]>               区域引用按列分桶
//   wideRanges  : entry[]                         跨列过宽的区域引用
//   prec        : Map<formulaKey,{refs,ranges}>   每个公式的直接前置
//   formulaText : Map<formulaKey,string>          公式文本快照，用于发现结构变化
// 索引按 sheet 缓存；cells 对象被换掉、公式文本变化时重建（结构变化）。
// =========================================================================

const AST_CACHE = new WeakMap();    // cell -> { f, ast }，避免每次重算都 tokenize
const RECALC_INDEX = new WeakMap(); // sheet -> index
const RANGE_BUCKET_SPREAD = 128;    // 宽 <= 128 列的区域按列建桶，超过放 wideRanges
const PRUNE_MAX_DIRTY = 2000;       // 脏集合小于此值时做拓扑序 + 值不变剪枝

function getAst(cell) {
  if (!cell || cell.f == null || cell.f === '') return null;
  const f = String(cell.f);
  const hit = AST_CACHE.get(cell);
  if (hit && hit.f === f) return hit.ast;
  let ast = null;
  try { ast = new FormulaParser(tokenizeFormula(f)).parse(); } catch { ast = null; }
  AST_CACHE.set(cell, { f, ast });
  return ast;
}

function walkFormulaAst(node, refs, ranges) {
  if (!node) return;
  if (node.t === 'ref') { refs.push({ r: node.r, c: node.c }); return; }
  if (node.t === 'range') {
    ranges.push({ r1: node.r1, c1: node.c1, r2: node.r2, c2: node.c2 });
    return;
  }
  if (node.t === 'neg') { walkFormulaAst(node.a, refs, ranges); return; }
  if (node.t === 'bin') {
    walkFormulaAst(node.a, refs, ranges);
    walkFormulaAst(node.b, refs, ranges);
    return;
  }
  if (node.t === 'fn') for (const a of node.args) walkFormulaAst(a, refs, ranges);
}

function evalCellAt(sheet, r, c, ctx) {
  const cells = sheet && sheet.cells;
  if (!cells) return null;
  const key = cellKey(r, c);
  const cell = cells[key];
  if (!cell) return null;
  if (cell.f == null || cell.f === '') return cell.v;
  if (ctx.memo.has(key)) return ctx.memo.get(key);
  // 增量模式：没被标脏的公式格直接复用上次算好的值，不再递归求值
  if (ctx.dirty && !ctx.dirty.has(key)) return cell.v;
  if (ctx.depth > 32 || ctx.stack.has(key)) return null;
  let value = null;
  ctx.stack.add(key);
  try {
    const ast = getAst(cell);
    if (!ast) throw new Error('bad formula');
    value = evalAst(ast, sheet, {
      memo: ctx.memo, stack: ctx.stack, depth: ctx.depth + 1, dirty: ctx.dirty,
    });
  } catch {
    value = null;
  }
  ctx.stack.delete(key);
  ctx.memo.set(key, value);
  return value;
}

function evalAst(node, sheet, ctx) {
  if (!node) return null;
  switch (node.t) {
    case 'num':
      return node.v;
    case 'ref':
      return evalCellAt(sheet, node.r, node.c, ctx);
    case 'range': {
      const values = [];
      const count = (node.r2 - node.r1 + 1) * (node.c2 - node.c1 + 1);
      if (count > 10000) return { range: true, values };
      for (let r = node.r1; r <= node.r2; r += 1) {
        for (let c = node.c1; c <= node.c2; c += 1) {
          const v = evalCellAt(sheet, r, c, ctx);
          if (typeof v === 'number' && Number.isFinite(v)) values.push(v);
        }
      }
      return { range: true, values };
    }
    case 'neg': {
      const v = toNumber(evalAst(node.a, sheet, ctx));
      return node.sign === '-' ? -v : v;
    }
    case 'bin': {
      const a = toNumber(evalAst(node.a, sheet, ctx));
      const b = toNumber(evalAst(node.b, sheet, ctx));
      if (node.op === '+') return a + b;
      if (node.op === '-') return a - b;
      if (node.op === '*') return a * b;
      if (node.op === '/') {
        if (b === 0) throw new Error('division by zero');
        return a / b;
      }
      throw new Error('bad operator');
    }
    case 'fn': {
      const nums = [];
      for (const arg of node.args) {
        const v = evalAst(arg, sheet, ctx);
        if (v && v.range) {
          for (const n of v.values) if (typeof n === 'number' && Number.isFinite(n)) nums.push(n);
        } else if (typeof v === 'number' && Number.isFinite(v)) {
          nums.push(v);
        }
      }
      if (node.name === 'SUM') return nums.reduce((s, n) => s + n, 0);
      if (node.name === 'COUNT') return nums.length;
      if (node.name === 'AVERAGE') return nums.length ? nums.reduce((s, n) => s + n, 0) / nums.length : null;
      if (node.name === 'MIN') return nums.length ? Math.min.apply(null, nums) : null;
      if (node.name === 'MAX') return nums.length ? Math.max.apply(null, nums) : null;
      throw new Error('unsupported function: ' + node.name);
    }
    default:
      throw new Error('bad ast');
  }
}

export function evalFormula(sheet, formula) {
  try {
    const ast = new FormulaParser(tokenizeFormula(formula)).parse();
    const value = evalAst(ast, sheet, { memo: new Map(), stack: new Set(), depth: 0 });
    return typeof value === 'number' && Number.isFinite(value) ? value : null;
  } catch {
    return null;
  }
}

// ---- 依赖索引 ----

function buildRecalcIndex(sheet, cells) {
  const formulaKeys = new Set();
  const deps = new Map();
  const prec = new Map();
  const formulaText = new Map();
  const rangeBuckets = new Map();
  const wideRanges = [];

  for (const key of Object.keys(cells)) {
    const cell = cells[key];
    if (!cell || cell.f == null || cell.f === '') continue;
    const pos = splitKey(key);
    if (!pos) continue;
    const f = String(cell.f);
    formulaKeys.add(key);
    formulaText.set(key, f);

    const ast = getAst(cell);
    const refs = [];
    const ranges = [];
    if (ast) walkFormulaAst(ast, refs, ranges);
    prec.set(key, { refs: refs.map((p) => cellKey(p.r, p.c)), ranges });

    for (const p of refs) {
      const rk = cellKey(p.r, p.c);
      let set = deps.get(rk);
      if (!set) { set = new Set(); deps.set(rk, set); }
      set.add(key);
    }
    for (const rg of ranges) {
      const entry = { fk: key, r1: rg.r1, c1: rg.c1, r2: rg.r2, c2: rg.c2 };
      if (rg.c2 - rg.c1 + 1 <= RANGE_BUCKET_SPREAD) {
        for (let c = rg.c1; c <= rg.c2; c += 1) {
          let bucket = rangeBuckets.get(c);
          if (!bucket) { bucket = []; rangeBuckets.set(c, bucket); }
          bucket.push(entry);
        }
      } else {
        wideRanges.push(entry);
      }
    }
  }
  return {
    cells, formulaKeys, deps, prec, formulaText, rangeBuckets, wideRanges,
    lastDirty: formulaKeys.size, lastEvaluated: 0,
  };
}

function addRangeDependents(index, key, out) {
  const pos = splitKey(key);
  if (!pos) return;
  const { r, c } = pos;
  const test = (entry) => {
    if (r >= entry.r1 && r <= entry.r2 && c >= entry.c1 && c <= entry.c2) out.add(entry.fk);
  };
  const bucket = index.rangeBuckets.get(c);
  if (bucket) for (const entry of bucket) test(entry);
  for (const entry of index.wideRanges) test(entry);
}

// 沿反向依赖图 BFS 出所有传递受影响的公式格
function collectDirtyFormulas(index, changedKeys) {
  const dirty = new Set();
  const queue = [];
  const visitCell = (key) => {
    const hits = [];
    const direct = index.deps.get(key);
    if (direct) for (const fk of direct) hits.push(fk);
    if (index.rangeBuckets.size || index.wideRanges.length) {
      const ranged = new Set();
      addRangeDependents(index, key, ranged);
      for (const fk of ranged) hits.push(fk);
    }
    for (const fk of hits) {
      if (dirty.has(fk)) continue;
      dirty.add(fk);
      queue.push(fk);
    }
  };
  for (const key of changedKeys) visitCell(key);
  while (queue.length) visitCell(queue.pop());
  return dirty;
}

function rangeHasChanged(rg, changedSet) {
  for (const key of changedSet) {
    const pos = splitKey(key);
    if (pos && pos.r >= rg.r1 && pos.r <= rg.r2 && pos.c >= rg.c1 && pos.c <= rg.c2) return true;
  }
  return false;
}

// 脏集合小的时候做拓扑排序：保证前置公式先算，值没变的下游直接剪掉
function topoDirtyFormulas(index, dirty) {
  const pos = new Map();
  for (const fk of dirty) pos.set(fk, splitKey(fk));
  const edges = new Map();
  for (const fk of dirty) {
    const set = new Set();
    const p = index.prec.get(fk);
    if (p) {
      for (const rk of p.refs) {
        if (rk !== fk && index.formulaKeys.has(rk) && dirty.has(rk)) set.add(rk);
      }
      for (const rg of p.ranges) {
        for (const other of dirty) {
          if (other === fk) continue;
          const q = pos.get(other);
          if (q && q.r >= rg.r1 && q.r <= rg.r2 && q.c >= rg.c1 && q.c <= rg.c2) set.add(other);
        }
      }
    }
    edges.set(fk, [...set]);
  }
  const order = [];
  const state = new Map(); // 0 = 访问中，1 = 已完成
  const visit = (fk) => {
    const st = state.get(fk);
    if (st === 1 || st === 0) return; // 环交给 evalCellAt 的 stack 保护
    state.set(fk, 0);
    for (const dep of edges.get(fk) || []) visit(dep);
    state.set(fk, 1);
    order.push(fk);
  };
  for (const fk of dirty) visit(fk);
  return { order, pos };
}

function incrementalRecalc(sheet, index, changedKeys) {
  const dirty = collectDirtyFormulas(index, changedKeys);
  index.lastDirty = dirty.size;
  index.lastEvaluated = 0;
  if (dirty.size === 0) return;

  const cells = sheet.cells;
  const ctx = { memo: new Map(), stack: new Set(), depth: 0, dirty };
  const changedValues = new Set(changedKeys);
  const prune = dirty.size <= PRUNE_MAX_DIRTY;
  let order = [...dirty];
  let pos = null;
  if (prune) ({ order, pos } = topoDirtyFormulas(index, dirty));

  let evaluated = 0;
  for (const fk of order) {
    const p = pos && pos.get(fk) ? pos.get(fk) : splitKey(fk);
    if (!p) continue;
    const cell = cells[fk];
    if (!cell || cell.f == null || cell.f === '') continue;

    if (prune) {
      const pre = index.prec.get(fk);
      let need = !pre;
      if (pre && !need) {
        for (const rk of pre.refs) {
          if (changedValues.has(rk)) { need = true; break; }
        }
        if (!need) {
          for (const rg of pre.ranges) {
            if (rangeHasChanged(rg, changedValues)) { need = true; break; }
          }
        }
      }
      if (!need) continue; // 直接前置都没变，这个公式不用重算
    }

    const raw = evalCellAt(sheet, p.r, p.c, ctx);
    const nv = (typeof raw === 'number' && Number.isFinite(raw)) ? raw : null;
    const ov = (typeof cell.v === 'number' && Number.isFinite(cell.v)) ? cell.v : null;
    evaluated += 1;
    if (nv !== ov) changedValues.add(fk);
    cell.v = nv;
    cell.t = 'n';
  }
  index.lastEvaluated = evaluated;
}

// 全量重算也按依赖拓扑序：否则“插入顺序 + 32 层截断”会和增量结果对不上。
// 用 Kahn 迭代实现，避免长链递归爆栈；环按插入顺序补在后面，由 evalCellAt 的 stack 兜底。
function topoAllFormulas(index) {
  const keys = [...index.formulaKeys];
  const indeg = new Map();
  const adj = new Map();
  for (const key of keys) indeg.set(key, 0);
  for (const key of keys) {
    const pre = index.prec.get(key);
    if (!pre) continue;
    for (const rk of pre.refs) {
      if (rk === key || !index.formulaKeys.has(rk)) continue;
      let arr = adj.get(rk);
      if (!arr) { arr = []; adj.set(rk, arr); }
      arr.push(key);
      indeg.set(key, indeg.get(key) + 1);
    }
  }
  const queue = [];
  for (const key of keys) if (indeg.get(key) === 0) queue.push(key);
  const order = [];
  for (let i = 0; i < queue.length; i += 1) {
    const key = queue[i];
    order.push(key);
    for (const dep of adj.get(key) || []) {
      const n = indeg.get(dep) - 1;
      indeg.set(dep, n);
      if (n === 0) queue.push(dep);
    }
  }
  if (order.length < keys.length) {
    const done = new Set(order);
    for (const key of keys) if (!done.has(key)) order.push(key);
  }
  return order;
}

function recalcAll(sheet, index) {
  const cells = sheet.cells;
  const ctx = { memo: new Map(), stack: new Set(), depth: 0, dirty: null };
  let n = 0;
  for (const key of topoAllFormulas(index)) {
    const cell = cells[key];
    if (!cell || cell.f == null || cell.f === '') continue;
    const pos = splitKey(key);
    if (!pos) continue;
    const v = evalCellAt(sheet, pos.r, pos.c, ctx);
    cell.v = typeof v === 'number' && Number.isFinite(v) ? v : null;
    cell.t = 'n';
    n += 1;
  }
  index.lastDirty = n;
  index.lastEvaluated = n;
}

// 编辑后重算公式。
//   recalcSheet(sheet)              老用法：结构未知，重建索引 + 全量重算
//   recalcSheet(sheet, [cellKey])   增量：只重算受这些格影响的公式
export function recalcSheet(sheet, changedKeys) {
  const cells = sheet && sheet.cells;
  if (!cells) return;
  const keys = Array.isArray(changedKeys) ? changedKeys : null;
  let index = RECALC_INDEX.get(sheet);

  if (!index || index.cells !== cells) {
    index = buildRecalcIndex(sheet, cells);
    RECALC_INDEX.set(sheet, index);
    recalcAll(sheet, index);
    return;
  }
  if (!keys) {
    index = buildRecalcIndex(sheet, cells);
    RECALC_INDEX.set(sheet, index);
    recalcAll(sheet, index);
    return;
  }

  let structural = false;
  for (const key of keys) {
    const cell = cells[key];
    const nowF = cell && cell.f != null && cell.f !== '' ? String(cell.f) : '';
    const oldF = index.formulaText.get(key) || '';
    if (nowF !== oldF) { structural = true; break; }
  }
  if (structural) {
    index = buildRecalcIndex(sheet, cells);
    RECALC_INDEX.set(sheet, index);
    recalcAll(sheet, index);
    return;
  }
  incrementalRecalc(sheet, index, keys);
}

// 对拍用：强制重建索引并从零全量重算
export function recalcSheetFull(sheet) {
  const cells = sheet && sheet.cells;
  if (!cells) return;
  const index = buildRecalcIndex(sheet, cells);
  RECALC_INDEX.set(sheet, index);
  recalcAll(sheet, index);
}

// 观测上一次重算规模，测试用
export function getRecalcStats(sheet) {
  const index = sheet ? RECALC_INDEX.get(sheet) : null;
  if (!index) return { indexed: 0, dirty: 0, evaluated: 0 };
  return { indexed: index.formulaKeys.size, dirty: index.lastDirty, evaluated: index.lastEvaluated };
}

export function invalidateRecalcIndex(sheet) {
  if (sheet) RECALC_INDEX.delete(sheet);
}

// sheets 可能是对象（契约）或数组 / Map，统一成 id -> Sheet 的普通对象，
// 保持原引用，界面上的修改直接回写到同一份数据。
export function normalizeSheets(input) {
  const out = {};
  if (!input) return out;
  if (input instanceof Map) {
    for (const [k, v] of input) out[String(k)] = v;
    return out;
  }
  if (Array.isArray(input)) {
    input.forEach((s, i) => { if (s) out[String(s.id || ('s' + i))] = s; });
    return out;
  }
  if (typeof input === 'object') {
    for (const k of Object.keys(input)) out[k] = input[k];
  }
  return out;
}

// =========================================================================
// 演示数据（后端 /api/xlsx 不可用时兜底，形状与契约一致）
// =========================================================================

export function createDemoWorkbook() {
  const font = (family, size, bold, color) => ({
    family, size, bold: !!bold, italic: false, underline: false, color: color || '1F2430',
  });
  const border = (color) => ({ all: { color: color || 'D6DEE8', width: 1 } });
  const styles = [
    { font: font('Calibri', 11, false), fill: null, align: { h: 'left', v: 'middle', wrap: false }, numFmt: null },
    { font: font('微软雅黑', 16, true, 'FFFFFF'), fill: '1F4E78', align: { h: 'center', v: 'middle', wrap: false }, numFmt: null },
    { font: font('宋体', 11, true), fill: 'DCE6F1', align: { h: 'center', v: 'middle', wrap: false }, numFmt: null, border: border('B7C6DE') },
    { font: font('宋体', 11, false), fill: null, align: { h: 'left', v: 'middle', wrap: false }, numFmt: null, border: border() },
    { font: font('宋体', 11, false), fill: null, align: { h: 'right', v: 'middle', wrap: false }, numFmt: '#,##0', border: border() },
    { font: font('宋体', 11, false), fill: null, align: { h: 'right', v: 'middle', wrap: false }, numFmt: '0.0%', border: border() },
    { font: font('宋体', 11, true), fill: 'EEF2F7', align: { h: 'left', v: 'middle', wrap: false }, numFmt: null, border: border('B7C6DE') },
    { font: font('宋体', 11, true), fill: 'EEF2F7', align: { h: 'right', v: 'middle', wrap: false }, numFmt: '#,##0', border: border('B7C6DE') },
    { font: font('Calibri', 12, false, '3B4A5A'), fill: 'FFF8E7', align: { h: 'left', v: 'middle', wrap: true }, numFmt: null, border: border('E8D9B8') },
    { font: font('宋体', 11, false), fill: null, align: { h: 'left', v: 'middle', wrap: false }, numFmt: null },
  ];
  const c = (v, t, s) => ({ v, f: null, s, t });

  const s0 = {
    id: 's0', name: '销售', index: 0,
    rowCount: 12, colCount: 5,
    colWidths: { 0: 89, 1: 75, 2: 103, 3: 89, 4: 64 },
    rowHeights: { 0: 40 },
    merges: [{ r1: 0, c1: 0, r2: 0, c2: 3 }],
    cells: {},
  };
  s0.cells['0:0'] = c('2026 年销售数据', 's', 1);
  ['地区', '季度', '销售额', '增长率'].forEach((h, i) => {
    s0.cells[`1:${i}`] = c(h, 's', 2);
  });
  const data = [
    ['华东', 'Q1', 128000, 0.12],
    ['华东', 'Q2', 143500, 0.121],
    ['华北', 'Q1', 96200, -0.03],
    ['华北', 'Q2', 101800, 0.058],
    ['华南', 'Q1', 118400, 0.09],
    ['华南', 'Q2', 130200, 0.0997],
    ['西南', 'Q1', 75400, 0.02],
    ['西南', 'Q2', 81200, 0.077],
  ];
  data.forEach((row, i) => {
    const r = i + 2;
    s0.cells[`${r}:0`] = c(row[0], 's', 3);
    s0.cells[`${r}:1`] = c(row[1], 's', 3);
    s0.cells[`${r}:2`] = c(row[2], 'n', 4);
    s0.cells[`${r}:3`] = c(row[3], 'n', 5);
  });
  s0.cells['10:0'] = c('合计', 's', 6);
  s0.cells['10:2'] = { v: 874700, f: 'SUM(C3:C10)', s: 7, t: 'n' };

  const s1 = {
    id: 's1', name: '说明', index: 1,
    rowCount: 6, colCount: 4,
    colWidths: { 0: 560 },
    rowHeights: { 0: 34 },
    merges: [{ r1: 0, c1: 0, r2: 0, c2: 2 }],
    cells: {},
  };
  s1.cells['0:0'] = c('说明', 's', 1);
  s1.cells['1:0'] = c('这是一份用于验证 xlsx 解析、渲染与 AI 读写的样例。', 's', 8);
  s1.cells['2:0'] = c('包含合并单元格、加粗表头、数字格式和 SUM 公式；数字格式支持千分位与百分比一位小数。', 's', 8);
  s1.cells['3:0'] = c('双击单元格或用公式栏编辑，Enter 提交并下移，Esc 取消。', 's', 9);

  const wb = {
    kind: 'xlsx', rev: 1,
    meta: { title: 'sample1.xlsx', author: 'docx-ai' },
    sheets: [{ id: 's0', name: '销售', index: 0 }, { id: 's1', name: '说明', index: 1 }],
    styles,
  };
  return { wb, sheets: { s0, s1 } };
}

const DEFAULT_STYLE = {
  font: { family: 'Calibri', size: 11, bold: false, italic: false, underline: false, color: null },
  fill: null,
  align: { h: 'left', v: 'middle', wrap: false },
  numFmt: null,
  border: null,
};

// 把任意 style 归一化成固定形状，供去重 / 写侧生成 styles.xml 使用。
// border 统一成 {top,right,bottom,left} 四边，每边为 {style,color}|null；
// demo 数据里的 {all:{color,width}} 也在这一步展开。
export function normalizeStyle(style) {
  const src = style && typeof style === 'object' ? style : {};
  const f = src.font && typeof src.font === 'object' ? src.font : {};
  const a = src.align && typeof src.align === 'object' ? src.align : {};
  const hex = (v) => {
    if (v == null || v === '') return null;
    let s = String(v).trim().replace(/^#/, '');
    if (s.length === 8) s = s.slice(2);
    return /^[0-9a-fA-F]{6}$/.test(s) ? s.toUpperCase() : String(v);
  };
  const alignV = (v) => (v === 'middle' || v === 'top' || v === 'bottom' ? v : 'middle');
  const alignH = (v) => (v === 'center' || v === 'right' ? v : 'left');
  const size = Number(f.size);
  return {
    font: {
      family: f.family != null && f.family !== '' ? String(f.family) : null,
      size: Number.isFinite(size) && size > 0 ? size : 11,
      bold: !!f.bold,
      italic: !!f.italic,
      underline: !!f.underline,
      color: hex(f.color),
    },
    fill: hex(src.fill),
    align: {
      h: alignH(a.h),
      v: alignV(a.v),
      wrap: !!a.wrap,
    },
    numFmt: src.numFmt == null || src.numFmt === '' || src.numFmt === 'General'
      ? null
      : String(src.numFmt),
    border: normalizeBorder(src.border),
  };
}

export function normalizeBorder(border) {
  if (!border || typeof border !== 'object') return null;
  const all = border.all;
  const one = (s) => {
    if (s == null || s === false) return null;
    if (s === true) return { style: 'thin', color: '000000' };
    if (typeof s === 'string') return { style: 'thin', color: normBorderColor(s) };
    if (typeof s !== 'object') return null;
    return {
      style: s.style ? String(s.style) : 'thin',
      color: normBorderColor(s.color),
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

function normBorderColor(color) {
  let s = color == null || color === '' ? '000000' : String(color).trim().replace(/^#/, '');
  if (s.length === 8) s = s.slice(2);
  return /^[0-9a-fA-F]{6}$/.test(s) ? s.toUpperCase() : '000000';
}

// 样式比较用的稳定串；字段顺序固定，避免对象键顺序影响去重。
export function styleKey(style) {
  const n = normalizeStyle(style);
  return JSON.stringify([
    n.font.family, n.font.size, n.font.bold, n.font.italic, n.font.underline, n.font.color,
    n.fill, n.align.h, n.align.v, n.align.wrap, n.numFmt,
    n.border ? [n.border.top, n.border.right, n.border.bottom, n.border.left] : null,
  ]);
}

export function mergeStyle(base, patch) {
  const out = normalizeStyle(base);
  const p = patch && typeof patch === 'object' ? patch : {};
  if (p.font && typeof p.font === 'object') out.font = { ...out.font, ...p.font };
  if (Object.prototype.hasOwnProperty.call(p, 'fill')) out.fill = p.fill;
  if (p.align && typeof p.align === 'object') out.align = { ...out.align, ...p.align };
  if (Object.prototype.hasOwnProperty.call(p, 'numFmt')) out.numFmt = p.numFmt;
  if (Object.prototype.hasOwnProperty.call(p, 'border')) out.border = p.border;
  const n = normalizeStyle(out);
  return n;
}

// =========================================================================
// XlsxView
// =========================================================================

export class XlsxView {
  constructor(opts = {}) {
    if (!opts.canvas) throw new Error('XlsxView: canvas is required');
    this.canvas = opts.canvas;
    this.ctx = this.canvas.getContext('2d');
    this.zoom = 1;
    this.dpr = 1;
    this.wb = null;
    this.sheets = {};
    this.sheet = null;
    this.sheetId = null;
    this.scrollX = 0;
    this.scrollY = 0;
    this.anchor = { r: 0, c: 0 };
    this.focus = { r: 0, c: 0 };
    this.editing = null;
    this.composing = false;
    this.preedit = '';
    this._pendingMove = null; // IME 组字中点击时，先记下目标，等 compositionend 再提交移动
    this.dragging = false;
    this.scrollDrag = null;
    this.dataRows = 2;
    this.dataCols = 2;
    this.merges = [];
    this.mergeAt = new Map();
    this.mergeAnchor = new Map();
    this.colX = new Float64Array([0, DEFAULT_COL_W]);
    this.rowY = new Float64Array([0, DEFAULT_ROW_H]);
    this.totalW = DEFAULT_COL_W;
    this.totalH = DEFAULT_ROW_H;
    this.onSelect = typeof opts.onSelect === 'function' ? opts.onSelect : null;
    this.onEdit = typeof opts.onEdit === 'function' ? opts.onEdit : null;
    this.onDirty = typeof opts.onDirty === 'function' ? opts.onDirty : null;
    this.onStatus = typeof opts.onStatus === 'function' ? opts.onStatus : null;
    this.undoStack = [];
    this.redoStack = [];
    this.maxUndo = 100;
    this._undoing = false;
    this._styleIdMap = null;
    this._styleIdMapLen = -1;
    this._handlers = [];
    this._prepCache = new Map(); // sheet -> 扫描结果缓存，结构变化才失效
    this._sb = null;
    this._resizeObserver = null;
    this._cssW = 0;
    this._cssH = 0;
    this._clipReadState = 'unknown';
    this._buildDom();
    this._bind();
    this._observe();
    this._probeClipboardRead();
  }

  // Ctrl+V 只在自己有剪贴板读权限时接管；没授权/不支持就让原生 paste 事件走。
  _probeClipboardRead() {
    try {
      if (typeof navigator === 'undefined' || !navigator.permissions || !navigator.permissions.query) {
        this._clipReadState = 'unsupported';
        return;
      }
      navigator.permissions.query({ name: 'clipboard-read' }).then(
        (st) => { this._clipReadState = (st && st.state) ? st.state : 'unknown'; },
        () => { this._clipReadState = 'unsupported'; },
      );
    } catch {
      this._clipReadState = 'unsupported';
    }
  }

  canReadClipboard() { return this._clipReadState === 'granted'; }

  // ---------------------------------------------------------------- DOM

  _buildDom() {
    if (typeof document === 'undefined') return;
    const parent = this.canvas.parentElement || document.body;
    try {
      const cs = getComputedStyle(parent);
      if (cs && cs.position === 'static') parent.style.position = 'relative';
    } catch { /* ignore */ }

    // 隐藏 textarea：接键盘和 IME。绝对不能用 contenteditable。
    const ta = document.createElement('textarea');
    ta.className = 'xlsx-ime';
    ta.setAttribute('autocomplete', 'off');
    ta.setAttribute('autocorrect', 'off');
    ta.setAttribute('autocapitalize', 'off');
    ta.setAttribute('spellcheck', 'false');
    ta.setAttribute('aria-label', '单元格输入');
    ta.tabIndex = 0;
    ta.style.cssText = [
      'position:absolute', 'left:-9999px', 'top:0', 'width:1px', 'height:1px',
      'padding:0 4px', 'margin:0', 'border:0', 'outline:none', 'resize:none',
      'overflow:hidden', 'opacity:0', 'background:transparent', 'color:transparent',
      'caret-color:transparent', 'pointer-events:none', 'z-index:20',
      'font:14px "Segoe UI", sans-serif', 'line-height:20px',
      'white-space:pre', 'word-break:normal',
    ].join(';');
    parent.appendChild(ta);
    this.ta = ta;
  }

  _on(target, type, fn, options) {
    if (!target || typeof target.addEventListener !== 'function') return;
    target.addEventListener(type, fn, options);
    this._handlers.push([target, type, fn, options]);
  }

  _bind() {
    if (typeof document === 'undefined') return;
    this._on(this.canvas, 'mousedown', (e) => this._onMouseDown(e));
    this._on(this.canvas, 'dblclick', (e) => this._onDblClick(e));
    this._on(this.canvas, 'wheel', (e) => this._onWheel(e), { passive: false });
    this._on(window, 'mousemove', (e) => this._onMouseMove(e));
    this._on(window, 'mouseup', () => this._onMouseUp());
    this._on(this.ta, 'keydown', (e) => this._onKeyDown(e));
    this._on(this.ta, 'input', (e) => this._onInput(e));
    // paste 挂在 window 上：焦点在隐藏 textarea 或 body 上都能接住；
    // 公式栏/其它输入框自己走原生粘贴，_onPaste 里会跳过。
    this._on(window, 'paste', (e) => this._onPaste(e));
    this._on(this.ta, 'compositionstart', (e) => this._onCompositionStart(e));
    this._on(this.ta, 'compositionupdate', (e) => this._onCompositionUpdate(e));
    this._on(this.ta, 'compositionend', (e) => this._onCompositionEnd(e));
    this._on(this.ta, 'blur', () => this._onBlur());
    this._on(window, 'resize', () => { this.redraw(); });
  }

  _observe() {
    if (typeof ResizeObserver === 'undefined') return;
    try {
      this._resizeObserver = new ResizeObserver(() => { this.redraw(); });
      this._resizeObserver.observe(this.canvas.parentElement || this.canvas);
    } catch { /* ignore */ }
  }

  destroy() {
    for (const [target, type, fn, options] of this._handlers) {
      try { target.removeEventListener(type, fn, options); } catch { /* ignore */ }
    }
    this._handlers = [];
    if (this._resizeObserver) {
      try { this._resizeObserver.disconnect(); } catch { /* ignore */ }
      this._resizeObserver = null;
    }
    if (this.ta && this.ta.parentNode) this.ta.parentNode.removeChild(this.ta);
    this.ta = null;
  }

  // ---------------------------------------------------------------- 数据

  setData(wb, sheets) {
    this.wb = wb || {};
    if (!Array.isArray(this.wb.styles)) this.wb.styles = [];
    this._styleIdMap = null;
    this._styleIdMapLen = -1;
    this.sheets = normalizeSheets(sheets);
    let first = null;
    if (Array.isArray(this.wb.sheets)) {
      for (const meta of this.wb.sheets) {
        if (meta && this.sheets[meta.id]) { first = meta.id; break; }
      }
    }
    if (!first) first = Object.keys(this.sheets)[0] || null;
    this.setSheet(first);
  }

  setSheet(id) {
    if (this.editing) this.commitEdit(null);
    this.sheetId = id;
    this.sheet = id && this.sheets ? (this.sheets[id] || null) : null;
    if (this.sheet) {
      if (!this.sheet.cells || typeof this.sheet.cells !== 'object') this.sheet.cells = {};
      if (!Array.isArray(this.sheet.merges)) this.sheet.merges = [];
      this._prepareSheet();
    } else {
      this.merges = [];
      this.mergeAt = new Map();
      this.mergeAnchor = new Map();
      this.dataRows = 2;
      this.dataCols = 2;
      this.colX = new Float64Array([0, DEFAULT_COL_W, DEFAULT_COL_W * 2]);
      this.rowY = new Float64Array([0, DEFAULT_ROW_H, DEFAULT_ROW_H * 2]);
      this.totalW = DEFAULT_COL_W * 2;
      this.totalH = DEFAULT_ROW_H * 2;
    }
    this.scrollX = 0;
    this.scrollY = 0;
    this.anchor = { r: 0, c: 0 };
    this.focus = { r: 0, c: 0 };
    this._syncCanvasSize();
    this._positionTextarea();
    this._emitSelect();
    this.redraw();
  }

  _prepareSheet() {
    const sheet = this.sheet;
    if (!sheet) return;
    if (!this._prepCache) this._prepCache = new Map();
    const cells = sheet.cells || {};
    const mergeLen = Array.isArray(sheet.merges) ? sheet.merges.length : 0;
    const cached = this._prepCache.get(sheet);
    if (cached && cached.cells === cells && cached.mergeLen === mergeLen && !cached.dirty) {
      // 结构没变：只按 rowCount/colCount 和缓存的最大行列推导，绝不扫 cells
      this.merges = cached.merges;
      this.mergeAt = cached.mergeAt;
      this.mergeAnchor = cached.mergeAnchor;
      const rowCount = Number(sheet.rowCount);
      const colCount = Number(sheet.colCount);
      const nextRows = Math.max(2, Number.isFinite(rowCount) ? rowCount : 0, cached.maxR + 1);
      const nextCols = Math.max(2, Number.isFinite(colCount) ? colCount : 0, cached.maxC + 1);
      const changed = nextRows !== this.dataRows || nextCols !== this.dataCols;
      this.dataRows = nextRows;
      this.dataCols = nextCols;
      if (changed) this._rebuildMetrics();
      return;
    }

    let maxR = -1;
    let maxC = -1;
    for (const key of Object.keys(cells)) {
      const pos = splitKey(key);
      if (!pos) continue;
      if (pos.r > maxR) maxR = pos.r;
      if (pos.c > maxC) maxC = pos.c;
    }

    const merges = [];
    const mergeAt = new Map();
    const mergeAnchor = new Map();
    for (const raw of sheet.merges || []) {
      if (!raw) continue;
      const r1 = Math.floor(Number(raw.r1));
      const c1 = Math.floor(Number(raw.c1));
      const r2 = Math.floor(Number(raw.r2));
      const c2 = Math.floor(Number(raw.c2));
      if (![r1, c1, r2, c2].every(Number.isFinite)) continue;
      if (r1 < 0 || c1 < 0 || r2 < r1 || c2 < c1) continue;
      const m = { r1, c1, r2, c2 };
      merges.push(m);
      mergeAnchor.set(cellKey(r1, c1), m);
      const count = (r2 - r1 + 1) * (c2 - c1 + 1);
      if (count <= 200000) {
        for (let r = r1; r <= r2; r += 1) {
          for (let c = c1; c <= c2; c += 1) mergeAt.set(cellKey(r, c), m);
        }
      }
      if (r2 > maxR) maxR = r2;
      if (c2 > maxC) maxC = c2;
    }
    merges.sort((a, b) => a.r1 - b.r1 || a.c1 - b.c1);
    this.merges = merges;
    this.mergeAt = mergeAt;
    this.mergeAnchor = mergeAnchor;

    const rowCount = Number(sheet.rowCount);
    const colCount = Number(sheet.colCount);
    this.dataRows = Math.max(2, Number.isFinite(rowCount) ? rowCount : 0, maxR + 1);
    this.dataCols = Math.max(2, Number.isFinite(colCount) ? colCount : 0, maxC + 1);
    this._prepCache.set(sheet, {
      cells, mergeLen, maxR, maxC, dirty: false, merges, mergeAt, mergeAnchor,
    });
    this._rebuildMetrics();
  }

  // 外部改了行列/合并区等结构后调用；下一次 _prepareSheet 会重新扫描
  invalidateStructure() {
    if (this.sheet && this._prepCache) this._prepCache.delete(this.sheet);
  }

  // 编辑新增格时同步缓存边界，避免为一个新格重扫整表
  _noteCellBounds(r, c) {
    const cached = this.sheet && this._prepCache && this._prepCache.get(this.sheet);
    if (!cached) return;
    if (r > cached.maxR) cached.maxR = r;
    if (c > cached.maxC) cached.maxC = c;
  }

  // 删除格可能缩小数据边界，命中边界时让下次 prepare 重新扫描
  _noteCellRemoved(r, c) {
    const cached = this.sheet && this._prepCache && this._prepCache.get(this.sheet);
    if (!cached) return;
    if (r >= cached.maxR || c >= cached.maxC) cached.dirty = true;
  }

  _rebuildMetrics() {
    const nR = Math.max(1, this.dataRows);
    const nC = Math.max(1, this.dataCols);
    const colX = new Float64Array(nC + 1);
    for (let c = 0; c < nC; c += 1) colX[c + 1] = colX[c] + this._rawColW(c);
    const rowY = new Float64Array(nR + 1);
    for (let r = 0; r < nR; r += 1) rowY[r + 1] = rowY[r] + this._rawRowH(r);
    this.dataRows = nR;
    this.dataCols = nC;
    this.colX = colX;
    this.rowY = rowY;
    this.totalW = colX[nC];
    this.totalH = rowY[nR];
  }

  // ---------------------------------------------------------------- 冻结窗格
  // frozen 只存在于模型里，写文件时忽略（纯视图态）。
  // row/col 是「冻结的行数/列数」：frozen.row = 3 表示前 3 行固定。

  _frozenRows() {
    const f = this.sheet && this.sheet.frozen;
    const n = f ? Math.floor(Number(f.row)) : 0;
    return Number.isFinite(n) ? clamp(n, 0, this.dataRows) : 0;
  }

  _frozenCols() {
    const f = this.sheet && this.sheet.frozen;
    const n = f ? Math.floor(Number(f.col)) : 0;
    return Number.isFinite(n) ? clamp(n, 0, this.dataCols) : 0;
  }

  _originC() {
    const n = this._frozenCols();
    return n > 0 ? this._colStart(n) : 0;
  }

  _originR() {
    const n = this._frozenRows();
    return n > 0 ? this._rowStart(n) : 0;
  }

  getFrozen() {
    return { row: this._frozenRows(), col: this._frozenCols() };
  }

  // row/col 传冻结行数/列数；传 0 表示不冻。
  setFrozen(row, col) {
    if (!this.sheet) return false;
    const fr = clamp(Math.floor(Number(row) || 0), 0, this.dataRows);
    const fc = clamp(Math.floor(Number(col) || 0), 0, this.dataCols);
    const oldOR = this._originR();
    const oldOC = this._originC();
    if (fr || fc) this.sheet.frozen = { row: fr, col: fc };
    else delete this.sheet.frozen;
    // scrollX/Y 是相对冻结区的偏移，冻结边界变了要补偿，否则内容会跳一下。
    this.scrollY = Math.max(0, this.scrollY + oldOR - this._originR());
    this.scrollX = Math.max(0, this.scrollX + oldOC - this._originC());
    const max = this._maxScroll(this._view());
    this.scrollX = clamp(this.scrollX, 0, max.x);
    this.scrollY = clamp(this.scrollY, 0, max.y);
    this.redraw();
    this._positionTextarea();
    if (this.onStatus) {
      this.onStatus(fr || fc ? `已冻结 ${fr} 行 / ${fc} 列` : '已取消冻结');
    }
    return true;
  }

  // 屏幕坐标 -> sheet 内的绝对坐标（px，从 A 列/第 1 行的左上角算）。
  _sheetXFromView(view, x) {
    const fc = view.freezeCols;
    if (fc > 0 && x < view.bodyLeft) return (x - view.left) / this.zoom;
    return this.scrollX + (x - view.left) / this.zoom;
  }

  _sheetYFromView(view, y) {
    const fr = view.freezeRows;
    if (fr > 0 && y < view.bodyTop) return (y - view.top) / this.zoom;
    return this.scrollY + (y - view.top) / this.zoom;
  }

  _xOfCol(view, c) {
    const fc = view.freezeCols;
    const off = (fc > 0 && c < fc) ? 0 : this.scrollX;
    return view.left + (this._colStart(c) - off) * this.zoom;
  }

  _yOfRow(view, r) {
    const fr = view.freezeRows;
    const off = (fr > 0 && r < fr) ? 0 : this.scrollY;
    return view.top + (this._rowStart(r) - off) * this.zoom;
  }

  _rawColW(c) {
    const widths = this.sheet && this.sheet.colWidths;
    const w = widths ? Number(widths[c]) : NaN;
    return Number.isFinite(w) && w > 0 ? w : DEFAULT_COL_W;
  }

  _rawRowH(r) {
    const heights = this.sheet && this.sheet.rowHeights;
    const h = heights ? Number(heights[r]) : NaN;
    return Number.isFinite(h) && h > 0 ? h : DEFAULT_ROW_H;
  }

  _colW(c) {
    if (c >= 0 && c < this.dataCols) return this.colX[c + 1] - this.colX[c];
    return DEFAULT_COL_W;
  }

  _rowH(r) {
    if (r >= 0 && r < this.dataRows) return this.rowY[r + 1] - this.rowY[r];
    return DEFAULT_ROW_H;
  }

  _colStart(c) {
    if (c <= 0) return 0;
    if (c < this.dataCols) return this.colX[c];
    return this.totalW + (c - this.dataCols) * DEFAULT_COL_W;
  }

  _rowStart(r) {
    if (r <= 0) return 0;
    if (r < this.dataRows) return this.rowY[r];
    return this.totalH + (r - this.dataRows) * DEFAULT_ROW_H;
  }

  _colAt(x) {
    if (!(x > 0)) return 0;
    if (x >= this.totalW) {
      return this.dataCols + Math.floor((x - this.totalW) / DEFAULT_COL_W);
    }
    let lo = 0;
    let hi = this.dataCols - 1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      if (this.colX[mid + 1] <= x) lo = mid + 1;
      else if (this.colX[mid] > x) hi = mid - 1;
      else return mid;
    }
    return clamp(lo, 0, Math.max(0, this.dataCols - 1));
  }

  _rowAt(y) {
    if (!(y > 0)) return 0;
    if (y >= this.totalH) {
      return this.dataRows + Math.floor((y - this.totalH) / DEFAULT_ROW_H);
    }
    let lo = 0;
    let hi = this.dataRows - 1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      if (this.rowY[mid + 1] <= y) lo = mid + 1;
      else if (this.rowY[mid] > y) hi = mid - 1;
      else return mid;
    }
    return clamp(lo, 0, Math.max(0, this.dataRows - 1));
  }

  _syncCanvasSize() {
    let cssW = this.canvas.clientWidth || 0;
    let cssH = this.canvas.clientHeight || 0;
    const parent = this.canvas.parentElement;
    if ((!cssW || !cssH) && parent) {
      cssW = cssW || parent.clientWidth || 0;
      cssH = cssH || parent.clientHeight || 0;
    }
    if (!cssW) cssW = 800;
    if (!cssH) cssH = 600;
    this._cssW = cssW;
    this._cssH = cssH;
    const dpr = Math.min(3, Math.max(1,
      (typeof window !== 'undefined' && window.devicePixelRatio) || 1));
    this.dpr = dpr;
    const w = Math.round(cssW * dpr);
    const h = Math.round(cssH * dpr);
    if (this.canvas.width !== w) this.canvas.width = w;
    if (this.canvas.height !== h) this.canvas.height = h;
  }

  _view() {
    const cssW = this._cssW || this.canvas.clientWidth || 800;
    const cssH = this._cssH || this.canvas.clientHeight || 600;
    const z = this.zoom;
    const left = HEADER_W * z;
    const top = HEADER_H * z;
    const freezeCols = this._frozenCols();
    const freezeRows = this._frozenRows();
    const originC = freezeCols > 0 ? this._colStart(freezeCols) : 0;
    const originR = freezeRows > 0 ? this._rowStart(freezeRows) : 0;
    const bodyLeft = left + originC * z;
    const bodyTop = top + originR * z;
    return {
      cssW, cssH, left, top,
      w: Math.max(1, cssW - left),
      h: Math.max(1, cssH - top),
      freezeCols, freezeRows, originC, originR,
      bodyLeft, bodyTop,
      bodyW: Math.max(1, cssW - bodyLeft),
      bodyH: Math.max(1, cssH - bodyTop),
    };
  }

  _maxScroll(view) {
    const z = this.zoom;
    // scrollX/scrollY 是相对冻结区的偏移：0 表示冻结区后面第一行/列贴边。
    return {
      x: Math.max(0, this.totalW - view.originC - view.bodyW / z),
      y: Math.max(0, this.totalH - view.originR - view.bodyH / z),
    };
  }

  _clampScroll() {
    const view = this._view();
    const max = this._maxScroll(view);
    this.scrollX = clamp(this.scrollX, 0, max.x);
    this.scrollY = clamp(this.scrollY, 0, max.y);
  }

  _visibleCols(view) {
    const z = this.zoom;
    const base = view.originC + this.scrollX;
    const start = Math.max(view.freezeCols, this._colAt(base));
    const endBase = base + view.bodyW / z;
    let end = this._colAt(endBase) + 1;
    if (end <= start) end = start + 1;
    end = Math.min(end, start + 2000);
    return { start, end };
  }

  _visibleRows(view) {
    const z = this.zoom;
    const base = view.originR + this.scrollY;
    const start = Math.max(view.freezeRows, this._rowAt(base));
    const endBase = base + view.bodyH / z;
    let end = this._rowAt(endBase) + 1;
    if (end <= start) end = start + 1;
    end = Math.min(end, start + 2000);
    return { start, end };
  }

  _point(e) {
    const rect = this.canvas.getBoundingClientRect();
    return { x: e.clientX - rect.left, y: e.clientY - rect.top };
  }

  _cellAt(x, y) {
    const view = this._view();
    if (x < view.left || y < view.top) return null;
    return {
      r: this._rowAt(this._sheetYFromView(view, y)),
      c: this._colAt(this._sheetXFromView(view, x)),
    };
  }

  _cell(r, c) {
    return (this.sheet && this.sheet.cells && this.sheet.cells[cellKey(r, c)]) || null;
  }

  _style(id) {
    if (Array.isArray(this.wb && this.wb.styles)) {
      const st = this.wb.styles[id];
      if (st) return st;
    }
    return DEFAULT_STYLE;
  }

  _font(style, z) {
    const f = (style && style.font) || DEFAULT_STYLE.font;
    const pt = f.size > 0 ? f.size : 11;
    return fontSpecToCss({
      family: f.family || 'Calibri',
      size: pt * (96 / 72) * z,
      bold: !!f.bold,
      italic: !!f.italic,
    });
  }

  _rectOf(view, r1, c1, r2, c2) {
    const z = this.zoom;
    const x0 = this._colStart(c1);
    const x1 = this._colStart(c2) + this._colW(c2);
    const y0 = this._rowStart(r1);
    const y1 = this._rowStart(r2) + this._rowH(r2);
    return {
      x: this._xOfCol(view, c1),
      y: this._yOfRow(view, r1),
      w: Math.max(0, (x1 - x0) * z),
      h: Math.max(0, (y1 - y0) * z),
    };
  }

  // ---------------------------------------------------------------- 绘制

  redraw() {
    if (!this.ctx) return;
    this._syncCanvasSize();
    const view = this._view();
    const ctx = this.ctx;
    ctx.setTransform(this.dpr, 0, 0, this.dpr, 0, 0);
    ctx.clearRect(0, 0, view.cssW, view.cssH);
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, view.cssW, view.cssH);

    if (!this.sheet) {
      this._drawHeaders(ctx, view, { start: 0, end: 0 }, { start: 0, end: 0 });
      return;
    }

    this._clampScroll();
    const z = this.zoom;
    const bodyCs = this._visibleCols(view);
    const bodyRs = this._visibleRows(view);
    const fzR = view.freezeRows;
    const fzC = view.freezeCols;
    const fzREnd = fzR > 0
      ? Math.min(fzR, this._rowAt((view.cssH - view.top) / z) + 1)
      : 0;
    const fzCEnd = fzC > 0
      ? Math.min(fzC, this._colAt((view.cssW - view.left) / z) + 1)
      : 0;

    // 4 个窗格：滚动区、冻结行、冻结列、冻结角。先画滚动区，再把冻结区盖上去。
    const panes = [{
      rs: bodyRs, cs: bodyCs,
      clip: { x: view.bodyLeft, y: view.bodyTop, w: view.bodyW, h: view.bodyH },
    }];
    if (fzR > 0) {
      panes.push({
        rs: { start: 0, end: fzREnd }, cs: bodyCs,
        clip: { x: view.bodyLeft, y: view.top, w: view.bodyW, h: view.originR * z },
      });
    }
    if (fzC > 0) {
      panes.push({
        rs: bodyRs, cs: { start: 0, end: fzCEnd },
        clip: { x: view.left, y: view.bodyTop, w: view.originC * z, h: view.bodyH },
      });
    }
    if (fzR > 0 && fzC > 0) {
      panes.push({
        rs: { start: 0, end: fzREnd }, cs: { start: 0, end: fzCEnd },
        clip: { x: view.left, y: view.top, w: view.originC * z, h: view.originR * z },
      });
    }
    for (const pane of panes) this._drawPane(ctx, view, pane);

    // 选区 / 编辑态：只盖在表格区域上，不压表头。
    ctx.save();
    ctx.beginPath();
    ctx.rect(view.left, view.top, view.w, view.h);
    ctx.clip();
    this._drawSelection(ctx, view);
    if (this.editing) this._drawEditing(ctx, view);
    ctx.restore();

    this._drawHeaders(ctx, view, bodyCs, bodyRs);
    this._drawScrollbars(ctx, view);
    this._positionTextarea();
  }

  _drawPane(ctx, view, pane) {
    const { rs, cs, clip } = pane;
    if (!clip || clip.w <= 0 || clip.h <= 0) return;
    if (rs.start >= rs.end || cs.start >= cs.end) return;
    const cells = this.sheet.cells || {};
    const z = this.zoom;
    ctx.save();
    ctx.beginPath();
    ctx.rect(clip.x, clip.y, clip.w, clip.h);
    ctx.clip();
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(clip.x, clip.y, clip.w, clip.h);

    // 1) 普通单元格背景
    for (let r = rs.start; r < rs.end; r += 1) {
      for (let c = cs.start; c < cs.end; c += 1) {
        const key = cellKey(r, c);
        if (this.mergeAt.has(key)) continue;
        const cell = cells[key];
        if (!cell) continue;
        const st = this._style(cell.s);
        if (!st || !st.fill) continue;
        const rect = this._rectOf(view, r, c, r, c);
        ctx.fillStyle = cssColor(st.fill, '#ffffff');
        ctx.fillRect(rect.x, rect.y, rect.w, rect.h);
      }
    }

    // 2) 网格线
    this._drawGrid(ctx, view, cs, rs, clip);

    // 3) 合并区（锚点在本窗格内的）
    const visibleMerges = [];
    for (const m of this.merges) {
      if (m.r1 < rs.start || m.r1 >= rs.end || m.c1 < cs.start || m.c1 >= cs.end) continue;
      visibleMerges.push(m);
      const cell = cells[cellKey(m.r1, m.c1)];
      const st = this._style(cell ? cell.s : null);
      const rect = this._rectOf(view, m.r1, m.c1, m.r2, m.c2);
      ctx.fillStyle = cssColor(st && st.fill, '#ffffff');
      ctx.fillRect(rect.x, rect.y, rect.w, rect.h);
    }

    // 4) 文本
    for (let r = rs.start; r < rs.end; r += 1) {
      for (let c = cs.start; c < cs.end; c += 1) {
        const key = cellKey(r, c);
        if (this.mergeAt.has(key)) continue;
        const cell = cells[key];
        if (!cell) continue;
        const st = this._style(cell.s);
        const rect = this._rectOf(view, r, c, r, c);
        this._drawCellText(ctx, cell, st, rect.x, rect.y, rect.w, rect.h, z);
      }
    }
    for (const m of visibleMerges) {
      const cell = cells[cellKey(m.r1, m.c1)];
      if (!cell) continue;
      const st = this._style(cell.s);
      const rect = this._rectOf(view, m.r1, m.c1, m.r2, m.c2);
      this._drawCellText(ctx, cell, st, rect.x, rect.y, rect.w, rect.h, z);
    }

    // 5) 自定义边框
    for (let r = rs.start; r < rs.end; r += 1) {
      for (let c = cs.start; c < cs.end; c += 1) {
        const key = cellKey(r, c);
        if (this.mergeAt.has(key)) continue;
        const cell = cells[key];
        if (!cell) continue;
        const st = this._style(cell.s);
        if (!st || (!st.border && !st.borders)) continue;
        const rect = this._rectOf(view, r, c, r, c);
        this._drawBorder(ctx, st, rect.x, rect.y, rect.w, rect.h, z);
      }
    }
    for (const m of visibleMerges) {
      const cell = cells[cellKey(m.r1, m.c1)];
      if (!cell) continue;
      const st = this._style(cell.s);
      if (!st || (!st.border && !st.borders)) continue;
      const rect = this._rectOf(view, m.r1, m.c1, m.r2, m.c2);
      this._drawBorder(ctx, st, rect.x, rect.y, rect.w, rect.h, z);
    }
    ctx.restore();
  }

  _drawGrid(ctx, view, cs, rs, clip) {
    const z = this.zoom;
    const x0 = clip ? clip.x : view.left;
    const y0 = clip ? clip.y : view.top;
    const w = clip ? clip.w : view.w;
    const h = clip ? clip.h : view.h;
    ctx.save();
    ctx.fillStyle = '#e5e9ef';
    for (let c = cs.start; c <= cs.end; c += 1) {
      const sx = this._xOfCol(view, c);
      if (sx < x0 - 1 || sx > x0 + w + 1) continue;
      ctx.fillRect(Math.round(sx), y0, 1, h);
    }
    for (let r = rs.start; r <= rs.end; r += 1) {
      const sy = this._yOfRow(view, r);
      if (sy < y0 - 1 || sy > y0 + h + 1) continue;
      ctx.fillRect(x0, Math.round(sy), w, 1);
    }
    ctx.restore();
  }

  _drawCellText(ctx, cell, style, x, y, w, h, z, textOverride) {
    const text = textOverride != null ? String(textOverride) : formatCellText(cell, style);
    if (!text) return;
    const st = style || DEFAULT_STYLE;
    const font = st.font || DEFAULT_STYLE.font;
    const size = (font.size > 0 ? font.size : 11) * (96 / 72) * z;
    const align = (st.align && st.align.h) || ((cell && cell.t === 'n') ? 'right' : 'left');
    const valign = (st.align && st.align.v) || 'middle';
    const pad = 4 * z;

    ctx.save();
    ctx.beginPath();
    ctx.rect(x, y, w, h);
    ctx.clip();
    ctx.font = this._font(st, z);
    ctx.fillStyle = cssColor(font.color, '#1F2430');

    let tx;
    let textAlign;
    if (align === 'center') { tx = x + w / 2; textAlign = 'center'; }
    else if (align === 'right') { tx = x + w - pad; textAlign = 'right'; }
    else { tx = x + pad; textAlign = 'left'; }
    ctx.textAlign = textAlign;

    let ty;
    let baseline;
    if (valign === 'top') { ty = y + pad; baseline = 'top'; }
    else if (valign === 'bottom') { ty = y + h - pad; baseline = 'bottom'; }
    else { ty = y + h / 2; baseline = 'middle'; }
    ctx.textBaseline = baseline;
    ctx.fillText(text, tx, ty);

    if (font.underline) {
      const tw = ctx.measureText(text).width;
      const ux0 = textAlign === 'center' ? tx - tw / 2 : textAlign === 'right' ? tx - tw : tx;
      const uy = baseline === 'top' ? ty + size : baseline === 'bottom' ? ty + 2 : ty + size * 0.42;
      ctx.strokeStyle = ctx.fillStyle;
      ctx.lineWidth = Math.max(1, z);
      ctx.beginPath();
      ctx.moveTo(ux0, uy);
      ctx.lineTo(ux0 + tw, uy);
      ctx.stroke();
    }
    ctx.restore();
  }

  _drawBorder(ctx, style, x, y, w, h, z) {
    const b = style && (style.border || style.borders);
    if (!b) return;
    ctx.save();
    for (const side of ['top', 'right', 'bottom', 'left']) {
      let spec = b[side];
      if (spec == null) spec = b.all;
      if (spec == null || spec === false) continue;
      if (spec === true) spec = { color: '9AA6B2', width: 1 };
      const color = typeof spec === 'string' ? spec : spec.color;
      const base = (typeof spec === 'object' && spec.width) || 1;
      const lw = Math.max(0.75, base * Math.max(0.75, z));
      ctx.strokeStyle = cssColor(color, '#9AA6B2');
      ctx.lineWidth = lw;
      const inset = lw / 2;
      ctx.beginPath();
      if (side === 'top') { ctx.moveTo(x, y + inset); ctx.lineTo(x + w, y + inset); }
      else if (side === 'bottom') { ctx.moveTo(x, y + h - inset); ctx.lineTo(x + w, y + h - inset); }
      else if (side === 'left') { ctx.moveTo(x + inset, y); ctx.lineTo(x + inset, y + h); }
      else { ctx.moveTo(x + w - inset, y); ctx.lineTo(x + w - inset, y + h); }
      ctx.stroke();
    }
    ctx.restore();
  }

  _activeBlock() {
    const m = this.mergeAt.get(cellKey(this.anchor.r, this.anchor.c));
    if (m) return { r1: m.r1, c1: m.c1, r2: m.r2, c2: m.c2 };
    return { r1: this.anchor.r, c1: this.anchor.c, r2: this.anchor.r, c2: this.anchor.c };
  }

  _drawSelection(ctx, view) {
    const sel = this.getSelection();
    const rect = this._rectOf(view, sel.r1, sel.c1, sel.r2, sel.c2);
    if (rect.w <= 0 || rect.h <= 0) return;
    ctx.save();
    ctx.fillStyle = 'rgba(37, 99, 235, 0.13)';
    ctx.fillRect(rect.x, rect.y, rect.w, rect.h);
    ctx.strokeStyle = '#2563eb';
    ctx.lineWidth = 1.25;
    ctx.strokeRect(rect.x + 0.5, rect.y + 0.5, Math.max(0, rect.w - 1), Math.max(0, rect.h - 1));

    const b = this._activeBlock();
    const ar = this._rectOf(view, b.r1, b.c1, b.r2, b.c2);
    ctx.strokeStyle = '#1a73e8';
    ctx.lineWidth = 2;
    ctx.strokeRect(ar.x + 1, ar.y + 1, Math.max(0, ar.w - 2), Math.max(0, ar.h - 2));
    ctx.restore();
  }

  _drawEditing(ctx, view) {
    const e = this.editing;
    const m = this.mergeAt.get(cellKey(e.r, e.c));
    const r1 = m ? m.r1 : e.r;
    const c1 = m ? m.c1 : e.c;
    const r2 = m ? m.r2 : e.r;
    const c2 = m ? m.c2 : e.c;
    const rect = this._rectOf(view, r1, c1, r2, c2);
    const cell = this._cell(e.r, e.c);
    const st = this._style(cell ? cell.s : null);
    ctx.save();
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(rect.x, rect.y, rect.w, rect.h);
    ctx.strokeStyle = '#1a73e8';
    ctx.lineWidth = 2;
    ctx.strokeRect(rect.x + 1, rect.y + 1, Math.max(0, rect.w - 2), Math.max(0, rect.h - 2));

    let text = this.ta ? (this.ta.value || '') : '';
    if (this.composing && this.preedit && text.indexOf(this.preedit) < 0) text += this.preedit;
    this._drawCellText(ctx, cell, st, rect.x, rect.y, rect.w, rect.h, this.zoom, text);

    // 编辑光标：静态蓝线，跟文字对齐方式走
    const font = st.font || DEFAULT_STYLE.font;
    const size = (font.size > 0 ? font.size : 11) * (96 / 72) * this.zoom;
    const align = (st.align && st.align.h) || ((cell && cell.t === 'n') ? 'right' : 'left');
    const pad = 4 * this.zoom;
    ctx.save();
    ctx.beginPath();
    ctx.rect(rect.x, rect.y, rect.w, rect.h);
    ctx.clip();
    ctx.font = this._font(st, this.zoom);
    const tw = text ? ctx.measureText(text).width : 0;
    let cx = align === 'center'
      ? rect.x + rect.w / 2 + tw / 2
      : align === 'right' ? rect.x + rect.w - pad : rect.x + pad + tw;
    cx = Math.max(rect.x + 2, Math.min(rect.x + rect.w - 2, cx));
    ctx.strokeStyle = '#1a73e8';
    ctx.lineWidth = Math.max(1, this.zoom);
    ctx.beginPath();
    ctx.moveTo(cx, rect.y + 4 * this.zoom);
    ctx.lineTo(cx, rect.y + rect.h - 4 * this.zoom);
    ctx.stroke();
    ctx.restore();
    ctx.restore();
  }

  _headerColRanges(view, cs) {
    const out = [];
    if (view.freezeCols > 0) {
      const end = Math.min(view.freezeCols, this._colAt((view.cssW - view.left) / this.zoom) + 1);
      if (end > 0) out.push({ start: 0, end });
    }
    const start = Math.max(cs.start, view.freezeCols);
    if (cs.end > start) out.push({ start, end: cs.end });
    return out;
  }

  _headerRowRanges(view, rs) {
    const out = [];
    if (view.freezeRows > 0) {
      const end = Math.min(view.freezeRows, this._rowAt((view.cssH - view.top) / this.zoom) + 1);
      if (end > 0) out.push({ start: 0, end });
    }
    const start = Math.max(rs.start, view.freezeRows);
    if (rs.end > start) out.push({ start, end: rs.end });
    return out;
  }

  _drawHeaders(ctx, view, cs, rs) {
    const z = this.zoom;
    const left = view.left;
    const top = view.top;
    const cols = cs || { start: 0, end: 0 };
    const rows = rs || { start: 0, end: 0 };
    const sel = this.sheet ? this.getSelection() : null;
    const colRanges = this._headerColRanges(view, cols);
    const rowRanges = this._headerRowRanges(view, rows);

    ctx.save();
    ctx.fillStyle = '#f5f7fa';
    ctx.fillRect(0, 0, left, top);
    ctx.fillRect(left, 0, Math.max(0, view.cssW - left), top);
    ctx.fillRect(0, top, left, Math.max(0, view.cssH - top));

    if (sel) {
      ctx.fillStyle = '#e8f0fe';
      for (const rg of colRanges) {
        for (let c = rg.start; c < rg.end; c += 1) {
          if (c < sel.c1 || c > sel.c2) continue;
          const x = this._xOfCol(view, c);
          const w = this._colW(c) * z;
          if (x + w < left || x > view.cssW) continue;
          ctx.save();
          ctx.beginPath();
          ctx.rect(left, 0, Math.max(0, view.cssW - left), top);
          ctx.clip();
          ctx.fillRect(x, 0, w, top);
          ctx.restore();
        }
      }
      for (const rg of rowRanges) {
        for (let r = rg.start; r < rg.end; r += 1) {
          if (r < sel.r1 || r > sel.r2) continue;
          const y = this._yOfRow(view, r);
          const h = this._rowH(r) * z;
          if (y + h < top || y > view.cssH) continue;
          ctx.save();
          ctx.beginPath();
          ctx.rect(0, top, left, Math.max(0, view.cssH - top));
          ctx.clip();
          ctx.fillRect(0, y, left, h);
          ctx.restore();
        }
      }
    }

    ctx.save();
    ctx.fillStyle = '#e3e8ef';
    for (const rg of colRanges) {
      for (let c = rg.start; c <= rg.end; c += 1) {
        const x = this._xOfCol(view, c);
        if (x < left - 1 || x > view.cssW) continue;
        ctx.fillRect(Math.round(x), 0, 1, top);
      }
    }
    for (const rg of rowRanges) {
      for (let r = rg.start; r <= rg.end; r += 1) {
        const y = this._yOfRow(view, r);
        if (y < top - 1 || y > view.cssH) continue;
        ctx.fillRect(0, Math.round(y), left, 1);
      }
    }
    ctx.restore();

    ctx.fillStyle = '#d9dee5';
    ctx.fillRect(left, Math.max(0, top - 1), Math.max(0, view.cssW - left), 1);
    ctx.fillRect(Math.max(0, left - 1), top, 1, Math.max(0, view.cssH - top));
    // 冻结边界画一条更深的线，明确哪几行/列被钉住。
    if (view.freezeCols > 0) {
      ctx.fillStyle = '#b9c2ce';
      ctx.fillRect(Math.round(view.bodyLeft) - 1, top, 2, Math.max(0, view.cssH - top));
    }
    if (view.freezeRows > 0) {
      ctx.fillStyle = '#b9c2ce';
      ctx.fillRect(left, Math.round(view.bodyTop) - 1, Math.max(0, view.cssW - left), 2);
    }

    const fontSize = Math.max(9, Math.round(12 * z));
    ctx.font = `${fontSize}px "Segoe UI", "Microsoft YaHei", sans-serif`;
    ctx.fillStyle = '#5c6673';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.save();
    ctx.beginPath();
    ctx.rect(left, 0, Math.max(0, view.cssW - left), top);
    ctx.clip();
    for (const rg of colRanges) {
      for (let c = rg.start; c < rg.end; c += 1) {
        const x = this._xOfCol(view, c);
        const w = this._colW(c) * z;
        if (x + w < left || x > view.cssW) continue;
        ctx.fillText(colName(c), x + w / 2, top / 2);
      }
    }
    ctx.restore();

    ctx.save();
    ctx.beginPath();
    ctx.rect(0, top, left, Math.max(0, view.cssH - top));
    ctx.clip();
    ctx.textAlign = 'right';
    for (const rg of rowRanges) {
      for (let r = rg.start; r < rg.end; r += 1) {
        const y = this._yOfRow(view, r);
        const h = this._rowH(r) * z;
        if (y + h < top || y > view.cssH) continue;
        ctx.fillText(String(r + 1), left - 8 * z, y + h / 2);
      }
    }
    ctx.restore();
    ctx.restore();
  }

  _computeScrollbars(view) {
    if (!this.sheet) return null;
    const max = this._maxScroll(view);
    const z = this.zoom;
    const needV = max.y > 0.5;
    const needH = max.x > 0.5;
    if (!needV && !needH) return null;
    const vT = view.cssH - view.bodyTop - (needH ? SCROLLBAR : 0);
    const hT = view.cssW - view.bodyLeft - (needV ? SCROLLBAR : 0);
    let v = null;
    let h = null;
    if (needV && vT > 20) {
      const span = this.totalH - view.originR;
      const ratio = span > 0 ? (view.bodyH / z) / span : 1;
      const thumbH = Math.max(28, Math.min(vT, vT * ratio));
      const travel = Math.max(1, vT - thumbH);
      const y = view.bodyTop + (max.y > 0 ? (this.scrollY / max.y) * travel : 0);
      v = {
        x: view.cssW - SCROLLBAR + 2, y, w: SCROLLBAR - 4, h: thumbH,
        trackX: view.cssW - SCROLLBAR, trackY: view.bodyTop, trackW: SCROLLBAR, trackH: vT,
        max: max.y, travel,
      };
    }
    if (needH && hT > 20) {
      const span = this.totalW - view.originC;
      const ratio = span > 0 ? (view.bodyW / z) / span : 1;
      const thumbW = Math.max(28, Math.min(hT, hT * ratio));
      const travel = Math.max(1, hT - thumbW);
      const x = view.bodyLeft + (max.x > 0 ? (this.scrollX / max.x) * travel : 0);
      h = {
        x, y: view.cssH - SCROLLBAR + 2, w: thumbW, h: SCROLLBAR - 4,
        trackX: view.bodyLeft, trackY: view.cssH - SCROLLBAR, trackW: hT, trackH: SCROLLBAR,
        max: max.x, travel,
      };
    }
    return { v, h };
  }

  _drawScrollbars(ctx, view) {
    const sb = this._computeScrollbars(view);
    this._sb = sb;
    if (!sb) return;
    ctx.save();
    for (const r of [sb.v, sb.h]) {
      if (!r) continue;
      ctx.fillStyle = 'rgba(0, 0, 0, 0.035)';
      ctx.fillRect(r.trackX, r.trackY, r.trackW, r.trackH);
      ctx.fillStyle = '#c4cad3';
      ctx.fillRect(r.x, r.y, r.w, r.h);
    }
    ctx.restore();
  }

  _scrollbarHit(x, y) {
    const sb = this._sb || this._computeScrollbars(this._view());
    if (!sb) return null;
    if (sb.v && x >= sb.v.trackX && x <= sb.v.trackX + sb.v.trackW
      && y >= sb.v.trackY && y <= sb.v.trackY + sb.v.trackH) {
      return { axis: 'y', rect: sb.v };
    }
    if (sb.h && y >= sb.h.trackY && y <= sb.h.trackY + sb.h.trackH
      && x >= sb.h.trackX && x <= sb.h.trackX + sb.h.trackW) {
      return { axis: 'x', rect: sb.h };
    }
    return null;
  }

  _startScrollDrag(hit, clientX, clientY) {
    const axis = hit.axis;
    const r = hit.rect;
    const pos = axis === 'y' ? clientY : clientX;
    const thumbStart = axis === 'y' ? r.y : r.x;
    const thumbSize = axis === 'y' ? r.h : r.w;
    const trackStart = axis === 'y' ? r.trackY : r.trackX;
    let startScroll = axis === 'y' ? this.scrollY : this.scrollX;
    if (pos < thumbStart || pos > thumbStart + thumbSize) {
      const frac = clamp((pos - trackStart - thumbSize / 2) / Math.max(1, r.travel), 0, 1);
      startScroll = frac * r.max;
      if (axis === 'y') this.scrollY = startScroll;
      else this.scrollX = startScroll;
      this._clampScroll();
      startScroll = axis === 'y' ? this.scrollY : this.scrollX;
    }
    this.scrollDrag = {
      axis, startClient: pos, startScroll, travel: r.travel, max: r.max,
    };
    this.redraw();
  }

  // ---------------------------------------------------------------- 选择

  getSelection() {
    const r1 = Math.min(this.anchor.r, this.focus.r);
    const r2 = Math.max(this.anchor.r, this.focus.r);
    const c1 = Math.min(this.anchor.c, this.focus.c);
    const c2 = Math.max(this.anchor.c, this.focus.c);
    const single = r1 === r2 && c1 === c2;
    return {
      r1, c1, r2, c2,
      active: { r: this.anchor.r, c: this.anchor.c },
      ref: single ? formatRef(this.anchor.r, this.anchor.c) : `${formatRef(r1, c1)}:${formatRef(r2, c2)}`,
    };
  }

  _emitSelect() {
    if (!this.onSelect) return;
    const cell = this._cell(this.anchor.r, this.anchor.c);
    try {
      this.onSelect({
        sel: this.getSelection(),
        active: { r: this.anchor.r, c: this.anchor.c },
        cell: cell || null,
        style: this._style(cell ? cell.s : null),
        raw: this._rawText(cell),
        sheet: this.sheet,
        sheetId: this.sheetId,
      });
    } catch { /* 调用方自己炸去 */ }
  }

  _emitEdit(active) {
    if (!this.onEdit) return;
    const text = this.editing ? (this.editing.text || '') : '';
    try { this.onEdit(!!active, text); } catch { /* ignore */ }
  }

  _afterSelect() {
    if (!this.editing && this.ta) this.ta.value = '';
    this._emitSelect();
    this.redraw();
  }

  _lastVisibleRow() {
    const view = this._view();
    return this._rowAt(view.originR + this.scrollY + view.bodyH / this.zoom);
  }

  _lastVisibleCol() {
    const view = this._view();
    return this._colAt(view.originC + this.scrollX + view.bodyW / this.zoom);
  }

  _ensureVisible(r, c) {
    const view = this._view();
    const z = this.zoom;
    const fc = view.freezeCols;
    const fr = view.freezeRows;
    if (c >= fc) {
      const x1 = this._colStart(c);
      const x2 = x1 + this._colW(c);
      const vw = view.bodyW / z;
      const start = view.originC + this.scrollX;
      if (x1 < start) this.scrollX = Math.max(0, x1 - view.originC);
      else if (x2 > start + vw) this.scrollX = Math.max(0, x2 - view.originC - vw);
    }
    if (r >= fr) {
      const y1 = this._rowStart(r);
      const y2 = y1 + this._rowH(r);
      const vh = view.bodyH / z;
      const start = view.originR + this.scrollY;
      if (y1 < start) this.scrollY = Math.max(0, y1 - view.originR);
      else if (y2 > start + vh) this.scrollY = Math.max(0, y2 - view.originR - vh);
    }
    this._clampScroll();
  }

  _move(dr, dc, extend) {
    if (!this.sheet) return;
    const r = this.focus.r;
    const c = this.focus.c;
    const maxR = Math.max(0, this.dataRows - 1, this._lastVisibleRow());
    const maxC = Math.max(0, this.dataCols - 1, this._lastVisibleCol());
    let nr = clamp(r + dr, 0, maxR);
    let nc = clamp(c + dc, 0, maxC);
    const m = this.mergeAt.get(cellKey(r, c));
    if (m) {
      if (dc > 0) nc = Math.max(nc, m.c2 + 1);
      else if (dc < 0) nc = Math.min(nc, m.c1 - 1);
      if (dr > 0) nr = Math.max(nr, m.r2 + 1);
      else if (dr < 0) nr = Math.min(nr, m.r1 - 1);
    }
    nr = clamp(nr, 0, maxR);
    nc = clamp(nc, 0, maxC);
    this.focus = { r: nr, c: nc };
    if (!extend) this.anchor = { r: nr, c: nc };
    this._ensureVisible(nr, nc);
    this._afterSelect();
  }

  // Ctrl+方向键：跳到当前列/行的第一个或最后一个非空格。
  _firstNonEmptyRow(c) {
    if (!this.sheet) return null;
    for (let r = 0; r < this.dataRows; r += 1) {
      if (this._rawText(this._cell(r, c)) !== '') return r;
    }
    return null;
  }

  _lastNonEmptyRow(c) {
    if (!this.sheet) return null;
    for (let r = this.dataRows - 1; r >= 0; r -= 1) {
      if (this._rawText(this._cell(r, c)) !== '') return r;
    }
    return null;
  }

  _firstNonEmptyCol(r) {
    if (!this.sheet) return null;
    for (let c = 0; c < this.dataCols; c += 1) {
      if (this._rawText(this._cell(r, c)) !== '') return c;
    }
    return null;
  }

  _lastNonEmptyCol(r) {
    if (!this.sheet) return null;
    for (let c = this.dataCols - 1; c >= 0; c -= 1) {
      if (this._rawText(this._cell(r, c)) !== '') return c;
    }
    return null;
  }

  _ctrlMove(key, extend) {
    if (!this.sheet) return;
    const k = String(key || '').toLowerCase();
    let r = this.focus.r;
    let c = this.focus.c;
    if (k === 'arrowdown') {
      const v = this._lastNonEmptyRow(c);
      if (v != null) r = v;
    } else if (k === 'arrowup') {
      const v = this._firstNonEmptyRow(c);
      if (v != null) r = v;
    } else if (k === 'arrowright') {
      const v = this._lastNonEmptyCol(r);
      if (v != null) c = v;
    } else if (k === 'arrowleft') {
      const v = this._firstNonEmptyCol(r);
      if (v != null) c = v;
    } else {
      return;
    }
    r = clamp(r, 0, Math.max(0, this.dataRows - 1));
    c = clamp(c, 0, Math.max(0, this.dataCols - 1));
    this.focus = { r, c };
    if (!extend) this.anchor = { r, c };
    this._ensureVisible(r, c);
    this._afterSelect();
  }

  _selectFromPoint(r, c, extend, dragging) {
    if (!extend) {
      const m = this.mergeAt.get(cellKey(r, c));
      if (m) {
        this.anchor = { r: m.r1, c: m.c1 };
        this.focus = dragging ? { r, c } : { r: m.r2, c: m.c2 };
      } else {
        this.anchor = { r, c };
        this.focus = { r, c };
      }
    } else {
      this.focus = { r, c };
    }
  }

  // ---------------------------------------------------------------- 鼠标

  _onMouseDown(e) {
    if (e.button !== 0 || !this.sheet) return;
    if (this.editing) {
      if (this.composing) {
        // IME 组字中：ta.value 里还是拼音，不能立刻 commitEdit（会存成拼音）。
        // 先把点击位置挂起，等 compositionend 拿到最终汉字后再提交并移动。
        this._pendingMove = { x: e.clientX, y: e.clientY, shiftKey: !!e.shiftKey };
        return;
      }
      this.commitEdit(null);
    }
    this._handleMouseAt(e.clientX, e.clientY, !!e.shiftKey, e);
  }

  // 把一次点击落到选择/滚动上；compositionend 后的 pendingMove 也走这里。
  _handleMouseAt(clientX, clientY, shiftKey, e) {
    if (!this.sheet) return;
    const p = this._point({ clientX, clientY });
    const sb = this._scrollbarHit(p.x, p.y);
    if (sb) {
      if (e && e.preventDefault) e.preventDefault();
      this._startScrollDrag(sb, clientX, clientY);
      return;
    }
    const view = this._view();
    if (p.y < view.top) {
      if (p.x < view.left) {
        this.anchor = { r: 0, c: 0 };
        this.focus = { r: Math.max(0, this.dataRows - 1), c: Math.max(0, this.dataCols - 1) };
      } else {
        const c = this._colAt(this._sheetXFromView(view, p.x));
        this.anchor = { r: 0, c };
        this.focus = { r: Math.max(0, this.dataRows - 1), c };
      }
      this._afterSelect();
      this.ta.focus({ preventScroll: true });
      if (e && e.preventDefault) e.preventDefault();
      return;
    }
    if (p.x < view.left) {
      const r = this._rowAt(this._sheetYFromView(view, p.y));
      this.anchor = { r, c: 0 };
      this.focus = { r, c: Math.max(0, this.dataCols - 1) };
      this._afterSelect();
      this.ta.focus({ preventScroll: true });
      if (e && e.preventDefault) e.preventDefault();
      return;
    }
    const cell = this._cellAt(p.x, p.y);
    if (!cell) return;
    this._selectFromPoint(cell.r, cell.c, shiftKey, false);
    this.dragging = true;
    this.ta.focus({ preventScroll: true });
    this._afterSelect();
    if (e && e.preventDefault) e.preventDefault();
  }

  _onDblClick(e) {
    if (!this.sheet) return;
    const p = this._point(e);
    const view = this._view();
    // 列头区域：双击列右边界 -> 按内容自适应列宽
    if (p.y >= 0 && p.y <= view.top && p.x >= view.left && p.x <= view.cssW) {
      const z = this.zoom;
      const x = this._sheetXFromView(view, p.x);
      const c = this._colAt(x);
      const edge = this._colStart(c) + this._colW(c);
      if (Math.abs(x - edge) * z <= 6) {
        e.preventDefault();
        this.autoFitColumn(c);
      }
      return;
    }
    if (p.x < view.left || p.y < view.top || p.x > view.cssW || p.y > view.cssH) return;
    const cell = this._cellAt(p.x, p.y);
    if (!cell) return;
    if (this.editing) this.commitEdit(null);
    const m = this.mergeAt.get(cellKey(cell.r, cell.c));
    const r = m ? m.r1 : cell.r;
    const c = m ? m.c1 : cell.c;
    this.anchor = { r, c };
    this.focus = { r, c };
    this.startEdit(false);
    e.preventDefault();
  }

  _onMouseMove(e) {
    if (this.scrollDrag) {
      const d = this.scrollDrag;
      const pos = d.axis === 'y' ? e.clientY : e.clientX;
      const delta = pos - d.startClient;
      const s = d.startScroll + (d.travel > 0 ? (delta / d.travel) * d.max : 0);
      if (d.axis === 'y') this.scrollY = s;
      else this.scrollX = s;
      this._clampScroll();
      this.redraw();
      return;
    }
    if (!this.dragging || !this.sheet) return;
    const p = this._point(e);
    const view = this._view();
    const z = this.zoom;
    const vx = clamp(p.x, view.left, view.cssW);
    const vy = clamp(p.y, view.top, view.cssH);
    const bx = this._sheetXFromView(view, vx);
    const by = this._sheetYFromView(view, vy);
    this.focus = { r: this._rowAt(by), c: this._colAt(bx) };
    this._afterSelect();
  }

  _onMouseUp() {
    this.dragging = false;
    this.scrollDrag = null;
  }

  _onWheel(e) {
    if (!this.sheet) return;
    e.preventDefault();
    const view = this._view();
    const z = this.zoom;
    const unit = e.deltaMode === 1 ? 16 : (e.deltaMode === 2 ? view.h : 1);
    let dx = (e.deltaX || 0) * unit;
    let dy = (e.deltaY || 0) * unit;
    if (e.shiftKey && !dx) { dx = dy; dy = 0; }
    const max = this._maxScroll(view);
    this.scrollX = clamp(this.scrollX + dx / z, 0, max.x);
    this.scrollY = clamp(this.scrollY + dy / z, 0, max.y);
    this.redraw();
  }

  // ---------------------------------------------------------------- 键盘 / IME

  _onKeyDown(e) {
    if (!e || e.isComposing || e.keyCode === 229) return;
    if (this.editing) {
      if (e.key === 'Escape') { e.preventDefault(); this.cancelEdit(); return; }
      if (e.key === 'Enter') {
        e.preventDefault();
        this.commitEdit(e.shiftKey ? 'up' : 'down');
        return;
      }
      if (e.key === 'Tab') {
        e.preventDefault();
        this.commitEdit(e.shiftKey ? 'left' : 'right');
        return;
      }
      return; // 其余按键交给 textarea 原生处理（含 IME）
    }
    if (this.composing) return;
    if (e.ctrlKey || e.metaKey) {
      const k = String(e.key || '').toLowerCase();
      if (!e.altKey && k === 'z' && !e.shiftKey) { e.preventDefault(); this.undo(); return; }
      if (!e.altKey && ((k === 'z' && e.shiftKey) || k === 'y')) { e.preventDefault(); this.redo(); return; }
      if (!e.altKey && k === 'c') { e.preventDefault(); this.copySelection(); return; }
      if (!e.altKey && k === 'x') { e.preventDefault(); this.cutSelection(); return; }
      if (!e.altKey && k === 'v') {
        // 有读权限才接管；否则放行原生粘贴（window 上的 paste 监听会处理）
        if (this.canReadClipboard()) { e.preventDefault(); this.pasteFromClipboard(); }
        return;
      }
      if (!e.altKey && (k === 'arrowdown' || k === 'arrowup' || k === 'arrowleft' || k === 'arrowright')) {
        e.preventDefault();
        this._ctrlMove(e.key, !!e.shiftKey);
        return;
      }
      return;
    }

    const shift = !!e.shiftKey;
    switch (e.key) {
      case 'ArrowUp': e.preventDefault(); this._move(-1, 0, shift); return;
      case 'ArrowDown': e.preventDefault(); this._move(1, 0, shift); return;
      case 'ArrowLeft': e.preventDefault(); this._move(0, -1, shift); return;
      case 'ArrowRight': e.preventDefault(); this._move(0, 1, shift); return;
      case 'Tab': e.preventDefault(); this._move(0, shift ? -1 : 1, false); return;
      case 'Enter': e.preventDefault(); this._move(shift ? -1 : 1, 0, false); return;
      case 'F2': e.preventDefault(); this.startEdit(false); return;
      case 'Delete': e.preventDefault(); this.clearSelection(); return;
      case 'Backspace': e.preventDefault(); this.startEdit(true); return;
      case 'Home':
        e.preventDefault();
        this.focus = { r: this.focus.r, c: 0 };
        if (!shift) this.anchor = { ...this.focus };
        this._afterSelect();
        return;
      default:
        break;
    }
    if (e.key && e.key.length === 1 && !e.altKey) {
      e.preventDefault();
      this.startEdit(true);
      this.ta.value = e.key;
      try { this.ta.setSelectionRange(1, 1); } catch { /* ignore */ }
      if (this.editing) this.editing.text = e.key;
      this._emitEdit(true);
      this.redraw();
    }
  }

  _onInput() {
    if (!this.editing) return;
    this.editing.text = this.ta.value || '';
    this._emitEdit(true);
    this.redraw();
  }

  _onPaste(e) {
    if (!this.sheet || this.editing) return; // 单元格编辑中：交给 textarea 原生粘贴
    const target = e && e.target;
    // 公式栏/其它输入框的粘贴别抢
    if (target && target !== this.ta && (target.tagName === 'INPUT' || target.tagName === 'TEXTAREA')) return;
    let text = '';
    try {
      text = (e.clipboardData && e.clipboardData.getData('text/plain')) || '';
    } catch { text = ''; }
    if (!text) return;
    e.preventDefault();
    this.pasteText(text);
  }

  _onCompositionStart() {
    if (!this.sheet) return;
    if (!this.editing) this.startEdit(true, true);
    this.composing = true;
    this.preedit = '';
    this._emitEdit(true);
    this.redraw();
  }

  _onCompositionUpdate(e) {
    if (!this.editing) return;
    this.composing = true;
    this.preedit = (e && typeof e.data === 'string' && e.data) ? e.data : (this.ta.value || '');
    this.redraw();
  }

  _onCompositionEnd(e) {
    if (!this.editing) { this.composing = false; this.preedit = ''; return; }
    const data = e && typeof e.data === 'string' ? e.data : '';
    let value = this.ta.value || '';
    if (data && value.indexOf(data) < 0) value += data;
    this.ta.value = value;
    this.editing.text = value;
    this.composing = false;
    this.preedit = '';
    this._emitEdit(true);
    const pending = this._pendingMove;
    this._pendingMove = null;
    if (pending) {
      // 组字结束后 ta.value 才是真正的汉字，这时才提交，然后执行点击
      this.commitEdit(null);
      this._handleMouseAt(pending.x, pending.y, pending.shiftKey, null);
    } else {
      this.redraw();
    }
  }

  _onBlur() {
    // 组字中失焦交给 compositionend 收尾，否则这里会把拼音先写进单元格
    if (this.editing && !this.composing) this.commitEdit(null);
  }

  // ---------------------------------------------------------------- 编辑

  startEdit(replace, keepValue) {
    if (!this.sheet) return;
    if (this.editing) this.commitEdit(null);
    let r = this.anchor.r;
    let c = this.anchor.c;
    const m = this.mergeAt.get(cellKey(r, c));
    if (m) { r = m.r1; c = m.c1; }
    const cell = this._cell(r, c);
    const text = replace ? '' : this._rawText(cell);
    this.editing = { r, c, text: keepValue ? (this.ta.value || text) : text };
    if (!keepValue) {
      this.ta.value = this.editing.text;
      try { this.ta.setSelectionRange(this.ta.value.length, this.ta.value.length); } catch { /* ignore */ }
    }
    this.ta.focus({ preventScroll: true });
    this._positionTextarea();
    this._emitEdit(true);
    this.redraw();
  }

  commitEdit(move) {
    if (!this.editing) return false;
    const r = this.editing.r;
    const c = this.editing.c;
    const raw = this.ta.value || '';
    this.editing = null;
    this.composing = false;
    this.preedit = '';
    this._pendingMove = null;
    this.ta.value = '';
    this._applyCellText(r, c, raw);
    this._emitEdit(false);
    this.anchor = { r, c };
    this.focus = { r, c };
    if (move === 'down') this._move(1, 0, false);
    else if (move === 'up') this._move(-1, 0, false);
    else if (move === 'right') this._move(0, 1, false);
    else if (move === 'left') this._move(0, -1, false);
    else this._afterSelect();
    return true;
  }

  cancelEdit() {
    if (!this.editing) return;
    this.editing = null;
    this.composing = false;
    this.preedit = '';
    this.ta.value = '';
    this._pendingMove = null;
    this._emitEdit(false);
    // 重新发一次选中事件：否则公式栏被 onEdit(false, '') 清空，接着按 Enter 会把空值写回、清掉单元格
    this._emitSelect();
    this._positionTextarea();
    this.redraw();
  }

  _applyCellText(r, c, text, opts) {
    const defer = !!(opts && opts.defer);
    if (!this.sheet) return;
    const cells = this.sheet.cells;
    const key = cellKey(r, c);
    const raw = String(text == null ? '' : text);
    let cell = cells[key];
    const beforeRaw = this._rawText(cell);

    if (raw === '') {
      if (cell) {
        cell.v = null;
        cell.f = null;
        cell.t = 's';
        if (cell.s == null) delete cells[key];
      }
    } else {
      if (!cell) cell = cells[key] = { v: null, f: null, s: null, t: 's' };
      if (raw[0] === '=') {
        const f = raw.slice(1).trim();
        if (f) {
          cell.f = f;
          cell.v = null;
          cell.t = 'n';
        } else {
          cell.f = null;
          cell.v = null;
          cell.t = 's';
          if (cell.s == null) delete cells[key];
        }
      } else if (/^-?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(raw)) {
        cell.f = null;
        cell.v = Number(raw);
        cell.t = 'n';
      } else if (/^(true|false)$/i.test(raw)) {
        cell.f = null;
        cell.v = /^true$/i.test(raw);
        cell.t = 'b';
      } else {
        cell.f = null;
        cell.v = raw;
        cell.t = 's';
      }
      if (r + 2 > this.dataRows || c + 2 > this.dataCols) {
        this.sheet.rowCount = Math.max(Number(this.sheet.rowCount) || 0, r + 2);
        this.sheet.colCount = Math.max(Number(this.sheet.colCount) || 0, c + 2);
      }
    }

    if (!this._undoing) {
      const afterRaw = this._rawText(cells[key]);
      if (afterRaw !== beforeRaw) this._recordUndo([{ r, c, before: beforeRaw, after: afterRaw }]);
    }

    if (raw === '' || !cells[key]) this._noteCellRemoved(r, c);
    else this._noteCellBounds(r, c);
    recalcSheet(this.sheet, [key]);
    if (defer) return; // 批量粘贴：最后统一 prepare/redraw
    this._prepareSheet();
    if (this.onDirty) this.onDirty();
    this.redraw();
    this._positionTextarea();
  }

  _recordUndo(changes) {
    if (!Array.isArray(changes) || changes.length === 0) return;
    const op = { sheetId: this.sheetId, changes };
    this.undoStack.push(op);
    if (this.undoStack.length > this.maxUndo) this.undoStack.shift();
    this.redoStack.length = 0;
  }

  _applyHistory(op, field) {
    if (op.sheetId && op.sheetId !== this.sheetId && this.sheets[op.sheetId]) {
      this.setSheet(op.sheetId);
    }
    if (op.kind === 'structure') {
      this._restoreStructure(op[field]);
      this._afterSelect();
      if (this.onStatus) this.onStatus(field === 'before' ? '已撤销' : '已重做');
      return;
    }
    if (op.kind === 'style') {
      this._undoing = true;
      try {
        for (const ch of op.changes) this._setCellStyleId(ch.r, ch.c, ch[field]);
      } finally {
        this._undoing = false;
      }
      this.invalidateStructure();
      this._prepareSheet();
      if (this.onDirty) this.onDirty();
      this._afterSelect();
      if (this.onStatus) this.onStatus(field === 'before' ? '已撤销' : '已重做');
      return;
    }
    this._undoing = true;
    try {
      for (const ch of op.changes) this._applyCellText(ch.r, ch.c, ch[field]);
    } finally {
      this._undoing = false;
    }
    const last = op.changes[op.changes.length - 1];
    if (last) {
      this.anchor = { r: last.r, c: last.c };
      this.focus = { r: last.r, c: last.c };
    }
    this._afterSelect();
    if (this.onStatus) this.onStatus(field === 'before' ? '已撤销' : '已重做');
  }

  _snapshotStructure() {
    const s = this.sheet;
    return {
      cells: s.cells,
      merges: s.merges,
      rowHeights: s.rowHeights,
      rowMeta: s.rowMeta,
      colWidths: s.colWidths,
      colMeta: s.colMeta,
      rowCount: s.rowCount,
      colCount: s.colCount,
      frozen: s.frozen ? { ...s.frozen } : null,
      anchor: { ...this.anchor },
      focus: { ...this.focus },
    };
  }

  _restoreStructure(snap) {
    const s = this.sheet;
    if (!s || !snap) return;
    s.cells = snap.cells;
    s.merges = snap.merges;
    s.rowHeights = snap.rowHeights;
    s.rowMeta = snap.rowMeta;
    s.colWidths = snap.colWidths;
    s.colMeta = snap.colMeta;
    s.rowCount = snap.rowCount;
    s.colCount = snap.colCount;
    if (snap.frozen) s.frozen = snap.frozen; else delete s.frozen;
    this.anchor = { ...snap.anchor };
    this.focus = { ...snap.focus };
    this.invalidateStructure();
    invalidateRecalcIndex(s);
    this._prepareSheet();
    if (this.onDirty) this.onDirty();
    this.redraw();
  }

  undo() {
    if (!this.sheet || this.undoStack.length === 0) return false;
    const op = this.undoStack.pop();
    this._applyHistory(op, 'before');
    this.redoStack.push(op);
    return true;
  }

  redo() {
    if (!this.sheet || this.redoStack.length === 0) return false;
    const op = this.redoStack.pop();
    this._applyHistory(op, 'after');
    this.undoStack.push(op);
    return true;
  }

  clearSelection() {
    if (!this.sheet) return;
    const sel = this.getSelection();
    const count = (sel.r2 - sel.r1 + 1) * (sel.c2 - sel.c1 + 1);
    if (count > 50000) return;
    const cells = this.sheet.cells;
    let changed = false;
    const history = [];
    const touched = [];
    for (let r = sel.r1; r <= sel.r2; r += 1) {
      for (let c = sel.c1; c <= sel.c2; c += 1) {
        const key = cellKey(r, c);
        const cell = cells[key];
        if (!cell) continue;
        const before = this._rawText(cell);
        changed = true;
        touched.push(key);
        cell.v = null;
        cell.f = null;
        cell.t = 's';
        if (cell.s == null) delete cells[key];
        if (!this._undoing && before !== '') history.push({ r, c, before, after: '' });
      }
    }
    if (!changed) return;
    if (!this._undoing && history.length) this._recordUndo(history);
    this.invalidateStructure(); // 删格可能缩小数据边界
    recalcSheet(this.sheet, touched);
    this._prepareSheet();
    if (this.onDirty) this.onDirty();
    this._afterSelect();
  }

  // ---------------------------------------------------------------- 格式

  _writableStyles() {
    if (!Array.isArray(this.wb.styles)) this.wb.styles = [];
    return this.wb.styles;
  }

  // 按 normalizeStyle 后的稳定键去重；没有就 append，返回 styleId。
  _styleIdFor(style) {
    const styles = this._writableStyles();
    const norm = normalizeStyle(style);
    const key = styleKey(norm);
    if (!this._styleIdMap || this._styleIdMapLen !== styles.length) {
      this._styleIdMap = new Map();
      styles.forEach((st, i) => {
        const k = styleKey(st);
        if (!this._styleIdMap.has(k)) this._styleIdMap.set(k, i);
      });
      this._styleIdMapLen = styles.length;
    }
    if (this._styleIdMap.has(key)) return this._styleIdMap.get(key);
    const id = styles.length;
    styles.push(norm);
    this._styleIdMap.set(key, id);
    this._styleIdMapLen = styles.length;
    return id;
  }

  _baseStyleForCell(cell) {
    const styles = Array.isArray(this.wb && this.wb.styles) ? this.wb.styles : [];
    if (cell && cell.s != null && styles[cell.s]) return normalizeStyle(styles[cell.s]);
    return normalizeStyle(DEFAULT_STYLE);
  }

  _setCellStyleId(r, c, id) {
    if (!this.sheet) return;
    if (!this.sheet.cells || typeof this.sheet.cells !== 'object') this.sheet.cells = {};
    const cells = this.sheet.cells;
    const key = cellKey(r, c);
    let cell = cells[key];
    if (id == null) {
      if (!cell) return;
      cell.s = null;
      if (cell.v == null && (cell.f == null || cell.f === '')) delete cells[key];
      return;
    }
    if (!cell) cell = cells[key] = { v: null, f: null, s: id, t: 's' };
    else cell.s = id;
  }

  // patch 可以是对象，也可以是 (r, c, sel) => patch；返回是否有改动。
  formatSelection(patch) {
    if (!this.sheet) return false;
    const sel = this.getSelection();
    const rows = sel.r2 - sel.r1 + 1;
    const cols = sel.c2 - sel.c1 + 1;
    if (rows * cols > 200000) {
      if (this.onStatus) this.onStatus('选区太大，请缩小后再设置格式');
      return false;
    }
    const changes = [];
    let maxR = -1;
    let maxC = -1;
    for (let r = sel.r1; r <= sel.r2; r += 1) {
      for (let c = sel.c1; c <= sel.c2; c += 1) {
        const key = cellKey(r, c);
        const m = this.mergeAt.get(key);
        if (m && !(m.r1 === r && m.c1 === c)) continue; // 合并区只作用左上角
        const cell = this._cell(r, c);
        const base = this._baseStyleForCell(cell);
        const p = typeof patch === 'function' ? patch(r, c, sel) : patch;
        if (!p) continue;
        const next = mergeStyle(base, p);
        if (styleKey(next) === styleKey(base)) continue; // 这次操作对该格是空操作
        const id = this._styleIdFor(next);
        const before = cell && cell.s != null ? Number(cell.s) : null;
        if (before === id) continue;
        this._setCellStyleId(r, c, id);
        changes.push({ r, c, before, after: id });
        if (r > maxR) maxR = r;
        if (c > maxC) maxC = c;
      }
    }
    if (!changes.length) return false;
    if (maxR >= 0 && (maxR + 2 > this.dataRows || maxC + 2 > this.dataCols)) {
      this.sheet.rowCount = Math.max(Number(this.sheet.rowCount) || 0, maxR + 2);
      this.sheet.colCount = Math.max(Number(this.sheet.colCount) || 0, maxC + 2);
    }
    this.undoStack.push({
      kind: 'style', sheetId: this.sheetId, label: '设置格式', changes,
    });
    if (this.undoStack.length > this.maxUndo) this.undoStack.shift();
    this.redoStack.length = 0;
    this.invalidateStructure();
    this._prepareSheet();
    if (this.onDirty) this.onDirty();
    this._afterSelect();
    if (this.onStatus) this.onStatus(`已设置格式（${changes.length} 格）`);
    return true;
  }

  applyBorder(kind) {
    const side = { style: 'thin', color: '595959' };
    const sel = this.getSelection();
    return this.formatSelection((r, c) => {
      if (kind === 'all') {
        return { border: { top: side, right: side, bottom: side, left: side } };
      }
      const b = {};
      if (r === sel.r1) b.top = side;
      if (r === sel.r2) b.bottom = side;
      if (c === sel.c1) b.left = side;
      if (c === sel.c2) b.right = side;
      return Object.keys(b).length ? { border: b } : null;
    });
  }

  // ---------------------------------------------------------------- 插入行列

  _recordStructureUndo(before, label) {
    const after = this._snapshotStructure();
    this.undoStack.push({
      kind: 'structure', sheetId: this.sheetId, label, before, after,
    });
    if (this.undoStack.length > this.maxUndo) this.undoStack.shift();
    this.redoStack.length = 0;
  }

  insertRowsAt(at, count) {
    if (!this.sheet) return false;
    const n = clamp(Math.floor(Number(count) || 1), 1, 1000);
    const pos = clamp(Math.floor(Number(at) || 0), 0, Math.max(0, this.dataRows));
    const before = this._snapshotStructure();
    const s = this.sheet;

    const next = {};
    for (const [key, cell] of Object.entries(s.cells || {})) {
      const rc = splitKey(key);
      if (!rc) continue;
      const r = rc.r >= pos ? rc.r + n : rc.r;
      next[`${r}:${rc.c}`] = cell;
    }
    s.cells = next;
    s.merges = (s.merges || []).map((m) => {
      if (m.r1 >= pos) return { ...m, r1: m.r1 + n, r2: m.r2 + n };
      if (m.r2 >= pos) return { ...m, r2: m.r2 + n };
      return { ...m };
    });
    const shift = (obj) => {
      const out = {};
      for (const [k, v] of Object.entries(obj || {})) {
        const idx = Number(k);
        if (!Number.isInteger(idx)) continue;
        out[idx >= pos ? idx + n : idx] = v;
      }
      return out;
    };
    s.rowHeights = shift(s.rowHeights);
    s.rowMeta = shift(s.rowMeta);
    s.rowCount = Math.max(Number(s.rowCount) || 0, 0) + n;
    if (s.frozen && pos <= Number(s.frozen.row)) s.frozen = { ...s.frozen, row: Number(s.frozen.row) + n };

    this.anchor = { r: pos, c: this.anchor.c };
    this.focus = { r: pos, c: this.anchor.c };
    this._recordStructureUndo(before, `插入 ${n} 行`);
    this.invalidateStructure();
    invalidateRecalcIndex(s);
    this._prepareSheet();
    if (this.onDirty) this.onDirty();
    this._ensureVisible(this.focus.r, this.focus.c);
    this._afterSelect();
    if (this.onStatus) this.onStatus(`已在第 ${pos + 1} 行上方插入 ${n} 行`);
    return true;
  }

  insertColsAt(at, count) {
    if (!this.sheet) return false;
    const n = clamp(Math.floor(Number(count) || 1), 1, 1000);
    const pos = clamp(Math.floor(Number(at) || 0), 0, Math.max(0, this.dataCols));
    const before = this._snapshotStructure();
    const s = this.sheet;

    const next = {};
    for (const [key, cell] of Object.entries(s.cells || {})) {
      const rc = splitKey(key);
      if (!rc) continue;
      const c = rc.c >= pos ? rc.c + n : rc.c;
      next[`${rc.r}:${c}`] = cell;
    }
    s.cells = next;
    s.merges = (s.merges || []).map((m) => {
      if (m.c1 >= pos) return { ...m, c1: m.c1 + n, c2: m.c2 + n };
      if (m.c2 >= pos) return { ...m, c2: m.c2 + n };
      return { ...m };
    });
    const shift = (obj) => {
      const out = {};
      for (const [k, v] of Object.entries(obj || {})) {
        const idx = Number(k);
        if (!Number.isInteger(idx)) continue;
        out[idx >= pos ? idx + n : idx] = v;
      }
      return out;
    };
    s.colWidths = shift(s.colWidths);
    s.colMeta = Array.isArray(s.colMeta)
      ? s.colMeta.map((m) => {
        if (!m) return m;
        const min = Number(m.min) >= pos + 1 ? Number(m.min) + n : Number(m.min);
        const max = Number(m.max) >= pos + 1 ? Number(m.max) + n : Number(m.max);
        return { ...m, min, max };
      })
      : s.colMeta;
    s.colCount = Math.max(Number(s.colCount) || 0, 0) + n;
    if (s.frozen && pos <= Number(s.frozen.col)) s.frozen = { ...s.frozen, col: Number(s.frozen.col) + n };

    this.anchor = { r: this.anchor.r, c: pos };
    this.focus = { r: this.anchor.r, c: pos };
    this._recordStructureUndo(before, `插入 ${n} 列`);
    this.invalidateStructure();
    invalidateRecalcIndex(s);
    this._prepareSheet();
    if (this.onDirty) this.onDirty();
    this._ensureVisible(this.focus.r, this.focus.c);
    this._afterSelect();
    if (this.onStatus) this.onStatus(`已在第 ${colName(pos)} 列左侧插入 ${n} 列`);
    return true;
  }

  // 工具栏/右键入口：选区跨多行就插多行，否则插 1 行。
  insertRows() {
    if (!this.sheet) return false;
    const sel = this.getSelection();
    const count = Math.max(1, sel.r2 - sel.r1 + 1);
    return this.insertRowsAt(sel.r1, count);
  }

  insertCols() {
    if (!this.sheet) return false;
    const sel = this.getSelection();
    const count = Math.max(1, sel.c2 - sel.c1 + 1);
    return this.insertColsAt(sel.c1, count);
  }

  // ---------------------------------------------------------------- 剪贴板

  // 当前选区导出成二维字符串（按原始内容：公式带 =）
  getSelectedGrid() {
    const sel = this.getSelection();
    const grid = [];
    for (let r = sel.r1; r <= sel.r2; r += 1) {
      const row = [];
      for (let c = sel.c1; c <= sel.c2; c += 1) row.push(this._rawText(this._cell(r, c)));
      grid.push(row);
    }
    return grid;
  }

  async copySelection() {
    if (!this.sheet) return false;
    const grid = this.getSelectedGrid();
    if (!grid.length) return false;
    const text = gridToTsv(grid);
    const html = gridToHtmlTable(grid);
    this._clipboard = { text, html };
    const ok = await this._writeClipboard(text, html);
    if (this.onStatus) {
      const rows = grid.length;
      const cols = grid.reduce((m, row) => Math.max(m, row.length), 0);
      this.onStatus(ok ? `已复制 ${rows}×${cols}` : '复制到剪贴板失败');
    }
    return ok;
  }

  async cutSelection() {
    if (!this.sheet) return false;
    await this.copySelection();
    const sel = this.getSelection();
    this.clearSelection();
    this.anchor = { r: sel.r1, c: sel.c1 };
    this.focus = { r: sel.r1, c: sel.c1 };
    this._afterSelect();
    if (this.onStatus) this.onStatus('已剪切');
    return true;
  }

  // 找 (r,c) 所属的合并区。mergeAt 只缓存 <=20 万格的区，大区走 merges 线性扫；
  // 粘贴通常只有几十格，够用。返回 null 表示不在任何合并区里。
  _mergeCovering(r, c) {
    const m = this.mergeAt.get(cellKey(r, c));
    if (m) return m;
    for (const it of this.merges || []) {
      if (r >= it.r1 && r <= it.r2 && c >= it.c1 && c <= it.c2) return it;
    }
    return null;
  }

  // 文本剪贴板 -> 从当前活动格开始铺开；一次粘贴记为一步撤销。
  // 合并区只能写左上角锚点：目标格落在合并区但非锚点时跳过并在状态栏说明，
  // 不能静默写进去（落盘时 xlsx-write 会把这些格裁掉，用户以为保存成功但值没了）。
  pasteText(text) {
    if (!this.sheet) return false;
    const grid = parseClipboardTable(text);
    if (!grid.length) return false;
    const base = { r: this.anchor.r, c: this.anchor.c };
    const history = [];
    const skipped = [];
    this._undoing = true;
    try {
      for (let i = 0; i < grid.length; i += 1) {
        const row = grid[i] || [];
        for (let j = 0; j < row.length; j += 1) {
          const r = base.r + i;
          const c = base.c + j;
          const m = this._mergeCovering(r, c);
          if (m && !(r === m.r1 && c === m.c1)) {
            skipped.push({ r, c, merge: m });
            continue;
          }
          const before = this._rawText(this._cell(r, c));
          this._applyCellText(r, c, row[j], { defer: true });
          const after = this._rawText(this._cell(r, c));
          if (after !== before) history.push({ r, c, before, after });
        }
      }
    } finally {
      this._undoing = false;
    }
    if (history.length) this._recordUndo(history);

    const rows = grid.length;
    const cols = grid.reduce((m, row) => Math.max(m, (row || []).length), 0);
    this.anchor = { ...base };
    this.focus = { r: base.r + Math.max(0, rows - 1), c: base.c + Math.max(0, cols - 1) };
    this._prepareSheet();
    if (this.onDirty) this.onDirty();
    this._ensureVisible(this.focus.r, this.focus.c);
    this._afterSelect();
    if (this.onStatus) {
      if (skipped.length) {
        const names = skipped.slice(0, 3)
          .map((s) => `${formatRef(s.r, s.c)}（${formatRef(s.merge.r1, s.merge.c1)}:${formatRef(s.merge.r2, s.merge.c2)}）`)
          .join('、');
        const more = skipped.length > 3 ? ` 等 ${skipped.length} 格` : '';
        this.onStatus(`已粘贴 ${rows}×${cols}，跳过 ${skipped.length} 个合并区非锚点格：${names}${more}；合并区只能写左上角格`);
      } else {
        this.onStatus(`已粘贴 ${rows}×${cols}`);
      }
    }
    return true;
  }

  // Ctrl+V 走这里：读系统剪贴板；读不到就退回上次复制的缓存。
  async pasteFromClipboard() {
    if (!this.sheet || this.editing) return false;
    let text = '';
    try {
      if (typeof navigator !== 'undefined' && navigator.clipboard && navigator.clipboard.readText) {
        text = await navigator.clipboard.readText();
      }
    } catch { text = ''; }
    if (!text && this._clipboard) text = this._clipboard.text || '';
    if (!text) return false;
    return this.pasteText(text);
  }

  async _writeClipboard(text, html) {
    try {
      if (typeof navigator !== 'undefined' && navigator.clipboard) {
        if (typeof ClipboardItem !== 'undefined' && navigator.clipboard.write) {
          try {
            const items = { 'text/plain': new Blob([text], { type: 'text/plain' }) };
            if (html) items['text/html'] = new Blob([html], { type: 'text/html' });
            await navigator.clipboard.write([new ClipboardItem(items)]);
            return true;
          } catch { /* 有些环境不认多类型，退回纯文本 */ }
        }
        if (navigator.clipboard.writeText) {
          await navigator.clipboard.writeText(text);
          return true;
        }
      }
    } catch { /* ignore */ }
    return this._legacyCopy(text, html);
  }

  // 老浏览器/无权限兜底：临时 contenteditable + execCommand('copy')。
  _legacyCopy(text, html) {
    if (typeof document === 'undefined') return false;
    let holder = null;
    try {
      holder = document.createElement('div');
      holder.setAttribute('contenteditable', 'true');
      holder.style.cssText = 'position:fixed;left:-9999px;top:0;opacity:0;pointer-events:none;';
      holder.innerHTML = html || escapeHtmlText(text).replace(/\n/g, '<br>');
      document.body.appendChild(holder);
      const range = document.createRange();
      range.selectNodeContents(holder);
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(range);
      const ok = document.execCommand('copy');
      sel.removeAllRanges();
      return ok;
    } catch {
      return false;
    } finally {
      if (holder && holder.parentNode) holder.parentNode.removeChild(holder);
    }
  }

  // ---------------------------------------------------------------- 列宽

  // 双击列头右边界调用：按该列内容最大宽度写回 colWidths。
  autoFitColumn(c) {
    if (!this.sheet || !this.ctx) return false;
    const cells = this.sheet.cells || {};
    const ctx = this.ctx;
    let maxW = 0;
    for (let r = 0; r < this.dataRows; r += 1) {
      const cell = cells[cellKey(r, c)];
      if (!cell) continue;
      const st = this._style(cell.s);
      const text = formatCellText(cell, st);
      if (!text) continue;
      ctx.save();
      ctx.font = this._font(st, 1); // 列宽存的是基准 px，用 zoom=1 量
      const w = ctx.measureText(text).width;
      ctx.restore();
      if (w > maxW) maxW = w;
    }
    const width = clamp(Math.ceil(maxW + 8), 24, 600);
    if (!this.sheet.colWidths || typeof this.sheet.colWidths !== 'object') this.sheet.colWidths = {};
    this.sheet.colWidths[c] = width;
    this._rebuildMetrics();
    this._clampScroll();
    if (this.onDirty) this.onDirty();
    this.redraw();
    this._positionTextarea();
    if (this.onStatus) this.onStatus(`列 ${colName(c)} 宽度 ${width}px`);
    return true;
  }

  _rawText(cell) {
    if (!cell) return '';
    if (cell.f != null && cell.f !== '') return '=' + cell.f;
    if (cell.v == null) return '';
    if (cell.t === 'b') return cell.v ? 'TRUE' : 'FALSE';
    return String(cell.v);
  }

  _positionTextarea() {
    const ta = this.ta;
    if (!ta) return;
    if (!this.editing || !this.sheet) {
      ta.style.left = '-9999px';
      ta.style.top = '0px';
      ta.style.width = '1px';
      ta.style.height = '1px';
      return;
    }
    const view = this._view();
    const e = this.editing;
    const m = this.mergeAt.get(cellKey(e.r, e.c));
    const r1 = m ? m.r1 : e.r;
    const c1 = m ? m.c1 : e.c;
    const r2 = m ? m.r2 : e.r;
    const c2 = m ? m.c2 : e.c;
    const rect = this._rectOf(view, r1, c1, r2, c2);
    const cell = this._cell(e.r, e.c);
    const st = this._style(cell ? cell.s : null);
    ta.style.left = `${rect.x}px`;
    ta.style.top = `${rect.y}px`;
    ta.style.width = `${Math.max(24, rect.w)}px`;
    ta.style.height = `${Math.max(18, rect.h)}px`;
    ta.style.font = this._font(st, this.zoom);
    ta.style.lineHeight = `${Math.max(18, rect.h)}px`;
  }

  // ---------------------------------------------------------------- 外部接口

  getActiveRaw() {
    return this._rawText(this._cell(this.anchor.r, this.anchor.c));
  }

  applyActiveText(text) {
    if (!this.sheet) return;
    if (this.editing) this.commitEdit(null);
    const r = this.anchor.r;
    const c = this.anchor.c;
    this._applyCellText(r, c, text);
    this._afterSelect();
  }

  setCellText(r, c, text) {
    if (!this.sheet) return;
    this._applyCellText(r, c, text);
    this.anchor = { r, c };
    this.focus = { r, c };
    this._afterSelect();
  }

  setZoom(z) {
    const next = Number(z);
    this.zoom = clamp(Number.isFinite(next) ? next : 1, 0.5, 2);
    this._clampScroll();
    this.redraw();
    this._positionTextarea();
  }

  getZoom() { return this.zoom; }

  isEditing() { return !!this.editing; }

  focusInput() {
    if (this.ta) this.ta.focus({ preventScroll: true });
  }

  // 给 window 级 keydown 用：焦点丢到 body 时把可打印字符转发进单元格。
  typeKey(key) {
    if (!this.sheet) return false;
    const ch = String(key == null ? '' : key);
    if (ch.length !== 1) return false;
    if (this.editing) {
      this.ta.value = (this.ta.value || '') + ch;
      this.editing.text = this.ta.value;
      try { this.ta.setSelectionRange(this.ta.value.length, this.ta.value.length); } catch { /* ignore */ }
      this._emitEdit(true);
      this.redraw();
      return true;
    }
    this.startEdit(true);
    this.ta.value = ch;
    try { this.ta.setSelectionRange(1, 1); } catch { /* ignore */ }
    if (this.editing) this.editing.text = ch;
    this._emitEdit(true);
    this.redraw();
    return true;
  }
}
