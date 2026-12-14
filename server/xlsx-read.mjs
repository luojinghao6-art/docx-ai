// XLSX 读取器：纯 Node 标准库（Buffer/Map），复用 ./zip.mjs 的 unzip。
// 输出形状严格按 CONTRACT-XLSX.md：
//   { wb: Workbook, sheets: Map<id, Sheet>, files: Map<path, Uint8Array>, xml: Map<path, string> }
import { unzip } from './zip.mjs';

// 和写侧（xlsx-write.mjs）保持一致的合并区硬边界。读一个恶意 xlsx 时，
// <mergeCell ref="A1:XFD1048576"/> 会让下面的覆盖枚举循环约 170 亿次，
// 不设闸就是一行 XML 打挂进程。
const MAX_ROWS = 1048576;
const MAX_COLS = 16384;
const MAX_MERGE_CELLS = 1000000;
const MAX_COVERED_CELLS = 8 * 1024 * 1024;

function mergeRangeError(message) {
  const err = new Error(message);
  err.statusCode = 400;
  err.code = 'EXCEL_MERGE_LIMIT';
  return err;
}

function mergeRef(m) {
  return `${m.r1}:${m.c1}-${m.r2}:${m.c2}`;
}

function assertMergeRange(m) {
  const rows = m.r2 - m.r1 + 1;
  const cols = m.c2 - m.c1 + 1;
  if (m.r1 < 0 || m.c1 < 0 || m.r2 >= MAX_ROWS || m.c2 >= MAX_COLS) {
    throw mergeRangeError('merge range outside Excel bounds (' + MAX_ROWS + ' rows x '
      + MAX_COLS + ' cols): ' + mergeRef(m));
  }
  const area = rows * cols;
  if (!Number.isSafeInteger(area) || area > MAX_MERGE_CELLS) {
    throw mergeRangeError('merge range too large: ' + area + ' cells (max '
      + MAX_MERGE_CELLS + '): ' + mergeRef(m));
  }
  return { rows, cols, area };
}

// ---- 最小内置 number format 映射（未列出的给 null） ----
const BUILTIN_NUMFMT = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  12: '# ?/?',
  13: '# ??/??',
  14: 'm/d/yyyy',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'm/d/yyyy h:mm',
  37: '#,##0 ;(#,##0)',
  38: '#,##0 ;[Red](#,##0)',
  39: '#,##0.00;(#,##0.00)',
  40: '#,##0.00;[Red](#,##0.00)',
  45: 'mm:ss',
  46: '[h]:mm:ss',
  47: 'mmss.0',
  48: '##0.0E+0',
  49: '@',
};

function escapeReg(s) {
  return String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

const NAMED_ENTITIES = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };

function decodeXml(s) {
  if (s == null) return '';
  return String(s).replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z]+);/g, (m, e) => {
    if (e[0] === '#') {
      const code = (e[1] === 'x' || e[1] === 'X')
        ? parseInt(e.slice(2), 16)
        : parseInt(e.slice(1), 10);
      return Number.isFinite(code) ? String.fromCodePoint(code) : m;
    }
    return Object.prototype.hasOwnProperty.call(NAMED_ENTITIES, e) ? NAMED_ENTITIES[e] : m;
  });
}

function parseAttrs(src) {
  const out = {};
  if (!src) return out;
  const re = /([A-Za-z_][\w:.\-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  let m;
  while ((m = re.exec(src))) out[m[1]] = decodeXml(m[2] !== undefined ? m[2] : m[3]);
  return out;
}

// 取 <tag ...>...</tag> 的整个内容区（不含自身）。找不到返回 ''。
function elementBody(xml, tag) {
  const re = new RegExp('<' + escapeReg(tag) + '\\b[^>]*>([\\s\\S]*?)<\\/' + escapeReg(tag) + '>');
  const m = re.exec(xml);
  return m ? m[1] : '';
}

// 遍历元素：自闭合给 inner=''，否则给内部文本。
function eachElement(src, tag, fn) {
  const re = new RegExp(
    '<' + escapeReg(tag) + '\\b([^>]*?)(?:\\/>|>([\\s\\S]*?)<\\/' + escapeReg(tag) + '>)',
    'g',
  );
  let m;
  while ((m = re.exec(src))) {
    // 第三个参数是原始属性串：隐藏行/列、共享公式等要原样回写，不能被 parseAttrs 归一化掉。
    fn(parseAttrs(m[1]), m[2] !== undefined ? m[2] : '', m[1] || '');
  }
}

// 第一个 <tag .../> 或 <tag ...> 的属性；不存在返回 null。
function firstTagAttrs(src, tag) {
  const re = new RegExp('<' + escapeReg(tag) + '\\b([^>]*?)\\/?>');
  const m = re.exec(src);
  return m ? parseAttrs(m[1]) : null;
}

// <tag>text</tag>；不存在返回 null。
function firstTagText(src, tag) {
  const re = new RegExp('<' + escapeReg(tag) + '\\b[^>]*>([\\s\\S]*?)<\\/' + escapeReg(tag) + '>');
  const m = re.exec(src);
  return m ? m[1] : null;
}

// 解析 <f>：
//   <f>SUM(A1:A3)</f>                 -> { text:'SUM(...)', attrs:{} }
//   <f t="shared" ref="A1:A3" si="0">A1+1</f> -> { text:'A1+1', attrs:{t,ref,si} }
//   <f t="shared" si="0"/>            -> { text:null, attrs:{t,si} }（从属格，原文为空）
// 返回 null 表示没有 <f>。
function parseFormulaTag(inner) {
  const m = /<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/.exec(String(inner || ''));
  if (!m) return null;
  const attrs = parseAttrs(m[1] || '');
  const raw = m[2] != null ? decodeXml(m[2]).trim().replace(/^=/, '') : '';
  return { text: raw || null, attrs };
}

// 拼接 <is>/<si> 里所有 <t>（含 <r><t> 组合），跳过注音 <rPh>。
function textFromStringItem(inner) {
  const cleaned = String(inner || '').replace(/<rPh\b[\s\S]*?<\/rPh>/g, '');
  let out = '';
  const re = /<t\b([^>]*?)(?:\/>|>([\s\S]*?)<\/t>)/g;
  let m;
  while ((m = re.exec(cleaned))) {
    if (m[2] !== undefined) out += decodeXml(m[2]);
  }
  return out;
}

function normalizeHexColor(value) {
  if (!value) return null;
  let h = String(value).trim().replace(/^#/, '');
  if (h.length === 8) h = h.slice(2); // ARGB
  if (!/^[0-9a-fA-F]{6}$/.test(h)) return null;
  return h.toUpperCase();
}

function parseColorFromAttrs(attrs) {
  if (!attrs || attrs.rgb == null) return null;
  return normalizeHexColor(attrs.rgb);
}

function flagPresent(inner, tag) {
  const a = firstTagAttrs(inner, tag);
  if (!a) return false;
  if (Object.prototype.hasOwnProperty.call(a, 'val')) {
    const v = String(a.val).toLowerCase();
    return v !== '0' && v !== 'false' && v !== 'none';
  }
  return true;
}

function parseStyleFont(inner) {
  const nameAttrs = firstTagAttrs(inner, 'name');
  const szAttrs = firstTagAttrs(inner, 'sz');
  const colorAttrs = firstTagAttrs(inner, 'color');
  const size = szAttrs && Number.isFinite(Number(szAttrs.val)) ? Number(szAttrs.val) : 11;
  return {
    family: nameAttrs && nameAttrs.val != null ? nameAttrs.val : null,
    size,
    bold: flagPresent(inner, 'b'),
    italic: flagPresent(inner, 'i'),
    underline: flagPresent(inner, 'u'),
    color: parseColorFromAttrs(colorAttrs),
  };
}

function parseStyleFill(inner) {
  const pf = firstTagAttrs(inner, 'patternFill');
  if (!pf || String(pf.patternType || '').toLowerCase() !== 'solid') return null;
  const fg = firstTagAttrs(inner, 'fgColor');
  return parseColorFromAttrs(fg);
}

function normalizeH(v) {
  switch (String(v || '').toLowerCase()) {
    case 'center': case 'centercontinuous': case 'distributed': return 'center';
    case 'right': return 'right';
    case 'justify': return 'left';
    case 'left': default: return 'left';
  }
}

function normalizeV(v) {
  switch (String(v || '').toLowerCase()) {
    case 'center': case 'middle': return 'middle';
    case 'top': return 'top';
    case 'bottom': default: return 'bottom';
  }
}

function parseStyles(xmlText) {
  if (!xmlText) {
    return [{
      font: { family: null, size: 11, bold: false, italic: false, underline: false, color: null },
      fill: null,
      align: { h: 'left', v: 'bottom', wrap: false },
      numFmt: 'General',
    }];
  }

  const numFmts = { ...BUILTIN_NUMFMT };
  eachElement(elementBody(xmlText, 'numFmts'), 'numFmt', (a) => {
    const id = Number(a.numFmtId);
    if (Number.isFinite(id) && a.formatCode != null) numFmts[id] = a.formatCode;
  });

  const fonts = [];
  eachElement(elementBody(xmlText, 'fonts'), 'font', (_a, inner) => {
    fonts.push(parseStyleFont(inner || ''));
  });
  if (!fonts.length) {
    fonts.push({ family: null, size: 11, bold: false, italic: false, underline: false, color: null });
  }

  const fills = [];
  eachElement(elementBody(xmlText, 'fills'), 'fill', (_a, inner) => {
    fills.push(parseStyleFill(inner || ''));
  });

  const styles = [];
  eachElement(elementBody(xmlText, 'cellXfs'), 'xf', (a, inner) => {
    const fontId = Number.isFinite(Number(a.fontId)) ? Number(a.fontId) : 0;
    const fillId = Number.isFinite(Number(a.fillId)) ? Number(a.fillId) : 0;
    const numFmtId = Number.isFinite(Number(a.numFmtId)) ? Number(a.numFmtId) : 0;
    const font = fonts[fontId] || fonts[0];
    const alignAttrs = firstTagAttrs(inner || '', 'alignment') || {};
    const numFmt = Object.prototype.hasOwnProperty.call(numFmts, numFmtId)
      ? numFmts[numFmtId]
      : null;
    styles.push({
      font: {
        family: font.family,
        size: font.size,
        bold: font.bold,
        italic: font.italic,
        underline: font.underline,
        color: font.color,
      },
      fill: Object.prototype.hasOwnProperty.call(fills, fillId) ? fills[fillId] : null,
      align: {
        h: normalizeH(alignAttrs.horizontal),
        v: normalizeV(alignAttrs.vertical),
        wrap: String(alignAttrs.wrapText || '').toLowerCase() === '1'
          || String(alignAttrs.wrapText || '').toLowerCase() === 'true',
      },
      numFmt: numFmt == null ? null : String(numFmt),
    });
  });

  if (!styles.length) {
    styles.push({
      font: { family: null, size: 11, bold: false, italic: false, underline: false, color: null },
      fill: null,
      align: { h: 'left', v: 'bottom', wrap: false },
      numFmt: 'General',
    });
  }
  return styles;
}

function parseSharedStrings(xmlText) {
  const out = [];
  if (!xmlText) return out;
  eachElement(elementBody(xmlText, 'sst'), 'si', (_a, inner) => {
    out.push(textFromStringItem(inner));
  });
  // 有些文件没有 <sst> 包裹（不符合规范），兜底直接扫 <si>。
  if (!out.length) {
    eachElement(xmlText, 'si', (_a, inner) => out.push(textFromStringItem(inner)));
  }
  return out;
}

function colToIndex(letters) {
  let n = 0;
  for (const ch of String(letters).replace(/\$/g, '').toUpperCase()) {
    const code = ch.charCodeAt(0);
    if (code < 65 || code > 90) return -1;
    n = n * 26 + (code - 64);
  }
  return n - 1;
}

function parseCellRef(ref) {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(String(ref || '').trim());
  if (!m) return null;
  const c = colToIndex(m[1]);
  const r = Number(m[2]) - 1;
  if (c < 0 || r < 0) return null;
  return { r, c };
}

function parseRangeRef(ref) {
  const parts = String(ref || '').split(':');
  const a = parseCellRef(parts[0]);
  const b = parseCellRef(parts[1] || parts[0]);
  if (!a || !b) return null;
  return {
    r1: Math.min(a.r, b.r),
    c1: Math.min(a.c, b.c),
    r2: Math.max(a.r, b.r),
    c2: Math.max(a.c, b.c),
  };
}

// ---- 公式求值：SUM/AVERAGE/MIN/MAX/COUNT + 四则 + 单元格/区域引用 + 跨表 ----
// 结果分三类，绝不能混：
//   number  真算出来的数字（0 也是合法结果，只有这种才允许覆盖缓存）
//   error   Excel 错误值（#DIV/0! 等），写成 t='e'
//   unknown 解析不了 / 不支持的函数 / 循环引用 / 表不存在 / 依赖格没值 ——
//           保留文件里原有的 v/t，标 formulaOnly，绝不再退化成 0
class FormulaEvalError extends Error {
  constructor(code) {
    super(code);
    this.name = 'FormulaEvalError';
    this.code = code;
  }
}

class FormulaUnknown extends Error {
  constructor(message) {
    super(message || 'unresolved formula');
    this.name = 'FormulaUnknown';
  }
}

const XL_ERROR_CODES = new Set([
  '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#N/A', '#NUM!', '#NULL!',
]);

// 单个公式区域最多枚举这么多格。恶意公式 SUM(A1:XFD1048576) 有 170 亿格，
// 不设闸会把读取进程拖死；超限按“求不出来”处理，保留缓存。
const MAX_FORMULA_RANGE_CELLS = 1000000;

// 只认这几类函数；其余一律 unknown，保留文件缓存。
// 条件聚合（COUNTIF/SUMIF）只覆盖常见条件：数值、">5"、">=5"、"<>5"、
// "text"、"=text"、"<>"（非空）、""（空/空串）、带 * ? 通配符的文本、错误值文本。
const SUPPORTED_FUNCTIONS = new Set([
  'SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT',
  'COUNTA', 'COUNTBLANK', 'COUNTIF', 'SUMIF',
]);

// COUNT 的参数表达式本身抛出的确定错误值（如 1/0、#N/A 字面量）：Excel 的 COUNT
// 不计错误值，也不把错误往外传，这里用一个哨兵告诉 collectAggregate 跳过该参数。
const COUNT_ERROR_ARG = Symbol('count-error-arg');

function normalizeXlError(token) {
  const s = String(token || '').toUpperCase();
  return XL_ERROR_CODES.has(s) ? s : null;
}

function finiteNumber(v) {
  if (!Number.isFinite(v)) throw new FormulaEvalError('#NUM!');
  return v;
}

function isCellRef(v) {
  return !!v && typeof v === 'object' && v.cellRef != null
    && Number.isFinite(v.cellRef.r) && Number.isFinite(v.cellRef.c);
}

class FormulaParser {
  constructor(src, api, sheet) {
    this.src = String(src || '');
    this.i = 0;
    this.api = api;
    this.sheet = sheet || null;
  }

  skip() {
    while (this.i < this.src.length && /\s/.test(this.src[this.i])) this.i++;
  }

  parse() {
    const v = this.expr();
    this.skip();
    if (this.i < this.src.length) throw new FormulaUnknown('unexpected token at ' + this.i);
    return v;
  }

  // COUNT 的参数：Excel 对“错误值参数”一律不计入（=COUNT(1/0) 是 0，不是 #DIV/0!）。
  // 参数表达式抛出的确定错误在这里吞掉；依赖求不出来（FormulaUnknown）仍向上抛，
  // 保留文件缓存。吞掉后要把该参数剩余 token 跳到顶层 , 或 )，再交给计数逻辑。
  countArg() {
    const start = this.i;
    try {
      return this.expr();
    } catch (err) {
      if (!(err instanceof FormulaEvalError)) throw err;
      this.skipToArgEnd(this.parenBalance(start, this.i));
      return COUNT_ERROR_ARG;
    }
  }

  // [from,to) 里还有几个没闭合的括号。错误发生在括号表达式内部时，
  // 后面的 ')' 是子表达式自己的，不能当成 COUNT 参数列表的结束符。
  parenBalance(from, to) {
    let depth = 0;
    for (let j = from; j < to; j++) {
      const ch = this.src[j];
      if (ch === '"' || ch === "'") {
        const quote = ch;
        j++;
        while (j < to) {
          if (this.src[j] === quote) {
            if (this.src[j + 1] === quote) { j += 2; continue; }
            break;
          }
          j++;
        }
        continue;
      }
      if (ch === '(') depth++;
      else if (ch === ')') depth = Math.max(0, depth - 1);
    }
    return depth;
  }

  skipToArgEnd(depth) {
    while (this.i < this.src.length) {
      const ch = this.src[this.i];
      if (ch === '"' || ch === "'") {
        const quote = ch;
        this.i++;
        while (this.i < this.src.length) {
          if (this.src[this.i] === quote) {
            if (this.src[this.i + 1] === quote) { this.i += 2; continue; }
            this.i++;
            break;
          }
          this.i++;
        }
        continue;
      }
      if (ch === '(') { depth++; this.i++; continue; }
      if (ch === ')') {
        if (depth === 0) return;
        depth--;
        this.i++;
        continue;
      }
      if (ch === ',' && depth === 0) return;
      this.i++;
    }
  }

  expr() {
    let v = this.term();
    for (;;) {
      this.skip();
      const ch = this.src[this.i];
      if (ch === '+' || ch === '-') {
        this.i++;
        const r = this.term();
        const a = this.toNumber(v);
        const b = this.toNumber(r);
        v = finiteNumber(ch === '+' ? a + b : a - b);
      } else {
        return v;
      }
    }
  }

  term() {
    let v = this.unary();
    for (;;) {
      this.skip();
      const ch = this.src[this.i];
      if (ch === '*' || ch === '/') {
        this.i++;
        const r = this.unary();
        const a = this.toNumber(v);
        const b = this.toNumber(r);
        if (ch === '/') {
          if (b === 0) throw new FormulaEvalError('#DIV/0!');
          v = finiteNumber(a / b);
        } else {
          v = finiteNumber(a * b);
        }
      } else {
        return v;
      }
    }
  }

  unary() {
    this.skip();
    const ch = this.src[this.i];
    if (ch === '+') {
      this.i++;
      return this.toNumber(this.unary());
    }
    if (ch === '-') {
      this.i++;
      return finiteNumber(-this.toNumber(this.unary()));
    }
    return this.primary();
  }

  // 算术上下文里的引用：按 Excel 规则尝试转数字，文本转不了就是确定的 #VALUE!。
  toNumber(v) {
    if (isCellRef(v)) {
      const ref = v.cellRef;
      return this.api.getNumeric(ref.sheet != null ? ref.sheet : this.sheet, ref.r, ref.c);
    }
    return toNumber(v);
  }

  primary() {
    this.skip();
    const ch = this.src[this.i];
    if (ch === undefined) throw new FormulaUnknown('unexpected end');
    if (ch === '(') {
      this.i++;
      const v = this.expr();
      this.skip();
      if (this.src[this.i] !== ')') throw new FormulaUnknown('missing )');
      this.i++;
      return v;
    }
    if ((ch >= '0' && ch <= '9') || ch === '.') {
      const m = /^\d*\.?\d+(?:[eE][+-]?\d+)?/.exec(this.src.slice(this.i));
      if (!m) throw new FormulaUnknown('bad number');
      this.i += m[0].length;
      return finiteNumber(Number(m[0]));
    }
    if (ch === '"') {
      // 只用来让 "文本"+1 变成 #VALUE!；不尝试实现文本函数。
      let j = this.i + 1;
      let out = '';
      for (;;) {
        if (j >= this.src.length) throw new FormulaUnknown('unterminated string');
        const c2 = this.src[j];
        if (c2 === '"') {
          if (this.src[j + 1] === '"') { out += '"'; j += 2; continue; }
          j++;
          break;
        }
        out += c2;
        j++;
      }
      this.i = j;
      return out;
    }
    if (ch === '#') {
      const m = /^#[A-Za-z0-9/?!]+/.exec(this.src.slice(this.i));
      const code = m ? normalizeXlError(m[0]) : null;
      if (!code) throw new FormulaUnknown('bad error literal');
      this.i += m[0].length;
      throw new FormulaEvalError(code);
    }
    if (ch === '$' || ch === "'" || /[A-Za-z_\u0080-￿]/.test(ch)) {
      return this.refOrFunc();
    }
    throw new FormulaUnknown('bad token ' + ch);
  }

  refOrFunc() {
    const rest = this.src.slice(this.i);

    const fnMatch = /^([A-Za-z_][A-Za-z0-9_.]*)\s*\(/.exec(rest);
    if (fnMatch) {
      this.i += fnMatch[0].length;
      const name = fnMatch[1].toUpperCase();
      // 不支持的函数连参数都不求值：VLOOKUP(1/0,...) 之类也必须保留旧缓存，
      // 不能被参数里的错误值抢先盖成 #DIV/0!。
      if (!SUPPORTED_FUNCTIONS.has(name)) {
        throw new FormulaUnknown('unsupported function ' + name);
      }
      const args = [];
      this.skip();
      if (this.src[this.i] === ')') {
        this.i++;
      } else {
        for (;;) {
          args.push(name === 'COUNT' ? this.countArg() : this.expr());
          this.skip();
          const ch = this.src[this.i];
          if (ch === ',') {
            this.i++;
            continue;
          }
          if (ch === ')') {
            this.i++;
            break;
          }
          throw new FormulaUnknown('bad function args');
        }
      }
      return applyFunction(name, args, this.api, this.sheet);
    }

    // 逻辑字面量 TRUE/FALSE。Excel 对「字面量」和「引用」是两套语义：
    // SUM(TRUE)=1、COUNT(FALSE)=1，而 SUM(A1)（A1=TRUE）忽略逻辑值。
    // 必须排除后面跟 ! 的表名（TRUE!A1）和 TRUE1 这类非引用。
    const boolMatch = /^(TRUE|FALSE)(?![\w!])(?!\s*\()/i.exec(rest);
    if (boolMatch) {
      this.i += boolMatch[0].length;
      return boolMatch[1].toUpperCase() === 'TRUE';
    }

    // 表名前缀：'带 空格/中文 的表'! 或 普通表名!，'' 表示一个 '。
    let targetSheet = this.sheet;
    const sheetMatch = /^(?:'((?:[^']|'')*)'|([A-Za-z_\u0080-￿][A-Za-z0-9_.\u0080-￿]*))!/.exec(rest);
    if (sheetMatch) {
      const rawName = sheetMatch[1] !== undefined
        ? sheetMatch[1].replace(/''/g, "'")
        : sheetMatch[2];
      const resolved = this.api.resolveSheet(rawName);
      // 表不存在时 Excel 给 #REF!，但那属于“引用不可靠”，这里按 unknown 保留缓存。
      if (!resolved) throw new FormulaUnknown('unknown sheet: ' + rawName);
      targetSheet = resolved;
      this.i += sheetMatch[0].length;
      this.skip();
    }

    const refMatch = /^\$?([A-Za-z]{1,3})\$?(\d+)/.exec(this.src.slice(this.i));
    if (!refMatch) throw new FormulaUnknown('bad reference');
    this.i += refMatch[0].length;
    const r1 = Number(refMatch[2]) - 1;
    const c1 = colToIndex(refMatch[1]);
    if (r1 < 0 || c1 < 0) throw new FormulaEvalError('#REF!');

    this.skip();
    if (this.src[this.i] === ':') {
      this.i++;
      this.skip();
      // 真 Excel 写跨表区域时两端都带表前缀：SUM(S!A1:'S'!A2)。
      // 第二端点前缀必须吃掉；指向不同表属于非法区域，按 #REF! 处理。
      const rest2 = this.src.slice(this.i);
      const sheet2 = /^(?:'((?:[^']|'')*)'|([A-Za-z_\u0080-￿][A-Za-z0-9_.\u0080-￿]*))!/.exec(rest2);
      if (sheet2) {
        const rawName2 = sheet2[1] !== undefined
          ? sheet2[1].replace(/''/g, "'")
          : sheet2[2];
        const resolved2 = this.api.resolveSheet(rawName2);
        if (!resolved2) throw new FormulaUnknown('unknown sheet: ' + rawName2);
        if (resolved2 !== targetSheet) throw new FormulaEvalError('#REF!');
        this.i += sheet2[0].length;
        this.skip();
      }
      const ref2 = /^\$?([A-Za-z]{1,3})\$?(\d+)/.exec(this.src.slice(this.i));
      if (!ref2) throw new FormulaUnknown('bad range');
      this.i += ref2[0].length;
      const r2 = Number(ref2[2]) - 1;
      const c2 = colToIndex(ref2[1]);
      if (r2 < 0 || c2 < 0) throw new FormulaEvalError('#REF!');
      return {
        sheet: targetSheet,
        range: [
          Math.min(r1, r2),
          Math.min(c1, c2),
          Math.max(r1, r2),
          Math.max(c1, c2),
        ],
      };
    }
    // 单格引用不在这里直接求值：交给上下文决定语义——
    // 算术走 toNumber（文本 -> #VALUE!），函数参数走 collectAggregate（引用里的文本忽略），
    // 裸引用走 resolveReference（文本保留缓存）。
    return { cellRef: { sheet: targetSheet, r: r1, c: c1 } };
  }
}

function toNumber(v) {
  if (typeof v === 'number') return finiteNumber(v);
  if (typeof v === 'string') throw new FormulaEvalError('#VALUE!');
  if (v && Array.isArray(v.range)) throw new FormulaEvalError('#VALUE!');
  throw new FormulaUnknown('expected a number');
}

// t="d" 的 ISO 8601 日期 -> Excel 序列号（1899-12-30 纪元）。
// 2024-01-15 = 45306；1900-01-01 = 1。Excel 把 1900 当闰年，
// 所以 1900-03-01 之前（序列号 < 61）要减 1。
function excelSerialFromDate(value) {
  const m = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?)?(Z|[+-]\d{2}:\d{2})?$/i
    .exec(String(value == null ? '' : value).trim());
  if (!m) return null;
  const y = Number(m[1]);
  const mo = Number(m[2]);
  const d = Number(m[3]);
  const hh = m[4] == null ? 0 : Number(m[4]);
  const mi = m[5] == null ? 0 : Number(m[5]);
  const ss = m[6] == null ? 0 : Number(m[6]);
  const frac = m[7] ? Number('0.' + m[7]) : 0;
  if (mo < 1 || mo > 12 || d < 1 || d > 31) return null;
  if (hh > 23 || mi > 59 || ss > 59) return null;
  let ms = Date.UTC(y, mo - 1, d, hh, mi, ss) + frac * 1000;
  const dt = new Date(ms);
  // 拒绝 2024-02-31 这种被 Date 归一化掉的非法日期。
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== mo - 1 || dt.getUTCDate() !== d) {
    return null;
  }
  if (m[8] && !/^Z$/i.test(m[8])) {
    const sign = m[8][0] === '-' ? -1 : 1;
    ms -= sign * (Number(m[8].slice(1, 3)) * 60 + Number(m[8].slice(4, 6))) * 60000;
  }
  let serial = (ms - Date.UTC(1899, 11, 30)) / 86400000;
  if (!Number.isFinite(serial)) return null;
  if (serial < 61) serial -= 1;
  return serial;
}

// 把聚合参数拆成四种口径（按 Excel 语义，引用与字面量走不同规则）：
//   numbers  SUM/AVERAGE/MIN/MAX 的数值：引用里的文本/逻辑值/空白忽略，
//            字面量 "5" 按数字算、字面量 "abc"/"" 是 #VALUE!、TRUE/FALSE 按 1/0。
//   count    COUNT：数字和「字面量逻辑值」各算 1；引用里的逻辑值忽略。
//   nonEmpty COUNTA：文本（含空串公式）、数字、逻辑值、错误都算非空。
//   blanks   COUNTBLANK：真空格 + 求值为空串的公式格。
function collectAggregate(name, args, api, currentSheet) {
  const wantNumbers = name === 'SUM' || name === 'AVERAGE'
    || name === 'MIN' || name === 'MAX';
  const wantCount = name === 'COUNT';
  const wantNonEmpty = name === 'COUNTA';
  const wantBlanks = name === 'COUNTBLANK';
  const acc = {
    numbers: wantNumbers ? [] : null,
    count: 0,
    nonEmpty: 0,
    blanks: 0,
  };

  if (wantBlanks) {
    // Excel 不接受 COUNTBLANK(字面量)，只接受区域/单格引用。
    for (const arg of args) {
      if (!(arg && Array.isArray(arg.range)) && !isCellRef(arg)) {
        throw new FormulaEvalError('#VALUE!');
      }
    }
  }

  const addNumber = (n) => {
    if (wantNumbers) acc.numbers.push(n);
    if (wantCount) acc.count++;
    if (wantNonEmpty) acc.nonEmpty++;
  };

  const addInfo = (info) => {
    switch (info.kind) {
      case 'number':
        addNumber(info.value);
        break;
      case 'logical':
        // 引用里的逻辑值：SUM/AVERAGE/MIN/MAX/COUNT 一律忽略；COUNTA 算非空。
        if (wantNonEmpty) acc.nonEmpty++;
        break;
      case 'text':
        if (wantNonEmpty) acc.nonEmpty++;
        if (wantBlanks && info.value === '') acc.blanks++;
        break;
      case 'error':
        if (wantNonEmpty) acc.nonEmpty++;
        // SUM/AVERAGE/MIN/MAX 传播错误；COUNT/COUNTA/COUNTBLANK 不传播。
        if (wantNumbers) throw new FormulaEvalError(info.code);
        break;
      case 'empty':
      default:
        if (wantBlanks) acc.blanks++;
        break;
    }
  };

  const collectRange = (arg) => {
    const target = arg.sheet != null ? arg.sheet : currentSheet;
    if (!target) throw new FormulaUnknown('range without sheet');
    const [r1, c1, r2, c2] = arg.range;
    const area = (r2 - r1 + 1) * (c2 - c1 + 1);
    if (!Number.isSafeInteger(area) || area > MAX_FORMULA_RANGE_CELLS) {
      throw new FormulaUnknown('formula range too large');
    }
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) addInfo(api.cellInfo(target, r, c));
    }
  };

  for (const arg of args) {
    if (arg === COUNT_ERROR_ARG) continue;
    if (typeof arg === 'number') {
      addNumber(finiteNumber(arg));
    } else if (typeof arg === 'boolean') {
      // 字面量逻辑值参与：SUM(TRUE)=1、COUNT(FALSE)=1、AVERAGE(TRUE,5)=3。
      if (wantNumbers) acc.numbers.push(arg ? 1 : 0);
      if (wantCount) acc.count++;
      if (wantNonEmpty) acc.nonEmpty++;
    } else if (typeof arg === 'string') {
      if (wantNumbers) {
        const s = arg.trim();
        const n = s === '' ? NaN : Number(s);
        if (!Number.isFinite(n)) throw new FormulaEvalError('#VALUE!');
        acc.numbers.push(n);
      }
      if (wantCount) {
        const s = arg.trim();
        if (s !== '' && Number.isFinite(Number(s))) acc.count++;
      }
      if (wantNonEmpty) acc.nonEmpty++;
    } else if (arg && Array.isArray(arg.range)) {
      collectRange(arg);
    } else if (isCellRef(arg)) {
      const ref = arg.cellRef;
      const target = ref.sheet != null ? ref.sheet : currentSheet;
      if (!target) throw new FormulaUnknown('cell ref without sheet');
      addInfo(api.cellInfo(target, ref.r, ref.c));
    } else {
      throw new FormulaUnknown('bad argument');
    }
  }
  return acc;
}

// COUNTIF/SUMIF：常见条件覆盖（数值、>n、>=n、<>n、text、=text、<>、""、
// * ? 通配、#错误值、TRUE/FALSE）。其余复杂条件按 unknown 保留缓存。
function requireRangeArg(arg, api, currentSheet) {
  if (arg && Array.isArray(arg.range)) {
    const target = arg.sheet != null ? arg.sheet : currentSheet;
    if (!target) throw new FormulaUnknown('range without sheet');
    return { sheet: target, range: arg.range };
  }
  if (isCellRef(arg)) {
    const ref = arg.cellRef;
    const target = ref.sheet != null ? ref.sheet : currentSheet;
    if (!target) throw new FormulaUnknown('cell ref without sheet');
    return { sheet: target, range: [ref.r, ref.c, ref.r, ref.c] };
  }
  throw new FormulaEvalError('#VALUE!');
}

function criteriaFromString(raw) {
  const s = String(raw);
  const m = /^(<=|>=|<>|=|<|>)([\s\S]*)$/.exec(s);
  const op = m ? m[1] : '=';
  const body = m ? m[2] : s;
  if (body === '') {
    // "" / "=" -> 空（含空串公式）；"<>" -> 非空。
    return op === '<>' ? { type: 'nonblank', op } : { type: 'blank', op: '=' };
  }
  if (/^-?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(body)) {
    return { type: 'number', op, value: Number(body) };
  }
  const err = normalizeXlError(body);
  if (err) return { type: 'error', op, value: err };
  if (/^(TRUE|FALSE)$/i.test(body)) {
    // "TRUE"/"FALSE" 条件被 Excel 当作逻辑值，只匹配逻辑 TRUE/FALSE；
    // 文本 "TRUE" 不匹配（实测 COUNTIF 单格文本=0、逻辑格=1）。
    return { type: 'logical', op, value: body.toUpperCase() === 'TRUE' };
  }
  return {
    type: 'text',
    op,
    value: body,
    wildcard: body.includes('*') || body.includes('?'),
  };
}

function criteriaFromArg(arg, api, currentSheet) {
  if (typeof arg === 'number') return { type: 'number', op: '=', value: arg };
  if (typeof arg === 'boolean') return { type: 'logical', op: '=', value: arg };
  if (typeof arg === 'string') return criteriaFromString(arg);
  if (isCellRef(arg)) {
    const ref = arg.cellRef;
    const target = ref.sheet != null ? ref.sheet : currentSheet;
    if (!target) throw new FormulaUnknown('cell ref without sheet');
    const info = api.cellInfo(target, ref.r, ref.c);
    if (info.kind === 'number') return { type: 'number', op: '=', value: info.value };
    if (info.kind === 'logical') return { type: 'logical', op: '=', value: info.value };
    if (info.kind === 'error') return { type: 'error', op: '=', value: info.code };
    if (info.kind === 'text') return criteriaFromString(info.value);
    return { type: 'blank', op: '=' };
  }
  throw new FormulaEvalError('#VALUE!');
}

function wildcardRegExp(pattern) {
  let out = '';
  for (const ch of String(pattern)) {
    if (ch === '*') out += '[\\s\\S]*';
    else if (ch === '?') out += '[\\s\\S]';
    else out += escapeReg(ch);
  }
  return new RegExp('^' + out + '$', 'i');
}

function matchCriteria(info, crit) {
  if (crit.type === 'blank') {
    return info.kind === 'empty' || (info.kind === 'text' && info.value === '');
  }
  if (crit.type === 'nonblank') {
    // Excel 实测 COUNTIF(range,"<>") 只排除真空格；="" 的公式格算“非空”（会数）。
    return info.kind !== 'empty';
  }
  const op = crit.op;
  if (op === '=' || op === '<>') {
    let eq = false;
    if (crit.type === 'number') {
      eq = info.kind === 'number' && info.value === crit.value;
    } else if (crit.type === 'logical') {
      eq = info.kind === 'logical' && info.value === crit.value;
    } else if (crit.type === 'error') {
      eq = info.kind === 'error' && info.code === crit.value;
    } else if (crit.type === 'text') {
      if (info.kind === 'text') {
        eq = crit.wildcard
          ? wildcardRegExp(crit.value).test(info.value)
          : info.value.toLowerCase() === crit.value.toLowerCase();
      }
    }
    if (op === '=') return eq;
    // "<>10" 把空白/文本/错误都算作“不等于 10”（Excel 实测 COUNTIF=7/8）。
    return !eq;
  }
  // > >= < <= 只比较数字；文本、逻辑值、空白都不匹配。
  if (crit.type !== 'number' || info.kind !== 'number') return false;
  switch (op) {
    case '>': return info.value > crit.value;
    case '>=': return info.value >= crit.value;
    case '<': return info.value < crit.value;
    case '<=': return info.value <= crit.value;
    default: return false;
  }
}

function applyConditional(name, args, api, sheet) {
  const isSum = name === 'SUMIF';
  if (args.length < 2) throw new FormulaUnknown('bad ' + name);
  if (args.length > (isSum ? 3 : 2)) throw new FormulaEvalError('#VALUE!');
  const critRange = requireRangeArg(args[0], api, sheet);
  const crit = criteriaFromArg(args[1], api, sheet);
  // 只实现数值的大小比较；文本字典序比较等复杂条件按 unknown 保留缓存，
  // 宁可回旧值也不写一个可能错 0。
  if (crit.op !== '=' && crit.op !== '<>' && crit.type !== 'number') {
    throw new FormulaUnknown('unsupported criteria: ' + crit.op);
  }
  const sumRange = isSum
    ? (args.length > 2 ? requireRangeArg(args[2], api, sheet) : critRange)
    : null;
  const [r1, c1, r2, c2] = critRange.range;
  const area = (r2 - r1 + 1) * (c2 - c1 + 1);
  if (!Number.isSafeInteger(area) || area > MAX_FORMULA_RANGE_CELLS) {
    throw new FormulaUnknown('formula range too large');
  }
  let total = 0;
  let hits = 0;
  for (let r = r1; r <= r2; r++) {
    for (let c = c1; c <= c2; c++) {
      const info = api.cellInfo(critRange.sheet, r, c);
      if (!matchCriteria(info, crit)) continue;
      if (!isSum) { hits++; continue; }
      // SUMIF 只累加匹配位置上的数字；文本/逻辑值/空白忽略，错误值传播。
      const sr = sumRange.range[0] + (r - r1);
      const sc = sumRange.range[1] + (c - c1);
      const sv = api.cellInfo(sumRange.sheet, sr, sc);
      if (sv.kind === 'number') total += sv.value;
      else if (sv.kind === 'error') throw new FormulaEvalError(sv.code);
    }
  }
  return isSum ? total : hits;
}

function applyFunction(name, args, api, sheet) {
  if (name === 'COUNTIF' || name === 'SUMIF') {
    return applyConditional(name, args, api, sheet);
  }
  const acc = collectAggregate(name, args, api, sheet);
  switch (name) {
    case 'SUM':
      return acc.numbers.reduce((a, b) => a + b, 0);
    case 'AVERAGE':
      if (!acc.numbers.length) throw new FormulaEvalError('#DIV/0!');
      return acc.numbers.reduce((a, b) => a + b, 0) / acc.numbers.length;
    case 'MIN': {
      if (!acc.numbers.length) return 0;
      let out = acc.numbers[0];
      for (const n of acc.numbers) if (n < out) out = n;
      return out;
    }
    case 'MAX': {
      if (!acc.numbers.length) return 0;
      let out = acc.numbers[0];
      for (const n of acc.numbers) if (n > out) out = n;
      return out;
    }
    case 'COUNT':
      return acc.count;
    case 'COUNTA':
      return acc.nonEmpty;
    case 'COUNTBLANK':
      return acc.blanks;
    default:
      // 不支持的函数按 unknown 处理：保留文件原有缓存，绝不写 0。
      throw new FormulaUnknown('unsupported function ' + name);
  }
}

// 工作簿级求值：所有表解析完再统一算，跨表引用才有地方查。
// 单表各自求值无法处理 明细!C2 = 预算!E2，也解释不了为什么原来会算出 0。
function evaluateWorkbookFormulas(sheets) {
  const byName = new Map();
  for (const sheet of sheets.values()) {
    const name = String(sheet.name);
    if (!byName.has(name)) byName.set(name, sheet);
    const lower = name.toLowerCase();
    if (!byName.has(lower)) byName.set(lower, sheet);
  }

  function resolveSheet(name) {
    const raw = String(name);
    if (byName.has(raw)) return byName.get(raw);
    return byName.get(raw.toLowerCase()) || null;
  }

  const memo = new Map();
  const visiting = new Set();

  function cellAt(sheet, r, c) {
    return sheet.cells[r + ':' + c];
  }

  function evalFormulaCell(sheet, r, c, cell) {
    const key = sheet.id + ':' + r + ':' + c;
    if (memo.has(key)) return memo.get(key);
    if (visiting.has(key)) throw new FormulaUnknown('formula cycle at ' + key);
    if (!cell || cell.f == null) throw new FormulaUnknown('not a formula cell');
    visiting.add(key);
    let result;
    try {
      const parser = new FormulaParser(cell.f, api, sheet);
      let value = parser.parse();
      if (isCellRef(value)) {
        value = resolveReference(value.cellRef.sheet, value.cellRef.r, value.cellRef.c);
      }
      if (typeof value === 'number' && Number.isFinite(value)) {
        result = { status: 'number', value };
      } else if (typeof value === 'boolean') {
        result = { status: 'logical', value };
      } else if (typeof value === 'string') {
        result = { status: 'text', value };
      } else {
        result = { status: 'unknown', reason: 'non-numeric result' };
      }
    } catch (err) {
      if (err instanceof FormulaEvalError) {
        result = { status: 'error', code: err.code };
      } else {
        result = {
          status: 'unknown',
          reason: err && err.message ? err.message : 'unresolved formula',
        };
      }
    } finally {
      visiting.delete(key);
    }
    memo.set(key, result);
    return result;
  }

  function getNumeric(sheet, r, c) {
    const cell = cellAt(sheet, r, c);
    if (!cell) return 0;
    if (cell.f != null) {
      const res = evalFormulaCell(sheet, r, c, cell);
      if (res.status === 'number') return res.value;
      if (res.status === 'error') throw new FormulaEvalError(res.code);
      // 公式求值出逻辑值/数字文本时，算术上下文按 Excel 强转。
      if (res.status === 'logical') return res.value ? 1 : 0;
      if (res.status === 'text') {
        const s = String(res.value).trim();
        if (s !== '') {
          const n = Number(s);
          if (Number.isFinite(n)) return n;
        }
        throw new FormulaEvalError('#VALUE!');
      }
      // 依赖的公式没可靠值：整条链都不能假装是 0。
      throw new FormulaUnknown('unresolved formula ' + sheet.name + '!' + (r + 1));
    }
    // 存在的空单元格（只有样式没值）在算术里就是 0，和 Excel 一致。
    if (cell.v == null) return 0;
    if (cell.t === 'e') throw new FormulaEvalError(normalizeXlError(cell.v) || '#VALUE!');
    if (cell.t === 'n' && typeof cell.v === 'number' && Number.isFinite(cell.v)) return cell.v;
    if (cell.t === 'b') return cell.v ? 1 : 0;
    // t="d" 的 ISO 日期：按 Excel 序列号参与数值运算（2024-01-15 -> 45306）。
    if (cell.t === 'd') {
      const serial = excelSerialFromDate(cell.v);
      if (serial != null) return serial;
      throw new FormulaEvalError('#VALUE!');
    }
    // 文本格参与算术：Excel 先尝试转数字，转不了就是确定的 #VALUE!。
    // 这是可复现的错误值，必须写 t='e'，不能当“求不出来”保留旧缓存。
    if (typeof cell.v === 'string') {
      const s = cell.v.trim();
      if (s !== '') {
        const n = Number(s);
        if (Number.isFinite(n)) return n;
      }
    }
    throw new FormulaEvalError('#VALUE!');
  }

  // 裸引用（公式就是 =A1）：Excel 原样返回文本，但本引擎表示不了文本，
  // 按 unknown 保留文件缓存；数字/错误值照常求值。
  function resolveReference(sheet, r, c) {
    const cell = cellAt(sheet, r, c);
    if (!cell) return 0;
    if (cell.f != null) {
      const res = evalFormulaCell(sheet, r, c, cell);
      if (res.status === 'number') return res.value;
      if (res.status === 'error') throw new FormulaEvalError(res.code);
      throw new FormulaUnknown('unresolved formula ' + sheet.name + '!' + (r + 1));
    }
    if (cell.v == null) return 0;
    if (cell.t === 'e') throw new FormulaEvalError(normalizeXlError(cell.v) || '#VALUE!');
    if (cell.t === 'n' && typeof cell.v === 'number' && Number.isFinite(cell.v)) return cell.v;
    if (cell.t === 'b') return cell.v ? 1 : 0;
    throw new FormulaUnknown('text result from reference');
  }

  // 单元格求值后的“值类型”，供聚合函数按 Excel 的引用语义处理：
  // 引用里的逻辑值/文本/空白不参与 SUM/COUNT，但 COUNTA/COUNTBLANK/COUNTIF 需要它们；
  // 错误值由各函数自己决定传播（SUM 系列）还是忽略（COUNT 系列）。
  // 公式求值出文本/空串时返回 text（空串 value === ''），不再整条聚合回退缓存。
  function cellInfo(sheet, r, c) {
    const cell = cellAt(sheet, r, c);
    if (!cell) return { kind: 'empty' };
    if (cell.f != null) {
      const res = evalFormulaCell(sheet, r, c, cell);
      if (res.status === 'number') return { kind: 'number', value: res.value };
      if (res.status === 'error') return { kind: 'error', code: res.code };
      if (res.status === 'logical') return { kind: 'logical', value: res.value };
      if (res.status === 'text') return { kind: 'text', value: res.value };
      throw new FormulaUnknown('unresolved formula ' + sheet.name + '!' + (r + 1));
    }
    if (cell.v == null) return { kind: 'empty' };
    if (cell.t === 'e') return { kind: 'error', code: normalizeXlError(cell.v) || '#VALUE!' };
    if (cell.t === 'n' && typeof cell.v === 'number' && Number.isFinite(cell.v)) {
      return { kind: 'number', value: cell.v };
    }
    if (cell.t === 'b') return { kind: 'logical', value: cell.v === true };
    if (cell.t === 'd') {
      const serial = excelSerialFromDate(cell.v);
      if (serial != null) return { kind: 'number', value: serial };
      return { kind: 'text', value: String(cell.v) };
    }
    return { kind: 'text', value: typeof cell.v === 'string' ? cell.v : String(cell.v) };
  }

  const api = { getNumeric, cellInfo, resolveSheet };

  for (const sheet of sheets.values()) {
    for (const [key, cell] of Object.entries(sheet.cells)) {
      if (cell.f == null) continue;
      const [r, c] = key.split(':').map(Number);
      const res = evalFormulaCell(sheet, r, c, cell);
      if (res.status === 'number') {
        cell.v = res.value;
        cell.t = 'n';
        if (cell.formulaOnly) delete cell.formulaOnly;
      } else if (res.status === 'error') {
        cell.v = res.code;
        cell.t = 'e';
        if (cell.formulaOnly) delete cell.formulaOnly;
      } else {
        // 保留原缓存 v/t；v 为 null 时 mcp 的现有公式分支会报 formulaOnly。
        cell.formulaOnly = true;
      }
    }
  }
}

// 合并区裁剪 + 已用区域计数。必须在工作簿级公式求值之后做：
// 合并只影响显示层格子存在性，公式求值要先看到完整 cells（保持原有顺序语义）。
function finalizeWorksheet(sheet) {
  let coveredTotal = 0;
  for (const m of sheet.merges) {
    const { area } = assertMergeRange(m);
    coveredTotal += Math.max(0, area - 1);
    if (coveredTotal > MAX_COVERED_CELLS) {
      throw mergeRangeError('merged cells too many: over ' + MAX_COVERED_CELLS
        + ' covered cells');
    }
    for (let r = m.r1; r <= m.r2; r++) {
      for (let c = m.c1; c <= m.c2; c++) {
        if (r === m.r1 && c === m.c1) continue;
        delete sheet.cells[r + ':' + c];
      }
    }
  }

  // 已用区域 + 1 行/列余量（0 基最大下标 + 2），web 端依赖这个约定。
  let maxR = -1;
  let maxC = -1;
  for (const key of Object.keys(sheet.cells)) {
    const [r, c] = key.split(':').map(Number);
    if (r > maxR) maxR = r;
    if (c > maxC) maxC = c;
  }
  sheet.rowCount = maxR >= 0 ? maxR + 2 : 1;
  sheet.colCount = maxC >= 0 ? maxC + 2 : 1;
  // 只加不改：真实已用行/列数（不含余量），空表为 0。
  sheet.usedRows = maxR >= 0 ? maxR + 1 : 0;
  sheet.usedCols = maxC >= 0 ? maxC + 1 : 0;
}

function parseWorksheet(xmlText, id, name, index, sharedStrings) {
  const sheet = {
    id,
    name,
    index,
    rowCount: 1,
    colCount: 1,
    colWidths: {},
    rowHeights: {},
    colMeta: [],      // 原始 <col>：{ min, max, attrs }，hidden/style/outlineLevel… 原样保留
    rowMeta: {},      // 原始 <row> 属性串，按 0 基行号存，写回时克隆
    merges: [],
    cells: {},
  };
  if (!xmlText) return sheet;

  // <cols><col min max width hidden style …> —— 1 基转 0 基，字符宽转 px。
  // 即使没有 width（纯隐藏/带样式的列）也要收进 colMeta，否则回写会丢属性。
  eachElement(elementBody(xmlText, 'cols'), 'col', (a, _inner, rawAttrs) => {
    const min = Math.max(1, Number(a.min) || 1);
    const max = Math.max(min, Number(a.max) || min);
    sheet.colMeta.push({ min, max, attrs: String(rawAttrs || '').trim() });
    const width = Number(a.width);
    if (!Number.isFinite(width)) return;
    const px = Math.round(width * 7 + 5);
    for (let i = min; i <= max; i++) sheet.colWidths[i - 1] = px;
  });

  // <sheetData> 里逐行扫单元格：
  //   - <row hidden style outlineLevel collapsed> 的原始属性收进 rowMeta；
  //   - <c> 没有 r 属性时，按行内顺序补位（前一个格子列号 +1）。
  const sheetData = elementBody(xmlText, 'sheetData');
  let lastRow = -1;
  eachElement(sheetData, 'row', (a, rowInner, rowRaw) => {
    let r = Number(a.r) - 1;
    if (!Number.isFinite(r) || r < 0) r = lastRow + 1; // 行号缺失时顺序补位
    lastRow = r;

    const rowAttrs = String(rowRaw || '').trim();
    if (rowAttrs) sheet.rowMeta[r] = rowAttrs;
    if (a.ht != null && Number.isFinite(Number(a.ht))) {
      sheet.rowHeights[r] = Math.round((Number(a.ht) * 96) / 72);
    }

    let prevC = -1;
    eachElement(rowInner, 'c', (ca, inner) => {
      const parsed = parseCellRef(ca.r);
      let rr;
      let cc;
      if (parsed) {
        rr = parsed.r;
        cc = parsed.c;
      } else {
        // 无 r 的 <c>：同一行里接在前一个格子后面，不能整格丢掉。
        rr = r;
        cc = prevC + 1;
      }
      prevC = cc;
      const key = rr + ':' + cc;

      const rawV = firstTagText(inner, 'v');
      const fTag = parseFormulaTag(inner);
      const f = fTag ? fTag.text : null;

      const tAttr = ca.t || null;
      let v = null;
      let t = 'n';

      if (tAttr === 's') {
        const idx = Number(rawV);
        v = Number.isInteger(idx) && idx >= 0 && idx < sharedStrings.length
          ? sharedStrings[idx]
          : null;
        t = 's';
      } else if (tAttr === 'inlineStr') {
        v = textFromStringItem(inner);
        t = 's';
      } else if (tAttr === 'str') {
        v = rawV == null ? null : decodeXml(rawV);
        t = 's';
      } else if (tAttr === 'b') {
        const s = rawV == null ? '' : decodeXml(rawV).trim().toLowerCase();
        v = s === '1' || s === 'true';
        t = 'b';
      } else if (tAttr === 'e') {
        v = rawV == null ? null : decodeXml(rawV);
        t = 'e';
      } else if (tAttr === 'd') {
        // ISO 8601 日期：按字符串保留，绝不 Number() 成 NaN 或数字。
        v = rawV == null ? null : decodeXml(rawV).trim();
        t = 'd';
      } else {
        const s = rawV == null ? '' : decodeXml(rawV).trim();
        if (s === '') {
          v = null;
        } else {
          const n = Number(s);
          v = Number.isFinite(n) ? n : s;
        }
        t = 'n';
      }

      const sAttr = ca.s == null || ca.s === '' ? null : Number(ca.s);
      const cell = {
        v,
        f,
        s: Number.isFinite(sAttr) ? sAttr : null,
        t,
      };
      // 共享/数组/数据表公式的属性（t/ref/si…）必须原样留着，回写靠它还原 <f/>。
      if (fTag && Object.keys(fTag.attrs).length) cell.fAttrs = fTag.attrs;
      sheet.cells[key] = cell;
    });
  });

  // <mergeCells><mergeCell ref="A1:D1"/> —— 这里只解析，裁剪留到所有表
  // 的公式都求值完再做（公式求值要看到完整的 cells，保持原有顺序语义）。
  eachElement(elementBody(xmlText, 'mergeCells'), 'mergeCell', (a) => {
    const m = parseRangeRef(a.ref);
    if (m) sheet.merges.push(m);
  });

  return sheet;
}

function resolvePartPath(baseDir, target) {
  const raw = String(target || '').replace(/\\/g, '/').trim();
  if (!raw) return null;
  if (raw.startsWith('/')) return raw.replace(/^\/+/, '');
  const stack = raw.startsWith('xl/') ? [] : String(baseDir || '').split('/').filter(Boolean);
  for (const seg of raw.split('/')) {
    if (!seg || seg === '.') continue;
    if (seg === '..') stack.pop();
    else stack.push(seg);
  }
  return stack.join('/');
}

function looksLikeUtf16(bytes) {
  if (!bytes || bytes.length < 2) return false;
  const b0 = bytes[0];
  const b1 = bytes[1];
  return (b0 === 0xff && b1 === 0xfe) || (b0 === 0xfe && b1 === 0xff);
}

function bytesToText(bytes) {
  if (!bytes) return '';
  if (looksLikeUtf16(bytes)) {
    return Buffer.from(bytes).toString(bytes[0] === 0xff ? 'utf16le' : 'utf16le').replace(/^﻿/, '');
  }
  return Buffer.from(bytes).toString('utf8').replace(/^﻿/, '');
}

function parseMeta(coreXml) {
  const meta = { title: null, author: null };
  if (!coreXml) return meta;
  const title = firstTagText(coreXml, 'dc:title');
  const author = firstTagText(coreXml, 'dc:creator');
  if (title != null) meta.title = decodeXml(title).trim() || null;
  if (author != null) meta.author = decodeXml(author).trim() || null;
  return meta;
}

/**
 * 读取 xlsx。
 * @param {Uint8Array|Buffer} buf
 * @returns {{wb: object, sheets: Map<string, object>, files: Map<string, Uint8Array>, xml: Map<string, string>}}
 */
export function readXlsx(buf) {
  const files = unzip(buf);
  const getText = (path) => {
    const bytes = files.get(path);
    return bytes ? bytesToText(bytes) : '';
  };

  const wbPath = 'xl/workbook.xml';
  const relsPath = 'xl/_rels/workbook.xml.rels';
  const stylesPath = 'xl/styles.xml';
  const sstPath = 'xl/sharedStrings.xml';
  const corePath = 'docProps/core.xml';

  const wbText = getText(wbPath);
  if (!wbText) throw new Error('xlsx: missing xl/workbook.xml');

  // rels: Id -> Target
  const rels = new Map();
  eachElement(getText(relsPath), 'Relationship', (a) => {
    if (a.Id != null && a.Target != null) rels.set(a.Id, a.Target);
  });

  const styles = parseStyles(getText(stylesPath));
  const sharedStrings = parseSharedStrings(getText(sstPath));

  const sheetList = [];
  const sheets = new Map();

  eachElement(elementBody(wbText, 'sheets'), 'sheet', (a) => {
    const index = sheetList.length;
    const id = 's' + index;
    const name = a.name != null ? a.name : 'Sheet' + (index + 1);
    const relId = a['r:id'] || a['relationshipId'] || a['id'];
    const target = rels.get(relId);
    const partPath = resolvePartPath('xl', target);
    if (!partPath) throw new Error('xlsx: sheet "' + name + '" has no relationship target');
    const xmlText = getText(partPath);
    if (!xmlText) throw new Error('xlsx: missing worksheet part ' + partPath);

    const sheet = parseWorksheet(xmlText, id, name, index, sharedStrings);
    sheets.set(id, sheet);
    sheetList.push({ id, name, index, partPath });
  });

  // 所有表都解析完再统一求值：跨表引用（明细!C2 = 预算!E2）必须能看到整本工作簿。
  evaluateWorkbookFormulas(sheets);
  // 公式求值之后再裁剪合并区、算已用行列，和原来的时序一致。
  for (const sheet of sheets.values()) finalizeWorksheet(sheet);

  const xml = new Map();
  const keep = (path) => {
    const text = getText(path);
    if (text) xml.set(path, text);
  };
  keep(wbPath);
  keep(relsPath);
  keep(stylesPath);
  keep(sstPath);
  keep(corePath);
  keep('docProps/app.xml');
  for (const s of sheetList) keep(s.partPath);

  // workbook.xml 里不保留 partPath（契约只允许 id/name/index）。
  const wb = {
    kind: 'xlsx',
    rev: 1,
    meta: parseMeta(getText(corePath)),
    sheets: sheetList.map(({ id, name, index }) => ({ id, name, index })),
    styles,
  };

  return { wb, sheets, files, xml };
}

export default readXlsx;
