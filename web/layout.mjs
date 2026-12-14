// web/layout.mjs
// 布局引擎：twip 模型 -> CSS px 的页面 item 流。
// 纯模块，顶层不引用 document/window；字体测量全部通过 opts.measure 注入。
//
// 导出：
//   layoutDocument(doc, opts) -> { pages, blockMap }
//   DEFAULT_MEASURE(text, fontSpec) -> number   (node/无 canvas 环境下的兜底估算)

import { twipToPx, halfPtToPx, emuToPx } from '../core/units.mjs';
import { DEFAULT_PARA_STYLE } from '../core/model.mjs';

const EPS = 0.01;

// CJK 字符（含日韩、全角、CJK 标点）
const CJK_RE =
  /[⺀-⿿　-〿぀-ヿ㄀-ㄯㆠ-ㆿ㐀-䶿一-鿿豈-﫿︰-﹏＀-￯]/;
// 排版标点（弯引号、省略号、破折号等不在 CJK 区段里，单独列出来，保证逐字可断）
const PUNCT_RE = /[‐-‧‰-⁞«»、-〿]/;

const FORBIDDEN_START = new Set([...'，。、；：？！）】」』》〉”’…～％']);
const FORBIDDEN_END = new Set([...'（【「『《〈“‘']);

function isCJKChar(ch) {
  return CJK_RE.test(ch);
}
function isBreakableChar(ch) {
  return CJK_RE.test(ch) || PUNCT_RE.test(ch);
}

// 中西文间距（P0）：中文（含日韩汉字/假名）与拉丁字母/数字相邻时，布局层补 0.25em。
// 绝不往文本里插空格字符：宽度只加在 token 之间，同一 run 内和跨 run 都生效。
const CJK_IDEO_RE = /[\u3400-\u4DBF\u4E00-\u9FFF\uF900-\uFAFF\u3040-\u30FF\uAC00-\uD7AF]/;
const LATIN_ALNUM_RE = /[A-Za-z0-9\u00C0-\u024F]/;
const CJK_LATIN_GAP_EM = 0.25;

function isCJKIdeograph(ch) {
  return !!ch && CJK_IDEO_RE.test(ch);
}
function isLatinAlnum(ch) {
  return !!ch && LATIN_ALNUM_RE.test(ch);
}
function firstCharOf(t) {
  return t && t.text ? t.text[0] : '';
}
function lastCharOf(t) {
  return t && t.text ? t.text[t.text.length - 1] : '';
}
function applyCjkLatinGaps(tokens) {
  for (let i = 1; i < tokens.length; i += 1) {
    const prev = tokens[i - 1];
    const cur = tokens[i];
    if (!prev || !cur) continue;
    if (prev.isSpace || cur.isSpace || prev.isBreak || cur.isBreak) continue;
    const a = lastCharOf(prev);
    const b = firstCharOf(cur);
    const pair = (isCJKIdeograph(a) && isLatinAlnum(b))
      || (isLatinAlnum(a) && isCJKIdeograph(b));
    if (pair) {
      cur.gapBefore = (Number(cur.fontSizePx) || 12) * CJK_LATIN_GAP_EM;
    }
  }
}

// ---------------------------------------------------------------------------
// 默认测量：CJK 1em，西文 0.5em，空格 0.25em，制表符 1em
// ---------------------------------------------------------------------------
export const DEFAULT_MEASURE = (text, fontSpec = {}) => {
  const size = Number(fontSpec && fontSpec.size) || 12;
  let w = 0;
  for (const ch of String(text == null ? '' : text)) {
    if (ch === '\n') continue;
    if (ch === '\t') { w += size; continue; }
    if (ch === ' ') { w += size * 0.25; continue; }
    if (isBreakableChar(ch)) { w += size; continue; }
    w += size * 0.5;
  }
  return w;
};

// 字宽缓存：measureText 是排版最贵的调用，同一个 (字, 字体) 会重复量几千次。
// 按「基础测量函数」的身份各存一份；缓存里存未加字距的原始宽度。
const measureCaches = new WeakMap();

function measureCacheFor(fn) {
  let m = measureCaches.get(fn);
  if (!m) {
    m = new Map();
    measureCaches.set(fn, m);
  }
  return m;
}

function specKey(spec) {
  if (!spec) return '';
  return `${spec.family || ''}|${spec.size || ''}|${spec.bold ? 1 : 0}|${spec.italic ? 1 : 0}`;
}

function makeMeasure(opts) {
  const base = typeof opts.measure === 'function' ? opts.measure : DEFAULT_MEASURE;
  const ls = Number(opts.letterSpacing) || 0;
  const cache = measureCacheFor(base);
  return (text, spec) => {
    const s = String(text == null ? '' : text);
    if (!s) return 0;
    const key = specKey(spec) + '\u0000' + s;
    let w;
    if (cache.has(key)) {
      w = cache.get(key);
    } else {
      try {
        w = base(s, spec);
      } catch {
        w = DEFAULT_MEASURE(s, spec);
      }
      if (!Number.isFinite(w)) w = DEFAULT_MEASURE(s, spec);
      if (cache.size > 200000) cache.clear();
      cache.set(key, w);
    }
    if (ls) w += ls * s.length;
    return Math.max(0, w);
  };
}

// ---------------------------------------------------------------------------
// 样式解析
// ---------------------------------------------------------------------------
function assignDefined(target, src) {
  if (!src) return target;
  for (const k of Object.keys(src)) {
    const v = src[k];
    if (v !== undefined && v !== null) target[k] = v;
  }
  return target;
}

function mergeStyleChain(styles, styleId, seen = new Set()) {
  if (!styleId || !styles || !styles[styleId] || seen.has(styleId)) return {};
  seen.add(styleId);
  const s = styles[styleId] || {};
  const parent = s.basedOn ? mergeStyleChain(styles, s.basedOn, seen) : {};
  return assignDefined({ ...parent }, s);
}

function resolveParaStyle(doc, block) {
  const styles = (doc && doc.styles) || {};
  const normal = mergeStyleChain(styles, 'Normal');
  const st = { ...DEFAULT_PARA_STYLE };
  assignDefined(st, normal);
  if (block && block.pStyle) assignDefined(st, mergeStyleChain(styles, block.pStyle));
  if (block) {
    if (block.align != null) st.align = block.align;
    if (block.indentLeft != null) st.indentLeft = block.indentLeft;
    // firstLineChars 是 1/100 字符，具体像素要按字号算，留到 buildParaLines。
    // 段落直设优先于样式；paragraph 里两者只会留一个。
    if (block.indentFirstChars != null) {
      st.indentFirstChars = block.indentFirstChars;
      st.indentFirst = 0;
    } else if (block.indentFirst != null) {
      st.indentFirst = block.indentFirst;
      st.indentFirstChars = null;
    }
    if (block.indentRight != null) st.indentRight = block.indentRight;
    if (block.spaceBefore != null) st.spaceBefore = block.spaceBefore;
    if (block.spaceAfter != null) st.spaceAfter = block.spaceAfter;
    // 段落级行距优先于样式（工具栏改了行距只影响这一段）
    if (block.lineRule != null) st.lineRule = block.lineRule;
    if (block.lineValue != null) st.lineValue = block.lineValue;
  }
  return st;
}

function normalizeColor(c) {
  if (!c || c === 'auto') return '000000';
  let s = String(c).trim().replace(/^#/, '');
  if (/^[0-9a-fA-F]{6}$/.test(s)) return s.toUpperCase();
  if (/^[0-9a-fA-F]{3}$/.test(s)) {
    s = s.split('').map((x) => x + x).join('');
    return s.toUpperCase();
  }
  return '000000';
}

function normalizeAlign(a) {
  if (a === 'both' || a === 'distribute') return 'justify';
  if (a === 'center' || a === 'right' || a === 'justify') return a;
  return 'left';
}

function resolveRun(run, st) {
  const sizeHalf = run.size != null ? run.size : st.size != null ? st.size : 21;
  const sizePx = halfPtToPx(Number(sizeHalf) || 21);
  const family = (run.font != null ? run.font : st.font) || 'serif';
  const bold = run.bold === true || (run.bold == null && st.bold === true);
  const italic = run.italic === true || (run.italic == null && st.italic === true);
  let underline = run.underline === true || (run.underline == null && st.underline === true);
  let color = normalizeColor(run.color != null ? run.color : st.color);
  // 超链接统一蓝色 + 下划线（Word 默认观感），不依赖源文档有没有写 rPr。
  const link = run.link && typeof run.link === 'object' ? run.link : null;
  if (link) {
    underline = true;
    color = '0563C1';
  }
  return {
    text: run.text == null ? '' : String(run.text),
    sizePx,
    bold,
    italic,
    underline,
    color,
    link,
    spec: { family, size: sizePx, bold, italic },
  };
}

// ---------------------------------------------------------------------------
// 断行：token 化
// token = { type, text, width, runIndex, charStart, charEnd, fontSizePx,
//           chars, isSpace?, isBreak? }
// ---------------------------------------------------------------------------
function tokenize(runsInfo, measure) {
  const tokens = [];

  for (let ri = 0; ri < runsInfo.length; ri += 1) {
    const info = runsInfo[ri];
    const text = info.text;
    const spec = info.spec;
    let word = null;

    const flushWord = () => {
      if (word) {
        tokens.push(word);
        word = null;
      }
    };

    for (let ci = 0; ci < text.length; ci += 1) {
      const ch = text[ci];

      if (ch === '\n') {
        flushWord();
        tokens.push({
          type: 'break', isBreak: true, text: '\n', width: 0,
          runIndex: ri, charStart: ci, charEnd: ci + 1, chars: [], fontSizePx: info.sizePx,
        });
        continue;
      }

      if (ch === '\t') {
        flushWord();
        tokens.push({
          type: 'space', isSpace: true, text: '\t',
          width: measure('\t', spec),
          runIndex: ri, charStart: ci, charEnd: ci + 1, chars: ['\t'], fontSizePx: info.sizePx,
        });
        continue;
      }

      if (ch === ' ') {
        flushWord();
        const prev = tokens[tokens.length - 1];
        if (prev && prev.isSpace && prev.runIndex === ri && prev.charEnd === ci) {
          prev.text += ' ';
          prev.charEnd = ci + 1;
          prev.chars.push(' ');
          prev.width = measure(prev.text, spec);
        } else {
          tokens.push({
            type: 'space', isSpace: true, text: ' ',
            width: measure(' ', spec),
            runIndex: ri, charStart: ci, charEnd: ci + 1, chars: [' '], fontSizePx: info.sizePx,
          });
        }
        continue;
      }

      if (isBreakableChar(ch)) {
        flushWord();
        tokens.push({
          type: 'char', text: ch, width: measure(ch, spec),
          runIndex: ri, charStart: ci, charEnd: ci + 1, chars: [ch], fontSizePx: info.sizePx,
        });
        continue;
      }

      // 西文/数字串：连续非空白、非 CJK、非断点字符整体作为一个 token，绝不拆
      if (word) {
        word.text += ch;
        word.chars.push(ch);
        word.charEnd = ci + 1;
      } else {
        word = {
          type: 'word', text: ch, width: 0,
          runIndex: ri, charStart: ci, charEnd: ci + 1, chars: [ch], fontSizePx: info.sizePx,
        };
      }
      word.width = measure(word.text, spec);
    }

    flushWord();
  }

  return tokens;
}

// 超长单词硬断：按字符切块，每块宽度 <= avail
function splitTokenToFit(token, avail, measure, spec) {
  const chars = token.chars && token.chars.length ? token.chars : [...token.text];
  const chunks = [];
  let cur = [];
  let w = 0;
  for (const ch of chars) {
    const cw = measure(ch, spec);
    if (cur.length && avail > 0 && w + cw > avail + EPS) {
      chunks.push(cur);
      cur = [];
      w = 0;
    }
    cur.push(ch);
    w += cw;
  }
  if (cur.length) chunks.push(cur);

  let idx = token.charStart;
  return chunks.map((chunk, ci) => {
    const text = chunk.join('');
    const t = {
      ...token,
      text,
      gapBefore: ci === 0 ? (token.gapBefore || 0) : 0,
      chars: chunk,
      charStart: idx,
      charEnd: idx + chunk.length,
      width: measure(text, spec),
    };
    idx += chunk.length;
    return t;
  });
}

// 断点调整：行首禁则 + 行尾禁则
function adjustBreak(tokens, start, k) {
  let guard = 0;
  const maxGuard = tokens.length + 8;
  while (guard < maxGuard) {
    guard += 1;
    let changed = false;

    // 行尾禁则：当前行最后一个 token 是开括号/开引号
    const last = tokens[k - 1];
    if (last && !last.isSpace && k < tokens.length && FORBIDDEN_END.has(lastCharOf(last))) {
      if (k - 1 > start) k -= 1;
      else k += 1;
      changed = true;
    }

    if (!changed && k < tokens.length) {
      // 行首禁则：下一行第一个非空白字符是禁则字符
      let nk = k;
      while (nk < tokens.length && tokens[nk].isSpace) nk += 1;
      const next = tokens[nk];
      if (next && FORBIDDEN_START.has(firstCharOf(next))) {
        if (k - 1 > start) k -= 1;
        else k += 1;
        changed = true;
      }
    }

    if (!changed) break;
  }
  if (k <= start) k = start + 1;
  if (k > tokens.length) k = tokens.length;
  return k;
}

function computeLineHeight(st, fontSizePx) {
  const rule = st.lineRule || 'auto';
  const raw = Number(st.lineValue);
  const lv = Number.isFinite(raw) ? raw : 240;
  const auto = (lv / 240) * fontSizePx * 1.3;
  if (rule === 'exact') return twipToPx(lv);
  if (rule === 'atLeast') return Math.max(auto, twipToPx(lv));
  return auto;
}

// ---------------------------------------------------------------------------
// 段落行缓存
//
// 全量重排最贵的是每段重新 token 化 + 量字。文档里通常只有一段在变，
// 其余段落的断行结果可以按「块内容 + 可用宽度 + 生效样式」复用。
// 命中时只克隆行对象（placement 会写 line.y/baseline/align），token 数组只读共享。
// ---------------------------------------------------------------------------
const paraCaches = new WeakMap();   // doc -> Map(blockId -> { sig, built })
const docTokens = new WeakMap();
let nextDocToken = 1;

function docToken(doc) {
  if (!doc || typeof doc !== 'object') return 0;
  let id = docTokens.get(doc);
  if (!id) {
    id = nextDocToken++;
    docTokens.set(doc, id);
  }
  return id;
}

function paraCacheFor(doc) {
  let m = paraCaches.get(doc);
  if (!m) {
    m = new Map();
    paraCaches.set(doc, m);
  }
  return m;
}

function hashString(h, str) {
  const s = String(str == null ? '' : str);
  for (let i = 0; i < s.length; i += 1) {
    h = Math.imul(h ^ s.charCodeAt(i), 16777619);
  }
  return h >>> 0;
}

function blockLayoutSig(doc, block, width, st, ls) {
  let h = 2166136261;
  h = hashString(h, String(docToken(doc)));
  h = hashString(h, String(Math.round(width * 1000)));
  h = hashString(h, String(Math.round((Number(ls) || 0) * 1000)));
  h = hashString(h, String(st.size == null ? '' : st.size));
  h = hashString(h, String(st.lineRule == null ? '' : st.lineRule));
  h = hashString(h, String(st.lineValue == null ? '' : st.lineValue));
  h = hashString(h, String(st.indentLeft == null ? '' : st.indentLeft));
  h = hashString(h, String(st.indentRight == null ? '' : st.indentRight));
  h = hashString(h, String(st.indentFirst == null ? '' : st.indentFirst));
  h = hashString(h, String(st.indentFirstChars == null ? '' : st.indentFirstChars));
  // 列表编号：numId/ilvl 变了断行和前缀都可能变，缓存必须分开
  h = hashString(h, String(block.numId == null ? '' : block.numId));
  h = hashString(h, String(block.ilvl == null ? '' : block.ilvl));
  h = hashString(h, String(st.spaceBefore == null ? '' : st.spaceBefore));
  h = hashString(h, String(st.spaceAfter == null ? '' : st.spaceAfter));
  h = hashString(h, String(st.align == null ? '' : st.align));
  h = hashString(h, String(st.font == null ? '' : st.font));
  h = hashString(h, `${st.bold ? 1 : 0}${st.italic ? 1 : 0}`);

  const runs = Array.isArray(block.runs) ? block.runs : [];
  h = hashString(h, String(runs.length));
  const atoms = Array.isArray(block.inlineAtoms) ? block.inlineAtoms : [];
  h = hashString(h, String(atoms.length));
  for (let i = 0; i < atoms.length; i += 1) {
    const a = atoms[i] || {};
    h = hashString(h, `${a.kind == null ? '' : a.kind}|${a.afterRunIndex == null ? '' : a.afterRunIndex}|${a.number == null ? '' : a.number}|${a.text == null ? '' : a.text}`);
  }
  for (let i = 0; i < runs.length; i += 1) {
    const r = runs[i] || {};
    h = hashString(h, r.text == null ? '' : r.text);
    h = hashString(h, r.font == null ? '' : r.font);
    h = hashString(h, r.color == null ? '' : r.color);
    h = hashString(h, r.styleId == null ? '' : r.styleId);
    h = hashString(h, `${r.size == null ? '' : r.size}`);
    h = hashString(h, `${r.bold == null ? 'n' : (r.bold ? 1 : 0)}${r.italic == null ? 'n' : (r.italic ? 1 : 0)}${r.underline == null ? 'n' : (r.underline ? 1 : 0)}`);
  }
  return h >>> 0;
}

function cloneBuiltLines(built) {
  return {
    ...built,
    lines: built.lines.map((line) => ({ ...line })),
  };
}

function buildParaLinesCached(doc, block, width, opts) {
  if (!block || block.id == null) return buildParaLines(doc, block, width, opts);
  const st = applyNumberingIndent(doc, block, resolveParaStyle(doc, block));
  const sig = blockLayoutSig(doc, block, width, st, opts && opts.letterSpacing);
  const cache = paraCacheFor(doc);
  const hit = cache.get(block.id);
  if (hit && hit.sig === sig) return cloneBuiltLines(hit.built);
  const built = buildParaLines(doc, block, width, opts, st);
  if (cache.size > 50000) cache.clear();
  cache.set(block.id, { sig, built });
  return built;
}

// 把一个段落排成行（不涉及分页，纯宽度断行）
// 公式/脚注这类行内对象：不进 block.runs（否则会被写回正文），
// 只在排版时插到对应 run 之间，变成 decor item。
function atomRunInfo(atom, base) {
  const family = base.spec.family;
  if (atom && atom.kind === 'formula') {
    const sizePx = base.sizePx;
    return {
      text: atom.text || '［公式］',
      sizePx,
      bold: false,
      italic: false,
      underline: false,
      color: '808080',
      link: null,
      spec: { family, size: sizePx, bold: false, italic: false },
      atom,
      decor: true,
      placeholder: 'formula',
    };
  }
  if (atom && atom.kind === 'footnote') {
    const sizePx = Math.max(8, Math.round(base.sizePx * 0.7));
    return {
      text: `[${atom.number == null ? '' : atom.number}]`,
      sizePx,
      bold: false,
      italic: false,
      underline: false,
      color: base.color,
      link: null,
      spec: { family, size: sizePx, bold: false, italic: false },
      atom,
      decor: true,
      superscript: true,
    };
  }
  return null;
}

// 把 atoms 按 afterRunIndex 插进 runsInfo，返回新的流和「原 run 下标 -> 流下标」映射。
function interleaveAtoms(runsInfo, atoms) {
  const base = runsInfo[0] || { sizePx: 12, color: '000000', spec: { family: 'serif', size: 12, bold: false, italic: false } };
  const byPos = new Map();
  for (const a of atoms || []) {
    if (!a) continue;
    let pos = Number.isInteger(a.afterRunIndex) ? a.afterRunIndex : runsInfo.length - 1;
    if (pos < -1) pos = -1;
    if (pos > runsInfo.length - 1) pos = runsInfo.length - 1;
    if (!byPos.has(pos)) byPos.set(pos, []);
    byPos.get(pos).push(a);
  }

  const flow = [];
  const flowRunIndex = new Array(runsInfo.length).fill(-1);
  const pushAtoms = (pos) => {
    for (const a of byPos.get(pos) || []) {
      const info = atomRunInfo(a, base);
      if (info) flow.push(info);
    }
  };

  pushAtoms(-1);
  for (let i = 0; i < runsInfo.length; i += 1) {
    flowRunIndex[i] = flow.length;
    flow.push(runsInfo[i]);
    pushAtoms(i);
  }
  return { flow, flowRunIndex };
}

function buildParaLines(doc, block, width, opts, stArg) {
  const st = stArg || resolveParaStyle(doc, block);
  const runs = Array.isArray(block.runs) ? block.runs : [];
  const rawRunsInfo = runs.map((r) => resolveRun(r || {}, st));
  const { flow: runsInfo, flowRunIndex } = interleaveAtoms(rawRunsInfo, block.inlineAtoms);
  const measure = opts.measure;
  const tokens = tokenize(runsInfo, measure);
  applyCjkLatinGaps(tokens);

  const baseFontPx = halfPtToPx(Number(st.size) || 21);
  const indentLeftPx = twipToPx(Number(st.indentLeft) || 0);
  const indentRightPx = twipToPx(Number(st.indentRight) || 0);
  const chars = Number(st.indentFirstChars);
  const indentFirstPx = Number.isFinite(chars) && chars !== 0
    ? (chars / 100) * baseFontPx
    : twipToPx(Number(st.indentFirst) || 0);
  const align = normalizeAlign(st.align);
  const spaceBefore = Math.max(0, twipToPx(Number(st.spaceBefore) || 0));
  const spaceAfter = Math.max(0, twipToPx(Number(st.spaceAfter) || 0));

  const outerAvail = Math.max(1, width - indentLeftPx - indentRightPx);
  const firstAvail = Math.max(1, outerAvail - indentFirstPx);

  const lines = [];
  let i = 0;
  let firstLine = true;

  while (i < tokens.length) {
    const avail = firstLine ? firstAvail : outerAvail;

    // 丢弃行首空白
    while (i < tokens.length && tokens[i].isSpace) i += 1;
    if (i >= tokens.length) break;

    let k = i;
    let w = 0;
    let sawBreak = false;
    let firstOnLine = true;

    while (k < tokens.length) {
      const t = tokens[k];
      if (t.isBreak) {
        k += 1;
        sawBreak = true;
        break;
      }
      // 行首不加中西文间隙（换行后 gapBefore 作废），行末也不计
      const g = firstOnLine ? 0 : (t.gapBefore || 0);
      if (w + g + t.width <= avail + EPS) {
        w += g + t.width;
        k += 1;
        firstOnLine = false;
      } else {
        break;
      }
    }

    if (k === i && !sawBreak) {
      // 单个 token 都放不下：硬断
      const chunks = splitTokenToFit(tokens[i], avail, measure, runsInfo[tokens[i].runIndex].spec);
      if (chunks.length > 1) tokens.splice(i, 1, ...chunks);
      k = i + 1;
      w = tokens[i].width;
    }

    if (!sawBreak && k > i && k < tokens.length) {
      k = adjustBreak(tokens, i, k);
    }

    let lineTokens = tokens.slice(i, k);
    while (lineTokens.length && lineTokens[0].isSpace) lineTokens.shift();

    if (lineTokens.length === 0 && !sawBreak) {
      i = k;
      firstLine = false;
      continue;
    }

    let fontSize = 0;
    for (const t of lineTokens) fontSize = Math.max(fontSize, t.fontSizePx || 0);
    if (!fontSize) fontSize = halfPtToPx(Number(st.size) || 21);

    let lineWidth = 0;
    for (let j = 0; j < lineTokens.length; j += 1) {
      if (j > 0) lineWidth += lineTokens[j].gapBefore || 0;
      lineWidth += lineTokens[j].width;
    }

    lines.push({
      tokens: lineTokens,
      width: lineWidth,
      height: computeLineHeight(st, fontSize),
      fontSize,
      avail,
      firstLine,
      isLast: false,
      empty: lineTokens.length === 0,
    });

    i = k;
    firstLine = false;
  }

  if (lines.length === 0) {
    const fs = halfPtToPx(Number(st.size) || 21);
    lines.push({
      tokens: [], width: 0, height: computeLineHeight(st, fs), fontSize: fs,
      avail: firstAvail, firstLine: true, isLast: true, empty: true,
    });
  }
  lines[lines.length - 1].isLast = true;

  return {
    lines,
    st,
    runsInfo,
    flowRunIndex,
    align,
    indentLeftPx,
    indentRightPx,
    indentFirstPx,
    spaceBefore,
    spaceAfter,
    outerAvail,
  };
}

// ---------------------------------------------------------------------------
// 行 -> text item
// ---------------------------------------------------------------------------
function emitLine({ page, line, blockId, runsInfo, xBase, decor }) {
  const tokens = line.tokens;
  const align = line.align || 'left';
  let startX = xBase;
  if (align === 'right') startX = xBase + (line.avail - line.width);
  else if (align === 'center') startX = xBase + (line.avail - line.width) / 2;

  let gap = 0;
  if (align === 'justify' && !line.isLast && tokens.length > 1) {
    gap = Math.max(0, line.avail - line.width) / (tokens.length - 1);
  }

  let x = startX;
  let seg = null;

  const flush = () => {
    if (seg && seg.text.length) {
      // decor 占位（公式/脚注上标）：现在额外标 prefix:true，让 editor.mjs
      // 现有的 !it.prefix 过滤直接跳过，光标不会钻进去。
      // editor 以后若不再用 prefix 判定，必须补 !it.decor，否则会命中测试选中占位。
      page.items.push({
        kind: 'text',
        x: seg.x,
        y: line.y,
        w: seg.w,
        h: line.height,
        baseline: line.baseline,
        text: seg.text,
        fontSpec: seg.spec,
        color: seg.color,
        underline: seg.underline,
        baseline: seg.baseline != null ? seg.baseline : line.baseline,
        link: seg.link || null,
        decor: (decor === true || seg.decor === true) || undefined,
        prefix: (decor === true || seg.decor === true) ? true : undefined,
        placeholder: seg.placeholder || undefined,
        blockId,
        runIndex: seg.runIndex,
        charStart: seg.charStart,
        charEnd: seg.charEnd,
      });
    }
    seg = null;
  };

  for (let j = 0; j < tokens.length; j += 1) {
    const t = tokens[j];
    if (t.isBreak) continue;

    if (j > 0) {
      const extra = gap + (t.gapBefore || 0);
      if (extra > 0) {
        flush();
        x += extra;
      }
    }

    const info = runsInfo[t.runIndex] || {};
    if (!seg || seg.runIndex !== t.runIndex || seg.charEnd !== t.charStart) {
      flush();
      const sup = info.superscript === true;
      seg = {
        runIndex: t.runIndex,
        x,
        w: 0,
        text: '',
        charStart: t.charStart,
        charEnd: t.charEnd,
        spec: info.spec,
        color: info.color,
        underline: info.underline,
        baseline: line.baseline - (sup ? (info.spec.size || 12) * 0.35 : 0),
        link: info.link || null,
        decor: info.decor === true,
        placeholder: info.placeholder || null,
      };
    }

    seg.text += t.text;
    seg.w += t.width;
    seg.charEnd = t.charEnd;
    x += t.width;
  }
  flush();
}

// ---------------------------------------------------------------------------
// 表格列宽
// ---------------------------------------------------------------------------
function extractGrid(block) {
  const g = block.grid || block.tblGrid || block.colWidths || block.cols || block.columns;
  if (!Array.isArray(g)) return null;
  return g.map((v) => {
    if (typeof v === 'number') return v;
    if (v && typeof v === 'object') {
      if (typeof v.width === 'number') return v.width;
      if (typeof v.w === 'number') return v.w;
      if (typeof v.value === 'number') return v.value;
    }
    return 0;
  });
}

function logicalColCount(block) {
  const rows = Array.isArray(block.rows) ? block.rows : [];
  let n = 0;
  for (const row of rows) {
    if (!Array.isArray(row)) continue;
    let c = 0;
    for (const cell of row) c += Math.max(1, Number(cell && cell.gridSpan) || 1);
    n = Math.max(n, c);
  }
  return Math.max(1, n);
}

function columnWidths(block, width) {
  const rows = Array.isArray(block.rows) ? block.rows : [];
  const n = logicalColCount(block);

  let px = null;
  // 1) <w:tblGrid> 是权威列宽（twip）
  const grid = extractGrid(block);
  if (grid && grid.length) {
    px = Array.from({ length: n }, (_, i) => {
      const v = grid[i];
      return v > 0 ? twipToPx(v) : 0;
    });
  }

  // 2) 没有 tblGrid：用第一行单元格的 tcW，按 gridSpan 均摊到逻辑列
  if (!px) {
    const first = rows[0] || [];
    const out = [];
    for (const cell of first) {
      const span = Math.max(1, Number(cell && cell.gridSpan) || 1);
      const raw = cell && (cell.tcW != null ? cell.tcW
        : (cell.width != null ? cell.width : cell.w));
      const w = twipToPx(Number(raw) || 0);
      const each = w > 0 ? w / span : 0;
      for (let k = 0; k < span && out.length < n; k += 1) out.push(each);
    }
    while (out.length < n) out.push(0);
    px = out;
  }

  if (!px.some((v) => v > 0)) {
    px = Array.from({ length: n }, () => width / n);
  } else if (px.some((v) => !(v > 0))) {
    const known = px.filter((v) => v > 0);
    const avg = known.reduce((a, b) => a + b, 0) / known.length;
    px = px.map((v) => (v > 0 ? v : avg));
  }

  const sum = px.reduce((a, b) => a + b, 0);
  if (sum > width && sum > 0) px = px.map((v) => (v * width) / sum);

  return px.map((v) => Math.max(1, v));
}

// ---------------------------------------------------------------------------
// 顶层排版
// ---------------------------------------------------------------------------
function makeGeometry(sec, opts) {
  const m = (sec && sec.margins) || {};
  const pageW = Number(opts.pageW) || twipToPx(Number(sec && sec.pageW) || 11906);
  const pageH = Number(opts.pageH) || twipToPx(Number(sec && sec.pageH) || 16838);
  const top = twipToPx(Number(m.top != null ? m.top : 1440));
  const right = twipToPx(Number(m.right != null ? m.right : 1800));
  const bottom = twipToPx(Number(m.bottom != null ? m.bottom : 1440));
  const left = twipToPx(Number(m.left != null ? m.left : 1800));
  return {
    pageW,
    pageH,
    top,
    left,
    right,
    bottom,
    width: Math.max(1, pageW - left - right),
    contentTop: top,
    contentBottom: Math.max(top + 1, pageH - bottom),
  };
}

// ---------------------------------------------------------------------------
// 列表编号
// doc.numbering 由 docx-read 解析 word/numbering.xml 得到：
//   { abstractNums: { [aid]: { levels: { [ilvl]: level } } },
//     nums: { [numId]: { abstractNumId, levels } } }
// level = { ilvl, numFmt, lvlText, start, indLeft, indFirst, hanging }
// ---------------------------------------------------------------------------
function levelAt(doc, numId, ilvl) {
  const numbering = doc && doc.numbering;
  if (!numbering || !numbering.nums) return null;
  const num = numbering.nums[String(numId)];
  if (!num || !num.levels) return null;
  return num.levels[ilvl] || null;
}

function numLevelFor(doc, block) {
  if (!block || block.numId == null) return null;
  const ilvl = Number(block.ilvl ?? 0) || 0;
  return levelAt(doc, block.numId, ilvl);
}

// 列表的悬挂缩进由编号级定义提供；段落直设的 ind 优先。
// 正文所有行（含首行）都从 indLeft 起排，编号单独占据左侧悬挂区。
function applyNumberingIndent(doc, block, st) {
  const lvl = numLevelFor(doc, block);
  if (!lvl) return st;
  const out = { ...st };
  if (block.indentLeft == null && lvl.indLeft != null) out.indentLeft = lvl.indLeft;
  if (block.indentFirst == null && block.indentFirstChars == null) {
    out.indentFirst = 0;
    out.indentFirstChars = null;
  }
  return out;
}

function romanNumeral(n) {
  const pairs = [
    [1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'],
    [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'],
    [5, 'v'], [4, 'iv'], [1, 'i'],
  ];
  let v = Math.max(0, Math.round(n));
  let out = '';
  for (const [num, sym] of pairs) {
    while (v >= num) { out += sym; v -= num; }
  }
  return out || 'i';
}

function letterNumeral(n, upper) {
  let v = Math.max(1, Math.round(n));
  let out = '';
  while (v > 0) {
    v -= 1;
    out = String.fromCharCode(97 + (v % 26)) + out;
    v = Math.floor(v / 26);
  }
  return upper ? out.toUpperCase() : out;
}

function formatNumberValue(n, fmt) {
  const f = String(fmt || 'decimal').toLowerCase();
  if (f === 'decimalzero') return String(n).padStart(2, '0');
  if (f === 'lowerletter') return letterNumeral(n, false);
  if (f === 'upperletter') return letterNumeral(n, true);
  if (f === 'lowerroman') return romanNumeral(n);
  if (f === 'upperroman') return romanNumeral(n).toUpperCase();
  return String(n);
}

// 前缀文本：bullet -> •；其余按 lvlText 的 %1..%9 代入层级计数器。
// lvlText 缺失时兜底成 "1." / "1.1." / "1.1.1."。
function formatListPrefix(doc, block, counters) {
  const lvl = numLevelFor(doc, block);
  if (!lvl) return '';
  const fmt = String(lvl.numFmt || 'decimal').toLowerCase();
  if (fmt === 'none') return '';
  if (fmt === 'bullet') return '•';

  const ilvl = Number(block.ilvl ?? 0) || 0;
  let text = lvl.lvlText;
  if (!text) {
    const parts = [];
    for (let i = 0; i <= ilvl; i += 1) parts.push(`%${i + 1}`);
    text = parts.join('.') + '.';
  }
  return String(text).replace(/%([1-9])/g, (m, d) => {
    const li = Number(d) - 1;
    const def = levelAt(doc, block.numId, li) || {};
    const start = Number.isFinite(Number(def.start)) ? Number(def.start) : 1;
    const c = Number(counters[li]) || 0;
    const value = c > 0 ? start + c - 1 : start;
    return formatNumberValue(value, def.numFmt || 'decimal');
  });
}

function nextListPrefix(doc, block, countersMap) {
  const lvl = numLevelFor(doc, block);
  if (!lvl) return null;
  const key = String(block.numId);
  let counters = countersMap.get(key);
  if (!counters) {
    counters = new Array(10).fill(0);
    countersMap.set(key, counters);
  }
  const ilvl = Number(block.ilvl ?? 0) || 0;
  counters[ilvl] = (counters[ilvl] || 0) + 1;
  for (let i = ilvl + 1; i < counters.length; i += 1) counters[i] = 0;
  const text = formatListPrefix(doc, block, counters);
  return text ? { text, ilvl } : null;
}

// ---------------------------------------------------------------------------
// 页眉 / 页脚（第二遍：分页完成后按页贴）
// ---------------------------------------------------------------------------

// PAGE / NUMPAGES 只替换头部域 run 的 text；没解析出页码域的 run 原样。
function fieldValueFor(kind, pageIndex, totalPages) {
  if (kind === 'NUMPAGES') return String(totalPages);
  if (kind === 'PAGE') return String(pageIndex + 1);
  return null;
}

// 克隆页面时要替换域值的块。没碰到域就返回原对象，省一次分配。
function blockWithFieldValues(block, pageIndex, totalPages) {
  if (!block || typeof block !== 'object') return block;

  if (block.type === 'para') {
    let touched = false;
    const runs = (block.runs || []).map((run) => {
      if (!run || !run.field) return run;
      const value = fieldValueFor(run.field.kind, pageIndex, totalPages);
      if (value == null) return run;
      touched = true;
      return { ...run, text: value };
    });
    return touched ? { ...block, runs } : block;
  }

  if (block.type === 'table') {
    let touched = false;
    const rows = (block.rows || []).map((row) => (row || []).map((cell) => {
      if (!cell || !Array.isArray(cell.blocks)) return cell;
      let cellTouched = false;
      const blocks = cell.blocks.map((b) => {
        const nb = blockWithFieldValues(b, pageIndex, totalPages);
        if (nb !== b) cellTouched = true;
        return nb;
      });
      if (!cellTouched) return cell;
      touched = true;
      return { ...cell, blocks };
    }));
    return touched ? { ...block, rows } : block;
  }

  return block;
}

// 头/脚不参与分页：按页宽排成一行行 item，坐标直接用页面绝对坐标。
// 返回 { items, height }，footer 用 height 反推底部位置。
function buildDecorItems(doc, blocks, width, xLeft, topY, opts) {
  const host = { items: [] };
  let cursor = 0;

  for (const block of blocks || []) {
    if (!block) continue;
    const type = block.type
      || (Array.isArray(block.rows) ? 'table' : Array.isArray(block.runs) ? 'para' : null);
    // v1 只排段落；页眉里的表格先跳过，别把坐标体系搞乱。
    if (type !== 'para') continue;

    const built = buildParaLines(doc, block, width, opts);
    cursor += built.spaceBefore;
    for (let li = 0; li < built.lines.length; li += 1) {
      const line = built.lines[li];
      line.align = built.align;
      line.y = topY + cursor;
      line.baseline = line.fontSize * 0.8;
      const xBase = xLeft + built.indentLeftPx + (li === 0 ? built.indentFirstPx : 0);
      emitLine({
        page: host,
        line,
        blockId: block.id,
        runsInfo: built.runsInfo,
        xBase,
      });
      cursor += line.height;
    }
    cursor += built.spaceAfter;
  }

  return { items: host.items, height: cursor };
}

// 分页结果出来后第二遍：每页按自己的 section 生成 headerItems/footerItems。
// 绝不写进 page.items —— 正文行宽、禁则、光标命中都不该看见页眉页脚。
function applyDecorPages(doc, sections, pages, opts) {
  const totalPages = pages.length;
  const secCount = sections.length;

  for (const page of pages) {
    let si = Number(page.sectionIndex);
    if (!Number.isFinite(si) || si < 0) si = 0;
    if (si >= secCount) si = Math.max(0, secCount - 1);
    const sec = sections[si] || {};
    const g = makeGeometry(sec, opts);

    if (sec.header && Array.isArray(sec.header.blocks)) {
      const blocks = sec.header.blocks.map((b) => blockWithFieldValues(b, page.index, totalPages));
      const top = twipToPx(Number(sec.header.distance != null ? sec.header.distance : 720));
      const built = buildDecorItems(doc, blocks, g.width, g.left, top, opts);
      page.headerItems = built.items;
    }

    if (sec.footer && Array.isArray(sec.footer.blocks)) {
      const blocks = sec.footer.blocks.map((b) => blockWithFieldValues(b, page.index, totalPages));
      const dist = twipToPx(Number(sec.footer.distance != null ? sec.footer.distance : 720));
      const built = buildDecorItems(doc, blocks, g.width, g.left, 0, opts);
      // w:footer 是页底到页脚底边的距离，所以整体上移一个内容高度。
      const offset = (g.pageH - dist) - built.height;
      for (const it of built.items) it.y += offset;
      page.footerItems = built.items;
    }
  }
}

export function layoutDocument(doc, opts = {}) {
  const o = { ...opts };
  o.measure = makeMeasure(o);

  const pages = [];
  const blockMap = {};
  const numCounters = new Map();

  const state = {
    doc,
    opts: o,
    pages,
    blockMap,
    page: null,
    geom: null,
    sectionIndex: 0,
    y: 0,
    hasContent: false,
    left: 0,
    contentTop: 0,
    contentBottom: 0,
    contentWidth: 0,
  };

  const newPage = (geom) => {
    const g = geom || state.geom;
    state.geom = g;
    state.page = {
      index: pages.length,
      sectionIndex: state.sectionIndex || 0,
      w: g.pageW,
      h: g.pageH,
      items: [],
    };
    pages.push(state.page);
    state.y = g.contentTop;
    state.hasContent = false;
    state.left = g.left;
    state.contentTop = g.contentTop;
    state.contentBottom = g.contentBottom;
    state.contentWidth = g.width;
    return state.page;
  };

  const placeParagraph = (block, width) => {
    const built = buildParaLinesCached(doc, block, width, o);
    const prefixInfo = block.numId != null ? nextListPrefix(doc, block, numCounters) : null;

    // 段前距：页首不叠加
    if (state.hasContent && built.spaceBefore > 0) {
      const firstH = built.lines[0] ? built.lines[0].height : 0;
      if (state.y + built.spaceBefore + firstH > state.contentBottom + EPS) {
        newPage();
      } else {
        state.y += built.spaceBefore;
      }
    }

    let blockPage = null;
    let blockY = null;
    let totalH = 0;

    for (let li = 0; li < built.lines.length; li += 1) {
      const line = built.lines[li];
      line.align = built.align;

      if (state.hasContent && state.y + line.height > state.contentBottom + EPS) {
        newPage();
      }

      if (blockPage === null) {
        blockPage = state.page.index;
        blockY = state.y;
      }

      const xBase =
        state.left +
        built.indentLeftPx +
        (li === 0 ? built.indentFirstPx : 0);
      line.y = state.y;
      line.baseline = line.fontSize * 0.8;

      emitLine({
        page: state.page,
        line,
        blockId: block.id,
        runsInfo: built.runsInfo,
        xBase,
        decor: block.footnote === true,
      });

      // 编号前缀：独立 prefix:true 的 text item，右对齐到正文缩进位。
      // 编辑器命中/光标必须跳过它，不能钻进编号里。
      if (li === 0 && prefixInfo) {
        const first = built.runsInfo[0] || {};
        const spec = first.spec || {
          family: built.st.font || 'serif',
          size: halfPtToPx(Number(built.st.size) || 21),
          bold: built.st.bold === true,
          italic: built.st.italic === true,
        };
        const pw = o.measure(prefixInfo.text, spec);
        state.page.items.push({
          kind: 'text',
          prefix: true,
          x: xBase - pw,
          y: line.y,
          w: pw,
          h: line.height,
          baseline: line.baseline,
          text: prefixInfo.text,
          fontSpec: spec,
          color: first.color != null ? first.color : normalizeColor(built.st.color),
          underline: false,
          blockId: block.id,
          numId: String(block.numId),
          ilvl: prefixInfo.ilvl,
        });
      }

      state.y += line.height;
      totalH += line.height;
      state.hasContent = true;
    }

    if (built.spaceAfter > 0) {
      state.y += built.spaceAfter;
      totalH += built.spaceAfter;
    }

    // 批注引用点：只在正文右上角画小三角，不做侧栏。
    // decor/prefix 让 editor.mjs 现有的 !it.prefix 过滤直接跳过（不改 editor）。
    if (Array.isArray(block.comments) && block.comments.length && pages.length) {
      const findItem = (flowIdx) => {
        for (let pi = blockPage; pi < pages.length; pi += 1) {
          const items = pages[pi].items || [];
          if (flowIdx === -1 || flowIdx == null) {
            for (const it of items) {
              if (it && it.blockId === block.id && it.kind === 'text' && !it.prefix && it.text) {
                return { page: pages[pi], item: it };
              }
            }
          } else {
            for (let ii = items.length - 1; ii >= 0; ii -= 1) {
              const it = items[ii];
              if (it && it.blockId === block.id && it.kind === 'text'
                && !it.prefix && it.runIndex === flowIdx) {
                return { page: pages[pi], item: it };
              }
            }
          }
        }
        return null;
      };

      for (const cm of block.comments) {
        const orig = Number(cm && cm.afterRunIndex);
        const flowIdx = orig >= 0 && built.flowRunIndex[orig] != null
          ? built.flowRunIndex[orig]
          : -1;
        const hit = findItem(flowIdx);
        const targetPage = hit ? hit.page : (pages[blockPage] || state.page);
        const anchor = hit ? hit.item : null;
        targetPage.items.push({
          kind: 'text',
          decor: true,
          prefix: true,
          marker: 'comment',
          x: anchor ? (anchor.x || 0) + (anchor.w || 0) : state.left,
          y: anchor ? anchor.y : blockY,
          w: 6,
          h: 6,
          text: '',
          color: 'E8A33D',
          blockId: block.id,
          runIndex: 0,
        });
      }
    }

    if (blockPage === null) {
      blockPage = state.page.index;
      blockY = state.y;
    }

    blockMap[block.id] = {
      pageIndex: blockPage,
      x: state.left + built.indentLeftPx,
      y: blockY,
      w: Math.max(1, width - built.indentLeftPx - built.indentRightPx),
      h: totalH,
    };
  };

  const placeTable = (block, width) => {
    const rows = Array.isArray(block.rows) ? block.rows : [];
    const cols = columnWidths(block, width);
    const totalCols = cols.length;
    const colOffsets = [];
    {
      let acc = 0;
      for (let i = 0; i < totalCols; i += 1) { colOffsets.push(acc); acc += cols[i]; }
    }
    const tableWidth = cols.reduce((a, b) => a + b, 0);
    const padX = 5;
    const padY = 3;

    // 1) 每行按 gridSpan 展开成槽位；vMerge=continue 的槽位稍后交给上方 restart
    const layoutRows = rows.map((row) => {
      const cells = Array.isArray(row) ? row : [];
      const slots = [];
      let col = 0;
      for (const cell of cells) {
        const span = Math.min(
          Math.max(1, Number(cell && cell.gridSpan) || 1),
          Math.max(1, totalCols - col),
        );
        slots.push({
          cell: cell || {},
          col,
          span,
          vMerge: cell && cell.vMerge ? String(cell.vMerge) : null,
          rowSpan: 1,
        });
        col += span;
      }
      return slots;
    });

    // 2) restart 向下吸收连续的 continue
    for (let ri = 0; ri < layoutRows.length; ri += 1) {
      for (const slot of layoutRows[ri]) {
        if (slot.vMerge !== 'restart') continue;
        let last = ri;
        for (let rj = ri + 1; rj < layoutRows.length; rj += 1) {
          const below = layoutRows[rj].find((x) => x.col === slot.col);
          if (below && below.vMerge === 'continue') last = rj;
          else break;
        }
        slot.rowSpan = last - ri + 1;
      }
    }

    // 3) 先量好每行高度（跨列单元格按合并后的宽度换行）
    const rowHeights = [];
    const rowParts = [];
    for (const slots of layoutRows) {
      let maxH = 0;
      const parts = [];
      for (const slot of slots) {
        if (slot.vMerge === 'continue') { parts.push(null); continue; }
        let innerW = 0;
        for (let k = 0; k < slot.span; k += 1) innerW += cols[slot.col + k] || 0;
        innerW = Math.max(1, innerW - padX * 2);

        const cell = slot.cell;
        const blocks = Array.isArray(cell.blocks) ? cell.blocks : Array.isArray(cell) ? cell : [];
        const cellParts = [];
        let h = 0;

        for (const cb of blocks) {
          if (!cb) continue;
          if (cb.type === 'para' || !cb.type) {
            if (!Array.isArray(cb.runs)) continue;
            const built = buildParaLinesCached(doc, cb, innerW, o);
            let ph = built.spaceBefore + built.spaceAfter;
            for (const ln of built.lines) ph += ln.height;
            cellParts.push({ block: cb, built });
            h += ph;
          } else if (cb.type === 'image') {
            let iw = emuToPx(Number(cb.width) || 0);
            let ih = emuToPx(Number(cb.height) || 0);
            if (iw > innerW) {
              ih = ih * (innerW / iw);
              iw = innerW;
            }
            if (!(iw > 0)) iw = Math.min(innerW, 20);
            if (!(ih > 0)) ih = iw * 0.75;
            cellParts.push({ block: cb, image: true, iw, ih });
            h += ih;
          }
        }

        maxH = Math.max(maxH, h);
        parts.push({ slot, parts: cellParts, h });
      }
      rowHeights.push(maxH + padY * 2);
      rowParts.push(parts);
    }

    // 4) 逐行分页并绘制；restart 单元格高度取跨行总和
    let blockPage = null;
    let blockY = null;
    let totalH = 0;

    for (let ri = 0; ri < layoutRows.length; ri += 1) {
      const rowH = rowHeights[ri];
      if (state.hasContent && state.y + rowH > state.contentBottom + EPS) newPage();
      if (blockPage === null) {
        blockPage = state.page.index;
        blockY = state.y;
      }
      const rowY = state.y;

      for (const p of rowParts[ri]) {
        if (!p) continue; // vMerge continue：不重复绘制，交给上面的 restart
        const { slot, parts: cellParts } = p;
        const cx = state.left + colOffsets[slot.col];
        let cw = 0;
        for (let k = 0; k < slot.span; k += 1) cw += cols[slot.col + k] || 0;

        let cellH = rowH;
        if (slot.vMerge === 'restart' && slot.rowSpan > 1) {
          cellH = 0;
          for (let k = 0; k < slot.rowSpan && ri + k < rowHeights.length; k += 1) {
            cellH += rowHeights[ri + k];
          }
        }

        state.page.items.push({
          kind: 'rect',
          x: cx,
          y: rowY,
          w: cw,
          h: cellH,
          strokeWidth: 1,
          stroke: '000000',
          fill: null,
          blockId: block.id,
        });

        let iy = rowY + padY;
        for (const part of cellParts) {
          if (part.image) {
            state.page.items.push({
              kind: 'image',
              x: cx + padX,
              y: iy,
              w: part.iw,
              h: part.ih,
              relId: part.block.relId != null ? part.block.relId : null,
              src: part.block.src != null ? part.block.src : null,
              label: part.block.label || undefined,
              summary: part.block.summary || undefined,
              placeholder: part.block.placeholder || undefined,
              decor: part.block.placeholder ? true : undefined,
              blockId: part.block.id || block.id,
            });
            iy += part.ih;
          } else {
            const built = part.built;
            const innerBlockId = part.block.id || `${block.id}:c${slot.col}`;
            iy += built.spaceBefore;
            for (let li = 0; li < built.lines.length; li += 1) {
              const line = built.lines[li];
              line.align = built.align;
              line.y = iy;
              line.baseline = line.fontSize * 0.8;
              const xBase = cx + padX + built.indentLeftPx
                + (li === 0 ? built.indentFirstPx : 0);
              emitLine({
                page: state.page,
                line,
                blockId: innerBlockId,
                runsInfo: built.runsInfo,
                xBase,
              });
              iy += line.height;
            }
            iy += built.spaceAfter;
          }
        }
      }

      state.y += rowH;
      totalH += rowH;
      state.hasContent = true;
    }

    if (blockPage === null) {
      blockPage = state.page.index;
      blockY = state.y;
    }

    blockMap[block.id] = {
      pageIndex: blockPage,
      x: state.left,
      y: blockY,
      w: tableWidth,
      h: totalH,
    };
  };

  const placeImage = (block, width) => {
    let w = emuToPx(Number(block.width) || 0);
    let h = emuToPx(Number(block.height) || 0);
    if (!(w > 0)) w = Math.min(width, 100);
    if (!(h > 0)) h = w * 0.75;
    if (w > width) {
      h *= width / w;
      w = width;
    }
    const maxH = state.contentBottom - state.contentTop;
    if (h > maxH) {
      w *= maxH / h;
      h = maxH;
    }

    if (state.hasContent && state.y + h > state.contentBottom + EPS) {
      newPage();
    }

    const pageIndex = state.page.index;
    const y = state.y;
    state.page.items.push({
      kind: 'image',
      x: state.left,
      y,
      w,
      h,
      relId: block.relId != null ? block.relId : null,
      src: block.src != null ? block.src : null,
      label: block.label || undefined,
      summary: block.summary || undefined,
      placeholder: block.placeholder || undefined,
      decor: block.placeholder ? true : undefined,
      blockId: block.id,
    });
    blockMap[block.id] = { pageIndex, x: state.left, y, w, h };

    state.y += h;
    state.hasContent = true;
  };

  const sections =
    doc && Array.isArray(doc.sections) && doc.sections.length
      ? doc.sections
      : [{ pageW: 11906, pageH: 16838, margins: {}, blocks: [] }];

  for (let si = 0; si < sections.length; si += 1) {
    const sec = sections[si];
    state.sectionIndex = si;
    const geom = makeGeometry(sec, o);
    newPage(geom);

    const blocks = sec && Array.isArray(sec.blocks) ? sec.blocks : [];
    for (const block of blocks) {
      if (!block || typeof block !== 'object') continue;
      const type = block.type || (Array.isArray(block.rows) ? 'table' : Array.isArray(block.runs) ? 'para' : null);
      if (type === 'para') placeParagraph(block, geom.width);
      else if (type === 'table') placeTable(block, geom.width);
      else if (type === 'image') placeImage(block, geom.width);
    }
  }

  // 脚注正文：v1 不做页底排版，按普通段落（小一号）附在最后一页末尾。
  const footnoteBlocks = doc && Array.isArray(doc.footnotes) ? doc.footnotes : [];
  if (footnoteBlocks.length) {
    if (!state.page) newPage(makeGeometry({}, o));
    for (const fb of footnoteBlocks) {
      if (fb && fb.type === 'para') placeParagraph(fb, state.geom ? state.geom.width : state.contentWidth);
    }
  }

  if (pages.length === 0) newPage(makeGeometry({}, o));

  applyDecorPages(doc, sections, pages, o);

  return { pages, blockMap };
}
