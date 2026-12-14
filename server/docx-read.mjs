// docx 解析：只用 Node 标准库，自己写轻量 XML 词法扫描 + 块范围定位。
// 输出形状严格按 core/model.mjs；id 全部确定性生成，保证往返/白盒对比稳定。
import { unzip } from './zip.mjs';
import { DEFAULT_PARA_STYLE } from '../core/model.mjs';

// ---------------------------------------------------------------- XML 扫描

function decodeBytes(u8) {
  const b = Buffer.isBuffer(u8) ? u8 : Buffer.from(u8.buffer, u8.byteOffset, u8.byteLength);
  return b.toString('utf8');
}

const NAMED_ENTITIES = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };

function decodeEntities(s) {
  if (s.indexOf('&') < 0) return s;
  return s.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z]+);/g, (m, e) => {
    if (e[0] === '#') {
      const code = e[1] === 'x' || e[1] === 'X'
        ? parseInt(e.slice(2), 16)
        : parseInt(e.slice(1), 10);
      if (Number.isFinite(code) && code >= 0 && code <= 0x10ffff) {
        try { return String.fromCodePoint(code); } catch { return m; }
      }
      return m;
    }
    return NAMED_ENTITIES[e] != null ? NAMED_ENTITIES[e] : m;
  });
}

// 词法分析：标签、文本。属性值里的引号和 '>' 不会被误判。
function tokenize(xml) {
  const tokens = [];
  const n = xml.length;
  let i = 0;
  let textStart = 0;

  const flushText = (end) => {
    if (end > textStart) {
      tokens.push({ type: 'text', start: textStart, end, raw: xml.slice(textStart, end) });
    }
  };

  while (i < n) {
    const lt = xml.indexOf('<', i);
    if (lt < 0) break;
    flushText(lt);

    if (xml.startsWith('<!--', lt)) {
      const end = xml.indexOf('-->', lt + 4);
      i = end < 0 ? n : end + 3;
      textStart = i;
      continue;
    }
    if (xml.startsWith('<![CDATA[', lt)) {
      const end = xml.indexOf(']]>', lt + 9);
      const stop = end < 0 ? n : end;
      tokens.push({ type: 'text', start: lt + 9, end: stop, raw: xml.slice(lt + 9, stop), cdata: true });
      i = end < 0 ? n : end + 3;
      textStart = i;
      continue;
    }
    if (xml.startsWith('<?', lt)) {
      const end = xml.indexOf('?>', lt + 2);
      i = end < 0 ? n : end + 2;
      textStart = i;
      continue;
    }
    if (xml.startsWith('<!', lt)) {
      const end = xml.indexOf('>', lt + 2);
      i = end < 0 ? n : end + 1;
      textStart = i;
      continue;
    }

    const parsed = parseTag(xml, lt);
    tokens.push(parsed.token);
    i = parsed.end;
    textStart = i;
  }
  flushText(n);
  return tokens;
}

function parseTag(xml, start) {
  const n = xml.length;
  let i = start + 1;
  let closing = false;
  if (xml[i] === '/') { closing = true; i++; }

  const nameStart = i;
  while (i < n && !/[\s/>]/.test(xml[i])) i++;
  const name = xml.slice(nameStart, i);

  const attrs = Object.create(null);
  let selfClosing = false;

  while (i < n) {
    while (i < n && /\s/.test(xml[i])) i++;
    if (i >= n) break;
    if (xml[i] === '/') { selfClosing = true; i++; continue; }
    if (xml[i] === '>') { i++; break; }

    const attrStart = i;
    while (i < n && !/[\s=/>]/.test(xml[i])) i++;
    const attrName = xml.slice(attrStart, i);
    while (i < n && /\s/.test(xml[i])) i++;

    let value = '';
    if (xml[i] === '=') {
      i++;
      while (i < n && /\s/.test(xml[i])) i++;
      const quote = xml[i];
      if (quote === '"' || quote === "'") {
        i++;
        const valueStart = i;
        const quoteEnd = xml.indexOf(quote, i);
        const valueEnd = quoteEnd < 0 ? n : quoteEnd;
        value = decodeEntities(xml.slice(valueStart, valueEnd));
        i = quoteEnd < 0 ? n : quoteEnd + 1;
      } else {
        const valueStart = i;
        while (i < n && !/[\s>]/.test(xml[i])) i++;
        value = decodeEntities(xml.slice(valueStart, i));
      }
    }
    if (attrName) attrs[attrName] = value;
  }

  const type = closing ? 'close' : (selfClosing ? 'self' : 'open');
  return { token: { type, name, attrs, start, end: i, selfClosing }, end: i };
}

// 构建轻量树。容忍缺少结束标签（按最近匹配弹出）。
function buildTree(tokens) {
  const root = { name: '#root', attrs: Object.create(null), children: [], start: 0, end: 0 };
  const stack = [root];

  for (const t of tokens) {
    const top = stack[stack.length - 1];
    if (t.type === 'text') {
      if (t.raw.length) top.children.push({ type: 'text', raw: t.raw, start: t.start, end: t.end, cdata: !!t.cdata });
      continue;
    }
    if (t.type === 'self') {
      top.children.push({ name: t.name, attrs: t.attrs, children: [], start: t.start, end: t.end, selfClosing: true });
      continue;
    }
    if (t.type === 'open') {
      const node = { name: t.name, attrs: t.attrs, children: [], start: t.start, end: t.end, selfClosing: false };
      top.children.push(node);
      stack.push(node);
      continue;
    }
    // close
    let idx = stack.length - 1;
    while (idx > 0 && stack[idx].name !== t.name) idx--;
    if (idx > 0) {
      const node = stack[idx];
      node.end = t.end;
      stack.length = idx;
    }
  }
  return root;
}

function childrenNamed(node, name) {
  return (node.children || []).filter((c) => c.name === name);
}

function directChild(node, name) {
  if (!node) return null;
  for (const c of node.children || []) if (c.name === name) return c;
  return null;
}

function findFirst(node, name) {
  if (!node) return null;
  for (const c of node.children || []) {
    if (c.name === name) return c;
    if (c.children && c.children.length) {
      const found = findFirst(c, name);
      if (found) return found;
    }
  }
  return null;
}

function attr(node, name) {
  if (!node || !node.attrs) return undefined;
  const v = node.attrs[name];
  return v === undefined ? undefined : v;
}

function numAttr(node, name) {
  const v = attr(node, name);
  if (v == null || v === '') return null;
  const n = Number(v);
  return Number.isFinite(n) ? n : null;
}

function textRaw(node) {
  let s = '';
  for (const c of node.children || []) if (c.type === 'text') s += c.raw;
  return s;
}

// ---------------------------------------------------------------- 属性解析

function emptyRPr() {
  return { font: null, size: null, color: null, bold: null, italic: null, underline: null, rStyle: null };
}

function triState(node) {
  const v = attr(node, 'w:val');
  if (v == null) return true;
  const s = String(v).toLowerCase();
  if (s === '0' || s === 'false' || s === 'off' || s === 'none') return false;
  return true;
}

function underlineState(node) {
  const v = attr(node, 'w:val');
  if (v == null) return true;
  const s = String(v).toLowerCase();
  if (s === 'none' || s === '0' || s === 'false' || s === 'off') return false;
  return true;
}

function parseRPr(node) {
  const out = emptyRPr();
  if (!node) return out;
  for (const c of node.children || []) {
    if (!c.name) continue;
    switch (c.name) {
      case 'w:rFonts': {
        // w:eastAsia 优先，其次 w:ascii，再 w:hAnsi
        const f = attr(c, 'w:eastAsia') || attr(c, 'w:ascii') || attr(c, 'w:hAnsi');
        if (f) out.font = f;
        break;
      }
      case 'w:sz': {
        const n = numAttr(c, 'w:val');
        if (n != null) out.size = n;
        break;
      }
      case 'w:color': {
        const v = attr(c, 'w:val');
        if (v && String(v).toLowerCase() !== 'auto') out.color = v;
        break;
      }
      case 'w:b':
        out.bold = triState(c);
        break;
      case 'w:i':
        out.italic = triState(c);
        break;
      case 'w:u':
        out.underline = underlineState(c);
        break;
      case 'w:rStyle': {
        const v = attr(c, 'w:val');
        if (v) out.rStyle = v;
        break;
      }
      default:
        break;
    }
  }
  return out;
}

function emptyPPr() {
  return {
    align: null, spaceBefore: null, spaceAfter: null,
    lineRule: null, lineValue: null,
    indentLeft: null, indentRight: null, indentFirst: null,
    indentFirstChars: null, numId: null, ilvl: null,
  };
}

function parsePPr(node) {
  const out = emptyPPr();
  if (!node) return out;
  for (const c of node.children || []) {
    if (!c.name) continue;
    if (c.name === 'w:jc') {
      const v = attr(c, 'w:val');
      if (v) out.align = v;
    } else if (c.name === 'w:spacing') {
      const before = numAttr(c, 'w:before');
      if (before != null) out.spaceBefore = before;
      const after = numAttr(c, 'w:after');
      if (after != null) out.spaceAfter = after;
      const line = numAttr(c, 'w:line');
      if (line != null) out.lineValue = line;
      const rule = attr(c, 'w:lineRule');
      if (rule) out.lineRule = rule;
    } else if (c.name === 'w:numPr') {
      // 样式级编号：python-docx / Word 常把 numPr 挂在列表样式上
      const nid = directChild(c, 'w:numId');
      if (nid) {
        const v = attr(nid, 'w:val');
        if (v) out.numId = v;
      }
      const il = directChild(c, 'w:ilvl');
      if (il) {
        const v = numAttr(il, 'w:val');
        if (v != null) out.ilvl = v;
      }
    } else if (c.name === 'w:ind') {
      const left = numAttr(c, 'w:left');
      const start = numAttr(c, 'w:start');
      if (left != null) out.indentLeft = left;
      else if (start != null) out.indentLeft = start;

      const right = numAttr(c, 'w:right');
      const end = numAttr(c, 'w:end');
      if (right != null) out.indentRight = right;
      else if (end != null) out.indentRight = end;

      // firstLineChars 单位是 1/100 字符，像素换算要知道字号，留到 layout。
      // 它和 firstLine 同时出现时以字符缩进为准（Word 的优先级）。
      const firstChars = numAttr(c, 'w:firstLineChars');
      if (firstChars != null) out.indentFirstChars = firstChars;
      const first = numAttr(c, 'w:firstLine');
      if (first != null) out.indentFirst = first;
      else if (firstChars == null) {
        const hang = numAttr(c, 'w:hanging');
        if (hang != null) out.indentFirst = -hang;
      }
    }
  }
  return out;
}

// ---------------------------------------------------------------- 样式表

function overlayRPr(style, r) {
  if (r.font != null) style.font = r.font;
  if (r.size != null) style.size = r.size;
  if (r.color != null) style.color = r.color;
  if (r.bold != null) style.bold = r.bold;
  if (r.italic != null) style.italic = r.italic;
  if (r.underline != null) style.underline = r.underline;
}

function overlayPPr(style, p) {
  for (const k of Object.keys(p)) if (p[k] != null) style[k] = p[k];
}

function buildDefaultParaStyle(docRPr, docPPr) {
  const s = { ...DEFAULT_PARA_STYLE };
  if (docRPr) overlayRPr(s, docRPr);
  if (docPPr) overlayPPr(s, docPPr);
  return s;
}

function parseStyles(xml) {
  const rawPara = Object.create(null);
  const rawChar = Object.create(null);
  let docRPr = emptyRPr();
  let docPPr = emptyPPr();
  let defaultId = null;

  if (xml) {
    const root = buildTree(tokenize(xml));
    const stylesNode = findFirst(root, 'w:styles');
    if (stylesNode) {
      const dd = findFirst(stylesNode, 'w:docDefaults');
      if (dd) {
        const rpd = findFirst(dd, 'w:rPrDefault');
        if (rpd) docRPr = parseRPr(directChild(rpd, 'w:rPr'));
        const ppd = findFirst(dd, 'w:pPrDefault');
        if (ppd) docPPr = parsePPr(directChild(ppd, 'w:pPr'));
      }
      for (const st of childrenNamed(stylesNode, 'w:style')) {
        const id = attr(st, 'w:styleId');
        if (!id) continue;
        const type = attr(st, 'w:type') || 'paragraph';
        const basedOnNode = directChild(st, 'w:basedOn');
        const basedOn = basedOnNode ? attr(basedOnNode, 'w:val') || null : null;
        const raw = {
          basedOn,
          rPr: parseRPr(directChild(st, 'w:rPr')),
          pPr: parsePPr(directChild(st, 'w:pPr')),
          isDefault: attr(st, 'w:default') === '1',
        };
        if (type === 'character') {
          rawChar[id] = raw;
        } else if (type === 'paragraph') {
          rawPara[id] = raw;
          if (raw.isDefault && !defaultId) defaultId = id;
        }
      }
    }
  }

  const defaults = buildDefaultParaStyle(docRPr, docPPr);
  const memo = Object.create(null);

  function resolve(id, stack) {
    if (memo[id]) return memo[id];
    const raw = rawPara[id];
    if (!raw) return { ...defaults };
    if (stack.includes(id)) return { ...defaults };
    const base = raw.basedOn && rawPara[raw.basedOn]
      ? resolve(raw.basedOn, [...stack, id])
      : { ...defaults };
    const out = { ...base };
    overlayPPr(out, raw.pPr);
    overlayRPr(out, raw.rPr);
    memo[id] = out;
    return out;
  }

  const styles = {};
  for (const id of Object.keys(rawPara)) styles[id] = resolve(id, []);
  if (!styles.Normal) styles.Normal = { ...defaults };

  const defaultParaId = defaultId && rawPara[defaultId]
    ? defaultId
    : (rawPara.Normal ? 'Normal' : (Object.keys(rawPara)[0] || 'Normal'));
  const defaultParaStyle = styles[defaultParaId] || { ...defaults };

  return { styles, rawPara, rawChar, docDefaults: docRPr, defaults, defaultParaId, defaultParaStyle };
}

// ---------------------------------------------------------------- run 解析

function charStyleChain(id, ctx) {
  const chain = [];
  const seen = new Set();
  let cur = id;
  while (cur && ctx.rawChar[cur] && !seen.has(cur)) {
    seen.add(cur);
    chain.push(ctx.rawChar[cur]);
    cur = ctx.rawChar[cur].basedOn;
  }
  return chain; // 派生在前，basedOn 在后
}

function resolveRun(rPrNode, paraStyle, ctx, id) {
  const direct = parseRPr(rPrNode);
  const chain = direct.rStyle ? charStyleChain(direct.rStyle, ctx) : [];

  const pick = (key) => {
    if (direct[key] != null) return direct[key];
    for (let i = 0; i < chain.length; i++) {
      const v = chain[i].rPr[key];
      if (v != null) return v;
    }
    if (paraStyle && paraStyle[key] != null) return paraStyle[key];
    if (ctx.docDefaults && ctx.docDefaults[key] != null) return ctx.docDefaults[key];
    return null;
  };

  const font = pick('font') ?? DEFAULT_PARA_STYLE.font;
  const size = pick('size') ?? DEFAULT_PARA_STYLE.size;
  const color = pick('color') ?? DEFAULT_PARA_STYLE.color;
  const bold = pick('bold');
  const italic = pick('italic');
  const underline = pick('underline');

  return {
    id,
    text: '',
    font,
    size,
    bold: bold === true,
    italic: italic === true,
    underline: underline === true,
    // direct 显式关掉（<w:b w:val="0"/>）不能被继承值吞掉，写回时要保留
    boldOff: direct.bold === false,
    italicOff: direct.italic === false,
    underlineOff: direct.underline === false,
    color,
    styleId: direct.rStyle || null,
  };
}

// 不建模、整棵子树原样保留的 inline 容器
const INLINE_CONTAINERS = new Set([
  'w:hyperlink', 'w:fldSimple',
  'm:oMath', 'm:oMathPara',
  'w:pict', 'w:drawing', 'w:object',
]);

// 直接挂在段落下的空标记，原样保留
const INLINE_MARKERS = new Set([
  'w:commentRangeStart', 'w:commentRangeEnd', 'w:commentReference',
  'w:footnoteReference', 'w:endnoteReference',
  'w:bookmarkStart', 'w:bookmarkEnd',
]);

// run 里出现这些就整 run 原样保留（域三件套、脚注/批注引用）
const RUN_MARKERS = new Set([
  'w:fldChar', 'w:instrText',
  'w:footnoteReference', 'w:endnoteReference', 'w:commentReference',
]);

// 页码域。Word 有 fldSimple 和 fldChar 三件套两种写法，这里统一归一成
// PAGE / NUMPAGES；PAGEREF、SEQ、DATE 之类一律返回 null，保持原文透传。
function fieldKindFromInstr(instr) {
  const s = String(instr == null ? '' : instr).trim().replace(/\s+/g, ' ').toUpperCase();
  if (!s) return null;
  if (/^NUMPAGES(?:\s|\\|\*|$)/.test(s)) return 'NUMPAGES';
  if (/^PAGE(?:\s|\\|\*|$)/.test(s)) return 'PAGE';
  return null;
}

function runText(rNode) {
  let s = '';
  const walk = (n) => {
    for (const c of n.children || []) {
      if (!c.name) continue;
      if (c.name === 'w:t') s += decodeEntities(textRaw(c));
      else if (c.name === 'w:tab') s += '\t';
      else if (c.name === 'w:br' || c.name === 'w:cr') s += '\n';
      else if (c.name === 'w:noBreakHyphen') s += '‑';
      else if (c.name === 'w:rPr' || c.name === 'w:instrText' || c.name === 'w:delText') continue;
      // 文本框/图形/公式里的文字不属于正文 run，钻进去会重复显示
      else if (c.name === 'w:p' || c.name === 'w:drawing' || c.name === 'w:pict'
        || c.name === 'w:object' || c.name === 'w:txbxContent'
        || c.name === 'm:oMath' || c.name === 'm:oMathPara') continue;
      else walk(c);
    }
  };
  walk(rNode);
  return s;
}

// 超链接：外部链接走 rels（TargetMode=External 也必须带进来），
// 内部锚点走 w:anchor。没有目标的 hyperlink 也照样建模，文字不能丢。
function hyperlinkInfo(node, ctx) {
  const rid = attr(node, 'r:id') ?? attr(node, 'id') ?? null;
  const anchor = attr(node, 'w:anchor') ?? attr(node, 'anchor') ?? null;
  const href = rid && ctx && ctx.linkRels ? (ctx.linkRels.get(rid) || null) : null;
  return { href, anchor: anchor || null, relId: rid || null };
}

// 脚注序号按「第一次引用的出现顺序」编号；同一个 id 重复引用复用同一个号。
function footnoteNumberFor(ctx, id) {
  if (!ctx.footnoteOrder) ctx.footnoteOrder = [];
  if (!ctx.footnoteNumbers) ctx.footnoteNumbers = new Map();
  const key = id == null ? '' : String(id);
  let n = ctx.footnoteNumbers.get(key);
  if (n == null) {
    n = ctx.footnoteOrder.length + 1;
    ctx.footnoteNumbers.set(key, n);
    ctx.footnoteOrder.push({ id: key, number: n });
  }
  return n;
}

// 段落的模型 runs + 不建模 inline 原文 + 行内原子。
// afterRunIndex = 该片段前面最后一个模型 run 的下标；-1 表示在首个 run 之前。
// atoms: 公式/脚注这类要在布局里占位、但写回时必须原样保留的 inline 对象。
// comments: 批注引用点，布局层负责画小三角，不参与正文断行。
function collectParagraphContent(node, docXml, ctx) {
  const runs = [];
  const runLinks = [];
  const runFields = [];
  const inline = [];
  const atoms = [];
  const comments = [];
  let runIdx = -1;
  // fldChar 三件套状态机：begin -> instrText -> separate -> 结果 run -> end
  let fieldState = null;

  const addCommentMark = (id) => {
    const key = id == null ? '' : String(id);
    if (comments.some((c) => (c.id == null ? '' : String(c.id)) === key)) return;
    comments.push({ afterRunIndex: runIdx, id: id == null ? null : key });
  };

  const emitXml = (n, extra) => {
    if (!docXml) return;
    const it = { xml: docXml.slice(n.start, n.end), afterRunIndex: runIdx };
    if (extra) Object.assign(it, extra);
    inline.push(it);
  };

  const handleRun = (rNode, link, fieldInfo) => {
    // 脚注引用：run 本身原样保留，同时给布局层一个上标数字。
    const footRef = findFirst(rNode, 'w:footnoteReference');
    if (footRef && ctx) {
      const fid = attr(footRef, 'w:id');
      atoms.push({
        afterRunIndex: runIdx,
        kind: 'footnote',
        number: footnoteNumberFor(ctx, fid),
        refId: fid == null ? null : String(fid),
      });
    }
    // 批注引用点：只在引用位置做记号，不解析批注正文/侧栏。
    const commRef = findFirst(rNode, 'w:commentReference');
    if (commRef && ctx) addCommentMark(attr(commRef, 'w:id'));

    const mediaNodes = [];
    let runMarker = false;
    const scan = (n) => {
      for (const c of n.children || []) {
        if (!c.name) continue;
        if (c.name === 'w:rPr') continue;
        if (c.name === 'w:drawing' || c.name === 'w:pict' || c.name === 'w:object') {
          mediaNodes.push(c);
          continue;
        }
        if (RUN_MARKERS.has(c.name)) { runMarker = true; continue; }
        if (c.children && c.children.length) scan(c);
      }
    };
    scan(rNode);

    // 域代码/引用整 run 保留，连 rPr 一起，免得 fldChar 三件套被拆散
    if (runMarker) { emitXml(rNode); return; }
    for (const m of mediaNodes) emitXml(m);

    const text = runText(rNode);
    // 页码域结果 run 允许空文本：布局层会用当前页号替换。
    if (text === '' && !fieldInfo) return;
    runs.push(rNode);
    runLinks.push(link || null);
    runIdx = runs.length - 1;
    if (fieldInfo) runFields[runIdx] = fieldInfo;
  };

  const walk = (n, link) => {
    for (const c of n.children || []) {
      if (!c.name) continue;
      if (c.name === 'w:p') continue; // 内容控件/文本框里嵌套的段落不并入
      if (c.name === 'w:commentRangeStart') {
        if (ctx) addCommentMark(attr(c, 'w:id'));
        emitXml(c);
        continue;
      }
      // 超链接：下钻成 run（文字终于进模型），原文仍留在 keepInline 里给测试/兼容看，
      // 但标 modeled:true，写回时由 run 重新生成 <w:hyperlink>，绝不重复输出。
      if (c.name === 'w:hyperlink') {
        const info = hyperlinkInfo(c, ctx);
        emitXml(c, { modeled: true });
        walk(c, info);
        continue;
      }
      if (c.name === 'w:r') {
        const fld = findFirst(c, 'w:fldChar');
        if (fld) {
          const type = String(attr(fld, 'w:fldCharType') || '').toLowerCase();
          handleRun(c, link); // 三件套整 run 原文透传
          if (type === 'begin') {
            fieldState = { kind: null, instr: '', phase: 'instr', source: 'chars', attached: false };
          } else if (type === 'separate') {
            if (fieldState) fieldState.phase = 'result';
          } else if (type === 'end') {
            fieldState = null;
          }
          continue;
        }
        const instrNode = findFirst(c, 'w:instrText');
        if (instrNode) {
          if (fieldState) {
            fieldState.instr += textRaw(instrNode);
            const kind = fieldKindFromInstr(fieldState.instr);
            if (kind) fieldState.kind = kind;
          }
          handleRun(c, link);
          continue;
        }
        let fieldInfo = null;
        if (fieldState && fieldState.phase === 'result'
          && fieldState.kind && !fieldState.attached) {
          fieldInfo = {
            kind: fieldState.kind,
            instr: fieldState.instr.trim(),
            source: fieldState.source === 'simple' ? 'simple' : 'chars',
          };
          fieldState.attached = true;
        }
        handleRun(c, link, fieldInfo);
        continue;
      }
      // fldSimple：PAGE/NUMPAGES 建模成 run 上的 field，布局按页替换；
      // 其它域（DATE 等）仍整段留在 keepInline，写回原样。
      if (c.name === 'w:fldSimple') {
        const instr = attr(c, 'w:instr') || '';
        const kind = fieldKindFromInstr(instr);
        if (!kind) { emitXml(c); continue; }
        emitXml(c, { modeled: true });
        const saved = fieldState;
        fieldState = { kind, instr, phase: 'result', source: 'simple', attached: false };
        walk(c, link);
        const st = fieldState;
        fieldState = saved;
        // 空域（<w:fldSimple w:instr=" PAGE "/>）也要给布局层一个 run
        if (!st.attached) {
          runs.push({ name: 'w:r', children: [] });
          runLinks.push(link || null);
          runIdx = runs.length - 1;
          runFields[runIdx] = { kind, instr, source: 'simple' };
        }
        continue;
      }
      // 公式：原文原样保留，布局只放一个行内占位。
      if (c.name === 'm:oMath' || c.name === 'm:oMathPara') {
        emitXml(c);
        atoms.push({ afterRunIndex: runIdx, kind: 'formula', text: '［公式］' });
        continue;
      }
      if (INLINE_CONTAINERS.has(c.name) || INLINE_MARKERS.has(c.name)) {
        emitXml(c);
        continue;
      }
      walk(c, link);
    }
  };
  walk(node, null);
  return { runs, runLinks, runFields, inline, atoms, comments };
}

function collectRuns(node) {
  return collectParagraphContent(node, null).runs;
}

// 兼容旧字段 keepXml：段落里所有 <w:drawing> 原文
function drawingsXmlFromInline(inline) {
  let out = '';
  for (const it of inline) if (it.xml.startsWith('<w:drawing')) out += it.xml;
  return out;
}

// ---------------------------------------------------------------- 图片

// 扩展名 -> MIME。WMF/EMF/TIFF 浏览器多半画不出来，但字节和 data URL 照样给出去，
// 渲染层加载失败会退回占位框，写回时也还能原样带上。
const IMAGE_MIME = {
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg',
  gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml',
  webp: 'image/webp', tif: 'image/tiff', tiff: 'image/tiff',
  emf: 'image/x-emf', wmf: 'image/x-wmf',
};

function mimeForPath(path) {
  const m = /\.([a-z0-9]+)$/i.exec(String(path));
  return (m && IMAGE_MIME[m[1].toLowerCase()]) || 'application/octet-stream';
}

// word/_rels/document.xml.rels -> Map<rId, Target>（跳过外部链接）
function parseRels(xml, includeExternal = false) {
  const map = new Map();
  if (!xml) return map;
  const root = buildTree(tokenize(xml));
  const walk = (node) => {
    for (const c of node.children || []) {
      if (!c.name) continue;
      if (c.name === 'Relationship' || c.name.endsWith(':Relationship')) {
        const id = attr(c, 'Id');
        const target = attr(c, 'Target');
        const mode = String(attr(c, 'TargetMode') || '').toLowerCase();
        if (id && target && (includeExternal || mode !== 'external')) map.set(id, target);
      }
      walk(c);
    }
  };
  walk(root);
  return map;
}

// Target 是相对 word/ 的路径（media/image1.png），也可能是绝对路径或带 ..
function resolveRelTarget(target) {
  let t = String(target).replace(/\\/g, '/');
  try { t = decodeURIComponent(t); } catch { /* 保持原样 */ }
  if (t.startsWith('/')) return t.replace(/^\/+/, '');
  const out = [];
  for (const part of ('word/' + t).split('/')) {
    if (!part || part === '.') continue;
    if (part === '..') out.pop();
    else out.push(part);
  }
  return out.join('/');
}

// 文本框/图表识别：只做占位展示，不改变写回原文。
function findStyledVmlNode(node) {
  if (!node) return null;
  const style = node.attrs && node.attrs.style;
  if (style && /(?:^|;)\s*width\s*:/i.test(style)) return node;
  for (const c of node.children || []) {
    const hit = findStyledVmlNode(c);
    if (hit) return hit;
  }
  return null;
}

const LENGTH_UNIT_EMU = { pt: 12700, in: 914400, cm: 360000, mm: 36000, px: 9525, emu: 1 };

function cssLengthToEmu(num, unit) {
  const n = Number(num);
  if (!Number.isFinite(n)) return 0;
  return n * (LENGTH_UNIT_EMU[String(unit || 'pt').toLowerCase()] || 12700);
}

function vmlStyleSize(node) {
  const styled = findStyledVmlNode(node);
  if (!styled) return null;
  const style = String(styled.attrs.style || '');
  const w = /(?:^|;)\s*width\s*:\s*([0-9.]+)\s*(pt|in|cm|mm|px|emu)?/i.exec(style);
  const h = /(?:^|;)\s*height\s*:\s*([0-9.]+)\s*(pt|in|cm|mm|px|emu)?/i.exec(style);
  if (!w && !h) return null;
  return {
    width: w ? cssLengthToEmu(w[1], w[2]) : 0,
    height: h ? cssLengthToEmu(h[1], h[2]) : 0,
  };
}

function collectTextForSummary(node, out) {
  for (const c of node.children || []) {
    if (!c.name) continue;
    if (c.name === 'w:t') out.push(decodeEntities(textRaw(c)));
    else if (c.name === 'w:tab') out.push(' ');
    else if (c.name === 'w:br' || c.name === 'w:cr') out.push('\n');
    else if (c.name === 'w:rPr' || c.name === 'w:drawing' || c.name === 'w:pict'
      || c.name === 'w:object' || c.name === 'w:txbxContent') continue;
    else collectTextForSummary(c, out);
  }
  return out;
}

function textboxInfoOf(node) {
  const tb = findFirst(node, 'w:txbxContent');
  if (!tb) return null;
  const raw = collectTextForSummary(tb, []).join('');
  const line = raw.split('\n').find((x) => x.trim()) || raw;
  const summary = line.replace(/\s+/g, ' ').trim().slice(0, 60);
  return { summary };
}

function isChartDrawing(node) {
  const gd = findFirst(node, 'a:graphicData');
  const uri = gd ? String(attr(gd, 'uri') || '') : '';
  if (/\/chart\/?$/i.test(uri)) return true;
  return !!(findFirst(node, 'c:chart') || findFirst(node, 'cx:chart'));
}

// VML 文本框（w:pict）单独出一个占位块，写回时 keepXml 原样透传。
function makeTextboxBlock(node, id, docXml) {
  const info = textboxInfoOf(node);
  const sz = vmlStyleSize(node) || {};
  const width = sz.width > 0 ? sz.width : 1905000;   // 150pt
  const height = sz.height > 0 ? sz.height : 450000;  // 35pt
  const block = {
    id, type: 'image', relId: null, width, height, src: null,
    label: '文本框', summary: info ? info.summary : '', placeholder: 'textbox',
  };
  if (docXml) block.keepXml = docXml.slice(node.start, node.end);
  return block;
}

function parseImageBlock(drawNode, id, relMap, files, docXml) {
  // inline 和 anchor 的 extent 都是 wp:extent；两种都走 findFirst 递归找
  const extent = findFirst(drawNode, 'wp:extent');
  const blip = findFirst(drawNode, 'a:blip') || findFirst(drawNode, 'blip');

  const relId = blip ? (attr(blip, 'r:embed') || attr(blip, 'embed') || null) : null;
  let width = extent ? (numAttr(extent, 'cx') ?? 0) : 0;
  let height = extent ? (numAttr(extent, 'cy') ?? 0) : 0;

  const textbox = textboxInfoOf(drawNode);
  const chart = !textbox && isChartDrawing(drawNode);

  let src = null;
  // 文本框/图表不是位图，别把里面的 blip 当图片 src，否则渲染会盖掉占位标签。
  const target = (!textbox && !chart && relId) ? relMap.get(relId) : null;
  if (target) {
    const path = resolveRelTarget(target);
    const bytes = files.get(path);
    if (bytes) {
      const mime = mimeForPath(path);
      const b64 = Buffer.from(bytes).toString('base64');
      src = `data:${mime};base64,${b64}`;
    }
  }

  if (textbox && !(width > 0)) {
    const sz = vmlStyleSize(drawNode) || {};
    width = sz.width || 0;
    height = height > 0 ? height : (sz.height || 0);
  }
  if (textbox && !(width > 0)) { width = 1905000; height = 450000; }

  const block = {
    id,
    type: 'image',
    relId: (textbox || chart) ? null : relId,
    width,
    height,
    src,
  };
  if (textbox) {
    block.label = '文本框';
    block.summary = textbox.summary;
    block.placeholder = 'textbox';
  } else if (chart) {
    block.label = '图表';
    block.placeholder = 'chart';
  }
  // 原 XML 留着：重建时拿不到 r:embed 就原样吐回去，绝不当空 embed
  if (docXml) block.keepXml = docXml.slice(drawNode.start, drawNode.end);
  return block;
}

// ---------------------------------------------------------------- 块解析

function parseParagraph(node, id, ctx) {
  const pPr = directChild(node, 'w:pPr');
  let pStyle = null;
  let align = null;
  let indentLeft = null;
  let indentFirst = null;
  let indentFirstChars = null;
  let spaceBefore = null;
  let spaceAfter = null;
  let lineRule = null;
  let lineValue = null;
  let numId = null;
  let ilvl = 0;
  let hasIlvl = false;

  if (pPr) {
    const ps = directChild(pPr, 'w:pStyle');
    if (ps) pStyle = attr(ps, 'w:val') || null;

    const jc = directChild(pPr, 'w:jc');
    if (jc) align = attr(jc, 'w:val') || null;

    const sp = directChild(pPr, 'w:spacing');
    if (sp) {
      const before = numAttr(sp, 'w:before');
      if (before != null) spaceBefore = before;
      const after = numAttr(sp, 'w:after');
      if (after != null) spaceAfter = after;
      const line = numAttr(sp, 'w:line');
      if (line != null) lineValue = line;
      const rule = attr(sp, 'w:lineRule');
      if (rule) lineRule = rule;
    }

    const ind = directChild(pPr, 'w:ind');
    if (ind) {
      const left = numAttr(ind, 'w:left');
      const start = numAttr(ind, 'w:start');
      if (left != null) indentLeft = left;
      else if (start != null) indentLeft = start;

      const firstChars = numAttr(ind, 'w:firstLineChars');
      if (firstChars != null) indentFirstChars = firstChars;
      const first = numAttr(ind, 'w:firstLine');
      if (first != null) indentFirst = first;
      else if (firstChars == null) {
        const hang = numAttr(ind, 'w:hanging');
        if (hang != null) indentFirst = -hang;
      }
    }

    const numPr = directChild(pPr, 'w:numPr');
    if (numPr) {
      const nid = directChild(numPr, 'w:numId');
      if (nid) numId = attr(nid, 'w:val') || null;
      const il = directChild(numPr, 'w:ilvl');
      if (il) {
        const v = numAttr(il, 'w:val');
        if (v != null) { ilvl = v; hasIlvl = true; }
      }
    }
  }

  const styleId = pStyle || ctx.defaultParaId;
  const paraStyle = ctx.styles[styleId] || ctx.defaultParaStyle;

  // 段落没直设 numPr 时继承样式的编号（List Bullet / List Number 都这么挂）
  if (numId == null && paraStyle && paraStyle.numId != null) {
    numId = String(paraStyle.numId);
    if (!hasIlvl && paraStyle.ilvl != null) ilvl = Number(paraStyle.ilvl) || 0;
  }

  // 编号定义（num -> abstractNum，含 lvlOverride）里的 numFmt/lvlText，
  // 以及按文档顺序推进计数器后渲染出的编号文本。没有编号定义的段落不加这些字段。
  let numFmt = null;
  let lvlText = null;
  let numberingText = null;
  if (numId != null && ctx && ctx.numbering) {
    const lvl = numberingLevelFor(ctx.numbering, numId, ilvl);
    if (lvl) {
      if (lvl.numFmt != null) numFmt = lvl.numFmt;
      if (lvl.lvlText != null) lvlText = lvl.lvlText;
      numberingText = nextNumberingText(ctx, numId, ilvl);
    }
  }

  const content = collectParagraphContent(node, ctx && ctx.docXml, ctx);
  const runs = [];
  const runNodes = content.runs;
  const runFields = content.runFields || [];
  let ri = 0;
  for (let ni = 0; ni < runNodes.length; ni += 1) {
    const rNode = runNodes[ni];
    const text = runText(rNode);
    const fieldInfo = runFields[ni] || null;
    if (text === '' && !fieldInfo) continue;
    const run = resolveRun(directChild(rNode, 'w:rPr'), paraStyle, ctx, `${id}r${ri}`);
    run.text = text;
    // 页码域：布局层按当前页把 text 换成真实页号；写回时按 source 还原。
    if (fieldInfo) run.field = { ...fieldInfo };
    // 超链接文字作为普通 run 排版；link 记录目标，渲染和写回都用得到。
    const link = content.runLinks[ni];
    if (link) run.link = link;
    runs.push(run);
    ri++;
  }

  const block = { id, type: 'para', pStyle, align, indentLeft, indentFirst, numId, ilvl, runs };
  if (numFmt != null) block.numFmt = numFmt;
  if (lvlText != null) block.lvlText = lvlText;
  if (numberingText != null) block.numberingText = numberingText;
  if (indentFirstChars != null) block.indentFirstChars = indentFirstChars;
  if (spaceBefore != null) block.spaceBefore = spaceBefore;
  if (spaceAfter != null) block.spaceAfter = spaceAfter;
  if (lineRule != null) block.lineRule = lineRule;
  if (lineValue != null) block.lineValue = lineValue;
  if (content.inline.length) block.keepInline = content.inline;
  // 公式/脚注：布局占位用，写回时完全忽略（原文还在 keepInline 里）。
  if (content.atoms.length) block.inlineAtoms = content.atoms;
  if (content.comments.length) block.comments = content.comments;
  const keepXml = drawingsXmlFromInline(content.inline);
  if (keepXml) block.keepXml = keepXml;
  return block;
}

function parseCellPr(tc) {
  const out = {};
  const pr = directChild(tc, 'w:tcPr');
  if (!pr) return out;

  const tcW = directChild(pr, 'w:tcW');
  if (tcW) {
    const w = numAttr(tcW, 'w:w');
    if (w != null) out.tcW = w;
    const type = attr(tcW, 'w:type');
    if (type) out.tcWType = type;
  }

  const span = directChild(pr, 'w:gridSpan');
  if (span) {
    const n = numAttr(span, 'w:val');
    if (n != null && n > 1) out.gridSpan = n;
  }

  const merge = directChild(pr, 'w:vMerge');
  if (merge) {
    const v = attr(merge, 'w:val');
    out.vMerge = v === 'restart' ? 'restart' : 'continue';
  }

  return out;
}

function parseTable(node, id, ctx) {
  const rows = [];
  let rowIndex = 0;

  for (const tr of childrenNamed(node, 'w:tr')) {
    const row = [];
    let colIndex = 0;

    for (const tc of childrenNamed(tr, 'w:tc')) {
      const blocks = [];
      let paraIndex = 0;
      let tableIndex = 0;

      for (const child of tc.children || []) {
        if (child.name === 'w:p') {
          const pid = `${id}:r${rowIndex}c${colIndex}:p${paraIndex++}`;
          const block = parseParagraph(child, pid, ctx);
          blocks.push(block);
          ctx.ranges.set(block.id, [child.start, child.end]);
        } else if (child.name === 'w:tbl') {
          const tid = `${id}:r${rowIndex}c${colIndex}:t${tableIndex++}`;
          const block = parseTable(child, tid, ctx);
          blocks.push(block);
          ctx.ranges.set(block.id, [child.start, child.end]);
        }
      }

      row.push({ blocks, ...parseCellPr(tc) });
      colIndex++;
    }
    rows.push(row);
    rowIndex++;
  }

  const block = { id, type: 'table', rows };
  // <w:tblGrid> 是列宽的权威来源；不读它前端只能等宽兜底。
  const gridNode = directChild(node, 'w:tblGrid');
  if (gridNode) {
    const widths = childrenNamed(gridNode, 'w:gridCol')
      .map((g) => numAttr(g, 'w:w'))
      .filter((v) => v != null && v > 0);
    if (widths.length) block.grid = widths;
  }
  const tblPr = directChild(node, 'w:tblPr');
  if (tblPr) {
    const tblW = directChild(tblPr, 'w:tblW');
    if (tblW) {
      const w = numAttr(tblW, 'w:w');
      if (w != null) block.tblW = w;
      const type = attr(tblW, 'w:type');
      if (type) block.tblWType = type;
    }
  }
  return block;
}
// ---------------------------------------------------------------- 列表编号

// w:lvl -> { ilvl, numFmt, lvlText, start, indLeft, indFirst, hanging }
function parseNumLevel(node) {
  const lvl = {
    ilvl: 0, numFmt: 'decimal', lvlText: '', start: 1,
    indLeft: null, indFirst: null, hanging: null,
  };
  const il = numAttr(node, 'w:ilvl');
  if (il != null) lvl.ilvl = il;

  const fmt = directChild(node, 'w:numFmt');
  if (fmt) {
    const v = attr(fmt, 'w:val');
    if (v) lvl.numFmt = v;
  }
  const text = directChild(node, 'w:lvlText');
  if (text) {
    const v = attr(text, 'w:val');
    if (v != null) lvl.lvlText = v;
  }
  const start = directChild(node, 'w:start');
  if (start) {
    const n = numAttr(start, 'w:val');
    if (n != null) lvl.start = n;
  }
  // Word/python-docx 把列表缩进放在 w:lvl/w:pPr/w:ind，不是 lvl 的直接子节点
  let ind = directChild(node, 'w:ind');
  if (!ind) {
    const ppr = directChild(node, 'w:pPr');
    if (ppr) ind = directChild(ppr, 'w:ind');
  }
  if (ind) {
    const left = numAttr(ind, 'w:left');
    const startLeft = numAttr(ind, 'w:start');
    if (left != null) lvl.indLeft = left;
    else if (startLeft != null) lvl.indLeft = startLeft;
    const hang = numAttr(ind, 'w:hanging');
    if (hang != null) lvl.hanging = hang;
    const first = numAttr(ind, 'w:firstLine');
    if (first != null) lvl.indFirst = first;
  }
  return lvl;
}

// abstractNum -> num -> 合并后的 lvl 表；w:num 里的 lvlOverride 覆盖抽象级。
export function parseNumbering(xml) {
  const out = { abstractNums: Object.create(null), nums: Object.create(null) };
  if (!xml) return out;
  const root = buildTree(tokenize(xml));
  const numbering = findFirst(root, 'w:numbering') || root;

  for (const an of childrenNamed(numbering, 'w:abstractNum')) {
    const id = attr(an, 'w:abstractNumId');
    if (id == null) continue;
    const levels = Object.create(null);
    for (const lv of childrenNamed(an, 'w:lvl')) {
      const level = parseNumLevel(lv);
      levels[level.ilvl] = level;
    }
    out.abstractNums[id] = { abstractNumId: id, levels };
  }

  for (const n of childrenNamed(numbering, 'w:num')) {
    const id = attr(n, 'w:numId');
    if (id == null) continue;
    const an = directChild(n, 'w:abstractNumId');
    const aid = an ? attr(an, 'w:val') : null;
    const base = aid != null && out.abstractNums[aid]
      ? out.abstractNums[aid].levels
      : Object.create(null);
    const levels = Object.create(null);
    for (const k of Object.keys(base)) levels[k] = { ...base[k] };

    for (const ov of childrenNamed(n, 'w:lvlOverride')) {
      const il = numAttr(ov, 'w:ilvl');
      const inner = directChild(ov, 'w:lvl');
      let level;
      if (inner) {
        level = parseNumLevel(inner);
        if (il != null) level.ilvl = il;
      } else if (il != null && levels[il]) {
        // 只有 <w:startOverride> 的覆盖：继承抽象级，仅改起始值
        level = { ...levels[il] };
      } else {
        continue;
      }
      const startOv = directChild(ov, 'w:startOverride');
      if (startOv) {
        const nv = numAttr(startOv, 'w:val');
        if (nv != null) level.start = nv;
      }
      levels[level.ilvl] = level;
    }
    out.nums[id] = { numId: id, abstractNumId: aid, levels };
  }
  return out;
}

// ---------------------------------------------------------------- 编号渲染
// doc_read 侧的编号渲染：numId -> w:num -> abstractNumId -> level。
// 只做只读展示，不改模型；写回仍然只认 numId/ilvl。

function numberingLevelFor(numbering, numId, ilvl) {
  if (!numbering || !numbering.nums) return null;
  const num = numbering.nums[String(numId)];
  if (!num || !num.levels) return null;
  return num.levels[Number(ilvl) || 0] || null;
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

// 能安全算出文本的 numFmt；bullet/chineseCounting/ordinal 等一律只回 numFmt/lvlText。
const RENDERABLE_NUM_FMT = new Set([
  'decimal', 'decimalzero', 'lowerletter', 'upperletter', 'lowerroman', 'upperroman',
]);

function formatNumberValue(n, fmt) {
  const f = String(fmt || 'decimal').toLowerCase();
  if (f === 'decimalzero') return String(n).padStart(2, '0');
  if (f === 'lowerletter') return letterNumeral(n, false);
  if (f === 'upperletter') return letterNumeral(n, true);
  if (f === 'lowerroman') return romanNumeral(n);
  if (f === 'upperroman') return romanNumeral(n).toUpperCase();
  return String(n);
}

// 按 lvlText 的 %1..%9 代入各级计数器。被引用级别算不出来就整体返回 null，不瞎编。
function renderNumberingText(numbering, numId, ilvl, counters) {
  const lvl = numberingLevelFor(numbering, numId, ilvl);
  if (!lvl || !lvl.lvlText) return null;
  const ownFmt = String(lvl.numFmt || 'decimal').toLowerCase();
  if (ownFmt === 'none' || ownFmt === 'bullet') return null;

  let ok = true;
  const text = String(lvl.lvlText).replace(/%([1-9])/g, (m, d) => {
    const li = Number(d) - 1;
    const def = numberingLevelFor(numbering, numId, li);
    if (!def) { ok = false; return m; }
    const fmt = String(def.numFmt || 'decimal').toLowerCase();
    if (!RENDERABLE_NUM_FMT.has(fmt)) { ok = false; return m; }
    const start = Number.isFinite(Number(def.start)) ? Number(def.start) : 1;
    const c = Number(counters[li]) || 0;
    const value = c > 0 ? start + c - 1 : start;
    return formatNumberValue(value, fmt);
  });
  return ok ? text : null;
}

// 每个 numId 一套计数器；进入第 N 级时把更深层清零。返回本段的编号文本。
function nextNumberingText(ctx, numId, ilvl) {
  if (!ctx.numCounters) ctx.numCounters = new Map();
  const key = String(numId);
  let counters = ctx.numCounters.get(key);
  if (!counters) {
    counters = [];
    ctx.numCounters.set(key, counters);
  }
  const level = Number(ilvl) || 0;
  counters[level] = (counters[level] || 0) + 1;
  for (let i = level + 1; i < counters.length; i += 1) counters[i] = 0;
  return renderNumberingText(ctx.numbering, numId, level, counters);
}

// 脚注正文：只把被引用到的脚注按引用顺序附到 doc.footnotes，
// 布局层在文档末尾当普通段落排版。写回不碰 footnotes.xml，所以这里不加范围。
function shrinkFootnoteRuns(block) {
  for (const r of block.runs || []) {
    const base = Number(r.size) || 21;
    r.size = Math.max(14, Math.round(base * 0.85)); // 小一号（半磅单位）
  }
}

function parseFootnoteText(files, styleCtx, linkRels, order) {
  if (!order || !order.length) return [];
  const bytes = files.get('word/footnotes.xml');
  if (!bytes) return [];
  const xml = decodeBytes(bytes);
  const root = buildTree(tokenize(xml));
  const container = findFirst(root, 'w:footnotes') || root;
  const byId = new Map();
  for (const fn of childrenNamed(container, 'w:footnote')) {
    const id = attr(fn, 'w:id');
    if (id == null) continue;
    if (String(id).startsWith('-')) continue;
    byId.set(String(id), fn);
  }

  const ctx = { ...styleCtx, ranges: new Map(), docXml: null, linkRels };
  const out = [];
  for (const { id, number } of order) {
    const fn = byId.get(String(id));
    if (!fn) continue;
    let idx = 0;
    let first = true;
    for (const p of childrenNamed(fn, 'w:p')) {
      const pid = `fn${number}_p${idx++}`;
      const block = parseParagraph(p, pid, ctx);
      shrinkFootnoteRuns(block);
      if (first) {
        const ref = block.runs[0];
        block.runs.unshift({
          id: `${pid}mark`,
          text: `[${number}] `,
          font: ref ? ref.font : null,
          size: ref ? ref.size : 18,
          bold: false, italic: false, underline: false,
          boldOff: false, italicOff: false, underlineOff: false,
          color: ref ? ref.color : null,
          styleId: null,
        });
        first = false;
      }
      block.footnote = true;
      block.footnoteNumber = number;
      out.push(block);
    }
  }
  return out;
}

// ---------------------------------------------------------------- 页眉/页脚

// 页眉/页脚 part 的顶层内容；跳过 w:sdt / w:customXml 外壳，但不钻进 w:p。
function decorTopNodes(rootNode) {
  const out = [];
  const walk = (n) => {
    for (const c of n.children || []) {
      if (!c.name) continue;
      if (c.name === 'w:p' || c.name === 'w:tbl') { out.push(c); continue; }
      if (c.name === 'w:sdt' || c.name === 'w:sdtContent' || c.name === 'w:customXml') walk(c);
    }
  };
  walk(rootNode);
  return out;
}

// 解析 headerN.xml / footerN.xml。blockRanges 和 document.xml 完全分表，
// 写回时各改各的 part，绝不会拿正文区间去切页眉。
function parseDecorPart(partName, files, styleCtx, idPrefix) {
  const bytes = files.get(partName);
  if (!bytes) return null;
  const xml = decodeBytes(bytes);
  const relsName = partName.replace(/([^/]+)$/, '_rels/$1.rels');
  const relBytes = files.get(relsName);
  const relsXml = relBytes ? decodeBytes(relBytes) : null;
  const linkRels = parseRels(relsXml, true);

  const ranges = new Map();
  const ctx = {
    ...styleCtx, ranges, docXml: xml, linkRels,
    footnoteOrder: [], footnoteNumbers: new Map(),
  };

  const root = buildTree(tokenize(xml));
  const host = findFirst(root, 'w:hdr') || findFirst(root, 'w:ftr') || root;
  const blocks = [];
  let paraCounter = 0;
  let tableCounter = 0;
  for (const node of decorTopNodes(host)) {
    if (node.name === 'w:p') {
      const block = parseParagraph(node, `${idPrefix}p${paraCounter++}`, ctx);
      blocks.push(block);
      ranges.set(block.id, [node.start, node.end]);
    } else {
      const block = parseTable(node, `${idPrefix}t${tableCounter++}`, ctx);
      blocks.push(block);
      ranges.set(block.id, [node.start, node.end]);
    }
  }
  return { partName, xml, ranges, blocks };
}

// sectPr 里同类型可能有 default/first/even 三份；v1 只认 default，缺了退回第一份。
function decorRefNode(sectPr, tag) {
  if (!sectPr) return null;
  const refs = childrenNamed(sectPr, tag);
  let fallback = null;
  for (const c of refs) {
    const type = String(attr(c, 'w:type') || 'default').toLowerCase();
    if (type === 'default') return c;
    if (!fallback) fallback = c;
  }
  return fallback;
}

function loadDecorPart(sectPr, tag, files, relTargets, styleCtx, idPrefix) {
  const ref = decorRefNode(sectPr, tag);
  if (!ref) return null;
  const rid = attr(ref, 'r:id') ?? attr(ref, 'id');
  const target = rid ? relTargets.get(rid) : null;
  if (!target) return null;
  return parseDecorPart(resolveRelTarget(target), files, styleCtx, idPrefix);
}

// ---------------------------------------------------------------- 入口

export function readDocx(buf) {
  const files = unzip(buf);

  const docBytes = files.get('word/document.xml');
  if (!docBytes) throw new Error('docx: word/document.xml not found');
  const docXml = decodeBytes(docBytes);

  const stylesBytes = files.get('word/styles.xml');
  const stylesXml = stylesBytes ? decodeBytes(stylesBytes) : null;
  const styleCtx = parseStyles(stylesXml);

  const relsBytes = files.get('word/_rels/document.xml.rels');
  const relsXml = relsBytes ? decodeBytes(relsBytes) : null;
  const relTargets = parseRels(relsXml);
  // 超链接的 TargetMode=External 也要能解析到 href；图片仍然只用内部目标。
  const linkTargets = parseRels(relsXml, true);

  const numberingBytes = files.get('word/numbering.xml');
  const numbering = parseNumbering(numberingBytes ? decodeBytes(numberingBytes) : null);

  const root = buildTree(tokenize(docXml));
  const body = findFirst(root, 'w:body');
  if (!body) throw new Error('docx: <w:body> not found in word/document.xml');

  // body 末尾的 sectPr（直接子节点）
  let sectPr = null;
  for (const c of body.children || []) {
    if (c.name === 'w:sectPr') sectPr = c;
  }

  let bodyEnd;
  if (sectPr) {
    bodyEnd = sectPr.start;
  } else {
    const m = /<\/w:body\s*>/.exec(docXml);
    bodyEnd = m ? m.index : docXml.length;
  }

  let pageW = 11906;
  let pageH = 16838;
  let margins = { top: 1440, right: 1800, bottom: 1440, left: 1800 };
  let headerDistance = 720;
  let footerDistance = 720;

  if (sectPr) {
    const pgSz = findFirst(sectPr, 'w:pgSz');
    if (pgSz) {
      const w = numAttr(pgSz, 'w:w');
      const h = numAttr(pgSz, 'w:h');
      if (w != null) pageW = w;
      if (h != null) pageH = h;
    }
    const pgMar = findFirst(sectPr, 'w:pgMar');
    if (pgMar) {
      const t = numAttr(pgMar, 'w:top');
      const r = numAttr(pgMar, 'w:right');
      const b = numAttr(pgMar, 'w:bottom');
      const l = numAttr(pgMar, 'w:left');
      margins = {
        top: t != null ? t : margins.top,
        right: r != null ? r : margins.right,
        bottom: b != null ? b : margins.bottom,
        left: l != null ? l : margins.left,
      };
      const hDist = numAttr(pgMar, 'w:header');
      const fDist = numAttr(pgMar, 'w:footer');
      if (hDist != null) headerDistance = hDist;
      if (fDist != null) footerDistance = fDist;
    }
  }

  const ctx = {
    ...styleCtx, ranges: new Map(), docXml, linkRels: linkTargets,
    numbering, numCounters: new Map(),
    footnoteOrder: [], footnoteNumbers: new Map(),
  };
  const blocks = [];
  let paraCounter = 0;
  let tableCounter = 0;
  let imageCounter = 0;

  for (const child of body.children || []) {
    if (child.name === 'w:p') {
      const drawing = findFirst(child, 'w:drawing');
      const pict = drawing ? null : findFirst(child, 'w:pict');
      const pictTextbox = pict && findFirst(pict, 'w:txbxContent');
      if (drawing) {
        // 段落里带图片：先看有没有正文。有正文就段落 + 图片两个块，
        // 都挂同一个 <w:p> 区间；纯图片段落只出图片块。
        const hasText = collectRuns(child).some((r) => runText(r) !== '');
        if (hasText) {
          const block = parseParagraph(child, `b${paraCounter++}`, ctx);
          blocks.push(block);
          ctx.ranges.set(block.id, [child.start, child.end]);
        }
        const imgBlock = parseImageBlock(drawing, `i${imageCounter++}`, relTargets, files, docXml);
        blocks.push(imgBlock);
        ctx.ranges.set(imgBlock.id, [child.start, child.end]);
      } else if (pictTextbox) {
        // VML 文本框：正文照常解析，另出一个「文本框」占位块（同 <w:p> 区间）。
        const hasText = collectRuns(child).some((r) => runText(r) !== '');
        if (hasText) {
          const block = parseParagraph(child, `b${paraCounter++}`, ctx);
          blocks.push(block);
          ctx.ranges.set(block.id, [child.start, child.end]);
        }
        const tbBlock = makeTextboxBlock(pict, `i${imageCounter++}`, docXml);
        blocks.push(tbBlock);
        ctx.ranges.set(tbBlock.id, [child.start, child.end]);
      } else {
        const block = parseParagraph(child, `b${paraCounter++}`, ctx);
        blocks.push(block);
        ctx.ranges.set(block.id, [child.start, child.end]);
      }
    } else if (child.name === 'w:tbl') {
      const block = parseTable(child, `t${tableCounter++}`, ctx);
      blocks.push(block);
      ctx.ranges.set(block.id, [child.start, child.end]);
    }
  }

  // 脚注正文按引用顺序附在文档末尾（布局层负责排版，不写回正文 XML）。
  const footnotes = parseFootnoteText(files, styleCtx, linkTargets, ctx.footnoteOrder);

  // 页眉/页脚：经 document.xml.rels 找到 part，用同一套段落解析器建模。
  const decorParts = {};
  const headerPart = loadDecorPart(sectPr, 'w:headerReference', files, relTargets, styleCtx, 'h');
  const footerPart = loadDecorPart(sectPr, 'w:footerReference', files, relTargets, styleCtx, 'f');
  if (headerPart) decorParts.header = headerPart;
  if (footerPart) decorParts.footer = footerPart;

  const section = {
    pageW,
    pageH,
    margins,
    header: headerPart
      ? { blocks: headerPart.blocks, distance: headerDistance, partName: headerPart.partName }
      : null,
    footer: footerPart
      ? { blocks: footerPart.blocks, distance: footerDistance, partName: footerPart.partName }
      : null,
    blocks,
  };

  const doc = {
    docId: 'doc1',
    rev: 1,
    meta: { title: 'Untitled', author: '' },
    styles: ctx.styles,
    numbering,
    sections: [section],
  };
  if (footnotes.length) doc.footnotes = footnotes;

  return {
    doc,
    docXml,
    blockRanges: ctx.ranges,
    decorParts,
    files,
    bodyEnd,
  };
}
