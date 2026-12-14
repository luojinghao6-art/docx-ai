// test/_stub.mjs
// 自测兜底：队友的 server/zip.mjs、server/docx-read.mjs 还没落地时，
// 用这个最小实现按 CONTRACT 签名跑通 writeDocx 的逻辑。
// 正式代码永远优先 import 真模块，这货只是老子自己验证用的。
//
// 导出：unzip(buf) / zip(files) / readDocx(buf)

import { inflateRawSync, deflateRawSync } from 'node:zlib';

// ---------------------------------------------------------------------------
// CRC32
// ---------------------------------------------------------------------------
const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c >>> 0;
  }
  return t;
})();

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

// ---------------------------------------------------------------------------
// ZIP
// ---------------------------------------------------------------------------
function findEOCD(b) {
  const min = Math.max(0, b.length - 22 - 0xffff);
  for (let i = b.length - 22; i >= min; i--) {
    if (b[i] === 0x50 && b[i + 1] === 0x4b && b[i + 2] === 0x05 && b[i + 3] === 0x06) {
      const commentLen = b.readUInt16LE(i + 20);
      if (i + 22 + commentLen <= b.length) return i;
    }
  }
  throw new Error('unzip: 找不到 EOCD');
}

export function unzip(buf) {
  const b = Buffer.isBuffer(buf) ? buf : Buffer.from(buf);
  const dv = new DataView(b.buffer, b.byteOffset, b.byteLength);
  const eocd = findEOCD(b);
  const count = dv.getUint16(eocd + 10, true);
  const cdOffset = dv.getUint32(eocd + 16, true);
  if (count === 0xffff || cdOffset === 0xffffffff) throw new Error('unzip: 不支持 ZIP64');

  const files = new Map();
  let p = cdOffset;
  for (let i = 0; i < count; i++) {
    if (dv.getUint32(p, true) !== 0x02014b50) throw new Error('unzip: 中央目录签名不对');
    const method = dv.getUint16(p + 10, true);
    const compSize = dv.getUint32(p + 20, true);
    const nameLen = dv.getUint16(p + 28, true);
    const extraLen = dv.getUint16(p + 30, true);
    const commentLen = dv.getUint16(p + 32, true);
    const localOffset = dv.getUint32(p + 42, true);
    const name = b.toString('utf8', p + 46, p + 46 + nameLen);
    p += 46 + nameLen + extraLen + commentLen;

    if (dv.getUint32(localOffset, true) !== 0x04034b50) throw new Error('unzip: 本地头签名不对');
    const lNameLen = dv.getUint16(localOffset + 26, true);
    const lExtraLen = dv.getUint16(localOffset + 28, true);
    const dataStart = localOffset + 30 + lNameLen + lExtraLen;
    const raw = b.subarray(dataStart, dataStart + compSize);

    let out;
    if (method === 0) out = Buffer.from(raw);
    else if (method === 8) out = inflateRawSync(raw);
    else throw new Error('unzip: 不支持的压缩方法 ' + method);

    files.set(name, new Uint8Array(out.buffer, out.byteOffset, out.byteLength));
  }
  return files;
}

export function zip(files) {
  const entries = files instanceof Map ? [...files] : Object.entries(files);
  const now = new Date();
  const dosTime = (now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1);
  const dosDate = ((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate();

  const chunks = [];
  const central = [];
  let offset = 0;

  for (const [name, value] of entries) {
    const nameBuf = Buffer.from(String(name), 'utf8');
    const data = Buffer.isBuffer(value) ? value : Buffer.from(value);
    const crc = crc32(data);
    const comp = deflateRawSync(data);

    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0x0800, 6); // UTF-8 文件名
    local.writeUInt16LE(8, 8);
    local.writeUInt16LE(dosTime, 10);
    local.writeUInt16LE(dosDate, 12);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(comp.length, 18);
    local.writeUInt32LE(data.length, 22);
    local.writeUInt16LE(nameBuf.length, 26);
    local.writeUInt16LE(0, 28);
    chunks.push(local, nameBuf, comp);

    const c = Buffer.alloc(46);
    c.writeUInt32LE(0x02014b50, 0);
    c.writeUInt16LE(20, 4);
    c.writeUInt16LE(20, 6);
    c.writeUInt16LE(0x0800, 8);
    c.writeUInt16LE(8, 10);
    c.writeUInt16LE(dosTime, 12);
    c.writeUInt16LE(dosDate, 14);
    c.writeUInt32LE(crc, 16);
    c.writeUInt32LE(comp.length, 20);
    c.writeUInt32LE(data.length, 24);
    c.writeUInt16LE(nameBuf.length, 28);
    c.writeUInt16LE(0, 30);
    c.writeUInt16LE(0, 32);
    c.writeUInt16LE(0, 34);
    c.writeUInt16LE(0, 36);
    c.writeUInt32LE(0, 38);
    c.writeUInt32LE(offset, 42);
    central.push(c, nameBuf);

    offset += 30 + nameBuf.length + comp.length;
  }

  const cd = Buffer.concat(central);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(0, 4);
  eocd.writeUInt16LE(0, 6);
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(cd.length, 12);
  eocd.writeUInt32LE(offset, 16);
  eocd.writeUInt16LE(0, 20);

  const all = Buffer.concat([...chunks, cd, eocd]);
  return new Uint8Array(all.buffer, all.byteOffset, all.byteLength);
}

// ---------------------------------------------------------------------------
// XML 小工具
// ---------------------------------------------------------------------------
function isBoundary(ch) {
  return ch === undefined || ch === '>' || ch === '/' || ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r';
}

function startsWithTag(xml, i, qname) {
  const prefix = '<' + qname;
  return xml.startsWith(prefix, i) && isBoundary(xml[i + prefix.length]);
}

function findOpenTag(xml, from, to, qname) {
  const prefix = '<' + qname;
  let i = from;
  while (i < to) {
    const p = xml.indexOf(prefix, i);
    if (p < 0 || p >= to) return -1;
    if (isBoundary(xml[p + prefix.length])) return p;
    i = p + 1;
  }
  return -1;
}

function findElementEnd(xml, start, qname) {
  const prefix = '<' + qname;
  const closeTag = '</' + qname + '>';
  let depth = 0;
  let i = start;
  while (i < xml.length) {
    if (xml.startsWith(closeTag, i)) {
      depth--;
      i += closeTag.length;
      if (depth === 0) return i;
      continue;
    }
    if (xml.startsWith(prefix, i) && isBoundary(xml[i + prefix.length])) {
      const ch = xml[i + prefix.length];
      if (ch === '>') {
        depth++;
        i += prefix.length + 1;
        continue;
      }
      const gt = xml.indexOf('>', i);
      if (gt < 0) throw new Error('未闭合标签 ' + qname);
      if (xml[gt - 1] === '/') {
        if (depth === 0) return gt + 1;
        i = gt + 1;
        continue;
      }
      depth++;
      i = gt + 1;
      continue;
    }
    i++;
  }
  throw new Error(`未闭合 <${qname}> @${start}`);
}

function innerRange(xml, start, end, qname) {
  const gt = xml.indexOf('>', start);
  if (gt < 0) throw new Error('坏标签 ' + qname);
  if (xml[gt - 1] === '/') return [gt + 1, gt + 1];
  return [gt + 1, end - ('</' + qname + '>').length];
}

function tagText(xml, start) {
  const gt = xml.indexOf('>', start);
  return { tag: xml.slice(start, gt + 1), gt, selfClose: xml[gt - 1] === '/' };
}

function decodeXml(s) {
  return String(s)
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(parseInt(d, 10)))
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function attr(tag, name) {
  const re = new RegExp(name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '\\s*=\\s*"([^"]*)"');
  const m = re.exec(tag);
  return m ? decodeXml(m[1]) : null;
}

function definedOnly(o) {
  const out = {};
  for (const [k, v] of Object.entries(o)) if (v !== undefined) out[k] = v;
  return out;
}

// ---------------------------------------------------------------------------
// 格式属性
// ---------------------------------------------------------------------------
function boolProp(xml, from, to, qname) {
  const p = findOpenTag(xml, from, to, qname);
  if (p < 0) return undefined;
  const v = attr(tagText(xml, p).tag, 'w:val');
  if (v == null) return true;
  const lv = v.toLowerCase();
  return !(lv === '0' || lv === 'false' || lv === 'off' || lv === 'none');
}

function intProp(xml, from, to, qname) {
  const p = findOpenTag(xml, from, to, qname);
  if (p < 0) return undefined;
  const v = attr(tagText(xml, p).tag, 'w:val');
  if (v == null) return undefined;
  const n = parseInt(v, 10);
  return Number.isNaN(n) ? undefined : n;
}

function colorProp(xml, from, to) {
  const p = findOpenTag(xml, from, to, 'w:color');
  if (p < 0) return undefined;
  const v = attr(tagText(xml, p).tag, 'w:val');
  if (v == null || v === 'auto') return undefined;
  return v;
}

function fontProp(xml, from, to) {
  const p = findOpenTag(xml, from, to, 'w:rFonts');
  if (p < 0) return undefined;
  const tag = tagText(xml, p).tag;
  return attr(tag, 'w:eastAsia') ?? attr(tag, 'w:ascii') ?? attr(tag, 'w:hAnsi') ?? undefined;
}

function parseRProps(xml, start, end) {
  const [from, to] = innerRange(xml, start, end, 'w:rPr');
  return {
    font: fontProp(xml, from, to),
    bold: boolProp(xml, from, to, 'w:b'),
    italic: boolProp(xml, from, to, 'w:i'),
    underline: boolProp(xml, from, to, 'w:u'),
    size: intProp(xml, from, to, 'w:sz'),
    color: colorProp(xml, from, to),
  };
}

function parsePProps(xml, start, end) {
  const [from, to] = innerRange(xml, start, end, 'w:pPr');
  const out = {};

  const jc = findOpenTag(xml, from, to, 'w:jc');
  if (jc >= 0) {
    const v = attr(tagText(xml, jc).tag, 'w:val');
    if (v != null) out.align = v;
  }

  const sp = findOpenTag(xml, from, to, 'w:spacing');
  if (sp >= 0) {
    const tag = tagText(xml, sp).tag;
    const before = attr(tag, 'w:before');
    if (before != null) out.spaceBefore = parseInt(before, 10);
    const after = attr(tag, 'w:after');
    if (after != null) out.spaceAfter = parseInt(after, 10);
    const line = attr(tag, 'w:line');
    if (line != null) out.lineValue = parseInt(line, 10);
    const rule = attr(tag, 'w:lineRule');
    if (rule != null) out.lineRule = rule;
  }

  const ind = findOpenTag(xml, from, to, 'w:ind');
  if (ind >= 0) {
    const tag = tagText(xml, ind).tag;
    const left = attr(tag, 'w:left');
    if (left != null) out.indentLeft = parseInt(left, 10);
    const right = attr(tag, 'w:right');
    if (right != null) out.indentRight = parseInt(right, 10);
    const first = attr(tag, 'w:firstLine');
    if (first != null) out.indentFirst = parseInt(first, 10);
  }

  return out;
}

// ---------------------------------------------------------------------------
// styles.xml
// ---------------------------------------------------------------------------
const DEFAULT_STYLE = {
  font: '宋体', size: 21, bold: false, italic: false, underline: false,
  color: '000000', align: 'left',
  spaceBefore: 0, spaceAfter: 0, lineRule: 'auto', lineValue: 240,
  indentLeft: 0, indentRight: 0, indentFirst: 0,
};

function parseStylesXml(xml) {
  const defaults = { ...DEFAULT_STYLE };

  if (xml) {
    const dd = findOpenTag(xml, 0, xml.length, 'w:docDefaults');
    if (dd >= 0) {
      const dde = findElementEnd(xml, dd, 'w:docDefaults');
      const rpr = findOpenTag(xml, dd, dde, 'w:rPr');
      if (rpr >= 0) Object.assign(defaults, definedOnly(parseRProps(xml, rpr, findElementEnd(xml, rpr, 'w:rPr'))));
      const ppr = findOpenTag(xml, dd, dde, 'w:pPr');
      if (ppr >= 0) Object.assign(defaults, definedOnly(parsePProps(xml, ppr, findElementEnd(xml, ppr, 'w:pPr'))));
    }
  }

  const raw = {};
  if (xml) {
    let i = 0;
    while (i < xml.length) {
      const s = findOpenTag(xml, i, xml.length, 'w:style');
      if (s < 0) break;
      const e = findElementEnd(xml, s, 'w:style');
      const styleId = attr(tagText(xml, s).tag, 'w:styleId');
      if (styleId) {
        const props = {};
        const based = findOpenTag(xml, s, e, 'w:basedOn');
        if (based >= 0) props.basedOn = attr(tagText(xml, based).tag, 'w:val');

        const ppr = findOpenTag(xml, s, e, 'w:pPr');
        if (ppr >= 0) Object.assign(props, definedOnly(parsePProps(xml, ppr, findElementEnd(xml, ppr, 'w:pPr'))));

        const rpr = findOpenTag(xml, s, e, 'w:rPr');
        if (rpr >= 0) Object.assign(props, definedOnly(parseRProps(xml, rpr, findElementEnd(xml, rpr, 'w:rPr'))));

        raw[styleId] = props;
      }
      i = e;
    }
  }

  const resolved = {};
  const resolving = new Set();
  function resolve(id) {
    if (resolved[id]) return resolved[id];
    const r = raw[id];
    if (!r) return { ...defaults };
    if (resolving.has(id)) return { ...defaults }; // 循环 basedOn，直接掐断
    resolving.add(id);
    const base = r.basedOn ? resolve(r.basedOn) : { ...defaults };
    const out = { ...base };
    for (const [k, v] of Object.entries(r)) if (k !== 'basedOn') out[k] = v;
    resolving.delete(id);
    resolved[id] = out;
    return out;
  }
  for (const id of Object.keys(raw)) resolve(id);

  const styles = {};
  for (const [id, g] of Object.entries(resolved)) {
    styles[id] = {
      font: g.font ?? DEFAULT_STYLE.font,
      size: g.size ?? DEFAULT_STYLE.size,
      bold: g.bold ?? DEFAULT_STYLE.bold,
      italic: g.italic ?? DEFAULT_STYLE.italic,
      underline: g.underline ?? DEFAULT_STYLE.underline,
      color: g.color ?? DEFAULT_STYLE.color,
      align: g.align ?? DEFAULT_STYLE.align,
      spaceBefore: g.spaceBefore ?? DEFAULT_STYLE.spaceBefore,
      spaceAfter: g.spaceAfter ?? DEFAULT_STYLE.spaceAfter,
      lineRule: g.lineRule ?? DEFAULT_STYLE.lineRule,
      lineValue: g.lineValue ?? DEFAULT_STYLE.lineValue,
      indentLeft: g.indentLeft ?? DEFAULT_STYLE.indentLeft,
      indentRight: g.indentRight ?? DEFAULT_STYLE.indentRight,
      indentFirst: g.indentFirst ?? DEFAULT_STYLE.indentFirst,
    };
  }
  if (!styles.Normal) styles.Normal = { ...DEFAULT_STYLE };

  return { styles, defaults };
}

// ---------------------------------------------------------------------------
// 块解析
// ---------------------------------------------------------------------------
function parseRun(xml, start, end, id, style, d) {
  const [from, to] = innerRange(xml, start, end, 'w:r');

  let rp = {};
  const rpr = findOpenTag(xml, from, to, 'w:rPr');
  if (rpr >= 0) rp = definedOnly(parseRProps(xml, rpr, findElementEnd(xml, rpr, 'w:rPr')));

  let text = '';
  let i = from;
  while (i < to) {
    if (startsWithTag(xml, i, 'w:t')) {
      const gt = xml.indexOf('>', i);
      if (xml[gt - 1] === '/') { i = gt + 1; continue; }
      const close = xml.indexOf('</w:t>', gt + 1);
      if (close < 0) break;
      text += decodeXml(xml.slice(gt + 1, close));
      i = close + 6;
    } else if (startsWithTag(xml, i, 'w:tab')) {
      text += '\t';
      i = xml.indexOf('>', i) + 1;
    } else if (startsWithTag(xml, i, 'w:br')) {
      text += '\n';
      i = xml.indexOf('>', i) + 1;
    } else if (startsWithTag(xml, i, 'w:tbl')) {
      i = findElementEnd(xml, i, 'w:tbl');
    } else if (startsWithTag(xml, i, 'w:p')) {
      i = findElementEnd(xml, i, 'w:p');
    } else {
      i++;
    }
  }

  const pick = (a, b, c) => (a !== undefined ? a : (b !== undefined ? b : c));

  return {
    id,
    text,
    font: pick(rp.font, style.font, d.font) ?? null,
    size: pick(rp.size, style.size, d.size) ?? null,
    bold: pick(rp.bold, style.bold, d.bold) ?? false,
    italic: pick(rp.italic, style.italic, d.italic) ?? false,
    underline: pick(rp.underline, style.underline, d.underline) ?? false,
    color: pick(rp.color, style.color, d.color) ?? null,
    styleId: null,
  };
}

function parseParagraph(xml, start, end, id, ctx) {
  const [from, to] = innerRange(xml, start, end, 'w:p');

  let pProps = {};
  let numId = null;
  let ilvl = 0;
  let pStyle = null;

  const ppr = findOpenTag(xml, from, to, 'w:pPr');
  if (ppr >= 0) {
    const ppre = findElementEnd(xml, ppr, 'w:pPr');
    const [pf, pt] = innerRange(xml, ppr, ppre, 'w:pPr');
    pProps = definedOnly(parsePProps(xml, ppr, ppre));

    const ps = findOpenTag(xml, pf, pt, 'w:pStyle');
    if (ps >= 0) pStyle = attr(tagText(xml, ps).tag, 'w:val');

    const np = findOpenTag(xml, pf, pt, 'w:numPr');
    if (np >= 0) {
      const npe = findElementEnd(xml, np, 'w:numPr');
      const [nf, nt] = innerRange(xml, np, npe, 'w:numPr');
      const lv = findOpenTag(xml, nf, nt, 'w:ilvl');
      if (lv >= 0) ilvl = parseInt(attr(tagText(xml, lv).tag, 'w:val') || '0', 10) || 0;
      const nid = findOpenTag(xml, nf, nt, 'w:numId');
      if (nid >= 0) numId = attr(tagText(xml, nid).tag, 'w:val');
    }
  }

  const style = pStyle ? (ctx.styles[pStyle] || {}) : {};
  const d = ctx.defaults;

  const runs = [];
  let i = from;
  let ri = 0;
  while (i < to) {
    const rs = findOpenTag(xml, i, to, 'w:r');
    if (rs < 0) break;
    const re = findElementEnd(xml, rs, 'w:r');
    runs.push(parseRun(xml, rs, re, `${id}:r${ri++}`, style, d));
    i = re;
  }

  return {
    id,
    type: 'para',
    pStyle: pStyle || null,
    align: pProps.align ?? style.align ?? null,
    indentLeft: pProps.indentLeft ?? null,
    indentFirst: pProps.indentFirst ?? null,
    numId,
    ilvl,
    runs,
  };
}

function parseBlocksInRange(xml, from, to, ctx, nextId, rangeSink) {
  const blocks = [];
  let i = from;
  while (i < to) {
    const lt = xml.indexOf('<', i);
    if (lt < 0 || lt >= to) break;
    i = lt;

    if (startsWithTag(xml, i, 'w:p')) {
      const end = findElementEnd(xml, i, 'w:p');
      const id = nextId();
      if (rangeSink) rangeSink.set(id, [i, end]);
      blocks.push(parseParagraph(xml, i, end, id, ctx));
      i = end;
    } else if (startsWithTag(xml, i, 'w:tbl')) {
      const end = findElementEnd(xml, i, 'w:tbl');
      const id = nextId();
      if (rangeSink) rangeSink.set(id, [i, end]);
      blocks.push(parseTable(xml, i, end, id, ctx));
      i = end;
    } else {
      i++;
    }
  }
  return blocks;
}

function parseTable(xml, start, end, id, ctx) {
  const [from, to] = innerRange(xml, start, end, 'w:tbl');
  const rows = [];
  let n = 0;
  let i = from;

  while (i < to) {
    const trS = findOpenTag(xml, i, to, 'w:tr');
    if (trS < 0) break;
    const trE = findElementEnd(xml, trS, 'w:tr');
    const [cf, ct] = innerRange(xml, trS, trE, 'w:tr');

    const cells = [];
    let j = cf;
    while (j < ct) {
      const tcS = findOpenTag(xml, j, ct, 'w:tc');
      if (tcS < 0) break;
      const tcE = findElementEnd(xml, tcS, 'w:tc');
      const [xf, xt] = innerRange(xml, tcS, tcE, 'w:tc');
      const nestedGen = () => `${id}:${n++}`;
      const cellBlocks = parseBlocksInRange(xml, xf, xt, ctx, nestedGen, null);
      cells.push({ blocks: cellBlocks });
      j = tcE;
    }

    rows.push(cells);
    i = trE;
  }

  return { id, type: 'table', rows };
}

// ---------------------------------------------------------------------------
// readDocx
// ---------------------------------------------------------------------------
export function readDocx(buf) {
  const files = unzip(buf);
  const docEntry = files.get('word/document.xml');
  if (!docEntry) throw new Error('readDocx: 没有 word/document.xml');
  const docXml = Buffer.from(docEntry).toString('utf8');

  const stylesEntry = files.get('word/styles.xml');
  const stylesXml = stylesEntry ? Buffer.from(stylesEntry).toString('utf8') : '';
  const { styles, defaults } = parseStylesXml(stylesXml);
  const ctx = { styles, defaults };

  const bodyOpen = /<w:body\b[^>]*>/.exec(docXml);
  const bodyStart = bodyOpen ? bodyOpen.index + bodyOpen[0].length : 0;
  const closeIdx = docXml.lastIndexOf('</w:body>');
  const bodyClose = closeIdx >= 0 ? closeIdx : docXml.length;

  let counter = 1;
  const blockRanges = new Map();
  const nextId = () => `b${counter++}`;

  const blocks = parseBlocksInRange(docXml, bodyStart, bodyClose, ctx, nextId, blockRanges);

  // body 末尾的 sectPr（取最后一个）
  let sectStart = -1;
  let k = bodyStart;
  while (k < bodyClose) {
    const s = findOpenTag(docXml, k, bodyClose, 'w:sectPr');
    if (s < 0) break;
    sectStart = s;
    k = s + 1;
  }

  let pageW = 11906;
  let pageH = 16838;
  const margins = { top: 1440, right: 1800, bottom: 1440, left: 1800 };

  if (sectStart >= 0) {
    const sectEnd = findElementEnd(docXml, sectStart, 'w:sectPr');
    const [sf, st] = innerRange(docXml, sectStart, sectEnd, 'w:sectPr');

    const pgsz = findOpenTag(docXml, sf, st, 'w:pgSz');
    if (pgsz >= 0) {
      const tag = tagText(docXml, pgsz).tag;
      const w = attr(tag, 'w:w');
      if (w != null) pageW = parseInt(w, 10) || pageW;
      const h = attr(tag, 'w:h');
      if (h != null) pageH = parseInt(h, 10) || pageH;
    }

    const pgmar = findOpenTag(docXml, sf, st, 'w:pgMar');
    if (pgmar >= 0) {
      const tag = tagText(docXml, pgmar).tag;
      for (const [key, name] of [['top', 'w:top'], ['right', 'w:right'], ['bottom', 'w:bottom'], ['left', 'w:left']]) {
        const v = attr(tag, name);
        if (v != null) margins[key] = parseInt(v, 10) || 0;
      }
    }
  }

  const bodyEnd = sectStart >= 0 ? sectStart : bodyClose;

  return {
    doc: {
      docId: 'stub-doc',
      rev: 1,
      meta: { title: '', author: '' },
      styles,
      sections: [{ pageW, pageH, margins, header: null, footer: null, blocks }],
    },
    docXml,
    blockRanges,
    files,
    bodyEnd,
  };
}
