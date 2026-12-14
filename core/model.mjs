// 文档模型的唯一权威定义，所有模块只认这里导出的 shape。

let _seq = 0;

export function nextId(prefix = 'n') {
  _seq += 1;
  return `${prefix}${_seq.toString(36)}_${Math.random().toString(36).slice(2, 8)}`;
}

export function resetIds() { _seq = 0; }

export const DEFAULT_PARA_STYLE = {
  font: '宋体', size: 21, bold: false, italic: false, underline: false,
  color: '000000', align: 'left',
  spaceBefore: 0, spaceAfter: 0, lineRule: 'auto', lineValue: 240,
  indentLeft: 0, indentRight: 0, indentFirst: 0,
};

export function makeRun(text, props = {}) {
  return {
    id: nextId('r'), text,
    font: props.font ?? null, size: props.size ?? null,
    bold: props.bold ?? false, italic: props.italic ?? false,
    underline: props.underline ?? false, color: props.color ?? null,
    styleId: props.styleId ?? null,
  };
}

export function makePara(runs = [], props = {}) {
  return {
    id: nextId('b'), type: 'para',
    pStyle: props.pStyle ?? null,
    align: props.align ?? null,
    indentLeft: props.indentLeft ?? null,
    indentFirst: props.indentFirst ?? null,
    numId: props.numId ?? null,
    ilvl: props.ilvl ?? 0,
    runs,
  };
}

export function makeTable(rows = []) {
  return { id: nextId('t'), type: 'table', rows };
}

export function makeSection(blocks = []) {
  return {
    pageW: 11906, pageH: 16838,
    margins: { top: 1440, right: 1800, bottom: 1440, left: 1800 },
    header: null, footer: null,
    blocks,
  };
}

export function makeDoc(sections = [makeSection()], meta = {}) {
  return {
    docId: nextId('D'), rev: 1,
    meta: { title: meta.title ?? 'Untitled', author: meta.author ?? '', ...meta },
    styles: { Normal: { ...DEFAULT_PARA_STYLE } },
    sections,
  };
}

// 文档统计的唯一实现：块数与字数，web / server 两侧共用。
// 块数：所有 section 的块，表格单元格内的块递归计数。
// 字数：CJK 按字、Latin/数字按词；图片块计入块数但不计字。
export function countDocStats(doc) {
  const CJK = /[㐀-䶿一-鿿豈-﫿]/g;
  const LATIN = /[A-Za-z0-9_]+/g;

  let blocks = 0;
  let words = 0;

  const paraText = (b) => (b.runs || []).map((r) => r.text || '').join('');

  const walk = (list) => {
    for (const b of list || []) {
      if (!b) continue;
      blocks += 1;
      if (b.type === 'para') {
        const t = paraText(b);
        words += (t.match(CJK) || []).length;
        words += (t.match(LATIN) || []).length;
      } else if (b.type === 'table') {
        for (const row of b.rows || []) {
          for (const cell of row || []) walk(cell && cell.blocks);
        }
      }
    }
  };

  for (const section of (doc && doc.sections) || []) walk(section.blocks);
  return { blocks, words };
}
