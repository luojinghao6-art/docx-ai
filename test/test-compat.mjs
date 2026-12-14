// test/test-compat.mjs — 拿 python-docx 当裁判，验证我们写出的 docx 是真合法。
// 覆盖：下划线 none、Content_Types 顺序、缺 tblGrid 的老表补网格、gridSpan 保真。
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { writeFileSync, mkdtempSync, rmSync } from 'node:fs';
import { spawnSync } from 'node:child_process';

import { readDocx } from '../server/docx-read.mjs';
import { writeDocx } from '../server/docx-write.mjs';
import { zip, unzip } from '../server/zip.mjs';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

let pass = 0;
let fail = 0;
function check(name, cond, detail = '') {
  if (cond) {
    pass++;
    console.log(`PASS  ${name}${detail ? '  ' + detail : ''}`);
  } else {
    fail++;
    console.log(`FAIL  ${name}${detail ? '  ' + detail : ''}`);
  }
}

const enc = (s) => new TextEncoder().encode(s);

// 注意：这里故意不放 png 的 <Default>，加图片时才真正触发 Content_Types 插入。
function makeDocx(bodyXml) {
  const document =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>${bodyXml}` +
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>';

  const styles =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr>` +
    '<w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman"/><w:sz w:val="21"/>' +
    '</w:rPr></w:rPrDefault></w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>';

  const contentTypes =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
    '</Types>';

  const rootRels =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    `<Relationship Id="rId1" Type="${REL_NS}/officeDocument" Target="word/document.xml"/></Relationships>`;

  const docRels =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    `<Relationship Id="rId1" Type="${REL_NS}/styles" Target="styles.xml"/></Relationships>`;

  return zip(new Map([
    ['[Content_Types].xml', enc(contentTypes)],
    ['_rels/.rels', enc(rootRels)],
    ['word/document.xml', enc(document)],
    ['word/styles.xml', enc(styles)],
    ['word/_rels/document.xml.rels', enc(docRels)],
  ]));
}

function para(text, prXml = '') {
  return `<w:p><w:r>${prXml ? `<w:rPr>${prXml}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
}

function makeParaBlock(id, text) {
  return {
    id, type: 'para', pStyle: null, align: null,
    indentLeft: null, indentFirst: null, numId: null, ilvl: 0,
    runs: [{
      id: id + 'r0', text, font: null, size: null,
      bold: false, italic: false, underline: false, color: null, styleId: null,
    }],
  };
}

function docXmlOf(bytes) {
  return Buffer.from(unzip(bytes).get('word/document.xml')).toString('utf8');
}

function runPython(script, docPath) {
  return spawnSync('python', ['-I', '-c', script, docPath], { encoding: 'utf8' });
}

function pyReport(name, r, markers) {
  const out = `${r.stdout || ''}${r.stderr || ''}`;
  const ok = r.status === 0 && markers.every((m) => out.includes(m));
  if (!ok) console.log(`---- python (${name}) exit=${r.status} ----\n${out.trim().slice(0, 1200)}`);
  return { ok, out };
}

const PNG_B64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAE0lEQVR42mP4z8DwHwwZGP6DAQBJyAn3oJL+eAAAAABJRU5ErkJggg==';
const PNG_URL = `data:image/png;base64,${PNG_B64}`;

const tmp = mkdtempSync(join(tmpdir(), 'docx-compat-'));

// =========================================================================
// [1] 我们写出的文件：python-docx 能打开；下划线 none；Content_Types 顺序对
// =========================================================================
console.log('=== [1] python-docx 打开我们写出的文件 ===');
{
  const body =
    para('关下划线段', '<w:u w:val="0"/>') +
    // 故意造一个没有 <w:tblGrid> 的烂表
    '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>' +
    '<w:tr>' +
    `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para('格A')}</w:tc>` +
    `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para('格B')}</w:tc>` +
    '</w:tr></w:tbl>';

  const orig = readDocx(makeDocx(body));
  const tbl = orig.doc.sections[0].blocks.find((b) => b.type === 'table');
  check('1 读: 单元格 tcW 进模型', tbl.rows[0][0].tcW === 3000, String(tbl.rows[0][0].tcW));

  const doc = structuredClone(orig.doc);
  doc.sections[0].blocks[0].runs[0].text = '关下划线改';
  // 只改格子里的段落 → 走局部补丁，不给 tblGrid 就还是烂表
  const ntbl = doc.sections[0].blocks.find((b) => b.type === 'table');
  ntbl.rows[0][0].blocks[0].runs[0].text = '格A改';
  // 加图 → 触发 Content_Types 里新增 png <Default>
  doc.sections[0].blocks.push({
    id: 'compat-img', type: 'image', relId: null,
    width: 914400, height: 914400, src: PNG_URL,
  });

  const out = writeDocx(orig, doc);
  const xml = docXmlOf(out);
  const files = unzip(out);
  const ctXml = Buffer.from(files.get('[Content_Types].xml')).toString('utf8');

  check('1 写: 下划线是 w:val="none"', xml.includes('<w:u w:val="none"/>'));
  check('1 写: 不再出现非法的 w:u w:val="0"', !xml.includes('<w:u w:val="0"/>'));

  const gridCols = [...xml.matchAll(/<w:gridCol\b[^>]*w:w="(\d+)"/g)].map((m) => m[1]);
  check('1 写: 局部补丁的老表补了 tblGrid', xml.includes('<w:tblGrid>') && gridCols.length === 2,
    gridCols.join(','));
  check('1 写: tblGrid 紧跟 tblPr', xml.includes('</w:tblPr><w:tblGrid>'));
  check('1 写: tblGrid 宽度来自 tcW', gridCols.every((w) => w === '3000'), gridCols.join(','));

  const defaults = [...ctXml.matchAll(/<Default\b/g)].map((m) => m.index);
  const overrides = [...ctXml.matchAll(/<Override\b/g)].map((m) => m.index);
  check('1 写: Content_Types 有 png Default',
    /<Default\b[^>]*Extension="png"/i.test(ctXml));
  check('1 写: 所有 Default 都在 Override 之前',
    defaults.length > 0 && overrides.length > 0 && Math.max(...defaults) < Math.min(...overrides),
    `defaults=${JSON.stringify(defaults)} overrides=${JSON.stringify(overrides)}`);

  const outPath = join(tmp, 'compat1.docx');
  writeFileSync(outPath, out);

  const py = String.raw`
import sys, zipfile
import xml.etree.ElementTree as ET
from docx import Document

p = sys.argv[1]
d = Document(p)                       # 打不开这里就炸
t = d.tables[0]
grid = t._tbl.tblGrid
gcols = grid.gridCol_lst
assert gcols is not None and len(gcols) == 2, ('grid', len(gcols) if gcols is not None else None)

vals = []
for para in d.paragraphs:
    for r in para.runs:
        if '关下划线改' in r.text:
            vals.append(r.font.underline)
assert vals and all(v is False for v in vals), ('underline', vals)

z = zipfile.ZipFile(p)
root = ET.fromstring(z.read('[Content_Types].xml'))
tags = [c.tag.split('}')[-1] for c in root]
seen_override = False
for tag in tags:
    if tag == 'Override':
        seen_override = True
    elif tag == 'Default' and seen_override:
        raise AssertionError(('ct-order', tags))
assert 'Default' in tags and 'Override' in tags, tags

print('PY_TABLES=%d PY_GRIDCOLS=%d PY_UNDERLINE=%r PY_INLINE=%d' % (
    len(d.tables), len(gcols), vals, len(d.inline_shapes)))
print('PY_CT_ORDER=' + ','.join(tags))
print('PYOK')
`;
  const r = runPython(py, outPath);
  const { ok } = pyReport('compat1', r, ['PYOK', 'PY_GRIDCOLS=2', 'PY_UNDERLINE=[False]']);
  check('1 python-docx: 打开无异常 + 表格有 tblGrid + 下划线 false + CT 顺序正确', ok);
  if (r.status === 0) process.stdout.write(r.stdout);
}

// =========================================================================
// [2] 带 gridSpan 的外部 docx：读 → 写 → python-docx 读，跨度必须还在
// =========================================================================
console.log('\n=== [2] gridSpan 读 → 写 → python-docx 读 ===');
{
  const cell = (text, pr) =>
    `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${pr}</w:tcPr>${para(text)}</w:tc>`;
  const body =
    '<w:tbl>' +
    '<w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="1500"/><w:gridCol w:w="3000"/></w:tblGrid>' +
    '<w:tr>' +
    cell('合并头', '<w:gridSpan w:val="2"/><w:vMerge w:val="restart"/>') +
    cell('右上', '') +
    '</w:tr>' +
    '<w:tr>' +
    cell('合并体', '<w:gridSpan w:val="2"/><w:vMerge/>') +
    cell('右下', '') +
    '</w:tr>' +
    '</w:tbl>';

  const orig = readDocx(makeDocx(body));
  const tbl = orig.doc.sections[0].blocks.find((b) => b.type === 'table');
  check('2 读: gridSpan 进模型', tbl.rows[0][0].gridSpan === 2, String(tbl.rows[0][0].gridSpan));
  check('2 读: vMerge restart 进模型', tbl.rows[0][0].vMerge === 'restart', String(tbl.rows[0][0].vMerge));
  check('2 读: vMerge continue 进模型', tbl.rows[1][0].vMerge === 'continue', String(tbl.rows[1][0].vMerge));

  const doc = structuredClone(orig.doc);
  const ntbl = doc.sections[0].blocks.find((b) => b.type === 'table');
  // 加一个段落到格子里 → 形状变了 → 走整表重建，强制 serializeTable 写回结构
  ntbl.rows[0][0].blocks.push(makeParaBlock('compat-extra', '追加段'));

  const out = writeDocx(orig, doc);
  const xml = docXmlOf(out);

  check('2 写: 整表重建仍输出 tblGrid', /<w:tblGrid>.*<w:gridCol/s.test(xml));
  check('2 写: 写回 gridSpan=2', xml.includes('<w:gridSpan w:val="2"/>'));
  check('2 写: 写回 vMerge restart', xml.includes('<w:vMerge w:val="restart"/>'));
  check('2 写: 写回 vMerge 延续', xml.includes('<w:vMerge/>'));
  check('2 写: 不再硬写 2400', !xml.includes('w:gridCol w:w="2400"'));
  const tcW3000 = [...xml.matchAll(/<w:tcW\b[^>]*w:w="3000"/g)].length;
  check('2 写: 四个格子 tcW=3000 全部保真', tcW3000 === 4, String(tcW3000));
  const gridCols2 = [...xml.matchAll(/<w:gridCol\b[^>]*w:w="(\d+)"/g)].map((m) => m[1]);
  check('2 写: tblGrid 按 tcW 摊列宽', gridCols2.join(',') === '1500,1500,3000', gridCols2.join(','));

  const re = readDocx(out);
  const rtbl = re.doc.sections[0].blocks.find((b) => b.type === 'table');
  check('2 回读: gridSpan 还是 2', rtbl.rows[0][0].gridSpan === 2, String(rtbl.rows[0][0].gridSpan));
  check('2 回读: vMerge 还是 restart/continue',
    rtbl.rows[0][0].vMerge === 'restart' && rtbl.rows[1][0].vMerge === 'continue');

  const outPath = join(tmp, 'compat2.docx');
  writeFileSync(outPath, out);

  const py = String.raw`
import sys
from docx import Document

p = sys.argv[1]
d = Document(p)
t = d.tables[0]
assert len(t._tbl.tblGrid.gridCol_lst) == 3, len(t._tbl.tblGrid.gridCol_lst)
span = t.cell(0, 0).grid_span
assert span == 2, ('gridSpan', span)
text = t.cell(0, 0).text
assert '合并头' in text, text
print('PY_SPAN=%d PY_GRIDCOLS=%d PY_TEXT=%s' % (span, len(t._tbl.tblGrid.gridCol_lst), text.strip()))
print('PYOK')
`;
  const r = runPython(py, outPath);
  const { ok } = pyReport('compat2', r, ['PYOK', 'PY_SPAN=2', 'PY_GRIDCOLS=3']);
  check('2 python-docx: 打开无异常 + gridSpan 保留为 2', ok);
  if (r.status === 0) process.stdout.write(r.stdout);
}

rmSync(tmp, { recursive: true, force: true });

console.log(`\n结果: ${pass} PASS, ${fail} FAIL`);
if (fail > 0) process.exit(1);
