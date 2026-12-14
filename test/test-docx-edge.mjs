// test/test-docx-edge.mjs — 五条实测 bug 的回归测试。
// fixture 全部用 server/zip.mjs 现场造，不依赖 corpus 里的文件。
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
let skipped = 0;
const ALLOW_SKIP = process.env.ALLOW_SKIP === '1';
function check(name, cond, detail = '') {
  if (cond) {
    pass++;
    console.log(`PASS  ${name}${detail ? '  ' + detail : ''}`);
  } else {
    fail++;
    console.log(`FAIL  ${name}${detail ? '  ' + detail : ''}`);
  }
}
function skipOrFail(name, detail = '') {
  if (ALLOW_SKIP) {
    skipped++;
    console.log(`SKIP  ${name}${detail ? '  ' + detail : ''}`);
    return true;
  }
  fail++;
  console.log(`FAIL  ${name}${detail ? '  ' + detail : ''}  (依赖缺失；ALLOW_SKIP=1 可临时跳过)`);
  return false;
}

// ---------------------------------------------------------------- fixture

const enc = (s) => new TextEncoder().encode(s);

function makeDocx(bodyXml, { extraRels = '', media = new Map() } = {}) {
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
    '<Default Extension="png" ContentType="image/png"/>' +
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
    `<Relationship Id="rId1" Type="${REL_NS}/styles" Target="styles.xml"/>` +
    extraRels +
    '</Relationships>';

  const files = new Map([
    ['[Content_Types].xml', enc(contentTypes)],
    ['_rels/.rels', enc(rootRels)],
    ['word/document.xml', enc(document)],
    ['word/styles.xml', enc(styles)],
    ['word/_rels/document.xml.rels', enc(docRels)],
  ]);
  for (const [k, v] of media) files.set(k, v);
  return zip(files);
}

function docXmlOf(bytes) {
  return Buffer.from(unzip(bytes).get('word/document.xml')).toString('utf8');
}

function filesMap(bytes) {
  return unzip(bytes);
}

function blockText(b) {
  if (!b) return '';
  if (b.type === 'para') return (b.runs || []).map((r) => r.text || '').join('');
  if (b.type === 'table') {
    return (b.rows || [])
      .map((row) => (row || []).map((cell) => (cell.blocks || []).map(blockText).join('')).join('|'))
      .join(';');
  }
  return '';
}

function setParaText(block, text) {
  const base = (block.runs && block.runs[0]) || {};
  block.runs = [{ ...base, text }];
}

function countOf(xml, needle) {
  return String(xml).split(needle).length - 1;
}

const PNG_B64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAE0lEQVR42mP4z8DwHwwZGP6DAQBJyAn3oJL+eAAAAABJRU5ErkJggg==';
const PNG = Buffer.from(PNG_B64, 'base64');

function drawingXml(rid, cx = 914400, cy = 914400) {
  return (
    '<w:drawing>' +
    '<wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0">' +
    `<wp:extent cx="${cx}" cy="${cy}"/>` +
    '<wp:docPr id="1" name="Picture 1"/>' +
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
    '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    `<pic:blipFill><a:blip xmlns:r="${R_NS}" r:embed="${rid}"/></pic:blipFill>` +
    '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>'
  );
}

const IMG_REL =
  `<Relationship Id="rId2" Type="${REL_NS}/image" Target="media/pic.png"/>`;

// =========================================================================
// [1] 带图段落：改文字不丢图；同段改图不再区间重叠
// =========================================================================
console.log('=== [1] 带图段落 ===');
{
  const body =
    '<w:p><w:r><w:t xml:space="preserve">原始文字</w:t></w:r>' +
    `<w:r>${drawingXml('rId2')}</w:r></w:p>`;
  const fixture = makeDocx(body, {
    extraRels: IMG_REL,
    media: new Map([['word/media/pic.png', PNG]]),
  });

  // 1a. 只改文字
  const orig = readDocx(fixture);
  const para = orig.doc.sections[0].blocks.find((b) => b.type === 'para');
  const img = orig.doc.sections[0].blocks.find((b) => b.type === 'image');
  check('1a 读: 段落捕获 keepXml', !!para && typeof para.keepXml === 'string' && para.keepXml.includes('<w:drawing>'));
  check('1a 读: 图片块解析到 rId2', !!img && img.relId === 'rId2', img && String(img.relId));

  const doc1 = structuredClone(orig.doc);
  setParaText(doc1.sections[0].blocks.find((b) => b.type === 'para'), '改后的文字');
  const out1 = writeDocx(orig, doc1);
  const xml1 = docXmlOf(out1);
  const files1 = filesMap(out1);

  check('1a 写: 新文字在', xml1.includes('改后的文字'));
  check('1a 写: drawing 没丢', xml1.includes('<w:drawing>') && xml1.includes('r:embed="rId2"'));
  check('1a 写: 只有一个 drawing', countOf(xml1, '<w:drawing') === 1, `count=${countOf(xml1, '<w:drawing')}`);
  check('1a 写: media 还在', files1.has('word/media/pic.png') &&
    Buffer.compare(Buffer.from(files1.get('word/media/pic.png')), PNG) === 0);

  const re1 = readDocx(out1);
  const re1Para = re1.doc.sections[0].blocks.find((b) => b.type === 'para');
  const re1Imgs = re1.doc.sections[0].blocks.filter((b) => b.type === 'image');
  check('1a 回读: 文字正确', blockText(re1Para) === '改后的文字', blockText(re1Para));
  check('1a 回读: 图片块还在', re1Imgs.length === 1 && re1Imgs[0].relId === 'rId2', `imgs=${re1Imgs.length}`);

  // 1b. 同一段同时改文字和图片尺寸
  const orig2 = readDocx(fixture);
  const doc2 = structuredClone(orig2.doc);
  const para2 = doc2.sections[0].blocks.find((b) => b.type === 'para');
  const img2 = doc2.sections[0].blocks.find((b) => b.type === 'image');
  setParaText(para2, '同段改图文字');
  img2.width = 1828800;
  img2.height = 1828800;

  let out2 = null;
  let throw2 = null;
  try {
    out2 = writeDocx(orig2, doc2);
  } catch (err) {
    throw2 = err;
  }
  check('1b 同段改图不抛区间重叠', throw2 === null, throw2 && throw2.message);

  if (out2) {
    const xml2 = docXmlOf(out2);
    check('1b 新文字在', xml2.includes('同段改图文字'));
    check('1b 新尺寸在', xml2.includes('cx="1828800"') && xml2.includes('cy="1828800"'));
    check('1b 没有重复 drawing', countOf(xml2, '<w:drawing') === 1, `count=${countOf(xml2, '<w:drawing')}`);

    const re2 = readDocx(out2);
    const re2Para = re2.doc.sections[0].blocks.find((b) => b.type === 'para');
    const re2Img = re2.doc.sections[0].blocks.find((b) => b.type === 'image');
    check('1b 回读: 文字正确', blockText(re2Para) === '同段改图文字', blockText(re2Para));
    check('1b 回读: 图片尺寸已更新', !!re2Img && Number(re2Img.width) === 1828800, re2Img && String(re2Img.width));
  }

  // 1c. 只改图、不改文字：文字必须还在
  const orig3 = readDocx(fixture);
  const doc3 = structuredClone(orig3.doc);
  const img3 = doc3.sections[0].blocks.find((b) => b.type === 'image');
  img3.width = 2743200;
  img3.height = 2743200;

  let out3 = null;
  let throw3 = null;
  try {
    out3 = writeDocx(orig3, doc3);
  } catch (err) {
    throw3 = err;
  }
  check('1c 只改图不抛重叠', throw3 === null, throw3 && throw3.message);
  if (out3) {
    const xml3 = docXmlOf(out3);
    check('1c 文字仍保留', xml3.includes('原始文字'));
    check('1c 新尺寸在', xml3.includes('cx="2743200"'));
    check('1c 只有一个 drawing', countOf(xml3, '<w:drawing') === 1, `count=${countOf(xml3, '<w:drawing')}`);
    const re3 = readDocx(out3);
    const re3Para = re3.doc.sections[0].blocks.find((b) => b.type === 'para');
    const re3Img = re3.doc.sections[0].blocks.find((b) => b.type === 'image');
    check('1c 回读: 文字未丢', blockText(re3Para) === '原始文字', blockText(re3Para));
    check('1c 回读: 尺寸已更新', !!re3Img && Number(re3Img.width) === 2743200, re3Img && String(re3Img.width));
  }
}

// =========================================================================
// [2] 表格：只改单元格文字，保留 gridSpan/vMerge/列宽/行高
// =========================================================================
console.log('\n=== [2] 表格结构保留 ===');
{
  const pcell = (text) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const tc = (inner, pr = '') =>
    `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${pr}</w:tcPr>${inner}</w:tc>`;
  const row0 =
    '<w:tr><w:trPr><w:trHeight w:val="567"/></w:trPr>' +
    tc(pcell('合并头'), '<w:gridSpan w:val="2"/><w:vMerge w:val="restart"/>') +
    tc(pcell('右上')) +
    '</w:tr>';
  const row1 =
    '<w:tr>' +
    tc(pcell('合并体'), '<w:gridSpan w:val="2"/><w:vMerge/>') +
    tc(pcell('改我')) +
    '</w:tr>';
  const table =
    '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="3000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
    row0 + row1 + '</w:tbl>';

  const fixture = makeDocx(table);
  const orig = readDocx(fixture);
  const tbl = orig.doc.sections[0].blocks.find((b) => b.type === 'table');
  check('2 读: 表格 2 行', !!tbl && tbl.rows.length === 2, tbl && String(tbl.rows.length));
  check('2 读: 单元格坐标 id 存在', orig.blockRanges.has('t0:r1c1:p0'));

  const doc = structuredClone(orig.doc);
  const ntbl = doc.sections[0].blocks.find((b) => b.type === 'table');
  setParaText(ntbl.rows[1][1].blocks[0], '已改');

  const out = writeDocx(orig, doc);
  const xml = docXmlOf(out);

  check('2 写: 新文字在', xml.includes('已改'));
  check('2 写: gridSpan 保留', xml.includes('w:gridSpan w:val="2"'));
  check('2 写: vMerge restart 保留', xml.includes('w:vMerge w:val="restart"'));
  check('2 写: vMerge 延续保留', countOf(xml, '<w:vMerge/>') === 1, `count=${countOf(xml, '<w:vMerge/>')}`);
  check('2 写: 列宽 2000/3000/4000 保留',
    xml.includes('w:gridCol w:w="2000"') && xml.includes('w:gridCol w:w="3000"') && xml.includes('w:gridCol w:w="4000"'));
  check('2 写: 行高 567 保留', xml.includes('w:trHeight w:val="567"'));
  check('2 写: 没有整表重建成 2400 宽', !xml.includes('w:gridCol w:w="2400"'));

  const re = readDocx(out);
  const rtbl = re.doc.sections[0].blocks.find((b) => b.type === 'table');
  check('2 回读: 结构没变', !!rtbl && rtbl.rows.length === 2 && rtbl.rows[1].length === 2);
  check('2 回读: 文字已改', blockText(rtbl.rows[1][1].blocks[0]) === '已改', blockText(rtbl.rows[1][1].blocks[0]));
  check('2 回读: 其他格文字未变', blockText(rtbl.rows[0][0].blocks[0]) === '合并头');

  // 2b. 新增一行 -> 结构变了，走整表重建但要成功
  const docAdd = structuredClone(readDocx(fixture).doc);
  const tAdd = docAdd.sections[0].blocks.find((b) => b.type === 'table');
  tAdd.rows.push([
    { blocks: [{ id: 'new-r2c0', type: 'para', pStyle: null, align: null, indentLeft: null, indentFirst: null, numId: null, ilvl: 0, runs: [{ id: 'new-r2c0r0', text: '新行左', font: null, size: null, bold: false, italic: false, underline: false, color: null, styleId: null }] }] },
    { blocks: [{ id: 'new-r2c1', type: 'para', pStyle: null, align: null, indentLeft: null, indentFirst: null, numId: null, ilvl: 0, runs: [{ id: 'new-r2c1r0', text: '新行右', font: null, size: null, bold: false, italic: false, underline: false, color: null, styleId: null }] }] },
  ]);
  let addErr = null;
  let addOut = null;
  try { addOut = writeDocx(readDocx(fixture), docAdd); } catch (err) { addErr = err; }
  check('2b 新增行走整表重建不报错', addErr === null, addErr && addErr.message);
  if (addOut) {
    const reAdd = readDocx(addOut);
    const tRe = reAdd.doc.sections[0].blocks.find((b) => b.type === 'table');
    check('2b 回读 3 行', !!tRe && tRe.rows.length === 3, tRe && String(tRe.rows.length));
    check('2b 新行文字在', blockText(tRe) .includes('新行左') && blockText(tRe).includes('新行右'));
  }
}

// =========================================================================
// [3] 悬挂缩进：负数写 w:hanging，正数写 w:firstLine
// =========================================================================
console.log('\n=== [3] 悬挂缩进 ===');
{
  const body =
    '<w:p><w:pPr><w:ind w:left="420" w:hanging="420"/></w:pPr>' +
    '<w:r><w:t xml:space="preserve">悬挂段落</w:t></w:r></w:p>' +
    '<w:p><w:pPr><w:ind w:firstLine="210"/></w:pPr>' +
    '<w:r><w:t xml:space="preserve">首行段落</w:t></w:r></w:p>';
  const orig = readDocx(makeDocx(body));
  const b0 = orig.doc.sections[0].blocks[0];
  const b1 = orig.doc.sections[0].blocks[1];
  check('3 读: hanging -> indentFirst=-420', b0.indentLeft === 420 && b0.indentFirst === -420,
    `left=${b0.indentLeft} first=${b0.indentFirst}`);
  check('3 读: firstLine -> indentFirst=210', b1.indentFirst === 210, String(b1.indentFirst));

  const doc = structuredClone(orig.doc);
  setParaText(doc.sections[0].blocks[0], '悬挂改');
  setParaText(doc.sections[0].blocks[1], '首行改');
  const out = writeDocx(orig, doc);
  const xml = docXmlOf(out);

  check('3 写: 负值输出 w:hanging="420"', xml.includes('w:hanging="420"'));
  check('3 写: 不出现非法的 w:firstLine="-420"', !xml.includes('w:firstLine="-420"'));
  check('3 写: 正值输出 w:firstLine="210"', xml.includes('w:firstLine="210"'));

  const re = readDocx(out);
  check('3 回读: hanging 仍是 -420', re.doc.sections[0].blocks[0].indentFirst === -420,
    String(re.doc.sections[0].blocks[0].indentFirst));
  check('3 回读: firstLine 仍是 210', re.doc.sections[0].blocks[1].indentFirst === 210,
    String(re.doc.sections[0].blocks[1].indentFirst));
}

// =========================================================================
// [4] 控制字符：过滤 XML 1.0 非法控制字符，保留 \t \n \r
// =========================================================================
console.log('\n=== [4] 控制字符过滤 ===');
{
  const orig = readDocx(makeDocx('<w:p><w:r><w:t>abc</w:t></w:r></w:p>'));
  const doc = structuredClone(orig.doc);
  doc.sections[0].blocks[0].runs[0].text =
    'a\u0000b\u0001c\u0008d\u000Be\u000Cf\u000Eg\u001Fh\tI\nJ\rK';

  const out = writeDocx(orig, doc);
  const xml = docXmlOf(out);
  const illegal = /[\u0000-\u0008\u000B\u000C\u000E-\u001F]/;

  check('4 写: 不残留非法控制字符', !illegal.test(xml));
  check('4 写: \\t 变成 <w:tab/>', xml.includes('<w:tab/>'));
  check('4 写: \\n 变成 <w:br/>', xml.includes('<w:br/>'));
  check('4 写: \\r 保留', xml.includes('\r'));

  let parseErr = null;
  let re = null;
  try { re = readDocx(out); } catch (err) { parseErr = err; }
  check('4 回读: 不炸', parseErr === null, parseErr && parseErr.message);
  if (re) {
    const text = blockText(re.doc.sections[0].blocks[0]);
    check('4 回读: 正文可读', text.includes('abcdefgh') && text.includes('\t') && text.includes('\n'),
      JSON.stringify(text));
  }

  // 再用真 XML 解析器验一遍
  const tmp = mkdtempSync(join(tmpdir(), 'docx-edge-'));
  const p = join(tmp, 'ctrl.docx');
  writeFileSync(p, out);
  const py = String.raw`
import sys, zipfile
import xml.etree.ElementTree as ET
z = zipfile.ZipFile(sys.argv[1])
ET.fromstring(z.read('word/document.xml'))
print('python-xml-ok')
`;
  const r = spawnSync('python', ['-I', '-c', py, p], { encoding: 'utf8' });
  if (r.status === 0) {
    check('4 Python ElementTree 能解析', r.stdout.includes('python-xml-ok'));
  } else {
    skipOrFail('Python 不可用，无法做 XML 交叉校验', (r.stderr || '').toString().trim().slice(0, 120));
  }
  rmSync(tmp, { recursive: true, force: true });
}

// =========================================================================
// [5] 显式关闭格式：<w:b val="0"/> 等回读为 false，写回保留 val="0"
// =========================================================================
console.log('\n=== [5] 显式关闭格式 ===');
{
  const body =
    '<w:p><w:r><w:rPr><w:b w:val="0"/><w:i w:val="0"/><w:u w:val="0"/></w:rPr>' +
    '<w:t xml:space="preserve">关格式</w:t></w:r></w:p>' +
    '<w:p><w:r><w:t xml:space="preserve">普通</w:t></w:r></w:p>';
  const orig = readDocx(makeDocx(body));
  const r0 = orig.doc.sections[0].blocks[0].runs[0];
  const r1 = orig.doc.sections[0].blocks[1].runs[0];

  check('5 读: bold=false 且 boldOff=true', r0.bold === false && r0.boldOff === true);
  check('5 读: italic=false 且 italicOff=true', r0.italic === false && r0.italicOff === true);
  check('5 读: underline=false 且 underlineOff=true', r0.underline === false && r0.underlineOff === true);
  check('5 读: 普通 run 不带 off', r1.boldOff === false && r1.italicOff === false && r1.underlineOff === false);

  const doc = structuredClone(orig.doc);
  setParaText(doc.sections[0].blocks[0], '关了还关');
  const out = writeDocx(orig, doc);
  const xml = docXmlOf(out);

  check('5 写: 输出 <w:b w:val="0"/>', countOf(xml, '<w:b w:val="0"/>') === 1, `count=${countOf(xml, '<w:b w:val="0"/>')}`);
  check('5 写: 输出 <w:i w:val="0"/>', countOf(xml, '<w:i w:val="0"/>') === 1, `count=${countOf(xml, '<w:i w:val="0"/>')}`);
  check('5 写: 输出 <w:u w:val="none"/>', countOf(xml, '<w:u w:val="none"/>') === 1, `count=${countOf(xml, '<w:u w:val="none"/>')}`);
  check('5 写: 没误加 <w:b/>', countOf(xml, '<w:b/>') === 0, `count=${countOf(xml, '<w:b/>')}`);

  const re = readDocx(out);
  const rr = re.doc.sections[0].blocks[0].runs[0];
  check('5 回读: 仍是 false', rr.bold === false && rr.italic === false && rr.underline === false);
  check('5 回读: off 标记还在', rr.boldOff === true && rr.italicOff === true && rr.underlineOff === true);
}

console.log(`\n结果: ${pass} PASS, ${fail} FAIL${skipped ? `, ${skipped} SKIP` : ''}`);
if (fail > 0) process.exit(1);
