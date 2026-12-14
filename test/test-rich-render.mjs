// test/test-rich-render.mjs — 富对象在画布上必须「看得见」。
// 覆盖：超链接文字进 layout run（蓝字下划线）、公式行内占位、脚注上标序号、
//       文本框占位标签 + 首行摘要、图表标签、批注三角点；并验证写回超链接不重复。
// fixture 用 server/zip.mjs 现场造，不依赖 corpus。
import { readDocx } from '../server/docx-read.mjs';
import { writeDocx } from '../server/docx-write.mjs';
import { layoutDocument, DEFAULT_MEASURE } from '../web/layout.mjs';
import { zip, unzip } from '../server/zip.mjs';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const V = 'urn:schemas-microsoft-com:vml';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';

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
const countOf = (xml, needle) => String(xml).split(needle).length - 1;

function makeDocx(bodyXml) {
  const document =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:m="${M}" xmlns:v="${V}"` +
    ` xmlns:wp="${WP}" xmlns:a="${A}"><w:body>${bodyXml}` +
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>';

  const styles =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr>` +
    '<w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman"/><w:sz w:val="21"/>' +
    '</w:rPr></w:rPrDefault></w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>';

  const footnotes =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<w:footnotes xmlns:w="${W}">` +
    '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
    '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>' +
    '<w:footnote w:id="1"><w:p><w:r><w:t>脚注一的文字</w:t></w:r></w:p></w:footnote>' +
    '<w:footnote w:id="2"><w:p><w:r><w:t>脚注二的文字</w:t></w:r></w:p></w:footnote>' +
    '</w:footnotes>';

  const contentTypes =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
    '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>' +
    '</Types>';

  const pkgRels =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<Relationships xmlns="${PKG_REL}">` +
    `<Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/>` +
    '</Relationships>';

  const docRels =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<Relationships xmlns="${PKG_REL}">` +
    `<Relationship Id="rIdFoot" Type="${REL}/footnotes" Target="footnotes.xml"/>` +
    `<Relationship Id="rIdLink1" Type="${REL}/hyperlink" Target="https://example.com/" TargetMode="External"/>` +
    '</Relationships>';

  return zip(new Map([
    ['[Content_Types].xml', enc(contentTypes)],
    ['_rels/.rels', enc(pkgRels)],
    ['word/document.xml', enc(document)],
    ['word/styles.xml', enc(styles)],
    ['word/footnotes.xml', enc(footnotes)],
    ['word/_rels/document.xml.rels', enc(docRels)],
  ]));
}

function docXmlOf(bytes) {
  return Buffer.from(unzip(bytes).get('word/document.xml')).toString('utf8');
}

const BODY =
  '<w:p>' +
  '<w:r><w:t>前言</w:t></w:r>' +
  '<w:hyperlink r:id="rIdLink1"><w:r><w:t>链接文字</w:t></w:r></w:hyperlink>' +
  '<w:r><w:t>中间</w:t></w:r>' +
  '<m:oMath><m:r><m:t>x+1</m:t></m:r></m:oMath>' +
  '<w:r><w:footnoteReference w:id="1"/></w:r>' +
  '<w:r><w:t>后文</w:t></w:r>' +
  '<w:r><w:footnoteReference w:id="2"/></w:r>' +
  '</w:p>' +
  '<w:p>' +
  '<w:r><w:pict><v:shape id="tb1" type="#_x0000_t202" style="width:200pt;height:50pt">' +
  '<v:textbox><w:txbxContent><w:p><w:r><w:t>框内首行摘要</w:t></w:r></w:p></w:txbxContent></v:textbox>' +
  '</v:shape></w:pict></w:r>' +
  '<w:r><w:t>框旁正文</w:t></w:r>' +
  '</w:p>' +
  '<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
  '<wp:extent cx="914400" cy="685800"/><wp:docPr id="7" name="Chart 7"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"/>' +
  '</a:graphic></wp:inline></w:drawing></w:r></w:p>';

const fixture = makeDocx(BODY);
const orig = readDocx(fixture);
const doc = orig.doc;

// ---------------------------------------------------------------- [1] 读
console.log('=== [1] 读：超链接进 runs，公式/脚注/文本框都留了展示线索 ===');
const para = doc.sections[0].blocks.find((b) => b.type === 'para'
  && (b.runs || []).some((r) => r.text === '链接文字'));
check('1 超链接文字进了 runs', !!para);
const linkRun = para && para.runs.find((r) => r.text === '链接文字');
check('1 超链接 run 带 href', !!linkRun && linkRun.link && linkRun.link.href === 'https://example.com/',
  linkRun && JSON.stringify(linkRun.link));
check('1 超链接原文仍留在 keepInline（兼容）',
  !!para && (para.keepInline || []).some((it) => it.modeled && String(it.xml).startsWith('<w:hyperlink')));
check('1 公式原子存在', !!para && (para.inlineAtoms || []).some((a) => a.kind === 'formula'));
check('1 脚注原子按出现顺序编号',
  !!para && JSON.stringify((para.inlineAtoms || []).filter((a) => a.kind === 'footnote').map((a) => a.number)) === '[1,2]');

// ---------------------------------------------------------------- [2] 布局
console.log('\n=== [2] 布局：画布 item ===');
const layout = layoutDocument(doc, { measure: DEFAULT_MEASURE });
const items = layout.pages.flatMap((p) => p.items || []);
const textItems = items.filter((it) => it.kind === 'text');

const linkItem = textItems.find((it) => it.text && it.text.includes('链接文字'));
check('2 超链接文字出现在 layout item 里', !!linkItem, linkItem && `x=${linkItem.x.toFixed(1)}`);
check('2 超链接是蓝色 + 下划线', !!linkItem && linkItem.color === '0563C1' && linkItem.underline === true,
  linkItem && `${linkItem.color} u=${linkItem.underline}`);

const formulaItem = textItems.find((it) => it.text === '［公式］');
check('2 公式占位存在且标 decor', !!formulaItem && formulaItem.decor === true && formulaItem.prefix === true,
  formulaItem && `decor=${formulaItem.decor} prefix=${formulaItem.prefix}`);
check('2 公式占位宽度 > 0', !!formulaItem && formulaItem.w > 0);

const footMarks = textItems.filter((it) => /^\[\d\]$/.test(it.text || ''));
check('2 脚注上标序号正确', footMarks.map((it) => it.text).join(',') === '[1],[2]',
  footMarks.map((it) => it.text).join(','));
check('2 脚注上标是 decor 且字号更小',
  footMarks.length === 2 && footMarks.every((it) => it.decor === true && it.fontSpec.size < 16),
  footMarks[0] && `size=${footMarks[0].fontSpec.size}`);

const textboxItem = items.find((it) => it.kind === 'image' && it.placeholder === 'textbox');
check('2 文本框占位标签是「文本框」', !!textboxItem && textboxItem.label === '文本框',
  textboxItem && textboxItem.label);
check('2 文本框占位带首行摘要', !!textboxItem && String(textboxItem.summary).includes('框内首行摘要'),
  textboxItem && textboxItem.summary);

const chartItem = items.find((it) => it.kind === 'image' && it.placeholder === 'chart');
check('2 图表占位标签是「图表」', !!chartItem && chartItem.label === '图表', chartItem && chartItem.label);

const footBody = textItems.filter((it) => (it.text || '').includes('脚注一的文字') || (it.text || '').includes('脚注二的文字'));
check('2 脚注正文附在文档末尾', footBody.length === 2
  && footBody[0].y <= footBody[1].y, footBody.map((it) => it.text).join('|'));

// ---------------------------------------------------------------- [3] 写回
console.log('\n=== [3] 写回：超链接包回去，不重复 ===');
const doc2 = structuredClone(doc);
const target = doc2.sections[0].blocks.find((b) => b.type === 'para'
  && (b.runs || []).some((r) => r.text === '前言'));
target.runs[0] = { ...target.runs[0], text: '改后的前言' };
const out = writeDocx(orig, doc2);
const xml2 = docXmlOf(out);
check('3 改后的文字写进去了', xml2.includes('改后的前言'));
check('3 <w:hyperlink> 与 rId 保留', /<w:hyperlink[^>]*r:id="rIdLink1"/.test(xml2));
check('3 超链接文字只出现一次', countOf(xml2, '链接文字') === 1, `n=${countOf(xml2, '链接文字')}`);
check('3 公式原文还在', xml2.includes('<m:oMath') && xml2.includes('<m:t>x+1</m:t>'));
check('3 脚注引用还在', countOf(xml2, '<w:footnoteReference') === 2);

console.log(`\n结果: ${pass} PASS, ${fail} FAIL`);
process.exitCode = fail ? 1 : 0;
