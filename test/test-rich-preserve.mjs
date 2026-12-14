// test/test-rich-preserve.mjs — 改段落文字时，不建模的 inline 内容必须原样保留。
// 覆盖：超链接、脚注/尾注引用、批注范围、OMML 公式、域（fldSimple/fldChar 三件套）、
//       书签、文本框；另外验证图片块拿不到 r:embed 时不许写成空 embed。
// fixture 全用 server/zip.mjs 现场造，不依赖 corpus。
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { spawnSync } from 'node:child_process';

import { readDocx } from '../server/docx-read.mjs';
import { writeDocx } from '../server/docx-write.mjs';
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

const enc = (s) => new TextEncoder().encode(s);
const countOf = (xml, needle) => String(xml).split(needle).length - 1;

// ---------------------------------------------------------------- fixture

function makeDocx(bodyXml, { extraDocRels = '', extraParts = new Map(), extraOverrides = '' } = {}) {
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
    '<w:footnote w:id="1"><w:p><w:r><w:t>脚注内容</w:t></w:r></w:p></w:footnote>' +
    '</w:footnotes>';

  const comments =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<w:comments xmlns:w="${W}"><w:comment w:id="0" w:author="测试" w:date="2026-12-05T00:00:00Z">` +
    '<w:p><w:r><w:t>批注内容</w:t></w:r></w:p></w:comment></w:comments>';

  const contentTypes =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
    '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>' +
    '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>' +
    extraOverrides +
    '</Types>';

  const rootRels =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<Relationships xmlns="${PKG_REL}">` +
    `<Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`;

  const docRels =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<Relationships xmlns="${PKG_REL}">` +
    `<Relationship Id="rId1" Type="${REL}/styles" Target="styles.xml"/>` +
    `<Relationship Id="rIdFoot" Type="${REL}/footnotes" Target="footnotes.xml"/>` +
    `<Relationship Id="rIdComm" Type="${REL}/comments" Target="comments.xml"/>` +
    extraDocRels +
    '</Relationships>';

  const files = new Map([
    ['[Content_Types].xml', enc(contentTypes)],
    ['_rels/.rels', enc(rootRels)],
    ['word/document.xml', enc(document)],
    ['word/styles.xml', enc(styles)],
    ['word/footnotes.xml', enc(footnotes)],
    ['word/comments.xml', enc(comments)],
    ['word/_rels/document.xml.rels', enc(docRels)],
  ]);
  for (const [k, v] of extraParts) files.set(k, v);
  return zip(files);
}

function docXmlOf(bytes) {
  return Buffer.from(unzip(bytes).get('word/document.xml')).toString('utf8');
}

const HYPERLINK_PARA =
  '<w:p>' +
  '<w:bookmarkStart w:id="0" w:name="bm1"/>' +
  '<w:r><w:t>段首</w:t></w:r>' +
  '<w:hyperlink r:id="rIdLink1"><w:r><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr><w:t>链接文字</w:t></w:r></w:hyperlink>' +
  '<w:r><w:t>中间</w:t></w:r>' +
  '<w:commentRangeStart w:id="0"/>' +
  '<w:r><w:t>被批注</w:t></w:r>' +
  '<w:commentRangeEnd w:id="0"/>' +
  '<w:r><w:commentReference w:id="0"/></w:r>' +
  '<w:r><w:footnoteReference w:id="1"/></w:r>' +
  '<w:r><w:endnoteReference w:id="2"/></w:r>' +
  '<m:oMath><m:r><m:t>x+1</m:t></m:r></m:oMath>' +
  '<m:oMathPara><m:oMath><m:r><m:t>y=2</m:t></m:r></m:oMath></m:oMathPara>' +
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>' +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
  '<w:r><w:t>1</w:t></w:r>' +
  '<w:r><w:fldChar w:fldCharType="end"/></w:r>' +
  '<w:fldSimple w:instr=" DATE "><w:r><w:t>2026-12-05</w:t></w:r></w:fldSimple>' +
  '<w:bookmarkEnd w:id="0"/>' +
  '<w:r><w:t>段尾要改的文字</w:t></w:r>' +
  '</w:p>';

const TEXTBOX_PARA =
  '<w:p>' +
  '<w:r><w:pict><v:shape id="tb1" type="#_x0000_t202" style="width:200pt;height:50pt">' +
  '<v:textbox><w:txbxContent><w:p><w:r><w:t>文本框里的字</w:t></w:r></w:p></w:txbxContent></v:textbox>' +
  '</v:shape></w:pict></w:r>' +
  '<w:r><w:t>文本框段落正文</w:t></w:r>' +
  '</w:p>';

const PLAIN_PARA = '<w:p><w:r><w:t>不该动的段落</w:t></w:r></w:p>';

const LINK_REL =
  `<Relationship Id="rIdLink1" Type="${REL}/hyperlink" Target="https://example.com/" TargetMode="External"/>`;

function inlineXmlOf(block) {
  return ((block && block.keepInline) || []).map((it) => it.xml).join('');
}

// =========================================================================
console.log('=== [1] 读：不建模 inline 全部进了 keepInline，文本框文字不进正文 run ===');
const fixture = makeDocx(HYPERLINK_PARA + TEXTBOX_PARA + PLAIN_PARA, { extraDocRels: LINK_REL });
const orig = readDocx(fixture);
const blocks = orig.doc.sections[0].blocks;
const richPara = blocks.find((b) => b.type === 'para' && (b.runs || []).some((r) => r.text === '段尾要改的文字'));
check('1 找到目标段落', !!richPara);
check('1 捕获 keepInline 数组', Array.isArray(richPara && richPara.keepInline) && richPara.keepInline.length > 0,
  richPara && `n=${(richPara.keepInline || []).length}`);

const inlineXml = inlineXmlOf(richPara);
check('1 keepInline 有超链接', inlineXml.includes('<w:hyperlink'));
check('1 keepInline 有 fldSimple', inlineXml.includes('<w:fldSimple'));
check('1 keepInline 有 fldChar 三件套', countOf(inlineXml, '<w:fldChar') === 3, `n=${countOf(inlineXml, '<w:fldChar')}`);
check('1 keepInline 有批注范围',
  inlineXml.includes('<w:commentRangeStart') && inlineXml.includes('<w:commentRangeEnd') && inlineXml.includes('<w:commentReference'));
check('1 keepInline 有脚注/尾注引用', inlineXml.includes('<w:footnoteReference') && inlineXml.includes('<w:endnoteReference'));
check('1 keepInline 有 OMML', inlineXml.includes('<m:oMath') && inlineXml.includes('<m:oMathPara'));
check('1 keepInline 有书签', inlineXml.includes('<w:bookmarkStart') && inlineXml.includes('<w:bookmarkEnd'));
check('1 keepInline 有 afterRunIndex', (richPara.keepInline || []).every((it) => Number.isInteger(it.afterRunIndex)));

const textboxPara = blocks.find((b) => b.type === 'para' && (b.runs || []).some((r) => r.text === '文本框段落正文'));
check('1 文本框文字没混进正文 run',
  !!textboxPara && textboxPara.runs.map((r) => r.text).join('') === '文本框段落正文',
  textboxPara && textboxPara.runs.map((r) => r.text).join(''));
check('1 文本框作为 keepInline 保留', inlineXmlOf(textboxPara).includes('<w:pict'));

// =========================================================================
console.log('\n=== [2] 写：改段落文字，富对象全部还在，文本框只出现一次 ===');
const doc2 = structuredClone(orig.doc);
const target2 = doc2.sections[0].blocks.find((b) => b.type === 'para' && (b.runs || []).some((r) => r.text === '段尾要改的文字'));
const ri = target2.runs.findIndex((r) => r.text === '段尾要改的文字');
target2.runs[ri] = { ...target2.runs[ri], text: '改后的段尾' };

const out2 = writeDocx(orig, doc2);
const xml2 = docXmlOf(out2);
check('2a 新文字写进去了', xml2.includes('改后的段尾'));
check('2a 超链接还在', xml2.includes('<w:hyperlink') && xml2.includes('r:id="rIdLink1"'));
check('2a fldSimple 还在', xml2.includes('<w:fldSimple'));
check('2a fldChar 三件套还在', countOf(xml2, '<w:fldChar') === 3, `n=${countOf(xml2, '<w:fldChar')}`);
check('2a 批注范围还在',
  xml2.includes('<w:commentRangeStart') && xml2.includes('<w:commentRangeEnd') && xml2.includes('<w:commentReference'));
check('2a 脚注/尾注引用还在', xml2.includes('<w:footnoteReference') && xml2.includes('<w:endnoteReference'));
check('2a OMML 还在', xml2.includes('<m:oMath') && xml2.includes('<m:oMathPara') && xml2.includes('<m:t>x+1</m:t>'));
check('2a 书签还在', xml2.includes('<w:bookmarkStart') && xml2.includes('<w:bookmarkEnd'));
check('2a 文本框容器还在', xml2.includes('<w:txbxContent'));
check('2b 文本框文字只出现一次', countOf(xml2, '文本框里的字') === 1, `n=${countOf(xml2, '文本框里的字')}`);
check('2b 正文文字没被复制', countOf(xml2, '文本框段落正文') === 1, `n=${countOf(xml2, '文本框段落正文')}`);
check('2c 文本框段落字节未变', xml2.includes(TEXTBOX_PARA));
check('2c 未改段落字节未变', xml2.includes(PLAIN_PARA));
check('2c 未改段落没被重新编码', countOf(xml2, '<w:t>不该动的段落</w:t>') === 1);

// 元素相对顺序：超链接必须在“段首”后面、“中间”前面
const iSeg = xml2.indexOf('段首');
const iLink = xml2.indexOf('<w:hyperlink');
const iMid = xml2.indexOf('中间');
check('2 超链接位置在段首与中间之间', iSeg >= 0 && iLink > iSeg && iMid > iLink);

// =========================================================================
console.log('\n=== [3] 图片块：未改原样透传；拿不到 r:embed 时保留原 XML ===');
const chartDrawing =
  '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
  '<wp:extent cx="914400" cy="914400"/><wp:docPr id="7" name="Chart 7"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"/></a:graphic>' +
  '</wp:inline></w:drawing>';
const IMG_PARA = `<w:p><w:r><w:t>图片段文字</w:t></w:r><w:r>${chartDrawing}</w:r></w:p>`;
const imgFixture = makeDocx(IMG_PARA + PLAIN_PARA);
const imgOrig = readDocx(imgFixture);
const imgDoc = imgOrig.doc;
const imgBlock = imgDoc.sections[0].blocks.find((b) => b.type === 'image');
check('3 读到图片块', !!imgBlock);
check('3 图片块没有 r:embed', !!imgBlock && imgBlock.relId == null);
check('3 图片块保留原 XML', !!imgBlock && typeof imgBlock.keepXml === 'string' && imgBlock.keepXml.includes('<w:drawing>'));

// 3a 不改：整个 document.xml 原样透传
{
  const same = writeDocx(imgOrig, structuredClone(imgOrig.doc));
  check('3a 未改文档原字节透传', docXmlOf(same) === imgOrig.docXml);
}

// 3b 改了图片块但拿不到 r:embed：拒绝造空图，原 drawing 原样保留
{
  const mod = structuredClone(imgDoc);
  const ib = mod.sections[0].blocks.find((b) => b.type === 'image');
  ib.width = 1828800;
  const out = writeDocx(imgOrig, mod);
  const xml = docXmlOf(out);
  check('3b 原 drawing 还在', xml.includes('<w:drawing>'));
  check('3b 没有空 embed', !xml.includes('r:embed=""'));
  check('3b drawing 只有一个', countOf(xml, '<w:drawing') === 1, `n=${countOf(xml, '<w:drawing')}`);
  check('3b 原尺寸没被改写成空图', xml.includes('cx="914400"') && !xml.includes('cx="1828800"'));
  check('3b 未改段落字节未变', xml.includes(PLAIN_PARA));
}

// =========================================================================
console.log('\n=== [4] python-docx 能打开写出的文件 ===');
{
  const dir = mkdtempSync(join(tmpdir(), 'docx-rich-'));
  const outPath = join(dir, 'out.docx');
  try {
    writeFileSync(outPath, Buffer.from(out2));
    const py = [
      'import sys',
      'from docx import Document',
      'd = Document(sys.argv[1])',
      'assert len(d.paragraphs) >= 3, len(d.paragraphs)',
      'print("OPEN_OK", len(d.paragraphs))',
    ].join('\n');
    const r = spawnSync('python', ['-c', py, outPath], { encoding: 'utf8', timeout: 60000 });
    if (r.error && r.error.code === 'ENOENT') {
      skipOrFail('4 python 或 python-docx 不可用');
    } else {
      const ok = r.status === 0 && /OPEN_OK/.test(r.stdout || '');
      check('4 python-docx 打开成功', ok, (r.stdout || r.stderr || '').trim().split('\n').pop());
    }
  } finally {
    try { rmSync(dir, { recursive: true, force: true }); } catch { /* ignore */ }
  }
}

console.log(`\n结果: ${pass} PASS, ${fail} FAIL, ${skipped} SKIP`);
process.exitCode = fail ? 1 : 0;
