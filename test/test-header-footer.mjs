// test/test-header-footer.mjs — 页眉/页脚 + 页码域（R7 阶段①②）验收。
// 覆盖：sectPr 引用 -> rels -> header/footer part 解析；fldSimple 和
// fldChar 两条域路径；第二遍 decor 生成独立 page.headerItems/footerItems；
// PAGE/NUMPAGES 按页取值；正文改动不碰头脚 part；改页眉只碰 header part；
// python-docx 能打开。
import { mkdtempSync, writeFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { spawnSync } from 'node:child_process';
import { readDocx } from '../server/docx-read.mjs';
import { writeDocx } from '../server/docx-write.mjs';
import { layoutDocument, DEFAULT_MEASURE } from '../web/layout.mjs';
import { zip, unzip } from '../server/zip.mjs';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const REL = R;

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
const bytesEq = (a, b) => !!a && !!b && Buffer.from(a).equals(Buffer.from(b));

// ---------------------------------------------------------------------------
// 夹具：正文足够长 -> 至少两页；页眉含文字 + fldSimple PAGE；
// 页脚含 fldSimple NUMPAGES；正文另放一段 fldChar 三件套 NUMPAGES。
// ---------------------------------------------------------------------------
const BODY_LONG = Array.from({ length: 150 }, (_, i) =>
  `<w:p><w:r><w:t>第 ${i + 1} 段正文，用于把文档撑到多页，验证页眉页码随页变化。</w:t></w:r></w:p>`
).join('');

const FLDCHAR_PARA =
  '<w:p><w:r><w:t>fldChar 域测试</w:t></w:r>' +
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  '<w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r>' +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
  '<w:r><w:t>9</w:t></w:r>' +
  '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';

const DOCUMENT =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>` +
  BODY_LONG + FLDCHAR_PARA +
  '<w:sectPr>' +
  '<w:headerReference w:type="default" r:id="rIdH"/>' +
  '<w:footerReference w:type="default" r:id="rIdF"/>' +
  '<w:pgSz w:w="11906" w:h="16838"/>' +
  '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"' +
  ' w:header="720" w:footer="720" w:gutter="0"/>' +
  '</w:sectPr></w:body></w:document>';

const HEADER =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  `<w:hdr xmlns:w="${W}" xmlns:r="${R}"><w:p>` +
  '<w:pPr><w:pStyle w:val="Header"/><w:jc w:val="right"/></w:pPr>' +
  '<w:r><w:t xml:space="preserve">页眉文字 </w:t></w:r>' +
  '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>' +
  '<w:r><w:t xml:space="preserve"> / 共</w:t></w:r>' +
  '</w:p></w:hdr>';

const FOOTER =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  `<w:ftr xmlns:w="${W}" xmlns:r="${R}"><w:p>` +
  '<w:pPr><w:jc w:val="center"/></w:pPr>' +
  '<w:r><w:t xml:space="preserve">共 </w:t></w:r>' +
  '<w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>9</w:t></w:r></w:fldSimple>' +
  '<w:r><w:t xml:space="preserve"> 页</w:t></w:r>' +
  '</w:p></w:ftr>';

const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  `<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr>` +
  '<w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman"/><w:sz w:val="21"/>' +
  '</w:rPr></w:rPrDefault></w:docDefaults>' +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Header"><w:name w:val="header"/>' +
  '<w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="18"/></w:rPr></w:style>' +
  '</w:styles>';

const CONTENT_TYPES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
  '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
  '<Default Extension="xml" ContentType="application/xml"/>' +
  '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
  '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
  '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' +
  '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>' +
  '</Types>';

const PKG_RELS =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  `<Relationships xmlns="${PKG_REL}">` +
  `<Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/>` +
  '</Relationships>';

const DOC_RELS =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  `<Relationships xmlns="${PKG_REL}">` +
  `<Relationship Id="rIdS" Type="${REL}/styles" Target="styles.xml"/>` +
  `<Relationship Id="rIdH" Type="${REL}/header" Target="header1.xml"/>` +
  `<Relationship Id="rIdF" Type="${REL}/footer" Target="footer1.xml"/>` +
  '</Relationships>';

function makeFixture() {
  return zip(new Map([
    ['[Content_Types].xml', enc(CONTENT_TYPES)],
    ['_rels/.rels', enc(PKG_RELS)],
    ['word/document.xml', enc(DOCUMENT)],
    ['word/styles.xml', enc(STYLES)],
    ['word/header1.xml', enc(HEADER)],
    ['word/footer1.xml', enc(FOOTER)],
    ['word/_rels/document.xml.rels', enc(DOC_RELS)],
  ]));
}

function partText(block) {
  if (!block) return '';
  if (block.type === 'para') return (block.runs || []).map((r) => r.text || '').join('');
  return '';
}

const fixture = makeFixture();
const orig = readDocx(fixture);
const doc = orig.doc;
const section = doc.sections[0];

// ---------------------------------------------------------------- [1] 读
console.log('=== [1] 读：sectPr -> rels -> header/footer part ===');
check('1 解析出 header', !!section.header);
check('1 解析出 footer', !!section.footer);
check('1 header 有段落', !!section.header && section.header.blocks.length === 1,
  section.header && `n=${section.header.blocks.length}`);
check('1 header 文字正确', partText(section.header && section.header.blocks[0]).includes('页眉文字'),
  partText(section.header && section.header.blocks[0]));
check('1 header distance = 720 twip', !!section.header && section.header.distance === 720,
  section.header && String(section.header.distance));
check('1 footer distance = 720 twip', !!section.footer && section.footer.distance === 720,
  section.footer && String(section.footer.distance));

const headerRuns = (section.header.blocks[0].runs || []);
const pageField = headerRuns.find((r) => r.field && r.field.kind === 'PAGE');
check('1 fldSimple PAGE 建模成 run.field', !!pageField, pageField && JSON.stringify(pageField.field));
check('1 fldSimple 来源标 simple', !!pageField && pageField.field.source === 'simple');
check('1 fldSimple 原文仍进 keepInline（modeled）',
  (section.header.blocks[0].keepInline || []).some((it) => it.modeled && it.xml.startsWith('<w:fldSimple')));

const bodyFieldPara = section.blocks.find((b) => (b.runs || []).some((r) => r.field));
const bodyField = bodyFieldPara && bodyFieldPara.runs.find((r) => r.field);
check('1 fldChar 三件套解析出 NUMPAGES', !!bodyField && bodyField.field.kind === 'NUMPAGES',
  bodyField && JSON.stringify(bodyField.field));
check('1 fldChar 来源标 chars', !!bodyField && bodyField.field.source === 'chars');
check('1 document.xml 与 header part 区间分表',
  ![...orig.blockRanges.keys()].some((id) => id.startsWith('h') || id.startsWith('f'))
  && [...orig.decorParts.header.ranges.keys()].every((id) => id.startsWith('h')),
  `body=${orig.blockRanges.size}, header=${orig.decorParts.header.ranges.size}`);

// ---------------------------------------------------------------- [2] 布局
console.log('\n=== [2] 布局：第二遍 decor，独立数组，页码按页取值 ===');
const layout = layoutDocument(doc, { measure: DEFAULT_MEASURE });
const pages = layout.pages;
check('2 文档至少两页', pages.length >= 2, `pages=${pages.length}`);
check('2 每页都有 headerItems 数组',
  pages.every((p) => Array.isArray(p.headerItems)),
  `pages=${pages.length}`);
check('2 每页都有 footerItems 数组', pages.every((p) => Array.isArray(p.footerItems)));

const headerText = (p) => (p.headerItems || []).filter((it) => it.kind === 'text').map((it) => it.text).join('');
const footerText = (p) => (p.footerItems || []).filter((it) => it.kind === 'text').map((it) => it.text).join('');

check('2 第 1 页 PAGE = 1', /(^|\D)1(\D|$)/.test(headerText(pages[0])), JSON.stringify(headerText(pages[0])));
check('2 第 2 页 PAGE = 2', /(^|\D)2(\D|$)/.test(headerText(pages[1])), JSON.stringify(headerText(pages[1])));
check('2 页脚 NUMPAGES = 总页数', footerText(pages[1]).includes(String(pages.length)),
  `${JSON.stringify(footerText(pages[1]))}, total=${pages.length}`);
check('2 页眉文字保留', headerText(pages[1]).includes('页眉文字'));
check('2 头脚不在 page.items',
  pages.every((p) => (p.items || []).every((it) => !String(it.blockId || '').startsWith('h')
    && !String(it.blockId || '').startsWith('f'))));
check('2 头脚坐标在页面内',
  pages.every((p) => (p.headerItems || []).every((it) => it.y >= 0 && it.y < p.h)
    && (p.footerItems || []).every((it) => it.y >= 0 && it.y < p.h)));

// ---------------------------------------------------------------- [3] 回写
console.log('\n=== [3] 回写：未改、改正文、改页眉 ===');
const origFiles = unzip(fixture);

function diffParts(outBytes) {
  const next = unzip(outBytes);
  const diffs = [];
  for (const k of origFiles.keys()) {
    if (!next.has(k) || !bytesEq(origFiles.get(k), next.get(k))) diffs.push(k);
  }
  return diffs;
}

// 3a 未改
const outSame = writeDocx(orig, structuredClone(doc));
const diffSame = diffParts(outSame);
check('3a 未改时所有 part 字节一致', diffSame.length === 0, diffSame.join(','));

// 3b 改正文
const doc2 = structuredClone(doc);
const firstPara = doc2.sections[0].blocks.find((b) => b.type === 'para'
  && (b.runs || []).some((r) => /第 1 段正文/.test(r.text || '')));
firstPara.runs[0] = { ...firstPara.runs[0], text: '正文被改了' };
const out2 = writeDocx(orig, doc2);
const files2 = unzip(out2);
const docXml2 = Buffer.from(files2.get('word/document.xml')).toString('utf8');
check('3b 正文改动写入 document.xml', docXml2.includes('正文被改了'));
check('3b 改正文时 header part 字节不变', bytesEq(origFiles.get('word/header1.xml'), files2.get('word/header1.xml')));
check('3b 改正文时 footer part 字节不变', bytesEq(origFiles.get('word/footer1.xml'), files2.get('word/footer1.xml')));
const diff2 = diffParts(out2);
check('3b 改正文后只有 document.xml 变化',
  diff2.length === 1 && diff2[0] === 'word/document.xml', diff2.join(','));
check('3b 改正文时 fldChar 三件套仍在', countOf(docXml2, '<w:fldChar') === 3,
  `n=${countOf(docXml2, '<w:fldChar')}`);

// 3c 改页眉
const doc3 = structuredClone(doc);
const hRun = doc3.sections[0].header.blocks[0].runs.find((r) => r.text === '页眉文字 ');
check('3c 找到页眉文字 run', !!hRun);
hRun.text = '新页眉 ';
const out3 = writeDocx(orig, doc3);
const files3 = unzip(out3);
const hdr3 = Buffer.from(files3.get('word/header1.xml')).toString('utf8');
const docXml3 = Buffer.from(files3.get('word/document.xml')).toString('utf8');
check('3c 页眉改动写入 header1.xml', hdr3.includes('新页眉'));
check('3c 页眉 PAGE 域保留', hdr3.includes('<w:fldSimple') && /w:instr="[^"]*PAGE/.test(hdr3), hdr3.slice(0, 400));
check('3c 改页眉时 document.xml 字节不变', bytesEq(origFiles.get('word/document.xml'), files3.get('word/document.xml')));
check('3c 改页眉时 footer part 字节不变', bytesEq(origFiles.get('word/footer1.xml'), files3.get('word/footer1.xml')));
check('3c 正文文字没混进页眉', !hdr3.includes('第 1 段正文') && !docXml3.includes('新页眉'));
const diff3 = diffParts(out3);
check('3c 改页眉后只有 header1.xml 变化',
  diff3.length === 1 && diff3[0] === 'word/header1.xml', diff3.join(','));

// ---------------------------------------------------------------- [4] python-docx
console.log('\n=== [4] python-docx 打开 ===');
const dir = mkdtempSync(join(tmpdir(), 'docx-hf-'));
const p1 = join(dir, 'same.docx');
const p2 = join(dir, 'body.docx');
const p3 = join(dir, 'header.docx');
writeFileSync(p1, outSame);
writeFileSync(p2, out2);
writeFileSync(p3, out3);
const py = spawnSync('python', ['-I', '-c', [
  'import sys, docx',
  'for p in sys.argv[1:]:',
  '    d = docx.Document(p)',
  '    h = d.sections[0].header',
  '    n = sum(len(par.runs) for par in h.paragraphs)',
  '    assert len(d.paragraphs) > 0, p',
  '    print(p, len(d.paragraphs), len(h.paragraphs), n)',
].join('\n'), p1, p2, p3], { encoding: 'utf8' });
check('4 python-docx 能打开三份产物', py.status === 0,
  py.status === 0 ? String(py.stdout).trim().split('\n').slice(-1)[0] : String(py.stderr).slice(0, 300));
if (py.status !== 0) console.log(String(py.stderr || py.stdout).slice(0, 800));
rmSync(dir, { recursive: true, force: true });

console.log(`\n结果: ${pass} PASS, ${fail} FAIL`);
process.exitCode = fail ? 1 : 0;
