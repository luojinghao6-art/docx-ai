// test/test-image.mjs — 图片端到端：写回、再读、Python 校验、未改块字节保留
import { readFileSync, writeFileSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { spawnSync } from 'node:child_process';

import { readDocx } from '../server/docx-read.mjs';
import { writeDocx } from '../server/docx-write.mjs';
import { zip, unzip } from '../server/zip.mjs';

const ROOT = fileURLToPath(new URL('..', import.meta.url));
const SAMPLE = join(ROOT, 'corpus', 'sample1.docx');

// 2x2 RGBA PNG：上排红/绿，下排蓝/白。纯 base64 常量，不依赖外部文件。
const PNG_B64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAE0lEQVR42mP4z8DwHwwZGP6DAQBJyAn3oJL+eAAAAABJRU5ErkJggg==';
const PNG_BYTES = Buffer.from(PNG_B64, 'base64');
const PNG_URL = `data:image/png;base64,${PNG_B64}`;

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

console.log('=== [1] 往 sample1 里插入两张图片并写回 ===');
const orig = readDocx(new Uint8Array(readFileSync(SAMPLE)));
const doc = orig.doc;
doc.sections[0].blocks.push(
  { id: 'img-test-1', type: 'image', relId: null, width: 914400, height: 914400, src: PNG_URL },
  { id: 'img-test-2', type: 'image', relId: null, width: 457200, height: 457200, src: PNG_URL },
);

const out = writeDocx(orig, doc);
const files = unzip(out);
const docXml = Buffer.from(files.get('word/document.xml')).toString('utf8');
const relsXml = Buffer.from(files.get('word/_rels/document.xml.rels')).toString('utf8');
const ctXml = Buffer.from(files.get('[Content_Types].xml')).toString('utf8');

check('zip 里有 word/media/image1.png', files.has('word/media/image1.png'));
check('document.xml 含 <w:drawing>', docXml.includes('<w:drawing>'));
check('document.xml 含 wp:extent 尺寸', docXml.includes('cx="914400"') && docXml.includes('cy="914400"'));
check('document.xml 含 r:embed', /r:embed="rId\d+"/.test(docXml));
check('rels 里有 image 关系', relsXml.includes('relationships/image'));
check('rels Target 指向 media/image1.png', relsXml.includes('Target="media/image1.png"'));
check('Content_Types 里有 png', /<Default\b[^>]*Extension="png"/i.test(ctXml));

const media = files.get('word/media/image1.png');
check('media 字节和源 PNG 完全一致', !!media && Buffer.compare(Buffer.from(media), PNG_BYTES) === 0);

const mediaFiles = [...files.keys()].filter((k) => /^word\/media\/image\d+\.png$/.test(k));
check('同一个 src 去重：只生成一份 media', mediaFiles.length === 1, mediaFiles.join(','));

const embeds = [...docXml.matchAll(/r:embed="(rId\d+)"/g)].map((m) => m[1]);
check('同 src 复用同一个 rId', embeds.length === 2 && embeds[0] === embeds[1], embeds.join(','));

console.log('\n=== [2] 把写出的字节再 readDocx ===');
const rt = readDocx(out);
const rtBlocks = rt.doc.sections[0].blocks;
const imgs = rtBlocks.filter((b) => b.type === 'image');
check('读回 2 个图片块', imgs.length === 2, `got ${imgs.length}`);

const im1 = imgs.find((b) => Number(b.width) === 914400);
check('第一张 width/height 一致（EMU）', !!im1 && Number(im1.width) === 914400 && Number(im1.height) === 914400);
check('src 是 data URL', !!im1 && typeof im1.src === 'string' && im1.src.startsWith('data:image/png;base64,'));
check(
  'src 的 base64 与原始 PNG 一致',
  !!im1 && im1.src.slice('data:image/png;base64,'.length) === PNG_B64,
);
check('relId 解析回来了', !!im1 && /^rId\d+$/.test(im1.relId || ''), im1 && im1.relId);
check('图片块在顶层 blocks 里', !!im1 && rtBlocks.indexOf(im1) >= 0);
check('blockRanges 覆盖图片块', !!im1 && rt.blockRanges.has(im1.id), im1 && im1.id);

// 读回 -> 不改 -> 写：图片块应和文本块一样走字节透传
const again = writeDocx(rt, rt.doc);
const files2 = unzip(again);
let allSame = files2.size === files.size;
if (allSame) {
  for (const [k, v] of files) {
    const v2 = files2.get(k);
    if (!v2 || Buffer.compare(Buffer.from(v), Buffer.from(v2)) !== 0) { allSame = false; break; }
  }
}
check('读回后不改再写：逐条目字节一致（图片走透传）', allSame);

console.log('\n=== [3] Python zipfile + ElementTree 解析 ===');
const tmp = mkdtempSync(join(tmpdir(), 'docx-img-'));
const outPath = join(tmp, 'out.docx');
writeFileSync(outPath, out);
const py = String.raw`
import sys, zipfile
import xml.etree.ElementTree as ET
p = sys.argv[1]
z = zipfile.ZipFile(p)
names = z.namelist()
assert 'word/media/image1.png' in names, names
for n in ('word/document.xml', 'word/_rels/document.xml.rels', '[Content_Types].xml'):
    ET.fromstring(z.read(n))
root = ET.fromstring(z.read('word/document.xml'))
ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
draws = root.findall('.//w:drawing', ns)
print('python: entries=%d drawings=%d' % (len(names), len(draws)))
print('python-ok')
`;
const r = spawnSync('python', ['-I', '-c', py, outPath], { encoding: 'utf8' });
if (r.status === 0) {
  process.stdout.write(r.stdout);
  check('Python 能打开 zip 并解析三个 XML', r.stdout.includes('python-ok'));
  check('Python 数到 2 个 w:drawing', /drawings=2/.test(r.stdout));
} else {
  const err = (r.stderr || (r.error && r.error.message) || '').toString().trim().slice(0, 300);
  skipOrFail('Python 不可用或执行失败，无法校验图片 docx', err);
}
rmSync(tmp, { recursive: true, force: true });

console.log('\n=== [4] 未改动的原始文本块字节级保留 ===');
let checked = 0;
const bad = [];
for (const b of orig.doc.sections[0].blocks) {
  const range = orig.blockRanges.get(b.id);
  if (!range) continue;
  const [s, e] = range;
  checked++;
  if (orig.docXml.slice(s, e) !== docXml.slice(s, e)) bad.push(b.id);
}
check('所有原始块区间字节一致', bad.length === 0, `checked=${checked} bad=${bad.join(',') || '0'}`);

// ---------------------------------------------------------------------------
// [5] 图文混排段落：只删图 / 只删文不能把整段抹掉
// ---------------------------------------------------------------------------
{
  const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const DRAWING =
    '<w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0">' +
    '<wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="Picture 1"/>' +
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
    '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<pic:nvPicPr><pic:cNvPr id="1" name="img1"/><pic:cNvPicPr/></pic:nvPicPr>' +
    '<pic:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
    '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
    '</a:graphicData></a:graphic></wp:inline></w:drawing>';

  const enc = (s) => new TextEncoder().encode(s);
  const packDocx = (bodyXml) => {
    const document = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
      + `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>${bodyXml}`
      + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>';
    const styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
      + `<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr>`
      + '<w:sz w:val="21"/></w:rPr></w:rPrDefault></w:docDefaults>'
      + '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
      + '</w:styles>';
    const contentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
      + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Default Extension="png" ContentType="image/png"/>'
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      + '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
      + '</Types>';
    const rootRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
      + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + `<Relationship Id="rId1" Type="${R_NS}/officeDocument" Target="word/document.xml"/></Relationships>`;
    const docRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
      + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + `<Relationship Id="rId1" Type="${R_NS}/styles" Target="styles.xml"/>`
      + `<Relationship Id="rId2" Type="${R_NS}/image" Target="media/image1.png"/></Relationships>`;
    return zip(new Map([
      ['[Content_Types].xml', enc(contentTypes)],
      ['_rels/.rels', enc(rootRels)],
      ['word/document.xml', enc(document)],
      ['word/styles.xml', enc(styles)],
      ['word/_rels/document.xml.rels', enc(docRels)],
      ['word/media/image1.png', new Uint8Array(PNG_BYTES)],
    ]));
  };

  const body = '<w:p><w:r><w:t>正文文字</w:t></w:r><w:r>' + DRAWING + '</w:r></w:p>';
  const xmlOf = (bytes) => Buffer.from(unzip(bytes).get('word/document.xml')).toString('utf8');

  const p1 = readDocx(packDocx(body));
  const types = p1.doc.sections[0].blocks.map((b) => b.type);
  check('图文混排段落拆成 para + image 两块',
    types.length === 2 && types.includes('para') && types.includes('image'), types.join(','));

  const d1 = structuredClone(p1.doc);
  d1.sections[0].blocks = d1.sections[0].blocks.filter((b) => b.type !== 'image');
  const xml1 = xmlOf(writeDocx(p1, d1));
  check('只删图：正文保留', xml1.includes('正文文字'));
  check('只删图：drawing 已移除', !xml1.includes('<w:drawing'));

  const p2 = readDocx(packDocx(body));
  const d2 = structuredClone(p2.doc);
  d2.sections[0].blocks = d2.sections[0].blocks.filter((b) => b.type !== 'para');
  const xml2 = xmlOf(writeDocx(p2, d2));
  check('只删文：图片保留', xml2.includes('<w:drawing'));
  check('只删文：正文已移除', !xml2.includes('正文文字'));

  const p3 = readDocx(packDocx(body));
  const d3 = structuredClone(p3.doc);
  d3.sections[0].blocks = [];
  const xml3 = xmlOf(writeDocx(p3, d3));
  check('整段删除仍然删掉整段', !xml3.includes('正文文字') && !xml3.includes('<w:drawing'));
}

console.log(`\n结果: ${pass} PASS, ${fail} FAIL${skipped ? `, ${skipped} SKIP` : ''}`);
if (fail > 0) process.exit(1);
