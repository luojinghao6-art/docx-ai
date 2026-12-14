// test/test-image.mjs — 图片端到端：写回、再读、Python 校验、未改块字节保留
import { readFileSync, writeFileSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { spawnSync } from 'node:child_process';

import { readDocx } from '../server/docx-read.mjs';
import { writeDocx } from '../server/docx-write.mjs';
import { unzip } from '../server/zip.mjs';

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

console.log(`\n结果: ${pass} PASS, ${fail} FAIL${skipped ? `, ${skipped} SKIP` : ''}`);
if (fail > 0) process.exit(1);
