// 生成约 1 万段 / 300 页的 docx（仅 word/document.xml，够 readDocx 解析）
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { zip } from '../../server/zip.mjs';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const N = Number(process.argv[2] || 10000);      // 段数
const CHARS = Number(process.argv[3] || 50);     // 每段汉字数
const OUT = process.argv[4] || path.join(HERE, 'big.docx');

const sentences = [
  '人工智能办公套件需要同时兼顾文档排版精度与交互响应速度',
  '浏览器端画布渲染每一页都要重新测量字宽并重建段落行盒',
  '表格单元格的编辑会触发整张工作表的公式重算与前缀缓存重建',
  '移动端输入法组字过程同样会持续触发重排与全量重绘',
];
function esc(s) { return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
function para(i) {
  let t = '';
  while (t.length < CHARS) t += sentences[i % sentences.length];
  t = t.slice(0, CHARS);
  return `<w:p><w:pPr><w:rPr></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="宋体" w:eastAsia="宋体"/><w:sz w:val="21"/></w:rPr><w:t xml:space="preserve">${esc(t)}</w:t></w:r></w:p>`;
}

let body = '';
for (let i = 0; i < N; i++) body += para(i);

const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="851" w:footer="992" w:gutter="0"/></w:sectPr></w:body></w:document>`;

const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="宋体" w:eastAsia="宋体"/><w:sz w:val="21"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr></w:pPr></w:pPrDefault></w:docDefaults></w:styles>`;

const files = new Map([
  ['word/document.xml', Buffer.from(docXml, 'utf8')],
  ['word/styles.xml', Buffer.from(stylesXml, 'utf8')],
]);
const buf = zip(files);
fs.writeFileSync(OUT, buf);
console.log(JSON.stringify({ out: OUT, paragraphs: N, charsPerPara: CHARS, bytes: buf.length, xmlBytes: Buffer.byteLength(docXml) }));
