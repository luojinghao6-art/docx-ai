// test/test-editor-perf.mjs — 编辑热路径的性能与下划线显式关闭回归。
//
// 1) 连续输入 100 字：单键耗时分位数（p50/p90/p99/max），
//    以及事件循环长任务（>500ms）检测 —— 对应 GC 冻结。
// 2) 撤销分组：100 次输入只应产生一条 history，undo 一次回到空段。
// 3) 段落布局缓存：只改一段时，未改动段的 runsInfo 必须跨帧复用（缓存命中）。
// 4) 下划线显式关闭：样式带下划线时取消，模型要带 underlineOff，
//    写出 OOXML 必须是 <w:u w:val="none"/>。
//
// 纯 node，无 DOM。运行：node test/test-editor-perf.mjs

import { performance, monitorEventLoopDelay } from 'node:perf_hooks';

import { makeDoc, makeSection, makePara, makeRun } from '../core/model.mjs';
import { Editor } from '../web/editor.mjs';
import { layoutDocument } from '../web/layout.mjs';
import { readDocx } from '../server/docx-read.mjs';
import { writeDocx } from '../server/docx-write.mjs';
import { zip, unzip } from '../server/zip.mjs';
import { perfGate, describeGate } from './_perf.mjs';

let pass = 0;
let fail = 0;
const failures = [];

function ok(cond, name, detail) {
  if (cond) {
    pass += 1;
    console.log(`PASS  ${name}${detail ? `  (${detail})` : ''}`);
  } else {
    fail += 1;
    failures.push(name);
    console.log(`FAIL  ${name}${detail ? `  -> ${detail}` : ''}`);
  }
}

function eq(actual, expected, name) {
  ok(actual === expected, name, `期望 ${JSON.stringify(expected)}，实际 ${JSON.stringify(actual)}`);
}

function pct(sorted, p) {
  if (!sorted.length) return 0;
  const idx = Math.min(sorted.length - 1, Math.max(0, Math.ceil((p / 100) * sorted.length) - 1));
  return sorted[idx];
}

function fmt(ms) {
  return `${ms.toFixed(2)}ms`;
}

// 无 DOM 的假 canvas：Editor 构造只碰 width/height/style/getContext。
function makeCanvas(width = 800, height = 1100) {
  const ctx = {
    font: '', fillStyle: '', strokeStyle: '', lineWidth: 1,
    textAlign: 'left', textBaseline: 'alphabetic',
    save() {}, restore() {}, clearRect() {}, fillRect() {}, strokeRect() {},
    setTransform() {}, beginPath() {}, moveTo() {}, lineTo() {}, stroke() {},
    fill() {}, fillText() {}, measureText(t) { return { width: String(t).length * 7 }; },
  };
  return {
    width, height, style: {}, clientWidth: width, clientHeight: height,
    parentElement: null,
    getContext() { return ctx; },
    getBoundingClientRect() { return { left: 0, top: 0, right: width, bottom: height, width, height }; },
    addEventListener() {}, removeEventListener() {},
  };
}

// 与 layout.mjs 的 DEFAULT_MEASURE 同量级，但独立一份，避免共享字宽缓存掩盖成本。
function measure(text, spec) {
  const size = Number(spec && spec.size) || 12;
  let w = 0;
  for (const ch of String(text == null ? '' : text)) {
    if (ch === ' ') w += size * 0.25;
    else if (ch.charCodeAt(0) > 0x2e80) w += size;
    else w += size * 0.5;
  }
  return w;
}

function newEditor(doc, stats) {
  let layoutMs = 0;
  let layoutCalls = 0;
  const editor = new Editor({
    canvas: makeCanvas(),
    layout: layoutDocument(doc, { measure }),
    doc,
    onChange() {},
    relayout(d) {
      const t0 = performance.now();
      const out = layoutDocument(d, { measure });
      layoutMs += performance.now() - t0;
      layoutCalls += 1;
      return out;
    },
    render() {},
    measure,
  });
  if (stats) { stats.layoutMs = () => layoutMs; stats.layoutCalls = () => layoutCalls; }
  return editor;
}

function buildBigDoc(paras) {
  const blocks = [];
  for (let i = 0; i < paras; i += 1) {
    blocks.push(makePara([
      makeRun(`第${i}段：这是用于压测排版的正文内容，长度保持一致。`),
      makeRun('second-run-abcdefghijklmnopqrstuvwxyz0123456789'),
    ]));
  }
  return makeDoc([makeSection(blocks)]);
}

function paraText(block) {
  return (block.runs || []).map((r) => r.text || '').join('');
}

function layoutItems(editor) {
  return (editor.layout.pages || []).flatMap((p) => (p && p.items) || []);
}

// =========================================================================
// 1 + 2 + 3：连续输入 100 字的单键耗时 / 撤销分组 / 布局缓存
// =========================================================================
console.log('--- 1. 连续输入 100 字 ---');
{
  const PARAS = 1500;
  const doc = buildBigDoc(PARAS);
  const target = doc.sections[0].blocks[0];
  const targetId = target.id;
  const originalText = paraText(target);
  const untouchedId = doc.sections[0].blocks[PARAS - 1].id;

  // 预热 JIT（独立文档，不影响被测实例的历史/布局缓存）。
  {
    const warm = newEditor(buildBigDoc(60));
    const warmId = warm.doc.sections[0].blocks[0].id;
    warm.setCaret(warmId, 0, 0);
    for (let i = 0; i < 20; i += 1) warm.insertText('预');
  }

  const stats = {};
  const editor = newEditor(doc, stats);
  editor.setCaret(targetId, 0, 0);

  // 缓存命中的可观察证据：item.fontSpec 来自缓存的 runsInfo[i].spec，
  // 缓存命中时跨帧是同一个对象引用；重排重建则会是新对象。
  const untouchedInfoBefore = layoutItems(editor)
    .find((it) => it && it.blockId === untouchedId)?.fontSpec;

  const loop = monitorEventLoopDelay({ resolution: 10 });
  loop.enable();

  const times = [];
  const N = 100;
  for (let i = 0; i < N; i += 1) {
    const t0 = performance.now();
    const changed = editor.insertText('字');
    const dt = performance.now() - t0;
    if (!changed) { ok(false, `第 ${i + 1} 次 insertText 返回 false`); break; }
    times.push(dt);
    // 让出事件循环，rAF 间隔检测的 node 等价物：长任务会撑大 loop delay。
    await new Promise((resolve) => setImmediate(resolve));
  }

  loop.disable();
  const sorted = [...times].sort((a, b) => a - b);
  const p50 = pct(sorted, 50);
  const p90 = pct(sorted, 90);
  const p99 = pct(sorted, 99);
  const max = sorted[sorted.length - 1] || 0;
  const sum = times.reduce((a, b) => a + b, 0);
  const avg = sum / (times.length || 1);
  const loopMaxMs = loop.max / 1e6;

  console.log(`      单键 p50=${fmt(p50)} p90=${fmt(p90)} p99=${fmt(p99)} max=${fmt(max)} avg=${fmt(avg)}`);
  console.log(`      100 键总耗时 ${fmt(sum)}，relayout ${fmt(stats.layoutMs())} / ${stats.layoutCalls()} 次`);
  console.log(`      事件循环最大延迟 ${fmt(loopMaxMs)}（阈值 500ms）`);

  // 绝对阈值（p90<20ms）绑的是机器频率，2.6GHz 锁频的笔记本上同一份代码就会踩线。
  // 改成「本机基线 × 容忍倍数 + 产品硬上限」：退化能抓，机器慢不会误杀。
  const p90Gate = await perfGate('editor.p90', p90, { hard: 100 });
  const avgGate = await perfGate('editor.avg', avg, { hard: 100 });

  ok(times.length === N, '100 次输入全部生效', `实际 ${times.length}`);
  ok(p90Gate.ok, '单键 p90 未超本机阈值', `${fmt(p90)}；${describeGate(p90Gate)}`);
  ok(max < 500, '单键最大耗时 < 500ms', fmt(max));
  ok(loopMaxMs < 500, '无 >500ms 的事件循环停顿（GC 冻结代理指标）', fmt(loopMaxMs));
  ok(avgGate.ok, '单键平均未超本机阈值', `${fmt(avg)}；${describeGate(avgGate)}`);

  // 3) 布局缓存：未改动段跨帧复用 spec 对象；改动段必须重建。
  const untouchedInfoAfter = layoutItems(editor)
    .find((it) => it && it.blockId === untouchedId)?.fontSpec;
  const targetInfoAfter = layoutItems(editor)
    .find((it) => it && it.blockId === targetId)?.fontSpec;
  ok(!!untouchedInfoBefore && untouchedInfoBefore === untouchedInfoAfter,
    '未改动段命中布局缓存（fontSpec 引用复用）');
  ok(!!targetInfoAfter && targetInfoAfter !== untouchedInfoBefore,
    '改动段重建了排版信息（未误用别的段落缓存）');

  // 2) 撤销分组：整段连续输入应只有一条 history。
  eq(editor.history.length, 1, '100 次输入并成一条 history');
  ok(paraText(target) === '字'.repeat(N) + originalText, '目标段文本正确',
    `长度 ${paraText(target).length}`);
  ok(editor.undo() === true, 'undo 返回 true');
  // undo 会换掉 editor.doc，必须从新文档重新取块，别拿旧引用验尸。
  const restored = editor.doc.sections[0].blocks[0];
  ok(paraText(restored) === originalText, '一次 undo 撤销整组输入', JSON.stringify(paraText(restored)));
}

// =========================================================================
// 4：下划线显式关闭 —— 段落样式带下划线，取消后必须写 w:u val=none
// =========================================================================
console.log('\n--- 2. 下划线显式关闭 ---');

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const enc = (s) => new TextEncoder().encode(s);

function makeDocx(bodyXml, styleXml) {
  const document =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<w:document xmlns:w="${W_NS}" xmlns:r="${REL_NS}"><w:body>${bodyXml}` +
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>';
  const styles =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr>` +
    '<w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman"/><w:sz w:val="21"/>' +
    '</w:rPr></w:rPrDefault></w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
    styleXml + '</w:styles>';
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

function docXmlOf(bytes) {
  return Buffer.from(unzip(bytes).get('word/document.xml')).toString('utf8');
}

function countOf(hay, needle) {
  let n = 0;
  let i = 0;
  while ((i = hay.indexOf(needle, i)) >= 0) { n += 1; i += needle.length; }
  return n;
}

{
  const styleXml =
    '<w:style w:type="paragraph" w:styleId="UL"><w:name w:val="UL"/>' +
    '<w:rPr><w:u w:val="single"/></w:rPr></w:style>';
  const body =
    '<w:p><w:pPr><w:pStyle w:val="UL"/></w:pPr>' +
    '<w:r><w:t xml:space="preserve">样式带下划线</w:t></w:r></w:p>';
  const orig = readDocx(makeDocx(body, styleXml));
  const doc = structuredClone(orig.doc);
  const block = doc.sections[0].blocks[0];
  const run = block.runs[0];

  ok(run.underline === true && run.underlineOff !== true, '回读：样式下划线解析为 underline=true');

  const editor = newEditor(doc);
  editor.selectAll();
  const changed = editor.applyFormat({ underline: false });
  const after = block.runs[0];

  ok(changed === true, 'applyFormat({underline:false}) 返回 true');
  ok(after.underline === false, '模型：underline=false');
  ok(after.underlineOff === true, '模型：underlineOff=true');

  // 再打开：Off 标记必须清掉
  editor.selectAll();
  editor.applyFormat({ underline: true });
  ok(block.runs[0].underline === true && block.runs[0].underlineOff === false,
    '模型：重新打开后 underline=true 且 underlineOff 清除');

  // 再关一次，准备序列化
  editor.selectAll();
  editor.applyFormat({ underline: false });

  const out = writeDocx(orig, editor.doc);
  const xml = docXmlOf(out);
  ok(countOf(xml, '<w:u w:val="none"/>') === 1, '序列化：输出 <w:u w:val="none"/>',
    `count=${countOf(xml, '<w:u w:val="none"/>')}`);
  ok(countOf(xml, '<w:u w:val="single"/>') === 0, '序列化：段落里不再出现 single 下划线',
    `count=${countOf(xml, '<w:u w:val="single"/>')}`);

  const re = readDocx(out);
  const rr = re.doc.sections[0].blocks[0].runs[0];
  ok(rr.underline === false && rr.underlineOff === true, '回读：关闭标记保留',
    `underline=${rr.underline} underlineOff=${rr.underlineOff}`);
}

// 直接格式的 bold/italic 也走同一条 Off 语义
{
  const doc = makeDoc([makeSection([makePara([makeRun('加粗斜体', { bold: true, italic: true })])])]);
  const editor = newEditor(doc);
  const run = doc.sections[0].blocks[0].runs[0];
  editor.selectAll();
  editor.applyFormat({ bold: false, italic: false });
  ok(run.bold === false && run.boldOff === true, '模型：bold=false 且 boldOff=true');
  ok(run.italic === false && run.italicOff === true, '模型：italic=false 且 italicOff=true');
  editor.selectAll();
  editor.applyFormat({ bold: true, italic: true });
  ok(run.bold === true && run.boldOff === false, '模型：重新加粗后 boldOff 清除');
  ok(run.italic === true && run.italicOff === false, '模型：重新斜体后 italicOff 清除');
}

// 分 run 时的 Off 语义：样式带下划线，只关前半段，右半段必须保留显式关闭
{
  const styleXml =
    '<w:style w:type="paragraph" w:styleId="UL"><w:name w:val="UL"/>' +
    '<w:rPr><w:u w:val="single"/></w:rPr></w:style>';
  const body =
    '<w:p><w:pPr><w:pStyle w:val="UL"/></w:pPr>' +
    '<w:r><w:t xml:space="preserve">ABCDEF</w:t></w:r></w:p>';
  const orig = readDocx(makeDocx(body, styleXml));
  const doc = structuredClone(orig.doc);
  const block = doc.sections[0].blocks[0];
  const editor = newEditor(doc);
  editor.sel = {
    anchor: { blockId: block.id, runIndex: 0, charIndex: 0 },
    focus: { blockId: block.id, runIndex: 0, charIndex: 3 },
  };
  editor.applyFormat({ underline: false });
  const out = writeDocx(orig, editor.doc);
  const xml = docXmlOf(out);
  ok(countOf(xml, '<w:u w:val="none"/>') === 1,
    '分 run：只给前半段写 none', `count=${countOf(xml, '<w:u w:val="none"/>')}`);
  const re = readDocx(out);
  const runsAfter = re.doc.sections[0].blocks[0].runs;
  ok(runsAfter.length >= 2, '分 run：确实切成两段', `runs=${runsAfter.length}`);
  const whole = runsAfter.map((r) => (r.underline ? 'U' : (r.underlineOff ? 'N' : '-'))).join('');
  ok(whole.includes('N') && whole.includes('U'), '分 run：后半段仍为下划线（继承样式）', whole);
}

console.log(`\n结果: ${pass} PASS, ${fail} FAIL`);
if (fail > 0) {
  console.log('失败项：' + failures.join(' / '));
  process.exit(1);
}
