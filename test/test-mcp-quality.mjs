// test/test-mcp-quality.mjs — MCP 质量回归（全部走真实 stdio 子进程）。
// 覆盖：
//   1. pdf.js 的 Warning 不能再进 stdout（JSON-RPC 帧不能被污染）
//   2. doc_insert_paragraph 锚点不存在必须报错
//   3. doc_read 的 blockIds 不能绕过 limit；非字符串数组报参数错误
//   4. schema 每个参数都有 description，必填项在 required 里
//   5. proxy 断线且本地没 open 时，读工具必须明确报错，不能偷读 sample1
//   6. xlsx_write.value 拒绝对象/数组
//   7. 读侧超大合并区被拒（和写侧边界一致）
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import fs from 'node:fs';
import net from 'node:net';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, '..');
const SERVER = path.join(ROOT, 'server', 'mcp.mjs');

let pass = 0;
let fail = 0;
function check(name, fn) {
  try {
    fn();
    pass += 1;
    console.log(`PASS  ${name}`);
    return true;
  } catch (err) {
    fail += 1;
    console.log(`FAIL  ${name}  -> ${err && err.message ? err.message : err}`);
    return false;
  }
}
async function checkAsync(name, fn) {
  try {
    await fn();
    pass += 1;
    console.log(`PASS  ${name}`);
    return true;
  } catch (err) {
    fail += 1;
    console.log(`FAIL  ${name}  -> ${err && err.message ? err.message : err}`);
    return false;
  }
}

function startServer(env = {}) {
  const child = spawn(process.execPath, [SERVER], {
    cwd: ROOT,
    env: { ...process.env, DOCX_AI_PROXY: '0', ...env },
    stdio: ['pipe', 'pipe', 'pipe'],
  });
  const state = {
    lines: [],       // stdout 原始行，用来验证有没有被污染
    badLines: [],    // 不是合法 JSON-RPC 的 stdout 行
    stderr: '',
    waiters: new Map(),
    nextId: 1,
  };
  let buf = '';
  child.stdout.on('data', (chunk) => {
    buf += chunk.toString('utf8');
    for (;;) {
      const nl = buf.indexOf('\n');
      if (nl < 0) return;
      const line = buf.slice(0, nl).replace(/\r$/, '');
      buf = buf.slice(nl + 1);
      if (!line.trim()) continue;
      state.lines.push(line);
      let msg;
      try {
        msg = JSON.parse(line);
      } catch {
        state.badLines.push(line);
        continue;
      }
      if (msg && msg.id != null && state.waiters.has(msg.id)) {
        const resolve = state.waiters.get(msg.id);
        state.waiters.delete(msg.id);
        resolve(msg);
      }
    }
  });
  child.stderr.on('data', (chunk) => { state.stderr += chunk.toString('utf8'); });

  const request = (method, params) => new Promise((resolve, reject) => {
    const id = state.nextId++;
    const timer = setTimeout(() => {
      state.waiters.delete(id);
      reject(new Error(`timeout: ${method} id=${id}`));
    }, 20000);
    state.waiters.set(id, (msg) => {
      clearTimeout(timer);
      resolve(msg);
    });
    child.stdin.write(`${JSON.stringify({ jsonrpc: '2.0', id, method, params })}\n`);
  });

  const tool = async (name, args = {}) => {
    const msg = await request('tools/call', { name, arguments: args });
    const result = msg.result || {};
    const text = result.content && result.content[0] ? result.content[0].text : undefined;
    let payload = null;
    try { payload = text == null ? null : JSON.parse(text); } catch { /* keep null */ }
    return { msg, isError: !!result.isError, text, payload };
  };

  const stop = () => new Promise((resolve) => {
    if (child.exitCode != null) return resolve();
    child.once('exit', resolve);
    try { child.stdin.end(); } catch { /* ignore */ }
    setTimeout(() => { try { child.kill(); } catch { /* ignore */ } }, 2000).unref();
  });

  return { child, state, request, tool, stop };
}

async function freePort() {
  return new Promise((resolve, reject) => {
    const srv = net.createServer();
    srv.once('error', reject);
    srv.listen(0, '127.0.0.1', () => {
      const { port } = srv.address();
      srv.close(() => resolve(port));
    });
  });
}

const clients = [];
const bigDocPath = path.join(ROOT, 'corpus', '_mcp_test', `_quality-big-${process.pid}.docx`);
try {
  // ------------------------------------------------------------ in-process 服务
  const local = startServer();
  clients.push(local);
  await local.request('initialize', {
    protocolVersion: '2024-11-05',
    capabilities: {},
    clientInfo: { name: 'quality-test', version: '1.0.0' },
  });

  // ---------------------------------------------------------------- 1. schema
  const list = await local.request('tools/list', {});
  const tools = list.result.tools;
  const byName = new Map(tools.map((t) => [t.name, t]));

  check('tools/list 返回 15 个工具', () => assert.equal(tools.length, 15));
  check('所有工具参数的 description 都非空', () => {
    for (const t of tools) {
      const schema = t.inputSchema || {};
      const props = schema.properties || {};
      for (const [key, def] of Object.entries(props)) {
        assert.equal(typeof def.description, 'string',
          `${t.name}.${key} 缺 description`);
        assert.ok(def.description.trim().length > 0,
          `${t.name}.${key} 的 description 是空的`);
      }
    }
  });
  check('必填项都在 required 里', () => {
    const expect = {
      doc_search: ['q'],
      doc_replace_text: ['find', 'replace'],
      doc_insert_paragraph: ['afterBlockId', 'text'],
      xlsx_search: ['q'],
      xlsx_write: ['sheet', 'cell', 'value'],
      pdf_search: ['q'],
    };
    for (const [name, req] of Object.entries(expect)) {
      assert.deepEqual(byName.get(name).inputSchema.required, req, `${name}.required`);
    }
  });
  check('doc_read.blockIds 声明为 string[]', () => {
    const p = byName.get('doc_read').inputSchema.properties.blockIds;
    assert.equal(p.type, 'array');
    assert.deepEqual(p.items, { type: 'string' });
  });
  check('xlsx_write.value 类型只允许 string/number/boolean/null', () => {
    const p = byName.get('xlsx_write').inputSchema.properties.value;
    assert.ok(Array.isArray(p.type), 'type 应该是数组');
    assert.deepEqual([...p.type].sort(), ['boolean', 'null', 'number', 'string']);
  });

  const init = await local.request('initialize', { protocolVersion: '2024-11-05' });
  const instructions = init.result.instructions || '';
  check('instructions 指导先 open/outline 再 read', () => {
    assert.ok(instructions.includes('doc_open'), '缺 doc_open');
    assert.ok(instructions.includes('doc_outline'), '缺 doc_outline');
    assert.ok(instructions.includes('doc_read'), '缺 doc_read');
  });
  check('instructions 提醒 truncated', () => assert.ok(instructions.includes('truncated')));
  check('instructions 提醒写操作会落盘', () => {
    assert.ok(instructions.includes('落盘'), '缺“落盘”');
    assert.ok(instructions.includes('corpus/out.docx'), '缺 out.docx');
    assert.ok(instructions.includes('256KB'), '缺 xlsx 256KB 上限');
  });

  // ---------------------------------------------------------------- 2. doc_read
  const open = await local.tool('doc_open', { path: 'corpus/sample1.docx' });
  check('doc_open 成功', () => assert.equal(open.isError, false, open.text));
  const baseline = await local.tool('doc_read', {});
  check('doc_read 默认返回不超过 20 块', () => {
    assert.equal(baseline.isError, false, baseline.text);
    assert.ok(baseline.payload.returned <= 20, `returned=${baseline.payload.returned}`);
  });
  const firstId = baseline.payload.blocks[0] && baseline.payload.blocks[0].blockId;
  check('能拿到第一个 blockId', () => assert.equal(typeof firstId, 'string'));

  // 造一份 >20 块的文档，验证 blockIds 模式不会被默认 limit=20 砍掉。
  const { readDocx } = await import('../server/docx-read.mjs');
  const { writeDocx } = await import('../server/docx-write.mjs');
  const { makePara, makeRun } = await import('../core/model.mjs');
  const baseParsed = readDocx(new Uint8Array(fs.readFileSync(path.join(ROOT, 'corpus', 'sample1.docx'))));
  const bigDoc = structuredClone(baseParsed.doc);
  for (let i = 0; i < 12; i += 1) {
    const p = makePara([makeRun(`extra block ${i}`)]);
    p.id = `extra-${i}`;
    bigDoc.sections[0].blocks.push(p);
  }
  fs.mkdirSync(path.dirname(bigDocPath), { recursive: true });
  fs.writeFileSync(bigDocPath, Buffer.from(writeDocx(baseParsed, bigDoc)));
  const bigOpen = await local.tool('doc_open', { path: path.relative(ROOT, bigDocPath).replaceAll('\\', '/') });
  check('打开 >20 块的临时文档', () => assert.equal(bigOpen.isError, false, bigOpen.text));

  const allBlocks = await local.tool('doc_read', { limit: 100 });
  check('limit=100 能拿到全部块', () => {
    assert.equal(allBlocks.isError, false, allBlocks.text);
    assert.ok(allBlocks.payload.returned > 20, `returned=${allBlocks.payload.returned}`);
  });
  const allIds = allBlocks.payload.blocks.map((b) => b.blockId);

  const flood = await local.tool('doc_read', { blockIds: allIds });
  check('blockIds 不传 limit 时返回全部请求块（不再默认砍到 20）', () => {
    assert.equal(flood.isError, false, flood.text);
    assert.equal(flood.payload.returned, allIds.length, `returned=${flood.payload.returned}`);
    assert.equal(flood.payload.truncated, false);
    assert.deepEqual(flood.payload.notFound, []);
  });

  const dup = await local.tool('doc_read', { blockIds: [allIds[0], allIds[0]] });
  check('重复 blockId 去重后只回 1 块', () => {
    assert.equal(dup.isError, false, dup.text);
    assert.equal(dup.payload.returned, 1, `returned=${dup.payload.returned}`);
    assert.equal(dup.payload.truncated, false);
    assert.deepEqual(dup.payload.notFound, []);
  });

  const unknown = await local.tool('doc_read', { blockIds: ['no-such-block'] });
  check('未知 blockId 进 notFound 且不算 truncated', () => {
    assert.equal(unknown.isError, false, unknown.text);
    assert.equal(unknown.payload.returned, 0);
    assert.equal(unknown.payload.truncated, false);
    assert.deepEqual(unknown.payload.notFound, ['no-such-block']);
  });

  const stringIds = await local.tool('doc_read', { blockIds: firstId });
  check('blockIds 传字符串直接报参数错误', () => {
    assert.equal(stringIds.isError, true, stringIds.text);
    assert.ok(/array of strings/.test(stringIds.text || ''), stringIds.text);
  });

  const shortLimit = await local.tool('doc_read', {
    blockIds: allIds,
    limit: 3,
  });
  check('blockIds + limit=3 只返回 3 块并标 truncated', () => {
    assert.equal(shortLimit.isError, false, shortLimit.text);
    assert.equal(shortLimit.payload.returned, 3, `returned=${shortLimit.payload.returned}`);
    assert.equal(shortLimit.payload.truncated, true);
  });

  // ---------------------------------------------------------------- 3. 锚点
  const badAnchor = await local.tool('doc_insert_paragraph', {
    afterBlockId: 'block-does-not-exist',
    text: 'should not be inserted',
  });
  check('afterBlockId 不存在时 doc_insert_paragraph 报错', () => {
    assert.equal(badAnchor.isError, true, badAnchor.text);
    assert.ok(/afterBlockId not found/.test(badAnchor.text || ''), badAnchor.text);
  });

  // ---------------------------------------------------------------- 4. xlsx value
  const badValue = await local.tool('xlsx_write', { sheet: '销售', cell: 'A2', value: { a: 1 } });
  check('xlsx_write.value 传对象报参数错误', () => {
    assert.equal(badValue.isError, true, badValue.text);
    assert.ok(/value must be a string, number, boolean or null/.test(badValue.text || ''),
      badValue.text);
  });
  const badArray = await local.tool('xlsx_write', { sheet: '销售', cell: 'A2', value: [1, 2] });
  check('xlsx_write.value 传数组报参数错误', () => {
    assert.equal(badArray.isError, true, badArray.text);
    assert.ok(/value must be a string, number, boolean or null/.test(badArray.text || ''),
      badArray.text);
  });

  // ---------------------------------------------------------------- 5. pdf stdout
  const pdfOpen = await local.tool('pdf_open', {});
  check('pdf_open 成功', () => assert.equal(pdfOpen.isError, false, pdfOpen.text));
  const pdfOutline = await local.tool('pdf_outline', {});
  // 契约：没有书签返回 []；加密 PDF 走 isError + code=PDF_ENCRYPTED。
  // 旧断言接受任意 {error} 把 pdfjs 载入失败之类的真问题也算过，太松。
  check('pdf_outline 返回 [] 或契约内 PDF_ENCRYPTED 错误', () => {
    if (pdfOutline.isError) {
      assert.equal(pdfOutline.payload && pdfOutline.payload.code, 'PDF_ENCRYPTED',
        `只接受 PDF_ENCRYPTED，实际错误: ${pdfOutline.text}`);
    } else {
      assert.ok(Array.isArray(pdfOutline.payload),
        `成功结果必须是数组，实际: ${pdfOutline.text}`);
      assert.equal(pdfOutline.payload.length, 0,
        `sample1.pdf 没有书签，期望 []，实际: ${pdfOutline.text}`);
    }
  });
  check('pdf.js 的 Warning 确实产生了，但全部进了 stderr', () => {
    assert.ok(/Warning: Cannot load "@napi-rs\/canvas"/.test(local.state.stderr),
      'stderr 里没看到预期警告，测试前提不成立');
  });
  check('stdout 每一行都是合法 JSON-RPC，没有 Warning 污染', () => {
    assert.deepEqual(local.state.badLines, [], `坏行: ${local.state.badLines.join(' | ')}`);
    for (const line of local.state.lines) {
      assert.ok(!/Warning:|Cannot load|Requires stack/i.test(line), `污染行: ${line}`);
    }
  });

  // ---------------------------------------------------------------- 6. 读侧合并边界
  const { zip } = await import('../server/zip.mjs');
  const { readXlsx } = await import('../server/xlsx-read.mjs');
  const sample = readXlsx(new Uint8Array(fs.readFileSync(path.join(ROOT, 'corpus', 'sample1.xlsx'))));
  const files = {};
  for (const [name, bytes] of sample.files) files[name] = bytes;
  let sheetXml = Buffer.from(files['xl/worksheets/sheet1.xml']).toString('utf8');
  sheetXml = sheetXml.replace(/<mergeCells[\s\S]*?<\/mergeCells>/g, '');
  sheetXml = sheetXml.replace('</worksheet>',
    '<mergeCells count="1"><mergeCell ref="A1:XFD1048576"/></mergeCells></worksheet>');
  files['xl/worksheets/sheet1.xml'] = new Uint8Array(Buffer.from(sheetXml));
  const evil = zip(files);
  check('读侧拒绝超大合并区（1,048,576 x 16,384）', () => {
    assert.throws(() => readXlsx(new Uint8Array(evil)),
      (err) => err.statusCode === 400 && err.code === 'EXCEL_MERGE_LIMIT'
        && /merge range too large|outside Excel bounds/.test(err.message));
  });
  check('正常 xlsx 仍可读取（合并边界没误伤）', () => {
    const again = readXlsx(new Uint8Array(fs.readFileSync(path.join(ROOT, 'corpus', 'sample1.xlsx'))));
    assert.equal(again.sheets.size, 2);
  });

  // ---------------------------------------------------------------- 7. proxy 断线
  const deadPort = await freePort();
  const proxied = startServer({
    DOCX_AI_PROXY: '1',
    DOCX_AI_BASE: `http://127.0.0.1:${deadPort}`,
  });
  clients.push(proxied);
  await proxied.request('initialize', { protocolVersion: '2024-11-05' });

  const degradedDoc = await proxied.tool('doc_read', {});
  check('proxy 断线且本地没 doc_open：doc_read 明确报错', () => {
    assert.equal(degradedDoc.isError, true, degradedDoc.text);
    assert.ok(/本地也没有打开过文档/.test(degradedDoc.text || ''), degradedDoc.text);
    assert.ok(/doc_open/.test(degradedDoc.text || ''), degradedDoc.text);
  });
  const degradedXlsx = await proxied.tool('xlsx_read', {});
  check('proxy 断线且本地没 xlsx_open：xlsx_read 明确报错', () => {
    assert.equal(degradedXlsx.isError, true, degradedXlsx.text);
    assert.ok(/本地也没有打开过表格/.test(degradedXlsx.text || ''), degradedXlsx.text);
    assert.ok(/xlsx_open/.test(degradedXlsx.text || ''), degradedXlsx.text);
  });

  const localOpen = await proxied.tool('doc_open', {});
  check('proxy 断线后 doc_open 仍可在本地打开并标 degraded', () => {
    assert.equal(localOpen.isError, false, localOpen.text);
    assert.equal(localOpen.payload.degraded, true, localOpen.text);
  });
  const afterOpen = await proxied.tool('doc_read', {});
  check('本地 open 之后 doc_read 可用，但结果标 degraded:true', () => {
    assert.equal(afterOpen.isError, false, afterOpen.text);
    assert.equal(afterOpen.payload.degraded, true, afterOpen.text);
    assert.ok(afterOpen.payload.returned > 0);
  });
} finally {
  for (const c of clients) {
    try { await c.stop(); } catch { /* ignore */ }
  }
  try { fs.unlinkSync(bigDocPath); } catch { /* ignore */ }
}

console.log(`\n${pass} passed, ${fail} failed`);
process.exitCode = fail ? 1 : 0;
