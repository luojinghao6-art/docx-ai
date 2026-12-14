// test/_baseline.mjs — 把服务端三份文档状态重置到验收基线。
//
// 起因：e2e-input 直接吃服务端「当前文档」，e2e-xlsx* 吃「当前工作簿」，
// PDF 的 pdfState 也跨套件复用。只要前面有套件换过文档，后面就随机抖。
// 所以每个 e2e 套件进 main 后先调一次 resetBaseline()，和服务端单例解耦。
//
// 只走公开 HTTP：/api/open 上传 corpus/sample1.docx|sample1.xlsx，
// /api/mcp 调 pdf_open 打开 corpus/sample1.pdf。不碰进程内模块。

import { readFile } from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const CORPUS = path.resolve(HERE, '..', 'corpus');

// DOCXAI_URL 有的套件当基址，有的（e2e-input）当完整页面地址。
// 统一剥掉末尾斜杠和 /docx，得到基址。
export function baseOf(input) {
  return String(input || 'http://127.0.0.1:7788')
    .trim()
    .replace(/\/+$/, '')
    .replace(/\/docx$/, '');
}

async function postJson(base, pathname, body, timeoutMs = 30000) {
  const res = await fetch(base + pathname, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify(body),
    signal: AbortSignal.timeout(timeoutMs),
  });
  const text = await res.text();
  if (!res.ok) {
    throw new Error(`${pathname} -> HTTP ${res.status}: ${text.slice(0, 300)}`);
  }
  try {
    return JSON.parse(text);
  } catch {
    return text;
  }
}

async function openByUpload(base, type, name) {
  const bytes = await readFile(path.join(CORPUS, name));
  const out = await postJson(base, '/api/open', {
    type,
    name,
    dataBase64: bytes.toString('base64'),
  });
  if (!out || out.ok !== true) {
    throw new Error(`/api/open ${name} 返回异常：${JSON.stringify(out).slice(0, 300)}`);
  }
  return out;
}

/**
 * 把服务端重置到验收基线：sample1.docx + sample1.xlsx + sample1.pdf。
 * 任何一步失败都抛错，调用方应当把它当套件失败（服务状态不可信）。
 */
export async function resetBaseline(input = process.env.DOCXAI_URL) {
  const base = baseOf(input);

  const docx = await openByUpload(base, 'docx', 'sample1.docx');
  const xlsx = await openByUpload(base, 'xlsx', 'sample1.xlsx');
  const pdf = await postJson(base, '/api/mcp', {
    name: 'pdf_open',
    args: { path: 'corpus/sample1.pdf' },
  });

  const pdfResult = pdf && pdf.result ? pdf.result : null;
  if (!pdfResult || typeof pdfResult.pageCount !== 'number') {
    throw new Error(`pdf_open 返回异常：${JSON.stringify(pdf).slice(0, 300)}`);
  }
  if (pdfResult.pageCount !== 2) {
    throw new Error(`pdf_open 页数不是 2：${pdfResult.pageCount}`);
  }

  return { base, docx, xlsx, pdf: pdfResult };
}
