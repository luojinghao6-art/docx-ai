// test/_perf.mjs — 性能断言的「本机基线」闸门。
//
// 起因：2026-12-07 标定的绝对阈值（editor 单键 20ms、142 页 50ms、100 页 PDF 400ms）
// 换台机器/开省电/后台有负载就会整体慢 2–4 倍，同一份代码随机挂。绝对阈值绑的是
// 机器频率，不是代码质量。这里改成两段式：
//   1. 硬上限（hard）：任何机器都不该越过的产品可用性底线，写死在调用方；
//   2. 本机基线：首次在本机观测到的耗时记进 test/.perf-baseline.json，
//      之后按 基线 × 容忍倍数（默认 2.0）判退化。变快会自动下调基线。
//
// 换机器、换 Node 大版本、或确认是环境变慢而不是代码退化时：
//   DOCXAI_PERF_REBASELINE=1 node test/all.mjs
// 调容忍倍数：DOCXAI_PERF_TOLERANCE=2.5
//
// 基线文件是本机状态，不属于源码；删掉它会重新标定。

import { readFile, writeFile } from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
export const BASELINE_FILE = path.join(HERE, '.perf-baseline.json');
export const TOLERANCE = Number(process.env.DOCXAI_PERF_TOLERANCE) || 2.0;
const REBASE = process.env.DOCXAI_PERF_REBASELINE === '1';

let cache = null;

async function loadBaseline() {
  if (cache) return cache;
  try {
    const raw = await readFile(BASELINE_FILE, 'utf8');
    const parsed = JSON.parse(raw);
    cache = parsed && typeof parsed === 'object' ? parsed : {};
  } catch {
    cache = {};
  }
  return cache;
}

async function saveBaseline() {
  try {
    await writeFile(BASELINE_FILE, `${JSON.stringify(cache, null, 2)}\n`, 'utf8');
  } catch {
    // 基线写不进去不能影响判定，内存里继续用本次的值
  }
}

/**
 * 判定一次耗时测量是否可接受。
 *
 * @param {string} key     基线条目名（各套件各自独立，如 'editor.p90'）
 * @param {number} actualMs 本次实测耗时
 * @param {{ hard: number }} opts hard = 绝对硬上限，任何机器都不能超过
 * @returns {Promise<{ ok: boolean, limit: number, base: number|null, rebased: boolean, hard: number }>}
 */
export async function perfGate(key, actualMs, { hard }) {
  if (!Number.isFinite(actualMs)) {
    return { ok: false, limit: hard, base: null, rebased: false, hard };
  }
  const base = await loadBaseline();
  const prev = Number(base[key]);

  // 首次（或被要求重标）：本次值直接当基线，但失败值不写进基线，
  // 否则一次异常负载会把阈值永久抬坏。
  if (REBASE || !Number.isFinite(prev) || prev <= 0) {
    if (actualMs > hard) {
      return { ok: false, limit: hard, base: null, rebased: true, hard };
    }
    base[key] = Math.round(actualMs * 100) / 100;
    await saveBaseline();
    return {
      ok: true,
      limit: Math.min(hard, actualMs * TOLERANCE),
      base: actualMs,
      rebased: true,
      hard,
    };
  }

  const limit = Math.min(hard, prev * TOLERANCE);
  const ok = actualMs <= limit;

  // 变快就跟着下调基线（但不低于本次值），让阈值始终贴近当前机器，
  // 这样真正的代码退化不会被一个历史高基线掩盖。
  if (ok && actualMs < prev * 0.85) {
    base[key] = Math.round(actualMs * 100) / 100;
    await saveBaseline();
  }

  return { ok, limit, base: prev, rebased: false, hard };
}

export function describeGate(g) {
  const hard = `硬上限 ${g.hard}ms`;
  if (g.base == null) {
    return `${g.rebased ? '本机基线未记录（本次超硬上限）' : '本次无有效测量'}，${hard}`;
  }
  if (g.rebased) return `本机基线已重标为 ${g.base.toFixed(2)}ms，${hard}`;
  return `本机基线 ${g.base.toFixed(2)}ms × ${TOLERANCE} = ${g.limit.toFixed(2)}ms，${hard}`;
}

/** 写盘时间戳，便于判断基线是什么时候标的。 */
export async function stampBaseline() {
  const base = await loadBaseline();
  return base;
}
