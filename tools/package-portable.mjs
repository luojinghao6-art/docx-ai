#!/usr/bin/env node
// tools/package-portable.mjs — 生成 Windows 便携包
//   dist/docx-ai/            解压即用的目录（自带 node.exe）
//   dist/docx-ai-portable.zip 分发包
//
// 用法：node tools/package-portable.mjs [--no-zip]
import { existsSync, mkdirSync, rmSync, copyFileSync, writeFileSync, readFileSync, readdirSync, statSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { zip } from '../server/zip.mjs';

const HERE = dirname(fileURLToPath(import.meta.url));
const ROOT = resolve(HERE, '..');
const DIST = join(ROOT, 'dist');
const OUT = join(DIST, 'docx-ai');
const APP = join(OUT, 'app');

const COPY_FILES = ['package.json'];
const COPY_DIRS = ['server', 'web', 'core', 'vendor'];
const SAMPLE_FILES = ['sample1.docx', 'sample1.xlsx', 'sample1.pdf', 'sample-list.docx'];
// 便携包用户看不到仓库，把 README 和完整使用说明一起带进去。
const DOC_COPIES = [
  ['README.md', 'README.md'],
  ['docs/USER-GUIDE.md', 'docs/USER-GUIDE.md'],
];

function log(msg) { console.log(`[package] ${msg}`); }

function resetDir(dir) {
  if (existsSync(dir)) rmSync(dir, { recursive: true, force: true });
  mkdirSync(dir, { recursive: true });
}

/** 递归收集文件，返回 [绝对路径, 相对路径][] */
function walk(dir, prefix = '') {
  const out = [];
  for (const name of readdirSync(dir)) {
    const abs = join(dir, name);
    const rel = prefix ? `${prefix}/${name}` : name;
    const st = statSync(abs);
    if (st.isDirectory()) out.push(...walk(abs, rel));
    else out.push([abs, rel]);
  }
  return out;
}

function copyTree(srcDir, dstDir, relPrefix) {
  const entries = [];
  const stack = [[srcDir, relPrefix]];
  while (stack.length) {
    const [dir, prefix] = stack.pop();
    for (const name of readdirSync(dir)) {
      const abs = join(dir, name);
      const rel = `${prefix}/${name}`;
      const st = statSync(abs);
      if (st.isDirectory()) stack.push([abs, rel]);
      else entries.push([abs, rel]);
      }
    }
  for (const [abs, rel] of entries) {
    const dst = join(dstDir, rel.slice(relPrefix.length + 1));
    mkdirSync(dirname(dst), { recursive: true });
    copyFileSync(abs, dst);
  }
}

function main() {
  const nodeExe = process.execPath;
  log(`node: ${nodeExe}`);
  resetDir(OUT);
  mkdirSync(APP, { recursive: true });
  mkdirSync(join(APP, 'corpus'), { recursive: true });

  copyFileSync(nodeExe, join(OUT, 'node.exe'));

  for (const f of COPY_FILES) copyFileSync(join(ROOT, f), join(APP, f));
  for (const d of COPY_DIRS) copyTree(join(ROOT, d), join(APP, d), d);

  for (const s of SAMPLE_FILES) {
    const src = join(ROOT, 'corpus', s);
    if (existsSync(src)) copyFileSync(src, join(APP, 'corpus', s));
  }

  for (const [srcRel, dstRel] of DOC_COPIES) {
    const src = join(ROOT, srcRel);
    if (!existsSync(src)) continue;
    const dst = join(OUT, dstRel);
    mkdirSync(dirname(dst), { recursive: true });
    copyFileSync(src, dst);
  }

  const quick = [
    'docx-ai 便携版',
    '',
    '1. 双击 start.bat 启动',
    '2. 浏览器打开 http://127.0.0.1:7788/',
    '   （通常会自动打开；端口被占用会自动往后找）',
    '3. 停止：关闭命令行窗口',
    '',
    '文件都在 app\\corpus\\ 下，不会上传到任何地方。',
    '完整说明见 docs\\USER-GUIDE.md',
    '',
  ].join('\r\n');
  writeFileSync(join(OUT, '使用说明.txt'), '\ufeff' + quick, 'utf8');

  // start.bat 必须 UTF-8 + CRLF，cmd 对 LF 解析会错位
  const bat = [
    '@echo off',
    'chcp 65001 >nul',
    'setlocal',
    'cd /d "%~dp0"',
    'if exist "%~dp0node.exe" (',
    '  "%~dp0node.exe" "%~dp0app\\server\\index.mjs"',
    ') else (',
    '  node "%~dp0app\\server\\index.mjs"',
    ')',
    'pause',
    '',
  ].join('\r\n');
  writeFileSync(join(OUT, 'start.bat'), bat, 'utf8');

  const sh = [
    '#!/bin/sh',
    'cd "$(dirname "$0")" || exit 1',
    'if [ -x ./node ]; then exec ./node app/server/index.mjs; fi',
    'exec node app/server/index.mjs',
    '',
  ].join('\n');
  writeFileSync(join(OUT, 'start.sh'), sh, 'utf8');

  // 打包
  let zipBytes = 0;
  if (!process.argv.includes('--no-zip')) {
    const files = new Map();
    for (const [abs, rel] of walk(OUT)) files.set(rel, new Uint8Array(readFileSync(abs)));
    const buf = zip(files);
    writeFileSync(join(DIST, 'docx-ai-portable.zip'), buf);
    zipBytes = buf.byteLength;
    log(`zip: ${(zipBytes / 1024 / 1024).toFixed(1)} MB`);
  }

  log(`dir: ${OUT}`);
  log('done');
}

main();
