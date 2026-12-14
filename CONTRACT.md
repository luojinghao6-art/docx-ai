# docx-ai 模块契约 v0.1

> 六个 agent 并行开发，**这份文件是唯一的接口约定**。不按这里写，拼不起来。
> 纯 Node 标准库 + 浏览器原生 API，**不许 npm install 任何包**。

## 目录与归属（谁只能改哪些文件）

| Agent | 只能创建/修改 |
|---|---|
| 1 | `server/zip.mjs`, `server/docx-read.mjs`, `test/test-read.mjs` |
| 2 | `server/docx-write.mjs`, `test/roundtrip.mjs` |
| 3 | `web/layout.mjs`, `test/test-layout.mjs` |
| 4 | `web/render.mjs` |
| 5 | `web/editor.mjs`, `test/test-editor.mjs` |
| 6 | `server/index.mjs`, `server/mcp.mjs`, `web/index.html`, `web/app.mjs` |

**已经存在、不许改**：`package.json`、`core/model.mjs`、`core/units.mjs`、`core/font.mjs`、`corpus/gen_sample.py`、`corpus/sample1.docx`。
共享需求用 import，不要复制常量。

## 文档模型（`core/model.mjs` 定义，服务端解析产出）

几何单位一律 **twip**（1pt = 20twip），字号 `size` 单位 **半磅**（21 = 10.5pt）。

```js
Doc = {
  docId: string, rev: number,
  meta: { title, author },
  styles: { [styleId]: ParaStyle },
  sections: [ Section ]
}
Section = {
  pageW: number, pageH: number,          // twip, A4 = 11906 x 16838
  margins: { top, right, bottom, left },  // twip
  header: null, footer: null,
  blocks: [ Block ]
}
Block =
  | { id, type:'para', pStyle|null, align|null, indentLeft|null, indentFirst|null, numId|null, ilvl, runs:Run[] }
  | { id, type:'table', rows: Cell[][] }          // Cell = { blocks: Block[] }
  | { id, type:'image', relId, width, height }    // width/height 单位 EMU

Run = { id, text, font|null, size|null, bold, italic, underline, color|null, styleId|null }
```
`Run` 里的 `font/size/color` 是**已解析**的最终值（解析器负责合并 docDefaults→样式→直接格式），
`null` 表示"跟段落样式走"。`bold/italic/underline` 恒为布尔。

`styles[styleId]` 是 `ParaStyle`：
```js
{ font, size, bold, italic, underline, color, align,
  spaceBefore, spaceAfter,   // twip
  lineRule: 'auto'|'exact'|'atLeast', lineValue,  // auto 时 240 = 单倍
  indentLeft, indentRight, indentFirst }
```

## 模块 1：ZIP 与 docx 解析

### `server/zip.mjs`
```js
export function unzip(buf: Uint8Array): Map<string, Uint8Array>
export function zip(files: Map<string, Uint8Array>): Uint8Array
```
- 必须支持 method 8(deflate) 和 method 0(stored)，中央目录解析，ZIP64 可以不支持但遇到要报错。
- 用 `node:zlib` 的 `inflateRawSync` / `deflateRawSync`。
- `zip()` 输出必须能被 `unzip()` 读回，且能被 Python `zipfile` 打开。

### `server/docx-read.mjs`
```js
export function readDocx(buf: Uint8Array): {
  doc: Doc,
  docXml: string,                       // word/document.xml 解码后的原文
  blockRanges: Map<string, [number, number]>,  // blockId -> docXml 中 <w:p>/<w:tbl> 的 [start,end) 字符下标
  files: Map<string, Uint8Array>,       // 原始 zip 条目，原字节
  bodyEnd: number                       // </w:body> 前 <w:sectPr> 的起始下标（无则 = </w:body> 起始）
}
```
要求：
- 只解析 `word/document.xml`、`word/styles.xml`、`word/_rels/document.xml.rels`。
- 段落识别：`<w:p>` / `<w:p ...>` 到匹配的 `</w:p>`，**必须处理 `w:tbl` 内部嵌套的 `w:p`**，嵌套段落的 id 用 `parentBlockId:idx`。
- 顶层 `w:tbl` 解析成 `type:'table'`，单元格里的段落递归。
- `w:sectPr` 在 body 末尾时，`pageW/pageH/margins` 取自它；否则用默认 A4。
- 文本：`<w:t>` 拼接；`<w:tab/>` 转 `\t`；`<w:br/>` 转 `\n`。
- 格式继承必须做：`docDefaults` → `styles.xml` 的 `basedOn` 链 → `pPr/rPr` → `w:rPr`。至少支持 b/i/u/sz/color/rFonts(`w:eastAsia` 优先)。
- `blockRanges` 必须精确，模块 2 靠它做字节级补丁。

## 模块 2：docx 回写

### `server/docx-write.mjs`
```js
export function writeDocx(orig, doc): Uint8Array
// orig = readDocx() 的返回值；doc = 可能被编辑过的 Doc
export function serializeBlock(block, styles): string  // 生成 <w:p>…</w:p> 或 <w:tbl>…</w:tbl>
```
规则：
- 按 `block.id` 和 `orig.blockRanges` 对比：**没变就原样保留**（绝不重新序列化）。
- 变了的块：用它自己的 `[start,end)` 替换成 `serializeBlock` 的新 XML。
- 新增块（id 不在 blockRanges）：插到其前一个已存在块的 end 之后；没有前驱插到 body 开头。
- 删除块：从 `blockRanges` 里删掉那段。
- 所有替换**必须从后往前做**，否则下标全乱。
- 其余 zip 条目原字节透传，`[Content_Types].xml` 和 rels 不动。
- 硬性验收：打开 → 不改 → 保存 → **逐条目字节相同**（zip 时间戳除外）。

## 模块 3：布局引擎（浏览器侧，但必须能在 node 里用假 measure 跑）

### `web/layout.mjs`
```js
export function layoutDocument(doc, opts): LayoutResult
// opts = { measure(text, fontSpec) -> number,   // 返回 CSS px 宽度
//          pageW?, pageH?,                      // px，覆盖模型里的值
//          letterSpacing? }
```
```js
LayoutResult = {
  pages: [ Page ],
  blockMap: { [blockId]: { pageIndex, x, y, w, h } }
}
Page = { index, w, h, items: [ Item ] }   // 全部 CSS px，左上角原点
```
```js
Item =
  | { kind:'text', x, y, w, h, baseline, text, fontSpec, color, underline,
      blockId, runIndex, charStart, charEnd }
  | { kind:'rect', x, y, w, h, strokeWidth, stroke, fill, blockId }
  | { kind:'image', x, y, w, h, relId, blockId }
```
`fontSpec = { family, size, bold, italic }`，`size` 是 **CSS px**（字号转换在布局层做：`size/2 * 96/72`）。
要求：
- 断行：中文逐字可断，西文按空格/连字符断，**行首禁则** `，。、；：？！）】」』》〉”’…`，**行尾禁则** `（【「『《〈“‘`。
- 行高：`lineRule==='auto'` 时 `lineValue/240 * 字号 * 1.2`；`exact` 直接取值；`atLeast` 取 max。
- 段落 `spaceBefore/spaceAfter`、`indentLeft/indentFirst` 生效。
- 分页：行放不下就换页；表格整行尽量不拆。
- 表格：按 `tblGrid` 或等分算列宽，单元格内段落递归布局，画边框 rect。
- 图片：按 EMU 转 px 占位 + rect。
- 必须导出 `measureText` 的默认实现包装，方便 node 用假函数测试。

## 模块 4：Canvas 渲染器

### `web/render.mjs`
```js
export function renderPage(ctx, page, opts): void
// opts = { zoom:number, dpr:number, showGrid?:boolean }
export function renderAll(canvas, layoutResult, opts): void
```
- 按 page.items 顺序绘制，`text` 用 `ctx.font = fontSpecToCss(item.fontSpec)`，基线下沉 `baseline`。
- 下划线、颜色、粗斜体都要对。
- 表格 rect 画边框和填充。
- 支持 zoom（`ctx.scale`）和 devicePixelRatio。
- 分页之间留间距并画页边界阴影。

## 模块 5：编辑内核

### `web/editor.mjs`
```js
export class Editor {
  constructor({ canvas, layout, doc, onChange })
  // doc: Doc, layout: LayoutResult
  hitTest(clientX, clientY): { blockId, runIndex, charIndex } | null
  insertText(text), deleteBackward(), deleteForward()
  moveCaret(dir), setCaret(blockId, runIndex, charIndex)
  getSelection(): { anchor, focus } | null
  undo(), redo()
  serialize(): Doc          // 返回改过的 doc
  relayout()                // 内容变了重新排版并重绘
}
```
要求：
- 用一个**隐藏 textarea** 接输入法和键盘，`compositionstart/update/end` 期间把预编辑串画在光标处，不写模型；`compositionend` 才提交。
- 光标闪烁用单独 overlay canvas 或 requestAnimationFrame 重绘。
- 撤销栈存"操作 + 逆操作"，至少支持输入字符 / 删除 / 拆分段落。
- 点击定位：命中 text item → 用 `measure` 二分找字符。
- `onChange(doc)` 在每次模型变更后调用。

## 模块 6：HTTP 服务 + MCP

### `server/index.mjs`
- `GET /` → `web/index.html`；静态文件从 `web/` 目录读，注意 MIME。
- `GET /api/doc` → `{ doc, layoutInput }`（读 `corpus/sample1.docx`，走 docx-read）
- `POST /api/save` body = `{ doc }` → 走 docx-write 写 `corpus/out.docx`，返回 `{ ok, bytes }`
- `GET /api/health` → `{ ok:true }`
- 端口 7788，`node server/index.mjs` 直接起。

### `server/mcp.mjs`（stdio JSON-RPC，MCP 2024-11-05 兼容即可）

契约 v0.2（2026-12-06）。完整参数与示例见 `docs/MCP.md`，破坏性变更见 `CHANGELOG.md`。

- `doc_open(path)` → `{ docId, rev, serverRev, openNonce, pages, blocks, words, path, outPath }`
- `doc_outline()` → `{ docId, path, outPath, rev, outline: [{ blockId, level, text }] }`
- `doc_read(blockIds?, limit?)` → `{ docId, path, outPath, rev, blocks, total, returned, truncated, notFound? }`
  - `limit` 必须是 ≥0 的整数，`null`/字符串/浮点/负数 → `INVALID_ARGUMENT`；`0` 返回 0 块
  - 不传 `blockIds` 时省略 `limit` 默认 20；传 `blockIds` 时省略 `limit` 返回全部
  - `blockIds` 去重保序，未知 id 进 `notFound`，不算 `truncated`
  - 编号段落带 `numId/ilvl/numFmt/lvlText/numberingText`
- `doc_search(q, caseSensitive?)` → `{ docId, path, outPath, rev, hits: [{ blockId, runIndex, charIndex, snippet }], total, returned, truncated }`
  - `q` 必须是字符串，否则 `INVALID_ARGUMENT`；`q: ""` 是合法空查询
- `doc_replace_text(find, replace, limit=10, baseRev?, openNonce?)` → 走模型变更 + 写回 `corpus/out.docx`
- `doc_insert_paragraph(afterBlockId, text, styleId?, baseRev?, openNonce?)` → 写回 `corpus/out.docx`
- 写工具传 `baseRev` 时必须同时传 `openNonce`，只传 `baseRev` 直接 `INVALID_ARGUMENT`；`baseRev` 只接受 number
- 写工具返回的 `path`/`sourcePath` 都指打开的源文件，`outPath` 才是落盘目标（docx `out.docx`，xlsx `out.xlsx`）；成功还返回新 `rev`、`docId`
- 错误统一带稳定 `code`：`NOT_FOUND`(404) / `INVALID_ARGUMENT`(400) / `CONFLICT`(409) / `FORBIDDEN`(403) / `PROXY_UNAVAILABLE`（stdio 代理不可用且本地未打开） / `PROXY_TIMEOUT`（stdio 代理超时，不退回本地以免双写） / `PAYLOAD_TOO_LARGE`(413) / `RANGE_OUT_OF_BOUNDS`(400) / `PDF_ENCRYPTED`（PDF 需密码） / `SAVE_BUSY`(409，跨进程保存锁超时) / `EXCEL_MERGE_LIMIT`(400，xlsx 合并区超上限) / `TOOL_ERROR`(500，兜底；不要做稳定分支)

必须实现 `initialize` / `tools/list` / `tools/call`，内容按 MCP 的 `content:[{type:'text',text}]` 返回。

## 共享：`core/font.mjs`
```js
export function fontSpecToCss({ family, size, bold, italic }): string
export function stripFontQuotes(name): string
```
`size` 是 CSS px。

## 验收（我最后会跑）
1. `node test/roundtrip.mjs` → 不改保存，字节一致。
2. `node test/test-read.mjs` → 打印解析出的块数和文本。
3. `node server/index.mjs` → 浏览器打开 localhost:7788 能看到 A4 页面、中文、表格，能点进去打字。
4. MCP：`doc_outline` 返回 `{ docId, path, rev, outline }`，其中 `outline` 有三个标题。
