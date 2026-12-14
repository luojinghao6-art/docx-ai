# PDF 模块契约 v0.1

> 复用已 vendor 的 pdf.js：`vendor/pdfjs/legacy/build/pdf.mjs`（Node 用）、
> `vendor/pdfjs/build/pdf.min.mjs` + `build/pdf.worker.min.mjs`（浏览器用）、
> `standard_fonts/`、`cmaps/` 已在 `vendor/pdfjs/` 下。

## 文件归属

| Agent | 只能创建/修改 |
|---|---|
| D | `server/pdf-read.mjs`, `web/pdf.html`, `web/pdf-app.mjs`, `test/test-pdf.mjs` |
| E | `server/index.mjs`, `server/mcp.mjs`, `web/index.html` |

## Node 端：`server/pdf-read.mjs`

```js
export async function readPdf(buf: Uint8Array): Promise<{
  pages: [ { index, width, height, text, lines: [ { text, x, y, size } ], charCount, hasText } ],
  meta: { title, author, pageCount, encrypted }
}>
export async function extractText(buf)   // -> string，按页用 \f 分隔；加密 PDF 抛 PDF_ENCRYPTED
```

要求：
- 用 `vendor/pdfjs/legacy/build/pdf.mjs`，`getDocument` 时传：
  `standardFontDataUrl`、`cMapUrl`（指向 `vendor/pdfjs/standard_fonts/`、`vendor/pdfjs/cmaps/`，`cMapPacked:true`），
  `isEvalSupported:false`、`useSystemFonts:false`、`disableFontFace:true`。
- **每次调用后必须 `doc.destroy()` 并 `process.exit` 不要写在库里**；库只导出函数。
- 文本要按坐标重建阅读顺序：先按 `transform[5]`（y）降序聚类成行（阈值 2），行内按 x 升序拼。
- 加密 PDF：`getDocument` 抛 `PasswordException` 时，`readPdf` 返回占位文档 `{ pages, meta: { title: null, author: null, pageCount: 0, encrypted: true } }`（访问任意页的 `text` 抛 `PDF_ENCRYPTED`）；`extractText` 直接抛 `PDF_ENCRYPTED`。
- 页宽高用 `page.getViewport({scale:1})` 的 width/height。

## 浏览器端

`/pdf` 页面：
- 用 `vendor/pdfjs/build/pdf.min.mjs`，`GlobalWorkerOptions.workerSrc='/vendor/pdfjs/build/pdf.worker.min.mjs'`。
- `standardFontDataUrl: '/vendor/pdfjs/standard_fonts/'`、`cMapUrl: '/vendor/pdfjs/cmaps/'`、`cMapPacked: true`。
- 容器里纵向渲染所有页到 canvas，宽度自适应（默认 fit 100%，可选 80/100/120%）。
- 顶部工具条：页码「第 n / N 页」、上一页/下一页（滚动定位）、缩放、下载。
- **文本层可选**：先只做 canvas 渲染，不做可选中文本层（v1 边界）。
- 页面要能加载 `/api/pdf/file`（返回 sample1.pdf 的字节）。

## E：路由与 MCP

- `GET /pdf` → `web/pdf.html`
- `GET /api/pdf/file` → `corpus/sample1.pdf` 的 `application/pdf`
- `GET /api/pdf/info` → `{ pageCount, pages:[{index,width,height,chars}] }`
- `GET /api/pdf/text?page=n` → `{ page, text }`（0 基）

MCP 工具（契约 v0.2，2026-12-06，完整说明见 `docs/MCP.md`）：

- `pdf_open(path)` → `{ pageCount, encrypted, title, path, name, textChars, pagesWithText, emptyPages, scanned }`
- `pdf_text(page)` → `{ path, pageCount, page, text, charCount, hasText }`
  - `hasText: false` 表示该页是纯图片/扫描页，不是「真的没字」；页号越界返回 `INVALID_ARGUMENT`
- `pdf_search(q, caseSensitive?)` → `{ path, pageCount, hits: [{ page, snippet }], total, returned, truncated }`
  - 默认不区分大小写，`total` 是截断前的真实命中数
- `pdf_outline()` → `[{ title, depth, page }]`，`page` 为 0 基页号（解析不到为 `null`）；无书签返回 `[]`；出错返回 `{ error }`
- 加密 PDF（以当前代码为准）：`pdf_open` 返回 `encrypted: true`、`pageCount: 0`、`pagesWithText: 0`、`emptyPages: []`、`scanned: false`；`pdf_text` / `pdf_search` / `pdf_outline` 均返回 `code='PDF_ENCRYPTED'` 的同一中文错误（HTTP 路径状态码 422）；未加密且无书签的 PDF，`pdf_outline` 返回 `[]`。
- 其余错误码与 `CONTRACT.md` 的 MCP 错误码表一致（`NOT_FOUND`(404) / `INVALID_ARGUMENT`(400) / `CONFLICT`(409) / `FORBIDDEN`(403) / `PAYLOAD_TOO_LARGE`(413) / `SAVE_BUSY`(409) / `PROXY_UNAVAILABLE` / `PROXY_TIMEOUT` / `TOOL_ERROR`(500，兜底)）；PDF 专有 `PDF_ENCRYPTED`。

## 验收

1. `node test/test-pdf.mjs`：页数=2、第 1 页文本含「季度经营分析报告」、第 2 页含「第二章 方法说明」。
2. `node test/e2e-pdf.mjs`：打开 `/pdf`，两页 canvas 渲染出来（canvas 宽高 > 0），页码显示 `2`。
