# XLSX 模块契约 v0.1

> 纯 Node 标准库 + 浏览器原生 API，不许 npm install。
> 复用已有的 `server/zip.mjs`（unzip/zip），不许另写 ZIP。

## 文件归属

| Agent | 只能创建/修改 |
|---|---|
| A | `server/xlsx-read.mjs`, `test/test-xlsx-read.mjs` |
| B | `server/xlsx-write.mjs`, `test/test-xlsx-write.mjs` |
| C | `web/xlsx-view.mjs`, `web/xlsx.html`, `web/xlsx-app.mjs` |
| E | `server/index.mjs`, `server/mcp.mjs`, `web/index.html`, `web/docx.html` |

已存在、不许改：`core/units.mjs`、`core/font.mjs`、`server/zip.mjs`、`corpus/sample1.xlsx`。

## 数据模型

单元格下标 **0 基**，`cells` 是稀疏表，键为 `"r:c"`。

```js
Workbook = {
  kind: 'xlsx',
  rev: 1,
  meta: { title, author },
  sheets: [ { id, name, index } ],   // id 形如 's0'
  styles: Style[],                    // 下标即 styleId
}

Sheet = {
  id, name, index,
  rowCount, colCount,                 // 已用区域（含 1 行/列余量）
  colWidths: { [col]: px },           // CSS px，96dpi
  rowHeights: { [row]: px },
  merges: [ { r1, c1, r2, c2 } ],
  cells: { "r:c": Cell },
}

Cell = {
  v: string | number | boolean | null, // 显示值（公式已求值则放结果，未求值放 null）
  f: string | null,                    // 公式，不带 '='
  s: number | null,                    // styleId
  t: 'n' | 's' | 'b' | 'e',            // 数字/字符串/布尔/错误
}

Style = {
  font: { family, size /*pt*/, bold, italic, underline, color /*6位hex*/ },
  fill: string | null,                 // 6位 hex
  align: { h: 'left'|'center'|'right', v: 'top'|'middle'|'bottom', wrap: boolean },
  numFmt: string | null,               // 原样保留的 formatCode
}
```

默认列宽 64px、行高 20px；A4 无关，表格是无限网格。

## A：解析

```js
export function readXlsx(buf: Uint8Array): {
  wb: Workbook,
  sheets: Map<string, Sheet>,   // id -> Sheet
  files: Map<string, Uint8Array>,
  xml: Map<string, string>,     // 关键 part 的原文，供回写
}
```

要求：
- 解析 `xl/workbook.xml` + `xl/_rels/workbook.xml.rels` 拿到 sheet 名与对应 part 路径（不要假设 sheet1.xml）。
- `xl/sharedStrings.xml`：`<si>` 可能是 `<t>` 或 `<r><t>` 组合，要拼起来。
- `xl/styles.xml`：至少解析 `numFmts`、`fonts`、`fills`、`cellXfs`；把 cellXfs 的 `fontId/fillId/numFmtId/alignment` 合成 `Style`。内置 numFmtId（0,2,14…）给个最小映射，未知就存 `null`。
- `xl/worksheets/sheetN.xml`：`<c r="A1" t="s"><v>0</v></c>`、`<f>` 公式、`<is>` 内联字符串、合并单元格 `<mergeCells>`、`<cols>` 列宽、`<row ht>` 行高。
- `t="s"` 的值是 sharedStrings 下标；`t="inlineStr"` 取 `<is>`；`t="b"` 转布尔；`t="e"` 留字符串。
- **公式求值**：至少支持 `SUM/AVERAGE/MIN/MAX/COUNT/COUNTA/COUNTBLANK/COUNTIF/SUMIF` 和 `+ - * /` 的单元格引用与区域，用于显示；布尔字面量与 `t="d"` ISO 日期按 Excel 语义；不要求完整 Excel 语义。求不出来就 `v=null`，`f` 保留。
- 列宽：`<col width="12.5">` 是字符宽，转 px 用 `Math.round(w * 7 + 5)`。
- 行高：`<row ht="30">` 是 pt，转 px `ht * 96 / 72`。
- 合并单元格：被合并覆盖的非左上角格子从 `cells` 里删掉（渲染层只画左上角）。

## B：回写

```js
export function writeXlsx(orig, wb, sheets): Uint8Array
```

要求（**这是验收重点**）：
- 只重写被改动的 sheet part，其余 zip 条目**原字节透传**（`styles.xml`、`sharedStrings.xml`、theme 都不许动）。
- 重写 sheet 时**不要用 sharedStrings**，一律写 `t="inlineStr"` + `<is><t>`，避免维护 SST；样式沿用原 `s` 索引。
- 保留：合并单元格、列宽 `<cols>`、行高 `<row ht>`、`dimension` 可以重算。
- 未改动任何单元格时，输出必须与原文件**逐条目字节一致**。
- `<c>` 必须按行列排序输出，`r` 属性用 `A1` 记法。

## C：表格界面

页面 `/xlsx`，进入后加载 `corpus/sample1.xlsx`。

- Canvas 画网格：行头（1,2,3…）、列头（A,B,C…）、冻结头部；表头 28px 高/56px 宽。
- 单元格：背景色、边框、文字（粗体/颜色/字号）、数字按 `numFmt` 简化显示（千分位、百分比一位小数）。
- 合并单元格画成一整块。
- **选择**：单击选中单元格，拖拽选区域，方向键移动，Tab 右移。
- **编辑**：双击或直接打字进入编辑，输入框浮在单元格上；Enter 提交并下移，Esc 取消。
- **公式栏**：顶部显示/编辑当前单元格的 `f` 或 `v`。
- 保存按钮 → `POST /api/xlsx/save`，body `{ wb, sheets }`。
- 缩放 80/100/120%。

## E：路由与 MCP

路由：
- `GET /` → `web/index.html`（三个入口卡片：文档 / 表格 / PDF）
- `GET /docx` → `web/docx.html`（现有 docx 编辑器，文件已从 index.html 改名）
- `GET /xlsx` → `web/xlsx.html`
- `GET /pdf` → `web/pdf.html`
- 静态资源继续按 `/app.mjs`、`/core/*.mjs`、`/vendor/*` 映射。
- `GET /api/xlsx` → `{ wb, sheets: {id: Sheet} }`
- `POST /api/xlsx/save` → 写 `corpus/out.xlsx`；写合并区非锚点格（值与当前模型不同）返回 `INVALID_ARGUMENT` + `cell` / `mergedRange` / `anchor`，不静默丢弃

MCP 新工具（与 docx 那批并列）。契约 v0.2（2026-12-06），完整说明见 `docs/MCP.md`：

- `xlsx_open(path)` → `{ sheetCount, names, rows, cols, path, outPath, serverRev, openNonce, lastSaveAt }`
- `xlsx_sheets()` → `{ path, outPath, sheets: [{ id, name, rowCount, colCount }] }`
- `xlsx_read(sheet?, range?)` → `{ path, outPath, sheet, range, cells: [[...]], formulas?, truncated }`（range 如 `"A1:D20"`）
  - 跨表公式会求值；求不出的保留原缓存并标 `formulaOnly: true`
  - `formulas[]` 只收 `formulaOnly` 的格和没有缓存值、只能返回 `=公式` 文本的格；错误值不进 `formulas[]`
  - `#DIV/0!` 等错误值正常出现在 `cells` 里
  - 单次输出超过 256KB 从尾部砍行/列并标 `truncated: true`
- `xlsx_search(sheet?, q, caseSensitive?)` → `{ path, outPath, hits: [{ sheet, cell, text }], total, returned, truncated }`
  - 默认不区分大小写，`total` 是截断前的真实命中数
- `xlsx_write(sheet, cell, value, rawValue?, baseRev?, openNonce?)` → `{ sheet, cell, value, formula, saved, path, sourcePath, outPath, rev, bytes }`，写入并保存到 `corpus/out.xlsx`
  - `path`/`sourcePath` 是打开的源文件，`outPath` 才是落盘目标
  - `value` 以 `=` 开头且命中 `cmd|` / `DDE(` / `HYPERLINK(`（不区分大小写）时，默认拒绝（`INVALID_ARGUMENT`，400），不写入内存也不落盘；确需写入传 `rawValue: true` 强制按公式写入，默认 `false`。普通公式（如 `=SUM(B1:B3)`）不受影响
  - 写入的普通文本和公式文本都会剥 XML 1.0 非法 C0 控制字符（与落盘 `escapeXml` 同一规则），内存与落盘一致；零宽字符只用于注入判定、不清洗，详见 `docs/MCP.md`
  - 传 `baseRev` 必须同时传 `openNonce`，且 `baseRev` 只接受 number；否则 `INVALID_ARGUMENT`
  - 错误码（MCP 与 HTTP 同一套）：`INVALID_ARGUMENT`(400) / `NOT_FOUND`(404，文件或对象不存在) / `FORBIDDEN`(403，路径越界) / `CONFLICT`(409) / `SAVE_BUSY`(409，保存锁超时) / `PAYLOAD_TOO_LARGE`(413) / `RANGE_OUT_OF_BOUNDS`(400) / `EXCEL_MERGE_LIMIT`(400，合并区超上限) / `PROXY_UNAVAILABLE`（stdio 代理不可用且本地未打开） / `PROXY_TIMEOUT`（stdio 代理超时，不退回本地以免双写） / `TOOL_ERROR`(500，兜底；不要做稳定分支)；PDF 专有 `PDF_ENCRYPTED`(HTTP 422) 见 `CONTRACT-PDF.md`

## 验收

1. `node test/test-xlsx-read.mjs`：sheet 名、合并区、SUM 结果、样式 id、列宽。
2. `node test/test-xlsx-write.mjs`：不改 → 逐条目字节一致；改一个格 → 其他条目字节一致，改的格子读回来是新值。
3. `node test/e2e-xlsx.mjs`：打开 `/xlsx`，网格渲染、点选、双击编辑、输入、保存。
