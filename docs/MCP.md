# MCP 接口

`server/mcp.mjs` 同时是 MCP stdio 服务和进程内文档状态。HTTP 服务（`server/index.mjs`）通过 `POST /api/mcp` 调同一套工具，所以下面两种调用方式改的是同一份内存文档。

服务先跑起来：

```bash
node server/index.mjs          # HTTP，默认 127.0.0.1:7788
node server/mcp.mjs            # 或者只跑 MCP stdio（由 Claude Code 拉起）
```

## 返回结构总则

- **读工具带身份字段**：`doc_*` 返回 `docId`、`path`、`outPath`、`rev`；`xlsx_*` 返回 `path`、`outPath`；`pdf_*` 返回 `path`。调用方先核对身份再引用内容。
- **搜索结果统一信封**：`hits` + `total` + `returned` + `truncated`。`total` 是截断前的真实命中数，`returned` 是本次真正返回的条数，命中上限 200。
- **搜索默认不区分大小写**，传 `caseSensitive: true` 才区分；`q` 必须是字符串，否则返回 `INVALID_ARGUMENT`（`q: ""` 是合法空查询）。
- **错误统一带稳定 `code`**，见文末「错误码」。
- **写工具固定落盘**：docx 写 `corpus/out.docx`，xlsx 写 `corpus/out.xlsx`；返回里用 `outPath` 明示。

## 代理与本地降级（degraded）

stdio 的 `mcp.mjs` 默认把工具调用代理到本机 HTTP 服务（`DOCX_AI_BASE`，默认 `http://127.0.0.1:7788`），这样 AI 和浏览器共享同一份内存文档。以下两种情况会回退到 MCP 进程内的本地 store：

- 连不上 HTTP 服务（例如没起 `node server/index.mjs`）；
- HTTP 服务没有 `/api/mcp`（404）。

回退后读写仍可用，写工具照常落盘 `corpus/out.docx` / `corpus/out.xlsx`，但文档只在这个 MCP 进程/会话里，浏览器和 HTTP 进程看不到，也不与它们共享 rev/openNonce。成功返回**对象**的结果会多一个 `degraded: true`（读、写、open 都一样）；返回数组的结果（如 `pdf_outline` 的书签数组）不带这个字段。调用方可据此提示「本次修改不在浏览器里」。

本地从未 `doc_open` / `xlsx_open` / `pdf_open` 过对应文档时，降级不会偷偷加载 sample1 冒充目标，而是返回 `PROXY_UNAVAILABLE`，文案要求先 open 或启动 HTTP 服务；这个错误信封只有 `error` / `code`，不带 `degraded`。

代理调用本身超时（默认 15s，且大于保存锁等待上限）时**不降级**，直接返回 `PROXY_TIMEOUT`：服务端可能仍在等锁/落盘，此时退回本地再写一次会双写。

`DOCX_AI_PROXY=0` 可强制本地模式（不发代理请求，也不带 `degraded`），只适合离线脚本；正常接入别开，否则和浏览器是两份文档。

## 15 个工具

| 工具 | 参数 | 返回 |
|---|---|---|
| `doc_open` | `path?` | `{ docId, rev, serverRev, openNonce, pages, blocks, words, path, outPath, lastSaveAt }`；默认 `corpus/sample1.docx`，替换当前内存文档 |
| `doc_outline` | — | `{ docId, path, outPath, rev, outline: [{ blockId, level, text }] }` |
| `doc_read` | `blockIds?: string[]`, `limit?: number` | `{ docId, path, outPath, rev, blocks, total, returned, truncated, notFound? }` |
| `doc_search` | `q`（必填）, `caseSensitive?` | `{ docId, path, outPath, rev, hits: [{ blockId, runIndex, charIndex, snippet }], total, returned, truncated }` |
| `doc_replace_text` | `find`, `replace`（必填）, `limit?`, `baseRev?`, `openNonce?` | `{ replaced, saved, docId, path, sourcePath, outPath, rev, bytes? }`，并落盘 |
| `doc_insert_paragraph` | `afterBlockId`, `text`（必填）, `styleId?`, `baseRev?`, `openNonce?` | `{ blockId, saved, docId, path, sourcePath, outPath, rev, bytes }`，并落盘 |
| `xlsx_open` | `path?` | `{ sheetCount, names, rows, cols, path, outPath, serverRev, openNonce, lastSaveAt }`；默认 `corpus/sample1.xlsx` |
| `xlsx_sheets` | — | `{ path, outPath, sheets: [{ id, name, rowCount, colCount }] }` |
| `xlsx_read` | `sheet?`, `range?` | `{ path, outPath, sheet, range, cells: [[...]], formulas?, truncated }` |
| `xlsx_search` | `sheet?`, `q`（必填）, `caseSensitive?` | `{ path, outPath, hits: [{ sheet, cell, text }], total, returned, truncated }` |
| `xlsx_write` | `sheet`, `cell`, `value`（必填）, `rawValue?`, `baseRev?`, `openNonce?` | `{ sheet, cell, value, formula, saved, path, sourcePath, outPath, rev, bytes }`，并落盘 |
| `pdf_open` | `path?` | `{ pageCount, encrypted, title, path, name, textChars, pagesWithText, emptyPages, scanned }` |
| `pdf_text` | `page?`（0 基，默认 0） | `{ path, pageCount, page, text, charCount, hasText }` |
| `pdf_search` | `q`（必填）, `caseSensitive?` | `{ path, pageCount, hits: [{ page, snippet }], total, returned, truncated }` |
| `pdf_outline` | — | `[{ title, depth, page }]`；没有书签返回 `[]`，出错返回 `{ error }` |

路径参数支持相对路径，按项目根目录解析；只允许项目根和 `DOCXAI_ALLOW_DIRS` 白名单目录，越界返回 `FORBIDDEN`。

## doc_read 的 limit 规则

`limit` 必须是 **≥0 的整数**；`null`、字符串、浮点数、负数一律返回 `INVALID_ARGUMENT`。

| 调用方式 | 省略 `limit` | 传 `limit` |
|---|---|---|
| 普通模式（不传 `blockIds`） | 默认 20 块 | 返回前 `limit` 块 |
| `blockIds` 模式 | 返回全部请求块 | 返回前 `limit` 块，`truncated` 表示被砍 |

- `limit: 0` 合法，返回 0 块，`truncated: false`。
- `blockIds` 去重保序；未知 id 进 `notFound`，不算 `truncated`。
- 单块文本超过 4000 字符会截断，并在该块上标 `truncated: true`。
- 编号段落额外带 `numId` / `ilvl` / `numFmt` / `lvlText` / `numberingText`。
- docx 公式是 inline atom，`doc_read` 只能看到占位，相关块标 `formulaOnly: true`。

## 写工具的并发闸

`doc_replace_text`、`doc_insert_paragraph`、`xlsx_write` 可选传：

- `baseRev`：期望的当前 `rev`，**只接受 number**（字符串、NaN、Infinity 等返回 `INVALID_ARGUMENT`）。对不上返回 `CONFLICT`（409），响应带 `reason: "conflict"` 和 `currentRev`。
- `openNonce`：打开时拿到的 `openNonce`。对不上返回 `CONFLICT`（409），`reason: "document-changed"`。

**传 `baseRev` 必须同时传 `openNonce`，只传 `baseRev` 直接返回 `INVALID_ARGUMENT`**；两者都不传则保持旧行为。两个参数都对上才允许写。

`CONFLICT` 的 `error` 是中文提示；`code`、`reason`、`currentRev` 字段和取值不变。docx 和 xlsx 用同一套文案，只有称谓不同：

| reason | 触发条件 | docx 写工具 `error` | xlsx 写工具 `error` |
|---|---|---|---|
| `document-changed` | `openNonce` 对不上（打开后文件已被替换） | `文档已被其他窗口替换（本窗口打开后文件已被换掉），请重新打开后再写` | `工作簿已被其他窗口替换（本窗口打开后文件已被换掉），请重新打开后再写` |
| `conflict` | `baseRev` 与当前 rev 不一致 | `文档已被其他窗口修改，请重新打开后再写` | `工作簿已被其他窗口修改，请重新打开后再写` |

两种 `conflict` 都带 `currentRev`。xlsx 的 `POST /api/xlsx/save`（`body.wb` 模式）另有两个 409：提交的 sheet 不属于当前工作簿（`reason: "document-changed"`，`工作簿不匹配：提交的 sheet 不属于当前打开的工作簿，请重新打开后再写`）和工作簿尚未打开（无 `reason`，`工作簿尚未打开，请先调用 xlsx_open`）。该 HTTP 保存路径也会拒绝合并区非锚点格写入，返回 `INVALID_ARGUMENT` + `cell` / `mergedRange` / `anchor`。

程序分支用 `code` + `reason`，不要匹配文案。

**返回里的路径语义**：

- `path`：打开的源文件名（与 `sourcePath` 同值），写前写后都指源文件。
- `sourcePath`：同上，显式别名。
- `outPath`：实际落盘目标，docx 固定 `out.docx`，xlsx 固定 `out.xlsx`；写入失败时 `saved: false`，`outPath` 仍给预期目标。

## xlsx_write 的公式注入拦截

`value` 是以 `=` 开头的字符串，且公式体命中 `cmd|`、`DDE(`、`HYPERLINK(`（不区分大小写）时，默认返回 `INVALID_ARGUMENT`（HTTP 400），**不写入内存也不落盘**：

```json
{"error":"value 疑似公式注入（命中 cmd|），已拒绝写入；如确认可信，请传 rawValue: true 强制按公式写入","code":"INVALID_ARGUMENT"}
```

- 确需写入这类公式时显式传 `rawValue: true`；默认 `false`。
- `rawValue` 只跳过这条拦截，不影响普通公式（如 `=SUM(B1:B3)`）。
- 只拦截归一化后以 `=` 开头的字符串；前缀夹了 C0/零宽字符的 `\u0000=cmd|...` 也会被识别并拦截。不以 `=` 开头的普通文本即使包含这些片段，也按普通文本写入。
- 命中判定前会先剥掉 C0 控制字符和零宽字符、去掉引号外的空白，所以函数名与括号之间夹控制字符、或 `=HYPERLINK (` 带空格，同样会拦。判定只影响「拦不拦」，不改变写入内容；真正写入内存/落盘时，普通文本和公式文本都会剥 XML 非法 C0（与 `escapeXml` 同一组），零宽字符不剥。
- 写合并单元格区域时只能写左上角锚点；写被覆盖的非锚点格返回 `INVALID_ARGUMENT`（带 `mergedRange` / `anchor`），不会静默丢弃。

## xlsx_read 的单元格语义

- `cells` 是行优先的二维数组，`range` 是实际读取区域。
- 跨表公式会求值（如 `明细!C2 = 预算!E2`）。
- 求不出的公式保留文件里的原缓存值，并在 `formulas[]` 里标 `formulaOnly: true`。
- `formulas[]` 只收两类格：`formulaOnly` 的格，以及没有缓存值、只能把 `=公式` 当文本返回的格。
- `#DIV/0!`、`#VALUE!`、`#REF!` 等错误值正常出现在 `cells` 里，不吞成空，也**不再**放进 `formulas[]`（它们是可靠的计算结果）。
- 单次输出超过 256KB 会从尾部砍行/列并标 `truncated: true`；已用区域默认最多 200×60。截断后 `range` 收窄，`formulas[]` 同步只保留 `cell` 落在该 `range` 内的条目；单条 `formula` / `value` 超过 1024 字符会截断，`formulas` 自身过大时从尾部丢弃，为空则省略该字段。
- 控制字符规则（与落盘 `escapeXml` 同一组）：XML 1.0 非法 C0（`U+0000–U+0008`、`U+000B`、`U+000C`、`U+000E–U+001F`）被剥掉，保留 `\t`、`\n`、`\r`。
  - **普通文本**：`xlsx_write` 在内存里就剥，落盘走同一规则，所以写返回值、同进程 `xlsx_read`、重新打开落盘文件三者一致。`xlsx_read` 回显可能比写入时少字符，这是预期行为。
  - **公式文本**：`xlsx_write` 在内存里也按同一规则剥 C0（返回值和同进程 `xlsx_read` 与落盘一致），不再出现「内存带控制字符、文件里没有」的两份值。零宽字符只用于注入判定，不会从写入内容里剥掉。

## pdf 的文本层语义

- `pdf_text.hasText: false` 表示这一页是纯图片/扫描页，不是「真的没字」；`charCount` 是归一化文本的 UTF-16 长度。
- `pdf_open.pagesWithText` 是有文本层的页数，`emptyPages` 是没有文本层的页号数组。
- `pdf_open.scanned: true` 表示整份 PDF 一页文本都提不出来。
- `pdf_outline` 返回 `[{ title, depth, page }]`，`page` 是 0 基页号（解析不到时为 `null`）；没有书签返回 `[]`，pdf.js 报错时返回 `{ error }`。
- 加密 PDF（以当前代码为准）：`pdf_open` 不崩，返回 `encrypted: true`、`pageCount: 0`、`textChars: 0`、`pagesWithText: 0`、`emptyPages: []`、`scanned: false`；随后 `pdf_text` / `pdf_search` / `pdf_outline` 均返回 `{ error: "PDF 已加密，需要密码才能读取；当前未提供密码，无法提取文本、搜索或读取书签。", code: "PDF_ENCRYPTED" }`（三入口同一 `code`/文案；未加密且没有书签的 PDF，`pdf_outline` 仍返回 `[]`，加密 PDF 则报 `PDF_ENCRYPTED`）。

## 错误码

| code | HTTP | 含义 |
|---|---|---|
| `NOT_FOUND` | 404 | 文件、工作表或插入锚点不存在（如 `doc_open` 文件缺失、未知 `sheet` / `afterBlockId`；`doc_read` 的未知 blockId 走 `notFound` 列表，不报此错） |
| `INVALID_ARGUMENT` | 400 | 参数类型或取值不合法 |
| `CONFLICT` | 409 | `baseRev` / `openNonce` 对不上，或工作簿身份不符 |
| `FORBIDDEN` | 403 | 路径越出项目根/白名单 |
| `PROXY_UNAVAILABLE` | — | stdio 代理连不上 HTTP，且本地没有打开过对应文档 |
| `PROXY_TIMEOUT` | — | stdio 代理调用超时；不退回本地 store（服务端可能仍在等锁/落盘，退回会双写），提示稍后重试 |
| `PAYLOAD_TOO_LARGE` | 413 | 请求体过大 |
| `RANGE_OUT_OF_BOUNDS` | 400 | xlsx 行列超出 Excel 硬上限 |
| `PDF_ENCRYPTED` | 422（HTTP 路径） | PDF 需要密码；`pdf_text` / `pdf_search` / `pdf_outline` 报此错误（`pdf_open` 先返回 `encrypted: true`） |
| `SAVE_BUSY` | 409 | 保存目标被其他进程的锁占用，等待超时 |
| `EXCEL_MERGE_LIMIT` | 400 | xlsx 合并区域超过硬上限（行/列或覆盖格数） |
| `TOOL_ERROR` | 500 | 未归类工具错误的兜底 code；不要拿它做稳定分支（未知工具名经 HTTP 归 400） |

表中标「必填」的参数必须显式传且类型正确；缺失或类型不符返回 `INVALID_ARGUMENT`。`doc_replace_text` 的 `find` 还必须非空；`xlsx_write` 的 `sheet` 必填，不会默认第一张表。错误信封除 `error` / `code` 外，还会按错误类型带结构化定位字段：`reason` / `currentRev` / `currentDocId`、`cell` / `mergedRange` / `anchor`、`field`、`sheet`、`afterBlockId`、`row` / `column`、`matched` / `hint`（注入拦截）等（有才带）。

`error` 是给人看的提示（409 冲突类已中文化），可能随版本调整；程序判断一律用 `code`，冲突细分看 `reason`。

stdio 的 `tools/call` 出错时返回 `content:[{type:'text',text: JSON.stringify({error, code, ...结构化字段})}]` 且 `isError: true`；HTTP 返回 `{ ok:false, error, code?, ...结构化字段 }`。

## curl 示例

HTTP 代理统一收 `{"name": "...", "args": {...}}`，成功返回 `{"ok":true,"result":...}`。

### 1. doc_open → doc_outline → doc_read

```bash
curl -s http://127.0.0.1:7788/api/mcp \
  -H 'content-type: application/json' \
  -d '{"name":"doc_open","args":{"path":"corpus/sample1.docx"}}'

curl -s http://127.0.0.1:7788/api/mcp \
  -H 'content-type: application/json' \
  -d '{"name":"doc_outline","args":{}}'

curl -s http://127.0.0.1:7788/api/mcp \
  -H 'content-type: application/json' \
  -d '{"name":"doc_read","args":{"limit":5}}'
```

`doc_open` 会替换当前内存文档，后面的 `doc_outline` / `doc_read` 读的就是它；返回里的 `docId` / `rev` 用来核对身份。

### 2. doc_search（默认不区分大小写）

```bash
curl -s http://127.0.0.1:7788/api/mcp \
  -H 'content-type: application/json' \
  -d '{"name":"doc_search","args":{"q":"季度","caseSensitive":false}}'
```

先看 `total` 判断真实命中数，再看 `hits.length`（即 `returned`）和 `truncated`。

### 3. xlsx_read

```bash
curl -s http://127.0.0.1:7788/api/mcp \
  -H 'content-type: application/json' \
  -d '{"name":"xlsx_read","args":{"range":"A1:D20"}}'
```

不传 `sheet` 用第一张表；不传 `range` 读已用区域（最多 200×60）。

### 4. 带并发闸的写入

```bash
curl -s http://127.0.0.1:7788/api/mcp \
  -H 'content-type: application/json' \
  -d '{"name":"doc_replace_text","args":{"find":"旧文本","replace":"新文本","baseRev":1,"openNonce":"打开时返回的 nonce"}}'
```

`baseRev` 和 `openNonce` 必须同时传；只传一个不会通过并发校验。

### 5. pdf_text

```bash
curl -s http://127.0.0.1:7788/api/mcp \
  -H 'content-type: application/json' \
  -d '{"name":"pdf_text","args":{"page":0}}'
```

页号从 0 开始；`hasText:false` 说明是扫描页。

## 在 Claude Code 里注册

项目根目录的 `.mcp.json` 已经配好，路径是本机绝对路径：

```json
{
  "mcpServers": {
    "docx-ai": {
      "command": "node",
      "args": ["<克隆目录>/server/mcp.mjs"]
    }
  }
}
```

也可以交给 CLI：

```bash
claude mcp add docx-ai -- node <克隆目录>/server/mcp.mjs
claude mcp list
```

注册后重启 Claude Code，工具会以 `mcp__docx-ai__doc_open` 这类名字出现。MCP 是独立进程，不需要 HTTP 服务在跑；只有走 `curl /api/mcp` 时才需要先 `node server/index.mjs`。
