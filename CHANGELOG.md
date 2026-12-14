# Changelog

## 2026-12-14（第二轮）— 按审查报告修 5 类问题

### 1. 图文混排段落单独删图/删文不再误删整段

同一个 `<w:p>` 里的正文和 `<w:drawing>` 会拆成 para + image 两个块、共用一段区间。
以前只删其中一个时，合并阶段会把整段 XML 抹成空串，未改动的另一半跟着丢。现在合并前
先看同区间还有哪些块在新文档里活着：只删图就保留正文并剥掉 drawing/pict，只删文就
保留图片段落，两个都删才真正删掉区间。回归见 `test-image` 第 5 节。

### 2. 表格列宽与合并单元格接进排版

- `docx-read` 解析 `<w:tblGrid>` 写进 `block.grid`（列宽权威来源）。
- 布局层 `columnWidths` 支持 `grid`；没有时按第一行 `tcW` + `gridSpan` 分摊，
  Word 表格不再退化成等宽。
- `placeTable` 支持 `gridSpan` 横向跨列（宽度累加）与 `vMerge`
  （continue 不重复绘制，restart 高度覆盖连续行）。
- 已知限制：合并单元格跨页时按整块高度绘制，不拆页。

### 3. `test-mcp-quality` 先建 `corpus/_mcp_test/` 再写文件

干净克隆里该目录不存在，写临时文档会 ENOENT。

### 4. 安全细节

- `server/index.mjs`：Origin 白名单只认实际绑定端口。端口回退到 7789 时不再放行
  7788 的 Origin（那可能是另一个实例）。
- `server/zip.mjs`：解压以中央目录的 compression method 为准（method=0 的 stored
  不再被本地头覆盖）；新增 CRC32 校验，损坏的 docx/xlsx 在解压阶段直接报错。

### 5. 工程卫生

- 清掉源码里的粗口注释与异常消息。
- `package.json` 补 `test` / `package:portable` 脚本与 Playwright devDependency；
  README 写明 e2e 需要 Playwright。
- `test/all.mjs` 把 6 个依赖浏览器的套件拆到 `UNIT_BROWSER`（运行环境不变，仅分组清晰）。

## 2026-12-14 — 性能断言改成本机基线，修 4 套 flaky

不改工具契约、不改返回字段，只动 `test/`。

- 新增 `test/_perf.mjs`：性能断言改成「本机基线 × 容忍倍数（默认 2.0）+ 产品硬上限」两段式。
  首次在本机跑自动记录基线到 `test/.perf-baseline.json`，变快会自动下调；确认是环境变慢
  而不是代码退化时用 `DOCXAI_PERF_REBASELINE=1 node test/all.mjs` 重标。
- `test-editor-perf`：单键 p90 / avg 从写死 20ms 改为基线判定（硬上限 100ms）。
  2.6GHz 锁频的 i7-13650HX 上同一份代码 p90 ≈ 21ms，旧阈值长期踩线。
- `test-docx-large`：142 页单键延迟从 p90<50 / max<120 改为基线判定（硬上限 250 / 500ms）。
- `test-pdf-large`：100 页打开耗时从 <400ms 改为基线判定（硬上限 1500ms），缩放同理（硬上限 800ms）。
- `test-e2e-xlsx`：点选 B2 / 双击编辑各加最多 3 次重试，每次都重读选区再判定，
  不再靠固定等待赌 canvas 渲染时序。

## 2026-12-07（第 5 轮）— 行为收紧，成功返回字段不变

本轮成功返回字段不变；错误信封新增结构化定位字段（`cell` / `mergedRange` / `anchor` / `field` / `sheet` / `afterBlockId` / `row` / `column` 等，有才带），并新增稳定 code `PROXY_TIMEOUT`。用 `code` / 结构化字段分支的调用方不用迁移；省略必填参数、依赖缺省 sheet、或靠「代理超时后退回本地」的脚本要改。

### 1. 必填参数与类型不再隐式强转

- `doc_replace_text`：`find` / `replace` 必须是 string，`find` 不能为空；`replace` 可为空串（用于删除）。
- `doc_insert_paragraph`：`afterBlockId` / `text` 必须是 string，`afterBlockId` 不能为空；`styleId` 传了就必须是非空 string。
- `xlsx_write`：`sheet` / `cell` 必须是非空 string；`value` 仍是 string / number / boolean / null。不传 `sheet` 不再默认第一张表。
- `xlsx_read` / `xlsx_search` 的可选 `sheet`、`xlsx_read.range` 传了就会校验类型；`pdf_text.page` 必须是整数（`"0"` 不再接受）。

缺失或类型不符返回 `INVALID_ARGUMENT`，并带 `field`（部分错误还带 `sheet` / `afterBlockId`）。

**谁需要改**：省略 `replace` / `text` / `sheet` 仍期待 `saved:true` 的调用方；给 `find` / `text` / `page` 传数字或字符串数字的调用方。

### 2. 未知对象统一 `NOT_FOUND`

未知 `sheet`（`xlsx_read` / `xlsx_search` / `xlsx_write`）或未知 `afterBlockId`（`doc_insert_paragraph`）现在返回 `NOT_FOUND`(404)，并带 `sheet` / `afterBlockId`；文件缺失仍是 `NOT_FOUND`。

**谁需要改**：以前拿到 `TOOL_ERROR`、空结果或静默默认表的调用方，改用 `code === 'NOT_FOUND'`。

### 3. 错误信封保留结构化字段

MCP stdio 和 HTTP 代理的错误信封除 `error` / `code` 外，会按错误类型透传 `reason` / `currentRev` / `currentDocId`、`cell` / `mergedRange` / `anchor`、`matched` / `hint`、`row` / `column` / `maxRows` / `maxCols`、`sheet` / `page` / `field` / `afterBlockId` / `range` / `columnName` 等字段；JSON-RPC 层错误也放在 `error.data`。合并区拒绝的 `mergedRange` / `anchor` 不再被信封吞掉。

**谁需要改**：以前只能正则解析 `error` 文案的调用方，可改用结构化字段。

### 4. 跨进程保存闸：内容身份与 `force`

写盘成功后在目标同目录的 `<target>.meta.json` 记录内容身份（sha256 前 16 位）；本会话打开或写过该目标时记下基线。保存时在拿到文件锁后、rename 前比对：如果已有基线且 `meta.docId` 与基线不一致，再核对磁盘内容——磁盘也被改写才返回 `CONFLICT`(409) `reason: "document-changed"`（带 `currentRev` / `currentDocId`）；只是 meta 落后、文件仍等于基线（外部还原）则放行并修正 meta。打开时目标不存在、保存时仍不存在（首次创建）不拦；打开后目标被别的进程创建或改写则 409。`force` 只跳过 rev/nonce 闸，不跳过这道内容闸。

同时收紧 stale 锁判定：空锁超过 5s 才可夺；stale 夺锁改成「先 rename 摘下、核对内容/大小/ino、不是同一把就尽量 link 回去」，避免误删另一个进程刚建的新锁。

**谁需要改**：两个进程各持旧模型先后整本保存的脚本；第二个现在会收到 409，必须重新 `doc_open` / `xlsx_open` 后再写。

### 5. 代理超时不再降级

stdio 代理超时改为 `max(保存锁等待 + 5s, 15s)`（当前 15s），大于跨进程锁的 10s 等待上限。超时返回 `PROXY_TIMEOUT`，**不回退本地 store**：服务端可能仍在等锁/落盘，退回再写一次会双写。

**谁需要改**：依赖「HTTP 连不上/超时后自动本地继续」的脚本；现在超时要按错误重试，不能立即重复写。

### 6. 公式注入归一化补洞，公式文本内存与落盘一致

- 判定前先剥 XML 非法 C0 和扩展零宽字符（`2060–2064`、`00AD`、`034F`、`200E/200F`、`180B/180E`、`FE00–FE0F`），再去掉字符串字面量以外的空白/换行，然后判断是否以 `=` 开头并匹配 `cmd|` / `DDE(` / `HYPERLINK(`。`\u0000=cmd|...`、`=DDE\u0000("cmd",...)`、`=HYPERLINK ("http://x")` 现在都拦；`=TEXT(A1,"cmd|")` 这类引号内字面量不再误拦。
- 真正写入内存/落盘时，普通文本和公式文本都按 `escapeXml` 同一规则剥 C0：`xlsx_write` 返回值与同进程 `xlsx_read` 一致，落盘内容也不带这些控制字符（重新打开后公式按缓存/重算显示结果）；零宽字符只参与判定，不从写入内容里剥。

**谁需要改**：依赖 C0/零宽前缀绕过注入闸的调用方；依赖「公式文本内存不清、落盘才清」的调用方。

### 7. xlsx 求值继续对齐 Excel

新增 `COUNTA` / `COUNTBLANK` / `COUNTIF` / `SUMIF`；支持逻辑字面量（`SUM(TRUE)=1`，引用里的逻辑值按 Excel 忽略）、`t="d"` ISO 日期转 Excel 序列号（`2024-01-15 → 45306`）、跨表区域两端都带表前缀（`S!A1:'S'!A2`）、算术上下文里的数字文本强转。`COUNT` 仍把错误值参数当「不计入」，`SUM` / `AVERAGE` / `MIN` / `MAX` 继续传播错误。

**谁需要改**：以前这些公式只能拿到缓存值或 `formulaOnly` 的调用方，现在可能拿到计算结果；不要假设 `formulas[]` 一定包含它们。

### 8. PDF 稀疏外侧带不再误判成页边注

「双栏正文 + 右缘边注」的判据从「边注行数 ≤ 正文 50%、宽度 ≤ 较窄正文 60%」收紧为 **30% / 40%**。稀疏表（右列填充 40%~50%）恢复按行读，真边注（17%/9%、宽 19%）仍按栏读；`two_col_plus_margin.pdf` 保持 52 行。

**谁需要改**：无字段变化；之前把稀疏外侧带读成「按列」的结果会变回按行。

### 9. HTTP 状态码与错误信封

- `GET/HEAD /api/save` 不再落静态 404，返回 405 + `Allow: POST`。
- 加密 PDF 的 `PDF_ENCRYPTED` 在 HTTP 路径统一 422（stdio 仍带 `code`）。
- 413 统一带 `code: "PAYLOAD_TOO_LARGE"`（`/api/save`、上传、PDF base64）。
- `/api/xlsx/save` 也拒绝合并区非锚点格写入（`INVALID_ARGUMENT` + `cell` / `mergedRange` / `anchor`）。
- 未知工具名：HTTP 400、中文文案、`code: "TOOL_ERROR"` 并带 `tool`。
- 409 `document-changed` 补齐 `currentRev` / `currentDocId`；`/api/pdf/text` 的加密错误与 MCP 同文案同 code。

**谁需要改**：按状态码或英文文案分支的 HTTP 调用方；以前 413 只拿到泛化文案的客户端。

### 10. 文档同步

`README.md` 的已知边界改成与代码一致（多级编号、公式依赖图、脚注/批注/尾注的真实边界）；`docs/MCP.md` 新增 `degraded` 降级说明、`PROXY_TIMEOUT`、必填参数与结构化错误字段，并修正公式文本清洗描述；`CONTRACT.md` / `CONTRACT-XLSX.md` / `CONTRACT-PDF.md` 的错误码与 PDF 422 对齐代码；`RELEASE.md` 便携包大小改为「约 40.5 MiB，以 dist 实际文件为准」。

---

## 2026-12-07（第 4 轮）— 行为收紧，成功返回字段不变

本轮不新增、不改名成功返回字段。修的是「该拒绝的没拒绝、该透出的被吞、跨进程写盘互相覆盖」。接入方如果只用 `code` / `reason` / 返回字段做分支，不需要迁移；用正则匹配英文错误文案、或依赖「多进程同时写都 `saved:true`」的代码要按下面调整。

### 1. `xlsx_write` 公式注入拦截先归一化再匹配

判定前先剥 XML 非法 C0 和零宽字符，再去掉字符串字面量以外的空白/换行，然后才匹配 `cmd|` / `DDE(` / `HYPERLINK(`。`=DDE\u0000("cmd",...)`、`=HYPERLINK ("http://x")`、`=c\u0000m\u0000d|...` 这类绕过现在都返回 `INVALID_ARGUMENT`，不写内存、不落盘。写入/落盘仍是原始 `value`；`rawValue:true` 照旧放行，普通公式（如 `=SUM(B1:B3)`）不受影响。

**谁需要改**：依赖 C0/空白绕过注入闸的调用方（本来就不该有）；字符串字面量里碰巧含 `DDE(` 的公式仍会被保守拦截。

### 2. MCP 代理链路不再吞 409 的 `reason` / `currentRev`

stdio 代理收到上游 409 时，除 `error` / `code` 外把 `reason`、`currentRev` 原样带回。字段名和取值不变，只是以前在这条链路会丢。

**谁需要改**：无。之前只能匹配文案判断冲突类型的调用方，现在可以正常用 `reason`。

### 3. 越根 / UNC 路径统一 `FORBIDDEN`

`\server\share\x.docx` 这类 UNC 或盘符外路径不再落到 `UNKNOWN` 500，词法上不在项目根/白名单内就直接 403 `FORBIDDEN`；根内路径的原有错误仍原样抛。

**谁需要改**：把 `UNKNOWN` 当「文件不存在」处理的调用方。

### 4. 多进程写同一 `out.docx` / `out.xlsx` 加跨进程文件锁

保存目标同目录的 `<target>.lock` 用 `open('wx')` 原子抢占；等锁上限 10s，超时返回 `SAVE_BUSY`(409)。持锁进程崩溃后，锁内容里的 pid 已死或 mtime 超 30s 视为 stale，可被下一进程夺走。释放时只删自己 token 的锁。

**已知残**：锁只保证「写盘不交叉」，不解决内容级 lost update——两个进程各持打开时的旧模型、先后整本写盘，后写者仍会覆盖前写者（第 5 轮处理）。

**谁需要改**：依赖「两个进程同时写都成功」的脚本；现在其中一个可能拿到 `SAVE_BUSY`。

### 5. 写合并单元格的非锚点格明确拒绝

`xlsx_write` 写到被合并覆盖的非左上角格时，不再 `saved:true` 后静默丢内容，而是返回 `INVALID_ARGUMENT`；`error` 文案给出合并区域和左上角锚点（如「B1 属于合并单元格区域 A1:D1，写入会被丢弃；请写左上角格 A1」）。本轮错误信封只稳定外露 `error` / `code`，`mergedRange` / `anchor` 未透出。

**谁需要改**：以前写合并区非锚点格还检查 `saved` 的调用方；现在要改写到锚点格。

### 6. `blockIds` + `limit` 的 `truncated` 只算真实块

`blockIds` 里混了未知 id、又用 `limit` 砍掉时，`truncated` 以前会把未知 id 也算成截断。现在只有「被 limit 砍掉且真实存在」的块才置 `true`；未知 id 仍进 `notFound`，不算 `truncated`。

**谁需要改**：用 `truncated` 判断「还有内容没返回」的调用方（结果只会更准）。

### 7. 加密 PDF 三入口统一 `PDF_ENCRYPTED`

`pdf_text` / `pdf_search` / `pdf_outline` 对需要密码的 PDF 统一返回同一中文文案和 `code: "PDF_ENCRYPTED"`；`pdf_open` 仍先返回 `encrypted: true` 的 0 页占位，不崩。没有书签的 `pdf_outline` 仍返回 `[]`。

**谁需要改**：分别匹配 `page out of range` / 静默 0 命中 / `No password given` 的调用方，改用 `code === 'PDF_ENCRYPTED'`。

### 8. 求值与阅读顺序对齐

- `xlsx` 聚合函数遇错误格：`COUNT` 把任何错误值参数当作「不计入」（`COUNT(A4)`、`COUNT(1/0)` 返回 0），`SUM` / `AVERAGE` / `MIN` / `MAX` 继续传播错误。未覆盖布尔格、`COUNTA` / `COUNTIF` / `SUMIF` 等，遇到仍按原缓存或 `formulaOnly`。
- PDF「双栏正文 + 右缘边注」按带顺序读，不再把三带逐行交错拼接；稀疏三列表仍按表格行优先。
- `/api/save` 旧 `docId` 的 409 改中文，并带 `code: "CONFLICT"` / `reason: "document-changed"` / `currentRev` / `currentDocId`。

**谁需要改**：匹配旧英文 409 文案的 HTTP 调用方。

---

## 2026-12-06（第 3 轮）— 行为收紧，返回字段不变

本轮不放宽、不改名任何返回字段，只收紧输入校验和截断一致性。已按第 2 轮信封结构接入的调用方无需改代码；用 `code` / `reason` 分支的调用方不受影响。

### 1. 冲突错误文案中文化（字段不变）

`CONFLICT`（409）的 `error` 从英文改为中文，`code`、`reason`（`conflict` / `document-changed`）、`currentRev` 保持不变。

| reason | 触发条件 | `error`（docx / xlsx） |
|---|---|---|
| `document-changed` | 打开后文档/工作簿已被替换 | `文档已被其他窗口替换（本窗口打开后文件已被换掉），请重新打开后再写` / 同句的「工作簿」版 |
| `conflict` | `baseRev` 与当前 rev 不一致 | `文档已被其他窗口修改，请重新打开后再写` / 同句的「工作簿」版 |

不要用正则匹配 `error` 文案，继续用 `err.code === 'CONFLICT'` + `err.reason`。

### 2. `xlsx_read` 的内存值与落盘一致地剥控制字符

`xlsx_write` 写入文本时，先在内存里剥掉 XML 1.0 非法 C0 控制字符（`U+0000–U+0008`、`U+000B`、`U+000C`、`U+000E–U+001F`），保留 `\t`、`\n`、`\r`；回写落盘走同一规则。此前只在落盘时剥，`xlsx_read` 会回显原字符。公式文本不参与清洗。

对调用方：读到的值可能比写入时少掉控制字符，这是预期行为。

### 3. `xlsx_write` 默认拒绝公式注入，新增 `rawValue`

`value` 是字符串、以 `=` 开头，且公式体命中 `cmd|`、`DDE(`、`HYPERLINK(`（**不区分大小写**）时，默认返回 `INVALID_ARGUMENT`，不写入内存、不落盘：

```json
{"error":"value 疑似公式注入（命中 cmd|），已拒绝写入；如确认可信，请传 rawValue: true 强制按公式写入","code":"INVALID_ARGUMENT"}
```

确需写入这类公式时显式传 `rawValue: true`；`rawValue` 只跳过这条拦截，不影响正常公式（如 `=SUM(B1:B3)`）。

### 4. `xlsx_read` 截断后 `formulas[]` 与 `range` 一致

单次输出超过 256KB 时仍从尾部砍行/列并标 `truncated: true`；现在 `formulas[]` 会同步过滤，只保留 `cell` 落在最终 `range` 内的条目，不再引用已被砍掉的格子。单条 `formula` / `value` 超过 1024 字符会截断，`formulas` 自身过大时从尾部丢弃，为空时省略该字段。

**谁需要改**：无。字段结构不变；以前忽略 `truncated` 直接用 `formulas[].cell` 的调用方，现在拿到的结果只会更一致。

---

## 2026-12-06 — MCP 返回结构破坏性变更

本轮把 MCP 读工具从「裸数组 / 裸内容」改成「带身份字段的信封」，并给写工具补了并发闸。**旧接入方直接按老结构取字段会拿到 `undefined`，必须迁移。**

所有字段以 `server/mcp.mjs` 当前实现为准；完整参数见 `docs/MCP.md`。

---

### 1. `doc_outline`：数组 → 对象

**改了什么**

```diff
- [{ blockId, level, text }, ...]
+ { docId, path, rev, outline: [{ blockId, level, text }, ...] }
```

**谁需要改**

所有直接 `result.map(...)` 或 `result[0]` 的调用方。

**怎么迁移**

```js
// 旧
const headings = await doc_outline();
headings[0].text;

// 新
const { docId, rev, outline } = await doc_outline();
outline[0].text;
```

---

### 2. `doc_search` / `xlsx_search` / `pdf_search`：数组 → 带统计的信封

**改了什么**

```diff
- doc_search:   [{ blockId, runIndex, charIndex, snippet }, ...]
+ doc_search:   { docId, path, rev, hits: [...], total, returned, truncated }
- xlsx_search:  [{ sheet, cell, text }, ...]
+ xlsx_search:  { path, hits: [...], total, returned, truncated }
- pdf_search:   [{ page, snippet }, ...]
+ pdf_search:   { path, pageCount, hits: [...], total, returned, truncated }
```

- `total` 是**截断前**的真实命中数；`returned` 是本次真正返回的条数；命中上限 200。
- 默认**不区分大小写**；要区分传 `caseSensitive: true`。

**谁需要改**

所有把搜索结果当数组用的调用方，尤其是用 `result.length` 判断命中数的代码——现在要改用 `total`。

**怎么迁移**

```js
// 旧
const hits = await doc_search({ q: '季度' });
if (hits.length) { ... }

// 新
const { hits, total, truncated } = await doc_search({ q: '季度' });
if (total) { ... }                 // 真实命中数
if (truncated) { /* 只拿到前 200 条 */ }
```

---

### 3. `doc_read`：补身份字段、严格校验 `limit`、新增 `notFound`

**改了什么**

- 返回增加 `docId` / `path` / `rev` / `total` / `returned`，`blockIds` 模式带 `notFound`。
- `limit` 必须是 **≥0 的整数**：`null`、字符串、浮点数、负数一律 `INVALID_ARGUMENT`；`limit: 0` 合法，返回 0 块且 `truncated: false`。
- 不传 `blockIds`：省略 `limit` 默认 20 块。
- 传 `blockIds`：省略 `limit` 返回全部请求块（不再默认砍到 20）。
- `blockIds` 去重保序；未知 id 进 `notFound`，**不算** `truncated`。
- 单块超过 4000 字符会截断，并在该块上标 `truncated: true`。
- 编号段落带 `numId` / `ilvl` / `numFmt` / `lvlText` / `numberingText`；docx 公式块带 `formulaOnly: true`。

**谁需要改**

- 传 `limit: null` 或 `limit: "20"` 的调用方（以前不校验，现在直接报 `INVALID_ARGUMENT`）。
- 依赖「`blockIds` 模式默认只回 20 块」的调用方。
- 用 `blocks.length` 当总数用的调用方。

**怎么迁移**

```js
// 旧
const { blocks } = await doc_read({ blockIds: ids });
blocks.length;                       // 误当总数

// 新
const { blocks, total, returned, truncated, notFound } = await doc_read({ blockIds: ids });
total;                               // 文档总块数
returned;                            // 本次返回块数
notFound;                            // 未知 blockId 列表
```

---

### 4. 写工具：并发闸、path 语义与返回字段

涉及 `doc_replace_text` / `doc_insert_paragraph` / `xlsx_write`。

**改了什么**

- 新增可选参数 `baseRev`、`openNonce`。
- `baseRev` **只接受 number**：字符串 `"2"`、`NaN`、`Infinity` 一律 `INVALID_ARGUMENT`。
- **`baseRev` 必须配 `openNonce`**；只传 `baseRev` 直接 `INVALID_ARGUMENT`，不再等到 409。
- 两个都传且对不上时返回 `CONFLICT`（409），响应带 `reason`（`conflict` / `document-changed`）和 `currentRev`。
- **`path` 语义变了**：现在固定是打开的源文件名，不再是落盘文件；新增同值的 `sourcePath`。
- 落盘目标改用 `outPath`：docx 固定 `out.docx`，xlsx 固定 `out.xlsx`。
- 成功返回新的 `rev`、`docId`、`path`、`sourcePath`、`outPath`。

**谁需要改**

- 多标签/多客户端并发写、现在靠客户端自己比 rev 的调用方。
- 以前把写工具返回的 `path` 当 `out.docx` / `out.xlsx` 用的调用方。
- 只传 `baseRev` 或传字符串 `baseRev` 的调用方。

**怎么迁移**

```js
// 旧：path 是落盘文件
const { path } = await doc_replace_text({ find: '旧', replace: '新' });
open(path);                          // 实际打开的是 out.docx

// 新：path/sourcePath 是源文件，outPath 才是落盘目标
const openRes = await doc_open({ path: 'corpus/sample1.docx' });
const res = await doc_replace_text({
  find: '旧', replace: '新',
  baseRev: openRes.serverRev, openNonce: openRes.openNonce,
});
res.path;        // sample1.docx（源文件）
res.sourcePath;  // sample1.docx（同值别名）
res.outPath;     // out.docx（实际落盘）
```

---

### 5. `xlsx_read`：带 `path`，公式语义明确

**改了什么**

- 返回增加 `path`、`outPath`，结构为 `{ path, outPath, sheet, range, cells, formulas?, truncated }`。
- 跨表公式会求值（如 `明细!C2 = 预算!E2`）。
- 求不出的公式保留文件原缓存值，并在 `formulas[]` 里标 `formulaOnly: true`。
- `formulas[]` 只收 `formulaOnly` 的格和没有缓存值、只能返回 `=公式` 文本的格。
- `#DIV/0!`、`#VALUE!`、`#REF!` 等错误值正常出现在 `cells` 里，不吞成空，但**不再放进 `formulas[]`**（它们是可靠的计算结果）。
- 单次输出超过 256KB 从尾部砍行/列并标 `truncated: true`；已用区域默认最多 200×60。

**谁需要改**

- 把 `xlsx_read` 返回值直接当 `cells` 用的调用方（现在要取 `result.cells`）。
- 依赖「公式格一定是数字」的调用方（会拿到字符串、错误值或 `formulaOnly` 标记）。

**怎么迁移**

```js
// 旧
const cells = await xlsx_read({ range: 'A1:D20' });

// 新
const { path, sheet, range, cells, formulas, truncated } = await xlsx_read({ range: 'A1:D20' });
```

---

### 6. `pdf_text` / `pdf_open`：补文本层字段

**改了什么**

```diff
- pdf_text: { page, text }
+ pdf_text: { path, pageCount, page, text, charCount, hasText }

- pdf_open: { pageCount, encrypted, title }
+ pdf_open: { pageCount, encrypted, title, path, name, textChars,
+             pagesWithText, emptyPages, scanned }
```

- `hasText: false` 表示该页是纯图片/扫描页，不是「真的没字」。
- `emptyPages` 是没有文本层的页号数组；`scanned: true` 表示整份 PDF 提不出文本。

**谁需要改**

需要区分「扫描页」和「空白页」的调用方；用 `pdf_open` 结果做文件身份判断的调用方。

**怎么迁移**

```js
const { page, text, hasText } = await pdf_text({ page: 0 });
if (!hasText) { /* 扫描页，别当空白 */ }
```

---

### 7. 错误码：从 message 猜 → 稳定 `code`

**改了什么**

工具错误统一带机器可读 `code`：

| code | HTTP | 含义 |
|---|---|---|
| `NOT_FOUND` | 404 | 文件/对象不存在 |
| `INVALID_ARGUMENT` | 400 | 参数类型或取值不合法 |
| `CONFLICT` | 409 | `baseRev` / `openNonce` 对不上，或工作簿身份不符 |
| `FORBIDDEN` | 403 | 路径越出项目根/白名单 |
| `PROXY_UNAVAILABLE` | — | stdio 代理不可用且本地没打开过对应文档 |

另有 `PAYLOAD_TOO_LARGE`(413) 和 `RANGE_OUT_OF_BOUNDS`(400)。

stdio 出错时返回 `content:[{type:'text',text: JSON.stringify({error, code, reason?, currentRev?})}]` 且 `isError: true`；HTTP 返回 `{ ok:false, error, code?, reason?, currentRev? }`。

**谁需要改**

用正则匹配错误文案的调用方。

**怎么迁移**

```js
// 旧
if (/not found/.test(err.message)) { ... }

// 新
if (err.code === 'NOT_FOUND') { ... }
```

---

### 8. 写回路径：显式 `outPath`，`path` 回归源文件

**改了什么**

- `doc_open` / `xlsx_open` 和所有读工具都同时返回 `path`（源文件）与 `outPath`（落盘目标）。
- 写工具返回的 `path` 与 `sourcePath` 都指打开的源文件；`outPath` 才指落盘结果。
- docx 固定写 `corpus/out.docx`，xlsx 固定写 `corpus/out.xlsx`。

**谁需要改**

硬编码 `corpus/out.docx` / `corpus/out.xlsx`，或从写工具的 `path` 推断输出位置的调用方。

**怎么迁移**

```js
const res = await xlsx_write({ sheet: '销售', cell: 'B3', value: 42 });
res.path;        // sample1.xlsx（源文件）
res.sourcePath;  // sample1.xlsx
res.outPath;     // out.xlsx（实际落盘）
```

---

### 9. `xlsx_sheets`：裸数组 → 带身份字段的对象

**改了什么**

```diff
- [{ id, name, rowCount, colCount }, ...]
+ { path, outPath, sheets: [{ id, name, rowCount, colCount }, ...] }
```

**谁需要改**

所有直接 `result.map(...)`、`result.length` 或 `result[0]` 的调用方。

**怎么迁移**

```js
// 旧
const sheets = await xlsx_sheets();
sheets.length;

// 新
const { path, outPath, sheets } = await xlsx_sheets();
sheets.length;
```

---

### 10. 三个 search：`q` 必须是字符串

**改了什么**

- `doc_search` / `xlsx_search` / `pdf_search` 的 `q` 传 `undefined`、`null`、数字、对象等非字符串值时，直接 `INVALID_ARGUMENT`，不再静默返回 0 命中。
- `q: ""` 仍是合法的空查询，返回空结果。

**谁需要改**

拼参数时可能漏传 `q`、或把数字当查询词的调用方。

**怎么迁移**

```js
// 旧：漏传 q 会拿到空数组，误以为“真的没有”
await doc_search({});

// 新：必须显式传字符串
await doc_search({ q: '季度' });
```
