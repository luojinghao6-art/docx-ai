# docx-ai

AI 原生办公套件原型：文档（docx）、表格（xlsx）、PDF。文档活在内存里，浏览器和 AI 是它的两个客户端。

入口：`http://localhost:7788/` → 文档 / 表格 / PDF

完整使用说明见 [docs/USER-GUIDE.md](docs/USER-GUIDE.md)。

> 不想装 Node？下载 [Windows 便携版](https://github.com/luojinghao6-art/docx-ai/releases/latest)（自带 node.exe，解压双击 `start.bat`）。

- **离线可用**：除了本机 Node，不依赖任何外部服务或网络。
- **数据都在本机**：文档只在进程内存和 `corpus/` 目录读写，不上传。

## 跑起来

```bash
node server/index.mjs
```

打开 http://localhost:7788/ （首页三入口）

## 现在能干什么

- 打开 `corpus/sample1.docx`，按 A4 分页渲染：标题、中英混排、加粗/斜体/颜色、表格
- 点进正文打字，中文输入法上屏、选区、撤销重做（Ctrl+Z / Ctrl+Shift+Z）
- **格式工具栏**：加粗 / 斜体 / 下划线（Ctrl+B/I/U）、字体、字号、字体颜色
  - 有选区 → 只改选中的字符；无选区 → 改下一次输入
- **插入图片**：选图片 → 自动等比缩到正文宽 → Canvas 真渲染 → 写回 docx 的 media + rels
- 缩放 80% / 100% / 120%
- **保存回写**：只重写改动过的段落，未改的 XML 原字节保留
- **MCP**：AI 直接寻址文档，不用预览、不用全量倾倒

## MCP 接入

仓库根目录带 `.mcp.json`，用相对路径指向 `server/mcp.mjs`。如果你的客户端不按项目根解析相对路径，改成克隆目录的绝对路径：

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

共 15 个工具，完整参数和 curl 示例见 [docs/MCP.md](docs/MCP.md)，行为变更见 [CHANGELOG.md](CHANGELOG.md)。

| 工具 | 作用 |
|---|---|
| `doc_open(path)` | 打开并解析 docx（默认 corpus/sample1.docx），返回 docId/rev/serverRev/openNonce/outPath |
| `doc_outline()` | 返回 `{ docId, path, outPath, rev, outline:[{blockId,level,text}] }` |
| `doc_read(blockIds?, limit?)` | 返回 `{ docId, path, outPath, rev, blocks, total, returned, truncated, notFound? }`；limit 必须是 ≥0 整数 |
| `doc_search(q, caseSensitive?)` | 返回 `{ docId, path, outPath, rev, hits, total, returned, truncated }`，默认不区分大小写 |
| `doc_replace_text(find, replace, limit?, baseRev?, openNonce?)` | 跨 run 替换并写回 corpus/out.docx |
| `doc_insert_paragraph(afterBlockId, text, styleId?, baseRev?, openNonce?)` | 插入段落并写回 corpus/out.docx |
| `xlsx_open(path)` | 打开并解析 xlsx（默认 corpus/sample1.xlsx），返回 sheetCount/names/rows/cols/openNonce/outPath |
| `xlsx_sheets()` | 返回 `{ path, outPath, sheets:[{id,name,rowCount,colCount}] }` |
| `xlsx_read(sheet?, range?)` | 返回 `{ path, outPath, sheet, range, cells, formulas?, truncated }`；跨表公式会求值 |
| `xlsx_search(sheet?, q, caseSensitive?)` | 返回 `{ path, outPath, hits, total, returned, truncated }` |
| `xlsx_write(sheet, cell, value, rawValue?, baseRev?, openNonce?)` | 写入单元格并保存到 corpus/out.xlsx；`=cmd` 开头的注入公式、`DDE(`、`HYPERLINK(` 默认拒绝（`INVALID_ARGUMENT`），确需写入传 `rawValue: true` |
| `pdf_open(path)` | 返回 pageCount/encrypted/title/pagesWithText/emptyPages/scanned |
| `pdf_text(page=0)` | 返回 `{ path, pageCount, page, text, charCount, hasText }` |
| `pdf_search(q, caseSensitive?)` | 返回 `{ path, pageCount, hits, total, returned, truncated }` |
| `pdf_outline()` | 返回 `[{ title, depth, page }]`；没有书签返回 `[]`，出错返回 `{ error }` |

写工具可带 `baseRev` + `openNonce` 做并发冲突检测；**传 `baseRev` 必须同时传 `openNonce`，且 `baseRev` 只接受 number**，否则返回 `INVALID_ARGUMENT`。错误统一带稳定 `code`：`NOT_FOUND` / `INVALID_ARGUMENT` / `CONFLICT` / `FORBIDDEN` / `PROXY_UNAVAILABLE` / `PROXY_TIMEOUT` / `PAYLOAD_TOO_LARGE` / `RANGE_OUT_OF_BOUNDS` / `PDF_ENCRYPTED` / `SAVE_BUSY` / `EXCEL_MERGE_LIMIT`；未归类错误是兜底的 `TOOL_ERROR`。写工具返回的 `path`/`sourcePath` 是打开的源文件，`outPath` 才是落盘目标：docx 固定 `corpus/out.docx`，xlsx 固定 `corpus/out.xlsx`。

`xlsx_write` 写普通文本和公式文本都会剥掉 XML 非法 C0 控制字符，`xlsx_read` 回显可能比输入少字符，属预期行为；公式文本的内存值与落盘一致。详见 [docs/MCP.md](docs/MCP.md)。

MCP 和 HTTP 共享同一份内存文档：AI 改完，浏览器刷新就能看到。不起 MCP 进程也能用 HTTP 代理：

```bash
curl -s http://127.0.0.1:7788/api/mcp \
  -H 'content-type: application/json' \
  -d '{"name":"doc_outline","args":{}}'
```

## 测试

`test/all.mjs` 自带隔离实例：自己拉临时端口和会话目录，不用先起 7788；单跑某个测试文件时，用 `DOCXAI_URL` 指向已启动的服务。

```bash
node test/all.mjs
```

`test/all.mjs` 跑 49 套（38 套单测 + 11 套 Playwright 端到端），覆盖：

- **docx**：解析/块区间、字节级往返、中文断行与避头尾、分页、表格、编辑与撤销、格式与颜色、插图 media+rels、富文本保真、保存安全、大文档
- **xlsx**：读写、合并单元格、样式/数字格式、公式、边界、性能、API 路由
- **pdf**：文本提取、边界页、大文件
- **MCP**：工具返回质量与文档状态一致性
- **安全**：写接口 CSRF/来源校验、路径穿越
- **端到端**：真实浏览器输入/IME、PDF 翻页、表格选区与复制粘贴、文件读写、无障碍

默认任何 SKIP 都算失败；确认要临时跳过用 `ALLOW_SKIP=1`。

跑全量前先装浏览器依赖（只跑纯 Node 单测可以跳过）：

```bash
npm install                 # 装 devDependencies 里的 Playwright
npx playwright install chromium
```

`test-clipboard`、`test-docx-large`、`test-format-ui`、`test-pdf-edge`、`test-pdf-large`、`test-persist`
以及全部 `e2e-*` 都需要 Playwright；缺了它们会以退出码 2 报「无法加载 Playwright」。

性能类断言（单键延迟、大文件打开/缩放）不写死绝对毫秒，改成「本机基线 × 2.0 + 产品硬上限」：
首次跑自动把本机实测记到 `test/.perf-baseline.json`，之后同一台机器比基线判退化；换机器或
确认是环境变慢而不是代码退化时，用 `DOCXAI_PERF_REBASELINE=1 node test/all.mjs` 重标。

## 交互

- 单击定位（点行末/行间空白会吸附，不会没反应）
- 拖拽选择，拖到边缘自动滚动
- 双击选词（汉字串 / 字母数字串），三击选整段
- 光标：2px 近黑，失焦变浅灰常亮；530ms 闪烁，组字时不闪

## 结构

```
core/           model.mjs（文档模型唯一权威定义） units.mjs（twip/EMU/px 换算）
                font.mjs（字体规格与测量）
server/         index.mjs（HTTP 7788 + 静态资源） mcp.mjs（MCP stdio + 进程内文档状态）
                zip.mjs（自研 ZIP 读写） docx-read.mjs / docx-write.mjs（docx 解析/回写）
                xlsx-read.mjs / xlsx-write.mjs（xlsx 解析/回写） pdf-read.mjs（pdf.js 文本提取）
web/            index.html（工作台三入口）
                docx.html + app.mjs / editor.mjs / layout.mjs / render.mjs
                xlsx.html + xlsx-app.mjs / xlsx-view.mjs
                pdf.html + pdf-app.mjs
                style-common.css（三页共用样式）
vendor/pdfjs/   pdf.js legacy 构建 + cmaps / standard_fonts（PDF 渲染与文本提取）
test/           all.mjs（全量回归入口）+ 49 套单测/端到端
corpus/         sample1.docx / sample1.xlsx / sample1.pdf 样例
                gen_sample.py / gen_samples.py 生成脚本；out.* 为回写产物
docs/           MCP.md（15 个工具的参数与 curl 示例）
```

## 已知边界

- 单 section；段内分节符没拆
- 表格单元格里的图片没建模（顶层段落图片已覆盖）
- 浮动图片（anchor）：读取和透传可以，一旦改了尺寸会退化成 inline
- WMF/EMF 能解析、能原样写回，但 Canvas 解不了，只显示占位框
- 多级编号支持读取与 `numberingText` 展示；修订（w:ins/w:del）不支持
- 批注只标引用点、不做侧栏；脚注只在文末排正文、不在页底；尾注只保留引用点，不解析尾注正文
- 文本框/图表/公式（OMML）是带标签的占位，不参与正文重排；公式读取只给 `formulaOnly: true`，不给计算结果
- 表格列宽读 `<w:tblGrid>`，`gridSpan` / `vMerge` 已接进排版；合并单元格跨页时按整块高度绘制、不拆页
- 真实输入法（候选框位置）需要人工在浏览器里验


## 三个模块

| 页面 | 能力 | 边界 |
|---|---|---|
| `/docx` | 分页 A4、中文断行/避头尾、格式工具栏、插图、列表多级编号、保存回写、MCP 寻址 | 单 section；批注只标引用点，脚注在文末；不支持修订；表格按整行分页 |
| `/xlsx` | Canvas 网格、合并单元格、样式/数字格式、公式（依赖图增量重算）、选区/编辑/公式栏、保存回写 | 无透视表/图表/条件格式/数据验证/填充柄 |
| `/pdf` | pdf.js 逐页渲染、翻页、缩放；Node 端文本提取供 AI | 不支持编辑正文（PDF 本身无段落模型） |

PDF 渲染两个坑（已修）：`page.render` 不能传 `transform: null`；浏览器端不能传 `disableFontFace:true`（CID 字体会静默空白）。
