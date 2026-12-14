# 使用说明

docx-ai 是一个**完全离线、数据不出本机**的办公套件：文档（docx）、表格（xlsx）、PDF 三个工作台，
浏览器和 AI（MCP）是同一份内存文档的两个客户端。

- 不需要联网，不需要登录，不依赖任何云服务。
- 文档只在本机进程内存和 `corpus/` 目录之间读写。
- AI 改完，浏览器刷新就能看到，不用导出再导入。

---

## 一、环境要求

| 项 | 要求 |
|---|---|
| Node.js | 18 或更高（开发与验收用的是 Node 22 / 24） |
| 操作系统 | Windows / macOS / Linux |
| 浏览器 | Chrome / Edge / Firefox 近两年版本 |
| 第三方包 | **不需要**安装任何 npm 依赖，仓库自带 PDF.js |

可选：

- **Playwright**：只有跑浏览器端到端测试（`e2e-*`）才需要。
- **Python + reportlab**：只有重新生成性能测试用的 100 页 PDF 才需要。

---

## 二、三种启动方式

### 方式 1：源码运行（推荐）

```bash
git clone <仓库地址> docx-ai
cd docx-ai
node server/index.mjs
```

浏览器打开 <http://127.0.0.1:7788/>。

- 默认端口 7788；被占用时依次尝试 7789 → 7800。
- 启动后会自动打开浏览器，设 `DOCXAI_NO_OPEN=1` 可关闭。
- 只监听 `127.0.0.1`，局域网里的其他机器访问不到。

### 方式 2：便携包（Windows，无需安装 Node）

```bash
node tools/package-portable.mjs
# 产物：dist/docx-ai-portable.zip（自带 node.exe）
```

解压后双击 `start.bat` 即可。便携包不进仓库，因为里面有一份 88MB 的 `node.exe`。

### 方式 3：只跑 MCP（给 AI 用，不打开网页）

```bash
node server/mcp.mjs
```

这是 stdio 模式，一般由 AI 客户端（Claude Code 等）自动拉起，不需要手动执行。
它默认把工具调用代理到 `http://127.0.0.1:7788`，两个客户端因此共享同一份文档。

---

## 三、三个工作台

### 1. 文档 `/docx`

**打开文件**：首页点「文档」→ 打开本地 docx，或把文件拖进页面。也可以直接打开 `corpus/sample1.docx` 试手。

**编辑**

| 操作 | 方式 |
|---|---|
| 定位 | 单击；点行末/行间空白会自动吸附到最近位置 |
| 选词 / 选段 | 双击选词，三击选整段 |
| 拖拽选择 | 按住拖到边缘会自动滚动 |
| 撤销 / 重做 | `Ctrl+Z` / `Ctrl+Shift+Z` |
| 查找 | `Ctrl+F`（基于读屏文本层） |

**格式**：工具栏支持加粗 / 斜体 / 下划线（`Ctrl+B/I/U`）、字体、字号、字体颜色、段落对齐、
行距、首行缩进。有选区时只改选中字符，没有选区时改下一次输入。

**表格**：表格内可增删行列。

**插图**：插入图片会等比缩到正文宽度，并写回 docx 的 `media` + `rels`。

**页眉页脚**：支持 `PAGE` / `NUMPAGES` 域。

**保存回写**：只重写改动过的段落，未改动的 XML 原字节保留，避免整本文件被重新序列化。

**多标签**：靠 `rev` / `openNonce` 检测冲突；另一个标签改过之后你保存会收到提示，需要重新打开。

### 2. 表格 `/xlsx`

- Canvas 网格渲染，支持合并单元格、样式与数字格式。
- 公式：`SUM` / `AVERAGE` / `MIN` / `MAX` / `COUNT` / `COUNTA` / `COUNTBLANK` / `COUNTIF` / `SUMIF`
  与四则运算；条件聚合支持数值、比较符、文本与通配符、空/非空；跨表引用可用。
- 依赖图增量重算：改一格只重算受影响的部分（5 万公式全表对拍 0 差异）。
- 操作：区域复制粘贴（TSV / HTML）、`Ctrl+方向键` 跳边界、列宽拖动/双击自适应、
  插入行列、冻结窗格、多 sheet 切换。
- 保存回写原工作簿。

不支持的：透视表、图表、条件格式、数据验证、填充柄。

### 3. PDF `/pdf`

- 逐页惰性渲染，打开 100 页 PDF 只渲染视口附近的页。
- 翻页、缩放（100% / 120% 等）、打开本地 PDF。
- Node 端提供文本提取，AI 可以直接读正文。
- 扫描件（纯图片、无文本层）会明确提示「没有文本层」，不做 OCR。

---

## 四、让 AI 直接改文档（MCP）

### 4.1 它是什么

`server/mcp.mjs` 暴露 15 个工具，AI 可以直接定位段落、搜索、替换、插段、读表格、读 PDF 文本，
不用把整份文档倒进上下文。读写用的是同一份内存文档，所以 AI 改完浏览器刷新就能看到。

### 4.2 注册到 Claude Code

**项目级**：仓库根目录的 `.mcp.json` 已写好（相对路径指向 `server/mcp.mjs`），
在项目目录里启动 Claude Code 会自动加载。

如果你的客户端不按项目根解析相对路径，用绝对路径：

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

**用户级**（对所有项目生效）：

```bash
claude mcp add docx-ai -- node <克隆目录>/server/mcp.mjs
```

注册完**重开一个会话**，工具才会出现（新 server 只在会话启动时加载）。

### 4.3 典型工作流

```text
doc_open      corpus/sample1.docx      # 先打开，必须
doc_outline                            # 看结构
doc_search    q="苹果"                  # 定位
doc_replace_text  find="苹果" replace="红富士"
doc_insert_paragraph  afterBlockId="b6" text="新增一段"
doc_read      blockIds=["b2_h07hpw"]   # 读回确认
```

写工具会把结果落盘到固定路径：

- docx → `corpus/out.docx`
- xlsx → `corpus/out.xlsx`

返回里的 `path` / `sourcePath` 是打开的源文件，`outPath` 才是写出的文件。

### 4.4 两种运行状态

| 状态 | 表现 | 含义 |
|---|---|---|
| 正常 | 返回不带 `degraded` | stdio 代理到 7788，和浏览器共享文档 |
| 降级 | 返回带 `degraded: true` | 7788 没起，MCP 用自己进程内的本地 store；能读写，但浏览器看不到 |

降级时如果对应文档从未 `doc_open` 过，会返回 `PROXY_UNAVAILABLE`，提示你先 open 或先起服务。

### 4.5 路径白名单

`doc_open` / `xlsx_open` / `pdf_open` 默认只允许项目根目录内的路径。
要打开别处的文件，设环境变量（多条用 `;` 分隔）：

```bash
DOCXAI_ALLOW_DIRS="D:/docs;D:/reports" node server/mcp.mjs
```

### 4.6 错误码

| code | 含义 |
|---|---|
| `INVALID_ARGUMENT` | 参数缺失或类型不对（带 `field` 定位） |
| `NOT_FOUND` | 文件 / sheet / blockId 不存在 |
| `CONFLICT` | 文档已被别的进程改动，需要重新 open |
| `FORBIDDEN` | 路径越出白名单 / 来源校验失败 |
| `PROXY_UNAVAILABLE` | 7788 未启动且本地没有打开过该文档 |
| `PROXY_TIMEOUT` | 代理等待超时（服务端可能还在落盘，不要立刻重写） |
| `PAYLOAD_TOO_LARGE` | 请求体超限 |
| `RANGE_OUT_OF_BOUNDS` | 行列越界 |
| `PDF_ENCRYPTED` | PDF 有密码 |
| `SAVE_BUSY` | 另一个进程正在保存 |
| `EXCEL_MERGE_LIMIT` | 合并区域超过上限 |

完整参数、curl 示例见 [MCP.md](MCP.md)。

---

## 五、环境变量

| 变量 | 默认 | 作用 |
|---|---|---|
| `PORT` | `7788` | HTTP 端口（被占用自动往后找，最多 7800） |
| `DOCXAI_NO_OPEN` | 未设 | 设为 `1` 时启动不自动开浏览器 |
| `DOCXAI_SESSION_DIR` | `corpus/.session` | 会话快照目录（重启不丢样式/图片） |
| `DOCXAI_ALLOW_DIRS` | 仅项目根 | MCP 文件白名单，`;` 分隔 |
| `DOCX_AI_BASE` | `http://127.0.0.1:7788` | MCP 代理目标 |
| `DOCX_AI_PROXY` | 开 | 设为 `0` 强制本地模式（不推荐，会和网页脱节） |
| `DOCXAI_PERF_REBASELINE` | 未设 | 设为 `1` 重新标定性能测试的本机基线 |
| `DOCXAI_PERF_TOLERANCE` | `2.0` | 性能基线容忍倍数 |
| `PLAYWRIGHT_PATH` | 自动解析 | 指定 Playwright 模块入口（跑 e2e 时用） |

测试相关：`DOCXAI_URL`（指向已启动的服务）、`DOCXAI_TEST_PORT`、`DOCXAI_TEST_TIMEOUT_MS`、
`ALLOW_SKIP`、`E2E_TIMEOUT`、`HEADED`。

---

## 六、常见问题

**端口被占用？**
服务会自动往后找端口；看控制台打印的实际地址。也可以 `PORT=7790 node server/index.mjs`。

**MCP 返回 `PROXY_UNAVAILABLE`？**
先 `node server/index.mjs`，或者先调 `doc_open` / `xlsx_open` / `pdf_open`。

**AI 改了东西，浏览器没变？**
返回里带 `degraded: true` 就是降级模式，改动只在 MCP 进程里。起 7788 后重开会话。

**保存时提示冲突（409）？**
另一个标签/进程在你打开之后改过同一份文件。重新 `doc_open` 再改，不要直接覆盖。

**中文变成方块或断行奇怪？**
渲染依赖系统字体。优先用 Chrome / Edge；确认系统装了中文字体（宋体、黑体、微软雅黑等）。

**扫描版 PDF 读不出文字？**
它没有文本层，只显示「扫描件」提示；不做 OCR。

**公式显示缓存值或不计算？**
只实现了上面列出的那些函数；其他公式保留原文并显示缓存值。

**WMF / EMF 图片只显示占位框？**
格式能解析、能原样写回，但浏览器 Canvas 画不出来。

**测试里的 e2e 起不来？**
需要 Playwright：`npm i -D playwright`（或在项目上层目录安装），必要时用 `PLAYWRIGHT_PATH` 指定。

---

## 七、数据与隐私

- 服务只监听 `127.0.0.1`，读接口校验 Host / Origin / Sec-Fetch，写接口要求 JSON + 同源。
- 文档内容不上传任何地方；没有遥测。
- 会话快照（`corpus/.session/`）只在本机，删掉不影响使用。

---

## 八、已知边界

**docx**

- 单 section；段内分节符不拆。
- 批注只标引用点，不做侧栏；脚注排在文末而不是页底。
- 修订（`w:ins` / `w:del`）不支持。
- 文本框 / 图表 / 公式（OMML）是带标签的占位，不参与正文重排。
- 表格按整行分页，超高单行会溢出当前页；合并单元格跨页时按整块高度绘制，不拆页。
- 图文混排段落里只删图片或只删文字都安全，不会连另一半一起丢。
- 删图片不清理孤儿 media。

**xlsx**

- 无透视表、图表、条件格式、数据验证、填充柄。
- 公式函数只覆盖上面列出的集合，其余保留原公式并显示缓存值。

**PDF**

- 不支持编辑正文（PDF 没有段落模型）。
- 扫描件无 OCR。

**其他**

- 没有多人实时协同；多标签靠冲突检测 + 下载写回。
- 真实输入法候选框位置需要人工在浏览器里验证。

---

## 九、测试

```bash
node test/all.mjs        # 自带隔离实例，49 套，约 6 分钟
node test/all.mjs --keep # 保留实例调试
```

- 38 套单测 + 11 套 Playwright 端到端。
- 默认任何 `SKIP` 都算失败；确认要临时跳过用 `ALLOW_SKIP=1`。
- 性能断言用「本机基线 × 2.0 + 产品硬上限」：首次跑自动记录到 `test/.perf-baseline.json`，
  换机器或确认环境变慢时用 `DOCXAI_PERF_REBASELINE=1` 重标。

---

## 十、目录结构

```
core/          文档模型、单位换算、字体测量
server/        HTTP 服务、MCP、zip / docx / xlsx / pdf 解析与回写
web/           三个工作台的页面与前端逻辑
vendor/pdfjs/  PDF.js（渲染 + 文本提取，含 cmaps 与标准字体）
test/          49 套回归与端到端测试
tools/         便携包打包
corpus/        样例文档与性能测试素材
docs/          使用说明（本文）与 MCP 接口文档
```

---

## 许可

本项目尚未附带开源许可证。使用、分发或二次开发前请先联系作者确认。
