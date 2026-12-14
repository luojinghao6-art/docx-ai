# docx-ai 发布说明 v0.1.0

AI 原生的本地办公套件：文档（docx）、表格（xlsx）、PDF。
文档活在内存里，浏览器和 AI（MCP）是它的两个客户端。

## 快速开始

开发方式：

```bash
node server/index.mjs
# 浏览器打开 http://127.0.0.1:7788/
```

便携方式（Windows，无需装 Node）：

```
解压 docx-ai-portable.zip
双击 start.bat
```

打包：`node tools/package-portable.mjs` → `dist/docx-ai-portable.zip`（约 40.5 MiB，以 `dist/docx-ai-portable.zip` 实际文件为准；本轮实测 42,497,384 字节，自带 node.exe）。

端口被占用会自动往后找（7788→7800），启动后自动开浏览器（`DOCXAI_NO_OPEN=1` 可关）。

## 三个模块

| 页面 | 能力 |
|---|---|
| `/docx` | A4 分页虚拟渲染、中文断行/避头尾、中西文 0.25em、段落对齐/行距/首行缩进、加粗斜体下划线颜色字体字号、表格增删行列、插入图片、列表多级编号、页眉页脚与 PAGE/NUMPAGES、复制剪切粘贴（HTML）、撤销成组、查找（Ctrl+F 经读屏文本层）、打开/下载/新建/拖拽、MCP 寻址 |
| `/xlsx` | Canvas 网格、合并单元格、样式与数字格式、公式（依赖图增量重算）、区域复制粘贴（TSV/HTML）、Ctrl+方向键、列宽拖动/双击自适应、插入行列、冻结窗格、格式工具栏、多 sheet、按需分页加载、保存回写 |
| `/pdf` | 逐页惰性渲染、翻页/缩放、打开本地 PDF、扫描件提示、Node 端文本提取（AI 可读） |

## 实测数据

| 场景 | 数字 |
|---|---|
| 131 页 docx 首屏 | 215ms |
| 131 页 docx 单键延迟 | p90 ≈ 6ms，无长任务 |
| 100 页 PDF 打开 | 175–207ms，首屏位图约 20MB |
| 5 万行 xlsx 打开 | 227ms，接口 1.21MB（gzip 114KB）/ 约 35ms |
| xlsx 改一格增量重算 | 0.014ms（5 万公式全表对拍 0 差异） |
| 撤销栈 | 连续 100 字仅一条历史，堆 +1.9MB |
| 便携包 | 目录 109MB，zip 约 40.5 MiB（本轮实测 42,497,384 字节，重打后以 dist 实际文件为准），冷启动约 570ms |

## 测试

```bash
node test/all.mjs        # 自带隔离实例，49 套，约 117 秒
node test/all.mjs --keep # 保留实例调试
```

49 套覆盖：解析/往返/排版/编辑/格式/图片/大文档/PDF/表格/保存安全/安全/状态卫生/MCP 质量/MCP 安全/跨进程保存锁/路径越根/加密 PDF/公式错误语义/持久化/中日韩排版/剪贴板/启动器/富对象/页眉页脚，以及 11 套 Playwright 端到端（38 套单测，共 49 套）。
连续三遍 0 FAIL / 0 SKIP，无 flaky。

## MCP

项目根有 `.mcp.json`（已修正为合法 JSON）。全局注册：

```bash
claude mcp add docx-ai -- node <克隆目录>/server/mcp.mjs
```

15 个工具，详见 `docs/MCP.md`。`doc_open`/`xlsx_open`/`pdf_open` 默认只允许项目目录，可用 `DOCXAI_ALLOW_DIRS`（`;` 分隔）扩展。

> MCP 契约变更见 `CHANGELOG.md`：本轮改造了 `doc_outline`、三个 `*_search`、`doc_read`、写工具的并发闸与返回字段，接入方需按新结构迁移。

> 第 3 轮（2026-12-06）不改字段，只收紧行为：409 冲突文案改为中文（`code` / `reason` / `currentRev` 不变）；`xlsx_read` 的内存值与落盘一致地剥非法控制字符，256KB 截断后 `formulas[]` 只保留 `range` 内条目；`xlsx_write` 默认拒绝 `=cmd|` / `DDE(` / `HYPERLINK(` 形态的公式注入，确需写入传 `rawValue:true`。

## 已知边界

- docx：单 section（段内分节符不拆）；文本框/图表是带标签的占位；公式（OMML）只显示占位；批注只有引用点不做侧栏；脚注排在文末不做页底。
- xlsx：无图表/透视表/条件格式/数据验证；公式函数覆盖 SUM/AVERAGE/MIN/MAX/COUNT/COUNTA/COUNTBLANK/COUNTIF/SUMIF 与四则（条件聚合支持数值、比较符、文本/通配符、空/非空），布尔字面量与 `t="d"` 日期按 Excel 语义，其余保留原公式并显示缓存值。
- PDF：不支持编辑正文（PDF 无段落模型）；扫描件无 OCR。
- 协同：没有多人实时协同；多标签靠 rev/nonce 冲突检测 + 下载写回。
- 安全：服务默认只监听 127.0.0.1，读接口校验 Host/Origin，写接口要求 JSON + 同源。

## 目录

```
core/     文档模型、单位、字体、统计
server/   zip / docx / xlsx / pdf 解析与回写、HTTP、MCP、会话
web/      docx / xlsx / pdf 三页与编辑器
vendor/   pdf.js（含 legacy 与字体/CMap）
test/     49 套回归
tools/    便携包打包
```

迭代过程与每轮修了什么，见 `ITERATION.md`。
