# 迭代日志

规矩：每轮 5 个评估 agent（只诊断、给补丁），由主控统一落地；每轮结束跑全量回归，挂一条不进下一轮。

## 全量回归基线

```
node test/test-read.mjs       通过
node test/roundtrip.mjs       13 PASS
node test/test-layout.mjs     ALL CHECKS PASSED
node test/test-editor.mjs     48 PASS
node test/test-format.mjs     21 PASS
node test/test-image.mjs      21 PASS
node test/test-pdf.mjs        PASS
node test/test-xlsx-read.mjs  13/13
node test/test-xlsx-write.mjs 39 checks
e2e-input (docx)              33 PASS
e2e-pdf                       8 PASS
e2e-xlsx                      10 PASS
```

## 轮次

| 轮 | 方向 | 结果 |
|---|---|---|
| R1 | 正确性与边界 | 修复 26 项确定性 bug：docx 5（带图段落丢图/表格重建/悬挂缩进/控制字符/显式关闭格式）、xlsx 5（共享公式/隐藏行列/公式缓存/无r格/t="d"）、保存 5（原子写/串行队列/docId/空文档/备份）、编辑 5（跨段删除/选区格式/无变化切run/IME/Esc）、PDF 6（双渲/双栏/上下标/旋转页/密码/像素断言）。全量 18 项测试全绿 |

| R2 | 安全 / 性能 / 交互 / MCP / 代码质量 | 安全 23 项（绑定 127.0.0.1、路径围栏、ZIP 炸弹、合并区上限、CSRF/Origin、错误脱敏）；交互 34 项（返回工作台、xlsx 焦点保持与撤销、错误层、未保存提醒、顶栏统一）；MCP 27 项（stdout 污染、锚点校验、limit、降级语义、schema）；死代码清理；性能实测暴露 docx>57 页整篇空白、xlsx 改一格 618ms、pdf 100 页 1GB |

| R3 | 性能架构 | docx 分页虚拟化 930→27ms/键、131 页正常；PDF 惰性渲染 1.8s→207ms、1.06GB→20MB；xlsx 依赖图 602→0.015ms、5 万格对拍 0 差异；/api/xlsx 67MB→1.21MB（gzip 114KB）/35ms + 行分页；撤销栈 1.08GB→106MB。全量 26 套通过 |

| R4 | 功能缺口 / 兼容性 / 无障碍 / 产品完整性 | 文件进出入（open/export/new/拖拽/最近文件）；docx 段落对齐/行距/首行缩进、表格增删行列；兼容性硬伤（w:u=none、Content_Types 顺序、tblGrid、gridSpan 往返）；统一错误层+重试；sr-only 文本层让读屏与 Ctrl+F 可用；focus-visible/对比度。全量 28 套通过 |

| R5 | 排版 / 列表 / 持久化 / 测试质量 | 中西文 0.25em、行高 1.3、firstLineChars、～％禁则、列表多级编号；会话恢复（重启不丢 styles/media）、baseRev 409、IndexedDB 草稿恢复、tmp 清理、health pid；测试去假通过并补 test-compat/api-routes。全量 30 套通过 |

| R6 | 长时 / 富对象 / 交互 / 部署 / 文档 | 剪贴板（HTML/TSV）、撤销成组、表格 Tab、富对象 keepInline 保真、端口回退与 start.bat/sh、MCP 工作区白名单、人话错误、README+docs/MCP.md+页面引导、vendor 91→28MB、长时无泄漏（仅补页 canvas 回收）。全量 32 套通过 |

| R7 | 状态卫生 / 兼容 / 性能 / 富对象 / 页眉方案 | docx 每键 p90 12.9→6ms 无长任务；下划线显式关闭；富对象可见（链接/公式/脚注/文本框/批注/图表）；docId 内容哈希+openNonce+rev 双闸；413 先排空不 RST；xlsx sourceHash 会话校验；页眉页脚实施清单。全量 35 套通过 |

| R8 | 页眉页脚 / nonce / 终评 / 安全 / 便携 | 页眉页脚+PAGE/NUMPAGES（35 测试）；前端 baseNonce 与 409 分流（19 e2e）；产品终评 5 项缺口；安全复查发现读接口 DNS rebinding；便携包实测 109MB/40MB zip/570ms。全量 36 套 |

| R9 | 安全 / 产品正确性 / 表格格式 / 测试隔离 | 读接口 Host/Origin/Sec-Fetch 三闸、export nonce、docId HMAC；保存诚实与 pendingDownload/写回句柄；PDF 打开真实文件与扫描件横幅；AI 改动 2s 自动刷新；写入护栏错误码；xlsx 格式工具栏+插行+冻结+styles.xml 去重追加；测试自起隔离实例。全量 39 套 |

| R10 | 总验收 / 打包 / 发布 | 最终回归 40/40（隔离实例，连跑三遍无 flaky）；便携包实测 109MB/41MB zip/570ms；四页截图验收；清理测试污染的会话快照并复验（标题重复是脏 session 不是 bug）；发布说明 RELEASE.md。 |
