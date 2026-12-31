# Core Office

为 Copy Lee 团队空间设计的独立 Web Office 项目。目标是用中文桌面 Office 的交互方式协作编辑 DOCX、XLSX、PPTX，在线阅读和批注 PDF。

**开发预览 · AGPL-3.0-only**。中文文字、电子表格、演示草稿共用一个实时协作服务。工作区沿用熟悉的 Office 扩展名来标识类型，保存的是内部数据模型。还不能直接导入或写出原生 Office 文件。PDF、Rust/WASM 格式引擎及模型调用均在规划中。

[Word、Excel、PowerPoint 功能树与界面对照工作流](docs/09-office-workflow.md) 说明如何采集、排期、开发和验收。

接力开发先看 [Word 功能树与调研方法](docs/08-word-tree.md) 和 [Core 逐项清单](docs/word-tree/core.md)。[前期实测与样例](docs/07-word-handoff.md) 保留操作路径和历史基线。

## 本地运行

需要 Node.js 22.12+、npm、uv、Python 3.12–3.14。先构建再启动。前端改动后重新构建并刷新；Python 改动需重启。

~~~sh
uv sync --frozen
npm ci
npm run build
npm run dev
~~~

在不同标签打开同一文档的[负责人](http://127.0.0.1:8731/office/docx)、[编辑者](http://127.0.0.1:8731/office/docx?as=edit)和[只读成员](http://127.0.0.1:8731/office/docx?as=view)。另有[表格](http://127.0.0.1:8731/office/xlsx)与[演示](http://127.0.0.1:8731/office/pptx)。通过右上角分享入口打开不同演示身份。本地每种类型预建一份草稿，保存在 .data/demo.sqlite。演示服务仅限本机，不得代理到公网或写入真实团队资料。

1. 负责人输入一段文字。编辑成员选中文字，在左侧讨论面板添加批注，再切换右上角“建议”修改文字。负责人打开修订面板采纳。历史侧栏可以按人和位置查前后差异。
2. 用历史面板保存命名版本。修改后由负责人填写原因恢复。恢复会开启新一代会话，旧讨论和建议留在事件记录中。审阅申请需要其他编辑成员批准，正文一旦改变就失去通过标识。
3. 表格支持 26 列 × 100 行、公式栏和单列 SUM，例如 =SUM(A1:A5)。演示支持标题、副标题、备注和新增幻灯片。样式以整个正文、单元格或文本框为单位。未支持的工具保持禁用。

## 实现范围与验收

- Vue 3 + TypeScript，FastAPI WebSocket 和 SQLite。服务端按文档序号提交内容与事件，同一事务完成后才确认。丢失确认时以同一操作 ID 重试。正文依据单段差异合并不重叠的改动，重叠时保留待确认草稿。当前协议未使用 Yjs。只支持单个应用进程。
- 选区批注在前文变化后重新定位，引用被覆盖时提示失去位置。光标只在内存中传输。单元格和幻灯片字段使用版本前置条件。正文选择性撤销只处理能够安全重放的近期修改，其他字段有后续修改时拒绝覆盖。
- 历史按每页 40 条加载。所有者可以下载当前已加载的事件 JSON。Store.verify 校验本地事件链与正文重放，不提供第三方时间戳或防管理员改库保证。断线重试只存在于当前页面，关页可能丢失尚未确认的修改。
- 本轮应用层限制为正文 5 万字符、单格或演示文本框 4000 字符、单文档状态约 2 MB。历史尚未接入团队存储配额，事件内保留前后值，长文档会增加历史开销。未完成生产容量、灾备或真实跨设备验证。

~~~sh
uv run pytest -q
uv run ruff check
npm run build
npm run accept
~~~

浏览器验收默认使用本机 Chrome，可通过 BROWSER_CHANNEL 指定已安装的 Playwright 通道。脚本在临时库里启动独立服务并输出截图到 output/playwright。构建生成 /office-static/core-office-source.zip 和第三方许可说明，正式发布还需核对宿主集成的对应源码范围。

## 主站试接

相邻 homepage 仓库提供可选入口。默认关闭。在隔离测试环境将 core-office 根目录加入后端 PYTHONPATH，准备好 dist 和主站迁移后的 SQLite 数据库，再设置 COPYLEE_CORE_OFFICE=true。主站在其应用工厂挂载 office.web.install_homepage，团队页展示独立草稿列表。真实用户来自 Cookie，创建操作校验主站 CSRF，WebSocket 校验允许来源和团队角色。演示身份参数在此无效。

联调脚本 integration/test_homepage.py 使用主站测试库和测试账号。在 homepage/backend 下使用该仓库虚拟环境，将 core-office、homepage/backend 及其 tests 目录加入 PYTHONPATH，再运行 python -m pytest ../../core-office/integration/test_homepage.py。生产反向代理仍需为 /office/* 和 /office-static/* 配置路由，不能落回主站 SPA。当前开关仅供开发验收。

## 协作与留痕优先

从[团队协作与留痕设计](docs/05-collaboration.md)开始。选中一段文字、单元格、幻灯片对象或 PDF 批注，就能查到前后差异、作者、讨论、采纳者以及进入哪个定稿。已确认的内容与记录一同保存。历史可回放、撤销保护队友修改、撤权即时生效是首版验收条件。

## 后续目标

甲在团队盘选取《项目计划.docx》，创建协作副本并发给乙。两人同时修改中文段落，丙用只读身份旁观。负责人收回乙的编辑权，甲重新打开文档，导出到团队盘。原件保持不变，导出件能在桌面 Word 继续编辑。另用一份 PDF 验证多人圈注。

这个任务同时检验文件兼容、权限、实时同步、断线恢复和回存。先做最小全流程，再扩大工具栏和格式覆盖。

| 阅读顺序 | 解决的问题 |
| --- | --- |
| [05 · 核心协作设计，建议先读](docs/05-collaboration.md) | 如何共同编辑、追踪贡献、讨论、审批、恢复和核对导出 |
| [06 · 账户 Bot 与 AI 协作](docs/06-agents.md) | 私人助手、可选记忆、公共 Bot、模型网关、配额和双方授权的私信 |
| [01 · 调研与选型](docs/01-research.md) | 参考项目的底层是什么，哪些能力适合自研，哪些可用开源组件 |
| [02 · 主站接入与协作协议](docs/02-integration.md) | 主站改动位置、接口草案、权限、持久化、外部改写与恢复 |
| [03 · 编辑器交互规格](docs/03-editor.md) | 三张参考图的实测尺寸、分组、工作区、快捷键与协作状态 |
| [04 · 实施与验收](docs/04-delivery.md) | 首批任务、格式样本、8 核 8 GB 预算、灰度与回滚 |

建议技术路线为 Rust 负责格式与计算，WASM 在浏览器 Worker 中运行，Vue 3 + TypeScript 构建独立加载的界面。主站沿用团队登录、文件服务和 FastAPI，按格式选择同步方式。性能和兼容性结论以实测为准。
