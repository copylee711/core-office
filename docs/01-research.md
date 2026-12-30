# 01 · 自研范围与技术选择

## 需求依据与证据边界

前序对话《开源文档编辑项目》里，用户先描述了 8 核 8 GB、团队系统、三种 Office 文件预览与编辑、PDF 预览与批注，随后明确倾向独立仓库、AGPL、clean-room 深度定制。本轮增加三套中文界面参考。此前助手提出的 React、Axum、AI、WebGPU 都是备选，未列为交付条件。服务器是否与其他服务共用、空闲资源和实际文件分布仍待测。

[ranuts/document](https://github.com/ranuts/document#readme) 的 README、[NOTICE](https://github.com/ranuts/document/blob/main/NOTICE) 将编辑器归于 ONLYOFFICE sdkjs 和 web-apps，转换依赖 onlyoffice-x2t-wasm。其浏览器本地处理、嵌入方式和恢复副本对单人编辑有价值。网页里出现“协作”选项卡，不能证明它能接入主站权限、同步操作或持久保存。给定 saved 链接未能在研究工具中加载，未访问私有内容。界面依据用户的三张原图，未实测网页行为。

## 取舍

| 方案 | 可直接解决 | 对本项目的代价与结论 |
| --- | --- | --- |
| [ONLYOFFICE DocumentServer](https://github.com/ONLYOFFICE/DocumentServer) | 成套编辑、协作能力 | 若目标改为最快上线，可做独立部署对照。直接采用会改变独立内核目标，需另测常驻资源、授权和保存回调 |
| ranuts/document | 本地打开、编辑、另存、PDF、嵌入 | 最接近参考界面。只借鉴可观察行为，不移植编辑资源或转换器。两端同时上传完整文件会丢掉一方修改 |
| [SuperDoc](https://github.com/superdoc/docx-editor) | 专注 DOCX，提供可定制 UI 和文档 API | 可用公开样例对比分页及回写。引入整套编辑内核仍需另做表格、演示和统一协作语义 |
| 独立编辑模型 + 专用库 | 可掌握命令、可编辑范围、协作、文件保真和资源开销 | 推荐。前期承诺明确的格式子集，复杂文件显式降级。最大成本在分页、兼容和并发结构修改 |

不以上游的星数、演示、旧对话中的连接数或“某语言最快”作为容量证据。这里将独立实现界定为自研编辑器、界面、文件映射与协作集成，允许审查后使用通用库。若要求连公式求值也完全自研，则 IronCalc 仅作结果对照。

## 模块划分

| 建议目录 | 职责与候选 | 验证方式 |
| --- | --- | --- |
| crates/package | Rust，只读扫描 ZIP、OPC 关系图、按部件补丁写出。评估 [zip](https://github.com/zip-rs/zip2) 与 [quick-xml](https://github.com/tafia/quick-xml) | 同一语料运行原生与 WASM，比较部件清单、耗时、峰值和错误分类 |
| crates/word、sheet、slides | 三套独立模型，共享单位、主题色、资源索引和几何。分别输出布局行、网格块、场景对象 | 不经 HTML 或 Markdown 中转，跨格式共用命令外壳，保留各自的领域约束 |
| packages/editor、apps/playground | Vue 3 + TS 独立构建，同一组件库做 Ribbon、面板、菜单、快捷键。开发页用内存宿主模拟团队 | 主站仅进入编辑页才加载。比较独立页面和嵌入模式的首屏、输入、焦点和资源释放 |
| packages/worker、crates/cli | [Worker](https://developer.mozilla.org/en-US/docs/Web/API/Web_Workers_API/Using_web_workers) 负责解析、重排、重算。原生受限进程处理可信导入和导出 | 主线程只传增量、可转移缓冲区和可见对象。测跨边界复制，简单命令保留 TS 基线 |
| packages/sync、contracts | 命令、版本、能力、二进制协议和模拟宿主。主站适配留在 homepage | 用相同协议样本测试 TS、Python、Rust。先测已有 FastAPI，达到实测瓶颈再拆 Rust 服务 |

默认 Canvas 2D 画可视区域，DOM 提供真实输入、剪贴板、可访问文本和焦点。单线程 WASM 起步，无需更改全站跨源隔离设置。不能用画布缩放掩盖文字命中错误。中文排版先以浏览器测量作基准，再比较 [Parley](https://github.com/linebender/parley) 的行布局。参照 [Unicode 断行规则](https://www.unicode.org/reports/tr14/) 与 [中文排版需求](https://www.w3.org/TR/clreq/) 检查标点禁则、混排、字形回退。明确记录替代字体，缺字或换行有差异时提示用户。不得把本地专有字体打包发布。

## 格式保真策略

以 [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) 的词汇、OPC、兼容扩展及过渡特性为依据。按内容类型和关系定位主部件，识别 Strict / Transitional。初期仅对通过测试的 Transitional 子集开放编辑。分类结果随文档显示，导出前重新检查。

1. 导入保存不可变原包和摘要，记录每个 part 的类型、关系、命名空间和可编辑范围。无修改下载直接返回原始字节。
2. 为可编辑节点维护稳定 ID 与源范围映射，编辑仅标记受影响的节点和依赖部件。其余部件保留原始解压内容。一个段落内也可能有未知标签，不能因为修改了段落就整体重建。若关系、索引、扩展或签名无法安全保留，阻止对应操作或转只读。
3. 导出创建新包，核对关系完整性、未修改部件摘要、语义断言，再用 [Open XML SDK 校验器](https://learn.microsoft.com/en-us/office/open-xml/word/how-to-validate-a-word-processing-document) 对比源文件的错误基线。通过结构校验后仍需桌面应用重开与视觉比对。

| 格式 | 首轮可编辑目标 | 关键难题与降级 |
| --- | --- | --- |
| DOCX | 正文段落、字符样式、标题、列表、行内图、简单表格 | 先解析样式继承、编号、节和页边距。编辑从首个脏段落向后排，分页边界及后续状态一致才停止。域、修订、浮动图、脚注等无法可靠排版时标记近似预览，禁止破坏性写回 |
| XLSX | 多表、稀疏单元格、样式、矩形粘贴、基础公式 | 分开保存公式、值、缓存、格式和日期系统。评估 [IronCalc](https://github.com/ironcalc/IronCalc) 的 Rust/WASM 计算能力，限定函数白名单。未知公式及依赖标记未重算，禁止将旧缓存当新结果。结构编辑需验证引用迁移 |
| PPTX | 标题与正文、图片、基础形状、移动缩放、备注、顺序和静态放映 | 从母版、版式、主题继承，保留形状 ID、层序、变换和关系。组合、动画、SmartArt 先保留并锁定，无法还原则说明缺失 |
| PDF | [PDF.js](https://github.com/mozilla/pdf.js) 分页、文本层、搜索，团队高亮、墨迹和讨论 | 批注以原文件摘要、页、PDF 用户坐标、四边形或轨迹存储，处理 CropBox、旋转和缩放。先独立保存，另测 [PDF.js 保存路径](https://github.com/mozilla/pdf.js/blob/master/src/core/worker.js) 可承载的类型。线程回复不能无提示丢弃。扫描件仅区域批注，签名文件不改原件 |

## 同步与许可决策

[主站使用的 pycrdt](https://github.com/y-crdt/pycrdt) 与 [Yjs 增量同步](https://docs.yjs.dev/api/document-updates) 是正文首选，状态向量可减少重连流量。向量不表示服务端已落盘。备选 [Loro](https://github.com/loro-dev/loro) 适合试验可移动树和快照，但需重做现有协议适配。先用并发移动、撤销和快照大小对比，只有现有方案达不到要求时再切换。单元格、图形和 PDF 批注使用可校验的领域命令，详见 [02](02-integration.md)。

- 独立实现记录包含公开规范链接、用例来源、作者、依赖版本与许可证。只把外部可观察行为写入需求，开发者以规范和自制样本实现。禁止搬运上游源码、压缩包、图标、字体和商标。严格隔离若有要求，另设未接触上游实现的开发及审核人员。本次调研不构成正式隔离认证。
- 拟采用 AGPLv3。发布前明确 only 或 or-later，根目录放正式文本、版权及 NOTICE，保留组件和字体的单独声明。按 [AGPLv3 第 13 条](https://spdx.org/licenses/AGPL-3.0-only.html) 为远程交互用户显著提供部署版本的对应源码，包括必要构建脚本。界面“源码”链接指向可复现版本。
- 独立仓库或 HTTP 边界不能单独决定授权范围。发布前审查与主站组合方式、依赖分发和素材权限。只提供必要构建配置模板，排除密钥和团队数据。
