# 08 · Word 功能树和差距记录

2026-12-31 · 交给后续开发者。以中文 Word 网页版为交互参照，桌面 Word 用于发现深层功能，Writer 用于补充分类。优先保证真实编辑、协作、重载和导出。本文没有重新操作线上文档。

**从 [Core 功能树](word-tree/core.md) 选一项**，按编号查 [截图索引](word-tree/screens.tsv) 和 [此前实测](07-word-handoff.md)。初次接手建议先查 R05、C02、C01。跨产品流程见 [09](09-office-workflow.md)。直接打开 [功能对照页](word-tree/explorer.html) 即可离线搜索。要将本机截图挂接到节点，在仓库根执行 `uv run python scripts/word_tree.py`，打开 `output/tree/word.html` 可全文搜索、切换四套索引、点编号、筛有图节点。文件只在本机使用，不上传。

## 树的范围

| 数据 | 本轮收录 | 可以回答的问题 |
|---|---|---|
| [Core 维护表](word-tree/core.tsv) | 222 个节点，38 回归、40 部分、144 待核 | 一个节点可含多个动作。覆盖当前盘点的主要编辑链路和计划项，不是所有按钮数量 |
| [Word Web 快照](word-tree/web.tsv) | 8 个选项卡 175 条，全部关联到 Core 节点或待辨认项 | 2026-12-31 Skydive 简化功能区的可见入口，71 条带弹出标记，15 条禁用，9 条无标签，状态可重叠 |
| [Microsoft 365 Word](word-tree/desktop.tsv) | 固定版工作表全部 5,638 行，2,570 个不同非空标识，199 行名称为空 | 查命令、上下文及父菜单。当前 Core 表显式关联 527 个不同桌面标识，其他留作候选 |
| [LibreOffice Writer](word-tree/writer.tsv) | 11 个顶层菜单，556 条菜单或命令路径 | 查另一种分组、发现跨菜单关联，未采工具栏和动态菜单 |
| [图片关联](word-tree/screens.tsv) | 47 张关联 41 个节点，含 44 张 Core 本地验收图、1 张网页菜单、2 张桌面样式图 | 一图多节点，宽窄屏可分别留图。有关联不代表做过同状态比较 |

**回归**表示当前源码或旧验收有对应路径，本轮尚未验证效果。**部分**表示看到范围或行为差异。**待核**含外部候选和未辨认项。只有带版本、样例和测试结果的节点才可升为已验。P0 是内容正确性、协作风险或正在收尾的核心路径，P1 是论文和排版链路，P2 是操作细节，P3 是扩展评估。不要把当前分布换算为产品完成率。

### 补录与查漏

第二批扩展到 17 个分支。N10–N12 和 B01–B06 拆解页码与分节，C07–C20 覆盖域、目录、注释、文献与编号，R11–R22 拆解审阅，T12–T22 和 I06–I17 补齐对象上下文。新增邮件、设计、墨迹与对象、开发工具等候选，优先级表示开发建议。扩展节点来自桌面候选，未逐项确认网页版或本地可用性。

[中文控件名称](word-tree/zh.tsv) 来自本机 Word 16.0.20625，界面语言 2052。新建独立空实例，按非空公开标识调用 CommandBars.GetLabelMso，仅取菜单标签，去除零宽字符，未打开文档或执行命令。2,239 个标识有中文界面返回值（部分仍为英文），其余 331 个保留原标识。相同译名仍显示对应 ID。无名称行保留来源行号。桌面页可展开原表全部入口，通过原分组和父控件追查尚未分配给 Core 的命令。下一批先查未关联的右键、非功能区及旧版对象，不能用大类批量标记已支持。

[records.js](word-tree/records.js) 是可离线打开的数据副本，随清单重新生成并一同提交。图片路径单独写到忽略目录 output/tree/photos.js。提交前在不加载该文件的环境打开 explorer.html，确保四页数据仍然可查。

### 网页版采集

| 选项卡 | 记录 | 弹出标记 | 禁用 | 无标签 |
|---|---:|---:|---:|---:|
| 开始 | 48 | 18 | 0 | 1 |
| 插入 | 17 | 9 | 3 | 0 |
| 布局 | 22 | 10 | 2 | 4 |
| 引用 | 6 | 4 | 0 | 0 |
| 审阅 | 27 | 12 | 6 | 0 |
| 视图 | 14 | 2 | 2 | 2 |
| 帮助 | 7 | 2 | 0 | 0 |
| 表格 | 34 | 14 | 2 | 2 |

原始材料来自用户桌面 Skydive 的《新建 Markdown File.md》和同目录 Word-web-ribbon-snapshot.json。只提取控件元数据，保留拆分按钮、同名入口、无标签项和当前禁用状态。Web 列中 Home:5,7-10 表示本次“开始”选项卡第 5、7 至 10 项。位置仅用于定位此版本，不能跨版本按序号合并。L06、T08 中的步进框按邻近区域暂归类，X01 保留未辨认项。

**下一次浏览器采集**先补文件、图片、公式、页眉页脚、批注和正文右键，再从 71 个可展开候选里去掉已核实项、相同的功能区显示菜单和重复溢出项。用同一合成文档按空文档、选文字、表格普通格/合并格、浮动图、已有公式、待决修订、只读切换。每次仅扫描当前可见区域，另记新出现的浮层、模态框或窗格。图标没有文字时核可访问名称、提示与真实作用。不从账号专属加载项推断产品默认配置。

### 桌面和开源参考

微软 [Office Fluent 控件库](https://github.com/OfficeDev/office-fluent-ui-command-identifiers) 提供可批量读取的工作表。[固定版本、原文件哈希与各页统计](word-tree/index.md) 可追溯。工作表按单元格坐标解析，空白父级不会造成列错位。保留 Tab Set、Tab、Group/Context Menu、两级父控件、类型和 Policy ID。未填父级时不凭相邻行补路径。普通页、上下文页、后台、快速访问、右键菜单、非功能区命令需分开看。右键范围有 1,155 条，非功能区 977 条。重复命令保留所有位置。不能由这些记录推断弹窗默认值、许可、当前部署、中文译名或网页版是否支持。

| 节点 | 桌面线索 | Writer 线索 | 核验重点 |
|---|---|---|---|
| C01 | TabReferences → GroupTableOfContents → TableOfContentsUpdate | InsertMenu → IndexesMenu → InsertMultiIndex | 对象、更新与删除三个动作分别测 |
| C02 | FootnoteInsert、FootnoteEndnoteDialog | InsertFootnote、EditFootnote | 正文标号、注释编辑和页底排版分别测 |
| C05 | CaptionInsert、CrossReferenceInsert | InsertCaptionDialog、InsertReferenceField | 目标稳定性、编号刷新、删除后的反馈 |
| T06/T07 | TabTableToolsLayout → MergeCells / SplitCells | TableMenu → MergeCells / SplitCell | 显示跨度、内容归属和撤销 |
| I01/I02 | TextWrapGallery、TextWrappingBehindText | AnchorMenu、WrapMenu | 位置和文字避让分开建模 |
| R04–R06 | ReviewTrackChangesMenu、ReviewDisplayForReview | ChangesMenu、ShowTrackedChanges | 记录、显示和处理权限分开实现 |

用 [微软网页与桌面功能对照](https://support.microsoft.com/en-us/word/word-features-comparison-word-for-the-web-vs-desktop.) 核查范围，例如网页表格排序和桌面文字表格互转应拆开。用 [Word 快捷键](https://support.microsoft.com/en-us/accessibility/word/keyboard-shortcuts-in-word) 补键盘路径。[Writer 菜单说明](https://help.libreoffice.org/latest/en-US/text/swriter/main0100.html) 可对照上游菜单 XML。不复制第三方界面资产、实现或私有文件。

## 本轮回归与复现

执行 `npm run build` 后运行 `npm run accept -- --word-cases`。用临时库的三种身份检查 R05，编辑者的空单元格建议在刷新后原位可见，只读端在采纳前保持为空。拒绝后内容消失，采纳后同步，撤销本人后续的另一格编辑保留已采纳文字。原先 8731 上的丢失问题在当前构建未复现。采纳决定本身不在个人编辑撤销栈。

N08/N10–12 复测了六位置菜单、总页数、罗马数字从 7 开始、窄屏取消与删除。用两页合成文档在桌面 Word 16.0.20625 更新页眉域，显示 VII / 2。编辑正文并重存时 Word 省略了默认左对齐，现已按独立域段落恢复左对齐。测试含六位置与五种非默认格式的交叉组合。单节限制仍在。

N05 同段插入两条链接，验证浮层打开时正文纵坐标不变、编辑后另一端同步、移除第一条后第二条仍存在。复制用测试替身核对目标地址，未写系统剪贴板。

T03/T04/T06/T07/T08/T21 运行 `npm run accept -- --table-cases` 在 1440×900 与 390×844 完成双端回归：整列选择与列级对齐同步、`DeleteCellDialog` 居中弹窗（左移、上移、整行、整列及撤销保护）、普通格默认 2×1 与两行合并格默认 2×2 改 1×2 拆分、Tab 跳过 `vmerge-continue` 续行、厘米行高/列宽输入、分布行/分布列与刷新持久化，并导出 `output/playwright/table-edited.docx` 校验 `w:trHeight` 与非等宽 `w:tcW` 再导入一致。`tests/test_word.py::test_table_row_height_and_column_width_roundtrip` 已覆盖边界与往返。桌面 Word 实开与官方网页版表格弹窗同状态对照待补（内置浏览器当前无法访问 `word-edit.officeapps.live.com` 跨站框架）。

I01–I05 运行 `npm run accept -- --image-cases` 在 1440×900 与 390×844 完成双端回归：六种环绕切换与底层图片芯片重选、75%/100%/150% 三倍率浮动拖拽单次提交、中途中止 `Esc` 不入历史、`图片属性` 窗格宽高/解锁纵横比/旋转角度/透明度（`a:alphaModFix`）/四边裁剪偏移/边框/替换文字及重置图片保留原图，并导出 `output/playwright/image-edited.docx` 校验原生 `wp:anchor`、`wp:wrapNone`、`a:srcRect`、`a:ln`、`a:alphaModFix`、`wp:docPr/@descr` 往返一致。

E01–E07 运行 `npm run accept -- --equation-cases` 在 1440×900 与 390×844 完成双端回归：十类结构+矩阵+常用公式展示、虚线空槽占位与 `Tab` 跳槽嵌套插入、面板内撤销重做、最近使用的结构与符号分离展示、双击选区回填原地更新不重复、同事并发修改时过期选区拦截，并导出 `output/playwright/equation-edited.docx` 校验 `m:oMath`/`m:limLow`/`m:d`/`m:acc`/`m:nary`/`m:sPre` 原生 OMML 往返一致。

L01–L04/L06/H08/H10 运行 `npm run accept -- --layout-cases` 在 1440×900 与 390×844 完成双端回归：页面设置弹窗四边厘米页边距、`Legal`/`Executive`/自定义厘米纸张尺寸、偏左/偏右非等宽两栏与栏间距/栏间分隔线、独立分栏符（区分段前分页，表格内禁止插入）、布局页左/右缩进与段前后快捷控件、高级段落弹窗（右侧缩进、悬挂缩进、最小值/固定值磅行距、同样式段间不加距）以及独立 `TabsDialog` 制表位弹窗（厘米位置、左/中/右/小数点对齐、点/虚/下划线前导符、默认制表位与清除），并导出 `output/playwright/layout-edited.docx` 校验 `w:cols`/`w:sep="1"`/`w:equalWidth="0"`/`w:br w:type="column"`/`w:lineRule="exact"`/`w:contextualSpacing`/`w:tabs`/`w:defaultTabStop` 往返一致。`tests/test_word.py::test_layout_columns_breaks_spacing_and_tabs_roundtrip` 已覆盖边界与往返。

C03/N07/B04/H06/H22/H23 运行 `npm run accept -- --structure-cases` 在 1440×900 与 390×844 完成双端回归：原生独立尾注对象（`word/endnotes.xml` + `w:endnoteReference`，小写罗马数字与脚注阿拉伯数字完全分离、文末独立尾注区、前后导航与编辑、交叉引用支持）、首页不同与奇偶页不同页眉页脚（三页文档首页专属页眉且隐藏首页页码、偶数页/奇数页相位切换、`w:titlePg` + `w:evenAndOddHeaders` 往返）、编号列表自定义起始值（1–9999）与重新开始于 1 / 继续编号（宽窄屏均可通过编号库或窄屏更多工具触发，`w:startOverride` 往返），并导出 `output/playwright/structure-edited.docx` 验证再导入一致。`tests/test_word.py::test_endnotes_diff_headers_and_list_start_roundtrip` 已覆盖边界与往返。

C05/C17/N14/R03/R13/R14 运行 `npm run accept -- --ref-comment-cases` 在 1440×900 与 390×844 完成双端回归：图表目录按图/表/公式标签过滤、显示页码与前导符、点击跳转与自动更新（`TOC \c` 往返），书签创建（含重名/格式/内部前缀校验）、按位置与名称排序、定位跳转、交叉引用与删除后不损正文并触发引用失效提示（`w:bookmarkStart`/`w:bookmarkEnd` 往返），批注在审阅功能区与讨论窗格的上一条/下一条导航与正文锚点高亮联动、单条删除与带二次确认的已解决/当前显示项作用域删除（写入审阅历史并受角色与加入时间边界约束），以及原生 `word/comments.xml` + `word/commentsExtended.xml`（含回复与 `done="1"` 已解决状态）的导出与再导入往返（`output/playwright/ref-comments-edited.docx`）。`tests/test_word.py::test_tof_bookmarks_and_native_comments_roundtrip` 与 `tests/test_store.py::test_comment_delete_permissions_and_docx_import_comments` 已覆盖边界、权限与往返。

L08/B03/N12 运行 `npm run accept -- --section-cases` 在 1440×900 与 390×844 完成双端回归：下一页与连续分节符（表格内禁止插入）、按节独立页面设置（方向、分栏、`链接到上一节` 开关、独立页眉/页脚、按节页码格式与续前节/起始页码重启），并导出 `output/playwright/section-edited.docx` 验证 `w:sectPr`、`w:val="continuous"`、`is_linked_to_previous` 与按节 `w:pgNumType` 往返一致。`tests/test_word.py::test_multi_section_breaks_headers_and_page_numbers_roundtrip` 已覆盖边界与往返。

T15/T16/I12/H28 运行 `npm run accept -- --advanced-edit-cases` 在 1440×900 与 390×844 完成双端回归：高级查找替换（特殊字符 `^p`/`^t`/`^#`/`^$`、正则、仅所选内容替换）与多目标定位（页/节/标题/书签/表格/脚注/尾注），浮动图片“随文字移动”与“在页面上固定位置”切换（保留当前坐标且前插段落不位移，`wp:positionV/@relativeFrom="page"` 往返），表格自动调整（内容/窗口/固定列宽，`w:tblLayout` + `w:tblW` 往返）与跨页重复表头（纯装饰克隆不污染正文与选区，`w:tblHeader` 往返），并导出 `output/playwright/advanced-edit.docx` 验证往返一致。`tests/test_word.py::test_table_fit_repeat_header_and_image_page_anchor_roundtrip` 已覆盖边界与往返。

H24/H26/C07/C08/C13/C15 运行 `npm run accept -- --academic-cases` 在 1440×900 与 390×844 完成双端回归：多级标题自动编号（`1 / 1.1`、`第1章 / 1.1`、`I. / A.`）联动画布、大纲与目录，自定义段落样式新建/重命名/重定义/删除与应用（`w:style customStyle` 往返），域插入与代码/结果分离存储、`Alt+F9` 切换域代码、锁定域（`w:fldLock="true"`）防更新与解除链接转纯文本，脚注/尾注单条与单事务批量互换及编号格式/起始值（`w:footnotePr`/`w:endnotePr` 往返），以及文献作者-年份制与顺序编码制 `[1]` 切换与文末参考文献同步更新，并导出 `output/playwright/academic-edited.docx` 验证往返一致。`tests/test_word.py::test_multilevel_custom_styles_fields_notes_and_cite_style_roundtrip` 已覆盖边界与往返。

R15–R17/R19–R20 运行 `npm run accept -- --review-refine-cases` 在 1440×900 与 390×844 完成双端多人回归：所有者服务端强制“锁定跟踪修订”（`track_lock` 事务拦截正文直接 `set` 并强制协作端进入建议模式），审阅“显示标记”按插入/删除、格式更改与特定审阅人纯视图筛选（不改变待决建议），批注框/嵌入/仅格式三种视图切换，以及接受/拒绝当前、显示的所有修订与全部并停止跟踪。`tests/test_store.py::test_track_lock_enforces_suggest_mode_server_side` 已覆盖权限与防绕过校验。

## 建议开发顺序

### 第一批，复测内容问题

1. **R05 空单元格插入修订**。Skydive 在本地 8731 的所有标记下看到保存后空格只剩侧栏卡片，网页原位保留红字，点击有作者和操作。用两名成员各开一页，空格输入、非空格替换、段落对照。检查保存前后、刷新、切换标记、逐条接受与拒绝。建议文本不能进入已确认正文或被重复显示。关注 [Word.vue](../src/Word.vue) 的正文差异到单元格位置映射及 [Review.vue](../src/Review.vue)。新代码已有气泡和跟踪范围，需先复测。
2. **C02 脚注顺序**。在第二页插入后回第一页再插，旧注变为 2，普通文字 [1] 不计数。页脚区与正文上标可打开底部编辑窗口。长注跨页和分节重启编号仍待实现。
3. **C01/C11 目录**。目录为单独对象，读取标题 1–6 的大纲级别，不把“目录”本身计为标题。正文变化时自动重算，也可用右键或 F9 更新。后续要处理长目录跨页及仅更新页码。

#### 论文样例与验收

运行 `npm run build`、`npm run accept -- --paper`。独立测试库导入两页合成论文《校园步行网络研究》，在 1440×900 和 390×844 逐项操作。检查大纲层级过滤、标题 1 改成 20 磅居中、脚注逆序插入、切换与编辑、插入图题注、标题文字与页码引用、标题改名、只读同步和刷新。窄屏通过状态栏缩放菜单选页面宽度。截图以 `paper-动作-宽度.png` 关联 H12、C01、C02、C05、C11、C16、C18。仅 Core 有两种宽度的自动截图。对照材料为先前的网页版操作记录、桌面修改样式截图及微软的[目录](https://support.microsoft.com/zh-cn/word/training/insert-a-table-of-contents)、[交叉引用](https://support.microsoft.com/en-gb/word/create-a-cross-reference?rs=en-gb)说明。

导出到本机 `output/playwright/paper-edited.docx`。用 Word 16 单独打开副本，更新域及目录、保存、再导入。检查两个脚注、一个目录、标题 1 的定义、图题注、指向同一标题的 REF 和 PAGEREF。对照结果应为“2 方法与材料”和第 2 页。Word 可把题注标签和空格拆成两个 run、对调同起点书签、删除零缩进，读取时按语义匹配。自动测试见 `tests/test_paper.py`。桌面往返使用合成样例，复杂第三方模板仍需独立验证。

### 第二批，核实现有改动，再决定补什么

- **第二批（表格 T03/T04/T06–T08/T21、图片 I01–I05、公式 E01–E07）已全部完成本地实现与 1440/390 双端专项验收**（`--table-cases`、`--image-cases`、`--equation-cases`）。后续可在桌面 Word 实开 `table-edited.docx`、`image-edited.docx`、`equation-edited.docx` 复核跨端重存，并直接转入第三批布局与段落链路（`L01` 厘米页边距自定义、`L02` 纸张尺寸扩展、`L03`/`L04` 分栏与分隔符、`H08`/`H10` 段落高级间距与制表位）。

### 第三批，布局、段落与高级文档链路

- **Word 全部 P0（15 项）与全部 P1（67 项）待核节点已清零**：第三批涵盖 `L01`–`L04`、`L06`、`H08`、`H10`（`--layout-cases`）、`C03`/`N07`/`B04`/`H06`/`H22`/`H23`（`--structure-cases`）、`C17`/`N14`/`R03`/`R13`/`R14`（`--ref-comment-cases`）、`L08`/`B03`/`N12`（`--section-cases`）、`T15`/`T16`/`I12`/`H28`（`--advanced-edit-cases`）、`H24`/`H26`/`C07`/`C08`/`C13`/`C15`（`--academic-cases`）以及 `R15`–`R17`/`R19`–`R20`（`--review-refine-cases`）均已通过 1440/390 双端验收与后端单测。接下来按 [09-office-workflow.md](09-office-workflow.md) 推进 Excel 与 PowerPoint 功能树建档及核心能力落地。

## 更新数据

在仓库根目录运行。普通维护只需第一条。截图默认读取 output/playwright 和当前用户 OneDrive/Desktop，可用 --desktop 指定另一个目录。图片尺寸来自 PNG 文件头，裁图尺寸不等于视口。HTML 含本机路径，图片缺失仍能生成文字树。团队共享只提交脱敏清单和代码。

~~~powershell
uv run python scripts/word_tree.py
# 刷新公开索引时才需下载，固定版本见脚本
New-Item -ItemType Directory -Force output/tree | Out-Null
uv run python scripts/word_inventory.py --urls | ForEach-Object {
    $name, $url = $_ -split ' ', 2
    Invoke-WebRequest -Uri $url -OutFile (Join-Path output/tree $name)
}
uv run python scripts/word_inventory.py
# 新快照先生成候选文件，按语义比较，不能原位覆盖
uv run python scripts/word_inventory.py --snapshot "$HOME/OneDrive/Desktop/Word-web-ribbon-snapshot.json" --out output/tree/web-next.tsv
~~~

新快照沿用 tabs[].tab.id/name 和 controls[].group/role/label/haspopup/disabled。确认无正文、真实姓名、路径和链接后才合入。若更换快照，联动调整 core.tsv 的范围和本文统计，再生成。脚本检查节点编号、所有 Web 行恰好分配一次、桌面引用存在、图片节点合法。映射语义、业务效果和视觉一致性仍需人审。
