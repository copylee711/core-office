# Core PowerPoint 功能树

由 [ppt-core.tsv](ppt-core.tsv) 自动生成，桌面命令标识对照 [powerpoint.tsv](powerpoint.tsv)（遵循 [通用工作流](../09-office-workflow.md)）。请勿手改本文件。

## 汇总

- 节点总数：25（P0 9，P1 13，P2 3）
- 状态分布：回归 25


## 开始

| 编号 | 分组与子项 | 进度 | 桌面标识 | 差距及验收 |
|---|---|---|---|---|
| P01 | 排列 › 对齐、分布、叠放次序、复制与对象锁定 | P0 回归 | `ObjectsArrangeMenu` `ObjectAlignMenu` `AlignLeft` `AlignCenter` `AlignRight` `AlignDistributeHorizontally` `AlignDistributeVertically` `ObjectBringToFront` `ObjectSendToBack` `ObjectBringForward` `ObjectSendBackward` | 已支持 Shift/Ctrl 多选形状、相对幻灯片/相对所选对象六向对齐、≥3 对象横向/纵向等间距分布、四向叠放次序、复制对象与对象锁定（锁定防拖拽/缩放/对齐/删除）及 .pptx 往返；待对照桌面原应用实测组合与旋转后边界盒分布差异 |

## 文件

| 编号 | 分组与子项 | 进度 | 桌面标识 | 差距及验收 |
|---|---|---|---|---|
| P02 | 文件往返 › 原生 .pptx 导入与导出 | P0 回归 | `FileOpen` `FileSaveAs` `FileSaveAsPowerPointPptx` | 已实现零额外依赖安全 .pptx 双向读写（16:9 画布、多页顺序、标题/副标题/备注、形状坐标/旋转/填充/文本/锁定、PNG/JPEG 嵌入图、切换效果、隐藏页、纯色背景、页脚与主题元数据） |
| P03 | 打印与导出 › 打印 / PDF 与草稿 JSON 导出 | P1 回归 | `FilePrint` | 支持打印输出与 JSON 草稿备份 |

## 开始

| 编号 | 分组与子项 | 进度 | 桌面标识 | 差距及验收 |
|---|---|---|---|---|
| P04 | 撤销重做 › 撤销与重做 | P0 回归 | `Undo` `Redo` | 内容与历史同 SQLite 事务，单次对齐/分布产生单条历史记录 |
| P05 | 剪贴板 › 剪切、复制与粘贴 | P0 回归 | `Cut` `Copy` `Paste` | 支持文本框、幻灯片文本与对象基础剪贴板操作 |
| P06 | 幻灯片 › 新建、复制、删除与隐藏幻灯片 | P0 回归 | `SlideNewGallery` `SlideDelete` `SlideHide` | 支持多页新增、整页复制、隐藏页标记（show="0"）与顺序重排持久化 |
| P07 | 幻灯片 › 幻灯片版式切换 | P1 回归 | `SlideLayoutGallery` | 支持标题页、标题和内容、两栏内容、仅标题四种版式及 .pptx 往返 |
| P08 | 字体 › 字体、字号、加粗/倾斜/下划线与字色 | P0 回归 | `Font` `FontSize` `Bold` `Italic` `Underline` `FontColorPicker` | 支持占位符与文本样式实时同步 |
| P09 | 段落 › 文本对齐方式 | P1 回归 | `AlignLeft` `AlignCenter` `AlignRight` | 支持左/中/右文本对齐 |
| P10 | 绘图 › 插入常用形状与自由文本框 | P0 回归 | `ShapesInsertGallery` `TextBoxInsert` | 支持矩形、圆形、箭头、星形、菱形、对话框、虚线框、线条、加减号与自由文本框，支持双击内联编辑、拖拽移动与缩放 |
| P11 | 编辑 › 查找与替换 | P1 回归 | `FindDialog` `ReplaceDialog` | 支持跨页查找定位与全部替换 |

## 插入

| 编号 | 分组与子项 | 进度 | 桌面标识 | 差距及验收 |
|---|---|---|---|---|
| P12 | 图像 › 插入本地图片（PNG/JPEG） | P0 回归 | `PictureInsertFromFilePowerPoint` | 支持图片嵌入画布、拖拽缩放、多人同步与 .pptx ppt/media 往返 |
| P13 | 表格 › 幻灯片内嵌表格 | P2 回归 | `TableInsertGallery` | 支持插入原生幻灯片网格表格对象（1-10行×1-8列）、内联编辑单元格、增删行列、首行强调与表头填充色，以及 .pptx <p:graphicFrame><a:tbl> 往返 |
| P14 | 文本 › 页眉、页脚与页码 | P1 回归 | `HeaderFooterInsert` | 支持自定义页脚文本、幻灯片编号显示与标题页隐藏及 .pptx 往返 |

## 设计

| 编号 | 分组与子项 | 进度 | 桌面标识 | 差距及验收 |
|---|---|---|---|---|
| P15 | 主题 › 演示文稿主题配色切换 | P1 回归 | `SlideThemesGallery` | 支持简约白、商务蓝、深海夜、暖砂橙、墨绿林五套主题配色 |
| P16 | 自定义 › 设置幻灯片背景（纯色与渐变） | P1 回归 | `SlideBackgroundFormatDialog` | 支持自定义纯色与 4 套预设渐变背景及 .pptx 往返 |

## 切换

| 编号 | 分组与子项 | 进度 | 桌面标识 | 差距及验收 |
|---|---|---|---|---|
| P17 | 切换到此幻灯片 › 页面切换效果（无/淡入/推入/缩放） | P1 回归 | `AnimationTransitionGallery` | 支持按页配置切换效果、放映预览及 .pptx <p:transition> 往返 |

## 动画

| 编号 | 分组与子项 | 进度 | 桌面标识 | 差距及验收 |
|---|---|---|---|---|
| P18 | 动画 › 内容进入动画与预览 | P1 回归 | `AnimationGallery` `AnimationPreview` | 支持淡入、上浮、缩放动画及一键预览 |

## 幻灯片放映

| 编号 | 分组与子项 | 进度 | 桌面标识 | 差距及验收 |
|---|---|---|---|---|
| P19 | 开始放映 › 从头/当前页全屏放映与演讲者工具 | P0 回归 | `SlideShowFromBeginning` `SlideShowFromCurrent` | 支持 F5/按钮放映、上下翻页、激光笔、黑屏（B）与 Esc 退出 |

## 视图

| 编号 | 分组与子项 | 进度 | 桌面标识 | 差距及验收 |
|---|---|---|---|---|
| P20 | 演示文稿视图 › 幻灯片浏览视图（网格排序） | P1 回归 | `ViewSlideSorterView` | 支持缩略图网格视图与拖拽/按钮调整幻灯片顺序 |
| P21 | 演示文稿视图 › 演讲者备注编辑与往返 | P1 回归 | `ViewNotesPageView` | 支持底部演讲者备注编辑、多人同步与 .pptx notesSlide 往返 |
| P22 | 显示与缩放 › 画布自适应缩放与深色界面 | P1 回归 | `ZoomDialog` | 支持宽窄屏 16:9 等比缩放、无横向溢出及深色主题 |

## 审阅

| 编号 | 分组与子项 | 进度 | 桌面标识 | 差距及验收 |
|---|---|---|---|---|
| P23 | 批注 › 幻灯片批注、讨论与版本历史 | P1 回归 | `ReviewNewComment` | 支持批注侧栏讨论、成员在线状态与历史版本回溯 |

## 开始

| 编号 | 分组与子项 | 进度 | 桌面标识 | 差距及验收 |
|---|---|---|---|---|
| P24 | 排列 › 组合与取消组合对象 | P2 回归 | `ObjectsGroup` `ObjectsUngroup` | 支持多选对象组合与取消组合、单选成员自动选中整组、整组协同拖动/删除及 .pptx <p:grpSp> 往返（含嵌套/缩放坐标变换） |

## 视图

| 编号 | 分组与子项 | 进度 | 桌面标识 | 差距及验收 |
|---|---|---|---|---|
| P25 | 母版视图 › 幻灯片母版与自定义占位符编辑 | P2 回归 | `GroupMasterViews` | 支持可视化幻灯片母版面板编辑标题/正文字体与字色、强调色、默认背景与全局徽标文本，跨页继承、多人同步及 .pptx theme1/custom.xml 往返 |
