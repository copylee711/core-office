# Core Excel 功能树

由 [excel-core.tsv](excel-core.tsv) 自动生成，桌面命令标识对照 [excel.tsv](excel.tsv)（遵循 [通用工作流](../09-office-workflow.md)）。请勿手改本文件。

## 汇总

- 节点总数：30（P0 10，P1 16，P2 4）
- 状态分布：回归 28，部分 1，待核 1


## 视图

| 编号 | 分组与子项 | 进度 | 桌面标识 | 差距及验收 |
|---|---|---|---|---|
| X01 | 窗口 › 冻结窗格（按选区/首行/首列/取消） | P0 回归 | `ViewFreezePanesGallery` `FreezePanes` `FreezeTopRow` `FreezeFirstColumn` | 已支持按当前选区行列冻结、冻结首行、冻结首列与取消冻结；每工作表独立持久化至 SQLite 并经 .xlsx <pane state="frozen"> 双向往返；待对照桌面原应用实测冻结滚动条与拆分视图差异 |

## 文件

| 编号 | 分组与子项 | 进度 | 桌面标识 | 差距及验收 |
|---|---|---|---|---|
| X02 | 文件往返 › 原生 .xlsx 导入与导出 | P0 回归 | `FileOpen` `FileSaveAs` `FileSaveAsExcelXlsx` | 已实现零额外依赖安全 .xlsx 双向读写（多表、公式、共享/内联字符串、字体/填充/边框/对齐/数字格式、列宽行高、合并单元格、冻结窗格、数据验证、自定义名称与持久化图表元数据）；待验证外部复杂透视表往返提示 |
| X03 | 导出与打印 › CSV 导出与打印 | P1 回归 | `FilePrint` | 已支持当前表 UTF-8 BOM CSV 导出与打印视图 |

## 开始

| 编号 | 分组与子项 | 进度 | 桌面标识 | 差距及验收 |
|---|---|---|---|---|
| X04 | 撤销重做 › 撤销与重做 | P0 回归 | `Undo` `Redo` | 内容与历史同 SQLite 事务，支持多人并发下的安全撤销与重做 |
| X05 | 剪贴板 › 剪切、复制、粘贴与格式刷 | P0 回归 | `Cut` `Copy` `Paste` `FormatPainter` | 支持单元格与区域复制粘贴（TSV）、内部样式保留及格式刷 |
| X06 | 编辑 › 查找与替换 | P1 回归 | `FindDialogExcel` `ReplaceDialog` | 支持跨单元格查找、高亮与全部替换 |
| X07 | 编辑 › 清除内容与格式 | P1 回归 | `ClearAll` `ClearContents` `ClearFormats` | 支持清除选区内容/格式与快捷键 Delete |
| X08 | 字体 › 字体、字号、加粗/倾斜/下划线 | P0 回归 | `Font` `FontSize` `Bold` `Italic` `Underline` | 单元格级字体样式持久化、协同同步与 .xlsx 往返 |
| X09 | 字体 › 字体颜色与单元格填充色 | P0 回归 | `FontColorPicker` `CellFillColorPicker` | 支持颜色面板选色、协同同步与 .xlsx 往返 |
| X10 | 字体 › 单元格边框 | P1 回归 | `BordersGallery` | 支持网格/外框/底框边框样式持久化与 .xlsx 往返 |
| X11 | 对齐方式 › 水平与垂直对齐 | P1 回归 | `AlignLeft` `AlignCenter` `AlignRight` `AlignTopExcel` `AlignMiddleExcel` `AlignBottomExcel` | 支持左/中/右与顶/中/底对齐及 .xlsx 往返 |
| X12 | 对齐方式 › 自动换行 | P1 回归 | `WrapText` | 支持单元格自动换行及 .xlsx wrapText 往返 |
| X13 | 对齐方式 › 合并后居中与取消合并 | P0 回归 | `MergeCenter` `UnmergeCells` | 支持选区合并单元格、取消合并、跨端同步与 .xlsx <mergeCell> 往返 |
| X14 | 数字 › 数字格式（常规/货币/百分比/千分位） | P1 回归 | `NumberFormatGallery` `AccountingFormatExcel` `PercentStyle` `CommaStyle` | 支持常规、货币、百分比与千分位格式及 .xlsx numFmt 往返 |
| X15 | 单元格 › 插入/删除行列与行高列宽 | P1 回归 | `SheetRowsInsert` `SheetRowsDelete` `SheetColumnsInsert` `SheetColumnsDelete` `RowHeight` `ColumnWidth` | 支持行列增删、拖拽调宽调高与 .xlsx 列宽行高往返 |
| X16 | 工作表 › 多工作表新增、切换、重命名与删除 | P0 回归 | `SheetInsert` `SheetDelete` `SheetRename` | 支持多工作表标签页协同管理、跨表引用与 .xlsx 多表往返 |

## 公式

| 编号 | 分组与子项 | 进度 | 桌面标识 | 差距及验收 |
|---|---|---|---|---|
| X17 | 函数库 › 自动求和与常用函数（SUM/AVERAGE/MIN/MAX/COUNT） | P0 回归 | `AutoSum` `FunctionWizard` | 支持自动求和快捷入口及常用统计、数学、逻辑、查找函数实时重算 |
| X18 | 函数库 › 跨表引用与复杂公式（IF/IFERROR/SUMIF/VLOOKUP） | P0 回归 | `AutoSum` | 支持 Sheet2!A1 跨表引用、区域计算、算术表达式与错误捕获 |
| X19 | 公式审核 › 显示公式切换 | P1 回归 | `ShowFormulas` | 支持一键切换显示公式文本与计算结果 |
| X20 | 公式审核 › 公式求值与名称管理器 | P2 回归 | `FormulaEvaluate` `NameManager` | 已支持工作簿级自定义名称增删（names 持久化与 .xlsx <definedNames> 往返）、公式中引用名称求值（如 =SUM(Items)）及分步公式求值追踪面板 |

## 数据

| 编号 | 分组与子项 | 进度 | 桌面标识 | 差距及验收 |
|---|---|---|---|---|
| X21 | 排序和筛选 › 升序/降序排序与自定义排序 | P1 回归 | `SortAscendingExcel` `SortDescendingExcel` `SortCustomExcel` | 支持按列升序/降序排序及多人同步 |
| X22 | 排序和筛选 › 自动筛选与清除筛选 | P1 回归 | `Filter` | 支持按条件筛选显示行与快速清除筛选 |
| X23 | 数据工具 › 删除重复项 | P1 回归 | `RemoveDuplicates` | 支持按列去重并写入单事务历史 |

## 开始

| 编号 | 分组与子项 | 进度 | 桌面标识 | 差距及验收 |
|---|---|---|---|---|
| X24 | 样式 › 条件格式规则 | P1 回归 | `ConditionalFormattingMenu` | 支持阈值条件格式规则持久化、跨端高亮同步 |

## 数据

| 编号 | 分组与子项 | 进度 | 桌面标识 | 差距及验收 |
|---|---|---|---|---|
| X25 | 数据工具 › 数据验证（下拉列表/数值范围） | P2 回归 | `DataValidationMenu` | 已支持下拉列表、数值范围与文本长度验证规则（dv 持久化与 .xlsx <dataValidations> 往返）、单元格内下拉选择及非法录入拦截提示 |

## 插入

| 编号 | 分组与子项 | 进度 | 桌面标识 | 差距及验收 |
|---|---|---|---|---|
| X26 | 表格 › 超级表与数据透视表 | P2 待核 | `TableInsertExcel` `PivotTableInsert` | 暂未实现结构化表对象与透视表聚合 |
| X27 | 图表 › 选区可视化图表 | P1 回归 | `ChartTypeColumnInsertGallery` `ChartTypeAllInsertDialog` | 已支持柱状/折线/饼图持久化图表创建、类型切换、标题编辑与删除（charts 持久化并经 docProps/custom.xml 随 .xlsx 无损往返） |

## 视图

| 编号 | 分组与子项 | 进度 | 桌面标识 | 差距及验收 |
|---|---|---|---|---|
| X28 | 显示 › 网格线、标题栏与缩放 | P1 回归 | `GridlinesExcel` `ViewSheetHeadings` `ZoomDialog` | 已支持网格线显示切换、状态栏汇总统计及桌面/窄屏自适应布局 |

## 审阅

| 编号 | 分组与子项 | 进度 | 桌面标识 | 差距及验收 |
|---|---|---|---|---|
| X29 | 批注 › 单元格批注与协同讨论 | P1 回归 | `InsertNewComment` `ReviewNewComment` | 支持批注侧栏、选区引用与多人实时讨论 |
| X30 | 保护 › 工作表与工作簿保护 | P2 部分 | `SheetProtect` `ReviewProtectWorkbook` | 支持宿主只读权限校验与服务端防越权写入；暂未实现单表密码局部解锁范围 |
