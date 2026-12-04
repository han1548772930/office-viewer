# 功能实现与验证证据

2026-12-04 新批：[XML解析、现有区域/新表及开放入口](SHEET-text-import-2026-12-04.md#xml-data-import-2026-12-04)、[Docs整块回退/联合容量](DOC-02-paragraph-formatting.md#doc-02-block-group-capacity-2026-12-04)。六工具30个互斥方向与跨层草稿已补，未运行，全部未验收。

2026-12-04 最新批量：[导入识别/参数/数据工具互斥](SHEET-text-import-2026-12-04.md#text-import-batch-boundaries-2026-12-04)、[迷你图和去重WASM](COMMON-11-wasm-performance.md#data-tools-wasm-owner-2026-12-04)、[Docs模式回退与空尾页](DOC-02-paragraph-formatting.md#doc-02-note-mode-replay-2026-12-04)。实现与草稿已补，全部未验收。

2026-12-04 新批：[文本/CSV外部数据导入](SHEET-text-import-2026-12-04.md)、[Docs完整keep链与片段](DOC-02-paragraph-formatting.md#doc-02-note-chain-fragments-2026-12-04)及[子栏父位置/回放](DOC-02-paragraph-formatting.md#doc-02-column-parent-replay-2026-12-04)。生产实现及草稿已落盘，仅静态检查，全部未验收。

2026-12-04 批量续接：[Solver公式结构、约束精度与WASM输出](SHEET-solver-2026-12-04.md#solver-affinity-2026-12-04)、[Docs注释目的帧联合要求](DOC-02-paragraph-formatting.md#doc-02-note-joint-requirement-2026-12-04)。仅静态检查，保持未验收。

同批[数据验证选区、相同设置批量更新及完整事务](SHEET-13-validation-rules.md#sheet-13-onlyoffice-selection-batch-2026-12-04)已接UI/命令/Facade，测试草稿后置。

2026-12-04 续接：[规划求解的 Rust/WASM、公式 Worker、Ant/Facade 与原生名称](SHEET-solver-2026-12-04.md)，以及 [Docs 超页故事纯试排](DOC-02-paragraph-formatting.md#doc-02-note-story-preview-2026-12-04)已接生产代码；仍有具体差项，全部未验收，草稿未运行。

2026-12-04 当前目标与差异见 [ONLYOFFICE 功能对照](../ONLYOFFICE_FEATURE_PARITY.md)；源码/性能见 [参考研究](../ONLYOFFICE_REFERENCE_AND_PERFORMANCE.md)。当前先完善实现再统一验证，以下历次结果不覆盖新目标。

[文档入口](../README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

同一功能的历次实现记录集中在专题内，保留原始日期、固定源码依据、接口变化和验证状态。新增进展更新已有专题；只有独立功能域才新增文件。入口数、测试数与文件数均不代表完整功能验收。

当前完整交接表：[共享12组](IMPLEMENTATION_READINESS.md#common-readiness)、[Sheets30组](IMPLEMENTATION_READINESS.md#sheet-readiness)、[Docs23组](IMPLEMENTATION_READINESS.md#doc-readiness)。各表区分已核实生产链路、开发差项和待运行验证；完整65组仍未验收。

历史执行记录：[2026-12-03 完整工作台统一验证](COMMON-unified-validation-2026-12-03.md)。

## 共享能力

| 专题 | 记录 |
| --- | --- |
| [共享工作台、上下文菜单与功能搜索](COMMON-01-02-workbench.md) | 2 份记录合并 |
| [统一验证：输入、公开快照和绘图宿主边界](COMMON-03-05-12-runtime-boundaries-2026-12-01.md) | 专项记录 |
| [COMMON-03 Docs 剪贴板](COMMON-03-docs-clipboard.md) | 专项记录 |
| [COMMON-03 输入、选区、行列命令与内容历史](COMMON-03-input-selection-axis-history.md) | 专项记录 |
| [共享快照、协作与统一验证](COMMON-05-07-09-unified-validation-2026-12-01.md) | 专项记录 |
| [协作服务、权限、身份与远端选区](COMMON-06-07-collaboration.md) | 3 份记录合并 |
| [图表运行时、透视绑定与批量路径验证](COMMON-07-chart-runtime-validation-2026-12-01.md) | 专项记录 |
| [COMMON-08 / COMMON-09 历史预览、语义对比与恢复](COMMON-08-09-history-comparison-2026-11-30.md) | 专项记录 |
| [原生 Excel / Word 文件互操作回归](COMMON-09-native-office-roundtrip-2026-12-01.md) | 专项记录 |
| [嵌入关系、实时子工作台与版本快照](COMMON-10-embedded-unit-workbench-2026-11-30.md) | 专项记录 |
| [WASM 平台、依赖、调度与性能证据](COMMON-11-wasm-performance.md) | 4 份记录合并 |

## Sheets

| 专题 | 记录 |
| --- | --- |
| [Sheets 工作表生命周期与复制](SHEET-01-worksheets.md) | 2 份记录合并 |
| [ONLYOFFICE 单变量求解](SHEET-goal-seek-2026-12-04.md) | 生产链路及待验收证据 |
| [Sheets 输入、剪贴板、公式与时间线统一验证](SHEET-02-04-08-09-10-25-unified-validation-2026-12-01.md) | 专项记录 |
| [Sheets 选区、编辑、填充与单元格移位](SHEET-02-selection-editing.md) | 4 份记录合并 |
| [Sheets 行列结构、公开尺寸与表格公式变换](SHEET-03-axis-structure.md) | 2 份记录合并 |
| [Sheets 字体、字号与富文本输入](SHEET-04-05-fonts-rich-text.md) | 3 份记录合并 |
| [Sheets 样式继承、颜色、边框、格式刷与文字布局](SHEET-04-formatting.md) | 6 份记录合并 |
| [Sheets 范围主题、编辑器与结构变换](SHEET-04-range-theme.md) | 3 份记录合并 |
| [SHEET-06 地区货币、会计与格式预览](SHEET-06-regional-currency.md) | 专项记录 |
| [SHEET-07 / SHEET-20：View 入口与视图链路续核](SHEET-07-20-view-entry-review.md) | 专项记录 |
| [SHEET-08 / 15 / 16 链接及批量替换续接](SHEET-08-15-16-links-replace-completion-2026-11-30.md) | 专项记录 |
| [SHEET-08/18/29：隐藏汇总行的复制、源名称作用域与主题依赖](SHEET-08-18-29-hidden-totals-copy-2026-11-29.md) | 专项记录 |
| [SHEET-08 剪贴板 UI、入口能力、宿主保护和最近粘贴浮层](SHEET-08-clipboard-ui-2026-11-22.md) | 专项记录 |
| [Sheets 函数插入与计算选项](SHEET-09-calculation-controls.md) | 2 份记录合并 |
| [SHEET-09 FORMULAS 顶部入口续核](SHEET-09-formulas-entry-review.md) | 专项记录 |
| [Sheets 筛选入口、连续区域、日期树与排序](SHEET-11-12-filter-sort.md) | 4 份记录合并 |
| [Sheets 结构化表格筛选、排序与原生条件](SHEET-11-18-table-filters.md) | 4 份记录合并 |
| [Sheets 颜色、复合条件与日期组的 Office 保真](SHEET-11-filter-office.md) | 3 份记录合并 |
| [Sheets 下拉、日期、复选框与输入交互](SHEET-13-validation-controls.md) | 7 份记录合并 |
| [Sheets 验证列表索引、查询、缓存与标签布局](SHEET-13-validation-query.md) | 3 份记录合并 |
| [Sheets 数据验证规则、列表值与 Office 来源](SHEET-13-validation-rules.md) | 4 份记录合并 |
| [Sheets 条件格式、快捷入口与原生来源](SHEET-14-conditional-formatting.md) | 3 份记录合并 |
| [SHEET-15 查找替换入口与单次替换定位](SHEET-15-find-replace.md) | 专项记录 |
| [SHEET-16 单元格超链接](SHEET-16-cell-hyperlink.md) | 专项记录 |
| [共享评论线程与选区定位](SHEET-17-DOC-10-server-thread-workbench-2026-11-30.md) | 专项记录 |
| [SHEET-17 批注与线程评论接入方案](SHEET-17-thread-comment-entry-plan.md) | 专项记录 |
| [Sheets 表格入口、公开 API、元数据与转换回区域](SHEET-18-table-api.md) | 6 份记录合并 |
| [Sheets 表格列行、计算列与自动扩展](SHEET-18-table-structure.md) | 5 份记录合并 |
| [Sheets 表格主题、配置及 Office 样式目录](SHEET-18-table-themes.md) | 5 份记录合并 |
| [Sheets 表格设计、汇总行与隐藏作者内容](SHEET-18-table-totals.md) | 3 份记录合并 |
| [SHEET-19 图片、仿射几何与剪贴板证据](SHEET-19-images.md) | 专项记录 |
| [Sheets 作者水印、实例配置与 Office 保存](SHEET-19-watermarks.md) | 2 份记录合并 |
| [Sheets 绘图组合、混合层级与工作台变换](SHEET-21-drawing-groups.md) | 2 份记录合并 |
| [Sheets 形状、SmartArt 与原生绘图保真](SHEET-21-shapes-smartart.md) | 4 份记录合并 |
| [图表对象、绘图区、数据标记与属性编辑](SHEET-22-chart-editing.md) | 8 份记录合并 |
| [图表标题、副标题、图例与线面样式](SHEET-22-chart-text-layout.md) | 4 份记录合并 |
| [SHEET-22 / SHEET-24 / DOC-19 图表类型与编辑契约对照](SHEET-22-chart-type-audit.md) | 专项记录 |
| [透视表与透视图的值显示和字段位置](SHEET-23-24-pivot-values.md) | 6 份记录合并 |
| [透视字段、筛选、展开折叠与公开 API](SHEET-23-pivot-fields.md) | 4 份记录合并 |
| [透视图创建、字段按钮与源生命周期](SHEET-24-pivot-charts.md) | 6 份记录合并 |
| [切片器连接、缓存选项与资源生命周期](SHEET-25-slicer-connectivity.md) | 4 份记录合并 |
| [切片器成员、样式、Canvas 交互与 Worker](SHEET-25-slicer-interaction.md) | 5 份记录合并 |
| [时间线设置、日期筛选与工作台交互](SHEET-25-timeline.md) | 2 份记录合并 |
| [迷你图设置、分组与 Office 往返](SHEET-26-sparklines.md) | 2 份记录合并 |
| [Sheets 大纲分组、工作台与原生 Office](SHEET-27-outlines.md) | 2 份记录合并 |
| [Sheets 分页打印、截图与 Office 页设置](SHEET-28-printing.md) | 2 份记录合并 |
| [SHEET-22 / SHEET-24 / SHEET-29 原生图表读写](SHEET-29-native-charts.md) | 专项记录 |
| [SHEET-30：保护范围顶部新建入口](SHEET-30-range-protection-toolbar.md) | 专项记录 |
| [Sheets Ribbon 源码入口清点（2026-11-21）](SHEET-RIBBON-SOURCE-INVENTORY-2026-11-21.md) | 专项记录 |
| [Sheets 自定义 Ribbon 弹层尺寸](SHEET-RIBBON-custom-popup-sizing.md) | 专项记录 |
| [Formula Function Directory Difference](formula-function-directory-diff.md) | 专项记录 |

## Docs

| 专题 | 记录 |
| --- | --- |
| [DOC-02 局部字符格式、清除、输入继承与 Office 来源保真](DOC-02-clear-formatting.md) | 专项记录 |
| [Docs 段落、命名样式、上下标与分隔线](DOC-02-paragraph-formatting.md) | 4 份记录合并 |
| [Docs 非等宽栏、连续节均衡与跨栏表格重排](DOC-03-columns-pagination.md) | 5 份记录合并 |
| [Docs 原生字段、指令包与显示锁](DOC-03-fields.md) | 3 份记录合并 |
| [Docs 页眉页脚 Ribbon 尺寸与主题](DOC-03-header-footer-ribbon-sizing.md) | 专项记录 |
| [DOC-03 Section Break Evidence](DOC-03-section-breaks.md) | 专项记录 |
| [Docs 节布局与页面方向初始化](DOC-03-sections.md) | 2 份记录合并 |
| [Docs 标题大纲、折叠与正文目录](DOC-04-outline-toc.md) | 5 份记录合并 |
| [DOC-05 列表、编号与 DOCX 保留字段证据](DOC-05-checklist.md) | 专项记录 |
| [Docs 增强表格、宿主 API 与内容宽度](DOC-06-tables.md) | 3 份记录合并 |
| [DOC-07 图片编辑与对象入口](DOC-07-image-editing.md) | 专项记录 |
| [DOC-08 文档链接](DOC-08-document-hyperlinks.md) | 专项记录 |
| [DOC-09 Unicode 全词命中和原子替换](DOC-09-exact-search-replace-2026-11-30.md) | 专项记录 |
| [DOC-10 Thread Comments](DOC-10-thread-comments.md) | 专项记录 |
| [Docs 内容控件、表格单元格与原生部件库](DOC-11-controls.md) | 3 份记录合并 |
| [DOC-12 脚注、尾注与分隔故事](DOC-12-footnotes-endnotes.md) | 专项记录 |
| [Docs 代码、多栏、引用和标注块的模型与交互](DOC-13-14-16-17-blocks.md) | 3 份记录合并 |
| [Docs 结构容器原生保真、宿主宽度与引用分页](DOC-13-14-16-17-office-layout.md) | 3 份记录合并 |
| [Docs 代码字体、原生停站与字段布局](DOC-13-code-layout.md) | 7 份记录合并 |
| [Docs LaTeX 编辑、模板、菜单与原生 OfficeMath](DOC-15-formulas.md) | 4 份记录合并 |
| [Docs 形状、组合与原生 DrawingML](DOC-18-drawings.md) | 2 份记录合并 |
| [DOC-19 图表主题与共享绘制链路](DOC-19-charts.md) | 专项记录 |
| [Docs 实例水印、作者水印与分页打印](DOC-20-21-watermark-print.md) | 2 份记录合并 |
| [Docs 原生表格、编号、XML 与旧快照恢复](DOC-22-office-preservation.md) | 4 份记录合并 |
| [DOC-23 字词统计与排版状态](DOC-23-statistics-layout-status-2026-11-30.md) | 专项记录 |
| [DOC Permissions Panel](DOC-permissions-panel.md) | 专项记录 |
| [Docs 统一验证与真实编辑链修复](DOC-unified-validation-2026-12-01.md) | 专项记录 |

## 入口清点与续接

| 专题 | 记录 |
| --- | --- |
| [Docs 与 Sheets 顶部功能区对齐清单](TOP-RIBBON-PARITY-CHECKLIST-2026-11-21.md) | 专项记录 |
| [工作台源码续接：2026-11-28](WORKBENCH-CONTINUATION-2026-11-28.md) | 专项记录 |

## 2026-12-04 文档归并

10 份分散记录已合并到以下 4 个功能专题，旧正文、来源、接口和验证状态均保留；仓库内 Markdown 引用同时迁移到新文件及明确锚点。

| 原记录 | 当前专题 |
| --- | --- |
| COMMON / SHEET / DOC 三份 implementation-readiness | [统一交接汇总](IMPLEMENTATION_READINESS.md) |
| COMMON-style-menu-api-2026-12-04 | [共享工作台的样式与菜单 API](COMMON-01-02-workbench.md#common-style-menu-api-2026-12-04) |
| SHEET-02-canvas-visual-animation / text-to-columns-2026-12-04 | [选区/动画](SHEET-02-selection-editing.md#sheet-canvas-visual-animation-2026-12-04)及[文本分列](SHEET-02-selection-editing.md#sheet-text-to-columns-2026-12-04) |
| DOC-paragraph-api / permission-section-api / document-properties-rule-api / public-text-api-2026-12-04 | [Docs 公开 API](DOC-public-api.md) |

新增研究/目标文档不计为功能完成，统一测试继续后置。
