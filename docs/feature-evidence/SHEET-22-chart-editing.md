# 图表对象、绘图区、数据标记与属性编辑

<a id="chart-sheet-page-2026-12-03"></a>

## 2026-12-03 图表工作表的创建、移动和页面宿主

续接原线程确认的 `chart sheet` 自适应缺项，复用既有图表引擎、模型、事务和 Canvas。固定依据为缓存 `@univerjs-pro/sheets-chart@1.6.0` 的 `CreateChartSheetCommand/MoveChartCommand`、`ChartSheetService`、`getDefaultChartSheetSize` 和六个 Facade 方法，以及 `sheets-chart-ui@1.6.0` 的 `ChartSheetRenderService`、`MoveChartDialog` 和 chart-sheet 菜单。OSS 枚举由 `E:\rust_test\univer/packages/core/src/types/enum/sheet-types.ts` 复核，`CHART=3`，不是菜单目标枚举 `NewSheet=1`。

- [规划器](../../packages/office-studio/src/features/charts/chart-sheet-plan.ts) 保持 chart ID、数据源和 source cells，使用版本化页描述建立主图；新页采用固定版 A4 landscape 的正文页面尺寸。Grid→新图表页、Grid→已有图表页子图、图表页主图→已有 Grid 共用候选。主图的 `NewSheet=1` 目标按固定契约重命名现有图表页；同目标不制造历史，复制图表页重映射主图 ID。主图有子图或真实单元格时拒绝移出；可移出时，附属图片/形状/控件、绘图组、名称/引用与页删除进入同一次内容历史。
- [命令](../../packages/office-studio/src/api/chart-sheet-commands.ts) 注册固定 `sheet.command.create-chart-sheet` / `sheet.command.move-chart`，新增本地原子创建命令；[Facade](../../packages/office-studio/src/api/facade.ts) 接 `FWorkbook.insertChartSheet`、`FWorksheet.getSheetType/getPrimaryChart`、`FChart.getWorksheet/isPrimary/moveTo`，拒绝跨实例目标。源与目标权限、保护 footprint 和陈旧版本均在发布前检查。
- [页面布局](../../packages/office-studio/src/features/charts/chart-sheet-presentation.ts) 及共享 [Canvas 场景](../../packages/office-studio/src/rendering/spreadsheet/scene.ts) 分离主图作者尺寸与视口：按实际宿主居中，自动适应保留 8px 屏幕底部间隙；手动缩放关闭 fit。普通网格不承担图表页选择和格输入；主图不能独立删除、拖动或缩放，标题/绘图区/图表内容编辑仍复用既有命令。子图入页及直接布局修改保持页内，保留已有仿射信息；[键盘移动](SHEET-07-20-view-entry-review.md#chart-page-move-2026-12-03) 对完整组选区使用同一夹紧位移。
- [Ant 移动窗口](../../packages/office-studio/src/features/charts/views/ChartMoveDialog.vue) 由现有对象菜单和共享 operation 打开；Form/FormItem/Input/Select/Modal/Alert 使用统一主题，保留 IME、陈旧 owner 与关闭后焦点判断。新增对象上下文叶项 **1**（移动图表）。固定 `createChartSheetMenuSchema` 在 INSERT/MEDIA、order=4 注册 `sheet.menu.change-chart-type`；本地 [Ribbon](../../packages/office-studio/src/components/spreadsheet/sheet-ribbon.ts) 补该条件根 **1**，图表页同位置隐藏原插入图表根，Grid 常驻根增量 **0**。改变类型使用既有唯一 45 项目录及 `sheet.command.update-chart`，无焦点回退主图、单子图优先、多对象禁用，携带实际 chart/revision 并产生一次历史。六个方法、两个枚举、45 项选择与窗内字段分别计数，不加作功能完成数；运行态显隐和完整入口总量仍待统一清点。
- [内部/公开快照](../../packages/office-studio/src/api/workbook-snapshot.ts) 保留主图描述、正确 sheet type、fit 标志与当前缩放；图表页 fit 可小于普通工具栏 10% 下限。[原生 XLSX 续接](SHEET-29-native-charts.md#native-chart-sheets-2026-12-03) 已接真实 `chartsheet` parts/relationships、导入后主图 ID 重建、图片/组合/打印、保护守卫和未知来源资源闭包。Office 密码解锁、分项 content/objects 策略及来源节点的编辑语义等边界保留；独立 Excel 重开尚待真实验收，不能用 Grid drawing 或内部 JSON 替代原生往返证据。

新增 [12 条模型/Facade/场景/Ribbon 契约草稿](../../packages/office-studio/tests/chart-sheet-workbench.contract.test.js) 与 [5 条浏览器草稿](../../tests/browser/chart-sheet-view.spec.ts)，其中 1 条通过真实 Writer/Parser 导出再导入 XLSX，检查原生图表页身份及源表完整合并格的点击、编辑框；[独立运行配置](../../tests/browser/chart-sheet-view.playwright.config.ts) 同时收录对象剪贴板专项。真实浏览器、双后端、权限/撤销/保存重开、原生 Office 与性能仍后置。本续批有源代码实现和只读静态检查，不把草稿或方法数量当作验收证据。

随后统一验证已执行：[12 条模型/Facade/场景/Ribbon 合同](../../test-results/final-batch-2026-12-03/root-contract-second.json)全部通过；[第四轮浏览器](../../test-results/final-batch-2026-12-03/chart-sheet-fourth.json)含上述 5 项及对象剪贴板 2 项，共 7 / 7、exit 0。修复 Canvas 与图表覆盖层宿主的实际 1px 偏移、chartsheet 误走 Grid 条件格式扫描及背景关系片段命名空间；更新异步、Ant Select 和公共快照的夹具。实际 [Excel 16.0 / build 20625](../../test-results/final-batch-2026-12-03/chart-sheet-excel.json)看到真实 chartsheet、图题、源系列公式及数值，另存后[工作台 Parser 重开](../../test-results/final-batch-2026-12-03/chart-sheet-excel-reimport-final.json) 1 / 1 通过。完整 Pro/图型、保护、独立 Office 多样本及性能矩阵继续未验收。

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-22：图表编辑面板 route 与真实表单定位](#sheet-22-chart-edit-panel-routing)
- [SHEET-22：Canvas 图表元素命中与直接编辑](#sheet-22-chart-element-direct-editing)
- [SHEET-22 系列、饼图标记与精确面板定位（P21，未验收）](#sheet-22-chart-mark-style-and-focused-settings)
- [SHEET-22：图表对象上下文命令与剪贴板 / PNG 导出](#sheet-22-chart-object-context-actions)
- [SHEET-22 专属图表标记直接编辑（P20，未验收）](#sheet-22-chart-special-mark-direct-editing)
- [SHEET-22 / SHEET-24：Treemap / Sunburst 的 Ant Tooltip 与原生祖先悬停](#sheet-22-hierarchy-ant-tooltip)
- [SHEET-22 / SHEET-24：P15 绘图区选择、拖动、大小与独立恢复](#sheet-22-plot-area-direct-editing)
- [SHEET-22 / SHEET-24：Relation 与 WordCloud 资源闭环补充](#sheet-22-relation-word-cloud-resources)

<a id="chart-drag-release-2026-12-03"></a>

## 2026-12-03：图表松手与权威视图交接

此前 `pointerup` 结束捕捉的同时删除 Canvas 临时位置；`sheet.command.update-chart` 或透视图对应配置命令尚在提交和发布视图，可能先按旧位置画一帧，再跳到新位置。固定版 `packages/drawing-ui/src/controllers/drawing-update.controller.ts::transformer.changeEnd$` 将已交互变换送入作者更新；本地同样保持松手前最终变换到宿主交接结束，保留项目的异步命令和权限模型。

[ChartOverlay](../../packages/office-studio/src/components/ChartOverlay.vue) 松手立即释放 pointer capture，最终位置或尺寸的 Canvas 预览和命中框持续到 [ExcelWorkbench](../../packages/office-studio/src/components/ExcelWorkbench.vue) 完成命令并发布最新视图。期间阻止第二次对象拖动；旧宿主、活动表切换、只读或卸载撤销旧展示；未提交的拖动沿用捕捉丢失/Escape 取消逻辑。被拒绝的更新退回当前权威视图，不创建拖动历史。闭合轴对齐的标题、绘图区和元素控制边框使用设备像素投影，旋转/剪切仍是原线段；公开 `chartDrawingOutlineCommands` 的返回形状不变。

[真实快拖草稿](../../tests/browser/chart-fast-drag.spec.ts) 新增挂起发布的成功和拒绝各一条：检查松手后逐帧位置、捕捉、模型 revision 和历史。草稿未运行；此前 3 条快拖通过不验证这两条松手时序。
<a id="sheet-22-chart-edit-panel-routing"></a>

<a id="sheet-22-chart-edit-panel-routing--sheet-22图表编辑面板-route-与真实表单定位"></a>

## SHEET-22：图表编辑面板 route 与真实表单定位

状态：**P17 前端接线和测试草稿已落盘，未验收**。本批继续 P16 的 `sheet.command.chart.open-focused-panel`，将 `tab/section/axisId/seriesId/titleKey` 接入既有 Ant Drawer。没有新增 Ribbon 根；分组枚举、参数数目和测试草稿数均不构成功能完成证明。

P18 后续：`lineAndArea` 已接入 Line / Smooth / Step 的真实 Select、二维 / 3D 几何及公开写方法，详见 [线型独立证据](SHEET-22-chart-text-layout.md#sheet-22-line-and-area-styles)。本文件保留 P17 的历史范围和 33 个草稿计数；P18 新增 34 个草稿独立记录，均未运行。

<a id="sheet-22-chart-edit-panel-routing--固定版来源和分类口径"></a>

### 固定版来源和分类口径

固定对照为 Univer **v1.6.0**，commit **`eaf4cfa04fabdbcfc922c692f3450459f8a29546`**，基础仓库在 `E:\rust_test\univer`。本批 Pro 证据使用项目内固定包 ES / 类型快照，没有安装或运行商业 SDK。

| 证据 | 已查阅的可观察契约 |
| --- | --- |
| [focused-chart.command.d.ts](../../.research.local/univer-1.6.0/packages/sheets-chart-ui/lib/types/commands/commands/focused-chart.command.d.ts)；[sheets-chart-ui ES](../../.research.local/univer-1.6.0/packages/sheets-chart-ui/lib/es/index.js) 的 `Ri`（约字符 20119） | open-focused 参数是 `route?: IChartEditPanelRoute`；通过 `Ii/getChartContextMenuTarget` 捕获 drawing，转发宿主 ID 和 route |
| [open-chart-panel-operation.d.ts](../../.research.local/univer-1.6.0/packages/sheets-chart-ui/lib/types/commands/operations/open-chart-panel-operation.d.ts)；[ChartEditPanel.d.ts](../../.research.local/univer-1.6.0/packages/sheets-chart-ui/lib/types/views/chart-edit-panel/ChartEditPanel.d.ts) | 内部打开操作携带 unit/subUnit/drawing/route；面板 key 是 `sheet.chart.edit.panel` |
| [float-menu/types.d.ts](../../.research.local/univer-1.6.0/packages/chart-ui/lib/types/float-menu/types.d.ts)；[chart-ui ES](../../.research.local/univer-1.6.0/packages/chart-ui/lib/es/index.js) 枚举（约字符 90646） | 2 个 tab、27 个 section、3 个 axisId、5 个 titleKey；11 类上下文 scope，mark panel / direct-edit 分支 |
| [chart-edit-panel-route.d.ts](../../.research.local/univer-1.6.0/packages/chart-ui/lib/types/editor/routing/chart-edit-panel-route.d.ts)；同一 ES 的 `gs`（约字符 92575）和 `vs/resolveChartEditPanelRoute`（约字符 93052） | axis/gridLine/tick 都转到对应轴分组；mark 有 direct-edit 优先级；dataPoint/dataLabel 无 seriesId 时不产生 route |
| [ChartEditorTabs.d.ts](../../.research.local/univer-1.6.0/packages/chart-ui/lib/types/components/ChartEditorTabs.d.ts)；[StyleTabPanel.d.ts](../../.research.local/univer-1.6.0/packages/sheets-chart-ui/lib/types/views/chart-edit-panel/style-tab-panel/StyleTabPanel.d.ts) | controlled activeTab、tab list / panel、tab change 和 ariaLabel；样式与数据分别有真实内容区 |
| [chart-capabilities.d.ts](../../.research.local/univer-1.6.0/packages/chart-ui/lib/types/editor/sections/chart-capabilities.d.ts)；同一 ES 的 `Ui` / `Ji` | 轴、通用系列、指示线、图例能力；Line/Area/Scatter/Combination 的 lineAndArea 能力 |
| [ChartAxisSections.d.ts](../../.research.local/univer-1.6.0/packages/chart-ui/lib/types/editor/sections/ChartAxisSections.d.ts)；[ChartLineAndAreaSection.d.ts](../../.research.local/univer-1.6.0/packages/chart-ui/lib/types/editor/sections/ChartLineAndAreaSection.d.ts)；同一 ES 的 `ic` | 轴线、标签、边界、刻度和网格线分组；lineAndArea 包含 `area.lineStyle=line/smooth/step` 和 `invalidValueStrategy=break/link/zero`，Scatter 不显示 lineStyle 控件 |

分类计数：**复用公开上下文命令根 1；新增常驻 Ribbon 根 0、插件扩展根 0、溢出根 0、独立上下文菜单根 0**。现有“更多”菜单中的默认编辑仍调用同一根。route 入口分类为 **2 标签页、27 分组（通用 7、图型专属 16、网格/指示/统计 4）、3 轴参数、5 标题参数、11 上下文 scope**。这些分类互有引用，不能相加当功能数量。

`IChartPanelRouteState={chartId,route|null}`、`IChartSelectedElementState={chartId,element,route,target}` 属于上游交互状态。本地仅保存 Drawer 导航和已有图表选中状态；没有把 route、导航 key 或 UI session 写入图表作者模型，也没有由此实现所有 element 的直接命中菜单。

<a id="sheet-22-chart-edit-panel-routing--27-个分组到本地真实编辑区"></a>

### 27 个分组到本地真实编辑区

以下按公开枚举声明顺序列出。它不是上游各图型实际同时显示的分组顺序；本地复用现有折叠表单，不复刻上游像素布局。标签列是本地实际标签。分组适用性结合已有图型、轴、图例、统计和 Waterfall 判断，错误目标明确失败。

| route section | 本地标签 / 真正展开位置 | 目标、能力及内容提交 |
| --- | --- | --- |
| chartStyle | 标题、图例与外观；字体与边框 → 图表字体 / 图表边框 | 聚焦真实背景控件；沿用 appearance 作者 |
| chartAndAxisTitles | 标题、图例与外观 / 标题字体 / 副标题字体；或指定坐标轴 | title/subtitle 或指定 axis title；轴标题要求该轴存在 |
| legend | 标题、图例与外观；字体与边框 → 图例字体 | 聚焦显示图例；复用图例能力判断 |
| horizontalAxis | 坐标轴 → X 轴 / 分类轴 | 推导 xAxis；聚焦其轴标题控件 |
| verticalAxis | 坐标轴 → Y 轴 / 数值轴 | 推导 yAxis；聚焦其轴标题控件 |
| rightVerticalAxis | 坐标轴 → 右侧数值轴 / 顶部数值轴 | 仅实际拥有次轴的图表；不会为了导航新增右轴 |
| series | 系列、标记与数据标签 → 所有系列 / 单独设置系列 | 有 seriesId 时选定既有字段 / 源名称作用域；没有时打开共享样式 |
| pieStyle | 图型专属设置 → 饼图实际控件 | 饼 / 环 / 复合饼家族；复用已有 pie 作者 |
| paretoBarSeries | 图型专属设置 → 帕累托柱形样式 | 展开 barStyle；不修改数据或样式 |
| paretoLineSeries | 图型专属设置 → 帕累托累计线样式 | 展开 cumulativeLineStyle；真实控件写入对应作者 |
| waterfallSeries | 图型专属设置 → 瀑布图角色样式作用系列 | 选定来源系列；保留现有角色、点和全局合计语义 |
| relation | 图型专属设置 → 关系图实际控件 | 关系图布局 / 力参数等既有作者 |
| wordCloud | 图型专属设置 → 词云实际控件 | 字体、布局、图片资源沿用原会话 / loading 处理 |
| radar | 图型专属设置 → 雷达实际控件 | 雷达网格 / 填充 / 刻度；轴设置仍复用专门轴表单 |
| funnel | 图型专属设置 → 漏斗实际控件 | 间距、排序、绝对值等既有作者 |
| heatmap | 图型专属设置 → 热力图实际控件 | 色阶与标签等既有作者 |
| lineAndArea | P18：Line/Area/Combination 同时打开标题、图例与外观、图型专属设置和所有系列；Scatter 只打开空值处理 | 11 个 Line/Area/Combination 图型含堆积、百分比及 3D，聚焦真实 `area.lineStyle` Select；Scatter 聚焦 `invalidValueStrategy`。线宽/边框沿用系列控件；运行和上游差异仍见独立线型证据 |
| gridlinesAndTicks | 坐标轴 → 指定轴 | 展开真实网格线 / 刻度表单，默认 yAxis；缺失轴明确失败 |
| indicatorLine | 指示线与坐标标签 | 聚焦真实 axisPointer 控件；复用既有能力 |
| trendline | 趋势线与误差线 → 已有趋势线 | 没有线时聚焦添加按钮；导航不添加线 |
| errorBars | 趋势线与误差线 → 已有误差线 | 没有线时聚焦添加按钮；导航不添加线 |
| candlestick | 图型专属设置 → 蜡烛 / K 线实际编辑器 | 独立蜡烛作者表单 |
| histogram | 图型专属设置 → 直方图样式 | 分箱由原数据准备服务提供；导航不进行新分箱作者提交 |
| treemap | 图型专属设置 → 树图实际编辑器 | 层级、布局和标签等既有作者 |
| sunburst | 图型专属设置 → 旭日图实际编辑器 | 层级、中心和标签等既有作者 |
| gauge | 图型专属设置 → 仪表实际控件 | 刻度、模式、范围、指针和进度等既有作者 |
| chord | 图型专属设置 → 和弦实际编辑器 | 布局、带、标签等既有作者 |

上下文 resolver 按固定 ES 重写：chartArea→chartStyle；title/axisTitle→标题组；axis/gridLine/tick→对应轴组；legend→legend；series/dataPoint/dataLabel→series。mark 先处理 seriesStyle/pieStyle/paretoStyle/waterfallStyle，再处理 7 类 panel，最后按 seriesId 回退；未提供足够目标时返回 undefined。PieSlice/PieAggregate/PieConnector 的 direct-edit 名称本身不擅自推导新 route，沿用固定版 panel / seriesId 回退行为。

<a id="sheet-22-chart-edit-panel-routing--dto会话作者和计算边界"></a>

### DTO、会话、作者和计算边界

- [chart-edit-panel-route.ts](../../packages/office-studio/src/features/charts/chart-edit-panel-route.ts) 提供纯 DTO 校验、既有能力复用、导航规划、上下文 resolver 和系列 ID 适配。未知字段、非法枚举、过长系列 ID、数据页附样式参数、冲突的轴 / 标题 / 分组、无效系列组合都明确失败。
- `field:2` 对应本项目已有数值字段作用域；`name:"Comparison"` 对应 canonical JSON 的精确源名称作用域，使用 `sourceName ?? name`。不是显示名称、系列顺序或任意 Univer opaque runtime ID 导入。缺失 / 重复名称拒绝，字段作用域可覆盖同字段多组。没有当前准备数据时明确报“尚未就绪”，不会猜第一系列。
- [office-studio.ts](../../packages/office-studio/src/api/office-studio.ts) 的既有 edit 根依次复用目标、版本 / 作者快照、权限、route 校验、当前统计缓存和 UI host；route 不产生内容提交。默认编辑仍可省略 route，同一 Before/Executed 分发机制不变。
- [use-sheet-chart-panels.ts](../../packages/office-studio/src/features/charts/views/use-sheet-chart-panels.ts) 给同一图表保留会话和 Drawer draft，仅更新导航请求。新宿主 / 工作簿 / 工作表、关闭 / dispose 和不允许回焦的状态使旧 `navigationCurrent` 失效。
- [ChartEditorPanel.vue](../../packages/office-studio/src/components/spreadsheet/ChartEditorPanel.vue) 持有作者 draft，Ant Tabs 只切换表单内容。导航按请求应用一次；系列等待 draft source projection 真正准备就绪。输入法组合期间延后路由，保留正在输入的 DOM；新的导航 key 允许重复请求同一路由重新定位子分组，不依靠每次作者输入重新导航。
- [ChartSettingsFields.vue](../../packages/office-studio/src/features/charts/views/ChartSettingsFields.vue) 展开已有 Collapse 并定位实际可见、可用控件；系列须先匹配实际 selected scope。nextTick / rAF 在执行时再检查 active、disabled、composition、宿主和竞争 dialog，销毁时取消。不能因一个隐藏同名控件而回退到错误区域。
- [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 和 [ChartOverlay.vue](../../packages/office-studio/src/components/ChartOverlay.vue) 已为范围主题及主任务新增的 `cellShiftPending` 加回焦门禁；与单元格输入、当前宿主身份判断共同生效。该门禁仅为接线，真实弹窗 / 输入法仍未验收。
- 真正应用仍通过 `chartSettingsPatch` → 现有 `chart.update` / `sheet.command.update-chart` → 每文档历史、模型保存和重开。route、Tabs、展开状态不保存为作者内容。本批没有新增解析器、计算引擎、Worker 协议或 WASM 内存接口；原重计算 / 数据源服务和 Canvas 渲染继续使用既有路径。

<a id="sheet-22-chart-edit-panel-routing--实际文件与公开接口"></a>

### 实际文件与公开接口

本批涉及 **24 个文件：15 源码、7 测试 / fixture、2 独立证据文件**。共享文件仅修改已协调的图表接线 / 导出和指定回焦局部；中央清单由主任务更新。

源码（除新 route 模块，其余均为既有文件）：

1. [chart-edit-panel-route.ts](../../packages/office-studio/src/features/charts/chart-edit-panel-route.ts)
2. [chart-object-commands.ts](../../packages/office-studio/src/features/charts/chart-object-commands.ts)
3. [use-chart-object-actions.ts](../../packages/office-studio/src/features/charts/views/use-chart-object-actions.ts)
4. [use-sheet-chart-panels.ts](../../packages/office-studio/src/features/charts/views/use-sheet-chart-panels.ts)
5. [ChartOverlay.vue](../../packages/office-studio/src/components/ChartOverlay.vue)
6. [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue)
7. [ChartEditorPanel.vue](../../packages/office-studio/src/components/spreadsheet/ChartEditorPanel.vue)
8. [ChartSettingsFields.vue](../../packages/office-studio/src/features/charts/views/ChartSettingsFields.vue)
9. [ChartOptionFields.vue](../../packages/office-studio/src/features/charts/views/ChartOptionFields.vue)
10. [ChartSeriesSettings.vue](../../packages/office-studio/src/features/charts/views/ChartSeriesSettings.vue)
11. [ChartWaterfallSettings.vue](../../packages/office-studio/src/features/charts/views/ChartWaterfallSettings.vue)
12. [ChartStatisticsSettings.vue](../../packages/office-studio/src/features/charts/views/ChartStatisticsSettings.vue)
13. [ChartParetoSettings.vue](../../packages/office-studio/src/features/charts/views/ChartParetoSettings.vue)
14. [office-studio.ts](../../packages/office-studio/src/api/office-studio.ts)
15. [index.ts](../../packages/office-studio/src/index.ts)

公开变化：`ChartObjectCommandInput.route?: ChartEditPanelRoute`；UI host / Overlay 的 `openPanel/openChartEditor(target,route?)`；Drawer 的 route / routeKey / navigationCurrent，以及子表单导航 key。`src/index.ts` 追加 `CHART_EDIT_PANEL_TABS/SECTIONS/AXES/TITLES`、`normalizeChartEditPanelRoute`、`resolveChartEditPanelRoute`、`chartEditPanelSeriesId` 及 route / tab / section / axis / title / element-panel-target 类型。纯导航 plan / capabilities 保留在 feature 内。无协议版本、Office 作者模型或锁文件变化。

<a id="sheet-22-chart-edit-panel-routing--草稿ui-与验收状态"></a>

### 草稿、UI 与验收状态

新增 **33 个场景草稿**，按 `test` 入口手工计数，循环参数不另计：

| 文件 | P17 新增场景 | 验证意图 | 运行 |
| --- | ---: | --- | --- |
| [chart-edit-panel-route.contract.test.js](../../packages/office-studio/tests/chart-edit-panel-route.contract.test.js) | 13 | DTO / 组合拒绝、精确系列身份与歧义、5 标题 / 3 轴、27 分组适用性、实际控件 writer、统计不新增作者、11 scope / mark 优先级、重排后源名称稳定 | 未运行 |
| [chart-edit-panel-routing.contract.test.js](../../packages/office-studio/tests/chart-edit-panel-routing.contract.test.js) | 5 | 冷缓存拒绝、权限 / veto、旧版本 / 作者 / 宿主、导航不入历史、真实作者 undo/redo/JSON、关闭工作簿 | 未运行 |
| [sheet-chart-panels.contract.test.js](../../packages/office-studio/tests/sheet-chart-panels.contract.test.js) | 3 | 同图表会话保留、无效 / busy 不更改导航、旧会话 / focus gate 失效 | 未运行 |
| [chart-edit-panel-routing.browser.test.js](../../packages/office-studio/tests/chart-edit-panel-routing.browser.test.js) | 12 | 真实 Tabs / Drawer、源控件、5 标题 / 3 轴、系列 / 面积编辑、重复路由、草稿保留、统计与 Pareto / Waterfall 真表单、权限拒绝、IME、迟到导航和竞争 Modal / 主题 | 未运行 |

另改写 [P16 命令草稿](../../packages/office-studio/tests/chart-object-commands.contract.test.js) 的旧“合法 route 未映射”预期为真实转发 / 无效组合拒绝；纠正 [P16 浏览器草稿](../../packages/office-studio/tests/chart-object-actions.browser.test.js) 的实际“图表标题”控件标签。这两项沿用原测试入口，不增加 P16 的 34 场景计数。[真实工作台 fixture](../../packages/office-studio/tests/fixtures/chart-object-actions.html) 添加可选多系列 / 图型、route 参数、真实 prepare 调用和竞争 Ant Modal；未替换 chart 编辑器或计算器。

涉及的可替换 UI 使用 `antdv-next` 的 Drawer / Tabs / Collapse / Form / FormItem / Input / InputNumber / Select / Switch / Button / ColorPicker / Alert，以及现有图表子编辑器。新增 data attributes / div 仅定位已有控件，不是自绘表单或新的原生输入桥。主题由现有统一 ConfigProvider / token 管理；内容保持 Canvas。本批没有新增原生表单控件，但**主题、焦点、IME 和所有浏览器场景仍未实际验证**。

本批仅执行文件 / 固定来源读取、手工静态审阅和代码 / 文档写入。**没有运行测试、类型检查、前端构建、浏览器、dev / Vite 服务、Cargo / WASM、性能基准、服务验收或 `git diff --check` 等自动检查；没有提交、打包发布或改锁文件。** 浏览器草稿使用 Canvas2D，不证明 WebGPU。内部 JSON reopening 草稿不证明 XLSX / Office 文件保真。

<a id="sheet-22-chart-edit-panel-routing--真实剩余缺口"></a>

### 真实剩余缺口

1. route 接线未等于完整 element 直接编辑：axis / gridLine / tick / mark / dataPoint / dataLabel 的所有 Canvas 命中、浮动菜单、selected-element 服务和直接编辑闭环尚未统一接入 UI。当前 context resolver 是有契约的适配工具，不能冒称 11 scope 全部已有直接操作。
2. 系列 ID 仅复用本项目 field / 精确源名称作用域；任意 Univer runtime opaque seriesId、drawing-series 对照导入仍未实现。
3. P18 后续已实现 `area.lineStyle=line/smooth/step` 的真实 Select、二维折线 / 面积 / 组合系列和 3D 投影几何，并新增 Scatter / 3D / 空值策略的契约与浏览器草稿。上游曲率 / 转折 / Combination 最终行为、真实浏览器和 XLSX / Office 重开仍未验收，不能将这次接线记为完整线型验收；具体差异见 [P18 线型证据](SHEET-22-chart-text-layout.md#sheet-22-line-and-area-styles)。
4. 完整 chart-sheet 创建 / 导入 / 独立布局、GRID / CHART paste placement、跨 workbook 源表 / pivot / 图片依赖导入、一般 / 分组多 drawing 和外部 Microsoft Office 绘图剪贴板仍是后续**前端**缺口，不能转记为后端自动补齐。
5. 本批 33 个草稿、原相关草稿以及真实浏览器 / 文件 / 服务验证均未运行；各图型真实数据、权限变更、缓存 / 大样本、图片资源、字体 / DPR、主题、IME、取消和历史仍待统一验收。XLSX / OOXML 和 Office 重开复用本项目转换链路补证，不以 JSON 或面板定位代替。
6. 性能与内存未测：首屏、滚动、编辑、缩放、统计 Worker / WASM、跨边界传输、帧时间、长任务与峰值内存保持“未验收”。本批不声称优化或达标。

以上继续属于完整 Sheets / Docs / Pro 对齐范围，没有缩减交付范围。

---

<a id="sheet-22-chart-element-direct-editing"></a>

<a id="sheet-22-chart-element-direct-editing--sheet-22canvas-图表元素命中与直接编辑"></a>

## SHEET-22：Canvas 图表元素命中与直接编辑

状态：**P19 前端实现和 34 个测试声明草稿已落盘，未验收**。本批新增实际轴标题、轴线／轴标签、网格线、刻度线、图例、系列、数据点与数据标签的 Canvas 命中和 Ant 浮动编辑。标题／副标题与绘图区沿用既有实现，P17 面板 route、P18 线型也不重复计入本批。

这里只记录本批实际接入的范围；25 个上游 kind、8 类本地编辑目标及 34 个测试声明是不同统计对象，均不证明全部图型或所有 Pro 行为已完成。

<a id="sheet-22-chart-element-direct-editing--固定来源与分类口径"></a>

### 固定来源与分类口径

基线：**Univer v1.6.0**，commit **`eaf4cfa04fabdbcfc922c692f3450459f8a29546`**，只读仓库 `E:\rust_test\univer`；Pro 公开 ES／类型快照位于本项目 `.research.local/univer-1.6.0/packages`。未安装、运行或依赖商业 SDK。

| 来源 | 本批核对的事实 |
| --- | --- |
| [engine-chart/types.d.ts](../../.research.local/univer-1.6.0/packages/engine-chart/lib/types/types.d.ts)，约 1238–1345 行 | `IChartElementHit` 是 discriminated union；`ChartElementKind = IChartElementHit['kind']`，并无另一套 `elementType` enum。声明包括 bounds／overlay、axisId、seriesId／seriesIndex、dataIndex、semanticId、pieSourcePointIndex、Waterfall role 和 field button identity；事件有 click／dblclick／pointer 系列 |
| [float-menu/types.d.ts](../../.research.local/univer-1.6.0/packages/chart-ui/lib/types/float-menu/types.d.ts) | 11 个 config scope；7 个 mark direct-edit kind 和 7 个 mark panel；adapter 携带 unit／subUnit／chart／drawing／target，状态读写与关闭／More 分开 |
| [chart-element-selection.d.ts](../../.research.local/univer-1.6.0/packages/chart-ui/lib/types/float-menu/chart-element-selection.d.ts)；[chart-ui ES](../../.research.local/univer-1.6.0/packages/chart-ui/lib/es/index.js) 的 `hs/resolveChartElementConfigTarget`、`ql/resolveChartElementSelection` | hit → config target → selection／showFloatMenu；ES 的 resolver 分支未覆盖 d.ts 的全部声明 scope，不能以类型枚举推断每类都有运行态浮动菜单 |
| [constants.d.ts](../../.research.local/univer-1.6.0/packages/chart-ui/lib/types/float-menu/constants.d.ts)；[en-US.d.ts](../../.research.local/univer-1.6.0/packages/chart-ui/lib/types/locale/en-US.d.ts) | 浮动菜单 label rotate 为 0／30／45／60／90，不透明度候选为 1／.9／.7／.5／.3／.2／.1／0；common／floatMenu 资源提供标题、字段、动作、控制与选项标签，不是另一套 element kind 顺序 |
| [create-chart-element-float-menu-adapter.d.ts](../../.research.local/univer-1.6.0/packages/chart-ui/lib/types/float-menu/create-chart-element-float-menu-adapter.d.ts)；[Sheets controller](../../.research.local/univer-1.6.0/packages/sheets-chart-ui/lib/types/controllers/chart-element-float-menu.controller.d.ts) | 共享 host adapter，订阅真实图表事件，浮动 session／popup 生命周期，双击打开完整面板，隐藏元素后清理 selection |
| [P17 面板证据](SHEET-22-chart-editing.md#sheet-22-chart-edit-panel-routing) | 复用已落盘的 `sheet.command.chart.open-focused-panel`、route 校验和真实 Drawer；不新增另一套面板作者命令 |
| 本地 ECharts **6.1.0**：`packages/office-studio/node_modules/echarts/lib/component/axis/AxisBuilder.js`、`CartesianAxisView.js`；ZRender **6.1.0**：`node_modules/.pnpm/zrender@6.1.0/node_modules/zrender/lib` | 固定 `anid`：axis `line`、`label_*`、`tick_*`、split `line_*`／`minor_line_*`；实际 model／view、display list、`findHover().topTarget`、attached text host、transform／clip path 与 `shouldBePainted` |

Microsoft Office 的公开元素选择／格式编辑行为是产品语义参照；本批没有运行 Office 或上游在线演示，不将这些交互选择冒称为已观察到的完整上游运行效果。

<a id="sheet-22-chart-element-direct-editing--25-个-kind-清点"></a>

### 25 个 kind 清点

按 `IChartElementHit` 分类联合的声明顺序，以及各分类中字面量的声明顺序排列。分类数量：**Basic 9、Axis 9、Legend 2、Mark 2、Series 1、Field button 2，合计 25**。axis kind 在 `ChartAxisElementKind` 中先列 title、再 label、再 line；这不是浮动菜单或 Ribbon 的布局顺序。

| 序号 | 上游 kind | 本地入口／现状 |
| ---: | --- | --- |
| 1 | blank | 沿用整图选择／默认编辑；不创建虚构元素表单 |
| 2 | chartArea | 沿用对象编辑、P17 chartStyle route 与既有绘图区入口；chartArea 和 plot-area 不混作同一上游 kind |
| 3 | title | 沿用已有真实标题命中、浮动输入和拖动，不计 P19 增量 |
| 4 | subtitle | 同上，保留独立副标题作者 |
| 5 | gridLine | 新增实际主／次轴网格线命中 → 对应轴 gridLine 表单 |
| 6 | tick | 新增实际主／次轴刻度命中 → 对应轴 tick 表单 |
| 7 | dataLabel | 新增实际标签命中；普通图型写 selected series.label，Pie 家族写 pie.label，并显示作用域说明 |
| 8 | categoryHierarchyExpandControl | 多级分类展开控制未接入，继续待开发 |
| 9 | categoryHierarchyCollapseControl | 多级分类折叠控制未接入，继续待开发 |
| 10 | xAxisTitle | 新增分类／水平轴标题命中与局部编辑 |
| 11 | yAxisTitle | 新增主数值轴标题命中与局部编辑 |
| 12 | rightYAxisTitle | 新增实际次轴标题命中；不为了选择而新增次轴 |
| 13 | xAxisLabel | 新增真实分类／水平轴标签命中，局部 axis 表单 |
| 14 | yAxisLabel | 新增主数值轴标签命中 |
| 15 | rightYAxisLabel | 新增实际次轴标签命中 |
| 16 | xAxisLine | 新增真实分类／水平轴线命中；part=line |
| 17 | yAxisLine | 新增主数值轴线命中 |
| 18 | rightYAxisLine | 新增实际次轴线命中 |
| 19 | legend | 已命中的图例项选择整个图例作者范围；空白容器区域未另建估算命中 |
| 20 | legendItem | 普通点击保留原生 view toggle；双击打开全图例编辑；命中保留实际 native name，选择框覆盖当前可见图例 |
| 21 | mark | 二维 Cartesian／Radar graphic／Pie 真源点／Funnel 已标记；Pareto、Waterfall、复合 Pie aggregate／connector 等专属 mark 尚未统一接入 |
| 22 | dataPoint | 实际源点可直接设置颜色、opacity、border、marker；合成点不伪装源点；native Radar 的单 datum 只选择系列 |
| 23 | series | 实际原生／graphic 系列命中；点上 Shift 或“选择系列”升为同一绑定系列 |
| 24 | fieldButton | Pivot chart field button 真实命中与操作仍待开发 |
| 25 | fieldButtonOverflow | field button overflow 仍待开发 |

本地交互联合为 **8 类**：axisTitle、axis、gridLine、tick、legend、series、dataPoint、dataLabel。axis 带 line／label part，axisId 是语义上的 xAxis／yAxis／rightYAxis。横向 Bar 的 native x/y component 映射到同一语义轴，次轴保留独立身份。

<a id="sheet-22-chart-element-direct-editing--本批上下文入口与写入范围"></a>

### 本批上下文入口与写入范围

增量分类：**常驻 Ribbon 根 0、插件扩展 Ribbon 根 0、Ribbon 溢出根 0、对象右键新增根 0；新增浮动工具组件 1，动态承载上述 8 类编辑目标**。既有对象右键根、title／plot-area 工具组件与 P17 More 命令不重复计数。

浮动工具的固定布局顺序：标题／关闭 → Ant Form 的本 scope 控件 → 标签作用域说明（适用时）→ 恢复格式、选择系列（仅点／标签）、更多设置、应用修改 → 错误 Alert。共 **4 个常见动作**（关闭、恢复格式、More、Apply）和 **1 个条件动作**（选择系列）。它们不是 5 个独立作者能力，也不是 Ribbon root；classic／grid 两种 Ribbon 共享同一 Canvas 上下文入口。

| 目标／手势 | 控件／局部写入 | 显隐、禁用与命令 |
| --- | --- | --- |
| axisTitle 点击／双击 | title、titleAlignment、titleStyle 字体 | 仅真实可绘标题；标题文本保留，恢复只清格式；Apply → FChart.update → `sheet.command.update-chart` |
| axis line／label 点击 | label／line、reverse、min／max、scale／log／date、format；旋转候选 0／30／45／60／90 | numeric／date 按既有图型能力；不提交无关标题、grid、tick；Delete 只隐藏实际 part |
| gridLine 点击 | visible／color／width／opacity／dash | 仅本轴 gridLine；隐藏后关闭 selection |
| tick 点击 | 上述 line 样式＋length／position | 仅本轴 tick |
| legend 双击 | visible／position／wrap／selectMode／font | 普通点击仍由 renderer 切换显示状态，不入内容历史；More → legend route |
| series 点击或点上 Shift | 常用颜色、opacity、border、marker、label | marker 按真实图型；Pie／Funnel 不显示无效果的 series name 控件；More → 精确 series route |
| dataPoint 点击 | 本点 color／fillOpacity／border／size／shape | marker 按图型显隐；不提交 source／其他点；Delete 被元素选择消费，不删整图或数据 |
| dataLabel 点击 | 普通 selected series.label；Pie 的 options.pie.label | UI 明示系列／全扇区作用域；More 的 Pie label 到真实 pieStyle；隐藏后关闭 selection |
| Enter／F2／Escape | Enter 聚焦浮动表单，F2 打开该元素 More，Escape 放弃未提交草稿并恢复当前宿主焦点 | 输入法 composition、keyCode=229、busy 与真实权限门禁；输入框里的键盘事件不落到对象删除／剪贴板 |
| 恢复格式／Apply／More／选择系列 | 恢复先改本地 draft；Apply 一次 canonical patch；More／升系列先应用 dirty draft | no-op 不发作者命令；只读可查看禁用表单；失败显示真实 Error，不能用 toast 代替修改 |

菜单复用既有 ChartOptionFields／axis／series／label controls；不透明度使用项目已有 0–1 的 Ant InputNumber，步长 .05，允许上游候选值之外的合法精度。这是界面差异，不声称复刻上游浮动菜单像素。数据点 reset 使用项目既有 nullable patch 边界删除选中 override，保留其他点、系列 name／type／rightAxis 和源数据。

<a id="sheet-22-chart-element-direct-editing--作者身份几何与生命周期契约"></a>

### 作者身份、几何与生命周期契约

- ECharts runtime series ID 为 `office-chart-series:${JSON.stringify([chartId, sourcePosition])}`；position 只定位当前帧原生 series，不是持久化 ID。
- 实际作者 selector 复用已有 `field:n`／`name:<canonical JSON string>`。默认唯一 field 使用 numeric selector；同字段重复时使用唯一原始 `sourceName ?? name`；field 与原始 name 双重歧义时不创建可直接修改的绑定。显示 rename 不改源身份。
- **已有精确 name 样式是最高作者层时，直接编辑选择该 named selector**，防止写入被 named style 覆盖的底层 numeric scope。binding 持有 selector／seriesId／field／sourcePosition／sourceName；原生和 graphic 走同一映射。
- 每个 native binding 明确 `raw input index → prepared semantic dataIndex`：日期重排仍保留空槽，Scatter／Bubble 与 option builder 共用有限数／log／size 过滤，原生 datum 通过 `getRawIndex()` 转换。Funnel 排序不把显示位置当 source point。native Radar 的一个 datum 代表整个系列，标 `seriesOnly`；graphic Radar 才有实际点级身份。
- `readChartCanvasElement` 在 renderer 边界重建／校验 metadata；未校验文本、显示名、native index 或随意对象不能成为作者 selector。`officeChartElements` 是 runtime 元数据，setOption 前剥离，但纳入帧 signature，防止画面相同而身份缓存过期。
- Index 来自真实 ECharts component／series view 和 ZRender display list。`findHover().topTarget` 保留真实形状、z-order 与 clip；文字沿 `__hostTarget` 再 parent 查找绑定。旋转框使用实际 computed transform；clip path 与画布边界裁剪测量 bounds；不可绘制／完全在 clip 外的元素不创建 target。
- 任意曲线、扇区等非矩形 path 的 **hit 使用 native 精确 contain／clip**，outline 仍是实际 bounds 的保守矩形。非矩形 clip 的 outline 按变换后的边界多边形保守裁剪；细线有最多约 1px 的可见选择框 padding。不能据此声称复刻上游全部 overlay circle／sector／nested-items。
- 命中先同步清除 transient pointer graphics，防止指示线遮住作者 mark。元素手势拥有独立 drag mode，消费点拖动而不移动整图；原 Sankey drag 保留。
- `useChartElementEditing` 分开 selected／commit：owner、workbook、sheet、activeKind、revision、作者 snapshot、generation、真实权限、busy 和当前 target 在提交前核对。late callback 不能把旧 selection 重绑到另一 chart／series。
- 内容提交只有 `FChart.update → sheet.command.update-chart`，沿用计算准备、权限、revision／候选事务与按文档隔离的历史。UI 不另存 undo；selection／bounds／route／runtime binding 不写作者快照。
- 每帧绘制后、legend toggle／翻页后重建 index；选中 target 消失后关闭。scroll、zoom、theme、DPR、fonts、blur、切表、owner 替换、deactivate／dispose、outside pointer 都退休草稿。author commit、对象 copy／export／paste 和拖动互斥；隐藏后仅向仍有效的原宿主恢复焦点。

本批仍属于 `features/charts` 的纯身份／planner、主线程几何适配、Vue controller 和 Ant 视图；大型数据准备复用既有 Worker／Rust/WASM，不新增第二个权威计算器。不修改 Rust／Worker 协议／lease／Office schema，也不因这个主线程命中接线宣称已经性能优化。

<a id="sheet-22-chart-element-direct-editing--文件与接口变化"></a>

### 文件与接口变化

本批 **20 个文件：13 源码、6 测试／fixture、1 独立证据**。中央功能／工具栏／后端文档由主任务维护；图片与 Docs 文件未修改。

| 文件 | 本批变化 |
| --- | --- |
| [chart-element-interaction.ts](../../packages/office-studio/src/features/charts/chart-element-interaction.ts) | 新增 discriminated target／binding、runtime map、校验、clipping、More route 与 outline；bindings 可选 options 参数识别最高 named layer |
| [echarts-element-interaction.ts](../../packages/office-studio/src/features/charts/echarts-element-interaction.ts) | 新增真实 native painted index、命中／测量；图例 hit 保留实际 item name |
| [chart-element-edit.ts](../../packages/office-studio/src/features/charts/chart-element-edit.ts) | 新增 scoped controls／signature／patch／reset／Delete／hidden planner |
| [use-chart-element-editing.ts](../../packages/office-studio/src/features/charts/views/use-chart-element-editing.ts) | 新增 selection／commit 生命周期和 canonical author adapter |
| [ChartElementFloatMenu.vue](../../packages/office-studio/src/features/charts/views/ChartElementFloatMenu.vue) | 新增 Ant Form／ConfigProvider 浮动工具、IME／dirty／More／promote／error |
| [echarts-option.ts](../../packages/office-studio/src/features/charts/echarts-option.ts) | native runtime IDs、point order、graphic 元素 metadata |
| [chart-axis-title.ts](../../packages/office-studio/src/features/charts/chart-axis-title.ts) | 实际轴标题 draw metadata |
| [echarts-renderer.ts](../../packages/office-studio/src/features/charts/echarts-renderer.ts) | `getElementHit/getElementTarget/getElementTargets`；帧／图例后刷新 index |
| [chart-draw.ts](../../packages/office-studio/src/features/charts/chart-draw.ts) | Cartesian／Radar／Pie／Funnel 真实 marks／labels／axes 标签；排除 Pareto generic target |
| [chart-date-axis-draw.ts](../../packages/office-studio/src/features/charts/chart-date-axis-draw.ts) | 日期轴 labels／lines／ticks／grid metadata |
| [echarts-special-option.ts](../../packages/office-studio/src/features/charts/echarts-special-option.ts) | native Funnel runtime ID |
| [use-chart-object-actions.ts](../../packages/office-studio/src/features/charts/views/use-chart-object-actions.ts) | `execute(action,target?,route?)` 转交 edit route；optional `authorBusy()` 门禁 |
| [ChartOverlay.vue](../../packages/office-studio/src/components/ChartOverlay.vue) | 实际元素优先级、点／Shift 系列、浮动 UI、measured outline、键盘／互斥和生命周期接线 |
| [chart-object-actions.html](../../packages/office-studio/tests/fixtures/chart-object-actions.html) | 复用真实完整工作台；测量／真实 hit 采样、author completion gate、view 状态、zoom 用生产 WorkbenchDisplayKey 注入 |
| 以下 5 个测试文件 | 均为未运行草稿；见下表 |
| 本证据文件 | 固定来源、kind／入口分类、真实范围和缺口 |

没有 Facade／index 公共导出变更；不导入任意 Univer opaque seriesId。新 renderer 方法仅提供当前帧 runtime target，不构成作者／Office 新协议。

<a id="sheet-22-chart-element-direct-editing--测试草稿ui-与执行状态"></a>

### 测试草稿、UI 与执行状态

按 `test(...)` 声明手工计数，参数循环不另计：**34 条，全未运行**。

| 文件 | 声明数 | 意图 |
| --- | ---: | --- |
| [chart-element-interaction.contract.test.js](../../packages/office-studio/tests/chart-element-interaction.contract.test.js) | 8 | field／name／rename／最高 named layer、歧义拒绝、日期空槽、Scatter／Bubble 过滤、metadata 校验、旋转 clip、横向／次轴、Radar／Pareto 边界、legend mask／route |
| [chart-element-edit.contract.test.js](../../packages/office-studio/tests/chart-element-edit.contract.test.js) | 7 | scope controls／不泄漏其他 draft、point reset／siblings、name selector、普通／Pie label、series reset 保数据／身份、Delete |
| [chart-element-editing.contract.test.js](../../packages/office-studio/tests/chart-element-editing.contract.test.js) | 7 | 真实 FChart 命令／history／save／reopen／no-op、外部 revision、同 ID 新 owner、busy／权限、Delete／focus、promote／canonical More、真实提交后 late completion |
| [echarts-element-interaction.contract.test.js](../../packages/office-studio/tests/echarts-element-interaction.contract.test.js) | 4 | 真实 ECharts SVG SSR model／view／ZRender：轴／标题、native raw point／attached label、graphic group clip／隐藏、scroll legend 重测量；不代替 Canvas 浏览器验收 |
| [chart-element-direct-editing.browser.test.js](../../packages/office-studio/tests/chart-element-direct-editing.browser.test.js) | 8 | 完整 ExcelWorkbench＋Canvas2D：实际命中／Ant输入、轴／点／Shift／reset／labels／Pie、view legend／dblclick、canonical Drawer More、IME／只读、zoom／theme／font event／scroll／busy／切表／新 owner |

浏览器草稿字体失效场景派发实际订阅的 FontFaceSet `loadingdone` 事件，仅验证退休机制，不证明真实字体加载、CJK／RTL shaping 或字形几何已验收。内部 JSON save／reopen 草稿不代替 XLSX／DOCX／Office 样本重开。本文没有浏览器截图、真实文件或性能测量结果。

可替换 UI 使用 `antdv-next` ConfigProvider／Form／FormItem／Input／InputNumber／Select／Switch／ColorPicker／Button／Tooltip／Alert，复用现有 ChartColorInput；正文／图内标记／选择框仍为 Canvas，未新增原生输入桥或另一组件库。统一主题 token 与局部 popup container 已接线；**明暗主题、popup、焦点和输入法尚未实际验证**。

本批只进行文件／固定源码阅读、搜索、手工静态审阅和代码／草稿／证据写入。**没有运行测试、类型检查、构建、dev／Vite、浏览器、Cargo／WASM、性能基准、服务或 `git diff --check` 等自动检查；没有提交、发布或改 package／锁文件。** 所有结论保持未验收。

<a id="sheet-22-chart-element-direct-editing--后续缺口"></a>

### 后续缺口

1. Pareto 专属 bar／cumulative，Waterfall positive／negative／subtotal，Pie composite aggregate／connector 的真实 direct-edit target 尚未接入；Pareto generic target 主动排除，避免提供被专属 style 覆盖的无效果编辑。继续按 7 个 mark direct-edit 分支补实现。
2. Radar 轴、3D marks、heatmap／hierarchy／graph／wordCloud／chord 等专属元素尚未完整覆盖；多级分类 expand／collapse 和 Pivot field button／overflow 未实现。不能把二维通用系列命中外推到所有 45 图型。
3. 上游 semanticId／aggregate／nested overlays、任意 opaque seriesId 导入、图例空白容器、native Radar 逐点编辑仍有差异；当前 source／runtime 映射只覆盖明确可追溯的本地契约。
4. 浏览器／中文 IME／主题／缩放／DPR／真实字体、权限变更与竞争弹窗尚未实际验收；本批和此前草稿统一后置，类型与构建结果未知。
5. 内部保存不证明 Office 保真；原生图表样本写出、独立 Office 重开以及真实 source 更新／undo／redo／重排／跨工作簿复制仍待补证。
6. 首屏、滚动、编辑、缩放、native index 重建、Worker／WASM 数据准备、传输／内存和大样本均未测；不声称性能／内存已优化或达标。

上述缺口保留全部 Sheets／Docs／Pro 的最终范围，下一批继续真实专属元素闭环。

---

<a id="sheet-22-chart-mark-style-and-focused-settings"></a>

<a id="sheet-22-chart-mark-style-and-focused-settings--sheet-22-系列饼图标记与精确面板定位p21未验收"></a>

## SHEET-22 系列、饼图标记与精确面板定位（P21，未验收）

更新：2026-11-26。承接 [P19 通用元素直接编辑](SHEET-22-chart-editing.md#sheet-22-chart-element-direct-editing)、[P20 专属标记直接编辑](SHEET-22-chart-editing.md#sheet-22-chart-special-mark-direct-editing) 和 [P17 面板路由](SHEET-22-chart-editing.md#sheet-22-chart-edit-panel-routing)。本批补剩余 `seriesStyle / pieStyle / pieSliceStyle`，并让 Waterfall 角色、Pie aggregate / connector / label / source slice 的 More 定位真实字段。实现、测试草稿和证据已落盘；按照用户要求，测试、类型检查、构建、浏览器、Office 文件样本、WASM 和性能检查统一后置，全部保持 **未验收**。

P19 / P20 的历史缺口由本批下述局部实现接续。累计 7 个 mark discriminator 只能说明这一选择协议已包含固定版枚举，不能证明 45 个图型、全部图表功能或 Sheets / Docs / Pro 已完成。最终完整范围没有缩减。

<a id="sheet-22-chart-mark-style-and-focused-settings--固定来源与可观察契约"></a>

### 固定来源与可观察契约

固定基线：**Univer v1.6.0**，commit **`eaf4cfa04fabdbcfc922c692f3450459f8a29546`**，只读根 `E:\rust_test\univer`。对应 Pro 公开 ES / 类型快照位于 `.research.local/univer-1.6.0/packages`。本批读取固定快照，未安装或依赖商业 SDK，未启动上游演示或 Microsoft Office。

| 来源 | 核对内容与本地差异 |
| --- | --- |
| [float-menu/types.d.ts](../../.research.local/univer-1.6.0/packages/chart-ui/lib/types/float-menu/types.d.ts)，约 5–45 行 | 固定 7 个 mark kind 顺序为 series / Pie labels / source slice / aggregate / connector / Pareto / Waterfall。Series 由系列 ID / 索引描述，Pie slice 有 `sourcePointIndex`；Waterfall 排除 base。本批新增前三个本地 discriminator，复用 P19 / P20 浮动组件 |
| [chart-ui ES](../../.research.local/univer-1.6.0/packages/chart-ui/lib/es/index.js) 的 `Hl / Wl / Gl / Kl` | `Hl` 的系列 mark 包括 Combination、Radar、Boxplot、Line、Column、Area、Scatter；`Wl` 从 context 的来源映射定位作者，不能以 native series index 推断字段。`Gl` 区分复合来源扇区、合计、连接线和其余 Pie 标签；`Kl` 的 Relation / WordCloud 仍只走完整面板。本地 bar / bubble 沿用既有二维系列模型，属于本地图型适配，未运行上游交互对照 |
| 同一 ES 的 `Eu / Du`，及 [pie-mark-patch.d.ts](../../.research.local/univer-1.6.0/packages/chart-ui/lib/types/float-menu/pie-mark-patch.d.ts) | `Eu` 分全局 Pie label、`sliceStyles[sourcePointIndex]`、aggregate 与 connector 作者；`Du` 分系列、Pareto 和 Waterfall 作者。本地用纯 scoped planner 投影同一作者组，借用既有 `FChart.update` 和历史，未复刻上游内部服务 |
| [chart-types.d.ts](../../.research.local/univer-1.6.0/packages/engine-chart/lib/types/chart-builder/chart-types.d.ts)，约 353–356、396–432 行 | Slice spec 有 color / fillOpacity / explosion；Pie 有稀疏 `sliceStyles`，复合图有独立 aggregate / connector。本地增加 `options.pie.sliceStyles`，继续使用原 `aggregateStyle / aggregateLabel / secondaryPlot`。独立扇区额外复用本地纹理和边框，记录为字段扩展 |
| [chart-edit-panel-route.d.ts](../../.research.local/univer-1.6.0/packages/chart-ui/lib/types/editor/routing/chart-edit-panel-route.d.ts)，约 4–10 行；同一 float-menu types 的 section 枚举 | 上游 route 仍是 `tab / section / axisId / seriesId / titleKey` 5 字段、27 个 section。本地保持这些值，增加可选第 6 字段 `focus`；这是本地瞬时导航扩展，不能称为固定版原有字段 |
| ECharts **6.1.0** / ZRender **6.1.0** 的已核对 native model、view、display list、transform / clip / contain、attached text / guide line 接口 | 继续由真实绘制元素生成命中与选区。native raw item index 先经过来源映射；graphic 命令附同一作者 metadata；没有估算 HTML hitbox |

压缩 ES 只按函数片段读取。公开类型、按钮名称和静态接线均不作为浏览器交互、像素或 Office 文件保真的完成证明。Boxplot 原始样本 / IQR / quartile 模型是本项目既有 Office 扩展，本批消费其统计结果与 `outlierSourceIndices`，没有将它改称固定上游内部统计实现。

<a id="sheet-22-chart-mark-style-and-focused-settings--入口分类与作者闭环"></a>

### 入口分类与作者闭环

本批新增 **3 个 direct-edit kind**。按作者分类是 **4 类**：Series 的 numeric / exact-name 两类、Pie 全局 label 一类、Pie 来源 index 一类。Pie 的 primary / secondary 是几何上下文，仍写同一个来源 index；Boxplot summary / outlier 的增量单列如下，不另增加 kind。

本批入口根增量：**常驻 Ribbon 0、插件扩展 Ribbon 0、溢出 Ribbon 0、对象右键 0、浮动组件 0、浮动动作根 0**。复用原标题 / 关闭、Ant Form、作用域说明、恢复格式 / 选择系列 / More / Apply 和 Error Alert；“选择系列”只在原点 / 标签上下文显示，目标现在可提升为专属 seriesStyle。Shift 对通用点继续得到原 generic series。三个新 mark 使用同一权限、busy、composition、revision、宿主生命周期和焦点规则。

完整 Pie 设置区新增 **1 个组件** `ChartPieSliceSettings`。独立样式定义 **11 个控件**：color 1、纹理 3、opacity 1、explosion 1、border 5；副图 bar 段不提供 explosion，定义数为 **10**。来源选择与恢复继承样式各复用一个 Ant 控件；长来源列表使用 InputNumber 替换 Select。纹理颜色按已有样式显隐，定义数不代表同时可见入口数。其他两类 mark 复用现有完整系列 / Pie 标签 controls。

| 真实入口 / 作用域 | 作者与行为 | 显隐 / 命令 / 保存关系 |
| --- | --- | --- |
| 二维 Cartesian 线 / 面片段、Radar 多边形，以及真实点 / 标签上的“选择系列” | `seriesStyle.binding` 保存实际 field、sourcePosition、sourceName 和 numeric / exact-name selector。仅提交 color / fillOpacity / fillPattern / border / point / label | 支持 line / column / bar / area / scatter / bubble / combination / radar / boxplot；三维不走此专属 mark。不改 name / type / rightAxis、独立 dataPoints、waterfallStyles、其他来源和源数据 |
| Pie 实际文本与标签引导线 | `pieStyle` 写 `options.pie.label`，作用于全部扇区数据标签 | reset 只清这一全局 label 层；Delete 只令 label.visible=false。复合合计标签继续保留 P20 aggregate 的独立标签作用域 |
| 复合 Pie 主图来源扇区、副图扇区 / bar 段 | `pieSliceStyle` 写 `options.pie.sliceStyles[sourcePointIndex]`，有实际 sourceField / sourceName / plot | 原 `series.dataPoints` 是读取 fallback，新写入保留它及兄弟 slice / aggregate / connector。来源 index 对应当前准备数据 categories 中的项目；生成合计不会取得该身份 |
| 普通 Pie 已有独立 sliceStyles 的扇区 | native per-source map 与 graphic metadata 都选择同一独立作者层 | 没有独立层的普通扇区继续使用 P19 dataPoint。避免全表单已写独立层后，点击仍写被覆盖的旧点层而无效果；reset 留下的显式清除结构仍可再次编辑 |
| Boxplot 的真实箱体 / 须线 / 中位线 / summary label | 同一来源 `seriesStyle`，从 derived.boxes 的 field / sourceName / seriesPosition 建绑定 | 原样本 0 不会变成 summary 作者；named 层是最高作者时写该层。独立 sample dataPoints 保留 |
| Boxplot 实际异常点 | 沿用 `dataPoint`，native / graphic 都用统计的原始 `outlierSourceIndices` | null 槽、排序、重复值、log 过滤、隐藏 / 零大小点均按现有绘制顺序映射。size / shape 控件真实可用；showOutliers=false 隐藏无效 marker 控件 |

所有局部提交仍由 **`FChart.update` → `sheet.command.update-chart`** 执行；More 使用 **`sheet.command.chart.open-focused-panel`**；正文历史仍按原 workbook / 文档隔离。snapshot / save / reopen 沿用原模型链路，选择、bounds、runtime ID、`focus` 不写入内容。真实 undo / redo / save-reopen 的草稿已编写，尚未执行，不能当作文件验收。

<a id="sheet-22-chart-mark-style-and-focused-settings--精确-more-与-scoped-reset"></a>

### 精确 More 与 scoped reset

`focus` 是受校验的 plain DTO，仅接受下列 5 种 discriminator，拒绝未知字段、symbol、非 plain 对象、任意 selector 和不一致的 tab / section：

| focus | 计划与真实字段 |
| --- | --- |
| `{ kind: 'waterfallRole', role: 'positive' \| 'negative' \| 'subtotal' }` | 切换实际来源与角色后聚焦 `${series / namedSeries prefix}.waterfallStyles.${role}.color`，或全局 `waterfall.styles.${role}.color` |
| `{ kind: 'pieAggregate' }` | `pie.aggregateStyle.color` |
| `{ kind: 'pieConnector' }` | `pie.secondaryPlot.connector.visible` |
| `{ kind: 'pieLabel' }` | `pie.label.visible` |
| `{ kind: 'pieSlice', sourcePointIndex }` | 选择真实来源项目后聚焦 `pie.sliceStyles.${sourcePointIndex}.color` |

全局 stacked subtotal 没有 `seriesId`。关闭自动合计或指向不存在的来源 subtotal 会拒绝；Pie 来源必须准备就绪且 index 在 categories 内，独立 Pie focus 不适用于三维；aggregate / connector 仅用于复合 Pie。

`ChartSettingsFields.navigationControl` 先核对 Waterfall role / source 与 Pie source index，再等待真实 option key。精确 focus 尚未就绪时保持等待；原 section fallback 只服务未指定精确 focus 的路由。projection 就绪后可重新调度焦点；切 tab / owner、busy、composition 或竞争对话框仍按原生命周期约束取消。

新 mark 的 patch / reset 均只投影它负责的作者字段。独立 bar 段的 explosion 保留为 inactive 数据，不纳入 signature、patch、reset 或最大半径；重新成为主图扇区时可继续编辑。实际 sector center 使用该来源的 explosion，合计继续使用独立 explosion。

完整 Pie source reset 复用同一 planner，保留显式 undefined 清除字段，经过 `chartSettingsPatch` 和 deep merge 后可清旧格式。完整 Waterfall 全局角色 / 项目 reset 同样写显式 undefined，避免删除 draft key 后旧作者被 merge 保留。对应真实 UI 草稿已增加。

<a id="sheet-22-chart-mark-style-and-focused-settings--模块与接口变化"></a>

### 模块与接口变化

归属为 `features/charts` 的纯模型 / controls / scoped planner、主线程 native / graphic 几何适配，以及 Vue / `antdv-next` 视图。Boxplot 重统计继续使用项目已有计算服务与结果，本批没有增加统计权威引擎。没有修改 Rust crate、Worker 协议、WASM lease / buffer 所有权，也没有执行或声明性能 / 零拷贝优化。

- `ChartCanvasMarkDirectEditTarget` 增加上述 3 个分支。seriesStyle 使用已有 binding；pieSliceStyle 含 sourceField / sourceName / sourcePointIndex / 可选 plot。
- `ChartCanvasNativeSeriesBinding` 增加 per-item `items` 分支，Boxplot summary / outliers 用稳定 runtime ID；原来源分支增加 seriesMark / pieLabels / pieSliceMarks。raw input index 先映射到语义 / 样本 index，校验后才成为作者目标。
- `chartCanvasNativeElementRuntime` 增加可选第 5 参数 `derived`，两处生产调用已传入；Boxplot mapping 使用同一真实统计结果。
- 模型增加 `ChartPieSliceStyleOptions` 与 `options.pie.sliceStyles`；原 aggregate type 复用其字段。validation / deep clone / gradient authoring / effective style / native & graphic layout 按现有链路接线。
- `chartCompoundPieData` 入参放宽为 `Pick<ChartModel, 'options'>`，仍读取原 options，没有重写分区算法。
- 没有新增 Facade 方法、内容 command ID、历史源、Office 转换服务或商业依赖。`focus` 是上述本地导航差异。

UI 静态核对：新增视图的 FormItem、Select、InputNumber、Button、Alert 全来自 `antdv-next`；修改的 Waterfall / Pie 设置与浮动控件继续经过原统一 ConfigProvider / theme token。Canvas 命中、选区和拖拽仍为编辑器内核，没有新原生输入桥。明暗主题、弹层、实际焦点恢复和真实输入法仍待浏览器验证。

<a id="sheet-22-chart-mark-style-and-focused-settings--准确文件清单"></a>

### 准确文件清单

本批 **28 个文件：19 源码、8 测试 / fixture、1 独立证据**。源码仅新增 `ChartPieSliceSettings.vue`；其余为既有或前批模块上的本批增量。共享目录其他在途改动不计入本批；中央清单由主任务同步。

| 源码文件 | 本批修改 |
| --- | --- |
| [domain/model.ts](../../packages/office-studio/src/domain/model.ts) | 独立 Pie slice 作者类型 / 稀疏 map |
| [chart-edit-panel-route.ts](../../packages/office-studio/src/features/charts/chart-edit-panel-route.ts) | 本地 focus DTO 校验 / 真实 option key / source / role plan |
| [chart-pie.ts](../../packages/office-studio/src/features/charts/chart-pie.ts) | Slice 有效层 / legacy fallback / 独立 explosion / inactive bar 判断 |
| [chart-pie-settings-controls.ts](../../packages/office-studio/src/features/charts/chart-pie-settings-controls.ts) | 浮动与完整面板共用 11 / 10 个 slice 控件 |
| [chart-option-validation.ts](../../packages/office-studio/src/features/charts/chart-option-validation.ts) | 稀疏 index 与 slice 样式校验 |
| [chart-gradient.ts](../../packages/office-studio/src/features/charts/chart-gradient.ts) | 独立 slice 渐变作者校验 |
| [chart-pie-layout.ts](../../packages/office-studio/src/features/charts/chart-pie-layout.ts) | 真实来源 explosion 中心与半径 |
| [chart-derived.ts](../../packages/office-studio/src/features/charts/chart-derived.ts) | 分区函数仅放宽 options 入参 |
| [chart-element-interaction.ts](../../packages/office-studio/src/features/charts/chart-element-interaction.ts) | 3 kind / key / metadata / native series & item ownership / More route |
| [chart-special-mark-edit.ts](../../packages/office-studio/src/features/charts/chart-special-mark-edit.ts) | 3 类 controls / signature / scoped patch / reset / Delete / capability |
| [echarts-element-interaction.ts](../../packages/office-studio/src/features/charts/echarts-element-interaction.ts) | 实际 native root / datum / label / guide / item 映射与 painted bounds aliases |
| [echarts-option.ts](../../packages/office-studio/src/features/charts/echarts-option.ts) | Slice 生效样式与 graphic fallback；runtime 的 derived 参数 |
| [echarts-special-option.ts](../../packages/office-studio/src/features/charts/echarts-special-option.ts) | Boxplot 两个稳定 runtime ID |
| [chart-draw.ts](../../packages/office-studio/src/features/charts/chart-draw.ts) | Cartesian / Radar / Boxplot / Pie 实际几何 metadata 与独立 slice 生效样式 |
| [chart-element-edit.ts](../../packages/office-studio/src/features/charts/chart-element-edit.ts) | Boxplot 通用点 / 系列 marker 控件可见性 |
| [ChartSettingsFields.vue](../../packages/office-studio/src/features/charts/views/ChartSettingsFields.vue) | focus 等待 / source-role 核对与完整 slice 面板装配 |
| [ChartWaterfallSettings.vue](../../packages/office-studio/src/features/charts/views/ChartWaterfallSettings.vue) | 精确角色选择；完整 reset 的显式清除 |
| [use-chart-element-editing.ts](../../packages/office-studio/src/features/charts/views/use-chart-element-editing.ts) | 原 promote 动作指向真实 dedicated series target |
| [ChartPieSliceSettings.vue](../../packages/office-studio/src/features/charts/views/ChartPieSliceSettings.vue) | 新增 Ant 来源选择 / 样式 / scoped reset 视图 |

| 测试 / fixture 文件 | 本批修改 / 声明计数 |
| --- | --- |
| [chart-mark-style-edit.contract.test.js](../../packages/office-studio/tests/chart-mark-style-edit.contract.test.js) | **新增 12**：numeric / name 系列隔离与 reset；Boxplot 原样本 point；Pie 全标签 / Delete；独立 slice / legacy / sibling / aggregate；bar inactive；full settings merge；DTO / clone / gradient；类型 / no-op / metadata；focus 精确计划 |
| [chart-mark-style-rendering.contract.test.js](../../packages/office-studio/tests/chart-mark-style-rendering.contract.test.js) | **新增 10**：真实 SVG SSR / ZRender native & graphic Cartesian、Radar、Boxplot summary / raw outliers、Pie labels / guides、普通独立 slice 作者、复合 primary / secondary / aggregate、真实 explosion / inactive bar、null / duplicate / log / hidden 过滤 |
| [chart-mark-style-direct-editing.browser.test.js](../../packages/office-studio/tests/chart-mark-style-direct-editing.browser.test.js) | **新增 8**：完整 ExcelWorkbench / Ant / Canvas2D 的 source promotion、named author、Pie label / Delete、slice 重分区、精确 More / 完整 reset、Boxplot summary / outlier、历史 / save-reopen、只读 / composition / 晚完成与切图型 / 切表 |
| [chart-element-editing.contract.test.js](../../packages/office-studio/tests/chart-element-editing.contract.test.js) | 更新 promote 断言；原 **7** 个声明不变 |
| [chart-element-direct-editing.browser.test.js](../../packages/office-studio/tests/chart-element-direct-editing.browser.test.js) | 普通 Pie 标签 selector 改为真实 pieStyle；原 **8** 个声明不变 |
| [chart-special-mark-rendering.contract.test.js](../../packages/office-studio/tests/chart-special-mark-rendering.contract.test.js) | 复合来源改为 slice mark；More 增加精确 focus；原 **8** 个声明不变 |
| [chart-special-mark-direct-editing.browser.test.js](../../packages/office-studio/tests/chart-special-mark-direct-editing.browser.test.js) | named Waterfall role / color 与 connector visible 的真实焦点断言；原 **7** 个声明不变 |
| [chart-object-actions.html](../../packages/office-studio/tests/fixtures/chart-object-actions.html) | selector 支持 sourcePointIndex / sourceField / sourceName / plot，继续询问真实绘制命中 |

按 `test(...)` 声明手工计数：**本批新增 30，全未运行**；上述 4 份旧测试合计 30 个声明不重复计入新增，涉及的 7 个测试模块合计 60 个声明。循环中的图型 / 参数不另计。P19 原 34、P20 新增 25 的阶段计数不变。本证据为第 28 个文件。

<a id="sheet-22-chart-mark-style-and-focused-settings--验证与剩余缺口"></a>

### 验证与剩余缺口

本批仅执行搜索、阅读、编辑及手工静态核对；未运行测试、类型检查、构建、Vite / dev、浏览器、Cargo / WASM、基准、协作服务或 `git diff --check`。源路径 / 固定版本、27 sections / 本地 focus 差异、文件分类和草稿声明数已手工核对；这不是运行验收。

仍需后置验证：

- Canvas2D / WebGPU 真实命中、样式效果、Drawer 字段焦点、主题弹层、实际 IME、重复样本遮挡、滚动 / 缩放 / 字体与宿主切换。
- 真实 undo / redo、内部 snapshot save / reopen、API source ownership，以及 Office / OOXML 解析写出对新增 sliceStyles 的映射与往返保真。未运行外部 Office 文件样本，不将内部 snapshot 草稿称为文件验收。
- 其余 45 图型的完整元素功能、Relation / WordCloud 等既有完整面板与全部 Pro 功能闭环；7 kind、一个表单或控件定义数不能替代逐入口的模型 / 命令 / 权限 / 持久化验收。
- 首屏、滚动、编辑、缩放、大样本、Worker / WASM 传输、峰值内存与取消的可复现测量。本批没有性能前后对照，不声明优化或达标。

上述项目全部保留 **未验收**，由后续统一检查与完整功能清单继续追踪。

---

<a id="sheet-22-chart-object-context-actions"></a>

<a id="sheet-22-chart-object-context-actions--sheet-22图表对象上下文命令与剪贴板--png-导出"></a>

## SHEET-22：图表对象上下文命令与剪贴板 / PNG 导出

状态：**前端接线与测试草稿已落盘，未验收**。本文件记录 P16，不重复计算 P14 标题 / 副标题或 P15 绘图区入口。四个默认上下文根已接到实际命令；可选面板 route 已由后续 [P17](SHEET-22-chart-editing.md#sheet-22-chart-edit-panel-routing) 继续接入真实表单，仍未验收。跨工作簿导入、图表工作表和外部 Office 绘图剪贴板仍有前端缺口。

<a id="sheet-22-chart-object-context-actions--固定来源与入口分类"></a>

### 固定来源与入口分类

固定对照版本：Univer **v1.6.0**，commit **`eaf4cfa04fabdbcfc922c692f3450459f8a29546`**。基础仓库为 `E:\rust_test\univer`；本批 Pro 可读证据来自项目内固定版本包的 ES / 类型快照，未安装或运行商业 SDK。

- [sheets-chart-ui ES](../../.research.local/univer-1.6.0/packages/sheets-chart-ui/lib/es/index.js)：`Ii` / `getChartContextMenuTarget`（约字符偏移 19426）、`Ri`（约 20119）、`zi`（约 20382）、`Bi`（约 20529）、`Vi`（约 20795）；`za/Ba/Va/Ha` 与 `Ua` 菜单 schema（约 93196）。偏移为固定 ES 的查阅定位，不是源码行号。
- [focused-chart.command.d.ts](../../.research.local/univer-1.6.0/packages/sheets-chart-ui/lib/types/commands/commands/focused-chart.command.d.ts)：四个公开命令及 `route?: IChartEditPanelRoute`。
- [chart-context-menu.d.ts](../../.research.local/univer-1.6.0/packages/sheets-chart-ui/lib/types/menu/chart-context-menu.d.ts) 与 [menu schema](../../.research.local/univer-1.6.0/packages/sheets-chart-ui/lib/types/menu/schema.d.ts)：菜单入口声明。
- [chart-edit-panel-route.d.ts](../../.research.local/univer-1.6.0/packages/chart-ui/lib/types/editor/routing/chart-edit-panel-route.d.ts) 与 [float-menu/types.d.ts](../../.research.local/univer-1.6.0/packages/chart-ui/lib/types/float-menu/types.d.ts)：`tab/section/axisId/seriesId/titleKey` 路由结构与枚举。
- 复制链追踪：同一 ES 的 `Fi.copyChartFromContextMenu`（约 10438）临时锁定实际目标，调用通用复制命令并在 `finally` 清除目标；clipboard hook 保存单个未分组图表 / drawing 快照。粘贴校验 `copyId`、默认粘贴与原 drawing 未变化，`_generateChartCopy` 区分 GRID / CHART 目标，`_generateCopyPasteMutations` 创建新 ID，并配置 add/remove drawing、chart、style 的 redo/undo。

| 固定入口 | 命令 ID | 分组 / 顺序 | 显隐及状态 | 本地接线 |
| --- | --- | --- | --- | --- |
| 编辑图表 | `sheet.command.chart.open-focused-panel` | DRAWING / OTHERS，0 | 无图表目标隐藏；面板激活状态来自 `sheet.chart.edit.panel` | 当前真实图表 → 既有 Ant Drawer 与作者命令；P16 的显式 route 缺口由 P17 继续接入，见独立证据 |
| 复制图表 | `sheet.command.chart.copy-focused-chart` | DRAWING / OTHERS，1 | 无图表目标隐藏 | 权限与目标快照 → 内部图表剪贴板 + 浏览器 HTML / 文本来源标记；不即时增加对象 |
| 导出图片 | `sheet.command.chart.export-focused-image` | DRAWING / OTHERS，3 | 无图表目标隐藏 | 实际 ECharts Canvas → 独立快照 → PNG Blob → 下载 anchor |
| 删除图表 | `sheet.command.chart.delete-focused-chart` | DRAWING / OTHERS，4 | 无图表目标隐藏；图表工作表主图隐藏 | 实际目标 → 一次内容提交 / 资源清理；主图按固定 ES 返回 `false` |

分类计数：**固定上下文命令根 4、常驻 Ribbon 根 0、新增插件扩展根 0**。本地“更多”按钮复用这 4 个根，是另一种呈现，不计成 4 个新增功能。F2、Ctrl/Cmd+C、Ctrl/Cmd+V，以及本地 `sheet.command.chart.paste-copied-chart` 是调用方式或粘贴接线，不冒充固定上下文 schema 的第五项。此处计数不构成功能完成证明。

上游目标选择拒绝多焦点 drawing，接受 chart；图表工作表无焦点时可回退主图。本地当前只有单图表选中状态，并通过版本化 `officeChartSheet = { version: 1, primaryChartId }` metadata adapter 实现主图回退 / 禁删；没有由此补齐真正的图表工作表创建、导入和布局。

<a id="sheet-22-chart-object-context-actions--本地实现模块与数据边界"></a>

### 本地实现、模块与数据边界

本批涉及 **16 个文件**：6 个新增图表模块、4 个既有图表接线文件、5 个测试 / fixture 文件及本证据。中央清单由主任务统一更新。

- [chart-object-commands.ts](../../packages/office-studio/src/features/charts/chart-object-commands.ts)：固定命令、菜单顺序、目标别名 / 版本 / 快照校验、主图 adapter、共用能力判断与弱引用 UI 宿主注册。
- [chart-object-clipboard.ts](../../packages/office-studio/src/features/charts/chart-object-clipboard.ts) 与 [chart-object-clipboard-store.ts](../../packages/office-studio/src/features/charts/chart-object-clipboard-store.ts)：可测试的复制 / 粘贴规划与 Pinia 应用剪贴板状态。作者、资源、目标来源均脱离引用；ticket 拒绝迟到发布，关闭源工作簿及 Studio 销毁会清理在途状态。
- [chart-image-export.ts](../../packages/office-studio/src/features/charts/chart-image-export.ts)：浏览器平台 I/O；实际 `drawImage`、`toBlob('image/png')`、object URL 和连接到 body 的下载 anchor，含取消、超时、失败 / 迟到回调清理。
- [use-chart-object-actions.ts](../../packages/office-studio/src/features/charts/views/use-chart-object-actions.ts)：Vue 宿主会话、忙碌状态、原生剪贴板读取、原生 grid paste 接线和浏览器导出。切表、切 Studio、宿主停用、工作簿关闭 / Studio 销毁会取消旧 UI 会话；导出下载前重查权限，菜单完成后恢复焦点还需匹配原宿主 session。
- [ChartObjectContextMenu.vue](../../packages/office-studio/src/features/charts/views/ChartObjectContextMenu.vue)：Ant Dropdown / Tooltip / Button 右键与“更多”菜单，同一目标快照、同一命令能力；Shift+F10 / ContextMenu、Escape 和焦点恢复。
- [office-studio.ts](../../packages/office-studio/src/api/office-studio.ts)：四固定根与本地粘贴注册。删除与既有 `remove-chart` 共用真实作者删除 / pruning；粘贴复用 `commitChartChange`，不再初始化源图表默认设置，新增可选宿主当前性断言，沿用现有统计准备、权限、版本、资源发布和一次历史。
- [echarts-renderer.ts](../../packages/office-studio/src/features/charts/echarts-renderer.ts)：新增 `getImageFrame` 只读借用表面 getter；调用方必须在首次 await 前复制，不能自行释放 renderer 持有的表面。
- [ChartOverlay.vue](../../packages/office-studio/src/components/ChartOverlay.vue) 与 [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue)：单击选中，编辑命令打开真实面板；按 `data-chart-id` 找目标，移除 DOM 索引推断；右键 / 快捷键 / API 共用命令。标题 → 图例 → 绘图区的命中优先级与标题 / 绘图区 Delete 语义保留，文本输入 / IME 不抢图表复制粘贴。

计算域沿用完整工作台架构：剪贴板 DTO 与粘贴规划属于 charts 模型 / 控制层，图表作者提交及重计算属于既有命令 / 统计服务，Canvas 编码与系统剪贴板属于浏览器平台 / UI 宿主。粘贴没有新增公式、源数据或布局的权威引擎；已有 Worker / Rust/WASM 准备链照常复用。本批未增加 Rust 计算实现，也未以新依赖清单代替平台调用。

<a id="sheet-22-chart-object-context-actions--复制--粘贴--历史--保存链"></a>

#### 复制 → 粘贴 → 历史 / 保存链

1. 捕获 `unitId/sheetId/chartId`、内容 revision、作者 JSON 快照和可选 UI session；校验宿主及源区域 / pivot 源与输出的查看权限。
2. 复制保存作者与引用的遮罩图片资源；不保存计算数组、hover、选区或 renderer bitmap。HTML 与文本标记携带同一个 opaque clipboard ID，使仅有 `writeText/readText` 的浏览器也能核对来源。
3. 浏览器剪贴板不可写时保留内部复制。可读的外部内容优先校验，不能因外部文本、旧 ID 或冲突标记重新粘贴旧图表。原生 grid paste 的图表标记失效时被拦截；没有图表标记的外部文本继续使用既有单元格粘贴规划。
   浏览器写入一旦交给平台，旧请求仍可能完成系统剪贴板写入；本地保证失效结果不发布到新宿主 / 内部缓存，不声称可以撤回平台写入。
4. 同工作簿跨工作表粘贴生成新 chart ID，显式保留原数据所在 `source.sheetId`、pivot 绑定、标题 / 副标题、手工布局、轴、图例、样式、配色与大小；默认位置偏移 +24 px，可用命令参数指定位置。复制源对象 / 图片资源已改变或删除会拒绝粘贴。
5. 新图表引用已有不可变图片资源 ID；引用由全部作者派生，复用既有 pruning 与内容快照，不再维护另一套 refcount。候选通过原有作者 / 统计校验后才整体发布模型、资源和一次内容历史。
6. 复制、编辑打开面板、PNG 导出不创建内容历史。粘贴和删除分别走一次作者内容历史；内部 JSON 保存 / 重开使用原有模型序列化。Clipboard ID、UI session、菜单、编码画布不进入文档内容。

<a id="sheet-22-chart-object-context-actions--png-表面复制与内存约束"></a>

#### PNG 表面、复制与内存约束

- 导出前停止拖动 / 草稿和 transient 指示器，重新准备当前作者对应的实际 Canvas；不把 CSS / Ant 选区或浮动控件编码进图片。已提交的作者样式及当前图表显示状态来自真实 renderer 表面。
- 明确的一次像素复制为 renderer Canvas → owned Canvas 的 `drawImage`；源与 owned 表面禁止相同。快照在首次 await 前完成，编码回调期间不依赖仍会变化的借用表面。
- source / owned 对应尺寸最多 **16,777,216 像素**，单个 RGBA backing-store 上界约 **64 MiB**；PNG Blob 输出上限 **64 MiB**，编码超时 **15 s**。成功、失败、取消、超时后 owned width / height 归零，迟到 callback 不再下载。
- 下载成功 click 后 object URL 延迟 1 s 回收；失败立即回收，anchor 始终移除。文件名默认 `${chartId}.png`，本地额外替换 Windows 非法文件名字符。
- 剪贴板 DTO 上限 **32 MiB**，先以作者 / 快照下界拒绝过大作者，再验证最终序列化估算；capture 与 Pinia publication 均有作者 / 引用资源的脱离引用复制。该预算为 UTF-16 控制数据估算，不是整个浏览器实际峰值内存。
- Canvas 编码内部复制、Blob / object URL 的引擎实现内存、source 与 owned 同时存活的峰值、Worker / WASM 既有作者任务传输均尚未实测。没有宣称整条链路零拷贝或达到性能标准。

<a id="sheet-22-chart-object-context-actions--接口与公开契约差异"></a>

### 接口与公开契约差异

- 新增四固定命令注册与本地粘贴命令；可从 `FOffice.executeCommand` / Studio 命令 API 调用同一实现。copy / export / paste 声明为本地异步命令，`executeCommandSync` 会在 dispatch 前拒绝；edit / delete 保持同步结果。固定 ES 的 export 本身为 async，copy 经 `Fi` 间接异步；不能只看 `ICommand` 类型声明就称全部同步。
- `ChartOverlay` 增加 `active?: boolean`、`openChartEditor?: (target) => boolean` 与 `select-chart` / `object-change` 事件。事件只驱动选中和从权威模型刷新工作台视图，不创建第二次历史；原 standalone `remove-chart` emit 保留。
- `EChartsCanvasRenderer.getImageFrame` 返回借用 `HTMLCanvasElement/sourceVersion`。宿主会话和 Clipboard 状态由应用拥有，内容模型不存宿主 token。
- P16 时固定 open-focused 的可选 `route` 尚未映射，显式请求会拒绝。后续 P17 已接入本地 Ant 表单、DTO / 能力 / 系列校验和会话；完整差异和未验收项见独立证据，没有标为完整 API 验收。
- 上游复制 hook 纳入通用 drawing clipboard / paste，并处理跨工作簿和 GRID / CHART placement；本地现阶段使用图表专用剪贴板与本地粘贴命令，按 HTML / 文本来源标记接入 grid paste。未补齐一般 drawing group、多对象复制、Office 外部图形 clipboard 格式或跨工作簿依赖导入。

<a id="sheet-22-chart-object-context-actions--草稿与验收状态"></a>

### 草稿与验收状态

本批写入 **34 个 `test` 场景草稿**，按测试入口计数，参数分支不另计：

| 文件 | 场景数 | 验证意图 | 本批运行 |
| --- | ---: | --- | --- |
| [chart-object-clipboard.contract.test.js](../../packages/office-studio/tests/chart-object-clipboard.contract.test.js) | 10 | 作者 / 图片脱离引用、同工作簿跨表绑定、篡改 / 旧源 / ID / 位置拒绝、资源引用、双格式来源、权限 / 主图、目标别名 / session、ticket、IME / 快捷键、DTO 预算 | 未运行 |
| [chart-image-export.contract.test.js](../../packages/office-studio/tests/chart-image-export.contract.test.js) | 7 | 实际源身份与一次 snapshot 调用、预算 / preflight、借用所有权、abort / late callback、失败 / 旧作者、超时、anchor / URL 释放 | 未运行；mock 编码不是 PNG 样本验收 |
| [chart-object-commands.contract.test.js](../../packages/office-studio/tests/chart-object-commands.contract.test.js) | 9 | Facade / 命令复制粘贴历史与 JSON、跨表 / 跨簿边界、事件 / 权限、veto / 旧目标、同步拒绝、主图、route 转发 / 无效组合（P17 改写原预期）、迟到复制 / 关闭、真实资源引用历史管线 | 未运行；资源 / 数值 fixture 不替代 Worker 或图片验收 |
| [chart-object-actions.browser.test.js](../../packages/office-studio/tests/chart-object-actions.browser.test.js) + [真实工作台 fixture](../../packages/office-studio/tests/fixtures/chart-object-actions.html) | 8 | ExcelWorkbench / Ant / ECharts / Canvas2D 的菜单、Drawer 编辑、剪贴板 / grid paste、真实 PNG 下载及解码像素对照、删除历史、主题 / 主图 / 焦点、迟到 callback 与重开会话不夺焦点、IME 与外部文本边界 | 未运行 |

浏览器 fixture 不替换实际编辑器：使用真实 `ExcelWorkbench`、统一 ConfigProvider、Facade / 作者提交、ECharts 和办公 Canvas；仅观察 / 延迟平台完成回调以覆盖取消，PNG 场景记录实际 owned 编码位图并计划与真实下载文件解码结果比较。浏览器草稿选择 Canvas2D，未由此证明 WebGPU 后端。

本批只读固定来源和当前文件、手工静态审阅并写入代码 / 文档。**没有执行测试、类型检查、前端构建、浏览器、dev / Vite 服务、Cargo / WASM、性能基准、服务验收或 `git diff --check` 等自动检查；没有提交或打包发布。** 所有按钮、菜单、模型、文件和浏览器闭环均保持“未验收”。

<a id="sheet-22-chart-object-context-actions--仍需实现或验证"></a>

### 仍需实现或验证

1. 前端实现 / 验收：`IChartEditPanelRoute` 后续接线与完整 element 直接编辑缺口见 P17；跨工作簿源工作表、pivot 与图片依赖导入；一般 drawing clipboard / 分组多对象；外部 Microsoft Office 图形剪贴板互操作。
2. 前端实现：真正 chart-sheet 创建 / 导入 / 独立布局和 GRID / CHART paste placement；当前 metadata adapter 与 +24 px 默认偏移不构成完成证明。
3. 文件验收：内部 JSON 草稿仍须运行；XLSX / OOXML 的 drawing、chart、源绑定与图片资源写回 / Office 重开仍需本项目解析 / 写出链路和真实样本。不能把内部 JSON reopen 或 PNG 下载草稿当成 Office 转换验收。
4. 跨模块验收：真实系统剪贴板能力 / 权限失败、Canvas2D 与 WebGPU、字体 / 缩放 / DPR、焦点与输入法、合作权限变化 / 服务 ACL、undo/redo 与宿主关闭需要浏览器 / 文件 / 服务证据。
5. 性能验收：同数据集首屏、滚动、编辑、缩放、作者 Worker / WASM 任务、编码耗时、主线程长任务、帧时间、传输与峰值内存均未测；保留“未验收”，不声称已优化或达标。

以上是持续对齐范围内的缺口，不是最终范围缩减；其中路由、跨工作簿导入、图表工作表和外部 clipboard 是前端工作，不能转记为后端自动补齐。

---

<a id="sheet-22-chart-special-mark-direct-editing"></a>

<a id="sheet-22-chart-special-mark-direct-editing--sheet-22-专属图表标记直接编辑p20未验收"></a>

## SHEET-22 专属图表标记直接编辑（P20，未验收）

更新：2026-11-26。承接 [P19 通用图表元素直接编辑](SHEET-22-chart-editing.md#sheet-22-chart-element-direct-editing)，本批补 Pareto 柱形／累计线、Waterfall 来源角色／全局自动合计、复合 Pie 合计扇区／主副图连接线。代码和测试草稿已经落盘；测试、类型检查、构建、浏览器、文件样本和性能检查按用户要求统一后置，状态均为 **未验收**。

P19 的专属 mark 缺口是该历史批次的状态，本批只更新下述 4 个 direct-edit kind。真源 Pie 扇区／标签、通用系列／点、标题、绘图区、对象菜单和 P17 面板路由沿用既有实现，不重复计入本批增量。所有 Sheets／Docs／Pro 的最终范围保持完整。

<a id="sheet-22-chart-special-mark-direct-editing--固定来源与实现差异"></a>

### 固定来源与实现差异

固定基线：**Univer v1.6.0**，commit **`eaf4cfa04fabdbcfc922c692f3450459f8a29546`**，只读根 `E:\rust_test\univer`。对应 Pro 公开 ES／类型快照在 `.research.local/univer-1.6.0/packages`；本批读取快照作为对照，不安装或依赖商业 SDK。

| 来源 | 本批核对的契约与差异 |
| --- | --- |
| [float-menu/types.d.ts](../../.research.local/univer-1.6.0/packages/chart-ui/lib/types/float-menu/types.d.ts) | 7 个 mark direct-edit kind 包含 `pieAggregateStyle`、`pieConnectorStyle`、`paretoStyle`、`waterfallStyle`；Pareto part 为 bar／line；Waterfall 不提供 base 角色编辑。本地新增这 4 个 kind，复用 P19 浮动工具 |
| [pie-mark-patch.d.ts](../../.research.local/univer-1.6.0/packages/chart-ui/lib/types/float-menu/pie-mark-patch.d.ts) | 独立 Pie direct color／fillOpacity patch 和 connector patch，合计与真源扇区不是同一作者目标 |
| [chart-types.d.ts](../../.research.local/univer-1.6.0/packages/engine-chart/lib/types/chart-builder/chart-types.d.ts)，约 352–356、396–414 行 | Slice style 有 explosion／color／fillOpacity；composite 含 secondaryPlot.connector、aggregate.label／style。本地复用既有 `options.pie.secondaryPlot`、`aggregateLabel`，增加独立 `aggregateStyle`，不改写为上游内部 composite schema |
| [chart-ui ES](../../.research.local/univer-1.6.0/packages/chart-ui/lib/es/index.js) 的 `hs`、`ql`、`Eu`、`Du` | hit → 配置目标／特殊 mark 选择；`Eu` 分 Pie slice／aggregate 与连接线；`Du` 分 Pareto part、Waterfall source-role patch。压缩源码按函数小片段阅读，不能用按钮名或类型声明证明全部运行态行为 |
| [P17 面板证据](SHEET-22-chart-editing.md#sheet-22-chart-edit-panel-routing)、[P19 元素证据](SHEET-22-chart-editing.md#sheet-22-chart-element-direct-editing) | 沿用真实 `FChart.update`、`sheet.command.update-chart`、`sheet.command.chart.open-focused-panel`、Drawer、选区和内容历史；本批不新增 Facade／index 或另一套作者历史 |
| ECharts **6.1.0**：`packages/office-studio/node_modules/echarts`；ZRender **6.1.0**：`node_modules/.pnpm/zrender@6.1.0/node_modules/zrender` | 复用实际 native view、display list、attached text、transform／clip／contain 和 z-order。Graphic fallback 给实际绘制命令附同一身份，不用 HTML 估算 hitbox |

本批读取了固定版公开源码和类型，未运行上游演示或 Microsoft Office。Office 元素格式与复合图表的公开可观察行为作为产品语义参照；上述接线不能表述为已经核实全部上游交互、像素或 Office 文件保真。合计扇区额外复用本地边框／填充纹理能力，与上游 Slice style 的公开字段存在差异，须保留实测验收。

<a id="sheet-22-chart-special-mark-direct-editing--入口分类与局部写入"></a>

### 入口分类与局部写入

按作者 scope 分类，本批新增 **4 个 direct-edit kind、8 类 scope**：Pareto 2，Waterfall 来源角色 3＋全局 subtotal 1，复合 Pie 2。scope 是运行时选择类别，不是按钮总数，也不代表所有图型完成。

入口增量：**常驻 Ribbon 根 0、插件扩展 Ribbon 根 0、Ribbon 溢出根 0、对象右键根 0、浮动工具组件 0、浮动动作根 0**。复用 P19 的标题／关闭 → Ant Form → 作用域说明 → 恢复格式／More／Apply → Error Alert 顺序和 4 个已有动作；专属 mark 不显示“选择系列”。classic／grid 工作台都经同一 Canvas 上下文入口。

| scope／真实入口 | 控件与作者写入 | 显隐、权限与命令 |
| --- | --- | --- |
| Pareto bar：实际柱形及 attached 数据标签 | 复用 Pareto bar controls，写 `options.pareto.barStyle` 的 color／opacity／border／label | 不写源系列颜色或专属 point map；Apply → `FChart.update` → `sheet.command.update-chart`；More → `paretoBarSeries` |
| Pareto line：实际累计线、标记及数据标签 | 复用 cumulative controls，写 `options.pareto.cumulativeLineStyle` 的 color／opacity／width／dashType／point／label | 稳定 runtime ID 与柱形分离；More → `paretoLineSeries` |
| Waterfall positive：真实来源的正值角色及标签 | 写 numeric 或 exact-name source 的 `waterfallStyles.positive` | 按实际最高 named author layer 选择；不修改 pointRoles、其他来源或角色 |
| Waterfall negative：真实来源的负值角色及标签 | 同上，写 `waterfallStyles.negative` | 同上；More → 真实 bound `waterfallSeries` |
| Waterfall subtotal：真实来源的合计角色及自动排列合计 | 同上，写 `waterfallStyles.subtotal` | 真源／自动排列合计共享其角色作者，不发明源点 identity |
| Waterfall global subtotal：堆积模式自动合计 | 写 `options.waterfall.styles.subtotal` | 仅 stacked 且 `useSubtotal !== false`；没有 source binding，不创建 sentinel 系列。关闭自动合计、改图型或切表后旧 scope 失效 |
| Pie aggregate：主图实际合计扇区及标签 | 写独立 `options.pie.aggregateStyle` 与既有 `aggregateLabel` | 仅 pieOfPie／barOfPie；runtime aggregateIndex 只描述几何，不写 `series.dataPoints[aggregateIndex]`；More → `pieStyle` |
| Pie connector：实际两条主副图连接线 | 写 `options.pie.secondaryPlot.connector` 的 visible／color／width／opacity／dashType | 两条线共用一个作者 scope；Delete 只隐藏连接线；visible=false、width=0 或 opacity=0 不绘制／命中；More → `pieStyle` |

复合 Pie 完整面板复用同一 controls，配置控件净增 **16**：aggregateStyle 11（color 1、纹理 3、opacity 1、explosion 1、border 5），connector 5。`aggregateLabel` 是原字段，仅随合计分组移动，不计增量。纹理颜色和隐藏连接线的其他设置按状态条件显隐，不能把控件定义数当成同时可见入口数。

共同能力判断沿用真实文档／工作表权限、owner、sheet、revision、busy、当前图元和输入法状态；只读可查看禁用表单，不发作者命令。Enter／F2／Escape、dirty More、失败反馈和宿主焦点恢复沿用 P19。Delete 对其他专属 scope 被选择态消费，不删源数据、系列或整图；恢复格式保留 Pareto／Waterfall 独立 point maps、Waterfall 角色名称及 Pie aggregateLabel。

**More 定位仍有差异**：既有公开 route 只有 tab／section／seriesId／axisId／container。Pareto 能定位 part，Waterfall 能定位来源系列和 waterfall 分组，但尚不能定位具体 role；Pie 能定位 pieStyle，但尚不能精确定位 aggregate／connector 子字段。本批不扩展 Facade 或公开 route 契约，这部分保留未完成。

<a id="sheet-22-chart-special-mark-direct-editing--模型渲染与生命周期"></a>

### 模型、渲染与生命周期

- `ChartCanvasElement` 增加 `mark` discriminator；directEdit 使用上述 4 个 kind。Waterfall 只有全局自动 subtotal 可以没有 binding。来源 binding 校验 field、sourceName、numeric／exact-name selector 和规范化 seriesId；base、无来源 positive／negative、非法 aggregateIndex 等被拒绝。
- Pareto bar／line 的 native view、实际 datum 图元及 attached text 统一映射到专属 scope；graphic 路径的柱形／累计线／标签同样带 metadata。累计线 runtime ID 为 `office-chart-pareto-line:${JSON.stringify(chartId)}`。不把累计派生值伪装为原始 dataPoint。
- Waterfall graphic 标记来自既有计算结果的真实角色／来源，堆积全局 subtotal 保留合成身份。计算仍复用本项目既有 Worker／Rust/WASM 准备路径，不增加 JavaScript 权威累计／瀑布计算器。
- 新 `ChartPieAggregateStyleOptions` 含 color／fillOpacity／fillPattern／border／explosion；connector 使用既有 `ChartLineOptions`。校验覆盖颜色／嵌套线条／分离范围，aggregate 纳入渐变作者校验。runtime theme 和缺省值不写入作者快照。
- 合计专属 style 为最高作者层；旧快照在 synthetic-index dataPoints 中的历史外观仍作为 fallback 读取。新编辑写独立 aggregateStyle，重分区／合计索引变化不会把新格式移写到源点。恢复格式移除独立层，继续保留旧快照和源点数据。
- 合计 explosion 实际改变扇区 center；布局按最大 explosion 留空间，连接线起点跟随合计扇区实际边缘。connector 缺省仍可见、主题中性颜色、1px 实线；隐藏／零宽／零透明度不留下可选 graphic。
- scoped patch 仅投影浮动表单负责的作者字段，不提交 unrelated draft、源数据、其他角色／系列／point maps。既有 `mergeChartOptions` 和 canonical update 负责模型更新、撤销重做、保存及重开；runtime binding、bounds 和 selection 不持久化。
- `chartCanvasElementCompatible`／`chartSpecialMarkCompatible` 在 pending author completion 期间也退休图型不兼容或已关闭全局自动合计的 scope。已真实提交后的晚完成只能结束其原会话，不能重新打开被关闭的标记菜单或夺走新宿主焦点。

模块归属为 `features/charts` 的纯模型／patch planner、主线程真实几何适配与 Vue／Ant 浮动视图。App、解析、文件写出、Rust crate、Worker 协议和 WASM lease 不在本批修改范围；这是对既有计算边界的接线，未进行性能优化或宣称零拷贝改进。

<a id="sheet-22-chart-special-mark-direct-editing--文件与接口变化"></a>

### 文件与接口变化

本批 **22 个文件：16 源码、5 测试／fixture、1 独立证据**。新增源码 3 个，其他源码在原有模块内接线。图片、Docs、ExcelWorkbench、Facade／index、package 和锁文件没有本批修改；共享目录其他在途改动不计入本批。

| 文件 | 本批修改 |
| --- | --- |
| [domain/model.ts](../../packages/office-studio/src/domain/model.ts) | 增加 Pie aggregate style 类型与两个嵌套作者字段；不覆盖其他模型改动 |
| [chart-pie.ts](../../packages/office-studio/src/features/charts/chart-pie.ts) | 新增合计有效样式、继承／历史 fallback、连接线缺省／隐藏与合计 explosion helper |
| [chart-pie-settings-controls.ts](../../packages/office-studio/src/features/charts/chart-pie-settings-controls.ts) | 新增合计／connector controls，浮动和完整面板共用 |
| [chart-special-mark-edit.ts](../../packages/office-studio/src/features/charts/chart-special-mark-edit.ts) | 新增专属 scope label／controls／signature／patch／reset／Delete／兼容判断 |
| [chart-option-validation.ts](../../packages/office-studio/src/features/charts/chart-option-validation.ts) | 校验新增 Pie 作者 DTO |
| [chart-gradient.ts](../../packages/office-studio/src/features/charts/chart-gradient.ts) | aggregate 渐变作者校验 |
| [chart-element-interaction.ts](../../packages/office-studio/src/features/charts/chart-element-interaction.ts) | 专属 metadata、key、native runtime union、边界重建／校验与 More route |
| [echarts-element-interaction.ts](../../packages/office-studio/src/features/charts/echarts-element-interaction.ts) | 专属 native view／datum／attached text 身份接线 |
| [echarts-option.ts](../../packages/office-studio/src/features/charts/echarts-option.ts) | Pareto 累计线稳定 runtime ID |
| [chart-element-edit.ts](../../packages/office-studio/src/features/charts/chart-element-edit.ts) | 委托专属 planner，增加图元兼容入口 |
| [chart-draw.ts](../../packages/office-studio/src/features/charts/chart-draw.ts) | 真实 Pareto／Waterfall／Pie 合计与连接线的绘制／标签 metadata 及样式 |
| [chart-pie-layout.ts](../../packages/office-studio/src/features/charts/chart-pie-layout.ts) | 独立 aggregate explosion 与跟随真实扇区的 connector endpoints |
| [chart-type-settings-controls.ts](../../packages/office-studio/src/features/charts/chart-type-settings-controls.ts) | 复合 Pie 完整配置复用 controls，增加可选第 4 参数 `data?: ChartData` |
| [ChartSettingsFields.vue](../../packages/office-studio/src/features/charts/views/ChartSettingsFields.vue) | 唯一生产调用传入 projection data，继承预览用真实 source／aggregate count |
| [ChartElementFloatMenu.vue](../../packages/office-studio/src/features/charts/views/ChartElementFloatMenu.vue) | 复用原组件，显示专属作用域说明／测试身份，不显示升系列动作 |
| [use-chart-element-editing.ts](../../packages/office-studio/src/features/charts/views/use-chart-element-editing.ts) | pending 期间也退休不兼容图型／自动合计 scope |
| 下表 3 个新测试模块 | 新增 25 个未运行测试声明 |
| [chart-element-interaction.contract.test.js](../../packages/office-studio/tests/chart-element-interaction.contract.test.js) | 更新 Pareto 专属 binding 断言，原 8 个声明不变 |
| [chart-object-actions.html](../../packages/office-studio/tests/fixtures/chart-object-actions.html) | 测量 selector 支持 markKind／markPart／globalMark 与 directEdit.binding.seriesId |
| 本证据文件 | 来源、分类、作者／命令闭环、草稿和未验收缺口 |

接口变化限于本地图元 runtime union、Pie 嵌套作者类型、纯 helper 和 controls 的可选 data 参数。没有新增公开 Facade 方法、内容 command ID、undo 源、Office schema 或 Worker／WASM 协议。

<a id="sheet-22-chart-special-mark-direct-editing--测试草稿与执行状态"></a>

### 测试草稿与执行状态

按 `test(...)` 声明手工计数，参数／图型循环不另计：**本批新增 25 条，全未运行**；本批涉及测试模块声明总数 **33**（新增 25＋原 interaction 8）。P19 的 34 条声明数未变，不将重用的 8 条再算新测试。

| 草稿 | 新增声明 | 意图 |
| --- | ---: | --- |
| [chart-special-mark-edit.contract.test.js](../../packages/office-studio/tests/chart-special-mark-edit.contract.test.js) | 10 | Pareto 两个作者层与 point 保留／恢复；numeric／name Waterfall 角色隔离、全局合计／关闭自动合计拒绝；Pie 独立 aggregate／connector patch／reset／Delete；no-op／旧图型拒绝；controls 有效样式与 DTO 校验／深克隆 |
| [chart-special-mark-rendering.contract.test.js](../../packages/office-studio/tests/chart-special-mark-rendering.contract.test.js) | 8 | 真实 ECharts SVG SSR／ZRender view／contain；native／graphic Pareto；实际 Waterfall 来源／全局合计；两种复合 Pie 真源点／独立合计／连接线；隐藏／零 paint；重分区／explosion 端点；metadata 与既有 More route |
| [chart-special-mark-direct-editing.browser.test.js](../../packages/office-studio/tests/chart-special-mark-direct-editing.browser.test.js) | 7 | 完整 ExcelWorkbench／Ant 表单／Canvas2D 的真实测量命中、独立编辑／历史／save-reopen；numeric／name Waterfall 与 dirty More；全局合计；两种 Pie aggregate；connector 样式／More／Delete；只读／模拟 composition／真实提交后晚完成与切图型／切表 |

渲染草稿为 preparedData 构造对应真实源工作表和单元格，满足 `assertChartSourcePresent`；不以空工作簿绕过源身份。浏览器草稿复用现有 canonical-completion gate：延迟的是已真实执行 `FChart.update` 后的 completion，不替换内容命令。Drawer 的 Escape 关闭使用生产 `keyboard=!busy` 契约。这些只经过静态阅读，实际运行结果仍未知。

可替换 UI 均复用 `antdv-next` 的 ConfigProvider／Form／FormItem／Input／InputNumber／Select／Switch／ColorPicker／Button／Tooltip／Alert 和现有 ChartOptionFields；绘制、命中、选择框继续 Canvas，无新增原生输入桥或其他组件库。theme token／popup container 已接线，**明暗主题、浮层、焦点和系统 IME 仍未实际验证**。

本批仅阅读／搜索文件、固定源码和手工静态审阅，写入实现、测试草稿与证据。**没有运行测试、类型检查、构建、dev／Vite、浏览器、Cargo／WASM、基准、服务或 `git diff --check` 等自动检查；没有提交、发布、安装 SDK 或修改 package／锁文件。**

<a id="sheet-22-chart-special-mark-direct-editing--剩余缺口"></a>

### 剩余缺口

1. 25 条新草稿与 P19 草稿尚未运行，类型和构建结果未知。主题／缩放／DPR／权限变更／竞争弹窗／系统中文 IME／真实字体 shaping 尚未验收，合成 composition 事件草稿不等于系统输入法验收。
2. More 尚不能精确定位 Waterfall role 或 Pie aggregate／connector 子字段；上游不规则 overlay／semanticId／嵌套元素、opaque seriesId、3D／Radar 原生逐点等仍有差异。
3. 本批 4 个专属 direct-edit kind 不代表 7 个上游 mark kind 或 45 图型全部覆盖。P19 的多级分类 expand／collapse、Pivot field button／overflow、heatmap／hierarchy／graph／wordCloud／chord 等专属元素缺口继续保留，不添加空操作充数。
4. 内部 save／reopen 草稿不等于 XLSX／DOCX／独立 Office 重开或保真验证；真实 Office 图表样本、源更新／重分区／跨工作簿复制及完整撤销重做文件闭环仍待实测。
5. 首屏、滚动、编辑、缩放、native index 重建、Worker／WASM 准备、传输复制次数／字节、内存和大样本均未测量，保持性能未验收，不声称已优化或达标。

以上是当前实施和验收缺口，不缩减完整 Univer Sheets／Docs／Pro 工作台的交付范围。

---

<a id="sheet-22-hierarchy-ant-tooltip"></a>

<a id="sheet-22-hierarchy-ant-tooltip--sheet-22--sheet-24treemap--sunburst-的-ant-tooltip-与原生祖先悬停"></a>

## SHEET-22 / SHEET-24：Treemap / Sunburst 的 Ant Tooltip 与原生祖先悬停

2026-11-25。接续[主、副标题批](SHEET-22-chart-text-layout.md#sheet-22-title-subtitle-contract)，处理既有图表属性清点中的悬停提示缺口。本批只落盘前端实现、测试草稿和证据；全部 **未验收**。按当前工作约束，没有运行测试、类型检查、构建、开发服务、浏览器、Rust/WASM、基准或新增自动检查。

<a id="sheet-22-hierarchy-ant-tooltip--来源入口与可观察语义"></a>

### 来源、入口与可观察语义

- 固定 Univer 为 `E:\rust_test\univer`，v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`；商业包只作静态参考。[图表审计 P26 / P27](SHEET-22-chart-type-audit.md) 已清点 Treemap / Sunburst 的公开 API、数据/样式页面、层级契约、权限和内容历史。本批没有新增常驻、扩展根或溢出按钮，也没有新增作者配置；两种图型沿用既有 Canvas 上下文悬停路径，事件名称和提示行数不作为功能完成数量。
- [engine-chart 固定归档](../../.research.local/univer-1.6.0/archives/engine-chart-1.6.0.tgz) 的 `package/lib/es/index.js`：`qce`（字符 offset 337583）对 Treemap `1048576`、Sunburst `2097152` 使用默认开启的 item 提示；专属 converter 保留实际 formatter。`eke`（约 1519990）给树图的正父自身值生成残差，并在残差中保留 `semanticNode`；`tke`（约 1521110）显示原父路径、语义总量、自身数值及子节点合计，不把残差 ID 当类别。
- 同一归档的 `XOe`（1517208）明确以当前节点的 `value / 根语义合计` 显示一位小数百分比，路径来自 semanticPath；self / child 同时非零才追加两项。`QOe`（紧随 XOe）保持 `nodeClick=false`、`sort=null` 与 ancestor emphasis。Treemap 对应 converter 同样使用 ancestor emphasis；悬停不生成作者 mutation。
- A1:C8 的既有有符号层级样本：[Treemap fixture](../../packages/office-studio/tests/fixtures/chart-treemap-fixtures.js) 与 [Sunburst fixture](../../packages/office-studio/tests/fixtures/chart-sunburst-fixtures.js)。North 语义总量 13、自身 −5、后代 18；South 总量 9、自身 3、后代 6；全部根总量 22。树图 South 残差提示仍报告父总量 9；旭日图 South 残差报告自身 3、占总量 13.6%，原父路径和 self=3 / child=6 保留。两种面积/角度语义没有互换。
- ECharts 当前项目锁定 6.1.0。本批通过 Context7 查阅 [tooltip.showContent](https://github.com/apache/echarts-doc/blob/master/en/option/component/tooltip.md)、[实例 on/off](https://github.com/apache/echarts-doc/blob/master/en/api/echarts-instance.md) 与 [鼠标事件的 params.data](https://github.com/apache/echarts-doc/blob/master/en/api/events.md)。查询指定 6.1.0，返回 master 文档，只作 API 参考，不能当固定版运行证据。静态读取本地锁定 `echarts/lib/core/echarts.js::_initEvents` 可见其沿真实事件 target 的父链取 dataIndex，并通过 getDataParams 发出 raw data；未调用该内部方法或复制其命中算法。

<a id="sheet-22-hierarchy-ant-tooltip--实际前端改动与接口"></a>

### 实际前端改动与接口

- [chart-content-tooltip.ts](../../packages/office-studio/src/features/charts/chart-content-tooltip.ts) 提供纯 presentation：ChartContentTooltip、层级上下文、两种语义 formatter 和文本投影。路径与权重从已准备数据的真实 native raw item 读取，不根据标签或像素坐标重建层级。非法/非有限字段不生成提示；树图子合计或旭日图百分比溢出也不生成虚假有限值。
- [echarts-treemap-option.ts](../../packages/office-studio/src/features/charts/echarts-treemap-option.ts) 与 [echarts-sunburst-option.ts](../../packages/office-studio/src/features/charts/echarts-sunburst-option.ts) 各自生成轻量 `contentTooltip` runtime。闭包只保留字段名及必要的总量/数字格式/日期系统，沿用既有 semanticNode 或 flat Sunburst facts，不再额外复制一棵语义子树。原有 formatter 仍调用同一 presentation；native tooltip 为 `showContent=false`、`triggerOn=none`，其 richText 配置不会显示浮层。
- [echarts-hierarchy-tooltip.ts](../../packages/office-studio/src/features/charts/echarts-hierarchy-tooltip.ts) 以每实例的公开 on/off 订阅 mouseover、mousemove、mouseout、globalout。只接受对应 seriesType 的真实项事件与有效 dataIndex；renderer 每次转发新点前清旧 capture，空白项或其他组件事件不能沿用上个节点。销毁只解绑本 binding 的四个函数，先释放 capture，不清除其他订阅；一个 off 抛错后仍尝试全部自有句柄，构造回滚报告原订阅错误，dispose 报告首个解绑错误。renderer 即使解绑报错也继续释放该 native 实例和画布，然后报告首个错误。
- [echarts-option.ts](../../packages/office-studio/src/features/charts/echarts-option.ts) 将这两个 runtime 放进既有 officeChartPointer；它们在 setOption / bitmap signature 前移除。[echarts-renderer.ts](../../packages/office-studio/src/features/charts/echarts-renderer.ts) 保留原生 ZRender pointer 转发、锁定 frame listener 的 pending emphasis 应用及 surface version 更新，移除这两种图型的 showTip/hideTip 动作。getContentTooltip 读取已采样同一 CSS 点的 capture，不再触发第二次事件或内容命令。
- 既有 Chord / Relation 的 getContentTooltip 对象、kind、id 和 index 仍保留；层级新增 `kind=hierarchy-node`、native dataIndex 与 view ID。它们是 renderer 的暂态身份，不能作为作者节点或保存模型。没有修改 Facade、domain、命令 ID、Worker DTO、WASM lease 或原生 Office 文件协议。
- [ChartOverlay.vue](../../packages/office-studio/src/components/ChartOverlay.vue) 以共同 presentation 类型接现有受控 `antdv-next Tooltip`。多行文本继续使用实际 container 语义样式，统一 ConfigProvider / token / 明暗主题；Canvas 内容绘制与按钮命中区保留。hitbox 添加 data-chart-id 诊断属性，支持多个图表独立定位；没有新增可替换原生输入。
- view-only 工作表仍可悬停，编辑沿原 canEditWorksheetProtection 判断；提示不改 revision、内容历史、Undo/Redo 或保存点。原生实例的 DPR 替换、setOption 失败、retain、dispose 先解绑 capture，再释放画布；类型变成其他图型时解绑层级监听。pointer 转发/刷新失败会清 capture 并使内容缓存失效，后续重画前不读旧提示。

<a id="sheet-22-hierarchy-ant-tooltip--模块与计算归属"></a>

### 模块与计算归属

层级权重继续由既有 ChartStatisticsService / Worker / Rust 的 hierarchy job 提供，本批不增加聚合算法。纯 presentation 属于 charts 的模型/视图适配；浏览器 ECharts adapter 拥有真实图形命中和原生祖先高亮；Vue / antdv-next 拥有可替换提示浮层。坐标沿用现有 CSS 像素、对象原点、zoom 和 scroll 契约；DPR 仅用于 raster surface，不再次缩放 native hit。捕获的数据和 popup 状态不持久化，不写领域对象。

<a id="sheet-22-hierarchy-ant-tooltip--草稿与未验收范围"></a>

### 草稿与未验收范围

- [chart-hierarchy.contract.test.js](../../packages/office-studio/tests/chart-hierarchy.contract.test.js)：7 个未运行草稿，覆盖残差/有符号语义/格式、旭日图占比、非法事实、真实项事件的契约筛选、空白/leave 清理、两个实例及精确解绑、native 隐藏配置与共同 formatter、订阅回滚与多个 off 失败时全部尝试及原/首个错误。事件 port 的替身只验证 binding 契约，不证明 ECharts 运行时命中。
- [chart-hierarchy-tooltip.browser.test.js](../../packages/office-studio/tests/chart-hierarchy-tooltip.browser.test.js) 与 [实际 Overlay fixture](../../packages/office-studio/tests/fixtures/chart-hierarchy-tooltip.html)：4 个未运行草稿，计划覆盖双图型实际父/残差图形、Ant role=tooltip、只读和 revision 隔离、空白/leave/Escape/合成 window blur、主题/zoom/scroll、prepared facts 刷新及卸载/同 ID 新宿主。fixture 使用真实 OfficeStudio、公开数据投影、ECharts Canvas、ChartOverlay、Ant ConfigProvider；以 preparedData 隔离统计准备并用 Canvas2D 复制现有位图，不是完整工作台/WebGPU 或性能验收。倍增 prepared facts 是下一准备结果的替身，不验证真实源编辑到 Worker 的链路。
- 改写[既有 Treemap renderer 草稿](../../packages/office-studio/tests/chart-treemap-renderer.browser.test.js)和[既有 Sunburst renderer 草稿](../../packages/office-studio/tests/chart-sunburst-renderer.browser.test.js)各 1 个：检查提示只由 Ant presentation 输出、native Canvas 无重复提示字、ancestor / leave / reentry 保留。另在[Sunburst 既有契约草稿](../../packages/office-studio/tests/chart-sunburst.contract.test.js)追加 native hidden 断言。这些旧草稿本轮也没有运行。
- Treemap 固定 `tke` 使用原始数字，本地继续保留此前的 source formattedValue / formattedSelfValue 优先行为；旭日图继续 label.format 优先、source display 回退。自己的/子节点合计文案仍为现有中文，与上游完整多语言策略不同。纯文本 Ant 内容替代上游 HTML / 本地旧 Canvas richText 的排版，不复刻字号、边距、marker、HTML dir 或像素细节；完整 RTL / 混合方向 / 复杂脚本与窄视口尚未核实。
- 深树/大文本/极小扇区、透明边框与叠加标签命中、祖先 banner / 残差真实命中、空源到有源、只读 ACL 全部上下文、触摸/键盘可访问悬停、焦点/真实窗口 blur/IME、类型切换与失败恢复、多个宿主同时存在、实际 DPR / 两后端 / Docs 宿主均未验收。悬停提示迁移不代表标题/系列选择、浮动工具栏、拖动或所有图型 tooltip 入口已经完成；其余图型 native 可替换提示仍待逐项接同一 Ant host。
- 没有新增后端或文件写回能力，没有运行 XLSX/DOCX 或 DrawingML 样本。没有耗时、帧时间、长任务、传输字节、峰值内存或真实释放测量；事件 capture 与缓存策略只是代码实现，不能称性能达标或整链路零拷贝。
- 本批仅作源读取与局部静态代码阅读；没有执行任何新增检查，测试/类型/浏览器/文件/性能全部继续 **未验收**。完整 Sheets / Docs / Pro 工作台目标保持有效。

---

<a id="sheet-22-plot-area-direct-editing"></a>

<a id="sheet-22-plot-area-direct-editing--sheet-22--sheet-24p15-绘图区选择拖动大小与独立恢复"></a>

## SHEET-22 / SHEET-24：P15 绘图区选择、拖动、大小与独立恢复

2026-11-25，接续[绘图区既有配置审计](SHEET-22-chart-type-audit.md)和[标题直接编辑](SHEET-22-chart-text-layout.md#sheet-22-title-direct-editing)。本批前端代码、15 个新增测试场景草稿及本文已落盘，状态均为 **未验收**。按用户当前“先实现、后统一验证”安排，本批未运行测试、类型检查、构建、dev server、浏览器、Rust/WASM、性能基准、`git diff --check` 或自动链接检查。

<a id="sheet-22-plot-area-direct-editing--固定来源与证据边界"></a>

### 固定来源与证据边界

固定只读仓库为 `E:\rust_test\univer`，Univer v1.6.0、commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。以下字符 offset 属于固定发布 ES 的静态阅读位置；归档内路径指归档成员，不冒称已检出的独立源码文件。

| 来源 | 静态核实结果与边界 |
| --- | --- |
| [chart-ui ES](../../.research.local/univer-1.6.0/packages/chart-ui/lib/es/index.js)，`Wi` 40058、`Yi` 40630 | PlotArea 能力映射包含 Column、Bar、Line、Area、Scatter、Bubble、Combination、Pie、Radar 九族；映射到本地既有目录为 31 项。族/目录数量不是 UI 按钮数量，也不是图型验收数量。 |
| 同文件 `Kr.PlotArea` 19105、`Ru/Bu` 201621、`Ku/qu/Ju` 207206 | 确认 plot-area 配置键、样式状态观测/投影以及共用 `commit({ [key]: value })` 的作者组路径。该通用路径不能单独证明存在四坐标输入、独立恢复或拖动作者入口。 |
| 同文件 `hs` 91523、`ql` 182316 | 已阅读的 chart element hit / 浮栏映射没有 plot-area kind；本轮静态搜索没有定位实际四坐标 section 或 plot 拖动/resize 写入。不能据此断言上游不存在这些能力，也不把本地新增入口记为已核实 Univer 入口。 |
| [engine-chart 1.6.0 归档](../../.research.local/univer-1.6.0/archives/engine-chart-1.6.0.tgz)，`package/lib/es/index.js::Y6` 1532157 | 确认实际矩形校验：四项为有限数字；left/top ≥ 0；width/height > 0；left + width ≤ 1；top + height ≤ 1。因此“矩形范围约束未核实”已由此次固定 ES 阅读补齐；本地仍有普通对象校验和 `1e-12` 边界容差差异。 |
| 同一 ES `X6` 1532382 | 四个归一化字段乘整个图表 width/height；缺省图表尺寸为 468 × 369。定位基准是完整外框，不是先扣标题/轴后的内框。 |
| 同一 ES `gke/$6/e8` 约 1534375–1535900、`_ke` 1536839 及随后 `r8` | 自动布局包含标题、图例、轴留边和 adaptive/RTL 分支；有效 manual 矩形原样复制。自动 Pie 有 best-fit 及历史 .55、部分隐藏图例/标签 .925 分支，Doughnut .5、Radar .65；其他从自动 grid 归一化。manual grid 使用 `containLabel:false`、`outerBoundsMode:'auto'`。本地自动 seed 不宣称复制这些像素算法。 |
| 同一 ES `g7/v7` 1672236 / 1672682 | 事件/overlay 包含真实 hit bounds 和 localPoint；本轮已阅读映射没有 plot kind。上下文选择/拖动协议尚无固定版直接对应入口证据。 |
| 同归档的 `package/lib/types/types.d.ts:867::IChartPlotArea`、`package/lib/types/chart-builder/chart-types.d.ts:502::IChartPlotAreaSpec`、`package/lib/types/models/chart-render/converter/render-spec-operators/plot-area.d.ts`、`package/lib/types/models/chart-render/converter/render-spec-operators/grid-operator.d.ts`、`package/lib/types/chart-element-interaction/chart-element-hit-layout.d.ts` | 确认矩形类型及转换、grid、命中模块职责。类型声明与上述 ES 阅读一起构成配置依据；不是运行证据。 |

本批边缘选择、显式按钮、浮栏、正文拖动、八向调整大小和键盘操作属于本地 Office 语义交互实现；对应 Microsoft Office 样本/公开演示尚未实测。源事实、实现选择及待核实项分别保留，不能以按钮名称推断等价或将 Pro 范围缩减为本批切片。

<a id="sheet-22-plot-area-direct-editing--入口分类顺序与计数"></a>

### 入口分类、顺序与计数

本批不新增常驻 Ribbon、插件扩展根项或 More 溢出根项。上游只核实九族/31 项能力映射、配置键和作者组路径；实际 PlotArea 输入/恢复按钮总数、classic/grid 位置与运行显隐未定位，仍待继续清点。

| 本地分类 | 顺序与布局 | 数量 | 显隐、禁用与调用 |
| --- | --- | ---: | --- |
| 既有图表设置区值入口 | 手动开关 → left → top → width → height；四项均为完整图表外框的百分比 | 5 | 限上述九族；坐标限手动模式显示。保留设置面板既有草稿/应用作者路径。 |
| 既有设置区新增恢复子动作 | 开关恢复整组；left/top/width/height 分别恢复自动值 | 5 | 按是否有作者值及与 automatic 的差异判断；单项恢复保留其余三项，不兼容组合仍是可纠正草稿。 |
| 选中图表上下文入口 | 图表对象右上方“绘图区”Ant Button | 1 | 仅选中且支持 PlotArea 的图表显示；只读可进入查看。不可见 plot 仍可通过此入口打开恢复表单，不制造不可见命中。 |
| 新上下文浮栏值入口 | 顶部手动开关；两列坐标，首行 left/top，次行 width/height | 5 | 自动模式坐标显示 automatic 值；手动模式编辑 local draft。只读、作者提交中、组合输入中禁用相应动作。 |
| 新浮栏恢复子动作 | 四坐标行内恢复 → 自动位置 → 自动大小 → 整组自动布局 | 7 | 四项独立恢复保留其他字段；自动位置只改 left/top，自动大小只改 width/height；整组清除 plotArea。全部先改草稿，由 Apply/Enter 提交。 |
| 新浮栏宿主动作 | 底部“应用修改”、顶部关闭 | 2 | 有效且有差异时可应用；关闭/Esc 丢弃未提交草稿并向仍存活的原图表宿主恢复焦点。 |
| Canvas 覆盖层大小 handles | nw → n → ne → e → se → s → sw → w | 8 | 都是 Ant Button；按实际可见 plot bounds 定位。只读或提交中禁用；对边固定，指针松开写一次完整矩形。 |

边缘/正文命中、悬停轮廓、方向键、Shift 加速和 Delete/Backspace 单独作为交互行为记录；不把它们与控件数量相加推导上游入口或功能完成数量。恢复、Apply/关闭是动作，九族/31 项是能力目录，二者统计口径不同。

<a id="sheet-22-plot-area-direct-editing--模块归属计算域与协议"></a>

### 模块归属、计算域与协议

对照[完整工作台架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture)与[WASM 平台/内存契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)：作者矩形沿用 charts 领域模型 `ChartPlotAreaOptions`；归一化、命中、移动/大小算法是独立可测试 helper；自动 seed 复用既有 chart layout；ECharts 是 Canvas 适配器；浮栏/handles 属于 Vue/Ant 视图；内容修改由既有 Facade、统一命令、候选准备、权限、内容历史与内部保存链路编排。

`ChartCanvasPlotAreaTarget` 是主线程 surface 暂态 DTO，包含 `frame/plot/bounds?/area/automatic/manual`。它不进入持久化模型或跨 Worker/WASM 协议。命中和四字段交互是有界小操作，本批保留前端路径，尚无同数据集基准证明它优于 WASM；图表重准备仍沿现有 Worker/WASM 作者链路。本批没有新增计算引擎、buffer lease 或文件转换协议，也没有零拷贝/性能达标主张。

<a id="sheet-22-plot-area-direct-editing--已落盘的前端行为"></a>

### 已落盘的前端行为

- [chart-plot-area-interaction.ts](../../packages/office-studio/src/features/charts/chart-plot-area-interaction.ts) 使用同一 `chartPlotFrame` / shared layout 提供的绘图区矩形。自动 seed 复用 `chartPlotAreaFromFrame`；manual 由原矩形直接归一化，避免把低于自动 seed 下限的既有作者宽高放大。target 的矩形与字段解除引用，不由整图外框、文字或 series marks 猜测 plot。
- 绘图区轮廓/handles 剪裁到 chart frame。完全不可见时不生成命中、线条或 handles；显式入口可打开表单恢复。未选中仅命中边缘，容差为 `5 / zoomScale()`，即 5 个屏幕像素；选中后正文可拖动。优先级为标题 → 图例 → 绘图区 → Sankey 内容 → 整图。
- 拖动超过 4 个屏幕像素才创建 preview；preview 不改作者矩形、图表 position/size 或内容历史。指针松开提交最后一份完整矩形一次，提交期间保留 preview，失败后回作者状态。移动保留宽高并限制整个矩形在 0..1；八向大小固定对边，最小拖动尺寸为 8 个图表逻辑像素，已有更小 manual 矩形保留原下限。
- [ChartPlotAreaFloatMenu.vue](../../packages/office-studio/src/features/charts/views/ChartPlotAreaFloatMenu.vue) 的手动开关、四个百分比及全部恢复只修改 local draft。Apply 或数字 Enter 合并完整矩形提交；无效组合显示 Ant Alert，不发布内容、不悄悄夹紧其他字段。清空坐标时，提交候选取该字段的 automatic 值。整组恢复写 `plotArea:undefined`，保留标题及其他图表选项。
- [chart-plot-area-controls.ts](../../packages/office-studio/src/features/charts/chart-plot-area-controls.ts) 为既有开关/四坐标添加恢复动作，复用本地自动 seed；单项恢复不连带修改其他坐标。无效恢复组合仍由设置面板保留供纠正，作者候选校验拒绝无效提交。
- 选中绘图区后，图表宿主方向键移动矩形；handle 的方向键调整对应边，Shift 为 10 个逻辑像素。Delete/Backspace 恢复 plot 自动布局，不删除图表。Canvas 键盘计算使用最新作者 plotArea，避免下一帧重绘前重复使用旧 frame 的矩形。
- 只读可以选择/查看，作者字段和 handles 禁用。Escape、外部指针、滚动、zoom/theme/font 变化、窗口 blur/resize、DPR、ResizeObserver、工作表/宿主切换和卸载结束编辑会话。关闭后只向仍存在的原宿主恢复焦点。

上述为代码接线效果，实际交互、命令历史及保存/重开仍待运行；未以空操作或提示消息充当图表实现。

<a id="sheet-22-plot-area-direct-editing--作者路径与异步隔离"></a>

### 作者路径与异步隔离

统一路径为 `FOffice.newAPI(studio) → getWorkbook(workbookId) → getSheetBySheetId(sheetId) → getChartById(chartId) → FChart.setOptions({plotArea}) → sheet.command.update-chart`。本批不创建新命令，也不改 Facade 源码或 ChartOverlay 的既有 emit payload；浮栏、拖动、键盘与设置区沿用图表内容历史/准备事务。

[ChartOverlay.vue](../../packages/office-studio/src/components/ChartOverlay.vue) 复用 `ChartTitleAuthorContext` / `chartTitleAuthorContextMatches`，检查 owner/workbook/sheet/chart/revision/snapshot 的作者上下文；查询 revision 前先确认 workbook 仍存在。通用检查命名为 `chartElementSelectionIsCurrent`，原标题 wrapper 保留。

浮栏 apply callback 捕获选中对象，旧输入不会动态写入新选区。真正拖动、Canvas 键盘编辑及删除恢复更新 generation，淘汰旧未提交草稿；标题/绘图区作者请求互斥，拖动期间拒绝浮栏作者更新。作者提交成功等待 `nextTick` 再更新 selection context；菜单同步草稿使用作者矩形，不复制尚未重绘的 preview target。失败时必要由 Overlay Alert 报告，preview 在 finally 清除。

已 Apply/松开的内容请求继续遵守现有候选事务的版本/权限与 Promise 语义；关闭视图不另造撤销协议。hover/selection/reset draft 不写 revision；真实作者变更的事件、历史及 JSON 重开使用既有机制，仍需后置测试。

<a id="sheet-22-plot-area-direct-editing--内部接口与修改文件"></a>

### 内部接口与修改文件

- `ChartEChartsOption.officeChartPlotArea?:ChartCanvasPlotAreaTarget`：绘制准备传递精确 plot/automatic geometry；在 ECharts `setOption` 和 signature 生成前拆除。
- `ChartCanvasLegendFrameOption.plotArea?:ChartCanvasPlotAreaTarget`：shared legend rebuild 更新其 target；完整 render、缓存命中同步 target，legend 失败恢复旧 target。
- `EChartsCanvasRenderer.getPlotAreaTarget/getPlotAreaHit`：仅返回 chart-local surface 几何/命中，不作者写入。
- [index.ts](../../packages/office-studio/src/index.ts) 增加导出既有领域类型 `ChartPlotAreaOptions`。领域模型本批未改；共享 DrawCommand、live Promise、内容历史、保存模型和 Worker/WASM 协议沿用既有契约。

本批共 13 个文件，其中 8 个代码文件、4 个测试/fixture 和本文：

| 分类 | 文件 |
| --- | --- |
| 纯交互与既有设置 | [chart-plot-area-interaction.ts](../../packages/office-studio/src/features/charts/chart-plot-area-interaction.ts)（新增）、[chart-plot-area-controls.ts](../../packages/office-studio/src/features/charts/chart-plot-area-controls.ts) |
| Canvas 适配 | [echarts-option.ts](../../packages/office-studio/src/features/charts/echarts-option.ts)、[echarts-legend.ts](../../packages/office-studio/src/features/charts/echarts-legend.ts)、[echarts-renderer.ts](../../packages/office-studio/src/features/charts/echarts-renderer.ts) |
| Ant 浮栏与宿主 | [ChartPlotAreaFloatMenu.vue](../../packages/office-studio/src/features/charts/views/ChartPlotAreaFloatMenu.vue)（新增）、[ChartOverlay.vue](../../packages/office-studio/src/components/ChartOverlay.vue) |
| 图表类型导出 | [index.ts](../../packages/office-studio/src/index.ts) |
| 新测试草稿 | [chart-plot-area-interaction.contract.test.js](../../packages/office-studio/tests/chart-plot-area-interaction.contract.test.js)、[chart-plot-area-interaction.browser.test.js](../../packages/office-studio/tests/chart-plot-area-interaction.browser.test.js) |
| 扩展测试/fixture | [chart-gradient-layout-facade.contract.test.js](../../packages/office-studio/tests/chart-gradient-layout-facade.contract.test.js)、[chart-title-interaction.html](../../packages/office-studio/tests/fixtures/chart-title-interaction.html) |
| 独立证据 | 本文 |

`chart-plot-area.ts` 本批未改；Workspace/OfficeStudio/Facade 非图表段、后端及中央清单由主任务持有。工作区还有标题等既有批次改动，本表只统计本批文件，不把整个工作区计为本批成果。

<a id="sheet-22-plot-area-direct-editing--测试草稿与静态审阅"></a>

### 测试草稿与静态审阅

新增 15 个场景草稿，全部未执行：

| 文件 | 新增数量 | 计划验证 |
| --- | ---: | --- |
| [chart-plot-area-interaction.contract.test.js](../../packages/office-studio/tests/chart-plot-area-interaction.contract.test.js) | 8 | target/31 项能力映射与解除引用；裁剪/边缘/正文/不可见；八 handles/Canvas 轮廓；移动与整矩形边界；八向固定对边及小 manual 保留；独立恢复/无效草稿/整组恢复；native/shared metadata 与 legend rebuild；标题作者与其他选项保留。 |
| [chart-gradient-layout-facade.contract.test.js](../../packages/office-studio/tests/chart-gradient-layout-facade.contract.test.js) | 1（文件共 4） | helper 生成 resize 矩形后调用既有 live setOptions；一次 command/revision；Undo/Redo；position/size/source/title 保留。 |
| [chart-plot-area-interaction.browser.test.js](../../packages/office-studio/tests/chart-plot-area-interaction.browser.test.js) | 6 | 真实 plot 边缘/上下文按钮与四字段单次提交；正文 preview/旧输入/Undo/Redo/JSON；八 handles；无效草稿及全部恢复；只读/权限/public veto/视图/宿主；键盘/Delete、标题优先、native/shared legend rebuild 和 metadata 拆除。 |

复用真实标题 fixture，并扩展 plot target/point/driver。使用 OfficeStudio、Facade、ChartOverlay、Ant、ECharts 和 Canvas2D；`preparedData` 仅隔离 paint 准备，作者提交仍需要统一验证阶段生成匹配的真实 Worker/WASM。浏览器草稿等待 target.manual/area 与作者一致，避免只见 busy 结束而误认为 Canvas 已重绘；拖动 preview 另等几何变化。旧宿主迟到数值使用合法矩形候选，标题切换也先创建合法未提交 plot draft，不依赖无效范围偶然阻断旧输入。

静态阅读复核了源路径/版本、target 与 paint 的同源关系、恢复对其他作者字段的保留、preview 到作者调用、generation/宿主/revision 隔离、legend rebuild 与 metadata 拆除；未执行自动检查或运行断言。控件签名依据此前 Context7 查阅的 Antdv Next InputNumber `update:value/pressEnter/composition`、Switch `checked` 文档及本地 [InputNumber 类型](../../node_modules/antdv-next/dist/input-number/index.d.ts)。这些资料均不是运行验收。

<a id="sheet-22-plot-area-direct-editing--ui差异与剩余缺口"></a>

### UI、差异与剩余缺口

本批新增/修改的可替换 UI 使用 `antdv-next` 的 Form/FormItem、InputNumber、Switch、Button、Tooltip、Alert，handles 也为 Ant Button；Canvas 轮廓/命中/preview 属于编辑器内核。主题来自现有统一 ConfigProvider 和 `theme.useToken`，覆盖浮栏背景/边框/阴影和 handle 状态；没有新增原生表单控件。InputNumber composition 期间阻止 Enter/作者动作，未创建另一套 DOM 模型。主题、实际焦点和操作系统输入法均尚未运行核验。

1. 固定版四坐标输入/恢复入口和 plot hit/拖动/大小写入协议尚未定位；本地新增交互的 Office 行为样本尚未核实，不能标为完全复刻 Univer。
2. 本地 automatic seed 包含标题、图例和活动次轴留边，但 fixed adaptive/RTL、Pie .55/.925、Doughnut .5、Radar .65 等布局分支仍存在算法差异。恢复取本地同源 automatic geometry，不宣称上游像素一致。
3. 最小 drag 尺寸、4/5 屏幕像素阈值、完整矩形 0..1 clamp、按 Apply/Enter 批量提交、无效草稿保留和独立恢复是本地交互选择。有限范围已获 ES 依据；`1e-12` 校验容差仍是明确本地差异。
4. 真实 OS IME、触屏/多指、窄屏浮栏/弹层、焦点归还、尺寸/DPR/字体变化和两种渲染后端的实际交互闭环仍未验收。
5. 所有 45 图型/全部变体、Docs 嵌入、协作 ACL、公共事件全路由、XLSX/DOCX 写回/独立重开仍需完整实现与验证；本批没有删去目标，也不将 JSON 重开草稿等同于 Office 保真。
6. target、DrawCommand 与指针 preview 有主线程 JS 分配；大样本首屏/滚动/编辑/缩放、主线程长任务、跨 Worker/WASM 复制/传输及内存没有测量，性能保持未验收。

中央 P15/标题状态与后端需求由主任务协调更新。本批只补本切片证据，完整 Sheets/Docs/Pro 工作台仍按原清单继续推进。

---

<a id="sheet-22-relation-word-cloud-resources"></a>

<a id="sheet-22-relation-word-cloud-resources--sheet-22--sheet-24relation-与-wordcloud-资源闭环补充"></a>

## SHEET-22 / SHEET-24：Relation 与 WordCloud 资源闭环补充

2026-11-25。前端实现继续推进；本记录全部保持 **未验收**。没有运行测试、类型检查、构建、Cargo/WASM、浏览器、开发服务或性能基准。45 项图型目录、同名按钮和下述测试草稿均不代表全部功能完成。

<a id="sheet-22-relation-word-cloud-resources--固定依据与入口边界"></a>

### 固定依据与入口边界

- Univer 固定源：`E:\rust_test\univer`，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`，v1.6.0。
- Pro 声明：[Relation Builder](../../.research.local/univer-1.6.0/packages/engine-chart/lib/types/facade/builders/f-relation-chart-builder.d.ts)、[WordCloud Builder](../../.research.local/univer-1.6.0/packages/engine-chart/lib/types/facade/builders/f-word-cloud-chart-builder.d.ts)。商业包仅静态参考，没有安装商业 SDK 或依赖其服务。
- 可复查运行源码：[engine-chart 归档](../../.research.local/univer-1.6.0/archives/engine-chart-1.6.0.tgz) 中 `package/lib/es/index.js`。`Hae` 先调用 `va` 识别矩阵，再选择 `Wae` / `Gae`；`va` 的 converted DTO 条件为 N 条数据、N+2 dimensions、N+1 source columns。`Gae` 校验所有端点及有限非负权重，保留零权重、重复有向边，self incident 权重只加一次；`Wae` 只累计出边权重。
- WordCloud 的公开 `setMaskImage(resourceId)` 明确接受宿主资源 ID；不能将 ID 当网络路径。公开六个专属方法为 shape/reset、mask/clear、repeat/reset；本地 `setMaskImageResource` 为宿主适配扩展，不能计入上游六项。
- Relation 的公开十二个专属方法覆盖 layout、value sizing、emphasis、circular label rotation、force、node shape 的设置与恢复。本轮没有据十二个方法存在声称它们已经通过真实交互验收。
- 新词云边栏继续使用既有图表设置上下文入口，不增加 Ribbon 根入口。轮廓来源有 3 个本地选择；形状有 10 个值，内置遮罩有 20 个 ID。候选图片引用/上传各 1 项，重复开关 1 项，字号/旋转数值 3 项，并有清除/恢复动作。选择值数量不是功能数量。固定版完整边栏位置、分组顺序、显隐效果及商业图片轮廓仍未核实，完整清点继续受[图表审计](SHEET-22-chart-type-audit.md)约束。

<a id="sheet-22-relation-word-cloud-resources--本轮实际落盘"></a>

### 本轮实际落盘

<a id="sheet-22-relation-word-cloud-resources--relation-自动矩阵识别"></a>

#### Relation 自动矩阵识别

- [chart-relation-data.ts](../../packages/office-studio/src/features/charts/chart-relation-data.ts) 对本地普通单元格的 row-major 输入识别 N 行、名称/分类两列、N 列权重；首列节点名须逐行匹配后 N 列标题，名称非空且唯一。显式 `mapping.relationFormat` 和显式 edge mapping 优先；自动识别不写成第二份作者配置。
- [chart-record-projection.ts](../../packages/office-studio/src/features/charts/chart-record-projection.ts) 使用同一识别结果确定 primary fields，避免先按 edge roles 验证而拒绝有效矩阵；隐藏矩阵主列仍按共同可见性规则处理。
- [chart-relation-settings-controls.ts](../../packages/office-studio/src/features/charts/chart-relation-settings-controls.ts) 和 [ChartSettingsFields.vue](../../packages/office-studio/src/features/charts/views/ChartSettingsFields.vue) 显示自动识别结果，矩阵下隐藏 edge 字段；显式配置与恢复自动识别继续走 detached draft → `sheet.command.update-chart`。
- 本地 N+2 row-major 输入与上游 converted DTO 的 N+1 source columns 不同；匹配名称及显式 override 是本地无歧义规则。没有宣称上游内部 DTO 已被逐字复刻。矩阵数值的有限非负校验也是本地诊断边界；上游 `Wae` 对 `typeof number` 的直接接受行为仍有差异。
- 较早审计中的“所有图关系跳过零值并合并重复边”通则不适用于本项目当前 Relation：本地实现保留零值、原始空白名称和每条重复边，契约草稿单独覆盖这些差异。

<a id="sheet-22-relation-word-cloud-resources--wordcloud-宿主图片资源"></a>

#### WordCloud 宿主图片资源

- [model.ts](../../packages/office-studio/src/domain/model.ts) 增加图表图片 DTO；浏览器 Blob/ImageBitmap/FileReader/URL 对象不进入作者模型。上传候选通过 `wordCloud.maskImageResource` 暂存，正式发布后移入 `metadata.chartImageResources` 并清除候选载荷，避免同时持久化两份图片。
- [chart-image-resources.ts](../../packages/office-studio/src/features/charts/chart-image-resources.ts) 集中校验 ID、MIME、data URL/base64 实际长度及 URL 类型。单张 8 MiB，注册表字符串估算 32 MiB、至多 4096 项；拒绝持久化 blob URL、裸资源 ID 作为 URL、冲突 ID 和不一致引用。预算是本地功能边界，不是堆内存实测。
- `OfficeStudio.commitChartChange` 的同一候选内容事务发布引用与注册表；remove-chart / worksheet remove 派生剩余引用并清理资源。多个图表可共享相同资源；历史快照各自持有注册表，撤销/重做恢复相应资源及引用。
- [chart-word-cloud-mask.ts](../../packages/office-studio/src/features/charts/chart-word-cloud-mask.ts) 先解析当前候选/工作簿资源，再处理内置 ID 和明确 URL/data URL；缺失 ID 返回稳定诊断，不再 `fetch(resourceId)`。响应校验 MIME、声明/实际字节并流式有界读取。完成、取消或版本过期关闭 ImageBitmap、清空 img、撤销 object URL；无 signal 的过期 decode 同样释放迟到 bitmap。
- 注册资源优先于同名内置 ID；直接 URL 的响应需要明确图片 MIME。候选上传使用内联 data URL，本轮没有外部上传服务。注册表边界已与主任务协调，后续 COMMON-12 的通用资源模型迁移仍需保持所有权/保存协议。
- [chart-statistics-service.ts](../../packages/office-studio/src/features/charts/services/chart-statistics-service.ts) 从宿主传入资源解析器，authoring 不再跳过 Relation/WordCloud 真实布局。无可排布词条时也尝试验证图片遮罩；失败不会被“只有配置保存”当成成功候选。authoring 准备实际结果不进入保存模型。
- 注册表/data URL 转 Blob、字形 raster/Worker buffers 仍有复制；预算计入源字符串、chunk/Blob 和画布估算。解码器内部峰值及 fallback img 的真实分配尚未测量，没有声称零拷贝或性能优化达标。

<a id="sheet-22-relation-word-cloud-resources--uiapi-与生命周期"></a>

#### UI、API 与生命周期

- [ChartWordCloudSettings.vue](../../packages/office-studio/src/features/charts/views/ChartWordCloudSettings.vue) 使用 `antdv-next` Form.Item / Select / Input / Upload / Button / Switch / InputNumber / Alert，替换原通用词云专属控件；继承工作台统一 ConfigProvider/token，没有新增原生可替换表单控件。
- Upload 的 `beforeUpload` 返回 false，读取只更新 detached draft；图片引用和载荷一起交给现有 Apply。读取期间 Apply 禁用；关闭、切换 session、草稿替换、disabled 或组件卸载会取消 FileReader，迟到结果不能更新其他草稿。Upload 与其 Button 同时禁用，文件读取同步失败也释放监听与回调。
- [ChartEditorPanel.vue](../../packages/office-studio/src/components/spreadsheet/ChartEditorPanel.vue) / [ChartInsertDialog.vue](../../packages/office-studio/src/features/charts/views/ChartInsertDialog.vue) 传递 active/session 与资源 loading；组件不承担文件解析、Office 写出或布局求解。
- [facade.ts](../../packages/office-studio/src/api/facade.ts) 的 Builder / FChart 增加本地 `setMaskImageResource`；`setMaskImage` / `clearMaskImage` 切换时清候选载荷，继续复用同一图表命令、权限和文档历史。
- Context7 的 `/antdv-next/antdv-next` Upload 文档作为 `beforeUpload=false` / disabled 行为参考，查询传入本地版本 1.8.3，返回 main 文档；不是固定 1.8.3 的运行验证。主题、焦点恢复、选择文件后的焦点和 IME 均仍需浏览器验收。

<a id="sheet-22-relation-word-cloud-resources--契约草稿与剩余验收"></a>

### 契约草稿与剩余验收

- [chart-relation-word-cloud.contract.test.js](../../packages/office-studio/tests/chart-relation-word-cloud.contract.test.js)：矩阵/edge 优先级、原始名称/零值/重复边、hidden primary columns、资源预算/冲突/JSON 重开、流式 MIME/字节拒绝、取消/过期 bitmap 与 FileReader 回调释放、词云 all-zero/repeat/font mapping。
- [chart-relation-word-cloud-facade.contract.test.js](../../packages/office-studio/tests/chart-relation-word-cloud-facade.contract.test.js)：同一 Apply 的引用/注册表、undo/redo、保存重开、冲突/缺失原子拒绝、源版本变化期间的迟到资源、Relation 矩阵 live commands。使用独立物化 tuple transport；[平台 fixture](../../packages/office-studio/tests/fixtures/chart-resource-platform-fixture.js) 的签名占位字节和 Canvas mock 仅用于隔离宿主，不能作为真实图片/求解器验收。
- [chart-word-cloud-settings.browser.test.js](../../packages/office-studio/tests/chart-word-cloud-settings.browser.test.js)：草稿计划覆盖真实 antdv-next Upload、真实 Canvas PNG/bitmap 解码、关闭/替换取消、统一主题和输入焦点。文件仅写入，没有启动测试或浏览器。
- 全部草稿未运行。仍缺真实 Worker/Rust 结果对照、上游运行/商业遮罩效果、完整侧栏入口清点、跨宿主 Docs 图表资源适配、ACL/协作/共享/异步取消全场景，以及 XLSX/DOCX/native Office 保存重开与视觉样本；不将 JSON 保留称为原生 Office 渲染等价。
- Sheets / Docs / Pro 完整工作台范围持续有效；后端后置、未验收项和本轮局部前端工作均不构成最终范围缩减。

<a id="chart-drag-retained-frame-2026-12-01"></a>

## 2026-12-01 图表拖动高频路径

- 用户反馈插入后的图表拖动不跟手。静态追踪发现：位置草稿触发所有图表 option 生成、renderer signature 序列化；浮层输出又使工作表重新枚举稀疏单元格、计算格式和文本布局。图表与工作表分别排入 RAF，额外等待一次浏览器帧。
- 固定版来源：`E:/rust_test/univer/packages/drawing-ui/src/controllers/drawing-update.controller.ts` 的位置更新分支使用 `object.transformByState({ left, top })`（298、431 行附近），保留已有绘图对象。本项目沿用位置与内容分离的行为，用已有 ECharts 栅格和统一 Canvas 场景实现，没有引入另一套 DOM 图表层。
- [ChartOverlay.vue](../../packages/office-studio/src/components/ChartOverlay.vue) 分开作者内容与位置草稿失效。平移复用画面、版本及命中索引；尺寸变化仍重绘。作者指纹按响应式模型缓存，避免每个 pointermove 序列化完整 chart。数据、主题、DPR、缩放及字体变化仍走内容失效；切换宿主、权限、取消和 pointerup 的单次命令提交保持原有检查。
- [scene.ts](../../packages/office-studio/src/rendering/spreadsheet/scene.ts) 提供保留单元格场景和组合绘图层两个阶段；[SpreadsheetCanvas.vue](../../packages/office-studio/src/components/spreadsheet/SpreadsheetCanvas.vue) 缓存前者。绘图层继续遵循四个冻结分区、共同 z-order、presence、行列头及水印顺序。[ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 接收已在 RAF 内合并的输出后，经 Vue nextTick 直接刷新主画布，并取消重复排帧。
- 回归草稿补入现有 [chart-overlay-scene.contract.test.js](../../packages/office-studio/tests/rendering/chart-overlay-scene.contract.test.js)、[echarts-renderer.browser.test.js](../../packages/office-studio/tests/echarts-renderer.browser.test.js)、[sheet-drawing-workbench.browser.test.js](../../packages/office-studio/tests/sheet-drawing-workbench.browser.test.js)：位置更新不重扫单元格、冻结分区和层级、缓存尺寸/DPR/失效边界、主画布同帧呈现、拖动期间不产生历史、提交一次及撤销重做/取消。
- 已执行仅语法、Vue 模板/样式解析、相对引用与 diff 空白检查；未执行测试、类型检查、构建或浏览器。真实帧延迟、长任务、内存和同数据集前后性能比较仍未验收，不能据代码路径变化宣称拖动性能已达标。统一验证需覆盖多图表/大稀疏表、Canvas2D/WebGPU、缩放、冻结、尺寸拖动、切换宿主和权限撤销。

### 同日续修：保留实际绘制结果与合并指针输入

用户继续反馈卡顿后，检查确认此前保留的是布局命令，两个后端仍逐帧读取全部单元格命令。现在 [渲染合同](../../packages/office-studio/src/rendering/contracts.ts) 增加可选的不可变背景前缀，由工作表视口持有并在内容、几何、权限或样式变化时替换。只有工作台显示接入此前缀，普通场景、打印和截图仍保留完整命令序列。

- [WebGPU](../../packages/office-studio/src/rendering/webgpu.ts) 将稳定单元格层直接绘入 GPU render attachment，后续帧采样该纹理，重新提交绘图、行列头和覆盖层。背景清除 alpha 为 1，离屏 attachment 与采样分属不同 pass；resize、字体变化、替换和 dispose 释放旧纹理。
- [Canvas2D](../../packages/office-studio/src/rendering/canvas2d.ts) 保留一个同 backing-store 尺寸的单元格画布。平移和编辑草稿帧复用它，避免重复执行单元格文字与边框绘制；DPR、背景、字体和场景 owner 变化重新绘制，dispose 释放监听和画布。

两后端额外单元格背景限一个视口、最多 64 MiB backing pixels；更大视口保留完整命令绘制，不截掉内容或降低像素精度。该缓存上限是内存策略，非真实性能/显存测量结果。字体加载同时失效工作表文字布局和后端绘制缓存，避免仅重绘旧测量命令。
- `ChartOverlay` 的位置/尺寸 pointermove 仅保存最新坐标，在同一 RAF 应用一次；pointerup 应用最后坐标后提交原命令，取消清理待处理坐标。删除对整本工作簿的同步 deep watch，改为工作簿引用与图表作者指纹等明确依赖。图表内容、冻结分区、共同层级、主题和权限行为继续沿用原链路。
- 无条件格式的普通工作表不再为了场景构建创建两份整表条件格式/公式镜像。新增后端保留、失效及资源释放草稿合入既有 [render-surface 合同](../../packages/office-studio/tests/rendering/render-surface.contract.test.js)，未运行。模拟 GPU 合同不能替代真实 GPU 性能测量。

固定版实现依据补充：`engine-render/src/components/sheets/spreadsheet.ts` 的视口缓存与 `_applyCache`、`extensions/background.ts` 的可复用背景，以及原 drawing-update 控制器。已确认参考 HEAD 仍为 `eaf4cfa04fabdbcfc922c692f3450459f8a29546` 且工作树干净。WebGPU attachment/采样边界另核对 [GPUWeb usage rules](https://github.com/gpuweb/gpuweb/blob/main/design/UsageValidationRules.md) 与 [格式能力规范](https://gpuweb.github.io/gpuweb/#texture-format-caps)。本批不增加功能根或变更 WASM 协议；真实性能、显存峰值及全部浏览器场景仍未验收。
