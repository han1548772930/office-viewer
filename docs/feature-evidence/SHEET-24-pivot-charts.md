# 透视图创建、字段按钮与源生命周期

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-24 独立/关联透视图创建、字段命令与 Facade](#sheet-24-owned-pivot-charts)
- [SHEET-24 独立与关联透视图字段引擎](#sheet-24-pivot-chart-engine)
- [SHEET-24 透视图四区字段按钮与筛选条件 UI](#sheet-24-pivot-chart-field-buttons-ui)
- [SHEET-24 配对创建与透视图显示开关 UI](#sheet-24-pivot-chart-pair-ui)
- [SHEET-24 透视图创建与字段面板](#sheet-24-pivot-chart-ui)
- [SHEET-23 / SHEET-24：透视报告与 owned / linked 图表的来源生命周期](#sheet-24-pivot-source-lifecycle)

<a id="sheet-24-owned-pivot-charts"></a>

<a id="sheet-24-owned-pivot-charts--sheet-24-独立关联透视图创建字段命令与-facade"></a>

## SHEET-24 独立/关联透视图创建、字段命令与 Facade

日期：2026-11-26。状态：实现及合同草稿已落盘，**未验收**。本批续接 [SHEET-25 共享连接](SHEET-25-slicer-connectivity.md#sheet-25-slicer-connections)，覆盖真实 owned/linked 创建、字段配置、一次作者事务、权限、事件和快照保存；不把入口或草稿数量计为功能通过。

<a id="sheet-24-owned-pivot-charts--固定依据与入口口径"></a>

### 固定依据与入口口径

固定 OSS 为 `E:\rust_test\univer`，Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。只读核对项目保留的发布类型与 ES，未将商业 SDK 加入依赖：

- [sheets-pivot-chart/types.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart/lib/types/types.d.ts)：Range/PivotTable 来源 union、initialFieldsConfig、字段设置与报告编辑 DTO。
- [f-pivot-chart.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart/lib/types/facade/f-pivot-chart.d.ts)：来源、字段、选项、刷新、删除及 builder 的公开契约。
- [sheets-pivot-chart-ui 发布 ES](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart-ui/lib/es/index.js)：`G/Hn/Un` 创建与来源选择，`W` 面板 operation，轴菜单和浮层入口。
- 完整标签/分组/order/classic/grid、条件、两条互斥根、两个创建子项、四个固定轴子项和动态层级清点见 [UI 独立记录](SHEET-24-pivot-charts.md#sheet-24-pivot-chart-ui)。本批常规 Ribbon 根增量为 **0**；operation alias、字段枚举和 API 不计为新的 Ribbon 根。

模块为 `SHEET-24 → SHEET-23/SHEET-22`：Vue/Ant 管理 UI 与临时草稿，命令编排权限/历史/事件，Pivot 服务提供唯一报告聚合，Chart 服务复用源读取与作者数据投影。未向 App/store 添加聚合器。控制 DTO 属于 TypeScript 领域边界；本批尚未迁移大型 Pivot 计算到协议 2 的 retained Rust/Worker 路径，不能宣称性能或零拷贝达标。

<a id="sheet-24-owned-pivot-charts--已落盘行为"></a>

### 已落盘行为

| 行为 | 实际路径与边界 |
| --- | --- |
| 独立区域创建 | `source.kind=range` → detached report → `chart.ownedPivot`；initialFieldsConfig 与图表在同一提交中应用，不创建 worksheet、PivotTable 或输出 cells |
| 关联创建 | `source.kind=pivotTable` 校验完整 unit/subUnit/report 身份；旧 linked ChartConfig 走同一入口，绘图 source 由真实 report 输出推导 |
| 字段编辑 | 四区、添加/移除/移动/排序、显示名/格式/11 类汇总、标签/值过滤、分组/报告选项复用 [字段引擎](SHEET-24-pivot-charts.md#sheet-24-pivot-chart-engine)，不从展示值反算报告 |
| 一次应用 | `configure({patch,fieldsConfig}, context)` 在同一内容事务里校验字段与视觉候选；第二次 source-aware 作者归一化保留刚修改的 owned report 与单次 revision |
| 空报告 | 缺少 row/value 区时返回可继续编辑的空数据契约；完全配置的报告及普通图表仍验证非法字段绑定，不能借空记录绕过校验 |
| 权限与会话 | source read、图表完整 footprint、linked 输出范围的 read/edit；可选 expectedRevision/historyGeneration/userId/host。工作台绑定 active unit/sheet，绑定 Facade 可编辑非活动文档 |
| Before 与 settled | 请求先 clone，两个 Before 目标先捕获，首个观察者后重验版本；取消/异常/重入拒绝原提交。related charts/reports/slicers 的 settled payload 全部先捕获，再隔离观察者发布 |
| no-op/刷新/删除 | 无变化返回接受且不增加历史/settled；refresh 保留作者设置；删除清理未引用图表资源与连接，保留 source cells 和独立 PivotTable |
| 保存与历史 | 统一文档历史保存完整来源、owned report/linked reference、fields/options 和视觉设置；快照重开合同已编写，真实 XLSX 原生往返仍缺 |

五个内容命令为 `sheet.command.add-pivot-chart`、`edit-pivot-chart-report`、`configure-pivot-chart`、`refresh-pivot-chart`、`remove-pivot-chart`，均使用 `sheet.command` 前缀。`sheet.operation.open-pivot-chart-panel` 是面板别名，属于 UI 会话。

公开类新增 `FSheetPivotChart`、`PivotChartConfigBuilder`，FWorkbook/FWorksheet 可查询或创建 owned/linked chart。builder 的 string/FRange/coords/完整 range source、linked reference 与 initialFieldsConfig 委托真实命令；继承 FChart 的视觉 `getOptions/setOptions`，报告选项暂名 `getReportOptions/setReportOptions`，这是明确的上游 API 差异，不能宣称 Facade 全等。

<a id="sheet-24-owned-pivot-charts--文件与合同草稿"></a>

### 文件与合同草稿

| 文件 | 责任 |
| --- | --- |
| [pivot-chart-api-types.ts](../../packages/office-studio/src/features/pivot/services/pivot-chart-api-types.ts) | 来源 union、创建/配置/context DTO 与五命令常量 |
| [pivot-chart-commands.ts](../../packages/office-studio/src/api/pivot-chart-commands.ts) | 内容命令、候选校验、权限/版本、Before/settled、资源清理 |
| [office-studio.ts](../../packages/office-studio/src/api/office-studio.ts)、[events.ts](../../packages/office-studio/src/api/events.ts)、[facade.ts](../../packages/office-studio/src/api/facade.ts)、[index.ts](../../packages/office-studio/src/index.ts) | 注册、公开 API/事件与统一提交 |
| [chart-statistics-service.ts](../../packages/office-studio/src/features/charts/services/chart-statistics-service.ts) | source-aware 二次准备保留新报告和 revision |
| [chart-pivot-data.ts](../../packages/office-studio/src/features/charts/chart-pivot-data.ts)、[chart-record-projection.ts](../../packages/office-studio/src/features/charts/chart-record-projection.ts) | 独立/关联同源读取与空报告绑定 |
| [pivot-chart-facade.contract.test.js](../../packages/office-studio/tests/pivot-chart-facade.contract.test.js) | 24 条声明 / 36 个计划场景 |
| [pivot-chart-empty-projection.contract.test.js](../../packages/office-studio/tests/pivot-chart-empty-projection.contract.test.js) | 5 条声明 / 9 个计划场景 |

主 API/投影草稿合计 **29 条声明 / 45 个计划场景**，使用真实 OfficeStudio/Facade 与非零偏移 source fixture，覆盖创建/配置/历史/重开、跨 sheet、旧 linked、取消/重入、source-aware、权限/过期、refresh/remove、切片器联动与空数据合法性。参数展开数只表示计划用例。

引擎批 [30/51](SHEET-24-pivot-charts.md#sheet-24-pivot-chart-engine)、创建/字段 UI 批 [43/70](SHEET-24-pivot-charts.md#sheet-24-pivot-chart-ui)、[值显示方式引擎](SHEET-23-24-pivot-values.md#sheet-23-24-pivot-show-data-as)与 [API/格式投影](SHEET-23-24-pivot-values.md#sheet-23-24-pivot-show-data-as-facade)各自独立计数，未执行，不混计为本文件的 29/45。

<a id="sheet-24-owned-pivot-charts--差异与待验收"></a>

### 差异与待验收

- UI 的「区域同时创建透视表与图」、轴/member 展开折叠、categoryLevel 与 Canvas 字段/成员浮层尚待后续批接线；本地一个根和 Modal 与上游两条互斥根/360px 面板有明确差异。
- 任意 value index、完整日期条件/查询、全部 Builder/Facade/controls、source replacement/cache migration 继续保留目标，不能从现有字段方法推断已完成。
- 真实 Office PivotCache/PivotTable/PivotChart/chart/slicer parts、资源关系和重新打开、服务端权限/rebase、retained Rust 聚合/预算/取消/复制计量仍缺；详见 [后端需求](../BACKEND_REQUIREMENTS.md)。
- 仅做静态读写、接口回读和草稿计数。测试、类型检查、构建、Rust/WASM、dev/浏览器、Windows IME、主题/焦点、Canvas2D/WebGPU、Office 样本与大数据基准均未运行；状态保持未验收。

---

<a id="sheet-24-pivot-chart-engine"></a>

<a id="sheet-24-pivot-chart-engine--sheet-24-独立与关联透视图字段引擎"></a>

## SHEET-24 独立与关联透视图字段引擎

日期：2026-11-26。状态：实现与契约草稿已落盘，**未验收**。本记录覆盖字段引擎；公开 Facade、Studio 命令、模型迁移、Panel 与浏览器交互由对应主任务记录，不用本记录代替其验收。

后续更新：共享 Show Values As 的固定 15 项、历史兼容项、字段设置与独立/关联报告编辑已落盘，见 [SHEET-23 / SHEET-24 值显示方式证据](SHEET-23-24-pivot-values.md#sheet-23-24-pivot-show-data-as)。本记录的 30 条声明 / 51 个草稿用例属于前一批字段引擎，后续草稿和验证缺口单列；全部仍未验收。

<a id="sheet-24-pivot-chart-engine--固定依据与模块归属"></a>

### 固定依据与模块归属

- 固定 OSS 仓库：`E:\rust_test\univer`，v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。
- Pro 依据使用项目内已保留的 v1.6.0 发布类型和可访问包装实现，不安装或依赖商业 SDK；类型可以证明公开契约，不能证明私有计算实现或运行结果。
- [types.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart/lib/types/types.d.ts)：range/table source union、initialFieldsConfig、14 类 `IPivotChartEdit`、filter query DTO、字段配置与来源同步。
- [f-pivot-chart.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart/lib/types/facade/f-pivot-chart.d.ts)：开头说明 owned/linked 所有权，`setFieldsConfig/resetFields/addField/updateFieldPosition`、值位置、Show Values As、分组/排序/筛选/折叠和视觉入口。
- [pivot-chart-edit.controller.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart/lib/types/controllers/pivot-chart-edit.controller.d.ts)：共享 report edit 与 detached PivotTable 包装路径。
- [pivot-chart-source.service.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart/lib/types/services/pivot-chart-source.service.d.ts) 与 [sheets-pivot-chart.model.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart/lib/types/models/sheets-pivot-chart.model.d.ts)：有效报告解析与 source/report 边界。
- UI 契约同时对照 [menu/schema.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart-ui/lib/types/menu/schema.d.ts) 与 [pivot-chart-field-view.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart-ui/lib/types/views/components/pivot-chart-field-view.d.ts)。本批不新增顶部工作区入口，不改其分类计数。

模块属于完整工作台架构的 `SHEET-24 → SHEET-23/SHEET-22`。领域字段、排序、过滤和分组继续由已有 `features/pivot/services/pivot-engine.ts` 计算；新 `pivot-chart-engine.ts` 只编排所有权、字段实例解析、校验、单次刷新与原子提交。组件、Facade、store 不另建聚合算法。

<a id="sheet-24-pivot-chart-engine--公开入口清点与本批对应"></a>

### 公开入口清点与本批对应

上游 edit union 共 **14 类**。本地 union 在后续值显示方式更新后共 **17 类**：11 类对照上游共享引擎路径，另加 resetFields、setNumberGroup、setDateGroupingMode、setManualGroups、refresh、setShowDataAs 共 6 类。这个计数属于协议类型清点，不能作为能力完成率。

| 上游 edit 类型 | 本地路径与实际作用 | 差异、未实现或未核实 |
| --- | --- | --- |
| setFieldsConfig | 校验真实 source/local ID、区域位置、字段属性、options；复用所有已有 setter 后单次刷新 | 本地 DTO 为 fields/options/dateGroupingMode；不直接接收上游 snapshot/collection JSON。未实现属性显式拒绝 |
| setOptions | 复用报告选项：重复行标签、行/列小计及总计、值放行/列 | 上游其他选项尚未逐项实现，不能吞掉未知键 |
| addField | source ID 或 source 顺序索引；复用字段放置 setter | source 索引解析成稳定 cache ID；重复来源的新增实例需完整配置，addField 沿用已有放置语义 |
| moveField | canonical source ID 解析到唯一实例，明确 local ID 精确移动 | 多个相同 source 实例必须消歧；不默认移动第一个实例 |
| removeFields | source ID 删除该来源的实例，local ID 删除明确实例 | canonical ID 优先；切片器/时间线或 surviving value filter 依赖会拒绝 |
| updateValuePosition | 真正变更共享 report 的值轴行/列并重新计算 | 多值虚拟字段任意 `index` 尚未实现；带 index 的编辑显式拒绝 |
| setFieldSetting | displayName、format、11 类 aggregation 与后续 showDataAs 规则 | 值显示方式见后续独立证据；标签字段不能配置 value aggregation/show rule |
| setFilter | 原始 source 成员的字符串键、isAll、clearAllFilters；清除已有 label/value filter | partialItems、日期条件、hasData、三态过滤查询尚未实现 |
| setValueFilter | 8 类数值比较；valueFieldId 解析成真实 local value instance | 上游更多条件、Top-N 等扩展未实现；无依据不宣称支持 |
| setDateFilter | 无 | 日期条件筛选尚未实现，显式拒绝，不用提示消息充当操作 |
| setCollapse | 无 | 共享 report 折叠、指定成员/层级和 Canvas 字段按钮尚未实现 |
| setCategoryLevel | 无 | 类别层级钻进/上卷尚未实现 |
| setDateGroup | 复用 year/quarter/month/day 分组及明确 Excel-like mode | 仅现有分组语义；上游秒/分钟/小时等完整粒度、分组字段结构尚未对齐 |
| setSort | 标签 ascending/descending/null；真实修改聚合输出顺序 | 上游 sort-info、值排序/手工序列等完整排序语义尚未实现 |

Facade 中的完整字段及来源入口也纳入目标：

| 入口族 | 清点内容 | 本批对应与缺口 |
| --- | --- | --- |
| 所有权、来源与报告读取 | getSourceKind、isLinkedToPivotTable、getSourceRangeInfo、getPivotTableReference、getPivotTable、getFieldsConfig、getSourceFieldsInfo、getFieldSetting、getFieldIdsByArea | 本地有效 owned XOR linked 报告解析与 source fields 可供主 Facade 包装；读取返回类型仍需逐一对照 |
| 字段编排与报告选项 | setFieldsConfig、resetFields、addField、removeField、updateFieldPosition、updateValuePosition、setFieldSetting、renameField、getOptions、setOptions | 复用本批 edit driver；报告 options 与既有 Chart 作者 options 由主任务分开 |
| Show Values As | getShowDataAs、setShowDataAs、resetShowDataAs | 后续共享规则、计算与 edit 已落盘，见值显示方式证据；API/UI/Office 验收仍未执行 |
| 筛选、排序、日期与层级 | setLabelSort、clearLabelSort、setLabelManualFilter、setDateFilter、getValueFilter、getValueFilters、setValueFilter、clearValueFilter、setDateGroupType、setCollapse、setCategoryLevel | label/value 部分可包装；日期条件、collapse、category level 和完整 filter query 仍缺 |
| 来源替换 | setSourceRange | owned/linked 来源替换与 cache/connection 原子迁移尚未由本批实现；不得改变 ownership mode |
| 图表、控件、绘图 | getInfo、toBuilder、update、getId、getType、getControls；type/title/subtitle/legend/theme/palette/appearance、auto-gradient、invalid-value strategy；controls/field buttons/expand-collapse buttons；position/absolute position/size/z-order/remove | 统一复用图表/绘图主链路；本批不把已有视觉按钮等同上述全部 API 已完成。控件字段按钮仍需 Canvas 与 UI 闭环 |

来源类型包装包所引用的底层 Pro 包在本地不存在，仍保留完整目标。没有公开内部源码不构成范围缩减；后续使用已公开类型、文档/演示及真实 Office 样本补行为与证据。

<a id="sheet-24-pivot-chart-engine--已落盘行为"></a>

### 已落盘行为

<a id="sheet-24-pivot-chart-engine--真正独立的范围报告"></a>

#### 真正独立的范围报告

`createDetachedPivotReport` 创建 fields=[]、默认 options、revision=0 的实际领域报告。`createPivotChartReport` 校验唯一 report ID、真实来源和宿主，登记/复用 retained source cache 后返回报告，供主命令放入 `chart.ownedPivot`。

- 不加入 `workbook.pivotTables`，不创建虚拟工作表，不预留宿主单元格。
- anchor 记录真实 chart host；row/col=0 是宿主身份数据，data-only 计算不会把它当输出地址。
- 未配置字段允许创建、读取成员和继续编辑；无 value 时共享计算返回空矩阵。缺少 row/value 的图表展示空数据路径由主任务更新 `chart-pivot-data.ts`。
- retained cache 明确保留 source field ID 和 sourceColumn；report-local field ID 可独立于 source ID。

<a id="sheet-24-pivot-chart-engine--共享计算单次刷新与-no-op"></a>

#### 共享计算、单次刷新与 no-op

现有 setter 增加末尾 `PivotRefreshMode`：默认 worksheet 保留普通透视表写单元格路径；data-only 使用同一 `buildPivotOutput`，不找输出宿主、不写 cells；deferred 只用于 detached batch 校验与编辑，最终调用者统一刷新。

`applyPivotChartEdit` clone 当前 report，复用共享 setter，以 fields/options/dateGroupingMode 判定真实内容变化。相同 options/setting、相同标签选择集合、等价区域顺序以及不存在字段的删除返回 false，不增加 report/chart revision。

一次真实编辑将 draft revision 还原到当前 revision 后调用一次最终 `refreshPivotTable`：owned 使用 data-only，linked 使用 worksheet。显式 refresh 是重新计算操作，单次计算并增加一次 revision；没有为 owned 报告持久化第二份派生矩阵。

linked 输出在候选 cells map 中预计算/写入，成功后才提交。先预检 output conflict 再移除旧 generated cells；冲突保留旧报告、单元格、source mirrors 和 chart revisions。关联同一 PivotTable 的多个图表共享报告修改，但保留各自视觉配置。

本 helper 不再次调用 `normalizeSlicerCaches` 或 `synchronizeSlicerSelections`。主任务共同 `prepareWorkbookChange` 在 workbook 候选上负责 selection/cache fan-out、权限及统一内容历史，避免重复扇出。跨命令撤销重做和 UI 监听由主任务集成草稿覆盖，本记录不声称已浏览器验证。

<a id="sheet-24-pivot-chart-engine--实例身份与保护"></a>

#### 实例身份与保护

- shared `setPivotField` 新增最后可选 `instanceId`，精确移动已配置实例并验证 sourceColumn 一致；既有调用默认语义保留。
- 创建字段时 local ID 与已有实例冲突会分配独立 ID，sourceFieldId 保持稳定。
- 共享聚合和 drill-down 的 group/member keys 以 report-local ID 查找领域字段，再计算相对于 source.range.startCol 的偏移，修正 local ID 与 source ID 不同以及非零源列时的真实匹配。
- 带多个实例的 canonical source 字段设置必须消歧。raw source member 查询可以直接使用 canonical ID，不需要已有报告实例。
- 绑定的最后一个标签实例删除/转 value 会抛 `PivotChartEditError('field-connected')`。有效连接与 retained cache refs 均保护字段；兄弟报告暂时缺失或 control view 暂时不存在不绕过保护。
- 仍被存活 valueFilter 引用的 value instance 不可删除或转标签。一次 reset 全部相关字段允许清空报告，不留下悬空 valueFieldId。
- 未实现 edit、字段属性或参数键显式拒绝，保留原数据；不静默保存一个计算器忽略的 Pro 配置。

<a id="sheet-24-pivot-chart-engine--读取接口"></a>

#### 读取接口

```ts
createPivotChartReport(workbook, source, hostSheetId, id?): PivotTableModel
getPivotChartReport(workbook, chart): PivotTableModel
getPivotChartSourceFields(workbook, chart): PivotSourceFieldInfo[]
getPivotChartFieldItems(workbook, chart, fieldId: string): string[]
applyPivotChartEdit(workbook, chart, edit: PivotChartReportEdit): boolean
```

field items 从实际 source 列读取 source 顺序的原始去重值，再按共享 label-filter 的 `String(value ?? '')` 生成键。canonical source ID 优先；可读未配置 source field，也兼容明确 local ID。底层 `getPivotSourceFieldItems` 保留 `CellScalar[]`，空值和布尔值不会被伪造为 plot output。查询不改筛选、不读图表投影、不返回 grouped/hasData/date-condition/tri-state 结果。

<a id="sheet-24-pivot-chart-engine--计算域与协议"></a>

### 计算域与协议

本批没有新的 Worker/WASM 协议，也不建立第二套权威计算引擎。当前字段 setter 和 report output 继续复用已有 TypeScript pivot engine；这不等于完成大数据 retained Rust 聚合。

后续大计算仍按 [WASM 平台与内存契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract) 纳入现有 Worker/Rust 引擎，使用协议版本、unit/baseRevision、取消、预算和 lease/复制统计。没有同数据集实测，不声称本次提高性能、零拷贝或达到大表标准。

<a id="sheet-24-pivot-chart-engine--文件草稿与验证状态"></a>

### 文件、草稿与验证状态

本批文件归属：

- [pivot-engine.ts](../../packages/office-studio/src/features/pivot/services/pivot-engine.ts)：detached report、共享 refresh modes、no-op、实例定位、local ID 聚合/drill-down、依赖保护与来源边界校验。
- [pivot-chart-engine.ts](../../packages/office-studio/src/features/pivot/services/pivot-chart-engine.ts)：owned/linked 报告编辑驱动、成员读取和 atomic staging。
- [pivot-chart-engine-fixture.js](../../packages/office-studio/tests/fixtures/pivot-chart-engine-fixture.js)：真实非零 source offset、retained cache、owned/linked 报告及连接样本。
- [pivot-chart-engine.contract.test.js](../../packages/office-studio/tests/pivot-chart-engine.contract.test.js)：独立契约草稿。
- 本证据文件；不编辑 model、Facade、Studio、index、Panel 或主功能清单。

草稿计划涵盖：创建前后 cells/sheets/pivotTables 身份、未配置来源查询、一次完整配置、11 类汇总、worksheet/data-only 等价、多个 value instance、canonical/local ID collision、真实 drill-down、numeric/date/manual groups、label/value filter、sort/value position、no-op、explicit refresh、linked mirrors、output conflict、连接及 valueFilter 依赖拒绝、非法/未实现参数、来源/宿主/报告缺失、快照重开。

静态清点 **30 条 test/test.each 声明**；按三组 test.each 参数展开为 **51 个草稿用例**（11 类汇总、2 种所有权、11 种非法/未实现编辑）。内部循环覆盖多个断言场景，未另计为运行用例或通过结果。

按照用户当前“先实现、后统一测试”要求，**未运行任何测试、类型检查、构建、Rust/Cargo/WASM、dev、浏览器、文件样本或性能基准，也未运行 git diff --check**。静态读写及草稿声明清点不属于执行验证，不称为测试通过。

仍需验收或实现：

1. 主命令/API/Panel 的权限、selection fan-out、撤销重做、跨宿主和 UI/IME/焦点/主题浏览器闭环；本批不修改 UI，不能替 UI 迁移验收。
2. 真实 XLSX pivotChart/pivotCache/chart relationship 写出、Office 原生读写和独立重开；内部快照草稿不能证明 Office 往返。
3. Show Values As 的真实闭环验收见后续证据；date-condition、partial filter query、collapse/category level、任意多值字段位置、来源替换、完整 Pro fields/options/controls 等上述未实现入口继续保留完整范围。
4. retained Rust/WASM 大样本聚合、layout/render coupling、任务取消、内存和真实前后基准。

SHEET-24 与所有上述 Pro 行为继续保持完整交付目标和“未验收”，本批字段引擎不能替代全部透视图能力完成证明。

---

<a id="sheet-24-pivot-chart-field-buttons-ui"></a>

<a id="sheet-24-pivot-chart-field-buttons-ui--sheet-24-透视图四区字段按钮与筛选条件-ui"></a>

## SHEET-24 透视图四区字段按钮与筛选条件 UI

日期：2026-11-26。状态：生产接线、fixture 和测试草稿已落盘，**未验收**。本批覆盖真实 ChartOverlay 的字段按钮、同区溢出、分组成员 checked/partial、日期和标签条件，以及定位既有字段设置面板。所有草稿均未运行，不把声明数当作通过数或功能完成证明。

<a id="sheet-24-pivot-chart-field-buttons-ui--固定来源与入口分类"></a>

### 固定来源与入口分类

固定 OSS 为 `E:\rust_test\univer`，v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。Pro 对照来自项目内同版发布包，只读来源，未安装或执行商业 SDK。

| 来源 | 可观察契约、本地对应和差异 |
| --- | --- |
| [sheets-pivot-chart-ui ES](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart-ui/lib/es/index.js) 的 `wr` | 按 filter、column、row、value 清点四区，标签为筛选、图例（系列）、轴（类别）、值；字段使用报告本地 ID，值字段重复实例分开保留。区域定义顺序已对应，不宣称 engine 精确屏幕位置已核实 |
| 同文件 `dr` | 溢出列出同区所有字段，含已显示项；224px 宽、最大 320px 高。本地每区最多显示 2 项后增加同区溢出，阈值为本地布局选择 |
| 同文件 `fr`、字段操作会话服务 `Y` | 336px 成员弹层、字段会话及取消、成员读取与提交。本地用 Vue owner/session/generation 和真实内容命令；未复刻上游 popup 服务内部实现 |
| [sheets-pivot-ui ES](../../.research.local/univer-1.6.0/packages/sheets-pivot-ui/lib/es/index.js) 的 `Zo` | 分组 checkedItems 与 partialItems、all、clear、排序、日期入口。本地从 Facade 的分组状态构造草稿，不从字符串 selectedItems 猜 raw 身份；partial-only 草稿可确认 |
| 同文件 `Xo`、`Ko` | 8 个日期操作符、dateEqual 默认、useWholeDay 默认 false、原 numeric serial 与时间保留。上游初始默认当天；本地新条件日期留空，要求明确选择。`Ko` 不表示 day0/虚构 day60；本地保留已有 day60，使用 Ant Input 日历桥 |
| [共享筛选条件服务](../../packages/office-studio/src/features/pivot/services/pivot-filter-predicate.ts)、[公开筛选适配](../../packages/office-studio/src/features/pivot/services/pivot-filter-api.ts) | UI 消费共享 8 日期/14 caption 操作符与 normalizer；numeric code 由公开 API 层处理，组件没有第二份谓词或数字代码映射 |

| 分类 | 可复查的本批数量、位置与条件 |
| --- | --- |
| 常驻 Ribbon/Pro 根 | 新增 0，沿用既有透视图入口与图表选择 |
| Canvas 上下文字段组 | 4 组，filter/column/row/value；只有对应报告有字段、选中的 chart 可读取且 showFieldButtons=true 时显示 |
| 基线字段实例 | fixture 共 4 个 authored 实例：Date、Segment、Region、Amount；本地 ID 独立于源列编号 |
| 溢出样本 | 6 个 authored 实例，其中同一源列有 sum/avg/count 3 个 value 实例；显示 5 个直接字段按钮与 1 个溢出根，溢出列 3 项，不能将重叠的溢出项重复计为功能 |
| 成员与条件模式 | 成员模式；日期模式 1 个 capability 入口、标签模式 1 个入口；返回成员入口仅条件模式显示。日期显隐来自真实来源 capability，不按名称、显示标签或数值键猜测 |
| 字段管理与排序 | 设置、移除 2 项；升序、降序、清除排序 3 项。value 实例仅有字段管理，不提供成员/条件编辑 |
| 筛选操作 | 确认与清除 2 个内容动作，取消/关闭 2 个会话动作，错误时读取重试 1 个；clear 在成员模式清所有类别，条件模式只清自身类别 |
| 辅助输入 | 成员搜索与全选各 1；成员选择数量随 catalog 变化，80 项分页；每类条件 1 个 Select、1 或 2 个 operand，日期另有 whole-day Checkbox；动态成员数量不证明功能完成 |

本地四区位置为 filter 左上、value 右上、row 左下、column 右下；上游精确 plot/axis 位置尚未核实。synthetic Values 的 direct/overflow、方向/index 和拖拽已在[独立 Values UI 批](SHEET-23-24-pivot-values.md#sheet-23-24-pivot-values-position-ui)接线，仍未验收；这里的原计数只统计 authored 字段，新增 marker 单列，不重计本批。

<a id="sheet-24-pivot-chart-field-buttons-ui--实际行为与事务边界"></a>

### 实际行为与事务边界

归属为 [完整工作台架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture) 的 SHEET-24 → SHEET-23/SHEET-22。Vue/antdv-next 负责入口、分页和临时草稿；报告过滤、分组、重算与历史消费共享计算和内容命令。实际 ChartOverlay 接线由主任务负责，本批 fixture 使用该生产路由，未重复手动挂载字段按钮。

| 行为 | 已落盘的实际接线 |
| --- | --- |
| 字段与 badge | 真实 Facade field setting、报告本地 ID、authored position；`getPivotFieldFilterCategories` 覆盖 manual/grouped/record/date/label/value，不只看 selectedItems |
| 分组成员 | await `getFieldItems` 后同步读取 `getManualFilterItemState`，分别保留 checkedItems 与 partialItems；不修改的 partial key 将原 typed raw membership 交给同一事务保留；点击 partial 转 checked/unchecked 明确更换该组选择 |
| manual 确认 | 一次 `applyReportEdit({ type: 'setFilter', fieldId, items, isAll, partialItems }, ownerContext)`。全空拒绝，partial-only 合法；all 对整个 catalog 生效，包括分页/搜索隐藏项，只清 member 类别 |
| clear | 一次 `setFilter` report edit，`clearAllFilters: true`；移除 manual、record、date、caption、value 类别，而保留字段与报告身份 |
| 日期与标签 | 真实 `setDateFilter` / `setLabelConditionFilter`；日期 capability 含 date1904，原 numeric fractional serial 不因显示重新计算；区间缺值或倒序拒绝；空 caption 为有效条件 |
| 类别协调 | 默认 allowMultipleFilters=false 使用共享类别互斥语义；true 按共享模型求交集。图表按钮本批没有另建 options 权威，使用既有报告配置 |
| 排序/移除 | 真实 Facade sort/remove；重复值实例按本地 ID 移除，保留同源其他值实例与 chart appearance |
| 设置 | 调既有 settings 路由并传 initialFieldId；PivotChartPanel 切字段 Tab、定位并聚焦对应卡片；只改变 initialFieldId 不重新加载草稿 |
| 权限与异步 | owner 含 workbook/host sheet/user/revision/history generation；晚到 member 不能替换新字段，旧 finally 不能清新 loading/busy。命令提交最终再校验原 context。自己的单次提交允许 revision+1 |
| 焦点/IME | 关闭与成功提交仅向仍当前的 owner 恢复 Canvas focus；composition 期间保留输入并拒绝内容/导航动作；过期 composition 完成后关闭；Escape 尊重 child picker 的 defaultPrevented/isComposing/229 |

UI 均为 `antdv-next` 的 Dropdown、Button、Tooltip、Alert、Form/FormItem、Input、Checkbox、Pagination、Select、DatePicker，继承工作台 ConfigProvider 与 theme token。现有虚构 1900-02-29 输入桥也是 Ant Input；其局部文本在无效/未完成输入期间 pinned，避免卸载 IME。正常 DatePicker 尚不能创建新的虚构 day60，只能保留或编辑已有 day60；真实 Windows IME 与 DatePicker 的键盘输入/弹层 Escape 仍待运行。

内容仍由 Canvas 绘制。本批无新 Worker/WASM 协议、无性能优化或达标声明。真实大样本、Rust/Worker、取消、传输次数/字节、内存 lease 和两种渲染后端仍按 [WASM 平台与内存契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract) 验收。

<a id="sheet-24-pivot-chart-field-buttons-ui--本批文件与草稿"></a>

### 本批文件与草稿

本批 **12 个文件**：7 个生产文件（6 新、1 既有 Panel 的定位片段）、2 fixture、2 测试草稿、本证据。未将主任务的 Overlay、domain、Facade/API、引擎、chart 投影或顶层清单改动算入本批。

| 文件 | 本批职责 |
| --- | --- |
| [pivot-chart-field-button-state.ts](../../packages/office-studio/src/features/pivot/services/pivot-chart-field-button-state.ts) | 四区字段 snapshot、badge、checked/partial 草稿、搜索/全选及真实 action 适配 |
| [pivot-chart-field-filter-condition.ts](../../packages/office-studio/src/features/pivot/services/pivot-chart-field-filter-condition.ts) | typed 日期/caption 草稿、共享 normalizer、1900/1904/兼容日与日历输入适配 |
| [use-pivot-chart-field-buttons.ts](../../packages/office-studio/src/features/pivot/views/use-pivot-chart-field-buttons.ts) | owner/session/generation、异步成员/条件读取、提交、事件/history 失效、IME/焦点 |
| [PivotChartFieldButtons.vue](../../packages/office-studio/src/features/pivot/views/PivotChartFieldButtons.vue) | 四区真实实例、同区全部溢出、设置与 busy 接线 |
| [PivotChartFieldFilterPopup.vue](../../packages/office-studio/src/features/pivot/views/PivotChartFieldFilterPopup.vue) | 全 Ant 成员/日期/caption 模式、排序/clear/分页与 readonly 浏览 |
| [PivotChartFieldConditionEditor.vue](../../packages/office-studio/src/features/pivot/views/PivotChartFieldConditionEditor.vue) | 全 Ant calendar/caption 编辑与已有 day60 Input 桥，无嵌套 Form |
| [PivotChartPanel.vue](../../packages/office-studio/src/components/spreadsheet/PivotChartPanel.vue) | initialFieldId、既有字段卡片定位与焦点，不重计前批面板功能 |
| [数值 fixture](../../packages/office-studio/tests/fixtures/pivot-chart-field-buttons-fixture.js) | 真实稀疏源、owned/linked、重复值、130 成员、typed/date partial、epoch/day60、权限 |
| [工作台 fixture](../../packages/office-studio/tests/fixtures/pivot-chart-field-buttons-workbench.html) | 真 ExcelWorkbench/ChartOverlay，真实命令/data/history、可释放的原 Facade gates |
| [合同草稿](../../packages/office-studio/tests/pivot-chart-field-buttons.contract.test.js) | 真实算法/Facade/controller 的字段身份、过滤条件、历史/重开、权限/异步/IME/focus |
| [浏览器草稿](../../packages/office-studio/tests/pivot-chart-field-buttons.browser.test.js) | 真 workbench classic/grid、Ant 控件、四区/溢出、过滤条件、历史/重开、pending、主题/合成 IME/焦点 |
| 本证据 | 来源、分类、真实接线、计数、差异与未验收项 |

下列为人工源码清点，未执行计数脚本；内部断言循环不额外计场景。

| 本批草稿 | test/test.each 声明 | 参数展开后计划场景 | 状态 |
| --- | ---: | ---: | --- |
| 合同 | 34 | 93 | 未运行 |
| 浏览器 | 28 | 85 | 未运行 |
| 合计 | 62 | 178 | 全未运行 |

合同包含 9 类 badge、6 malformed state、8 date/14 caption 操作符、2 epoch/2 whole-day、5 无效日历、owned/linked、2 partial 来源、owner 变化和真实 controller 旧 finally。浏览器包含 classic/grid、2 partial 来源、owned/linked × 4 设置字段、3 可读保护/3 不可读来源、4 controls 组合、8 date/14 caption 条件、3 提交类型 × source/history/user/host 等。数值基线四条记录无 totals 合计100；Region North40/South60，typed partial numeric1 保留10，明确检查文本/数值同显示键1后总计30；year2026 partial 保留10，明确全组选择后100；130 成员合计8515，取消 Region129 后8385。

本轮**未运行测试、类型检查、构建、Cargo/Rust/WASM、dev、浏览器、基准、Office 文件样本、git diff --check 或文档链接检查**。浏览器草稿显式禁用 navigator.gpu，只计划 Canvas2D；DatePicker fill+Tab、焦点和 Escape 仍待真实运行。fixture 的 Object.defineProperty 用户变化仅供最终 context guard 草稿，不证明生产用户状态的响应式 UI。JSON 重开草稿不等于 XLSX/pivot cache/chart 保真往返。

继续未验收：上游精确四区位置、[已接线的 Values 独立 UI](SHEET-23-24-pivot-values.md#sheet-23-24-pivot-values-position-ui)、新建虚构 day60、日期初值差异、原生 IME、两种渲染后端、Office 保真样本、用户切换 UI、真实大样本性能/内存。普通 PivotTablePanel 的分组/条件/allowMultipleFilters 已接入并另记[独立字段筛选批](SHEET-23-pivot-fields.md#sheet-23-pivot-table-field-filter-ui)，全部草稿未运行；不重计前批创建面板43/70、Show As UI55/165、共享引擎34/65、Facade13/24或配对 UI28/65。

SHEET-24、Sheets/Docs 和全部 Pro 功能仍在完整交付范围，本批未验收项不改写为最终范围缩减。

---

<a id="sheet-24-pivot-chart-pair-ui"></a>

<a id="sheet-24-pivot-chart-pair-ui--sheet-24-配对创建与透视图显示开关-ui"></a>

## SHEET-24 配对创建与透视图显示开关 UI

日期：2026-11-26。状态：生产接线与测试草稿已落盘，**未验收**。本批记录区域来源的「同时创建透视表和透视图」、报告放置目标及两个图表显示开关；不将核心事务、Canvas 按钮渲染或前批字段面板记为本批完成。

<a id="sheet-24-pivot-chart-pair-ui--固定来源与入口清点"></a>

### 固定来源与入口清点

固定 OSS 为 `E:\rust_test\univer`，v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。Pro 依据为项目内保留的同版发布包，仅读取，未安装或执行商业 SDK。

| 已读取来源 | 可观察契约与本地对应 |
| --- | --- |
| [sheets-pivot-chart-ui ES](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart-ui/lib/es/index.js) | `G` 为 `sheet.command.menu-insert-pivot-chart`；创建 selector 有 `withPivotTable` / `chartOnly` 两项；`Un` 在已有透视表时直接返回引用，否则按模式创建或采用独立报告；`Hn` 是普通函数，将引用或区域变为图表来源 |
| [menu-insert-pivot-chart.command.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart-ui/lib/types/commands/commands/menu-insert-pivot-chart.command.d.ts) | 图表创建命令与来源参数；本地仍由既有 Ribbon 根打开创建面板 |
| [图表 types.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart/lib/types/types.d.ts) | `controls?: Partial<IPivotChartControls>`，包括 `showFieldButtons` 与 `showExpandCollapseButtons` |
| [图表 Facade](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart/lib/types/facade/f-pivot-chart.d.ts)、同包 UI ES | 显示开关的作者配置与设置入口；UI ES 的图表设置区有对应两个 Switch |

| 分类 | 本批数量、位置与条件 |
| --- | --- |
| 新常驻或 Pro Ribbon 根 | 0。沿用 [前批入口证据](SHEET-24-pivot-charts.md#sheet-24-pivot-chart-ui)：上游 DATA / ANALYSIS，order 1，grid row 2 / column 1；本地 DATA「分析」order 30，classic/grid 均一个既有根 |
| 创建模式选项 | 2，面板来源区。仅未创建的 range 来源显示；已有图表和 linked 来源不提供配对创建 |
| 配对报告目标控件 | 2，目标工作表 Select 与起始单元格 Input；仅配对模式显示；可选表需 worksheet read/edit 权限 |
| 图表显示设置 | 2，既有图表设置区之后；新建与已有 owned/linked 图表均可编辑；busy、过期、来源未就绪、无配置权限或 composition 期间禁用 |
| Canvas 上下文或溢出新增入口 | 本批 0。实际字段按钮、展开折叠按钮和 filter 弹层不在此批；动态字段数量不计为常驻根数 |

本地默认 `chartOnly`，创建模式在既有 Modal 内选择，未新增上游相互排斥的两个菜单 factory 或复刻其 sidebar。上游 `withPivotTable` 先执行建表、等待 collection 再建图；本地调用单一内容事务创建表与图，避免留下部分资源。这里记录实现差异，不声明最终交互已通过浏览器验收。

<a id="sheet-24-pivot-chart-pair-ui--模型命令与预览边界"></a>

### 模型、命令与预览边界

归属为 [完整工作台架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture) 的 `SHEET-24 → SHEET-23 / SHEET-22`。Vue/antdv-next 负责输入和临时草稿；创建 helper 负责放置 DTO 与 advisory 校验；真实报告计算、注册、权限与回滚由既有内容服务负责。组件没有新建聚合或解析引擎。

| 行为 | 实际接线 |
| --- | --- |
| 新建区域来源 | 默认独立 owned 报告。改为配对时保留原字段、映射、标题和显示设置，不因模式切换重置 sourceKey |
| 报告目标 | chart drawing host 固定当前工作台 sheet；目标 Select 只改变新 PivotTable 的 anchor sheet。同源同宿主默认在来源右侧两列，例如 `D3:H7 → J3`；异表默认 `A1` |
| 起始位置 | `pivotChartCreateOptions` 解析真实单个 A1、workbook/目标 sheet、worksheet 与 anchor read/edit、anchor/source overlap；拒绝空地址、范围地址、越界和带表名地址。此处仅 advisory，不预先声称完整输出或占用已合法 |
| 最终创建 | 一次 `FWorksheet.insertPivotChart(info, context, options)`；第三参数为 `{ pivotTable: { anchor: { unitId, subUnitId, row, col } } }`。完整输出范围、占用、权限与单事务资源回滚由 [配对核心](../../packages/office-studio/src/features/pivot/services/pivot-chart-create-table.ts) 和内容命令校验 |
| 已有 linked 来源 | 继续引用当前 PivotTable；不创建第二张表，也不将已有图改为配对新建 |
| 预览 | `pivotChartPreviewConfig` 接受 prospective pair anchor；defensive clone 后移除 outputRange/generatedCellKeys/drillDownMap/axisOutput，以同一图表数据服务计算未注册的 data-only 报告；不向工作簿写报告、图表或 cells |
| 显示开关 | `draft.controls` getter/setter 的唯一存储在 `settings.config.controls`；复用 [controls 归一服务](../../packages/office-studio/src/features/pivot/services/pivot-chart-controls.ts)，缺省两项 true；相同隐式默认不增加配置 |
| 应用设置 | 两项开关与外观/fieldsConfig 一次 `configure({patch,fieldsConfig},context)`；不额外执行 update-controls 或报告 setter。仅开关变化应保留 owned/linked 报告内容与 revision；真实运行仍待验证 |
| 历史与保存 | 沿用按文档隔离的内容 history 和 workbook snapshot。草稿覆盖单 history、undo/redo、JSON 重开；真实 XLSX/Office 文件往返未验收 |

创建模式、目标 sheet 与地址仅属于创建 metadata，不塞入 chart appearance。它们进入 preview sourceRevision，改变目标会重读预览；deliberate reread 保留已选目标。用户可在目标文本错误时继续编辑，错误通过 Ant Alert 显示并禁用创建。

<a id="sheet-24-pivot-chart-pair-ui--生命周期ant-控件与计算域"></a>

### 生命周期、Ant 控件与计算域

- 保留当前 draft/owner、Studio/unit/host/user、model revision、history generation、request generation 与真实内容上下文校验。预览读取前后拒绝旧 session；提交捕获创建 options 与 context；旧 finally 不清理新请求的 busy。
- 保留 composition capture 与 nextTick 接收最终输入；composition 期间禁用创建、导航、关闭和两个 Switch。目标文本仍由 Ant Input 承载，没有新原生表单桥。
- 新增 FormItem、Select、Input、Switch、Alert 均为 `antdv-next`，使用统一 ConfigProvider 与 theme token；新分隔线使用 token CSS 变量。真实主题、焦点恢复和原生 IME 尚未运行验证。
- 计算与跨边界协议沿用现有 Pivot/Chart 服务；本批没有新 Worker/WASM 协议，也没有性能优化声明。大样本继续遵守 [WASM 平台与内存契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)，需后续 Rust/Worker、取消、传输/内存和同数据集基准验收。

<a id="sheet-24-pivot-chart-pair-ui--本批文件与接口"></a>

### 本批文件与接口

本批 **5 个文件**：2 个既有生产文件的创建/controls 片段、2 个新测试草稿、本证据。未改 API/domain、两个 engines、chart 数据投影、ChartOverlay 或顶层功能清单；这些为主任务归属。

| 文件 | 本批职责 |
| --- | --- |
| [pivot-chart-panel-state.ts](../../packages/office-studio/src/features/pivot/services/pivot-chart-panel-state.ts) | 创建 mode/目标草稿、默认位置、reread 保留、options/error helper、controls 单一存储与 prospective preview anchor |
| [PivotChartPanel.vue](../../packages/office-studio/src/components/spreadsheet/PivotChartPanel.vue) | 全 Ant 创建选项、目标输入、advisory 错误、两个显示 Switch、一次创建/配置与 owner/IME guard |
| [配对 UI 合同草稿](../../packages/office-studio/tests/pivot-chart-pair-ui.contract.test.js) | 默认/metadata、真实单次创建与 linked 身份、权限/占用/完整输出回滚、预览不写入、controls/no-op/history/JSON |
| [配对 UI 浏览器草稿](../../packages/office-studio/tests/pivot-chart-pair-ui.browser.test.js) | classic/grid 真 Ribbon、mode 切换、目标错误/权限、pending 拒绝、两种所有权 controls、真实内容/history/JSON、theme/composition/focus |
| 本证据 | 来源、入口分类、接口、计数、差异与未验收项 |

复用既有 [数值 fixture](../../packages/office-studio/tests/fixtures/pivot-chart-ui-fixture.js) 与 [真实工作台 fixture](../../packages/office-studio/tests/fixtures/pivot-chart-ui-workbench.html)，未新增或改动这两个 fixture，不重计为本批文件或草稿。gate 释放后调用原真实 Facade；新的第三参数由已有 `...args` 透传。

本批内部接口新增 `PivotChartCreationMode` / `PIVOT_CHART_CREATION_MODES` / `PivotChartCreationDraft`；`PivotChartDraft` 与 open input 新 createMode/pivotTableSheetId/pivotTableAddress，draft 新 controls accessor；新增 `pivotChartCreateOptions` / `pivotChartCreateOptionsError` / `setPivotChartDraftControls`；`pivotChartPreviewConfig` 新第五参数 `pairedTable`。底层 insert options 与 controls domain/Facade 由主任务实现，此处仅消费。

<a id="sheet-24-pivot-chart-pair-ui--草稿计数与未验收项"></a>

### 草稿计数与未验收项

以下为**人工源码清点**，不是执行结果、通过数或功能覆盖率；本轮没有运行计数脚本。

| 本批草稿 | test/test.each 声明 | 参数展开后计划场景 | 状态 |
| --- | ---: | ---: | --- |
| UI 合同 | 15 | 34 | 未运行 |
| UI 浏览器 | 13 | 31 | 未运行 |
| 合计 | 28 | 65 | 全未运行 |

合同参数覆盖 2 个目标 sheet、7 个非法 anchor、3 类目标权限、2 个预览目标、owned/linked × 3 controls 组合及 3 个非法 controls patch。浏览器覆盖 classic/grid × chartOnly/pair、3 个非法 anchor、2 创建模式 × source/history/user/host 变化、owned/linked × 3 controls 组合和 2 个 theme/composition 变体；内部断言循环不额外计场景。

复用来源 `D3:H7` 的四条记录，关闭四 totals 后真实 Region/Amount 数据预期为 `[40, 60]`。配对 `B9` 为 row 8 / col 1，标题 B9/C9、North 数值 C10=40、South 数值 C11=60。输出保护样本在 C11，起始 B9 可以通过 advisory，但完整事务应拒绝且不发布表/图；这里仅为草稿预期。

不混计前批 [创建/四区面板](SHEET-24-pivot-charts.md#sheet-24-pivot-chart-ui) 的 43/70、[Show As UI](SHEET-23-24-pivot-values.md#sheet-23-24-pivot-show-data-as-ui) 的 55/165、共享 Show As 核心的 34/65、Facade 的 13/24，以及主任务配对核心/controls 草稿。

本轮**未运行测试、类型检查、构建、Cargo/Rust/WASM、dev、浏览器、Office 文件样本、性能基准、git diff --check 或文档链接检查**；只读取和编辑源码/证据。来源路径为此前已读文件，不把文档落盘当作链接验收。

继续保留未验收：实际 Canvas 字段/展开折叠按钮与 filter 弹层、上游互斥 factory/sidebar、完整 member/filter 类型/格式化/空白 DTO、真实 Windows IME/Ant 焦点、用户切换响应式状态、权限与旧异步结果实际运行、XLSX pivot/cache/chart 保真往返、WebGPU 与真实大样本内存/性能。浏览器草稿计划禁用 navigator.gpu 使用 Canvas2D；合成 composition 不证明原生 IME；夹具 `Object.defineProperty` 用户变化不能证明生产用户禁用态。

SHEET-24 与 Sheets/Docs 全部 Pro 能力继续保持完整交付范围；本批代码与草稿不构成功能完成或验收证明。

---

<a id="sheet-24-pivot-chart-ui"></a>

<a id="sheet-24-pivot-chart-ui--sheet-24-透视图创建与字段面板"></a>

## SHEET-24 透视图创建与字段面板

日期：2026-11-26。状态：本批实现和测试草稿已落盘，**未验收**。本记录只覆盖创建、选择、四字段区、报告选项、标签筛选以及共享图表设置的 UI 接线。后续「值显示方式」单独记录，不混入本批文件和草稿计数。

<a id="sheet-24-pivot-chart-ui--固定来源与清点"></a>

### 固定来源与清点

OSS 参考：`E:\rust_test\univer`，v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。Pro 参考为项目内已保留的发布包，未安装商业 SDK：

| 来源 | 可复查依据 |
| --- | --- |
| [package.json](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart-ui/package.json) | `@univerjs-pro/sheets-pivot-chart-ui` 版本 1.6.0 |
| [menu/schema.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart-ui/lib/types/menu/schema.d.ts)、[views/menu.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart-ui/lib/types/views/menu.d.ts) | button/selector/category factories 与注册 schema |
| [发布 ES](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart-ui/lib/es/index.js) | `tr/nr` factories、`sr` schema、`G` 创建 command、`W/Qn/ur` 面板与浮层 operations、`or` 轴上下文菜单；只静态读取，不执行发布包 |
| [创建命令类型](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart-ui/lib/types/commands/commands/menu-insert-pivot-chart.command.d.ts) | `mode: withPivotTable / chartOnly` |
| [PivotChartPanel](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart-ui/lib/types/views/components/PivotChartPanel.d.ts)、[PivotChartFieldView](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart-ui/lib/types/views/components/PivotChartFieldView.d.ts)、[字段 helper](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart-ui/lib/types/views/components/pivot-chart-field-view.d.ts) | 字段区、来源字段、已有实例与默认区域判断 |
| [PivotChartFilterPopup](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart-ui/lib/types/views/components/PivotChartFilterPopup.d.ts)、[PivotChartFieldListPopup](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart-ui/lib/types/views/components/PivotChartFieldListPopup.d.ts) | 原生图表命中后打开字段列表和成员筛选的入口 |
| [PivotChartConfigView](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart-ui/lib/types/views/components/PivotChartConfigView.d.ts) | 45 项图表类型目录与共享作者设置视图；目录数不能证明所有类型验收 |
| [PivotChart types](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart/lib/types/types.d.ts)、[Facade](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart/lib/types/facade/f-pivot-chart.d.ts) | range/linked 来源 union、initialFieldsConfig、报告字段及外观接口 |

本包上游入口按类型清点，不能与 OSS 常规根、全部 Pro 根或运行时可见总数混计：

| 分类 | 数量 | 含义 |
| --- | --- | --- |
| 常驻 OSS 根 | 0 | 本记录是 Pro 扩展包清点，不重计已存在的 OSS 入口 |
| Pro Ribbon 根声明 | 2 | ANALYSIS 中的两条互斥声明；满足条件时二者只显示一条 |
| 创建 selector 子项 | 2 | `withPivotTable`、`chartOnly`，都调用同一创建 command |
| 轴上下文菜单根声明 | 1 | `sheet.pivot-chart.expand-collapse`，属于独立 axis context menu 的 DATA 分组 |
| 轴上下文固定子项 | 4 | 展开当前成员、折叠当前成员、展开字段、折叠字段 |
| 轴层级动态子项 | N | 多于一个字段时按 fields 生成 expandTo/collapseTo，不写死运行数量 |
| 浮层 operation 类型 | 2 | 字段列表、成员筛选，按 Canvas 命中与存活宿主打开 |
| 包专属溢出根 | 0 | 顶部入口可由通用 Ribbon 进入 More；本批没有执行运行时 overflow 清点 |
| 侧面板类型 | 1 | 上游 `sheet.pivot-chart.panel`，宽度 360；字段与图表设置由它组合 |

逐入口注册及本地差异：

| 上游入口 | 标签/分组与位置 | 显隐、禁用与命令 | 本地对应及缺口 |
| --- | --- | --- | --- |
| `sheet.command.menu-insert-pivot-chart` | 透视图；DATA/ANALYSIS；order 1；grid r2c1、showLabel | 当前选区处于透视表内时显示；工作簿编辑、工作表查看/透视权限、范围查看和 exclusive range 判断；同名 command | 本地仍复用一个 `sheet.operation.open-pivot-chart` 根，在面板内选择来源；已有报告可创建 linked chart。未复刻两根互斥 factory |
| `sheet.pivot-chart.insert` | 同上，同一个 grid 槽位 | 选区不处于透视表内时显示；相同权限判断；子项传 mode 给 `sheet.command.menu-insert-pivot-chart` | `chartOnly` 的 owned range 行为已接线；「区域同时创建透视表与图」仍未实现，不能把 linked 已有报告等同 withPivotTable |
| `sheet.pivot-chart.expand-collapse` | 轴上下文 DATA 分组，order 0；selector | 需要有效轴 selection；成员 collapsed、field.canExpand/canCollapse 和层级共同决定子项禁用 | 本批没有添加 Canvas 轴命中、成员/字段展开折叠、类别层级操作 |
| `sheet.operation.open-pivot-chart-field-list` | Canvas 字段浮层，不属于常驻 Ribbon | 真实 event/hit bounds、float host、active unit/sheet 和存活字段列表；只修改 UI 会话 | 本地四字段区列表已接线；Canvas 字段按钮和此浮层未接完整闭环 |
| `sheet.operation.open-pivot-chart-filter-panel` | Canvas 成员筛选浮层 | 同类宿主/命中/session guard；筛选内容命令属于 report edit | 本地字段卡片打开 Ant 标签筛选 Modal；完整 Canvas 浮层入口和上游 filter query 仍缺 |
| `sheet.operation.open-pivot-chart-panel` | 上游侧面板打开 operation | 必须存在匹配 unit/subUnit/pivotChart 的图表；双击/通用 Chart panel 导航复用 | 本地作为既有 open operation 的别名；新增/已有透视图使用 860px Ant Modal。侧面板与双击路由效果未核实 |

本地顶部仍是 **1 条既有根声明，新增 0 条**：DATA 中「分析」分组 order 30，classic 在数据透视表之后、切片器之前；grid r2c1、showLabel。本批只解除「必须先有透视表」的 availability 条件，并更新禁用原因。operation 别名不算第二个 Ribbon 按钮。classic/grid 位置的浏览器草稿尚未运行。

<a id="sheet-24-pivot-chart-ui--模块与实际接线"></a>

### 模块与实际接线

归属为完整工作台架构 `SHEET-24 → SHEET-23/SHEET-22`。Vue/antdv-next 承担面板、草稿和输入，纯 helper 负责草稿编排与 DTO，Facade/Studio 负责内容命令，共享 pivot/chart 服务负责计算、历史和持久化。App、组件和 store 不新增聚合公式。

| 本批行为 | 命令、模型与保存路径 |
| --- | --- |
| 新建 owned chart | 真实单选区域或用户编辑区域 → `source.kind=range` + initialFieldsConfig → `FWorksheet.insertPivotChart` → `sheet.command.add-pivot-chart` → chart.ownedPivot；不插入 PivotTable、虚拟 worksheet 或输出单元格 |
| 新建 linked chart | 选择已存在 PivotTable → unit/subUnit/pivotTableRef + initialFieldsConfig → 同一创建 command → chart.pivotTableId；保留现有报告身份 |
| 选择已有图表 | 只列当前宿主中的 owned/linked chart，按真实 report 读取 config/source fields/options；已存在 chart 的来源归属不可在草稿中切换 |
| 四字段区 | 筛选/filter、轴/row、图例/column、值/value；来源字段用 canonical source ID，配置实例保留 local ID；添加、跨区移动、精确上下排序、删除都先改本地草稿 |
| 字段设置 | 显示名称、数字格式、11 类汇总；标签字段转值时清理不兼容的 filter/group/sort；全部属性由真实 configure 校验，绑定切片器等依赖仍可原子拒绝 |
| 报告选项 | repeatRowLabels、行/列总计、行/列小计共 5 个勾选项，以及 valuePosition 的 row/column 选择；与 chart author options 区分 |
| 标签筛选 | 从真实源列读取成员；multi-select 记录原始字符串键；`[]` 是全不选，`undefined` 是清除标签筛选；成员查询不读取伪造图表输出 cells |
| 字段及外观应用 | `FSheetPivotChart.configure({patch,fieldsConfig}, context)` → `sheet.command.configure-pivot-chart`；一次内容事务；patch 不携带 source/pivotTableId/ownedPivot；保留完整 ChartSettingsFields 的作者外观 |
| 刷新与删除 | `refresh/remove(context)` → 专用 PivotChart command；删除保留来源 cells 和独立 PivotTable，owned report 随所属图表移除；撤销重做由文档历史负责 |
| 保存/重开 | 复用真实 workbook snapshot 保存与 Office 链路；本批只编写内部 snapshot 重开草稿，未证明 XLSX 原生往返 |

字段四区、5 个选项和 11 个汇总属于面板控件/枚举清点，不能并入顶部入口计数，不能充当 Pro 完成率。添加已使用的来源字段沿用移动现有实例的语义；UI 不提供同一来源新增多个独立值实例的专门入口。

来源变化会清掉旧 valueFields/categoryField/seriesToCategory/options.mapping，保留其他外观。选择「新建」和重读使用草稿中的当前真实 range，避免回到最初打开时的选区。

预览读取创建一个**未注册的 data-only report**，带当前 fields/options/dateGroupingMode，去掉 outputRange/generatedCellKeys/drillDownMap，复用 `getChartSettingsData/getChartSettingsStatistics` 和共享 Pivot 计算。没有另建第二套聚合，也不向真实 worksheet 写预览 cells。

<a id="sheet-24-pivot-chart-ui--会话权限ime-与主题"></a>

### 会话、权限、IME 与主题

- owner 捕获 Studio 实例、unit、host sheet、user、content revision、history generation；内容命令携带 expectedRevision/expectedHistoryGeneration/expectedUserId 和 host=workbench。
- 外部编辑、历史替换、用户/宿主/Studio 变化使旧草稿无法提交。面板保留草稿并提供明确重读；`owner-change` 事件仅由仍然匹配且当前的 session 接收，重读后同步宿主 owner，旧 session 不能改新面板。
- 源 worksheet、源 range、linked output 以及已有 chart 的范围查看权限在暴露 source fields 前检查；来源不可访问时不向字段卡片或成员选择器传入缓存内容，草稿保留在会话内。宿主、已有 chart 与 linked output 编辑权限用于 UI advisory。内容命令仍校验真实变更后的完整范围，包括新图表的放置范围与报告扩张。
- 异步预览和成员请求带 session/generation guard。成员请求过期时只结束自身 loading，保留筛选草稿并显示过期错误；旧 completion 不清新请求状态。
- busy generation 隔离旧内容任务。no-op 根据实际 workbook revision 判断，只显示「设置没有变化」，不发出已更新事件。
- 输入全部使用 Ant Input。composition capture 期间禁止关闭、换源、字段区域/汇总导航和内容应用；只允许显示名称/数字格式的临时文字更新。compositionend 等 Ant Input 发布最后文本后再结束 composing，避免 capture 先清状态而丢掉最后的输入字符。Tabs forceRender 且不销毁隐藏内容。仍须 Windows 真 IME 验证。
- 主 Modal 关闭的 Canvas 焦点由 session owner/current host 判断，嵌套标签 Modal 使用 Ant 的 trigger focus 恢复。已编写 Escape/重读/主题/输入草稿保留的浏览器场景，没有运行结果。
- 本批新增和修改的可替换 UI 均使用 antdv-next：Modal、Tabs、Form/FormItem、Button、Select、Input、Checkbox、Alert；字段列表由布局容器组成。主题通过已有统一 ConfigProvider 与 `theme.useToken()` 适配。Canvas 内核和现有输入桥不在本批改动范围，不能据此声称全项目已迁移验收。

Context7 已用于 Tabs items/content、forceRender、destroyOnHidden 与 Checkbox API 资料。后续精确版本查询遇到 `Monthly quota reached`，继续静态对照本地 antdv-next 1.8.3 的 [Tabs 类型](../../node_modules/.pnpm/antdv-next@1.8.3_vue@3.5.45_typescript@6.0.3_/node_modules/antdv-next/dist/tabs/index.d.ts)；没有因此引入其他组件库或原生可替换控件。

<a id="sheet-24-pivot-chart-ui--本批文件与接口"></a>

### 本批文件与接口

本批 **13 个文件**，其中 ExcelWorkbench、Ribbon、通用 chart panel hook 只修改透视图对应小片段；其他在途改动不归本记录。

| 文件 | 本批职责 |
| --- | --- |
| [PivotChartPanel.vue](../../packages/office-studio/src/components/spreadsheet/PivotChartPanel.vue) | 创建/选择来源、四字段区/外观 Tab、标签 Modal、owner/IME/busy 生命周期和真实内容调用 |
| [pivot-chart-panel-state.ts](../../packages/office-studio/src/features/pivot/services/pivot-chart-panel-state.ts) | 新来源 DTO、权限 advisory、草稿来源/映射、configure/create DTO 与 data-only 预览；保留原 legacy helper |
| [pivot-chart-panel-owner.ts](../../packages/office-studio/src/features/pivot/services/pivot-chart-panel-owner.ts) | owner 捕获、当前判断与命令上下文 |
| [pivot-chart-field-draft.ts](../../packages/office-studio/src/features/pivot/services/pivot-chart-field-draft.ts) | 四区/汇总目录、immutable 字段编排、设置与选项草稿 |
| [PivotChartFieldsForm.vue](../../packages/office-studio/src/features/pivot/views/PivotChartFieldsForm.vue) | 全 Ant 字段和报告选项控件 |
| [use-sheet-chart-panels.ts](../../packages/office-studio/src/features/charts/views/use-sheet-chart-panels.ts) | 捕获 owner、重读同步、旧 session 隔离与焦点恢复 |
| [sheet-ribbon.ts](../../packages/office-studio/src/components/spreadsheet/sheet-ribbon.ts) | 既有透视图根 availability 的禁用原因 |
| [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) | 真实选区/所选 chart/所在 Pivot 输出初始化、operation 别名、Panel owner 事件接线 |
| [pivot-chart-ui-fixture.js](../../packages/office-studio/tests/fixtures/pivot-chart-ui-fixture.js) | D3:H7 的真实非零偏移源 cells、全新无报告分支、owned/linked/异宿主图表与保护样本 |
| [pivot-chart-ui-workbench.html](../../packages/office-studio/tests/fixtures/pivot-chart-ui-workbench.html) | 真实 Ant/Workbench/Canvas/Facade/history 浏览器夹具；延迟后调用原 API |
| [pivot-chart-ui-panel.contract.test.js](../../packages/office-studio/tests/pivot-chart-ui-panel.contract.test.js) | 纯草稿、源权限、真实创建/configure/聚合/历史/owner/hook 合同草稿 |
| [pivot-chart-ui.browser.test.js](../../packages/office-studio/tests/pivot-chart-ui.browser.test.js) | 实际控件、操作命令、IME capture、异步竞争、主题、焦点、保护与重开草稿 |
| 本证据 | 固定来源、清点、差异、接口、草稿和未验收项 |

本批 UI 新接口为 `owner-change(PivotChartPanelOwner)`，宿主对应 `ownerChanged(owner)`；open input 新增 sourceKind/sourceSheetId/sourceRange。内容接口依赖主任务的 [pivot-chart-api-types.ts](../../packages/office-studio/src/features/pivot/services/pivot-chart-api-types.ts)、[pivot-chart-commands.ts](../../packages/office-studio/src/api/pivot-chart-commands.ts) 和 Facade，字段引擎依赖 [pivot-chart-engine.ts](../../packages/office-studio/src/features/pivot/services/pivot-chart-engine.ts)。这些共享 API/model/core 文件不计入本 UI 批修改数；引擎单独见 [SHEET-24 字段引擎证据](SHEET-24-pivot-charts.md#sheet-24-pivot-chart-engine)。

<a id="sheet-24-pivot-chart-ui--草稿清点与未验收项"></a>

### 草稿清点与未验收项

| 文件组 | 静态 test 声明 | 参数展开后的计划用例 | 执行结果 |
| --- | ---: | ---: | --- |
| 新 UI 合同 | 22 | 42 | 未运行 |
| 新 UI 浏览器 | 21 | 28 | 未运行 |
| 本批新增合计 | 43 | 70 | 未运行 |
| 保留原 [pivot-chart-panel.contract.test.js](../../packages/office-studio/tests/pivot-chart-panel.contract.test.js) | 5 | 5 | 本轮未运行，文件未修改 |
| 新草稿加保留 legacy 的计划范围 | 48 | 75 | 不表示运行或通过数量 |

合同参数展开：2 种读取所有权、3 种隐藏范围、3 种编辑保护、2 种 configure 所有权、11 类实际汇总、4 类 owner 变化、2 种刷新/删除。浏览器参数展开：2 种 Ribbon 变体、2 种 configure 所有权、3 类延迟提交变化、3 种编辑保护、2 种刷新/删除。内部断言循环不额外计为用例。

按照用户当前「先实现、后统一测试」约定，**本轮未运行测试、类型检查、前端构建、Rust/Cargo/WASM、dev、浏览器、Office 文件样本、性能基准或 git diff --check**。静态读写、声明清点和来源/链接核对不是执行验证。浏览器夹具计划禁用 navigator.gpu 使用 Canvas2D，这不证明 WebGPU 回退已在设备上验收。

仍待实现或验收：

1. 上游互斥 Ribbon factories、withPivotTable 同时新建表+图、完整 sidebar/双击/通用图表导航和运行时 overflow 布局。
2. Canvas 轴/字段按钮、字段列表浮层、成员/字段 collapse、category level 钻进/上卷与多值虚拟字段任意位置。
3. 完整 Show Values As、值排序/手工排序、date-condition/partial/hasData/tri-state filter query、Top-N、完整分组及全部 Pro options/controls。值显示方式进入后续批，不代表从交付目标移除。
4. 来源替换、cache 与连接迁移、同源多值实例专门 UI、上游数字自动默认 value/其他自动 row 的添加交互；目前是显式四区添加。
5. 共享 45 项图表目录的每项最终效果及样本覆盖；复用 ChartSettingsFields 与保留 author options 不证明全类型完成。
6. 上述合同和浏览器真实执行；特别是 antdv-next 控件/弹层、Windows IME、焦点恢复、用户/Studio/历史变化以及 linked 输出范围扩张的跨模块行为。
7. 真 XLSX pivotChart/cache/chart relationship 往返、Microsoft Office 原生打开与保存后的独立重开。内部 snapshot 草稿不等于 Office 文件保真。
8. 大样本 retained Rust/WASM 聚合/布局、取消、内存和同数据集前后基准。本批没有新增 Worker/WASM 协议，不声称性能优化、零拷贝或性能达标。

SHEET-24 与所有 Pro 功能继续保持完整交付范围和「未验收」。本批面板收尾不等于完整透视图能力完成。

---

<a id="sheet-24-pivot-source-lifecycle"></a>

<a id="sheet-24-pivot-source-lifecycle--sheet-23--sheet-24透视报告与-owned--linked-图表的来源生命周期"></a>

## SHEET-23 / SHEET-24：透视报告与 owned / linked 图表的来源生命周期

记录日期：2026-11-26。状态：**实现与合同草稿已落盘，未验收**。

本批把普通透视报告、linked 图表和 owned 图表的来源/cache 映射接到现有结构编辑、工作表复制/删除/改名及剪贴板事务。用户要求先实现、后统一测试；仅做静态读取、编辑、声明清点与文档路径核对，未执行测试、类型检查、构建、Cargo/Rust/WASM、dev、服务、浏览器、性能基准或 `git diff --check`。

<a id="sheet-24-pivot-source-lifecycle--固定来源"></a>

### 固定来源

OSS：`E:/rust_test/univer`，v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。Pro 固定发布包位于项目 `.research.local/univer-1.6.0/packages/`，仅查阅公开类型和 ES 文本，没有安装或执行商业 SDK。

| 固定发布包内的具体来源 | 观察及本地差异 |
| --- | --- |
| `sheets-pivot-chart/lib/types/controllers/pivot-chart-sheet-change.controller.d.ts`、`pivot-chart-sheet-copy-plan.d.ts`；对应 ES 的 `Q._getRemoveSheetMutations`、`rn` copy plan | chart 宿主生命周期与 source 生命周期分开；undo 保留 definition 及 owned source payload；自包含来源复制会迁移 source/cache。本地沿用同一现有文档内容历史，没有照搬 mutation 或私有 payload |
| `sheets-pivot-chart/lib/types/services/pivot-chart-source.service.d.ts` | owned source 与 linked report 为两种可观察来源。本地 owned source 指向原始数据范围，linked chart 指向报告生成矩阵；两者使用现有同一透视聚合器 |
| `sheets-pivot/lib/types/controllers/sheets-pivot-ref-range.controller.d.ts`；公开 ES `Fo._getStructureMutations`、`_getRemovedFieldMutations` | source/cache 保留身份，按 canonical dataFieldId 删除 Row/Column/Value/Filter/Hidden 的所有报告内实例；共享 cache 内插列共用新 data field。本地保留 report-local ID，源字段身份由 cache ID 与 sourceFieldId 共同确定 |
| `sheets-pivot/lib/types/services/sheets-pivot-cache.service.d.ts`；ES `SheetsPivotCacheService.moveSources` | 完整来源范围移动保留 cache ID 并更新 source key。本地完整矩形 cut 对共享与 disconnected cache 使用同一个范围/列映射；跨工作簿缺依赖仍由现有剪贴板契约拒绝 |
| `sheets-pivot/lib/types/controllers/sheets-pivot-copy-sheet.controller.d.ts`、`sheets-pivot-remove-sheet.controller.d.ts`、`models/pivot-sheet-copy-plan.d.ts`；ES `go/vo/_o/bo` | 自包含来源复制重映射全局 data field ID，而报告内 local instance ID 保留。本地新 cache 保留 canonical 字符串，使用 `(cacheId, sourceFieldId)` 隔离身份，未引入上游全局 DataFieldManager；这是明确实现差异 |
| `E:/rust_test/univer/packages/sheets/src/commands/commands/copy-worksheet.command.ts`、`remove-sheet.command.ts` | worksheet 命令通过 interceptor 汇总正向/逆向资源变化。本地使用 detached candidate 与现有 Studio 内容事务，不能据此声称大表分批、历史清空或性能一致 |

补查的 pivot ES 文本来自固定 URL `https://unpkg.com/@univerjs-pro/sheets-pivot@1.6.0/lib/es/plugin-VCBFwx6j.js`，保存在 `.research.local/univer-1.6.0/packages/sheets-pivot/lib/es/plugin-VCBFwx6j.js`。这是研究来源，不是运行依赖。未运行上游演示；源删除后的 cache records 续算、按 sheetName 回退和外部 linked report 删除行为仍没有运行证据。

本批没有新增顶部入口。完整分类和 Pro 入口清点继续由[工作区清点](SHEET-RIBBON-SOURCE-INVENTORY-2026-11-21.md)与[透视图字段/设置记录](SHEET-24-pivot-charts.md#sheet-24-pivot-chart-ui)维护，helper、缓存数和断言数不能作为功能完成证明。

<a id="sheet-24-pivot-source-lifecycle--模块与实际行为"></a>

### 模块与实际行为

遵循[完整工作台架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture)：`features/pivot/services` 统一 source/cache/派生矩阵生命周期，`features/slicer` 保留控制缓存及连接清理，`features/sheet-workbench` 提供 detached 资源事务，`api` 继续负责命令、权限、事件和文档隔离历史。没有解析、写出或 UI 逻辑进入该服务。

新增 [pivot-source-lifecycle.ts](../../packages/office-studio/src/features/pivot/services/pivot-source-lifecycle.ts)：

- 物理列改变前冻结 canonical 来源身份，保留报告内字段实例 ID、collapse keys 和 Show Values As 的 local references。删除源字段会移除所有重复实例，压紧 position，清理悬空 value filter、Show As 及失去后代的 collapse state。
- source/cache 在内部行列排列变化时仍 dirty；真正 no-op move 不增 revision。共享及 disconnected cache 使用同一 mapping；插列分配未配置 source field，不擅自增加报告字段，已退休序号不复用。
- 清理旧 `axisOutput` 和 drill-down，再用现有 `renderPivotTable` 重建 worksheet 输出。owned report 清理 worksheet 派生字段，由原有图表投影按需计算；没有增加第二套聚合器。
- 刷新前对共用 before 对象的宿主 worksheet 脱离引用，避免候选规划修改原始报告单元格。复制生成单元格先改到新 report ID，再重建矩阵，因此缩小后的旧生成尾部可由原清理逻辑删除。
- source 改名只更新描述性 sheetName，source sheet ID/cache ID 继续权威。source 删除保留未解析 ID/cache 引用和最后 linked cells，删除旧 axes/drill-down；同名新 sheet 不复活来源。
- 剪贴板内容失效使用实际 value/formula 差异，样式变化及相同内容不 dirty。完整 source cut 迁移所有关联及 disconnected cache，报告源字段按相同列偏移更新。

[pivot-chart-report-lifecycle.ts](../../packages/office-studio/src/features/pivot/services/pivot-chart-report-lifecycle.ts) 保留 `synchronizeLinkedPivotChartReports` 导出名，覆盖 owned 及 linked。linked source 对齐最终报告矩阵；owned source 对齐其实际原始数据范围。一次来源事务的多次同步通过 before revision 保持幂等。

<a id="sheet-24-pivot-source-lifecycle--接线与接口"></a>

### 接线与接口

`PivotSourceCacheTransform` 接收 `sheetId/range` 与可选 `column/sourceWorksheet/sourceDirty`；`PivotSourceStructureTransform` 另接收 `point/outputRange/anchorWorksheet/preserveGeneratedCells`。`reconcilePivotSourceCaches` 返回按 cache ID 分类的退休 canonical field IDs，Slicer 用它清理真正失去来源字段的控制资源。新增接口没有变更 Worker 或 Office writer DTO。

| 文件 | 本批接线 |
| --- | --- |
| [slicer-connections-lifecycle.ts](../../packages/office-studio/src/features/slicer/slicer-connections-lifecycle.ts) | cache 变换委托给新 source 服务，控制连接清理继续保留 |
| [sheet-axis-structure-resources.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-axis-structure-resources.ts) | 行列插入/删除/复制/移动完成共享 report/cache mapping、worksheet 输出刷新和图表同步 |
| [sheet-cell-shift-resources.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-shift-resources.ts) | cell-band 变换共用 mapping，不能静默移除局部生成输出 |
| [sheet-worksheet-references.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-worksheet-references.ts)、[sheet-worksheet-lifecycle.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-worksheet-lifecycle.ts) | source/cache rename、源删除失效与图表 revision 接入真实 worksheet 候选 |
| [sheet-worksheet-copy.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-worksheet-copy.ts) | self-contained source 在一个 copy batch 中分叉一个 cache，external source 保留原身份，copy local IDs/collapse keys 保留；刷新 copied 普通输出 |
| [sheet-clipboard-workbook-resources.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard-workbook-resources.ts) | source cut/move、copied output ownership、真实 value/formula 失效及最终输出统一在原候选内完成 |

原有 `sheet.command.insert-col/remove-col/copy-rows/move-rows`、`sheet.command.copy-sheet/remove-sheet/delete-sheet/set-worksheet-name/insert-sheet` 和剪贴板命令继续进入现有 command/permission/history/save 路径。本批不另增 Facade 或命令；真实历史、重入和 save/reopen 的断言写在合同草稿，尚未运行。

<a id="sheet-24-pivot-source-lifecycle--未运行的草稿"></a>

### 未运行的草稿

[pivot-source-lifecycle-fixture.js](../../packages/office-studio/tests/fixtures/pivot-source-lifecycle-fixture.js) 使用真实稀疏 source：行 2..6、列 3..7，Region/Segment/Amount/Other/Date；两份普通报告、两个 linked chart、一个 owned chart 共用 cache，Amount 有 SUM/AVG 两个 local 实例，North 折叠，并有可选 self-contained/disconnected 情形。

静态声明清点：[模型/资源合同](../../packages/office-studio/tests/pivot-source-lifecycle.contract.test.js) **32 条声明、41 个计划用例**；[命令/Facade 合同](../../packages/office-studio/tests/pivot-source-lifecycle-facade.contract.test.js) **8 条声明、11 个计划用例**；合计 **40 条声明、52 个计划用例，全部未运行**。参数化/循环展开是草稿统计，没有通过数。

草稿覆盖来源外及内部列编辑、重复 value 退役、依赖清理、内部 move/no-op、行复制/删除、cache 身份隔离、宿主输出坐标、owned 无虚构 cells、whole-band shift、候选拒绝隔离、copy/self-contained/external、rename/remove/同名重建、snapshot reopen、完整 source cut、复制后矩阵缩小、真实 clipboard value 更新、presentation-only 和同步幂等。Facade 草稿使用注册命令、同一内容 history、undo/redo、save/reopen、取消及重入；模型断言不能替代浏览器或 Office 文件验收。

<a id="sheet-24-pivot-source-lifecycle--保留缺口"></a>

### 保留缺口

1. source 删除后，本地 cache 目前没有原始 records 快照，owned report 无法继续聚合；linked 仅保留最后实际生成 cells，旧轴及 drill-down 已失效。恢复来源通过内容 undo 恢复真实数据。本批没有把该差异写成源删除后的完整缓存计算能力。
2. XLSX writer 的共享原生 cache parts、owned source payload、关系与 Office 续算保真仍需补后端；本批只记录契约，没有改 Rust/WASM 或解析写出。
3. 当前 source lifecycle 和聚合路径仍在主线程 TypeScript。后续 records/cache revision/字段映射及输出 invalidation 的 typed Worker 协议须支持取消、分批、所有权和 lease；真实大样本路径按[WASM 平台与内存契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)测量。没有复制字节数、TypedArray lease、传输及内存基准，不能声称零拷贝、优化或达标。
4. 未完成独立 XLSX 样本、固定上游运行行为、浏览器编辑闭环、主题、焦点和 IME 验收。本批没有修改可替换 UI 控件，UI 的 `antdv-next` 与 ConfigProvider 检查仍属统一验收。

Sheets、Docs 和全部 Pro 目标保留；上述是未完成事项，不是最终范围缩减。
