# 透视表与透视图的值显示和字段位置

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-23/24 值显示方式命令、Facade 与格式投影](#sheet-23-24-pivot-show-data-as-facade)
- [SHEET-23 / SHEET-24 值显示基准成员](#sheet-23-24-pivot-show-data-as-members-2026-11-30)
- [SHEET-23/24 值显示方式 UI](#sheet-23-24-pivot-show-data-as-ui)
- [SHEET-23 / SHEET-24 透视值显示方式](#sheet-23-24-pivot-show-data-as)
- [SHEET-23 / SHEET-24：ΣValues 位置与索引 UI](#sheet-23-24-pivot-values-position-ui)
- [SHEET-23 / SHEET-24：ΣValues 的 position 与 index](#sheet-23-24-pivot-values-position)

<a id="sheet-23-24-pivot-show-data-as-facade"></a>

<a id="sheet-23-24-pivot-show-data-as-facade--sheet-2324-值显示方式命令facade-与格式投影"></a>

## SHEET-23/24 值显示方式命令、Facade 与格式投影

日期：2026-11-26。状态：实现及合同草稿已落盘，**未验收**。固定 v1.6.0 的 15 种模式、参数/算法依据及底层 1.5.2 cache 边界见 [共享引擎证据](SHEET-23-24-pivot-values.md#sheet-23-24-pivot-show-data-as)。历史 `percentOfParentGrandTotal` 独立保留，不计入固定 15 项。本记录只说明 API、共同提交与图表投影增量；UI 另批记录。

<a id="sheet-23-24-pivot-show-data-as-facade--实际行为"></a>

### 实际行为

| 行为 | 命令、模型与边界 |
| --- | --- |
| 普通透视表 | `FPivotTable.set/resetShowDataAs` → `sheet.command.set-pivot-show-data-as` → 共用 `commitPivotChange`；`set-pivot-field-setting` 可同一次提交汇总/格式/显示方式 |
| owned/linked 透视图 | `FSheetPivotChart.set/resetShowDataAs` → `edit-pivot-chart-report` 的 `setShowDataAs`；本地整份字段草稿可与外观一次 configure |
| 基准读取 | `getShowDataAsBaseItems` 使用真正 grouped 成员；基准 field ID report-local-first，目标字段 canonical-first 并消歧。返回配置 clone，不让读方修改权威报告 |
| 权限与上下文 | 普通报告新入口检查完整 source/output read 与 output edit；可传 content/history/user/host。拒绝过期、取消、无权限，不写入被忽略的配置 |
| 关联图表 | 共同 prepare 在切片器同步之后运行 `synchronizeLinkedPivotChartReports`；普通 Pivot 命令或 fan-out 均重建 linked source，已增加 revision 时不再次增加，保留视觉设置/owned report/未知 imported refs |
| 事件 | 普通 Pivot 提交捕获并发布相关 PivotChartChanged，带真实 reportRevision；观察者重入不改变后续 payload 的事务身份 |
| 错误/空值 | 错误-only 聚合保留 categories、原始错误 records 和 value-series 绑定；两种 value direction 都保留 null/error，不以是否存在数值删行或删列 |
| 格式 | owned 一次 calculatePivotReport 提供 numberFormats；linked 读输出 cells 格式，无 outputRange 走同一 data-only 计算。hierarchy/heatmap 透传 formattedRecords，与普通源保持同一请求口径 |
| 保存/历史 | field.showDataAs、base refs、原始聚合源和 chart 作者设置进入既有快照与文档历史；重开仍重新从真实报告读取。内部快照不等同 Office 原生支持 |

模块为 Pivot services/Chart data projection 与应用命令边界，Vue 不实现聚合。新增变换复用原聚合 callback，不建立第二权威引擎。本批未实测大型数据，也未完成 retained Rust/Worker 计算，不能声称优化。

<a id="sheet-23-24-pivot-show-data-as-facade--本批文件与计划验证"></a>

### 本批文件与计划验证

- [pivot-report-permissions.ts](../../packages/office-studio/src/features/pivot/services/pivot-report-permissions.ts)：普通报告读/编辑检查。
- [pivot-chart-report-lifecycle.ts](../../packages/office-studio/src/features/pivot/services/pivot-chart-report-lifecycle.ts)：共同 linked source/revision 投影。
- [office-studio.ts](../../packages/office-studio/src/api/office-studio.ts)、[facade.ts](../../packages/office-studio/src/api/facade.ts)、[index.ts](../../packages/office-studio/src/index.ts)：新 command/field setting/context/读写/导出片段。
- [chart-pivot-data.ts](../../packages/office-studio/src/features/charts/chart-pivot-data.ts)、[chart-source-compute.ts](../../packages/office-studio/src/features/charts/chart-source-compute.ts)：error-only/null 和 formattedRecords 片段。
- [pivot-show-data-as-facade.contract.test.js](../../packages/office-studio/tests/pivot-show-data-as-facade.contract.test.js)：**13 条声明 / 24 个计划场景**。真实 OfficeStudio、PivotChart source cells、Facade/history；owned/linked/PivotTable、汇总+视觉一次提交、累积/排名/基准、reset/no-op、非法/删除依赖、直接报告事件、取消/过期/权限、error-only 双方向、百分比格式与 lifecycle 去重。

引擎独立草稿为 [34 条声明 / 65 个计划用例](SHEET-23-24-pivot-values.md#sheet-23-24-pivot-show-data-as)，不重复计入上述 13/24。只做静态回读和声明/参数清点，所有草稿未运行。新 UI 无新增顶部根，15 个模式属于字段设置枚举，不能与按钮数量相加。

<a id="sheet-23-24-pivot-show-data-as-facade--保留缺口"></a>

### 保留缺口

完整成员 DTO/空白基准项、Office 边缘语义、所有 Pro Builder/Facade/controls 与字段/缓存迁移仍需继续核对。真实主题/焦点/Windows IME、Canvas 两后端、快照与文件重开、权限边界、Worker/Rust/WASM 性能/内存/取消均未验收；不把公开方法存在计为完成。保存与服务协议需求见 [后端需求](../BACKEND_REQUIREMENTS.md)。

---

<a id="sheet-23-24-pivot-show-data-as-members-2026-11-30"></a>

<a id="sheet-23-24-pivot-show-data-as-members-2026-11-30--sheet-23--sheet-24-值显示基准成员"></a>

## SHEET-23 / SHEET-24 值显示基准成员

2026-11-30 核对发布版 1.6.0。固定表单将基准成员的键和标签分开，成员列表携带类型、可选格式和标签。固定引擎使用 `BLANK_PLACEHOLDER=-$-blk-$-`，对同一基准标签下的多个 typed tuple 合并原始统计量。差值模式在当前项属于合并基准时留空，指定项百分比使用合并后的汇总值。[Pro 参数类型](../../.research.local/univer-1.6.0/packages/sheets-pivot-ui/lib/types/commands/operations/set-pivot-show-data-as.operation.d.ts) [Pro 表单](../../.research.local/univer-1.6.0/packages/sheets-pivot-ui/lib/es/index.js) [Pro 元素与计算器](../../.research.local/univer-1.6.0/packages/engine-pivot/lib/es/index.js)

普通报告和 owned／linked 透视图共用现有聚合器、字段设置命令和保存模型。固定空白键可作为基准，空值和空文本交给相同基准。数字、布尔和文本成员仍保持原始身份，显示键相同的成员在同一范围内按实际记录汇总。平均值等非可加汇总使用合并后的记录集。数字及日期的格式化成员标签使用工作簿的日期系统，保存仍用原始成员键。Facade 的选项读取沿用各自报告来源权限，工作台沿用现有 Ant Form 和 Select。[透视汇总](../../packages/office-studio/src/features/pivot/services/pivot-engine.ts) [值显示](../../packages/office-studio/src/features/pivot/services/pivot-show-data-as.ts) [基准控件](../../packages/office-studio/src/features/pivot/views/PivotShowDataAsFields.vue) [Facade](../../packages/office-studio/src/api/facade.ts)

既有三个参数与可选 `baseItemType` 保持同一结构。两处 Facade 增加可展示选项读取。既有只读键列表在空白项上使用固定非空键。常驻、扩展、溢出与上下文根均增加 0 项，15 个固定值显示方式数量不变。更新 2 条参数化契约声明，共 4 个普通/owned 场景，加 1 条 Ant 浏览器草稿。本次草稿等待统一运行验证。[聚合契约](../../packages/office-studio/tests/pivot-show-data-as.contract.test.js) [浏览器草稿](../../packages/office-studio/tests/pivot-show-data-as-ui.browser.test.js)

<a id="sheet-23-24-pivot-show-data-as-members-2026-11-30--原生-xlsx-值显示"></a>

### 原生 XLSX 值显示

常规模式用 `x:dataField` 的 `showDataAs` 写出，基准依赖用实际 `baseField` 和 cache `baseItem` 下标。上一项／下一项保留 `0x001000fc`／`0x001000fd`。父行／父列／指定父项百分比、累计百分比和两种排序排名用 `x14:dataField` 的 `pivotShowAs` 写出，采用 `{E15A36E0-9728-4E99-A89B-3F7291B0FE68}` 指定扩展。普通模式加 8 个基础模式和 6 个扩展模式覆盖固定的 15 项。[标准 DataField](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.datafield?view=openxml-3.0.1) [MS-XLSX 扩展 URI](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/aafe627a-ed81-4c50-98ef-78084230b952) [x14 枚举](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/f5b294f2-a168-46c3-b9a9-8e4f0132b78d) [原生基准参考](https://raw.githubusercontent.com/LibreOffice/core/master/sc/source/filter/oox/pivottablebuffer.cxx)

原生单一 cache 下标遇同标签不同值时，读取可选 `baseItemValue` 精确恢复原始标量。空白 cache 项仍使用固定空白标签，日期 cache 项按文件的 1900／1904 系统换算。普通作者规则沿用同标签合并。原生单一索引无法保存多个同标签成员的并集，具有内部分组的基准和历史 `percentOfParentGrandTotal` 也通过 worksheet pivot 的扩展保留可继续编辑的数据，并产生写出诊断。读回时校验值字段列和基准 cache 名称，显式原生规则优先。重复值字段沿用各自的 `dataField`，Σ 值轴位置写入并读回。[XLSX writer](../../crates/office-writer/src/xlsx_pivot.rs) [诊断接线](../../crates/office-writer/src/xlsx.rs) [XLSX reader 与三条草稿](../../crates/office-parser/src/pivot_sidecar.rs) [模型归一化](../../packages/office-studio/src/parser/workbookNormalizer.ts)

3 条 Rust 草稿覆盖真实 XLSX 二进制生成、重复值字段、原生／保留规则、日期系统和原生规则优先。独立 Excel 打开与编辑重存、第三方是否保留作者扩展、原生不支持的组态、独立 owned 透视图、运行时主题焦点、大数据聚合和 Worker 内存仍待核对。发布版 `otherDataKey` 溢出分组仍有缺口。

---

<a id="sheet-23-24-pivot-show-data-as-ui"></a>

<a id="sheet-23-24-pivot-show-data-as-ui--sheet-2324-值显示方式-ui"></a>

## SHEET-23/24 值显示方式 UI

日期：2026-11-26。状态：生产接线与测试草稿已落盘，**未验收**。本批只记录普通透视表与 owned/linked 透视图的值显示方式 UI；共享计算见 [引擎证据](SHEET-23-24-pivot-values.md#sheet-23-24-pivot-show-data-as)，命令、Facade、关联图表与格式投影见 [API 证据](SHEET-23-24-pivot-values.md#sheet-23-24-pivot-show-data-as-facade)。不把前批 [创建与四字段面板](SHEET-24-pivot-charts.md#sheet-24-pivot-chart-ui) 的 43 条声明 / 70 个计划场景计为本批新增。

<a id="sheet-23-24-pivot-show-data-as-ui--固定来源与入口"></a>

### 固定来源与入口

固定 OSS 为 `E:\rust_test\univer`，v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。Pro 证据来自项目内已保留的 1.6.0 发布包，未安装商业 SDK，也未执行发布包。

| 来源 | 已读取的具体契约 |
| --- | --- |
| [set-pivot-show-data-as.operation.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-ui/lib/types/commands/operations/set-pivot-show-data-as.operation.d.ts) | `requiresParameters`、none/item/item-or-relative、parentFieldOnly、report/local 基准字段筛选；完整成员 DTO 包含 items/itemTypes/itemLabels/format |
| [sheets-pivot-ui ES](../../.research.local/univer-1.6.0/packages/sheets-pivot-ui/lib/es/index.js) | `li` 的固定 15 项；`ui` 的 `sheet.operation.set-pivot-show-data-as`；`di/hi` 字段与参数校验；`Ui/Wi/Gi/qi/Xi/Zi` 的菜单根、逐项 factory、activated 和注册顺序 |
| [PivotShowDataAsDialog.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-ui/lib/types/views/components/PivotShowDataAsDialog.d.ts) | 真实 report/field 身份、基准项 DTO、异步 onConfirm 和取消；发布 ES 的 400px 参数对话框确认前重新读取成员、显式 busy 与 finally |
| [PivotChartFieldView.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart-ui/lib/types/views/components/PivotChartFieldView.d.ts)、[字段 helper](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart-ui/lib/types/views/components/pivot-chart-field-view.d.ts) | 图表字段面板及已配置字段区身份；仅这些类型不证明固定版每张值卡片直接展示完整显示方式控件 |
| [图表字段 DTO](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart/lib/types/types.d.ts)、[图表 Facade](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart/lib/types/facade/f-pivot-chart.d.ts) | showDataAs 的字段设置与 get/set/reset API；本地整份字段草稿通过同一 configure 提交 |
| [Microsoft 公开值显示说明](https://support.microsoft.com/en-us/office/show-different-calculations-in-pivottable-value-fields-014d2777-baaf-480b-a32b-98431f48bfec) | 沿用前批记录的公开公式与参数行为；本批没有重新访问网页或用 Office 文件核实边缘效果 |

本批上游入口清点与本地差异：

| 分类 | 上游数量、位置与状态 | 本地对应 |
| --- | --- | --- |
| 常驻 Ribbon 新根 | 0 | 本批新增顶部根 0，classic/grid 原有顺序不增加显示方式按钮 |
| Pro 上下文根 | 1：`sheet.pivot.context-menu.show-data-as`，MAIN_AREA / DATA，order 8；`fi` 无有效值字段上下文时 hidden | 普通值字段操作菜单新增 1 个「值显示方式」子项；不声称 Canvas 右键根已接线 |
| 固定子项 | 15：`sheet.pivot.context-menu.show-data-as.${type}`，order 1–15，调用同一个 operation，并以当前规则判 activated | 统一 Ant Select 的 15 项方式；7 项无参数也通过确认提交，区别于上游无参数项立即执行 |
| 参数 operation / dialog | 各 1；参数方式有真实字段、成员和异步确认 | 普通独立「值显示方式」Modal 或已有「字段设置」组合提交；宽 460，与上游 400px 有布局差异 |
| 透视图值卡片 | 按已配置 value 实例动态出现，N，不另算常驻按钮 | 每张值卡片嵌入同一个字段控件；字段/外观通过一次 configure |
| 扩展溢出入口 | 本批新增 0 | 未运行顶部 overflow 或完整运行时入口清点 |

15 项按参数分为：7 项无参数（normal、总计/行/列百分比、父行/父列百分比、index）；5 项仅基准字段（指定父项、累计、累计百分比、升序/降序排名）；1 项具体成员百分比；2 项具体或 previous/next 差值。这里是模式/入口分类，不是功能通过数。历史 `percentOfParentGrandTotal` 只显示已保留兼容规则的说明，默认选项不提供；其语义未核实且不计入 15 项。

<a id="sheet-23-24-pivot-show-data-as-ui--真实模型命令与保存接线"></a>

### 真实模型、命令与保存接线

模块归属为 [完整工作台架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture) 的 `SHEET-23 / SHEET-24 → SHEET-22`。Vue/antdv-next 管理草稿与输入；规则 helper 复用唯一的 `normalizePivotShowDataAs`；现有 Pivot 引擎负责真实来源成员、分组和计算。没有在组件、App 或 store 新建聚合算法。

| 本批行为 | 实际路径与边界 |
| --- | --- |
| 方式与参数编辑 | `PivotShowDataAsFields` → 纯草稿 helper；切换方式保留仍合法的 local 基准字段，清理旧成员/relative 参数；换字段也清理旧基准项 |
| 指定父项 | 只列有真实后代的行/列字段；叶字段不进入选项，不以同名标签猜身份 |
| 真实成员 | 复用 `getPivotShowDataAsBaseItems`，普通已提交结构通过 Facade，未提交结构/图表通过 detached draft report；保留原分组后成员，禁止 raw label 替代 |
| 普通已提交结构 | 单独方式 → `FPivotTable.setShowDataAs`；字段名称/汇总/格式/方式组合 → `setFieldSetting`；带 host、expectedRevision、expectedHistoryGeneration、expectedUserId |
| 普通未提交结构/目标 | 设置先留在当前 `PivotPanelDraft`，主「应用字段配置」 → `sheet.command.configure-pivot-table`；带 sourceFieldId/sourceColumn/local ID/showDataAs 和 hostSheetId，完整校验后提交 |
| 普通身份与保留 | 重读按来源列保留每个已有 local 实例、重复值字段、分组和 cache 身份；配置保留旧 filter/group 等非本批设置，不用数组下标重造字段身份 |
| 配置预检/no-op | detached report 先经同一 setter 校验真实 grouped scalar 成员和歧义，再修改输出；source/anchor/fields/options 归一等价时返回原报告，不清 cells、不增 revision |
| 透视图 | 每个 value 实例写到 defensive fieldsConfig；方式有效后与真实作者外观一次 `FSheetPivotChart.configure({patch,fieldsConfig},context)`；owned 保持 data-only，linked 沿用同一 PivotTable |
| 移出值区/重置 | 移出 value 清本实例规则；普通草稿用 null sentinel 防止移出再移回时复活旧规则；normal/null 删除权威规则，不删除显式作者格式 |
| 预览状态 | 草稿成员 report 保留 source、字段分组、options、dateGroupingMode 与 defensive collapseInfo；显式 null 清 collapseInfo；不注册报告、不写预览 cells。轴展开/折叠 UI 不在本批 |
| 历史与重开 | 内容沿用文档隔离的真实 history 与 workbook snapshot；规则持久化在字段模型。本批浏览器草稿包含 undo/redo/JSON 重开，真实 XLSX/Office 往返未验收 |

UI 基准字段始终传 report-local ID；重名标签额外显示行/列和 ID。普通配置可保留已有同源多个值实例，当前两种面板都没有增加专门的「同源新值实例」作者入口。

上游基准成员 DTO 可携带 scalar 类型、显示标签和格式；当前 helper 返回 string keys。本批没有宣称已补齐完整 DTO：空白 `''` 成员可显示但禁用，并解释协议缺口；真实 numeric/string key 碰撞由内容引擎拒绝。完整空白与格式化/分组成员协议继续在交付范围内。

<a id="sheet-23-24-pivot-show-data-as-ui--生命周期权限与-ant-控件"></a>

### 生命周期、权限与 Ant 控件

- 普通新增 field settings session 捕获 draft、Studio、unit、host、user、revision、history generation、pivot/local field ID 和结构签名。成员读取前后检查会话；提交捕获完整上下文；旧 finally 只结束所属 request，不清新设置的 busy。
- 共享成员控件对字段/方式/context/retry 使用 generation，卸载后不发布；过期成员不会覆盖新字段，权限丢失清空可见选项。没有因值显示草稿或显示名称变化反复读取成员。
- 新设置检查 source/output read/edit 和真实宿主；已提交报告要求在 anchor 所在工作表执行字段 setter。普通 legacy 标签筛选/分组等其他异步流程仍有原有保护缺口，本记录不宣称整个普通面板生命周期完成。
- 两种面板仍复用 owner/current guard 与内容边界校验。浏览器夹具的用户变化通过 `Object.defineProperty` 模拟，计划验证提交时的真实上下文拒绝；它不能证明生产用户切换的响应式禁用态。
- 输入、选择、按钮、反馈、Modal、Form/FormItem、RadioGroup 等可替换控件均使用 antdv-next；共享控件使用 Ant Select/Alert/Button。样式通过统一 ConfigProvider、theme token 与 CSS vars，未新增其他组件库或原生表单桥。
- composition capture 期间禁用提交、导航和关闭；compositionend 等 nextTick 接收最后文字。测试草稿仅合成事件，不证明 Windows 原生 IME。
- 夹具含真实 ExcelWorkbench/Canvas 背景。关闭面板的测试目标是恢复其 Ant 启动按钮，嵌套目标是 Ant 字段操作按钮；不能将夹具结果称为 production Ribbon/Canvas 焦点已验证。
- 前批 Context7 查询已遇到 Monthly quota reached，继续静态对照已有 antdv-next 1.8.3 类型/实现；本批没有据此增加 SDK、组件库或额外原生交互控件。

<a id="sheet-23-24-pivot-show-data-as-ui--本批文件与接口"></a>

### 本批文件与接口

本批 **12 个文件**（7 个生产文件、4 个新测试/夹具文件和本证据）。以下生产文件只计本批 Show As 片段；共享 API/core 与其他代理的 collapse/创建改动不归本批。

| 文件 | 本批职责 |
| --- | --- |
| [pivot-show-data-as-ui.ts](../../packages/office-studio/src/features/pivot/services/pivot-show-data-as-ui.ts) | 15 项、local 字段选项、纯参数草稿、唯一规则校验与成员结构签名 |
| [PivotShowDataAsFields.vue](../../packages/office-studio/src/features/pivot/views/PivotShowDataAsFields.vue) | 两种面板复用的全 Ant 参数/成员/reset 控件、generation 和 validity |
| [pivot-chart-field-draft.ts](../../packages/office-studio/src/features/pivot/services/pivot-chart-field-draft.ts) | showDataAs 草稿 patch、移区清理、真实 draft report 与 collapse 保留 |
| [PivotChartFieldsForm.vue](../../packages/office-studio/src/features/pivot/views/PivotChartFieldsForm.vue) | 每个 value 字段接控件并传参数/有效性 |
| [PivotChartPanel.vue](../../packages/office-studio/src/components/spreadsheet/PivotChartPanel.vue) | 成员、source/session 校验、无效草稿禁用与一次 configure |
| [pivot-panel-state.ts](../../packages/office-studio/src/features/pivot/services/pivot-panel-state.ts) | local/source/column 身份、重复实例保留、纯草稿 report、参数预检与归一 no-op |
| [PivotTablePanel.vue](../../packages/office-studio/src/components/spreadsheet/PivotTablePanel.vue) | 普通菜单、独立/组合设置、草稿配置、上下文与新设置生命周期、主题/IME |
| [UI 数值夹具](../../packages/office-studio/tests/fixtures/pivot-show-data-as-ui-fixture.js) | 复用前批真实 Region→Product / Year→Quarter 原始数据；grouped/repeated/blank/compatibility 与保护样本 |
| [UI 工作台夹具](../../packages/office-studio/tests/fixtures/pivot-show-data-as-ui-workbench.html) | 真 Ant/Canvas/面板/Facade/history；gate 释放后调用原方法，未用假成功结果 |
| [UI 合同草稿](../../packages/office-studio/tests/pivot-show-data-as-ui.contract.test.js) | 参数、身份、分组、真实数值、隔离、reset/no-op、invalid preflight、JSON 与 collapse 保留 |
| [UI 浏览器草稿](../../packages/office-studio/tests/pivot-show-data-as-ui.browser.test.js) | 控件到真实命令/数值、普通/owned/linked、相邻项、组合/配置、竞争、权限、history/JSON、主题/IME/focus |
| 本证据 | 来源、计数、差异与未验收边界 |

新增共享控件 props 为 value/report/loadBaseItems/contextKey/readable/disabled/labelPrefix，events 为 update:value 与 validity-change。`PivotChartFieldsForm` 新 show-as-validity(id,valid)；`PivotChartDraftFieldSetting` 接受 showDataAs 或显式 null。普通 configure DTO 新 sourceFieldId/sourceColumn/showDataAs 与上下文字段；底层 Facade/commands 由主任务维护，不在这里重复计文件/草稿。

<a id="sheet-23-24-pivot-show-data-as-ui--静态草稿计数与未验收"></a>

### 静态草稿计数与未验收

| 本批文件 | test/test.each 声明 | 参数展开后计划场景 | 状态 |
| --- | ---: | ---: | --- |
| UI 合同 | 27 | 51 | 未运行 |
| UI 浏览器 | 28 | 114 | 未运行 |
| 新增合计 | 55 | 165 | 未运行，不能作为通过数或覆盖完成率 |

合同展开为固定 15 方式、7 无参数模式、3 item/previous/next 和 3 collapse projection 状态：`27 - 4 + 15 + 7 + 3 + 3 = 51`。浏览器 15 方式 × 3 面板/所有权 = 45；相邻比较 2 模式 × 2 相邻类型 × 3 = 12；pending 4 变化 × 3 = 12；grouped/reset/移区/history/compatibility/旧提交各 3；两类 IME 各 2；主题 3 × 2 = 6；输出保护 2；其他独立声明各 1，总计 114。内部断言循环和重复读取不额外计场景。

原始样本为 `C2:G10` 的五列、八条真实记录；North/A、2024/Q1 的数值预期来自聚合：normal=10、grand=.05、row=1/3、column=1/7、parentRow=1/4、parentColumn=1/3、index=20/21、指定 Region 父项=1/4、Product B 百分比=1/3、差值=-20、差值百分比=-2/3、Product 累计=10、累计百分比=1/4、升序排名=1、降序排名=2。previous 首项为当前实现的 #N/A，Office 边缘政策仍待样本核实。AVG 测试使用原始总平均 25，单格 10 的总计百分比为 .4，不把可见聚合值求和作为分母。

按用户当前「先实现、后统一测试」约定，本轮**未运行测试、类型检查、前端构建、Rust/Cargo/WASM、dev、浏览器、Office 文件样本、性能基准或 git diff --check**。只做静态读写、声明/参数清点及来源/链接核对。夹具计划禁用 navigator.gpu 走 Canvas2D，不能据此声称 Canvas/WebGPU 已验收。

继续保留：完整成员类型/格式化标签/空白 DTO、Canvas 右键显示方式根、上游移动端和快捷键、更多 Office 边缘样本、真实 Ant/Windows IME/焦点/用户切换验证、XLSX pivot/cache/chart 原生保真往返。区域配对创建表+图与 Canvas 轴交互进入后续独立批次，不计为本批完成。

本批未新增 Worker/WASM 协议或性能优化。大样本计算仍须按 [WASM 平台与内存契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract) 完成 Rust/Worker 路径、取消/内存与同数据集基准。SHEET-23/24、Docs/Sheets 与所有 Pro 能力继续保持完整交付范围和「未验收」。

---

<a id="sheet-23-24-pivot-show-data-as"></a>

<a id="sheet-23-24-pivot-show-data-as--sheet-23--sheet-24-透视值显示方式"></a>

## SHEET-23 / SHEET-24 透视值显示方式

日期：2026-11-26。状态：计算实现、领域字段与契约草稿已落盘，**未验收**。本记录覆盖普通透视表、独立透视图和关联透视图共用的 Show Values As 引擎；命令、Facade、字段面板和图表显示的跨模块验收由对应主任务补充。没有执行测试、类型检查、构建或浏览器验证。

<a id="sheet-23-24-pivot-show-data-as--来源与版本边界"></a>

### 来源与版本边界

- 固定 OSS：`E:\rust_test\univer`，v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。
- v1.6.0 [set-pivot-show-data-as.operation.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-ui/lib/types/commands/operations/set-pivot-show-data-as.operation.d.ts)：规则、参数模式、基准字段筛选和包含成员类型/标签/格式的基准项 DTO。
- v1.6.0 [sheets-pivot-ui/lib/es/index.js](../../.research.local/univer-1.6.0/packages/sheets-pivot-ui/lib/es/index.js)：`li` 数组明确列出下表 15 项；`di` 取配置中的行/列字段，对指定父项模式排除叶子字段；`hi` 校验字段和具体项/相邻项参数。该文件以片段读取，未执行发布包。
- v1.6.0 [PivotShowDataAsDialog.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-ui/lib/types/views/components/PivotShowDataAsDialog.d.ts)：真实规则通过异步确认回调写入报告。
- v1.6.0 [sheets-pivot-chart/types.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart/lib/types/types.d.ts)：字段设置包含 `showDataAs`；[f-pivot-chart.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart/lib/types/facade/f-pivot-chart.d.ts) 第 59–67 行给总计百分比 DTO 示例，第 242–259 行声明 `getShowDataAs/setShowDataAs/resetShowDataAs`，读取要求防御性快照。
- v1.6.0 [pivot-chart-field-view.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart-ui/lib/types/views/components/pivot-chart-field-view.d.ts)：透视图字段面板的对应入口来源；不以存在入口证明计算完成。
- 历史 [engine-pivot/package.json](../../.research.local/univer/packages/engine-pivot/package.json) 明确为 **1.5.2**；其 [interface.d.ts](../../.research.local/univer/packages/engine-pivot/lib/types/types/interface.d.ts) 定义 `IPivotTableShowDataAsInfo` 的 `type/baseFieldId/baseItem/baseItemType?`，其 [enum.d.ts](../../.research.local/univer/packages/engine-pivot/lib/types/types/enum.d.ts) 另外包含 `percentOfParentGrandTotal`，以及 item/previous/next。不能把这些历史数值枚举或额外模式当成固定 v1.6.0 枚举已核实的证据。
- 已在此前工作中读取 [Microsoft 官方值显示方式说明](https://support.microsoft.com/en-us/office/show-different-calculations-in-pivottable-value-fields-014d2777-baaf-480b-a32b-98431f48bfec)：提供百分比、指定项、父项、差值、累计、排名和指数的公开公式。此说明不能证明本地边缘政策或真实 XLSX/Office 运行结果。

不安装或依赖商业 SDK。固定版包装层可证明规则名称和可观察参数契约；缺少固定版私有计算内核时，用上述 Office 公开公式独立实现，保留全部 Pro 范围及未核实项。

<a id="sheet-23-24-pivot-show-data-as--固定-15-项与本地计算"></a>

### 固定 15 项与本地计算

以下是规则清点，包含 7 项无参数、5 项仅基准字段、1 项具体基准项、2 项具体或相邻基准项。不是按钮计数或通过率。

记 `C` 为当前值字段实例的原始聚合，`G` 为筛选后的报告总聚合，`R`、`T` 分别为保留当前行/列条件的原始聚合，`B` 为替换基准字段成员后的原始聚合，`P` 为父级范围聚合。所有分母都由原聚合器按同一汇总类型重新计算；平均值等非可加汇总不取可见单元格之和。

| 固定类型 | 参数 | 实际计算路径 |
| --- | --- | --- |
| `normal` | 无 | 原始 `C`；存储规则清除 |
| `percentOfGrandTotal` | 无 | `C / G` |
| `percentOfRowTotal` | 无 | `C / R` |
| `percentOfColumnTotal` | 无 | `C / T` |
| `percentOfParentRowTotal` | 无 | 删除当前有效行维度中的最深一层，保留列条件，`C / P` |
| `percentOfParentColumnTotal` | 无 | 删除当前有效列维度中的最深一层，保留行条件，`C / P` |
| `index` | 无 | `(C × G) / (R × T)` |
| `percentOfParent` | 非叶子行/列基准字段 | 保留该轴直到所选字段的前缀，移除其后代条件，保持另一轴，`C / P` |
| `percentOf` | 行/列基准字段、具体项 | 保留其他条件并替换基准成员，`C / B` |
| `differenceFrom` | 行/列基准字段、具体项或 previous/next | `C - B` |
| `percentDifferenceFrom` | 行/列基准字段、具体项或 previous/next | `(C - B) / B` |
| `runningTotal` | 行/列基准字段 | 当前显示成员顺序中，从首项到当前项的原始 peer 聚合之和 |
| `percentRunningTotal` | 行/列基准字段 | 当前累计 / 同范围全部 peer 原始聚合之和 |
| `rankAscending` | 行/列基准字段 | `1 +` 同范围中小于当前值的数值 peer 数量 |
| `rankDescending` | 行/列基准字段 | `1 +` 同范围中大于当前值的数值 peer 数量 |

历史兼容项单列：`percentOfParentGrandTotal` 无参数，本地同时去掉行、列各自最深的有效维度后计算百分比，标记 `compatibilityOnly: true`。历史类型只证明该名字存在，**该同时去维度语义尚未用固定版内部实现或 Office 样本核实，不计入 15 项对齐数**。

本地 DTO 使用上述语义字符串；不接受历史 numeric enum 值。无参数规则要求 `baseFieldId/baseItem` 都是空字符串且无 `baseItemType`；字段模式要求真实轴字段，禁止多余基准项；具体项模式要求非空键；相邻模式只适用于两种差值，要求空 `baseItem`。本地兼容 `baseItemType: 'item'` 并归一为默认具体项。固定包装层只接受其对应参数组合，本地不宣称二进制枚举兼容。

<a id="sheet-23-24-pivot-show-data-as--共享权威计算与身份"></a>

### 共享权威计算与身份

模块归属为 [完整工作台架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture) 的 `SHEET-23 / SHEET-24 → SHEET-22`。领域类型在 `domain/model.ts`；参数规则和聚合后变换在 `features/pivot/services/pivot-show-data-as.ts`；唯一来源读取、分组和汇总仍是 `pivot-engine.ts`。`pivot-chart-engine.ts` 只复用该引擎编排字段编辑、报告所有权和原子发布。

`buildPivotOutput` 按 value instance ID 与 scope 缓存原始聚合结果，再调用变换器。变换器只接收原引擎的 `aggregate(scope)` 和有序 `baseItems(fieldId, scope)`；不读取 source、不实现第二套聚合器。隐藏小计/总计不改变百分比分母，原 drill-down map 保留真实来源成员而非转换后的显示值。

目标 `fieldId` 与基准 `baseFieldId` 有不同的身份契约：

- 目标字段读写沿用既有 **canonical source ID 优先** 解析；一个来源有多个已配置实例时必须提供不歧义的 report-local ID。图表读写共用 `getPivotChartConfiguredField` 的解析器；未知/未配置读取返回 undefined，歧义读取拒绝，写侧未知仍拒绝。
- `baseFieldId` 按公开规则指向 **report-local 行/列实例**，精确 local ID 优先，唯一 canonical source ID 仅作 fallback；保存归一后的 local ID。否则另一轴 source ID 与已保存 local ID 碰撞时，刷新会错误改换基准。
- `getPivotShowDataAs` 返回规则拷贝。基准项查询取真实来源经现有手工/数值/日期分组后的成员；与读取 raw source 的 label-filter 查询分开。具体键发生真实 scalar 类型碰撞时拒绝，不静默选择某一种类型。

<a id="sheet-23-24-pivot-show-data-as--当前错误顺序与格式政策"></a>

### 当前错误、顺序与格式政策

累计、相邻比较和排名沿用现有行/列成员顺序，同轴祖先条件限制 peer 范围；其他 scope 条件继续保留。升降序标签排序会改变累计和相邻关系。排名使用 competition ties，例如 `1,1,3`。

差值的具体基准单元格为空；不存在相邻项、筛选后或当前上下文中缺少基准项返回 `#N/A`。不含所选基准成员的小计/总计不参与具体项比较或排名，返回空值。累计模式在没有基准成员的总计范围累计全部可用 peers，累计百分比的分母是同范围全部 peer 聚合之和。

分母为零返回 `#DIV/0!`；非有限操作数或计算溢出返回 `#NUM!`，包括有限原始数值相减的溢出。找不到当前有序成员时返回 `#REF!`。原始空值保持为空，非数值原始聚合值保持其 scalar；累计/排名当前仅选取数值 peers，非数值 peer 的 Office 对应政策仍待样本确认。参考项被后续过滤或来源刷新移除时保留规则和错误诊断，不自动恢复普通显示。

百分比默认格式为 `0.00%`，排名为 `0`，显式 authored format 优先；重置移除派生格式但保留显式格式。图表源传播、仅错误行/系列的保留及 invalid-value strategy 由主任务在现有图表投影链路处理，不能把数值计算草稿当作图表标签已验证。

上述边缘政策已实现并有草稿，但缺少真实 Office 样本。空字符串具体成员当前被参数校验拒绝；基准项 UI 的成员类型、格式化显示标签、过滤查询 DTO 与上游完整结构仍未全部对齐。不得把这些差异改写为最终范围缩减。

<a id="sheet-23-24-pivot-show-data-as--接口与编辑闭环"></a>

### 接口与编辑闭环

共享服务新增：

```ts
setPivotShowDataAs(workbook, pivot, fieldId, showDataAs: PivotShowDataAsInfo | null,
  mode: PivotRefreshMode = 'worksheet'): void
getPivotShowDataAs(pivot, fieldId): PivotShowDataAsInfo | undefined
getPivotShowDataAsBaseItems(workbook, pivot, fieldId): string[]
```

`setPivotFieldSetting` 扩展 `showDataAs?: PivotShowDataAsInfo | null`，先校验组合编辑中的规则与聚合参数，再更新聚合/格式/规则并按所选模式刷新。等价规则按 primitive 属性比较，DTO 键顺序、canonical 基准别名、显式 item 默认值和 normal/null reset 归一后不引入额外 revision。

图表服务扩展 `PivotChartFieldSetting.showDataAs` 与真实编辑 `{ type: 'setShowDataAs', fieldId, showDataAs }`，提供 `getPivotChartShowDataAsBaseItems` 和 `getPivotChartConfiguredField`。完整字段配置也能设置或重置每个 value instance 的规则。沿用 candidate staging，最终 owned 用 data-only、linked 用 worksheet，一次编辑刷新和增加 report revision 一次。deferred 只在既有批量编辑中使用；没有另存第二份派生矩阵。

存活规则的基准字段不能单独删除或移动到 filter/value；value 转标签清理其自身规则。完整 reset 或一次完整 config 可以同时清理依赖和移除基准。非法参数和 linked output conflict 在图表候选上拒绝，保留已发布报告、cells 和来源 mirrors。共享 worksheet setter 的事务性仍由现有内容命令边界负责。

主任务接入 `FPivotTable/FSheetPivotChart` 的 get/set/reset 和基准项查询、`set-pivot-show-data-as` 内容命令及字段设置 DTO；共同候选阶段处理 selection/cache fan-out、linked source/revision、权限、历史和 `PivotChartChanged`。本批不再次运行该扇出，也不编辑上述 Facade/Studio/Panel 文件；集成效果尚未执行验证。

<a id="sheet-23-24-pivot-show-data-as--文件草稿与未验收项"></a>

### 文件、草稿与未验收项

本批实际文件：

- [model.ts](../../packages/office-studio/src/domain/model.ts)：只修改 Pivot 规则类型与字段片段，保留其他在途模型改动。
- [pivot-show-data-as.ts](../../packages/office-studio/src/features/pivot/services/pivot-show-data-as.ts)：规则清点、参数归一、成员解析、格式和聚合后变换。
- [pivot-engine.ts](../../packages/office-studio/src/features/pivot/services/pivot-engine.ts)：共享 setter/query、scope 聚合、输出格式、原始下钻及依赖保护。
- [pivot-chart-engine.ts](../../packages/office-studio/src/features/pivot/services/pivot-chart-engine.ts)：owned/linked 编辑和共享目标解析。
- [pivot-show-data-as-fixture.js](../../packages/office-studio/tests/fixtures/pivot-show-data-as-fixture.js) 与 [pivot-show-data-as.contract.test.js](../../packages/office-studio/tests/pivot-show-data-as.contract.test.js)：独立真实 source 夹具和契约草稿。
- 本记录与 [上一批字段引擎记录](SHEET-24-pivot-charts.md#sheet-24-pivot-chart-engine) 的后续状态链接。

夹具用 Region→Product、Year→Quarter 两个层级，来源从非零列开始；grand=200、Q1=70、North/Q1=40、North/A 行汇总=30。第一个真实 cell 的六个基础结果分别为 `.05`、`1/3`、`1/7`、`1/4`、`1/3`、`20/21`，通过原始数据而非硬编码显示矩阵表达契约。

静态清点 **34 条 test/test.each 声明**，其中三组 each 含 16、3、15 项，展开为 **65 个草稿用例**（`34 - 3 + 16 + 3 + 15`）。内部循环和多次断言不另计为运行用例。涵盖固定 15 项与历史兼容、隐藏总计/层级小计、行列累计/差值、ties、零/负值/数值溢出、AVG 原始分母、多个 measure、格式/no-op、三种 mode、owned/linked、原始下钻、三类分组、ID/scalar 碰撞、过滤后基准失效、依赖拒绝、非法 DTO、冲突原子性和快照重开。

按照当前“先实现、后统一测试”要求，**未运行测试、类型检查、前端构建、Rust/Cargo/WASM、dev、浏览器、Office 文件样本、性能基准或 git diff --check**。静态读写和声明清点不是执行验证；不能称为测试通过或功能已验收。

仍需真实闭环：

1. 真实 Office 样本核实基准缺失/空白、errors、subtotal、同轴后代上下文、非可加累计、ties 和分母政策；历史额外模式单独核实。
2. `antdv-next` 字段面板/基准选择及菜单、API、快捷键、权限、内容历史、linked fan-out、图表格式和错误策略的集成/浏览器验证，覆盖主题、焦点与 IME；本批无 UI 改动，不能代替控件迁移验收。
3. parser/writer 原生 pivot/showDataAs OOXML、pivotCache/chart relationship 的保真读写和真实 Office 保存/重开；内部 JSON 快照草稿不能证明 XLSX 往返。
4. retained Rust/Worker/WASM 大数据路径和同数据集基准。当前继续使用同一 TypeScript 聚合器，没有新增 Worker 协议；后续遵守 [WASM 平台与内存契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract) 的协议版本、取消、预算、lease 和复制统计。本批没有性能实测，不能声称优化、零拷贝或达标。

SHEET-23 / SHEET-24 及所有 Pro 能力仍在完整交付范围，本批状态保持“未验收”。

---

<a id="sheet-23-24-pivot-values-position-ui"></a>

<a id="sheet-23-24-pivot-values-position-ui--sheet-23--sheet-24σvalues-位置与索引-ui"></a>

## SHEET-23 / SHEET-24：ΣValues 位置与索引 UI

记录日期：2026-11-26。状态：**生产接线和测试草稿已落盘，未验收**。

本批将共享 position/index 契约接入普通透视表面板、owned/linked 透视图面板及真实图表覆盖层。按用户要求先实现、最后统一验证；本轮没有运行测试、类型、构建、Rust/WASM、dev、浏览器、基准、Office 文件样本、计数脚本、`git diff --check` 或文档链接检查。下面的声明及场景数量为人工源码清点，不是通过数量。

<a id="sheet-23-24-pivot-values-position-ui--固定来源与入口分类"></a>

### 固定来源与入口分类

固定参考为 `E:/rust_test/univer` v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。Pro 公开发布文本只读自项目 `.research.local/univer-1.6.0/packages/`，没有安装或执行商业 SDK。

| 来源与符号 | 已读行为、实现差异及未核实项 |
| --- | --- |
| `engine-pivot/lib/types/types/enum.d.ts` 的 `PivotTableValuePositionEnum`，`types/json-types.d.ts` 的 `valuePosition/valueIndex` | None=-1、Column=1、Row=2；位置与索引独立保存。本地领域使用字符串，UI 读取共享 raw/effective 状态，不另存一套权威轴配置 |
| `sheets-pivot/lib/types/facade/f-pivot-table.d.ts` 第 593–613 行，`sheets-pivot-chart/lib/types/types.d.ts` 第 117–119 行与 `facade/f-pivot-chart.d.ts` 第 219–226 行 | 更新同时传 position/index；本地普通和图表 Facade 复用各自真实内容命令及 captured context。图表旧第二参数 context 继续兼容 |
| `sheets-pivot-chart-ui/lib/es/index.js` 的 `br(e,t)` | 多于一个 value 且所选 Row/Column 时，按 clamp 后 valueIndex 插入特殊字段。本地独立 union marker 只占 UI/layout slot，不注册 fake source field |
| 同一 UI ES 的 `Or` | 特殊字段使用 multipleValues 标题、不可当普通字段移除。本地提供行/列/None、上下移动和插入索引；None 隐藏 marker、保留全部 measures |
| 同一 UI ES 的 `Ar` 与 special ID `c` 拖动分支 | special marker 接受 destination.index，真实维度跨 marker 移动调整 index。本地维度仍保存纯 local position，草稿调整复用共享 gap helper |
| 同一 UI ES 的 `wr`；`sheets-pivot-ui/lib/es/index.js` 对应字段列表 | 四区及特殊字段是上下文工具。上游精确四区像素、键盘拖动及菜单动画尚未核实；本地延用现有四区装配、Ant 菜单和 HTML5 drag |

本批没有新增顶部 Ribbon 根入口。完整顶部及扩展清点仍见[固定 Sheets 来源清点](SHEET-RIBBON-SOURCE-INVENTORY-2026-11-21.md)与[透视图字段按钮清点](SHEET-24-pivot-charts.md#sheet-24-pivot-chart-field-buttons-ui)。以下只统计本独立上下文 UI 的入口种类，不能当作功能完成数；classic/grid 是同一集合的两种布局。

| 分类 | 数量口径、显隐与位置 |
| --- | --- |
| 常驻面板设置 | 普通表和图表各 2 个 Form/Select：方向、插入位置；方向各 3 项，索引为自动 + 当前轴合法 gap + 已有超界 raw 值 |
| 上下文字段 marker | 每个多 measure 且非 None 的报告 1 个 ΣValues，插在所选 row/column 轴的 effective gap；0/1 measure 或 None 时隐藏 |
| marker 菜单 | 3 个方向、上移/下移/自动各 1、索引 submenu 1；索引子项按当前轴动态生成。权限、busy、composition、边界决定禁用 |
| 图表覆盖层溢出 | marker 和真实字段共用所在区域布局 slot；溢出后仍可打开同一位置菜单，外层区域菜单保持打开 |
| 拖拽 | marker 只允许 row/column 目标；filter/value 非法 drop 不提交。真实字段与 marker 的 identity 分离 |

<a id="sheet-23-24-pivot-values-position-ui--模块事务与实际效果"></a>

### 模块、事务与实际效果

按[完整工作台架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture)，UI 投影属于 `features/pivot/services`，事件和临时会话属于 `views`；轴算法、校验、raw index 和 fallback 仍由[共享核心批](SHEET-23-24-pivot-values.md#sheet-23-24-pivot-values-position)负责。没有新增 Worker/WASM DTO、解析/写出逻辑或第二个权威透视引擎。

- `readPivotValuesUiState` 消费共享 getter/layout。省略或 -1 为自动末尾；非负 raw index 原样展示和保存，effective index 仅对当前轴 clamp。方向切换保留 raw index，避免将旧轴的 clamp 写回新轴。
- `PivotValuesPositionFields` 提供行、列、None 和索引 Select。None 时禁用索引，并提示汇总字段按列显示；不删除 measures。已有超界 raw 值有独立可读选项，用户仍可切回合法位置或自动末尾。
- `PivotValuesFieldCard` 使用独立 `kind:'values'` 和 `data-pivot-synthetic='values'`。真实源字段名称或 ID 为 Values 时仍是 authored 字段，不混同于 marker。
- 普通 `PivotTablePanel` 改主草稿；字段 toggle/remove/move/drop 与来源退役调用共享 gap helper。位置更改和现有字段、过滤、输出地址由一次 `sheet.command.configure-pivot-table` 提交，面板没有直接写报告。
- `PivotChartFieldsForm` 插入同一 marker，`PivotChartPanel` 的 setter 同步 top-level `valuePosition/valueIndex` aliases 与 options；两处冲突的外部草稿拒绝。其他 chart appearance options 继续走原路径。保存使用一次 `sheet.command.configure-pivot-chart`。
- 真实 `PivotChartFieldButtons` 的 direct/overflow 菜单和 drag 通过 `FSheetPivotChart.updateValuePosition(position,index,context)`，进入 `sheet.command.edit-pivot-chart-report` 的真实 `updateValuePosition` edit。普通独立 Facade 更新使用 `sheet.command.update-pivot-value-position`。
- 覆盖层 snapshot 单独返回 values 状态，不把 marker 合入 authored field IDs。`values:position`、`values:overflow:<area>` 和 `values:drag` 各自标识 session；普通 field/overflow 会话不能提交 Values。
- owner/user/source/history/host 校验、generation、publishing、自己提交后的 revision+1、旧 finally 和忙碌态沿用真实 controller。旧菜单关闭与 dragend 只清理自己的 anchor，不能取消新会话。关闭/成功仅向仍当前的 Canvas owner 恢复焦点；composition 期间拒绝内容和导航动作。

所有新增可替换控件使用 `antdv-next` 的 FormItem/Select、Dropdown/Button/Tooltip/Alert，继承工作台 ConfigProvider 与 theme token；wrapper 的原生 HTML5 drag 只承担编辑器内核的拖拽事件。内容继续 Canvas 绘制，没有新增原生输入控件。

单 measure 的旧本地 row 仍保留 Values header，但 UI marker 隐藏；这是保留的明确差异，未宣称完成上游单值迁移。None 的 column fallback、subtotal/collapse/grand-total、Show Values As、数字格式和输出 matrix 仍来自共享计算器。

<a id="sheet-23-24-pivot-values-position-ui--本批文件与未运行草稿"></a>

### 本批文件与未运行草稿

本批 **18 个文件**：10 个生产、3 个 fixture、2 个测试、1 个新证据及 2 个旧证据更新。旧批和共享核心批不重计。

| 文件 | 本批变化 |
| --- | --- |
| [pivot-values-position-ui.ts](../../packages/office-studio/src/features/pivot/services/pivot-values-position-ui.ts) | raw/effective UI 投影、索引选项、alias 同步、普通/图表草稿 gap adapter |
| [PivotValuesFieldCard.vue](../../packages/office-studio/src/features/pivot/views/PivotValuesFieldCard.vue) | 共享 marker、方向/移动/索引菜单、dense 与拖拽事件 |
| [PivotValuesPositionFields.vue](../../packages/office-studio/src/features/pivot/views/PivotValuesPositionFields.vue) | Ant 方向与索引表单 |
| [PivotTablePanel.vue](../../packages/office-studio/src/components/spreadsheet/PivotTablePanel.vue) | 普通主草稿 marker、gap、owner drag 与单次配置 |
| [PivotChartPanel.vue](../../packages/office-studio/src/components/spreadsheet/PivotChartPanel.vue) | options/公开 aliases 同步 |
| [PivotChartFieldsForm.vue](../../packages/office-studio/src/features/pivot/views/PivotChartFieldsForm.vue) | 图表四区 marker、表单和 captured draft drag |
| [pivot-chart-field-draft.ts](../../packages/office-studio/src/features/pivot/services/pivot-chart-field-draft.ts) | 字段增删/移动调用共享 gap adapter |
| [pivot-chart-field-button-state.ts](../../packages/office-studio/src/features/pivot/services/pivot-chart-field-button-state.ts) | values snapshot 与真实字段分离 |
| [use-pivot-chart-field-buttons.ts](../../packages/office-studio/src/features/pivot/views/use-pivot-chart-field-buttons.ts) | guarded Values 会话/命令/焦点 |
| [PivotChartFieldButtons.vue](../../packages/office-studio/src/features/pivot/views/PivotChartFieldButtons.vue) | direct/overflow marker、原生 drag、Ant 错误反馈 |
| [pivot-values-ui-fixture.js](../../packages/office-studio/tests/fixtures/pivot-values-ui-fixture.js) | 真实 sparse source 的双 measures、两行/两列维度配置 |
| [pivot-table-field-filter-workbench.html](../../packages/office-studio/tests/fixtures/pivot-table-field-filter-workbench.html) | 真 Ribbon→工作台→面板，valuesUi 配置/状态/编辑 gate |
| [pivot-chart-field-buttons-workbench.html](../../packages/office-studio/tests/fixtures/pivot-chart-field-buttons-workbench.html) | 真 ChartOverlay、values getter 与真实计算 matrix |
| [pivot-values-position-ui.contract.test.js](../../packages/office-studio/tests/pivot-values-position-ui.contract.test.js) | 20 条声明、85 个计划场景，未运行 |
| [pivot-values-position-ui.browser.test.js](../../packages/office-studio/tests/pivot-values-position-ui.browser.test.js) | 20 条声明、78 个计划场景，未运行 |
| 本文、[图表字段按钮旧证据](SHEET-24-pivot-charts.md#sheet-24-pivot-chart-field-buttons-ui)、[普通字段筛选旧证据](SHEET-23-pivot-fields.md#sheet-23-pivot-table-field-filter-ui) | 本独立批与旧批的进度链接；不增加旧批计数 |

合计 **40 条测试声明、163 个计划场景，全部未运行**。共享核心的 15/83 属于独立核心证据；前批图表字段按钮 62/178、普通字段筛选 59/175 仍为原批计数。

fixture 复用真实 `D3:H7` source（Region/Amount/Date/Segment/Score）与报告 A25，SUM/AVG 两种 Amount measures，Region/Date 两行维度、Segment/Score 两列维度。不是 fake Values field，也没有手挂第二套覆盖层。JSON 重开草稿只覆盖当前快照，不是 XLSX 验收。

合同草稿计划覆盖三方向×五种 raw index、0/1/2/3 measures、真实字段同名 identity、alias 冲突/非法 index、普通一次配置与 owned/linked 一次配置、None/no-op/raw99 重开、table/chart gap/来源退役、真实 snapshot/Facade/焦点、两 owners×四类 pending 变化、旧 finally、只读/不可读、composition/dispose。

浏览器草稿计划覆盖 classic/grid 普通面板两轴×四索引、None/raw99/原生拖拽/非法 drop/字段 gap，owned/linked 图表面板与真实 overlay 的单次内容命令、轴 matrix、single measure legacy、溢出菜单、保护/不可读、pending/旧 finally、明暗主题、Ant composition、Escape→Canvas 焦点和卸载。计划 msedge headless、1440×1200、禁用 navigator.gpu 使用 Canvas2D；不是已观测环境。

<a id="sheet-23-24-pivot-values-position-ui--未验收边界"></a>

### 未验收边界

真实 Ant Select/Dropdown/submenu、关闭动画、HTML5 drag、Escape、Windows IME 和焦点恢复未运行；fixture 的 Object.defineProperty 用户变化只用于最终 context guard 草稿，不能证明生产用户状态的响应式 UI。上游精确四区位置、原生 Office position/index 行为、完整 pivot cache/chart parts 与 XLSX 导出重开、两种渲染后端、真实大样本 Worker/Rust/WASM/取消/传输与内存仍待验收。

本批不声称性能优化、零拷贝或 Office 保真达标；继续遵守 [WASM 平台与内存契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)。Sheets / Docs 及全部 Pro 仍在完整交付范围，未验收项不改写为范围缩减。

---

<a id="sheet-23-24-pivot-values-position"></a>

<a id="sheet-23-24-pivot-values-position--sheet-23--sheet-24σvalues-的-position-与-index"></a>

## SHEET-23 / SHEET-24：ΣValues 的 position 与 index

记录日期：2026-11-26。状态：**核心实现和合同草稿已落盘，未验收**。

本批补齐值字段在行/列轴中的具体插入位置，普通报告与 owned 图表共用同一个透视计算器。按用户要求只做静态来源读取、编辑和草稿清点；未运行测试、类型检查、构建、Cargo/Rust/WASM、dev、服务、浏览器、性能基准或 `git diff --check`。不得将草稿数写成通过数。

<a id="sheet-23-24-pivot-values-position--固定来源"></a>

### 固定来源

固定 OSS 为 `E:/rust_test/univer` v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。Pro 发布文本位于项目 `.research.local/univer-1.6.0/packages/`，只查阅公开类型及 ES，没有安装或执行商业 SDK。

| 具体固定来源 | 可观察契约与本地差异 |
| --- | --- |
| `engine-pivot/lib/types/types/json-types.d.ts` 第 54–63 行 | snapshot 将 `valueIndex` 与 `valuePosition` 独立持久化，ΣValues 不成为原始字段。本地把它们放在 `PivotTableOptions` 中，实际值字段及 dimension local positions 保持原模型 |
| `engine-pivot/lib/types/types/enum.d.ts` 的 `PivotTableValuePositionEnum` | None=-1、Column=1、Row=2。本地领域使用 `none/column/row` 字符串，公开 API enum 适配由主任务负责 |
| `engine-pivot/lib/types/pivot/pivot-table.d.ts` 第 52–69 行 | `updateValuePosition(position,index)`、`getValueIndex()`、`getValuePosition()`；index=-1 表示特殊字段不存在/自动位置。本地 raw getter 保留该 sentinel，布局用当前轴末尾 |
| `sheets-pivot/lib/types/facade/f-pivot-table.d.ts` 第 593–613 行 | 公共更新接受位置与零基索引，示例以多 value 为前提。旧内部单参数调用仍以 index=-1 兼容 |
| `sheets-pivot-chart/lib/types/types.d.ts` 第 117–119 行、`facade/f-pivot-chart.d.ts` 第 219–226 行；对应 ES `type:'updateValuePosition',position:t.position,index:t.index` | owned/linked 编辑都传 position + index。图表 edit DTO、完整 fields config 与普通报告调用相同核心 |
| `engine-pivot/lib/es/index.js` 的 `updateValuePosition`、`prepareLayoutCtx`、`shouldMultipleNode`、`shouldMultipleTotal` 与行/列 header gap helpers | layout 中 index=-1 取末尾；多个 measures 且 None 时 fallback column；超长 index clamp 到轴 depth。本地保留 raw index，只在派生 layout clamp，不删 measures |
| `sheets-pivot/lib/es/plugin-VCBFwx6j.js` 的 `movePivotField`、`updateValuePosition` 分支 | 字段移动同步特殊 gap。本地保留 dimension 的纯 local position，插入 at-gap 放在 ΣValues 前，移除只扣其前面的字段；没有照搬上游 mutation 或内部位置实现 |

本批不新增顶部按钮，完整入口仍见[工作区来源清点](SHEET-RIBBON-SOURCE-INVENTORY-2026-11-21.md)和[透视图 UI 记录](SHEET-24-pivot-charts.md#sheet-24-pivot-chart-ui)。index helper、字段数或测试声明不能证明入口功能完成。

<a id="sheet-23-24-pivot-values-position--模块协议与实际行为"></a>

### 模块、协议与实际行为

按[完整工作台架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture)，领域 DTO 在 [model.ts](../../packages/office-studio/src/domain/model.ts)，新纯服务 [pivot-values-position.ts](../../packages/office-studio/src/features/pivot/services/pivot-values-position.ts) 负责 raw/effective position、gap 保持及 measure 轴投影，不访问 UI 或 DOM。

领域契约为 `PivotValuePosition = 'none' | 'row' | 'column'`，`PivotTableOptions.valueIndex?: number`。省略或 -1 是自动当前末尾，非负安全整数是明确索引；无效类型、非整数、无限值或小于 -1 拒绝。明确的超长索引可持久化，派生布局 clamp。

[pivot-engine.ts](../../packages/office-studio/src/features/pivot/services/pivot-engine.ts) 提供：

- `getPivotValuesPosition(report): { position, index }`：返回防御性配置 snapshot，省略 index 返回 -1。
- `setPivotValuesPosition(workbook, report, position, index = -1, mode = 'worksheet')`：普通/owned 调用相同 options setter；自动末尾规范化为省略 index，重复状态 no-op。
- 先投影真实 dimension scopes，再按指定 gap 将 measures 插在层级之间。矩阵行/列排序、Values header 的物理位置、dimension header 偏移及 repeat-label 判断同步变化。
- subtotal、collapsed 和 grand-total 的 source scope、measure local ID、Show Values As、数字格式与 drill-down map 继续来自原聚合器；未建立第二个权威计算器。
- 真实字段 add/move/remove 保留特殊 gap。自动末尾在轴变化后自然保持尾部，不冻结为旧数值。

[pivot-chart-engine.ts](../../packages/office-studio/src/features/pivot/services/pivot-chart-engine.ts) 的 `updateValuePosition` edit 新增可选 `index`，完整 `PivotChartFieldsConfig` 可含 top-level `valuePosition/valueIndex`，options 也允许相同字段；两处值不一致时拒绝。缺少这些字段的完整配置保持旧 position/index。linked 在 detached 候选完成输出冲突判断后才发布；owned 继续不虚构 worksheet generated cells。

[pivot-source-lifecycle.ts](../../packages/office-studio/src/features/pivot/services/pivot-source-lifecycle.ts) 在来源列退役及 shared cache 清理两条路径保留 gap。报告 clone/copy 保留 raw position/index；源字段被移除时 local identity 和剩余顺序继续权威，不让 ΣValues 冒充 canonical source。

[workbookNormalizer.ts](../../packages/office-studio/src/parser/workbookNormalizer.ts) 的普通报告 options normalization 保留 `none` 与非负 `valueIndex`。这仅补当前解析 DTO 边界，未增加 Rust writer 或原生 XLSX `dataPosition/dataOnRows` 写出。

API、Facade、Builder、命令、UI drag/menu 与 root barrel 接线由主任务和 UI 任务完成；本记录只证明上述核心代码已落盘，不将这些 exports 标为完整浏览器功能。没有新增 Worker DTO；后续 typed job 必须携带相同 position/index 和轴输出契约。

<a id="sheet-23-24-pivot-values-position--未运行草稿"></a>

### 未运行草稿

新 [pivot-values-position.contract.test.js](../../packages/office-studio/tests/pivot-values-position.contract.test.js) 静态清点 **15 条 test 声明、83 个计划用例，全部未运行**。复用 [pivot-axis-state-fixture.js](../../packages/office-studio/tests/fixtures/pivot-axis-state-fixture.js) 的 32 条真实 source records：行与列各 3 层、SUM/AVG 两种 local measure、普通 linked 与 owned、总金额 1000。预期合计直接由原始 records 的 scope 计算，未以渲染快照代替业务断言。

计划覆盖两种所有权 × 两条轴 × 四个位置的真实顺序/header/聚合，自动末尾/越界 clamp、None fallback、单 measure legacy、字段 gap 移动/增删、来源字段退役、完整配置/冲突、非法参数原子性、subtotal/grand-total/collapse/drill-down、linked output 扩展冲突、JSON 重开及 no-op。为新增合法 index，既有 [pivot-chart-engine.contract.test.js](../../packages/office-studio/tests/pivot-chart-engine.contract.test.js) 的非法参数草稿从 index=1 改为 index=-2；未运行该文件。

<a id="sheet-23-24-pivot-values-position--差异缺口与未验收"></a>

### 差异、缺口与未验收

1. 现有本地单 measure row renderer 仍显示 Values header，以保留旧内部调用兼容；固定上游只有多 measures 形成特殊 ΣValue 维度。UI 可按多值显示特殊字段，但单值最终交互仍需统一迁移及浏览器样本验收。本批明确保留差异，不宣称已完全对齐。
2. None 保留模型中的 absent 配置，渲染时按固定 engine fallback columns；这不是删除 measures。原生 Office 的相同状态和索引边界仍缺独立 XLSX 样本。
3. XLSX 原生 cache、report/owned parts、值位置、保存重开与 Office 续算写出未完成；JSON 草稿不等同于 Office 保真。
4. 当前轴计算仍在主线程 TypeScript，Worker/Rust/WASM、取消、TypedArray lease、复制次数/字节与大样本内存/帧时间没有测量。[WASM 平台与内存契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)仍适用，不声称零拷贝或性能达标。
5. 本批核心无新增可替换 UI 控件；UI 的 `antdv-next`、ConfigProvider、主题切换、焦点和 IME 与全部浏览器闭环尚未验收。

完整 Sheets / Docs / Pro 目标保留，上述缺口不是最终范围缩减。
