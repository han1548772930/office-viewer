# 透视字段、筛选、展开折叠与公开 API

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-23 / SHEET-24 轴展开折叠与类别层级](#sheet-23-24-pivot-axis-state)
- [SHEET-23 / SHEET-24：日期、标签、多类别与原始成员筛选](#sheet-23-24-pivot-filter-categories-and-typed-members)
- [SHEET-23 透视表配置、布局与明细工作表](#sheet-23-pivot-facade-layout-and-detail-2026-11-30)
- [SHEET-23 普通透视表字段筛选与条件 UI](#sheet-23-pivot-table-field-filter-ui)

<a id="sheet-23-24-pivot-axis-state"></a>

<a id="sheet-23-24-pivot-axis-state--sheet-23--sheet-24-轴展开折叠与类别层级"></a>

## SHEET-23 / SHEET-24 轴展开折叠与类别层级

日期：2026-11-26。状态：领域状态、共享计算、独立/关联报告编辑及契约草稿已落盘，**未验收**。本记录覆盖引擎；Facade、Studio、权限/历史、字段面板、图表投影与 Canvas 轴命中由对应主任务接入和记录，不以引擎草稿替代产品闭环。

<a id="sheet-23-24-pivot-axis-state--固定依据与历史缓存边界"></a>

### 固定依据与历史缓存边界

- 固定 OSS：`E:\rust_test\univer`，v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。
- v1.6.0 [sheets-pivot-chart/types.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart/lib/types/types.d.ts)：`setCollapse` 的 fieldId/collapse/item? 与 `setCategoryLevel` 的 fieldId。
- v1.6.0 [f-pivot-chart.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart/lib/types/facade/f-pivot-chart.d.ts)：`setCollapse` 限定 row hierarchy，`setCategoryLevel` 请求最深可见 row field；linked 图表共享报告折叠修改。
- v1.6.0 [pivot-chart.command.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart/lib/types/commands/commands/pivot-chart.command.d.ts)：字段/成员折叠、类别层级及 expand/collapse step 命令参数。
- v1.6.0 [sheets-pivot-chart/lib/es/index.js](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart/lib/es/index.js)：`W` 折叠命令检查 rowFields，linked 走语义 PivotTable 字段命令、owned 走同类型 report edit；`Ut` 请求 rowLevelFieldId；`Wt`/`qt` 定义 step 选择规则。只静态读取片段，未执行发布包。
- v1.6.0 [sheets-pivot-chart-ui/const.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart-ui/lib/types/const.d.ts) 和 [menu/schema.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart-ui/lib/types/menu/schema.d.ts)：axis context 与 `sheet.pivot-chart.expand-collapse` selector。
- v1.6.0 [sheets-pivot-chart-ui/lib/es/index.js](../../.research.local/univer-1.6.0/packages/sheets-pivot-chart-ui/lib/es/index.js)：`or` 的四个固定子项和 rowFields 动态层级，`Xn/Zn/Yn` 的当前成员命令，`_resolveCategoryTarget` 的原始成员身份与能力条件。
- v1.6.0 [set-pivot-collapse.command.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot/lib/types/commands/command/set-pivot-collapse.command.d.ts)、[set-pivot-collapse-by-field.command.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot/lib/types/commands/command/set-pivot-collapse-by-field.command.d.ts)：工作表单元格入口及不依赖输出单元格的 field/item 语义入口。
- v1.6.0 [sheets-pivot/const/type.d.ts](../../.research.local/univer-1.6.0/packages/sheets-pivot/lib/types/const/type.d.ts)：`ISetPivotCollapseMutation` 使用 boolean/member-map/undefined；`IGetPivotCollapseDataParams` 同时声明 tableFieldId/collapse/item 与整轴 rowLevelFieldId。
- 历史 [engine-pivot/package.json](../../.research.local/univer/packages/engine-pivot/package.json) 与 [pivot-chart/package.json](../../.research.local/univer/packages/pivot-chart/package.json) 均为 **1.5.2**。其 [pivot-table.d.ts](../../.research.local/univer/packages/engine-pivot/lib/types/pivot/pivot-table.d.ts)、[model.d.ts](../../.research.local/univer/packages/engine-pivot/lib/types/pivot/model.d.ts) 和 [engine-pivot/lib/es/index.js](../../.research.local/univer/packages/engine-pivot/lib/es/index.js) 提供 `setRowCollapseLevel`、collapseInfo 及从整字段折叠展开单个缓存成员的状态物化实现。不能将该历史内核当成固定 v1.6.0 内部计算已核实。

没有安装或依赖商业 SDK。固定包装层证明可观察入口、参数、状态和命令分流，不能证明私有聚合、Office 样本或真实浏览器输出已通过。

<a id="sheet-23-24-pivot-axis-state--入口分类清点与实际作用"></a>

### 入口分类清点与实际作用

本范围是 **4 个固定上下文子项 + 每个 row field 一个动态层级项**；另有 expand/collapse step 控制命令，单列而不加入四项计数。selector 在没有类别上下文选择时隐藏；当前成员只对可折叠的非叶 row field 提供目标。本批不新增顶部工作区，不修改主任务 Ribbon 分类数量。

| 固定子项 | 标签来源 | 命令与目标 | 上游禁用条件 |
| --- | --- | --- | --- |
| 展开当前成员 | `interaction.expand` | `sheet.command.expand-pivot-chart-category-item` → `set-pivot-chart-collapse`，fieldId + item，collapse=false | 当前成员未折叠 |
| 折叠当前成员 | `interaction.collapse` | `sheet.command.collapse-pivot-chart-category-item` → 同一字段命令，collapse=true | 当前成员已折叠 |
| 展开整个字段 | `interaction.expandField` | `sheet.command.set-pivot-chart-collapse`，不传 item，collapse=false | 非叶字段没有任何折叠状态 |
| 折叠整个字段 | `interaction.collapseField` | 同一字段命令，collapse=true | 叶子字段或已经整字段折叠 |

动态层级调用 `sheet.command.set-pivot-chart-category-level`，fieldId 遍历全部 rowFields，包含叶子。固定 ES 用目标/所选字段索引比较选择 `interaction.expandTo/collapseTo` 标签，禁用条件比较各非叶字段的 canExpand/canCollapse。计算语义由明确目标字段决定，不能根据标签词判断完成。

`sheet.command.step-pivot-chart-category-level` 的 expand 取从浅到深第一个含整字段或任意成员折叠的非叶 row field；collapse 取从深到浅最后一个尚未整字段折叠的非叶 field。没有可变更字段返回 false，不增加 revision。

本地 chart edit 对齐固定公开限制：`setCollapse` 只接受 row field；共享 Sheets 引擎支持 row/column，基准项查询和轴状态也能读取 column。这部分属于本地共享编辑器能力，尚不能据固定图表 Facade 声称公开列折叠 API 已对齐。

<a id="sheet-23-24-pivot-axis-state--持久化状态与真实输出"></a>

### 持久化状态与真实输出

模块归属为 [完整工作台架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture) 的 `SHEET-23 / SHEET-24 → SHEET-22`。`PivotTableModel.collapseInfo` 使用 report-local field ID → boolean 或 grouped member key → boolean map。类别深度通过同一状态推导，**没有第二个持久化 category depth 权威值**。

- 整字段 true 折叠该字段全部当前及后续成员；整字段展开清理其状态。
- 成员 map 只折叠指定 grouped key。相同 key 在多个祖先内出现时分别作用于各自 scope，与字段/成员 DTO 对应。
- 从整字段 true 展开单个成员时，物化现有来源分组成员，保留其他成员折叠；随后出现的新成员采用 map 的默认展开语义。此物化政策有 1.5.2 实现依据，仍待固定版运行/Office 样本核实。
- false 标记与默认展开等价，归一后不因字段/member 键顺序或显式展开标记增加内容 revision；已有展开表示可以保留而不产生一次假编辑。
- 祖先折叠保留后代折叠状态；展开祖先后，后代自己的规则继续生效。
- `setCategoryLevel` 展开目标之前的所有 row parents，折叠目标及更深的 parents；选择叶子会展开全部 row parents。column state 与 Values 方向保持原值。
- 混合成员状态允许不同分支具有不同深度。`PivotAxisState.categoryLevelIndex` 表示最浅的折叠边界，`mixed` 标记混合状态；不能将其当成所有行具有同一可见深度。

`projectPivotAxis` 只投影现有有序分组和父范围，不读取来源或实现聚合。折叠节点替换其后代，取真实父 scope 的原始汇总，标签保留原 scalar 且不追加 `Total`；其他展开分支保留叶子。显示小计时，展开的祖先小计仍可存在，折叠节点不会再生成一个相同 scope 的重复小计。

唯一来源读取、过滤、分组、汇总和 Show As 仍在原 `pivot-engine.ts`。折叠只是改变需要输出的 scope：每个 measure 使用其原 aggregation，Show As 在原聚合后变换，隐藏小计/总计不改变分母。当前 subtotal/rank/reference 的政策继续采用 [值显示方式证据](SHEET-23-24-pivot-values.md#sheet-23-24-pivot-show-data-as)，不以折叠绕过其未验收项。

实例：真实 source 有 32 条记录，Region→Product→Item 与 Year→Quarter→Channel 各三层，grand=1000。North 在 Q1/Retail 的四个叶值为 10、20、30、40。折叠 North 后输出一个 North=100 的父行，South 的四个叶行继续存在；展开 North 恢复其四个叶值。显示至 Product 输出 North/A=30、North/B=70、South/C=30、South/D=70。行 North 与列 Year 同时折叠时为 500；AVG 对同一原始范围为 31.25，而非相加已显示的平均值。

<a id="sheet-23-24-pivot-axis-state--输出元数据与跨模块协议"></a>

### 输出元数据与跨模块协议

`calculatePivotReport` 在原有矩阵、headerRows、numberFormats、drillDownMap 之外返回 `rowAxis/columnAxis`。矩阵维持完整已配置 row field 列与 column header 层数；折叠后的后代位置为空。元数据与矩阵在同一次计算中产生：

```ts
interface PivotAxisOutputEntry {
  index: number // output matrix 内含 header 的行/列索引；worksheet 坐标需加 anchor
  kind: 'detail' | 'collapsed' | 'subtotal' | 'grand-total'
  fieldId?: string // 最深可见的 report-local 字段
  level: number // 0-based；total/无维度为 -1
  labels: CellScalar[]
  fieldFilters: Record<string, CellScalar> // local IDs → 原 grouped scope
  fieldMembers: Record<string, CellScalar[]> // 原 source scalar 成员
  valueFieldId?: string // 值在行/列时对应其所在轴的真实 measure instance
}
```

worksheet render 成功后将同一元数据放在 `report.axisOutput`；空输出清空，输出冲突不会发布新 metadata。linked 图表可读取它及已生成矩阵，**无需再次聚合**。旧报告没有 metadata 时需由读取端选择同源 calculate fallback。data-only 清除 worksheet output metadata；owned 图表读取现有 calculate 的返回值，不另存第二份矩阵。

这是 JavaScript 报告的派生投影/命中缓存，不是 Rust retained buffer 或零拷贝声明。后续 Canvas 可用 matrix index、local ID、原 scope 与成员执行真实成员操作；实际命中和按钮本批未接入。

主任务图表归一化应保留 detail/collapsed，排除 subtotal/grand-total，并在 collapsed 节点后清除 descendant 的前值填充。不能继续仅用 `Total` 字符串判别，或将祖先/上一分支的子标签灌入折叠父行。本代理只提供协议，不修改 `chart-pivot-data.ts`。

<a id="sheet-23-24-pivot-axis-state--接口校验与生命周期"></a>

### 接口、校验与生命周期

共享引擎新增：

```ts
setPivotCollapse(workbook, pivot, fieldId, collapse: boolean, item?: string,
  mode: PivotRefreshMode = 'worksheet'): void
getPivotCollapse(pivot, fieldId, item?): boolean
getPivotCollapseItems(workbook, pivot, fieldId): string[]
getPivotAxisState(workbook, pivot, area: 'row' | 'column' = 'row'): PivotAxisState
setPivotCollapseInfo(workbook, pivot, info: PivotCollapseInfo | null, mode?): void
setPivotCategoryLevel(workbook, pivot, fieldId, mode?): void
stepPivotCategoryLevel(workbook, pivot, direction: 'expand' | 'collapse', mode?): boolean
```

chart 服务提供 `getPivotChartAxisState/getPivotChartCollapseItems`；edit 增加 `setCollapse/setCategoryLevel/stepCategoryLevel`，完整 fields config 增加 `collapseInfo?: PivotCollapseInfo | null`。候选报告统一比较内容状态并最终刷新一次；owned/data-only 与 linked/worksheet 使用同一聚合。deferred 只用于既有批量编辑，再由最终调用者统一刷新。

命令目标沿用 chart canonical source 优先解析和重复来源消歧，传给共享 setter 的 ID 已是明确 local ID；存储的 collapseInfo 键、scope 和 metadata 必须精确 local ID，不在刷新时重新解释成其他来源。字段/成员键包含 prototype-like 字符串时按 own entry 处理，避免原型属性改变成员状态或聚合 scope。

未知字段、非轴字段、leaf 折叠、未知/真实 scalar 类型碰撞的具体成员、非法 boolean/map/direction/mode 拒绝；非法 refresh mode 在修改状态之前校验。计算与读取会诊断存量未知/leaf/非法 map 配置，不能静默忽略配置。具体成员使用真实来源经现有 manual/number/date 分组后的键，与 raw label-filter query 分开。

生命周期政策：

- 来源过滤或暂时改名使成员不再可见时保留 dormant key，返回原成员后恢复折叠；当前输出仅对真实分组应用状态。
- 移除/移动字段后，清理被移除、移至 filter/value 或失去后代而成为 leaf 的状态。仍在另一轴具有后代的同一字段实例保留其状态；类别深度随存活 hierarchy 推导。
- 普通分组编辑若使当前可地址的折叠成员键消失或歧义，则在修改 grouping 之前拒绝。整字段 true 不依赖具体键，可随新分组继续折叠。
- 一次完整 config 可同时重映射 grouping 与 collapseInfo。未显式提供状态时仅保留来源身份相同且仍有后代的字段状态，再校验成员；显式 null 重置。旧 dormant key 在严格完整配置中仍可能要求用户重置/重映射，此行为待 Office 样本核实。
- 既有切片器、value-filter 和 Show As 字段依赖保护继续生效。本 helper 不再次运行 selection/cache fan-out，主任务共同 candidate/历史边界负责。

<a id="sheet-23-24-pivot-axis-state--文件与验证状态"></a>

### 文件与验证状态

本批文件：

- [model.ts](../../packages/office-studio/src/domain/model.ts)：仅 Pivot 状态和输出元数据片段。
- [pivot-axis-state.ts](../../packages/office-studio/src/features/pivot/services/pivot-axis-state.ts)：纯规则、状态归一、能力判断、有序轴投影和分组依赖检查。
- [pivot-engine.ts](../../packages/office-studio/src/features/pivot/services/pivot-engine.ts)：共享 setter/query、原聚合 scope、worksheet metadata、grouping guard 和资源退役。
- [pivot-chart-engine.ts](../../packages/office-studio/src/features/pivot/services/pivot-chart-engine.ts)：owned/linked edits、完整配置、语义 no-op 与候选提交。
- [pivot-axis-state-fixture.js](../../packages/office-studio/tests/fixtures/pivot-axis-state-fixture.js) 与 [pivot-axis-state.contract.test.js](../../packages/office-studio/tests/pivot-axis-state.contract.test.js)：两轴三层、非零 source column、独立/关联报告的真实数据草稿。
- 本证据文件；不编辑 API/Studio/Facade/index、Panel/field-draft、图表投影或顶层清单。

静态清点 **43 条 test/test.each 声明**。7 组 each 参数分别为 ownership 2、Values 方向 2、汇总 11、Show As/隐藏成员政策 13、类别深度 3、refresh strategy 3、非法 DTO 16；展开为 **86 个草稿用例**（`43 - 7 + 2 + 2 + 11 + 13 + 3 + 3 + 16`）。内部循环与多次断言不另计为运行用例或通过数。

草稿覆盖 field/member/nested collapse、整字段与物化成员的新来源差异、恢复展开、两轴三层、混合深度、两种 Values 方向、多 measure/汇总、Show As、隐藏/可见小计、metadata/scopes、sort/repeat labels、no-op/显式展开/step 边界、三种模式、linked revision、原始下钻、三类分组、重映射/退役、local/canonical/scalar/prototype 键、dormant source、非法存量、输出冲突回滚和内部快照重开。

按照当前“先实现、后统一测试”要求，**未运行测试、类型检查、前端构建、Rust/Cargo/WASM、dev、浏览器、Office 文件样本、性能基准或 git diff --check**。静态回读、声明清点和文档路径核对不是执行验证，不能称为测试通过或已验收。

仍需验收或实现：

1. 固定版/Office 真实样本核实混合深度、成员物化后新数据、空白/错误项、重复成员、grouping/移动生命周期及 subtotal/Show As 的边缘政策。
2. 主任务命令/Facade/权限/文档历史、linked fan-out、动态菜单、`antdv-next` UI 的主题/焦点/IME、真实 Canvas 轴按钮与语义 hit-target 的浏览器闭环。本批无 UI 改动，不能代替控件迁移验收。
3. 图表归一化消费 metadata、保留真实折叠父项、清除 descendant 填充及两种 Values 方向的集成/浏览器验证。
4. parser/writer 原生 OOXML collapse/showDetails、pivotCache 与 pivotChart relationship 的保真保存/重开；内部 JSON 草稿不能证明 XLSX/Office 往返。
5. 现有 Worker/Rust/WASM 大计算路径和同数据集性能/内存/取消基准。当前复用 TypeScript 聚合器，没有新增 Worker 协议；后续按 [WASM 平台与内存契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract) 接入版本、预算、取消、lease 和复制统计。本批没有性能实测，不能声称优化、零拷贝或达标。

全部 Pro 范围继续保留；本批实现不能作为 SHEET-23 / SHEET-24 完整交付完成证明。

---

<a id="sheet-23-24-pivot-filter-categories-and-typed-members"></a>

<a id="sheet-23-24-pivot-filter-categories-and-typed-members--sheet-23--sheet-24日期标签多类别与原始成员筛选"></a>

## SHEET-23 / SHEET-24：日期、标签、多类别与原始成员筛选

记录日期：2026-11-26。状态：**核心实现和合同草稿已落盘，未验收**。

本批对普通报告和 owned 图表使用同一个透视聚合器，补日期、caption 条件、多类别互斥和 typed raw 成员投影。按用户先实现、后统一验证的要求，只做静态读取与编辑；未运行测试、类型检查、构建、Cargo/Rust/WASM、dev、服务、浏览器、性能基准或 `git diff --check`。下列用例数是草稿展开数，没有通过数。

<a id="sheet-23-24-pivot-filter-categories-and-typed-members--固定来源与观察"></a>

### 固定来源与观察

固定 OSS：`E:/rust_test/univer`，v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。Pro 依据为项目 `.research.local/univer-1.6.0/packages/` 中公开发布的类型及 ES 文本；没有安装或执行商业 SDK。

| 具体来源 | 可观察契约及本地实现差异 |
| --- | --- |
| `engine-pivot/lib/types/date-filter.d.ts`、`types/enum.d.ts`；固定 ES 的 `S`、`setDateFilterInfo` | 8 个日期比较操作符，serial operands 与 `useWholeDay`。本地默认按精确 serial 比较，whole-day 使用 `floor`，不把 serial 60 改成其他日期；校验有限、有序 operands。未运行上游样本 |
| `engine-pivot/lib/types/record-filter.d.ts`；固定 ES 的 `se` | 14 个 caption 条件。使用大小写敏感、JavaScript ordinal 比较，通配符按字面文本处理；本地不借用表格原生条件的 locale collator |
| `engine-pivot/lib/types/pivot/pivot-table.d.ts`、`pivot/table-field.d.ts`；固定 ES 的 `fe/de`、`setOptions` | member、condition、value 按同一 canonical source 分类；date/caption 属于一个 condition 类别。显式关闭多类别且报告存在冲突时清整个报告，而完整快照缺少显式 flag 时保留原状态 |
| `sheets-pivot/lib/types/record-filter-bridge.d.ts`；固定 ES 的 `kr/Ar/jr/Mr` | checked/partial 显示状态与原始值筛选区分，包含 `getSlicerSelectionFromPivotManualFilter(... current, isAll)`。本地按真实 records 将 grouped/partial 投影到 typed raw selection，不把组名传播为原始成员 |
| `engine-pivot/lib/types/record-value.d.ts`、`record-filter.d.ts` | 原始成员区分类型。当前本地 authority 为 `CellScalar`，可区分 number/text、boolean/text、null/empty；日期及 error 的独立 typed cache 身份尚未补齐 |

本批没有新增顶部按钮。入口分类仍见[顶部来源清点](SHEET-RIBBON-SOURCE-INVENTORY-2026-11-21.md)与[透视图 UI 记录](SHEET-24-pivot-charts.md#sheet-24-pivot-chart-ui)，操作符数、helper 数或用例数不表示功能完成。

<a id="sheet-23-24-pivot-filter-categories-and-typed-members--模块及协议"></a>

### 模块及协议

按[完整工作台架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture)，领域 DTO 位于 [model.ts](../../packages/office-studio/src/domain/model.ts)，纯谓词位于 [pivot-filter-predicate.ts](../../packages/office-studio/src/features/pivot/services/pivot-filter-predicate.ts)，聚合、drill-down 与 worksheet materialization 继续使用 [pivot-engine.ts](../../packages/office-studio/src/features/pivot/services/pivot-engine.ts)。[pivot-chart-engine.ts](../../packages/office-studio/src/features/pivot/services/pivot-chart-engine.ts) 对 owned 完整字段配置应用相同的 options/filter 规范化；没有第二套公式或透视引擎。

- 日期 capability 使用真实来源值、number format、Excel 1900/1904 系统及 ISO 适配，不按字段名猜测。
- 默认 `allowMultipleFilters=false`：设置新类别清同来源其他类别；显式 true 保留交集。重复 report-local 实例使用 canonical source 身份判断。
- 日期 reset 只清日期条件；clear-all 清同来源所有实例的所有类别。显式 false 且任一来源已有多个类别时清整个报告；不同来源各自一个类别保持。
- date/caption/membership 谓词共用于聚合与 drill-down；value 筛选在已通过其他条件的 records 上按 scoped value aggregation 判断。
- `getPivotSourceRecordSelection(workbook, pivot, fieldId)` 返回防御性 `PivotRecordSelection | undefined`。直接 raw include/exclude 保留已删除但明确指定的值；grouped/partial 根据真实来源投影并保留类型。`getPivotSourceSelectedItems` 仅由该结果派生字符串 mirror。
- 完整 owned 配置缺少 `allowMultipleFilters` 时保留快照中的多类别，不把重开误作用户显式关闭。规范化条件的重复设置保持 no-op。

`PivotRecordSelection` 是 `{ mode: 'all' } | { mode: 'include' | 'exclude'; values: CellScalar[] }`。`include` 空列表过滤全部，`all` 与 `exclude` 空列表清 member filter。本批没有变更 Worker/WASM 或 Office writer 协议；API、命令、UI 投影由主任务接入，不以这些服务 exports 代替完整交付。

<a id="sheet-23-24-pivot-filter-categories-and-typed-members--未运行草稿"></a>

### 未运行草稿

[pivot-filter-fixture.js](../../packages/office-studio/tests/fixtures/pivot-filter-fixture.js) 使用真实稀疏数据范围：Data 行 2..9、列 3..7，7 条 records，总金额 280。样本包含同一天两种时间、1900/1904、无效日期、大小写不同的 North/north、number `1` 与 text `"1"`、boolean `true` 与 text `"true"`、null 与 empty string，另有 General numeric 字段 `Date count`。

[pivot-filter.contract.test.js](../../packages/office-studio/tests/pivot-filter.contract.test.js) 静态清点 **19 条 test 声明、86 个计划用例，全部未运行**：日期参数化为 2 个日期系统 × 2 种报告所有权 × 8 个操作符；caption 为 2 × 14；另含非法参数原子性、来源 capability、drill-down、canonical 重复实例、互斥/交集、日期专属 reset、全报告清理、grouped/partial、no-op 与 JSON 重开。

切片器跨报告的 typed fan-out、原生 Table 与命令历史草稿独立记录在[typed 切片器证据](SHEET-25-slicer-interaction.md#sheet-25-slicer-typed-members)，不重复计数。

<a id="sheet-23-24-pivot-filter-categories-and-typed-members--未完成与未核实"></a>

### 未完成与未核实

1. 日期/error 的独立 typed identity、上游完整 date filter UI、全部 Office 日期/错误样本尚未验收。当前 `CellScalar` 原始成员不能表示上游全部 RecordValue 类型。
2. 原生 XLSX pivot cache、filter parts、Office 保存重开和续算保真未补齐；本批 JSON 草稿不等同于 Office 文件验收。
3. 计算当前仍在主线程 TypeScript；Worker/Rust/WASM、任务取消、typed buffers、lease、复制字节及内存契约留待真实协议接线。按[WASM 平台与内存契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)验收前，不声称零拷贝或性能达标。
4. 没有运行浏览器、主题、焦点、IME、大样本或上游演示。本批核心没有新增 UI 控件；UI 侧 `antdv-next` 和 ConfigProvider 仍需统一验收。

所有缺口均为完整 Sheets / Docs / Pro 目标内的后续工作，不缩减最终范围。

---

<a id="sheet-23-pivot-facade-layout-and-detail-2026-11-30"></a>

<a id="sheet-23-pivot-facade-layout-and-detail-2026-11-30--sheet-23-透视表配置布局与明细工作表"></a>

## SHEET-23 透视表配置、布局与明细工作表

固定上游为 Univer v1.6.0，OSS 基线提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。核对 `@univerjs-pro/sheets-pivot` 发布构件的 `FPivotTable`、`FGenericPivotTable`、`FWorkbookSheetsPivotMixin` 及运行命令。声明锚点为缓存中的 `lib/types/facade/f-pivot-table.d.ts`、`f-generic-pivot-table.d.ts`、`f-univer.d.ts` 与 `engine-pivot/lib/types/types/json-types.d.ts`。固定制品用于核对可观察行为。[Facade 发布文件](https://cdn.jsdelivr.net/npm/@univerjs-pro/sheets-pivot@1.6.0/lib/es/facade.js)

- `FPivotTable` 读取独立配置 DTO、来源、目的位置、字段、值筛选及生成的单元格矩阵。更换来源按标题及同名列出现顺序重绑定报告实例。移动报告、设置字段配置、移动准确实例、重置及按工作表坐标折叠都执行透视内容命令、校验权限并记录工作簿历史。命令名称及上下文见 [透视命令](../../packages/office-studio/src/api/pivot-table-commands.ts)。
- `drillDownToSheet` 用工作表绝对坐标命中聚合单元格，按当前报告的源记录谓词生成普通明细工作表，保留日期及数字格式。创建与数据写入共用工作表插入计划和一次工作簿历史。现有同步 `drillDown` 查询继续提供报告相对坐标的行记录。[引擎](../../packages/office-studio/src/features/pivot/services/pivot-engine.ts)
- 紧凑形式使用单一行标签列和层级缩进，大纲形式在明细前排小计，表格形式用分开的标签列并将小计排在明细后。工作台选项接入现有 Ant Select 和字段配置按钮。本批顶部常驻、扩展、溢出及上下文根项增量均为 0，现有面板新增一个布局选项。XLSX 通过 `compact`／`outline` 与字段级 `x14:pivotField fillDownLabels` 保留布局和重复标签。[Ant 面板](../../packages/office-studio/src/components/spreadsheet/PivotTablePanel.vue) [发布规范](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.office2010.excel.pivotfield)
- `FOffice.generatePivotTable` 使用同一透视引擎创建独立报告。支持数组来源、重复值字段、数值或手工筛选、分组结果数组、字段类型、布局和清理。数据管理器扩展点接收项目的 `GenericPivotDataManager`，支持表头和数据投影及带类型的原始记录谓词。[通用透视表](../../packages/office-studio/src/features/pivot/services/generic-pivot-table.ts)
- `PositionType.New` 在新增工作表的事务内登记透视表及锚点。上一版矩阵保留最近实际输出，并按当前来源和目标权限读取。第五个 `Hidden` 区保有独立实例，可筛选实际记录且不占用可见轴。普通原生 XLSX 由透视扩展保留隐藏字段及其筛选项目，Native Excel 对该扩展的应用待查。[配置模型](../../packages/office-studio/src/features/pivot/services/pivot-table-configuration.ts)
- 独立透视图导出由现有 WASM 写出 Worker 生成专用 `veryHidden` 工作表。它承载透视表、原生缓存及图表使用的聚合投影，`c:pivotSource` 指向实际 PivotTable。导入验证图表作者记录、原生关系、工作表类型及锚点标记后恢复独立报表，回收无外部依赖的专用工作表。导出复用 Worker 已有 JSON 解包，新增投影时多一次实际 JSON 编码，沿既有指标上报。[导出投影](../../packages/office-studio/src/features/pivot/services/pivot-chart-native-export.ts) [原生图表写出](../../crates/office-writer/src/xlsx_chart.rs)
- 固定 `getResultByCalculate` 的行小计即使不显示仍结束该结果分段，显示总计选项作用于报表已产生的行。通用透视值格式应用于返回的结果矩阵。[固定构件](https://cdn.jsdelivr.net/npm/@univerjs-pro/engine-pivot@1.6.0/lib/types/types/layout-type.d.ts) [通用计算](../../packages/office-studio/src/features/pivot/services/generic-pivot-table.ts)
- XLSX 透视作者状态新增结构与来源校验，保存字段标识、排序、筛选、格式、分组、层级和总计配置。保持锚点的输出范围变化及纯缓存项重建仍可读取作者状态，原生布局变更按实际原生结构导入。导入依原生 location 绑定已存在的输出单元格，允许已重开的透视报告刷新、移动和清理，同时保护有重叠归属的区域。[作者配置校验](../../crates/office-io-common/src/pivot_report_author.rs) [导入单元格归属](../../packages/office-studio/src/parser/pivot-output-ownership.ts)
- 独立和关联透视图的常规序列投影保存公式引用实际报表单元格。关联图保留原 PivotTable 关系，专用辅助工作表由导入识别和回收。现有报表单元格的值变化有公式路径，成员增删改变序列范围时 Excel 的重新绑定行为仍待验证。[图表坐标投影](../../packages/office-studio/src/features/charts/chart-pivot-data.ts)

固定版的工作表下钻方法名和返回值为 `drillDown(row, col): Promise<boolean>`。项目保留同步调用者并另外提供上面的建表方法。通用透视逐单元格的本地化标签和稀疏数组形态仍有差异。直接调用 Rust XLSX 写出入口的用户若提供未准备的独立透视模型，目前收到 `CHART_NATIVE_OWNED_PIVOT_PROJECTION` 诊断。独立 Excel 打开、重存及验证刷新联动、全套原生透视字段状态和大数据性能均待验收。

测试草稿覆盖 11 条 Facade／通用引擎契约、2 条透视图的导出投影和导入证明、1 条浏览器布局／历史及 3 条 Rust 原生读写契约。运行测试数为 0，统一验收后更新功能状态。[Facade 草稿](../../packages/office-studio/tests/pivot-facade.contract.test.js) [透视图草稿](../../packages/office-studio/tests/pivot-chart-facade.contract.test.js) [浏览器草稿](../../packages/office-studio/tests/pivot-show-data-as-ui.browser.test.js) [原生草稿](../../crates/office-parser/src/pivot_sidecar.rs)

---

<a id="sheet-23-pivot-table-field-filter-ui"></a>

<a id="sheet-23-pivot-table-field-filter-ui--sheet-23-普通透视表字段筛选与条件-ui"></a>

## SHEET-23 普通透视表字段筛选与条件 UI

日期：2026-11-26。状态：生产接线、真实工作台 fixture 和测试草稿已落盘，**未验收**。本批替换普通 PivotTablePanel 的旧字符串 checklist，接入真实 grouped checked/partial、日期、标签条件、排序及 allowMultipleFilters 配置。声明数与计划场景数均不是通过数，不据此宣称功能已验收。

<a id="sheet-23-pivot-table-field-filter-ui--固定来源与入口清点"></a>

### 固定来源与入口清点

固定 OSS 为 `E:\rust_test\univer`，v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。Pro 来源为项目内同版本只读发布包，未安装或执行商业 SDK。

| 来源 | 可观察契约、本地对应与差异 |
| --- | --- |
| [sheets-pivot-ui ES](../../.research.local/univer-1.6.0/packages/sheets-pivot-ui/lib/es/index.js) 的 `Zo` | 字段会话、checkedItems/partialItems、all/clear、排序与日期入口；本地普通表使用真实报告字段 ID 和 FPivotTable catalog，复用图表已有成员草稿与条件 UI |
| 同文件 `Xo`、`Ko` | 8 日期条件，dateEqual 默认、useWholeDay=false、typed numeric serial；本地新条件日期留空，要求明确输入。上游转换不表示 day0/虚构 day60，本地对既有 day60 使用 Ant Input 桥保留 |
| 同文件 allowMultipleFilters/setOptions 路径 | 上游开关即时提交 options；本地主配置开关先保存在草稿，应用字段配置时一次 configure 提交。关闭多筛选在同一共享事务中清理多类别，无第二条 options 内容事务 |
| [共享谓词](../../packages/office-studio/src/features/pivot/services/pivot-filter-predicate.ts)、[公开适配](../../packages/office-studio/src/features/pivot/services/pivot-filter-api.ts) | 8 日期/14 caption 条件、类别协调、typed raw membership、1900/1904 语义来自共享内核，UI 没有另建谓词或数字代码映射 |

| 分类 | 可复查的本批入口与条件 |
| --- | --- |
| 常驻 Ribbon/Pro 根 | 新增 0，沿用数据 Tab 的数据透视表入口与既有表选择 |
| 字段上下文根 | 筛选字段、值筛选、分组 3 项；字段必须来自相同真实 source/local identity。成员筛选允许只读浏览，内容工具要求编辑权限 |
| 成员与条件 | 成员模式；日期 capability 根 1、标签条件根 1，返回成员入口只在条件模式显示；真实类型决定日期显隐，重命名为 Date 不产生日期能力 |
| 排序 | row/column 的升序、降序、清除排序 3 项；filter 区不显示排序，value 字段不进入成员弹层 |
| 内容与会话动作 | 确认、清除 2 个内容动作，取消/关闭 2 个会话动作，读取失败时重试 1 个；成员 clear 清所有类别，条件 clear 只清自身类别 |
| 主配置 | allowMultipleFilters Ant Switch 1 个；与已有 source/target/fields/options 一次 configure 提交，弹层期间禁止修改主配置 |
| 动态辅助输入 | 搜索、全选各 1；catalog 80 项分页。每种条件 1 个 Select、1 或 2 个 operand，日期另有 whole-day Checkbox；动态成员数不算功能数量 |
| 既有工具保护 | 值筛选、数值/日期/manual 分组继续使用真实 Facade；新增 owner/context/generation、主题和 IME 保护，不把旧工具重复计为新引擎能力 |

归属为 [完整工作台架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture) 的 SHEET-23 → SHEET-22。Vue/antdv-next 管理临时配置、弹层与输入；成员 catalog、过滤、分组、重算、输出和内容历史消费共享模型与命令。内容仍由 Canvas 绘制。

<a id="sheet-23-pivot-table-field-filter-ui--实际接线与边界"></a>

### 实际接线与边界

| 行为 | 本批生产行为 |
| --- | --- |
| 字段身份与草稿 | 比较报告 ID、source sheet/range、字段 ID/sourceColumn/area，不按显示名称猜来源；未提交的 target、displayName、unused fields 与 options 可保留。完整 signature 阻止旧异步会话覆盖新草稿 |
| grouped/partial | await getFieldItems 后同步读取 getManualFilterItemState；partial-only 可确认，原 raw numeric/text/date membership 保留。显式勾选 partial 才选中整个显示组 |
| manual/all/clear | 真实 `sheet.command.set-pivot-filter`；all 覆盖搜索和分页隐藏项，仅清 member 类别；clearFilters 清 manual/record/date/caption/value 类别。全空拒绝，无 UI 直写 report/output cells |
| 日期/caption | 真实 `sheet.command.set-pivot-date-filter`、`sheet.command.set-pivot-label-condition-filter`；capability 包含 date1904，fractional serial 与 whole-day 原样提交；缺失或倒序日期拒绝 |
| sort | 真实 `sheet.command.set-pivot-label-sort`；成功后只将已提交 sort 合入现有主草稿，不重载来源/位置/字段/选项 |
| allowMultipleFilters | `sheet.command.configure-pivot-table` 的共享 setPivotOptions deferred 路径协调类别；true 保留求交集，关闭时在一次 configure 中清多类别，重复 false 配置无新增历史 |
| 其他字段工具 | value/number/date/manual grouping 使用 FPivotTable 内容 setters，透传 expected revision/history/user 与 hostSheetId；成功刷新 owner，保留主草稿 |
| 历史与关联图 | 内容命令复用文档隔离历史与关联 chart 重算。fixture 草稿断言一次内容提交、撤销/重做和 JSON save/reopen；未以 JSON 重开代替 Office 文件验收 |
| 权限/异步 | owner 捕获 workbook/host/user/revision/history generation；晚到成员不能替换新 catalog，旧 finally 不能清新 loading/busy；内容命令最后再校验 context。自己的单次提交允许 revision+1 |
| IME/焦点 | composition 期间保留 Ant 输入并阻止内容、导航、关闭；过期输入结束后使会话失效。Escape 尊重 child defaultPrevented/isComposing/229；取消/成功仅向仍当前的字段菜单按钮恢复焦点 |

涉及 UI 均为 `antdv-next` 的 Modal、Form/FormItem、Input、InputNumber、Select、DatePicker、Checkbox、Switch、Button、Pagination、Dropdown 与 Alert，继承统一 ConfigProvider/theme token。保留既有 Excel day60 的最小 Ant Input 日历桥；正常 DatePicker 不能创建新的虚构 day60。真实 DatePicker fill+Tab、弹层 Escape、Modal 关闭动画后的焦点与原生 Windows IME 尚待运行。

共享组件新增可选接口：Popup 的 subjectLabel/testId/showSort/showClearSort/showManagement，ConditionEditor 的 subjectLabel；默认图表文案和管理入口保留。FieldTools 新增 stale/readable/editable/supportsDateGrouping 及 composition-start/end，限制旧上下文动作，日期能力来自真实 catalog。无新 Worker/WASM 协议、无性能优化声明；仍按 [WASM 平台与内存契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract) 验收。

<a id="sheet-23-pivot-table-field-filter-ui--本批文件与测试草稿"></a>

### 本批文件与测试草稿

本批 **10 个文件**：6 个生产、1 个新 HTML fixture、2 个测试草稿及本证据。复用既有数据 mjs fixture，不重复计数；不将主任务的 Facade/API、panel-state、domain、engine、Overlay、chart 投影或顶层清单计入本批。

| 文件 | 职责 |
| --- | --- |
| [pivot-table-field-filter-state.ts](../../packages/office-studio/src/features/pivot/services/pivot-table-field-filter-state.ts) | snapshot/权限、真实 source/local identity、signature、typed Facade action、multiple 草稿和 sort 合并 |
| [use-pivot-table-field-filter.ts](../../packages/office-studio/src/features/pivot/views/use-pivot-table-field-filter.ts) | 会话、异步读取/提交、事件/history 失效、旧 finally、IME/焦点 |
| [PivotTablePanel.vue](../../packages/office-studio/src/components/spreadsheet/PivotTablePanel.vue) | 普通表生产接线、multiple Switch、主草稿保留、真实工具 context、删除旧 checklist 样式 |
| [PivotChartFieldFilterPopup.vue](../../packages/office-studio/src/features/pivot/views/PivotChartFieldFilterPopup.vue) | 普通/图表共享的完整成员、条件、分页与排序表单，可配置文案/管理显隐 |
| [PivotChartFieldConditionEditor.vue](../../packages/office-studio/src/features/pivot/views/PivotChartFieldConditionEditor.vue) | 普通表条件 aria、Ant calendar/caption/day60 输入 |
| [PivotFieldToolsDialog.vue](../../packages/office-studio/src/features/pivot/views/PivotFieldToolsDialog.vue) | 已触及工具的主题、readonly/stale/IME 和真实日期能力保护 |
| [工作台 fixture](../../packages/office-studio/tests/fixtures/pivot-table-field-filter-workbench.html) | 真 Ribbon → ExcelWorkbench → PivotTablePanel；未手工重复挂 Panel，gates 释放后调原 Facade |
| [合同草稿](../../packages/office-studio/tests/pivot-table-field-filter-ui.contract.test.js) | 真实模型/算法/Facade/controller 草稿 |
| [浏览器草稿](../../packages/office-studio/tests/pivot-table-field-filter-ui.browser.test.js) | 真工作台、Ant/Canvas、命令/history、草稿/权限/异步/主题/合成 IME/焦点 |
| 本证据 | 来源、入口分类、实际行为、计数、差异与未验收 |

人工源码清点，未运行计数脚本；内部断言循环不增加场景。

| 草稿 | test/test.each 声明 | 参数展开后计划场景 | 状态 |
| --- | ---: | ---: | --- |
| 合同 | 28 | 87 | 未运行 |
| 浏览器 | 31 | 88 | 未运行 |
| 合计 | 59 | 175 | 全未运行 |

合同含真实身份/来源变动、6 类 signature、2 partial 来源、manual/clear、8 日期/14 caption、2 epoch/day60、3 无效条件、3 sort、2 可读/2 不可读保护、multiple bool/单 configure/no-op、4 owner 的晚到读取、4 提交类型 × 4 owner、旧 finally、readonly/IME/focus/dispose。浏览器含 classic/grid、主草稿保留、partial/真实分组/value filter、multiple/category clear/no-op、相同条件/epoch/day60、130 成员分页、4 owner 读取/4 类型提交/2 工具提交、主题/合成 IME/焦点/Escape/dispose。

样本为 source D3:H7、primary A25，4 条记录总100，North40/South60。typed partial numeric1 保留10，明确勾整组后30；year2026 partial 保留10，明确整组后100。130 成员总8515，取消 Region129 后8385。whole-day 草稿修改 F4/F5 两条数据记录，保留 F3 表头；本次同步修正前批图表浏览器草稿的相同地址错误，前批声明数不变，不将其重复计入本批。

本轮**未运行测试、类型、前端构建、Rust/WASM、dev、浏览器、基准、Office 文件样本、git diff --check 或文档链接检查**。浏览器草稿计划 msedge headless、1440×1200，并禁用 navigator.gpu 使用 Canvas2D；不是已观测环境。Object.defineProperty 用户切换仅验证最终 context guard 的草稿，不证明生产用户状态的响应式 UI。源码回读不等于运行验证。

继续未验收：真实 DatePicker/关闭动画焦点/Windows IME、生产用户切换 UI、WebGPU/Canvas2D 两后端、Office pivot cache/chart 保真往返、大样本性能/Worker/WASM/内存。ΣValues 位置与 index 已在[独立 UI 批](SHEET-23-24-pivot-values.md#sheet-23-24-pivot-values-position-ui)接线、未验收；不重计本字段筛选批或图表字段按钮62/178、前批创建43/70、Show As UI55/165、共享 Show As34/65、Facade13/24或配对 UI28/65。Sheets/Docs 及全部 Pro 仍在完整交付范围，未验收不改写为范围缩减。
