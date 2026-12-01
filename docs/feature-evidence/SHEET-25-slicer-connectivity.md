# 切片器连接、缓存选项与资源生命周期

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-25：共享切片器 cache options](#sheet-25-slicer-cache-options)
- [SHEET-25：共享切片器连接生命周期与快照保留](#sheet-25-slicer-connections-lifecycle)
- [SHEET-25 切片器报表连接与上下文入口](#sheet-25-slicer-connections-ui)
- [SHEET-25：共享切片器多目标连接](#sheet-25-slicer-connections)

<a id="sheet-25-slicer-cache-options"></a>

<a id="sheet-25-slicer-cache-options--sheet-25共享切片器-cache-options"></a>

## SHEET-25：共享切片器 cache options

记录日期：2026-11-26。状态：**核心、命令合同草稿和证据已落盘，未验收**。

本批补 `sortOrder/customListSort/crossFilter/hideItemsWithNoData`，选项由共享 cache 持久化，成员排序与可用性显示复用真实 raw source/query 契约。按用户要求只做静态读取与编辑；未运行测试、类型检查、构建、Cargo/Rust/WASM、dev、服务、浏览器、性能基准或 `git diff --check`。下文声明和计划用例均未运行，没有通过数。

<a id="sheet-25-slicer-cache-options--固定公开来源"></a>

### 固定公开来源

固定 OSS：`E:/rust_test/univer` v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。公开发布包均为 1.6.0 的静态研究资料，没有安装或执行商业 SDK。

| 精确研究文件 | 可观察契约及实现差异 |
| --- | --- |
| `.research.local/univer-1.6.0/slicer/lib/types/definition.d.ts` 第 23–30、46–75 行 | ascending/descending；crossFilter 为 none、showItemsWithDataAtTop、showItemsWithNoData；cache 可选 customListSort，hideItemsWithNoData 属共享 cache。本地统一放入 `SlicerCacheModel.options`，不复刻 data/tableSlicerCache 内部对象层级 |
| `.research.local/univer-1.6.0/packages/sheets-slicer/lib/types/types.d.ts` 的 `SheetSlicerCacheOptions`、PatchCacheOptions intent | 四项通过共享 patch 更新，locked source、selection、connections 保留。本地采用同一 presence-aware 命令参数 |
| `.research.local/univer-1.6.0/packages/sheets-slicer/lib/types/facade/f-slicer.d.ts` 第 453–477 行 | `getCacheOptions()` 返回防御性作者状态；`setCacheOptions(patch)` 在执行时 patch，own undefined 清可选值，影响所有 cache views |
| `.research.local/univer-1.6.0/sheets-slicer/lib/es/plugin-Bf1aigaL.js` 的 PatchCacheOptions 分支 | 只允许四个 keys，按 presence patch；不覆盖来源、筛选或连接。本地核心只修改作者 options 和 cache/shared view revisions |
| 同 ES 的 `_comparator`、`_calendar` | 排序类型次序 blank/number/date/string/boolean/error，数值按数值；仅 customListSort===true 生成 locale 长/短月份和星期列表。月份排在星期前，未知项随后。本地普通文本使用 Intl.Collator numeric/base；固定 `createPivotSortCompare` 的全部 locale flags 没有单独运行核实，列为差异/未核实 |
| 同 ES 的 `_getAvailability`、`_availableKeys` | none 不应用 availability，hasData 为 true；缺省 crossFilter 仍计算 availability，不置顶；AtTop 置顶有数据项；hide 按可用项过滤。Table 忽略自身列 filter，Pivot 对所有连接报告的可用 records 取 union；零连接为 all |
| `.research.local/univer-1.6.0/slicer/lib/types/member-index.d.ts`、对应 ES `getWindow` | 先整体排序、availability hide/稳定分区，再 bounded slice；total 为投影后的真实总数。hide 优先于 dataAtTop，不改作者 selection |

本批没有新增顶部入口；分类仍见[顶部来源清点](SHEET-RIBBON-SOURCE-INVENTORY-2026-11-21.md)、[切片器连接 UI 记录](SHEET-25-slicer-connectivity.md#sheet-25-slicer-connections-ui)与[时间线记录](SHEET-25-slicer-interaction.md#sheet-25-slicer-timeline-affine)。四个选项或合同数不作为功能完成证明。

<a id="sheet-25-slicer-cache-options--模块与实际核心"></a>

### 模块与实际核心

按[完整工作台架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture)，[model.ts](../../packages/office-studio/src/domain/model.ts) 新增 `SlicerCacheSortOrder`、`SlicerCacheCrossFilter`、`SheetSlicerCacheOptions` 与 `SlicerCacheModel.options`。作者值保持可选，不把派生默认值写回作者状态。

新 [slicer-cache-options.ts](../../packages/office-studio/src/features/slicer/slicer-cache-options.ts) 提供：

- `normalizeSlicerCacheOptionsPatch`：只允许四项，拒绝非法 enum、null、非 boolean 和未知/locked keys。own undefined 保留在 patch 中，执行时删除可选作者字段。
- `readSlicerCacheOptions`：返回防御性 authored snapshot；Timeline 明确拒绝此 Slicer 排序契约。
- `patchSlicerCacheOptions`：true 表示改变，false 表示内容 no-op。只修改 cache options 及该 cache 的每个 view revision，保留 source、raw selection、native filter、连接、报告、图表和位置。最后一项清除后移除可选 options 对象。
- `effectiveSlicerCacheOptions`：升序、customListSort=false、crossFilter=showItemsWithNoData、hide=false 为派生默认；显式 false 仍是作者状态，可撤销和持久化。
- `createSlicerMemberComparator`：typed kind 与数值排序，显式 customListSort 使用 locale 月份/星期 long/short。等 rank 使用稳定 source 顺序。
- `applySlicerCacheItemOptions`：对完整 `{ key, value: RecordValue, hasData }` 列表生成防御性投影，整体排序，然后 hide 或 AtTop 稳定分区。none 将显示 hasData 置 true，忽略 hide；投影不改原列表或 retained selection。

主任务在现有 [slicer-member-query.ts](../../packages/office-studio/src/features/slicer/slicer-member-query.ts) 接入完整投影后才 total/slice；availability 继续使用原 [sort-filter-engine.ts](../../packages/office-studio/src/features/sheet-sort-filter/sort-filter-engine.ts) own-column exclusion 和 [pivot-engine.ts](../../packages/office-studio/src/features/pivot/services/pivot-engine.ts) source row predicates。没有新增第二套 filter authority。

Facade、command、normalizer、Canvas legacy/display items 与 root exports 接线由主任务负责。本记录仅证明核心与草稿已落盘；公开 API、history、取消及 Canvas 最终行为仍待统一验收。更新 cache options 的事务必须在原文档内容历史中完成，Before 取消不能发布部分 cache/view revisions。

<a id="sheet-25-slicer-cache-options--未运行草稿与来源样本"></a>

### 未运行草稿与来源样本

[slicer-cache-options.contract.test.js](../../packages/office-studio/tests/slicer-cache-options.contract.test.js) 静态清点 **14 条 test 声明、48 个计划用例**。复用[真实筛选样本](../../packages/office-studio/tests/fixtures/pivot-filter-fixture.js)，typed raw 成员含 number/text、boolean/text、blank/empty，普通/owned 多报告及 shared views，Table 原生 filter 使用同一数据。

模型/查询草稿覆盖共享 revision、防御性作者 snapshot、explicit default/own undefined/no-op、非法 patch 原子性、typed kind 排序、calendar aliases、6 种 crossFilter/hide 组合、12 种真实 Pivot/Table availability 与 bounded slicing、own selection 排除、JSON 重开、零连接、不同 canonical cache 隔离、Timeline 拒绝与投影防御性。North 上下文样本的三个有数据 raw 值为 numeric `1`、empty string 和 text `"1"`；typed member 自身选择不使其余可用成员消失。

[slicer-cache-options-facade.contract.test.js](../../packages/office-studio/tests/slicer-cache-options-facade.contract.test.js) 静态清点 **5 条声明、14 个计划用例**：普通 Pivot/Table 的 author/clear/mixed 取消全部 cache/view revisions 与通知；接受后单次 history、所有 shared views 通知、报告/native filter 保留、no-op、undo/redo/save/reopen；own undefined 参数 presence；取消 options edit 不失效在途 typed window；Before listener 抛错不发布内容。

本批合计 **19 条声明、62 个计划用例，全部未运行**。不与前批 typed selection 或 Values position 合同重复计数。测试尚未执行，不能以这些计划证明功能通过或浏览器可用。

后续[显示设置与 cache options UI 批](SHEET-25-slicer-interaction.md#sheet-25-slicer-settings-ui)已接真实四项 getter/setter、Ant Select、共享成员投影与实际 owner 提交边界，新增草稿单列 **40 条声明 / 107 个计划场景，全未运行**。不重计本核心批 19/62，也不据此改为已验收。

<a id="sheet-25-slicer-cache-options--未核实与剩余缺口"></a>

### 未核实与剩余缺口

1. 固定上游 `createPivotSortCompare` 的全部 locale 行为、locale 切换与中文/其他语言日历名单需要运行核实；当前文本排序 flags 属本地明确实现选择。没有宣称全部 Office 自定义列表管理已经交付。
2. 原生 Table color/manual criteria、无数据/隐藏表头、独立 XLSX、Office 原生 cache/slicer parts 与 options 保存重开尚未验收。现有 native predicate 不支持的 kind 不能伪装为数据全部可用。
3. 选项菜单已在后续 UI 批接真实 setter；Canvas 的 sorted/hidden/hasData 最终投影、`antdv-next`、ConfigProvider 主题、焦点和 IME 尚需浏览器验证；本核心批没有新增可替换控件。
4. 本记录最初批次的 source/member list 与排序位于主线程 TypeScript。后续[成员 Worker/Rust/WASM 批](SHEET-25-slicer-interaction.md#sheet-25-slicer-member-worker)已落盘正式 typed window、本地 Canvas caption fold/tri-state 和 typed Date metadata 的真实计算路径，取消、leases、copy/transfer 与基准草稿单列；全部未运行、未验收。availability/selection 谓词准备仍有主线程边界，Canvas controller/renderer 接线由 Root 负责，完成状态以 Root 证据为准。[WASM 平台与内存契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)仍适用，没有真实性能/峰值内存结果，不声称优化、零拷贝或达标。
5. 公开 API 普通业务拒绝/权限、在途查询 source invalidation、observer 重入等其他统一合同仍由主任务维护；本批取消草稿不表示这些场景已全部验收。

所有剩余事项继续属于完整 Sheets / Docs / Pro 范围。

---

<a id="sheet-25-slicer-connections-lifecycle"></a>

<a id="sheet-25-slicer-connections-lifecycle--sheet-25共享切片器连接生命周期与快照保留"></a>

## SHEET-25：共享切片器连接生命周期与快照保留

记录日期：2026-11-26。状态：**实现和契约草稿已落盘，未验收**。

本批负责共享来源/控件缓存穿过输入归一化、视图适配、剪贴板、工作表复制/删除/改名和结构编辑时的资源生命周期。连接命令、筛选计算、Facade 和连接 UI 由主任务及 UI 任务衔接。本记录不表示整个 Sheets、Docs、SHEET-25 或 Pro 范围已经完成。

遵循用户“先实现，后统一测试”：仅静态读取与编辑，**未执行测试、类型检查、构建、Cargo/Rust/WASM、dev、服务、浏览器、性能基准或 `git diff --check`**。下列契约草稿尚未运行，内部模型快照重开也没有经过独立 Office 文件验收。

<a id="sheet-25-slicer-connections-lifecycle--固定来源与可观察契约"></a>

### 固定来源与可观察契约

OSS 基线：`E:/rust_test/univer`，v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。Pro 类型基线：项目内 `.research.local/univer-1.6.0/packages/sheets-slicer/lib/types/`，只静态查阅，没有安装或执行商业 SDK。

| 具体来源 | 查阅结果、实现差异及未核实项 |
| --- | --- |
| `types.d.ts` 的 `SheetSlicerSourceSpec`、`ISheetSlicerConnections` | 透视来源具有 `pivotCacheId/sourceFieldId`，报告集合同时容纳 `pivotTables` 和 `ownedPivotCharts`。本项目使用同样的稳定来源身份及分类型引用；本地 JSON 模型合并 slicer/timeline 控件集合，未复刻私有资源格式 |
| `facade/f-slicer.d.ts` 的类说明、`getCacheId/getSource/getCache/getConnections/setConnections` | source/cache/filter 共享，presentation 属于各 view；查询返回防御性数据，来源身份不可经 presentation 替换。本批保留共享缓存及独立 affine/settings；公开 getter/setter 与权限/历史的实际调用验收由主任务继续完成 |
| `facade/f-pivot-table.d.ts`、`facade/f-pivot-chart.d.ts` 的 fieldId 参数 | 明确使用 `getSourceFieldsInfo().id` 所代表的原始来源 ID，不能使用名称或报告内字段实例 ID。本地 `sourceFieldId` 与 `field.id` 分开，缓存记录来源列；旧输入按原来源的相对列迁移 |
| `models/sheets-slicer.model.d.ts` 的 `getSnapshot/prepareBatch/_syncRetainedSources` | 持久资源与派生状态分离，所有参与模型先提交再发布。本批使用 detached candidate，源表单元格不因资源归一化再次深复制；最终提交、事件和历史仍走现有 Studio 内容事务 |
| `services/slicer-sheet-effects.d.ts` | 原生 sheet effects 具有正向/逆向模型，未知生成效果不能静默省略。本批将所有共享缓存加入同一个 clipboard/worksheet candidate，不用 view-only 状态替代资源变更 |
| `utils/slicer-persisted-state.d.ts` | 持久 guard 使用 JSON 语义，包括省略的可选键。本地复制保留 omitted connections 的形状，连接集合身份比较沿用主任务的集合比较；全部 stale guard 和监听器重入属于主任务验证范围 |
| `E:/rust_test/univer/packages/sheets/src/commands/commands/copy-worksheet.command.ts`、`remove-sheet.command.ts` | 固定版工作表命令通过 interceptor 组织内容 mutation 和逆向历史。上游大表分批/清空历史路径与本地完整 detached 事务不同；本批没有声称两者性能或大表历史行为一致 |

本批没有新增顶部常驻、扩展、More 或上下文根入口。共享连接入口的标签、条件、命令和完整 Pro 入口清点仍由主任务及[已有 SHEET-25 清点](SHEET-25-slicer-interaction.md#sheet-25-slicer-timeline-affine--entry-inventory)维护，不把 helper、资源数量或测试声明数计为产品入口完成数。

模块归属遵循[完整工作台架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture)：`domain` 负责可序列化缓存/报告模型；`features/slicer` 负责复制与生命周期；`features/sheet-workbench` 负责 detached 资源事务；`api` 保持命令及历史边界；parser/view adapter 只做输入和模型转换。计算在现有主线程 TypeScript 资源规划中执行，没有新增 Worker/WASM 消息、DOM 操作或第二套筛选引擎。大资源集合的路径选择及内存/取消指标仍需按[WASM 平台与内存契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)实测。

<a id="sheet-25-slicer-connections-lifecycle--实际落盘行为"></a>

### 实际落盘行为

[slicer-connections-lifecycle.ts](../../packages/office-studio/src/features/slicer/slicer-connections-lifecycle.ts) 提供三项可测试资源操作：

- `copyPivotReportCache`：保留原始来源字段 ID 和 `nextFieldId`；相同工作簿、相同来源复用 source cache；来源改变时在同一个复制 batch 内生成一个共享新缓存。新来源列坐标按偏移更新，完整字段元数据从原缓存或已归一化的 detached 原缓存复制。
- `copySlicerViewCache`：完整 remap 已复制的普通报告、独立 owned PivotChart 和 Table 列；同工作簿尚未复制的合法报告继续指向原报告。只有来源与连接集合改变时分叉 control cache，多份 copied views 共用该 batch 的新 cache。selection/timeline mirrors 从最终 cache 重建，affine/settings 仍按 view 独立复制。
- `reconcileSlicerConnectionResources`：只清理 before 中真实存在、宿主匹配且已经删除的报告引用，更新 surviving refs 的宿主和 legacy primary hints。删除 primary 不删除其他宿主上的 view；删除最后报告后保留 disconnected source/cache/selection。原本未知、宿主不匹配的引用及原本不一致的来源保留，后续 live 操作明确校验，不能经无关编辑悄悄改成合法数据。

结构编辑以同一个 range/column transform 更新完整 source cache 和 report/owned report。`cache.fields` 记录真实来源列；删除绑定列时删除对应 views/control cache。插入来源内新列使用单调 `source-field:N` 并保存 `nextFieldId`，包括没有报告的 disconnected caches；已删除的数字字段 ID 不重新解释为当前相对列。旧 cache 没有字段元数据且来源不可解析时仍保留，不能宣称其字段生命周期已经完整恢复。

工作表改名更新 source cache 与所有报告的 `source.sheetName`。剪切完整来源矩形会移动保留的 source cache 和字段列，包含无报告的 disconnected sources；cache ID 仍属于同一文档资源。原本未知的 Table 来源不会因无关 cell shift 被直接丢弃。

资源归一化只在可变的 detached/model 输入处调用主任务的 `normalizeSlicerCaches`。普通来源/字段业务错误保留原资源，非预期异常继续传播。只读查询本身不因本批而变成资源创建入口。

<a id="sheet-25-slicer-connections-lifecycle--接口与修改文件"></a>

### 接口与修改文件

复制 helper 的 `SlicerCopyConnectionsMapping` 接收普通报告、owned chart、Table/列映射，以及 batch 共享的 `pivotCacheIds/slicerCacheIds`。结构 helper 的 `SlicerCacheStructureTransform` 接收 `sheetId`、`range`，并可选 `column(column, sourceRange)`。新增接口没有改变 Worker 协议或 Office writer 输入契约。

| 文件 | 本批变化 |
| --- | --- |
| [model-utils.ts](../../packages/office-studio/src/api/model-utils.ts) | canonical/partial/public 输入保留 `pivotCaches/slicerCaches`，输入阶段归一化共享身份 |
| [excelViewAdapter.ts](../../packages/office-studio/src/services/excelViewAdapter.ts) | 双向保留两个 cache 集合；完整深复制 Chart，避免 owned report、options、affine 与 authority 别名 |
| [workbookNormalizer.ts](../../packages/office-studio/src/parser/workbookNormalizer.ts) | 保留导入 report 的 cache 身份、source provenance、stable field ID，归一化共享 source cache |
| [pivot_sidecar.rs](../../crates/office-parser/src/pivot_sidecar.rs) | 原生 cache part 路径派生 `office-pivot-cache:<part>`，相同 native part 的报告保留同一 ID；原生字段输出字符串 source ID |
| [sheet-clipboard-types.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard-types.ts) | 资源 DTO 增加两个 cache 集合 |
| [sheet-clipboard-workbook-resources.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard-workbook-resources.ts) | clone/capture、per-tile copy/remap、cut/move、资源预算和 changed keys 保留共享 cache；fingerprint 使用同一 capture 自然覆盖连接及字段元数据 |
| [sheet-clipboard-resource-validation.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard-resource-validation.ts) | cache/source-field/nextFieldId、类型化 refs、duplicate refs、owned report、来源和锁定字段一致性校验；chart type 使用既有 `isChartType`；总连接预算为 100,000 |
| [sheet-clipboard.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard.ts)、[sheet-clipboard-commands.ts](../../packages/office-studio/src/api/sheet-clipboard-commands.ts) | candidate 发布及 recent paste restoration 包含两个 cache 集合，后者为主任务明确协调的两处 keys 修改 |
| [sheet-worksheet-copy.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-worksheet-copy.ts) | 完整 source/cache/report/owned/control remap；报告字段实例 ID 保留，source ID 独立；兼容既有 drawing group mapping |
| [sheet-worksheet-lifecycle.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-worksheet-lifecycle.ts)、[sheet-worksheet-references.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-worksheet-references.ts) | 删除只移除真实 target；source sheet 改名包含 source cache 和 owned report |
| [sheet-axis-structure-resources.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-axis-structure-resources.ts)、[sheet-cell-shift-resources.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-shift-resources.ts) | ordinary/owned reports 和 disconnected source cache 共用结构生命周期；owned report 不创建虚构输出 cells；None 控件保留绝对 placement |

没有修改 App.vue、连接 UI 或筛选计算内核；没有覆盖前轮图片、affine 或主任务的 model/Facade/Studio 实现。

<a id="sheet-25-slicer-connections-lifecycle--未运行的契约草稿"></a>

### 未运行的契约草稿

[slicer-connections-lifecycle.contract.test.js](../../packages/office-studio/tests/slicer-connections-lifecycle.contract.test.js) 与独立的 [slicer-connections-lifecycle-fixture.js](../../packages/office-studio/tests/fixtures/slicer-connections-lifecycle-fixture.js) 已落盘。与 UI/主任务的 `slicer-connections-fixture.js` 已隔离，避免夹具路径覆盖。

静态源码包含 **26 条 test 声明、32 个计划场景**（25 个普通声明与一个含 7 项的参数化声明）。这是声明统计，没有执行或通过结果，也不是产品功能计数。

草稿使用 Region/Amount/Date 稀疏数据、两个普通报告、可选独立 owned report、一个共享 source/control cache 和两个独立 affine views，覆盖以下意图：

- canonical/partial 快照重开与 view 深复制隔离；synthetic native parser DTO 的同 part 来源 ID。synthetic DTO 不是实际 XLSX 样本。
- 工作表副本的 report/owned/field/cache remap、self-contained source 分叉、view-only/omitted connections 缓存复用及 legacy report-local 字段迁移。
- primary/最后 target 删除、owned target 存活、source 改名、未知引用与已经不一致来源保留。
- 插入/删除来源列、稳定非数字 ID、cache-only disconnected metadata、`nextFieldId` 单调新增及真实绑定列删除。
- 区域 clipboard 完整 cache 捕获、所有目标 remap、affine 保留、完整依赖跨工作簿 copy、无报告来源 cut/move、缺依赖/不兼容 uncopied target 拒绝。
- cache owner、来源 cache、duplicate refs、非有限来源列、非法 nextFieldId、owned/linked 来源冲突、伪造字段身份等拒绝；相同范围的明确 authored cache IDs 不合并。

上述是测试计划与已写断言，**没有通过数**。连接设置后的真实筛选、独立报告输出、命令权限、撤销重做、事件、浏览器主题/焦点/IME，以及 Office 独立文件样本仍由统一验收覆盖，不能用资源模型断言代替完整闭环。

<a id="sheet-25-slicer-connections-lifecycle--当前边界和剩余缺口"></a>

### 当前边界和剩余缺口

1. 同工作簿 source sheet 复制可能让 copied/uncopied reports 指向不同 source cache；当前拒绝整个 detached copy，要求一起复制所有连接报告，没有静默丢弃外部连接。跨工作簿 copy 要求来源与所有连接目标完整携带；缺外部来源、缺报告或无报告可映射的 disconnected cache 仍拒绝。拒绝保护不等于全部迁移能力完成。
2. 本批只补原生 Pivot reader 的 source identity，没有完成共享 native cache 写出、slicer/timeline 定义和缓存 parts、owned PivotChart、selection/filter、affine 或相关 relationships 的 XLSX 独立文件往返。[现有 xlsx writer](../../crates/office-writer/src/xlsx.rs) 仍按报告生成 cache parts；writer 的这些模型和保真契约需要后续扩展。不得把内部快照保留写成 Office 保真完成。
3. 无公开源码的 Pro cache 私有布局没有被复制。以公开类型的来源、连接、快照和副作用边界独立实现；没有执行上游演示或标准 Office 文件对比，最终交互和文件差异仍未核实。
4. 本批没有新增或修改可替换 UI 控件，连接 UI 的 `antdv-next`、ConfigProvider、主题、焦点恢复及 Windows IME 检查归 UI/主任务，均不能在这里标为已验证。
5. 资源预算沿用现有同步剪贴板边界；没有性能优化声明，也没有设备、浏览器、首屏/滚动/编辑、长任务、Worker/WASM 传输或内存测量。真实大样本保持未验收。

全部 Sheets、Docs 和 Pro 目标继续保留。以上缺口是后续实现与统一验收事项，没有改写为最终范围缩减。

---

<a id="sheet-25-slicer-connections-ui"></a>

<a id="sheet-25-slicer-connections-ui--sheet-25-切片器报表连接与上下文入口"></a>

## SHEET-25 切片器报表连接与上下文入口

记录日期：2026-11-26。开发进度：已落盘，待统一验证。验收状态：**未验收**。

本批承担切片器/时间线连接面板、设置草稿、样式图库和工作台入口；共享缓存、连接事务、报告过滤及资源生命周期由同批主任务与生命周期任务承担。这里记录真实代码变化，不据此验收完整 SHEET-25。后续[正式 Timeline 设置/日期筛选 UI](SHEET-25-timeline.md#sheet-25-timeline-settings-ui)复用本文件的上下文根，新增草稿与未验收项独立统计，不改本批根计数。

<a id="sheet-25-slicer-connections-ui--1-固定依据与差异"></a>

### 1. 固定依据与差异

OSS 基线为 `E:\rust_test\univer` 的 Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。整体 Sheets / Docs、插件、上下文与溢出入口清点沿用[顶部入口总表](TOP-RIBBON-PARITY-CHECKLIST-2026-11-21.md)、[Sheets 源码入口](SHEET-RIBBON-SOURCE-INVENTORY-2026-11-21.md)及[工具栏对照](../UNIVER_TOOLBAR_PARITY.md)。本批补充 SHEET-25 的四个上下文根，不改变常规根口径，不以根数证明功能完成。

Pro 依据是项目研究缓存中的 **v1.6.0 已发布包**，并非 OSS 仓库里的闭源内部实现。下表中的 `…/` 均代表项目内的 `.research.local/univer-1.6.0/packages/`。已静态读取以下具体来源：

| 来源 | 核对符号/契约 |
| --- | --- |
| `.research.local/univer-1.6.0/packages/sheets-slicer/lib/types/facade/f-slicer.d.ts` | `FSheetSlicer.getCacheId/getConnections/getConnectionCandidates/setConnections`：缓存共享过滤、视图独立展示；候选按同工作簿/缓存/源字段；替换连接；Table 无报告连接；普通拒绝返回 false |
| `…/sheets-slicer/lib/types/types.d.ts` | `ISheetSlicerConnections`、`ISlicerConnectionCandidate`：PivotTable 与 owned PivotChart 两类目标；linked chart 归一为所属 PivotTable |
| `…/sheets-slicer-ui/lib/types/types.d.ts` | `ISlicerConnectionsData`，连接弹层的数据边界 |
| `…/sheets-slicer-ui/lib/types/services/slicer-ui.service.d.ts` | `SlicerUIService` 的当前对象、设置与连接面板服务 |
| `…/sheets-slicer-ui/lib/types/views/SlicerConnectionsDialog.d.ts` | `SlicerConnectionsDialog` 接收连接数据及关闭回调 |
| `…/sheets-slicer-ui/lib/types/commands/operations/open-slicer-connections-dialog.operation.d.ts` | `OpenSlicerConnectionsDialogOperation` 的 `unitId/kind/cacheId` 参数 |
| `…/sheets-slicer-ui/lib/types/menu/menu.d.ts` | 四个固定 menu ID、`getFocusedSlicerControl$` 与 `supportsConnections` |
| `…/sheets-slicer-ui/lib/es/index.js` | 菜单 factory、格式分类的样式/选项组顺序、grid 布局、候选勾选后替换两类集合 |
| `E:\rust_test\univer\packages/ui/src/views/components/ribbon/Ribbon.tsx` 与 `RibbonGrid.tsx` | classic/grid 呈现及溢出语义，来源固定于上述 OSS commit |

公开规格：[Univer Sheets 切片器](https://docs.univer.ai/zh-CN/guides/sheets/features/slicer)。这里保留发布类型与静态 ES 可核实契约；公开演示、Office 样本及闭源内部事务细节未观察，不将推断写成已经验证的上游事实。

本项目差异：Vue + `antdv-next` 替代 React UI；设置使用 Drawer，连接使用 Modal；打开面板的 UI 意图带业务 `slicerId`，控制器再解析实际 `cacheId`，不要求调用方复制上游缓存内部参数。连接提交仍走 `FSheetSlicer.setConnections` 的共享事务。设置与样式只提交实际变化的展示属性，不修改来源身份。

本批已使用 Context7 查询 `/antdv-next/antdv-next` 的 Modal、Checkbox.Group 与主题 API，并静态读取本地 Form/Alert 类型；错误与警告使用 Ant Alert 的 `title` 属性。未启动组件、浏览器或 dev。

<a id="sheet-25-slicer-connections-ui--2-上下文入口清点"></a>

### 2. 上下文入口清点

格式 Tab：本地 `slicer-format`；当前仅一个合法且可访问的 slicer/timeline 对象被选中时显示。进入上下文激活该 Tab，退出时恢复先前有效常规 Tab。两种布局使用同一入口集合。

| ID / 标签 | 分组与组内顺序 | grid | classic | 可见/禁用条件 | 实际命令及后续 |
| --- | --- | --- | --- | --- | --- |
| `sheet.menu.slicer-quick-style` / 快速样式 | 样式 order 0；根 order 0 | r1c1，跨两行 | 第一组第一项 | 所有 slicer/timeline；无当前对象展示编辑权限时禁用 | `sheet.command.update-slicer-presentation`；图库传业务 ID、内容版本及 style patch → 同一内容命令/历史 |
| `sheet.menu.slicer-settings` / 切片器设置 | 选项 order 1；根 order 0 | r1c1 | 第二组第一项 | 仅 slicer；按对象完整 footprint 权限禁用 | `sheet.operation.open-slicer-settings-dialog` → `openSlicerSettings` → Drawer → `FSheetSlicer.updatePresentation` |
| `sheet.menu.timeline-settings` / 时间线设置 | 选项 order 1；根 order 1 | r1c1，与切片器设置互斥 | 第二组第一项，与前项互斥 | 仅 timeline；同一对象能力判断 | 同一 settings operation → 时间线设置草稿 → presentation 内容命令 |
| `sheet.menu.slicer-connections` / 报表连接 | 选项 order 1；根 order 2 | r2c1 | 第二组设置之后 | Pivot 来源且 `supportsConnections`；Table 隐藏；无展示编辑权限时禁用 | `sheet.operation.open-slicer-connections-dialog` → 真实候选/勾选 → `sheet.command.set-slicer-connections` |

可复查分类计数：本批 **4 个上下文根声明**，新增常驻根 0、插件常驻根 0、独立 More 根 0。Pivot slicer/timeline 每次适用 3 个；Table slicer 适用 2 个。根声明中的两种设置是互斥入口。溢出时由共享 Ribbon 收纳这些相同入口，不另加根或删除语义；实际窄屏溢出尚未运行验收。

其他入口单列：Canvas 绘图右键菜单有设置/连接两个业务意图（Table 仅设置），浮动操作区同样两个；设置 Drawer 有一个“报表连接”按钮。它们不是额外 Ribbon 根。quick gallery 与设置 gallery 当前共用已有 **14 个 slicer / 12 个 timeline 内置名字**，各另含一个文档默认值；这些是图库选择项，不能计入根数或完整自定义样式验收。

新增独立 owned PivotChart 已纳入“插入切片器/时间线”的来源列表；来源键为 JSON `[kind,id]`，避免 Table、PivotTable、owned PivotChart 的相同 ID 混淆。创建 owned PivotChart 的工作台入口属于后续批次。

<a id="sheet-25-slicer-connections-ui--3-已落盘行为与边界"></a>

### 3. 已落盘行为与边界

- 连接 UI 使用 Ant Modal、Form/Form.Item、Checkbox.Group、Checkbox、Button、Alert；列出报表名、工作表名及报告类型。初始勾选来自权威共享缓存，提交去重并替换两类连接集合，允许空连接。
- 候选列表因权限或失效来源缺少**已经连接**的目标时，读取返回 `UNAVAILABLE_CONNECTED_REPORT`，不把该目标默默转成未选中项。恢复权限或来源后可重新读取。
- 读取/提交固定 Studio、unit、sheet、user、revision、history generation、业务 view ID 与 cache ID；离开工作台、替换 Studio、外部内容变化、历史替换及过期异步结果不能覆盖新面板。旧请求的 busy token 不能清掉新请求的 loading。
- 展示设置保留独立草稿。外部内容变化后保留用户输入，展示“重新读取”，禁止使用旧版本保存。读取与面板开关不写内容历史。
- `buildPanelSlicerPresentationPatch` 只包含有变化的字段；未修改布局时不会把投影 AABB 回写，保留完整作者 affine 几何、剪切/旋转和来源。锚定与纵横比独立提交。
- 排列能力来自 `createSheetDrawingScene` 与共享 `planDrawingArrange`，支持跨 chart/image/shape/control/group 的实际兄弟顺序，并检查所有受影响对象的权限；不再仅比较 slicer 数组位置。
- 快速样式实际发出 presentation 内容命令，携带目标和预期内容版本；设置、右键、浮动工具与 Ribbon 使用相同 Facade/内容命令。
- 插入字段使用 canonical `sourceFieldId`；owned report 的本地字段实例 ID 不作为源字段。Table 不能生成时间线，日期字段条件沿用现有校验。
- 关闭顶层面板由 ExcelWorkbench 校验 owner、工作台、版本、编辑/IME 与其他弹层状态后归还 Canvas 焦点；嵌套连接 Modal 归还仍有效的 Ant 设置按钮。弹层和图库颜色来自统一 ConfigProvider/theme token。

UI 编排在主线程；模型、过滤、聚合、资源与历史仍由既有服务/命令负责。本批未另建权威计算引擎，也未新增 Worker/WASM bulk 协议或声明性能优化。

<a id="sheet-25-slicer-connections-ui--4-文件与接口"></a>

### 4. 文件与接口

| 文件 | 责任 |
| --- | --- |
| [SlicerPanel.vue](../../packages/office-studio/src/components/spreadsheet/SlicerPanel.vue) | 插入/设置/连接、受控草稿、Ant 控件、反馈与关闭 owner |
| [SlicerQuickStylePicker.vue](../../packages/office-studio/src/components/spreadsheet/SlicerQuickStylePicker.vue) | 上下文快速图库，发实际展示 patch |
| [slicer-panel-state.ts](../../packages/office-studio/src/features/slicer/slicer-panel-state.ts) | owned 来源/规范字段、展示 diff、共享排列与权限 |
| [slicer-panel-owner.ts](../../packages/office-studio/src/features/slicer/slicer-panel-owner.ts) | Studio/unit/sheet/user/revision/history owner 和命令 context |
| [slicer-connections-panel-state.ts](../../packages/office-studio/src/features/slicer/slicer-connections-panel-state.ts) | 候选、JSON key、空替换、缺失目标与过期保护、Facade 提交 |
| [slicer-style-catalog.ts](../../packages/office-studio/src/features/slicer/slicer-style-catalog.ts) | 既有内置样式名字共用目录 |
| [sheet-ribbon.ts](../../packages/office-studio/src/components/spreadsheet/sheet-ribbon.ts) | 四根格式上下文、分组、两布局和能力 |
| [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) | 必要入口接线、对象上下文/Tab 与焦点归还；仅修改本子任务片段 |
| [SpreadsheetCanvas.vue](../../packages/office-studio/src/components/spreadsheet/SpreadsheetCanvas.vue) | 绘图右键/浮动设置与连接 emit；仅修改经协调的菜单片段 |
| [slicer-connections-fixture.js](../../packages/office-studio/tests/fixtures/slicer-connections-fixture.js) | 真实稀疏来源、同/不同 authored cache 报告、owned/linked 图表、共享视图、时间线与 Table |
| [slicer-connections-workbench.html](../../packages/office-studio/tests/fixtures/slicer-connections-workbench.html) | 真实 Ant/Canvas/Facade/history 宿主，延迟真实候选/内容方法以验证过期完成 |
| [slicer-connections-panel.contract.test.js](../../packages/office-studio/tests/slicer-connections-panel.contract.test.js) | 契约草稿 |
| [slicer-connections-ui.browser.test.js](../../packages/office-studio/tests/slicer-connections-ui.browser.test.js) | 浏览器草稿 |
| 本证据文件 | 上游来源、入口分类、差异与未验收项 |

本批局部接口变化：`SlicerPanel.initialSection: 'settings'|'styles'|'connections'`；新增 `closed(owner)`；Canvas 新增 `slicer-connections(id)` emit；Ribbon 新增 `SlicerRibbonControlState`；`SlicerPanelPivot.kind` 增加 `ownedPivotChart`；面板控制方法接受已有 `SlicerCommandContext`。

依赖主任务已落盘的公开接口：`FSheetSlicer.getCacheId/getConnections/getConnectionCandidates/setConnections`，`FWorksheet.insertSlicer(info, context)`；连接 DTO 为 `pivotTables[]` 与可选 `ownedPivotCharts[]`。`setConnections` 的 false 是业务拒绝，异常 Promise rejection 单独展示。本子任务不改第二套 DTO 或内容历史。

<a id="sheet-25-slicer-connections-ui--5-测试草稿与未执行验证"></a>

### 5. 测试草稿与未执行验证

| 草稿 | 静态 `test(...)` 声明 | 按现有参数循环计划展开 | 状态 |
| --- | ---: | ---: | --- |
| `slicer-connections-panel.contract.test.js` | 25 | 35 | 全部未运行 |
| `slicer-connections-ui.browser.test.js` | 17 | 18 | 全部未运行 |
| 合计 | **42** | **53** | 未执行，不是通过数 |

契约草稿涵盖：JSON 身份键、未知/非法目标、空替换、不可访问的已有连接、共享视图、Table、兼容/不兼容缓存、ordinary false、权限/内容/用户/宿主/历史过期、canonical owned 插入、affine diff、混合排列及受保护兄弟、四根与显隐。

浏览器草稿涵盖：真实 Ant 候选选择/提交、空连接重连、undo/redo/savepoint/内部重开、Table 显隐、classic/grid、上下文恢复、样式命令、过期草稿/候选/Studio/历史、旧请求 busy 隔离、主题、Escape/焦点、只读。延迟包装在释放后调用真实 Facade 方法，未用固定结果替代业务模型。

已做静态读取与编辑、声明统计，未执行测试、类型检查、构建、Cargo/WASM、浏览器/dev、`git diff --check` 或基准。两份夹具也未启动。统一验证时需先生成匹配协议的 WASM，再执行适用检查。

<a id="sheet-25-slicer-connections-ui--6-仍需验收开发"></a>

### 6. 仍需验收/开发

1. 所有上述草稿与真实用户闭环；Windows 中文 IME、组合输入/焦点冲突、窄屏及 More、两种渲染后端、恢复/卸载。
2. owned PivotChart 创建/字段编辑完整工作台入口，其他 Pro 上下文与扩展入口逐项闭环。
3. 文档自定义切片器/时间线样式定义与完整样式目录；当前既有内置名字不代表全量样式完成。
4. 完整交叉筛选、日期粒度/时区/日期系统及大量成员的真实数据验证，全部公共 Facade/Builder 与资源缺失占位行为。
5. XLSX 原生 slicer/timeline/cache/report/chart 关系的解析、独立写出与 Office 兼容程序重开；内部 JSON 不代替 Office 验收。
6. 同数据集的大样本时间、帧、长任务、Worker/WASM 传输与 JS/WASM/GPU 内存实测；无实测不声明优化或达标。

这些缺口保留完整 SHEET-25 与 Sheets / Docs / Pro 目标；本批按用户要求先落盘、测试后置，所有验收状态继续为“未验收”。

2026-11-26 后续[显示设置与 cache options UI 批](SHEET-25-slicer-interaction.md#sheet-25-slicer-settings-ui)已将普通设置接到正式 getSettings/updateSettings，混合几何保留单事务，并纳入文档自定义/未知样式、四项 cache 选项及 composition/真实 owner 边界。合并 Panel/连接 state/夹具读取内部两类控制使用 getSlicerControl(s)/getModel，正式 getInfo 与 getSlicer(s) 继续按公开分类契约维护。旧合同只迁移 raw model getter，旧浏览器 caption 等待 gate 改到真实 updateSettings；本旧批 42/53 不重计。新增批 **40 条声明 / 107 个计划场景，全未运行**，文件、来源与剩余缺口在新记录中单列。

---

<a id="sheet-25-slicer-connections"></a>

<a id="sheet-25-slicer-connections--sheet-25共享切片器多目标连接"></a>

## SHEET-25：共享切片器多目标连接

记录日期：2026-11-26。状态：**实现和测试草稿已落盘，未验收**。

本批接续 [affine 与 Ant 画布控件](SHEET-25-slicer-interaction.md#sheet-25-slicer-timeline-affine)，补共享来源缓存、替换报告连接、多个报告筛选、Facade 与同一次内容历史。UI 和资源生命周期分别见 [连接界面](SHEET-25-slicer-connectivity.md#sheet-25-slicer-connections-ui)、[复制与结构生命周期](SHEET-25-slicer-connectivity.md#sheet-25-slicer-connections-lifecycle)。整个 Sheets / Docs / Pro 范围继续保留。

<a id="sheet-25-slicer-connections--固定依据与入口清点"></a>

### 固定依据与入口清点

OSS 参考为 `E:/rust_test/univer` 的 v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。Pro 依据为 `.research.local/univer-1.6.0/packages/` 的发布类型和可取得的 ES schema；没有安装或执行商业 SDK。`sheets-slicer/lib/es/index.js` 引用的内部 chunk 未取得，不能把类型反推写成已阅读其内部算法。

| 具体来源 | 已确认的公开契约与本地实现 |
| --- | --- |
| `sheets-slicer/lib/types/facade/f-slicer.d.ts` 的 `getConnections/getConnectionCandidates/setConnections`，约 250–300 行 | getter 返回防御性共享快照；Table 来源为 undefined/空候选；同 workbook/cache/source field 的候选；替换而非追加；linked chart 归一为所属 PivotTable，owned chart 独立；无效/权限/不可用为 false，未知命令或监听器异常 reject |
| 同包 `types.d.ts` 的 `SheetSlicerSourceSpec/ISheetSlicerConnections/ISlicerConnectionCandidate/SlicerIntentType.ChangeConnections` | 来源身份与报告集合分离；本地 `SlicerCacheModel` 持有来源、connections、selection、timelineRange，view 只保存宿主与 presentation/affine |
| 同包 source、transaction、model 服务类型及 `models/sheets-slicer.model.d.ts` | 多模型准备后发布、共享 cache 与 retained source；本地在现有工作簿候选事务中准备全部报告与输出，失败不发布部分结果 |
| `sheets-pivot-chart/lib/types/types.d.ts` 的 Range/PivotTable source | Range 生成独立 owned report，PivotTable source 为 linked；本批补 owned 模型/计算/连接，完整 owned 创建与字段编辑入口由后续批继续闭环 |
| `sheets-slicer-ui/lib/types/views/SlicerConnectionsDialog.d.ts`、UI service、open-dialog operation、menu 类型及 ES schema | 设置与连接使用不同 operation；格式 tab 的 styles/options 两组、四个条件根按固定顺序接入，本地使用 Vue/antdv-next |

本批常规根增量为 **0**：Sheets 保持 **71（30/7/11/17/6）**，Docs 保持 **52（33/16/3）**。以下上下文声明与常规根分开统计，也不把同一入口的 More 呈现再加一次。

| 分类、顺序与布局 | 入口与真实命令 |
| --- | --- |
| Data/分析既有 2 根；classic 按透视表、透视图、切片器、时间线排列 | `sheet.operation.open-slicer` / `sheet.operation.open-timeline` → `sheet.command.add-slicer`；本批沿用位置 |
| 1 个格式上下文 tab，order 100；styles order 0 | 快速样式 `sheet.menu.slicer-quick-style`，r1c1 跨两行 → `sheet.command.update-slicer-presentation` |
| options order 1，项 order 0/1/2 | 切片器设置、时间线设置 r1c1 → `sheet.operation.open-slicer-settings-dialog`；报表连接 r2c1 → `sheet.operation.open-slicer-connections-dialog` → `sheet.command.set-slicer-connections` |
| Canvas 右键与浮条连接位置 | 复用同一 open-dialog operation，不增加独立内容命令或常规根 |

格式根共 **4 个静态声明**；两种设置项按 view kind 条件互斥，Table 来源隐藏连接。焦点、宿主、来源和权限控制可见/可执行状态，不能由静态计数推导运行态同时可见数或功能通过数。

<a id="sheet-25-slicer-connections--模型计算与提交"></a>

### 模型、计算与提交

- [model.ts](../../packages/office-studio/src/domain/model.ts) 增加 `PivotCacheModel`、`SlicerCacheModel`、分类型连接引用与 `ChartModel.ownedPivot`。明确 authored/imported cache ID 不因同一 range 被合并；旧模型仅在没有明确身份时按完整来源 tuple 迁移。缓存借用源 cells，只保存来源和字段元数据，字段的 canonical `sourceFieldId` 与 report-local `id` 分开。新增列使用单调 `source-field:N/nextFieldId`。
- [slicer-connections.ts](../../packages/office-studio/src/features/slicer/slicer-connections.ts) 提供读回、候选、替换 planner、linked owner 去重和资源归一化。零连接保留来源、字段元数据与选中项，后续仍能读成员并重新连接；无效保留资源写入 `metadata.slicerResourceDiagnostics`，live 操作明确拒绝，不静默删除或重绑下一列。
- [slicer-report-filter.ts](../../packages/office-studio/src/features/slicer/slicer-report-filter.ts) 借用 source cells，仅复制变化报告和输出 sheet 的 cells map；先清全部旧输出，再准备全部新输出，检查冲突后统一发布。owned report 使用同一纯 Pivot 计算，不写 worksheet cells。普通输出冲突转为业务拒绝，未知异常继续抛出。
- [slicer-engine.ts](../../packages/office-studio/src/features/slicer/slicer-engine.ts) 把 items/timeline/clear/连接落到共享 cache；同来源多个 views 同步 selection/revision。外部 Pivot/Table 字段筛选也更新 cache 并联动其余报告；同一次编辑为一个 cache 指定冲突选择时拒绝整个候选。
- [slicer-permissions.ts](../../packages/office-studio/src/features/slicer/slicer-permissions.ts) 检查源范围读取、全部共享 view、普通报告前后输出和 owned chart footprint 的编辑权限；UI 禁用和命令验证共用这些来源/范围约束。
- [office-studio.ts](../../packages/office-studio/src/api/office-studio.ts) 注册连接命令并使用现有候选事务和内容历史。校验 unit/revision/user/history/工作台宿主及事件重入；普通无效目标返回 false、满足的 no-op 返回 true、取消或监听器异常继续 reject。提交后通知变化的全部共享 view 和 PivotTable，隔离 observer payload 与异常。删除真实目标后先 reconcile，再 normalize/sync，不因 primary 被删除清掉存活连接。
- [facade.ts](../../packages/office-studio/src/api/facade.ts) 增加 `getCacheId/getConnections/getConnectionCandidates/setConnections`；插入和工作台 mutation 接显式 revision/host。默认绑定 Facade 可操作 inactive unit，工作台上下文拒绝已切换宿主。

图表数据路径同时修改 `chart-pivot-data.ts`、`chart-source-compute.ts`、`chart-source-diagnostic.ts`、`chart-engine.ts`、`chart-settings-draft.ts`、`chart-settings-data.ts` 与 `services/chart-statistics-service.ts`：owned 来源进入同一源读取、签名与权限流程；全部成员过滤掉时输出空记录及字段元数据，避免旧分类继续显示。Pivot 计算公共接口及资源/协议导出见 `pivot-engine.ts`、`index.ts`。

模块按[完整工作台架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture)分层。未新增 Worker/WASM 协议、浏览器绑定或商业依赖；报告计算仍在现有 TypeScript 路径，大样本迁移、取消、复制/内存计量和真实阈值须遵守[协议 2 与内存契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)。没有性能优化或端到端零拷贝结论。

<a id="sheet-25-slicer-connections--测试草稿与-ui-边界"></a>

### 测试草稿与 UI 边界

用户要求先实现、后统一测试，本批只读写和人工静态回读。**没有执行测试、类型检查、前端/Rust/WASM 构建、Cargo、浏览器、dev、基准或 `git diff --check`。**

| 主任务新增草稿 | 静态声明 | 计划场景 | 断言意图 |
| --- | ---: | ---: | --- |
| [slicer-connections.contract.test.js](../../packages/office-studio/tests/slicer-connections.contract.test.js) | 13 | 18 | 候选/防御性快照、6 类非法目标、linked 去重、owned local ID、替换、共享联动、timeline、零连接恢复、detach、冲突原子性、owned 无输出 cells、空图表与稳定字段 |
| [slicer-connections-facade.contract.test.js](../../packages/office-studio/tests/slicer-connections-facade.contract.test.js) | 12 | 13 | 一次历史/undo/redo/内部保存重开、no-op/false、权限/冲突、2 类监听器异常、取消、observer、过期/宿主、外部筛选与 primary 删除 |
| 合计 | **25** | **31** | **全部未运行，没有通过数** |

共享 [slicer-connections-fixture.js](../../packages/office-studio/tests/fixtures/slicer-connections-fixture.js) 只用 North/South 与日期/金额的合成稀疏数据，包含两个兼容 report、同 range 不同 authored cache、linked/owned chart、共享 region views、独立 timeline 和 Table slicer。UI 与 lifecycle 的草稿分别在其证据中统计，旧 affine 98/182、绘图 82/98、Sheets 图片 66、Docs 图片 57 保持独立，不能合并成已覆盖功能数。

本批可替换交互控件使用 `antdv-next` 的 Form、Modal、Checkbox、Button、Select 等，受统一 ConfigProvider/theme token 管理；Canvas 内核仍管理绘制/选区/拖拽。没有新增原生文本/IME 桥。真实明暗主题、焦点恢复、弹层键盘、输入法和两种渲染后端仍待统一浏览器验收。

<a id="sheet-25-slicer-connections--未核实项与后续缺口"></a>

### 未核实项与后续缺口

1. 当前 detach 选择保留报告最后 field filter，之后独立编辑；重新连接应用 cache 当前选择。取得的固定类型没有明确 detach 后过滤器处理细节，Office/上游实际运行行为待核实，不能标成功能等价证据。
2. 完整交叉筛选成员可用状态、cache options、全部日期条件/粒度、所有 Pro Facade/事件/移动入口仍须逐项核对。owned 创建和字段编辑不是本批模型/计算支持的完成证明；后续 [SHEET-24 独立/关联创建与字段 API](SHEET-24-pivot-charts.md#sheet-24-owned-pivot-charts)、[字段引擎](SHEET-24-pivot-charts.md#sheet-24-pivot-chart-engine)及 [创建/字段 UI](SHEET-24-pivot-charts.md#sheet-24-pivot-chart-ui)已落盘，均未验收。
3. 复制缺失来源/目标或部分外部依赖时目前拒绝整个 detached paste/copy；跨 workbook disconnected 等依赖闭环仍待补齐，详见 lifecycle 证据。拒绝保护不等于完整迁移功能。
4. 内部 JSON 保留资源与真实 XLSX 共用 Pivot cache、slicer/timeline parts、独立 owned report、稳定字段/缓存身份及关系导出分别验收；仅 reader 身份字段补齐，Office 写出与独立文件重开仍缺，需求登记在[后端/IO 清单](../BACKEND_REQUIREMENTS.md)。
5. 真实 UI、复杂文件、性能/内存/取消和两后端均未验收。全部能力目标保留，不以四个上下文根、声明数量或本批静态实现宣称 SHEET-25/Pro 已完成。
