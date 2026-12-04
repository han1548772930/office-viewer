# Sheets 筛选入口、连续区域、日期树与排序

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-11 / SHEET-12 连续区域、排序确认与取消](#sheet-11-12-continuous-range-2026-11-28)
- [SHEET-11 / SHEET-12 顶部排序与筛选核对](#sheet-11-12-sort-filter-entry-review)
- [SHEET-11：日期候选树与复合条件](#sheet-11-date-tree-compound-2026-11-29)
- [SHEET-11：筛选表头入口与颜色条件续接](#sheet-11-filter-header-color-2026-11-28)

<a id="sheet-11-12-continuous-range-2026-11-28"></a>

<a id="sheet-11-12-continuous-range-2026-11-28--sheet-11--sheet-12-连续区域排序确认与取消"></a>

## SHEET-11 / SHEET-12 连续区域、排序确认与取消

日期：2026-11-28。开发状态：已接线，待统一验证；验收状态：未验收。本页续接 [原固定入口清点](SHEET-11-12-filter-sort.md#sheet-11-12-sort-filter-entry-review)，其“待确认方案”属于此前快照，本文记录已落盘的连续范围与面板链路。

<a id="sheet-11-12-continuous-range-2026-11-28--固定契约与入口数量"></a>

### 固定契约与入口数量

参考 Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`：[expand-range.ts](../../../univer/packages/sheets/src/basics/expand-range.ts) 的角/边/合并主格探测、[sheets-sort-ui.service.ts](../../../univer/packages/sheets-sort-ui/src/services/sheets-sort-ui.service.ts) 的 `_detectSortLocation` / `showExtendConfirm`、[ExtendConfirm.tsx](../../../univer/packages/sheets-sort-ui/src/views/ExtendConfirm.tsx) 的保持/扩展/取消，以及 [sheets-filter.command.ts](../../../univer/packages/sheets-filter/src/commands/commands/sheets-filter.command.ts) 的单格四向、单行向下 smart filter。

原清点的排序/筛选常驻根保持 2，固定子项 7，本地子项 8（多一个筛选条件面板）。classic/grid 仍共用相同命令；本批未增加常驻、插件扩展、上下文或溢出根，也没有增加算法名称。新排序范围弹窗属于既有自定义排序流程。

<a id="sheet-11-12-continuous-range-2026-11-28--实际调用链"></a>

### 实际调用链

[sheet-data-range.ts](../../packages/office-studio/src/features/sheet-sort-filter/sheet-data-range.ts) 已有共享稀疏连续范围计算，按存储值、富文本运行和 `metadata.publicBody` 判断内容，保留 0/false、空种子、角探测、单向扩展和合并主格语义。规范化产生的空 `richText:[]` 不自动算内容；公开 `p:{}` / 空 dataStream 的存在性由现有 `publicBody` 保留，不新增重复权威字段。

[use-sheet-sort-filter.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-sort-filter.ts) 已将显式扩展排序与 smart filter 接入原 Facade/命令；扩展后同步范围并保留原活动列。工作簿、工作表、用户、选区、内容版本、history generation、活跃性和阻塞状态构成宿主边界。取消或切换使旧排序失效；主线的 Facade 与命令守卫在计算返回、派发和内容发布边界继续检查。

本批补齐 [SheetDataPanel.vue](../../packages/office-studio/src/components/spreadsheet/SheetDataPanel.vue) 此前未消费的 `sourcePrimary` / `editable` / `requestSortRange` / `assertCurrent` props。自定义排序先用 `antdv-next` Modal / Form / RadioGroup / Radio 显示保持/扩展/取消；确认后才读取多关键字设置，初始排序键使用原活动列。取消只关闭视图，不写内容和历史。单格或单行的筛选设置使用同一 smart range，实际条件仍由原引擎求值。

面板提交使用原命令，筛选 DTO 绑定本地 WeakMap 守卫，命令观察者重入切换宿主后不能写回。排序传递 AbortSignal 与宿主断言，输入法期间禁止确认/关闭，但保留正在组合的输入控件。失活、权限/选择变化和关闭会取消旧任务。筛选提交被命令取消时不显示成功状态。

[sheet-ribbon.ts](../../packages/office-studio/src/components/spreadsheet/sheet-ribbon.ts) 消费已有工作台 `dataRangeEditable` 能力，排序根、扩展子项、自定义排序和筛选子项同步禁用；直接命令入口仍执行相同保护。显式扩展与自定义排序允许从单格开始，普通当前区域排序仍要求多行。

<a id="sheet-11-12-continuous-range-2026-11-28--草稿和边界"></a>

### 草稿和边界

- [sheet-data-range.contract.test.js](../../packages/office-studio/tests/sheet-data-range.contract.test.js)：6 个声明，覆盖内容身份、空种子/斜角、smart 方向、合并、方向/范围错误和保持/扩展的不可变模型。
- [sheet-data-panel.contract.test.js](../../packages/office-studio/tests/sheet-data-panel.contract.test.js)：新增公开空正文快照/清除/写入/内部重开、计算取消后禁止同步回退、计算与 before-command 守卫，以及筛选命令观察者切换工作簿的真实合同草稿。
- [sheet-data-toolbar.spec.ts](../../tests/browser/sheet-data-toolbar.spec.ts)：原自定义排序草稿经过实际范围确认；新增取消零内容/历史变更、扩展后原活动列、多关键字关联行和单行 smart filter 的浏览器草稿。

所有草稿未运行。SFC、模板、TypeScript 和 mjs 只做语法读取，不执行测试、类型检查、构建、dev、浏览器、Rust/WASM 或基准。新增控件使用现有 ConfigProvider/主题，实际焦点、IME、两渲染后端、Office 文件、大样本、完整比较/日期/颜色条件、列头筛选、全部关联资源重排和协作仍未验收；本批不能作为 SHEET-11/12 全量完成证明。

---

<a id="sheet-11-12-sort-filter-entry-review"></a>

<a id="sheet-11-12-sort-filter-entry-review--sheet-11--sheet-12-顶部排序与筛选核对"></a>

## SHEET-11 / SHEET-12 顶部排序与筛选核对

状态：2026-11-27 静态核对固定版 Data 入口，修正独立筛选配置 mutation 的派生行重置；续批将重新应用筛选改为不写内容历史，并接入弹层主题 token。本次补齐[折叠大纲行的排序位置](#sheet-11-12-sort-filter-entry-review--sort-collapsed-outline-rows-review)。新草稿未运行，功能未验收。真实功能 ID 为 SHEET-11（筛选）和 SHEET-12（排序）；SHEET-07 属于冻结、网格线、视口和缩放。固定来源为 `E:\rust_test\univer`，Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。

<a id="sheet-11-12-sort-filter-entry-review--固定入口顺序与状态"></a>

### 固定入口、顺序与状态

来源为 [排序 schema](../../../univer/packages/sheets-sort-ui/src/menu/schema.ts)、[排序 factories](../../../univer/packages/sheets-sort-ui/src/menu/sheets-sort.menu.ts)、[筛选 schema](../../../univer/packages/sheets-filter-ui/src/menu/schema.ts)、[筛选 factories](../../../univer/packages/sheets-filter-ui/src/menu/sheets-filter.menu.ts) 和各插件的 [排序中文文案](../../../univer/packages/sheets-sort-ui/src/locale/zh-CN.ts)、[筛选中文文案](../../../univer/packages/sheets-filter-ui/src/locale/zh-CN.ts)。

这两根同属 `RibbonDataGroup.ORGANIZATION`：排序 order 0，grid r1c1；筛选 order 1，grid r2c1。它们在同一列上下排列；classic 顺序也由相同 order 决定，不能描述成两个横向大按钮。

| 位置 | 标签 | 固定 ID | 状态或派发 |
| --- | --- | --- | --- |
| 常驻根 r1c1 | 排序 | `sheet.menu.sheets-sort` | SUBITEMS；工作簿、工作表和范围编辑/排序权限控制禁用 |
| 排序子项 0 | 当前区域升序 | `sheet.command.sort-range-asc` | `triggerSortDirectly(true, false)`；命中 exclusive range interest 时隐藏 |
| 排序子项 1 | 拓展区域升序 | `sheet.command.sort-range-asc-ext` | `triggerSortDirectly(true, true)` |
| 排序子项 2 | 当前区域降序 | `sheet.command.sort-range-desc` | `triggerSortDirectly(false, false)` |
| 排序子项 3 | 拓展区域降序 | `sheet.command.sort-range-desc-ext` | `triggerSortDirectly(false, true)` |
| 排序子项 4 | 自定义排序 | `sheet.command.sort-range-custom` | `triggerSortCustomize()`；先选择保持/拓展范围，再打开配置 |
| 常驻根 r2c1 | 筛选 | `sheet.command.smart-toggle-filter` | BUTTON_SELECTOR；已有 filter model 时激活；权限和 exclusive range 控制禁用 |
| 筛选子项 0 | 清除筛选条件 | `sheet.command.clear-filter-criteria` | 没有 filter model 或没有条件时禁用；图表工作表禁用 |
| 筛选子项 1 | 重新计算 | `sheet.command.re-calc-filter` | 同样要求已有 filter model 和条件；图表工作表禁用 |

[menu-util.ts](../../../univer/packages/sheets-ui/src/menu/menu-util.ts) 的 `getCurrentRangeDisable$` 还处理无工作簿/工作表、单元格或公式栏编辑、图表工作表、绘图焦点及权限更新。`getCurrentExclusiveRangeInterest$` 检查选区命中的 exclusive range interest group，不等同于“只允许一个矩形选区”。[filter-model.ts](../../../univer/packages/sheets-filter/src/models/filter-model.ts) 的 `hasCriteria$` 来自 `_filterColumnByIndex.size > 0`，不能仅以已创建筛选区域推断。

本次可复查计数：固定版常驻根 2、子项 7；MAIN_AREA 的排序上下文另有 1 根和 5 个 `-ctx` 命令，不计入常驻根。窄屏溢出复用已有入口，不增加独立功能数。此计数仅覆盖排序/筛选这两个插件的上述 schema，不代表完整 Data 或 Pro 入口总数。

<a id="sheet-11-12-sort-filter-entry-review--固定命令模型与历史"></a>

### 固定命令、模型与历史

[排序 UI 命令](../../../univer/packages/sheets-sort-ui/src/commands/commands/sheets-sort.command.ts) 转入 [SheetsSortUIService](../../../univer/packages/sheets-sort-ui/src/services/sheets-sort-ui.service.ts)。`_detectSortLocation` 对显式 extend=true 调用 [expandToContinuousRange](../../../univer/packages/sheets/src/basics/expand-range.ts)，按四个方向扩展连续区域并更新选区；false 保持原范围；自定义排序先显示保持/拓展/取消选择。排序键始终使用 `selection.primary.actualColumn`，扩展范围后也保留原活动列。

[SheetsSortService](../../../univer/packages/sheets-sort/src/services/sheets-sort.service.ts) 检查单行、空范围、数组公式和合并区域，再派发 [SortRangeCommand](../../../univer/packages/sheets-sort/src/commands/commands/sheets-sort.command.ts)。它按多关键字比较实际单元格记录，跳过筛选和手动隐藏的行，生成 reorder 映射。[ReorderRangeCommand](../../../univer/packages/sheets/src/commands/commands/reorder-range.command.ts) 包含内容、相关拦截器和自动行高的 undo / redo。固定版允许完整等尺寸合并块等特定场景，本地目前拒绝与任意合并区域相交的排序。

[筛选命令](../../../univer/packages/sheets-filter/src/commands/commands/sheets-filter.command.ts) 的 smart-toggle 在已有模型时删除筛选；新建时单格四向扩展、单行只向下扩展，多行使用原范围。清除条件保留筛选范围，并记录撤销；重新计算调用 mutation，固定源码明确不为此创建 undo / redo。本地此前经快照历史提交，续批已改用既有工作簿 operation 发布派生结果，不改变原内容历史或 modified 标记；实际运行验收后置。

[SheetsFilterService](../../../univer/packages/sheets-filter/src/services/sheet-filter.service.ts) 注册 `SHEET_FILTER_PLUGIN` 资源，按工作簿将各工作表 `FilterModel.serialize()` 保存为 JSON，onLoad 调用 `FilterModel.deserialize` 重建模型并更新活动状态；卸载时释放模型。排序结果通过既有 reorder 内容写入工作表单元格，不依赖额外的排序快照资源。

<a id="sheet-11-12-sort-filter-entry-review--本地真实链路与未接通部分"></a>

### 本地真实链路与未接通部分

[sheet-ribbon.ts](../../packages/office-studio/src/components/spreadsheet/sheet-ribbon.ts) 已有同位置排序菜单和筛选 split。排序五个子项使用升序/降序、`{ extendSelection: true }` 与自定义排序；筛选有清除、重新应用和额外的“筛选条件”面板入口。因此本地常驻根仍为 2，子项为 8，其中 1 个是本地额外入口。未新增根或 UI。

本轮开始时的 [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 存在三项入口差异：排序键采用范围最左列，`sortSelection` 收到 `_extendSelection` 却未使用，筛选 clear / reapply 的禁用判断没有检查条件。主任务已将排序键改为 `parseCellKey(selectedKey.value)!.col`，与 `syncApiSelection` 的 primary 使用同一真实活动单元格来源；已接入 `filterHasCriteria`，按真实条件列数量控制清除和重新应用的状态。

[sheet-number-format.browser.test.js](../../packages/office-studio/tests/sheet-number-format.browser.test.js) 已新增 classic / grid 草稿：在跨列选区内使用非最左活动列排序，检查整行关联、撤销/重做和原生重开；另检查有/无条件及清除后的筛选菜单状态。草稿未运行。本轮入口接线仍待确认的三项为 `_extendSelection` 的连续区域计算、单格/单行 smart filter、自定义排序的保持/扩展/取消范围选择；活动列排序和条件状态已落盘，但未验收。

内容路径经 [FWorksheet](../../packages/office-studio/src/api/facade.ts) 和 [office-studio.ts](../../packages/office-studio/src/api/office-studio.ts) 的注册命令：`sort-range`、`set-auto-filter`、`toggle-auto-filter`、`set-filter-criteria`、`clear-filter`、`reapply-filter`、`configure-filter`。[sort-filter-engine.ts](../../packages/office-studio/src/features/sheet-sort-filter/sort-filter-engine.ts) 保留完整单元格记录、稳定排序、非参与行位置和方向无关的空白末尾；公式引用在清空/写回前统一转换。纯数值排序符合既有派发阈值时使用 [NumericIndexService](../../packages/office-studio/src/features/sheet-compute/numeric-index-service.ts)，其余使用既有 JS 比较路径；本轮没有性能实测或优化结论。

[SheetDataPanel.vue](../../packages/office-studio/src/components/spreadsheet/SheetDataPanel.vue) 使用 antdv-next Form / Input / Select / Checkbox / Switch / Button / Modal，支持现有值/条件筛选和多关键字排序。其模型提交复用 [sheet-data-panel-state.ts](../../packages/office-studio/src/features/sheet-sort-filter/sheet-data-panel-state.ts)，一次 `commitWorkbook` 持有内容历史。公开 `commitWorkbook` 在发布前统一刷新工作表 autoFilter；`getFilteredRows` / `getAutoFilter` 查询也会重算，不能以这些查询结果推断独立 mutation 已保持派生数据一致。

原生 WorkbookModel 保存包含筛选范围、条件、filteredRows、手动隐藏及排序后的单元格记录。[excelViewAdapter.ts](../../packages/office-studio/src/services/excelViewAdapter.ts) 区分筛选与手动隐藏；[workbookAutoFilter.ts](../../packages/office-studio/src/parser/workbookAutoFilter.ts)、[xlsx_filter.rs](../../crates/office-writer/src/xlsx_filter.rs)、[sheet_filter_import.rs](../../crates/office-parser/src/sheet_filter_import.rs) 已有本项目 DTO 和 Office 筛选读写路径。原生重开与已有读写模块不能替代第三方 XLSX 样本和实际 Office 互操作验收。

<a id="sheet-11-12-sort-filter-entry-review--本轮小修与草稿"></a>

### 本轮小修与草稿

`configureFilterFromPanel` 先在隔离 plan 上调用 `setAutoFilter`，同范围时保留并重算原条件；随后直接 `columns = {}`。传入空条件时循环不执行，旧 filteredRows 留在该独立 mutation 的输出中。现在复用 `clearFilter(plan)`，同时清空条件和派生隐藏行，再应用输入中的新条件。生产改动仅为 import 和一行调用，接口及已公开的内容命令没有变化。

公开 `commitWorkbook` 此前已在发布前刷新 filteredRows，因此本轮修正针对独立 mutation 输出的一致性，不宣称已观察到公开清除流程留下隐藏行。

[sheet-data-panel.contract.test.js](../../packages/office-studio/tests/sheet-data-panel.contract.test.js) 新增真实隔离 mutation 草稿：先通过公开命令建立有效筛选，再在原生保存副本上调用真实配置函数，直接断言空条件、空 filteredRows、范围不变、手动隐藏不变、源单元格不变和原工作簿不变。另在既有公开清除草稿中，增加 getter 重算前的实际模型 filteredRows 断言。全部草稿未运行。

本轮仅静态复读差异、固定来源、文档文件链接及限定 `git diff --check`；未运行测试、类型、构建、Rust/WASM、dev、浏览器或性能检查。

<a id="sheet-11-12-sort-filter-entry-review--重新应用筛选主题与现有草稿接线续核"></a>

#### 重新应用筛选、主题与现有草稿接线续核

- [office-studio.ts](../../packages/office-studio/src/api/office-studio.ts) 的 `sheet.command.reapply-filter` 复用 `applyWorkbookOperation`，仍由同一 `refreshAutoFilter` 计算派生行；已有权限及模型发布边界继续执行，保留原公开命令 ID 与 boolean 返回值。移除本次重算产生的内容撤销记录，保留既有 undo/redo 队列和 modified 标记。
- [SheetDataPanel.vue](../../packages/office-studio/src/components/spreadsheet/SheetDataPanel.vue) 的值列表边框和错误文本改为当前 ConfigProvider 的 `colorBorderSecondary` / `colorError`，其余 Form、Checkbox、Select、Modal 和计算路径不变。
- [sheet-data-panel.contract.test.js](../../packages/office-studio/tests/sheet-data-panel.contract.test.js) 的既有真实 Studio 草稿改为验证重新应用后的派生行、undo/redo 队列及 modified 不变，并继续执行清除条件的 redo/undo。
- [sheet-data-toolbar.spec.ts](../../tests/browser/sheet-data-toolbar.spec.ts) 的三个既有浏览器草稿现在经过实际排序菜单或筛选 split 的“筛选条件”子项打开设置；首次筛选先执行真实启用命令，再进入条件面板。[sheet-toolbar-format.contract.test.js](../../packages/office-studio/tests/sheet-toolbar-format.contract.test.js) 的既有声明同步当前筛选主动作、条件子动作及 Data 下的 Pro 分析位置。

上述都是已落盘小修，未执行草稿、类型、构建或浏览器。范围计算方案仍待确认；实际主题、焦点、历史/重开和 Office 验收不由静态接线代替。模块仍为既有应用命令与 Vue 视图；未改变领域计算引擎、Worker/WASM 协议或内存所有权。

<a id="sheet-11-12-sort-filter-entry-review--连续区域复用与待确认方案"></a>

### 连续区域复用与待确认方案

固定 [expand-range.ts](../../../univer/packages/sheets/src/basics/expand-range.ts) 的实际判定如下。公式是否算内容由缓存值或正文决定，不能直接按 `f` 是否存在判断。

| 场景 | 固定源码语义 | 本地方案及差异 |
| --- | --- | --- |
| 空值、样式、公式 | `cellHasValue`（41–47）仅检查 `v` 非 undefined/null/空串或 `p !== undefined`；0、false、空格字符串算内容，样式和 `f` 本身不参与 | 读取模型 `value`；不以 style、display 或 formula 存在性扩展。公式缓存为空时，只有保留的富文本正文可使其算内容 |
| 富文本存在性 | `p` 存在即算内容，包括空正文和 `p: null` | 非空 richText runs、已保存 publicBody 可识别；导入时 absent 与空 runs 已合并，公开 p:null 会清除正文，不能声称完全等价 |
| 合并内部格 | `getMatrixWithSpanInfo` / `hasValueFromMatrixWithSpanInfo` 只借合并主格内容，内部残留值不参与 | 直接使用领域 `mergedRanges` 定位主格；复用矩形命中与合并闭包，不使用 A1 view 的合并适配 |
| 相邻边和空合并 | Left 158 / Right 212 / Up 266 / Down 319 检查相邻整条边；一格有内容即可扩一格并收集合并范围。全边为空时，仅保留与当前范围相交的合并；最后 union | 新函数负责边探测与合并纳入条件，现有合并 helper 只处理已命中集合的矩形闭包，不能把相邻空合并全部纳入 |
| 斜角相邻 | `getExpandedRangeByFastPath`（376）先检查四个角；对应两个方向都启用且角格有内容时，同时扩两个方向，合并角格取锚范围 | 四条边探测前保留角探测；只向下时不检查左右下角 |
| 空种子 | `expandToContinuousRange`（483）没有“种子必须有值”的提前返回；孤立空格不扩，旁边有内容仍可扩 | 保留该实际控制流，不按注释添加空种子提前返回 |
| 方向及稳定性 | 先角探测，再按 up/down/left/right 逐次扩展到稳定，最后 union 收集的合并 | 显式扩展排序、单格筛选四向；单行筛选只向下；多行筛选和不扩展排序保持原范围 |

现有复用点为 [sheet-selection.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-selection.ts) 的 `SheetSelectionState.ranges / activeRangeIndex / primary` 和 `normalizeSheetSelection`，以及 [sheet-range-command.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-range-command.ts) 的 `sheetRangeContainsCell / sheetRangesIntersect / sheetRangesEqual`。[sheet-clipboard-data.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard-data.ts) 的 `expandSheetClipboardRange` 已实现相交合并的反复 union，可复用其合并闭包；它不负责连续数据区域探测。模型范围使用 startCol/endCol，UI 范围使用 startColumn/endColumn，沿用既有选区转换并保留 primary，不重新建立选区模型。

[sheet-selection-navigation.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-selection-navigation.ts) 的 `nextSheetSelectionCell` 是可见格导航；Facade 的 `FSelection.getNextDataRange(direction)` 实际调用该导航。按实际调用链检索，尚未找到等价于固定 `expandToContinuousRange` 的现有 helper。

富文本差异有明确边界来源：[domain/model.ts](../../packages/office-studio/src/domain/model.ts) 的 richText 可选，但 [workbookNormalizer.ts](../../packages/office-studio/src/parser/workbookNormalizer.ts) 无条件归一化为数组；Rust [model.rs](../../crates/office-parser/src/model.rs) 使用 Vec，[parser.rs](../../crates/office-parser/src/parser.rs) 使用 unwrap_or_default，均丢失缺失与显式空 runs 的区别。[sheet-image-public.ts](../../packages/office-studio/src/features/sheet-images/sheet-image-public.ts) 保存对象正文到 metadata.publicBody，包括空 dataStream；p:null 清除该字段。[model-utils.ts](../../packages/office-studio/src/api/model-utils.ts) 的 applyCellValue 先清除旧 publicBody，再应用 p。因此不能用 `richText !== undefined` 把导入的纯样式空格判为有内容。完整存在性对齐还需在这六个真实文件的 DTO、归一化、公开写入与保存边界保留类型化存在性字段，预计另加 60–100 行及边界契约草稿；现存数据无法从空数组反推出该字段，差异仍待验收。

以下为待确认的连续区域接线方案，未实施。路径相对 `packages/office-studio/src/`；生产代码约 215–305 行，富文本存在性保真及草稿另计。

| 文件 | 行数 | 具体改动 |
| --- | --- | --- |
| 新增 `features/sheet-sort-filter/sheet-data-range.ts` | 135–180 | 同一同步纯领域函数供排序与筛选复用，输入 sheet、CellRange 和方向；按缓存值/正文、主格、斜角和整条边探测稀疏内容，复用命中、范围比较及已命中合并集合的闭包，不构造整表稠密矩阵 |
| `components/ExcelWorkbench.vue` | 40–60 | `_extendSelection` 接入共享计算，扩展后同步选区但保留真实活动列；单格/单行筛选按对应方向计算并更新禁用判断；自定义排序保留来源选区和 primary 传入现有面板 |
| `features/sheet-sort-filter/sheet-data-panel-state.ts` | 15–25 | 复用共享计算准备自定义排序的保持/扩展目标，返回既有 CellRange；沿用单次入口校验和既有目标/内容版本协议，不修改排序引擎 |
| `components/spreadsheet/SheetDataPanel.vue` | 25–40 | 用现有 antdv-next Modal / Form 控件表达保持/扩展/取消；确认目标后再进入既有配置，取消不写内容，关闭后按既有工作台焦点链恢复画布 |

后置契约草稿直接覆盖共享真实函数的 0/false/空串、空缓存公式、空种子、合并内部残留值/空合并、仅斜角内容和向下限定；浏览器草稿覆盖三个入口的实际范围、原活动列、取消零写入、历史/重开和主题/焦点。方案未落盘，不能以现有草稿代替这些场景的验证。

上述范围计算属于 sheet-sort-filter 领域层，UI 仅使用结果；大样本计算域、取消、跨 Worker/WASM 传输与内存预算仍需同数据集基准决定。不能以未运行的稀疏方案声称满足性能标准。

列头筛选下拉、颜色与完整日期条件、全部比较/locale、合并和数组公式、关联资源/结构变换、完整权限与协作、主题/焦点/IME、第三方文件和大样本均保持未验收。SHEET-11 / SHEET-12 仍为部分实现。

<a id="sheet-11-12-sort-filter-entry-review--搜索结果的全选与提交"></a>

#### 搜索结果的全选与提交

固定 [SheetsFilterByValuesPanel.tsx](../../../univer/packages/sheets-filter-ui/src/views/components/SheetsFilterByValuesPanel.tsx) 显示当前搜索项的勾选状态和计数；[ByValuesModel](../../../univer/packages/sheets-filter-ui/src/services/sheets-filter-panel.service.ts) 的 `onCheckAllToggled` 和 `apply` 都读取 `_filterItems`，即搜索结果，而非全部 `_rawFilterItems`。[既有固定契约](../../../univer/packages/sheets-filter-ui/src/services/__tests__/sheets-filter-panel.service.spec.ts) 的 `should toggle all applied to searched results` 直接核对这个范围。

本地 [SheetDataPanel.vue](../../packages/office-studio/src/components/spreadsheet/SheetDataPanel.vue) 原本仅用 `matched` 限制显示，点击全选和提交仍读取全部 `values`。搜索“东”后全选提交会把搜索外的“西”也纳入。本批只改两行、三处数据来源：全选使用 `matched`，计数显示匹配项中的已选数量/匹配项总数，值条件仅提交匹配项中已选的原始类型值。没有搜索时 `matched` 等于原候选，条件筛选和现有命令、版本、权限、撤销/保存接口继续沿用。搜索、勾选与全选仍是面板草稿，只有应用才提交模型。

[现有浏览器草稿](../../tests/browser/sheet-data-toolbar.spec.ts) 的搜索后全选、提交范围及提交前零内容/历史变更断言由主线追加，未运行。面板继续使用已有 antdv-next Input、Button、Checkbox 和 Form；本批没有新增控件、业务引擎或 Worker/WASM 协议。SFC、脚本和样式语法、证据链接与限定空白检查已通过，真实主题、焦点、输入法及大样本性能未验收。

保留差异：本地仍是同步单串包含搜索、扁平候选和每页 20 项；固定版使用分词树搜索、500ms 节流和树叶统计。固定版无勾选时禁止应用，本地已有空选择隐藏全部数据行的行为继续保留。清除搜索后的勾选重建，以及 `selectionMode:'exclude' / recordSelection` 在面板中的回读与保存保真尚未补齐，本次不将这些行为标为完成。

<a id="sheet-11-12-sort-filter-entry-review--sort-collapsed-outline-rows-review"></a>

<a id="sheet-11-12-sort-filter-entry-review--2026-11-27-折叠大纲行的排序位置续修"></a>

### 2026-11-27 折叠大纲行的排序位置续修

本次按 DATA / Organization 从排序、筛选到组合及本地分组显示/设置逐项复读。入口、常驻/扩展/上下文分类和命令沿前文及 [SHEET-27 Organization 清点](SHEET-27-outlines.md#sheet-27-outline--2026-11-27-organization-续核)；排序/筛选仍为两根、八个本地子项，本次新增根及子项均 0。`_extendSelection`、单格/单行 smart filter、自定义保持/扩展/取消仍归上述约 215–305 行的待确认方案，没有实施或缩减这些目标。

[固定 sort-range 命令第 73–80 行](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-sort/src/commands/commands/sheets-sort.command.ts#L73) 分别跳过 `getRowFiltered` 与 `getRowRawVisible=false` 的行。[固定 Worksheet 第 923 行](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/core/src/sheets/worksheet.ts#L923) 将 raw visible 委托 RowManager。已读取的 [Pro v1.6.0 outline core ES](../../.research.local/univer-1.6.0/packages/sheets-outline/lib/es/index.js) 中 `Je/Ye/Xe` 在行组折叠/展开时生成 SetRowHiddenMutation / SetRowVisibleMutation；因此固定版折叠行进入上述排序排除链，不能只按普通手动隐藏理解该状态。

本地大纲保留独立 `outline` 与隐藏原因，不把折叠写入 `hiddenRows`。原 [sort-filter-engine.ts](../../packages/office-studio/src/features/sheet-sort-filter/sort-filter-engine.ts) 的 `getSortableRowOffsets` 只查筛选、手动数组/spans 和零高度，遗漏折叠行。这会让隐藏的组内记录参加数值/文本排序，并在可见行位置出现。

现复用 [getSheetOutlineHiddenSpans](../../packages/office-studio/src/features/sheet-outline/sheet-outline.ts)，在唯一行索引入口排除该轴的折叠范围；extent 使用领域 rowCount 或既有 Office 缺省上限。数值输入的 destinationOffsets 和一般比较的完整 permutation 共用该结果，非参与行仍保留原位置。展开行组后重新参与；列组折叠不屏蔽行。没有新建大纲模型、隐藏数组或第二套排序算法。

真实写入沿 FWorksheet.sortRange → sheet.command.sort-range → 原范围权限/revision 校验 → sortRange → commitWorkbook。组状态、手动隐藏、源单元格完整记录和原内容历史/内部保存链保留；本批未处理其他关联资源变换的既有缺口。生产只改 sort-filter-engine.ts，增量 **+7/-1**；现有行循环展开以保持条件可读，无新增模型、公共 API、命令 ID、Worker 控制 DTO 或 WASM 内存协议。

[原排序契约草稿](../../packages/office-studio/tests/sheet-sort-filter-engine.contract.test.js) 新增 1 声明，直接使用真实构造器与实现，覆盖折叠行组/列组、数值准备与一般比较、完整索引、同时存在的筛选/手动/零高度隐藏、组内公式和 metadata、展开后参与。[原数字格式浏览器草稿](../../packages/office-studio/tests/sheet-number-format.browser.test.js) 沿已存在的排序 fixture 新增 1 个 test.each 声明、classic/grid 两个计划用例：通过真实排序菜单执行，检查可见整行重排、折叠/手动隐藏行记录与组状态不变，一次内容历史、undo/redo 和内部模型保存重开。没有新增测试文件、fixture 或产品测试接口。

本批四文件为排序引擎、上述两份原草稿和本页。当前排序契约 **10 声明/10 计划**；数字格式浏览器 **32 声明/39 计划**（25 个直接声明、6 个两例 test.each、1 个两例外层 for），本批合计新增 2 声明/3 计划，全部运行 0。数值契约检查真实索引准备和展开，没有执行 Worker/Rust/WASM；浏览器草稿使用小样本，不能据此宣称大样本或性能达标。

本批没有 UI 变更，实际入口、菜单和 Canvas 输入沿用现有 antdv-next / ConfigProvider。只完成源码/diff 回读、来源和声明/计划计数；统一语法/引用收尾由主线执行。测试、类型检查、构建、dev、浏览器、Rust/WASM、Office 文件及基准全部后置。真实主题/焦点/IME、两渲染后端、全部权限与关联资源、Office/协作保真和大样本仍 **未验收**；内部保存重开草稿不替代 XLSX 独立重开。

---

<a id="sheet-11-date-tree-compound-2026-11-29"></a>

<a id="sheet-11-date-tree-compound-2026-11-29--sheet-11日期候选树与复合条件"></a>

## SHEET-11：日期候选树与复合条件

日期：2026-11-29。固定来源 `E:\rust_test\univer`，Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。续接[筛选表头/颜色/合并记录](SHEET-11-12-filter-sort.md#sheet-11-filter-header-color-2026-11-28)，复用现有全部入口清点和筛选命令。本批状态为**已落盘、未验收**。

<a id="sheet-11-date-tree-compound-2026-11-29--固定来源与合同"></a>

### 固定来源与合同

| 来源 | 已核实行为 |
| --- | --- |
| `packages/sheets-filter-ui/src/worker/generate-filter-values.service.ts::getFilterTreeByValueItems` | 日期格式且包含年/月/日部分的候选，按年→月→日分组；同日保留多个 `originValues`，按原始行记录计数；纯时间不生成日期树；月份/日期按数字排序 |
| `packages/sheets-filter-ui/src/services/util.ts::searchTree` | 搜索按空白拆关键词、忽略大小写，关键词间 OR；父节点匹配保留其全部后代，子树匹配保留祖先路径并重算当前计数 |
| `packages/sheets-filter-ui/src/services/sheets-filter-panel.service.ts::ByValuesModel` | 组节点操作影响叶节点；提交把选定日期叶的 `originValues` 展开成普通值筛选，不新增持久日期树；候选忽略本列条件、排除其他列已拒绝的行；从有实际拒绝行的颜色/条件切到值筛选时清空勾选 |
| `packages/sheets-filter/src/models/types.ts::ICustomFilters` | 一条或两条 customFilters，`and:TRUE` 表示 AND，缺省表示 OR；不嵌套 customFilters |
| `packages/sheets-filter/src/models/filter-model.ts::customFilterFnFactory` | 一条原谓词直接使用；两条短路 AND/OR，仍使用同一条件工厂和原始单元格值 |
| `packages/sheets-filter-ui/src/models/conditions.ts::FilterConditionItems.CUSTOM` | 两行独立条件及 AND/OR；两行 None 清除列条件，一行 None 则使用另一行的单条件 |
| `packages/sheets-filter-ui/src/views/components/SheetsFilterByConditionsPanel.tsx` | 自定义条件编辑器复用原字段、Radio AND/OR 与比较值输入；不是新增 Ribbon 常驻根 |
| `packages/sheets-filter/src/models/custom-filters.ts`、`packages/core/src/common/regexp/escape.ts::createFromWildcard` | 文本匹配锚定，`*` 任意数量字符、`?` 一个字符；其他正则字符按字面，缺省忽略大小写；固定版 `~` 是普通字符，不冒称它已有 Office 转义语义 |

常驻 Ribbon、扩展、溢出与上下文根增量均为 **0**。本地沿用前批 Sheets 常规根 **72** 的分类口径；本批仅增加现有筛选面板中的“自定义复合条件”模式和运行态日期树节点。日期树节点数量随数据变化，不能算新增函数或功能验收数量。

<a id="sheet-11-date-tree-compound-2026-11-29--真实实现"></a>

### 真实实现

[sheet-data-panel-state.ts](../../packages/office-studio/src/features/sheet-sort-filter/sheet-data-panel-state.ts) 在已有合并列遍历和其他列筛选结果上派生候选，增加实际记录计数和可选日历日。日期识别使用已有 `resolveSheetCellStyle`、`classifySheetNumberFormat` 与 `excelSerialToDateTimeParts`，支持继承的日期格式和工作簿 1900/1904 日历；纯时间、持续时间、文本、无效序号和 rich body 继续作为普通值。原始 `CellScalar` 和筛选 key 不改，格式化文本仅用于搜索和显示。

[sheet-filter-value-tree.ts](../../packages/office-studio/src/features/sheet-sort-filter/sheet-filter-value-tree.ts) 是独立纯服务，负责年/月/日树、同日多时间集合、组计数、月名 locale、搜索路径、完整/部分勾选和整组开关。键使用独立 `date:`/`value:` 命名空间，普通文本“2024”和日期年节点不冲突。日节点可处于部分勾选，保留同日不同原始时间的独立身份。

[SheetDataPanel.vue](../../packages/office-studio/src/components/spreadsheet/SheetDataPanel.vue) 用 `antdv-next` Tree 呈现含日期的候选列，复用 Form、Input、Button 和主题；普通列保留原 Checkbox 分页。Tree 使用真实原值集合控制 checked/halfChecked，搜索、全选/全不选和手动展开仅改变草稿；确认时把当前选中叶值展开成 `SheetValueFilter.selectedItems`，不保存组件树。已有 include/exclude 值规则按同一已注册谓词回显勾选，不能把排除日期显示为已选。

共享模型由主线增加 `SheetCompoundFilter { kind:'compound'; join:'and'|'or'; conditions:[SheetConditionFilter] | [SheetConditionFilter,SheetConditionFilter] }`。本子任务的 [sort-filter-engine.ts](../../packages/office-studio/src/features/sheet-sort-filter/sort-filter-engine.ts) 在唯一现有筛选引擎中校验 1–2 条、合法 join、非嵌套 condition、有限标量和布尔 caseSensitive，再用原 `matchesCondition` 短路合成。数据、样式、手动隐藏和范围资源保持原模型，未另建权威引擎。

[sheet-filter-condition-draft.ts](../../packages/office-studio/src/features/sheet-sort-filter/sheet-filter-condition-draft.ts) 负责显式类型/第二边界/大小写草稿与领域条件转换。[SheetFilterConditionFields.vue](../../packages/office-studio/src/components/spreadsheet/SheetFilterConditionFields.vue) 用 Ant Form.Item、Select、Input、Checkbox 呈现每条条件；父面板用 RadioGroup 连接两行。无效数值在提交前失败并保留两行草稿。None 的降阶/清除与固定来源相同。

[sheet-filter-wildcard.ts](../../packages/office-studio/src/features/sheet-sort-filter/sheet-filter-wildcard.ts) 为现有字符串 equals/doesNotEqual、contains/doesNotContain、beginsWith/endsWith 补上固定 `*`/`?` 匹配，同一规则可作为复合子条件。保留本地已公开的每条 `caseSensitive` 扩展。正则元字符作为字面，不将任意输入当正则表达式。

面板继续调用已有 `sheet.command.configure-filter`，两条条件、日期集合及其他列条件一次发布。打开、搜索、分组开关、取消和失败均不写内容历史；权限/内容版本/owner/取消复用前批 `useSheetSortFilterWorkbench` 与主线统一 filter command context。组字期间保留 Ant Input，禁用改变规则、列、连接方式和提交，Enter 不重新载入并清空字段。共享 parser、native 快照、Rust customFilters/Office 来源由主线接入，不把本子任务的前端草稿当作 Office 验收。

<a id="sheet-11-date-tree-compound-2026-11-29--草稿与静态检查"></a>

### 草稿与静态检查

本子任务新增 **19 个 test 声明**：

- [sheet-filter-value-tree.contract.test.js](../../packages/office-studio/tests/sheet-filter-value-tree.contract.test.js)：7 条，覆盖同日多时间、部分选择、父/子树搜索、继承日期格式、时间/持续时间排除、1900 伪闰日/1904 纪元、合并计数及 include/exclude 回显。
- [sheet-filter-compound.contract.test.js](../../packages/office-studio/tests/sheet-filter-compound.contract.test.js)：6 条，覆盖 AND/OR/空白/错误、不可变捕获、非法嵌套和数目、None 降阶、类型/二边界恢复及通配符。
- [sheet-data-panel.contract.test.js](../../packages/office-studio/tests/sheet-data-panel.contract.test.js)：追加 3 条，覆盖复合条件一次历史/撤销重做/native 重开，日叶展开原时间值、重开重建日期树，以及公开值筛选拒绝对象/非有限值/undefined/稀疏成员且保持原 filter、完整模型和 undo/redo。有效的 null/string/boolean/finite number 及 selectionMode 保持。
- [sheet-data-toolbar.spec.ts](../../tests/browser/sheet-data-toolbar.spec.ts)：追加 3 条，覆盖真实双条件 Form 失败草稿/AND/OR/回显，日期树取消/搜索/原值提交，以及 composition/Enter 保留草稿。

上述草稿**全部未运行**。已对 11 份代码/草稿进行 TypeScript `createSourceFile` 与 Vue parse/compileTemplate 的只读语法解析，11 段脚本、2 份模板、47 条本地引用路径无错误；其中发现并修复新字段组件一处动态 label 的反引号缺失。本批没有执行测试、类型检查、前端构建、浏览器、Office 或性能。主线应在交接后记录最终全局静态结果；主线针对用户报告执行的 Rust/WASM 打包不由本记录代替或重复。

主线复核后，`normalizeCriteria` 的 values 分支补充逐成员有限标量验证，使用迭代器同时拒绝稀疏数组中的 undefined，不只验证数组外壳。原 selectionMode、recordSelection 与日期上下文保留；拒绝发生在候选发布和内容历史之前。该追加的生产/草稿两文件再做只读语法检查，运行验证仍为 0。

<a id="sheet-11-date-tree-compound-2026-11-29--差异与继续项"></a>

### 差异与继续项

- 固定日期树代码以原始值 truthy 判断排除 serial 0；本地按 Office 日期系统和项目已有序号合同，保留 1904 serial 0→1904-01-01，1900 serial 0 的日 0 保持普通数值。该差异单独保留，不称完全复刻该上游边界。
- 日期树是候选的展示分组。本地保留数字/文本/逻辑值身份，故底层规则仍按项目已有 typed 值语义过滤；不能用分组完成推断所有 Univer 字符串/空值/数值转换完全相同。
- 本地复合子条件允许已公开的 between/notBetween/isError 等既有操作符；固定自定义编辑器二级列表排除需要两个参数的 between/notBetween。复杂组合无法对应两条原生 Office customFilter 时，完整规则依赖项目精确快照及明确来源诊断，不能声称所有组合都原生等价。
- 固定 `~` 字面与 Office `~*`/`~?` 转义有差异；主线负责保留无法投影的原生来源/实际隐藏行。完整 literal 通配符模型和真实外部编辑往返仍需后续实现/验收。
- 固定无勾选时不允许提交值筛选，而本项目原有 API/面板支持空集合隐藏全部数据；该既有行为本批保留，不以日期树改写兼容契约。颜色/条件→值的拒绝行初始状态已按来源清空勾选，原显式全不选仍可提交。
- 当前仍用现有 Modal 承载面板；固定列旁浮层、完整条件转换边界、结构化表专属入口、复杂 Pro 交互与真实 Windows IME/主题/权限/Office 场景保持未验收。
- 候选和组合谓词复用现有 TypeScript 路径；大型数据的 Worker/Rust 热点、取消与真实性能基准继续保留，不宣称已优化或已达标。

该批不提升 SHEET-11 或其他 65 组的验收状态，完整 Univer/Pro 目标继续推进。

---

<a id="sheet-11-filter-header-color-2026-11-28"></a>

<a id="sheet-11-filter-header-color-2026-11-28--sheet-11筛选表头入口与颜色条件续接"></a>

## SHEET-11：筛选表头入口与颜色条件续接

日期：2026-11-28。固定参考 `E:\rust_test\univer`，Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。本记录续接[工作台记录](WORKBENCH-CONTINUATION-2026-11-28.md)和[连续区域/面板 owner](SHEET-11-12-filter-sort.md#sheet-11-12-continuous-range-2026-11-28)，复用既有入口清点，状态为**已落盘、未验收**。

<a id="sheet-11-filter-header-color-2026-11-28--固定源码与入口"></a>

### 固定源码与入口

| 来源 | 已核实的契约 |
| --- | --- |
| `packages/sheets-filter-ui/src/menu/schema.ts` | DATA / ORGANIZATION 下筛选根 `order:1`，grid `row:2,column:1`；清除/重算分别为已有子项 `order:0/1`，不是本批新增根 |
| `packages/sheets-filter-ui/src/views/widgets/filter-button.shape.ts` | 图标尺寸 16、padding 1，激活态区分已有条件 |
| `packages/sheets-filter-ui/src/views/render-modules/sheets-filter.render-controller.ts` | 在实际筛选范围首行、每列右侧放置控件；纵向位置取单元格对齐；文本 `rightOffset:16`；不是工作表 A/B/C 列标按钮 |
| `packages/sheets-filter-ui/src/commands/operations/sheets-filter.operation.ts` | `sheet.operation.open-filter-panel` 参数 `{unitId,subUnitId,col}`；打开前结束单元格输入；`sheet.operation.close-filter-panel` 只改变面板状态 |
| `packages/sheets-filter/src/models/types.ts`、`models/filter-model.ts` | VALUES / COLORS / CONDITIONS；颜色条件支持 `cellFillColors:(string\|null)[]` 与 `cellTextColors:string[]`，填充字段存在时优先；null 是默认无填充，默认文字黑色 |
| `packages/core/src/sheets/worksheet.ts` | `getComposedCellStyle` 合成缺省/行列/主题/单元格样式，并通过 `getCell` 读取拦截后的单元格 |
| `packages/sheets-filter-ui/src/services/sheets-filter-panel.service.ts::ByColorsModel` | 候选颜色排除其余列已过滤的行；填充和文字勾选互斥；同类允许多色；无勾选提交时清除此列条件 |
| `packages/sheets-filter/src/models/filter-model.ts::FilterColumn.calc`、`packages/core/src/sheets/worksheet.ts::iterateByColumn` | 合并单元格按锚点判定，失败时隐藏完整 rowSpan；横向合并内部列仍读取左侧锚点；从合并内部行开始遍历时跳过该组 |
| `packages/sheets-filter/src/facade/f-range.ts::createFilter`、`commands/commands/sheets-filter.command.ts::SetSheetFilterRangeCommand`、`commands/mutations/sheets-filter.mutation.ts::SetSheetsFilterRangeMutation` | 公开 createFilter 原样传递 range，set-range 只拒单行、不自动扩展合并边界；因此合并组跨 ref.endRow 时 cachedFilteredOut 可以包含 ref 外的尾部行 |

固定筛选根、清除与重算子项已在[原顶部清点](TOP-RIBBON-PARITY-CHECKLIST-2026-11-21.md)和[Sheets 来源清点](SHEET-RIBBON-SOURCE-INVENTORY-2026-11-21.md)登记。本批常规 Ribbon 根增量 **0**，使用原 72 根基线；表头控件数量由当前筛选列和可见 pane 派生，单列在其所属 pane 呈现一次，不另计作常驻 Ribbon 根。

<a id="sheet-11-filter-header-color-2026-11-28--已落盘链路"></a>

### 已落盘链路

- [sheet-filter-header.ts](../../packages/office-studio/src/features/sheet-sort-filter/sheet-filter-header.ts) 从同一 Canvas 几何派生可见按钮、缩放、冻结、裁剪和条件激活态。[SpreadsheetCanvas.vue](../../packages/office-studio/src/components/spreadsheet/SpreadsheetCanvas.vue) 使用 `antdv-next` Button/Tooltip，点击保留原选区，组字/权限/宿主失效时禁用。编辑中的按钮位于输入覆盖层之上；填充柄保持原更晚的同级层序，沿用原捕获处理。
- [scene.ts](../../packages/office-studio/src/rendering/spreadsheet/scene.ts) 对实际筛选表头保留 16px 的文本空间，标签/文本均使用收窄后的内容矩形；筛选表头不再向右溢出绘制内容。正文/其他行不改变。
- [sheet-filter-panel-commands.ts](../../packages/office-studio/src/api/sheet-filter-panel-commands.ts) 注册固定 open/close operation，支持公开 `subUnitId/col` 和本地 `sheetId/column` 一致性校验。editor owner 按 Studio/unit 隔离；替换、关闭文档、卸载与 dispose 释放；无实际 host 时返回 false。句柄执行绑定版本、历史 generation、用户与 owner，拒绝观察事件重入后的旧请求。打开和按钮禁用态共用 `sheetFilterPermissionRanges`，覆盖 ref 外相交合并尾部的保护范围。
- [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 绑定真实 editor，点击相应列后打开该字段。公共 operation 和鼠标入口均通过现有 `finishEdit`；组字或提交拒绝时保留输入，不打开新面板。面板关闭和打开不写内容历史。
- [SheetDataPanel.vue](../../packages/office-studio/src/components/spreadsheet/SheetDataPanel.vue) 声明并使用 `initialColumn`，以现有 Ant Form/Select/Checkbox 增加颜色模式，填充/文字互斥、多色勾选、无勾选清除。组字期间 Enter 不重新读取并清空字段，字段切换与提交被守卫；文本输入仍交给 Ant Input 的原生组字桥。
- [sheet-filter-colors.ts](../../packages/office-studio/src/features/sheet-sort-filter/sheet-filter-colors.ts) 合成继承/主题/直接样式，复用原 `conditionalFormatStyleAt`、`conditionalFormatFormulaAt` 和 `evaluateFormula` 读取派生颜色，不另建条件格式或公式引擎，不把显示颜色写入单元格。
- [sort-filter-engine.ts](../../packages/office-studio/src/features/sheet-sort-filter/sort-filter-engine.ts) 颜色规则参与已有行可见性谓词，保留 fill 优先、null、默认黑色与空 API 数组的语义。getter、排序准备、刷新与设置入口接受可选整本 Workbook 上下文，避免读回时丢失工作簿缺省样式；共享调用点由主线接入。
- [sheet-data-panel-state.ts](../../packages/office-studio/src/features/sheet-sort-filter/sheet-data-panel-state.ts) 值/颜色候选排除其余字段条件，忽略当前列自身条件。确认仍用已有 `sheet.command.configure-filter` 和候选模型，一次提交范围及全部列条件，复用权限、内容事件、撤销和 native 保存。
- [sheet-filter-column.ts](../../packages/office-studio/src/features/sheet-sort-filter/sheet-filter-column.ts) 复用一份列遍历契约，读合并锚点、跳过垂直内部行、返回完整 rowSpan。引擎按各列失败行求并集，保留手动隐藏等其他原因；横向合并内部列读取左锚点，不把内部脏值当实际内容。值候选只要组内有一行未被其他列排除就保留；颜色候选按固定 `skipNonTopLeft=true` 仅取顶左候选及其首行的其余列状态。

跨 ref 末行的合并组仍保持原 `filter.range`，隐藏行缓存保留完整组，不缩短或悄悄改写数据区域。主线同步 TypeScript/Rust 精确缓存边界，仍拒标题行、重复行和 Office 绝对越界，writer 继续检查显式 rowCount；criteria 列和数据 ref 的边界没有放宽。

颜色模型与 parser 归一化、Rust/Office 原生 `colorFilter`/dxf、精确来源保留和共享导出由主任务协调；该部分不以本 UI 记录代替 Office 往返验收。

<a id="sheet-11-filter-header-color-2026-11-28--测试草稿和实际检查"></a>

### 测试草稿和实际检查

新增 [sheet-filter-color-header.contract.test.js](../../packages/office-studio/tests/sheet-filter-color-header.contract.test.js) 十一个声明：原颜色/表头/快捷键六项，再补垂直/横向合并、跨 header/ref 边界、组内候选差异和独立权限 footprint 五项。新增 [sheet-filter-panel-commands.contract.test.js](../../packages/office-studio/tests/sheet-filter-panel-commands.contract.test.js) 四个声明：真实列/无内容副作用、owner/目标校验与销毁、观察事件重入拒绝及受保护合并尾部拒绝打开。现有 [sheet-data-panel.contract.test.js](../../packages/office-studio/tests/sheet-data-panel.contract.test.js) 加颜色、跨 ref 合并两条历史/重开草稿；[sheet-data-toolbar.spec.ts](../../tests/browser/sheet-data-toolbar.spec.ts) 加一条真实表头点击、多色/互斥、历史及原选区草稿。

同批公式 UI 接线新增两个浏览器声明，见下节。合计本子任务新增 **20 个 test 声明**（17 个模型/命令/契约、3 个浏览器），并调整既有公式菜单及参数表单草稿；循环展开的计划场景不混作已执行数。

已执行局部 `git diff --check`，当时通过；最终全局语法/引用/文档检查由主任务在交接后统一记录。**运行测试、类型检查、构建、Rust/WASM、dev、浏览器、Office 和性能均未执行**，不提升功能验收状态。

<a id="sheet-11-filter-header-color-2026-11-28--同批-sheet-09-公式-ui-接线"></a>

### 同批 SHEET-09 公式 UI 接线

主线实现自动范围 planner 和批量命令后，本子任务将分类菜单改接固定 `formula-ui.operation.insert-function` / `{value:name}`。原 `sheet.operation.insert-function` UI alias 复用相同 editor 句柄；“插入函数”参数 Form 继续保留为明确入口，不再替代分类选择的自动引用行为。

真实 host `registerSheetFunctionEditor` 在 open 时恢复并精确核对当前逻辑范围/主格，映射合并主格后创建现有公式输入会话；未闭合 `=FUNC(ref` 保留给用户编辑。batch 后同步当前模型视图，已有输入会话仅在编辑格内容变化等真实冲突时失效，其他格的 batch 不因 revision 改变被取消。原内容历史/保存与 Input/IME 桥沿用。

[sheet-function-shortcuts.ts](../../packages/office-studio/src/components/spreadsheet/sheet-function-shortcuts.ts) 按 `QuickSumShortcut` 和 `whenSheetEditorFocused` 实现 Windows Alt+=、Mac Cmd+Alt+=，仅在 Canvas 获焦且单元格编辑器未激活时派发，排除组字和其他修饰键。既有快捷键面板和 SUM 菜单元数据同步。

[sheet-ui-ribbon.contract.test.js](../../packages/office-studio/tests/sheet-ui-ribbon.contract.test.js) 核对固定命令/对象 DTO；[sheet-toolbar.spec.ts](../../tests/browser/sheet-toolbar.spec.ts) 保留显式参数 Form 的求值/历史/重开场景，另加分类批量总计的一次历史和 Alt+= 未提交输入/确认草稿。没有新增唯一函数算法或分类根；主线 planner/API 的测试和差异单独记录。

<a id="sheet-11-filter-header-color-2026-11-28--仍需继续的目标"></a>

### 仍需继续的目标

- 真实浏览器中的按钮命中、冻结/滚动/缩放、明暗/弹层主题、焦点与 Windows IME，以及前轮填充柄修复的交叉回归尚未验收。
- 本地使用现有排序/筛选 Modal；固定版为列旁浮动面板。位置及外观有明确差异，不能声称已复刻浮层交互。
- 值候选日期分组树、完整复合条件、结构化表自身的全部表头控件及跨资源行为继续保留缺口；合并的范围外缓存、权限及 Office 交叉场景尚未运行验收。上游未用的 DynamicFilter/Top10 类型不能作为已支持证明。
- 颜色比较当前明确覆盖常用 hex/RGB 与原始同名字符串；全部 CSS 颜色等价、源主题/条件格式各分支和外部 Office 修改的往返必须继续补样本。
- 颜色投影复用已有 TypeScript 计算路径；大型筛选/条件规则热点的 Worker/Rust 分派、取消与同数据集性能测量尚未完成，不宣称已优化。
- 完整函数/数组/高级公式、Pro 深层行为和其余 65 个功能组继续按全局清单推进，本批不是完整功能交付。

<a id="onlyoffice-quick-sort-2026-12-04"></a>

## ONLYOFFICE 普通排序的区域决策（2026-12-04）

状态：**已实现未验收**。本节替代 OO-SORT-01 中“普通排序入口只接受两行、需要手动另点扩展”的旧开发描述，不提升 SHEET-12 或其余功能组的验收状态。

上游固定 `ONLYOFFICE/web-apps@f79972a400c3a696490094961772d1f86fac1b82`：`apps/spreadsheeteditor/main/app/controller/Toolbar.js::onSortTypeCallback` 从 `asc_sortCellsRangeExpand` 的四种结果分别执行扩展/当前区域/选择框/受保护提示；选择框取消不调用排序。继续定点追踪 web-comp 固定 `99dbe255893b82fba46b82b337c571eb7d41f668` 中 9.4.0 build 129 的 `public/packages/onlyoffice/9.4.0-develop/sdkjs/cell/sdk-all-min.js`（`asc_sortCellsRangeExpand → XJj → ock`）及 `sdk-all.js::prototype.ock`：单格默认允许扩展；显式二维矩形保持原区域；单列或单行仅在候选含相邻列时请求用户选择。两个来源版本不同，只将可读分支作为该行为的证据，不宣称私有接口跨版本兼容。

上游许可证来源为 web-apps 根 `LICENSE` 及 SDK 文件头。本批仅参考可观察分支，在本项目现有数据区域、权限、命令和历史上独立实现；未复制 SDK、字体、Backbone/Common.UI 组件或第二套内容引擎，没有新增依赖。

入口复用现有 DATA → 数据整理 → 排序菜单，classic 菜单顺序为升序、扩展升序、降序、扩展降序、自定义排序；grid 根位置仍 row 1 / column 1。普通两子项不再因仅选中一个单元格禁用；多选区、编辑/组合输入、绘图焦点、宿主失活及权限仍经原共同能力判断。常驻/扩展/溢出/上下文根增量均为 0；菜单两普通子项沿用原 ID，显式扩展两子项和自定义入口继续可调用。另有本批主线分列根增加，计数与来源由 OO-SPLIT 专题记录，不混作本节排序新增入口。

实际生产链：

- [sheet-quick-sort-range.ts](../../packages/office-studio/src/features/sheet-sort-filter/sheet-quick-sort-range.ts) 返回原区域、扩展候选、是否确认及已有 auto-filter 标题状态。普通单格用连续数据区域，显式二维矩形保持当前区域；单列旁有相关列时请用户选择。`extendSelection:true` 仍可强制扩展，显式 false 保持精确原范围；公开 `FWorksheet.sortRange` 的显式范围契约没有改变。
- [use-sheet-sort-filter.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-sort-filter.ts) 先捕获 Studio/unit/sheet、用户、内容版本、历史 generation、真实选区签名和 owner 生命周期。扩展目标有额外 edit/view 检查；相邻列不能写时仍可选择当前可写选区。确认前不写内容或选区；取消/失活/关闭释放等待请求。确认后再次核对 owner，再发布合法范围并调用同一 `FWorksheet.sortRange → sheet.command.sort-range`。已有结构表继续走自身单一排序命令，标题/汇总行规则保持。
- 已有 auto-filter 范围内的普通排序使用其完整记录宽度，向既有排序服务传 `hasHeader:true`，不会将真实筛选标题行当数据。没有筛选的普通区域尚未推测任意标题文本，不能据此宣称已对齐全部自动标题推断。
- [SheetQuickSortRangeDialog.vue](../../packages/office-studio/src/components/spreadsheet/SheetQuickSortRangeDialog.vue) 使用 Ant Modal/Form/FormItem/RadioGroup/Radio/Button 和主题 token，提供默认扩展、仅当前选区及取消。区域受保护时说明原因；组字期间防止取消或提交覆盖输入。局部对话框选择是临时视图状态，没有另建撤销栈。
- [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 装配对话框并将“未指定扩展策略”和“显式 false”分开传递；[sheet-ribbon.ts](../../packages/office-studio/src/components/spreadsheet/sheet-ribbon.ts) 两普通子项复用同一命令和能力。真正的排序继续进入一份候选事务、内容历史和已有保存/重开/Office writer。

草稿与检查分别记录：

- [sheet-data-range.contract.test.js](../../packages/office-studio/tests/sheet-data-range.contract.test.js) 新增 2 个声明，覆盖单格、二维范围、单列确认、精确范围覆盖、筛选标题和非法参数；原纯区域算法的既有草稿保留。
- [sheet-quick-sort-host.contract.test.js](../../packages/office-studio/tests/sheet-quick-sort-host.contract.test.js) 新增 7 个声明、循环展开 8 例，覆盖扩展/只当前列、取消、真实一条历史/撤销重做/保存重开、受保护邻列、旧内容版本、owner 失活以及筛选标题。
- [sheet-data-toolbar.spec.ts](../../tests/browser/sheet-data-toolbar.spec.ts) 新增 2 个声明、循环展开 3 例，覆盖普通菜单真实打开、取消后模型/历史/选区保持、两种选择和单格直接扩展。

以上草稿均**未运行**。当前仅允许只读语法/引用/diff/来源检查；没有执行测试、类型检查、前端构建、Rust/WASM、dev、浏览器、Office 往返或性能测量。复杂合并边界、自动标题推断、空缓存公式的数据区域身份、受保护排序的细分 Office 语义、筛选/表格跨资源引用、真实焦点/IME/主题及大样本行为继续未验收或待对照；没有性能改进声明。ONLYOFFICE 的其余功能和原完整目标继续推进。

<a id="onlyoffice-remove-duplicates-2026-12-04"></a>

### ONLYOFFICE 删除重复项：生产链路与未验收边界

2026-12-04 续查固定 web-apps 的 `DataTab.js:405–443` 与 `RemoveDuplicatesDialog.js`：进入前先判断扩展选区，弹窗提供标题行、列选择、全选/部分选择以及确定/取消，最终 `asc_getRemoveDuplicates` / `asc_setRemoveDuplicates` 进入 SDK。本地对应入口和生产链现已补入，状态为**已实现未验收**，不以按钮或草稿存在提升验收状态。

封装仓库已缓存的 9.4.0 build 129 Cell SDK 定点符号链：`sdk-all-min.js` 的公开别名 `asc_getRemoveDuplicates → nyj → Dbk`、`asc_setRemoveDuplicates → NIj → vSk`；`sdk-all.js:11159–11166` 的 `Dbk/vSk` 负责表/筛选区选择、合并限制、重复行识别、原子历史和结果计数。`vSk` 保留每组首次出现的行，按原顺序将保留行压缩至选区顶部，清空重复行后重排选区内记录；不会删除选区外整行。结构表还会缩小表区域，撤销/取消恢复原选区。

比较路径 `Qq(...).kja → cell.pa → jYd → $9a` 使用格式化后的单元格文本；后续选中列以严格文本相等比较。最终格式、大小写、日期/错误/公式缓存、隐藏行和筛选条件仍须用标准 Office 样本验收，不能简单用原始值 `Set` 代替。上游首列分桶使用普通对象，本地适配应使用无原型字典或 Map，避免 `__proto__`、`constructor`、`hasOwnProperty` 作者文本影响键表。现有普通排序只移动完整 cell record，其跨范围资源语义亦需继续核对。

另追踪 `sdk-all.js:8850–8851` 的 `hyf`：前两行共同非空列的值类型不同就建议标题行；本地 UI 复用此判据，用户可切换，API 显式 `hasHeader` 保持确定语义。表格使用自身标题/汇总配置。`vSk` 清空重复区间后调用 `AXe` 重排，公式随行移动；本地使用既有引用转换器，不引入 SDK 运行时或第二模型，没有直接复制 embedded SDK 代码。

生产落点与适配：

- [sheet-remove-duplicates.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-remove-duplicates.ts) 从实际数字格式、地区与日期系统取得比较文本，再构建精确字符串字典；Rust [remove_duplicates.rs](../../crates/office-compute/src/remove_duplicates.rs) 对多列字典 ID 稳定去重，哈希碰撞后逐键验证，保留首次行。大小写、空白、特殊对象键名均保留，比较不依赖 JS 对象属性。
- Worker 只返回递增源行索引。一次候选事务搬移完整 cell record、富文本、链接与格式，平移保留行公式，清除选区尾部；表头、选区外列及下方内容不移动。结构表收缩、汇总行移动，汇总公式按尾部范围缩短；数据验证、条件规则、区域主题使用行映射，筛选复用现有服务刷新。跨行/部分合并和 spill 冲突在提交前拒绝；所有合并组合仍需原生样本核对。
- [sheet-remove-duplicates-commands.ts](../../packages/office-studio/src/api/sheet-remove-duplicates-commands.ts) 注册 `sheet.command.remove-duplicates`，复用 view/edit 权限、user/unit/revision/history/locale/参数签名与输入 owner 守卫。命令 DTO 拒绝访问器和异常数组属性，准备/Worker/提交共用单一截止时间。取消、超时、旧版本、权限撤销在发布前失败，不发布半成品。
- `FRange.removeDuplicates({ columns?, hasHeader? })` 进入同一异步命令，`columns` 为绝对工作表列号，缺省选择全部列；结果含 `changed/removedCount/remainingCount/range`，命令事件取消返回 false。模型变更发送既有 `SheetValueChanged`；入口注册和编辑器 owner 均有 dispose。
- [SheetRemoveDuplicatesDialog.vue](../../packages/office-studio/src/components/spreadsheet/SheetRemoveDuplicatesDialog.vue) 和 [宿主](../../packages/office-studio/src/components/spreadsheet/use-sheet-remove-duplicates.ts) 使用 Ant Modal/Form/FormItem/Checkbox/Radio/Button/Progress/Alert，提供扩展/保持、标题、全选/部分选中、取消及真实计算进度。切换文档、选区、用户、输入状态或关闭宿主释放任务，焦点按 owner 恢复。

入口清点：新增 **1 个常驻 Data 根入口**，插件扩展/独立溢出/上下文根增量均 0；窄屏时由既有 Ribbon 溢出呈现同一入口。位置为 DATA → organization → 删除重复项，classic 在分列后，grid row 1 / column 3。原分组根与分列重叠的 row 2 / column 2 调整到 row 2 / column 3，明细菜单为 row 1 / column 4。对话框固定控件为范围二选一（仅存在扩展候选时）、标题勾选（表格固定）、全选与 N 个键列勾选、确认和取消；不能把动态 N 当功能完成数。禁用条件包括宿主失活、编辑/IME、绘图焦点、多区域、范围/表格冲突、view/edit 权限和忙状态。

未运行草稿：[模型/命令/Facade](../../packages/office-studio/tests/sheet-remove-duplicates.contract.test.js)、[Worker/所有权](../../packages/office-studio/tests/remove-duplicates-compute.contract.test.js)、Rust kernel/binding，以及 [工作台浏览器](../../tests/browser/sheet-data-toolbar.spec.ts)、[真实 WASM→XLSX 保存重开](../../tests/browser/production-office-io.spec.ts)。覆盖稳定首次、格式化值、表头/汇总、资源范围、外部单元格、权限/取消/超时、单次历史、撤销重做及公开快照重开。

剩余差项：协作评论锚点、外部对象/源 XML 资源、所有合并形状、隐藏行及复杂筛选/公式缓存的精确互操作尚未闭环核实；大范围候选克隆/资源处理仍有同步阶段，截止时间检查不等于可抢占或性能达标。真实 Office、主题/焦点/IME、浏览器和同数据集性能均后置，不宣称完整去重等价或全部数据功能已完成。
