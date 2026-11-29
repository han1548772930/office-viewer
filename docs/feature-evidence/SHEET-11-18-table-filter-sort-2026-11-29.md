# SHEET-11 / SHEET-12 / SHEET-18：结构化表格筛选、排序与独立目标

日期：2026-11-29。固定参考：Univer v1.6.0，`eaf4cfa04fabdbcfc922c692f3450459f8a29546`。状态：**未验收**；生产实现和测试草稿已落盘，测试、类型、构建、浏览器、Office 与性能继续后置。

## 固定入口与模型链

| 来源 | 核实事实 |
| --- | --- |
| [表格筛选 operation][open] | `sheet.operation.open-table-filter-panel` 参数含 `unitId/subUnitId/tableId/row/col`，行列为工作表绝对坐标；controller 绑定目标表格。源文件名实际为 `opration.ts`。 |
| [表头渲染 controller][header]、[按钮 shape][shape] | 全局 `showHeader && showAutoFilter` 后，再按稳定表列 `showFilterButton !== false` 显示。16px 图标、1px padding，表头文字右侧留19px；按冻结分区和实际单元格位置绘制。右键不打开。shape 当前只区分是否有筛选，不能由六种按钮状态推断一定绘制排序箭头。 |
| [Table][table] `getTableFilterRange` | 数据起始行按 `showHeader` 加1，末行按 `showFooter` 减1；表头、汇总行都不参与筛选或排序。 |
| [TableManager][manager] `getSheetFilterRangeWithState/setTable`、[公开类型][types] `ITableFilterButtonConfig` | 隐藏全局/列按钮只改显隐字段，保留筛选条件及其效果。 |
| [筛选命令][filter-command]、[mutation][filter-mutation] | `sheet.command.set-table-filter` 的 `column` 是表内相对索引；写表格自身条件，记录旧条件与隐藏行进入内容历史。 |
| [桌面面板][panel] `applySort`、[排序状态命令][sort-command] | 面板先对真实数据区执行 `SortRangeCommand(hasTitle:false)`，成功后写 `SetSheetTableSortStateCommand`，用 undo group 合并。状态命令本身不重排数据。 |
| [TableFilters][filters]、[condition util][condition] | 表格与工作表过滤状态独立。legacy manual按字符串比较数字、布尔大写文本及空值哨兵；typed record另保留原值身份。日期/数字动态条件和普通比较是不同合同。固定源码部分动态数字和 logic 分支当前返回true，不作为本项目最终能力限制。 |

本轮未增加常规 Ribbon 根，仍复用原筛选和排序入口。固定表格上下文的清点口径为：每列一个动态表头按钮模板（实例数随表列和显隐变化）；面板操作叶项11个，其中列结构3、升降序2、筛选模式3、底部清除/取消/确认3。此计数仅描述已读固定面板，不能与根入口或函数数量相加，也不代表全部行为完成。本批复用共用面板的值/日期树、颜色、普通条件和复合条件、排序页与 Modal 关闭；固定面板的左插列、右插列、删列3个动作仍是后续表格结构切片，未在本批实现。

## 已落盘的真实链路

`table.autoFilter` 是表格筛选的权威数据，绝不借用 `sheet.autoFilter` 存储表格规则。共用谓词读取显式数据行边界，避免无标题表跳过第一行，或把汇总行混进候选与结果。表格只剩标题/汇总时保留条件，隐藏数据行为空；totals-only使用合法物理ref保留几何，实际遍历数据区为空。没有伪造负行号或虚拟标题行。

新增[表格筛选服务](../../packages/office-studio/src/features/sheet-tables/sheet-table-filter.ts)包含数据区、过滤区、稳定列换算、候选投影、合并隐藏原因、排序状态及公开DTO转换；算法继续使用[共享筛选/排序引擎](../../packages/office-studio/src/features/sheet-sort-filter/sort-filter-engine.ts)，未建立第二套比较器。其他列条件缩小候选，当前列条件用于回显；候选不会被工作表的无关过滤区替换。所有读投影使用副本。

新增[命令模块](../../packages/office-studio/src/api/sheet-table-filter-commands.ts)注册：

| ID | 行为与历史 |
| --- | --- |
| `sheet.command.configure-table-filter` | 绝对列条件集合原子替换，配置一次内容历史；`remove:true`明确清空表格筛选并隐藏按钮。 |
| `sheet.command.set-table-filter` | 公开相对 `column/tableFilter`，或本地稳定 `columnId/criteria`，转换后走同一配置链。manual保留 `comparison:'tableText'`，数字/布尔/错误/正文与空值按公开文本键匹配。 |
| `sheet.command.clear-table-filter` | 清目标列或全部表格条件，保留表格和按钮设置。 |
| `sheet.command.reapply-table-filter` | 根据当前值派生隐藏行，保留内容撤销/重做与dirty状态。内部派生发布使用 `sheet.operation.reapply-table-filter`。 |
| `sheet.command.toggle-table-filter` | 只切换全局按钮显隐，保留条件。 |
| `sheet.command.set-table-filter-buttons` | 按稳定列ID分别设置按钮；未知列或非布尔值拒绝。 |
| `sheet.command.sort-table` | 真正重排数据记录与稳定列排序状态，同一内容事务；多关键字，保留标题/汇总/区域外内容。过滤、手动隐藏和大纲隐藏记录保持原位。数值数据复用已有 Worker/Rust index service。 |
| `sheet.command.set-table-sort-state` | 对齐公开状态命令，单独只改状态；`none`或清除使用显式 `sortInfo:{criteria:[]}`，区别于未投影Office来源。 |

命令捕获工作簿/表身份、参数、用户、revision、history generation及可选工作台宿主；准备和发布都检查整个表范围与相交合并范围的查看/编辑权限。根命令执行前也捕获目标与JSON参数签名，拒绝 BeforeCommand observer 原位改tableId/条件后重新定向。异步排序捕获完整条件/locale和数值索引任务，取消、owner失效或同ID文档替换后拒绝旧结果。

[公开 Facade](../../packages/office-studio/src/api/facade.ts)新增 `FWorksheet.getTables/getTableById/getTableByCell` 和 `FSheetTable`：身份/名称/范围/列/筛选/排序状态读取、`setFilterCriteria/clearFilter/removeFilter/reapplyFilter/setShowAutoFilter/setFilterButtons/clearSortState/sort`，全部接上述命令。数字筛选列按表内相对索引，排序字段保持共享排序器的绝对列合同；稳定列ID可直接用于筛选。getter返回副本并执行查看权限。

[工作台owner](../../packages/office-studio/src/components/spreadsheet/use-sheet-sort-filter.ts)绑定tableId和范围/列ID/表头/汇总形状。活动单元格位于表内且选区包含于该表时，既有 Ribbon 操作作用于整张表；自定义表格排序直接使用表数据区，读取原排序状态及活动列。关闭、切文档、切工作表、输入阻塞和失活会取消在途任务或禁止发布。

[表头控制](../../packages/office-studio/src/features/sheet-sort-filter/sheet-filter-header.ts)、[Canvas](../../packages/office-studio/src/components/spreadsheet/SpreadsheetCanvas.vue)和[工作台](../../packages/office-studio/src/components/ExcelWorkbench.vue)新增tableId命中与独立operation，防工作表按钮覆盖表格按钮。共用[Ant面板](../../packages/office-studio/src/components/spreadsheet/SheetDataPanel.vue)固定表格范围，值/日期/颜色/复合筛选均传真实数据行界限，标题/汇总不会参加选择；排序时标题开关按模型只读。表单、输入、按钮、树、选择器、Modal和Tooltip继续全部使用 `antdv-next` 及既有主题token；本轮没有新增原生表单控件或输入桥。

共享主线同期接 `showAutoFilter?:boolean`（缺省true）、`sortInfo?:{criteria:{columnId,direction}[];locale?}`、快照decoder、表格sidecar/原生sortState写出、稳定列ID复制重映射，以及adapter的只读派生过滤/19px文本避让；这些文件由主线维护。本批静态检查不代替这些跨模块场景的真实运行。

公开manual使用[独立文本键适配](../../packages/office-studio/src/features/sheet-sort-filter/sheet-filter-table-text.ts)：缺单元格/普通领域null映射 `__UNIVER_TABLE_FILTER_EMPTY__`，空文本保留`''`，数字使用`String`，逻辑值使用`TRUE/FALSE`，错误键不被普通typed values的错误排除规则丢弃；存在publicBody时优先用正文剥去末尾一个CRLF，空正文为`''`。固定源码显式`v:null`结果是字符串`'null'`，主线已用 `metadata.publicTableValueNull`保留这项公开来源；只有当前value仍为null才使用marker。`comparison:'tableText'`要求字符串键且禁止同时携带typed recordSelection；候选把相同公开键聚合计数，回显和再次提交保留比较模式。新出现的同值行仍按规则匹配，没有把规则展开为某一时刻的成员快照。

## 草稿与检查

- 新[契约草稿](../../packages/office-studio/tests/sheet-table-filter.contract.test.mjs)：18个声明，覆盖独立目标、无头/空数据/汇总、候选/颜色、冻结几何、稳定列ID、Facade/历史/内部重开、公开相对索引/record、manual数字/布尔/error/body及显式null/缺值/空文本/后续新值、隐藏按钮保留条件、重应用无历史、单次排序历史、隐藏行原位、取消/旧版本/权限/输入篡改、等待期间owner失效/同ID重开和表头operation。
- 既有[浏览器草稿](../../tests/browser/sheet-data-toolbar.spec.ts)追加4个声明：真实表头筛选/清除/重应用，活动列排序及一次撤销，按钮显隐与取消草稿，无头首行筛选及内部重开。
- 最终读取13段生产脚本、2份涉及的草稿（共15段脚本）、3份Vue模板、523处本地引用、12处专项本地链接和12条固定源码路径，语法/模板、引用/来源路径与空白检查无错误；diff检查通过。这不是类型检查。首次静态脚本因根目录未直接安装 `@vue/compiler-sfc` 未执行，改从已安装 `vue/compiler-sfc` 读取后完成，未安装依赖。
- Context7本轮返回配额限制；Vue/组件调用依据项目现有实现与本地组件类型，未因此安装其他组件库。
- 全部18+4个声明**未运行**。未启动dev/浏览器，未执行类型检查、前端构建、Rust/WASM检查、Office往返或性能基准。

## 保留的差异与待补项

1. 本批最初只接manual/record/颜色和普通比较；同日[完整条件续接](SHEET-11-18-table-condition-2026-11-29.md)现已用专门tableCondition模型补全部日期/相对日期/月季、Above/Below/TopN、明确AND/OR递归和公开String/Number转换，并接Ant表单及未运行草稿。历史“这些DTO暂拒绝”的结论由续接记录替代，不把旧缺口作为永久范围限制；全部运行、文件和性能验收仍后置。
2. 固定表格面板的3个列结构动作已由同日[列命令与交互](SHEET-18-table-column-commands-2026-11-29.md)接入真实局部移动/共享引用/单历史和未运行草稿；更完整表设计上下文与全部运行验收仍未完成。没有以按钮出现或表格基本筛选替代完整SHEET-18。
3. 无头表格条件在本项目v2扩展和隐藏行中保留，原生Office筛选ref需要标题。标准Office也不能完全区分public缺v和显式`v:null`；显式null来源marker目前在JSON/内存链路保留，非等价原生规则需当前成员snapshot和诊断。Office中的重新应用、无头/空表/1904/颜色/复合条件/排序及第三方读取器仍需真实样本验收。内部快照草稿不能代替Office证据。
4. 大型文本/日期/颜色筛选的Worker索引、排序相关的全部资源引用变换、两渲染后端、主题/焦点/IME和真实性能仍未验收。复用现有数值Worker不代表全链路性能达标或零拷贝。

[open]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/commands/operations/open-table-filter-dialog.opration.ts
[header]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/controllers/sheet-table-filter-button-render.controller.ts
[shape]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/widgets/table-filter-button.shape.ts
[table]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table.ts
[manager]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table-manager.ts
[types]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/types/type.ts
[filter-command]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/commands/set-table-filter.command.ts
[filter-mutation]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/mutations/set-table-filter.mutation.ts
[panel]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/SheetTableFilterPanel.tsx
[sort-command]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/commands/set-table-sort-state.command.ts
[filters]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table-filter.ts
[condition]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/filter-util/condition.ts
