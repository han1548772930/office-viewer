# SHEET-18：表格菜单列插入、删除与单次历史

日期：2026-11-29。固定参考：Univer v1.6.0，`eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**未验收**。续接[表格筛选/排序](SHEET-11-18-table-filter-sort-2026-11-29.md)及[完整条件](SHEET-11-18-table-condition-2026-11-29.md)。共享资源、列身份和公式变换见同期主线[共享列结构证据](SHEET-18-table-column-shared-2026-11-29.md)。

## 固定来源与三个入口

| 来源 | 已核事实与本地对应 |
| --- | --- |
| [固定表格筛选面板][panel] `insertColumn/deleteColumn` | 三个操作依次为左侧插列、右侧插列、删除列；左侧传当前绝对列，右侧传当前绝对列+1，删除传当前绝对列。删除最后一列禁用。 |
| [列命令][commands] `SheetTableInsertColumnAtCommand/SheetTableRemoveColumnAtCommand` | 两个ID为 `sheet.command.table-insert-column-at`、`sheet.command.table-remove-column-at`。参数 `unitId/subUnitId/tableId/index/count?`；index是工作表绝对列，count缺省1。插入允许start..end+1，删除仅表内且至少留一列。 |
| [TableManager][manager] `operationTableRowCol` | 只改变表的末列，插入到表开头或末端仍保留原startColumn。生成/保留稳定表列信息。 |
| [命令契约样本][tests] | 对表起止行范围中的index及右侧有内容尾部执行MoveRange；不是整个工作表插列。删除先通知公式interceptor被删除列名，并以一次undo项执行表模型和移动。 |

本批完成此前表格面板清点中尚缺的3个列结构动作，复用原表格筛选面板，没有新增常规Ribbon根。3个按钮对应2个命令；API、合并确认重入和原位置变化不另计功能数量。

## 生产链路

新增[纯输入/计划适配](../../packages/office-studio/src/features/sheet-tables/sheet-table-columns.ts)定义相同公共ID、严格绝对index/count边界及本地 `dismantlePartialMerges` 选项。拒绝无效/未知字段、越界、非整数、表外删除和删除全部列。计划调用现有 `planWorkbookCellShiftCommand(..., tableId)`，不创建另一套单元格移动算法；原模型保持不变。

新增[命令注册](../../packages/office-studio/src/api/sheet-table-column-commands.ts)复用表格命令的文档/用户/history generation/revision/host守卫，并对原始参数签名和owner guard作二次检查。计划涉及的全部工作表、范围、相交合并和跨表依赖执行查看/编辑权限。候选、所有关联资源及前后选区一起进入一次内容事务，发布已有SheetStructureChanged/SheetValueChanged事件。

主线共享层负责表列边缘语义、旧列稳定ID/native ID、独立新列ID和唯一标题、原生来源中已删除ID的保留避免重用、实际表头cell、筛选绝对列/排序稳定ID、结构化列引用、普通引用/名称/验证/条件/图表/透视/切片器/对象等资源；不只移动cell或修改columns数组。插入保留表的左边界、标题/汇总行开关；无标题表不会写一个假的标题值。工作表列宽、隐藏、冻结仍是轴属性，此局部动作不改变它们。当前画布容量不足时按既有planner扩展，Office列上限不丢弃内容。

[FSheetTable](../../packages/office-studio/src/api/facade.ts)新增 `insertColumnsAt(index,count?,context?)` 和 `removeColumnsAt(...)`，index同公共命令为绝对列。两个方法真正执行注册命令；可显式使用 `dismantlePartialMerges:true`。表、列及Office原生身份继续由共享模型保存。

[共用面板](../../packages/office-studio/src/components/spreadsheet/SheetDataPanel.vue)在表格筛选字段旁放置三个 `antdv-next Button`，按当前实际字段派发两命令；只读、任务阻塞、组合输入时禁用，只有一列时删除禁用。按钮所选字段与条件编辑使用同一绝对列，不按按钮位置猜测目标。

尾部合并跨越表格行带时，命令抛出带实际范围的 `SheetTableColumnMergeConfirmationError`，不发布候选；面板显示Ant Modal供取消或明确拆分后继续。确认使用原文档、表、列、revision、generation和用户重入同一命令；取消不修改内容/历史，过期的确认拒绝。确认后的拆分与列操作是同一撤销项。没有新增原生表单控件或额外内容历史。

[面板owner](../../packages/office-studio/src/components/spreadsheet/use-sheet-sort-filter.ts)对结构结果使用本地publication DTO验证原/新revision、用户、history generation、tableId、范围、列ID和预期header primary。验证后更新owner并刷新、关闭原面板，防真实列结构改变被误当成旧owner失效。更换文档/面板、observer改目标或后续选择抢占时不把旧操作的焦点/选区覆盖到新目标。普通筛选changed仍沿用无参意图。

## 草稿与检查

新[API/计划契约](../../packages/office-studio/tests/sheet-table-columns.contract.test.mjs)12个声明：公共参数、prepend/interior/append、多列ID/原生ID、尾部与轴属性、筛选/排序列身份、无头、最后一列、部分合并确认、Office溢出、尾部/跨表依赖权限、一次历史/撤销重做/内部重开、普通/结构化引用、过期及BeforeCommand篡改拒绝，以及自动计算后的持久筛选缓存。

定向只读审阅发现，planner在公式重算前刷新表格过滤，但提交最后只重应用工作表筛选，导致表内计算结果变化后的权威filteredRows与Canvas临时推导不同。主线在统一commit最终重算之后、选区和历史发布之前，以同一个时刻刷新所有表格筛选。新增第12条使用真实Facade删除Y列：X列的 `=SUM(Orders[Y])` 从缓存10变成 `=SUM(#REF!)`，选中成员10的筛选须在权威模型中隐藏该行，并在内部save/reopen、undo/redo中保持一致。此项仍是未运行草稿，不作为Office重开验收。

同次审阅补齐既有样本原生table根的SpreadsheetML命名空间、ID、名称及原范围，使保留源列ID50的样本符合native来源契约；主线ID扫描仅采用main/strict命名空间中tableColumns的直接tableColumn，避免未知扩展中的同名节点干扰新列ID分配。该边界由主线共享草稿单列，不增加本专项声明数。

既有[浏览器草稿](../../tests/browser/sheet-data-toolbar.spec.ts)本批追加3个声明：左插真实尾部/安全关闭/选区与撤销重做；右插末列/选择字段删除/最后一列禁用；合并确认取消不变/确认一次历史/撤销恢复。共享scanner/native ID等独立细节由主线7个契约草稿记录，不重计此12个API/集成声明。

前批只读检查6段生产脚本、2份涉及草稿（共8段脚本）、1份Vue模板、267处本地引用，以及本专项和两份续接修订专项的37处本地链接/26条固定源码路径，无语法、引用、来源或空白错误；diff检查通过。本次新增自动计算草稿仅补静态语法、声明计数及专项链接检查。没有执行这些草稿、类型检查、前端构建、Rust/WASM检查、dev、浏览器、Office往返或性能基准；所有12+3声明均未运行。

## 仍未验收

完整SHEET-18、所有引用/资源组合、复杂表格交叠、验证和部分合并的真实交互、主题/焦点/Windows IME、两绘制后端、真实Office重开及大型工作簿性能均未验收。现有通用planner对会拆散连续图表/表格/透视资源的非法局部移动会给出明确错误，不静默删除来源。新增纯列编辑和三个真实按钮不能替代完整表设计、计算列、权限/协作和互操作目标。

[panel]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/SheetTableFilterPanel.tsx
[commands]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/commands/sheet-table-row-col.command.ts
[manager]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table-manager.ts
[tests]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/commands/__tests__/sheet-table-row-col.command.spec.ts
