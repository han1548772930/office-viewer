# SHEET-18：固定表格 Facade、公开列与创建选项

日期：2026-11-29。固定参考 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**未验收**。续接[固定配置](SHEET-18-table-config-settings-2026-11-29.md)、[自定义主题](SHEET-18-custom-table-themes-2026-11-29.md)和[转换回普通区域](SHEET-18-convert-to-range-2026-11-29.md)。本批是同一完整目标中的公开契约补齐，不替代全部SHEET-18、Pro或运行验收。

## 固定来源与清点口径

先查 [FWorkbook mixin][f-workbook]、[FWorksheet mixin][f-worksheet]、[FEnum mixin][f-enum]、[types][types]与[枚举][enum]，再追踪 [add-table命令][add]→[TableManager][manager]→[Table/Column模型][table]/[column]→公开信息服务。没有从方法名称推断功能完成。

| 固定分类 | 方法或字段 | 本批实际变化 |
| --- | --- | --- |
| FWorkbook，6方法 | getTableInfo、getTableInfoByName、getTableList、addTable、setTableFilter、removeTable | 全部接同一工作簿/表格模型；创建返回真实新ID，删除/筛选共用已有命令，不建立另一套资源和历史。 |
| FWorksheet，11方法 | setTableColumnFormula、setTableFilterButtons、addTable、setTableFilter、removeTable、setTableRange、setTableName、getSubTableInfos、resetFilter、getTableByCell、addTableTheme | 新补add/filter/list/reset，修正getByCell固定返回，已有配置/公式/主题方法继续复用；非法命名在Facade dispatch前返回false。 |
| FOffice.Enum，5组 | TableColumnFilterTypeEnum、TableConditionTypeEnum、TableNumberCompareTypeEnum、TableStringCompareTypeEnum、TableDateCompareTypeEnum | 固定组成员数4/4/11/6/42，合计67个键值逐一静态核对；包括Quarter/Month与12个月、4个季度，以及数字above/below/topN。 |
| ITableOptions，7字段 | showHeader、showFooter、showAutoFilter、tableStyleId、hasTotalRow、columns、filters | 原创建候选未处理options，本批接到真实范围/样式/字段/公式/筛选和一次内容提交。 |

以上是API方法、enum成员和DTO字段数，不计为Ribbon按钮、函数引擎或算法完成数。新增常驻Ribbon、扩展Ribbon、溢出、Canvas上下文根及可替换UI控件均为0；没有新增界面来掩盖原公开API缺失。

固定 `ITableInfoWithUnitId` 返回id/name、unitId/subUnitId、startColumn/endColumn范围、meta、公开columns、showHeader/showAutoFilter。[公共DTO适配](../../packages/office-studio/src/features/sheet-tables/sheet-table-public-api.ts)返回独立数据副本；列含稳定id、displayName、dataType、formula、array/汇总配置、按钮显隐、meta/style。default列采用string、空formula、true按钮、空meta/style，与固定TableColumn默认值一致。原生列ID等本地字段仍可经handle.getColumns读取，不能拿native ID替代公开稳定id。

该批冻结点领域没有表级meta的输入/服务存储，table-info.meta当时为新空对象；随后主线已补[真实表级meta、创建输入、归一及Office保存来源](SHEET-18-29-table-meta-2026-11-29.md)。列级publicSource.meta/style与表级meta仍分别保留，不用新进度冒改该批当时的能力或草稿计数；特定DXF metadata解释和实际Office验收继续。

## 固定信息查询与操作句柄

[Facade](../../packages/office-studio/src/api/facade.ts)的workbook列表保持表格模型顺序，按名称查询遵循固定精确字符串匹配；worksheet列表只取本sheet。每个读取核对Worksheet/Range的View权限，返回的range/columns/meta/style可供调用者修改而不影响模型，也不增加历史。

原本地 `getTableByCell` 返回FSheetTable或null，与固定DTO/undefined不同；本批改为固定信息快照/undefined。原本地流式操作保留为 `getTableHandleByCell`，仍返回FSheetTable/null，既有 `getTables`/`getTableById` 也保留handle；[唯一旧契约调用](../../packages/office-studio/tests/sheet-table-filter.contract.test.mjs)同步迁移。没有让一个返回值同时伪装为领域对象与固定纯DTO。

FWorksheet.addTable的非法语法/与sheet名冲突在dispatch前同步false，Workbook.addTable返回undefined；正常路径携带原始options、捕获revision/history/user并执行同一 `sheet.command.add-table`。命令对冲突/无效名称按固定前缀分配自动名，结合所有sheet名、global和每张sheet的local defined names；Workbook使用预分配真实id确定返回对象，避免固定按原请求name回查时可能误返旧表。命令和Facade不隐式切换活动sheet。

固定filter索引相对表格首列；setTableFilter/resetFilter使用既有完整manual/record/color/condition适配、同一谓词和history。undefined清除指定列条件，不改变其它条件、全局/逐字段按钮配置或普通worksheet筛选。missing table返回false。worksheet调用同时检查本sheet归属，比固定部分方法只传unit/tableId更明确。

## 创建模型、选项与持久化

[创建选项](../../packages/office-studio/src/features/sheet-tables/sheet-table-creation-options.ts)严格验证7字段、boolean和footer别名、宽度内的稠密columns/允许undefined及hole的filters、有限无环JSON meta/style。public condition中的Date在任何JSON候选复制之前按既有条件normalizer规范化；不先toISOString再改变本地日期含义。[同一列normalizer](../../packages/office-studio/src/features/sheet-tables/sheet-table-public-api.ts)由创建与[配置](../../packages/office-studio/src/features/sheet-tables/sheet-table-config.ts)复用，旧SheetTablePublicColumnInput导出路径保留，避免两套列契约。重复字段名称和全书已占用column ID原子拒绝；未知主题不能悄悄显示默认色。

[创建候选](../../packages/office-studio/src/features/sheet-tables/sheet-table-create.ts)先在原书上校验ID、Office范围、重叠/merge/pivot、全部命名作用域、选项和预算，再建立独立完整候选。默认palette由旧未投影的 `TableStyleMedium2` 改为有真实Canvas定义的 `table-default-0`；显式tableStyleId经已有目录/预设解析，沿原Office写出链。

[基础表模型](../../packages/office-studio/src/features/sheet-tables/sheet-tables.ts)接实际header/footer标志。无header单行表可保持原首行为数据，header+footer几何至少容纳两者；可有无数据的header-only表。showFooter选定矩形最后行为footer，不插入/删除物理行；hasTotalRow本地明确作为footer别名，二者冲突拒绝。固定types对这些flag仍有todo且Table._init未用hasTotalRow，本地此别名及真实几何属于对Office可观察行为的扩展，不伪称固定已经实现。

固定Table._init主要读取options.columns的ID/名称，未完整水合其它列字段；本地保留全部公开列来源，并将header的实际Canvas值与最终caption同步。未提供字段使用既有唯一标题推导；重名后缀限制在255字符且不切断UTF-16代理对，未知/过长默认标题原子拒绝，不创建损坏Office字段。未改名且一致的header保留原cell/富文本等内容；明确更名或唯一化的header按文本值写入，不把以等号开头的caption当作公式。

显式计算列沿唯一 `fillSheetTableCalculatedColumns` 正规化implicit refs、首数据行相对锚定、每行formula和native array/计算列marker；不是仅把formula字符串藏在columns。footer提供label/custom formula或内置函数时，实际写入汇总cell；默认内置使用可见数据的SUBTOTAL 101/102/103/104/105/107/109/110，列标题按结构化引用转义。固定创建过程未完成的这些列字段，本地按真实链路扩展；尚无footer作者配置的格保留其已有内容，数据类型metadata不强制改写cell标量。

初始filters走同一SheetTableCriteria/refresh，showAutoFilter=false只隐藏按钮，不抛弃条件。创建不修改普通sheet.autoFilter。创建选项中的字段meta/style继续由既有列publicSource与原生Office sidecar适配；内部save/reopen保持完整候选及各独立身份，实际XLSX往返未运行。

## 单一命令与计算边界

[创建注册](../../packages/office-studio/src/api/sheet-table-commands.ts)原来只commit candidate.tables，无法携带新增header/计算/汇总cell；现在一次替换完整准备候选，实际cells/表格/筛选/样式一起加入原内容历史。所有候选变值进入既有STOP验证，完整cell/资源权限覆盖全部实际改动，guard/raw参数签名、model/revision/history/user/host在准备和最终commit重复核对。主线BeforeCommand集合增加add-table，nested options也不能在hook后替换再继续发布。提交后通知真实sheet/range，不谎报物理行列移动。

创建仍按固定同步命令契约运行。全书候选、header与初始计算/汇总的准入预算默认256MiB，含序列化长度、候选/history及公式大小估算；超过时返回 `TABLE_CREATE_MEMORY_LIMIT`，不分配大量部分公式cell。这不是实测heap或性能证明；源模型序列化/克隆、公式填充及筛选仍有同步长任务风险，当前没有新增Worker/WASM任务或跨边界transfer，也不称零拷贝。大型创建/计算列的Worker/Rust/WASM与性能/峰值内存验收仍属于完整目标，预算错误不作为永久范围缩减。

## 草稿、静态与剩余

[20条新契约草稿](../../packages/office-studio/tests/sheet-table-public-api.contract.test.mjs)覆盖5枚举、列JSON/共享normalizer、Date先规范化、option形状/holes/冲突、真实默认palette与标题、全字段/array/totals/过滤、无header与footer几何、column ID/name/theme/merge/pivot、全作用域命名、独立info DTO、公式准入预算、FOffice Enum、Workbook/Worksheet创建一次undo/internal reopen、非法名称dispatch前返回、真实新ID、固定DTO与handle、filter/reset、删除、STOP/权限、BeforeCommand/陈旧owner及View查询。

[浏览器草稿](../../tests/browser/sheet-data-toolbar.spec.ts)新增2条：公开创建后真实Canvas标题/array/计算值/初始筛选/表头控件与一次undo；headerless保首行数据及resetFilter不揭示隐藏按钮。没有为本批新建自绘或原生表单控件。

静态10段脚本、287处相对引用，语法/路径错误0、行尾空白0；node --check与相关diff空白检查通过。按AST只读对照固定Facade6/11方法声明均存在，本地5组67枚举键和值与固定源码逐项一致；这些静态结果不等于运行功能验收。未执行测试、类型检查、构建、Rust/WASM、dev、浏览器、Office或基准。

全部能力保持未验收。表级meta入口/持久化、未用主题完整Office目录、原生复杂样式、联合/跨上下文结构化引用、完整表格设计、全部Office样本、协作权限和大型Worker路径继续推进；不能以本批公开方法声明或静态计数宣称全部表格已完成。

[f-workbook]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/facade/f-workbook.ts
[f-worksheet]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/facade/f-worksheet.ts
[f-enum]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/facade/f-enum.ts
[types]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/types/type.ts
[enum]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/types/enum.ts
[add]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/commands/add-sheet-table.command.ts
[manager]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table-manager.ts
[table]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table.ts
[column]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table-column.ts
