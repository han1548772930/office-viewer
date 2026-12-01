# Sheets 表格入口、公开 API、元数据与转换回区域

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-18 / 29 转换回区域的共享引用准备](#sheet-18-29-convert-shared-preparation-2026-11-29)
- [SHEET-18 / SHEET-29 原生表格身份、筛选与排序范围](#sheet-18-29-native-table-identity-sort-2026-11-28)
- [SHEET-18 / 29：表级 meta 创建、信息与保存来源](#sheet-18-29-table-meta-2026-11-29)
- [SHEET-18：表格转换为普通区域](#sheet-18-convert-to-range-2026-11-29)
- [SHEET-18：固定表格 Facade、公开列与创建选项](#sheet-18-public-table-api-options-2026-11-29)
- [SHEET-18：表格选择器与创建入口续核](#sheet-18-table-selector-entry-review)

<a id="sheet-18-29-convert-shared-preparation-2026-11-29"></a>

<a id="sheet-18-29-convert-shared-preparation-2026-11-29--sheet-18--29-转换回区域的共享引用准备"></a>

## SHEET-18 / 29 转换回区域的共享引用准备

日期：2026-11-29。状态：**开发中、未验收**。当前共享引用 helper 已落，转换命令、可见格式固化与 UI 由 Sheets 子任务继续；不能以此记录宣称完整转换闭环已完成。固定 v1.6.0 的 delete-table 仍保留其现有引用失效语义，不借它充当转换。

Microsoft 的[转换表格为区域](https://support.microsoft.com/en-us/excel/convert-an-excel-table-to-a-range-of-data)说明保留表格格式、移除表格特性，并把结构化引用转换为普通引用；[结构化引用规则](https://support.microsoft.com/en-us/excel/using-structured-references-with-excel-tables)明确转换为等价绝对 A1。2026-11-29 已读取这两项公开依据；它们不代替真实 Office 样本验收。

<a id="sheet-18-29-convert-shared-preparation-2026-11-29--已落共享能力"></a>

### 已落共享能力

[formula-table-rename.ts](../../packages/office-studio/src/features/formula/formula-table-rename.ts) 提取同一 mapFormulaTableReferences 词法边界；原 rename/delete 包装保留原行为，新转换也复用。字符串、field caption、函数和外部工作簿继续独立，不根据裸文本替换名称。已有作用域定义名称的 bare table-name 遮蔽保持。

[formula-table-to-range.ts](../../packages/office-studio/src/features/formula/formula-table-to-range.ts) 复用既有 resolveFormulaStructuredRange 的当前表范围、表头/汇总开关与稳定列名称。普通数据单元格输出明确转义 sheet 名的全限定绝对 A1；未知列、当前行超出原数据范围与不可用 totals 保留原引用错误。CF/DV、显式 defined names 和其他表的 calculated-column template 中，`[@]` 仍随调用行求值，以既有 INDEX/ROW/IF/AND 和绝对数据范围保持 reference 语义；越界使用大于真实行数的 INDEX 行号，避免 row=0 被当成整列。

[sheet-table-convert-resources.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-table-convert-resources.ts) 提供 `convertWorkbookTableReferencesToRanges(candidate, original, tableId): void`。调用者先在 detached candidate 固化实际可见样式，helper 再改写 cell、CF/DV、定义名称、sparkline 来源和其他表的计算/汇总公式，最后移除表与真正 table-bound slicer/cache。静态 chart/pivot 的作者几何保持。实际原 cells/值和原模型不在此 helper 改动范围，内容历史/权限/DV由转换命令统一负责。

当前有效 array/import/calendar marker 随其 formula 同步；已失效旧 marker 不获得新的归属。目标表 calculated-column marker 移除，当前 native array 意图保留。INDIRECT 作者字符串不被当表达式改写；显式 import table alias 标为失效，防止之后误绑定同名新表。

<a id="sheet-18-29-convert-shared-preparation-2026-11-29--明确未完成"></a>

### 明确未完成

不连续 header+totals、非连续多列联合引用尚未接通共享公式联合 reference 协议，返回 TABLE_CONVERT_UNION_REQUIRED。定义名称含隐式结构化引用时，表达式可由多张表的调用者共享，不能全局冻结；包含跨原表边界的 implicit CF/DV 也不能拆开改变统计范围。这两类返回 TABLE_CONVERT_CONTEXT_REQUIRED，保留原书和原表，不转换一半后冒充成功。

仍需接完整命令/UI/保存重开；未投影的 native named/pattern/gradient 样式不能仅凭 Canvas 默认色固化后丢来源。已通知 Sheets 子任务使用现有样式适配或保留来源，无适配先原子拒绝。筛选隐藏原因、复杂多区域/调用者上下文、全部 Office 样本、Worker 大范围固化、传输/内存与运行验证继续推进。

[共享草稿](../../packages/office-studio/tests/table-convert-shared-boundary.contract.test.js) 新增 8 个测试声明，均未运行：词法/rename兼容、absolute A1、真实范围/非法行、动态 this-row、作用域遮蔽、所有 owner/来源 marker、table-bound 资源与未支持情况的保真拒绝。只读语法/路径/diff另记；不执行测试、类型、构建、WASM、dev、浏览器或性能，65 组继续未验收。

---

<a id="sheet-18-29-native-table-identity-sort-2026-11-28"></a>

<a id="sheet-18-29-native-table-identity-sort-2026-11-28--sheet-18--sheet-29-原生表格身份筛选与排序范围"></a>

## SHEET-18 / SHEET-29 原生表格身份、筛选与排序范围

日期：2026-11-28。开发进度：待验证；验收状态：未验收。本记录区分已提交的身份映射与本次续接的实际修改，不以 XML 字段或入口数量证明完整表格能力。

<a id="sheet-18-29-native-table-identity-sort-2026-11-28--来源与语义"></a>

### 来源与语义

固定 Univer v1.6.0 提交为 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`：

- [table-column.ts](../../../univer/packages/sheets-table/src/models/table-column.ts)：列 ID、公式/数组标志、汇总标签/函数/公式、筛选按钮及序列化。
- [table.ts](../../../univer/packages/sheets-table/src/models/table.ts)：列 ID 和列顺序分别保存，移动/删列后的资源不能只按当前位置匹配。
- [table-filter.ts](../../../univer/packages/sheets-table/src/models/table-filter.ts)：列筛选和排序状态独立于源数据。
- [auto-fill.command.ts](../../../univer/packages/sheets/src/commands/commands/auto-fill.command.ts)：填充/清除通过值 mutation 和选区 operation 实施，不按填充范围缩减工作表尺寸。

Office 原生文件语义另外对照 Microsoft [Table](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.table?view=openxml-3.0.1)、[SortCondition](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.sortcondition?view=openxml-3.0.1) 和 [CT_SortCondition](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/af08b870-9b06-4812-a4d6-7bc80d819e62)（查阅日期同上）。`totalsRowCount` 决定当前汇总行数，`totalsRowShown` 记录历史；排序键是排序区域内的一行或一列。上游功能合同与 OOXML 映射分别记录，不声称 Univer 内部使用本项目写出实现。

<a id="sheet-18-29-native-table-identity-sort-2026-11-28--已有身份边界"></a>

### 已有身份边界

续接基线已包含 `officeTableId` / `officeColumnId`、完整 `officeSource` XML，以及 calendar source 中的表/列稳定 ID 映射。原生 ID 分配预留全部源列 ID，避免新列复用已删除列的公式/扩展。日期计算镜像清除作者来源与原生公式，并分配独立表 ID。TypeScript 恢复表/列身份时同步更新 slicer 与 cache 字段，先准备全部计划，再修改消费者。

这些共享链路位于 [sheet_table_source.rs](../../crates/office-io-common/src/sheet_table_source.rs)、[xlsx_table.rs](../../crates/office-writer/src/xlsx_table.rs)、[xlsx_formula_calendar.rs](../../crates/office-writer/src/xlsx_formula_calendar.rs)、[table_sidecar.rs](../../crates/office-parser/src/table_sidecar.rs)、[workbookTableIdentity.ts](../../packages/office-studio/src/parser/workbookTableIdentity.ts)。本次补写了相应草稿，基线代码的存在不等于已经通过 Office 往返验收。

<a id="sheet-18-29-native-table-identity-sort-2026-11-28--本次续接修改"></a>

### 本次续接修改

原生 table 与 autoFilter 内的 `sortState.ref` / `sortCondition.ref` 现在通过 [xlsx_table_sort.rs](../../crates/office-writer/src/xlsx_table_sort.rs) 映射到当前表格位置和数据行边界。纵向排序键按原生列 ID 追踪，删除列对应的键被移除；横向排序保留行定位。大小写、排序方法、升降序、自定义序列、颜色格式 ID 和未知扩展随来源保留。无数据的标题单行表不输出对标题的排序。映射不会重新排序单元格，实际排序继续由命令修改权威模型。

替换可编辑筛选条件时，不再直接丢弃原生 filter 节点：保留根/列扩展及按钮属性，按列 ID 重映射后替换已知筛选谓词；显式显示按钮同时更新 `hiddenButton` 和 `showButton`。筛选范围包含标题和数据，排除实际汇总行。显式 `autoFilter: null` 继续表示清除，缺省表示保留未投影的原生条件。

Parser 不再把 `totalsRowShown=true` 当作当前存在汇总行。Writer 隐藏汇总行时写 `totalsRowCount=0`，同时保留原生历史标志。这样最后一行数据不会在下一次导入/筛选时被误当作汇总行。

table/parser/sort 共用有界本地 A1 范围解析，接受合法绝对引用，拒绝反向、跨表、多区域及轴越界引用。旧表格写出草稿改为语义 XML 属性检查，避免依赖属性序列。

本次另将 `sheet.command.configure-filter` 接入与异步排序相同的请求 owner 和版本检查：扩展事件执行前、候选准备与发布边界检查上下文。绑定使用 WeakMap，未向持久化 DTO 或 Worker 协议添加函数。

<a id="sheet-18-29-native-table-identity-sort-2026-11-28--草稿与检查边界"></a>

### 草稿与检查边界

- [xlsx_table_tests.rs](../../crates/office-writer/src/xlsx_table_tests.rs)：原生身份、删列/新增、公式 null 清除、样式标志、扩展、筛选按钮、移动/纵横排序、空数据表与独立镜像。
- [formula_calendar_roundtrip_tests.rs](../../crates/office-parser/src/formula_calendar_roundtrip_tests.rs)：作者原生表/列 ID 与计算镜像 ID 分离、原生公式不覆盖镜像单元格、manifest 与实际 part 身份一致。
- [table_sidecar.rs](../../crates/office-parser/src/table_sidecar.rs)：二进制导出/重解析草稿保留公式/数组、样式、稳定身份，并验证已隐藏汇总行的历史标志不增加实际行。
- [workbook-table-identity.contract.test.js](../../packages/office-studio/tests/workbook-table-identity.contract.test.js)：重排、外来 ID 碰撞、来源缺失、旧 manifest、切片器/cache 字段映射与失败原子性。
- [sheet-filter-command-guard.contract.test.js](../../packages/office-studio/tests/sheet-filter-command-guard.contract.test.js)：命令观察者失效 owner、嵌套修改保留、一次历史与内部快照重开。

以上均为未运行草稿。TypeScript/JavaScript 语法与本地 import 检查属于只读静态检查；Rust/WASM 检查、类型检查、测试、构建、dev、浏览器、Office 独立重开和性能基准全部后置。本次没有性能测量或零拷贝结论。

完整表格排序/计算列交互、x14 排序扩展、结构编辑后的完整原生公式/绑定变换、外来 Office 修改、差异样式资源引用与复杂样本仍需继续实现或验收。非完整表宽的排序区域经换列变成不连续范围时当前明确拒绝导出，尚需展开完整互操作行为；不输出指向错误区域的排序元数据，也不据此缩减最终范围。

---

<a id="sheet-18-29-table-meta-2026-11-29"></a>

<a id="sheet-18-29-table-meta-2026-11-29--sheet-18--29表级-meta-创建信息与保存来源"></a>

## SHEET-18 / 29：表级 meta 创建、信息与保存来源

日期：2026-11-29。固定 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**已修改生产链路，未验收。新增11个草稿声明，运行0。**

续接[固定Facade和创建选项](SHEET-18-table-api.md#sheet-18-public-table-api-options-2026-11-29)，补当时 `info.meta={}` 的明确模型缺口。本批没有新增 Ribbon/UI、依赖、商业SDK、WASM接口或单独内容历史；7项 `ITableOptions` 不增加新字段。

<a id="sheet-18-29-table-meta-2026-11-29--固定源码与实现差异"></a>

### 固定源码与实现差异

- [TableMetaType](../../../univer/packages/sheets-table/src/types/type.ts)为record；[Table](../../../univer/packages/sheets-table/src/models/table.ts)的setTableMeta/getTableMeta、getTableInfo、toJSON/fromJSON保留同一表级来源。
- [TableManager.addTable](../../../univer/packages/sheets-table/src/models/table-manager.ts)与[AddSheetTableMutation](../../../univer/packages/sheets-table/src/commands/mutations/add-sheet-table.mutation.ts)接收独立 `meta`，不是column.meta或options字段。
- 固定[AddSheetTableCommand接口](../../../univer/packages/sheets-table/src/commands/commands/add-sheet-table.command.ts)没有声明meta，执行时将params整体传mutation。本项目在已有add-table命令明确声明顶层meta以访问固定mutation/model能力，属于本地命令输入扩展，不伪称固定Facade或ITableOptions已经声明该参数。
- 固定[table-dxf](../../../univer/packages/sheets-table/src/models/table-dxf.ts)会解释meta._xlsx中的导入DXF。本批保证这类作者JSON被保留，不把其字段自动当作本项目原生style来源，也未宣称完整解释该私有形状；本项目真实Office样式仍走已有tableStyle/DXF/officeSource链。特定DXF语义继续列为未完成投影。

<a id="sheet-18-29-table-meta-2026-11-29--实际数据与事务"></a>

### 实际数据与事务

[SheetTableModel](../../packages/office-studio/src/domain/model.ts)新增可选meta。[sheet-table-meta.ts](../../packages/office-studio/src/features/sheet-tables/sheet-table-meta.ts)复用已有列JSON校验器的有限数值、无环、普通对象、有效UTF-16、稠密数组、32深度/100000节点/1MiB包装预算；没有第二套互相分叉的JSON引擎。null、undefined属性、函数、BigInt、Date、非有限数、孤立代理项、额外数组属性等拒绝，不能先JSON克隆抹掉错误值。

[创建候选](../../packages/office-studio/src/features/sheet-tables/sheet-table-create.ts)先校验并复制meta，再与真实标题/计算/汇总/筛选一起放入原完整候选；[add注册](../../packages/office-studio/src/api/sheet-table-commands.ts)接受顶层meta，其余未知键仍拒绝。现有BeforeCommand参数冻结、权限、验证、owner和单一commit完整覆盖meta，不另加直写API。删除、复制或undo/redo沿完整table资源保存该记录。

[公共信息](../../packages/office-studio/src/features/sheet-tables/sheet-table-public-api.ts)返回真实meta的独立副本；缺省仍给新空对象，列级publicSource.meta与表级meta不混合。没有新增伪造的“固定setMeta”Facade方法。

[内部/公共快照输入](../../packages/office-studio/src/api/model-utils.ts)在JSON复制之前校验meta，避免非法数据先被复制步骤抹去；[parser归一化](../../packages/office-studio/src/parser/workbookNormalizer.ts)使用同一边界。读取信息本身不增加内容历史，保存/重开沿原workbook链。

<a id="sheet-18-29-table-meta-2026-11-29--office边界"></a>

### Office边界

[TableInput](../../crates/office-writer/src/xlsx_table.rs)接可选meta；[table view contract](../../crates/office-io-common/src/table_view.rs)与TS共用列JSON包装预算。[writer](../../crates/office-writer/src/xlsx_table_view.rs)在已有版本1扩展存入表级meta，[reader](../../crates/office-parser/src/table_view_sidecar.rs)只有在当前native table ID/范围/列身份/控件证明有效时恢复。外部改显示名称不更换表身份，来源可继续保持；当前身份失效不把旧metadata绑定给另一张表。

这是项目元数据扩展，不声称Office原生认识任意JSON。Word/Excel/LibreOffice对未知扩展的保留与用户真正Office重开仍未验收；未知扩展版本、损坏metadata的完整保真编辑也仍需继续。无新增Worker/envelope，匹配WASM产物待统一验证重建。

[xml_json.rs](../../crates/office-io-common/src/xml_json.rs)将JSON允许、XML 1.0不允许直接出现的U+FFFE/U+FFFF编码为JSON转义，随后仍由既有XML写出器转义 `<&>`。table view与全书catalog共用；不能只把有效JSON文本原样塞入XML，也不能把作者的字面 `\\ufffe`错误解码。原值和字面转义在解析后分别保持。

<a id="sheet-18-29-table-meta-2026-11-29--草稿与检查"></a>

### 草稿与检查

- [7条TS/API契约](../../packages/office-studio/tests/sheet-table-meta.contract.test.js)：独立副本、非法值/预算、parser归一化、真实创建单历史、undo/redo、internal/public重开、输入克隆前拒绝及BeforeCommand篡改原子失败。
- [common新增1条](../../crates/office-io-common/src/table_view.rs)：表级JSON与列元数据的相同预算、序列化/恢复及超限拒绝。
- [XML JSON新增1条](../../crates/office-io-common/src/xml_json.rs)：noncharacter、控制字符、字面转义和Unicode经过真实XML解析后恢复原JSON；不是只比较序列化字符串。
- [真实ZIP文件新增2条](../../crates/office-parser/src/sheet_table_theme_catalog_roundtrip_tests.rs)：嵌套/零/false/Unicode/noncharacter与列meta分离、外部rename保身份、再次写出重开、超预算无二进制结果。该文件此前catalog15条，本次后17条；另2条styles错误边界续补属于目录批（文件现19），不重复计新增。
- [既有实际IO浏览器草稿](../../tests/browser/sheet-table-theme-catalog-office.spec.ts)追加metadata双重二进制重开断言，声明数保持2；不把追加断言计新浏览器用例。

以上全部未运行。主线累计只读检查见[续接记录](WORKBENCH-CONTINUATION-2026-11-28.md)；尚未执行类型、编译、WASM、dev、浏览器、Office或性能。1MiB是准入预算，不是实测heap；候选/历史/JSON转换开销仍需计量。完整表格设计、DXF特定meta语义、复杂公式/原生来源、协作和全部运行验收继续，65组未验收不变。

---

<a id="sheet-18-convert-to-range-2026-11-29"></a>

<a id="sheet-18-convert-to-range-2026-11-29--sheet-18表格转换为普通区域"></a>

## SHEET-18：表格转换为普通区域

日期：2026-11-29。固定参考 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**未验收**。续接[固定配置及删除](SHEET-18-table-themes.md#sheet-18-table-config-settings-2026-11-29)、[自定义主题](SHEET-18-table-themes.md#sheet-18-custom-table-themes-2026-11-29)和主线[共享公式/资源准备](SHEET-18-table-api.md#sheet-18-29-convert-shared-preparation-2026-11-29)。本批不表示完整SHEET-18或全部Pro工作台完成。

<a id="sheet-18-convert-to-range-2026-11-29--来源入口与行为合同"></a>

### 来源、入口与行为合同

先查固定版 [table commands][sheet-18-convert-to-range-2026-11-29--commands]、[Worksheet Facade][sheet-18-convert-to-range-2026-11-29--facade]、[主题面板][sheet-18-convert-to-range-2026-11-29--theme-panel]、[设置弹窗][sheet-18-convert-to-range-2026-11-29--settings]和[菜单schema][sheet-18-convert-to-range-2026-11-29--menu]；命令/Facade/menu内没有convert-to-range入口，`toRange`命中属于普通单元格移动等API。已有 `sheet.command.delete-table` 保留cells、移除表格样式/筛选并将表格引用变为#REF，不能将其改名作为转换。固定五项操作和菜单顺序继续保留。

独立扩展依据 Microsoft [Convert an Excel table to a range of data](https://support.microsoft.com/en-us/excel/convert-an-excel-table-to-a-range-of-data)：表格设计Tools或表格右键菜单有Convert to Range；转换后保留格式、移除筛选箭头，结构化引用转普通单元格引用。[ListObject.Unlist](https://learn.microsoft.com/en-us/office/vba/api/excel.listobject.unlist)进一步明确数据、格式、公式及Total row保留，AutoFilter移除。[结构化引用说明](https://support.microsoft.com/en-us/excel/using-structured-references-with-excel-tables)说明转换为绝对A1。本地不依赖商业SDK、Exchange或私有转换协议。

本批分类计数：固定常驻Ribbon、扩展Ribbon、溢出、Canvas菜单根新增均为0；在已有“表格·排序与筛选”上下文内，固定五项actions后单列1个Office扩展“转换为普通区域”。其确认弹窗含确认1、取消1；运行时取消同一按钮改为“取消转换”，不是另一个根入口。命令为 `sheet.command.convert-table-to-range`，仅有真实table及编辑权限时可启动；运行中防止重复提交，组合输入期间禁用启动/确认，取消和外部宿主变化释放任务。尚未将Office扩展额外加入Ribbon或Canvas右键，不冒称固定版存在这些入口。

<a id="sheet-18-convert-to-range-2026-11-29--模型计算边界与可见格式"></a>

### 模型、计算边界与可见格式

[转换模型](../../packages/office-studio/src/features/sheet-tables/sheet-table-convert.ts)把当前表矩形的有效样式固化为独立普通单元格的完整authoredStyle，包括没有原cell的稀疏空白格；新空白value为null，保留空格语义。按原表物理行计算标题、条纹和最后一行，避免使用普通range theme按可见行切换条纹/末可见行的不同算法。默认/行/列/普通范围主题、表格主题、cell.themeStyle和直接格式共用现有resolveSheetCellStyle；完整显式边框/metadata空对象覆盖下层继承，转换后不会重新漏出原本未显示的边线。条件格式作为既有动态规则保留，不把其一次计算结果固化为普通填充。

已有cell值、富文本、超链接、图片、sparkline、display、native formula及其它metadata保留。原单元格的authoredStyleReference、themeStyle、clearedStyleProperties以及styles/行列来源也保留，完整authored patch在它们之上冻结建模外观；不因转换删除尚未映射的独立cell来源/扩展。目标表格定义、表格筛选/自动扩展/计算列标记和真实绑定切片器由共享资源函数移除，普通worksheet筛选、独立chart/pivot静态几何和其它表格继续按原模型处理。

所有table.nativeStyleSource（包括外部手工同时提供definition的情况）及未知named样式原子拒绝；定义中明确的未投影原生XML、pattern/gradient等也拒绝。当前仅由项目作者定义/已解析目录确认的样式进入固化，不把当前Canvas缓存当作完整native tableStyle投影证明。错误保留原表及所有原来源；完整native投影/来源优先合同仍在完整目标内，不是永久删除该能力。

任务有requestId、documentId、baseRevision、kind、范围规模和进度。AbortSignal、progress及本地owner放WeakMap私有上下文，不写入命令DTO、observer快照、内容历史或Office文件。初始内存准入默认256MiB，估算包括全矩形cell/history、整书序列化/候选副本和按实际cell序列化长度增长的保守估计；超预算、取消和超时分别使用稳定错误code，失败不返回部分文档。此估算不是实测heap峰值。

当前样式固化在TypeScript主线程分块，每256格或约8ms宏任务让出，并在每次让出前后检查owner/参数/用户/版本/历史/选区与取消。共享引用改写、完整样式刷新和最终权限/DV检查目前仍为同步；其开始前、最终commit前各让一个真实timer宏任务，保证排队取消/编辑可以在发布前生效，单纯Promise微任务不充当取消证明。

本批没有新增Worker/Rust计算任务，跨Worker/WASM传输为0，不宣称零拷贝或性能优化。样式准备显式产生一份整书JSON快照及解析候选，随后共享helper还会复制独立候选，commit/history/view还有既有复制；序列化、source clone和全矩形cell所占实际内存/耗时尚未测量。大表最终仍须按统一标准迁移/比较Worker/Rust/WASM路径、记录真实复制量并做端到端基准，不能以本批宏任务分块替代重计算标准。

<a id="sheet-18-convert-to-range-2026-11-29--命令历史与ui"></a>

### 命令、历史与UI

[异步注册](../../packages/office-studio/src/api/sheet-table-convert-commands.ts)明确标记asynchronous，executeCommandSync在运行前拒绝，Facade/UI使用executeCommand等待。单次事务顺序是：冻结目标/原始DTO/私有任务及选区→独立样式稿→共享引用与关联资源准备→最终变值DV及完整资源/单元格权限→重查owner→一次commit。原参数、model identity、revision、history generation、当前用户、host和选区在每个让出及最终提交前复核；BeforeCommand同时冻结WeakMap任务identity，hook不能重绑取消/进度上下文绕过检查。

共享helper在删除表前将cell、CF/DV、定义名称、sparkline、其它表计算/汇总公式中的真实结构化/bare表引用转为带引号sheet名的绝对A1；[@]规则模板使用动态INDEX/ROW保留调用行，literal/external/name遮蔽保留，array/import有效来源同步。具体合同与8条共享草稿见[主线专项](SHEET-18-table-api.md#sheet-18-29-convert-shared-preparation-2026-11-29)。当前非连续联合selectors/列、含隐式引用的defined name及跨表边界implicit CF/DV仍明确拒绝且保原；不冒称已经完整支持这些公式语义。

[Facade](../../packages/office-studio/src/api/facade.ts)提供Worksheet.convertTableToRange及FSheetTable.convertToRange，使用同一命令和临时取消/进度配置；不是调用delete-table后补回格式。undo/redo一次还原整个表/格式/公式/绑定资源，内部save/reopen保存普通单元格模型。提交后事件报告受影响sheet/range，不谎报物理行列移动；observer修改选区后不恢复旧选区。

[Ant转换确认](../../packages/office-studio/src/components/spreadsheet/SheetTableConvertFields.vue)由[数据面板](../../packages/office-studio/src/components/spreadsheet/SheetDataPanel.vue)单独装配，保持目标table消失后的组件实例直到异步完成，以便关闭原面板；固定五项配置组件不承担异步转换状态。Modal/Form/Button/Progress/Alert全部为antdv-next，间距用主题token，沿全局ConfigProvider；没有新的原生可替换控件。取消关闭Modal并abort，进度/错误仍绑定捕获的host；关闭/卸载/用户或内容变化不发布旧任务。成功后仅在最终selection仍对应原选择归一结果时发布removed结构事件，否则只关闭原面板，保留observer新选区。Modal沿库默认focusTriggerAfterClose恢复触发器，真实焦点/IME/主题尚待浏览器验证。

<a id="sheet-18-convert-to-range-2026-11-29--草稿静态与剩余"></a>

### 草稿、静态与剩余

[20条契约草稿](../../packages/office-studio/tests/sheet-table-convert.contract.test.js)覆盖独立DTO/私有任务、完整物理样式/稀疏null、标题/条纹变体、默认及named/reference源不丢、A1与array/计算标记、动态CF/DV、native/未知样式保原、内存/取消/超时、宏任务与任务identity、Facade一次undo/save/reopen、同步提前拒绝、observer无信号泄漏、其它sheet权限、准备中改版/取消、私有上下文替换、BeforeCommand篡改和重绑、queued取消在最终发布前运行、联合引用原子失败和observer选区保留。

[浏览器草稿](../../tests/browser/sheet-data-toolbar.spec.ts)新增3条：取消无改动及真实转换/筛选箭头移除/一次undo、未投影native样式错误保原、受保护公式依赖原子拒绝。没有执行浏览器或Office应用。

本批静态：7段脚本、2份Vue模板、271处相对引用，语法/引用错误0、行尾空白0；20契约和3条浏览器声明计数；node --check及相关diff空白检查通过。未执行测试、类型检查、前端构建、Rust/WASM、dev、浏览器、Office或性能基准，全部功能保持未验收。

仍需完整Office样本往返与普通单元格/旧原生table part删除核验、全部native格式投影、联合/跨上下文引用适配、协作历史权限、真实取消与IME/焦点、Worker/Rust大表路径及实际峰值内存。SHEET-18其余设计入口与完整Pro范围继续，不以本批或预算错误缩减最终目标。

[sheet-18-convert-to-range-2026-11-29--commands]: https://github.com/dream-num/univer/tree/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands
[sheet-18-convert-to-range-2026-11-29--facade]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/facade/f-worksheet.ts
[sheet-18-convert-to-range-2026-11-29--theme-panel]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/SheetTableThemePanel.tsx
[sheet-18-convert-to-range-2026-11-29--settings]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/SheetTableSettingsDialog.tsx
[sheet-18-convert-to-range-2026-11-29--menu]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/menu/schema.ts

---

<a id="sheet-18-public-table-api-options-2026-11-29"></a>

<a id="sheet-18-public-table-api-options-2026-11-29--sheet-18固定表格-facade公开列与创建选项"></a>

## SHEET-18：固定表格 Facade、公开列与创建选项

日期：2026-11-29。固定参考 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**未验收**。续接[固定配置](SHEET-18-table-themes.md#sheet-18-table-config-settings-2026-11-29)、[自定义主题](SHEET-18-table-themes.md#sheet-18-custom-table-themes-2026-11-29)和[转换回普通区域](SHEET-18-table-api.md#sheet-18-convert-to-range-2026-11-29)。本批是同一完整目标中的公开契约补齐，不替代全部SHEET-18、Pro或运行验收。

<a id="sheet-18-public-table-api-options-2026-11-29--固定来源与清点口径"></a>

### 固定来源与清点口径

先查 [FWorkbook mixin][sheet-18-public-table-api-options-2026-11-29--f-workbook]、[FWorksheet mixin][sheet-18-public-table-api-options-2026-11-29--f-worksheet]、[FEnum mixin][sheet-18-public-table-api-options-2026-11-29--f-enum]、[types][sheet-18-public-table-api-options-2026-11-29--types]与[枚举][sheet-18-public-table-api-options-2026-11-29--enum]，再追踪 [add-table命令][sheet-18-public-table-api-options-2026-11-29--add]→[TableManager][sheet-18-public-table-api-options-2026-11-29--manager]→[Table/Column模型][sheet-18-public-table-api-options-2026-11-29--table]/[column][sheet-18-public-table-api-options-2026-11-29--column]→公开信息服务。没有从方法名称推断功能完成。

| 固定分类 | 方法或字段 | 本批实际变化 |
| --- | --- | --- |
| FWorkbook，6方法 | getTableInfo、getTableInfoByName、getTableList、addTable、setTableFilter、removeTable | 全部接同一工作簿/表格模型；创建返回真实新ID，删除/筛选共用已有命令，不建立另一套资源和历史。 |
| FWorksheet，11方法 | setTableColumnFormula、setTableFilterButtons、addTable、setTableFilter、removeTable、setTableRange、setTableName、getSubTableInfos、resetFilter、getTableByCell、addTableTheme | 新补add/filter/list/reset，修正getByCell固定返回，已有配置/公式/主题方法继续复用；非法命名在Facade dispatch前返回false。 |
| FOffice.Enum，5组 | TableColumnFilterTypeEnum、TableConditionTypeEnum、TableNumberCompareTypeEnum、TableStringCompareTypeEnum、TableDateCompareTypeEnum | 固定组成员数4/4/11/6/42，合计67个键值逐一静态核对；包括Quarter/Month与12个月、4个季度，以及数字above/below/topN。 |
| ITableOptions，7字段 | showHeader、showFooter、showAutoFilter、tableStyleId、hasTotalRow、columns、filters | 原创建候选未处理options，本批接到真实范围/样式/字段/公式/筛选和一次内容提交。 |

以上是API方法、enum成员和DTO字段数，不计为Ribbon按钮、函数引擎或算法完成数。新增常驻Ribbon、扩展Ribbon、溢出、Canvas上下文根及可替换UI控件均为0；没有新增界面来掩盖原公开API缺失。

固定 `ITableInfoWithUnitId` 返回id/name、unitId/subUnitId、startColumn/endColumn范围、meta、公开columns、showHeader/showAutoFilter。[公共DTO适配](../../packages/office-studio/src/features/sheet-tables/sheet-table-public-api.ts)返回独立数据副本；列含稳定id、displayName、dataType、formula、array/汇总配置、按钮显隐、meta/style。default列采用string、空formula、true按钮、空meta/style，与固定TableColumn默认值一致。原生列ID等本地字段仍可经handle.getColumns读取，不能拿native ID替代公开稳定id。

该批冻结点领域没有表级meta的输入/服务存储，table-info.meta当时为新空对象；随后主线已补[真实表级meta、创建输入、归一及Office保存来源](SHEET-18-table-api.md#sheet-18-29-table-meta-2026-11-29)。列级publicSource.meta/style与表级meta仍分别保留，不用新进度冒改该批当时的能力或草稿计数；特定DXF metadata解释和实际Office验收继续。

<a id="sheet-18-public-table-api-options-2026-11-29--固定信息查询与操作句柄"></a>

### 固定信息查询与操作句柄

[Facade](../../packages/office-studio/src/api/facade.ts)的workbook列表保持表格模型顺序，按名称查询遵循固定精确字符串匹配；worksheet列表只取本sheet。每个读取核对Worksheet/Range的View权限，返回的range/columns/meta/style可供调用者修改而不影响模型，也不增加历史。

原本地 `getTableByCell` 返回FSheetTable或null，与固定DTO/undefined不同；本批改为固定信息快照/undefined。原本地流式操作保留为 `getTableHandleByCell`，仍返回FSheetTable/null，既有 `getTables`/`getTableById` 也保留handle；[唯一旧契约调用](../../packages/office-studio/tests/sheet-table-filter.contract.test.js)同步迁移。没有让一个返回值同时伪装为领域对象与固定纯DTO。

FWorksheet.addTable的非法语法/与sheet名冲突在dispatch前同步false，Workbook.addTable返回undefined；正常路径携带原始options、捕获revision/history/user并执行同一 `sheet.command.add-table`。命令对冲突/无效名称按固定前缀分配自动名，结合所有sheet名、global和每张sheet的local defined names；Workbook使用预分配真实id确定返回对象，避免固定按原请求name回查时可能误返旧表。命令和Facade不隐式切换活动sheet。

固定filter索引相对表格首列；setTableFilter/resetFilter使用既有完整manual/record/color/condition适配、同一谓词和history。undefined清除指定列条件，不改变其它条件、全局/逐字段按钮配置或普通worksheet筛选。missing table返回false。worksheet调用同时检查本sheet归属，比固定部分方法只传unit/tableId更明确。

<a id="sheet-18-public-table-api-options-2026-11-29--创建模型选项与持久化"></a>

### 创建模型、选项与持久化

[创建选项](../../packages/office-studio/src/features/sheet-tables/sheet-table-creation-options.ts)严格验证7字段、boolean和footer别名、宽度内的稠密columns/允许undefined及hole的filters、有限无环JSON meta/style。public condition中的Date在任何JSON候选复制之前按既有条件normalizer规范化；不先toISOString再改变本地日期含义。[同一列normalizer](../../packages/office-studio/src/features/sheet-tables/sheet-table-public-api.ts)由创建与[配置](../../packages/office-studio/src/features/sheet-tables/sheet-table-config.ts)复用，旧SheetTablePublicColumnInput导出路径保留，避免两套列契约。重复字段名称和全书已占用column ID原子拒绝；未知主题不能悄悄显示默认色。

[创建候选](../../packages/office-studio/src/features/sheet-tables/sheet-table-create.ts)先在原书上校验ID、Office范围、重叠/merge/pivot、全部命名作用域、选项和预算，再建立独立完整候选。默认palette由旧未投影的 `TableStyleMedium2` 改为有真实Canvas定义的 `table-default-0`；显式tableStyleId经已有目录/预设解析，沿原Office写出链。

[基础表模型](../../packages/office-studio/src/features/sheet-tables/sheet-tables.ts)接实际header/footer标志。无header单行表可保持原首行为数据，header+footer几何至少容纳两者；可有无数据的header-only表。showFooter选定矩形最后行为footer，不插入/删除物理行；hasTotalRow本地明确作为footer别名，二者冲突拒绝。固定types对这些flag仍有todo且Table._init未用hasTotalRow，本地此别名及真实几何属于对Office可观察行为的扩展，不伪称固定已经实现。

固定Table._init主要读取options.columns的ID/名称，未完整水合其它列字段；本地保留全部公开列来源，并将header的实际Canvas值与最终caption同步。未提供字段使用既有唯一标题推导；重名后缀限制在255字符且不切断UTF-16代理对，未知/过长默认标题原子拒绝，不创建损坏Office字段。未改名且一致的header保留原cell/富文本等内容；明确更名或唯一化的header按文本值写入，不把以等号开头的caption当作公式。

显式计算列沿唯一 `fillSheetTableCalculatedColumns` 正规化implicit refs、首数据行相对锚定、每行formula和native array/计算列marker；不是仅把formula字符串藏在columns。footer提供label/custom formula或内置函数时，实际写入汇总cell；默认内置使用可见数据的SUBTOTAL 101/102/103/104/105/107/109/110，列标题按结构化引用转义。固定创建过程未完成的这些列字段，本地按真实链路扩展；尚无footer作者配置的格保留其已有内容，数据类型metadata不强制改写cell标量。

初始filters走同一SheetTableCriteria/refresh，showAutoFilter=false只隐藏按钮，不抛弃条件。创建不修改普通sheet.autoFilter。创建选项中的字段meta/style继续由既有列publicSource与原生Office sidecar适配；内部save/reopen保持完整候选及各独立身份，实际XLSX往返未运行。

<a id="sheet-18-public-table-api-options-2026-11-29--单一命令与计算边界"></a>

### 单一命令与计算边界

[创建注册](../../packages/office-studio/src/api/sheet-table-commands.ts)原来只commit candidate.tables，无法携带新增header/计算/汇总cell；现在一次替换完整准备候选，实际cells/表格/筛选/样式一起加入原内容历史。所有候选变值进入既有STOP验证，完整cell/资源权限覆盖全部实际改动，guard/raw参数签名、model/revision/history/user/host在准备和最终commit重复核对。主线BeforeCommand集合增加add-table，nested options也不能在hook后替换再继续发布。提交后通知真实sheet/range，不谎报物理行列移动。

创建仍按固定同步命令契约运行。全书候选、header与初始计算/汇总的准入预算默认256MiB，含序列化长度、候选/history及公式大小估算；超过时返回 `TABLE_CREATE_MEMORY_LIMIT`，不分配大量部分公式cell。这不是实测heap或性能证明；源模型序列化/克隆、公式填充及筛选仍有同步长任务风险，当前没有新增Worker/WASM任务或跨边界transfer，也不称零拷贝。大型创建/计算列的Worker/Rust/WASM与性能/峰值内存验收仍属于完整目标，预算错误不作为永久范围缩减。

<a id="sheet-18-public-table-api-options-2026-11-29--草稿静态与剩余"></a>

### 草稿、静态与剩余

[20条新契约草稿](../../packages/office-studio/tests/sheet-table-public-api.contract.test.js)覆盖5枚举、列JSON/共享normalizer、Date先规范化、option形状/holes/冲突、真实默认palette与标题、全字段/array/totals/过滤、无header与footer几何、column ID/name/theme/merge/pivot、全作用域命名、独立info DTO、公式准入预算、FOffice Enum、Workbook/Worksheet创建一次undo/internal reopen、非法名称dispatch前返回、真实新ID、固定DTO与handle、filter/reset、删除、STOP/权限、BeforeCommand/陈旧owner及View查询。

[浏览器草稿](../../tests/browser/sheet-data-toolbar.spec.ts)新增2条：公开创建后真实Canvas标题/array/计算值/初始筛选/表头控件与一次undo；headerless保首行数据及resetFilter不揭示隐藏按钮。没有为本批新建自绘或原生表单控件。

静态10段脚本、287处相对引用，语法/路径错误0、行尾空白0；node --check与相关diff空白检查通过。按AST只读对照固定Facade6/11方法声明均存在，本地5组67枚举键和值与固定源码逐项一致；这些静态结果不等于运行功能验收。未执行测试、类型检查、构建、Rust/WASM、dev、浏览器、Office或基准。

全部能力保持未验收。表级meta入口/持久化、未用主题完整Office目录、原生复杂样式、联合/跨上下文结构化引用、完整表格设计、全部Office样本、协作权限和大型Worker路径继续推进；不能以本批公开方法声明或静态计数宣称全部表格已完成。

[sheet-18-public-table-api-options-2026-11-29--f-workbook]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/facade/f-workbook.ts
[sheet-18-public-table-api-options-2026-11-29--f-worksheet]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/facade/f-worksheet.ts
[sheet-18-public-table-api-options-2026-11-29--f-enum]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/facade/f-enum.ts
[sheet-18-public-table-api-options-2026-11-29--types]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/types/type.ts
[sheet-18-public-table-api-options-2026-11-29--enum]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/types/enum.ts
[sheet-18-public-table-api-options-2026-11-29--add]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/commands/add-sheet-table.command.ts
[sheet-18-public-table-api-options-2026-11-29--manager]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table-manager.ts
[sheet-18-public-table-api-options-2026-11-29--table]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table.ts
[sheet-18-public-table-api-options-2026-11-29--column]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table-column.ts

---

<a id="sheet-18-table-selector-entry-review"></a>

<a id="sheet-18-table-selector-entry-review--sheet-18表格选择器与创建入口续核"></a>

## SHEET-18：表格选择器与创建入口续核

记录日期：2026-11-27；创建接线续作日期：2026-11-28。状态：固定表格创建根、真实范围弹窗、Studio 命令、权限、一次内容历史及宿主生命周期已落盘，合同与浏览器草稿未运行；SHEET-18 仍未验收。

<a id="sheet-18-table-selector-entry-review--固定来源与入口清点"></a>

### 固定来源与入口清点

固定上游为 `E:/rust_test/univer` v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。以下为公开 OSS 文件；本轮未安装或执行 Univer SDK。

| 来源 | 已核实契约 |
| --- | --- |
| [table UI schema](../../../univer/packages/sheets-table-ui/src/menu/schema.ts) | Data / ORGANIZATION 的 sheet.operation.open-table-selector，order 2、grid row 1 / column 2；MAIN_AREA / LAYOUT 下表专属插入、删除两个上下文根，各有行/列两个子项 |
| [table UI menu](../../../univer/packages/sheets-table-ui/src/menu/menu.ts) | 根是 Button，Sheets 工作簿决定显隐；getCurrentRangeDisable$(accessor, {}, true) 决定禁用。表内选区决定上下文显隐，表头行另有限制 |
| [menu-util.ts](../../../univer/packages/sheets-ui/src/menu/menu-util.ts) | 第三个参数为 supportCellEdit，允许编辑桥/公式栏处于编辑态，不能解释成单选条件。实际禁用包括无工作簿/活动表、图形焦点和 WorkbookEditablePermission；默认参数没有另指定 worksheet/range 权限类型 |
| [open-table-selector.operation.ts](../../../univer/packages/sheets-table-ui/src/commands/operations/open-table-selector.operation.ts) | 使用最后选区，单格向上/左/右/下扩展连续区域，打开 300px 范围弹窗；取消返回无范围，确认调用 sheet.command.add-table |
| [SheetTableSelector.tsx](../../../univer/packages/sheets-table-ui/src/views/components/SheetTableSelector.tsx) | 单范围、不跨 sheet；拒绝合并区、其他表重叠和仅一行。既有表范围更新另要求原表头位置及范围相交 |
| [add-sheet-table.command.ts](../../../univer/packages/sheets-table/src/commands/commands/add-sheet-table.command.ts) | 缺省或无效名称按本地化前缀自动生成，冲突集合包括表与定义名称；创建列，执行 Add mutation，并按 workbook 保存 Delete 逆 mutation 的内容历史 |
| [add-sheet-table.mutation.ts](../../../univer/packages/sheets-table/src/commands/mutations/add-sheet-table.mutation.ts)、[table.service.ts](../../../univer/packages/sheets-table/src/services/table.service.ts) | mutation 将 range/header/options/meta 交给 SheetTableService → TableManager，并返回 true；这两层未见创建权限 guard，不能把 UI 禁用等同命令层拒绝已证实 |
| [table-manager.ts](../../../univer/packages/sheets-table/src/models/table-manager.ts)、[util.ts](../../../univer/packages/sheets-table/src/util.ts) | 表模型、列头和 JSON；convertCellDataToString 支持富文本、字符串、数字和布尔 TRUE/FALSE，getExistingNamesSet 纳入定义名称 |
| [sheets-table.controller.ts](../../../univer/packages/sheets-table/src/controllers/sheets-table.controller.ts)、[const.ts](../../../univer/packages/sheets-table/src/const.ts) | 注册 SHEET_TABLE_PLUGIN 的资源读写与单位生命周期 |

分类计数：该固定 schema 有 Sheets 扩展 Ribbon 根 1、MAIN_AREA 上下文根 2、上下文动作 4；创建根没有 selector 子项或独立快捷键。More 复用同一根，没有另加业务根。本轮未将全表格 API、动态表头控件或其他上下文命令与这 7 个静态入口相加；完整 SHEET-18 清点和验收范围保持不变。

<a id="sheet-18-table-selector-entry-review--本地现状与创建边界"></a>

### 本地现状与创建边界

| 本地文件/链路 | 已有行为 | 实际缺口 |
| --- | --- | --- |
| [sheet-tables.ts](../../packages/office-studio/src/features/sheet-tables/sheet-tables.ts) | create/resize/totals/delete 纯函数；create 需要显式名称，拒绝单行、表重叠和合并交叠，默认 TableStyleMedium2。真实 add-table 现经命令候选调用 create | 后续 resize/totals/delete 的完整工作台与公开资源入口仍须逐条核对，不能由创建链路推定完成 |
| 同一模型创建与调整 | 创建读取完整本地 richText 文本、数字和 TRUE/FALSE，保留原空表头与唯一列名规则；命令传入本地化表/列前缀，resize 保留列数 | 完整公开 p/body 优先契约与变列数的调整未实现；本地化资源不足时沿用 Table/Column 缺省 |
| [domain/model.ts](../../packages/office-studio/src/domain/model.ts)、[workbookNormalizer.ts](../../packages/office-studio/src/parser/workbookNormalizer.ts) | 原生表格的 ID/name/range/columns/header/totals/style/autoFilter 基础字段；定义名称保存在 workbook.metadata.definedNames/localDefinedNames | 没有完整上游 options/meta 或 SHEET_TABLE_PLUGIN 公共资源映射；这些基础字段不能当作完整表模型保真 |
| [excelViewAdapter.ts](../../packages/office-studio/src/services/excelViewAdapter.ts) | 保留本地 tables，并从表筛选派生隐藏行；创建后工作台应用该投影，不重复提交内容历史 | 后续专属操作、表头控件与筛选排序仍需完整闭环 |
| [xlsx_table.rs](../../crates/office-writer/src/xlsx_table.rs)、[xlsx.rs](../../crates/office-writer/src/xlsx.rs) | 写原生 table XML、列名、header/totals/style 和 worksheet tableParts | 当前表 XML 总写空 autoFilter ref；不能声明表筛选条件完整往返或创建后独立 XLSX 重开已验证 |
| [sheet-ribbon.ts](../../packages/office-studio/src/components/spreadsheet/sheet-ribbon.ts) | 新增固定 Data/organization order 2、grid row 1 / column 2 创建根；增强“分组显示”移到 row 1 / column 4，保留原大纲设置位置 | Classic/grid/More、主题、真实禁用态和窄屏入口仍未运行验收 |

权限结论：领域 createSheetTable 保持纯模型函数，不接受用户或宿主。真实命令现复用 Studio 的 assertCanViewWorksheet/Range、assertCanEditWorksheet/Range，在打开与确认时核对文档、工作表、revision、history generation、user 与活动宿主，创建权限覆盖最终完整范围；候选前、候选后及 commit mutator 再查 owner 与范围权限。对上游其他全局拦截器的直接 API 权限效果仍未核实，不以本项目额外 guard 冒称上游已具备相同实现。

<a id="sheet-18-table-selector-entry-review--2026-11-28-实际创建接线"></a>

### 2026-11-28 实际创建接线

前轮创建方案已按现有架构实施。保持已有严格领域调用行为；新增外部参数在命令入口校验，内部使用同一领域候选。单格范围复用现有 expandSheetContinuousRange，多格保留末选区原范围，没有另建连续区域算法。创建根使本地常规 Sheets 根增量为 **+1**；Docs、表格上下文、独立溢出和选择器子项增量为 0，此增量不计作功能验收。

| 文件 | 实际职责 |
| --- | --- |
| [sheet-table-create.ts](../../packages/office-studio/src/features/sheet-tables/sheet-table-create.ts) | 真实两个命令 ID、类型化参数/请求、身份校验、连续区域、地址与公开范围 DTO；有效名称保留，无效/冲突名称按表及 definedNames/localDefinedNames 生成默认名 |
| [sheet-table-commands.ts](../../packages/office-studio/src/api/sheet-table-commands.ts) | 注册 open-table-selector / add-table，typed 事件请求不写历史；确认生成领域候选后一次 commitWorkbook，显式保存 revision/history 与权限 guard |
| [SheetTableSelectorDialog.vue](../../packages/office-studio/src/components/spreadsheet/SheetTableSelectorDialog.vue) | 300px Ant Modal、Form/FormItem/Input/Button/Alert；单范围草稿、确认错误、取消和组合输入；afterClose 使用库的函数 prop，关闭库自带回焦 |
| [use-sheet-table-workbench.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-table-workbench.ts) | 活动宿主、模型对象身份、请求 revision/history/user 与会话 generation；切换/销毁取消，提交与 UI 刷新后再查归属，动画结束后恢复合法焦点 |
| [office-studio.ts](../../packages/office-studio/src/api/office-studio.ts)、[events.ts](../../packages/office-studio/src/api/events.ts)、[index.ts](../../packages/office-studio/src/index.ts) | 主任务注册/释放命令，公开类型化 SheetTableSelectorRequested 事件及命令/请求类型 |
| [sheet-ribbon.ts](../../packages/office-studio/src/components/spreadsheet/sheet-ribbon.ts) | 固定创建根、tableAvailable/tableEditable 状态和 grid 位置；移动本地增强大纲项 |
| [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) | hook/弹窗与命令装配；普通单格编辑先 finishEdit，组字/图形/冲突弹层拒绝开窗；已有弹窗的延迟回焦避开表格输入；发布新投影而不重复内容历史 |
| [sheet-table-command.contract.test.js](../../packages/office-studio/tests/sheet-table-command.contract.test.js) | 10 个未运行声明：纯候选与真实 Studio 创建、默认名/表头、完整范围权限、合并/重叠、非法参数、owner、取消、Undo/Redo 与内部保存重开 |
| [sheet-table-host.contract.test.js](../../packages/office-studio/tests/sheet-table-host.contract.test.js) | 10 个未运行声明：真实 Studio/hook 的请求、阻塞、取消、错误校正、失效、同 ID 模型更换、销毁、重入发布/刷新与延迟焦点 |
| [sheet-table-selector.browser.test.js](../../packages/office-studio/tests/sheet-table-selector.browser.test.js)、[真实夹具](../../packages/office-studio/tests/fixtures/sheet-table-selector.html) | 7 个参数化声明，计划展开为 classic/grid 的 14 场景；真实 ExcelWorkbench、Ant Modal 与 Canvas2D，覆盖输入/IME、保护/冲突、取消、历史和内部重开 |

模块归属为 table feature 的同步模型、API 命令和 Vue 工作台视图；当前创建候选复用 TypeScript 模型，连续区域路径仍需同数据集基准决定大规模 Worker/Rust/WASM 分派。本批不变更 WASM 内存所有权或跨边界协议，不能把逐单元格读取记为已优化。

创建闭环的验收必须覆盖：打开后不修改内容，取消不写历史，拒绝合并/重叠/受保护输入，确认只产生一次内容事务，撤销重做恢复模型，保存后独立重开保留表身份、范围、列与样式。当前没有运行任何这些验证。

完整 SHEET-18 仍包括表专属插删、范围/列调整、计算列、自动扩展、筛选排序联动、结构化引用、转换为范围、公开 Facade/资源和 Office 全面往返。创建接线是后续批次的依赖，不降低这些目标，也不以新增 root 标记功能完成。

<a id="sheet-18-table-selector-entry-review--table-header-merge-domain-continuation"></a>

<a id="sheet-18-table-selector-entry-review--既有表头与合并交叠续修"></a>

### 既有表头与合并交叠续修

前轮小补仅修改既有同步 [sheet-tables.ts](../../packages/office-studio/src/features/sheet-tables/sheet-tables.ts)，当时尚未实施创建接线；2026-11-28 的实际接线以上节为准。固定 [util.ts](../../../univer/packages/sheets-table/src/util.ts) 的 `convertCellDataToString` 和 [table-manager.ts](../../../univer/packages/sheets-table/src/models/table-manager.ts) 的 `getColumnHeader` 明确读取正文、标量值和布尔 TRUE/FALSE；[SheetTableSelector.tsx](../../../univer/packages/sheets-table-ui/src/views/components/SheetTableSelector.tsx) 明确拒绝与合并区相交的表范围。

本地 `readUniqueHeaders` 现在优先连接完整 `richText` 运行，数字使用保存值而非格式化 display，布尔及公式布尔缓存复用 `normalizeSheetCellValueType` 输出 TRUE/FALSE。强制字符串保留文本；空运行正文不借用旧缓存值。原有 trim、ColumnN 空表头和不区分大小写的 `_2` 后缀保持，创建不修改源单元格、运行、公式或样式。

`createSheetTable` 在构造表候选前拒绝包含、被包含、边缘接触及部分交叠的合并区域；四侧相邻合并允许。这里把公开 selector 的合并语义落实在本项目既有领域创建入口，不声称固定上游 Add mutation 已有相同 guard。没有新增内部重复校验、UI、命令、公共 DTO 或 Worker/WASM 协议。

新增 [sheet-tables.contract.test.js](../../packages/office-studio/tests/sheet-tables.contract.test.js) 的 6 个测试声明，直接测真实领域函数与既有快照归一化：标量/重复/空表头、声明和缓存布尔、富文本与来源保留、合并交叠拒绝及原子性、四侧邻接、内部保存重开和旧严格名称调用。全部未运行；内部重开草稿不能替代真实 UI 内容历史或 Office 重导入证据。

完整公开 `p.body.dataStream` 与非文本正文、表列调整和结构资源/Office 目标仍有缺口；创建/权限/历史接线已按上节实施，但真实验收仍后置。此补项没有性能实测，也没有将现有逐列表头读取记为性能优化。SHEET-18 保持未验收。

<a id="sheet-18-table-selector-entry-review--前轮只读核对与验证"></a>

### 前轮只读核对与验证

前轮仅新增本证据，表格实现与公开接口均未改变。前轮已静态读取上述固定源码和本地调用，原 19 个本地来源链接存在；该历史记录不覆盖本次续修。所有测试、类型检查、构建、Rust/WASM、dev、浏览器及基准继续后置。没有文件样本验证或性能实测，SHEET-18 保持 **未验收**。

2026-11-28 创建批的只读收尾覆盖上述 10 个生产/草稿/夹具文件：10 段脚本、2 个 Vue 模板、2 个样式块及 185 处本地模块引用语法/路径通过；三份 `.mjs` 均通过 `node --check`。本证据的 37 个本地文件目标（其中 15 个固定上游目标）存在，命令/host/browser 声明分别为 10/10/7，浏览器计划按两种布局展开为 14 场景。限定 `git diff --check` 通过，仅提示现有 LF/CRLF 约定；没有运行测试、类型检查、构建、Rust/WASM、dev、浏览器、Office 往返或性能基准。
