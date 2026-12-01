# Sheets 颜色、复合条件与日期组的 Office 保真

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-11 / SHEET-18 / SHEET-29 颜色筛选的 Office 边界](#sheet-11-29-color-filter-office-2026-11-28)
- [SHEET-11/29：复合筛选、通配符与共享读写边界](#sheet-11-29-compound-filter-office-2026-11-29)
- [SHEET-11/18/29：原生日期分组条件](#sheet-11-29-native-date-groups-2026-11-29)

<a id="sheet-11-29-color-filter-office-2026-11-28"></a>

<a id="sheet-11-29-color-filter-office-2026-11-28--sheet-11--sheet-18--sheet-29-颜色筛选的-office-边界"></a>

## SHEET-11 / SHEET-18 / SHEET-29 颜色筛选的 Office 边界

状态：已落盘，未验收。固定 Univer v1.6.0：`eaf4cfa04fabdbcfc922c692f3450459f8a29546`。前端入口与固定模型依据见[筛选表头及颜色条件记录](SHEET-11-12-filter-sort.md#sheet-11-filter-header-color-2026-11-28)；本记录说明共享模型、派生数据和原生 Office 读写。

<a id="sheet-11-29-color-filter-office-2026-11-28--数据和读写"></a>

### 数据和读写

[领域模型](../../packages/office-studio/src/domain/model.ts)增加 `SheetColorFilter`：`cellFillColors?: (string | null)[]` 和 `cellTextColors?: string[]`。填充字段存在时优先，null 表示无填充；空数组保留“无颜色匹配”的语义。前端[边界归一化](../../packages/office-studio/src/parser/workbookAutoFilter.ts)检查有界数组、文本长度并去重；Rust 类型和快照按相同字段保存。

Microsoft 的[标准颜色筛选规格](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.colorfilter)规定 `colorFilter` 通过 `dxfId` 指向 styles part 的差异样式，`cellColor` 区分填充/文字。核对日期 2026-11-28。标准单个条件表达一个颜色，项目中的多色数组没有等价的标准原生多选表达。

[writer 颜色适配](../../crates/office-writer/src/xlsx_filter_color.rs)实际向现有 StyleRegistry 注册 dxf，生成填充、无填充或字体的 `colorFilter`，不以值筛选冒充颜色筛选。空数组使用已有互斥条件表达无匹配。多色选择写首个原生条件，同时保留完整项目快照与当前隐藏行，并返回 `AUTOFILTER_MULTIPLE_COLORS` 诊断：Office 重新应用单个原生颜色时可能不同。该差异不记为原生多色互操作已完成。

工作表沿已有 axis/filter extension 保存完整 typed 状态；[结构化表 writer](../../crates/office-writer/src/xlsx_table.rs)在 table extLst 中增加独立的 `urn:office-studio:table-filter:1` 快照，保留原有未知扩展、列身份、按钮状态和排序来源。表格的 `filteredRows` 也参加 worksheet 隐藏行输出，与手动隐藏原因分别存储。

[共享颜色解码](../../crates/office-io-common/src/filter_color.rs)读取实际 dxf 中的填充/字体、主题+tint、自定义 indexed palette；复用已有颜色实现。[解析适配](../../crates/office-parser/src/sheet_filter_color.rs)按引用的索引流式提取 dxf，复用现有 OPC 主题/调色板读取。工作表及表格通过相同解码器恢复可编辑条件。

[过滤指纹](../../crates/office-io-common/src/filter_projection.rs)加入解析后的实际颜色依赖。Office 只改 dxf/theme/palette、保留原 dxfId 时也会使旧快照失效，转读当前原生规则。缺失资源、不可解释图案/渐变或无效来源不会伪造颜色结果；完整 native XML 和当时隐藏行保留，并输出诊断。更深层的图案/渐变匹配、富文本各运行颜色、未知样式资源的再次导出仍须继续实现和验收。

<a id="sheet-11-29-color-filter-office-2026-11-28--合并单元格与跨模块派生"></a>

### 合并单元格与跨模块派生

固定 `Worksheet.iterateByColumn(false,false)` 返回完整 merge rowSpan，`FilterColumn.calc` 对整个组处理。因此 AutoFilter 的 ref 末行落在合并区内部时，`cachedFilteredOut` 可合法包含 ref 末行之后的行；入口不自动扩展 ref。源码路径和整组前端实现见上述筛选记录。

TypeScript 与 Rust 的 typed cache 保留这些行，仍拒绝标题行、重复及 Office 绝对越界；writer 另检查显式工作表 rowCount。criteria 列和范围本身的校验未放宽。标准 XLSX hidden 位不能独立区分手动/过滤原因，因此外部文件初始缓存仍保守读取 ref 内隐藏行，前端依照真实合并模型重新计算；项目精确快照保存完整整组结果。

共享 Studio、Facade、图表可见性/放置、切片器成员/原生筛选和 view/normalizer 已将整本工作簿传给颜色派生。颜色读取复用有效样式与既有条件格式/公式求值，保留跨表、日期系统、名称和继承；不会将条件格式结果写为单元格底色。切片器对空白单元格也传真实行列，避免错误读取 A1 的条件颜色。

<a id="sheet-11-29-color-filter-office-2026-11-28--草稿与检查边界"></a>

### 草稿与检查边界

- [共享颜色/签名单元草稿](../../crates/office-io-common/src/filter_color.rs)：填充/无填充/字体、主题/调色板、默认布尔标志、缺资源及实际颜色变化。
- [解析写出往返草稿](../../crates/office-parser/src/sheet_filter_roundtrip_tests.rs)：工作表五种颜色状态、外部 dxf 编辑、缺失资源、结构化表多色快照/隐藏原因和跨 ref 合并缓存。
- 前端模型、API、面板与浏览器草稿见[筛选证据](SHEET-11-12-filter-sort.md#sheet-11-filter-header-color-2026-11-28)。

全部草稿未运行；没有执行类型、前端构建、Rust/WASM 检查、Office 文件重开、浏览器或性能测量。此处仅记录实现和只读语法/引用检查，不宣称已通过产品验收或优化达标。常规 Ribbon 根增量 0，全部 65 个顶层功能组继续未验收。

---

<a id="sheet-11-29-compound-filter-office-2026-11-29"></a>

<a id="sheet-11-29-compound-filter-office-2026-11-29--sheet-1129复合筛选通配符与共享读写边界"></a>

## SHEET-11/29：复合筛选、通配符与共享读写边界

固定参考：Univer v1.6.0，`eaf4cfa04fabdbcfc922c692f3450459f8a29546`。本批复用现有筛选面板、列候选、统一命令和内容历史，不新增常规 Ribbon 根入口。功能保持未验收。

<a id="sheet-11-29-compound-filter-office-2026-11-29--固定源码与模型"></a>

### 固定源码与模型

[types.ts::ICustomFilters](../../../univer/packages/sheets-filter/src/models/types.ts) 明确只接一至两个子条件；[filter-model.ts::customFilterFnFactory](../../../univer/packages/sheets-filter/src/models/filter-model.ts) 在两条条件时按 `and` 选择 AND，否则 OR。固定 [custom-filters.ts](../../../univer/packages/sheets-filter/src/models/custom-filters.ts) 与 [escape.ts](../../../univer/packages/core/src/common/regexp/escape.ts) 是文本通配符来源；`*`、`?` 参与匹配，`~` 在该固定实现中是普通字符。

本地新增 `SheetCompoundFilter { kind: 'compound'; join: 'and' | 'or'; conditions: [SheetConditionFilter] | [SheetConditionFilter, SheetConditionFilter] }`，不允许嵌套 compound/value/color。现有 `SheetConditionFilter` 的类型化值、显式 null、第二操作数和本地大小写扩展完整保留。日期树只组织候选，选择结果仍保存原始 `selectedItems`，不新增日期树持久化模型。

Office公开语义另按2026-11-29查阅的微软[筛选说明](https://support.microsoft.com/en-gb/excel/get-started/filter-data-in-a-range-or-table-in-excel)、[文本筛选通配符](https://support.microsoft.com/en-au/excel/using-wildcard-characters-in-searches)和[Open XML CustomFilters](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.customfilters?view=openxml-2.9.1)核对：文本模式可用星号/问号，波浪号用于转义，原生自定义筛选组合两条比较。本地固定Univer的字面波浪号与Office转义分别适配，不把两者说成同一规则。

<a id="sheet-11-29-compound-filter-office-2026-11-29--生产闭环"></a>

### 生产闭环

- [model.ts](../../packages/office-studio/src/domain/model.ts)、[workbookAutoFilter.ts](../../packages/office-studio/src/parser/workbookAutoFilter.ts)：公开类型与解析 DTO 同步，检查 join、1–2 条数量、非嵌套条件、有限标量、操作数和布尔大小写标志，解码结果不共享输入子对象。
- [sort-filter-engine.ts](../../packages/office-studio/src/features/sheet-sort-filter/sort-filter-engine.ts)：复合条件复用现有条件谓词，以 every/some 求值；单条件和双条件使用同一通配符实现。面板、候选、权限、内容历史及日期树交互见 Sheets 子任务的专项记录。
- [sheet-clipboard-resource-validation.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard-resource-validation.ts)：结构化表格资源允许颜色与复合条件，拒绝错误 join、嵌套和缺失操作数；完整合并组的过滤缓存允许越过ref末行，与IO保持相同绝对边界，并拒绝标题行和重复行。
- [chart-source-import-dates.ts](../../packages/office-studio/src/features/charts/chart-source-import-dates.ts)：跨工作簿日期依赖导入同时换算两条条件各自的操作数；非日期列与颜色条件保留，仍用统一日历转换，避免给颜色模型读取不存在的比较字段。
- [sheet_filter_import.rs](../../crates/office-parser/src/sheet_filter_import.rs)：worksheet/table 的项目快照均可恢复复合模型；标准 XLSX 两项 customFilters 可投影一般 AND/OR，既有 between/notBetween 与“空/非空同时成立”的兼容归一化保留。
- [xlsx_filter.rs](../../crates/office-writer/src/xlsx_filter.rs)、[xlsx_filter_compound.rs](../../crates/office-writer/src/xlsx_filter_compound.rs)：worksheet/table 共用验证与快照。可原生表示的两项条件写真正 `customFilters and="1|0"`，保留所有条件与当前过滤行，不使用按钮提示替代数据行为。
- native 文本写出保留 `*`、`?`，仅将本地字面 `~` 写成 Office 的 `~~`；ordering/interval 的普通文本仍按字面转义。导入支持一般 `*`/`?` 模式。标准 Office 的 `~*`/`~?` 表示字面通配符，当前固定条件模型没有等价的字面模式，遇到时保留完整 `sourceAutoFilter` 与实际隐藏行，明确留下适配缺口，不错误投影成通配匹配。
- [workbookNormalizer.ts](../../packages/office-studio/src/parser/workbookNormalizer.ts)：外部文件的过滤/手动隐藏原因在所有 sheet、名称、日历及切片器组装后再对账，颜色条件可读取跨表引用；匹配的项目精确快照不无条件重算旧缓存。

<a id="sheet-11-29-compound-filter-office-2026-11-29--原生表达限制与剩余"></a>

### 原生表达限制与剩余

本地两条条件各自可含 between/notBetween 或 isError，但标准 Office 一列最多两个原生比较项，且没有同等动态错误类型条件。不能原生表示时，写出当前可见成员快照，给出 `AUTOFILTER_COMPOUND_SNAPSHOT`，完整表达式保留在项目扩展；Office 后续 reapply 不保证等价。大小写、混合标量、null 与文本 locale 的原生差异继续给出原诊断。没有将这些限制改写为本项目最终功能范围。

日期分组树、compound 与 wildcard 的运行、历史、浏览器和 Office 独立重开均未验收；标准 native dateGroupItem、任意字面 wildcard、Top10/动态筛选等适配与大型 Worker 筛选仍需继续推进。

本轮共享复核时既有值筛选的 `selectionMode`、`recordSelection`、`recordDate1904` 在TS保留，而Rust的Values变体仅包含selectedItems；随后同日已在[表格与成员保存续批](SHEET-11-18-table-filters.md#sheet-11-18-29-table-filter-persistence-2026-11-29)补共用DTO、完整项目快照及原生表示/诊断。此处是发现时间的边界记录，不能继续把它当成当前完全未实施；新的Office独立往返仍未验收。

主线新增 [4 个共享边界契约草稿](../../packages/office-studio/tests/sheet-filter-boundaries.contract.test.js)，以及 [6 个 Rust 读写草稿](../../crates/office-parser/src/sheet_filter_roundtrip_tests.rs)，覆盖双条件完整重开、外部 join 失效指纹、原生表达限制、非法结构、wildcard/tilde 与无法投影的字面模式。另保留本轮两个 normalizer/cache 草稿，均未运行。WASM 构建例外与 Vite 修复验证独立记录在 [COMMON-11](COMMON-11-wasm-performance.md#common-11-wasm-build-and-vite-import-2026-11-29)，不提升上述功能验收状态。

---

<a id="sheet-11-29-native-date-groups-2026-11-29"></a>

<a id="sheet-11-29-native-date-groups-2026-11-29--sheet-111829原生日期分组条件"></a>

## SHEET-11/18/29：原生日期分组条件

日期：2026-11-29。固定上游仍为 `E:/rust_test/univer` v1.6.0、`eaf4cfa04fabdbcfc922c692f3450459f8a29546`，承接[日期树入口](SHEET-11-12-filter-sort.md#sheet-11-date-tree-compound-2026-11-29)及[完整表格条件/Office边界](SHEET-11-18-table-filters.md#sheet-11-18-29-table-condition-office-2026-11-29)。生产代码及草稿已落盘，运行验证后置，所有功能组保持未验收。

<a id="sheet-11-29-native-date-groups-2026-11-29--来源和模型"></a>

### 来源和模型

固定表格日期比较依据[date-filter-util.ts](../../../univer/packages/sheets-table/src/models/filter-util/date-filter-util.ts)，复用已有date/logic canonical谓词，未增加第二套应用筛选引擎。原生OOXML依据 Microsoft 的 [DateGroupItem](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.dategroupitem?view=openxml-3.0.1) 与 [Filters](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.filters?view=openxml-3.0.1)：一列可选择多个日期组，calendarType决定解释日历，dateTimeGrouping决定年/月/日/时/分/秒粒度。

新[filter_date_groups.rs](../../crates/office-io-common/src/filter_date_groups.rs)只做读写适配。纯Gregorian日期组转换成真实ISO半开区间，即 `afterOrEqual(start) AND before(nextPeriod)`，多个组以OR组合；不扫描当前单元格，也不冻结为当前存在的值列表。重复组去重，OR按每节点最多16子项组装，完整结果继续执行深度8/总节点128的既有预算；越界不返回部分日期组。

日期上下界使用实际workbook.date1904；1900系统保留虚构2月29日，1904系统使用真实公历。9999年末没有虚构的ISO year10000，利用既有日期谓词的实际存储日期上界表达最后区间。native日/月粒度按完整时间段匹配，不能只按当前显示文本选中某个值。

<a id="sheet-11-29-native-date-groups-2026-11-29--读写和来源失效"></a>

### 读写和来源失效

[sheet_filter_import.rs](../../crates/office-parser/src/sheet_filter_import.rs)遇到dateGroupItem后将完整filters交给共享适配器；worksheet和table的[轴适配](../../crates/office-parser/src/sheet_dimension_sidecar.rs)、[表格适配](../../crates/office-parser/src/table_sidecar.rs)由[parser](../../crates/office-parser/src/parser.rs)传入真实日期系统。结果仍为既有 `{kind:'tableCondition',filterInfo}`，TS schema、UI、Worker/WASM协议没有变化。

[xlsx_table_condition.rs](../../crates/office-writer/src/xlsx_table_condition.rs)识别精确ISO分组区间/OR树并反向输出真正的 `filters/dateGroupItem`，不把多日期组降级成成员快照或最多两个customFilter。只匹配精确整周期边界；普通作者日期逻辑仍按原custom/dynamic/snapshot路径保存。完整作者定义保存在既有项目扩展，原生字段变化使旧指纹失效，重开读取当前日期组。

混合日期组+标量/blank的联合条件、非Gregorian日历、未知扩展或超预算表达当前保留完整source和实际隐藏行，并明确诊断，不丢掉未投影部分再声称已支持整列。标准Office与本地public Number转换、文本/布尔日期、1900虚构日和时区仍有差异；本批不以可读快照代表独立Excel重新应用等价。

<a id="sheet-11-29-native-date-groups-2026-11-29--草稿和剩余"></a>

### 草稿和剩余

新增common模块5个声明，覆盖六粒度、两个日期系统与虚构日、去重/有界OR、混合/错误来源拒绝及最大年份/非精确区间。新增[真实ZIP读写草稿](../../crates/office-parser/src/sheet_date_group_roundtrip_tests.rs)4个声明，覆盖原生日期组投影、表格真实dateGroupItem写出和外部修改失效、真实workbook日历、混合/非Gregorian规则完整保留。全部未运行。

本批只读语法/引用/来源/diff检查不构成功能验收；累计范围见[续接记录](WORKBENCH-CONTINUATION-2026-11-28.md)。混合联合模型、其他日历、大型日期组的有界Worker协议、实际Office/浏览器与性能目标继续推进，未把暂未投影改成范围删除。
