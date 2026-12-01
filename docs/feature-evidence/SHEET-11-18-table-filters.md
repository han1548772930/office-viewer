# Sheets 结构化表格筛选、排序与原生条件

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-11/18/29：完整表格条件的共享模型与 Office 保存](#sheet-11-18-29-table-condition-office-2026-11-29)
- [SHEET-11/18/29：表格筛选、排序状态与成员快照](#sheet-11-18-29-table-filter-persistence-2026-11-29)
- [SHEET-11 / SHEET-18：完整表格条件、动态求值与逻辑表单](#sheet-11-18-table-condition-2026-11-29)
- [SHEET-11 / SHEET-12 / SHEET-18：结构化表格筛选、排序与独立目标](#sheet-11-18-table-filter-sort-2026-11-29)

<a id="sheet-11-18-29-table-condition-office-2026-11-29"></a>

<a id="sheet-11-18-29-table-condition-office-2026-11-29--sheet-111829完整表格条件的共享模型与-office-保存"></a>

## SHEET-11/18/29：完整表格条件的共享模型与 Office 保存

日期：2026-11-29。固定来源 `E:/rust_test/univer` v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。承接[表格按钮、排序和成员保存](SHEET-11-18-table-filters.md#sheet-11-18-29-table-filter-persistence-2026-11-29)，前端入口、算法、权限、历史和 Ant Form 见[条件筛选专项](SHEET-11-18-table-filters.md#sheet-11-18-table-condition-2026-11-29)。本批生产代码和草稿已落盘，全部运行验证后置，功能保持未验收。

<a id="sheet-11-18-29-table-condition-office-2026-11-29--固定来源与语义"></a>

### 固定来源与语义

| 来源 | 核实结果与本地处理 |
| --- | --- |
| [enum.ts](../../../univer/packages/sheets-table/src/types/enum.ts)、[type.ts](../../../univer/packages/sheets-table/src/types/type.ts) | 公开 string/number/date/logic 四类；文本6种、数字11种、日期40种具体比较及 quarter/month 分类别名。逻辑公开类型误列数字比较枚举，没有明确 AND/OR 语义；本项目显式支持 and/or，不猜 equal 等数字比较器的逻辑含义 |
| [condition.ts](../../../univer/packages/sheets-table/src/models/filter-util/condition.ts) | 区分 Number(v)、字符串/布尔/富正文和缺值；动态数字与 logic 分支当前返回恒真，不将该缺口作为本项目交付上限 |
| [number-filter-util.ts](../../../univer/packages/sheets-table/src/models/filter-util/number-filter-util.ts)、[top-n.ts](../../../univer/packages/sheets-table/src/models/filter-util/top-n.ts) | 普通比较、反序数字区间、平均值、Top N 包含阈值并列；本地统一谓词完成动态统计 |
| [date-filter-util.ts](../../../univer/packages/sheets-table/src/models/filter-util/date-filter-util.ts) | 周一为周起始、相对日期和年月/季度；绝对日期、时区和日期系统的本地 canonical 合同明确保存 |
| [Microsoft dynamicFilter](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.dynamicfilter?view=openxml-3.0.1)、[Microsoft top10](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.top10?view=openxml-3.0.1) | 动态规则与当前日期/数据变化关联；Top N 使用 top/percent/val/filterVal。原生规则与缓存值分别处理，不用旧缓存阈值替换规则定义 |

比较器是已有筛选入口的子行为，不新增常规、扩展、溢出或上下文 Ribbon 根。既有 Sheets 72 / Docs 54 常规根、215 个唯一函数/8类均不因本批增加。59个 canonical 比较选项包含6文本、11数字、40日期和2逻辑连接；与原生34种动态类型、UI分类及运行态列按钮分别计数，不相加作为功能总数。

<a id="sheet-11-18-29-table-condition-office-2026-11-29--共享生产改动"></a>

### 共享生产改动

[model.ts](../../packages/office-studio/src/domain/model.ts) 新增 `SheetTableConditionInfo` union，筛选保存为 `{kind:'tableCondition',filterInfo}`。逻辑节点保留2至16个子项，深度不超过8、节点不超过128；字符串UTF-8不超过1MiB，数字为有限值，Top N为1至1048576整数。日期保存ISO字符串；公开Date对象在API边界转为本地墙上时间ISO，quarter/month别名归一为q1..q4/m1..m12。

[workbookAutoFilter.ts](../../packages/office-studio/src/parser/workbookAutoFilter.ts) 和[剪贴板资源校验](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard-resource-validation.ts) 复用同一个条件 normalizer，不另建解析后的弱化条件。[图表依赖/跨工作簿日期重映射](../../packages/office-studio/src/features/charts/chart-source-import-dates.ts) 遍历逻辑树，日期列的普通数字阈值随1900/1904坐标转换，Top N数量和 above/below 定义保持，绝对ISO与相对日期规则保持原义。对按原始serial文本进行匹配的字符串规则，跨日期系统后全部语义仍需进一步样本核实。

[model-utils.ts](../../packages/office-studio/src/api/model-utils.ts) 为公开 `{v:undefined}` 或缺v的cell对象保存 `metadata.publicTableValueMissing`，与显式 `publicTableValueNull` 分开；新写入先移除旧标志，旧标志不影响后续非null新值。项目模型可保留该来源；标准Office对缺v/public显式null的区别仍不具备同一原生表示。

动态条件由表格共享谓词负责，整次apply/reapply捕获一个时刻；未设 `anchorTime` 的规则保持动态，显式0同样是有效固定时间，历史回放保留定义。Rust层只校验/持久化/投影Office缓存，不增加第二套应用筛选引擎。Worker协议和WASM内存所有权没有变化，大规模计算调度与实测仍待完成。

<a id="sheet-11-18-29-table-condition-office-2026-11-29--rust与原生-xlsx"></a>

### Rust与原生 XLSX

[table_condition.rs](../../crates/office-io-common/src/table_condition.rs) 是parser/writer共用的typed控制DTO，验证比较器、operand、ISO、有限anchor及逻辑预算。显式null操作数不能变成缺省参数；不识别的比较器拒绝，不能降级为恒真。

[excel_date.rs](../../crates/office-io-common/src/excel_date.rs) 新增比较阈值入口 `condition_date_serial`，允许1至9999年和负阈值；原chart存储日期的下界保持。无时区按墙上日历计算；显式时区先转UTC日期，再应用1900虚构闰日。1900-01-00/1900-02-29只允许无时区的兼容表示；空格时间分隔不是canonical条件ISO。1904轴在1900年3月前使用真实公历差值，不错误套用现代1462日偏移。

[sheet_filter_import.rs](../../crates/office-parser/src/sheet_filter_import.rs)、[sheet_table_condition_import.rs](../../crates/office-parser/src/sheet_table_condition_import.rs) 读取worksheet和table的真实 `dynamicFilter` / `top10`。缓存val/maxVal/filterVal只做有限值校验；相对日期不导入为固定anchor。原生bottom/percent、错误count、未知类型或未适配扩展保留完整source和实际隐藏行，不部分投影成已支持规则。

[xlsx_filter.rs](../../crates/office-writer/src/xlsx_filter.rs)、[xlsx_table_condition.rs](../../crates/office-writer/src/xlsx_table_condition.rs) 保存完整规则树，按能力写原生表达：

| 条件 | 原生输出与边界 |
| --- | --- |
| above/below | `dynamicFilter` aboveAverage/belowAverage，缓存平均值从完整数据列的有限public Number值取得，排除表头/汇总行 |
| Top N | `top10 top=1 percent=0 val=N`，filterVal保留阈值并列；不把当前隐藏行当统计范围 |
| 无anchor相对日期、q/m | 原生dynamicFilter type，保留动态定义；不把导出时刻保存为作者条件 |
| 普通文本/数字/绝对ISO日期 | 原生customFilters，日期阈值使用真实workbook.date1904；反序数字区间归一，日期区间顺序保持 |
| 可表达的简单两项逻辑 | 展开为最多两个customFilter，并保留and/or；join不兼容或需要更多谓词时不强行扁平化 |
| 更复杂逻辑、固定anchor相对日期 | 完整项目规则加当前可见成员，输出 `AUTOFILTER_TABLE_CONDITION_SNAPSHOT`，明确Office重新应用后的差异 |

每个表格条件输出 `AUTOFILTER_TABLE_COERCION`，记录Office的Number/文本比较、时区和时钟差异。工作簿项目扩展可恢复完整定义，不能将此称为独立Office重新应用完全等价。原生来源指纹变更使旧项目规则失效，重开优先读取当前Office定义；无表头仍按既有版本2快照保存，原生Office无表头重新应用差异保留。

<a id="sheet-11-18-29-table-condition-office-2026-11-29--草稿与检查"></a>

### 草稿与检查

新增[跨语言日期样本](../../tests/fixtures/sheets/table-condition-dates.json)25项，TS和Rust分别引用，覆盖早期阈值、两个日期系统、虚构日、显式时区跨闰日、秒小数舍入边界及错误ISO。新增[共享TS契约](../../packages/office-studio/tests/table-condition-shared-boundary.contract.test.js)4个声明，覆盖共同日期合同、parser/clipboard一致性、逻辑树日期重映射和public缺值标志更新。

Rust本批[common DTO](../../crates/office-io-common/src/table_condition.rs)2个、[日期边界](../../crates/office-io-common/src/excel_date.rs)2个，以及[二进制往返](../../crates/office-parser/src/sheet_table_condition_roundtrip_tests.rs)8个新声明；循环子样本不另算执行通过数。二进制草稿覆盖完整表达、34个native dynamic类型、Top N/不支持原生规则保留、外部编辑失效、表汇总行排除、两种日期系统投影及复杂规则诊断。前端14个契约和3个浏览器声明见前端专项，独立计数。

以上全部未运行。本批只读静态快照与后续修订范围见[全局续接记录](WORKBENCH-CONTINUATION-2026-11-28.md)；没有执行测试、类型、构建、Rust/WASM、dev、浏览器、Office或性能测量。此前WASM零警告结果不覆盖本批新Rust代码。复杂原生文本/日期差异、颜色/图标排序、完整表列结构操作、大型Worker与全部真实运行验收仍继续推进。

---

<a id="sheet-11-18-29-table-filter-persistence-2026-11-29"></a>

<a id="sheet-11-18-29-table-filter-persistence-2026-11-29--sheet-111829表格筛选排序状态与成员快照"></a>

## SHEET-11/18/29：表格筛选、排序状态与成员快照

日期：2026-11-29。承接[日期树/双条件](SHEET-11-12-filter-sort.md#sheet-11-date-tree-compound-2026-11-29)、[复合条件Office边界](SHEET-11-filter-office.md#sheet-11-29-compound-filter-office-2026-11-29)及[原生表格身份](SHEET-18-table-api.md#sheet-18-29-native-table-identity-sort-2026-11-28)。固定参考为 `E:\rust_test\univer` v1.6.0、`eaf4cfa04fabdbcfc922c692f3450459f8a29546`。本批仅实现、补草稿和只读静态检查，全部运行验收仍后置。

<a id="sheet-11-18-29-table-filter-persistence-2026-11-29--来源与共享合同"></a>

### 来源与共享合同

Sheets子任务按固定sheets-table的TableManager/ITableFilterButtonConfig核实：全局 `showAutoFilter` 与列级 `showFilterButton` 控制按钮显隐，隐藏按钮保留规则；表内列索引与工作表绝对列坐标不同；数据排序排除表头/汇总行且排序状态跟随表格。UI、实际命令映射及逐文件来源见[表格筛选/排序前端专项](SHEET-11-18-table-filters.md#sheet-11-18-table-filter-sort-2026-11-29)，主线负责下面的共享模型/渲染和Office保存边界。

[model.ts](../../packages/office-studio/src/domain/model.ts) 增加可选 `SheetTableModel.showAutoFilter`（缺省true）与 `sortInfo {criteria:[{columnId,direction}],locale?}`。columnId指稳定本地列身份；排序位置不代替列身份。显式空 `criteria` 表示清除已投影排序；缺省sortInfo保留未投影原生来源。表格autoFilter仍按绝对工作表列保存。

<a id="sheet-11-18-29-table-filter-persistence-2026-11-29--共享生产修改"></a>

### 共享生产修改

- [office-studio.ts](../../packages/office-studio/src/api/office-studio.ts) 注册/销毁新表格筛选命令，BeforeCommand前捕获原工作簿、用户、历史代数和表格命令参数签名，防止钩子将相同工作簿内的tableId/条件重新定向。[index.ts](../../packages/office-studio/src/index.ts) 导出真实注册、常量和FSheetTable。
- [excelViewAdapter.ts](../../packages/office-studio/src/services/excelViewAdapter.ts) 在表格副本上调用专属refresh，保留原worksheet条件和作者对象；派生 `tableFilterHeaders` 反映表头/全局/列级显隐。[scene.ts](../../packages/office-studio/src/rendering/spreadsheet/scene.ts) 对这些表头预留19px×zoom文字空间，原worksheet按钮仍用16px；Canvas内容、命中与Ant按钮职责分开。
- [workbookAutoFilter.ts](../../packages/office-studio/src/parser/workbookAutoFilter.ts) 为table提供hasHeader/allowEmpty参数，worksheet缺省约束保持。无表头首行可为数据，空表保留合法物理范围及条件；汇总行不作为筛选数据。
- [workbookNormalizer.ts](../../packages/office-studio/src/parser/workbookNormalizer.ts) 读取按钮/排序状态，拒绝外来或重复列ID、非法方向/locale；[workbookTableIdentity.ts](../../packages/office-studio/src/parser/workbookTableIdentity.ts) 恢复原生列身份时同时重绑定sortInfo。
- [工作表复制](../../packages/office-studio/src/features/sheet-workbench/sheet-worksheet-copy.ts)、[范围资源复制](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard-workbook-resources.ts)、[图表依赖导入](../../packages/office-studio/src/features/charts/chart-source-import.ts) 给表列生成新ID时同步改排序键；[行列结构变换](../../packages/office-studio/src/features/sheet-workbench/sheet-axis-structure-resources.ts) 删除被删排序列、复制时改用副本列ID；[剪贴板资源校验](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard-resource-validation.ts) 检查按钮、排序、typed成员与表头边界。

<a id="sheet-11-18-29-table-filter-persistence-2026-11-29--rust与office合同"></a>

### Rust与Office合同

[filter_values.rs](../../crates/office-io-common/src/filter_values.rs) 成为parser/writer共用的值筛选DTO：保留 `selectedItems`、include/exclude模式、recordDate1904及recordSelection。成员同时保留原始null/string/number/boolean与显式blank/string/number/date/boolean/error身份；`all`不允许带values，错误结构或非标量不能伪装成已解析规则。该层只负责合同与保存，没有复制第二套应用过滤引擎。

[sheet_filter_import.rs](../../crates/office-parser/src/sheet_filter_import.rs)、[xlsx_filter.rs](../../crates/office-writer/src/xlsx_filter.rs) 共用完整DTO，不再忽略排除或typed字段。新增[xlsx_filter_values.rs](../../crates/office-writer/src/xlsx_filter_values.rs) 写出普通include值列表及最多两个exclude原生notEqual条件；更多排除项与无法用Office字符串成员表达的typed选择，保留项目快照并写当前可见成员，分别给出 `AUTOFILTER_EXCLUDE_MEMBERS_SNAPSHOT` / `AUTOFILTER_TYPED_MEMBERS_SNAPSHOT`。all/exclude-empty不添加限制，include-empty继续写真正无匹配条件。多列过滤缓存的可见成员快照不等于每列独立动态谓词，Office随后重新应用可能不同，诊断不把快照说成原生等价。

固定[table-filter.ts](../../../univer/packages/sheets-table/src/models/table-filter.ts) 的manual条件不是本地typed等值集合；其输入键经过[condition.ts::getStringCellValue](../../../univer/packages/sheets-table/src/models/filter-util/condition.ts)，数字按String、布尔按TRUE/FALSE、缺值按固定空白哨兵、空字符串仍为''、错误按底层文本、富正文优先。本批增加可选 `comparison:'tableText'`，只有公开manual别名使用该规则；普通本地typed选择保持独立。parser/engine/剪贴板/Rust均拒绝comparison与recordSelection混用，避免同一规则出现两个优先级不同的权威解释。Rust快照保留comparison，Office投影给出 `AUTOFILTER_TABLE_TEXT_SNAPSHOT`。

[model-utils.ts](../../packages/office-studio/src/api/model-utils.ts) 仅在公开cell对象明确含 `v:null` 时保留 `metadata.publicTableValueNull`，后续公共值写入先清理旧标志，fixed manual可区分字符串'null'与缺v空白；该标志只对当前null值生效。项目JSON/内存保留此来源身份，标准Office缺v与显式public v:null没有相同存储区分，当前不能据此宣称独立Office重开等价；实际隐藏行与成员快照仍保留并给出诊断。

[table_view.rs](../../crates/office-io-common/src/table_view.rs)、[xlsx_table_view.rs](../../crates/office-writer/src/xlsx_table_view.rs)、[table_view_sidecar.rs](../../crates/office-parser/src/table_view_sidecar.rs) 用实际原生列ID保存全局/列按钮与排序locale，指纹核对native table几何、列顺序、filter按钮和sortState。外部编辑使旧项目view失效后，读取当前Office状态并保留完整原生source。项目view不覆盖未知来源节点，不丢弃整个表格来处理不可投影的排序。

真实排序写 `sortState` / `sortCondition`，方向与key范围排除表头和汇总行；locale保留在扩展并给出Office排序依赖应用地区的诊断。显式空键删除旧native排序；未投影原生颜色/图标/跨列排序仍保留source，不伪造为普通值排序。

[xlsx_table.rs](../../crates/office-writer/src/xlsx_table.rs) 隐藏全局按钮时原生各列hiddenButton/showButton同步，项目view保存原列级开关，重新显示不会误把原来隐藏的列按钮打开。无表头不伪造原生标题行：完整规则与实际过滤行保留在版本2项目filterState，给出 `TABLE_HEADERLESS_FILTER_SNAPSHOT`；[table_sidecar.rs](../../crates/office-parser/src/table_sidecar.rs) 即使没有native autoFilter也可核对项目快照，并校验表头模式/几何。空表/仅汇总行保留条件，当前过滤行为空。

<a id="sheet-11-18-29-table-filter-persistence-2026-11-29--草稿检查与剩余"></a>

### 草稿、检查与剩余

新增4份TS共享边界声明见[table-filter-shared-boundary.contract.test.js](../../packages/office-studio/tests/table-filter-shared-boundary.contract.test.js)，以及原[身份恢复草稿](../../packages/office-studio/tests/workbook-table-identity.contract.test.js)追加排序身份断言。Rust新增filter_values两个、table_view两个、[二进制filter读写](../../crates/office-parser/src/sheet_filter_roundtrip_tests.rs)四个声明，覆盖member身份/日期系统、非法结构、全局与列按钮互不覆盖、headerless首行、真实排序方向和外部编辑使旧快照失效。全部未运行；子任务的模型/API/浏览器草稿另计，避免重复累计。

本批没有执行测试、类型、前端构建、Rust编译/WASM打包、dev、浏览器、Office或性能。只读rustfmt语法解析与TS/Vue/引用检查不是功能验收；上一批0Rust警告的构建结果不外推到本批新代码。

主线交接后的全局静态范围（含Docs与Sheets）：以`46ca340`为基线60文件，33脚本/3模板/3样式/1204本地引用/697本地链接均0错误，19份Rust纯语法解析0错误，限定diff检查通过。此范围与本记录的新功能文件数/声明数分别统计，后续运行结果仍需统一验证。

完整公开表格动态日期/聚合/逻辑条件已在同日[前端条件续批](SHEET-11-18-table-filters.md#sheet-11-18-table-condition-2026-11-29)及[共享Office续批](SHEET-11-18-table-filters.md#sheet-11-18-29-table-condition-office-2026-11-29)继续实现，全部草稿未运行。仍需继续：完整表列结构/资源、原生dateGroupItem/复杂literal wildcard、颜色/图标排序、headerless原生Office重新应用差异、大型Worker/内存/取消，以及独立Office文件和真实UI/权限/IME/历史闭环。按钮隐藏、排序标志或快照可读都不代表SHEET-11/18/29已完整验收。

---

<a id="sheet-11-18-table-condition-2026-11-29"></a>

<a id="sheet-11-18-table-condition-2026-11-29--sheet-11--sheet-18完整表格条件动态求值与逻辑表单"></a>

## SHEET-11 / SHEET-18：完整表格条件、动态求值与逻辑表单

日期：2026-11-29。固定参考：Univer v1.6.0，`eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**未验收**。本批继续[独立表格筛选/排序](SHEET-11-18-table-filters.md#sheet-11-18-table-filter-sort-2026-11-29)，补其公开condition DTO和比较类型边界，不重做原命令/模型/历史/Canvas链路。共享Office实现由主线记录于[条件持久化与原生Office](SHEET-11-18-table-filters.md#sheet-11-18-29-table-condition-office-2026-11-29)。

<a id="sheet-11-18-table-condition-2026-11-29--固定入口公开规格与差异"></a>

### 固定入口、公开规格与差异

| 固定来源 | 已核实事实 |
| --- | --- |
| [enum][sheet-11-18-table-condition-2026-11-29--enum]、[类型][sheet-11-18-table-condition-2026-11-29--types] | string比较6项，number比较11项，date比较42项（含quarter/month两个UI别名），4种conditionType含Logic；Date公共输入支持Date/Date[]/string/string[]，anchorTime为可选epoch毫秒。Logic的compareType被声明为数字比较枚举，源码没有说明AND/OR意义。 |
| [条件菜单及回显工具][sheet-11-18-table-condition-2026-11-29--util] | AST静态读取3类：string声明6、number声明10、date声明22。TopN在菜单中被注释；month/quarter子选项分别12/4；UI未列this/last/nextQuarter和yearToDate。此为声明计数，不是功能验收。 |
| [固定条件面板][sheet-11-18-table-condition-2026-11-29--panel] | 文本/数值输入、单/双日期、月季选择按类型变化，保存预期类型；[父面板][sheet-11-18-table-condition-2026-11-29--parent-panel]把month/quarter实际选项转换成mN/qN写入compareType。Logic没有这个面板入口。 |
| [条件服务][sheet-11-18-table-condition-2026-11-29--condition]、[表格过滤模型][sheet-11-18-table-condition-2026-11-29--model] | 每列读取自身条件类型；Number使用Number(v)，缺cell和富正文返回null，缺v返回NaN；String优先正文，数字用原数值再在regexp中转文本，布尔TRUE/FALSE，缺cell为null、缺v为undefined。统计来源为完整数据区，不先应用其他列条件。 |
| [数值谓词][sheet-11-18-table-condition-2026-11-29--number]、[TopN工具][sheet-11-18-table-condition-2026-11-29--topn] | 普通等于/不等于严格比较，关系运算按JS Number语义；between/notBetween交换反序数值边界。Above/Below围绕平均值，TopN按最大K值成员包含并列。 |
| [日期谓词][sheet-11-18-table-condition-2026-11-29--date] | 8项精确日期时间比较、16项相对日期、m1..m12/q1..q4；Monday周始，期间左闭右开，yearToDate终点为参考时刻且不含终点。日期between不交换边界。明确anchorTime与缺省当前时钟分开。 |

固定condition.ts目前对动态数字和Logic返回恒true，因此未形成真实过滤。这是上游当前代码事实，不作为本项目实现或验收结果。本批独立实现Above/Below/TopN与显式AND/OR。Logic使用 `compareType:'and'|'or'` 扩展；拒绝用equal/greaterThan等没有公开逻辑语义的名称猜测连接方式。quarter/month接受为公共输入别名并归一化到qN/mN，不持久化别名。

本地表单提供4类，string6、number11、date40（去除2个UI别名后）以及逻辑连接2项，合计59个比较选项声明。没有新增常规Ribbon根；所有选项继续在原表格筛选面板内。数字、日期、逻辑分支不是独立功能完成数量，也不能与Ribbon计数相加。

<a id="sheet-11-18-table-condition-2026-11-29--持久化协议与真实求值"></a>

### 持久化协议与真实求值

新领域规则是 `{kind:'tableCondition',filterInfo:SheetTableConditionInfo}`，filterInfo保留conditionType/compareType/expectedValue/anchorTime这些公共名称。`expectedValue`按类型为文本、有限数字、二元边界或子条件数组；日期统一严格ISO日期/时间文本，公共Date输入在克隆前转换为本地日历文本，模型不保存Date对象。Above/Below不保存无意义的operand，TopN为1..1048576整数。

[条件服务](../../packages/office-studio/src/features/sheet-tables/sheet-table-condition.ts)提供唯一TS normalizer与compile函数。normalizer限制未知字段、稀疏数组、非有限值、无效日期/时区、2..16子条件、根深度0时最大深度8、总节点128和每个文本operand的1MiB UTF8预算。动态组合不会保存一份静态成员列表。主线parser/剪贴板校验调用同一normalizer；Rust按同一canonical类型读写。

普通数字比较保留公开Number(v)与严格等于差异。缺cell/正文产生null，关系比较按0、严格等于0不匹配；现有null单元格产生0，缺v单元格用来源marker产生NaN，空文本为0，逻辑值为0/1，数字文本可比较。非null的新编辑/计算值忽略旧来源marker。文本比较使用公开文本/正文/错误值及固定*、?通配符，缺cell键为`'null'`、缺v键为`'undefined'`，与manual模式的空值哨兵明确不同。共享wildcard服务新增一次编译函数，条件编译时生成谓词。

Above/Below/TopN取整张表的数据行，排除标题和汇总，不受其他列筛选、手动隐藏或大纲隐藏缩小。无效数字和非有限值排除，空数值集合匹配空集；平均值和TopN阈值在一次编译内复用，TopN保留阈值并列。这里修正了上游恒true和NaN污染统计的分支。现有cell Number转换可以包含有效数字文本、逻辑值、空文本及显式null；这项与“仅数值单元格参与统计”的其他Office操作不同，按表格公开读取合同执行。

日期读取同一公开Number值，再按工作簿1900/1904日历解码。精确日期/时间比较保留serial0、1900伪闰日60、时间小数；绝对阈值允许year1..9999及负序号，所以“晚于1899年”不会因阈值早于Office存储起点失效。无时区ISO按日历解释；显式时区先按UTC civil日期决定1900伪日偏移，再加完整1–9位秒小数，避免Date.parse截为毫秒。1904轴不把1900伪日当真实日期。

相对规则未给anchorTime时保持字段缺省，每次应用/重新应用捕获同一个Date.now用于完整刷新；下次重新应用随当前日期变化。明确anchorTime固定参考时刻，0有效且不会被当作缺省。周从周一开始；月/季/年使用日历边界而非固定天数；yearToDate不含参考时刻。没有添加午夜后台定时器；时钟变化在应用、重新应用和重新读取时生效。

`sheet.command.set-table-filter/configure-table-filter/reapply-table-filter`继续写目标 `table.autoFilter`，权限/宿主/版本/参数捕获、单次内容事务和只读派生刷新沿用上一批。共享[筛选引擎](../../packages/office-studio/src/features/sheet-sort-filter/sort-filter-engine.ts)向条件传真实列、范围、数据行、工作簿和时钟；[表格服务](../../packages/office-studio/src/features/sheet-tables/sheet-table-filter.ts)传排除标题/汇总的数据边界；候选过滤走同一谓词，不建立另一个权威引擎。[Facade](../../packages/office-studio/src/api/facade.ts)新增 `FSheetTable.setCondition(column,filterInfo,context)`，公共Date也经过真实命令边界。

<a id="sheet-11-18-table-condition-2026-11-29--ant表单与候选"></a>

### Ant表单与候选

新[递归条件表单](../../packages/office-studio/src/components/spreadsheet/SheetTableConditionFields.vue)及[草稿服务](../../packages/office-studio/src/features/sheet-tables/sheet-table-condition-draft.ts)接入原[共用面板](../../packages/office-studio/src/components/spreadsheet/SheetDataPanel.vue)：

- 文本、数值、日期、逻辑组合均有真实类型/比较选择；数值区间、TopN项数、日期/时间、固定参考时间和增删嵌套条件直接生成typed规则。
- DatePicker使用 `value-format` 绑定日历文本；ISO输入覆盖1900兼容日、完整时间和时区，默认日历不能表达的既有值自动回到ISO草稿。依据本地[组件说明](../llm.md)的DatePicker Value Format与showTime接口。
- 所有可替换控件为 `antdv-next FormItem/Select/Input/InputNumber/DatePicker/Button`，使用既有Form和主题token。没有原生表单控件或独立输入桥。
- 候选仍只由其他列缩小，当前条件可切回值选择；加载列、重开面板和撤销重做按模型恢复嵌套条件、比较值、固定/当前参考时间。
- 无效ISO和未完成数字只留草稿，应用失败不覆盖模型/历史；组合输入期间允许字段继续接收文本，禁止类型/逻辑结构动作与提交。关闭或更换owner沿用上一批取消保护。

<a id="sheet-11-18-table-condition-2026-11-29--草稿与静态检查"></a>

### 草稿与静态检查

新[条件契约](../../packages/office-studio/tests/sheet-table-condition.contract.test.js)14个声明：完整enum/别名、Date归一化、稀疏/循环/深度/UTF8预算、公开数字/文本转换、平均值/TopN/并列/源变化、1900/1904/负阈值/时区与高精度小数、全部16相对规则与Monday/YTD、全年月季条件、混合逻辑、无效草稿保留、单历史与撤销重开、公共Date输入、动态/固定时钟重应用和非法/过期参数拒绝。

既有[浏览器草稿](../../tests/browser/sheet-data-toolbar.spec.ts)本批新增3个声明：平均值/TopN表单和回显，嵌套AND/OR及撤销重做，ISO兼容日/无效草稿/IME提交保护。上一批18契约+4浏览器不重计本批。

本批最终只读检查10生产+2草稿共12段脚本、2模板、291处本地引用，以及本专项和上一批修订专项的25处本地链接/22条固定源码路径，语法、模板、引用、来源与空白检查无错误。固定菜单计数来自读取TS AST，没有启动上游。未执行任何业务测试、类型检查、前端构建、Rust/WASM检查、dev、浏览器、Office往返或性能基准。所有14+3个新增声明均未运行。

<a id="sheet-11-18-table-condition-2026-11-29--未完成或未验收"></a>

### 未完成或未验收

1. 本批提供真实条件求值/编辑链路，不能据此验收整个SHEET-11/18。表列结构的左插、右插、删除3动作已由后续[列命令批](SHEET-18-table-structure.md#sheet-18-table-column-commands-2026-11-29)落盘；其他完整表设计/协作/权限、全部引用组合和运行验收目标保持。
2. 跨Worker/Rust的数值筛选、动态统计和大型文本/日期/逻辑筛选尚需完整批量协议与同数据集基准。当前TopN阈值算法和共享predicate不构成大数据性能达标或零拷贝证明。
3. 标准Office中动态条件、明确固定anchor、复杂逻辑、1904、伪日、显式null/缺v和高精度时间不一定有完全等价原生表达。主线保留typed规则并提供对应原生/当前成员映射和诊断；真实独立Office重开未验收。
4. 普通文本/数字读取忠实于本项目规范化领域值与来源marker；特殊公共布尔存储别名可能在输入归一化时已变为逻辑值，不能从本批合成草稿推断保留所有原始编码。全部Ant主题、焦点、Windows IME、两绘制后端和实际文件行为仍需统一运行验证。

[sheet-11-18-table-condition-2026-11-29--enum]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/types/enum.ts
[sheet-11-18-table-condition-2026-11-29--types]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/types/type.ts
[sheet-11-18-table-condition-2026-11-29--util]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/util.ts
[sheet-11-18-table-condition-2026-11-29--panel]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/SheetTableConditionPanel.tsx
[sheet-11-18-table-condition-2026-11-29--parent-panel]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/SheetTableFilterPanel.tsx
[sheet-11-18-table-condition-2026-11-29--condition]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/filter-util/condition.ts
[sheet-11-18-table-condition-2026-11-29--model]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table-filter.ts
[sheet-11-18-table-condition-2026-11-29--number]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/filter-util/number-filter-util.ts
[sheet-11-18-table-condition-2026-11-29--topn]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/filter-util/top-n.ts
[sheet-11-18-table-condition-2026-11-29--date]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/filter-util/date-filter-util.ts

---

<a id="sheet-11-18-table-filter-sort-2026-11-29"></a>

<a id="sheet-11-18-table-filter-sort-2026-11-29--sheet-11--sheet-12--sheet-18结构化表格筛选排序与独立目标"></a>

## SHEET-11 / SHEET-12 / SHEET-18：结构化表格筛选、排序与独立目标

日期：2026-11-29。固定参考：Univer v1.6.0，`eaf4cfa04fabdbcfc922c692f3450459f8a29546`。状态：**未验收**；生产实现和测试草稿已落盘，测试、类型、构建、浏览器、Office 与性能继续后置。

<a id="sheet-11-18-table-filter-sort-2026-11-29--固定入口与模型链"></a>

### 固定入口与模型链

| 来源 | 核实事实 |
| --- | --- |
| [表格筛选 operation][sheet-11-18-table-filter-sort-2026-11-29--open] | `sheet.operation.open-table-filter-panel` 参数含 `unitId/subUnitId/tableId/row/col`，行列为工作表绝对坐标；controller 绑定目标表格。源文件名实际为 `opration.ts`。 |
| [表头渲染 controller][sheet-11-18-table-filter-sort-2026-11-29--header]、[按钮 shape][sheet-11-18-table-filter-sort-2026-11-29--shape] | 全局 `showHeader && showAutoFilter` 后，再按稳定表列 `showFilterButton !== false` 显示。16px 图标、1px padding，表头文字右侧留19px；按冻结分区和实际单元格位置绘制。右键不打开。shape 当前只区分是否有筛选，不能由六种按钮状态推断一定绘制排序箭头。 |
| [Table][sheet-11-18-table-filter-sort-2026-11-29--table] `getTableFilterRange` | 数据起始行按 `showHeader` 加1，末行按 `showFooter` 减1；表头、汇总行都不参与筛选或排序。 |
| [TableManager][sheet-11-18-table-filter-sort-2026-11-29--manager] `getSheetFilterRangeWithState/setTable`、[公开类型][sheet-11-18-table-filter-sort-2026-11-29--types] `ITableFilterButtonConfig` | 隐藏全局/列按钮只改显隐字段，保留筛选条件及其效果。 |
| [筛选命令][sheet-11-18-table-filter-sort-2026-11-29--filter-command]、[mutation][sheet-11-18-table-filter-sort-2026-11-29--filter-mutation] | `sheet.command.set-table-filter` 的 `column` 是表内相对索引；写表格自身条件，记录旧条件与隐藏行进入内容历史。 |
| [桌面面板][sheet-11-18-table-filter-sort-2026-11-29--panel] `applySort`、[排序状态命令][sheet-11-18-table-filter-sort-2026-11-29--sort-command] | 面板先对真实数据区执行 `SortRangeCommand(hasTitle:false)`，成功后写 `SetSheetTableSortStateCommand`，用 undo group 合并。状态命令本身不重排数据。 |
| [TableFilters][sheet-11-18-table-filter-sort-2026-11-29--filters]、[condition util][sheet-11-18-table-filter-sort-2026-11-29--condition] | 表格与工作表过滤状态独立。legacy manual按字符串比较数字、布尔大写文本及空值哨兵；typed record另保留原值身份。日期/数字动态条件和普通比较是不同合同。固定源码部分动态数字和 logic 分支当前返回true，不作为本项目最终能力限制。 |

本轮未增加常规 Ribbon 根，仍复用原筛选和排序入口。固定表格上下文的清点口径为：每列一个动态表头按钮模板（实例数随表列和显隐变化）；面板操作叶项11个，其中列结构3、升降序2、筛选模式3、底部清除/取消/确认3。此计数仅描述已读固定面板，不能与根入口或函数数量相加，也不代表全部行为完成。本批复用共用面板的值/日期树、颜色、普通条件和复合条件、排序页与 Modal 关闭；固定面板的左插列、右插列、删列3个动作仍是后续表格结构切片，未在本批实现。

<a id="sheet-11-18-table-filter-sort-2026-11-29--已落盘的真实链路"></a>

### 已落盘的真实链路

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

<a id="sheet-11-18-table-filter-sort-2026-11-29--草稿与检查"></a>

### 草稿与检查

- 新[契约草稿](../../packages/office-studio/tests/sheet-table-filter.contract.test.js)：18个声明，覆盖独立目标、无头/空数据/汇总、候选/颜色、冻结几何、稳定列ID、Facade/历史/内部重开、公开相对索引/record、manual数字/布尔/error/body及显式null/缺值/空文本/后续新值、隐藏按钮保留条件、重应用无历史、单次排序历史、隐藏行原位、取消/旧版本/权限/输入篡改、等待期间owner失效/同ID重开和表头operation。
- 既有[浏览器草稿](../../tests/browser/sheet-data-toolbar.spec.ts)追加4个声明：真实表头筛选/清除/重应用，活动列排序及一次撤销，按钮显隐与取消草稿，无头首行筛选及内部重开。
- 最终读取13段生产脚本、2份涉及的草稿（共15段脚本）、3份Vue模板、523处本地引用、12处专项本地链接和12条固定源码路径，语法/模板、引用/来源路径与空白检查无错误；diff检查通过。这不是类型检查。首次静态脚本因根目录未直接安装 `@vue/compiler-sfc` 未执行，改从已安装 `vue/compiler-sfc` 读取后完成，未安装依赖。
- Context7本轮返回配额限制；Vue/组件调用依据项目现有实现与本地组件类型，未因此安装其他组件库。
- 全部18+4个声明**未运行**。未启动dev/浏览器，未执行类型检查、前端构建、Rust/WASM检查、Office往返或性能基准。

<a id="sheet-11-18-table-filter-sort-2026-11-29--保留的差异与待补项"></a>

### 保留的差异与待补项

1. 本批最初只接manual/record/颜色和普通比较；同日[完整条件续接](SHEET-11-18-table-filters.md#sheet-11-18-table-condition-2026-11-29)现已用专门tableCondition模型补全部日期/相对日期/月季、Above/Below/TopN、明确AND/OR递归和公开String/Number转换，并接Ant表单及未运行草稿。历史“这些DTO暂拒绝”的结论由续接记录替代，不把旧缺口作为永久范围限制；全部运行、文件和性能验收仍后置。
2. 固定表格面板的3个列结构动作已由同日[列命令与交互](SHEET-18-table-structure.md#sheet-18-table-column-commands-2026-11-29)接入真实局部移动/共享引用/单历史和未运行草稿；更完整表设计上下文与全部运行验收仍未完成。没有以按钮出现或表格基本筛选替代完整SHEET-18。
3. 无头表格条件在本项目v2扩展和隐藏行中保留，原生Office筛选ref需要标题。标准Office也不能完全区分public缺v和显式`v:null`；显式null来源marker目前在JSON/内存链路保留，非等价原生规则需当前成员snapshot和诊断。Office中的重新应用、无头/空表/1904/颜色/复合条件/排序及第三方读取器仍需真实样本验收。内部快照草稿不能代替Office证据。
4. 大型文本/日期/颜色筛选的Worker索引、排序相关的全部资源引用变换、两渲染后端、主题/焦点/IME和真实性能仍未验收。复用现有数值Worker不代表全链路性能达标或零拷贝。

[sheet-11-18-table-filter-sort-2026-11-29--open]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/commands/operations/open-table-filter-dialog.opration.ts
[sheet-11-18-table-filter-sort-2026-11-29--header]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/controllers/sheet-table-filter-button-render.controller.ts
[sheet-11-18-table-filter-sort-2026-11-29--shape]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/widgets/table-filter-button.shape.ts
[sheet-11-18-table-filter-sort-2026-11-29--table]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table.ts
[sheet-11-18-table-filter-sort-2026-11-29--manager]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table-manager.ts
[sheet-11-18-table-filter-sort-2026-11-29--types]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/types/type.ts
[sheet-11-18-table-filter-sort-2026-11-29--filter-command]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/commands/set-table-filter.command.ts
[sheet-11-18-table-filter-sort-2026-11-29--filter-mutation]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/mutations/set-table-filter.mutation.ts
[sheet-11-18-table-filter-sort-2026-11-29--panel]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/SheetTableFilterPanel.tsx
[sheet-11-18-table-filter-sort-2026-11-29--sort-command]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/commands/set-table-sort-state.command.ts
[sheet-11-18-table-filter-sort-2026-11-29--filters]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table-filter.ts
[sheet-11-18-table-filter-sort-2026-11-29--condition]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/filter-util/condition.ts
