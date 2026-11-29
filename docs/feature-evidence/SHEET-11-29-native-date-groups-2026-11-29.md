# SHEET-11/18/29：原生日期分组条件

日期：2026-11-29。固定上游仍为 `E:/rust_test/univer` v1.6.0、`eaf4cfa04fabdbcfc922c692f3450459f8a29546`，承接[日期树入口](SHEET-11-date-tree-compound-2026-11-29.md)及[完整表格条件/Office边界](SHEET-11-18-29-table-condition-office-2026-11-29.md)。生产代码及草稿已落盘，运行验证后置，所有功能组保持未验收。

## 来源和模型

固定表格日期比较依据[date-filter-util.ts](../../../univer/packages/sheets-table/src/models/filter-util/date-filter-util.ts)，复用已有date/logic canonical谓词，未增加第二套应用筛选引擎。原生OOXML依据 Microsoft 的 [DateGroupItem](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.dategroupitem?view=openxml-3.0.1) 与 [Filters](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.filters?view=openxml-3.0.1)：一列可选择多个日期组，calendarType决定解释日历，dateTimeGrouping决定年/月/日/时/分/秒粒度。

新[filter_date_groups.rs](../../crates/office-io-common/src/filter_date_groups.rs)只做读写适配。纯Gregorian日期组转换成真实ISO半开区间，即 `afterOrEqual(start) AND before(nextPeriod)`，多个组以OR组合；不扫描当前单元格，也不冻结为当前存在的值列表。重复组去重，OR按每节点最多16子项组装，完整结果继续执行深度8/总节点128的既有预算；越界不返回部分日期组。

日期上下界使用实际workbook.date1904；1900系统保留虚构2月29日，1904系统使用真实公历。9999年末没有虚构的ISO year10000，利用既有日期谓词的实际存储日期上界表达最后区间。native日/月粒度按完整时间段匹配，不能只按当前显示文本选中某个值。

## 读写和来源失效

[sheet_filter_import.rs](../../crates/office-parser/src/sheet_filter_import.rs)遇到dateGroupItem后将完整filters交给共享适配器；worksheet和table的[轴适配](../../crates/office-parser/src/sheet_dimension_sidecar.rs)、[表格适配](../../crates/office-parser/src/table_sidecar.rs)由[parser](../../crates/office-parser/src/parser.rs)传入真实日期系统。结果仍为既有 `{kind:'tableCondition',filterInfo}`，TS schema、UI、Worker/WASM协议没有变化。

[xlsx_table_condition.rs](../../crates/office-writer/src/xlsx_table_condition.rs)识别精确ISO分组区间/OR树并反向输出真正的 `filters/dateGroupItem`，不把多日期组降级成成员快照或最多两个customFilter。只匹配精确整周期边界；普通作者日期逻辑仍按原custom/dynamic/snapshot路径保存。完整作者定义保存在既有项目扩展，原生字段变化使旧指纹失效，重开读取当前日期组。

混合日期组+标量/blank的联合条件、非Gregorian日历、未知扩展或超预算表达当前保留完整source和实际隐藏行，并明确诊断，不丢掉未投影部分再声称已支持整列。标准Office与本地public Number转换、文本/布尔日期、1900虚构日和时区仍有差异；本批不以可读快照代表独立Excel重新应用等价。

## 草稿和剩余

新增common模块5个声明，覆盖六粒度、两个日期系统与虚构日、去重/有界OR、混合/错误来源拒绝及最大年份/非精确区间。新增[真实ZIP读写草稿](../../crates/office-parser/src/sheet_date_group_roundtrip_tests.rs)4个声明，覆盖原生日期组投影、表格真实dateGroupItem写出和外部修改失效、真实workbook日历、混合/非Gregorian规则完整保留。全部未运行。

本批只读语法/引用/来源/diff检查不构成功能验收；累计范围见[续接记录](WORKBENCH-CONTINUATION-2026-11-28.md)。混合联合模型、其他日历、大型日期组的有界Worker协议、实际Office/浏览器与性能目标继续推进，未把暂未投影改成范围删除。
