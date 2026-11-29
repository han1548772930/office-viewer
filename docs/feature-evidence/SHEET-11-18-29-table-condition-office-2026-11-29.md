# SHEET-11/18/29：完整表格条件的共享模型与 Office 保存

日期：2026-11-29。固定来源 `E:/rust_test/univer` v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。承接[表格按钮、排序和成员保存](SHEET-11-18-29-table-filter-persistence-2026-11-29.md)，前端入口、算法、权限、历史和 Ant Form 见[条件筛选专项](SHEET-11-18-table-condition-2026-11-29.md)。本批生产代码和草稿已落盘，全部运行验证后置，功能保持未验收。

## 固定来源与语义

| 来源 | 核实结果与本地处理 |
| --- | --- |
| [enum.ts](../../../univer/packages/sheets-table/src/types/enum.ts)、[type.ts](../../../univer/packages/sheets-table/src/types/type.ts) | 公开 string/number/date/logic 四类；文本6种、数字11种、日期40种具体比较及 quarter/month 分类别名。逻辑公开类型误列数字比较枚举，没有明确 AND/OR 语义；本项目显式支持 and/or，不猜 equal 等数字比较器的逻辑含义 |
| [condition.ts](../../../univer/packages/sheets-table/src/models/filter-util/condition.ts) | 区分 Number(v)、字符串/布尔/富正文和缺值；动态数字与 logic 分支当前返回恒真，不将该缺口作为本项目交付上限 |
| [number-filter-util.ts](../../../univer/packages/sheets-table/src/models/filter-util/number-filter-util.ts)、[top-n.ts](../../../univer/packages/sheets-table/src/models/filter-util/top-n.ts) | 普通比较、反序数字区间、平均值、Top N 包含阈值并列；本地统一谓词完成动态统计 |
| [date-filter-util.ts](../../../univer/packages/sheets-table/src/models/filter-util/date-filter-util.ts) | 周一为周起始、相对日期和年月/季度；绝对日期、时区和日期系统的本地 canonical 合同明确保存 |
| [Microsoft dynamicFilter](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.dynamicfilter?view=openxml-3.0.1)、[Microsoft top10](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.top10?view=openxml-3.0.1) | 动态规则与当前日期/数据变化关联；Top N 使用 top/percent/val/filterVal。原生规则与缓存值分别处理，不用旧缓存阈值替换规则定义 |

比较器是已有筛选入口的子行为，不新增常规、扩展、溢出或上下文 Ribbon 根。既有 Sheets 72 / Docs 54 常规根、215 个唯一函数/8类均不因本批增加。59个 canonical 比较选项包含6文本、11数字、40日期和2逻辑连接；与原生34种动态类型、UI分类及运行态列按钮分别计数，不相加作为功能总数。

## 共享生产改动

[model.ts](../../packages/office-studio/src/domain/model.ts) 新增 `SheetTableConditionInfo` union，筛选保存为 `{kind:'tableCondition',filterInfo}`。逻辑节点保留2至16个子项，深度不超过8、节点不超过128；字符串UTF-8不超过1MiB，数字为有限值，Top N为1至1048576整数。日期保存ISO字符串；公开Date对象在API边界转为本地墙上时间ISO，quarter/month别名归一为q1..q4/m1..m12。

[workbookAutoFilter.ts](../../packages/office-studio/src/parser/workbookAutoFilter.ts) 和[剪贴板资源校验](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard-resource-validation.ts) 复用同一个条件 normalizer，不另建解析后的弱化条件。[图表依赖/跨工作簿日期重映射](../../packages/office-studio/src/features/charts/chart-source-import-dates.ts) 遍历逻辑树，日期列的普通数字阈值随1900/1904坐标转换，Top N数量和 above/below 定义保持，绝对ISO与相对日期规则保持原义。对按原始serial文本进行匹配的字符串规则，跨日期系统后全部语义仍需进一步样本核实。

[model-utils.ts](../../packages/office-studio/src/api/model-utils.ts) 为公开 `{v:undefined}` 或缺v的cell对象保存 `metadata.publicTableValueMissing`，与显式 `publicTableValueNull` 分开；新写入先移除旧标志，旧标志不影响后续非null新值。项目模型可保留该来源；标准Office对缺v/public显式null的区别仍不具备同一原生表示。

动态条件由表格共享谓词负责，整次apply/reapply捕获一个时刻；未设 `anchorTime` 的规则保持动态，显式0同样是有效固定时间，历史回放保留定义。Rust层只校验/持久化/投影Office缓存，不增加第二套应用筛选引擎。Worker协议和WASM内存所有权没有变化，大规模计算调度与实测仍待完成。

## Rust与原生 XLSX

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

## 草稿与检查

新增[跨语言日期样本](../../tests/fixtures/sheets/table-condition-dates.json)25项，TS和Rust分别引用，覆盖早期阈值、两个日期系统、虚构日、显式时区跨闰日、秒小数舍入边界及错误ISO。新增[共享TS契约](../../packages/office-studio/tests/table-condition-shared-boundary.contract.test.mjs)4个声明，覆盖共同日期合同、parser/clipboard一致性、逻辑树日期重映射和public缺值标志更新。

Rust本批[common DTO](../../crates/office-io-common/src/table_condition.rs)2个、[日期边界](../../crates/office-io-common/src/excel_date.rs)2个，以及[二进制往返](../../crates/office-parser/src/sheet_table_condition_roundtrip_tests.rs)8个新声明；循环子样本不另算执行通过数。二进制草稿覆盖完整表达、34个native dynamic类型、Top N/不支持原生规则保留、外部编辑失效、表汇总行排除、两种日期系统投影及复杂规则诊断。前端14个契约和3个浏览器声明见前端专项，独立计数。

以上全部未运行。本批只读静态快照与后续修订范围见[全局续接记录](WORKBENCH-CONTINUATION-2026-11-28.md)；没有执行测试、类型、构建、Rust/WASM、dev、浏览器、Office或性能测量。此前WASM零警告结果不覆盖本批新Rust代码。复杂原生文本/日期差异、颜色/图标排序、完整表列结构操作、大型Worker与全部真实运行验收仍继续推进。
