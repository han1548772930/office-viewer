# SHEET-23 / SHEET-24 值显示基准成员

2026-11-30 核对发布版 1.6.0。固定表单将基准成员的键和标签分开，成员列表携带类型、可选格式和标签。固定引擎使用 `BLANK_PLACEHOLDER=-$-blk-$-`，对同一基准标签下的多个 typed tuple 合并原始统计量。差值模式在当前项属于合并基准时留空，指定项百分比使用合并后的汇总值。[Pro 参数类型](../../.research.local/univer-1.6.0/packages/sheets-pivot-ui/lib/types/commands/operations/set-pivot-show-data-as.operation.d.ts) [Pro 表单](../../.research.local/univer-1.6.0/packages/sheets-pivot-ui/lib/es/index.js) [Pro 元素与计算器](../../.research.local/univer-1.6.0/packages/engine-pivot/lib/es/index.js)

普通报告和 owned／linked 透视图共用现有聚合器、字段设置命令和保存模型。固定空白键可作为基准，空值和空文本交给相同基准。数字、布尔和文本成员仍保持原始身份，显示键相同的成员在同一范围内按实际记录汇总。平均值等非可加汇总使用合并后的记录集。数字及日期的格式化成员标签使用工作簿的日期系统，保存仍用原始成员键。Facade 的选项读取沿用各自报告来源权限，工作台沿用现有 Ant Form 和 Select。[透视汇总](../../packages/office-studio/src/features/pivot/services/pivot-engine.ts) [值显示](../../packages/office-studio/src/features/pivot/services/pivot-show-data-as.ts) [基准控件](../../packages/office-studio/src/features/pivot/views/PivotShowDataAsFields.vue) [Facade](../../packages/office-studio/src/api/facade.ts)

既有三个参数与可选 `baseItemType` 保持同一结构。两处 Facade 增加可展示选项读取。既有只读键列表在空白项上使用固定非空键。常驻、扩展、溢出与上下文根均增加 0 项，15 个固定值显示方式数量不变。更新 2 条参数化契约声明，共 4 个普通/owned 场景，加 1 条 Ant 浏览器草稿。本次草稿等待统一运行验证。[聚合契约](../../packages/office-studio/tests/pivot-show-data-as.contract.test.mjs) [浏览器草稿](../../packages/office-studio/tests/pivot-show-data-as-ui.browser.test.mjs)

## 原生 XLSX 值显示

常规模式用 `x:dataField` 的 `showDataAs` 写出，基准依赖用实际 `baseField` 和 cache `baseItem` 下标。上一项／下一项保留 `0x001000fc`／`0x001000fd`。父行／父列／指定父项百分比、累计百分比和两种排序排名用 `x14:dataField` 的 `pivotShowAs` 写出，采用 `{E15A36E0-9728-4E99-A89B-3F7291B0FE68}` 指定扩展。普通模式加 8 个基础模式和 6 个扩展模式覆盖固定的 15 项。[标准 DataField](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.datafield?view=openxml-3.0.1) [MS-XLSX 扩展 URI](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/aafe627a-ed81-4c50-98ef-78084230b952) [x14 枚举](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/f5b294f2-a168-46c3-b9a9-8e4f0132b78d) [原生基准参考](https://raw.githubusercontent.com/LibreOffice/core/master/sc/source/filter/oox/pivottablebuffer.cxx)

原生单一 cache 下标遇同标签不同值时，读取可选 `baseItemValue` 精确恢复原始标量。空白 cache 项仍使用固定空白标签，日期 cache 项按文件的 1900／1904 系统换算。普通作者规则沿用同标签合并。原生单一索引无法保存多个同标签成员的并集，具有内部分组的基准和历史 `percentOfParentGrandTotal` 也通过 worksheet pivot 的扩展保留可继续编辑的数据，并产生写出诊断。读回时校验值字段列和基准 cache 名称，显式原生规则优先。重复值字段沿用各自的 `dataField`，Σ 值轴位置写入并读回。[XLSX writer](../../crates/office-writer/src/xlsx_pivot.rs) [诊断接线](../../crates/office-writer/src/xlsx.rs) [XLSX reader 与三条草稿](../../crates/office-parser/src/pivot_sidecar.rs) [模型归一化](../../packages/office-studio/src/parser/workbookNormalizer.ts)

3 条 Rust 草稿覆盖真实 XLSX 二进制生成、重复值字段、原生／保留规则、日期系统和原生规则优先。独立 Excel 打开与编辑重存、第三方是否保留作者扩展、原生不支持的组态、独立 owned 透视图、运行时主题焦点、大数据聚合和 Worker 内存仍待核对。发布版 `otherDataKey` 溢出分组仍有缺口。
