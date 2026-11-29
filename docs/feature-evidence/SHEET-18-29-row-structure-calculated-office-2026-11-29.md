# SHEET-18/29：行结构、计算列和原生 CSE

日期：2026-11-29。固定版本为 `E:/rust_test/univer` v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。前端命令、Facade、Ant入口与权限见[行/计算列专项](SHEET-18-table-rows-calculated-columns-2026-11-29.md)，本记录覆盖主线共享结构与文件边界。所有代码与草稿保持未验收；运行验证全部后置。

## 固定合同与共享结构

[sheet-table-row-col.command.ts](../../../univer/packages/sheets-table/src/commands/commands/sheet-table-row-col.command.ts)的表格行操作维护table范围、同列带下方内容和一次内容历史；[calculated-column.ts](../../../univer/packages/sheets-table/src/commands/utils/calculated-column.ts)从首数据行模板复制A1引用，排除表头/汇总，数组模式给每一数据格独立 `ft=ARRAY/ref=本格`。这不是完整动态数组/spill引擎的证明。

[table-manager.ts](../../../univer/packages/sheets-table/src/models/table-manager.ts)的rowColOperation不回写保留的column.formula；[sheet-table-formula.controller.ts](../../../univer/packages/sheets-table/src/controllers/sheet-table-formula.controller.ts)更新super-table引用环境。因而本地目标表行操作保留首数据行模板，新增/未来追加行按当前firstDataRow平移；已有移动格和汇总公式仍按普通结构引用变换。没有从移动旧首行的错误缓存反推新模板。

[sheet-cell-shift-command.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-shift-command.ts)末尾新增第10参 `tableRowTarget?:string`，第9参tableColumnTarget保持。新[sheet-table-row-structure.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-table-row-structure.ts)维护固定startRow和当前endRow、精确column band、稳定列/native ID、header/totals/sort状态与完整数据区筛选范围。只删除数据行，可保留仅header/totals的空表；无两者时保留一个实体行。append位于totals之前。超出当前画布容量时按真实内容扩容，Office上限继续拒绝。

[资源事务](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-shift-resources.ts)更新关联单元格/公式/条件/图表/透视/切片器，再填充新增数据行的计算列，最后样式/验证/权限检查；行高、手动隐藏和冻结等轴属性保持。表格filteredRows先按数据候选刷新，Studio最终重算后再统一刷新权威缓存，选区/历史/导出使用同一结果。旧通用移位与目标表行路径分开，不能让表头因首数据行插入被整体平移。

[office-studio.ts](../../packages/office-studio/src/api/office-studio.ts)注册并销毁行/计算列命令。BeforeCommand前捕获真实unit/model/revision/history/user/参数；两个依赖选区的固定命令还冻结原table所在sheet的完整选区，防钩子把旧请求重新定向。[index.ts](../../packages/office-studio/src/index.ts)公开命令/输入类型与native单元格公式DTO。

## 计算列来源和 CSE 文件边界

填充格记录 `metadata.tableCalculatedColumn={tableId,columnId,formula,formulaIsArray}`，CSE另有 `metadata.nativeFormula={type:'array',formula}`。通用单格类型允许停止未来填充、复制或转范围后保留已有CSE格；表格配置和已有单元格类型分别保存。[rewriteFormulaImportCell](../../packages/office-studio/src/features/formula/formula-import-context.ts)只同步精确匹配旧公式的三个来源标志，包括尚未映射的多格来源，防受控重写绕过导出保护；[applyCellValue](../../packages/office-studio/src/api/model-utils.ts)与[Canvas单格输入规划](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-input-command.ts)普通内容提交清理旧标志，改走再改回同一公式也不复活旧array意图。纯局部格式编辑保留类型，不在通用视图回写或重算中清除。

原生映射依据 Microsoft [CellFormula](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.cellformula?view=openxml-3.0.1) 的array类型和ref属性。[xlsx_calculated_columns.rs](../../crates/office-writer/src/xlsx_calculated_columns.rs)校验当前公式、真实表/列/data footprint或已归一的通用CSE意图，写出真实 `<f t="array" ref="当前单格">`，保留非托管原生公式属性；t/ref由当前格管理，错误XML属性拒绝。陈旧标志不替换当前作者公式，输出诊断。column.formula停止自动填充不会删除已有CSE类型。

新增[sheet_formula_source.rs](../../crates/office-parser/src/sheet_formula_source.rs)按真实OPC worksheet关系、main/strict命名空间及真实cell/f路径流式读取当前array f文本和属性；未缓存的真实array锚也保留。单sheet流上限512MiB、单表达32768UTF-8字节、累计来源64MiB。该路径新增一次流式worksheet读取，没有性能实测，不声称已优化或零拷贝。

[CellPayload/NativeCellFormulaPayload](../../crates/office-parser/src/model.rs)和[TS DTO](../../packages/office-studio/src/parser/contracts.ts)新增可选 `nativeFormula {type,reference,formula,attributes}`；普通格不增加字段。没有新增WASM函数、任务envelope或第二套公式求值器，仍使用原有版本化解析消息。

[workbookNativeFormula.ts](../../packages/office-studio/src/parser/workbookNativeFormula.ts)通过[workbookNormalizer](../../packages/office-studio/src/parser/workbookNormalizer.ts)只把真实单格CSE锚恢复为可编辑单格类型；外部修改f文本或类型读取当前来源，不恢复旧表列定义。跨日历写出及[重开](../../packages/office-studio/src/parser/workbookFormulaCalendar.ts)同步有效类型标志，保留当前作者表达。[Rust日历投影](../../crates/office-writer/src/xlsx_formula_calendar.rs)的作者和辅助表达也同步标志。

真实多格array范围保留在 `metadata.unresolvedNativeFormula`，当前不改成逐格数组；无完整多格编辑模型时拒绝丢范围导出。namespaced f属性、未映射数组对象及完整动态数组/溢出继续需要来源适配。此明确未完成项没有缩减SHEET-09/10/18/29的最终范围。

## 草稿与剩余

本批主线新增[共享行结构](../../packages/office-studio/tests/table-row-shared-structure.contract.test.mjs)6个、[native CSE边界](../../packages/office-studio/tests/native-calculated-formula-boundary.contract.test.mjs)6个TS声明，以及[真实ZIP数组公式](../../crates/office-parser/src/sheet_calculated_array_roundtrip_tests.rs)6个Rust声明和[writer受控重写](../../crates/office-writer/src/xlsx_calculated_columns.rs)1个Rust单元草稿。覆盖首数据行插删/未来append、四种header/totals组合、轴属性/尾部/引用/容量、完整filteredRows、当前单格CSE来源/属性、外部编辑、停止填充、类型清理/陈旧证明、Canvas编辑改走再改回、多格来源保留与重写后仍拒绝损失。Sheets子任务21条契约及4条浏览器声明单列，不重复计数；全部未运行。

静态范围见[续接记录](WORKBENCH-CONTINUATION-2026-11-28.md)。八字段配置与五项设置已由[后续配置批](SHEET-18-table-config-settings-2026-11-29.md)及[共享/原生主题批](SHEET-18-29-table-config-native-style-2026-11-29.md)接通；输入/粘贴/Tab等自动扩表、全数组与未知来源、复杂权限/引用/对象组合、独立Office往返和大样本Worker/性能继续推进；没有以单格CSE或现有纯同步planner声明整套表格/公式引擎已完成。
