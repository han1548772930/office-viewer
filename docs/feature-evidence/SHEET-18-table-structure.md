# Sheets 表格列行、计算列与自动扩展

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-18/29：行结构、计算列和原生 CSE](#sheet-18-29-row-structure-calculated-office-2026-11-29)
- [SHEET-18：输入、粘贴与Tab的自动扩表](#sheet-18-auto-expand-input-tab-2026-11-29)
- [SHEET-18：表格菜单列插入、删除与单次历史](#sheet-18-table-column-commands-2026-11-29)
- [SHEET-18：表格列结构的共享移位与引用](#sheet-18-table-column-shared-2026-11-29)
- [SHEET-18：表格数据行操作与计算列](#sheet-18-table-rows-calculated-columns-2026-11-29)

<a id="sheet-18-29-row-structure-calculated-office-2026-11-29"></a>

<a id="sheet-18-29-row-structure-calculated-office-2026-11-29--sheet-1829行结构计算列和原生-cse"></a>

## SHEET-18/29：行结构、计算列和原生 CSE

日期：2026-11-29。固定版本为 `E:/rust_test/univer` v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。前端命令、Facade、Ant入口与权限见[行/计算列专项](SHEET-18-table-structure.md#sheet-18-table-rows-calculated-columns-2026-11-29)，本记录覆盖主线共享结构与文件边界。所有代码与草稿保持未验收；运行验证全部后置。

<a id="sheet-18-29-row-structure-calculated-office-2026-11-29--固定合同与共享结构"></a>

### 固定合同与共享结构

[sheet-table-row-col.command.ts](../../../univer/packages/sheets-table/src/commands/commands/sheet-table-row-col.command.ts)的表格行操作维护table范围、同列带下方内容和一次内容历史；[calculated-column.ts](../../../univer/packages/sheets-table/src/commands/utils/calculated-column.ts)从首数据行模板复制A1引用，排除表头/汇总，数组模式给每一数据格独立 `ft=ARRAY/ref=本格`。这不是完整动态数组/spill引擎的证明。

[table-manager.ts](../../../univer/packages/sheets-table/src/models/table-manager.ts)的rowColOperation不回写保留的column.formula；[sheet-table-formula.controller.ts](../../../univer/packages/sheets-table/src/controllers/sheet-table-formula.controller.ts)更新super-table引用环境。因而本地目标表行操作保留首数据行模板，新增/未来追加行按当前firstDataRow平移；已有移动格和汇总公式仍按普通结构引用变换。没有从移动旧首行的错误缓存反推新模板。

[sheet-cell-shift-command.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-shift-command.ts)末尾新增第10参 `tableRowTarget?:string`，第9参tableColumnTarget保持。新[sheet-table-row-structure.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-table-row-structure.ts)维护固定startRow和当前endRow、精确column band、稳定列/native ID、header/totals/sort状态与完整数据区筛选范围。只删除数据行，可保留仅header/totals的空表；无两者时保留一个实体行。append位于totals之前。超出当前画布容量时按真实内容扩容，Office上限继续拒绝。

[资源事务](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-shift-resources.ts)更新关联单元格/公式/条件/图表/透视/切片器，再填充新增数据行的计算列，最后样式/验证/权限检查；行高、手动隐藏和冻结等轴属性保持。表格filteredRows先按数据候选刷新，Studio最终重算后再统一刷新权威缓存，选区/历史/导出使用同一结果。旧通用移位与目标表行路径分开，不能让表头因首数据行插入被整体平移。

[office-studio.ts](../../packages/office-studio/src/api/office-studio.ts)注册并销毁行/计算列命令。BeforeCommand前捕获真实unit/model/revision/history/user/参数；两个依赖选区的固定命令还冻结原table所在sheet的完整选区，防钩子把旧请求重新定向。[index.ts](../../packages/office-studio/src/index.ts)公开命令/输入类型与native单元格公式DTO。

<a id="sheet-18-29-row-structure-calculated-office-2026-11-29--计算列来源和-cse-文件边界"></a>

### 计算列来源和 CSE 文件边界

填充格记录 `metadata.tableCalculatedColumn={tableId,columnId,formula,formulaIsArray}`，CSE另有 `metadata.nativeFormula={type:'array',formula}`。通用单格类型允许停止未来填充、复制或转范围后保留已有CSE格；表格配置和已有单元格类型分别保存。[rewriteFormulaImportCell](../../packages/office-studio/src/features/formula/formula-import-context.ts)只同步精确匹配旧公式的三个来源标志，包括尚未映射的多格来源，防受控重写绕过导出保护；[applyCellValue](../../packages/office-studio/src/api/model-utils.ts)与[Canvas单格输入规划](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-input-command.ts)普通内容提交清理旧标志，改走再改回同一公式也不复活旧array意图。纯局部格式编辑保留类型，不在通用视图回写或重算中清除。

原生映射依据 Microsoft [CellFormula](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.cellformula?view=openxml-3.0.1) 的array类型和ref属性。[xlsx_calculated_columns.rs](../../crates/office-writer/src/xlsx_calculated_columns.rs)校验当前公式、真实表/列/data footprint或已归一的通用CSE意图，写出真实 `<f t="array" ref="当前单格">`，保留非托管原生公式属性；t/ref由当前格管理，错误XML属性拒绝。陈旧标志不替换当前作者公式，输出诊断。column.formula停止自动填充不会删除已有CSE类型。

新增[sheet_formula_source.rs](../../crates/office-parser/src/sheet_formula_source.rs)按真实OPC worksheet关系、main/strict命名空间及真实cell/f路径流式读取当前array f文本和属性；未缓存的真实array锚也保留。单sheet流上限512MiB、单表达32768UTF-8字节、累计来源64MiB。该路径新增一次流式worksheet读取，没有性能实测，不声称已优化或零拷贝。

[CellPayload/NativeCellFormulaPayload](../../crates/office-parser/src/model.rs)和[TS DTO](../../packages/office-studio/src/parser/contracts.ts)新增可选 `nativeFormula {type,reference,formula,attributes}`；普通格不增加字段。没有新增WASM函数、任务envelope或第二套公式求值器，仍使用原有版本化解析消息。

[workbookNativeFormula.ts](../../packages/office-studio/src/parser/workbookNativeFormula.ts)通过[workbookNormalizer](../../packages/office-studio/src/parser/workbookNormalizer.ts)只把真实单格CSE锚恢复为可编辑单格类型；外部修改f文本或类型读取当前来源，不恢复旧表列定义。跨日历写出及[重开](../../packages/office-studio/src/parser/workbookFormulaCalendar.ts)同步有效类型标志，保留当前作者表达。[Rust日历投影](../../crates/office-writer/src/xlsx_formula_calendar.rs)的作者和辅助表达也同步标志。

真实多格array范围保留在 `metadata.unresolvedNativeFormula`，当前不改成逐格数组；无完整多格编辑模型时拒绝丢范围导出。namespaced f属性、未映射数组对象及完整动态数组/溢出继续需要来源适配。此明确未完成项没有缩减SHEET-09/10/18/29的最终范围。

<a id="sheet-18-29-row-structure-calculated-office-2026-11-29--草稿与剩余"></a>

### 草稿与剩余

本批主线新增[共享行结构](../../packages/office-studio/tests/table-row-shared-structure.contract.test.js)6个、[native CSE边界](../../packages/office-studio/tests/native-calculated-formula-boundary.contract.test.js)6个TS声明，以及[真实ZIP数组公式](../../crates/office-parser/src/sheet_calculated_array_roundtrip_tests.rs)6个Rust声明和[writer受控重写](../../crates/office-writer/src/xlsx_calculated_columns.rs)1个Rust单元草稿。覆盖首数据行插删/未来append、四种header/totals组合、轴属性/尾部/引用/容量、完整filteredRows、当前单格CSE来源/属性、外部编辑、停止填充、类型清理/陈旧证明、Canvas编辑改走再改回、多格来源保留与重写后仍拒绝损失。Sheets子任务21条契约及4条浏览器声明单列，不重复计数；全部未运行。

静态范围见[续接记录](WORKBENCH-CONTINUATION-2026-11-28.md)。八字段配置与五项设置已由[后续配置批](SHEET-18-table-themes.md#sheet-18-table-config-settings-2026-11-29)及[共享/原生主题批](SHEET-18-table-themes.md#sheet-18-29-table-config-native-style-2026-11-29)接通；输入/粘贴/Tab等自动扩表、全数组与未知来源、复杂权限/引用/对象组合、独立Office往返和大样本Worker/性能继续推进；没有以单格CSE或现有纯同步planner声明整套表格/公式引擎已完成。

---

<a id="sheet-18-auto-expand-input-tab-2026-11-29"></a>

<a id="sheet-18-auto-expand-input-tab-2026-11-29--sheet-18输入粘贴与tab的自动扩表"></a>

## SHEET-18：输入、粘贴与Tab的自动扩表

日期：2026-11-29。固定参考 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**未验收**。续接[完整配置](SHEET-18-table-themes.md#sheet-18-table-config-settings-2026-11-29)、[数据行与计算列](SHEET-18-table-structure.md#sheet-18-table-rows-calculated-columns-2026-11-29)和[表格筛选排序](SHEET-11-18-table-filters.md#sheet-11-18-table-filter-sort-2026-11-29)，配套[共享事务与Office依赖专项](SHEET-18-table-themes.md#sheet-18-29-auto-expand-shared-theme-dependencies-2026-11-29)。本批不新增Ribbon按钮或第二套内容历史，不以自动扩展代替完整表格设计/Office往返。

<a id="sheet-18-auto-expand-input-tab-2026-11-29--固定源码与office行为证据"></a>

### 固定源码与Office行为证据

先核对固定插件、控制器和实际输入/粘贴/快捷键路径；固定版这些文件没有普通输入、粘贴或末格Tab的表格自动增长挂接，不能宣称是复刻一个不存在的固定hook：

| 来源 | 已核实职责 |
| --- | --- |
| [sheets-table/plugin.ts][sheet-18-auto-expand-input-tab-2026-11-29--plugin]、[UI plugin.ts][sheet-18-auto-expand-input-tab-2026-11-29--ui-plugin] | 注册TableManager、范围/引用/公式控制器、显式表格命令和UI选择/控件；未注册自动扩展输入/剪贴板/Tab控制器。 |
| [SheetTableRefRangeController][sheet-18-auto-expand-input-tab-2026-11-29--ref-range] `_initCommandInterceptor` | 只拦截InsertRow/InsertCol/RemoveRow/RemoveCol，生成表元数据及计算列mutation；对应前批已完成的真实物理行列插删，不是相邻输入自动扩展。 |
| [SheetTableRangeController][sheet-18-auto-expand-input-tab-2026-11-29--range-controller] | tableAdd/tableRangeChanged/tableDelete同步exclusive范围。 |
| [SheetTableSelectionController][sheet-18-auto-expand-input-tab-2026-11-29--selection-controller] | 只拦截SelectAll的表正文→整表选择；没有Tab append。 |
| [SetRangeValuesCommand][sheet-18-auto-expand-input-tab-2026-11-29--set-values] | 原cell mutation、interceptor和autoheight共同加入一次undo；它提供扩展事务的架构参考，但表插件没有上述自动扩表拦截。 |
| [ClipboardController][sheet-18-auto-expand-input-tab-2026-11-29--clipboard] | 默认/纯文本/格式等paste hooks产生原cell及资源mutation；表插件没有额外扩表hook。 |
| [MoveSelectionEnterAndTabCommand][sheet-18-auto-expand-input-tab-2026-11-29--move-selection]、[Tab shortcut][sheet-18-auto-expand-input-tab-2026-11-29--shortcut] | 固定 `sheet.command.move-selection-enter-tab` 的方向、选区内部移动和Tab起点记忆；单格分支findNextRange，不直接增加表数据行。 |

普通输入和粘贴扩表采用Microsoft公开行为独立实现：[Resize a table by adding or removing rows and columns](https://support.microsoft.com/en-us/excel/resize-a-table-by-adding-or-removing-rows-and-columns-in-excel)说明紧邻下方/右侧输入与粘贴；下方粘贴从表的左边界开始，列数不足或相等可增长行，超宽内容需显式Resize，本批不自动吞入那些额外列。范围上方、左方、斜下方及隔一行/列的内容没有相邻触发。

计算列依[Microsoft Excel for the web说明](https://support.microsoft.com/en-us/excel/use-calculated-columns-in-a-table-in-excel-for-the-web)：空表列输入公式可建立整列模板；已有其它数据时不创建计算列。新增行继续使用明确配置的计算列，不能用每一行中任意看似公式的值反推权威模板。表头是文字来源，参考[结构化引用说明](https://support.microsoft.com/en-us/excel/using-structured-references-with-excel-tables)；新表头含公式时的Office最终转换效果未实测，本地明确拒绝自动扩展，保留原草稿/原数据，继续允许用户显式处理标题与Resize，不静默扔掉公式。

Tab末格扩行依据[Microsoft Moderator对Excel表格行为的说明](https://learn.microsoft.com/en-us/answers/questions/4378438/fill-down-in-excel-tables-strange-behaviour)及[Ohio实际Excel表格工作簿说明第8页](https://dam.assets.ohio.gov/image/upload/epa.ohio.gov/Portals/34/document/general/Workbook_instructions.pdf)：无汇总时在末行末格Tab新增行，有汇总时在最后数据行末格Tab于汇总前插入。此行为区别于固定版当前通用移动命令；未以Word/PowerPoint表格文档替代Excel证据。物理行移动复用前批明确的表格append计划，与[Excel ListRows.Add](https://learn.microsoft.com/en-us/office/vba/api/excel.listrows.add)的插入/占用空行选项分开；本地末格Tab当前采用既有表格列带插入、尾部随之移动，尚未实测Office是否在空白紧邻行采用不移动后方尾部的路径。

入口分类计数：新增常驻Ribbon、扩展Ribbon、溢出、上下文菜单根均为0；接入真实普通单格输入、内容粘贴、前向Tab、反向Shift+Tab四类编辑意图。Tab末格append不是新的用户菜单项；合并拆分确认复用既有Ant组件。数量不能作为功能验收证明。

<a id="sheet-18-auto-expand-input-tab-2026-11-29--本地模型和共享事务"></a>

### 本地模型和共享事务

[自动扩表feature](../../packages/office-studio/src/features/sheet-tables/sheet-table-auto-expand.ts)导出：

- `applySheetTableWriteExpansion(candidate, original, {sheetId,source:'input'|'paste',ranges,writtenCells?})`，仅修改独立候选，返回tableIds/addedRanges/calculatedRanges，不执行命令或历史。
- `planSheetTableTabNavigation(workbook,sheetId,selection,{shift?})`，返回tableId/nextCell及可选append:{index,count:1}；不执行物理插行。nextCell统一row/column坐标。

普通input仅单格有实际内容才触发；零和false均属于内容，空文本/空值不触发。表无totals时，直接下方且列在表宽内增长一行；有totals的表下方输入保留独立内容。右侧输入只在原表高内增长一列，有totals仍可新增列。下方paste只接受左对齐且不超宽；右侧paste要求起始列紧邻原右边界且全部行位于原表高内。剪切、清除、纯格式/列宽及程序化setValue/setValues不被泛化为编辑器自动扩表；显式setInputText/API编辑路径保留相同真实行为。caller必须给出实际内容写入意图，不能从整个workbook diff猜触发。

所有writtenCells在生成标题或计算列前冻结，含显式paste空格。没有逐点列表时使用完整矩形原写入范围，不回填paste中用户明确清空的计算列。新行的计算列只写未写且没有已有内容/公式/图片/链接/sparkline的格；内容原样保留。[唯一计算列填充算法](../../packages/office-studio/src/features/sheet-tables/sheet-table-calculated-columns.ts)新增可选shouldFill末参，旧调用默认全部填充，公式相对偏移、稳定列ID和CSE marker不维护两份实现。新增正右空列的普通公式输入锚定首数据行、填其它空白行，实际输入cell仍是作者输入。

新增列复用已实现的配置范围/新stable/native ID和标题合同；按当前真实caption唯一化并保留样式/一致富文本。未选中旧表外标题若会被唯一化、类型转换或重建而丢已有内容则原子拒绝；新标题formula也明确拒绝。其它table/pivot/merge重叠、Office边界和无效DTO沿配置验证拒绝；原table形状已被其它结构操作改变时不二次猜测扩展。扩表不移动原cells，切片器、filter缓存和结构化依赖由共享同一事务协调。

主线[输入事务](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-input-transaction.ts)在单格解释后生成完整候选，把实际写入、元数据增长、计算列及Tab物理append合并，全部最终权限/STOP验证完成后才发布。[输入注册](../../packages/office-studio/src/api/sheet-cell-input-commands.ts)冻结原model/revision/history/user/params/导航selection，WeakMap guard进入准备和最终commit；一次历史同时保存输入、表结构/资源及before/after selection。无内容的表内Tab只改选区，不追加content history。末格Tab需要实际追加时即使原input未变也提交一次完整append历史。

主线[粘贴planner](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard.ts)在真实paste内容进入候选后、最终权限与验证前调用feature，冻结精确离散geometry和空值，更新保存的sheet/resources后一次提交。[粘贴注册](../../packages/office-studio/src/api/sheet-clipboard-commands.ts)保留optional-paste原始完整实际改动sheet/resources，避免修改粘贴模式时遗留上次扩表。真实XLSX表定义/列/计算公式及样式沿前批Rust链；本批没有新增私有Office协议或商业SDK。

<a id="sheet-18-auto-expand-input-tab-2026-11-29--ui导航与确认"></a>

### UI、导航与确认

[Workbench](../../packages/office-studio/src/components/ExcelWorkbench.vue)在Canvas和公式栏共用的finishEdit中传navigation:'tab'|'shift-tab'，不先提交原cell再调用append。无编辑的表内单格Tab也经同一commit-cell-input，带当前原文和mode:'edit'的源session，避免把仅导航视为富文本/图片overwrite。非单格、多选、表外及Shift+Tab越过首数据格继续用既有移动命令。

表内导航按row-major，使用现有稀疏可见轴，跳过手动隐藏、零尺寸、outline、worksheet filter和各table filter；header/totals不作为数据格。最后可见数据格向前耗尽请求物理lastData+1追加，汇总行保留。共享resolveSheetCellInputNavigationSelection在实际重算与过滤后的模型归一，result仅在发布后的当前selection仍匹配时返回selection:{row,column}；observer改选区后不把它拉回。UI已识别表内Tab但结果不回selection时不再额外执行MOVE。

[输入确认owner](../../packages/office-studio/src/components/spreadsheet/use-sheet-table-input-confirmation.ts)保留原input/session/trace/inline format/navigation、model/revision/history/user/selection和draft签名。部分跨带merge抛既有行确认错误后，[Ant表格确认框](../../packages/office-studio/src/components/spreadsheet/SheetTableRowDialog.vue)显示“拆分合并并继续输入”；确认将dismantleMerges:true重试同一输入命令，取消没有cell/append/历史发布，等弹窗关闭后按原owner恢复编辑焦点。pending阻断Canvas blur自动调用普通finishEdit，避免确认前另交一次原输入。内容、选区、用户或draft变化后旧确认拒绝。

无Studio的standalone宿主同样调用共享完整输入事务，整份candidate转换view及现有一次本地change/history emit，不另跑append。导航使用同一共享resolver；确认owner使用view身份、本地content generation、selection/draft签名，保留相同取消/确认语义。standalone没有建立第二套公式或Undo服务，仍由原宿主消费change快照。

新增可替换UI继续使用antdv-next；没有新原生表单控件，Canvas绘制/命中/原有Ant输入桥不替换为HTML table/contenteditable。主题、真实IME、两个渲染后端和焦点恢复未做浏览器运行证明。

<a id="sheet-18-auto-expand-input-tab-2026-11-29--草稿静态状态与剩余"></a>

### 草稿、静态状态与剩余

[27条契约草稿](../../packages/office-studio/tests/sheet-table-auto-expand.contract.test.js)包含相邻/反例/边界、保原有内容和stable/native ID、空列公式模板、精确paste空格、多行/多列paste、header富文本和拒绝损失、table/pivot/merge、纯候选DTO、shouldFill默认兼容、可见轴Tab/ShiftTab、末格append、一次input/paste/Tab历史及保存重开、普通scalarAPI不扩表、权限/STOP、部分merge原子准备、BeforeCommand/observer，以及Studio和standalone确认取消/陈旧owner。

[浏览器草稿](../../tests/browser/sheet-data-toolbar.spec.ts)追加6条：下方真实输入/计算列/一次undo；右侧公式新列；原生paste显式空值；末格编辑+Tab移动totals/tail/undo selection；未修改Tab/ShiftTab无内容历史；Ant拆分取消保draft和确认一次提交。草稿未运行，不能作为独立Office应用往返或IME验收。

本批只读检查7段脚本、2份Vue模板、190处相对引用、15条本地文档链接和9个固定来源路径，语法/引用错误0、行尾空白0；27条契约和6条新增浏览器声明静态计数一致，node --check和diff空白检查通过。新增Ant确认框无原生可替换表单控件。没有执行测试、类型检查、前端构建、Rust/WASM、dev、浏览器、Office或性能基准。没有声称同步扩表、候选克隆或稀疏轴路径已优化/达标；大型粘贴和计算列仍须统一Worker/WASM与内存基准验收。

剩余完整SHEET-18包括表格设计全部入口、convert-to-range独立语义、复杂原生样式/关系依赖、未知表头公式结果、Office空白紧邻行Tab的尾部移动策略、自动计算列已有列改写与异常覆盖、协作历史权限、全部Office样本和大样本验收。本批能力与已补配置/行列/筛选统一保持未验收，不缩减全部Pro目标。

[sheet-18-auto-expand-input-tab-2026-11-29--plugin]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/plugin.ts
[sheet-18-auto-expand-input-tab-2026-11-29--ui-plugin]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/plugin.ts
[sheet-18-auto-expand-input-tab-2026-11-29--ref-range]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/controllers/sheet-table-ref-range.controller.ts
[sheet-18-auto-expand-input-tab-2026-11-29--range-controller]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/controllers/sheet-table-range.controller.ts
[sheet-18-auto-expand-input-tab-2026-11-29--selection-controller]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/controllers/sheet-table-selection.controller.ts
[sheet-18-auto-expand-input-tab-2026-11-29--set-values]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/commands/set-range-values.command.ts
[sheet-18-auto-expand-input-tab-2026-11-29--clipboard]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/controllers/clipboard/clipboard.controller.ts
[sheet-18-auto-expand-input-tab-2026-11-29--move-selection]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/commands/commands/set-selection.command.ts
[sheet-18-auto-expand-input-tab-2026-11-29--shortcut]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/controllers/shortcuts/selection.shortcut.ts

---

<a id="sheet-18-table-column-commands-2026-11-29"></a>

<a id="sheet-18-table-column-commands-2026-11-29--sheet-18表格菜单列插入删除与单次历史"></a>

## SHEET-18：表格菜单列插入、删除与单次历史

日期：2026-11-29。固定参考：Univer v1.6.0，`eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**未验收**。续接[表格筛选/排序](SHEET-11-18-table-filters.md#sheet-11-18-table-filter-sort-2026-11-29)及[完整条件](SHEET-11-18-table-filters.md#sheet-11-18-table-condition-2026-11-29)。共享资源、列身份和公式变换见同期主线[共享列结构证据](SHEET-18-table-structure.md#sheet-18-table-column-shared-2026-11-29)。

<a id="sheet-18-table-column-commands-2026-11-29--固定来源与三个入口"></a>

### 固定来源与三个入口

| 来源 | 已核事实与本地对应 |
| --- | --- |
| [固定表格筛选面板][sheet-18-table-column-commands-2026-11-29--panel] `insertColumn/deleteColumn` | 三个操作依次为左侧插列、右侧插列、删除列；左侧传当前绝对列，右侧传当前绝对列+1，删除传当前绝对列。删除最后一列禁用。 |
| [列命令][sheet-18-table-column-commands-2026-11-29--commands] `SheetTableInsertColumnAtCommand/SheetTableRemoveColumnAtCommand` | 两个ID为 `sheet.command.table-insert-column-at`、`sheet.command.table-remove-column-at`。参数 `unitId/subUnitId/tableId/index/count?`；index是工作表绝对列，count缺省1。插入允许start..end+1，删除仅表内且至少留一列。 |
| [TableManager][sheet-18-table-column-commands-2026-11-29--manager] `operationTableRowCol` | 只改变表的末列，插入到表开头或末端仍保留原startColumn。生成/保留稳定表列信息。 |
| [命令契约样本][sheet-18-table-column-commands-2026-11-29--tests] | 对表起止行范围中的index及右侧有内容尾部执行MoveRange；不是整个工作表插列。删除先通知公式interceptor被删除列名，并以一次undo项执行表模型和移动。 |

本批完成此前表格面板清点中尚缺的3个列结构动作，复用原表格筛选面板，没有新增常规Ribbon根。3个按钮对应2个命令；API、合并确认重入和原位置变化不另计功能数量。

<a id="sheet-18-table-column-commands-2026-11-29--生产链路"></a>

### 生产链路

新增[纯输入/计划适配](../../packages/office-studio/src/features/sheet-tables/sheet-table-columns.ts)定义相同公共ID、严格绝对index/count边界及本地 `dismantlePartialMerges` 选项。拒绝无效/未知字段、越界、非整数、表外删除和删除全部列。计划调用现有 `planWorkbookCellShiftCommand(..., tableId)`，不创建另一套单元格移动算法；原模型保持不变。

新增[命令注册](../../packages/office-studio/src/api/sheet-table-column-commands.ts)复用表格命令的文档/用户/history generation/revision/host守卫，并对原始参数签名和owner guard作二次检查。计划涉及的全部工作表、范围、相交合并和跨表依赖执行查看/编辑权限。候选、所有关联资源及前后选区一起进入一次内容事务，发布已有SheetStructureChanged/SheetValueChanged事件。

主线共享层负责表列边缘语义、旧列稳定ID/native ID、独立新列ID和唯一标题、原生来源中已删除ID的保留避免重用、实际表头cell、筛选绝对列/排序稳定ID、结构化列引用、普通引用/名称/验证/条件/图表/透视/切片器/对象等资源；不只移动cell或修改columns数组。插入保留表的左边界、标题/汇总行开关；无标题表不会写一个假的标题值。工作表列宽、隐藏、冻结仍是轴属性，此局部动作不改变它们。当前画布容量不足时按既有planner扩展，Office列上限不丢弃内容。

[FSheetTable](../../packages/office-studio/src/api/facade.ts)新增 `insertColumnsAt(index,count?,context?)` 和 `removeColumnsAt(...)`，index同公共命令为绝对列。两个方法真正执行注册命令；可显式使用 `dismantlePartialMerges:true`。表、列及Office原生身份继续由共享模型保存。

[共用面板](../../packages/office-studio/src/components/spreadsheet/SheetDataPanel.vue)在表格筛选字段旁放置三个 `antdv-next Button`，按当前实际字段派发两命令；只读、任务阻塞、组合输入时禁用，只有一列时删除禁用。按钮所选字段与条件编辑使用同一绝对列，不按按钮位置猜测目标。

尾部合并跨越表格行带时，命令抛出带实际范围的 `SheetTableColumnMergeConfirmationError`，不发布候选；面板显示Ant Modal供取消或明确拆分后继续。确认使用原文档、表、列、revision、generation和用户重入同一命令；取消不修改内容/历史，过期的确认拒绝。确认后的拆分与列操作是同一撤销项。没有新增原生表单控件或额外内容历史。

[面板owner](../../packages/office-studio/src/components/spreadsheet/use-sheet-sort-filter.ts)对结构结果使用本地publication DTO验证原/新revision、用户、history generation、tableId、范围、列ID和预期header primary。验证后更新owner并刷新、关闭原面板，防真实列结构改变被误当成旧owner失效。更换文档/面板、observer改目标或后续选择抢占时不把旧操作的焦点/选区覆盖到新目标。普通筛选changed仍沿用无参意图。

<a id="sheet-18-table-column-commands-2026-11-29--草稿与检查"></a>

### 草稿与检查

新[API/计划契约](../../packages/office-studio/tests/sheet-table-columns.contract.test.js)12个声明：公共参数、prepend/interior/append、多列ID/原生ID、尾部与轴属性、筛选/排序列身份、无头、最后一列、部分合并确认、Office溢出、尾部/跨表依赖权限、一次历史/撤销重做/内部重开、普通/结构化引用、过期及BeforeCommand篡改拒绝，以及自动计算后的持久筛选缓存。

定向只读审阅发现，planner在公式重算前刷新表格过滤，但提交最后只重应用工作表筛选，导致表内计算结果变化后的权威filteredRows与Canvas临时推导不同。主线在统一commit最终重算之后、选区和历史发布之前，以同一个时刻刷新所有表格筛选。新增第12条使用真实Facade删除Y列：X列的 `=SUM(Orders[Y])` 从缓存10变成 `=SUM(#REF!)`，选中成员10的筛选须在权威模型中隐藏该行，并在内部save/reopen、undo/redo中保持一致。此项仍是未运行草稿，不作为Office重开验收。

同次审阅补齐既有样本原生table根的SpreadsheetML命名空间、ID、名称及原范围，使保留源列ID50的样本符合native来源契约；主线ID扫描仅采用main/strict命名空间中tableColumns的直接tableColumn，避免未知扩展中的同名节点干扰新列ID分配。该边界由主线共享草稿单列，不增加本专项声明数。

既有[浏览器草稿](../../tests/browser/sheet-data-toolbar.spec.ts)本批追加3个声明：左插真实尾部/安全关闭/选区与撤销重做；右插末列/选择字段删除/最后一列禁用；合并确认取消不变/确认一次历史/撤销恢复。共享scanner/native ID等独立细节由主线7个契约草稿记录，不重计此12个API/集成声明。

前批只读检查6段生产脚本、2份涉及草稿（共8段脚本）、1份Vue模板、267处本地引用，以及本专项和两份续接修订专项的37处本地链接/26条固定源码路径，无语法、引用、来源或空白错误；diff检查通过。本次新增自动计算草稿仅补静态语法、声明计数及专项链接检查。没有执行这些草稿、类型检查、前端构建、Rust/WASM检查、dev、浏览器、Office往返或性能基准；所有12+3声明均未运行。

<a id="sheet-18-table-column-commands-2026-11-29--仍未验收"></a>

### 仍未验收

完整SHEET-18、所有引用/资源组合、复杂表格交叠、验证和部分合并的真实交互、主题/焦点/Windows IME、两绘制后端、真实Office重开及大型工作簿性能均未验收。现有通用planner对会拆散连续图表/表格/透视资源的非法局部移动会给出明确错误，不静默删除来源。新增纯列编辑和三个真实按钮不能替代完整表设计、计算列、权限/协作和互操作目标。

[sheet-18-table-column-commands-2026-11-29--panel]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/SheetTableFilterPanel.tsx
[sheet-18-table-column-commands-2026-11-29--commands]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/commands/sheet-table-row-col.command.ts
[sheet-18-table-column-commands-2026-11-29--manager]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table-manager.ts
[sheet-18-table-column-commands-2026-11-29--tests]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/commands/__tests__/sheet-table-row-col.command.spec.ts

---

<a id="sheet-18-table-column-shared-2026-11-29"></a>

<a id="sheet-18-table-column-shared-2026-11-29--sheet-18表格列结构的共享移位与引用"></a>

## SHEET-18：表格列结构的共享移位与引用

日期：2026-11-29。固定参考为 `E:/rust_test/univer` v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。承接[表格创建入口](SHEET-18-table-api.md#sheet-18-table-selector-entry-review)、[筛选和稳定列身份](SHEET-11-18-table-filters.md#sheet-11-18-29-table-filter-persistence-2026-11-29)。本批实现及草稿已落盘，测试、类型、构建、浏览器、Office和性能均未运行，SHEET-18保持未验收。

<a id="sheet-18-table-column-shared-2026-11-29--固定契约"></a>

### 固定契约

[sheet-table-row-col.command.ts](../../../univer/packages/sheets-table/src/commands/commands/sheet-table-row-col.command.ts) 的 `sheet.command.table-insert-column-at` / `sheet.command.table-remove-column-at` 接收 `{unitId,subUnitId,tableId,index,count?}`；index为工作表绝对列，count缺省1。插入允许表首至表尾后一列，删除必须在表内且至少保留一列。表格起始列保持，尾列随count改变。

该路径只移动表格起止行带内、目标列右侧的完整内容尾部；同一行带内表外内容也跟随移动，行带外内容和工作表列宽、隐藏列、冻结状态保持。[table-manager.ts](../../../univer/packages/sheets-table/src/models/table-manager.ts) 管列模型和范围；删除列将列名交给[引用控制器](../../../univer/packages/sheets-table/src/controllers/sheet-table-ref-range.controller.ts)及[公式ref-range参数](../../../univer/packages/sheets-formula/src/controllers/utils/ref-range-param.ts)，不能只删除画布列或columns元数据。

前插、后插和删除是三项UI动作，复用两个真实命令；不将动作、命令和动态列数混加为常驻Ribbon数量。普通单元格移位保持原语义，只有明确目标tableId的表列操作启用表格边界扩展。

<a id="sheet-18-table-column-shared-2026-11-29--生产修改"></a>

### 生产修改

| 文件 | 实际职责 |
| --- | --- |
| [sheet-cell-shift-command.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-shift-command.ts) | planner末尾新增可选 `tableColumnTarget?:string`；复用稀疏移动、合并拆分候选、全范围权限、验证、关联资源及受影响范围。允许表尾插入超过当前画布列容量，再按真实内容扩容；Office上限仍拒绝 |
| [sheet-cell-shift-resources.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-shift-resources.ts) | 将明确目标表交给表列专属变换；其他表/图表、透视源和字段、切片器及缓存继续使用同一坐标映射与依赖清理，冲突或不能表示的非矩形资源在提交前拒绝 |
| [sheet-table-column-structure.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-table-column-structure.ts) | 前插/中插/后插固定startCol、改变endCol；保留旧域ID/native ID和列属性，新列产生唯一ID/名称。只从main/strict命名空间的直属tableColumns/tableColumn保留已删除列ID，同名扩展不影响分配；避免新列继承旧列未知属性。显示表头时写真实命名单元格并保留可继承样式 |
| 同一结构模块与共享筛选 | 删除列移除对应条件，其他条件按绝对工作表列重映射；sortInfo按稳定columnId移除失效键，保留locale。结构变化后从实际数据刷新表格filteredRows，最后条件删除后不遗留旧隐藏缓存 |
| [formula-structured-references.ts](../../packages/office-studio/src/features/formula/formula-structured-references.ts) | 提取共用specifier解析，求值与结构修改使用相同的selectors、转义列名、thisRow和列区间规则 |
| [formula-structured-column-edit.ts](../../packages/office-studio/src/features/formula/formula-structured-column-edit.ts) | 被删列的显式或正确归属的隐式结构化引用变为 `#REF!`；保留字符串、其他表、外部workbook、合法转义列名和未删除区间端点 |
| [sheet-table-column-references.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-table-column-references.ts) | 重写单元格、sparkline、条件格式、公式验证、定义名称、计算列和汇总公式。隐式单元格引用按移位前实际位置绑定表格；字面列表和checkbox标签保持。表列元数据的A1引用也按相同移位更新 |
| [office-studio.ts](../../packages/office-studio/src/api/office-studio.ts)、[index.ts](../../packages/office-studio/src/index.ts) | 注册/销毁两个新列命令，进入BeforeCommand前的owner/revision/history/user/参数签名守卫，公开命令、输入和成功发布DTO。最终公式重算后、选区/历史发布前统一刷新全部table筛选缓存，共用单一当前时刻，保存/导出读取同一权威结果 |

Vue/Ant面板、Facade、命令候选、一次内容历史、成功发布和合并确认由原Sheets子任务实现，见[列结构命令专项](SHEET-18-table-structure.md#sheet-18-table-column-commands-2026-11-29)；未新增WASM协议或依赖商业SDK。结构和公式处理仍为现有同步模型路径，未声称性能达标。

隐式条件格式/验证只在其全部范围属于当前表格时改写文本；跨多个表格的规则保留隐式表达，由实际求值位置与当前列模型判断失效，避免错误修改其他表的同名列。透视/图表当前按真实range绑定变换，不能据此宣称未建模的完整原生table-name自动扩展语义已经闭环。

<a id="sheet-18-table-column-shared-2026-11-29--草稿和剩余"></a>

### 草稿和剩余

新增[共享结构契约](../../packages/office-studio/tests/table-column-shared-structure.contract.test.js)7个声明，覆盖三处插入、普通移位边界保持、main/strict原生已删除ID保留与同名扩展排除、实际表头、带外内容/轴属性不变、条件与排序/隐藏缓存、全部公式所有者、转义/外部源（含[B]!Table前缀）、画布容量/Office边界与原子拒绝。均未运行；前端子任务的12个命令/权限/历史契约及3个浏览器声明单列，不重复计数。

本批只读语法、引用、来源、链接和diff检查的累计范围见[续接记录](WORKBENCH-CONTINUATION-2026-11-28.md)。仍需完整表格行操作、自动扩展/计算列、公开资源、原生按表名绑定和复杂引用/Office样本、大型Worker及真实权限/历史/IME/主题/文件往返验收。没有以静态检查代替功能验收。

---

<a id="sheet-18-table-rows-calculated-columns-2026-11-29"></a>

<a id="sheet-18-table-rows-calculated-columns-2026-11-29--sheet-18表格数据行操作与计算列"></a>

## SHEET-18：表格数据行操作与计算列

日期：2026-11-29。固定参考为 Univer v1.6.0，`eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**未验收**。续接[列插删](SHEET-18-table-structure.md#sheet-18-table-column-commands-2026-11-29)、[共享列结构](SHEET-18-table-structure.md#sheet-18-table-column-shared-2026-11-29)及[表格筛选/排序](SHEET-11-18-table-filters.md#sheet-11-18-table-filter-sort-2026-11-29)。本批仅记录真实落盘和未运行草稿，不把新入口计为完整SHEET-18完成。

<a id="sheet-18-table-rows-calculated-columns-2026-11-29--固定入口与行为核对"></a>

### 固定入口与行为核对

实现前核对以下固定文件，按入口、命令、模型和写出职责区分，不从按钮名称推断功能：

| 固定来源 | 已核事实和本地处理 |
| --- | --- |
| [UI schema][sheet-18-table-rows-calculated-columns-2026-11-29--schema] `menuSchema` | MAIN_AREA / LAYOUT 下，表格插入根order 5、删除根order 6；每组行order 1、列order 2。本地接入同两个稳定context根ID。 |
| [menu factory][sheet-18-table-rows-calculated-columns-2026-11-29--menu] `getSheetTableRowColOperationHidden$/getSheetTableHeaderOperationHidden$` | 单个选区完整位于表内才出现表格组；行项在选区包含表头时隐藏。本地在表内出现，标题/汇总行对应数据行操作禁用，查看/编辑能力分别判断；不挪用整个工作表的行命令。 |
| [行列命令][sheet-18-table-rows-calculated-columns-2026-11-29--commands] `SheetTableInsertRowAtCommand` | `sheet.command.table-insert-row-at`，`unitId/subUnitId/tableId/index/count?`；index是绝对工作表行，count默认1。扩大表末行，移动表列带内index及其下方的完整有内容尾部，最后填新计算列，与表范围和尾部共用一项历史。 |
| [行列命令][sheet-18-table-rows-calculated-columns-2026-11-29--commands] `SheetTableInsertRowCommand/SheetTableRemoveRowCommand` | `sheet.command.table-insert-row` / `sheet.command.table-remove-row` 从唯一当前选区取得index/count；删除收缩末行，并向上移动同列带下方内容。本地注册同ID及真实selection适配，另外提供显式remove-at与append本地API。 |
| [计算列工具][sheet-18-table-rows-calculated-columns-2026-11-29--calculated] `getCalculatedColumnFillMutation` | 每个配置列从当前首数据行复制相对A1引用；字符串、结构化列名、转义及外部前缀保留，隐式表引用绑定真实表。数组模式对每个data cell设置单格CSE，不能据此声称完整动态spill。 |
| [配置命令][sheet-18-table-rows-calculated-columns-2026-11-29--config] `SetSheetTableCommand` | `sheet.command.set-table-config` 的 `calculatedColumn:{columnId,formula,formulaIsArray?}`。稳定columnId；trim并补等号；单独配置，不能与结构编辑混用。空串停止未来自动填充且不改现有cell。 |
| [公开Facade][sheet-18-table-rows-calculated-columns-2026-11-29--facade] `FWorksheetTableMixin.setTableColumnFormula` | `(tableId,columnId,formula):boolean` 同步执行上述配置命令。本地补相同Worksheet方法，并提供FSheetTable便利API。 |
| [TableManager][sheet-18-table-rows-calculated-columns-2026-11-29--manager] 行操作与[表模型][sheet-18-table-rows-calculated-columns-2026-11-29--model] | 行操作只更新range，不把移动后的cell公式反写为column.formula；本地共享层保留目标表的首数据行模板，既有cell普通引用照常移动，未来append再按当前首数据行偏移。 |
| [行命令草稿][sheet-18-table-rows-calculated-columns-2026-11-29--upstream-tests]、[计算列草稿][sheet-18-table-rows-calculated-columns-2026-11-29--calculated-tests] | 插行失败不加undo；有内容尾部包括表外区域；相对/绝对引用、当前行结构化引用、转义、字符串和每格array元信息都有固定样本可复查。 |

本地入口分类：常规Ribbon根新增0；新增固定context根2，分别承载插入和删除；context叶项8，其中同组插入行/列的前后变体4、删除行/列2、追加1、设置1。最后两项与前后变体的补充方向是本地扩展，不冒称固定schema原有8项。已有表格列筛选面板的3个列动作不重计；在同一面板增加4个数据行动作和计算列应用/停止2个动作，数量、行号、公式和CSE勾选是输入控件。没有新增常驻、溢出或Pro Ribbon根。

<a id="sheet-18-table-rows-calculated-columns-2026-11-29--本地链路与差异"></a>

### 本地链路与差异

[行模型/计划](../../packages/office-studio/src/features/sheet-tables/sheet-table-rows.ts)复用 `planWorkbookCellShiftCommand(...,region,undefined,tableId)` 第10参数。第9参数仍为原列目标。插入/删除只移动表的列带，目标表startRow和所有column/native ID不变；标题、汇总、排序稳定字段和过滤规则仍属于原表。共享主线处理其余公式、名称、条件、验证、图表、透视、切片器、合并和资源，填充发生在数据验证与权限终检前，最终commit重算后统一刷新table过滤缓存。

直接插入允许真实数据区的 `[firstData,lastData+1]`；append位于汇总行之前。删除只允许数据行，能删除至仅剩标题/汇总；没有标题及汇总的表须留一行，因为当前有效矩形无法表示零个实体行。headerless表允许在首数据行插入。固定direct insert未按showHeader区别首行、可在旧end+1插入，本地按Office可观察的数据区/汇总语义增强并明确记录差异。当前画布容量不足时扩容，不改轴的行高、手动隐藏或冻结，不静默裁掉尾部内容；Office实际上限仍拒绝。

[注册命令](../../packages/office-studio/src/api/sheet-table-row-commands.ts)包含3个固定行ID、两个本地显式ID `sheet.command.table-remove-row-at` / `sheet.command.table-append-rows`；最初同文件注册的配置计算列切片现已集中到[完整配置命令](../../packages/office-studio/src/api/sheet-table-config-commands.ts)。未知字段、错误表、非整数/越界、删除标题/汇总、陈旧revision/history/user、BeforeCommand篡改、受保护尾部/依赖和STOP验证均有拒绝路径。部分合并需要Ant确认，取消不发布候选；确认沿用原目标/选区和版本，拆分及表格行变更合用一次历史。

计算列配置保留整表可查看要求，编辑权限只检查目标列的数据区。内部target helper的可选permissionRanges不改变原筛选/行列命令；候选检查对该单列元信息采用显式单列范围，全部实际cell和其他资源变化继续复核。混合的排序筛选面板继续要求其自身完整目标可编辑；公开计算列API可独立编辑未受保护的本列，不要求相邻列可编辑。

[计算列助手](../../packages/office-studio/src/features/sheet-tables/sheet-table-calculated-columns.ts)将隐式结构化引用绑定表，按首数据行偏移复制A1，排除标题与汇总，清旧缓存/富文本来源但保留样式及独立资源。只重写配置列；停止未来填充保留所有已有cell。每个填充cell记录精确 `metadata.tableCalculatedColumn` formula证明；CSE另记 `metadata.nativeFormula={type:'array',formula}`，普通填充清理旧标记。主线在结构引用改写时同步有效marker，普通值编辑时清理；Office读写由主线验证真实来源、写出每格单格array并在重开恢复，未经实际文件验收。本批不把单格CSE扩展成完整动态数组引擎。

此行操作批最初仅覆盖 `sheet.command.set-table-config` 的计算列切片；后续[完整配置与设置批](SHEET-18-table-themes.md#sheet-18-table-config-settings-2026-11-29)已将同ID集中到独立配置注册，覆盖固定八个顶层字段。窄计算列helper仍只处理其自身输入，公共配置命令允许与name/theme/filter/options/sortInfo组合，结构混合继续拒绝。各批真实验收仍后置。

[Facade](../../packages/office-studio/src/api/facade.ts)补固定Worksheet `setTableColumnFormula`，以及本地FSheetTable `insertRowsAt/removeRowsAt/appendRows/setColumnFormula`。行索引均绝对；所有路径走注册命令及同一历史，不从Facade直接改模型。

<a id="sheet-18-table-rows-calculated-columns-2026-11-29--ui与输入"></a>

### UI与输入

[行及计算列字段](../../packages/office-studio/src/components/spreadsheet/SheetTableRowFields.vue)置于既有[表格面板](../../packages/office-studio/src/components/spreadsheet/SheetDataPanel.vue)的Ant Form内；行号、数量用InputNumber，公式用Input.TextArea，CSE用Checkbox，全部操作用Button，拆分提示用Modal。相同文档revision、history generation、用户、字段ID、最终范围和规范化选区证明通过后才通知面板owner接受结构变化。公式配置后重新读模型，不维护第二份公式或撤销权威。

[context构建](../../packages/office-studio/src/components/spreadsheet/sheet-context-menu.ts)与[Canvas宿主](../../packages/office-studio/src/components/spreadsheet/SpreadsheetCanvas.vue)按唯一表内选区提供真实行、列、追加和设置命令，复用[Ant菜单](../../packages/office-studio/src/components/spreadsheet/SheetContextMenu.vue)。[动作owner](../../packages/office-studio/src/components/spreadsheet/use-sheet-table-row-actions.ts)及[确认框](../../packages/office-studio/src/components/spreadsheet/SheetTableRowDialog.vue)由[Workbench](../../packages/office-studio/src/components/ExcelWorkbench.vue)装配，拒绝切文档/表/用户/选区后的旧确认，真实提交后更新视图及焦点。RowFields沿用父Form的composition状态，输入法期间按钮和确认禁用。

所有新增可替换控件使用 `antdv-next`，沿用统一ConfigProvider和token；没有新增原生input、select、textarea、button、HTML表格或contenteditable。组件API依据本地[Antdv文档](../llm.md)的Form、Input、InputNumber、Modal章节及现有生产组件；前序Context7配额耗尽，本批没有安装额外UI库。主题、焦点和真实Windows IME仍待运行验收。

<a id="sheet-18-table-rows-calculated-columns-2026-11-29--草稿与静态检查"></a>

### 草稿与静态检查

新增[行及计算列契约](../../packages/office-studio/tests/sheet-table-rows.contract.test.js)21个声明：严格公共/本地参数、首部/内部/汇总前插入、同列带下方尾部、原轴属性、数据删除至空、无头、Office上限、合并确认、相对/绝对/结构化/外部引用、模板首行插删后append、CSE及普通替换/停止、一次历史、内部保存重开、selection命令、陈旧/篡改、跨表权限、STOP验证、单列权限及context入口契约。

既有[浏览器草稿](../../tests/browser/sheet-data-toolbar.spec.ts)追加4个声明：多行插入及尾部/撤销重做；计算列+CSE/汇总前追加/停止；部分合并取消/确认；固定context入口到同一命令。所有草稿均未运行，单元/浏览器草稿不构成Office、IME或性能证明。

本批只读检查15段脚本、6份Vue模板、476处本地引用、本专项18处本地链接和10条固定来源路径，语法及引用错误0；21条契约声明静态计数一致，新组件无原生可替换表单控件，涉及文件无行尾空白。未执行草稿、类型检查、前端构建、Rust/WASM、dev、浏览器、Office或性能；没有声称运行通过或性能达标。

<a id="sheet-18-table-rows-calculated-columns-2026-11-29--后续完整范围"></a>

### 后续完整范围

本批行/计算列链路仍须统一运行验收。完整表格配置/设计、自动扩展触发、输入/粘贴/Tab边界的扩表行为、复杂原生来源、全部数组行为、协作服务及大型Worker路径继续推进，不能由4个数据行动作、21条未运行声明或现有源模型推断完成SHEET-18。对大样本、原生Office独立重开、两个渲染后端、主题/焦点/IME和复杂对象组合保留未验收。

[sheet-18-table-rows-calculated-columns-2026-11-29--schema]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/menu/schema.ts
[sheet-18-table-rows-calculated-columns-2026-11-29--menu]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/menu/menu.ts
[sheet-18-table-rows-calculated-columns-2026-11-29--commands]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/commands/sheet-table-row-col.command.ts
[sheet-18-table-rows-calculated-columns-2026-11-29--calculated]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/utils/calculated-column.ts
[sheet-18-table-rows-calculated-columns-2026-11-29--config]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/commands/set-sheet-table.command.ts
[sheet-18-table-rows-calculated-columns-2026-11-29--facade]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/facade/f-worksheet.ts
[sheet-18-table-rows-calculated-columns-2026-11-29--manager]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table-manager.ts
[sheet-18-table-rows-calculated-columns-2026-11-29--model]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table.ts
[sheet-18-table-rows-calculated-columns-2026-11-29--upstream-tests]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/commands/__tests__/sheet-table-row-col.command.spec.ts
[sheet-18-table-rows-calculated-columns-2026-11-29--calculated-tests]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/utils/__tests__/calculated-column.spec.ts
