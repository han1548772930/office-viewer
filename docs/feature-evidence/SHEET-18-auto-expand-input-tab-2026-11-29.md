# SHEET-18：输入、粘贴与Tab的自动扩表

日期：2026-11-29。固定参考 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**未验收**。续接[完整配置](SHEET-18-table-config-settings-2026-11-29.md)、[数据行与计算列](SHEET-18-table-rows-calculated-columns-2026-11-29.md)和[表格筛选排序](SHEET-11-18-table-filter-sort-2026-11-29.md)，配套[共享事务与Office依赖专项](SHEET-18-29-auto-expand-shared-theme-dependencies-2026-11-29.md)。本批不新增Ribbon按钮或第二套内容历史，不以自动扩展代替完整表格设计/Office往返。

## 固定源码与Office行为证据

先核对固定插件、控制器和实际输入/粘贴/快捷键路径；固定版这些文件没有普通输入、粘贴或末格Tab的表格自动增长挂接，不能宣称是复刻一个不存在的固定hook：

| 来源 | 已核实职责 |
| --- | --- |
| [sheets-table/plugin.ts][plugin]、[UI plugin.ts][ui-plugin] | 注册TableManager、范围/引用/公式控制器、显式表格命令和UI选择/控件；未注册自动扩展输入/剪贴板/Tab控制器。 |
| [SheetTableRefRangeController][ref-range] `_initCommandInterceptor` | 只拦截InsertRow/InsertCol/RemoveRow/RemoveCol，生成表元数据及计算列mutation；对应前批已完成的真实物理行列插删，不是相邻输入自动扩展。 |
| [SheetTableRangeController][range-controller] | tableAdd/tableRangeChanged/tableDelete同步exclusive范围。 |
| [SheetTableSelectionController][selection-controller] | 只拦截SelectAll的表正文→整表选择；没有Tab append。 |
| [SetRangeValuesCommand][set-values] | 原cell mutation、interceptor和autoheight共同加入一次undo；它提供扩展事务的架构参考，但表插件没有上述自动扩表拦截。 |
| [ClipboardController][clipboard] | 默认/纯文本/格式等paste hooks产生原cell及资源mutation；表插件没有额外扩表hook。 |
| [MoveSelectionEnterAndTabCommand][move-selection]、[Tab shortcut][shortcut] | 固定 `sheet.command.move-selection-enter-tab` 的方向、选区内部移动和Tab起点记忆；单格分支findNextRange，不直接增加表数据行。 |

普通输入和粘贴扩表采用Microsoft公开行为独立实现：[Resize a table by adding or removing rows and columns](https://support.microsoft.com/en-us/excel/resize-a-table-by-adding-or-removing-rows-and-columns-in-excel)说明紧邻下方/右侧输入与粘贴；下方粘贴从表的左边界开始，列数不足或相等可增长行，超宽内容需显式Resize，本批不自动吞入那些额外列。范围上方、左方、斜下方及隔一行/列的内容没有相邻触发。

计算列依[Microsoft Excel for the web说明](https://support.microsoft.com/en-us/excel/use-calculated-columns-in-a-table-in-excel-for-the-web)：空表列输入公式可建立整列模板；已有其它数据时不创建计算列。新增行继续使用明确配置的计算列，不能用每一行中任意看似公式的值反推权威模板。表头是文字来源，参考[结构化引用说明](https://support.microsoft.com/en-us/excel/using-structured-references-with-excel-tables)；新表头含公式时的Office最终转换效果未实测，本地明确拒绝自动扩展，保留原草稿/原数据，继续允许用户显式处理标题与Resize，不静默扔掉公式。

Tab末格扩行依据[Microsoft Moderator对Excel表格行为的说明](https://learn.microsoft.com/en-us/answers/questions/4378438/fill-down-in-excel-tables-strange-behaviour)及[Ohio实际Excel表格工作簿说明第8页](https://dam.assets.ohio.gov/image/upload/epa.ohio.gov/Portals/34/document/general/Workbook_instructions.pdf)：无汇总时在末行末格Tab新增行，有汇总时在最后数据行末格Tab于汇总前插入。此行为区别于固定版当前通用移动命令；未以Word/PowerPoint表格文档替代Excel证据。物理行移动复用前批明确的表格append计划，与[Excel ListRows.Add](https://learn.microsoft.com/en-us/office/vba/api/excel.listrows.add)的插入/占用空行选项分开；本地末格Tab当前采用既有表格列带插入、尾部随之移动，尚未实测Office是否在空白紧邻行采用不移动后方尾部的路径。

入口分类计数：新增常驻Ribbon、扩展Ribbon、溢出、上下文菜单根均为0；接入真实普通单格输入、内容粘贴、前向Tab、反向Shift+Tab四类编辑意图。Tab末格append不是新的用户菜单项；合并拆分确认复用既有Ant组件。数量不能作为功能验收证明。

## 本地模型和共享事务

[自动扩表feature](../../packages/office-studio/src/features/sheet-tables/sheet-table-auto-expand.ts)导出：

- `applySheetTableWriteExpansion(candidate, original, {sheetId,source:'input'|'paste',ranges,writtenCells?})`，仅修改独立候选，返回tableIds/addedRanges/calculatedRanges，不执行命令或历史。
- `planSheetTableTabNavigation(workbook,sheetId,selection,{shift?})`，返回tableId/nextCell及可选append:{index,count:1}；不执行物理插行。nextCell统一row/column坐标。

普通input仅单格有实际内容才触发；零和false均属于内容，空文本/空值不触发。表无totals时，直接下方且列在表宽内增长一行；有totals的表下方输入保留独立内容。右侧输入只在原表高内增长一列，有totals仍可新增列。下方paste只接受左对齐且不超宽；右侧paste要求起始列紧邻原右边界且全部行位于原表高内。剪切、清除、纯格式/列宽及程序化setValue/setValues不被泛化为编辑器自动扩表；显式setInputText/API编辑路径保留相同真实行为。caller必须给出实际内容写入意图，不能从整个workbook diff猜触发。

所有writtenCells在生成标题或计算列前冻结，含显式paste空格。没有逐点列表时使用完整矩形原写入范围，不回填paste中用户明确清空的计算列。新行的计算列只写未写且没有已有内容/公式/图片/链接/sparkline的格；内容原样保留。[唯一计算列填充算法](../../packages/office-studio/src/features/sheet-tables/sheet-table-calculated-columns.ts)新增可选shouldFill末参，旧调用默认全部填充，公式相对偏移、稳定列ID和CSE marker不维护两份实现。新增正右空列的普通公式输入锚定首数据行、填其它空白行，实际输入cell仍是作者输入。

新增列复用已实现的配置范围/新stable/native ID和标题合同；按当前真实caption唯一化并保留样式/一致富文本。未选中旧表外标题若会被唯一化、类型转换或重建而丢已有内容则原子拒绝；新标题formula也明确拒绝。其它table/pivot/merge重叠、Office边界和无效DTO沿配置验证拒绝；原table形状已被其它结构操作改变时不二次猜测扩展。扩表不移动原cells，切片器、filter缓存和结构化依赖由共享同一事务协调。

主线[输入事务](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-input-transaction.ts)在单格解释后生成完整候选，把实际写入、元数据增长、计算列及Tab物理append合并，全部最终权限/STOP验证完成后才发布。[输入注册](../../packages/office-studio/src/api/sheet-cell-input-commands.ts)冻结原model/revision/history/user/params/导航selection，WeakMap guard进入准备和最终commit；一次历史同时保存输入、表结构/资源及before/after selection。无内容的表内Tab只改选区，不追加content history。末格Tab需要实际追加时即使原input未变也提交一次完整append历史。

主线[粘贴planner](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard.ts)在真实paste内容进入候选后、最终权限与验证前调用feature，冻结精确离散geometry和空值，更新保存的sheet/resources后一次提交。[粘贴注册](../../packages/office-studio/src/api/sheet-clipboard-commands.ts)保留optional-paste原始完整实际改动sheet/resources，避免修改粘贴模式时遗留上次扩表。真实XLSX表定义/列/计算公式及样式沿前批Rust链；本批没有新增私有Office协议或商业SDK。

## UI、导航与确认

[Workbench](../../packages/office-studio/src/components/ExcelWorkbench.vue)在Canvas和公式栏共用的finishEdit中传navigation:'tab'|'shift-tab'，不先提交原cell再调用append。无编辑的表内单格Tab也经同一commit-cell-input，带当前原文和mode:'edit'的源session，避免把仅导航视为富文本/图片overwrite。非单格、多选、表外及Shift+Tab越过首数据格继续用既有移动命令。

表内导航按row-major，使用现有稀疏可见轴，跳过手动隐藏、零尺寸、outline、worksheet filter和各table filter；header/totals不作为数据格。最后可见数据格向前耗尽请求物理lastData+1追加，汇总行保留。共享resolveSheetCellInputNavigationSelection在实际重算与过滤后的模型归一，result仅在发布后的当前selection仍匹配时返回selection:{row,column}；observer改选区后不把它拉回。UI已识别表内Tab但结果不回selection时不再额外执行MOVE。

[输入确认owner](../../packages/office-studio/src/components/spreadsheet/use-sheet-table-input-confirmation.ts)保留原input/session/trace/inline format/navigation、model/revision/history/user/selection和draft签名。部分跨带merge抛既有行确认错误后，[Ant表格确认框](../../packages/office-studio/src/components/spreadsheet/SheetTableRowDialog.vue)显示“拆分合并并继续输入”；确认将dismantleMerges:true重试同一输入命令，取消没有cell/append/历史发布，等弹窗关闭后按原owner恢复编辑焦点。pending阻断Canvas blur自动调用普通finishEdit，避免确认前另交一次原输入。内容、选区、用户或draft变化后旧确认拒绝。

无Studio的standalone宿主同样调用共享完整输入事务，整份candidate转换view及现有一次本地change/history emit，不另跑append。导航使用同一共享resolver；确认owner使用view身份、本地content generation、selection/draft签名，保留相同取消/确认语义。standalone没有建立第二套公式或Undo服务，仍由原宿主消费change快照。

新增可替换UI继续使用antdv-next；没有新原生表单控件，Canvas绘制/命中/原有Ant输入桥不替换为HTML table/contenteditable。主题、真实IME、两个渲染后端和焦点恢复未做浏览器运行证明。

## 草稿、静态状态与剩余

[27条契约草稿](../../packages/office-studio/tests/sheet-table-auto-expand.contract.test.mjs)包含相邻/反例/边界、保原有内容和stable/native ID、空列公式模板、精确paste空格、多行/多列paste、header富文本和拒绝损失、table/pivot/merge、纯候选DTO、shouldFill默认兼容、可见轴Tab/ShiftTab、末格append、一次input/paste/Tab历史及保存重开、普通scalarAPI不扩表、权限/STOP、部分merge原子准备、BeforeCommand/observer，以及Studio和standalone确认取消/陈旧owner。

[浏览器草稿](../../tests/browser/sheet-data-toolbar.spec.ts)追加6条：下方真实输入/计算列/一次undo；右侧公式新列；原生paste显式空值；末格编辑+Tab移动totals/tail/undo selection；未修改Tab/ShiftTab无内容历史；Ant拆分取消保draft和确认一次提交。草稿未运行，不能作为独立Office应用往返或IME验收。

本批只读检查7段脚本、2份Vue模板、190处相对引用、15条本地文档链接和9个固定来源路径，语法/引用错误0、行尾空白0；27条契约和6条新增浏览器声明静态计数一致，node --check和diff空白检查通过。新增Ant确认框无原生可替换表单控件。没有执行测试、类型检查、前端构建、Rust/WASM、dev、浏览器、Office或性能基准。没有声称同步扩表、候选克隆或稀疏轴路径已优化/达标；大型粘贴和计算列仍须统一Worker/WASM与内存基准验收。

剩余完整SHEET-18包括表格设计全部入口、convert-to-range独立语义、复杂原生样式/关系依赖、未知表头公式结果、Office空白紧邻行Tab的尾部移动策略、自动计算列已有列改写与异常覆盖、协作历史权限、全部Office样本和大样本验收。本批能力与已补配置/行列/筛选统一保持未验收，不缩减全部Pro目标。

[plugin]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/plugin.ts
[ui-plugin]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/plugin.ts
[ref-range]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/controllers/sheet-table-ref-range.controller.ts
[range-controller]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/controllers/sheet-table-range.controller.ts
[selection-controller]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/controllers/sheet-table-selection.controller.ts
[set-values]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/commands/set-range-values.command.ts
[clipboard]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/controllers/clipboard/clipboard.controller.ts
[move-selection]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/commands/commands/set-selection.command.ts
[shortcut]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/controllers/shortcuts/selection.shortcut.ts
