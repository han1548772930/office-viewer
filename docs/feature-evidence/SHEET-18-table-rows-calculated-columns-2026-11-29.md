# SHEET-18：表格数据行操作与计算列

日期：2026-11-29。固定参考为 Univer v1.6.0，`eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**未验收**。续接[列插删](SHEET-18-table-column-commands-2026-11-29.md)、[共享列结构](SHEET-18-table-column-shared-2026-11-29.md)及[表格筛选/排序](SHEET-11-18-table-filter-sort-2026-11-29.md)。本批仅记录真实落盘和未运行草稿，不把新入口计为完整SHEET-18完成。

## 固定入口与行为核对

实现前核对以下固定文件，按入口、命令、模型和写出职责区分，不从按钮名称推断功能：

| 固定来源 | 已核事实和本地处理 |
| --- | --- |
| [UI schema][schema] `menuSchema` | MAIN_AREA / LAYOUT 下，表格插入根order 5、删除根order 6；每组行order 1、列order 2。本地接入同两个稳定context根ID。 |
| [menu factory][menu] `getSheetTableRowColOperationHidden$/getSheetTableHeaderOperationHidden$` | 单个选区完整位于表内才出现表格组；行项在选区包含表头时隐藏。本地在表内出现，标题/汇总行对应数据行操作禁用，查看/编辑能力分别判断；不挪用整个工作表的行命令。 |
| [行列命令][commands] `SheetTableInsertRowAtCommand` | `sheet.command.table-insert-row-at`，`unitId/subUnitId/tableId/index/count?`；index是绝对工作表行，count默认1。扩大表末行，移动表列带内index及其下方的完整有内容尾部，最后填新计算列，与表范围和尾部共用一项历史。 |
| [行列命令][commands] `SheetTableInsertRowCommand/SheetTableRemoveRowCommand` | `sheet.command.table-insert-row` / `sheet.command.table-remove-row` 从唯一当前选区取得index/count；删除收缩末行，并向上移动同列带下方内容。本地注册同ID及真实selection适配，另外提供显式remove-at与append本地API。 |
| [计算列工具][calculated] `getCalculatedColumnFillMutation` | 每个配置列从当前首数据行复制相对A1引用；字符串、结构化列名、转义及外部前缀保留，隐式表引用绑定真实表。数组模式对每个data cell设置单格CSE，不能据此声称完整动态spill。 |
| [配置命令][config] `SetSheetTableCommand` | `sheet.command.set-table-config` 的 `calculatedColumn:{columnId,formula,formulaIsArray?}`。稳定columnId；trim并补等号；单独配置，不能与结构编辑混用。空串停止未来自动填充且不改现有cell。 |
| [公开Facade][facade] `FWorksheetTableMixin.setTableColumnFormula` | `(tableId,columnId,formula):boolean` 同步执行上述配置命令。本地补相同Worksheet方法，并提供FSheetTable便利API。 |
| [TableManager][manager] 行操作与[表模型][model] | 行操作只更新range，不把移动后的cell公式反写为column.formula；本地共享层保留目标表的首数据行模板，既有cell普通引用照常移动，未来append再按当前首数据行偏移。 |
| [行命令草稿][upstream-tests]、[计算列草稿][calculated-tests] | 插行失败不加undo；有内容尾部包括表外区域；相对/绝对引用、当前行结构化引用、转义、字符串和每格array元信息都有固定样本可复查。 |

本地入口分类：常规Ribbon根新增0；新增固定context根2，分别承载插入和删除；context叶项8，其中同组插入行/列的前后变体4、删除行/列2、追加1、设置1。最后两项与前后变体的补充方向是本地扩展，不冒称固定schema原有8项。已有表格列筛选面板的3个列动作不重计；在同一面板增加4个数据行动作和计算列应用/停止2个动作，数量、行号、公式和CSE勾选是输入控件。没有新增常驻、溢出或Pro Ribbon根。

## 本地链路与差异

[行模型/计划](../../packages/office-studio/src/features/sheet-tables/sheet-table-rows.ts)复用 `planWorkbookCellShiftCommand(...,region,undefined,tableId)` 第10参数。第9参数仍为原列目标。插入/删除只移动表的列带，目标表startRow和所有column/native ID不变；标题、汇总、排序稳定字段和过滤规则仍属于原表。共享主线处理其余公式、名称、条件、验证、图表、透视、切片器、合并和资源，填充发生在数据验证与权限终检前，最终commit重算后统一刷新table过滤缓存。

直接插入允许真实数据区的 `[firstData,lastData+1]`；append位于汇总行之前。删除只允许数据行，能删除至仅剩标题/汇总；没有标题及汇总的表须留一行，因为当前有效矩形无法表示零个实体行。headerless表允许在首数据行插入。固定direct insert未按showHeader区别首行、可在旧end+1插入，本地按Office可观察的数据区/汇总语义增强并明确记录差异。当前画布容量不足时扩容，不改轴的行高、手动隐藏或冻结，不静默裁掉尾部内容；Office实际上限仍拒绝。

[注册命令](../../packages/office-studio/src/api/sheet-table-row-commands.ts)包含3个固定行ID、两个本地显式ID `sheet.command.table-remove-row-at` / `sheet.command.table-append-rows`；最初同文件注册的配置计算列切片现已集中到[完整配置命令](../../packages/office-studio/src/api/sheet-table-config-commands.ts)。未知字段、错误表、非整数/越界、删除标题/汇总、陈旧revision/history/user、BeforeCommand篡改、受保护尾部/依赖和STOP验证均有拒绝路径。部分合并需要Ant确认，取消不发布候选；确认沿用原目标/选区和版本，拆分及表格行变更合用一次历史。

计算列配置保留整表可查看要求，编辑权限只检查目标列的数据区。内部target helper的可选permissionRanges不改变原筛选/行列命令；候选检查对该单列元信息采用显式单列范围，全部实际cell和其他资源变化继续复核。混合的排序筛选面板继续要求其自身完整目标可编辑；公开计算列API可独立编辑未受保护的本列，不要求相邻列可编辑。

[计算列助手](../../packages/office-studio/src/features/sheet-tables/sheet-table-calculated-columns.ts)将隐式结构化引用绑定表，按首数据行偏移复制A1，排除标题与汇总，清旧缓存/富文本来源但保留样式及独立资源。只重写配置列；停止未来填充保留所有已有cell。每个填充cell记录精确 `metadata.tableCalculatedColumn` formula证明；CSE另记 `metadata.nativeFormula={type:'array',formula}`，普通填充清理旧标记。主线在结构引用改写时同步有效marker，普通值编辑时清理；Office读写由主线验证真实来源、写出每格单格array并在重开恢复，未经实际文件验收。本批不把单格CSE扩展成完整动态数组引擎。

此行操作批最初仅覆盖 `sheet.command.set-table-config` 的计算列切片；后续[完整配置与设置批](SHEET-18-table-config-settings-2026-11-29.md)已将同ID集中到独立配置注册，覆盖固定八个顶层字段。窄计算列helper仍只处理其自身输入，公共配置命令允许与name/theme/filter/options/sortInfo组合，结构混合继续拒绝。各批真实验收仍后置。

[Facade](../../packages/office-studio/src/api/facade.ts)补固定Worksheet `setTableColumnFormula`，以及本地FSheetTable `insertRowsAt/removeRowsAt/appendRows/setColumnFormula`。行索引均绝对；所有路径走注册命令及同一历史，不从Facade直接改模型。

## UI与输入

[行及计算列字段](../../packages/office-studio/src/components/spreadsheet/SheetTableRowFields.vue)置于既有[表格面板](../../packages/office-studio/src/components/spreadsheet/SheetDataPanel.vue)的Ant Form内；行号、数量用InputNumber，公式用Input.TextArea，CSE用Checkbox，全部操作用Button，拆分提示用Modal。相同文档revision、history generation、用户、字段ID、最终范围和规范化选区证明通过后才通知面板owner接受结构变化。公式配置后重新读模型，不维护第二份公式或撤销权威。

[context构建](../../packages/office-studio/src/components/spreadsheet/sheet-context-menu.ts)与[Canvas宿主](../../packages/office-studio/src/components/spreadsheet/SpreadsheetCanvas.vue)按唯一表内选区提供真实行、列、追加和设置命令，复用[Ant菜单](../../packages/office-studio/src/components/spreadsheet/SheetContextMenu.vue)。[动作owner](../../packages/office-studio/src/components/spreadsheet/use-sheet-table-row-actions.ts)及[确认框](../../packages/office-studio/src/components/spreadsheet/SheetTableRowDialog.vue)由[Workbench](../../packages/office-studio/src/components/ExcelWorkbench.vue)装配，拒绝切文档/表/用户/选区后的旧确认，真实提交后更新视图及焦点。RowFields沿用父Form的composition状态，输入法期间按钮和确认禁用。

所有新增可替换控件使用 `antdv-next`，沿用统一ConfigProvider和token；没有新增原生input、select、textarea、button、HTML表格或contenteditable。组件API依据本地[Antdv文档](../llm.md)的Form、Input、InputNumber、Modal章节及现有生产组件；前序Context7配额耗尽，本批没有安装额外UI库。主题、焦点和真实Windows IME仍待运行验收。

## 草稿与静态检查

新增[行及计算列契约](../../packages/office-studio/tests/sheet-table-rows.contract.test.mjs)21个声明：严格公共/本地参数、首部/内部/汇总前插入、同列带下方尾部、原轴属性、数据删除至空、无头、Office上限、合并确认、相对/绝对/结构化/外部引用、模板首行插删后append、CSE及普通替换/停止、一次历史、内部保存重开、selection命令、陈旧/篡改、跨表权限、STOP验证、单列权限及context入口契约。

既有[浏览器草稿](../../tests/browser/sheet-data-toolbar.spec.ts)追加4个声明：多行插入及尾部/撤销重做；计算列+CSE/汇总前追加/停止；部分合并取消/确认；固定context入口到同一命令。所有草稿均未运行，单元/浏览器草稿不构成Office、IME或性能证明。

本批只读检查15段脚本、6份Vue模板、476处本地引用、本专项18处本地链接和10条固定来源路径，语法及引用错误0；21条契约声明静态计数一致，新组件无原生可替换表单控件，涉及文件无行尾空白。未执行草稿、类型检查、前端构建、Rust/WASM、dev、浏览器、Office或性能；没有声称运行通过或性能达标。

## 后续完整范围

本批行/计算列链路仍须统一运行验收。完整表格配置/设计、自动扩展触发、输入/粘贴/Tab边界的扩表行为、复杂原生来源、全部数组行为、协作服务及大型Worker路径继续推进，不能由4个数据行动作、21条未运行声明或现有源模型推断完成SHEET-18。对大样本、原生Office独立重开、两个渲染后端、主题/焦点/IME和复杂对象组合保留未验收。

[schema]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/menu/schema.ts
[menu]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/menu/menu.ts
[commands]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/commands/sheet-table-row-col.command.ts
[calculated]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/utils/calculated-column.ts
[config]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/commands/set-sheet-table.command.ts
[facade]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/facade/f-worksheet.ts
[manager]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table-manager.ts
[model]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table.ts
[upstream-tests]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/commands/__tests__/sheet-table-row-col.command.spec.ts
[calculated-tests]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/utils/__tests__/calculated-column.spec.ts
