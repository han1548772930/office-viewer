# Sheets 行列结构、公开尺寸与表格公式变换

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-03 / 18：轴复制的表格公式、隐藏汇总格与来源身份](#sheet-03-18-axis-copy-table-formulas-2026-11-29)
- [SHEET-03 公开行列尺寸、自动行高与隐藏导入](#sheet-03-public-axis-import)

<a id="sheet-03-18-axis-copy-table-formulas-2026-11-29"></a>

<a id="sheet-03-18-axis-copy-table-formulas-2026-11-29--sheet-03--18轴复制的表格公式隐藏汇总格与来源身份"></a>

## SHEET-03 / 18：轴复制的表格公式、隐藏汇总格与来源身份

日期：2026-11-29。固定 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**未验收。测试、类型检查、构建、Rust/WASM、dev、浏览器、Office 往返和性能测量均未运行。** 本批续接[隐藏汇总格共享来源](SHEET-18-table-totals.md#sheet-18-29-hidden-totals-source-2026-11-29)与[作者内容恢复](SHEET-18-table-totals.md#sheet-18-hidden-totals-author-content-2026-11-29)，不代表完整 SHEET-03、SHEET-18 或 Pro 工作台完成。

<a id="sheet-03-18-axis-copy-table-formulas-2026-11-29--固定来源与实现差异"></a>

### 固定来源与实现差异

| 来源 | 已核实的可观察合同 | 本批应用 |
| --- | --- | --- |
| [table ref-range controller](../../../univer/packages/sheets-table/src/controllers/sheet-table-ref-range.controller.ts) 的 `_initCommandListener` | `InsertRowMutation` / `InsertColMutation` 在插入位置位于表格起点之前时，将原表整个范围向后推移 | 复制引起的插入先更新原表几何，再计算复制偏移 |
| [formula clipboard controller](../../../univer/packages/sheets-formula-ui/src/controllers/formula-clipboard.controller.ts) 的 copy 分支 | 以源单元格到目标单元格的偏移调用 `moveFormulaRefOffset`，公式文本和 shared formula 均进入同一复制语义 | 列模板与隐藏汇总格补相对 A1 位移，绝对引用保留结构编辑后的含义 |
| [sheets-table controller](../../../univer/packages/sheets-table/src/controllers/sheets-table.controller.ts) 的 `CopySheetCommand` 拦截 | 复制表格创建新的表格身份，携带列、选项和筛选定义，并提供 undo | 本地轴复制已经创建新表/列，本批同步公式与有效计算列来源身份 |
| [table util](../../../univer/packages/sheets-table/src/util.ts) 的 `getExistingNamesSet` | 表名避让工作表名、已有表名和定义名称，大小写不敏感 | 新表名同时避让原工作簿的全局与局部定义名称，保留 255 UTF-16 上限 |

固定源码没有直接的 `sheet.command.copy-rows` / `copy-cols` 命令。本地既有轴复制是插入和复制的组合能力；本批依据上述合同补齐其资源链，不声称固定版提供了相同的直接入口。跨 Office 程序的实际交互与格式行为仍未验收。

<a id="sheet-03-18-axis-copy-table-formulas-2026-11-29--已落盘的功能链"></a>

### 已落盘的功能链

[轴资源变换](../../packages/office-studio/src/features/sheet-workbench/sheet-axis-structure-resources.ts)在原有结构引用改写之后、严格 totals source reconcile 之前，对本次新建的表格执行复制补偿：

1. 偏移取 `newTable.range - movedOriginalTable.range`。原表位于插入点后时，先发生的插入不会被重复计算。例如原表行 2–4 复制到行 0、复制宽度为 3，原表先变成行 5–7；复制偏移为 −5。相对 `C4` 经插入变成 `C7`，再经复制变成 `C2`；绝对 `$C$4` 经插入变成 `$C$7` 后不再平移。
2. `column.formula`、`totalsRowFormula`、隐藏格实际 formula 和 sparkline 来源使用相同的 A1 位移与表名映射。多个完整表格在同一次轴复制中共用同时映射，复用[复制词法 helper](../../packages/office-studio/src/features/formula/formula-table-copy.ts)，避免源/目标名称重合引发连锁重命名。
3. bare 表名按原工作簿和原公式所属工作表解析 defined-name 遮蔽；显式 structured 引用、空白、字符串、字段标题、函数和外部 workbook token 沿共享词法边界处理。
4. 新表范围内的真实 copied cells 在本文件仅重绑表名及仍拥有当前表达式的 `tableCalculatedColumn` 身份。它们的 A1 位移仍由已有外层 copies 循环执行一次；隐藏格与列模板在这里补同等位移。旧 marker 的 formula 不匹配时不赋予新身份。
5. 隐藏格的有效单格 CSE、日期与导入 formula marker 跟随受控表达式改写；保留原属性和同工作簿 alias owner。inline image 生成新复制身份；Typed/rich 内容、Named 样式定义和 stable-column source key 保持独立副本。虚拟坐标与 `columnFormula` 证明仍由既有 reconcile 最终更新，不向 worksheet.cells 插入 ghost。
6. 新表列从已经 deep clone 的列数组派生新 ID，修复复制后 `publicSource.meta/style` 与原表共享嵌套对象的问题。复制命名避让 sheet、table 和全部定义名称，追加后缀时截取合法 UTF-16 边界。
7. 条件格式与数据验证的既有复制 helper 已完成各自 A1 平移。本批只给本次新建规则 ID 补同一表名映射，保留旧规则；CF 复用全部公式/阈值入口，DV 保留 checkbox 标签和字面量列表，bare 名仍按原 owner 的作用域判断。

本批只有轴资源文件及其独立测试、证据文件发生修改。没有新增领域字段、公共命令参数、Worker/WASM DTO 或 UI 控件。这里使用现有主线程 TypeScript 的表达式/资源变换路径；不另建求值器，也不宣称同步大任务已优化。

<a id="sheet-03-18-axis-copy-table-formulas-2026-11-29--草稿与静态检查"></a>

### 草稿与静态检查

[独立契约草稿](../../packages/office-studio/tests/sheet-table-axis-copy.contract.test.js)首批冻结 **26 条声明**：行/列正反方向、插入后原表偏移、复制块内偏移、多表同时映射、局部/全局名称遮蔽、命名空间、外部/字符串/隐式语法、单格 CSE 与日期来源、builtin subtotal、typed/rich/Named、inline image 与 sparkline、filter/sort identity、未复制的其它 owner、普通 insert/move、部分复制/范围相交、stale 原子拒绝、Office 末行、嵌套列数据独立、旧计算列 marker、UTF-16 后缀以及 copied CF/DV 的表引用、作用域和字面量。随后越界批在同文件追加 14 条，原 26 条预期未修改，文件现 40 条；两批分开计数。

以上为待运行草稿，不是验收结果。首批冻结只读检查：2 个脚本语法解析、1 个草稿的 `node --check`、23 个相对引用、9 个本地链接（含 4 个固定源码路径）、26 条声明计数与 diff 检查均未发现错误。越界批检查另记；两批真实测试运行数均为 0。

<a id="sheet-03-18-axis-copy-table-formulas-2026-11-29--继续核对与未验收项"></a>

### 继续核对与未验收项

本批不扩展真正多格/未解析数组，不把未知原生表达式转换成可编辑单格。完整 Excel/LibreOffice 往返、复杂外部/3D 表引用、图表与透视结果联动、跨日期系统、全部保护与历史事件、长路径复制和大表内存/性能仍需统一验证。未复制资源继续沿原有结构变换分支；轴资源的已有其它边界继续单独核对，不用本批草稿替代整条结构编辑能力的验收。

首批只读审阅发现既有边界：`singleResourceRange` 依赖的轴范围变换会在 Office 上限裁剪范围，`tableForEdit` 对没有剩余范围的表直接返回空数组；外层移位准入只检查真实 cells。靠近末行/末列且没有尾部实际 cells 的稀疏表可能因此缩小或丢失 table metadata。下述越界续补已落修复代码，行为仍未验收。

<a id="sheet-03-18-axis-copy-table-formulas-2026-11-29--越界续补真实表格范围保原拒绝"></a>

### 越界续补：真实表格范围保原拒绝

固定来源另核对了 [InsertRowCommand / InsertRowByRangeCommand](../../../univer/packages/sheets/src/commands/commands/insert-row-col.command.ts)、[MoveRangeCommand](../../../univer/packages/sheets/src/commands/commands/move-range.command.ts)和 [SheetTableMoveController](../../../univer/packages/sheets-table/src/controllers/sheet-table-move.controller.ts)：前置 veto 使命令提前返回，anchor / target bounds 校验在入口或拦截器完成，成功后才登记 undo/redo。固定 [insert mutation](../../../univer/packages/sheets/src/commands/mutations/insert-row-col.mutation.ts)会增长 worksheet 行列总数；本项目 Office 硬上限来自既有领域/写出合同，不把这个硬上限归因于固定 mutation。

本轮只在 `tableForEdit`、范围进入通用裁剪前增加准入。`insert` 使用自身插入点，`copy` 使用 destination 对应的插入点；只有原表 end 受到插入影响且 `end + count >= axisMaximum` 时抛 `TABLE_AXIS_LIMIT`。表格没有尾部实际单元格时仍保留相同准入，不能删除表格、缩小列带或丢弃 public/meta、原生 XML 和样式来容纳操作。直接调用共享 table 变换 helper 时，越界的新复制表也拒绝。

该检查针对真实 table 范围，不以 worksheet 逻辑总数已经等于 Office 上限为由禁止全部插入。真实表格恰好被推到最后一行/列、或在表格之后插入仍有空间的轴，可沿原路径执行。拒绝发生在 detached plan 中；公开命令未到 commit、内容事件或选区发布步骤，整组编辑无法留下先前已经规划的部分变化。没有改动轴 command 或 shared cell-shift 文件，也没有新增公共参数或协议。

隐藏 footer 的 virtual row 继续由最终 source reconcile 检查：hidden table endRow 为 `1048574` 时，virtual row `1048575` 可表示；普通轴插入若最终需要 virtual row `1048576`，仍明确拒绝。列插入可以使真实 table 到达 XFD，因为 footer 虚拟位置只增加行。owned 汇总行 hide/show 的 row target 走既有 `transformTargetSheetTableRows` 和 finalizer，允许短暂的越界 virtual point，在最终发布前恢复/消耗来源；本轮没有提前归一该中间态。

本批追加 **14 条声明**，覆盖：无尾部 cells 的稀疏末行；末列部分裁剪；整表消失；空轴复制前插/内部插入；完整表复制前插；合法到达最后一行/列；合法后插/复制；多 edit 原子拒绝；直接 shared helper 的新表越界；virtual footer 最后一行；physical 合法而 virtual 越界；hidden table 达到 XFD；合法末行 hide/show finalizer 及不同行带的侧边表；API 拒绝/前置取消后的模型身份、来源、revision、savepoint、undo/redo、选区及内容事件。所有声明待统一验证执行。

越界批最终只读检查：2 个脚本语法解析、1 个草稿 `node --check`、26 个相对引用、13 个本地链接（含 8 个固定源码路径）、26 + 14 = 40 条声明及 diff 均未发现错误。首批 26 条预期保持原样；本批新增 14 条均未运行。浏览器、类型、前端/Rust/WASM 构建、Office 文件往返、性能与完整 Pro 工作台验收继续后置。

---

<a id="sheet-03-public-axis-import"></a>

<a id="sheet-03-public-axis-import--sheet-03-公开行列尺寸自动行高与隐藏导入"></a>

## SHEET-03 公开行列尺寸、自动行高与隐藏导入

记录日期：2026-11-25。固定参考根 `E:\rust_test\univer`，v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。状态：**前端已补代码，未验收**。接续[轴命令与内容历史](COMMON-03-input-selection-axis-history.md#3-行列命令与-ui)、[默认样式](SHEET-04-formatting.md#sheet-04-default-style-inheritance)和[公开样式读回](SHEET-04-formatting.md#sheet-04-public-style-readback)。按用户安排，测试、类型、构建、浏览器/dev、Rust/WASM、服务与性能检查均未执行。

本批没有增加常规 Ribbon、插件、溢出或上下文根入口；已有行列命令和输入桥消费新导入的真实状态。API 字段、用例数量与入口数量分开，不作为已完成功能总数。

<a id="sheet-03-public-axis-import--固定来源与字段契约"></a>

### 固定来源与字段契约

下列路径相对固定参考根。

| 来源 | 已核实契约 |
| --- | --- |
| `packages/core/src/sheets/typedef.ts`：`IWorksheetData/IRowData/IColumnData` | `rowData` 的 `h/ah/ia/hd/s`、`columnData` 的 `w/hd/s`；尺寸是像素，状态使用 `BooleanNumber`，custom 等来源字段需保留。 |
| `packages/core/src/sheets/row-manager.ts`：`getRowHeight/isRowVisible` | ia 未指定或为 true 且 ah 是有效正尺寸时取 ah，否则取 h/默认行高；隐藏状态独立于保存的高度。 |
| `packages/core/src/sheets/column-manager.ts`：`getColumnWidth/isColumnVisible` | 列宽取 w/默认宽度；hd 明确隐藏，原宽度仍保留。 |
| `packages/core/src/sheets/sheet-dimensions.ts` | 有效尺寸、零值与默认尺寸校验的参考。 |
| `packages/sheets/src/facade/f-worksheet.ts`：行列尺寸/显隐/结构方法 | 公开尺寸 getter 与共享行列命令；结构修改连同关联模型进入内容历史。 |

本地严格拒绝非法字段；固定版部分结构输入会删除非法尺寸后继续。本地允许固定 0/1 和已有布尔状态，默认尺寸必须为正数。零尺寸仍可保存，并由现有可见性/几何路径跳过，与手动隐藏原因分开。默认行列尺寸保留本项目既有回退，与固定版缺省值的完整对照尚未验收。

<a id="sheet-03-public-axis-import--实际接线与权威数据"></a>

### 实际接线与权威数据

- [sheet-public-axis.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-public-axis.ts) 的 `normalizeSheetPublicAxisData()` 将 h/w 映入 `rowHeights/columnWidths`，ah 映入 `rowAutoHeights`，ia 映入 `rowAutoHeightSpans`，hd 映入对应隐藏 spans，s 进入行列默认样式来源。
- ia=0 使用 h；ia=1 使用有效正 ah，没有时保存 h fallback；ia 缺省且存在有效正 ah 时启用自动，否则只有 h 的行沿本地手动尺寸语义。ia 缺省时后续自动重新计算与固定版全部组合仍需核验。
- `applySheetPublicAxisInput()` 先准备全部字段、默认尺寸和本地点/spans 覆盖，再一次应用。非法输入不会发布部分尺寸；helper 本身也在赋值前完成校验。显式本地尺寸/状态优先于公开输入；不为轴数据生成空白单元格。
- [model-utils.ts](../../packages/office-studio/src/api/model-utils.ts) 的公开工作表导入已接入 helper，修复原先仅保存 s/raw、遗漏 h/w/hd 和部分本地尺寸字段的路径。
- 原公开对象脱离调用方后保存在 `metadata.publicAxisData.rowData/columnData`，保留 custom、显式 0 与未知扩展。它是来源存档；后续真实尺寸、隐藏和样式编辑以领域字段为权威。
- [sheet-axis-structure-command.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-axis-structure-command.ts) 的结构 planner 调用 `transformSheetPublicAxisSources()`，插入/删除/移动/复制同步来源坐标，复制深克隆扩展。现有结构事务负责实际尺寸、模式、样式和资源变换。
- 本地 kind=workbook 快照重开使用已保存的当前领域尺寸，避免把旧 raw h/w 重放到已编辑模型。View adapter、Facade、Canvas 尺寸索引、导航和输入桥沿同一模型读取，内容撤销重做仍按文档隔离。

这是 Sheets 导入/领域适配，没有增加第二套轴引擎或 Office 解析入口。小型字段归一化当前在 TypeScript；大范围结构、自动度量和布局按[Worker/WASM 契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)续作。本批不改控制 DTO、transferable、WASM lease 或内存生命周期，也没有性能达标结论。

<a id="sheet-03-public-axis-import--草稿与-ui-边界"></a>

### 草稿与 UI 边界

| 文件 | 静态数量 | 计划覆盖 |
| --- | --- | --- |
| [sheet-public-axis.contract.test.js](../../packages/office-studio/tests/sheet-public-axis.contract.test.js) | 14（11 纯契约 + 3 Facade） | 手动/自动/fallback/默认、隐藏与零尺寸、来源隔离、span 合并、本地覆盖、非法输入原子拒绝、结构来源坐标、view/快照重开、命令历史和保护。 |
| [sheet-public-axis.browser.test.js](../../packages/office-studio/tests/sheet-public-axis.browser.test.js) | 3 | 实际 Canvas 输入边界/字体、导航跳过隐藏/零宽、尺寸历史/重开/明暗主题/输入提交。 |

合计 **17 个用例草稿，全部未运行**。复用[默认样式 fixture](../../packages/office-studio/tests/fixtures/sheet-default-style.html)；没有启动 Vite 或浏览器。Facade undo 草稿比较真实 sheets 内容，保存状态标记与轴内容分别处理。

本批没有新增可替换 UI。已有单元格、公式栏和 Ribbon/尺寸控件继续使用 `antdv-next`、Form 与统一 ConfigProvider；主题、焦点恢复、真实输入法和两种 Canvas 后端均待统一验证，不能以静态接线证明交互验收。

<a id="sheet-03-public-axis-import--剩余范围"></a>

### 剩余范围

- 全部自动行高计算及 ia 缺省/显式 true/手动 fallback 的后续编辑组合、字体度量和复杂脚本仍未验收。
- 全套固定工作簿 snapshot DTO、轴来源当前值读回和目录编辑 API 仍需补齐；raw 存档保真不等于所有未知属性已生效。
- XLSX 原生单位与行列样式/主题的真实解析写出、Office 独立重开仍待开发或验证；内部 JSON 不替代文件往返。
- 全资源/复杂公式结构变换、权限组合、超大范围 Worker/Rust/WASM、取消、首屏/滚动/编辑/缩放、传输/峰值内存及可复现前后基准仍未验收。

持久内容、作者状态和来源存档需求登记在[后端需求](../BACKEND_REQUIREMENTS.md)；后端按用户顺序暂缓。全部 Sheets、Docs 及 Pro 范围保持。
