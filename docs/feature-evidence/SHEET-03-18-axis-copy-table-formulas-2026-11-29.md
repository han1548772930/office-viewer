# SHEET-03 / 18：轴复制的表格公式、隐藏汇总格与来源身份

日期：2026-11-29。固定 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**未验收。测试、类型检查、构建、Rust/WASM、dev、浏览器、Office 往返和性能测量均未运行。** 本批续接[隐藏汇总格共享来源](SHEET-18-29-hidden-totals-source-2026-11-29.md)与[作者内容恢复](SHEET-18-hidden-totals-author-content-2026-11-29.md)，不代表完整 SHEET-03、SHEET-18 或 Pro 工作台完成。

## 固定来源与实现差异

| 来源 | 已核实的可观察合同 | 本批应用 |
| --- | --- | --- |
| [table ref-range controller](../../../univer/packages/sheets-table/src/controllers/sheet-table-ref-range.controller.ts) 的 `_initCommandListener` | `InsertRowMutation` / `InsertColMutation` 在插入位置位于表格起点之前时，将原表整个范围向后推移 | 复制引起的插入先更新原表几何，再计算复制偏移 |
| [formula clipboard controller](../../../univer/packages/sheets-formula-ui/src/controllers/formula-clipboard.controller.ts) 的 copy 分支 | 以源单元格到目标单元格的偏移调用 `moveFormulaRefOffset`，公式文本和 shared formula 均进入同一复制语义 | 列模板与隐藏汇总格补相对 A1 位移，绝对引用保留结构编辑后的含义 |
| [sheets-table controller](../../../univer/packages/sheets-table/src/controllers/sheets-table.controller.ts) 的 `CopySheetCommand` 拦截 | 复制表格创建新的表格身份，携带列、选项和筛选定义，并提供 undo | 本地轴复制已经创建新表/列，本批同步公式与有效计算列来源身份 |
| [table util](../../../univer/packages/sheets-table/src/util.ts) 的 `getExistingNamesSet` | 表名避让工作表名、已有表名和定义名称，大小写不敏感 | 新表名同时避让原工作簿的全局与局部定义名称，保留 255 UTF-16 上限 |

固定源码没有直接的 `sheet.command.copy-rows` / `copy-cols` 命令。本地既有轴复制是插入和复制的组合能力；本批依据上述合同补齐其资源链，不声称固定版提供了相同的直接入口。跨 Office 程序的实际交互与格式行为仍未验收。

## 已落盘的功能链

[轴资源变换](../../packages/office-studio/src/features/sheet-workbench/sheet-axis-structure-resources.ts)在原有结构引用改写之后、严格 totals source reconcile 之前，对本次新建的表格执行复制补偿：

1. 偏移取 `newTable.range - movedOriginalTable.range`。原表位于插入点后时，先发生的插入不会被重复计算。例如原表行 2–4 复制到行 0、复制宽度为 3，原表先变成行 5–7；复制偏移为 −5。相对 `C4` 经插入变成 `C7`，再经复制变成 `C2`；绝对 `$C$4` 经插入变成 `$C$7` 后不再平移。
2. `column.formula`、`totalsRowFormula`、隐藏格实际 formula 和 sparkline 来源使用相同的 A1 位移与表名映射。多个完整表格在同一次轴复制中共用同时映射，复用[复制词法 helper](../../packages/office-studio/src/features/formula/formula-table-copy.ts)，避免源/目标名称重合引发连锁重命名。
3. bare 表名按原工作簿和原公式所属工作表解析 defined-name 遮蔽；显式 structured 引用、空白、字符串、字段标题、函数和外部 workbook token 沿共享词法边界处理。
4. 新表范围内的真实 copied cells 在本文件仅重绑表名及仍拥有当前表达式的 `tableCalculatedColumn` 身份。它们的 A1 位移仍由已有外层 copies 循环执行一次；隐藏格与列模板在这里补同等位移。旧 marker 的 formula 不匹配时不赋予新身份。
5. 隐藏格的有效单格 CSE、日期与导入 formula marker 跟随受控表达式改写；保留原属性和同工作簿 alias owner。inline image 生成新复制身份；Typed/rich 内容、Named 样式定义和 stable-column source key 保持独立副本。虚拟坐标与 `columnFormula` 证明仍由既有 reconcile 最终更新，不向 worksheet.cells 插入 ghost。
6. 新表列从已经 deep clone 的列数组派生新 ID，修复复制后 `publicSource.meta/style` 与原表共享嵌套对象的问题。复制命名避让 sheet、table 和全部定义名称，追加后缀时截取合法 UTF-16 边界。
7. 条件格式与数据验证的既有复制 helper 已完成各自 A1 平移。本批只给本次新建规则 ID 补同一表名映射，保留旧规则；CF 复用全部公式/阈值入口，DV 保留 checkbox 标签和字面量列表，bare 名仍按原 owner 的作用域判断。

本批只有轴资源文件及其独立测试、证据文件发生修改。没有新增领域字段、公共命令参数、Worker/WASM DTO 或 UI 控件。这里使用现有主线程 TypeScript 的表达式/资源变换路径；不另建求值器，也不宣称同步大任务已优化。

## 草稿与静态检查

[独立契约草稿](../../packages/office-studio/tests/sheet-table-axis-copy.contract.test.mjs)首批冻结 **26 条声明**：行/列正反方向、插入后原表偏移、复制块内偏移、多表同时映射、局部/全局名称遮蔽、命名空间、外部/字符串/隐式语法、单格 CSE 与日期来源、builtin subtotal、typed/rich/Named、inline image 与 sparkline、filter/sort identity、未复制的其它 owner、普通 insert/move、部分复制/范围相交、stale 原子拒绝、Office 末行、嵌套列数据独立、旧计算列 marker、UTF-16 后缀以及 copied CF/DV 的表引用、作用域和字面量。随后越界批在同文件追加 14 条，原 26 条预期未修改，文件现 40 条；两批分开计数。

以上为待运行草稿，不是验收结果。首批冻结只读检查：2 个脚本语法解析、1 个草稿的 `node --check`、23 个相对引用、9 个本地链接（含 4 个固定源码路径）、26 条声明计数与 diff 检查均未发现错误。越界批检查另记；两批真实测试运行数均为 0。

## 继续核对与未验收项

本批不扩展真正多格/未解析数组，不把未知原生表达式转换成可编辑单格。完整 Excel/LibreOffice 往返、复杂外部/3D 表引用、图表与透视结果联动、跨日期系统、全部保护与历史事件、长路径复制和大表内存/性能仍需统一验证。未复制资源继续沿原有结构变换分支；轴资源的已有其它边界继续单独核对，不用本批草稿替代整条结构编辑能力的验收。

首批只读审阅发现既有边界：`singleResourceRange` 依赖的轴范围变换会在 Office 上限裁剪范围，`tableForEdit` 对没有剩余范围的表直接返回空数组；外层移位准入只检查真实 cells。靠近末行/末列且没有尾部实际 cells 的稀疏表可能因此缩小或丢失 table metadata。下述越界续补已落修复代码，行为仍未验收。

## 越界续补：真实表格范围保原拒绝

固定来源另核对了 [InsertRowCommand / InsertRowByRangeCommand](../../../univer/packages/sheets/src/commands/commands/insert-row-col.command.ts)、[MoveRangeCommand](../../../univer/packages/sheets/src/commands/commands/move-range.command.ts)和 [SheetTableMoveController](../../../univer/packages/sheets-table/src/controllers/sheet-table-move.controller.ts)：前置 veto 使命令提前返回，anchor / target bounds 校验在入口或拦截器完成，成功后才登记 undo/redo。固定 [insert mutation](../../../univer/packages/sheets/src/commands/mutations/insert-row-col.mutation.ts)会增长 worksheet 行列总数；本项目 Office 硬上限来自既有领域/写出合同，不把这个硬上限归因于固定 mutation。

本轮只在 `tableForEdit`、范围进入通用裁剪前增加准入。`insert` 使用自身插入点，`copy` 使用 destination 对应的插入点；只有原表 end 受到插入影响且 `end + count >= axisMaximum` 时抛 `TABLE_AXIS_LIMIT`。表格没有尾部实际单元格时仍保留相同准入，不能删除表格、缩小列带或丢弃 public/meta、原生 XML 和样式来容纳操作。直接调用共享 table 变换 helper 时，越界的新复制表也拒绝。

该检查针对真实 table 范围，不以 worksheet 逻辑总数已经等于 Office 上限为由禁止全部插入。真实表格恰好被推到最后一行/列、或在表格之后插入仍有空间的轴，可沿原路径执行。拒绝发生在 detached plan 中；公开命令未到 commit、内容事件或选区发布步骤，整组编辑无法留下先前已经规划的部分变化。没有改动轴 command 或 shared cell-shift 文件，也没有新增公共参数或协议。

隐藏 footer 的 virtual row 继续由最终 source reconcile 检查：hidden table endRow 为 `1048574` 时，virtual row `1048575` 可表示；普通轴插入若最终需要 virtual row `1048576`，仍明确拒绝。列插入可以使真实 table 到达 XFD，因为 footer 虚拟位置只增加行。owned 汇总行 hide/show 的 row target 走既有 `transformTargetSheetTableRows` 和 finalizer，允许短暂的越界 virtual point，在最终发布前恢复/消耗来源；本轮没有提前归一该中间态。

本批追加 **14 条声明**，覆盖：无尾部 cells 的稀疏末行；末列部分裁剪；整表消失；空轴复制前插/内部插入；完整表复制前插；合法到达最后一行/列；合法后插/复制；多 edit 原子拒绝；直接 shared helper 的新表越界；virtual footer 最后一行；physical 合法而 virtual 越界；hidden table 达到 XFD；合法末行 hide/show finalizer 及不同行带的侧边表；API 拒绝/前置取消后的模型身份、来源、revision、savepoint、undo/redo、选区及内容事件。所有声明待统一验证执行。

越界批最终只读检查：2 个脚本语法解析、1 个草稿 `node --check`、26 个相对引用、13 个本地链接（含 8 个固定源码路径）、26 + 14 = 40 条声明及 diff 均未发现错误。首批 26 条预期保持原样；本批新增 14 条均未运行。浏览器、类型、前端/Rust/WASM 构建、Office 文件往返、性能与完整 Pro 工作台验收继续后置。
