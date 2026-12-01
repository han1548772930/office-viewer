# Sheets 函数插入与计算选项

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-09 / SHEET-10 工作簿迭代计算选项](#sheet-09-10-iterative-calculation-options-2026-11-30)
- [SHEET-09 函数自动引用和批量插入](#sheet-09-function-insertion-2026-11-28)

<a id="sheet-09-10-iterative-calculation-options-2026-11-30"></a>

<a id="sheet-09-10-iterative-calculation-options-2026-11-30--sheet-09--sheet-10-工作簿迭代计算选项"></a>

## SHEET-09 / SHEET-10 工作簿迭代计算选项

2026-11-30 续接已提交的实时公式、批量求值和工作簿迭代配置，固定参考版本为 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。

<a id="sheet-09-10-iterative-calculation-options-2026-11-30--入口与命令"></a>

### 入口与命令

固定 `FORMULAS → OTHERS` 的第 1 项为“计算选项”，常驻按钮。classic 放在函数组之后的计算选项组首位，grid 为 `row:1`、`column:1`、`rowSpan:2`、`columnSpan:2`、`showLabel:true`。工作表 UI 可调用 `sheets-formula-ui.operation.calculation-options` 打开 420 px 模态框，表单使用工作簿编辑权限。新增 1 个固定常驻根，扩展、溢出专用和上下文根新增 0。计算模式、编辑公式与重新计算继续沿用既有本地入口，后移 grid 列防止重叠。[固定菜单 schema](../../../univer/packages/sheets-formula-ui/src/menu/schema.ts) [菜单状态](../../../univer/packages/sheets-formula-ui/src/menu/menu.ts) [固定 operation](../../../univer/packages/sheets-formula-ui/src/commands/operations/calculation-options.operation.ts) [本地 Ribbon](../../packages/office-studio/src/components/spreadsheet/sheet-ribbon.ts)

Ant Modal、Form、Checkbox、InputNumber 管理临时草稿。启用时次数取 1–32767 的整数，最大误差取正有限数，非法输入保持对话框打开。关闭迭代沿用原有次数和误差。选项提交经过 `sheet.command.set-workbook-calculation-settings`，和 `FWorkbook.setCalculationSettings` 共用内容事务。活动工作簿、当前用户和会话版本受控，关闭时还原有效工作台焦点。`ExcelWorkbookView` 保存迭代配置并供脱离 Studio 的工作台重算，读取旧视图时保留基础模型中的配置。[固定表单](../../../univer/packages/sheets-formula-ui/src/views/calculation-options/CalculationOptions.tsx) [固定设置命令](../../../univer/packages/sheets/src/commands/commands/set-workbook-calculation-settings.command.ts) [本地表单](../../packages/office-studio/src/components/spreadsheet/SheetCalculationOptionsDialog.vue) [工作台协调](../../packages/office-studio/src/components/spreadsheet/use-sheet-calculation-options.ts) [视图适配](../../packages/office-studio/src/services/excelViewAdapter.ts)

本地 API operation 需要活跃的工作簿视图 owner。固定实现支持显式指定任意已打开的工作簿。工作簿 Facade 写入仍可显式指定非活动工作簿；本地设置命令沿用当前全表编辑权限核对，固定菜单使用工作簿级编辑权限。

<a id="sheet-09-10-iterative-calculation-options-2026-11-30--计算与草稿"></a>

### 计算与草稿

循环迭代使用实际值依赖形成强连通分组。顺序先处理被引用的循环组，再迭代依赖组。已经处理但失效的依赖公式进入现有的有界步进队列。跨迭代和跨数组输出重复的坐标只进入一次结果列表。关闭迭代时保留已有类型化缓存，没有缓存的循环成员使用 0，相关诊断保留。纯表达式环路诊断还走直接表达式入口。[固定依赖分组](../../../univer/packages/engine-formula/src/engine/dependency/dependency-groups.ts) [固定计算设置测试](../../../univer/packages/engine-formula/src/services/__tests__/calculate-formula.service.calculation-settings.spec.ts) [本地计算会话](../../packages/office-studio/src/features/formula/formula-engine.ts) [本地迭代控制器](../../packages/office-studio/src/features/formula/formula-iteration.ts)

静态读取固定函数注册表共 520 个名字、14 个源码类别。生成目录和求值分支引用均已对照，函数参数、数组形状和异常行为仍需逐项验证。该批未新增函数名称。[固定名称与参数来源](../../packages/office-studio/src/features/formula/formula-function-registry.ts)

补 8 条契约和 1 条工作台浏览器草稿，覆盖字段、来源顺序、有界步进、缓存、活动 owner、命令重入、单一历史和内部保存重开。系统 IME、明暗主题、两种布局、真实 XLSX 往返、异步内核和大工作簿性能均等待统一验证。[契约](../../packages/office-studio/tests/workbook-iterative-calculation.contract.test.js) [浏览器草稿](../../tests/browser/sheet-toolbar.spec.ts)

---

<a id="sheet-09-function-insertion-2026-11-28"></a>

<a id="sheet-09-function-insertion-2026-11-28--sheet-09-函数自动引用和批量插入"></a>

## SHEET-09 函数自动引用和批量插入

状态：生产链路已落盘，未验收。续接原线程 `01a220b5-b017-7723-b522-04979a516e34`；固定只读 Univer v1.6.0 为 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。原“较大改动待确认”方案由用户持续的全量修改授权覆盖，本记录替代该方案的未实施描述。

<a id="sheet-09-function-insertion-2026-11-28--固定源码与可观察行为"></a>

### 固定源码与可观察行为

- [InsertFunctionOperation](../../../univer/packages/sheets-formula-ui/src/commands/operations/insert-function.operation.ts)：公开 ID `formula-ui.operation.insert-function`，参数 `{ value }`。单格或单个无数值的二维选区进入未闭合公式编辑；引用优先上方、再左方。找到最近数值块后向前连续扫描，序列末端至目标之间的文本/空白仍属于引用终点，不能只截取数值单元格。
- [InsertFunctionCommand](../../../univer/packages/sheets-formula/src/commands/commands/insert-function.command.ts)：`formula.command.insert-function` 接收 `list / listOfRangeHasNumber`。无数值的一维/多选范围相对填充；有数值的行寻找结果列，多行范围按各列第一个不存在的单元格的最大行统一结果位置。存在空值但已物化的单元格仍占位。
- [快速求和快捷键](../../../univer/packages/sheets-formula-ui/src/controllers/shortcuts/quick-sum.shortcut.ts)：Windows Alt+=、Mac Cmd+Alt+=；沿固定编辑器焦点前提拒绝正在编辑/组字的会话。
- [引用序列化](../../../univer/packages/engine-formula/src/engine/utils/reference.ts)与[单元格类型](../../../univer/packages/core/src/sheets/typedef.ts)：单引用不用冒号；普通数字字符串不是数值格，富文本 body 中的数值文本按固定 `isRealNum` 语义识别。

<a id="sheet-09-function-insertion-2026-11-28--本地实现与边界"></a>

### 本地实现与边界

[纯计划](../../packages/office-studio/src/features/formula/sheet-function-insertion.ts)生成编辑目标或两个批量列表。数值位置采用稀疏索引，复用原有引用平移器展开共享公式；没有增加第二个求值器。最多 1,000,000 个计划写入的显式任务预算会在提交前拒绝超量任务；尚未实现该计划的 Worker 大任务路径，也没有性能优化结论。

[命令与编辑器 owner](../../packages/office-studio/src/api/sheet-function-commands.ts)将固定公共 DTO 与本地 `CellRange` 归一到同一注册项。结果坐标、工作表查看/编辑、范围保护、完整候选的数据验证、模型/历史/用户版本和观察者重入均在发布前检查；所有公式经原 `commitWorkbook` 一次提交，保留样式并清理被替换的富文本/图片来源，发布真实内容范围事件。失败不提交部分单元格，不消耗原 redo 分支。

`registerSheetFunctionEditor` 显式绑定实际工作台。单格无宿主时返回 false；有宿主时恢复真实选择并启动已有输入桥，不写内容历史。多目标纯批量可直接调用公共命令，不需要伪造 UI。旧 owner 替换、工作簿关闭及 Studio 释放均调用 release。`BeforeCommandExecute` 改选区、换用户/工作簿、修改内容或重开历史时拒绝旧计划。

[ExcelWorkbench](../../packages/office-studio/src/components/ExcelWorkbench.vue)和[原 Ribbon schema](../../packages/office-studio/src/components/spreadsheet/sheet-ribbon.ts)将分类函数和快速求和接同一 operation；原完整参数 Form 保留为“插入函数”选择器。未闭合公式、组字、验证、确认/取消、合并锚点和焦点复用既有编辑路径。混合多选计划中的编辑草稿在其他单元格批量提交后继续保留。

固定 operation 在仅打开编辑器且没有批量写入时返回 false；本地返回实际 opened 状态 true，便于宿主判断成功。该返回值差异明确记录；编辑内容与提交/取消语义按固定行为实现。共享公式采用等价相对公式展开，不生成上游内部随机 shared formula ID；原生 Office shared-formula 编码与全部数组/spill 场景仍需单独验收。

<a id="sheet-09-function-insertion-2026-11-28--数量草稿与剩余目标"></a>

### 数量、草稿与剩余目标

未新增函数算法或常规 Ribbon 根。唯一函数目录仍为 215 项、8 类，常用七项为同一目录的重复投影。函数菜单九根及选择器子项沿原清点口径；Sheets 72 / Docs 54 是常规根基线，不是完成数量。

- [模型契约草稿](../../packages/office-studio/tests/sheet-function-insertion-model.contract.test.js)：10 个声明，覆盖引用优先级、富文本身份、物化空格、结果行对齐、相对/绝对引用、多选中断及预算。
- [真实 API 草稿](../../packages/office-studio/tests/sheet-function-insertion-api.contract.test.js)：10 个声明，覆盖固定 DTO、内容事件、一次历史、撤销重做/内部保存重开、保护/整批验证拒绝、跨结果依赖、owner 替换、过期版本及观察者重入。
- [顶部浏览器草稿](../../tests/browser/sheet-toolbar.spec.ts)继续覆盖参数 Form、自动引用输入及批量单次撤销。

以上均未运行。测试、类型检查、构建、Rust/WASM、dev、浏览器、Office 文件与性能统一后置。完整函数目录、数组/spill、迭代计算、Pro、高级依赖与 Office 互操作继续保留全部目标；本批没有据此将 SHEET-09/10 或其他功能组标为已验收。
