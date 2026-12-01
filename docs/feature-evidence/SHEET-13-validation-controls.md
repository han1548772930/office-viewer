# Sheets 下拉、日期、复选框与输入交互

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-13：复选框快捷入口与勾选链路](#sheet-13-checkbox-entry-review)
- [SHEET-13：复选框、输入提示、无效反馈与公开下拉操作](#sheet-13-checkbox-feedback-dropdown-2026-11-28)
- [SHEET-13 复选框规则与单元格联合事务、Worker/Rust 计划](#sheet-13-checkbox-rule-cells-worker-2026-11-28)
- [SHEET-13：日期控件实施与实现记录](#sheet-13-date-picker-entry-plan)
- [SHEET-13：下拉搜索/编辑配置、虚拟列表焦点与输入宿主释放](#sheet-13-dropdown-ui-focus-2026-11-28)
- [SHEET-13：快捷下拉与快捷日期](#sheet-13-quick-dropdown-date)
- [SHEET-13：日期、列表控件与规则面板闭环](#sheet-13-validation-cell-input-2026-11-28)

<a id="sheet-13-checkbox-entry-review"></a>

<a id="sheet-13-checkbox-entry-review--sheet-13复选框快捷入口与勾选链路"></a>

## SHEET-13：复选框快捷入口与勾选链路

日期：2026-11-27。固定版本：Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。续接已写入 Ant Checkbox 单主格切换、共享公式读值、Canvas 文字抑制及跨冻结 pane 裁剪；测试和工程运行检查后置，SHEET-13 保持未验收。规则默认空格填值与自定义值迁移仍待实施。

<a id="sheet-13-checkbox-entry-review--checkbox-entry-review-2026-11-27"></a>

<a id="sheet-13-checkbox-entry-review--固定入口和行为"></a>

### 固定入口和行为

来源：[schema](../../../univer/packages/sheets-data-validation-ui/src/menu/schema.ts)、[quickCheckboxMenuFactory](../../../univer/packages/sheets-data-validation-ui/src/menu/dv.menu.ts)、[快捷内容命令](../../../univer/packages/sheets-data-validation-ui/src/commands/commands/data-validation-ui.command.ts)。Insert / CELL 的复选框位于 order 0，是 BUTTON_SELECTOR；这个注册节点没有 gridLayout。分类计数为 1 个常驻根、1 个默认主动作、2 个菜单动作（设置、清除），该 menu factory 没有扩展或上下文根；窄屏溢出仍是同一入口。单元格 Checkbox 是另 1 类 widget 上下文，不能把可见格数量计作新增根。

主动作和“设置复选框”提交 `{ rule: { type: CHECKBOX, operator: undefined, formula1: undefined, formula2: undefined } }`，绑定当前全部 selections 的 ranges；“清除复选框”提交 `types: [CHECKBOX]`，只裁剪选中范围内该类型的规则。菜单仅在 Sheets 显示，禁用条件包含 WorkbookEditable、WorksheetSetCellStyle、WorksheetEdit、RangeProtectionEdit。

[CheckboxValidatorView](../../../univer/packages/sheets-data-validation-ui/src/views/validator-views/checkbox-validator-view.ts) 注册 [CheckboxRender](../../../univer/packages/sheets-data-validation-ui/src/views/widgets/checkbox-widget.ts)。固定控件按字体大小的 1.6 倍确定方框尺寸，按水平/垂直对齐定位，在合并单元格使用主格边界；只在方框内命中，右键不切换，指针进入使用 pointer cursor。空格和与勾选/未勾选值相符的格绘制方框，其他值继续显示普通文本。点击只写命中的实际主格，不把当前全部选区一起切换；写入经过 `sheet.command.set-range-values` 及真实历史。

[CheckboxValidator](../../../univer/packages/sheets-data-validation/src/validators/checkbox-validator.ts) 的默认勾选/未勾选值为 **1 / 0**；`transformCheckboxValue` 只把 TRUE/FALSE 布尔词映射为 1/0，其他自定义文字保持原值。自定义值的原始表示也参与验证。

[getDataValidationDiffMutations](../../../univer/packages/sheets-data-validation/src/commands/commands/data-validation.command.ts) 在添加 checkbox 时给符合条件的空格填 originFormula2，范围扩展也填未勾选值，规则和内容变更进入同一 undo/redo。更新自定义值时把旧勾选/未勾选值映射为新值，保留不匹配的内容；不会用空格填值覆盖富文本。清除入口裁剪规则范围，不能仅凭删除菜单证明这些内容行为已对齐。

<a id="sheet-13-checkbox-entry-review--本地链路与本轮实现"></a>

### 本地链路与本轮实现

[quick-validation.ts](../../packages/office-studio/src/features/sheet-validation/quick-validation.ts) 的 checkbox plan 创建一条覆盖全部选区的规则；[ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 一次交给统一内容命令。[office-studio.ts](../../packages/office-studio/src/api/office-studio.ts) 的设置/清除入口在 `commitWorkbook` 内检查目标范围权限，写入按工作簿隔离的历史。[FWorksheet.getCellValidationOptions](../../packages/office-studio/src/api/facade.ts) 查询当前编辑格的真实规则。

本地 [validation-engine.ts](../../packages/office-studio/src/features/sheet-validation/validation-engine.ts) 与 [validation-checkbox.ts](../../packages/office-studio/src/features/sheet-validation/validation-checkbox.ts) 共用规则值和完整 TRUE/FALSE 别名比较；缺省候选已改为 **1 / 0**，自定义大小写、空白和 scalar 类型保留，部分配置使用另一侧缺省值。规则公式在保存 anchor 或首范围经共享公式 reader 求值；隐藏依赖、错误和无效规则不显示 checkbox。

[parseBool](../../packages/office-studio/src/features/sheet-workbench/number-format-engine/parse-value.ts) 实际把输入 TRUE/FALSE 解析为布尔值；[sheet-cell-input-command.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-input-command.ts) 对该真实结果进行合并主格归一化、会话冲突、工作表/范围权限和数据验证。[sheet-cell-input-commands.ts](../../packages/office-studio/src/api/sheet-cell-input-commands.ts) 成功后一次提交内容并发布 SheetValueChanged，拒绝时返回 accepted false，保留原值与历史。

<a id="sheet-13-checkbox-entry-review--草稿和静态检查"></a>

### 草稿和静态检查

[sheet-quick-validation.contract.test.js](../../packages/office-studio/tests/sheet-quick-validation.contract.test.js) 新增 4 个参数化真实命令草稿：显式 TRUE/FALSE、显式 1/0、只配置 DONE、只配置 NO。测试调用 `sheet.command.commit-cell-input`，覆盖候选、解析后的布尔值、单次内容历史、拒绝不改快照、自定义文字大小写精确匹配、undo/redo 和原生 WorkbookModel 重开。另补只清除 A1 后保留 A2 复选框及 B1 列表规则的真实命令草稿。全部未运行。

静态检查限定本轮差异、文档文件链接及 `git diff --check`。原生快照重开草稿不代表 XLSX 文件互操作验收；本轮没有测试、类型、构建、Rust/WASM、浏览器或性能运行结果。

<a id="sheet-13-checkbox-entry-review--已落盘的-canvas-勾选与保留缺口"></a>

### 已落盘的 Canvas 勾选与保留缺口

[SheetCheckboxValidationOverlay.vue](../../packages/office-studio/src/components/spreadsheet/SheetCheckboxValidationOverlay.vue) 使用受控 Ant Checkbox、ConfigProvider theme token 和真实控件事件；[validation-checkbox-layout.ts](../../packages/office-studio/src/rendering/spreadsheet/validation-checkbox-layout.ts) 按可见稀疏轴、合并主格、align/vertical 和 zoom 定位，汇集全部冻结 pane fragments，单个控件以 clip-path 裁剪。跨两条冻结线时仍保持一个方框；没有自绘 Checkbox 或 Table 编辑器替代。

[use-sheet-validation-checkbox.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-validation-checkbox.ts) 捕获主格、规则、用户、版本与输入会话。点击、Checkbox Space/Enter 和 Canvas Space 路由 [validation-checkbox-input.ts](../../packages/office-studio/src/features/sheet-validation/validation-checkbox-input.ts) 的 `sheet.command.commit-checkbox-input`，由 [sheet-validation-input-commands.ts](../../packages/office-studio/src/api/sheet-validation-input-commands.ts) 注册并释放。一次 typed 内容写入只切换命中的主格，直接保存原 checked/unchecked scalar，复用完整 merge View/Edit、验证、一次历史和 SheetValueChanged；旧 pointer/Space、输入或 composition、命令取消与重入不覆盖新内容。无效现有文本/富文本/图片仍是 Canvas 原内容。

[scene.ts](../../packages/office-studio/src/rendering/spreadsheet/scene.ts) 仅对真实可见合法 Checkbox 控件抑制普通 scalar 文字；背景、边框、选择和 fill handle 保留。View-denied 格不生成控件或内容反馈；只允许 View 的格显示禁用 Ant Checkbox。输入提示/无效 marker、公开 show/hide 和动态源的实际链路、静态结果及未运行草稿见 [续接专项记录](SHEET-13-validation-controls.md#sheet-13-checkbox-feedback-dropdown-2026-11-28)。

固定版默认空格填值、自定义值变更迁移已进入本地同一次规则/cells 事务；同步共享 classifier 和有界 Worker/Rust 计划、异步 owner/取消/内存 admission 见 [联合事务专项](SHEET-13-validation-controls.md#sheet-13-checkbox-rule-cells-worker-2026-11-28)。这些代码已落盘，运行验收仍为 0。画布行为、clip-path、主题、焦点、真实 Windows IME、保护、独立 Office 样本和大范围性能全部保持未验收；内部保存重开与合成 composition 草稿不能替代 Office/IME 验收。

---

<a id="sheet-13-checkbox-feedback-dropdown-2026-11-28"></a>

<a id="sheet-13-checkbox-feedback-dropdown-2026-11-28--sheet-13复选框输入提示无效反馈与公开下拉操作"></a>

## SHEET-13：复选框、输入提示、无效反馈与公开下拉操作

记录日期：2026-11-27（客户端 Asia/Shanghai）；文件名沿续接批次。固定版本：Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。生产实现和测试草稿已落盘，状态为未验收；测试、类型、构建、Rust/WASM、浏览器、Office 往返和性能按 AGENTS.md 统一后置，运行次数为 0。

<a id="sheet-13-checkbox-feedback-dropdown-2026-11-28--checkbox-feedback-dropdown-2026-11-27"></a>

<a id="sheet-13-checkbox-feedback-dropdown-2026-11-28--入口与来源"></a>

### 入口与来源

| 分类 | 固定版来源与可观察契约 | 本地落点 |
| --- | --- | --- |
| 常驻 Insert / CELL | [dv.menu.ts](../../../univer/packages/sheets-data-validation-ui/src/menu/dv.menu.ts)：checkbox order 0，dropdown order 1，date order 2；三个根无 gridLayout | 沿既有三根、split 主动作及分类清除。本批没有新增 Ribbon 根 |
| 常驻 Data / RULES | [schema.ts](../../../univer/packages/sheets-data-validation-ui/src/menu/schema.ts)：管理根，管理/添加两个子项；grid r1c1 | 沿既有管理和添加命令、规则面板 owner |
| 单元格复选框上下文 | [checkbox-widget.ts](../../../univer/packages/sheets-data-validation-ui/src/views/widgets/checkbox-widget.ts)、[checkbox-validator.ts](../../../univer/packages/sheets-data-validation/src/validators/checkbox-validator.ts)：字体 × 1.6、6px 水平 margin、合并主格、空值/合法值、1/0 默认及完整 TRUE/FALSE 别名 | 一个可见合并主格对应一个 Ant Checkbox；typed 切换命令直接写实际 scalar |
| 无效内容上下文 | [dv-render.controller.ts](../../../univer/packages/sheets-data-validation-ui/src/controllers/dv-render.controller.ts)：右上角 6px 标记；[dv-alert.controller.ts](../../../univer/packages/sheets-data-validation-ui/src/controllers/dv-alert.controller.ts)：100ms hover 与错误内容 | Canvas 标记与 Ant Popover/Alert；完整 View 掩码；滚动/缩放/切换清理 hover |
| 显式下拉 UI operations | [data-validation.operation.ts](../../../univer/packages/sheets-data-validation-ui/src/commands/operations/data-validation.operation.ts)、[dropdown-manager.service.ts](../../../univer/packages/sheets-data-validation-ui/src/services/dropdown-manager.service.ts) | 同名 show/hide，目标可与当前选区不同；显式 show 支持隐藏箭头，仍检查完整目标 View/Edit |
| 列表弹层 | [ListDropDown.tsx](../../../univer/packages/sheets-ui/src/views/dropdown/ListDropDown.tsx)、[list-validator.ts](../../../univer/packages/sheets-data-validation/src/validators/list-validator.ts) | 搜索、单/多选、清除/关闭、编辑规则、动态候选更新，共用现有 popup owner |

分类计数：数据验证共有 4 个常驻根，管理根含 2 个普通菜单项；本批新增常驻、插件扩展、溢出根均为 0。复选框上下文 1 类；日期/列表触发上下文 2 类，当前目标互斥；prompt 与 invalid 反馈各 1 类。显式 show/hide 是 2 个公开 UI operation，不计为 Ribbon 根。每个可见复选框、N 个列表候选和弹层内部按钮不充当功能完成数量。classic/grid 共用命令和能力条件，窄屏沿既有溢出归属。

prompt 的固定上游依据目前只核实了模型/侧栏字段，没有找到与本地相同的选中提示 UI。已实际读取 Microsoft [Apply data validation to cells](https://support.microsoft.com/en-us/office/apply-data-validation-to-cells-29fecbcc-d1b9-42c1-9d76-eff3ce5f7249)（2026-11-27）：`Show input message when cell is selected`，配置 Title/Input message，选中有输入要求的单元格时显示。这里用于本地可观察行为依据；不声称固定 Univer prompt UI 已核实。关闭提示、Ant 浮层外观和与无效 hover 互斥是本地交互选择，尚待浏览器验收。

<a id="sheet-13-checkbox-feedback-dropdown-2026-11-28--真实链路"></a>

### 真实链路

[validation-checkbox.ts](../../packages/office-studio/src/features/sheet-validation/validation-checkbox.ts) 集中解析 checked/unchecked：缺省 1/0；只有完整 TRUE/FALSE 词转换比较别名，自定义大小写、空白及类型保持原 scalar。规则公式在保存 anchor 或首范围求值，使用共享公式 reader。空 scalar 可显示 unchecked，invalid text、公式错误、富文本和图片保留原 Canvas 内容，不伪装成 checkbox。默认候选查询现已为 `1` / `0`，原 TRUE/FALSE 查询默认差异已修正。

[validation-checkbox-input.ts](../../packages/office-studio/src/features/sheet-validation/validation-checkbox-input.ts) 的 `sheet.command.commit-checkbox-input` 复用 [validation-widget-input.ts](../../packages/office-studio/src/features/sheet-validation/validation-widget-input.ts) 与 [sheet-validation-input-commands.ts](../../packages/office-studio/src/api/sheet-validation-input-commands.ts)。pointer、Checkbox Space/Enter、Canvas Space 共用单主格 typed 内容命令：规则、用户、工作簿/表、revision/history、完整合并范围 View/Edit 与输入会话均重查；成功一次内容历史和 SheetValueChanged。清除被替换公式/富文本缓存，保留其它 style/metadata；取消或旧回调不修改值。

[use-sheet-validation-checkbox.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-validation-checkbox.ts) 捕获可见主格及规则基线，阻止旧 pointer/Space、观察者重入和失活后的写入/回焦；输入、composition、其它编辑器弹层和保护禁用。回焦仅在仍属同一工作台及内容版本时执行。

[validation-checkbox-layout.ts](../../packages/office-studio/src/rendering/spreadsheet/validation-checkbox-layout.ts) 按真实可见稀疏轴与冻结 panes 汇集合并主格 fragments，每个主格只求值一次。[SheetCheckboxValidationOverlay.vue](../../packages/office-studio/src/components/spreadsheet/SheetCheckboxValidationOverlay.vue) 仍只创建一个 Ant Checkbox，CSS clip-path 合并实际 fragments，修复只取最大 pane 会丢掉跨冻结线方框大部分的问题。checkbox 内容尺寸、align/vertical、zoom 与 Canvas geometry 共用。浏览器 clip-path、焦点及两种后端尚未验证。

[validation-cell-feedback.ts](../../packages/office-studio/src/features/sheet-validation/validation-cell-feedback.ts) 为请求的可见格和选中主格派生 prompt/issues；合并格去重，整批候选缓存共用验证引擎。DTO 仅含目标位置和规则 ID/提示类型/文案，不向 UI 带值、完整规则或源范围。实际公式通过共享求值链读取，旧 cached scalar 不冒充当前结果；View-denied 目标/完整 merge 不产生反馈。

[SheetValidationFeedbackPopup.vue](../../packages/office-studio/src/components/spreadsheet/SheetValidationFeedbackPopup.vue) 使用 Ant Popover、Alert、Button。选中满足 showInputMessage 的规则显示 prompt；dismiss 对该选中 owner 生效，换格恢复，composition 期间禁止关闭。无效 hover 延迟 100ms，在 Canvas [validation-cell-markers.ts](../../packages/office-studio/src/rendering/spreadsheet/validation-cell-markers.ts) 绘制按 zoom 缩放的 6px 标记；只显示当前有 issues 的可见位置。无效内容仍保留原值，selected gridcell 标注 aria-invalid。error 关闭时不显示自定义错误文案，仍提供一般无效原因。所有 UI 文案沿统一 [validation-input.ts](../../packages/office-studio/src/i18n/sheets/locales/validation-input.ts)，19 locales × 37 keys 与共享 i18n 合并。

[sheet-validation-dropdown-operations.ts](../../packages/office-studio/src/api/sheet-validation-dropdown-operations.ts) 在 Studio 注册/释放：

- `sheet.operation.show-data-validation-dropdown` 接收 unitId/subUnitId/row/column，解析完整 merge 和日期/列表规则；有效宿主可 reveal 非当前目标而不修改选区。与 [use-sheet-validation-cell.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-validation-cell.ts) 共用 owner，同目标重复 show 保留搜索及日期草稿。
- `sheet.operation.hide-data-validation-dropdown` 支持可选工作簿/表过滤；同一活动 popup 的 composition 或 blocked scope 不能被另一 scope 抢占，已关闭目标 hide 幂等，不产生内容历史。
- reveal false/throw、准备期间 revision/用户/历史变化和旧 owner 开始 composition 均保留原有效草稿；候选完成和 reveal 成功后才发布新 owner。命令取消在 UI entry 返回 false，API 仍保留标准 canceled 异常契约。

动态列表源已移除 validation 自有区域正则 parser，使用共享 `evaluateFormulaReference`：名称、Unicode/local scope/qualified names、IF/CHOOSE、INDIRECT A1/R1C1、OFFSET 与嵌套 COUNTA、INDEX 以及 whole-axis 区域。scalar/reference 同时传共享 canReadCell/canReadRange，source reader 扩展完整合并范围，检查嵌套依赖；未选择分支不泄露其隐藏内容。候选按真实稀疏 cells 行优先、去重、过滤空值/错误；修改源/selector 后更新同一 popup。前段创建仍沿固定版四函数过滤；后续已允许纯 INDEX authoring，并接源数字格式/地域/日期系统与颜色，差异和未运行闭环见 [INDEX 与 numfmt 专项](SHEET-13-validation-query.md#sheet-13-list-source-index-numfmt-2026-11-28)。

<a id="sheet-13-checkbox-feedback-dropdown-2026-11-28--草稿与实际检查"></a>

### 草稿与实际检查

新增/扩展的草稿全部未运行：

| 草稿 | 声明 / 计划场景 | 行为断言 |
| --- | --- | --- |
| [sheet-checkbox-input.contract.test.js](../../packages/office-studio/tests/sheet-checkbox-input.contract.test.js) | 14 / 25 | 默认/自定义/boolean/公式、invalid/blank、single-cell history、merge/源权限、取消/撤权/重开 |
| [sheet-checkbox-host.contract.test.js](../../packages/office-studio/tests/sheet-checkbox-host.contract.test.js) | 8 / 16 | captured owner、旧回调、composition/input、blocked/失活、standalone、观察者重入与回焦 |
| [sheet-validation-feedback.contract.test.js](../../packages/office-studio/tests/sheet-validation-feedback.contract.test.js) | 11 / 21 | 九类无效、any prompt、required blank、merge 去重、DTO 保密、实际公式/完整源 View、batch cache |
| [sheet-validation-dropdown.contract.test.js](../../packages/office-studio/tests/sheet-validation-dropdown.contract.test.js) | 15 / 17 | 显式隐藏 trigger、非选中目标、幂等、过滤、reveal false/throw、取消/revision/composition、dispose/replacement |
| [sheet-validation-source.contract.test.js](../../packages/office-studio/tests/sheet-validation-source.contract.test.js) | 14 / 33 | 名称、动态 reference/selector/anchor、隐藏分支/空范围、嵌套依赖、非法/循环源，以及 INDEX 创建、numfmt/region/date1904/颜色 |
| [spreadsheet-checkbox-feedback.contract.test.js](../../packages/office-studio/tests/rendering/spreadsheet-checkbox-feedback.contract.test.js) | 10 / 12 | 字体/align/zoom、四 pane 裁剪、hidden axes、6px marker/主题、invalid 原文/选区/View 掩码 |
| [sheet-checkbox-feedback.browser.test.js](../../packages/office-studio/tests/sheet-checkbox-feedback.browser.test.js) / [fixture](../../packages/office-studio/tests/fixtures/sheet-validation-cell.html) | 19 / 42 | classic/grid 的真实 Studio/Canvas/Ant checkbox、history、保护、旧 pointer/Space、输入合成 composition、四 pane、prompt/dismiss/hover delay、theme、公开动态 show/hide；后续新增联合规则/cells 事务、真实 Worker/WASM 及取消，以及 INDEX/numfmt 单选/多选文字 |

现有 [sheet-validation-cell-host.contract.test.js](../../packages/office-studio/tests/sheet-validation-cell-host.contract.test.js) 增加动态 IF 分支更新、实际提交与两条历史 undo/redo。前段静态时点的日期/列表/规则/feedback 草稿合计 **15 文件、181 声明、306 计划场景，运行 0**；联合规则/cells 与 Worker 首次快照为 **21 文件、256 声明、435 计划场景，运行 0**，详见 [联合事务专项](SHEET-13-validation-controls.md#sheet-13-checkbox-rule-cells-worker-2026-11-28)。INDEX/numfmt 与 bulk workbench 续段快照为 **22 文件、271 声明、467 计划场景，运行 0**，详见 [后续专项](SHEET-13-validation-query.md#sheet-13-list-source-index-numfmt-2026-11-28)。

前段实际只读静态检查为 **47 文件、47 段脚本语法、7 个 Vue 模板、7 段样式、450 个本地引用和 16 次 Node 语法解析**；前段 19 locales × 37 keys、7 文档/159 本地链接/43 固定来源及限定 diff 检查通过。联合事务、Worker 与批量 UI 首次静态快照为 **67 文件、67 scripts、7 templates、7 styles、577 imports、22 Node parses**；bulk 文案附加 5 keys/locale。INDEX/numfmt 与 workbench 续段快照为 **68 文件、68 scripts、7 templates、7 styles、592 imports、23 Node parses**，后续来源/链接/计数见 INDEX/numfmt 专项。Node --check 和 SFC 编译仅解析语法/模板；未启动测试 runner 或浏览器，不能从草稿数量推断功能验收。

<a id="sheet-13-checkbox-feedback-dropdown-2026-11-28--仍需实施及验收"></a>

### 仍需实施及验收

- Checkbox 新增/扩展空格填值和自定义操作数迁移已进入联合规则/cells 事务；有界 Worker/Rust、异步 owner 和取消/内存已落盘，仍须真实大范围、性能和同步 API 策略验收。
- INDEX authoring 和候选数字格式已在 [后续专项](SHEET-13-validation-query.md#sheet-13-list-source-index-numfmt-2026-11-28) 落盘且未验收；完整数组/spill 和大列表 Worker 计算仍待推进。
- 标签自动行高/列宽、旋转/缩进等完整布局。
- 真实 Windows IME、焦点/键盘/clip-path、明暗主题、权限/协作、结构变换、两渲染后端及独立 Office 样本往返；内部快照 reopen 草稿不替代 Office 验收。
- 首屏/滚动/编辑/zoom、传输次数与字节、内存和取消的同数据集大样本实测。前段未新增 Worker/WASM buffer/lease 协议，后续联合规则/cells 事务已新增并复用共享 bridge，详见 [联合事务专项](SHEET-13-validation-controls.md#sheet-13-checkbox-rule-cells-worker-2026-11-28)；尚未实测，不声称优化或达标。

SHEET-13 及 Sheets/Docs/Pro 全量范围均保持未验收；这一批实现不能代替完整交付。

2026-11-28 续接原在途配置，已补[下拉搜索/编辑配置与焦点、Canvas 输入宿主释放](SHEET-13-validation-controls.md#sheet-13-dropdown-ui-focus-2026-11-28)：默认 true、IME 期间保留搜索桥、异步/虚拟列表初次焦点与 Enter、`detach()` 只退役 UI owner。新增 3 契约声明及 4 浏览器声明（8 计划），运行 0；没有新增常驻/扩展/溢出/上下文根、持久模型或 Worker 协议。标签尺寸/旋转/缩进已经由[尺寸专项](SHEET-13-validation-query.md#sheet-13-validation-tag-dimensions-2026-11-28)续作，前述“仍需”属于历史时点，实际两后端、IME、Office 和性能仍未验收。

---

<a id="sheet-13-checkbox-rule-cells-worker-2026-11-28"></a>

<a id="sheet-13-checkbox-rule-cells-worker-2026-11-28--sheet-13-复选框规则与单元格联合事务workerrust-计划"></a>

## SHEET-13 复选框规则与单元格联合事务、Worker/Rust 计划

续接记录日期：**2026-11-27（Asia/Shanghai 客户端日期）**；沿用前批文件名日期。固定 Univer **v1.6.0**，HEAD **eaf4cfa04fabdbcfc922c692f3450459f8a29546**。本阶段实现、草稿和静态检查已经写入，运行验收全部后置，状态 **未验收**。

入口、分组、grid/classic 位置、条件和命令的清点沿用 [复选框入口](SHEET-13-validation-controls.md#sheet-13-checkbox-entry-review)；画布单格切换、反馈和公开 dropdown operations 沿用 [前段证据](SHEET-13-validation-controls.md#sheet-13-checkbox-feedback-dropdown-2026-11-28)，本文件不重复清点入口或用按钮计数证明完成。

<a id="sheet-13-checkbox-rule-cells-worker-2026-11-28--来源与语义"></a>

### 来源与语义

[getDataValidationDiffMutations](../../../univer/packages/sheets-data-validation/src/commands/commands/data-validation.command.ts) 在新增/扩展 checkbox 时填空白格的未勾选值；修改自定义操作数时迁移匹配的旧勾选/未勾选值，规则与内容一起进入 undo/redo。[CheckboxValidator](../../../univer/packages/sheets-data-validation/src/validators/checkbox-validator.ts) 使用缺省 **1/0** 及完整 TRUE/FALSE 比较别名；[CheckboxRender](../../../univer/packages/sheets-data-validation-ui/src/views/widgets/checkbox-widget.ts) 只切换实际主格。本地保留这些可观察契约，范围计算和内存所有权按本项目分层改写。

[validation-checkbox-rule-cells.ts](../../packages/office-studio/src/features/sheet-validation/validation-checkbox-rule-cells.ts) 共享准备和 scalar action 分类：新规则、范围变化或操作数变化填空 scalar；旧规则覆盖内只迁移匹配状态；不匹配文本、公式、富文本和图片保持原数据。改变提示字段或完全不变规则不额外物化空格；clear/remove 不改 scalar。公式操作数按保存 anchor 经共享 reader 求值，完整目标/合并区域及源 View 权限先于目标 scalar 读取；无法读取新操作数时拒绝整个事务。

本地差异：公式/富文本/图片不被规则 authoring 强制转换为 checkbox。范围先做并集并裁剪到真实 worksheet dimensions，合并格只物化规则范围内的实际主格；只选择合并成员不越界写入外部主格。需用独立 Office 样本和固定版行为验收这些保真选择，未宣称内部实现完全相同。

<a id="sheet-13-checkbox-rule-cells-worker-2026-11-28--分层协议与资源"></a>

### 分层、协议与资源

模块按 [完整工作台架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture) 和 [WASM 平台契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract) 归属：领域模型保存唯一内容；validation feature 判断 scalar/规则语义；compute Worker/Rust 规划 bulk 几何和写入动作；`office-wasm-bridge` 负责控制 DTO、独立 TypedArray copy 和宏任务让出；Vue/Ant 控件负责进度、取消和编辑 owner。

[checkbox-cell-protocol.ts](../../packages/office-studio/src/compute/checkbox-cell-protocol.ts) 的任务域为 `checkboxCells`，保留协议 2；[TS 平台枚举](../../packages/office-studio/src/platform/wasm/task-protocol.ts) 和 [Rust TaskKind](../../crates/office-wasm-bridge/src/control.rs) 同步增加该域。

| bulk/control 字段 | 契约 |
| --- | --- |
| `ranges` / `merges` | 独立 `Uint32Array`，四元闭区间 `startRow,endRow,startColumn,endColumn`；规则范围并集互不相交 |
| `positions` / `actions` | 独立位置 pairs 和 `Uint8Array`；`0` 保留、`1` unchecked、`2` checked；缺失位置隐式为 `1` |
| `params` | typed DTO：rowCount/columnCount/rangeCount/mergeCount/existingCount/coveredCells/maxOutputRuns |
| `runs` / `changedCells` | 独立 `Uint32Array` 五元压缩矩形加动作；变化数量匹配面积总和，未完成计划没有部分结果 |
| task control | requestId/unitId/baseRevision/kind/budget；权限和用户基线由 host 捕获并在读取、分块及发布前重查 |

[checkbox.rs](../../crates/office-compute/src/checkbox.rs) 分步建立稀疏动作索引、裁剪合并成员、扫描并压缩行区间。每次 `step` 限制工作项；range/merge 构造校验和必要 copy 在 Worker 中同步执行，此段不能接收普通 cancel 消息，仍由现有客户端超时/终止重建策略兜底。输出或碎片超过预算明确失败，不发布半成品。

[checkbox_wasm.rs](../../crates/office-compute/src/checkbox_wasm.rs) 实际调用共享 `from_control/to_control`（serde-wasm-bindgen）、`copy_indices_in/copy_bytes_in/copy_indices_out`（js-sys TypedArray 和受控 lease）。[compute.worker.ts](../../packages/office-studio/src/compute/compute.worker.ts) 实际调用 `compute_yield()`，沿 Rust Future/Promise + web-sys 宏任务适配让出，接收取消并 finally 释放 stepper/result。领域算法不依赖 DOM。

当前任务上限沿既有 compute 的 16,000,000 元素、worksheet 1,048,576 × 16,384 dimensions 和 4,096 个范围；本 feature 输出上限暂设 65,536 runs，默认 admission 256 MiB。4,096 cells 以下可沿共享同步 planner，较大区域沿 Worker/Rust；这是暂定有界策略，**未测量性能交叉点**。独立选区规模、格式/metadata 与 materialization budget 可能触发明确资源错误，不能把资源拒绝当作全量大表验收。

TS/Rust admission 估算包括 typed 输入、WASM 入站副本、稀疏索引、几何片段及独立输出。JS→WASM 每个非空 bulk 输入记一次真实 copy；WASM→Worker JS `runs` 记一次实际出站 copy，随后只 transfer 独立 buffer。4 个输入 transfer 含真实空数组，空数组不冒算入站 copy；control DTO 计量至少入/出各一次，无 JSON bulk 和 Rust buffer clone。几何转换、JS representation 准备、领域对象创建与内容历史另外记账；**不是端到端零拷贝**，不转移 linear-memory buffer。

[validation-checkbox-rule-cells-async.ts](../../packages/office-studio/src/features/sheet-validation/validation-checkbox-rule-cells-async.ts) 在 host 分块枚举/分类现有键，Worker 输出回来后每 256 个目标分块创建 detached cells。`maxMaterializationBytes` 是按序列化长度、对象及历史副本估算的 admission，包含保守固定余量；它不是浏览器实际峰值测量，也没有计入既有全工作簿常驻模型/视图。规则命令保留的完整 JSON 基线检查和最终 commit/视图准备仍须统一测量，当前不能声称整个主线程已经避免长任务。

<a id="sheet-13-checkbox-rule-cells-worker-2026-11-28--命令ui-与持久化"></a>

### 命令、UI 与持久化

[validation-rule-command.ts](../../packages/office-studio/src/features/sheet-validation/validation-rule-command.ts) 增加 `SHEET_DATA_VALIDATION_ASYNC_COMMANDS.set/replace`，分别为 `sheet.command.set-data-validation-async` 和 `sheet.command.replace-data-validation-async`。保留同步命令；异步 payload 为原 `target/rule` 加顶层 `signal/onProgress/maxMaterializationBytes`，返回 `Promise<boolean>`。注册由 [sheet-data-validation-commands.ts](../../packages/office-studio/src/api/sheet-data-validation-commands.ts) 接收 Studio 私有 compute client 的依赖注入；共享 Studio/Facade/根导出由主任务协调接线。

`set/replace` 先规划规则、检查原/新完整 View/Edit，再规划 cells；准备、mutator 和 prepareView 重查内容、用户、history、规则与宿主。规则与 cells 同一次 `commitWorkbook`，一条文档隔离历史；仅有实际 scalar 变化时发布一次 `SheetValueChanged`，包含实际变化矩形。取消、失活、版本改变或资源不足保留原内容；clear/remove 不发布虚假的值事件。内部 save/reopen 草稿覆盖本地模型字段，Office 文件保真仍复用既有 parser/writer 链且未验收。

[use-sheet-data-validation-workbench.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-data-validation-workbench.ts) 的 `submitAsync/pending/progress/cancel` 保留完整 panel owner；[use-sheet-quick-validation-workbench.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-quick-validation-workbench.ts) 给无侧栏的快速规则建立独立异步 owner。用户离开工作台/表或组件销毁时撤销在途任务，旧完成回调不回焦或覆盖新上下文。[SheetDataValidationPanel.vue](../../packages/office-studio/src/components/spreadsheet/SheetDataValidationPanel.vue) 与 [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 使用 Ant Spin/Progress/Button，取消按钮在禁用 Form 外。真实阶段和已处理数量来自枚举、分类、WASM 与物化，不用 timer 伪造进度；现有 ConfigProvider/theme token 继续管理明暗主题。批量状态新增 [19 locales × 5 keys](../../packages/office-studio/src/i18n/sheets/locales/validation-input.ts)，validation 专项共 42 keys/locale。

<a id="sheet-13-checkbox-rule-cells-worker-2026-11-28--草稿与实际静态检查"></a>

### 草稿与实际静态检查

| 草稿 | 声明 / 计划场景 | 覆盖 |
| --- | --- | --- |
| [sheet-checkbox-rule-cells.contract.test.js](../../packages/office-studio/tests/sheet-checkbox-rule-cells.contract.test.js) | 18 / 29 | 初始化/值迁移/合并/公式源/权限/取消/单历史/重开/非活动工作簿 |
| [sheet-checkbox-bulk-protocol.contract.test.js](../../packages/office-studio/tests/sheet-checkbox-bulk-protocol.contract.test.js) | 6 / 24 | typed 形状/ownership/detached/budget/复制计量/actual client/取消与旧结果 |
| [sheet-checkbox-bulk-rule-cells.contract.test.js](../../packages/office-studio/tests/sheet-checkbox-bulk-rule-cells.contract.test.js) | 8 / 12 | 固定结果 transport、共享分类、分块物化、源 View、资源拒绝、真实 async command/history/重开 |
| [sheet-checkbox-feedback.browser.test.js](../../packages/office-studio/tests/sheet-checkbox-feedback.browser.test.js) | 19 / 42 | 已有 Canvas/Ant/feedback/dropdown 加真实 Worker/WASM 4,800 格初始化、computing/materializing 取消、classic/grid 历史与重开，以及 INDEX/numfmt 的单选/多选文字 |
| [sheet-checkbox-bulk-workbench.contract.test.js](../../packages/office-studio/tests/sheet-checkbox-bulk-workbench.contract.test.js) | 7 / 14 | 真实 Studio/Vue effectScope、panel/quick pending/进度/双提交/取消重试、owner 更换、失活及 scope disposal |
| [Rust 算法草稿](../../crates/office-compute/src/checkbox/tests.rs) | 8 `#[test]` | 独立小网格 oracle 的 81 个 action pattern、步长、合并/并集、预算、非法输入、部分 owner 释放 |
| [真实 Worker binding 草稿](../../crates/office-compute/tests/wasm_checkbox.rs) | 3 wasm-bindgen-test | typed DTO、实际 copy/lease、memory.grow/release、别名/预算/未知字段及 Future 宏任务让出 |

联合事务首次静态快照为 **67 文件、67 scripts、7 Vue templates、7 styles、577 本地 imports 和 22 次 Node 语法解析**，其中 **21 个 JS 草稿文件、256 声明、435 计划场景，运行 0**。后续 INDEX/numfmt 与 bulk workbench 草稿的实际静态快照为 **68 文件、68 scripts、7 templates、7 styles、592 imports、23 Node parses**，其中 **22 个 JS 草稿文件、271 声明、467 计划场景，运行 0**；后续细项见 [INDEX/numfmt 专项](SHEET-13-validation-query.md#sheet-13-list-source-index-numfmt-2026-11-28)。只做 TS/SFC/PostCSS/import/Node parse；没有 TypeScript 类型检查、Rust/WASM 检查或运行测试。静态数量是相应覆盖集合，不是新增功能或通过场景数量。

<a id="sheet-13-checkbox-rule-cells-worker-2026-11-28--仍需实施与验收"></a>

### 仍需实施与验收

同步 Facade 大范围调用的调度/兼容策略、实际任务/物化/完整 JSON 基线/commit/视图成本必须在同数据集的 TS 与 Worker/Rust 端到端基准中核对。首屏、帧时、长任务、真实峰值内存和取消时延没有实测；协议中的计量字段和期望断言不代替真实报告。统一验证先按项目脚本生成匹配的新 WASM，再运行 native/binding/contract/browser、独立 Office 往返和基准。

SHEET-13 的 INDEX authoring 和候选 numfmt 已在 [后续专项](SHEET-13-validation-query.md#sheet-13-list-source-index-numfmt-2026-11-28) 落盘且未验收；完整数组/spill、大列表源 Worker 和标签完整自动尺寸/旋转/缩进仍待推进。本批不替代全目标。真实 Windows IME、主题/焦点、两渲染后端、权限/协作/结构编辑和 Office 独立样本仍保持未验收。

---

<a id="sheet-13-date-picker-entry-plan"></a>

<a id="sheet-13-date-picker-entry-plan--sheet-13日期控件实施与实现记录"></a>

## SHEET-13：日期控件实施与实现记录

日期：2026-11-28。状态：日期、列表控件及规则面板的生产实现、接线和测试草稿已写入，未验收；详细实际接口见 [完整控件记录](SHEET-13-validation-controls.md#sheet-13-validation-cell-input-2026-11-28)。原方案的逐批文件/行数确认约束已由当前 AGENTS.md 的持续授权替代，本批按完整范围直接推进。以下历史方案保留设计依据，当前文件归属与接口以实际记录为准。

<a id="sheet-13-date-picker-entry-plan--date-validation-cell-input-2026-11-28"></a>

目标是在现有 Sheets Canvas 选中/编辑主格上提供真实日期和时间选择，复用本项目 serial、输入会话、权限、数据验证和内容历史。快捷入口仍将规则写入全部选区；日期控件只编辑其绑定的目标格。

<a id="sheet-13-date-picker-entry-plan--固定来源与可观察行为"></a>

### 固定来源与可观察行为

固定版本：Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。

- [DateValidatorView](../../../univer/packages/sheets-data-validation-ui/src/views/validator-views/date-validator-view.ts) 将 DATE 映射到日期 dropdown，并注册 [DateShowTimeOption](../../../univer/packages/sheets-data-validation-ui/src/views/components/DateShowTimeOption.tsx)。后者只更新 `bizInfo.showTime`，保留其他扩展项。
- [dropdown-manager.service.ts](../../../univer/packages/sheets-data-validation-ui/src/services/dropdown-manager.service.ts) 的日期保存处理写入数值 serial、NUMBER 类型和日期格式，清除原公式/富文本；STOP 验证失败不写入、不关闭。纯日期选择保留已有隐藏时间，空格从午夜开始；只改时间保留 serial 0 / 60 的伪日期锚点；超出可表示范围的原 serial 仍可作为数字编辑。
- [DateDropdown.tsx](../../../univer/packages/sheets-ui/src/views/dropdown/DateDropdown.tsx) 管理日期/时间草稿、dirty 与明确确认，`onChange` 返回 false 时保持打开，无实际改动时保留原值。
- [DateValidator](../../../univer/packages/sheets-data-validation/src/validators/date-validator.ts) 使用 workbook date system / locale；无 operator 表示任意合法日期，showTime 参与公式归一化。

<a id="sheet-13-date-picker-entry-plan--现有接口依据"></a>

### 现有接口依据

- [serial-date.ts](../../packages/office-studio/src/features/sheet-workbench/number-format-engine/serial-date.ts) 已有 `IExcelDateTimeParts`、`excelSerialToDateTimeParts`、`excelDateTimePartsToSerial`、`getDateSystemMaxSerial` 和 `EXCEL_1904_OFFSET = 1462`。1900 serial 0 是 1900-01-00，60 是虚构 1900-02-29；1904 serial 0 是 1904-01-01。转换保留 fractionalSecond，使用 Gregorian 算术；不借 native Date 时间戳差计算 serial。
- [sheet-number-format-edit.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-number-format-edit.ts) 已有 `sheetNumberEditText` / `parseSheetNumberEdit`、原值未变时保留精度、隐藏日期/时间处理；[date-time-edit-pattern.ts](../../packages/office-studio/src/features/sheet-workbench/number-format-engine/date-time-edit-pattern.ts) 已有编辑展示模式。复用这些入口，不再实现通用日期文本 parser。picker 的数值提交直接使用 parts/serial；输入展示模式不等同于保存格式选择。
- [sheet-cell-edit-session.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-edit-session.ts) 已有 `createSheetCellEditSession`、`getSheetCellEditConflict` 和 date1904 解析。会话绑定 sessionId、文档、工作表、主格、日期系统、region、currentYear 和源内容/格式/富文本；日期控件沿用这份绑定。
- [sheet-cell-input-command.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-input-command.ts) 已有公共目标/会话输入 reader、冲突消息与 `SheetCellInputCommandResult`（accepted / changed / issues / reason）。[sheet-cell-input-commands.ts](../../packages/office-studio/src/api/sheet-cell-input-commands.ts) 已有 `commitWorkbook`、`preserveStyleInheritance`、视图发布和 `SheetValueChanged` 事件契约。
- [sheet-cell-native-input.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-native-input.ts) 仅在组件库拥有的输入上捕获原生事件，按 sessionId / hostId 绑定；不建立第二个 DOM 输入。日期选择继续由 Ant 控件提供输入。
- [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 已有 `cellInputContext`、workbenchActive / IME 状态、`ribbonEditorOwner`、`keepCellEditFocus` 和 `restoreCellInputFocus`。`keepCellEditFocus` 当前识别所属 Ribbon 控件及 Select / Popover / Dropdown / ColorPicker 弹层；新增日期控件需把所属 picker 弹层纳入同一焦点判断。
- [antdv-locales.ts](../../packages/office-studio/src/i18n/antdv-locales.ts) 已配置 Dayjs / Ant 日期 locale；[package.json](../../packages/office-studio/package.json) 已声明 dayjs。新控件复用统一 ConfigProvider、主题 token 和翻译入口。

<a id="sheet-13-date-picker-entry-plan--历史生产文件方案"></a>

### 历史生产文件方案

以下为实现前的路径与行数估计，仅保留历史设计依据。实际已拆为共用 widget planner、日期/列表 planner、两个 owner hook、统一命令适配、Canvas 标签/定位及 Ant 控件；日期 API 的实际文件为 `api/sheet-validation-input-commands.ts`，规则事务为 `api/sheet-data-validation-commands.ts`。当前改动清单见完整控件记录；OfficeStudio、根导出和 locale 注册由主任务协调。

| 文件 | 预估行数 | 具体改动 |
| --- | --- | --- |
| 新增 `features/sheet-validation/validation-date-input.ts` | 190–260 | 同步日期草稿和数值编辑计划；复用现有 serial / 日期文本显示；处理 date/time 分别修改、0/60、1904、隐藏时间、fractionalSecond、未改动和不可表示 serial；复用既有模型、权限与数据验证函数 |
| 新增 `api/sheet-date-input-commands.ts` | 100–145 | 注册日期提交内容命令；在命令入口复用公共目标/会话 reader，读取日期专用 change 参数；通过既有冲突与验证结果形成一次 `commitWorkbook`，同时提交值/类型/日期格式并发布事件 |
| 新增 `components/spreadsheet/SheetDateValidationPicker.vue` | 120–170 | 使用 Ant Form / DatePicker / TimePicker / InputNumber / Button；受控草稿和明确确认；特殊日锚点与不可表示 serial 通过数值输入保留；失败保留弹层和草稿；使用统一 token 与 locale |
| [components/spreadsheet/SpreadsheetCanvas.vue](../../packages/office-studio/src/components/spreadsheet/SpreadsheetCanvas.vue) | 45–70 | 日期规则触发命中和受控覆盖层；按既有单元格布局定位；滚动、缩放、冻结变化更新位置；事件绑定当前 session 和 editor owner |
| [components/ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) | 45–70 | 查询当前编辑/选中主格的 date 规则、原 serial、日期系统和格式；创建/复用输入会话；路由统一日期提交；accepted 后结束该会话并恢复画布焦点；切工作台/目标/文档取消所属弹层 |
| [api/office-studio.ts](../../packages/office-studio/src/api/office-studio.ts) | 5–10 | 注册并随 studio 释放日期内容命令，不迁移其他业务 |
| [components/spreadsheet/SheetDataValidationPanel.vue](../../packages/office-studio/src/components/spreadsheet/SheetDataValidationPanel.vue) | 20–40 | 日期类型增加 Ant Checkbox 显示时间选项，读取/更新 `metadata.showTime` 并保留其他 metadata；继续使用原 replace-data-validation 命令和历史 |

<a id="sheet-13-date-picker-entry-plan--日期提交协议与边界"></a>

### 日期提交协议与边界

命令参数绑定 unitId / sheetId / row / column 和现有 SheetCellEditSession；日期修改使用有区分的 change：unchanged、date parts、time parts、numeric serial。日期系统取会话及当前 workbook，不从控件显示用的 Dayjs 推断。公共目标/会话字段在入口由既有 reader 读取一次，日期 change 同样只在入口读取一次；内部计算接受已确定类型。

UI 只持有草稿和控件适配值。权威值仍是 SpreadsheetCell 的数值 serial；特殊日期的近似日历锚点只用于控件显示，时间修改和原值未改确认保留真实 serial。新计划复用现有日历算术、冲突、保护、验证、格式和内容历史，不引入第二套日期引擎。单格日期换算为 O(1) 同步计算，不新增 Worker/WASM 任务或跨线程缓冲区。

成功提交一次发布数值、类型与格式；accepted false 时不产生内容历史并保持草稿。accepted true / changed false 的未改确认关闭所属弹层，保留原值及格式，不再次进行文本写入。撤销/重做还原同一内容事务；原生保存/重开保留 serial、numberFormat 和 showTime metadata。

<a id="sheet-13-date-picker-entry-plan--后置验证范围与实际草稿"></a>

### 后置验证范围与实际草稿

- 新单元/命令契约草稿：1900 serial 0 / 59 / 60 / 61、1904 epoch / 1462 差值、纯日期保留隐藏时间、时间修改保留伪日期、fractionalSecond、空格午夜、no-op、不可表示 serial、STOP 拒绝、受保护目标、会话冲突、一次历史及原生重开。
- 已补 [真实 Canvas/Studio 浏览器草稿](../../packages/office-studio/tests/sheet-validation-cell.browser.test.js) 与 [fixture](../../packages/office-studio/tests/fixtures/sheet-validation-cell.html)，包含日期/时间/数字/duration、面板 showTime、日期系统、冻结缩放、关闭回焦、主题和合成 composition；这些草稿尚未运行，不能仅用 metadata 或合成事件冒充日期控件/Windows IME 验收。
- XLSX 文件样本和浏览器运行、类型、前端、Rust/WASM 及性能检查统一后置。取得实际证据后更新 SHEET-13 状态；当前全部保持未验收。

---

<a id="sheet-13-dropdown-ui-focus-2026-11-28"></a>

<a id="sheet-13-dropdown-ui-focus-2026-11-28--sheet-13下拉搜索编辑配置虚拟列表焦点与输入宿主释放"></a>

## SHEET-13：下拉搜索/编辑配置、虚拟列表焦点与输入宿主释放

记录日期：2026-11-28，Asia/Shanghai。固定参考为 Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。本批接续原线程四份在途文件，生产接线与草稿已落盘，功能状态仍为未验收。

<a id="sheet-13-dropdown-ui-focus-2026-11-28--入口和固定来源"></a>

### 入口和固定来源

| 类别 | 来源与契约 | 本地实现 |
| --- | --- | --- |
| UI 配置 | [config.ts](../../../univer/packages/sheets-data-validation-ui/src/config/config.ts)，`showEditOnDropdown` / `showSearchOnDropdown` 均默认 true | `ExcelWorkbench.validationDropdownUi` 传到 Canvas 单元格控件；参数仅改变列表 UI，不修改规则、权限或文档快照 |
| 搜索/编辑入口 | [dropdown-manager.service.ts](../../../univer/packages/sheets-data-validation-ui/src/services/dropdown-manager.service.ts)，创建列表时读取两个配置值；[ListDropDown.tsx](../../../univer/packages/sheets-ui/src/views/dropdown/ListDropDown.tsx)，条件显示搜索框、权限下的编辑入口，搜索显示后聚焦 | 原 Ant Form/Input/编辑 Button 条件呈现；编辑入口仍经过当前 owner 与实际权限；同目标重复 show 保留搜索与输入草稿 |
| 显示/隐藏 operation | [data-validation.operation.ts](../../../univer/packages/sheets-data-validation-ui/src/commands/operations/data-validation.operation.ts)，两个固定 ID、相同位置重复显示幂等 | 复用原 `sheet.operation.show-data-validation-dropdown` / `sheet.operation.hide-data-validation-dropdown`、注册/释放、完整 merge View/Edit 和 owner 逻辑 |
| 单/多选列表 | [ListDropDown.tsx](../../../univer/packages/sheets-ui/src/views/dropdown/ListDropDown.tsx)，按原 options 顺序重新收集选中项 | 复用唯一候选、CSV、内容命令与历史；Ant Checkbox 的 Enter 转到其真实 click/change，Space 沿组件原事件，不另设一条值提交路径 |

分类口径沿用[已有清点](SHEET-13-validation-controls.md#sheet-13-checkbox-feedback-dropdown-2026-11-28)：数据验证四个常驻根、管理两个子项；show/hide 为两个 operation，不是 Ribbon 根。本批常驻、插件扩展、溢出、上下文根增量均为 0；两个配置字段、N 个列表候选和内部按钮不充当功能完成数。

<a id="sheet-13-dropdown-ui-focus-2026-11-28--实际改动与接口"></a>

### 实际改动与接口

- [validation-dropdown-ui.ts](../../packages/office-studio/src/features/sheet-validation/validation-dropdown-ui.ts) 定义 `SheetValidationDropdownUiOptions` / `SheetValidationDropdownUiState` 与 `resolveSheetValidationDropdownUi`；未提供的字段默认 true，拒绝对象/布尔字段类型错误，不把字符串 `false` 强转为权限状态。根公共导出由主任务接入。
- [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 和 [SpreadsheetCanvas.vue](../../packages/office-studio/src/components/spreadsheet/SpreadsheetCanvas.vue) 保留原在途传递，未新增常规根。
- [SheetValidationCellControl.vue](../../packages/office-studio/src/components/spreadsheet/SheetValidationCellControl.vue) 在搜索关闭且列表异步尚未挂载时保留初次焦点请求，实际候选到达后用已有逻辑索引导航聚焦虚拟行；空列表/失败聚焦合法关闭/重试按钮。切换搜索显隐、owner、query、revision 和 IME 会取消旧焦点请求。重新显示搜索按固定源码语义聚焦 Input。
- 搜索输入正在 composition 时，配置改为隐藏仍保留该 Input；composition 结束后清空隐藏 query，恢复完整候选及合法焦点。编辑入口隐藏也不会覆盖搜索草稿；设置和焦点均不进入内容历史。
- 虚拟导航的 `requestAnimationFrame` 和取消使用实际 popup `ownerDocument.defaultView`，以独立 frame 记录保存窗口/id/resolve，避免不同窗口数值 ID 冲突和卸载后未释放等待。
- [use-sheet-validation-cell.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-validation-cell.ts) 为内部 popup 增加 `detach()`。Canvas 控件被裁切、重建或卸载时，销毁已经不存在的输入宿主租约，阻止旧提交、关闭和回焦；普通 hide 在 composition 中继续拒绝。detach 不提交内容、不结束原单元格输入会话、不创建历史，也不能从旧 owner 关闭新的 popup。

所有可替换 UI 保持 `antdv-next`：Form/FormItem、Input、Checkbox、Listy、Popover、Tooltip、Button、Alert、Tag 和进度反馈。仅操作这些组件的真实输入/焦点 DOM 和 Canvas 宿主，不新增原生表单控件或第二份内容模型。主题沿统一 ConfigProvider、既有 theme token。持久模型、命令 ID、历史来源和 Worker/WASM 协议未新增。

本地多选列表沿前段选择后保持打开的交互，固定 `ListDropDown` 会在成功提交后隐藏；该既有差异继续保留，不能宣称内部实现完全相同。虚拟行键盘导航、Enter 和隐藏搜索后的合法焦点属于本项目可访问交互实现，固定源码只确认 options、搜索和点击选择契约。

<a id="sheet-13-dropdown-ui-focus-2026-11-28--草稿与只读检查"></a>

### 草稿与只读检查

新增草稿均未运行：

| 文件 | 本批新增声明 / 计划 | 当前声明 / 计划 | 场景 |
| --- | ---: | ---: | --- |
| [sheet-validation-dropdown.contract.test.js](../../packages/office-studio/tests/sheet-validation-dropdown.contract.test.js) | 3 / 3 | 18 / 20 | 默认/非法配置、组合输入宿主 detach 保留内容和输入会话、旧 detach 不影响新目标 |
| [sheet-validation-cell.browser.test.js](../../packages/office-studio/tests/sheet-validation-cell.browser.test.js) | 4 / 8 | 27 / 53 | classic/grid 的真实 Rust 大列表初次焦点/End/Home/Enter、显隐配置与 composition、单选历史与重开、scroll 裁切旧宿主和程序化重开 |
| [fixture](../../packages/office-studio/tests/fixtures/sheet-validation-cell.html) | — | — | UI ref 配置传入真实工作台；不替换 query、命令、历史或 Worker 算法 |

本批实际只读静态快照：8 个文件、8 段 TS/JS/夹具脚本、3 个 Vue 模板、3 个样式块、241 处本地引用通过；两份 `.mjs` 的 `node --check` 通过，限定 diff 空白检查通过。仅使用 TypeScript parseDiagnostics、Vue 模板解析、PostCSS 语法解析、来源/引用及 AST 草稿计数，没有运行测试 runner、类型检查、构建、dev 或浏览器。

后续 Markdown 本地链接/固定来源检查单独执行，不把前段静态快照用于未覆盖的文件。测试、类型、前端构建、Rust/WASM、浏览器、Windows IME、两种渲染后端、Office 往返和大样本性能仍按 AGENTS.md 后置；真实执行次数为 0。本批不提升 SHEET-13 或其它 65 个功能组的验收状态。

---

<a id="sheet-13-quick-dropdown-date"></a>

<a id="sheet-13-quick-dropdown-date--sheet-13快捷下拉与快捷日期"></a>

## SHEET-13：快捷下拉与快捷日期

日期：2026-11-28。固定对照：Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。

2026-11-27 修正快捷下拉和规则面板的列表转义；2026-11-28 已补日期/时间及单/多选 Canvas 控件、标签和规则面板 owner/事务链路，见 [完整控件记录](SHEET-13-validation-controls.md#sheet-13-validation-cell-input-2026-11-28)。所有新草稿与运行检查后置，SHEET-13 保持未验收。

<a id="sheet-13-quick-dropdown-date--quick-dropdown-date-entry-review-2026-11-27"></a>

<a id="sheet-13-quick-dropdown-date--固定入口与计数"></a>

### 固定入口与计数

来源：[固定 schema](../../../univer/packages/sheets-data-validation-ui/src/menu/schema.ts)、[菜单 factory](../../../univer/packages/sheets-data-validation-ui/src/menu/dv.menu.ts)、[预设组件](../../../univer/packages/sheets-data-validation-ui/src/views/components/DropdownPresets.tsx)。

| 入口 | 固定分组、顺序和形态 | 子动作 | 固定命令 |
| --- | --- | --- | --- |
| 复选框，相邻入口 | Insert / CELL，order 0 | 本轮只记录邻项，未重新验收 | `data-validation.command.insert-quick-rule` |
| `sheet.menu.quick-dropdown` | Insert / CELL，order 1，SUBITEMS | 是/否、未开始/进行中/已完成、ABC；编辑下拉列表；清除下拉列表 | 插入 `data-validation.command.insert-quick-rule`；编辑 `data-validation.command.addRuleAndOpen`；清除 `data-validation.command.clear-quick-rule` |
| `sheet.menu.quick-date` | Insert / CELL，order 2，BUTTON_SELECTOR | 主按钮默认日期；菜单含日期、日期和时间、编辑、移除 | 同上三条命令 |

这三个 Insert / CELL 注册节点均未声明 `gridLayout`，不把本地网格坐标写成固定来源事实。下拉预设容器宽 360px、三列、gap 1.5、按钮最小高度 80px；本地 [QuickDropdownPicker.vue](../../packages/office-studio/src/components/spreadsheet/QuickDropdownPicker.vue) 对应三列和 80px，另按视口限制容器宽度。

可复查分类计数：本轮有 2 个常驻根入口；下拉有 3 个预设动作和 2 个普通菜单动作，共 5 个；日期有 1 个默认主动作和 4 个菜单动作。固定下拉声明的一行自定义 selection 与其内部 3 个按钮只计一次。此次 2 个根入口不属于扩展或上下文入口；本地窄屏移入共享 Ribbon 溢出区时仍是同一入口，不新增计数。计数只说明入口覆盖，不证明行为完成。

固定菜单仅在 Sheets 显示；禁用条件同时包含 WorkbookEditable、WorksheetSetCellStyle、WorksheetEdit、RangeProtectionEdit。实际定义见 `dv.menu.ts` 的 `getQuickDataValidationMenuState`。本地 [sheet-ribbon.ts](../../packages/office-studio/src/components/spreadsheet/sheet-ribbon.ts) 另包含当前工作台、编辑会话和输入法状态约束，不能把本地全部状态条件称为上游同源。

<a id="sheet-13-quick-dropdown-date--规则与选区契约"></a>

### 规则与选区契约

来源：[UI 内容命令](../../../univer/packages/sheets-data-validation-ui/src/commands/commands/data-validation-ui.command.ts)、[默认规则](../../../univer/packages/sheets-data-validation/src/utils/create.ts)、[规则新增与范围清除](../../../univer/packages/sheets-data-validation/src/commands/commands/data-validation.command.ts)。

快捷下拉固定 payload：

```ts
{ rule: {
  type: LIST,
  operator: undefined,
  formula1: serializeListOptions(values),
  formula2: '',
  renderMode: CUSTOM,
} }
```

“编辑下拉列表”先用本地化 Option1 / Option2 创建新规则，再打开这条新规则；不是查找并复用原规则。“清除下拉列表”传入 `types: [LIST, LIST_MULTIPLE]`。

快捷日期固定 payload：

```ts
{ rule: { type: DATE, operator: undefined, formula1: undefined, formula2: undefined } }
```

“日期和时间”在同一规则上增加 `bizInfo: { showTime: true }`；移除传入 `types: [DATE]`。无 operator 的 date 规则表示任意合法日期，不附加范围条件。普通“添加规则”的默认值另外来自 `createDefaultNewRule`，为 decimal / equal / formula1 `'100'`，不能套用快捷日期默认值。

三个 UI 内容命令都读取当前**全部 selection ranges**。`addRuleAndOpen` 总是创建新 uid，新增成功后打开 `{ ruleId: rule.uid, isAdd: true }`。核心新增经过 rule matrix clone / add / diff、validator.normalizeFormula 和真实 undo/redo；范围清除按 types 筛选规则并裁剪所选范围，保留范围外残余。

本地链路：

1. [quick-validation.ts](../../packages/office-studio/src/features/sheet-validation/quick-validation.ts) 使用 `planQuickValidation` 生成全部目标范围的一条规则或带类型的清除计划。普通添加使用 decimal / equal / `'100'`；快捷日期以 `metadata.showTime` 表达显示时间。
2. [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 的 `applyQuickDataValidation` 一次把全部 ranges 交给内容命令；仅明确的 edit 动作在成功后按新规则 ID 打开面板。
3. [office-studio.ts](../../packages/office-studio/src/api/office-studio.ts) 的 `sheet.command.set-data-validation`、`replace-data-validation`、`clear-quick-data-validation` 复用 `commitWorkbook` 和 [validation-engine.ts](../../packages/office-studio/src/features/sheet-validation/validation-engine.ts)，进入文档隔离的真实内容历史。
4. 后续日期/列表控件以 editingKey / selectedKey 对应的主格绑定 canonical 输入会话，直接使用受 View 权限约束的权威规则/源候选及日期/列表专用内容命令；Canvas 使用受控 Ant 覆盖层。存在新控件时不再用普通 AutoComplete 文本替换列表标签。规则写入范围仍为全部选区，控件仅提交其绑定的主格。

上述持久化草稿验证本项目原生 WorkbookModel 快照重开，不代表 XLSX 文件写出/重开的验收。

<a id="sheet-13-quick-dropdown-date--本轮小修与表示差异"></a>

### 本轮小修与表示差异

固定 [serializeListOptions / deserializeListOptions](../../../univer/packages/sheets/src/basics/utils.ts) 当前用 JSON 数组字符串，读取时先解析 JSON，旧数据才回退到逗号分隔。本地 `formula1` 使用已有 CSV 列表表达式：逐项处理逗号、双引号和 CR/LF，双引号双写，再加 formula1 外层引号。这是领域模型表示差异，本轮未新增 Univer JSON 兼容层或商业 SDK 依赖。

2026-11-27 的两处确定错接修正：

- `createQuickSheetDataValidationRule` 的旧手写拼接会把 `Green, dark` 拆成两个候选；现复用 `serializeValidationListItems`，同时保留引号和换行所在的单项。
- `SheetDataValidationPanel.vue` 原来提前反转双引号，再按逗号 split，重新保存会破坏单项边界；现加载时只移除 formula1 外层引号，保存复用 `parseValidationListItems` 和 `serializeValidationListItems`。原有单行 Ant Input、Form、错误反馈和提交命令不变。

原面板已复制 `rule.metadata`，普通保存不会丢失 `showTime`，该保留行为没有被当作缺陷。2026-11-28 新增日期“显示时间”Ant Checkbox，更新 `metadata.showTime` 并保留其它字段；日期/time/duration 控件和新规则事务的实际接口见完整控件记录。

<a id="sheet-13-quick-dropdown-date--草稿与静态检查"></a>

### 草稿与静态检查

| 文件 | 本轮真实断言 | 执行状态 |
| --- | --- | --- |
| [sheet-quick-validation.contract.test.js](../../packages/office-studio/tests/sheet-quick-validation.contract.test.js) | 快捷默认值与显示时间；含逗号、引号和换行的 list 写入 B2 / B4；B3 无规则；候选完整；错误子项拒绝且快照不变；正确单项可编辑；单次规则历史、内容 undo/redo、原生重开 | 未运行 |
| [sheet-quick-validation.spec.ts](../../tests/browser/sheet-quick-validation.spec.ts) | 3 个真实 Ribbon 下拉预设；全部不连续 A1 / A4；一个规则、一次历史；规则面板真实输入编辑保留逗号/引号；日期及日期和时间规则；undo/redo 和原生重开 | 未运行 |

[sheet-toolbar.playwright.config.ts](../../tests/browser/sheet-toolbar.playwright.config.ts) 已将新增浏览器草稿纳入 testMatch，配置变更由主任务持有。

浏览器夹具使用既有 runtime 资源路径选择方式。`OfficeStudio.createWorkbook` 的默认激活和 `history.clear` 都建立 UnitHistory，故夹具读取当前书的 undo 队列，不增加假设性的历史 fallback。菜单定位依据当前共享 Ant Menu 的 menuitem 角色；面板定位依据实际 aside、Ant Button 和 Input。

静态交付只检查本轮差异、文件链接和限定文件 `git diff --check`；这不替代类型、前端、Rust/WASM、浏览器、文件样本和性能检查。测试、构建、dev 服务均未运行。

<a id="sheet-13-quick-dropdown-date--快捷预设尺寸复核"></a>

### 快捷预设尺寸复核

固定 [DropdownPresets.tsx](../../../univer/packages/sheets-data-validation-ui/src/views/components/DropdownPresets.tsx) 的预设按钮使用 `border-0 / p-3 / gap-1.5 / text-sm / leading-5`，每个候选值占满内容宽度，分别对应无边框、12px 内边距、6px 行间距、14px 字号和 20px 行高。

[QuickDropdownPicker.vue](../../packages/office-studio/src/components/spreadsheet/QuickDropdownPicker.vue) 本批只改三行：预设 Button 通过 `styles.root` 固定零边框；按钮使用 border-box、12px 内边距和 14/20px 文本；候选列表占满内容宽度并使用 6px 行间距。原 360px 面板上限、三列、最小 80px 高度、完整可访问名称、禁用属性和命令接口继续沿用。

依据本地 [Button API](../llm.md) 的 `styles` 语义样式及安装版 [Button.js](../../node_modules/antdv-next/dist/button/Button.js)，`styles.root` 合并到真实按钮的 inline style；[buttonHelper.js](../../node_modules/antdv-next/dist/button/buttonHelper.js) 保留候选列表 VNode，没有额外内容包装。背景仍由现有主题 token 和库 hover/disabled 状态处理。该改动属于 Vue/antdv-next 展示层，不涉及计算或跨 Worker/WASM 协议。

边框和数字格式仅复查真实 Ribbon 调用、居中布局与打开/禁用监听，未增加生产修改。[既有 popup 布局草稿](../../packages/office-studio/tests/sheet-ribbon-popup-layout.browser.test.js) 的预设内边距、行间距和 hover 前后真实边界断言由主线持有。SFC、脚本、样式语法、专项链接和限定空白检查已通过；草稿未运行，箭头中心、命中范围、焦点、主题切换和实际尺寸继续未验收。

<a id="sheet-13-quick-dropdown-date--保留缺口"></a>

### 保留缺口

- 日期/time/duration picker、面板显示时间和日期专用提交已写入，见 [日期实施记录](SHEET-13-validation-controls.md#sheet-13-date-picker-entry-plan)；草稿未运行，功能仍未验收。
- 列表换行已接 Ant Input.TextArea 与逐项编辑，另补真实组件浏览器草稿；未运行，不能由 parser 或静态接线推断 UI 已验收。
- 规则编辑、日期提交、主题、焦点恢复、输入法、权限以及 XLSX 文件闭环的本轮运行证据均未取得；既有 SHEET-13 历史通过结果不覆盖本轮差异。
- 未执行新大样本测量，不声称本轮性能优化或达标。

---

<a id="sheet-13-validation-cell-input-2026-11-28"></a>

<a id="sheet-13-validation-cell-input-2026-11-28--sheet-13日期列表控件与规则面板闭环"></a>

## SHEET-13：日期、列表控件与规则面板闭环

日期：2026-11-28。状态：已写入生产实现、工作台接线和草稿，未验收。所有运行验证按当前 AGENTS.md 统一后置。OfficeStudio、根导出及 locale 由主任务协调注册；静态接线不代表运行或文件样本通过。

<a id="sheet-13-validation-cell-input-2026-11-28--validation-cell-input-2026-11-28"></a>

<a id="sheet-13-validation-cell-input-2026-11-28--固定入口与分类"></a>

### 固定入口与分类

固定来源为 Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`：[schema.ts](../../../univer/packages/sheets-data-validation-ui/src/menu/schema.ts)、[dv.menu.ts](../../../univer/packages/sheets-data-validation-ui/src/menu/dv.menu.ts)、[data-validation.operation.ts](../../../univer/packages/sheets-data-validation-ui/src/commands/operations/data-validation.operation.ts)。

| 分类 | 固定入口/顺序 | 本地落点与范围 |
| --- | --- | --- |
| 常驻 Data/RULES | `sheet.menu.data-validation`，order 0，grid r1c1；管理子项 order 0，添加子项 order 1 | 管理 `sheet.operation.open-data-validation`；添加沿默认 decimal/equal/100 创建再按新规则 ID 打开 |
| 常驻 Insert/CELL | 复选框 order 0、下拉 order 1、日期 order 2；三个节点没有 gridLayout | [快捷入口证据](SHEET-13-validation-controls.md#sheet-13-quick-dropdown-date) 及 [复选框证据](SHEET-13-validation-controls.md#sheet-13-checkbox-entry-review)，本批没有新增常驻根 |
| 选中单元格上下文 | DATE/时间格式和 LIST/LIST_MULTIPLE 由 dropdown manager 与 widget 定位，不属于 Ribbon 常驻根 | 主格上的一个互斥日期/列表触发 Button；可见合并格、冻结 pane、滚动及缩放定位；Alt+Down 共用 owner |
| 弹层内部 | DateDropdown 的 dirty/确认；ListDropdown 的搜索、选中、编辑入口 | 日期按模式显示 1–3 个 Ant 输入并明确确认/取消；列表显示搜索、N 个候选 Checkbox、清除/关闭及有权限时的规则编辑 |
| 规则侧栏 | 固定 [DataValidationDetail.tsx](../../../univer/packages/sheets-data-validation-ui/src/views/components/DataValidationDetail.tsx) 和 [ListFormulaInput.tsx](../../../univer/packages/sheets-data-validation-ui/src/views/components/formula-input/ListFormulaInput.tsx) | 312px 侧栏；规则列表/详情、应用区域、类型、操作数、showTime、列表项/颜色/顺序、错误/输入提示、删除和清除全部 |

可复查计数：数据验证功能共有上述 4 个常驻根，管理根含 2 个普通菜单项；本批新增常驻/插件扩展/溢出根均为 0。日期与列表上下文各有一种互斥触发器，实际只绑定当前可见目标，不把全表单元格数或 N 个候选当作新增根。classic/grid 复用同一入口与命令；窄屏溢出归属沿共享 Ribbon。固定管理命令是 `data-validation.operation.open-validation-panel`，添加是 `data-validation.command.addRuleAndOpen`；固定 show/hide dropdown operations 为 `sheet.operation.show-data-validation-dropdown` / `sheet.operation.hide-data-validation-dropdown`，2026-11-27 续接已注册同名公开 UI operations，详见 [本批操作证据](SHEET-13-validation-controls.md#sheet-13-checkbox-feedback-dropdown-2026-11-28)。

固定菜单仅在 Sheets 显示，其禁用点为 WorkbookEditable、WorksheetSetCellStyle、WorksheetEdit、RangeProtectionEdit。本地另检查工作台、用户、完整 View/Edit 权限及输入/IME/其它弹层状态。列表与日期 Button 出现要求当前规则允许 showDropDown 且 renderMode 非 text；UI 输入全部由 antdv-next 管理。

<a id="sheet-13-validation-cell-input-2026-11-28--命令模型和历史"></a>

### 命令、模型和历史

[validation-widget-input.ts](../../packages/office-studio/src/features/sheet-validation/validation-widget-input.ts) 复用既有输入会话 reader、合并主格、样式继承和数据验证。新内容命令见 [sheet-validation-input-commands.ts](../../packages/office-studio/src/api/sheet-validation-input-commands.ts)：

- `sheet.command.commit-date-input` 接收 unchanged/date/time/date-time/serial，直接写 numeric serial；日期采用既有 Gregorian 算术，Dayjs 仅适配控件。
- `sheet.command.commit-validation-list-input` 接收完整标签数组，按完整候选顺序、忽略大小写匹配并去重。标签强制文本写入，`1` 和 `=1+1` 不变成数字或公式。多选即时提交后保留弹层并重建 canonical session；单选成功关闭。

每次内容写入清除被替换的公式、富文本和值缓存，保留不相关 style/metadata，一次 commitWorkbook、一次所属工作簿历史和一次 SheetValueChanged。规划、mutator 与 prepareView 重查 workbook/sheet 身份、revision/history、用户、完整 JSON 基线、规则和目标 View/Edit。API 可编辑非活动工作簿；UI host 必须仍为当前工作台。STOP 或取消不提交；warning/info 以 issue-bearing accepted 结果写入。

日期 serial 0/60 显示真实兼容日期标签、日历留空；近似锚点只用于选择真实日期。时间修改保留伪日期，纯日期修改直接保留原 fractional day；未修改确认保留原精度、数值字符串类型和格式。已修改时同类别格式保留，否则分别为 `yyyy-MM-dd`、`yyyy-MM-dd hh:mm:ss`、`HH:mm:ss` 和 `[h]:mm:ss`。日期详情见 [实施记录](SHEET-13-validation-controls.md#sheet-13-date-picker-entry-plan)。本地独立 time 规则允许有限非负 serial，有 operator 时比较实际 serial；固定版没有独立 time-validator，此扩展的 Office 样本效果未核实。

本地列表表示仍为 CSV：[validation-list-input.ts](../../packages/office-studio/src/features/sheet-validation/validation-list-input.ts) 与 [validation-engine.ts](../../packages/office-studio/src/features/sheet-validation/validation-engine.ts) 共用 parser/serializer。固定版 [utils.ts](../../../univer/packages/sheets/src/basics/utils.ts) 使用 JSON 字符串数组，这是明确协议差异，未加 JSON 互操作层。详细例子见 [CSV 证据](SHEET-13-validation-rules.md#sheet-13-list-multiple-csv)。

[validation-rule-command.ts](../../packages/office-studio/src/features/sheet-validation/validation-rule-command.ts) / [sheet-data-validation-commands.ts](../../packages/office-studio/src/api/sheet-data-validation-commands.ts) 保留 set/replace/remove/clear/clear-quick-data-validation 的现有五个 ID 与 boolean 返回。DTO 拷贝与纯计划独立可测；原规则完整范围及新范围一并检查 View/Edit；局部 clear 仅改指定可访问区域并保留外侧残余、公式锚点和 metadata。无实际修改不创建历史；已有未改动的导入公式可保留，编辑后的无效公式拒绝。

<a id="sheet-13-validation-cell-input-2026-11-28--owner权限与-ui"></a>

### owner、权限与 UI

[use-sheet-validation-cell.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-validation-cell.ts) 绑定目标主格、规则签名、用户、workbook/history 和输入会话。旧 submit/clear/close/after-close 回调不能作用于新 owner。外部无关内容可推进 model/revision；目标内容、格式、日期系统或规则冲突保留原日期草稿并 disabled。切格/表/本/用户/输入会话、历史清空、同 ID 模型替换或工作台失活结束旧 owner。standalone 只接受一次精确已发布快照引用回传；同字节外部替换仍失效。

[use-sheet-data-validation-workbench.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-data-validation-workbench.ts) 管理整个规则列表会话。UI 只取得完整覆盖范围可 View 的规则；可见但无完整 Edit 权限的规则不能编辑/删除。存在任何隐藏规则或不可编辑规则时禁用“清除全部”，不能只清可见子集后声称清除整个工作表。Canvas 取区仅改变选区，不重新绑定 owner；其它外部内容/规则/历史变更结束旧完整列表，避免以旧列表覆盖新模型。提交和观察者重入后只更新仍属当前 owner 的视图；正常关闭才恢复所属画布焦点。

[SheetDataValidationPanel.vue](../../packages/office-studio/src/components/spreadsheet/SheetDataValidationPanel.vue) 使用 Ant Form/FormItem、Input/Input.TextArea、Select、Checkbox、ColorPicker、Collapse、Button 和 Alert。内联 CSV 与逐项编辑同步；重排时颜色随标签移动；未改动的 formula1 原字节、formula2 空位/尾部位置和其它 metadata 保留。引用选项只读标签并允许颜色编辑，源预览受 View 权限约束。Select/ColorPicker 弹层放在所属 sidebar 中，表单和弹层的 composition 统一阻止保存/关闭；ColorPicker 使用可聚焦的 Ant Button 触发。

[SheetValidationCellControl.vue](../../packages/office-studio/src/components/spreadsheet/SheetValidationCellControl.vue) 使用 Ant Popover、Button、Form、Input、Checkbox、Tag 与 Alert；搜索、上下/Home/End 导航、清除、单/多选和规则编辑均路由 owner。[validation-cell-tags.ts](../../packages/office-studio/src/rendering/spreadsheet/validation-cell-tags.ts) 在 Canvas 绘制独立标签、候选颜色、换行、主题及字体装饰，替换 raw CSV 文本；[scene.ts](../../packages/office-studio/src/rendering/spreadsheet/scene.ts) 保留选区/fill handle，屏蔽不可 View 的文本/标签，并过滤条件格式计算用的不可 View 源格。此掩码只说明 Canvas 及新控件，不能推导全局 Facade、公式栏和统计已完成权限隔离。

[validation-input.ts](../../packages/office-studio/src/i18n/sheets/locales/validation-input.ts) 首批提供 19 locales × 23 个新文案，续接增加 Checkbox/prompt/invalid 文案后为 19 × 37。控件沿统一 ConfigProvider 和 theme token；日期 locale 沿既有 Dayjs/Ant 适配。原 Canvas native input 事件桥没有扩建第二个输入 DOM；替换控件由 Vue/Ant 拥有。

<a id="sheet-13-validation-cell-input-2026-11-28--validation-cell-drafts-2026-11-28"></a>

<a id="sheet-13-validation-cell-input-2026-11-28--草稿与静态检查"></a>

### 草稿与静态检查

| 草稿 | 可审阅的真实断言 | 状态 |
| --- | --- | --- |
| [sheet-validation-input.contract.test.js](../../packages/office-studio/tests/sheet-validation-input.contract.test.js) | serial 0/59/60/61、1904、隐藏时间/小数秒、数值纠正/duration、完整标签/CSV、STOP、merge/源权限、reader、一次历史/内部重开及准备阶段撤权 | 未运行 |
| [sheet-validation-cell-host.contract.test.js](../../packages/office-studio/tests/sheet-validation-cell-host.contract.test.js) | authority、原输入取消/结束、多选重建会话、旧回调、冲突/失活、观察者重入、standalone 精确 echo | 未运行 |
| [spreadsheet-validation-cells.contract.test.js](../../packages/office-studio/tests/rendering/spreadsheet-validation-cells.contract.test.js) | CSV/颜色/主题/装饰、有界可见命令、合并冻结/缩放/隐藏、内容 View 掩码、选区/fill handle | 未运行 |
| [sheet-data-validation-commands.contract.test.js](../../packages/office-studio/tests/sheet-data-validation-commands.contract.test.js) | 新规则/替换/移除/局部分类清除、原/新范围 View/Edit、冻结 DTO/getter、陈旧 guard、未改导入公式、取消/撤权、隔离历史/内部重开 | 未运行 |
| [sheet-data-validation-host.contract.test.js](../../packages/office-studio/tests/sheet-data-validation-host.contract.test.js) | 可见列表、完整范围权限、清除全部条件、同 owner 连续编辑、取消、Canvas 取区、失活/外部替换/观察者重入及引用预览权限 | 未运行 |
| [sheet-validation-panel-state.contract.test.js](../../packages/office-studio/tests/sheet-validation-panel-state.contract.test.js)、[sheet-validation-panel-ui.contract.test.js](../../packages/office-studio/tests/sheet-validation-panel-ui.contract.test.js) | 区域/类型规则、CSV item 身份与颜色重排、保留原字节/空位、showTime/锚点和拒绝空列表；旧源字符串 UI 断言改为规则行为 | 未运行 |
| [sheet-validation-cell.browser.test.js](../../packages/office-studio/tests/sheet-validation-cell.browser.test.js) / [fixture](../../packages/office-studio/tests/fixtures/sheet-validation-cell.html) | classic/grid 的真实 Studio/Canvas/Ant 日期、时间、列表及面板输入；搜索/顺序/颜色、STOP/取消、权限、历史/重入、合成 composition、冻结缩放/主题/回焦 | 未运行 |

首批已执行静态检查：28 个生产/草稿/夹具文件、28 段脚本语法、5 个 Vue 模板、5 段样式、354 个本地引用和 9 次 Node 语法解析；8 份测试草稿包含 99 个声明、163 个计划场景，均未运行。19 locales × 23 keys 与既有 locale 集合一致；5 份专项文档的 98 个本地链接（其中固定上游来源 26 个）及真实文件名大小写核对通过。这些数字仅代表首批；续接为 47 文件和 15 草稿，详细静态结果与 181 声明/306 计划场景见 [新批记录](SHEET-13-validation-controls.md#sheet-13-checkbox-feedback-dropdown-2026-11-28)。固定来源的文件名是 `ListDropDown.tsx`，已纠正旧记录的大小写。限定 `git -c core.whitespace=cr-at-eol diff --check` 首批通过；此前强制关闭 autocrlf 的检查把 CRLF 错报为尾随空白，未据此改写换行。

上述结果只属于静态语法、SFC 模板/样式、本地引用、locale、来源/文档链接和 diff 检查。没有测试通过、类型通过、构建通过、浏览器通过或 Office 文件样本通过记录。浏览器草稿默认 Canvas2D；合成 composition 不代表 Windows IME 验收。

<a id="sheet-13-validation-cell-input-2026-11-28--仍需推进"></a>

### 仍需推进

- 复选框 Canvas Ant 勾选、验证输入提示/无效标记、公开 show/hide 和共享动态/命名源已写入，均未验收，见 [续接记录](SHEET-13-validation-controls.md#sheet-13-checkbox-feedback-dropdown-2026-11-28)。checkbox 默认填值/自定义值迁移、完整普通键入/粘贴/填充、API、结构编辑及协作仍需推进。
- INDEX authoring 和候选数字格式已在 [后续专项](SHEET-13-validation-query.md#sheet-13-list-source-index-numfmt-2026-11-28) 落盘，仍未验收；完整数组/spill 与 Worker 大源计算继续推进。共享 Facade 的规则/候选 View 掩码由主任务接线，不能由控件静态结果推断全局权限验收。
- [标签自动行高/列宽与旋转/缩进](SHEET-13-validation-query.md#sheet-13-validation-tag-dimensions-2026-11-28)以及[内联缓存/Rust 查询/Ant 虚拟 UI](SHEET-13-validation-query.md#sheet-13-validation-list-cache-query-2026-11-28)已在后续落盘，仍未验收；完整动态来源求值/依赖 epoch、两后端和真实大样本/取消/内存/传输基准继续推进。
- XLSX 及独立 Office 样本保真/往返，真实 Windows IME、焦点恢复、主题、权限与协作。原生快照重开草稿不能替代文件验收。

单格日期和小型命令计划仍在可测试的 TypeScript 服务域；Canvas 负责内容绘制，Ant 负责可替换控件。此首批没有新 Worker/WASM buffer/lease 协议；后续查询增加了协议 2 的必需导出，接口与预算见[查询专项](SHEET-13-validation-query.md#sheet-13-validation-list-cache-query-2026-11-28)，首批静态结果不覆盖该追加。未新增商业 SDK 或项目外服务，未实测性能，不声称优化或达标。本批结果不能替代 Sheets/Docs/Pro 的完整范围。
