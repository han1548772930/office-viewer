# Sheets 数据验证规则、列表值与 Office 来源

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-13 数据验证进度记录](#sheet-13-data-validation)
- [SHEET-13 列表 JSON 兼容与动态溢出来源](#sheet-13-list-json-and-spill-2026-11-30)
- [SHEET-13 多选列表 CSV 校验](#sheet-13-list-multiple-csv)
- [SHEET-13 原生列表来源与公式计算时间](#sheet-13-native-validation-lists-and-clock-2026-11-30)

<a id="sheet-13-data-validation"></a>

<a id="sheet-13-data-validation--sheet-13-数据验证进度记录"></a>

## SHEET-13 数据验证进度记录

状态：部分实现，功能未验收。基线为 `dream-num/univer@eaf4cfa04fabdbcfc922c692f3450459f8a29546`，公开行为按 2026-11-20 可访问的 Univer Sheets 数据验证文档 v1.4.0 核对。

2026-11-27 快捷入口核对与 CSV 小修见 [快捷下拉与快捷日期](SHEET-13-validation-controls.md#sheet-13-quick-dropdown-date)；2026-11-28 日期/time/duration、单/多选 Canvas 控件、标签和完整规则面板 owner/事务已写入，见 [完整控件记录](SHEET-13-validation-controls.md#sheet-13-validation-cell-input-2026-11-28) 与 [日期实施记录](SHEET-13-validation-controls.md#sheet-13-date-picker-entry-plan)。本轮运行检查全部后置，以下历史通过记录不覆盖本轮差异。

2026-11-27 续接已写入 Ant Checkbox 单主格切换、prompt/无效标记与反馈、同名公开 show/hide dropdown operations、共享动态/命名源及完整 View reader；见 [复选框入口证据](SHEET-13-validation-controls.md#sheet-13-checkbox-entry-review) 与 [本批实现及草稿](SHEET-13-validation-controls.md#sheet-13-checkbox-feedback-dropdown-2026-11-28)。默认候选现为 1/0；新增/扩展空格初始化和操作数迁移已进入同一规则/cells 事务，并接入有界 Worker/Rust、异步 owner/进度/取消，见 [联合事务专项](SHEET-13-validation-controls.md#sheet-13-checkbox-rule-cells-worker-2026-11-28)。后续 [INDEX 创建及源 numfmt](SHEET-13-validation-query.md#sheet-13-list-source-index-numfmt-2026-11-28) 已接单/多选、地域/日期系统、来源颜色及实际命令草稿。全部仍未验收，大列表源 Worker、数组/spill 和标签完整布局尚待推进。

多选列表的 CSV 校验、固定版 JSON 表示差异及已落盘但未验收的多选弹层/标签见 [多选列表证据](SHEET-13-validation-rules.md#sheet-13-list-multiple-csv)。本轮草稿未运行，未验收。

<a id="sheet-13-data-validation--参考依据"></a>

### 参考依据

**数据页与画布取区（待统一测试）：** 固定版 `sheets-data-validation-ui/src/menu/schema.ts` 注册管理与添加两个子项；`sheets-data-validation/src/utils/create.ts` 的默认规则为 decimal/equal/100。工作台的 Data/RULES 菜单与规则列表的添加操作共用创建和按 ID 编辑路径。对照 `DataValidationDetail.tsx` 的 RangeSelector，本地以同工作表 Canvas 选区加显式确认回填草稿：应用范围保留多个矩形，列表源和比较操作数接受单一连续引用。取消不改草稿，切换工作表关闭面板。本地编辑规则采用显式应用，与上游回调提交时机不同；焦点、明暗主题、实际拖选、跨表来源和 Office 互操作尚未验收。

**2026-11-22 续作，待统一验证：** 对照固定提交 `packages/sheets-data-validation-ui/src/menu/dv.menu.ts`、`views/components/DropdownPresets.tsx` 及 `commands/commands/data-validation-ui.command.ts`。Insert/CELL 的复选框与日期分别使用 split 主动作和分类清除；下拉菜单含三列预设、编辑与清除。`QuickDropdownPicker.vue` 用 antdv-next Button/Divider 与主题 token，窄屏 More 复用相同命令参数。工作台一次将全部选区 ranges 交给 `sheet.command.set-data-validation` 或 `sheet.command.clear-quick-data-validation`；清除下拉同时匹配 list/listMultiple。编辑下拉、编辑日期先创建规则再以该规则 ID 打开详情。中文和英文预设文案已接入；其它语言的本地化、焦点、真实多选区、XLSX 往返与受保护主体留待统一测试，未验收。

- 固定版菜单注册：`packages/sheets-data-validation-ui/src/menu/schema.ts`，规则面板入口位于 RibbonDataGroup.RULES；快速复选框、下拉和日期入口属于 RibbonInsertGroup.CELL。
- 固定版命令入口：`packages/sheets-data-validation-ui/src/commands/commands/data-validation-ui.command.ts`，快捷规则绑定当前选择并转发至统一数据验证命令。
- 固定版规则服务：`packages/sheets-data-validation/src/commands/commands/data-validation.command.ts`、`models/rule-matrix.ts`、`services/dv-validator.service.ts` 和 `validators/`。覆盖规则/范围更新、选区冲突、单元格写入、复选框默认值和公式验证。
- 固定版工作台装配：`examples/src/sheets/mount.ts` 注册 `UniverSheetsDataValidationPreset()`。
- 官方公开行为：`https://docs.univer.ai/zh-CN/guides/sheets/features/data-validation` 列出数字、整数、文本长度、日期、复选框、单/多选下拉与自定义公式；规则选项包含空白策略、下拉显示、输入提示、错误提示和 STOP/WARNING/INFO。

<a id="sheet-13-data-validation--本地实现"></a>

### 本地实现

- 领域模型在 `packages/office-studio/src/domain/model.ts` 的 `SheetDataValidationRule`，按工作表保存稳定 ID、类型、0 基范围、条件公式、错误策略、提示和列表呈现选项。
- 引擎在 `packages/office-studio/src/features/sheet-validation/validation-engine.ts`。实现整数、小数、日期、时间、文本长度、复选框、内联/区域来源单选与多选列表、自定义公式；实现规则范围覆盖替换/清除、日期系统、错误消息及选区结果查询。
- `sheet.command.set-data-validation`、`sheet.command.clear-data-validation` 和 `sheet.command.set-range-values` 在 `packages/office-studio/src/api/office-studio.ts` 注册并进入按工作簿隔离的历史。注册值命令对整批新值预检，STOP 失败时不会提交部分值或创建历史。
- `FWorksheet` 与 `FRange` 在 `packages/office-studio/src/api/facade.ts` 提供设置、查询、清除、范围错误查询和列表选项查询。Facade 批量写入也预检，不绕过工作表规则。
- Data Ribbon 在 `packages/office-studio/src/components/spreadsheet/sheet-ribbon.ts` 打开实际规则面板。`SheetDataValidationPanel.vue` 配置类型、操作符、公式/边界、列表项/颜色/顺序、空值、下拉、showTime、错误及输入提示，经完整列表 owner 和统一规则事务保存。日期、列表及复选框使用绑定真实主格的 Ant 覆盖层和 typed 内容命令；输入提示和无效反馈使用 Ant Popover/Alert，角标沿 Canvas 绘制。共享动态源和显式下拉操作已接线，均未验收。
- `ExcelWorkbench.vue` 在直接键入、文本/TSV 粘贴和清除操作前检查整批变更。STOP 拒绝写入并显示错误；WARNING/INFO 允许变更并显示相应消息。API 写入的 WARNING/INFO 仍可通过 Facade 错误查询获得明细。
- `excelViewAdapter.ts`、`workbookNormalizer.ts` 和 workbook 输入归一化保留规则字段。Rust `office-writer/src/xlsx_validation.rs` 写出 SpreadsheetML `dataValidations`、多范围、比较类型、列表、复选框、公式、下拉和提示/错误设置。AutoFilter 仍由原 `xlsx_filter.rs` 路径写出。
- `office-parser` 将 `rxls::Sheet::data_validations()` 映射为稳定的 `dataValidations` DTO。XLSX sidecar 按 workbook relationship 定位 worksheet，补回 `showDropDown`（包含 OOXML 反向语义）和 `errorStyle`，按 range 与 rxls 读回规则配对；不支持、坏范围和未能配对的规则进入 parser warnings。

<a id="sheet-13-data-validation--list-color-preservation-review"></a>

<a id="sheet-13-data-validation--2026-11-27-管理入口保留列表颜色"></a>

### 2026-11-27 管理入口保留列表颜色

状态：已写入修复及浏览器草稿，运行验证后置，SHEET-13 保持未验收。

固定 v1.6.0 来源：

- [DataValidationDetail.tsx](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-data-validation-ui/src/views/components/DataValidationDetail.tsx) 的 `baseRule` 保留 `formula1/formula2`；`handleChangeType` 在 LIST 与 LIST_MULTIPLE 之间保留规则设置，切到其它类型时重置条件公式。
- [ListFormulaInput.tsx](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-data-validation-ui/src/views/components/formula-input/ListFormulaInput.tsx) 用 `formula2.split(',')` 读取内联与引用列表的颜色，引用选项颜色更新写回 `newColors.join(',')`，修改引用公式时同样携带 `formula2`。颜色按选项索引对应，空颜色位置属于原数据。
- Data/RULES 根入口仍为 `sheet.menu.data-validation`，order 0、grid r1c1，管理子项 order 0、添加子项 order 1；classic 沿同一分组顺序。此前将两个子项均写为 0 的记录已按固定 schema 修正，默认添加链沿用上文依据。

本地 [SheetDataValidationPanel.vue](../../packages/office-studio/src/components/spreadsheet/SheetDataValidationPanel.vue) 已读取既有 `formula2`，但保存草稿只为比较规则和自定义复选框写出第二个操作数，导致编辑列表范围后删除原颜色。现有对象构造补一项：当前与原规则都属于 list/listMultiple 时保留原 `formula2`，包括单选与多选互换；原本没有颜色时保持缺省，整数的 `10` 和复选框的 FALSE 不成为颜色。生产增量 +1 行，无新增 helper、模型、命令、Facade、Worker 或 WASM 协议。

2026-11-27 接线为 `apply → createSheetDataValidationRule → sheet.command.replace-data-validation → commitWorkbook/replaceSheetDataValidationRule`。2026-11-28 已拆出规则 planner/命令适配和完整列表 owner，在规划、mutator、prepareView 校验原/新完整范围 View/Edit、模型、用户与历史，保留原规则 ID/metadata/源和无关内容。本地仍采用显式应用，上游按回调提交。面板反馈已迁移 Ant Alert，输入增加 TextArea 与 ColorPicker/顺序编辑；新批运行验证后置，见完整控件记录。

原 [sheet-format-painter.browser.test.js](../../packages/office-studio/tests/sheet-format-painter.browser.test.js) 追加 2 个 `test.each` 声明、16 个计划场景，复用真实 ExcelWorkbench/Studio、命令和原 `painterFixture`，未新增 fixture 或生产测试入口：

- classic/grid × list/listMultiple × 内联/引用，共 8 例：范围编辑、主题切换保留 Ant 输入焦点与草稿、列表类型互换、颜色字符串/空位置/ID/metadata、两次独立编辑历史、撤销重做与内部快照重开。
- classic/grid × 整数/自定义复选框/无色单选/无色多选，共 8 例：转换为列表后不写入数字、布尔第二操作数或默认 `10` 颜色，并记录一次转换历史。

上述 2026-11-27 小修仅读取固定源码、本地实现和 diff，没有运行验证。2026-11-28 逐项颜色/顺序编辑、Canvas 标签和单/多选控件已有生产接线及草稿，未运行；真实 Office 颜色往返、Windows IME、回焦、明暗主题和两种后端仍未验收。内部快照重开草稿不构成 XLSX 导出重开证据。

<a id="sheet-13-data-validation--validation-tag-dimensions-continuation"></a>

<a id="sheet-13-data-validation--2026-11-27-标签候选与自动尺寸续接"></a>

### 2026-11-27 标签候选与自动尺寸续接

[标签、候选颜色与自动尺寸专项](SHEET-13-validation-query.md#sheet-13-validation-tag-dimensions-2026-11-28)记录固定单/多选 widget、layout 与 interceptor 契约。本地绘制及自动行高/列宽已共用 CSV/canonical label/颜色、换行、grapheme、旋转、缩进和缩小布局；arrow/text 的候选底色为派生层，列表格不向邻格溢出。规则、来源、继承样式及表过滤变化会失效受影响的稀疏行，修改共享 worksheet 前复制其尺寸对象，保留旧历史。

主动尺寸 API 与 standalone caller 已接候选和继承样式；后者捕获用户、区域及上下文 generation，读取/准备期间切换丢弃旧候选，发布后的通知、弹窗和延迟焦点也检查同一上下文。真实 Facade 的 24pt/90° 标签自动列宽按独立几何预期 68px，并有撤销重做/内部重开草稿；standalone 无 ID、引用源、getter/测量/准备/发布重入草稿使用 effectScope/shallowReactive 并释放 watcher，均未运行。

本子任务静态文件集为 76 文件、76 脚本、7 模板、7 样式、664 处本地引用、25 次 Node 语法解析；24 份 JS 草稿共 319 声明/541 计划例，运行 0。入口增量 0，公共模型与 Worker/WASM 协议本批无增量。共享 Studio 的 currentUserId、adapter 的 tables 上下文、完整数组/spill、跨 revision 缓存、大列表 Rust/Worker 求值/索引/取消/预算及真实 Office/性能仍未完成或未验收，不提升 SHEET-13 状态。

<a id="sheet-13-data-validation--验证"></a>

### 验证

以下为历史执行记录；2026-11-27 新增命令及浏览器草稿均未运行。

- `node --experimental-strip-types --test packages/office-studio/tests/sheet-validation-engine.contract.test.js packages/office-studio/tests/office-api.contract.test.js packages/office-studio/tests/sheet-ui-ribbon.contract.test.js`：20/20 通过，包含更新规则后保留未覆盖区域的回归。
- `pnpm.cmd --filter @office-studio/office-studio check:types`：通过。
- `pnpm.cmd exec playwright test --config tests/browser/sheet-toolbar.playwright.config.ts`：7/7 通过。验证 Data Ribbon 面板创建整数/比较规则、有效键入、STOP 拒绝且保留原值、内联下拉候选输入，以及模型保存/重开后下拉候选保留。
- `cargo test --manifest-path crates/office-writer/Cargo.toml`：39/39 通过，包含新写出模块测试、原 AutoFilter 测试和 DOCX run formatting 测试。
- `cargo fmt --manifest-path crates/office-parser/Cargo.toml -- --check`：通过。
- `cargo test --manifest-path crates/office-parser/Cargo.toml`：8/8 通过。真实 XLSX writer fixture 覆盖基础验证 DTO、公式/范围/提示/错误字段、多范围列表、下拉反转及 INFO 样式映射；sidecar 单元测试覆盖边界和坏范围诊断。

<a id="sheet-13-data-validation--未完成与未核实"></a>

### 未完成与未核实

- parser 的 round-trip fixture 由本地 `rxls` writer 生成，并修改 worksheet XML 来覆盖其 writer 未暴露的 OOXML 属性；尚未用 Excel、LibreOffice 或独立 XLSX 读取器验证第三方文件及导出文件往返。
- SHEET-13 仍未验收。公式引擎/UI 覆盖和结构编辑、协作验收缺口见上文及功能对齐清单。
- 本地公式求值能力少于 Univer 完整公式引擎；跨表/命名范围、复杂相对/绝对引用及公开函数覆盖仍需扩展样本和边界测试。
- 日期/time/duration 控件、列表搜索/彩色标签、单/多选弹层、规则面板事务、Ant Checkbox 切换、验证提示/无效标记、共享动态/命名候选、公开 show/hide dropdown operations，以及 checkbox 规则填值/迁移的联合事务和有界 Worker/Rust 已写入但未验收；后续 INDEX authoring、候选 numfmt 和 source 颜色见 [专项](SHEET-13-validation-query.md#sheet-13-list-source-index-numfmt-2026-11-28)，标签绘制/自动尺寸与两个 caller 见 [尺寸专项](SHEET-13-validation-query.md#sheet-13-validation-tag-dimensions-2026-11-28)。完整数组/spill、跨版本缓存、大列表源 Worker 及标签自动尺寸的真实交互、两后端/Office/性能验收仍需推进。CSV 与固定版 JSON 保持明确协议差异。
- 没有为规则修改/数据写入组合开展大范围结构编辑、行列移动、筛选隐藏、权限与协作资源变换验收。SHEET-13 保持未验收。

---

<a id="sheet-13-list-json-and-spill-2026-11-30"></a>

<a id="sheet-13-list-json-and-spill-2026-11-30--sheet-13-列表-json-兼容与动态溢出来源"></a>

## SHEET-13 列表 JSON 兼容与动态溢出来源

2026-11-30 核对固定 Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。本批涉及既有数据验证入口，新增 Ribbon 和上下文根入口均为 0。

同日已续接 [XLSX 原生列表来源与公式计算时间](SHEET-13-validation-rules.md#sheet-13-native-validation-lists-and-clock-2026-11-30)。下文的 Excel 内联回退和公式共享会话是该续接前的实现记录。

<a id="sheet-13-list-json-and-spill-2026-11-30--对照与实现"></a>

### 对照与实现

| 固定源码 | 可观察行为与本地链路 |
| --- | --- |
| [serializeListOptions / deserializeListOptions][sheet-13-list-json-and-spill-2026-11-30--upstream-codec] | 快捷创建、规则面板修改后的内联候选和发生变化的多选单元格采用字符串 JSON 数组。规则、面板、Canvas 标签和验证共读 JSON、旧公式包裹 CSV 或旧多选单元格 CSV；前端解析 DTO 保留原值。空选择继续提交空文本，导入的空 JSON 数组按 `allowBlank` 判断。 |
| [ListValidator][sheet-13-list-json-and-spill-2026-11-30--upstream-validator]、[来源缓存][sheet-13-list-json-and-spill-2026-11-30--upstream-cache] | 列表验证、表格标签、弹层或 Facade 请求动态候选时，沿共享公式会话读区域、名称、IF/CHOOSE/INDIRECT/OFFSET/INDEX 与计算数组。范围读保持行优先顺序，覆盖当前溢出行列、工作表格式、完整范围 View 和隐藏的嵌套依赖。单次源读取共享求值缓存和计算时间。 |
| [dropdown-manager.service.ts][sheet-13-list-json-and-spill-2026-11-30--upstream-manager]、[ListDropDown.tsx][sheet-13-list-json-and-spill-2026-11-30--upstream-dropdown] | 单选接受后关闭，多选接受后保持打开。现有 Ant 控件通过类型化命令写值，拒绝时保留弹层与错误反馈，成功后重建多选会话，关闭时恢复当前宿主焦点。旧 CSV 的相同选择沿用原值，选择变化进入一次内容历史，撤销恢复原 CSV，重做还原 JSON。 |

多选的候选顺序、颜色和原文字由列表选项决定，数值形状的标签和看似公式的标签仍以单元格文本存储。规则面板的批量输入框继续接受转义 CSV。旧内联规则在只改颜色或其他属性时保存原 `formula1`。

范围来源通过稀疏模型的单元格及实际相交的溢出范围读取。共享公式会话在预览中省略全工作簿静态依赖图，候选读取使用原生求值、循环计算、权限检查和派生范围预算。数组表达式可直接供列表使用，`A1#` 在公式缩为标量时拒绝残留的溢出尺寸。

XLSX 将 JSON 内联候选投影为 Excel 引号字符串，现有验证 sidecar 保留原文本、类型和调色板。Excel 内联来源无法完整表示带逗号、换行或超过 255 个 UTF-16 单位的选项，导出诊断为 `DATA_VALIDATION_INLINE_LIST_FALLBACK`。此类来源仍需可被 Excel 原生选中的区域投影，Excel 原生多选也待独立互操作验收。

<a id="sheet-13-list-json-and-spill-2026-11-30--验证草稿"></a>

### 验证草稿

- [选择命令、CSV 撤销与内部重开](../../packages/office-studio/tests/sheet-validation-input.contract.test.js)。
- [动态范围、无缓存溢出、缩小、整列稀疏来源与 View](../../packages/office-studio/tests/sheet-validation-source.contract.test.js)。
- [解析归一化、选择和空值语义](../../packages/office-studio/tests/sheet-validation-office.contract.test.js)及[XLSX 字面量和诊断](../../crates/office-parser/src/sheet_validation_roundtrip_tests.rs)。
- [Canvas 弹层、键盘、IME、搜索和 JSON 选择保存](../../packages/office-studio/tests/sheet-validation-cell.browser.test.js)。

已核对 22 个文件、8 段 TypeScript 语法、10 份 Node 脚本语法、1 个 Vue 模板及 10 个证据与固定源码链接，范围内的 `git diff --check` 通过。行为用例执行数为 0。

计算数组直接作为来源时按数组原值生成文字，源单元格数字格式仍需随计算结果传播。完整动态源依赖失效、跨命令的 volatile 计算版本、大来源 Worker/WASM 求值与前后性能数据仍待补齐。现有 Rust 查询任务负责候选集合搜索窗口。统一阶段执行行为、浏览器、XLSX 独立重开与性能验证。

[sheet-13-list-json-and-spill-2026-11-30--upstream-codec]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/basics/utils.ts
[sheet-13-list-json-and-spill-2026-11-30--upstream-validator]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-data-validation/src/validators/list-validator.ts
[sheet-13-list-json-and-spill-2026-11-30--upstream-cache]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-data-validation/src/services/dv-list-cache.service.ts
[sheet-13-list-json-and-spill-2026-11-30--upstream-manager]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-data-validation-ui/src/services/dropdown-manager.service.ts
[sheet-13-list-json-and-spill-2026-11-30--upstream-dropdown]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/views/dropdown/ListDropDown.tsx

---

<a id="sheet-13-list-multiple-csv"></a>

<a id="sheet-13-list-multiple-csv--sheet-13-多选列表-csv-校验"></a>

## SHEET-13 多选列表 CSV 校验

2026-11-30 续接补充了 JSON 读写和旧 CSV 原值保留。下文保留 2026-11-27 至 28 日的协议变更历史，当前接线见 [列表 JSON 兼容与动态溢出来源](SHEET-13-validation-rules.md#sheet-13-list-json-and-spill-2026-11-30)。

状态：2026-11-27 修正多选校验的 CSV 解析错接；2026-11-28 已写入专用列表内容命令、受控多选弹层、搜索/顺序/清除/重开态、Canvas 标签和规则项/颜色编辑，见 [完整控件记录](SHEET-13-validation-controls.md#sheet-13-validation-cell-input-2026-11-28)。新草稿均未运行，SHEET-13 未验收。固定来源为 `E:\rust_test\univer`，Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。

<a id="sheet-13-list-multiple-csv--固定版行为"></a>

### 固定版行为

[ListMultipleValidator](../../../univer/packages/sheets-data-validation/src/validators/list-multiple-validator.ts) 继承 ListValidator，并关闭普通字体渲染。[ListValidator](../../../univer/packages/sheets-data-validation/src/validators/list-validator.ts) 的 `parseCellValue` 使用 `deserializeListOptions`；单选比较完整标签，多选逐项校验，内联和引用候选均忽略大小写匹配。

[serializeListOptions / deserializeListOptions](../../../univer/packages/sheets/src/basics/utils.ts) 使用 JSON 字符串数组保存选项，读取时先解析 JSON，旧值才回退逗号拆分。固定版内联规则和多选单元格都使用这套 JSON 表示，不能把本地 CSV 声称为同一保存协议。

[dropdown-manager.service.ts](../../../univer/packages/sheets-data-validation-ui/src/services/dropdown-manager.service.ts) 的列表分支把多选值序列化后写入命中的单格，同时清除富文本和公式；多选保存返回 false，使弹层保持打开。重开时按忽略大小写匹配，把存值映射回候选的原标签。[ListDropDown.tsx](../../../univer/packages/sheets-ui/src/views/dropdown/ListDropDown.tsx) 点击候选会切换所选项，再按完整候选列表的顺序输出，去重并移除已不在候选中的项。多选默认值读取见 [list-dropdown/utils.ts](../../../univer/packages/sheets-ui/src/views/dropdown/list-dropdown/utils.ts)，标签绘制见 [dropdown-multiple-widget.ts](../../../univer/packages/sheets-data-validation-ui/src/views/widgets/dropdown-multiple-widget.ts)。

<a id="sheet-13-list-multiple-csv--本地协议与小修"></a>

### 本地协议与小修

[validation-engine.ts](../../packages/office-studio/src/features/sheet-validation/validation-engine.ts) 已有的 parser / serializer 服务于本地公式列表，协议如下。

| 数据位置 | 表示与调用 |
| --- | --- |
| 内联 `formula1` | `serializeValidationListItems(labels)`：逐项 CSV 转义后再包一对外层引号 |
| 多选单元格值 | 原始 CSV；序列化调用为 `serializeValidationListItems(labels).slice(1, -1)` |
| 解析多选单元格 | 先给原始 CSV 包一对外层引号，再传给 `parseValidationListItems`；parser 只移除这层公式包装，保留字段引号供 CSV 解析 |
| 引用候选 | `formula1` 使用 `=$A$1:$A$4` 等范围引用；由现有候选查询读取单元格值 |

例如单个 `Green, dark` 标签的单元格 CSV 为 `"Green, dark"`，公式列表为 `""Green, dark""`。直接把单元格 CSV 传给现有 parser 会误把字段引号当成公式包装移除，标签再次被拆为两项。

2026-11-27 把 `listMultiple` 分支的 `String(actual).split(',')` 替换为现有 parser，并在调用处说明包装层。逗号、转义引号和标签自身的首尾引号由同一 CSV 解析处理；单选仍比较整个标签，大小写归一化和逐项候选匹配沿用现有逻辑。这项历史校验小修没有新增 parser 或 JSON 兼容层；2026-11-28 的专用 planner/owner/UI 同样复用此 CSV 协议。

真实内容入口为 [sheet-cell-input-commands.ts](../../packages/office-studio/src/api/sheet-cell-input-commands.ts)，调用 [sheet-cell-input-command.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-input-command.ts) 的输入解析、权限和数据验证，再由统一提交写入工作簿历史。候选规则更新使用既有 Facade 数据验证命令。

<a id="sheet-13-list-multiple-csv--草稿与静态检查"></a>

### 草稿与静态检查

[sheet-quick-validation.contract.test.js](../../packages/office-studio/tests/sheet-quick-validation.contract.test.js) 新增两组真实命令草稿，分别从内联和区域引用候选开始。候选为 `Red`、`Green, dark`、`It"s blue`、`"Quoted"`，覆盖单个含逗号标签、单个含引号标签、标签自身带首尾引号、全部四项和大小写混合项。输入使用原始 CSV，直接调用 `sheet.command.commit-cell-input` 并检查实际存值与验证结果。

草稿还将候选更新为新内联规则，移除 `Green, dark` 并加入 `Approved`，检查现有内容变为非法、拒绝被移除标签且快照不变、接受新多项、规则和内容各一条历史、两次 undo / redo，以及原生 WorkbookModel 保存重开后保留新值和候选。原生重开不代表 XLSX 往返验收。

本轮仅静态复读生产差异、真实命令草稿、固定来源、文档链接和限定 `git diff --check`。测试、类型、构建、Rust/WASM、dev、浏览器与性能检查均后置，没有本轮运行通过记录。

<a id="sheet-13-list-multiple-csv--未完成与差异"></a>

### 未完成与差异

[SpreadsheetCanvas.vue](../../packages/office-studio/src/components/spreadsheet/SpreadsheetCanvas.vue) 已接专用 Ant 列表覆盖层，多选直接调用 typed 选择命令，按完整候选顺序序列化原始 CSV、去重、保持弹层并重建当前会话；单选完整标签按文本保存，重开恢复候选匹配态。存在此控件时旧 AutoComplete 候选为空，不再整段普通文字替换。实现及新契约/浏览器草稿见完整控件记录，尚未运行验收。

彩色标签绘制、搜索、清除、列表项颜色/顺序编辑与共享公式引用的动态/命名候选已写入；2026-11-27 续接见 [下拉操作与动态源记录](SHEET-13-validation-controls.md#sheet-13-checkbox-feedback-dropdown-2026-11-28)。标签自动尺寸、旋转/缩进、纯 INDEX authoring、完整数组/spill、候选数字格式和大源 Worker 仍需推进。本地 CSV 与固定版 JSON 数组有明确表示差异，未添加跨协议互操作。第三方 XLSX 样本、权限与协作、主题切换、焦点恢复、Windows IME 和大范围性能均未验收；SHEET-13 保持部分实现。

---

<a id="sheet-13-native-validation-lists-and-clock-2026-11-30"></a>

<a id="sheet-13-native-validation-lists-and-clock-2026-11-30--sheet-13-原生列表来源与公式计算时间"></a>

## SHEET-13 原生列表来源与公式计算时间

2026-11-30 续接固定 Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。既有快捷下拉、规则面板、Canvas 单选与多选、Facade 和批量验证继续共用 SHEET-13 的规则与历史事务。新增 Ribbon 根和上下文根均为 0。

<a id="sheet-13-native-validation-lists-and-clock-2026-11-30--xlsx-列表"></a>

### XLSX 列表

- 普通内联列表写入 Excel 引号字符串。复杂内联列表和含内联候选的多选列表使用隐藏的原生定义名称和 `veryHidden` 来源工作表。来源单元格保留逗号、换行和候选次序。颜色和编辑字段由已有验证扩展保留。[写入来源](../../crates/office-writer/src/xlsx_validation_sources.rs)
- 导入普通 XLSX 时，定义名称和区域公式恢复为引用，合法 Excel 引号字符串还原双引号。对项目生成的来源，名称携带多选类型和候选指纹。来源与命名匹配且无其他引用时恢复内联规则并回收来源表。若 Excel 修改来源内容，或其他公式继续引用来源，保留实际名称和工作表供原规则继续读取。[XLSX 规则](../../crates/office-parser/src/validation_sidecar.rs) · [来源回收](../../crates/office-parser/src/validation_list_sources.rs)
- 工作簿内已存储的 JSON 多选值仍以文本写入。Excel 原生下拉可以从来源区域选中一项，重新导入后项目按已知候选还原单项原文。兼容旧 CSV 的歧义值仍按可验证的旧选择解释。没有验证扩展时，项目生成的内联多选还可从定义名称恢复类型和选项。Excel 的标准列表控件按单项交互，动态引用规则的多选类型保真仍依赖验证扩展。

<a id="sheet-13-native-validation-lists-and-clock-2026-11-30--动态候选"></a>

### 动态候选

- 公式读取由现有求值会话接收当前工作簿的临时时间和随机种子。Canvas 候选、规则检查、单格命令、粘贴、填充、Facade 批量写入及其候选副本共用该上下文。计算输入变化仍用当前模型求值，工作簿快照中没有持久化时钟字段。[工作簿公式时钟](../../packages/office-studio/src/features/formula/workbook-formula-clock.ts) · [验证读取](../../packages/office-studio/src/features/sheet-validation/validation-value-read.ts)
- Worker 发布缓存时传递实际计算时间和种子，手工模式的内容变更和历史替换继承当前时钟。直接使用 NOW、TODAY、RAND、RANDARRAY、RANDBETWEEN 的验证规则可以使自动计算调度更新其候选。动态名称、间接自定义公式的完整失效策略和超大来源 Worker 求值仍待补齐。

<a id="sheet-13-native-validation-lists-and-clock-2026-11-30--测试草稿与剩余验收"></a>

### 测试草稿与剩余验收

- [二进制往返草稿](../../crates/office-parser/src/sheet_validation_roundtrip_tests.rs)覆盖普通 XLSX 字面量、复杂原生区域、颜色、多选值、移除项目扩展、改写来源及外部引用保留。
- [提交与历史草稿](../../packages/office-studio/tests/sheet-validation-input.contract.test.js)覆盖 Excel 单项含逗号、旧 CSV 歧义、RANDARRAY 命令间稳定、源修改、Facade 写入和手动历史。

本批静态核对 29 个文件、16 段 TypeScript 语法、2 份 Node 脚本、1 个 Vue 模板、8 个 Rust 文件、871 个本地模块引用和 36 个本地或固定源链接。限定 `git diff --check` 通过，行为用例执行数为 0。

实际 Excel 或 LibreOffice 保存后独立重开、命令间 Worker 发布、输入法、主题、超限错误和性能仍待统一运行验证。

<a id="sheet-13-onlyoffice-selection-batch-2026-12-04"></a>

## 2026-12-04 ONLYOFFICE 数据验证选区与相同设置批量编辑（未验收）

本批一次补选区识别、草稿、批量应用、权限、历史、Facade和Office文本长度，不新增独立验证引擎。固定来源：web-apps `f79972a400c3a696490094961772d1f86fac1b82` 的 `apps/spreadsheeteditor/main/app/controller/DataTab.js:447–487`，`view/DataValidationDialog.js:168–173,187–240,407–447`；onlyoffice-web-comp `99dbe255893b82fba46b82b337c571eb7d41f668` 内9.4.0 build129 Cell SDK `sdk-all-min.js:2083,2143` 的 `Qsj/NGj` 导出，`sdk-all.js:9174–9175,9947,9972–9977,11174–11175` 的 `x7g/adf/yva/Tbk/isEqual/TOk/HLf`。

上游实际行为：多种验证设置选区提供继续/取消；只有部分单元格有规则时提供扩展/新设置/取消。查询函数选择已有或空参数，不在打开窗口时删除作者规则。“应用到相同设置”通过Tbk/isEqual获取所有匹配区域，TOk只改变临时选区；最终HLf/yva才提交设置和历史。提示/错误标题上限32，正文255。

入口分类：沿用数据验证常驻根1个，不新增Ribbon根/上下文根；面板新增“编辑选区”1个管理入口；混合选择2个动作、部分覆盖3个动作（二者互斥），以及“应用到相同设置”1个复选项。原规则列表、快速日期/复选框/列表扩展入口和Canvas输入保留；本计数只针对本专题新增子入口，不代表功能完成率。

生产链路：

- [选区服务](../../packages/office-studio/src/features/sheet-validation/validation-selection.ts)用矩形差集区分empty/uniform/partial/mixed，整列不展开单元格；规则签名忽略身份与范围，使用既有相对公式签名，保留颜色/渲染及未知扩展差异。草稿沿用真实来源身份，通过set命令裁剪覆盖并保留选区外原规则，不在打开/取消时写作者状态。
- [Ant面板](../../packages/office-studio/src/components/spreadsheet/SheetDataValidationPanel.vue)进入数据验证时读取选区；部分覆盖可扩展或使用新设置，混合规则需继续后编辑。相同设置复选项通过提交参数带入原命令，预览无内容历史。标题使用Input，提示/错误正文改为Input.TextArea，均位于Form并沿用主题token。既有单规则管理用replace，选区编辑用set，避免替换选区外原规则。
- [命令规划](../../packages/office-studio/src/features/sheet-validation/validation-rule-command.ts)扩展set/replace参数 `applyToMatchingRuleId?: string`；读取原始规则集合匹配全部范围，再走相同范围、公式、合并格和权限校验。匹配区域受预算约束，来源消失拒绝。所有匹配区域与新旧覆盖都须可读可写，不能只更新有权限的子集后宣称成功。
- [提交服务](../../packages/office-studio/src/api/sheet-data-validation-commands.ts)为复选框合并旧规则覆盖，使用原小范围/Worker初始化与迁移链路，一次提交所有规则与标量变化；撤销重做及公开保存复用现有工作簿历史与metadata。大复选框继续走既有Rust/WASM，选区分析为规则矩形域，不复制整张表或引入第二计算权威。
- [宿主](../../packages/office-studio/src/components/spreadsheet/use-sheet-data-validation-workbench.ts)绑定owner/revision/user/history；隐藏规则不作为选区种子或泄漏到面板，匹配能力核对完整范围。[Facade](../../packages/office-studio/src/api/facade.ts)新增 `FWorksheet/FRange.getDataValidationSelection`、`FWorksheet.updateMatchingDataValidations`，使用相同异步命令并捕获版本/用户/历史。
- [规则校验](../../packages/office-studio/src/features/sheet-validation/validation-engine.ts)对新写入或实际改动的标题/正文执行32/255限制；已有导入超长原文若未修改允许保留，不截断未知源数据。UI属性与命令校验同时存在。

适配差异：本地相同设置按相对引用语义比较，SDK isEqual直接比较公式文本；本地额外保留errorTitle、渲染模式、颜色及扩展差异，避免丢弃本项目能力。上游临时扩展画布选区，本地保留作者选区并在草稿/提交范围扩展；没有复制SDK/UI源码，无新增依赖或运行时，许可证记录沿用[参考规则](../ONLYOFFICE_REFERENCE_AND_PERFORMANCE.md)。选择中来源规则另有隐藏片段时不暴露该完整规则，仍可通过已有可授权范围命令独立设置；复杂规则片段语义须继续验收。

草稿：[选区/匹配/相对公式/长度](../../packages/office-studio/tests/sheet-validation-selection.contract.test.js)5个声明；[真实命令/Facade/checkbox/权限/历史/公开重开](../../packages/office-studio/tests/sheet-data-validation-commands.contract.test.js)新增2个；[宿主只读选择和完整权限](../../packages/office-studio/tests/sheet-data-validation-host.contract.test.js)新增1个；[浏览器批量应用](../../tests/browser/sheet-data-toolbar.spec.ts)新增1个。全部未运行。真实XLSX读写沿用既有dataValidations writer/parser，本批未新增格式或声称Office样本已验收。

静态：本批连同Solver增量18个TS/JS、880个相对引用零失败；2个Vue SFC及脚本解析、11个相对引用零失败；diff检查通过。未执行类型检查、测试、构建、Rust/WASM生成、dev、浏览器、Office往返或性能。大规则集合的主线程响应、交互焦点/输入法、多实例、源格式差异仍未验收；SHEET-13整体范围未缩减。

同轮补修：list/checkbox等不按应用格平移的公式规则，将实际formulaAnchor纳入相同设置签名，避免不同锚点的`=ROW()`被合并；批量匹配编辑要求新规则ID等于匹配来源ID，避免借匹配选项迁移另一当前规则。Facade的`updateMatchingDataValidations`同时携带捕获的expectedRulesSignature，规则集变化后拒绝应用。上述固定锚点与ID拒绝新增2个未运行草稿，选区契约文件由5增至7个声明。依旧只修改既有权威规则/事务，无新UI根或IO协议。
