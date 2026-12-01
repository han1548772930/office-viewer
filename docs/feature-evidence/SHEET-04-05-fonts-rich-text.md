# Sheets 字体、字号与富文本输入

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-04 / SHEET-05 富文本字体与 Canvas 编辑接线](#sheet-04-05-rich-text-font-editing)
- [SHEET-04 字体、字号与字号步进（待统一验证）](#sheet-04-font-family-size)
- [SHEET-05 原生输入范围与富文本编辑轨迹](#sheet-05-native-rich-text-input-2026-11-22)

<a id="sheet-04-05-rich-text-font-editing"></a>

<a id="sheet-04-05-rich-text-font-editing--sheet-04--sheet-05-富文本字体与-canvas-编辑接线"></a>

## SHEET-04 / SHEET-05 富文本字体与 Canvas 编辑接线

记录日期：2026-11-25。固定参考根 `E:\rust_test\univer`，Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。状态：**前端已补代码，未验收**。按用户安排，测试、类型检查、构建、Rust/WASM、浏览器、dev 和性能基准均后置；本记录没有任何运行通过结论。

本记录续接[字体与字号](SHEET-04-05-fonts-rich-text.md#sheet-04-font-family-size)、[颜色与重置](SHEET-04-formatting.md#sheet-04-color-reset)和[输入范围轨迹](COMMON-03-input-selection-axis-history.md)，不将入口数量、内部快照或测试草稿当作全部功能完成。

<a id="sheet-04-05-rich-text-font-editing--固定来源与入口计数"></a>

### 固定来源与入口计数

以下路径均相对固定参考根，未加入 Univer 商业 SDK 或改动参考仓库。

| 来源 | 核实的可观察契约 |
| --- | --- |
| `packages/sheets-ui/src/menu/schema.ts` 的 START / FORMAT | 字体组 11 个常驻根声明：第一行字体、字号、增大、减小共 4 项；第二行加粗、斜体、下划线、删除线、文字颜色、填充、边框共 7 项。classic order 与 grid 位置沿既有证据保持。 |
| `packages/sheets-ui/src/menu/font.menu.ts`、`menu/menu.ts`、`menu/utils.ts` | 字体/字号控件与字符开关、颜色状态，范围或编辑器光标的有效字体，工作簿/工作表/范围能力判断。 |
| `packages/sheets-ui/src/commands/commands/inline-format.command.ts` | 同一 Range 字体命令按输入上下文分派到整格或行内格式；`set-range-font-family`、`set-range-fontsize`、`set-range-font-increase/decrease`、`set-range-bold/italic/underline/stroke/text-color`，文字色恢复为 `reset-range-text-color`。 |
| `packages/sheets/src/basics/cell-style.ts` 的 `handleStyle()`、`mergeRichTextStyle()` | 整格字体变更也处理可见运行覆盖，不能让原 rich run 覆盖新整格样式；无关内容/扩展继续保留。 |
| `packages/sheets/src/commands/commands/set-style.command.ts`、`commands/mutations/set-range-values.mutation.ts` | 样式提交进入模型、筛除行和按文档隔离的内容历史。 |
| `packages/sheets-ui/src/controllers/editor/editing.render-controller.ts`、`packages/engine-render/src/components/sheets/extensions/font.ts` | Sheets 编辑器与 Docs 文字运行/布局的桥接，显示文字、输入、字体度量与绘制分层。 |
| `packages/docs-ui/src/services/selection/doc-selection-render.service.ts`、`packages/engine-render/src/scroll-timer.ts` | 捕获文字拖选在边界外持续按帧滚动，更新实际选区，结束手势时释放 timer；本地按编辑 clip 和 rich glyph extent 独立实现。 |

本批覆盖字体组中 **9 个可作用于行内文字的根入口**：第一行 4 项、第二行字符开关 4 项、文字颜色 1 项。填充与边框继续作用于整格，因此全组仍为 11 个根入口；文字颜色重置、下拉候选和固定别名不另计根入口。插件扩展新增 0 项、独立上下文根新增 0 项，overflow 重用原入口；本地局部 API 和草稿 operation 不是新增 Ribbon 按钮。上标/下标虽在固定命令文件出现，不属于本组 11 根项，完整扩展清点仍须继续。

<a id="sheet-04-05-rich-text-font-editing--模型命令api-与历史"></a>

### 模型、命令、API 与历史

- [sheet-cell-rich-text-style.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-rich-text-style.ts) 读取嵌套 `font` 和公开顶层别名，保留显式 false、链接、空运行和未知扩展。整格字符/字体/文字色变更同步相应运行覆盖；null 仅清对应作者字段，填充不覆盖运行字体。
- [sheet-cell-inline-format.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-inline-format.ts) 以原生输入的 UTF-16 范围轨迹顺序重放部分格式和后续文字插入。拆分运行时保留来源身份及无关数据；光标格式作为 typing 偏好，只应用到其后实际插入的文字。草稿撤销/重做跟随输入 journal，分支编辑丢弃旧未来。
- [sheet-cell-inline-format-command.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-inline-format-command.ts) 注册 `sheet.operation.format-cell-input` 与 `sheet.command.format-cell-rich-text`。编辑态 operation 核对工作簿/工作表、合并内容主格、保护、源会话、trace、选区和字体值，不直接发布内容；最终提交由[共享单格输入命令](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-input-command.ts)合成一次内容事务。
- [sheet-cell-edit.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-edit.ts) 的 `editSheetCellInlineText()` 保持已有 raw string 的文本类型，例如 General 下的文本 `123` 不因局部字体变更重新解析为数字。真正数字、Boolean 和公式不接受局部文字格式。原数字格式继续保留。
- [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 的 Ribbon、快捷键、公式栏与单元格输入共享命令及选区，读取运行混合态，保留弹层期间的输入会话并恢复原生选区。escape apostrophe 只在临时 Canvas view 前置一个无来源 ID 的运行，不写入领域内容。
- [Facade](../../packages/office-studio/src/api/facade.ts) 的 `FRange.setRichTextStyle(start, end, style)` 使用 raw-cell UTF-16 offsets，要求单格或完整合并范围，校验字段/代理对边界后仅修改字体运行；保留 value、dataType、display、numberFormat 和 metadata，不通过数字/日期输入解析。返回单格命令结果，经共享注册、权限和内容历史提交。
- 纯字体输入提交在原值、公式和规范化类型不变时不重新阻止已经存在的无效数据；真实内容变化仍按 stop/warning 验证。非法、取消和过期会话不能部分写入，草稿保留。输入 trace、typing、选区、焦点和滚动属于编辑视图，不应写入持久内容。

<a id="sheet-04-05-rich-text-font-editing--2026-11-27-增大减小字号续核"></a>

#### 2026-11-27 增大/减小字号续核

本轮核对字体组第一行第 3、4 项：增大字号、减小字号。两项是既有常驻根，grid 位于第 1 行第 6、7 列；未新增插件、上下文或独立 overflow 根。完整字体组仍为 11 根，本记录的行内入口范围仍为 9 根。

固定版 `packages/sheets-ui/src/commands/commands/inline-format.command.ts` 的 `SetRangeFontIncreaseCommand` / `SetRangeFontDecreaseCommand` 在编辑态读取 `menu/utils.ts` 的 `getFontStyleAtCursor()`；后者要求一个 textRun 包含完整选区。匹配到运行时按实际字号做单侧 ±1；跨运行选区匹配不到时，两项都把初始化的 `DEFAULT_STYLES.fs=11` 交给行内格式命令。这也适用于字号相同但属于不同运行的选区，不等同于给每段独立步进。

本地 `ExcelWorkbench.executeRibbon()` 已在 `finishEdit()` 之前交给 `runInlineFontFormatCommand()`，通过 `sheet.operation.format-cell-input` 将既有按钮/别名 ID、会话、UTF-16 选区、输入 trace 和格式草稿送入真实 planner。权限、过期源校验、光标 typing 和最后一次输入提交沿用既有实现；本轮未改工作台、Canvas 或注册协议。

修正 [sheet-cell-inline-format.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-inline-format.ts) 的现有字号步进分支：多个运行与选区相交时直接应用固定默认 11，替代原来的首个相交运行 ±1。单个运行内仍按有效运行字号步进；光标优先采用同位置的 typing 字号，连续增减继续累积 typing 偏好。整格字号、mark、颜色、模型和内容历史接口保持原有契约。

`font.menu.ts` 的字号状态在跨运行匹配不到时不更新；本地继续按全部选中运行显示混合态，应用 11 后显示共同字号。这项状态呈现差异保留并记录；绘图内文字、所有继承/主题字体和纯文本未生成 run 的编辑态仍须完整核验，不能据本轮分支推导全部等价。

补 3 个真实 planner 契约草稿，覆盖按钮和固定别名的局部范围、字号相同/不同的跨运行默认 11，以及连续光标增减和后续插入。另补 classic/grid 两个浏览器用例，读取真实活动字号，核对库输入焦点/原生选区、暂存期间模型与内容历史不变、最终一次提交及撤销重做。全部未运行，未新增运行通过结论。

<a id="sheet-04-05-rich-text-font-editing--布局canvas-与库输入桥"></a>

### 布局、Canvas 与库输入桥

[sheet-cell-rich-text-layout.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-rich-text-layout.ts) 按源区间切运行，使用实际运行字体、宽度和可变行高，供普通显示、旋转/缩小适应及[自动适应尺寸](../../packages/office-studio/src/features/sheet-workbench/sheet-auto-fit.ts)共用。[cell-text.ts](../../packages/office-studio/src/rendering/spreadsheet/cell-text.ts) 输出两渲染后端共用 DrawCommand；justify 分词保留前导空白。可选 glyphHeight 的非法数值回退到行高。

[rich-text-editor.ts](../../packages/office-studio/src/rendering/spreadsheet/rich-text-editor.ts) 产生编辑背景、运行文字、选区、光标及命中几何。按 grapheme 记录 UTF-16 offsets，行内 x 坐标懒测并设 128 项缓存上限；二分命中、视觉行 Home/End/上下移动及 contentWidth/contentHeight 共用此几何。该变更仅说明算法和缓存结构，不是实测性能优化结论。

隐式换行边界新增临时 `upstream/downstream` caret affinity：前一视觉行末尾与后一行开头可以共享 raw UTF-16 offset，pointer hit、光标绘制、Home/End、上下移动和光标可见性保留它们实际所在的行。连续 End 不跳到下一行，Home 返回当前行起点；native 文字/水平移动或会话重置清 view hint。该 hint 不进入领域、输入内容事务或持久历史，公开 offset-only hit 接口保留；复杂脚本和系统选择语义仍待实测。

[SpreadsheetCanvas.vue](../../packages/office-studio/src/components/spreadsheet/SpreadsheetCanvas.vue) 接入临时 richTextEditorCell/editSelection，在原场景末尾画编辑层，按可变行高扩大输入区域并保留冻结 pane 裁剪。填充柄命中优先；富文本鼠标拖选、双击选词、视觉行导航、wheel 与拖选滚动通过库持有的 native selection 回到共享输入桥。会话、工作表、zoom、取消、失活和卸载清理手势；焦点恢复后重新同步 selection。

[rich-text-editor-scroll.ts](../../packages/office-studio/src/rendering/spreadsheet/rich-text-editor-scroll.ts) 集中内容边界和拖选步进：捕获的鼠标停在可见编辑 clip 外时，独立 requestAnimationFrame 继续按实际帧时间滚动并重命中选区，达到内容边界或鼠标回到 clip 内停止；松开、pointercancel、失焦、会话替换、composition、zoom、失活和卸载取消帧。速度随越界距离增加，封顶 1200 CSS px/s，晚帧最多应用 64ms 位移，非法 extent/坐标得到有限结果；这些是本地选择，与上游 ScrollTimer 的边缘 padding/按帧 offset 有差异，需真实交互验收。该循环不依赖 GPU 初始化完成，也不修改内容历史。

编辑器仍使用 `antdv-next` AutoComplete / Input.TextArea，公式栏仍使用库输入。非 composing 时库输入文字、原生选区和 caret 透明，Canvas 绘制运行；select 内层背景也透明。组合输入时 Canvas 只画背景，库输入显示 native 文字/IME。Canvas 命中/选区/拖拽属于编辑器内核，不引入原生可替换表单、Table 或整页 contenteditable。颜色来自现有 ConfigProvider/token，显式运行颜色保留；字体弹层、明暗主题、焦点和真实输入法尚缺浏览器证据。

本批领域/命令/纯布局属于 Sheets feature 与 rendering；Vue 只装配输入、视图及命令。没有改 Worker/WASM 控制 DTO、lease、linear-memory 或 ntex 网络边界；未来大文本布局、批量样式与取消仍须按[计算标准](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)落到对应计算域并实测。

<a id="sheet-04-05-rich-text-font-editing--用例草稿与未验收范围"></a>

### 用例草稿与未验收范围

| 草稿 | 数量 | 计划覆盖 |
| --- | --- | --- |
| [sheet-cell-rich-text-rendering.contract.test.js](../../packages/office-studio/tests/sheet-cell-rich-text-rendering.contract.test.js) | 7 | 别名/继承、未知字段、显式 false、整格运行更新、颜色恢复、筛除与保护。 |
| [sheet-cell-inline-format.contract.test.js](../../packages/office-studio/tests/sheet-cell-inline-format.contract.test.js) | 14 | 运行拆分/身份、重置、无效轨迹、时间重放、typing、apostrophe、journal 分支、文本类型、验证和字号步进。 |
| [sheet-cell-rich-text-rendering.contract.test.js](../../packages/office-studio/tests/sheet-cell-rich-text-rendering.contract.test.js) | 15 | 运行宽度/行高、重复文字、grapheme、绘制/缩放、auto-fit、justify、命中/导航、滚动、主题/IME、懒测及共享偏移的视觉行 affinity。 |
| [sheet-cell-inline-format.contract.test.js](../../packages/office-studio/tests/sheet-cell-inline-format.contract.test.js) | 7 | 注册/API、取消/no-op、目标隔离、合并、权限、内容历史、内部快照重开与过期会话。 |
| [sheet-cell-rich-text-rendering.contract.test.js](../../packages/office-studio/tests/sheet-cell-rich-text-rendering.contract.test.js) | 5 | clip/内容界限、方向/距离/速度上限、静止鼠标连续步进/反向、帧时间/晚帧、非法值和隐藏 clip。 |
| [sheet-cell-inline-format.browser.test.js](../../packages/office-studio/tests/sheet-cell-inline-format.browser.test.js) | 12 | 真实库输入/Ribbon、公式栏、弹层焦点、Canvas 拖选/导航、数字外观文本、主题/替换宿主、静止鼠标滚动/取消后重入、重复 End/Home 行边界及 classic/grid 字号步进。 |

共 **60 个用例草稿，全部未运行**。[浏览器样本](../../packages/office-studio/tests/fixtures/sheet-rich-text-input.html) 保留 A1–D1 原样本，新增 E1 `A🙂BC` 混合字号、F1 `aa\nbb` 可变行高、E2 General 文本 `123`、G1 两段混合字号长文本及 H1 隐式换行样本。仅静态阅读了本批代码和草稿；没有声称这些用例通过。

- 默认/行列/theme/direct 组合、目录引用和选择性 reset、空白格来源与缓存重开基础已续作，见[默认样式证据](SHEET-04-formatting.md#sheet-04-default-style-inheritance)及其 58 个未运行草稿；family/size/mark null 恢复有效继承，无上层来源才回退 Aptos/11。本地默认与固定 Arial/11、完整范围主题/主题字体及 Office 映射差异仍保留。
- 富剪贴板、局部链接编辑、全部扩展字体属性、绘图内文字和跨宿主权限需要继续闭环，不以运行字段保留替代功能验收。
- 编辑态暂取消 justify、rotation、shrink，超长 center/right 行临时左对齐；复杂 shaping/BiDi、混合字号 baseline、wrap caret affinity、连续拖选滚动、popup 焦点和真实中文 IME 候选定位尚未完整核验。
- 两个渲染后端、实际浏览器输入、历史重开、真实 XLSX/Excel 独立往返及来源字体/扩展保真均未运行；内部快照能力不证明 Office 互操作。
- 长文本布局、整格大范围格式、Worker/WASM 取消/传输/内存、首屏/滚动/编辑/缩放没有同数据集测量，性能保持未验收。

后端及原生文件增量需求登记到[后端需求](../BACKEND_REQUIREMENTS.md)；Sheets / Docs / 全部 Pro 完整目标保持有效。

---

<a id="sheet-04-font-family-size"></a>

<a id="sheet-04-font-family-size--sheet-04-字体字号与字号步进待统一验证"></a>

## SHEET-04 字体、字号与字号步进（待统一验证）

记录日期：2026-11-23；2026-11-25 续作见[富文本字体与 Canvas 编辑](SHEET-04-05-fonts-rich-text.md#sheet-04-05-rich-text-font-editing)和[默认样式继承](SHEET-04-formatting.md#sheet-04-default-style-inheritance)。固定参考根 `E:\rust_test\univer`，Univer v1.6.0、提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。这份记录覆盖字体组第一行的四个入口，与 [第二行字体开关和颜色](SHEET-04-formatting.md#sheet-04-color-reset)、[边框](SHEET-04-formatting.md#sheet-04-borders)互补。仅完成源码复核、实现与用例编写，本批未执行测试、类型检查、构建、Rust/WASM 或浏览器；SHEET-04 保持“未验收”。

<a id="sheet-04-font-family-size--来源与入口"></a>

### 来源与入口

| 标签 | 字体组 classic 次序 | grid 位置 | 本项目命令 | 固定版入口及来源 |
| --- | --- | --- | --- | --- |
| 字体 | 1 | 1/1，跨 4 列，宽 180、最小 120 | `sheet.command.set-font-family` | `SetRangeFontFamilyCommand` / `sheet.command.set-range-font-family`；`sheets-ui/src/menu/schema.ts`、`menu/menu.ts` 的 `FontFamilySelectorMenuItemFactory`。 |
| 字号 | 2 | 1/5，宽 72 | `sheet.command.set-font-size` | `SetRangeFontSizeCommand` / `sheet.command.set-range-fontsize`；`schema.ts`、`menu/font.menu.ts` 的 `FontSizeSelectorMenuItemFactory`。 |
| 增大字号 | 3 | 1/6 | `sheet.command.increase-font-size` | `SetRangeFontIncreaseCommand` / `sheet.command.set-range-font-increase`；`schema.ts`、`font.menu.ts`。 |
| 减小字号 | 4 | 1/7 | `sheet.command.decrease-font-size` | `SetRangeFontDecreaseCommand` / `sheet.command.set-range-font-decrease`；`schema.ts`、`font.menu.ts`。 |

表中的短路径均相对固定参考根的 `packages`。四项属于 START / FORMAT 下的常驻根声明；overflow 是同一入口的替代呈现，本批不增加插件或上下文根入口。字体组共有 11 个现有根入口：本行 4 项、第二行 7 项。下拉字体与字号值不计作额外根入口，固定别名也不计为新功能。

固定版 factory 在 Sheets 外隐藏，禁用检查涉及工作簿编辑、工作表编辑/设置样式、范围 EditPoint，并允许行内编辑上下文。`packages/sheets-ui/src/commands/commands/inline-format.command.ts` 的四个 Range 命令根据编辑器焦点分派到整格或行内文本命令。`packages/sheets/src/commands/commands/set-style.command.ts` 的 `SetFontFamilyCommand` / `SetFontSizeCommand` 将 `ff` / `fs` 交给 `SetStyleCommand`，后者走范围 mutation、筛除行迭代和按 unitID 隔离的撤销重做。

`packages/sheets/src/facade/f-range.ts` 的 `setFontFamily(string | null)` / `setFontSize(number | null)` 直接调用 SetStyleCommand；公开注释明确 null 重置。固定 UI 字号输入 min=6、max=400，而这两个 Facade setter 没有 UI 数值收窄。`packages/core/src/types/const/const.ts` 的固定默认值为 Arial / 11。

<a id="sheet-04-font-family-size--本项目实现"></a>

### 本项目实现

`sheet-font-format-command.ts` 在已有 mark/color 动作上追加 family、size、size-step，并注册本地四个命令及上述四个固定别名。对象输入支持 `unitId`、`sheetId/subUnitId`、两种行列坐标的 `range/ranges`、可选 `primary: { row, col }`；原始字符串、数字、布尔值和 null 经同一输入归一化，已有开关的 raw boolean 合同保留。显式 null 范围、无效坐标、空字体和非法字号在修改之前拒绝。

字体接受非空字符串或 null，保留原始字体名称；字号接受有限正数或 null，保留既有 API 的非 UI 范围，例如 5、500 和小数。UI 仍通过 `RibbonEditableSelect.vue` 的 antdv-next AutoComplete 与 `confirmRibbonDraft` 限定字号输入 6–400，字体草稿选择现有配置中的字体；API 写入的自定义字体加入当前显示值。输入、Enter/Escape、失焦、外部属性同步和组合输入事件沿用统一可编辑选择器。

字号步进先读取活动单元格，再将一个确定字号应用于选区并集，重叠格只处理一次。UI 传入 `selectedKey` 对应主格；明确 API 范围未传 primary 时，使用最后范围的起点。显式 primary 必须是有效整数坐标并位于选区内；null、非对象、缺失坐标或选区外坐标拒绝整个操作。与固定命令相同，增大仅检查上界、减小仅检查下界：`500 → 499` 是减小字号，`500 → 400` 是增大字号；`399.5 → 400.5` 的增大行为也保留单侧检查，不能擅自改成双侧 clamp。

family/size 为 null 时仅扫描已有单元格，跳过筛除行，不新增稀疏空白。2026-11-25 已改为清直接/run 作者属性、屏蔽相应引用字段并恢复有效继承；没有上层来源才回退 Aptos / 11。非重置操作保留无关字体属性、样式、值、公式、缓存、metadata，并同步整格对应 rich-run 覆盖。model 和 standalone view 路径使用相同动作语义；Studio 合并工作表与本工作表表格的筛除行，保留手动隐藏行，提交时关闭公式重算。

`office-studio.ts` 通过同一注册项验证权限、提交模型和内容历史；`FRange.setFontFamily/setFontSize` 改为派发该命令。`ExcelWorkbench.vue` 的 dispatcher 使用统一字体注册表，原字体/字号局部 handler 已移除；稀疏 null 重置绕过直接枚举选区门槛。`src/index.ts` 导出 font action、command input/params、primary、range 和 mark 类型。成功但未改内容的命令返回 false，仍有通用 CommandExecuted 事件；不会添加内容历史。取消、非法和权限失败没有成功事件或部分模型修改。

工作台字体控件由当前选区反推；混合字号为空，字号步进仍依据活动格。内容历史按工作簿隔离，API 明确指定的非活动工作簿/工作表不因当前 UI 选择而改目标。字体/字号模型通过现有 `excelViewAdapter.ts` 与 XLSX writer 字体 registry 保存；保存快照后的重开及 Office 文件读写须分别验证。

<a id="sheet-04-font-family-size--用例与验证状态"></a>

### 用例与验证状态

新增 [sheet-font-properties.contract.test.js](../../packages/office-studio/tests/sheet-font-properties.contract.test.js) 25 组：固定别名、raw/object/null/false、两种坐标和显式非法范围、字体/字号参数、单侧步进边界、model/view 的值/缓存/metadata/richText 保留、百万行稀疏重置、筛除/手动隐藏行、default/no-op、活动格/多选/重叠、无效 primary 原子拒绝、保护、Facade 与注册事件、取消/非法输入、历史/快照重开、工作表/表格筛除合并和工作簿隔离。

新增 [sheet-font-properties.browser.test.js](../../packages/office-studio/tests/sheet-font-properties.browser.test.js) 13 组：AutoComplete 字体/小数字号提交、Canvas 保留、撤销重做/快照、Escape/失焦/非法草稿、混合选区步进、UI/API 数值范围、外部字体同步、全表 sparse null、取消和控件禁用、工作簿切换、筛除/隐藏行、活动输入草稿、grid overflow、合成 IME 键及 portal 明暗/RTL。仅已编写，未运行；合成 IME 事件不替代真实输入法验收。

本轮静态复核限定在本批文件及已协调的共享接线区段。统一验证时需要执行这些新用例、既有字体/颜色/边框回归、类型与构建、相关 Rust/WASM 和真实文件链路；编写用例及静态审阅不作为通过证据。

<a id="sheet-04-font-family-size--仍未验收的差异"></a>

### 仍未验收的差异

- 2026-11-25 已补 workbook/worksheet/行列/theme/direct 组合、目录引用/reset、空格输入/复制/格式刷/填充和来源持久基础，见[默认样式证据](SHEET-04-formatting.md#sheet-04-default-style-inheritance)。null 已参与继承；本地底层默认仍 Aptos/11，与固定 Arial/11 不同。完整范围主题、字体/CJK/复杂脚本及原生文件映射仍未完成或未验收。
- 2026-11-25 已补同一字体命令的行内范围/typing 草稿、整格运行覆盖、Facade 部分样式与 Canvas 编辑接线，见[续作证据](SHEET-04-05-fonts-rich-text.md#sheet-04-05-rich-text-font-editing)。复杂 shaping、真实 IME、富剪贴板、全部继承场景、浏览器和 Office 往返仍未验收，不能仅以运行保留计完成。
- 独立工作簿只读、设置样式权限与绘图内文字上下文仍需整体能力验收；当前工作表/范围编辑保护及 UI 禁用不能推导完整权限等价。
- 字体文件加载、字体回退/度量、真实中文输入法、每个语言与主题下的焦点、XLSX 导出/独立 Excel 重开、源主题字体及默认样式保真没有本批实测结果。
- 非重置大范围设置仍需 Worker/批量模型与取消路径。本批没有同数据集前后耗时、帧时间、主线程长任务、传输或内存基准，不声明性能优化或大样本达标。

<a id="sheet-04-font-family-size--2026-11-27-字体参数拒绝顺序续核"></a>

### 2026-11-27 字体参数拒绝顺序续核

继续核对上述四个字体根入口和固定版 `inline-format.command.ts` 的主格字号步进，再追踪本地 model/view 应用函数。固定版先读取主格组合样式、形成单一目标字号，再派发范围字体命令；本项目继续保留 6/400 单侧步进、显式 primary、筛除行、重叠去重和稀疏 reset 契约。

本地 `applySheetFontFormatCommand` 原先在检查字体动作和步进主格之前，就把选区已有单元格的命令式样式吸收到 `authoredStyle` 并写回组合样式。新建单元格的 `authoredStyle` 为 `{}`；非法字体、字号、步进方向或 primary 虽然抛出错误，直接 model 调用仍可能提前改变作者样式。此为参数拒绝顺序问题，不新增权限或数值范围规则。

现在字体分支先解析动作；字号步进只使用主格的独立副本吸收既有作者样式并读取真实组合字号，空主格按同一继承来源解析。动作有效后才逐目标吸收样式并应用字体；非字体开关、文字色和背景色路径继续沿用原逻辑。没有克隆整片选区、增加校验层或更改公开命令 ID、Facade、快照字段及 WASM 协议。原值、公式/cache、富文本、继承/null 和工作簿历史仍由原有链路处理。

既有 [合同草稿](../../packages/office-studio/tests/sheet-font-properties.contract.test.js)的非法动作、无效 primary、实际主格字号和 model/view 断言直接覆盖此顺序。追加 NaN/Infinity 拒绝场景和一个空主格继承字号、model/view 同步应用的回归草稿；全部未运行。该批不新增 Ribbon 根、子菜单或已验收项。没有执行合同、浏览器、类型、构建、Rust/WASM 或基准；运行拒绝原子性、编辑/撤销/保存重开、真实 IME 和 Office 仍保持未验收。

主任务同时把共享 `RibbonEditableSelect.vue` 的受控草稿从 `search` 改接 `change`，保留 `select → finish(source)` 和原有 Enter/Escape 组合输入守卫。[本地组件文档](../llm.md)的 AutoComplete FAQ 要求受控输入使用 change；安装的 `antdv-next/dist/auto-complete/index.js` 分开发出 change/search，`@v-c/select/dist/Select.js` 的点选先 triggerChange 再 triggerSelect。现有 [浏览器夹具](../../packages/office-studio/tests/sheet-font-properties.browser.test.js)补一条真实 Workbench 草稿：合成 compositionstart/update/input/end 期间保留受控文字且不提交，结束后 Enter 提交一次字号命令，随后字体建议点选只提交一次字体命令并归还画布焦点，数值/公式内容与历史边界保持。此为未运行的合成事件草稿，不能代替真实 Windows 输入法、主题/溢出和 Office 验收。

本次限定静态审查通过：生产 TS、两份既有测试 JS 与内嵌夹具脚本共 4 段语法、11 处相对导入、专项文档 11 条本地链接，以及 4 份文件的冲突标记和 diff 空白。合同声明由 25 条增至 26 条、浏览器声明由 13 条增至 14 条；这些为草稿数量，实际执行用例为 0，不提升功能验收状态。

<a id="sheet-04-font-family-size--2026-11-27-字号快捷键续修"></a>

### 2026-11-27 字号快捷键续修

固定版 `packages/sheets-ui/src/controllers/shortcuts/style.shortcut.ts:66–82` 为增大、减小字号注册 `SetRangeFontIncreaseCommand` / `SetRangeFontDecreaseCommand`，绑定 `CTRL_COMMAND + SHIFT + PERIOD/COMMA`；`shortcuts/utils.ts` 使用 Sheets/输入编辑器焦点并排除普通绘图的 `whenSheetFocusedInlineFormat`。`packages/ui/src/services/shortcut/keycode.ts:97–99、172–173` 定义逗号 188、句号 190 和显示字符；`shortcut.service.ts:405–428` 按 keyCode 和 Ctrl/Cmd、Shift、Alt 形成 binding。参考版本和提交与本文开头一致。

本地 [字体快捷键匹配](../../packages/office-studio/src/features/sheet-workbench/sheet-font-format-command.ts)此前仅支持加粗、斜体、下划线和删除线；现在增加 Ctrl/Cmd+Shift+句号/逗号，优先使用既有 keyCode 190/188，并接受 `.`/`>`、`,`/`<` 字符。保留 Shift 要求，以及 Alt、组合输入、229 和已处理事件守卫。[Ribbon 字号按钮](../../packages/office-studio/src/components/spreadsheet/sheet-ribbon.ts)增加与固定字符映射一致的 `Ctrl+Shift+.` / `Ctrl+Shift+,` 提示，classic 顺序、grid 1/6 和 1/7、显隐和禁用契约保持。沿用本地其他字体快捷键同时识别 Ctrl 或 Cmd 的方式，未增加平台探测；Mac 原生键盘与全部布局尚未验证。

[ExcelWorkbench](../../packages/office-studio/src/components/ExcelWorkbench.vue)已有画布/输入桥焦点限制，匹配后仍走 `executeRibbon → runInlineFontFormatCommand / runFontFormatCommand`。非编辑态复用活动格字号、多选/筛除/保护、统一命令和工作簿历史；文本编辑态复用 `sheet.operation.format-cell-input`、原生选区和草稿，仅 Enter 提交内容历史。未新增公开 API、事件字段、模型字段、UI 控件或 Worker/WASM 协议；四个字体根及字体组 11 根保持，本批根入口增量为 0。

[字体合同草稿](../../packages/office-studio/tests/sheet-font-properties.contract.test.js)追加一条真实 helper 与命令动作断言，涵盖 Ctrl/Cmd、shifted/unshifted 字符、固定键码优先、Alt/IME/229/已处理事件和原删除线；声明由 26 条增至 27 条。[UI Ribbon 合同草稿](../../packages/office-studio/tests/sheet-ui-ribbon.contract.test.js)追加提示、位置、派发及无工作表/无编辑权限断言，保留主任务的 LEFT/MID/RIGHT/VALUE/WEEKDAY 函数派发断言。[字体浏览器草稿](../../packages/office-studio/tests/sheet-font-properties.browser.test.js)追加混合选区键盘步进、内容保留/焦点/撤销重做/快照重开，以及局部文字选区和一次 Enter 内容事务；声明由 14 条增至 16 条。

本批限定静态核对通过：两份生产 TS、三份既有测试 JS 与内嵌夹具脚本共 6 段语法，47 处本地导入、17 条文档本地链接，以及 6 份文件的冲突标记和 diff 空白。全部仍为未运行草稿，实际执行用例为 0；未执行测试、类型检查、构建、Rust/WASM、开发服务、浏览器或基准。真实键盘、Windows IME、主题/溢出、文件导出/Office 重开与性能继续保持未验收。

---

<a id="sheet-05-native-rich-text-input-2026-11-22"></a>

<a id="sheet-05-native-rich-text-input-2026-11-22--sheet-05-原生输入范围与富文本编辑轨迹"></a>

## SHEET-05 原生输入范围与富文本编辑轨迹

记录批次：2026-11-22（Asia/Shanghai）。涉及 SHEET-02/05、COMMON-03/05；开发进度为待验证，验收状态为 **未验收**。

本批按用户安排仅实现、编写测试草稿和静态回读；未执行测试、类型、构建、Rust/WASM、语法、浏览器或基准检查。以下源码事实、已落盘实现与待执行场景分别记录，不把声明数量写成通过数量。

<a id="sheet-05-native-rich-text-input-2026-11-22--1-固定来源与入口"></a>

### 1. 固定来源与入口

Univer v1.6.0 固定提交：`eaf4cfa04fabdbcfc922c692f3450459f8a29546`，只读参考根为 `E:\rust_test\univer`。顶部入口清点沿用 [Sheets 固定源码入口表](SHEET-RIBBON-SOURCE-INVENTORY-2026-11-21.md)和 [Docs / Sheets 完整入口表](TOP-RIBBON-PARITY-CHECKLIST-2026-11-21.md)。本批沿用 F2、双击、直接键入、单元格编辑、公式栏及确认/取消入口，没有增加 Ribbon 根、插件根或上下文根，未重算运行态溢出数量。

| 固定源码 | 可核实契约 | 本地对应与差异 |
| --- | --- | --- |
| [cell-edit.operation.ts][sheet-05-native-rich-text-input-2026-11-22--cell-edit]、[editor.shortcut.ts][sheet-05-native-rich-text-input-2026-11-22--editor-shortcut] | F2 通过编辑器可见性 operation / shortcut 打开编辑 | 本地 F2 与公式栏开启 `mode: 'edit'` 会话；直接键入开启 `overwrite`。入口名称与运行保留测试分别记录 |
| [editor-bridge.service.ts][sheet-05-native-rich-text-input-2026-11-22--editor-bridge] | 单格编辑使用独立 document model；具有 unit / sheet / cell 归属 | 本地共享一份单元格草稿及 `sessionId`，画布和公式栏分别绑定原生宿主 `hostId`；没有在组件中再创建 OfficeStudio |
| [editing.render-controller.ts][sheet-05-native-rich-text-input-2026-11-22--editing-render]：`RichTextEditingMutation`、编辑快照、`SetRangeValuesCommand`、`redoUndoId` | 单格文档修改与最终单元格提交分开；确认使用单元格值命令与历史；验证拒绝可以回滚并阻止移动 | 本地 journal 只记录未提交草稿，最终通过 `sheet.command.commit-cell-input` planner 与公共 API 提交一次内容历史；草稿取消不写入内容历史 |
| [doc-selection-render.service.ts][sheet-05-native-rich-text-input-2026-11-22--doc-selection]：beforeinput / input / composition 与逻辑选区 | 输入事件具有源范围，输入桥不能只看最终字符串；缺失事件范围有额外处理 | 本地捕获 library-owned input / textarea 的 `selectionStart`、`selectionEnd`、inputType、data 和 composition；仅能推断的路径使用明确 origin，不冒称捕获了浏览器真实目标区间 |
| [doc-input.controller.ts][sheet-05-native-rich-text-input-2026-11-22--doc-input]：`getTextRunForSelection`、`InsertTextCommand`、`ReplaceSelectionCommand` | 输入按活动范围组织文本运行、customRanges 与 customDecorations，交给文档命令 | 本地按每次操作重放单格 `richText`，保留运行 ID、链接、空 marker 和扩展；没有复制上游 dataStream / customRanges 内部模型 |
| [paragraph.ts][sheet-05-native-rich-text-input-2026-11-22--paragraph]：`getTextRunForSelection`、`getTextRunAtPosition` | Docs 非折叠选区按 `startOffset + 1` 取样；`isCellEditor === true` 时按 `endOffset` 取样。普通折叠光标继承左邻字符，位置 0 使用首字符；公式单格另有样式分支 | 本地 replacement 继承首个被替换字符，边界 insertion 继承左侧非空运行。跨多个运行的 replacement 与上游单格分支存在差异；保留本地既有契约，尚未以真实 Excel 编辑核验该选择 |
| [doc-ime-input.controller.ts][sheet-05-native-rich-text-input-2026-11-22--doc-ime]、[ime-input.command.ts][sheet-05-native-rich-text-input-2026-11-22--ime-command]、[doc-ime-input-manager.service.ts][sheet-05-native-rich-text-input-2026-11-22--ime-manager] | composition ID、源范围、候选更新、取消恢复；输入命令按 composition 结束组织 history / undo / redo | 本地同一 composition 归属一个宿主，候选更新覆盖同一源范围操作；取消恢复进入 composition 前的 journal。尾随 input 和缺 compositionstart 路径有独立草稿；未证明各系统 IME 或浏览器 reconversion 已通过 |

`paragraph.ts` 与两个 input controller 本次通过固定提交的 `git show` 只读查看；其余来源沿用本批前序源码回读。没有检查或声称上游工作树未修改。Microsoft Office 的真实样本、系统输入法及跨运行选区样式仍是待核实证据。

<a id="sheet-05-native-rich-text-input-2026-11-22--2-轨迹权威源与命令"></a>

### 2. 轨迹、权威源与命令

新增 `packages/office-studio/src/features/sheet-workbench/sheet-cell-input-trace.ts`：

```ts
interface SheetCellInputEditTrace {
  version: 1
  sessionId: string
  source: string
  operations: SheetCellTextEditOperation[]
}

interface SheetCellTextEditOperation {
  start: number
  end: number
  text: string
  deletedText: string
  inputType?: string
  origin?: 'beforeinput' | 'composition' | 'programmatic'
    | 'input-caret' | 'compatibility'
}
```

每次操作的坐标是操作前输入值的 UTF-16 偏移。命令边界只重建声明字段，校验范围、删除源文本、代理对边界、连续重放结果及 session ID；最终输入必须与轨迹重放一致。`projectSheetCellInputEditTrace` 逐操作把可选 apostrophe 转义映射回 raw string；文本格式 `@` 不剥离字符。这一步不根据最终公共前后段重新定位运行。

`sheet-cell-edit-session.ts` 的 factory 总会生成独立 session ID，并深克隆 `source.richText`。同文本的运行样式、ID、链接、空 marker 或扩展发生变化时返回 `rich-text` 冲突；基础单元格视觉样式和公式 cache 更新仍允许。旧会话没有运行快照时保留原兼容契约。

`SheetCellInputCommandInput` / `SheetCellInputOptions` 新增可选 `editTrace`；结果新增 `reason: 'edit-trace'` 与 `conflict: 'rich-text'`。planner 复查权威单元格编辑源，提交从最新 `previous.richText` 计算，`session.source.richText` 仅用作冲突依据，不能作为任意运行覆盖来源。输入范围无效、转义投影失败、源运行拼接不一致或 stop 验证失败均不提交内容，草稿保留供取消或重试。

有实际操作的同文本 trace 仍重放运行，避免删除后重输、同文字 replacement 被当作无变化。F2 的显式操作逐步保留未受影响的运行；直接覆盖输入及数字/公式类型转换清除旧运行。没有 trace 的旧编辑 API 保留最终字符串推断路径，因此不能把所有 API 调用都称为精确范围输入。

<a id="sheet-05-native-rich-text-input-2026-11-22--3-操作归属与兼容边界"></a>

### 3. 操作归属与兼容边界

| origin / 路径 | 本地记录依据 | 边界 |
| --- | --- | --- |
| `beforeinput` | 操作前选区，实际 input 值；折叠删除结合 Backward / Forward 方向与长度变化 | 拼接必须可校验，选中文本被相同文字替换也记录；不能从 inputType 独立推出任意原生目标范围 |
| `composition` | composition 开始源范围及候选更新 | 可以用首次 composing beforeinput 修正 reconversion 范围；缺 compositionstart 可开组；没有可定位来源时仍标记 compatibility |
| `programmatic` | 明确 replacement 范围和插入值 | 画布 Alt+Enter、多行粘贴、AutoComplete 选项、公式 fx 的空输入；CRLF 规范为 LF |
| `input-caret` | 已记录的前置选区，或 input 后 caret / data 的可校验范围 | 属于推断定位，不能等同于 beforeinput 捕获；spellcheck / autofill 的复杂目标范围仍待浏览器核验 |
| `compatibility` | 单次前后值的公共前后段推断 | 重复文字有固有位置歧义；该路径保留在轨迹，不能冒称样式边界精确 |
| native undo / redo | 回访本会话已经记录的 journal 路径 | 拒绝旧宿主迟到历史与会话源之外的未知值；浏览器合并历史、相同字符串的历史分组及跨宿主原生栈仍需真实核验 |

空源 marker 保持顺序和身份，每个源运行最多输出一次；局部 splice 不复制源 ID。删除全部再输入可以恢复最后删除运行的输入样式及身份，并放回其原 donor 位置；这些属于本地运行模型契约，不冒称上游使用相同算法。

<a id="sheet-05-native-rich-text-input-2026-11-22--4-输入控件主题与生命周期"></a>

### 4. 输入控件、主题与生命周期

新增 `sheet-cell-native-input.ts` 围绕 `antdv-next` 已拥有的 Input / Input.TextArea 捕获原生事件，没有新建原生控件。WeakMap 绑定每个 DOM element 的 session ID 与 host ID；旧 element 不能自行绑定到另一个会话。同步 `inputContext` 在 Vue props 尚未刷新时读取父草稿；父上下文明确清空会话时不回退到旧 props 的 session ID。

`ExcelWorkbench.vue` 创建共享 recorder，确认时传 trace，Alt+Enter 调画布暴露的 `insertEditorText`。原生输入只经过 `input-event` 更新父草稿；overwrite 第一笔按完整源范围记录。重绑 studio 同步取消旧编辑；已结束或更换的单位/工作表/单格不接受旧事件。undo / redo emit 使用可选 `{ workbookId }`；公共 API、内容历史与生产 App 装配由主任务维护。

`SpreadsheetCanvas.vue` 捕获 beforeinput / input / composition / selection / focus / keydown，AutoComplete 按会话 key，Input → TextArea 切换及延迟 blur / focus 有会话保护。`SheetFormulaBar.vue` 过滤名称框，空闲 focus 开始首个会话时保留原 textarea 与 pointer / IME 选区；结束或替换已有会话后才换 key，不在 begin 的 nextTick 中覆盖 pointer 后续选区。

涉及的 AutoComplete、Input / TextArea、Button、Tooltip 和 Alert 都来自 `antdv-next`，保留统一 ConfigProvider / theme token。安装版为 1.8.3；组件与最小原生桥的事件依据来自安装版源码及 Context7 返回的 TextArea composition / nativeElement、Input 原生事件透传与 AutoComplete change / select 文档。Context7 可用的对应文档版本为 1.8.0，不能替代安装版或浏览器验证。未核验真实明暗主题、焦点恢复或系统输入法。

<a id="sheet-05-native-rich-text-input-2026-11-22--5-已落盘文件与测试草稿"></a>

### 5. 已落盘文件与测试草稿

本专项代码路径均位于 `packages/office-studio/src/`：

- `features/sheet-workbench/sheet-cell-input-trace.ts`、`sheet-cell-native-input.ts`、`sheet-cell-rich-text-edit.ts`。
- `features/sheet-workbench/sheet-cell-edit-session.ts`、`sheet-cell-input-command.ts`。
- `components/ExcelWorkbench.vue`、`components/spreadsheet/SpreadsheetCanvas.vue`、`SheetFormulaBar.vue`。

以下计数仅是静态 `rg -c '^test\('` 的声明数量：

| `packages/office-studio/tests/` 下的文件 | 当前声明数 | 本专项新增声明 | 草稿场景 |
| --- | ---: | ---: | --- |
| `sheet-cell-input-trace.contract.test.js` | 19 | 19 | 重复插删、同文本 replacement、删除方向、多步输入、IME 候选/取消/尾输入/缺 start/reconversion、历史/宿主、Unicode、apostrophe 与程序化操作 |
| `sheet-cell-input-command.contract.test.js` | 19 | 8 | trace/session/runtime 校验、来源快照注入拒绝、权威运行、同文本运行改变、类型/覆盖及兼容 API |
| `sheet-cell-edit-session.contract.test.js` | 10 | 3 | 快照深克隆、同文本运行冲突及旧会话兼容 |
| `sheet-rich-text-input.browser.test.js` | 13 | 13 | 真实 library 控件与共享 planner、原生 input、合成 IME、draft/history、程序化多行/选项、取消重试、旧 DOM 的同任务迟到事件、standalone、主题/焦点及内部 snapshot 重开 |
| 合计 | 61 | 43 | 全部未运行 |

新增夹具为 `fixtures/sheet-rich-text-input.html`。浏览器草稿通过 Vite / Vue plugin 与 Playwright Edge 驱动真实组件，强制 Canvas2D；没有运行。这些合成 composition 事件不能证明 Windows 中文输入法、其他系统、其他浏览器或 WebGPU 行为。内部 snapshot 重开也不是真实 XLSX 导出和独立读取器重开。

<a id="sheet-05-native-rich-text-input-2026-11-22--6-保留缺口"></a>

### 6. 保留缺口

仍需执行有授权的统一验证，并核对真实系统 IME / reconversion、浏览器 compositionend 顺序与 native history、跨多个运行的 replacement 样式、复杂 RTF / HTML 局部粘贴、富文本局部格式工具、链接行为、Office 导出独立重开及完整编辑闭环。本次 trace 解决实现中的范围记录和校验，未交付或验收 SHEET-05 全量能力。

没有设备/浏览器/数据规模、首屏/编辑帧时间、长任务、Worker/WASM 传输与内存实测；不声称优化完成或性能达标。大样本、复杂 shaping、Worker / Rust / WASM 和全部 Sheets / Docs / Pro 目标继续保留。

[sheet-05-native-rich-text-input-2026-11-22--cell-edit]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/commands/operations/cell-edit.operation.ts
[sheet-05-native-rich-text-input-2026-11-22--editor-shortcut]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/controllers/shortcuts/editor.shortcut.ts
[sheet-05-native-rich-text-input-2026-11-22--editor-bridge]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/services/editor-bridge.service.ts
[sheet-05-native-rich-text-input-2026-11-22--editing-render]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/controllers/editor/editing.render-controller.ts
[sheet-05-native-rich-text-input-2026-11-22--doc-selection]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/services/selection/doc-selection-render.service.ts
[sheet-05-native-rich-text-input-2026-11-22--doc-input]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/controllers/render-controllers/doc-input.controller.ts
[sheet-05-native-rich-text-input-2026-11-22--paragraph]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/basics/paragraph.ts
[sheet-05-native-rich-text-input-2026-11-22--doc-ime]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/controllers/render-controllers/doc-ime-input.controller.ts
[sheet-05-native-rich-text-input-2026-11-22--ime-command]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/commands/commands/ime-input.command.ts
[sheet-05-native-rich-text-input-2026-11-22--ime-manager]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/services/doc-ime-input-manager.service.ts
