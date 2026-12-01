# Sheets 样式继承、颜色、边框、格式刷与文字布局

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-04 边框命令、合并边段与笔状态（待统一验证）](#sheet-04-borders)
- [SHEET-04 字体组第二行与单元格颜色（待统一验证）](#sheet-04-color-reset)
- [SHEET-04 默认样式、样式引用与稀疏空白格](#sheet-04-default-style-inheritance)
- [SHEET-04 格式刷（含 SHEET-14 条件格式插件）](#sheet-04-format-painter)
- [SHEET-04 公开样式读回 DTO](#sheet-04-public-style-readback)
- [SHEET-04 文字方向与缩小适应切片](#sheet-04-text-rotation-shrink-to-fit)

<a id="sheet-04-borders"></a>

<a id="sheet-04-borders--sheet-04-边框命令合并边段与笔状态待统一验证"></a>

## SHEET-04 边框命令、合并边段与笔状态（待统一验证）

记录日期：2026-11-23。参考根为 `E:\rust_test\univer`，固定版本 Univer v1.6.0、提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。当前记录仅证明源码核对、实现和测试用例已经落盘；本批未运行测试、类型检查、构建、Rust/WASM 或浏览器，功能状态保持“未验收”。字体和颜色阶段见 [SHEET-04 颜色记录](SHEET-04-formatting.md#sheet-04-color-reset)，总清点见 [顶部工作区对照](../UNIVER_TOOLBAR_PARITY.md)。

<a id="sheet-04-borders--固定源码链"></a>

### 固定源码链

以下路径均相对上面的参考根，不依赖 Univer Server 或商业 SDK。

| 来源 | 已核对的可观察契约 |
| --- | --- |
| `packages/sheets-ui/src/menu/schema.ts`、`menu/border.menu.ts` | START / FORMAT 的边框分体根，`SetBorderBasicCommand`；禁用包含工作簿编辑、工作表编辑、设置样式和范围 EditPoint；Sheets 外或普通绘图上下文隐藏。 |
| `packages/sheets-ui/src/views/border-panel/interface.ts`、`BorderPanel.tsx` | 15 个位置预设、固定顺序、5 列排列；12 个菜单线型；颜色子面板和笔状态订阅。 |
| `packages/core/src/types/enum/border-style-types.ts` | 公开位置别名及 0–13 数字线型；NONE、SLANT_DASH_DOT 不增加菜单线型数量。 |
| `packages/sheets/src/services/border-style-manager.service.ts` | 默认 ALL / THIN / `#000000` / inactive；位置/basic 激活；inactive 的颜色/线型命令只改变笔配置。 |
| `packages/sheets/src/commands/commands/set-border.command.ts` | 外边设置清邻格反向边；不跳过筛除或手动隐藏行；斜线写合并主格，cardinal 边保留物理格边段；当前固定实现只处理 `selections[0]`。 |
| `packages/sheets/src/commands/mutations/set-range-values.mutation.ts`、`commands/commands/__tests__/set-border.command.spec.ts` | 正逆 mutation、按 unitID 隔离历史；合并 `B1:B3` 与邻格 `A2` 的局部边段回归。 |
| `packages/sheets/src/facade/f-range.ts` 的 `setBorder` | 完整范围一次传入 `set-border-basic`；`setBorder(type, style, color?)` 支持链式调用。 |

<a id="sheet-04-borders--入口清点"></a>

### 入口清点

常驻根入口 1 个：`sheet.menu.borders`，Home / 字体组 classic 第 11 项、grid 第 2 行第 5 列。窄视口移入 overflow 是同一入口。主区使用最近已接受的位置和笔；面板位置键如下，固定版对应位置命令为 `sheet.command.set-border-position`，本项目面板保留兼容 `set-borders` 别名，右键使用固定位置命令。

| 面板行/列 | 标签 | 本项目位置 | 固定版 BorderType |
| --- | --- | --- | --- |
| 1/1 | 上框线 | top | TOP |
| 1/2 | 下框线 | bottom | BOTTOM |
| 1/3 | 左框线 | left | LEFT |
| 1/4 | 右框线 | right | RIGHT |
| 1/5 | 无框线 | none | NONE |
| 2/1 | 所有边框 | all | ALL |
| 2/2 | 外侧框线 | outside | OUTSIDE |
| 2/3 | 内部框线 | inside | INSIDE |
| 2/4 | 内侧横线 | horizontal | HORIZONTAL |
| 2/5 | 内侧竖线 | vertical | VERTICAL |
| 3/1 | 右下斜线 | diagonal-down | TLBR / tlbr |
| 3/2 | 右下双斜线 | diagonal-down-pair | TLBC_TLMR / tlbc_tlmr |
| 3/3 | 右下三斜线 | diagonal-down-triple | TLBR_TLBC_TLMR / tlbr_tlbc_tlmr |
| 3/4 | 右上斜线 | diagonal-up | BLTR / bl_tr |
| 3/5 | 右上双斜线 | diagonal-up-pair | MLTR_BCTR / mltr_bctr |

菜单线型顺序：THIN(1)、HAIR(2)、DOTTED(3)、DASHED(4)、DASH_DOT(5)、DASH_DOT_DOT(6)、MEDIUM(8)、MEDIUM_DASHED(9)、MEDIUM_DASH_DOT(10)、MEDIUM_DASH_DOT_DOT(11)、THICK(13)、DOUBLE(7)。API 另接受 NONE(0)、SLANT_DASH_DOT(12)，面板通过 `antdv-next` Select.labelRender 显示这两种当前笔而不增加菜单选项。两种显示标签有独立的 19 语言字典；现有颜色字典仍为 13 个阶段键。

颜色面板为 5×9 的 45 色、1 个“更多颜色”阶段入口，以及自定义谱/色相/通道输入与确认/取消；草稿阶段不计作额外 Ribbon 根或新的 Office 功能。已有菜单回退树中的 15 位置、12 线型、45 色是相同语义的替代呈现，不能与面板重复计算完成数。

本项目新增上下文扩展根 1 个、子位置 15 个，适用于 cell / row / column / all 命中；复用相同位置命令和选区能力判断。固定 schema 中的边框入口位于 Ribbon 格式组，本批没有把新右键分组声称为固定版现有上下文入口，也未把该扩展视为新的边框能力完成证明。绘图/局部富文本上下文仍未核实。

<a id="sheet-04-borders--模型命令与状态"></a>

### 模型、命令与状态

`sheet-cell-border.ts` 先构建不可变 patch plan，按多个选区的并集判断内外边，去重后不填充 bounding-box 间隙；部分选区触及合并格时扩展到该逻辑合并区域。合并格不新增内部 cardinal 线，斜线只写原主格；均匀 perimeter 在主格保留摘要，以兼容现有快照和 Office 写出链。实际物理格有自身边属性时优先使用它，显式 null 阻断主格回退。清除主格所代表的一个段之前，先物化其他继承段，避免邻格清除使整条合并边一起消失。

外边设置保留邻格其他边与扩展 metadata，只清其相向边。权限检查覆盖输入选区、扩展合并区域及所有真正变化的 patch，包括邻格和物化继承段；任一拒绝时不应用任何 patch。邻格没有需要改变的相向边时不扩大权限目标。2026-11-25 已接[有效默认样式](SHEET-04-formatting.md#sheet-04-default-style-inheritance)：无继承边框时 `none` 保持既有稀疏扫描；有继承边框时按需投影选区和邻格，明确 author border group 以阻断原边。公式、值、缓存及无关样式来源保留。

共享命令 ID 为 `set-border`、`set-border-basic`、`set-border-position`、`set-border-color`、`set-border-style` 和兼容 `set-borders`，均带 `sheet.command.` 前缀。`sheet-border-format-command.ts` 提供 action staging、两种行列坐标参数归一化及 model/view 适配；`sheet-toolbar-format.ts` 保留四参 `applySheetBorders` 的 void 契约，内部调用相同 plan。兼容 helper 没有合并上下文，合并调用应使用工作表 model/view 命令。

Studio 按 workbook + worksheet 保存 `{ type, style, color, active }` 笔状态。`getSheetBorderFormatState` 返回副本并检查查看权限。inactive 的直接颜色/线型 API 返回 false，仅配置笔；专门 `SheetBorderFormatStateChanged` 事件同步 UI。通用执行器对成功返回 true/false 的 handler 都发 `CommandExecuted`，因此 inactive 配置同样有真实命令事件，但没有内容历史或 revision 变化。取消、非法或受保护的请求先失败，不保存新笔，也没有成功命令/状态事件。

UI 颜色/线型选择显式激活当前 preset；这保留原面板“选色立即应用”的体验，区别于 inactive 直接 API。控件由接受后的 props 驱动，失败时不提前记忆新色或线型。设置相同内容仍报告已接受，但无模型变化不增加历史。笔状态作为会话工具状态，不随内容撤销或存入文档快照；关闭工作簿或 Studio 时清理，快照重开恢复默认笔。四类入口经同一命令和工作表保护判断，独立工作簿只读/设置样式权限仍随整体权限能力保留“未验收”。

Facade 新增 `FOffice.Enum.BorderType`、`FOffice.Enum.BorderStyleTypes` 和 `FRange.setBorder(type, style, color?)`，一次传完整范围、共用注册命令和按工作簿隔离的历史；`src/index.ts` 追加边框枚举、类型和 state/input 类型导出。内容提交关闭公式重算。默认 Studio 笔为黑色；旧三参 helper 的默认 `#1f2937` 为兼容保留，不把两者混写为相同默认。

<a id="sheet-04-borders--canvas-与-ui"></a>

### Canvas 与 UI

`sheetMergedBorderSegments(range, readBorder, visibleRange?)` 默认保留全量段契约；第三参只读取原合并四侧与可见行列区间的交集，回退始终读原 start，不生成虚假的 viewport 外框。渲染接入由主任务在 `scene.ts` 处理，并将边框放到 pane 背景之后；该接口和调用仍须统一渲染验证。读取计数用例不等同于耗时、内存或帧时间的实测基准。

`SheetBorderSelector.vue` 使用 `antdv-next` Button、Tooltip、Form/Form.Item、Select 和共享颜色控件；SVG 仅作为按钮内预览图。右键的 Menu/Button 与容器颜色、边框、阴影、悬浮、禁用和焦点状态使用 ConfigProvider token；Teleport 宿主通过共享 OfficeDirectionKey 设置 dir，弹出子菜单继续继承 provider。新增入口没有引入原生表单控件；字体浏览器输入定位也兼容库内 Input/TextArea。明暗主题、RTL、overflow、焦点和真实 IME 尚未执行浏览器验收。

<a id="sheet-04-borders--已写用例与剩余缺口"></a>

### 已写用例与剩余缺口

新增 [sheet-border-format.contract.test.js](../../packages/office-studio/tests/sheet-border-format.contract.test.js) 38 组：固定枚举/预设/线型、非法参数、staging 和 inactive/UI activation、cardinal/diagonal golden mask、并集与重叠、不可变 plan、实际邻格及合并物化权限、局部合并边段/null、NONE 笔、Office 边界、筛除/隐藏行、model/view/legacy 保真、no-op、百万行合并的可见读取计数、19 语言、Ribbon/右键/Facade、历史、隔离和快照重开。

原 [sheet-border-format.browser.test.js](../../packages/office-studio/tests/sheet-border-format.browser.test.js) 有 14 个声明、15 个计划用例：真实 Canvas 保留、15 预设/12 线型、完整颜色草稿、主区复用、右键范围、合并段的撤销重做/快照、Facade 同步、inactive API-only 笔标签、取消、邻格保护、入口禁用、隐藏行、活动输入草稿、工作簿笔隔离和主题/RTL/grid overflow。2026-11-27 续核后为 15 个声明、19 个计划用例，见下节。全部仅已编写，未执行；浏览器用例尚不能作为渲染或功能通过证据。

集中验证仍需执行新旧相关契约、浏览器、类型、前端及 Rust/WASM 检查；确认真实 Canvas 的合并分段、背景覆盖顺序及各种线型可见结果。Office 文件仍走本项目解析与写出，SLANT_DASH_DOT 的 XLSX 线型映射由主任务补齐；XLSX 导出/重导入、独立 Excel 重开、主题色/tint、原始扩展边数据保真、局部富文本/绘图格式均未验收。

非清除大范围设置当前仍需 Worker/批量模型路径和取消契约；主格回退局部清除可能物化整侧继承段。继承空白边框清除新增临时同步投影预算 100,000 个位置，超预算的分块 Worker 路径尚未实现；该预算不是性能测量或大范围能力证明。没有首屏、滚动、编辑、缩放、Worker/WASM 传输、内存及同数据集前后基准，不声明大样本性能达标。匿名 standalone 仍沿用现有按名称标识会话的边界，重名匿名工作簿隔离尚未核实。

<a id="sheet-04-borders--border-input-session-review"></a>

<a id="sheet-04-borders--2026-11-27-边框输入会话与绘图显隐续核"></a>

### 2026-11-27 边框输入会话与绘图显隐续核

本批属于 SHEET-04 的 Ribbon 状态与 Sheets 输入控制器；只传递现有会话能力并拒绝不适用的 UI 命令。边框 plan、领域/API、权限、内容历史、模型/保存和 Worker/WASM 协议没有新增实现；生产两文件增加 8 行、替换前删除 4 行，不增加 Ribbon 根、菜单子项或 UI handler。

| 固定版来源 | 核实结果与本地差异 |
| --- | --- |
| `packages/sheets-ui/src/menu/border.menu.ts:36` 的 `CellBorderSelectorMenuItemFactory` | `getCurrentRangeDisable$` 未传 `supportCellEdit=true`；根保留 `SetBorderBasicCommand`、笔订阅及 BUTTON_SELECTOR。原本地根仅用 `fontDisabled`，普通单元格或公式栏编辑尚能执行边框。 |
| `packages/sheets-ui/src/menu/menu-util.ts:163`、`:191`、`:192`、`:225` | 默认 `supportCellEdit=false`，当前单元格编辑器可见或公式栏焦点时禁用；普通绘图焦点时也禁用。本地复用既有 `canQuickFormatSelection`，包含工作台活动、选区权限、输入、组字及绘图选区；字体的局部输入格式能力保持独立。 |
| `packages/sheets-ui/src/menu/border.menu.ts:84` 的 `hidden$` | Sheets 外或 `FOCUSING_COMMON_DRAWINGS` 时隐藏。本地原边框根没有绘图 `hidden`，本批补 `hidden: state.drawingFocused`；已有字体、布局和合并显隐不重复修改。 |

`ExcelWorkbench.vue` 将现有能力传为可选 `SheetRibbonState.borderEditable`；`sheet-ribbon.ts` 用 `fontDisabled || state.borderEditable === false` 同步分体主按钮、下拉触发、15 位置、线型/颜色父菜单及其 12/45 子项。未传字段保持原调用方行为，classic 第 11 项、grid 第 2 行第 5 列、接受后的 preset/笔参数及面板/回退菜单计数不变。原 `RibbonItem.vue` 向 `SheetBorderSelector` 传递 disabled 并在禁用或隐藏时关闭面板；位置 Button、Form/Select 与颜色控件已承载该状态，无新原生控件或第二套颜色输入。

原 `executeRibbon` 会先 `finishEdit`，导致迟到的边框 UI 回调提交输入草稿。现在在该步骤前检查既有 `SHEET_BORDER_FORMAT_COMMAND_IDS`：`sheet.command.set-border`、`set-border-basic`、`set-border-position`、`set-border-color`、`set-border-style` 与 `set-borders` 共六个已定义 ID。此为既有分发的会话守卫，API 注册 ID 不计作新增 UI handler；没有新增别名。原面板 `changeBorderOptions` 继续经 basic 命令进入同一守卫。外部 API 在输入期间修改边框后继续编辑的现有行为与草稿保留，右键和独立 view 适配不改动。

[原 Ribbon 合同草稿](../../packages/office-studio/tests/sheet-ui-ribbon.contract.test.js) 新增 1 个声明/1 个计划用例，核对未传/可用/不可用输入能力、字体权限、无工作表、完整回退树、真实 invocation、位置参数和绘图显隐；当前 28 个声明/28 个计划用例。[原边框浏览器草稿](../../packages/office-studio/tests/sheet-border-format.browser.test.js) 新增 1 个声明，按 cell/formula × classic/grid 展开 4 个计划用例；夹具只新增真实 revision 观察，沿原 Studio、Canvas 和 ConfigProvider。普通输入、合成 composition 与明转暗期间验证两按钮禁用、六个合法参数的迟到 execute 不提交草稿，不改模型/revision/历史/笔/成功命令或笔事件；结束组字后仍编辑则继续禁用，Escape 后实际右框线、邻格反向边、原值/公式、一次历史、撤销/重做及内部 JSON 重开形成同一草稿闭环。

本批只读取源码和 diff、编写草稿及核对声明数量；运行测试、类型、构建、浏览器、Rust/WASM、Office 样本和基准均为 0，统一验证仍后置。全部能力保持未验收。绘图显隐只有 schema 合同草稿，尚未用真实绘图焦点浏览器验证；合成 composition 不替代 Windows 原生 IME，主题/焦点、独立 view 跨模块输入与重开、Office 边数据往返和真实性能缺口继续保留。

---

<a id="sheet-04-color-reset"></a>

<a id="sheet-04-color-reset--sheet-04-字体组第二行与单元格颜色待统一验证"></a>

## SHEET-04 字体组第二行与单元格颜色（待统一验证）

2026-11-22，固定源码 `dream-num/univer@eaf4cfa04fabdbcfc922c692f3450459f8a29546`。`packages/sheets-ui/src/menu/schema.ts` 将两个重置入口分别放在文字色和背景色菜单下；`packages/sheets/src/commands/commands/set-style.command.ts` 的 `ResetTextColorCommand` / `ResetBackgroundColorCommand` 只将 `cl.rgb` 或 `bg.rgb` 设为 null。

项目使用相同 command ID。工作台与 `FRange.setFontColor(null)`、`FRange.setBackground(null)` 在带 Studio 的情况下共用按工作簿隔离的命令、权限及历史。只修改选区内已有单元格，不因重置而新增空单元格。`CellStyle.fill` 和 `FontStyle.color` 可为 null；视图的 undefined 表示未覆盖，null 表示清除。显示层仍提供回退颜色；Facade 的 getBackground 保持返回显示色。旧快照中已有的白色保留为显式白色，不猜测它原先是用户指定还是旧默认值。

`crates/office-writer/src/xlsx.rs` 的单元格样式将无填充映射到 none，显式白色保留为 solid；未指定字体色不写固定 RGB。未重建 WASM。待统一执行 `sheet-color-reset.contract.test.js`、writer 专项、浏览器操作及 XLSX 导出/重导入测试；真实 Excel 重开、主题色/tint 与局部富文本颜色仍未验收。

2026-11-23：继续清点 Sheets Home 字体组第二行。以下来源均是上面的固定提交，参考根为 `E:\rust_test\univer`。本次只读复核、实现与测试编写分开记录，集中验证之前不标记产品能力已验收。

| 标签 | grid 位置 | classic 次序（字体组内） | 项目入口 / 固定源码入口 | 状态与命令去向 |
| --- | --- | --- | --- | --- |
| 加粗 | 第 2 行第 1 列 | 5 | `sheet.command.toggle-bold` / `sheet.command.set-range-bold` | 选区一致为 true 时按下；混合再次设置为 true。固定版由 `SetRangeBoldCommand` 在选区/行内编辑之间分派，底层 `SetBoldCommand` 依据主单元格翻转。 |
| 斜体 | 第 2 行第 2 列 | 6 | `sheet.command.toggle-italic` / `sheet.command.set-range-italic` | 同上；底层 `SetItalicCommand`。 |
| 下划线 | 第 2 行第 3 列 | 7 | `sheet.command.toggle-underline` / `sheet.command.set-range-underline` | 同上；底层 `SetUnderlineCommand`。 |
| 删除线 | 第 2 行第 4 列 | 8 | `sheet.command.toggle-strike` / `sheet.command.set-range-stroke` | 同上；固定版符号是 `SetRangeStrickThroughCommand`，底层 `SetStrikeThroughCommand`。 |
| 边框 | 第 2 行第 5 列 | 11 | `sheet.menu.borders` / `sheet.command.set-border-basic` | 分体按钮主区重用最近预设；15 个预设、颜色子面板、12 个线型。后续已补同一注册命令和 Facade 接线，详见 [边框记录](SHEET-04-formatting.md#sheet-04-borders)。 |
| 填充颜色 | 第 2 行第 6 列 | 10 | `sheet.menu.fill` / `sheet.command.set-background-color` | 分体主区重用最近执行颜色；面板来自当前选区；清除经独立重置命令。 |
| 文字颜色 | 第 2 行第 7 列 | 9 | `sheet.menu.text-color` / `sheet.command.set-range-text-color` | 同上；固定版主区默认来自主题 gray.900，填充来自 primary.600；面板值与主区最近值分别订阅。 |

位置与顺序证据：`packages/sheets-ui/src/menu/schema.ts` 的 `RibbonStartGroup.FORMAT`；入口和显隐/禁用证据：`packages/sheets-ui/src/menu/menu.ts` 的四个字体 factory、`TextColorSelectorMenuItemFactory` / `BackgroundColorSelectorMenuItemFactory` / 两个 Reset factory，以及 `packages/sheets-ui/src/menu/border.menu.ts`。固定版禁用条件包含 WorkbookEditablePermission、WorksheetEditPermission、WorksheetSetCellStylePermission、范围 EditPoint；Sheets 外隐藏，填充/边框在普通绘图上下文额外隐藏。本项目工作台本身限定 Sheets，当前沿用工作表/范围保护判断；独立的工作簿只读/设置样式权限和绘图内文字上下文仍须按整体权限/绘图能力核实，不能据此声称完整权限等价。

分类计数：这一行是 7 个常驻根入口（可响应式移动至 overflow，不新增功能）；其中 4 个开关、3 个分体入口。文字/填充各有 45 个预设值、1 个“更多颜色”阶段入口、1 个独立重置操作。边框有 15 个预设、12 个线型、45 个颜色预设和 1 个“更多颜色”阶段入口。自定义阶段提供谱/色相/颜色输入及确认/取消，它们不与预设阶段同时显示，也不把交互控件数当成功能完成数；此局部统计没有覆盖其他组、插件扩展或上下文工具栏。

颜色契约证据：`packages/design/src/components/color-picker/presets.ts` 是 5×9 的 45 色，`ColorPresets.tsx` 使用明确选择状态，`ColorPicker.tsx` 预设立即提交；“更多颜色”在同一弹层切换为草稿阶段，确认/输入 Enter 才提交，取消/Escape 丢弃草稿并返回“更多颜色”焦点。`ColorInput.tsx` 提供 HEX 与 RGB；`ColorPicker` 的默认格式是 hex，只有 rgba 使用 AlphaSlider。对应 `__tests__/ColorPicker.spec.tsx` 验证未设置色与显式黑色、粘贴 HEX、取消、Enter 和焦点。顶部 Sheets 经 `packages/docs-ui/src/views/EditorColorPicker.tsx` 使用默认 hex，没有 alpha 或 transparent 按钮；`ColorSelect.tsx` 的“unset 与 transparent 不同”是另外一类可配置选择器契约，本批不将其误算成顶部入口。

行为差异：固定 schema 的文字重置节点键是 `ResetTextColorCommand.id`，但其 factory 实际返回 `ResetRangeTextColorCommand.id`；`inline-format.command.ts` 在普通选区写主题 gray.900，在行内编辑传 null。项目已有独立清除覆写的 null 契约与 Facade `setFontColor(null)`；本批保留此保存行为并补固定版别名，不把清除改成显式黑色。项目使用整体选区判断开关混合，而固定版开关主要跟随主单元格；混合反馈采用工具提示，颜色面板采用独立混合提示。项目自定义色使用 `antdv-next` ColorPicker，可选 HEX/RGB/HSB，扩展 HSB 输入并不证明任何新 Office 能力。

历史与保存复核：本批已将四个字体开关、设置/重置文字/填充色接入 `sheet-font-format-command.ts` 的共享动作和 Studio 注册命令，工作台经 `runFontFormatCommand` 调用相同注册入口；Facade 的粗细、斜体、文字色和填充 setter 也改走该入口。standalone 工作台使用同语义的 view 适配。命令提交关闭公式重算，跳过工作表/表格筛除行，保留手动隐藏行；重叠范围去重，混合开关设置为 true，未改变时不新增内容历史。重置只扫描已有单元格，不扩展空白稀疏区域。参考底层 `packages/sheets/src/commands/commands/set-style.command.ts` 使用 SetRangeValuesMutation 和 unitID 隔离的 undo/redo；其 `createRangeIteratorWithSkipFilteredRows` 明确跳过筛除行。项目模型的字体/填充色经 `excelViewAdapter.ts`、本地 XLSX writer 的字体和填充 registry 保存，后续统一浏览器与文件样本验证才可判定闭环。

颜色阶段的边框工作包括完整颜色面板、禁用守卫与选区显示状态；2026-11-23 后续边框批次已将 15 预设/12 线型、API/Facade、邻格及合并边段接入共享 plan 和注册命令，具体差异与未执行用例见 [边框记录](SHEET-04-formatting.md#sheet-04-borders)。内容内的局部富文本/绘图文字格式、真实 IME、Office 重开、主题/tint 文件保真、首屏与大样本格式操作性能均保留“未验收”。

字体组第一行的字体、字号及增大/减小字号已接入同一字体命令注册和 Facade，另写 25 组契约、13 组浏览器用例，尚未执行，详见 [字体与字号记录](SHEET-04-05-fonts-rich-text.md#sheet-04-font-family-size)。UI 字号保持 6–400，API 保留有限正数。2026-11-25 已补[局部富文本/Canvas](SHEET-04-05-fonts-rich-text.md#sheet-04-05-rich-text-font-editing)与[默认样式继承](SHEET-04-formatting.md#sheet-04-default-style-inheritance)：family/size/mark null 恢复有效继承；颜色/填充 null 保留显式无色契约。本地 Aptos/11 回退、全部范围主题/主题字体、真实 Office 仍未验收。

本批落盘记录（2026-11-23）：`packages/office-studio/src/features/sheet-workbench/sheet-colors.ts` 提供 45 色、严格 HEX/RGB/HSB 草稿校验、主题不透明色及边框色归一化；`sheet-font-format-command.ts` 提供动作解析、固定版别名、范围/权限验证和 model/view 两条适配。`components/spreadsheet/SheetColorControl.vue` 使用 `antdv-next@1.8.3` 的 Button、Tooltip、ColorPicker、Form/Form.Item 和 Divider，复用库内 Input/InputNumber/Select，不新增原生交互控件。由于该版本 ColorPicker 不暴露通道草稿或输入引用，组件只查询其库内输入，用于补可访问标签、焦点恢复和原始草稿校验，避免不完整输入提交旧标量。谱/色相的键盘调整同样刷新草稿。顶部弹层使用共享主题 token，边框颜色子面板挂在父弹层内并使用 child popup scope，父层关闭时子层一并关闭；这些交互仍须浏览器验证。

`components/ExcelWorkbench.vue` 已接入选区的文字/填充/边框颜色状态，以及与选区分开的最近执行颜色；带 ID 的工作簿按 ID 隔离记忆，关闭工作簿清理其记忆，取消/权限失败不收到成功事件，重置不清除最近色。当前记忆只接收有效 HEX，旧 API 的其他非空颜色字符串仍原样保留在模型内，不据此声称 named color/theme/tint 的最近色语义已验收。默认文字色取 ConfigProvider 文本 token 的 RGB 部分，默认填充色取 primary token；这与固定版 gray.900/primary.600 的具体 token 值存在实现差异。`i18n/sheets/locales/toolbar-colors.ts` 和 `office-i18n.ts` 接入 19 种语言的颜色阶段、混合、重置和验证文案，尚未逐地区浏览器验收。

快捷键来源：`packages/sheets-ui/src/controllers/shortcuts/style.shortcut.ts` 将粗体、斜体、下划线绑定为 Ctrl/Cmd+B、I、U，删除线是 Ctrl/Cmd+Shift+X；`utils.ts` 的 `whenSheetFocusedInlineFormat` 也允许上游行内编辑。本项目四个非编辑 Canvas 选区快捷键接入相同命令，并忽略 IME、Alt 和已处理事件。2026-11-25 编辑中的同组命令已按实际文字范围/typing 草稿分派，最终提交共享输入事务，见[富文本证据](SHEET-04-05-fonts-rich-text.md#sheet-04-05-rich-text-font-editing)；真实键盘、焦点、输入法与全部上下文仍未验收。

新增验证用例：`packages/office-studio/tests/sheet-font-color.contract.test.js` 共 24 组，覆盖 45 色、主题色、严格通道输入、颜色记忆、边框混合态、19 语言键、命令别名/参数、快捷键、范围转换、混合/重叠选区、筛除行、稀疏重置、model/view 保真、no-op、权限原子拒绝、Ribbon 布局、Facade/注册命令、撤销重做和快照重开。`sheet-font-color.browser.test.js` 共 19 组，覆盖 Canvas 保留、两阶段颜色、焦点、Enter/Escape、合成输入事件、滑块键盘/RGB/HSB、最近色/选区/重置、API 同步、历史和工作簿隔离、取消、保护、主题/RTL、grid overflow、嵌套边框及外部颜色命令期间的编辑草稿。全部仅已编写，尚未执行；合成 composition 事件不能代替真实输入法验收，快照重开不能代替 XLSX 导出和独立 Office 重开。

检查状态：2026-11-23 历史批仅做源码静态审阅及当时所改 tracked 文件的 `git diff --check`（退出码 0）；2026-11-25 续作没有复跑该检查或运行测试、类型检查、前端构建、Rust/WASM、浏览器。统一验证之前维持“待统一验证”；没有真实文件/浏览器结果和同数据集前后性能记录，不标记完整支持或性能达标。非重置大范围操作仍需落实 Worker/批量模型路径并完成基准，现有 UI 的直接选区门槛不能充当大范围功能完成证明。无 ID 的 standalone 工作簿沿用现有按名称判定的会话边界；重名匿名工作簿的身份隔离仍须由统一模型身份解决。

<a id="sheet-04-color-reset--2026-11-27-第二行续核"></a>

### 2026-11-27 第二行续核

本轮已核对上游 HEAD 仍为 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`，重新读取固定 `schema.ts`、`menu/menu.ts`、`border.menu.ts`、Sheets 与 Docs 的 `inline-format.command.ts`。按 grid 从左至右核对加粗、斜体、下划线、删除线、边框、填充、文字颜色；classic 沿上表顺序。分类仍为 7 个常驻根，overflow 复用原入口，没有增加扩展或上下文根。

四个字符开关和文字颜色在编辑态进入 [sheet-cell-inline-format-command.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-inline-format-command.ts)，复用会话、UTF-16 选区、输入 trace、运行拆分与 typing；最终输入提交合成内容事务。普通选区由 [sheet-font-format-command.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-font-format-command.ts) 更新整格及对应 run 覆盖，[OfficeStudio](../../packages/office-studio/src/api/office-studio.ts) 的同一注册项校验范围/权限并按工作簿提交内容历史。当前 mark 混合态按所有有效运行判断；固定菜单更多依赖包含选区的运行或主格，既有呈现差异继续保留。

填充和边框在编辑态先完成当前输入，再进入整格命令。填充仅修改单元格 fill，不给文字运行写背景；文字颜色及其重置保留局部范围。边框的颜色/线型配置、接受后的 preset、邻格/合并边段权限和内容事务使用既有 pen state 与 plan，详见[边框记录](SHEET-04-formatting.md#sheet-04-borders)。本轮没有改这些模型、命令或历史接口。

边框主区已按固定 `CellBorderSelectorMenuItemFactory` 的状态契约接线：上游在 `SetBorderBasicCommand` 执行后按 `BorderStyleManagerService.type` 显示当前预设图标；本地 [sheet-ribbon.ts](../../packages/office-studio/src/components/spreadsheet/sheet-ribbon.ts) 从既有 `borderPreset` 生成 [SheetBorderIcon.vue](../../packages/office-studio/src/components/spreadsheet/SheetBorderIcon.vue)，与弹层复用 15 个预设预览，保留原 preset 参数和拒绝后的 accepted state。[尺寸证据](SHEET-RIBBON-custom-popup-sizing.md)记录五种斜线 SVG、classic/grid、API 更新和保护邻格拒绝的浏览器草稿；均未运行。

七个入口继续使用共享 Ribbon 或 `antdv-next` 颜色/边框控件及主题 token。本轮只执行静态来源、差异和链接检查；所有测试、类型检查、构建、Rust/WASM、浏览器、dev 和基准仍后置。完整权限/绘图上下文、明暗主题、hover/箭头几何、焦点与真实 IME、撤销重做/Office 重开和大样本继续保留未验收。增大/减小字号的实现与新增草稿见[2026-11-27 字号续核](SHEET-04-05-fonts-rich-text.md#sheet-04-05-rich-text-font-editing--2026-11-27-增大减小字号续核)。

<a id="sheet-04-color-reset--2026-11-27-继承颜色重置续修"></a>

### 2026-11-27 继承颜色重置续修

继续读取固定版 `packages/sheets/src/commands/commands/set-style.command.ts` 的四个 mark 命令与颜色 set/reset、`packages/sheets-ui/src/menu/menu.ts` 的 activated/value 订阅、`packages/sheets-ui/src/commands/commands/inline-format.command.ts` 的整格/行内分派，以及 `packages/sheets/src/basics/cell-style.ts` 的 `handleStyle/mergeStyle`。固定底层将 `cl.rgb/bg.rgb` 写为 null 后移除空值；普通文字重置仍写主题 gray.900。项目保留上文既有的显式无色契约，不把这两条上游路径宣称为同一保存语义。四个开关的整体选区/运行混合判断与上游主格翻转差异继续保留。

静态发现 [sheet-font-format-command.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-font-format-command.ts) 曾让颜色 null 与 mark null 共用删除作者字段的分支；有默认、行列、主题或目录引用颜色时，重置随后会重新组合出继承颜色。这与本项目“颜色 null 表示显式无色”的既有要求矛盾。本次仅区分这两条路径：

| 动作 | 处理及保存行为 |
| --- | --- |
| 普通选区文字/填充颜色 null | 使用既有 `resetPositions` 扫描已存在的目标格，再复用颜色写入循环，将 `authoredStyle.font.color` 或 `authoredStyle.fill` 置为 null；清除对应文字运行颜色覆写，保留引用与其他格式。 |
| 字体 mark null | 继续删除对应直接/run 字段并恢复有效继承，不改混合翻转。 |
| 清除格式 | 继续使用既有独立清除命令恢复继承，本批没有修改该命令。 |

重置不新增空白格；多选重叠去重、筛除行跳过、手动隐藏行保留、保护检查及内容历史仍走原入口。普通选区、Studio、Facade 和 standalone view 复用修正后的实现；编辑中的局部文字重置仍走原输入会话与运行格式路径。本批没有新增接口、UI、Worker/WASM 协议或根入口，这一行仍为 **7 个常驻根**，扩展、独立 overflow 和上下文根增量均为 **0**。

[sheet-font-color.contract.test.js](../../packages/office-studio/tests/sheet-font-color.contract.test.js) 新增 2 条声明：默认/行列/目录引用颜色的 model/view 重置、重叠与稀疏目标、筛除及手动隐藏、no-op、原始值/公式缓存/运行扩展保留；以及 Facade 的两条历史、撤销重做、改变来源颜色后的快照重开。文件声明从 24 增为 **26**。[sheet-font-color.browser.test.js](../../packages/office-studio/tests/sheet-font-color.browser.test.js) 新增 1 条真实 Workbench 夹具草稿，从 19 增为 **20**，覆盖两种 Ribbon 重置、空白邻格、显式作者 null、运行/链接保留、历史、重开后的自动色状态、最近色与 Canvas 焦点。全部未运行。

本批沿用共享 Ribbon 与 `antdv-next` 颜色控件、Form 和主题 token，没有新增可替换控件。实际明暗主题、hover/focus、焦点恢复、Windows IME、Office 文件重开和大样本性能继续未验收；快照草稿不代替 XLSX/独立 Office 验证。静态检查结果另行记录，不提升功能验收状态。

限定静态检查通过：上述 4 份修改文件包含的 4 段 TS/JS（含内嵌夹具）语法、21 处本地导入、17 条 Markdown 本地链接及 1 处锚点，以及冲突标记和限定 diff 空白检查。上游 HEAD 已复核为固定提交。没有执行测试、类型检查、构建、Rust/WASM、dev、浏览器或基准，所有功能继续未验收。

---

<a id="sheet-04-default-style-inheritance"></a>

<a id="sheet-04-default-style-inheritance--sheet-04-默认样式样式引用与稀疏空白格"></a>

## SHEET-04 默认样式、样式引用与稀疏空白格

记录日期：2026-11-25。固定参考根 `E:\rust_test\univer`，Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。状态：**前端已补代码，未验收**。按用户安排，本批只阅读源码、修改前端及编写用例草稿；测试、类型、构建、浏览器、dev、Rust/WASM、服务及性能检查均未执行。

本批接续[字体与字号](SHEET-04-05-fonts-rich-text.md#sheet-04-font-family-size)、[富文本字体与 Canvas 编辑](SHEET-04-05-fonts-rich-text.md#sheet-04-05-rich-text-font-editing)、[颜色](SHEET-04-formatting.md#sheet-04-color-reset)、[边框](SHEET-04-formatting.md#sheet-04-borders)和[格式刷](SHEET-04-formatting.md#sheet-04-format-painter)。已有字体组仍为 11 个常驻根声明，行内字体适用其中 9 项；新增常规 Ribbon、插件扩展、独立溢出及上下文根入口均为 **0**。默认样式五个本地命令、目录引用和下拉值不计作新 Ribbon 根或已完成功能数量。

<a id="sheet-04-default-style-inheritance--固定来源与可观察契约"></a>

### 固定来源与可观察契约

以下路径均相对固定参考根。

| 来源 | 本批核实的行为 |
| --- | --- |
| `packages/core/src/sheets/worksheet.ts`：`getDefaultCellStyle/Internal`、`getRowStyle`、`getColumnStyle`、`getCellStyle` | 工作表、行、列与单元格样式可存对象或目录 ID；raw 和 resolved 读取分开。 |
| 同文件：`getComposedCellStyle/ByCellData`、`_isRowStylePrecedeColumnStyle` | 按属性组合工作表默认、行列、themeStyle、直接样式；默认行优先，可按调用反转。 |
| `packages/core/src/sheets/styles.ts`、`types/interfaces/i-style-data.ts` | `cell.s` 目录/对象解析及短字段 DTO；字体开关、颜色、布局、数字格式和边框不能只按按钮名称推断。 |
| `packages/sheets/src/facade/f-range.ts`：`getCellStyleData/getFontFamily/getFontSize` | 默认 `row` 为行优先组合；`col` 为列优先组合；`cell` 只读直接样式。字体 setter 的 null 清除作者字段。 |
| `packages/sheets/src/commands/commands/set-style.command.ts`、`basics/cell-style.ts` | 稀疏样式 mutation、筛除行、富运行覆盖及内容撤销重做。 |
| `packages/sheets/src/controllers/auto-fill.controller.ts`：`_prepareFillData` | NO_FORMAT 使用序列计算而保留目标格式；ONLY_FORMAT 保留目标内容；格式、合并及范围资源与模式有关。 |

本地 workbook 默认层、稀疏行列 spans、按属性 reset mask 和五个默认样式命令属于本项目的协议/接口实现；没有将它们称为固定版相同 command ID 或五个新增上游入口。

<a id="sheet-04-default-style-inheritance--权威模型与组合顺序"></a>

### 权威模型与组合顺序

[domain/model.ts](../../packages/office-studio/src/domain/model.ts) 增加 `SheetCellStylePatch`、`SheetStyleSource` 和 `SheetCellStyleProperty`。`SpreadsheetCell.authoredStyle` 是稀疏直接格式，`authoredStyleReference` 保存公开 `cell.s` ID，`clearedStyleProperties` 仅屏蔽引用中明确重置的属性，`themeStyle` 为直接样式前的主题层。完整 `style` 是物化结果；持久 `styleMaterialized: true` 标记防止重开后将旧缓存再次捕获为作者格式。

工作簿保存 `defaultStyle/styles`；工作表保存 `defaultStyle`、行列点样式、行列 spans 和 `rowStylePriority`。当前顺序为：本地 Aptos/11 → workbook 默认 → worksheet 默认 → 列 → 行 → 范围主题 → cell theme → 扣除 reset mask 的引用直接样式 → 稀疏直接 patch。范围主题在[后续切片](SHEET-04-range-theme.md#sheet-04-range-themes)加入，含 32 内置/九区段、稀疏规则和 46 个未运行草稿。行列优先级可反转；`wrap/wrapStrategy` 每层同步，直接 `wrap:false` 能覆盖继承换行策略。

旧快照没有 authored patch/reference 时，完整旧 `style` 继续视为直接样式，保留数据。新构造格在首次进入模型前的非默认 imperative 修改仍可采用；已经物化的快照不再这样推断。局部作者修改保留其他引用字段的实时解析；family/size/mark null 删除直接/run 字段并记录引用 reset，随后恢复继承来源。文字色/填充的 null 仍表示显式无色，保留既有颜色重置契约。

[sheet-style-inheritance.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-style-inheritance.ts) 集中解析、合并、清除、捕获和物化；[sheet-style-selection.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-style-selection.ts) 以来源边界/交点采样选区。稀疏空白格的渲染、编辑、字号步进和混合状态读取有效样式，不为读取而填满模型。

<a id="sheet-04-default-style-inheritance--api输入结构与历史"></a>

### API、输入、结构与历史

| 本地命令 | 作者内容 |
| --- | --- |
| `sheet.command.set-workbook-default-style` | workbook 默认来源 |
| `sheet.command.set-worksheet-default-style` | worksheet 默认来源 |
| `sheet.command.set-row-default-style` | 一个行的直接默认来源，null 清相应点/span |
| `sheet.command.set-column-default-style` | 一个列的直接默认来源，null 清相应点/span |
| `sheet.command.set-row-style-priority` | 工作表行列组合优先级 |

[sheet-default-style-commands.ts](../../packages/office-studio/src/api/sheet-default-style-commands.ts) 注册上述命令，先校验样式/ID/坐标和受影响的完整范围权限，再进入同一内容提交，关闭公式重算。Facade 提供 workbook/worksheet 默认读写、行列 raw/resolved 读取和设置；`FRange.getCellStyleData('row'|'col'|'cell')`、字体读取和 setter 复用共同来源。

公开输入接受 nested、固定短字段、字符串 ID 和 null；`rowData.s/columnData.s` 接入行列来源，原轴对象完整保存在 `metadata.publicAxisData`。未知字体字段、`n` 及颜色/旋转/边框扩展进入 `metadata.sourceStyle`；固定 `bd` 四边和六个斜线键转换为可绘制本地键，同时保留原数据。[公开样式读回续作](SHEET-04-formatting.md#sheet-04-public-style-readback)已输出 ff/fs 等短字段并保留 nested 兼容字段，另写 13 个未运行草稿。[公开轴续作](SHEET-03-axis-structure.md#sheet-03-public-axis-import)已映射 h/ah/ia/w/hd 到真实尺寸、自动模式和隐藏状态，并变换 raw 来源坐标；17 个草稿未运行，完整自动行高组合、snapshot 与 Office 往返仍未验收。

[excelViewAdapter.ts](../../packages/office-studio/src/services/excelViewAdapter.ts) 携带 sparse patch、reference/reset/theme；单格和完整工作簿映射共用。空格输入按照继承数字格式解析，物化数字格式变更使用当前地区。轴插入/删除/移动/复制变换点/span 及 cell 来源；大量相同插入行使用紧凑 span。输入和结构计划用 `preserveStyleInheritance` 提交，不从移动前的物化缓存推断新增作者覆盖。

<a id="sheet-04-default-style-inheritance--空白格复制格式刷填充与边框"></a>

### 空白格复制、格式刷、填充与边框

[sheet-style-region.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-style-region.ts) 保存相对坐标的已解析默认、行列点/spans 和 priority，不保存 live IDs。连续范围裁剪 spans，筛除行按物理坐标映射。剪贴板与格式刷只存已有格和区域来源；按需投影虚拟空白。内部 HTML 包含空白格有效样式，cut fingerprint 也包含继承来源。

带格式粘贴/刷格式转成明确直接格式，清源 theme/ref/reset；values-only 与外部文本保留目标格式来源，exceptBorders 保留目标有效边框。bare blank 到 bare blank 的 all paste/复制填充保持空稀疏图。清除格式还删除已建模 rich-run 字体字段及公开别名，保留文字、ID、链接和未知扩展。

[sheet-auto-fill.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-auto-fill.ts) 用同一区域样式快照采样，包括空白源格和继承数字格式。COPY/ONLY_FORMAT 固化采样格式；NO_FORMAT 恢复目标有效样式及全部 authored/ref/reset/theme 来源，既有空内容可清，新空格保持稀疏。refill 沿既有一次内容历史修订；[sheet-fill-commands.ts](../../packages/office-studio/src/api/sheet-fill-commands.ts) 提交保留来源。

边框 plan 读取有效边框，只 author 变更的 border group。无继承边框时 none 保持既有稀疏扫描；存在继承时按需物化选区/相邻真正变化边，权限覆盖邻格。继承边框同步投影预算为 **100,000 个位置**；填充同步预算也是 **100,000 格源/目标总工作量**。这些是临时执行预算，Worker 大范围路径尚未实现，不能作为性能指标或完整大范围能力。

<a id="sheet-04-default-style-inheritance--控件计算域与验证状态"></a>

### 控件、计算域与验证状态

本批不新增 UI 控件；涉及的 Ribbon、颜色/边框弹层及 Canvas 单元格/公式输入仍使用 `antdv-next` 和统一 ConfigProvider。Canvas 内核负责绘制、命中、文字选区和拖拽。明暗主题、弹层、焦点恢复和真实中文 IME 均须浏览器验证；没有将静态库组件接线标为交互已验收。

样式来源/命令属 Sheets feature 和 API，物化视图通过 adapter 供 Canvas/Office DTO。未改变 Worker 控制 DTO、transferable、WASM lease/内存或网络边界。未来重样式投影、布局与填充按[平台契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)落实 Worker/Rust/WASM，不维护冲突的第二套引擎。

| 草稿 | 静态数量 | 计划覆盖 |
| --- | --- | --- |
| [sheet-default-style.contract.test.js](../../packages/office-studio/tests/sheet-default-style.contract.test.js) | 53 | 组合优先级、wrap、空格、null/legacy、raw/reference/reset、short DTO/边框/扩展、输入、轴 spans、区域采样、复制/格式刷/边框、保护、缓存重开、填充各模式/筛除、Facade/取消/隔离历史与快照。 |
| [sheet-default-style.browser.test.js](../../packages/office-studio/tests/sheet-default-style.browser.test.js) | 5 | Ant 空格输入、编辑中默认变化、字体/运行重置、百分比输入/快照、主题和 Ribbon 宿主。 |

静态数为 **58 个用例草稿，全部未运行**。[浏览器 fixture](../../packages/office-studio/tests/fixtures/sheet-default-style.html) 仅为后续样本。自动填充本批增加领域/Facade 草稿，Canvas 填充手势与默认来源的组合仍缺专门浏览器场景。

<a id="sheet-04-default-style-inheritance--仍未完成或未验收"></a>

### 仍未完成或未验收

- 默认字体 Aptos/11 与固定 Arial/11 不同；完整主题字体/CJK/复杂脚本及未建模 rich-run 字体仍需继续。[范围主题](SHEET-04-range-theme.md#sheet-04-range-themes)已补目录/九区段/API/Ant 应用移除、区域来源与轴/表复制；[局部移位/剪切续作](SHEET-04-range-theme.md#sheet-04-range-theme-structure)保留逻辑片段与作者来源，32 个草稿未运行。九区段自定义 UI、移位共享命令/确认、全套 snapshot/Office 及浏览器/性能仍未完成或未验收。
- Facade 短字段读回和基础公开轴尺寸/自动模式/隐藏已续作，nested 字段是本地兼容扩展；全部未建模属性、每属性来源保真、全套 snapshot、完整自动行高组合及目录编辑 API 仍需补齐或验收。
- default/catalog/axis spans 与直接来源的真实 XLSX 解析/写出映射、主题/tint 和 Office 独立重开未开发或未验收，内部 JSON 不能代替原生文件保真。
- 大范围继承边框清除、填充和非重置样式 Worker 路径、取消、传输/内存与大样本测量仍缺；没有本批首屏、帧时间、长任务、复制字节或同数据集前后基准。
- 完整工作簿只读/设置样式权限、所有宿主与复杂 shaping/RTL/真实 IME 仍需组合验收。全部 Sheets / Docs / Pro 目标保留。

持久协议和原生文件需求同步到[后端需求](../BACKEND_REQUIREMENTS.md)，后端仍按用户顺序暂缓。

---

<a id="sheet-04-format-painter"></a>

<a id="sheet-04-format-painter--sheet-04-格式刷含-sheet-14-条件格式插件"></a>

## SHEET-04 格式刷（含 SHEET-14 条件格式插件）

记录日期：2026-11-22。验收状态：**未验收**。本批按续作约定只读取源码、实现及编写测试草稿，不执行测试、类型、构建、Rust/WASM、浏览器、基准或 `git diff --check`。下文的“已实现”仅指代码已落盘。

执行依据：[项目标准](../../PROJECT_EXECUTION_STANDARD.md)、[源码规则](../UNIVER_REFERENCE_RULES.md)、[功能清单](../UNIVER_FEATURE_PARITY.md)、[渲染与计算标准](../RENDERING_AND_COMPUTE_STANDARD.md)。完整 Sheets / Docs 及全部 Pro 目标保持原范围；本页只记录格式刷切片。

后续条件格式 Office 来源、dxf/theme、base/x14 合并、原生身份恢复、平均值与自动数据条阈值编辑，以及流式 CF/相关资源提取、UTF-8／整本模型预算、共享主题校验和失败接线见 [SHEET-14 Office 往返专项](SHEET-14-conditional-formatting.md#sheet-14-conditional-format-office-roundtrip)。该页区分历史新增 36 与本轮新增 54（流式/来源预算 46、整本接线 8），相关十一份文件当前共 112 个声明；仅为静态数量，均未运行。本页测试表保留格式刷与基准投影阶段的声明数量，不代表后续批次总数，所有新内容仍未验收。

<a id="sheet-04-format-painter--1-固定来源与入口清点"></a>

### 1. 固定来源与入口清点

Univer **v1.6.0**，固定提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`，本地只读根为 `E:\rust_test\univer`。下列路径均相对于该根，链接固定到同一提交。

| 来源 | 复查点 |
| --- | --- |
| [ui/menu/schema.ts][sheet-04-format-painter--U1] | START / HISTORY 顺序、activate 入口，grid `row: 1, column: 2` |
| [ui/menu/format-painter.menu.ts][sheet-04-format-painter--U2] | activate 根、continuous `subId`；OFF 且不能采样时禁用；激活后可取消 |
| [ui/controllers/format-painter.controller.ts][sheet-04-format-painter--U3] | 共享交互与格式刷状态 |
| [sheets-ui/services/format-painter/format-painter.service.ts][sheet-04-format-painter--U4] | 表格样本、状态、插件 hook 与格式应用编排 |
| [sheets-conditional-formatting-ui/controllers/cf.painter.controller.ts][sheet-04-format-painter--U5] | `ConditionalFormattingPainterController`，`repeatByRange`、目标裁剪、同表扩展及跨表复制 |
| [sheets-conditional-formatting/services/conditional-formatting-range-transform.service.ts][sheet-04-format-painter--U6] | 范围差量应用 |
| [sheets-conditional-formatting/models/conditional-formatting-rule-model.ts][sheet-04-format-painter--U7] | 规则 ID、顺序，`addRule` 向首部插入 |
| [sheets-conditional-formatting-ui/menu/schema.ts][sheet-04-format-painter--U8] | DATA / RULES 管理根，order 1，grid `row: 2, column: 1`；INSERT / CELL 的数据条和图标集快插根另计 |
| [sheets-conditional-formatting/commands/commands/set-cf.command.ts][sheet-04-format-painter--U9] | `sheet.command.set-conditional-rule`、正向/逆 mutation 与工作簿历史 |
| [sheets-conditional-formatting-ui/views/panel/RuleEdit.tsx][sheet-04-format-painter--U10] | `AddCfCommand` / `SetCfCommand`、范围与样式提交 |
| [sheets-conditional-formatting-ui/views/panel/RuleList.tsx][sheet-04-format-painter--U11] | 当前选区/整表列表、`DeleteCfCommand` / `MoveCfCommand`、权限过滤 |
| [sheets-conditional-formatting-ui/menu/manage-rule.ts][sheet-04-format-painter--U12] | 10 个管理 selector 项，清理旧规则的全部范围权限、当前范围禁用状态 |

入口分类：常驻根 **1**（格式刷），continuous `subId` **1**（双击连续模式，非第二个根）；条件格式插件新增格式刷根 **0**；More 溢出复用同一入口；本切片无新增上下文根。根计数仅说明清点口径，不能证明功能完成。Docs 的独立入口与全部 Pro 清点仍由[总入口表](TOP-RIBBON-PARITY-CHECKLIST-2026-11-21.md)记录。

本地 `sheet-ribbon.ts`：开始 / 剪贴板（组顺序 0），classic 第 3 项，grid `row: 1, column: 2`，图标 Brush，隐藏标签；激活态由格式刷会话提供，未激活时依有效工作表及源采样权限禁用。More 沿用相同 command / `subId`，不创建第二套状态。

条件格式管理是另一个既有根入口：上游此插件声明 DATA 管理根 **1**、INSERT 快插根 **2**，管理 selector 子项 **10**，均不计入格式刷根数。本轮没有新增 Ribbon 根。本地管理按钮位于数据 / 规则（组顺序 20），classic 第 2 项，grid `row: 2, column: 1`，标签“条件格式”，命令 `sheet.operation.open-conditional-formatting`。无工作表时禁用，打开时检查查看权限，提交时检查工作表及受影响范围的编辑权限。上游 selector 的快捷分类、新建、管理、清除，以及 INSERT 快插，不等于本地一个打开面板按钮；完整入口对齐仍由总清单记录，不能把本轮面板闭环视为这些入口全部完成。

<a id="sheet-04-format-painter--2-本地命令模型与交互"></a>

### 2. 本地命令、模型与交互

- `sheet.operation.format-painter`、`sheet.operation.continuous-format-painter`、`sheet.operation.cancel-format-painter` 与应用命令共用 `SheetFormatPainterSession` 的 `off / once / continuous` 状态机。具体 ID 以 `sheet-format-painter-session.ts` 中注册表为准。
- `captureSheetFormatPainterSource` / `captureSheetViewFormatPainterSource` 保存稀疏、深冻结的源样式、合并及条件格式规则，不复制值、公式缓存或富文本内容。
- `createSheetFormatPainterPlan` 扩大跨合并采样；单格目标扩为源块；其他目标按源块铺设；多选重叠由后一个目标的相位控制。源交叉合并整块保留，不能只采样锚点。
- `applySheetFormatPainterCommand` / `applySheetViewFormatPainterCommand` 复用共享合并规划、权限和确认。样式、合并及条件规则在同一内容历史事务内写入；失败不提交部分内容。
- API 与 standalone 工作台都校验 workbook / sheet / session / 版本。失败保留 ONCE；成功 no-op 消耗 ONCE，且不新增内容历史；连续模式保留源样本。
- `OfficeStudio.sheetFormatPainter` 与 `SheetFormatPainterStateChanged`、`SheetFormatPainterConfirmationRequested` 已接入；本切片未新增专用条件格式事件。CF-only 不触发值验证或 `SheetValueChanged`。
- 工作簿替换、切换 Docs、源表删除、失去查看权限、dispose 清理会话；跨工作簿和重入拒绝。合并确认前后重新校验版本与权限，拒绝旧确认。
- Canvas 仅在真实左键选区手势完成后触发应用；pointercancel / lost capture 不应用。格式刷期间关闭填充柄、超链接跳转及双击编辑；源虚线是会话视图数据，不进入快照。
- 已有 Ribbon、单元格及公式栏 Input / TextArea、合并确认 Modal / Alert 使用 `antdv-next`；本切片未新增原生交互控件。明暗主题、焦点恢复、真实输入法尚未执行验收。
- 条件格式 Drawer、Form / FormItem、Input、Select、InputNumber、Checkbox、ColorPicker、Button、Tooltip 与 Alert 均使用 `antdv-next`，继承工作台统一 ConfigProvider。Drawer 关闭动画完成后由工作台恢复 Canvas 焦点；浏览器草稿覆盖提交、取消、主题切换与焦点，尚未运行。

<a id="sheet-04-format-painter--3-条件格式插件行为与差异"></a>

### 3. 条件格式插件行为与差异

`sheet-format-painter-conditional.ts` 保存完整原始规则 ranges 以保留公式基准，先验证无循环 JSON、规则 ID、坐标、配置与阈值，再克隆。规则优先级、stopIfTrue、差异样式、数据条/色阶/图标及未知 metadata 保留。源无规则时仍清除目标内现有规则，范围外保留。

目标覆盖先裁剪规则，再铺设源相交部分，包含最后不足一个源块的部分区域。表达式、数值比较公式及 visual 的 min / max / thresholds / icons 中 formula 随目标移动；文本规则的 `"A1"` 等字符串保持文本。

同表只有采样规则整栈定义、优先级及公式语义一致时才全部复用源 ID；混用共享规则与新副本会改变目标叠加次序，因此整栈复用或整栈独立。独立目标连续重涂也尝试整栈复用，完整替换后保留原数组位置。范围覆盖等价时保留原表示，避免无意义历史。

<a id="sheet-04-format-painter--31-部分有效引用求值与标准-xlsx-投影"></a>

#### 3.1 部分有效引用、求值与标准 XLSX 投影

`SheetConditionalFormatRule.formulaAnchor?: { row, col }` 记录公式基准。未显式提供时按最早范围起点推导。`reanchorConditionalFormatRule` 比较相对引用语义；如果整体移动会将部分引用变成永久 `#REF!`，保留原公式和显式基准，在每个实际单元格求值时再移动引用。同基准的编辑保留原公式拼写，不为一次未改变的编辑改写大小写。

例如源 A2:A5、`=A1>5`，数值 A1:A5 为 `[7, 2, 9, 6, 10]`，刷到 A1:A4 后，这四格的条件结果应为 `[false, true, false, true]`；首格越界不应污染后续有效引用。同表可保留原规则范围外的 A5，仍是一条规则；跨表生成独立规则，并保留 `{ row: 1, col: 0 }`。面板改为 A1:A4、`=A1>8` 后应为 `[false, false, false, true]`。以上为测试草稿的预期，尚非运行结果。

数值比较的 formula1 / formula2 与视觉阈值中的 formula 已接入统一公式求值回调。`evaluateFormula` 接收条件单元格坐标，供 `ROW()` / `COLUMN()` 及引用返回使用；动态 `INDEX` 的引用端点、范围、错误传播与稀疏整表范围共用同一引擎。Canvas 场景通过 `conditionalFormatFormulaAt` 使用规则基准，不永久写入单元格底色。场景当前只构造当前工作表的公式工作簿，完整跨表、外部、结构化引用和函数覆盖仍是缺口。

`crates/office-writer/src/xlsx_conditional_formula.rs` 将基准投影到标准 SpreadsheetML：存在安全基准时调整同一条规则的 `sqref` 分片顺序并平移普通 A1 公式；不存在安全基准时使用引用返回的 `INDEX` / `ROW` / `COLUMN` 表达式，让每个操作数独立产生有效引用或错误。越界下标显式产生 `#REF!`，避免 `INDEX` 的 0 下标被解释成整行/整列。规则不拆开，统计使用同一单元格并集；没有把自定义 `formulaAnchor` 属性写到标准 worksheet XML。

Rust parser 按 `sqref` 第一项恢复非默认基准，并读取视觉阈值和显示标志。共享投影样本为 `tests/fixtures/conditional-formula-projection.json`；写出、解析重开及二次写出已有原生二进制合同草稿，均未执行。没有本项目扩展的标准 Office 来源从原生 UID/GUID 或稳定来源摘要生成本地身份；本地 native 写出则通过带来源指纹的私有投影恢复原 ID、公式表示、稀疏/相同优先级及未知 JSON。来源字段合并与未核实边界见 [Office 往返专项](SHEET-14-conditional-formatting.md#sheet-14-conditional-format-office-roundtrip)；完整未知扩展映射与实际文件验收仍未完成，内部 JSON 保真不能代替此项。

<a id="sheet-04-format-painter--32-条件格式面板的真实提交闭环"></a>

#### 3.2 条件格式面板的真实提交闭环

`sheet.command.set-conditional-formats` 使用 `SetSheetConditionalFormatsInput`（unitId、sheetId / subUnitId、完整 rules、可选 expectedRevision）。规划先验证规则、范围、基准、颜色、公式和阈值，再确定真实受影响的旧/新范围。不同 priority 按数值排序，相同 priority 保留稳定数组顺序；单纯新增/删除造成未编辑规则数组下标变化，不把它们当作范围编辑。同 priority 的相对顺序变化仍检查受影响范围。

API 在提交前检查版本、查看权限、工作表编辑权限和旧/新范围权限，通过一次 `commitWorkbook(..., { recalculate: false })` 写入。no-op 返回 false，保留版本和历史；成功的规则编辑只有一个工作簿内容事务，不重算值缓存、不触发值验证或 `SheetValueChanged`。standalone 复用同一规划、验证和权限，开面板时捕获工作簿视图快照，拒绝过期提交。

面板的 `submit` 回调返回 `SheetConditionalFormatSubmitResult`：接受时提供 changed；拒绝时提供 error。失败保持完整本地规则草稿并显示 Alert，解除命令取消后可重新提交。接受后才关闭；Drawer 使用安装版 `antdv-next 1.8.3` 的 `afterOpenChange` 回调 **prop**，不是同名 emit。关闭动画结束触发 `closed`，工作台在文档、编辑会话及其他弹窗状态允许时归还 Canvas 焦点。工作簿/工作表切换清理旧上下文。

`conditional-format-rule-editor.ts` 深克隆未知根、style、config、threshold、icon 和 metadata 扩展；面板保留未编辑公式的原始文本与同语义 type / subType，支持 `highlightCell / formula` 和 `formula1=''`、公式保存在 value 的已有模型。未修改的导入公式可以保留当前 parser 尚不支持的语法，不能据此宣称该语法已可求值。新建或改写的公式必须通过共享 validator。归一化拒绝非法/部分非法规则 ranges；视图省略规则字段时，adapter 回退的模型规则也深克隆，避免输入与输出共享嵌套数组。

面板列表草稿已移除全量 priority 重编号：新增规则使用当前最小 priority 并放在数组首部，空列表用 1；删除仅移除目标；相邻移动只交换两条规则的位置与 priority，相同 priority 时保留新的稳定数组顺序。三个列表 helper 均返回隔离深克隆，未编辑规则保留原 priority 和未知扩展。这样对可编辑规则的新增、删除及互相移动不会因为无关受保护规则被重编号而误拒绝；跨越受保护规则仍检查双方范围并原子拒绝。该修正只有静态审阅和草稿，尚未运行验收。

上游 `_painterConfig` 保存源范围/表 ID，应用时读取 **live source rules**；本地选择**激活时不可变快照**，避免连续模式源后改影响已捕获样式与规则。这是实现选择，与上游行为不同，不能标为逐细节等价。上游同表扩展原规则范围，跨表反序添加新 ID 以配合 `addRule` 的 `unshift`；本地用显式 priority 与稳定数组顺序保持样本栈的可观察顺序。

上游面板新增、修改、删除和拖动重排分别派发逐规则命令；本地先编辑规则列表，再以一个完整列表提交形成一次历史事务。上游规则列表提供选区/整表过滤及按规则编辑权限过滤；本地当前显示整表规则，在最终提交时拒绝越权修改。这些界面、提交时机和权限展示差异仍需单独验收。

<a id="sheet-04-format-painter--4-当前真实边界"></a>

### 4. 当前真实边界

| 边界 | 开发进度与验收 |
| --- | --- |
| 相对公式复制到工作表边缘 | 保留公式基准与逐格有效/越界语义的实现已落盘；合同与浏览器草稿未运行，保持待验证/未验收 |
| visual 规则统计作用域 | 本地与标准 XLSX 投影保持一条规则的完整范围并集；统计、阈值及大样本行为待运行验收 |
| 默认样式继承 / 范围主题 | 样式采样复用现有模型适配；完整行/列/范围主题继承仍需独立核对，不据默认样式展开宣称覆盖所有继承 |
| 物理隐藏与筛除行 | 按真实坐标采样/铺设，仍需核对固定版及 Office 的隐藏/过滤选择行为 |
| 合并内容 donor | 复用现有 first-nonempty donor 合并契约；与 Office 内容保留/冲突提示差异待样本验收 |
| cellIs 的公式操作数 | 已接入统一公式回调与基准；函数目录、跨表/外部/结构化公式仍未覆盖，不能把普通样本当作全部规则完成 |
| 管理面板与历史/权限 | 完整列表原子提交、旧/新范围、局部优先级保留、取消/版本过期、no-op 与焦点草稿已补，均未运行；上游管理子项、选区过滤、权限展示及快插入口仍有差异 |
| 导入规则编辑保真 | 已保留未知嵌套扩展、公式基准、原公式文本、公式 subtype/value 存储；无效/未知规则类型和全部已知字段的编辑保真尚未覆盖 |
| Office 文件往返 | 标准基准投影、原生 writer→parser→writer 合同草稿已补；未运行，独立读取器、兼容程序、所有未知扩展与原 ID 映射均未完成验收 |

<a id="sheet-04-format-painter--5-测试草稿与剩余验收"></a>

### 5. 测试草稿与剩余验收

2026-11-22 格式刷与基准投影阶段用 `rg -c '^test\('` / Rust `#[test]` 静态重数。这里保留该阶段测试声明，不把循环内的样本当成独立测试，不执行 runner；后续 Office 往返批次的当前声明总数单列在专项页。父任务维护的渲染测试另计。

| 测试文件 | 声明数 | 本次状态 |
| --- | ---: | --- |
| `sheet-format-painter.contract.test.js` | 56 | 未运行 |
| `sheet-format-painter-conditional.contract.test.js` | 44 | 未运行 |
| `conditional-format-formulas.contract.test.js` | 13 | 未运行 |
| `conditional-formatting.contract.test.js` | 25 | 未运行 |
| `sheet-conditional-formatting-commands.contract.test.js` | 21 | 未运行 |
| `sheet-format-painter.browser.test.js` | 51 | 未运行；本轮追加 16 个声明 |
| `crates/office-writer/src/xlsx_conditional_formula.rs` | 5 | 未运行 |
| `crates/office-parser/src/conditional_format_sidecar.rs` | 9 | 未运行 |

草稿覆盖模型/视图源捕获、冻结、样式与合并、相对/绝对公式、部分铺设、多选相位、随机小范围几何、整表规则裁剪、ID/顺序/no-op、非法输入与原子拒绝，以及 API 历史、回滚、内部重开、Canvas 条件结果动态变化和 standalone emit。新增浏览器草稿通过生产 `createSpreadsheetScene` 的完整单元格填充命令检查部分 REF 后的后续有效格，覆盖同表/跨表/standalone、面板编辑、旧保护范围、取消后重试、版本过期、未知配置/公式存储保留、明暗主题和关闭焦点。列表草稿合同补了不连续/相同 priority、深克隆、独立受保护规则不被重编号和跨受保护规则拒绝；`conditional-independent` 浏览器草稿用于验证 A1:A4 / D4:D5 的移动、删除及 G7 新建均保留 N11 规则与 priority 3，跨越 N11 则保留模型、版本及历史。既有未编辑面板 no-op 草稿新增实际 revision 断言。循环内样本仍只按所在 test 声明计数。新增内容未添加截图或像素比较；文件中的历史像素用例另列既有边界。

浏览器 fixture 强制 Canvas2D，不能用作 WebGPU、真实输入法或 Office 文件验收证据。既有 composition 草稿只派发合成事件；没有真实中文 IME 验收。本轮没有执行测试、类型、前端构建、Rust/WASM、浏览器、基准或 `git diff --check`，也不把 2026-11-21 的历史检查结果移作本次修改的通过证据。

同步单元格预算为 **100,000**（包括扩大目标及被替换的大合并）；条件范围数量预算 **100,000**，内部范围工作预算 **5,000,000**。范围归一化使用行事件及压缩列覆盖，不按规则范围逐格枚举；这些是实现与保护阈值，**没有真实性能数据**，不得称已经优化或达标。大型 Worker/WASM 格式刷、真实大样本性能/内存/取消、WebGPU、IME 与 Office 互操作均保持未验收。

<a id="sheet-04-format-painter--6-修改模块与接口"></a>

### 6. 修改模块与接口

| 模块 | 本批改动 |
| --- | --- |
| `features/sheet-workbench/sheet-format-painter*.ts`、`api/sheet-format-painter-commands.ts`、`components/spreadsheet/use-sheet-format-painter.ts` | 会话、捕获、规划、规则插件、版本/权限/历史与工作台交互 |
| `domain/model.ts`、`parser/workbookNormalizer.ts`、`services/excelViewAdapter.ts` | 公式基准、规则归一化与双向深克隆 |
| `features/conditional-formatting/conditional-format-command.ts`、`api/sheet-conditional-formatting-commands.ts` | 完整规则列表规划、原子命令与 standalone 公用合同 |
| `features/conditional-formatting/conditional-format-formulas.ts`、`conditional-format-rule-editor.ts`、`conditional-formatting.ts` | 公式平移、可恢复边界、未编辑表达式/配置保留、列表局部优先级草稿、数值操作数求值 |
| `components/spreadsheet/ConditionalFormattingPanel.vue`、`components/ExcelWorkbench.vue` 的条件格式区域 | submit / closed 接口、拒绝保留草稿、上下文版本与关闭焦点 |
| `features/formula/formula-{types,parser,engine}.ts`、`rendering/spreadsheet/scene.ts` | 实际条件单元格坐标、引用返回的 INDEX 范围及 Canvas 求值接线；后续共享引用变换由主任务维护 |
| `crates/office-writer/src/xlsx.rs`、`xlsx_conditional_formula.rs`、`crates/office-parser/src/conditional_format_sidecar.rs` | 标准 XLSX 公式基准投影、第一 sqref 基准恢复、原生往返草稿 |
| 上表各测试文件、`tests/fixtures/conditional-formula-projection.json` | 模型、服务、命令、浏览器与 Rust 共享样本草稿 |

OfficeStudio 根注册、公共 index 导出及功能总清单由主任务维护。新增领域字段是可选 formulaAnchor；新增同步命令采用完整规则列表；面板由旧 apply emit 改为 submit 回调并新增 closed 事件。调用面板的宿主须返回接受/拒绝结果并处理关闭焦点，不能继续按旧的无返回 emit 假定提交成功。本轮列表草稿新增模块级 `prependConditionalFormatRuleDraft`、`removeConditionalFormatRuleDraft`、`moveConditionalFormatRuleDraft`，不改变完整列表命令的输入/返回契约。

<a id="sheet-04-format-painter--sheets-format-painter-history-run-style-review"></a>

<a id="sheet-04-format-painter--2026-11-27-starthistory-格式刷续核"></a>

### 2026-11-27 START/HISTORY 格式刷续核

固定来源仍为 v1.6.0 / `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。[Sheets controller][sheet-04-format-painter--U13] 的 `_getUndoRedoMutationInfo` 在单格扩大为源块时，将扩大范围的 redo selection 与原范围的 undo selection 一起放入内容 mutation。该 controller 只采样 cell style；随后 `SetRangeValuesMutation` 的 [handleStyle / mergeRichTextStyle][sheet-04-format-painter--U14] 先随 `s: null` 清目标 run 样式，再把源字体应用于目标 run，不复制源正文。

[sheet-format-painter-commands.ts](../../packages/office-studio/src/api/sheet-format-painter-commands.ts) 原先先提交模型，再扩展选择，导致 redo 快照只记住原范围。当前复用 `WorkbookCommitOptions.selections`，before 保存实际完整范围、activeRangeIndex 与 primary，after 保存扩大范围及起点；模型与选择由同一内容历史项恢复。只在当前活动范围匹配实际目标时编排扩大，显式无关目标保留当前选择。成功但内容无变化的刷取仍扩大选择、消耗 ONCE，且不新增内容历史。

[sheet-format-painter.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-format-painter.ts) 的 model / view 路径复用既有 `clearSheetCellRichTextFonts`，清除目标 run 的七个已建模字体覆盖，让目标文字继承刷来的单元格字体。单元格样式相同但 run 字体不同也构成格式变化，可进入内容历史；原文、链接、run ID 与未知扩展保留。固定版直接重写 run 样式，本地以继承表达同一已建模字体效果；未知 run 样式约定及 Office 独立读取效果仍未核实。粘贴的 formats 分支保持独立，未随本次修改。

内部保存链路已读到 [FWorkbook.save](../../packages/office-studio/src/api/facade.ts) 深克隆当前 WorkbookModel 并标记 savepoint，重开经 `createWorkbook` / `workbookFromInput` 恢复领域数据。刷取会话和选择历史属于临时应用状态，不据此宣称 Office 文件往返或历史持久化已完成。

[合同草稿](../../packages/office-studio/tests/sheet-format-painter.contract.test.js) 该批新增 4 个声明，覆盖完整多选 undo / redo、冗余扩大不入历史、model / view 的 run-only 字体覆盖，以及 API 的历史、值验证隔离与内部重开；强化既有无关显式目标和单格扩展用例。[浏览器草稿](../../packages/office-studio/tests/sheet-format-painter.browser.test.js) 新增 1 个 Canvas 字体 / 历史用例，并强化既有名称框 `D4` ↔ `D4:E5`。该批完成时两文件分别为 60 / 56 个 `test` 声明，仅为静态数量，实际运行 0。

生产增量为 API `+11/-6`、model / view `+8/-3`；没有公共接口新增。语法、引用、链接与 diff 收尾由主线统一记录。测试、类型检查、构建、Rust/WASM、浏览器、Office 样本、真实 IME、主题 / 焦点和性能均未运行，状态继续 **未验收**。

<a id="sheet-04-format-painter--sheets-format-painter-input-session-review"></a>

<a id="sheet-04-format-painter--2026-11-27-格式刷输入会话与确认取消续核"></a>

### 2026-11-27 格式刷输入会话与确认取消续核

本批继续原格式刷入口：START / HISTORY，classic 第 3 项、grid `row: 1, column: 2`；主按钮与 continuous `subId`、More 和共享 UI aliases 沿原命令表。常驻、扩展、上下文、溢出根和子项增量均为 0，没有修改 Ribbon 清点或新增按钮。

固定 [Sheets controller][sheet-04-format-painter--U13] 的 `sheet-cells.canStart` 复用 [ClearSelectionFormatMenuItemFactory][sheet-04-format-painter--U16] 的 disabled$。它调用 [getCurrentRangeDisable$][sheet-04-format-painter--U15]，默认 `supportCellEdit=false`，可见单元格编辑器或 `FOCUSING_FX_BAR_EDITOR` 会返回禁用，并继续判断工作表/范围权限与绘图上下文。这是本批输入禁用的具体依据。固定 [共享 session][sheet-04-format-painter--U17] 在 OFF 时检查 adapter.canStart；已有会话升级 continuous 不重新采样，普通 activate 取消已有会话。其 apply 检查 adapter、unit 与 applying，没有同样的 DOM 输入判断；固定低层 Sheets apply 也没有本项目的合并确认扩展，不能把新增 UI 判断描述为所有上游程序入口的共同限制。

[use-sheet-format-painter.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-format-painter.ts) 的本地 UI 上下文新增 `editing()`，由 [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 提供共享单元格/公式栏 `editingKey` 与 `editComposing`。OFF 时的新采样依该状态禁用；UI apply、pointer selection 完成后的 apply 与 confirm 在输入或组字时返回 false，保留已有源快照和确认请求。已激活后的 continuous 升级、取消刷子和正确归属的取消确认仍可执行，不删除正在输入时的原样本。

`executeRibbon` 先前在分派格式刷前调用 `finishEdit`，会提交输入草稿，使后续 UI 判断失去当前输入状态。本批仅让原格式刷命令表绕过这个自动提交，其他命令沿原路径；成功后的 Canvas 焦点恢复复用 `editingKey/editComposing`，输入期间不会强制切回网格。程序化 OfficeStudio 激活/应用保留原行为；原“输入中程序化激活、composition Esc 保留草稿，取消编辑后再 Esc 取消刷子”浏览器草稿保留。

[SheetMergeConfirmationDialog.vue](../../packages/office-studio/src/components/spreadsheet/SheetMergeConfirmationDialog.vue) 新增可选 UI 属性 `disabled?: boolean`，只传给 `Modal.okButtonProps.disabled`。全部调用方是 ExcelWorkbench 的普通 merge 与格式刷确认两个实例：仅格式刷传 `Boolean(editingKey) || editComposing`，普通 merge 省略属性，取消按钮沿原行为。`afterPainterClose` 在原 `nextTick` 中直接复用 `context.editing()`，取消关闭期间仍在输入或组字就不恢复 Canvas 焦点。本地已安装 `antdv-next` 1.8.3 的 `dist/modal/interface.d.ts:83` 确认 `okButtonProps?: ButtonProps`；[官方 Modal 文档][sheet-04-format-painter--U18] 经 Context7 返回当前版，1.8.3 尚未索引，不能将当前文档视为固定版证据。

[sheet-format-painter-commands.ts](../../packages/office-studio/src/api/sheet-format-painter-commands.ts) 的 cancel-confirmation 复用 cancel / set-OFF 的显式 unitId 归属语义：指定其他工作簿时返回 false，不清确认、源或内容历史；省略 unitId 的原全局取消确认用法保留。standalone UI 同样判断取消确认的源工作簿。正确取消只释放当前确认请求，ONCE / continuous 样本仍可用于下一目标；版本、源/目标权限、合并值验证、候选事务、selection undo/redo 和 FWorkbook.save / 内部重开均复用既有实现，没有改写模型或历史协议。

本批生产增量为 UI hook `+9/-3`、ExcelWorkbench 接线 `+6/-3`、API `+4/-1`、共享确认组件 `+2/-2`，共 `+21/-9`；另修改两份原草稿和本页，共七文件。内部 UI context 新增 `editing()`，共享 UI 组件新增可选 `disabled`；`sheet-format-painter.ts`、共享 rich-text helper、先前四个 Clipboard 文件、公式文件、DTO / 公开 API / 公共命令 ID / 事件字段 / 保存 / Worker/WASM 协议均无本批改动。

[合同草稿](../../packages/office-studio/tests/sheet-format-painter.contract.test.js) 新增 1 个声明，直接调用真实 UI hook、Pinia 会话、领域应用与 OfficeStudio：production / standalone 分别检查编辑与组字时各激活 alias/status 的拒绝、pointer/apply/confirm 不改变候选/版本/历史、错误工作簿取消确认、连续升级、正确取消、输入结束后合并确认与生产 undo/redo/save/内部重开；standalone 检查原 view 发布与 JSON 保存读回，不伪造 OfficeStudio 历史。既有 API 取消确认用例补错 unitId、错 requestId 与内容/版本/历史不变。

[浏览器草稿](../../packages/office-studio/tests/sheet-format-painter.browser.test.js) 新增 1 个声明，循环 production / standalone × 单元格 / 公式栏，通过原 `antdv-next` Input / TextArea 和格式刷按钮检查 OFF 禁用、编辑草稿、合成 composition、明转暗、取消活动刷子不提交草稿/不新增值事件或历史、不强制 Canvas 焦点，取消输入后恢复网格焦点；四个循环样本仍只计 1 个声明。既有合并取消用例补错误工作簿调用后对话框、源、revision、内容与历史保留。fixture 沿原接口，没有新增产品 UI 控件或原生桥，统一 ConfigProvider / 主题 token 保留。

同一浏览器声明另循环 production / standalone：打开合并确认后，向未聚焦的真实公式 TextArea 派发合成 composition，检查“继续合并”禁用、取消仍可用、明转暗仍禁用、迟到的原生 `click()` 不改变内容/版本/源/历史；composition 结束后恢复按钮并确认，生产只新增一项内容历史，standalone 只发布一次 view。重新打开确认后在合成 composition 期间取消，等待两帧检查 `after-close` 未强制网格焦点、源和内容历史保留。现有 hook 合同继续覆盖 editing/composing 时直接确认被拦截；这里的禁用按钮 `click()` 不证明 hook 收到迟到的 `@ok`，也未覆盖真实输入焦点与已开 Modal 同时编辑或 Windows IME，不能据合成事件宣称这些场景已通过。

实际 `rg -c '^test\('` 为合同 **61**、浏览器 **57**，这两文件合计 **118** 个声明（含既有条件格式用例），运行均为 **0**。本批仅完成源码/diff 阅读与声明计数，统一静态语法、引用、链接/锚点和空白检查由主线收尾；没有运行产品、测试、类型检查、构建、Rust/WASM、dev、浏览器或基准。草稿不证明真实 Windows IME、系统焦点/剪贴板、两种渲染后端、Office 独立写出重开或性能，完整格式刷与 SHEET-04 / SHEET-14 仍保持 **未验收**。

[sheet-04-format-painter--U1]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/ui/src/menu/schema.ts
[sheet-04-format-painter--U2]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/ui/src/menu/format-painter.menu.ts
[sheet-04-format-painter--U3]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/ui/src/controllers/format-painter.controller.ts
[sheet-04-format-painter--U4]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/services/format-painter/format-painter.service.ts
[sheet-04-format-painter--U5]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-conditional-formatting-ui/src/controllers/cf.painter.controller.ts
[sheet-04-format-painter--U6]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-conditional-formatting/src/services/conditional-formatting-range-transform.service.ts
[sheet-04-format-painter--U7]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-conditional-formatting/src/models/conditional-formatting-rule-model.ts
[sheet-04-format-painter--U8]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-conditional-formatting-ui/src/menu/schema.ts
[sheet-04-format-painter--U9]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-conditional-formatting/src/commands/commands/set-cf.command.ts
[sheet-04-format-painter--U10]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-conditional-formatting-ui/src/views/panel/RuleEdit.tsx
[sheet-04-format-painter--U11]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-conditional-formatting-ui/src/views/panel/RuleList.tsx
[sheet-04-format-painter--U12]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-conditional-formatting-ui/src/menu/manage-rule.ts
[sheet-04-format-painter--U13]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/controllers/format-painter/format-painter.controller.ts
[sheet-04-format-painter--U14]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/basics/cell-style.ts
[sheet-04-format-painter--U15]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/menu/menu-util.ts#L163
[sheet-04-format-painter--U16]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/menu/clear.menu.ts#L59
[sheet-04-format-painter--U17]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/ui/src/services/format-painter/format-painter-session.service.ts#L101
[sheet-04-format-painter--U18]: https://github.com/antdv-next/antdv-next/blob/main/docs/src/pages/components/modal/index.en-US.md

---

<a id="sheet-04-public-style-readback"></a>

<a id="sheet-04-public-style-readback--sheet-04-公开样式读回-dto"></a>

## SHEET-04 公开样式读回 DTO

记录日期：2026-11-25。固定参考 `E:\rust_test\univer`，v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。状态：**前端已补代码，未验收**。续接[默认样式/引用/reset](SHEET-04-formatting.md#sheet-04-default-style-inheritance)，不新增 Ribbon、插件、溢出或上下文根；没有运行测试、类型、构建、浏览器/dev、Rust/WASM、服务或性能检查。

<a id="sheet-04-public-style-readback--固定来源与实际差异"></a>

### 固定来源与实际差异

| 来源（相对固定根） | 契约 |
| --- | --- |
| `packages/core/src/types/interfaces/i-style-data.ts` | 字体 `ff/fs/bl/it/ul/st`、颜色 `cl/bg`、`n`、`tr/stf/ht/vt/tb` 和 `bd` 短字段；装饰/颜色/边框为对象，false 为 0，unset 与明确 null 分开。 |
| `packages/core/src/types/enum/text-style.ts`、`border-style-types.ts` | 水平 0–6、垂直 0–3、换行 0–3、边框 0–13；middle=2、overflow=1，不能把数组第一个同义值当实际默认。 |
| `packages/sheets/src/facade/f-range.ts`：`getCellStyleData/getFontFamily/getFontSize` | row/col 组合优先级、cell 只读直接；返回 `IStyleData`，字体读取使用 `ff/fs`。 |
| `packages/core/src/sheets/styles.ts` | 目录 ID 从实际样式目录解析；源数据扩展和直接作者来源保持。 |

此前本地 `getCellStyleData()` 只有 nested `font` 等字段，短字段消费者无法按固定 Facade 读取。本批提供短字段并保留 nested 作为本地兼容扩展，尚未输出全套固定工作簿 snapshot 或宣称全部未建模属性生效。

<a id="sheet-04-public-style-readback--前端实现"></a>

### 前端实现

- [sheet-public-style.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-public-style.ts) 提供 `sheetStyleToPublicData()`（短字段）与 `sheetStyleDataWithPublicFields()`（短字段+本地 nested），类型为 `SheetPublicStyleData/SheetApiStyleData`，已加入 index 导出。
- 只输出存在的作者属性；font false→0，颜色 null→`{rgb:null}`，装饰保留 t/c/cl/未知扩展而更新 s，数字格式和旋转保留无关来源字段。清掉装饰/数字格式/旋转/对齐时，不从来源 metadata 复活这些属性。
- `bd` 四边/六斜线逆映射回固定键；14 个线型共用 `sheetBorderStyleNumber()`，本地线型/颜色变化覆盖固定 s/cl，null、未知边和扩展保留。空 border group 输出 `{}`，不复活旧边。
- `normalizeSheetStyleInput()` 保存 ht/vt/tb 来源枚举；读回保留仍与当前属性兼容的 0/5/6 等同义值，后续真实属性改变输出新枚举。默认 middle/overflow 明确输出 2/1。
- [facade.ts](../../packages/office-studio/src/api/facade.ts) 的 `getCellStyleData('row'|'col'|'cell')` 接入该投影，`getFontFamily/getFontSize` 改读 ff/fs。cell 模式依然从已解析引用减 reset mask 的直接 patch 投影，无直接字号就没有 fs。
- 返回 DTO 和未知扩展均脱离模型；读取和调用方修改结果不添加内容历史或 revision。读回 DTO 可再作为 `cell.s` 输入，沿既有命令、权限、历史和快照链路。
- `resolveSheetStyleSource()` 核对目录 own key；普通对象原型的 constructor/toString 不会误认成目录项，确实存在的 own 同名 ID 仍可用。

这是领域样式→API DTO 的适配层，没有新增解析/公式引擎或第二套权威模型，不改变 Worker/WASM 内存协议。UI 没有新增控件，Canvas/Ribbon 输入继续使用现有 `antdv-next` 和统一 ConfigProvider。

<a id="sheet-04-public-style-readback--草稿与剩余范围"></a>

### 草稿与剩余范围

[sheet-public-style.contract.test.js](../../packages/office-studio/tests/sheet-public-style.contract.test.js) 静态计 **13 个草稿**：10 个纯契约覆盖 sparse/null/false、默认枚举、来源扩展、属性更新、全部线型/边、清除不复活、返回隔离与目录 own key；3 个 Facade 场景覆盖 row/col/direct、reset→读回再写入→历史/重开，以及读取无内容副作用。全部未运行；没有新增浏览器用例，公开 API 与实际 Canvas 输入组合需统一回归。

基础[公开轴尺寸/自动模式/隐藏](SHEET-03-axis-structure.md#sheet-03-public-axis-import)已续作，另有 17 个未运行草稿。尚未完成或未验收：完整 eastAsia/复杂脚本、上标/下标、全部装饰、theme/tint/td/pd 的行为和每属性来源保真；完整自动行高组合、轴当前值读回、目录编辑 API、全套固定 snapshot DTO；真实 XLSX/独立 Office 往返；所有浏览器/主题/焦点/IME、Worker/WASM、内存与性能。未知字段可读/可存不能算相应产品能力实现。

对服务/文件而言，短字段是边界投影，模型中的 sparse/ref/reset/默认来源仍为权威；后续需求见[后端需求](../BACKEND_REQUIREMENTS.md)，完整 Sheets / Docs / Pro 范围保持。

2026-11-26 [范围主题续作](SHEET-04-range-theme.md#sheet-04-range-themes)已将同一短字段投影用于九区段 builder/目录/API，加入默认/行列后的范围主题层，并保留缺目录规则的区域快照 blocker。该切片新增本地 Ribbon 根 1 和 46 个未运行草稿；本读回切片的根增量仍为 0、草稿数仍为 13。未知字段可读/可存不等于 Canvas 已实现相应行为，完整 fixed snapshot、Office 和主题/IME 仍未验收。

---

<a id="sheet-04-text-rotation-shrink-to-fit"></a>

<a id="sheet-04-text-rotation-shrink-to-fit--sheet-04-文字方向与缩小适应切片"></a>

## SHEET-04 文字方向与缩小适应切片

状态：开发中，SHEET-04 整体未验收。2026-11-22 静态复核；参考版本为 `E:\rust_test\univer` 的 Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。本批按用户要求保留到全部对齐后统一测试，下面的历史结果不覆盖当前改动。

<a id="sheet-04-text-rotation-shrink-to-fit--参考依据"></a>

### 参考依据

- `packages/sheets-ui/src/menu/menu.ts` 的 `TEXT_ROTATE_CHILDREN` 定义水平、左斜 45°、右斜 45°、竖排、左转 90°、右转 90°，顺序分别对应 `0`、`-45`、`45`、`v`、`-90`、`90`。
- 同文件的 shrink-to-fit 菜单项在自动换行时禁用，激活态要求 `stf=true` 且 `tb` 不为 `WRAP`。
- `packages/sheets/src/commands/commands/set-style.command.ts` 的 `SetTextRotationCommand` 将 `v` 转成 `{ a: 0, v: TRUE }`，数字角度写入 `a`；`SetShrinkToFitCommand` 写入 `stf`。
- `packages/sheets-ui/src/controllers/shortcuts/editor.shortcut.ts` 的 `EditorBreakLineShortcut` 将 Alt+Enter 接到 `BreakLineCommand`；Ctrl+Enter 提交原格。`packages/docs-ui/src/commands/commands/break-line.command.ts` 的 `doc.command.break-line` 由 Sheets 的 Docs 编辑桥处理。本地使用同一单元格草稿及独立输入规则实现这些行为。

<a id="sheet-04-text-rotation-shrink-to-fit--本地实现"></a>

### 本地实现

- `sheet-ribbon.ts` 按上游顺序提供六个文字方向状态、overflow/clip/wrap 和缩小字体填充控件。`sheet-layout-format-command.ts` 统一命令参数、重叠选区去重、过滤行处理、权限检查和混合状态；Studio / Facade 与无 Studio 工作台复用该逻辑，成功变更进入文档历史。
- `CellStyle` / `ExcelCellView` 使用 `rotationVertical` 保存竖排语义。兼容旧数值 `rotation=255`，导入归一为 `rotation=0, rotationVertical=true`。`office-parser` DTO 明确输出此布尔状态，`office-writer` 将其写成 SpreadsheetML `textRotation="255"`。
- `sheet-cell-text-layout.ts` 保留显式换行、空行、UTF-16 文本位置和字素，按文字度量换行；`cell-text.ts` 将整块多行文字旋转，竖排按字素及显式列断点布局。`scene.ts` 依据内容、类型、邻格阻挡和 pane clip 计算水平溢出；合并区域不向外溢出，选区和命中继续使用网格坐标。Canvas2D / WebGPU 共用同一布局和绘制命令。
- shrink-to-fit 按旋转后的整块边界计算比例，统一减小字体、行高及装饰线几何，不再用 Canvas `maxWidth` 单轴压缩文字。启用自动换行清除 shrink-to-fit；启用 shrink-to-fit 关闭 wrap，导入两者同时为真时 wrap 优先。`sheet-auto-fit.ts` 共用文字度量、换行、旋转和竖排布局；即时自适应尚不等于持久自动行高。
- `SpreadsheetCanvas.vue` 保留 `antdv-next AutoComplete` 的数据验证选项；wrap / 多行草稿通过其自定义输入 slot 使用 `Input.TextArea`，普通单行使用库默认 Input。`sheet-cell-edit-input.ts` 共用 Alt+Enter、Ctrl/Cmd+Enter、方向提交、Escape 和 IME 规则。多行粘贴只替换草稿选区，控件切换恢复光标，输入框按草稿内容增高并裁到当前 pane；公式栏仍共用同一草稿。当前未核验焦点、真实输入法和所有弹层行为。

<a id="sheet-04-text-rotation-shrink-to-fit--当前待统一验证"></a>

### 当前待统一验证

本批未运行测试、类型检查、前端或 Rust/WASM 构建，未执行浏览器、真实 Office 文件或性能测量。新增 / 更新用例包括 `sheet-cell-text-layout.contract.test.js`、`sheet-layout-format.contract.test.js`、`sheet-cell-edit-session.contract.test.js`、`sheet-cell-layout.browser.test.js`、`rendering/spreadsheet-editor-layout.test.js` 和 `sheet-rotation-shrink.contract.test.js`。用例存在不表示测试通过或行为已验收。

<a id="sheet-04-text-rotation-shrink-to-fit--早期实现的历史验证"></a>

### 早期实现的历史验证

以下是本次统一文字布局及输入桥改写前留下的记录，仅说明当时的版本。旧 `maxWidth` 和截图用例结果不能作为当前字号缩小、多行旋转、溢出和 TextArea 实现的验证。

- `node --experimental-strip-types --test packages/office-studio/tests/sheet-rotation-shrink.contract.test.js`：6/6 通过，覆盖菜单命令、混合旋转状态、wrap/shrink 互斥、scene 文本命令、选区高亮、竖排字素、parser DTO 归一与 model/view 往返、Canvas2D 旋转和宽度约束调用。
- `cargo test --manifest-path crates/office-parser/Cargo.toml maps_the_ooxml_vertical_text_sentinel`：1/1 通过。
- `cargo test --manifest-path crates/office-writer/Cargo.toml vertical_text_uses_the_ooxml_255_rotation_sentinel`：1/1 通过，检查输出 `styles.xml` 中的 `textRotation="255"`。
- `pnpm.cmd exec vue-tsc -b`：通过。
- `pnpm.cmd exec playwright test --config tests/browser/toolbar-parity.playwright.config.ts --grep "text rotation, vertical text and shrink-to-fit" --reporter=list`：测试用例 1/1 通过，截图比较确认旋转、竖排、缩小适应产生重绘，撤销/重做恢复对应样式。Playwright runner 在测试完成后停留于 Vite webServer 清理阶段。

<a id="sheet-04-text-rotation-shrink-to-fit--未验收"></a>

### 未验收

- 当前浏览器用例尚未运行；多选、过滤 / 隐藏轴、冻结 pane、混合状态、权限失败、主题 / classic / grid / More、编辑历史和重开均须统一验证。
- 编辑输入仍是未旋转的 DOM 输入框，竖排/旋转编辑中的光标方向和输入布局未核实。单元格选择命中不依赖旋转字形坐标。
- XLSX 导入测试覆盖 OOXML 255 语义映射，写出测试检查生成的 XML 属性；未使用独立第三方 XLSX 文件验证导入、编辑、导出、重开往返。
- 新 Canvas2D 行为用例记录实际文字绘制和变换，尚未执行；WebGPU 设备级渲染、设备丢失和恢复未单独核验。没有同数据集的前后性能 / 内存测量。
- 完整 Unicode 行断、shaping、双向文字、字体加载后的受影响布局、富文本范围格式和全部水平 / 垂直分布对齐仍需补齐；`Intl.Segmenter` 不可用时的组合字素回退正在补充。旋转 / 竖排 general 对齐尚须沿上游实际绘制和 Docs skeleton 追踪，不能仅由 overflow clip 分支推断。
- SHEET-04 的主题、默认样式、完整边框、格式继承、范围主题及全部 Office 往返仍未验收。

<a id="sheet-04-text-rotation-shrink-to-fit--2026-11-27-布局组续核"></a>

### 2026-11-27 布局组续核

固定版 [Sheets schema](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/menu/schema.ts)、[menu.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/menu/menu.ts) 与本地 [sheet-ribbon.ts](../../packages/office-studio/src/components/spreadsheet/sheet-ribbon.ts) 的布局组根集合一致。按 grid 从上到下、从左到右核对如下；classic 按 schema order 排列同一集合。

| grid | classic order | 本地根入口 | 子项顺序与真实命令 |
| --- | --- | --- | --- |
| r1c1 | 0 | `sheet.menu.horizontal-align` | 左、居中、右；`sheet.command.set-align`，固定别名 `set-horizontal-text-align` |
| r1c2 | 6 | `sheet.menu.text-wrap` | 溢出、自动换行、截断；`sheet.command.set-wrap-strategy`，固定别名 `set-text-wrap` |
| r1c3 | 8 | `sheet.menu.text-rotation` | 水平、左斜 45°、右斜 45°、竖排、左转 90°、右转 90°；`sheet.command.set-text-rotation` |
| r2c1 | 3 | `sheet.menu.vertical-align` | 顶端、垂直居中、底端；`sheet.command.set-vertical-align`，固定别名 `set-vertical-text-align` |
| r2c2 | 7 | `sheet.command.set-shrink-to-fit` | 单个开关，无子菜单 |
| r2c3 | 9 | `sheet.menu.merge` | 全部、垂直、水平、取消；[合并证据](SHEET-02-selection-editing.md#sheet-02-merge-clear) 记录对应模型与历史路径 |

本组分类计数：常驻根 6，弹出子项 19（水平 3、换行 3、旋转 6、垂直 3、合并 4）；本组没有另增插件或上下文根入口。More 只是同一 schema 的溢出投影，不新增功能计数；此计数不代表实现或验收完成，也不代表全部 Sheets / Pro 入口。

[set-style.command.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/commands/set-style.command.ts) 的五个布局命令进入 `SetStyleCommand`，分别写 `ht`、`vt`、`tb`、`stf`、`tr`，保留其他字段，跳过筛选行并通过 `SetRangeValuesMutation` 组织撤销重做。`tb=WRAP` 清除 `stf`；开启 `stf` 时若原 `tb=WRAP` 则改为 `UNSPECIFIED`。本地将后者归一为 `overflow`，model / view 共用 [sheet-layout-format-command.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-layout-format-command.ts)，Studio 事务保留内容、有效样式继承及文档历史隔离；Facade 始终传明确的布局值。

固定 `SetShrinkToFitCommand` 在省略 value 时读取末选区 `primary.actualRow / actualColumn` 的 composed `stf`，将一次翻转结果应用到所有选区。本次把本地第一段起点翻转改为实际主格翻转：输入沿用字号命令的 `{ primary: { row, col } }` 协议，model / view 在写入前检查该坐标属于目标范围；[office-studio.ts](../../packages/office-studio/src/api/office-studio.ts) 的隐式当前选区使用实际 primary。[ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 传 `selectedKey` 对应的 primary，Ribbon 去掉由混合态推导的显式 value；独立工作台进入相同算法。原 model 的 styleContext 参数位置保留，新 primary 附加到第 7 参数，view 附加到第 5 参数。

后续主线已将 [getSheetViewLayoutFormatState](../../packages/office-studio/src/features/sheet-workbench/sheet-layout-format-command.ts) 和工作台布局状态接到实际 primary：水平、垂直、换行、旋转与 shrink 菜单读取主格的有效样式，shrink 禁用与激活读取同一主格的 wrap / stf。选区包含其他换行状态不再改变主格按钮状态。水平、垂直、换行和旋转菜单按 `drawingFocused` 隐藏；字体组继续保留原有共同值 / 混合值语义。对应 UI 与模型草稿已落盘，未运行。

保留差异：显式 API 范围省略 primary / value 时，本地按目标末段起点翻转；固定命令即使带 range 也读取当前选区 primary。本地避免借用其他表的活动主格。固定 API 的分布对齐与全部自动行高 interceptor 不在本次主格和显隐修复中验收。

[sheet-layout-format.contract.test.js](../../packages/office-studio/tests/sheet-layout-format.contract.test.js) 新增 3 个真实 model / view 契约草稿：实际 primary 与末段缺省值、继承主格和稀疏范围、非法主格的事务原子性；扩展既有 Studio / Facade 用例覆盖实际选区、显式范围、显式 primary、撤销重做及内部保存重开。主线在 [sheet-cell-layout.browser.test.js](../../packages/office-studio/tests/sheet-cell-layout.browser.test.js) 补真实工作台的 primary / 状态草稿。全部测试、类型、构建、Rust/WASM、浏览器、主题 / 焦点 / IME 与文件样本验证继续后置，本次仍未验收。

<a id="sheet-04-text-rotation-shrink-to-fit--layout-input-session-review"></a>

<a id="sheet-04-text-rotation-shrink-to-fit--2026-11-27-布局输入会话续核"></a>

### 2026-11-27 布局输入会话续核

本批属于 SHEET-04 的 Ribbon 状态和 Sheets 输入控制器。固定版 `packages/sheets-ui/src/menu/menu.ts` 的水平、垂直、换行、缩小字体与文字方向 factory 分别位于 633、708、783、840、911 行；禁用调用位于 682、757、832、867、963 行，均未传 `supportCellEdit=true`。`menu-util.ts:163` 默认不支持单格编辑，191–192 行禁用当前单格编辑器可见或公式栏焦点状态。原本地 `layoutDisabled = fontDisabled` 未覆盖普通输入，迟到的布局 execute 仍会先 `finishEdit` 提交草稿；组字期间已有字体禁用不能代替这一条件。

[ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 复用既有 `canQuickFormatSelection`，传递可选 `SheetRibbonState.layoutEditable`，并在自动提交前检查已有 `SHEET_LAYOUT_FORMAT_COMMAND_IDS`。[sheet-ribbon.ts](../../packages/office-studio/src/components/spreadsheet/sheet-ribbon.ts) 的原布局禁用值加入 `state.layoutEditable === false`，同步五个格式根及 15 个子项；原合并禁用基值继续继承布局状态，合并仍经前批自己的 11 ID 会话守卫。未传字段保持调用方行为，普通字体草稿格式能力保持独立。两份生产文件本批差异为 `+4/-1` 行，不新增 UI handler、Ribbon 入口、领域/API、算法、保存或 Worker/WASM 协议。

十二个已定义布局 ID 为 `sheet.command.set-align`、`set-vertical-align`、`set-wrap-strategy`、`set-wrap`、`toggle-wrap`、`set-shrink-to-fit`、`set-text-rotation`，以及原 `set-horizontal-text-align`、`set-vertical-text-align`、`set-text-wrap`、`set-horizontal-alignment`、`set-vertical-alignment` 五个别名，均带相同前缀。此处只在既有 UI 分发前拦截，不将 API/别名定义计为新增 UI handler；外部 API 和原 model/view 命令不变。

绘图显隐已由前批实现，本批仅回读：水平、垂直、换行、文字方向和合并根在普通绘图焦点下隐藏，shrink 根保留 Sheets 显隐并由能力禁用，与固定 factory 一致。原主格有效样式读回、wrap/shrink 互斥、角度/竖排、筛选行处理、选区权限、内容历史与内部保存契约保留。本组仍为常驻根 6、子项 19，More 为同一集合的投影；没有新增插件或上下文根。分布对齐、全部自动行高与旧证据中的其他缺口没有据此验收。

[原旋转/缩小合同草稿](../../packages/office-studio/tests/sheet-rotation-shrink.contract.test.js) 新增 1 声明/1 计划，当前 7 声明/7 计划；核对可选能力、字体/工作表权限、六根/十九子项的位置与 invocation、禁用期间主格激活态、字体独立性及原绘图显隐。原 shrink 用例的两处 `params: true/false` 预期改为真实 `params: undefined`：固定 `set-style.command.ts:579` 的 `SetShrinkToFitCommand` 在省略 value 时读取实际 primary，本地前批已移除 Ribbon 显式值，仍由共享命令翻转；本批只纠正旧草稿，不更改该实现或早期历史运行记录。

[原单格布局浏览器草稿](../../packages/office-studio/tests/sheet-cell-layout.browser.test.js) 新增 1 声明，按 cell/formula × classic/grid 展开 4 个计划用例；原 12 声明/16 计划更新为 13 声明/20 计划。夹具只补真实 revision/成功命令观察，仍使用原 Studio、Facade、Canvas2D 与 ConfigProvider。普通输入、合成 composition 和明转暗期间核对五根禁用、十二个合法参数的迟到 execute 不提交草稿、不改模型/revision/历史/成功命令；组字结束但仍编辑则继续禁用。Escape 后从真实菜单应用竖排，保留原值/公式/字体及邻格，覆盖一次格式历史、撤销重做和内部 JSON 重开。公式样本通过现有 `FRange.setFormula` 创建，未新增产品测试接口。

本批只读实际源码/diff、写原草稿并核对声明数量；测试、类型、构建、dev/浏览器、Rust/WASM、Office 样本和基准均未执行，运行数为 0。所有功能状态继续未验收。绘图显隐仅有 schema 草稿；原生 Windows IME、主题/焦点、独立 view 输入集成、两渲染后端、复杂 Office 样本和真实性能仍需统一验证。
