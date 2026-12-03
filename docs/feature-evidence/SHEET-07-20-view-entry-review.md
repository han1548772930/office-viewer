# SHEET-07 / SHEET-20：View 入口与视图链路续核

日期：2026-11-27。固定参考为 Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`；本次读取的 `E:\rust_test\univer` 工作树无在途改动。

状态：冻结、网格线、视口、缩放和十字高亮仍未验收；下表保留首批盘点基线，最新实现见 [冻结／网格线](#sheet-view-implementation-2026-12-03) 和 [底栏／缩放／引用选择](#sheet-view-session-2026-12-03)。

## 六个根入口与分类

固定 [Sheets UI schema][schema] 的 View 声明四个根；[drawing schema][drawing-schema] 增加背景图，[crosshair schema][crosshair-schema] 增加十字高亮，合计六个根。常驻核心声明为 4、OSS 插件扩展为 2；扩展根属于同一个常规 View 集合，不能重复相加。classic 按分组和 order 排列，grid 坐标属于声明位置，背景图与缩放的上游 column=2 声明存在重叠，运行时布局仍需核实。

| 标签 / 分组 | order / grid 声明 | 上游入口与动作 | 本地入口及当前状态 |
| --- | --- | --- | --- |
| 冻结 / DISPLAY | 0；r1c1、跨两行、showLabel | `sheet.toolbar.sheet-frozen`；六项 selection / row / column / first-row / first-column / cancel | `sheet.command.freeze-selection` split，四项 selection / first-row / first-column / unfreeze；行/列独立入口缺失 |
| 背景图 / DISPLAY | 0.5；r1c2、跨两行、showLabel | `sheet.menu.worksheet-background-image`；add / delete 两项 | 同名根及既有两项，属于 SHEET-19，本批未改 |
| 缩放 / DISPLAY | 1；r1c2 | `sheet.menu.zoom-ratio` → `sheet.command.set-zoom-ratio-from-toolbar`；50/75/100/125/150/175/200/400 | `sheet.operation.set-zoom`，相同八档，位于 r1c3 |
| 十字高亮 / DISPLAY | 2；r2c2 | toggle / set-color；16 个主题 token，色板八列两行 | 同名两项 operation、八色菜单，位于 r2c3；本批恢复实际接线 |
| 网格线 / VISIBILITY | 0；r1c1 | `sheet.command.toggle-gridlines`；激活态跟随活动表配置 | 同名根与持久模型字段，已接 `commitHistory` |
| 全屏 / VISIBILITY | 1；r2c1 | `ToggleFullscreenOperation` / `FullscreenMenuItemFactory` | `sheet.operation.toggle-fullscreen`，使用工作台宿主与 fullscreenchange；本批未改 |

冻结六个子项、背景图两个子项、缩放八个选项及十字高亮十六个颜色选择分别记录，不将其算成新的根。窄屏 More 复用现有根与子项，不增加功能数；本批未执行窄屏运行态清点。

同功能的上下文声明另计：冻结在 MAIN_AREA、COL_HEADER、ROW_HEADER 各一个根，分别包含 6 / 3 / 3 个动作声明；底栏另声明网格线一个根及十字高亮一个根。背景图插件另在 MAIN_AREA、COL_HEADER、ROW_HEADER 声明同一个 `SaveCellImagesCommand`，属于 SHEET-19 的三处挂载，不是三个新功能，也不属于 View 常驻根。对象浮动工具及其他 Pro 注册不在本节重新计数，完整目标继续按全局入口表推进。

冻结及网格线的上游 factory 使用 workbook editable / worksheet edit 权限；冻结行、列的上下文动作根据当前末选区 primary / range 首坐标显隐。缩放、十字高亮按 Sheets 宿主显隐，十字高亮不要求内容编辑权限。上游颜色选择跟随 ThemeService；本地颜色列表仍是固定 RGBA，完整主题色板对齐尚未完成。

## 模型、坐标、历史与保存

[冻结 UI 命令][freeze-ui-command] 使用当前末选区的 primary 首坐标，缺失 primary 时才取 range 首坐标；0 边界转为 1，整行 / 整列选择仅冻结对应轴。它同时使用 `sheetViewStartRow/Column`，将 `startRow/startColumn` 与 `ySplit/xSplit` 分开表达从当前可视起点冻结的区间。[SetFrozenCommand][freeze-command] 和 [SetFrozenMutation][freeze-mutation] 保存这些字段，并登记正向 / 逆向 mutation。

本地 [sheet-workbench.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-workbench.ts) 的 `frozenPaneCountsForSelection` 仅返回 range 左上角的行列计数；[ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 的冻结选择调用该函数，首行 / 首列固定为 1，行列标题上下文则采用 index+1。它没有表示非零可视起点的冻结模型，也没有按 primary 或 rangeType 选择轴。本批保留这些差异，未以局部计数修改宣称完整冻结对齐。

[SpreadsheetGeometry](../../packages/office-studio/src/rendering/spreadsheet/layout.ts) 已真实建立滚动正文、冻结行、冻结列及冻结交点四个 pane；cellRect、hitTest、scrollForCell、选区及输入布局共用尺寸索引和冻结变换。[SpreadsheetCanvas.vue](../../packages/office-studio/src/components/spreadsheet/SpreadsheetCanvas.vue) 按工作表保存运行期 scrollLeft/scrollTop，工作台按工作表保存选区、anchor、activeRangeIndex 和 zoom。不能将现有实现概括为只画一条冻结线。

[excelViewAdapter.ts](../../packages/office-studio/src/services/excelViewAdapter.ts) 双向保留 frozenRows / frozenCols 与 showGridlines。[Facade](../../packages/office-studio/src/api/facade.ts) 的冻结 / 网格线设置通过 `mutateWorkbook`；工作台目前直接修改视图模型并调用 `commitHistory`，命令入口与 Facade 仍需统一验收。上游网格线同样是持久 mutation 和内容历史；本地网格线不应改成纯视图临时值。

[缩放 toolbar 命令][zoom-toolbar] 限定 10–400% 并转入 [SetZoomRatioCommand][zoom-command] / [SetZoomRatioOperation][zoom-operation]。本地八档选择及底栏减 / slider / reset / 加四项控件复用工作台 zoom 值，实际 Canvas 使用 zoom/100；运行期每表会话存在，但公开 `zoom/getZoom` 及原生快照重开后的每表 zoom / scroll 恢复没有闭环。上游对可见单元格编辑器的缩放限制、本地输入中缩放行为以及 chart sheet 的视口政策另留未核实项。

## 本批十字高亮实际改动

[上游 operation][crosshair-operations] 的 toggle 只切 enabled，set-color 在设置颜色时开启高亮。[服务][crosshair-service] 默认关闭，维护独立视图状态及主题 token，不登记内容 mutation。[render controller][crosshair-render] 跟随选择及活动表，排除覆盖整行 / 整列的选择，合并多选择的外部横纵范围；公式引用选择使用单独服务。

本批开始时，现有 Ribbon 根、八色菜单、Canvas prop 和 [scene](../../packages/office-studio/src/rendering/spreadsheet/scene.ts) 绘制已经存在，但 ExcelWorkbench 没有 enabled / color 状态、operation handler 或 Canvas 传参，入口无法产生高亮。本批补回以下实际链路：

- 工作台维护默认关闭的 enabled 和当前 RGBA；toggle 切换，set-color 更新并开启。
- Ribbon 反映 enabled，八色菜单反映当前颜色，Canvas 接收同一视图状态并复用现有跨 pane 裁剪。
- 两项 operation 跳过通用 finishEdit；有输入会话时调用现有 `restoreCellInputFocus`，无会话时恢复 Canvas 焦点。未写工作簿、modified 或内容历史。

本批沿用 `antdv-next` Button / Menu / Popover 及既有 ConfigProvider，不新建原生控件。当前色板仅八色，与上游十六个主题 token 不等价；底栏十字高亮入口、独立 enable / disable Facade、公式引用选择切换和服务跨工作台实例生命周期尚未接通。本批没有修改 `crosshairHighlightRanges` 算法或 Worker/WASM 协议，没有性能优化结论。

## 草稿与未验收项

[sheet-crosshair-highlight.contract.test.js](../../packages/office-studio/tests/sheet-crosshair-highlight.contract.test.js) 移除以源文本正则代替行为的断言，直接检查真实 Ribbon / Menu 的 operation、当前颜色，以及冻结、隐藏轴、滚动、缩放场景中的单元格中心裁剪和去重。原场景误用 x 坐标判定选区被覆盖，现改为验证选区中心不在高亮矩形内。

[sheet-view-toolbar.spec.ts](../../tests/browser/sheet-view-toolbar.spec.ts) 与 [独立配置](../../tests/browser/sheet-view-toolbar.playwright.config.ts) 是未运行草稿：覆盖 toggle / 选色自动开启、内容与历史不变、当前颜色、Canvas 焦点、单元格输入草稿保留与取消。未验证 Windows IME、明暗主题、More、原生文件保存/重开、WebGPU / Canvas2D 实际绘制或大样本性能；SHEET-07 / SHEET-20 保持未验收。

本批只读检查：限定文件 diff 空白检查通过，十字高亮 `.mjs` 草稿通过 `node --check` 静态语法解析；本文 10 个本地文件目标与 12 个固定版上游源码目标均存在，提交一致。浏览器草稿没有运行，未执行类型、构建或性能验证。

[schema]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/menu/schema.ts
[drawing-schema]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-drawing-ui/src/menu/schema.ts
[crosshair-schema]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-crosshair-highlight/src/menu/schema.ts
[freeze-ui-command]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/commands/commands/set-frozen.command.ts
[freeze-command]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/commands/set-frozen.command.ts
[freeze-mutation]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/mutations/set-frozen.mutation.ts
[zoom-toolbar]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/commands/commands/set-zoom-ratio-from-toolbar.command.ts
[zoom-command]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/commands/commands/set-zoom-ratio.command.ts
[zoom-operation]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/commands/operations/set-zoom-ratio.operation.ts
[crosshair-operations]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-crosshair-highlight/src/commands/operations/operation.ts
[crosshair-service]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-crosshair-highlight/src/services/crosshair.service.ts
[crosshair-render]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-crosshair-highlight/src/views/widgets/crosshair-highlight.render-controller.ts

## 2026-12-03 补查：持续可见的网格线不等于颜色契约已对齐

冻结裁剪、网格/行列头和视图导线见 [线条续修](SHEET-02-selection-editing.md#canvas-strokes-2026-12-03)。固定 `packages/sheets/src/facade/f-worksheet.ts::setGridLinesColor/getGridLinesColor` 走 `sheet.command.set-gridlines-color`、worksheet config 的 `gridlinesColor` 和独立历史；`engine-render/src/components/sheets/spreadsheet.ts` 还有用户配置与默认色优先级。补查时本地只有显隐；下节记录本续批实际补齐的路径，不把实现等同于验收。

<a id="sheet-view-implementation-2026-12-03"></a>

## 2026-12-03 续批：冻结六项、网格线颜色、十六项十字高亮

- **冻结：**固定 `set-frozen.command.ts` 将首滚动坐标和冻结数量分开，Facade 两参数为含端点的冻结区间。工作台冻结仍是一个 View 根，由 4 项补到 **6 项**；正文内部普通单元格的上下文 6 项，行、列标题各 3 项（正文处的行/列动作在首行/列可隐藏）。使用既有 `antdv-next` Ribbon / Menu 组件；独立面板或新原生控件数为 0。工作台沿选区 primary、rangeType 和实时可视起点决定动作，OfficeStudio 命令和 Facade 使用同一持久模型和文档历史；`getFrozenRows/Columns` 保留固定版返回首滚动索引的语义，`getFrozenRow/ColumnRange` 返回实际固定区间。几何同时调整 Canvas 四 pane、冻结线/表头、命中、输入与验证浮层、选区、头部拖拽和绘图投影。插删轴更新固定区间。XLSX 在 `sheetView` 写视图起点、在冻结 `pane` 写 split 和首滚动格；生产 Parser 复用已有的 worksheet XML 扫描恢复起点，不另扫大表。[命令](../../packages/office-studio/src/api/sheet-freeze-commands.ts) · [几何](../../packages/office-studio/src/rendering/spreadsheet/layout.ts) · [原生视图 Writer](../../crates/office-writer/src/xlsx_native_compat.rs)
- **网格线颜色：**固定 `set-gridlines-color.command.ts` / `set-gridlines-color.mutation.ts` 和 `spreadsheet.ts` 的语义落在 `gridlinesColor`、`setGridLinesColor/getGridLinesColor`、命令事件、工作表编辑权限及工作簿撤销/重做；`undefined/null` 恢复默认，显隐与颜色独立。不新增上游没有的颜色按钮。共享场景把解析后的颜色送给 Canvas2D / WebGPU；边线像素规则继续见 [渲染证据](SHEET-02-selection-editing.md#canvas-strokes-2026-12-03)。XLSX 使用 `sheetView.defaultGridColor/colorId` 及共享索引色表，复用已有颜色；分配新色时避开输出中已被标签色、样式、条件格式或迷你图引用的槽。Office 互操作只承诺原生不透明色投影：半透明颜色保存 XLSX 时在白底合成并返回警告，项目快照保留原 CSS；索引耗尽明确报错，不悄悄改写已用颜色。[命令](../../packages/office-studio/src/api/sheet-gridline-commands.ts) · [Writer](../../crates/office-writer/src/xlsx_gridline_colors.rs) · [Parser](../../crates/office-parser/src/sheet_dimension_sidecar.rs) · [Open XML SheetView 规格](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.sheetview?view=openxml-3.0.1)
- **十字高亮：**对照 `sheets-crosshair-highlight/src/services/crosshair.service.ts` 与 `packages/themes/src/default.ts`，一个根保持不变，场景色板从 8 个常量改为 8 个主题槽 × 2 档透明度，合计 **16 个**；保留 `highlight.background.1` 至 `.16` 的 token，随活跃 `antdv-next` 主题重新解析，选择颜色自动开启，不写工作簿历史。继续使用现有菜单布局，不以每行位置当作新能力。独立 enable/disable 公共 Facade、底栏入口、公式引用选择与窗口间实例状态仍未齐。[色板](../../packages/office-studio/src/features/sheet-crosshair/crosshair-highlight.ts)

新增或补写 [命令/权限/冻结几何草稿](../../packages/office-studio/tests/sheet-gridlines.contract.test.js)、[XLSX 二进制草稿](../../crates/office-parser/src/sheet_dimensions_roundtrip_tests.rs)、[色板草稿](../../packages/office-studio/tests/sheet-crosshair-highlight.contract.test.js) 和 [浏览器 View 草稿](../../tests/browser/sheet-view-toolbar.spec.ts)。只做源码语法与差异静态检查；真实 Excel Save As/重开、两种渲染后端、非零起点下的完整键盘导航/编辑/绘图、缩放与视口每表恢复尚未验收；不声明整个 SHEET-07 / SHEET-20 完成。


<a id="sheet-view-session-2026-12-03"></a>
## 2026-12-03 续批：工作表视图和公式引用选择

| 对照入口 | 已落盘的真实操作 | 持久化与状态 |
| --- | --- | --- |
| [底栏宿主](../../../univer/packages/sheets-ui/src/views/sheet-container/SheetContainer.tsx)、[插件 schema][crosshair-schema]、[核心 schema][schema] | `OTHERS` 两个根按十字高亮（order 0）、网格线（order 1）排列；十字高亮是 toggle + 16 色，网格线走同一个 Ribbon 内容命令。嵌入标签不显示两项。使用 Antdv Button / Dropdown / Tooltip，主题 token 随宿主。 | 两个是不同位置的复用挂载，不新增常驻根或新功能；网格线延续 ACL 与内容历史。 |
| [FUniver 十字高亮](../../../univer/packages/sheets-crosshair-highlight/src/facade/f-univer.ts) 与 [固定命令][crosshair-operations] | 同一 OfficeStudio 在 Ribbon、底栏、子工作台和 `setCrosshairHighlightEnabled/getCrosshairHighlightEnabled` 共用 toggle / enable / disable / set-color；重复 enable/disable 返回 false，保存上一次颜色。向 Facade 发布 `CrosshairHighlightEnabledChanged`（颜色操作同上游不发此事件）。 | 纯实例视图，不写内容撤销、文件或协作；独立 OfficeStudio 实例互不影响。 |
| [FWorksheet 缩放](../../../univer/packages/sheets-ui/src/facade/f-worksheet.ts)、[缩放控制器](../../../univer/packages/sheets-ui/src/controllers/render-controllers/zoom.render-controller.ts)、[滚轮规则](../../../univer/packages/engine-render/src/basics/zoom.ts) | 八项 Ribbon 档位、底栏减/滑块/重置/加、画布焦点 Ctrl+滚轮使用同一工作表目标与 10–400% 范围。`zoom/getZoom` 可设置非活动表；可见单元格/公式栏会话阻止普通缩放命令。缩放保留当前逻辑滚动位置，切回标签按工作簿/表恢复，显式“查找定位”仍揭示命中。 | 按工作表保存 view ratio、不占内容历史，公开快照 `zoomRatio`、项目快照 `zoom`；原生导出在快照上叠加后交给现有 XLSX `zoomScale` 链。滚动仍是本地视图状态，不写入作者内容。 |
| [引用选区消费][crosshair-render] | 编辑当前表公式时，在可插入操作数或已有引用的位置可点选、拖选区域和拖选整行/列；预览不移动作者选区、不提交工作簿，鼠标松手将引用写入同一个输入草稿，由原有确认命令一次提交。十字高亮读取引用选区而非普通选区，整行/列只画引用轮廓，不生成十字。轮廓使用与选框相同的冻结区域裁剪与物理像素描边。 | 复用现有公式引用扫描，不新增公式引擎。**跨表拾取、公式对话框的引用选区和 chart sheet 自动适应视口**未齐；这些不是仅需运行验证的项目。 |

本续批的常规 View 根仍为 **6**，运行时/窄屏未重新盘点。新增 [公开操作、快照、滚轮和公式 slot 草稿](../../packages/office-studio/tests/sheet-view-operations.contract.test.js)，补 [双后端共用场景草稿](../../packages/office-studio/tests/sheet-crosshair-highlight.contract.test.js) 及 [底栏、逐表缩放、公式引用浏览器草稿](../../tests/browser/sheet-view-toolbar.spec.ts)。.xlsx 的真实 Excel 重开、跨后端实测、输入法、权限及缩放边界均未验收；草稿未运行。

<a id="sheet-reference-session-2026-12-03"></a>

## 2026-12-03 续接：跨表与函数参数引用选区

固定 [use-switch-sheet](../../../univer/packages/sheets-formula-ui/src/views/formula-editor/hooks/use-switch-sheet.ts)、[use-sheet-selection-change](../../../univer/packages/sheets-formula-ui/src/views/formula-editor/hooks/use-sheet-selection-change.ts) 和 [editor-bridge](../../../univer/packages/sheets-ui/src/controllers/render-controllers/editor-bridge.render-controller.ts) 区分作者单元格与查看的引用表：支持跨表的公式编辑器切表后刷新引用轮廓，peer 范围限定表名；进入 Chart 表先收束 Grid 编辑。此前本地切表一律 finish/cancel 的缺口，本批替换为以下生产链路，状态仍未验收。

- [ExcelWorkbench](../../packages/office-studio/src/components/ExcelWorkbench.vue) 保留作者的 session/key/recorder、独立切换显示表的选区/缩放/滚动；普通单元格文本切表仍提交。合法操作数/引用位置可切到 peer，单格 Canvas 输入在 peer 隐藏，公式栏保留作者地址和草稿。确认先同步回到作者表，再复用既有单格输入事务、验证、权限、内容历史和保存；Escape 返回作者且不提交。
- [引用 helper](../../packages/office-studio/src/features/sheet-workbench/sheet-formula-reference-pick.ts) 的轮廓以作者表解释未限定地址，以显示表筛选已限定地址；选取 peer 时复用统一表名转义和绝对标记。gesture owner 含显示 sheet ID、会话、文字版本和光标范围，旧表松手回执不写入新表；源表/范围查看权限及作者编辑权限在实际应用时重核。嵌入表、Chart 表、组字、被撤销权限和失活宿主不沿用引用选择。
- [SheetFunctionDialog](../../packages/office-studio/src/components/spreadsheet/SheetFunctionDialog.vue) 每个实际参数增加“选择区域”，表达式页增加一个对应入口；复用 `antdv-next` Form/Input/Button/Modal，选择时收起主 Modal，使用无 mask、无焦点锁定的紧凑 Modal，允许操作 Canvas 与工作表标签。选择值属于参数草稿；完成才替换当前参数，取消保留原值，再回到主窗。标量/完整参数可显式替换，部分文字只在合法引用位置选取；IME 中暂停选择与完成。
- 插入目标在打开函数窗时捕获，带 studio/unit/sheet/key/revision；查看 peer 不改变插入目标。插入前验证原目标与版本，返回作者表后才创建公式栏草稿；最终仍由原确认命令发布一次历史。对话框关闭、产品/用户/宿主切换清理选择，内容修订变化拒绝过期插入。[SheetFooter](../../packages/office-studio/src/components/spreadsheet/SheetFooter.vue) 的全部工作表按钮/菜单沿用统一编辑器 focus owner，避免打开目录就提前提交。

本批没有新增常驻 Ribbon 根、View 根、函数名称、内容模型或 Worker/WASM 协议。函数参数入口是现有函数窗下的动态子控件（按本次实际参数槽数，每槽一个；表达式页一个），不能把 520 个名称或参数槽数当作新增功能完成数。图表工作表 fit 由共享主任务实现，本批仅接主图 props、动态 header/居中坐标、自动 fit 回执与 zoomToFit 状态；手动缩放关闭 fit，Chart 表不显示公式栏或启动单格输入。

[合同](../../packages/office-studio/tests/sheet-view-operations.contract.test.js) 新增 2 条，覆盖作者/peer 轮廓归属、单引号、绝对地址、参数 token/字面量/组字与整参数替换；统一阶段该文件已在 [六文件定向轮](../../test-results/final-batch-2026-12-03/sheets-six-contracts-fixed.log) 通过，参数 caret 草稿由 25 修正为实际引用文本末端 27。[原浏览器专项](../../tests/browser/sheet-view-toolbar.spec.ts) 的 4 个引用场景最终 **4/4 通过**，见 [Playwright 结果](../../test-results/final-batch-2026-12-03/sheet-view-reference-playwright-final.log)，包含作者单历史及撤销、Escape/普通切表输入、参数完成/取消与目标恢复、外部修订后拒绝；其他未选 Toolbar 场景不计通过。

新增 [独立真实 Canvas 浏览器契约](../../packages/office-studio/tests/sheet-formula-reference.browser.test.js) **3/3 通过**，见 [Vitest/Edge 结果](../../test-results/final-batch-2026-12-03/sheets-formula-reference-browser-final.log)：单引号 peer 与 `$` 绝对地址共用、作者格唯一提交/undo/redo、peer Escape 不写模型、参数取消后重新拖选并在原格确认。实际复现并修复参数选择快速重开时主 Modal 退场 mask/wrapper 吞掉 Canvas 手势、再发送关闭事件的问题；选择活跃期间移除主窗 mask、退场层 pointer events，并忽略旧主窗关闭事件。Canvas 的双击编辑同样避开当前/刚结束的引用选择，参数 picker 无需伪造 cell editingKey。以上使用 Canvas2D，真实 IME/权限撤销、WebGPU、独立 Office 保存重开与性能仍未验收。

实现阶段的限定只读静态检查：6 份生产/草稿文件、3 个 Vue 模板和 229 处相对引用无语法/缺失路径；两份 Sheets 证据的 101 条本地链接存在，持有文件 `git diff --check` 通过。当时尚未执行运行验证；统一阶段以上述真实日志为准，不把历史静态结果转记为新版本验收。

<a id="chart-sheet-clipboard-2026-12-03"></a>

## 2026-12-03 续接：图表工作表只处理对象剪贴板

固定发布缓存 [sheets-chart-ui v1.6.0](../../.research.local/univer-1.6.0/packages/sheets-chart-ui/lib/es/index.js) 的 `chart-sheet-paste.onBeforePaste` 在 CHART 工作表仅接受 copy cache 的 `skipCellCopy === true`；同一控制器提供主图无 focus 时的 copy/edit 回退。这里引用的是项目内已存在的固定研究缓存，没有安装商业 SDK，也不声称知道闭源内部代码。本批不增加常驻/上下文根或新的图表类型，限制的是隐藏 Grid 的输入路径，图表与图片继续保留可执行对象操作。

- [工作台](../../packages/office-studio/src/components/ExcelWorkbench.vue) 将 Chart 页的格格式化能力、单格输入、公式栏与直接 `setCellValue` 关闭；空白画布 copy/cut、Ctrl/Cmd+C/X 和 Enter/F2 转入共享主任务的 `ChartOverlay.routeClipboardCommand`。复制/编辑回退主图，已选图片保留原图像链；主图剪切不落到隐藏 A1。Ribbon 使用实际图源读取权限判断 copy，格专用的选择性复制/粘贴不可执行。
- [剪贴板 UI controller](../../packages/office-studio/src/components/spreadsheet/use-sheet-clipboard.ts) 新增内部 `cellClipboardEnabled` 宿主能力。在 Chart 页，普通 TSV/HTML、旧单元格 cache、原始图片 HTML/files 与 recent 模式重写在格算法和入站远程图片准备前拒绝；没有更改单元格、清除缓存、生成 copy mark 或新增内容历史。经验证的 image-object token 仍复用原对象复制/粘贴、源权限和单次历史。
- `pasteDrawingContent` 在实际系统内容读取后，仅对匹配的 chart-object token 调用 `ChartOverlay.pasteDrawingClipboard` 并等待真实 Promise 结果。普通 Grid 同样可接这个对象回调，图表页复制到普通表不把 token 当作单元格文本；图片 token 继续原分支，系统内容不匹配旧 chart cache 时不抢占。原生 paste 仍由已有 ChartOverlay capture 先识别图表对象。
- 跨表公式输入另加晚到原单格宿主事件守卫：显示 peer 时只接受同一作者会话的公式栏事件，隐藏/卸载的 cell 输入不能回写草稿；最终事务仍先同步回作者表。嵌入表判定按真实 studio domain metadata 查找，不向 ExcelSheetView 搬运未知字段。

[UI 合同](../../packages/office-studio/tests/sheet-clipboard-ui.contract.test.js) 新增 3 条（两种宿主/成功拒绝分支展开），覆盖实际模型与历史不变、原生事件拦截、等待对象结果及真实图片对象粘贴；该文件已在 [六文件定向轮](../../test-results/final-batch-2026-12-03/sheets-six-contracts-fixed.log) 通过。两处旧 native paste 草稿改为等待真实异步粘贴完成后再核对模型，原有新选区/不抢焦点、富文本/链接与一条历史断言保留。[独立浏览器专项](../../tests/browser/sheet-chart-clipboard.spec.ts) 的 2 条由主任务在 4208 统一运行；fixture 从 app root 404 的 `/packages/...` 改用实际 `/@fs/` 源 URL，最终结果见 [统一验证](COMMON-unified-validation-2026-12-03.md)。原生剪贴板权限、图片/图表在实际双后端宿主的切换、用户和权限重入、保存/独立 Office 重开仍待统一验收。

实现阶段限定只读检查：9 份生产/草稿文件、3 个 Vue 模板、263 处相对引用与两份证据的 107 条本地链接无失败，持有文件 diff 空白检查通过；当时未执行运行验证，统一阶段见上述日志。接口增量仅为内部 UI 宿主能力和共享主任务的 ChartOverlay 方法接线，未改公开数据模型、Rust 或 WASM 协议。

<a id="chart-page-move-2026-12-03"></a>

## 2026-12-03 续接：图表页子对象的实际移动边界

共享主任务按固定 Pro [图表页缓存](../../.research.local/univer-1.6.0/packages/sheets-chart-ui/lib/es/index.js) 收口主图页面、fit 和对象命令后，本批补上键盘移动消费端。[sheetDrawingMoveExtent](../../packages/office-studio/src/features/sheet-drawings/sheet-drawing-move.ts) 不再给 Chart 页返回整张 Grid 的行列长度，而是使用唯一 `primaryChartForSheet` 和 `chartDrawingWorldBounds`，减去相同的 44/26 内容坐标原点，得到页面的实际 `left/top/width/height`；旋转、反射和负原点保留完整仿射外包范围，缺失或坏主图明确拒绝，不回退到全网格。

[planDrawingMove](../../packages/office-studio/src/features/drawing-groups/drawing-group-move.ts) 的内部 extent 增加可选 `left/top`（默认 0）及 `constrainAll`。Chart 页传 `constrainAll:true`，None 锚图片/形状也受页面约束；普通表保持原来 None 锚可越出 skeleton 的契约。所有选中叶对象或组外框计算共同可移动区间，只发布一个 world translation，因此混合选中、嵌套组与组内距离不会被逐对象夹紧破坏。页面边界在既有六位小数步长处理后再夹紧，避免小数舍入把子对象推到页外；平移无法容纳的超大选区返回 no-op，不改尺寸或跳到另一边。

公开命令/Facade、普通 1px / Shift 10px 步长、统一 mutation/历史与 Office 作者模型不新增协议；主任务既有 `sheet.command.move-drawing` 和 standalone controller 复用同一 extent/planner。新增常驻、扩展、上下文和溢出根均为 0。

新增 [真实领域模型与仿射边界合同](../../packages/office-studio/tests/sheet-chart-page-move.contract.test.js) 6 条：非零页原点和混选共同 delta、旋转主图/反射子图、负页原点、全 None 嵌套组与逆事务、严格小数页边界/超大选区不跳位、普通 Grid 不变及坏页拒绝；已在 [Sheets 定位轮](../../test-results/final-batch-2026-12-03/sheets-focused-contracts.log) **6/6 通过**。真实 UI 键盘、保护、单次历史/重开、两后端和独立 Office 文件往返仍未验收。

<a id="merged-cell-selection-2026-12-03"></a>

## 2026-12-03 导入合并格的交互选区同步

固定 [base-selection-render.service.ts](../../../univer/packages/sheets-ui/src/services/selection/base-selection-render.service.ts) 在普通拖选/Shift 选择时使用 `skeleton.expandRangeByMerge`，primary 另保留实际活动单元格；整行列选择保持原边界。主任务的 [共享选区修复](SHEET-02-selection-editing.md) 在 `SpreadsheetGeometry.expandMergedRange`、场景轮廓和填充柄兜底后，本批补工作台的实际选区同步，未增加命令或内容历史。

[ExcelWorkbench](../../packages/office-studio/src/components/ExcelWorkbench.vue) 缓存当前表的 merge geometry，将点击、Shift 和拖选得到的区域交给同一闭包扩选。Ctrl/Cmd 操作先扩原有范围，再按完整合并块加/减，避免 API/名称框留下的部分子格在画布上被完整高亮后又按单格切洞。移除后保留仍合法的 primary，必要时选剩余范围的可见代表；普通合并主格与隐藏主格的可见代表不改成第二份内容。Ctrl 加选拖动保留其他范围，减选后的小幅鼠标移动不重新加入刚删除的合并块，文档/表变化和 gesture 结束清理临时基底。右键命中已有高亮范围时保留当前 primary 并同步完整范围。公式 peer 引用继续使用独立 Canvas 引用手势。

在既有 [真实工作台浏览器草稿](../../packages/office-studio/tests/sheet-selection-input.browser.test.js) 新增 4 条：合并子格点击与同 ID 数据替换后的缓存刷新、Shift/拖选的传递闭包、Ctrl 完整移除/重加及 API 子格初值、隐藏主格的可见 primary 和 F2/取消。每项都检查真实 selection，且快照/历史不变。使用规范化导入模型的 `mergedRanges` 夹具，不宣称已运行实际 Office 文件导入。运行验证、真实文件、两后端、冻结和权限场景继续未验收。
