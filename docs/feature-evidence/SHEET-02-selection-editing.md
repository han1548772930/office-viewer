# Sheets 选区、编辑、填充与单元格移位

<a id="imported-merge-selection-2026-12-03"></a>

## 2026-12-03 导入合并单元格的完整选区

用户反馈导入含合并单元格的 Excel 后，点击合并格只高亮其中一部分。静态调用链确认三处问题：工作台单击仍建立 1×1 选区；稀疏文件的旧维度未包含合并尾端；公开快照未保留标准 `mergeData`。Parser 的 `firstRow/lastRow/firstCol/lastCol` 已进入领域 `mergedRanges` 和视图 `merges`，本批沿既有模型修复完整选区、可见尺寸和保存重开，不制造内容历史。

- 固定源依据：`packages/sheets-ui/src/services/selection/selection-render.service.ts`、其 `__tests__/base-selection-render.service.spec.ts` 的合并范围夹具，以及 `packages/engine-render/src/components/sheets/sheet.render-skeleton.ts` 的主格 `mergeInfo`。保留行/列整选语义，不将一个合并格的内部格当成独立绘图目标。
- [SpreadsheetGeometry](../../packages/office-studio/src/rendering/spreadsheet/layout.ts) 新增 `expandMergedRange`，扩到完整相交合并范围，重复扩展至稳定；每个几何 owner 只保留有界查询缓存，返回独立对象，模型或合并范围重建后旧缓存退出。
- [工作台](../../packages/office-studio/src/components/ExcelWorkbench.vue) 的普通选择、Shift/拖选和 Ctrl 加减使用相同完整范围；Ctrl 删除整个合并格后保留合法 primary。[场景](../../packages/office-studio/src/rendering/spreadsheet/scene.ts) 同时覆盖显式单格范围、名称/API 范围及缺省 activeCell 的绘制，避免旧会话继续画小外框。[选框与填充命中](../../packages/office-studio/src/rendering/spreadsheet/selection.ts) 使用同一合并后边界；编辑态由合并格编辑器接管，隐藏普通选框和填充柄。
- Parser normalizer 将合并尾端计入稀疏轴尺寸；[视图适配](../../packages/office-studio/src/services/excelViewAdapter.ts) 同样扩展旧快照的显示范围，不枚举被合并覆盖的单元格。[共享归一化](../../packages/office-studio/src/domain/sheet-merges.ts) 校验整数、方向和 Excel 上限；公共输入兼容 canonical 列名与 `startColumn/endColumn`，公开保存输出 `mergeData`，显式空数组可清除合并。
- 跨冻结 pane 的合并格底色、文字和高亮按接收 pane 的滚动坐标绘制后裁剪；隐藏轴、滚动与缩放沿原几何和 `pixelSnap` 共用 Canvas2D/WebGPU 绘图数据。这里没有真实性能优化或运行验收结论。

新增 [7 条渲染/导入契约草稿](../../packages/office-studio/tests/rendering/spreadsheet-merged-selection.contract.test.js)、[3 条持久化契约草稿](../../packages/office-studio/tests/sheet-merge-persistence.contract.test.js)、[4 条选择浏览器草稿](../../packages/office-studio/tests/sheet-selection-input.browser.test.js)，并在[轴维度合同](../../packages/office-studio/tests/sheet-axis-dimensions.contract.test.js)补 1 条稀疏合并 extent 草稿。覆盖 DTO→领域→视图、超默认维度、内部/公开重开及显式清除、主格/内部格、全边框与填充柄、相交范围闭包、冻结/隐藏/分数缩放以及编辑态。草稿、真实 XLSX 导入、双后端和 Office 重开均留待统一验证，SHEET-02 保持未验收。

本批之后已恢复统一验证：[渲染/持久化等定向合同](../../test-results/final-batch-2026-12-03/root-contract-second.json)中的上述 10 项全部通过；选择浏览器首轮 28 / 29，四项合并场景均通过，旧主题夹具按实际 Studio 主题 owner 修复后[主题及四合并格定向](../../test-results/final-batch-2026-12-03/sheet-selection-theme-merge-final.json) 5 / 5、exit 0。另由真实 XLSX Writer/Parser 工作台导出再导入，执行完整合并范围点击和编辑框；[实际 Excel 16.0](../../test-results/final-batch-2026-12-03/chart-sheet-excel.json)确认 `D5:F7` 与主格文字后另存，[生产 Parser 重开](../../test-results/final-batch-2026-12-03/chart-sheet-excel-reimport-final.json) 1 / 1 通过。重复运行不累加场景数；完整双后端、真实 IME、任意 Office 样本和大样本仍未验收。

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

<a id="canvas-strokes-2026-12-03"></a>

## 2026-12-03：分数 DPR 线条、拐角和冻结裁切

对照 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`：`packages/sheets-ui/src/services/selection/selection-control.ts` 独立维护选框四边、填充和手柄；`controllers/render-controllers/{freeze,header-move}.render-controller.ts` 区分冻结主区/标题区与行列移动导线；`packages/engine-render/src/components/sheets/spreadsheet.ts` 区分工作表网格、打印网格和原生边框，`extensions/border.ts` 保留作者线型与线宽。这里复用场景坐标和裁剪协议，不复制上游 Canvas 实现或增加 Ribbon 根。

- [共享线条几何](../../packages/office-studio/src/rendering/geometry.ts) 按同一个表面 DPR 取整物理线宽，X/Y 实际 backing 比例只负责定位。两个后端用同一半开像素裁剪：相邻冻结分区不重复混合共享像素；小于线宽的框取并集，避免半透明四角重复绘制。`width: 0` 不再被 Canvas2D 当成沿用之前的 `lineWidth`。
- 单元格选区和填充改为每个可见 pane 的一个闭合矩形；只让持有该端点的 pane 画端线。修正滚动端点落到冻结 pane 内造成的假边、四条 butt-cap 线在拐角留缺像素、双冻结时行列头重复绘制。网格、行列头、分组括线、冻结线继续共用同一规则；冻结分界上的行/列放置导线保留完整线宽。
- 复制、格式刷、规则预览和协作范围共用既有按 pane 的虚线路径，仍从范围源坐标算 dash phase；工作表分页视图的编辑导线同样不因滚动重启虚线。这不更改实际纸面打印。Sheets 富文本光标、绘图/SmartArt 控制框与手柄、图表控制框接同一屏幕线条契约；内容画笔、富文本装饰、迷你图、ECharts 数据线、原生形状、旋转/剪切轮廓不统一取整。
- Docs 正文 / story / 协作光标、IME 线、拖动参考线、页框和对象选择框同样接入。固定源码 `packages/engine-render/src/components/docs/document.ts::_drawBorder` 只在传统文档屏幕表格做取整；本地保留该条件，现代样式、公式/文字/段落作者线和打印原几何不变。没有修改模型、命中、作者线宽或新增可替换 UI 控件。

草稿：[Sheets 几何](../../packages/office-studio/tests/rendering/spreadsheet-borders.test.js)、[Docs 场景](../../packages/office-studio/tests/rendering/document-scene.contract.test.js)、[图表投影](../../packages/office-studio/tests/chart-drawing-affine.contract.test.js)、[浏览器 backing 像素](../../packages/office-studio/tests/browser/canvas-pixels.spec.js)。浏览器草稿分开呈报 Canvas2D 和实际 WebGPU，覆盖 DPR 1.5、不同 X/Y 取整、三个工作表缩放、四角、半透明裁切缝和零线宽；缺适配器明确跳过，不能把回退计为 WebGPU 通过。上述功能、真实显示缩放、多屏切换、打印和性能都未运行验收。

<a id="input-grid-retained-2026-12-01"></a>

## 2026-12-01：快速输入与不同分辨率网格线

连续 Enter/Tab 提交也已接入 [commitWorkbookCandidate](../../packages/office-studio/src/api/office-studio.ts)，将现成 planner 候选送入原有规范化、权限重验、公式及单历史流程，减少覆盖候选时的整表重复克隆。原来三处整书 JSON 字符串比较改为现有结构等价比较，保留原校验时点并允许首差异短路。[输入事务](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-input-transaction.ts) 的无变化编辑直接保留只读源，Tab 确实扩表时仍使用原结构 planner。新方法已接 [子工作台代理](../../packages/office-studio/src/api/office-studio-context.ts) 的同一权威、只读及释放检查，外来候选仍独立克隆。内容历史继续保留完整快照，没有据此宣称已实现补丁历史或真实大书达标。

同批已接 `SheetCellInlinePreviewOwner`，含源富文本的实时预览与正式完整重放共用单操作/格式算法，仅处理最早变化边界后的操作，最多保留 16 个、估算 8 MiB 的 checkpoint；超过缓存预算回退完整派生重建，不限制作者输入范围。session、稳定来源 cell、作者 revision、numberFormat、覆盖模式及格式 revision 都参与失效。IME 候选、取消、文本/格式 undo/redo 和分支剪除从对应边界恢复，最终提交与格式命令仍验证完整 trace，不建立第二套历史。新增 5 个 owner 合同声明和 1 个真实工作台浏览器声明，均合入原有文件且未运行。

本批对应用户反馈的逐字符输入和图表拖动卡顿，以及不同显示分辨率下的网格线粗细。沿用原单元格/公式栏共用输入会话、精确 UTF-16 轨迹、格式历史及 Canvas/Ant 输入桥，没有增加 Ribbon 根、替换模型或安装组件库。

- [输入 recorder](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-input-trace.ts) 提供内容 revision；bind、selection 和 beforeinput 不增加内容版本。普通 journal 追加和相邻草稿 undo/redo 使用原操作，IME 首次分支保留旧 journal、候选更新替换尾项；取消恢复原轨迹和 redo。导出的公共轨迹继续独立复制，最终提交仍验证完整轨迹。
- [ExcelWorkbench](../../packages/office-studio/src/components/ExcelWorkbench.vue) 仅在内容 revision 变化时同步格式草稿，避免无变化事件复制历史；光标/输入宿主状态真实改变才发布响应式选区。[格式草稿](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-inline-format.ts) 的普通文本预览直接使用 recorder 当前值，不读取整段 trace；源富文本及已有局部格式继续沿精确重放路径，保留 run 身份、apostrophe 和 typing affinity。
- [渲染几何](../../packages/office-studio/src/rendering/geometry.ts) 根据实际 backing-store 的 X/Y 比例，将网格与行列头边框定位到完整设备像素。Canvas2D 和 WebGPU 共用同一几何，边宽按各轴 `round(CSS宽度 × 实际比例)` 保持相邻行列一致；显式作者边框与斜线保留原样式/几何。分数 DPR、编辑器缩放、滚动及画布尺寸取整均纳入草稿。
- 稳定单元格绘制结果在快速输入及图表平移帧复用，见 [图表渲染续修](SHEET-22-chart-editing.md#chart-drag-retained-frame-2026-12-01)。内容、权限、布局、字体、主题或 DPR 变化仍失效，打印/截图使用完整普通场景。

草稿合入已有 [输入轨迹](../../packages/office-studio/tests/sheet-cell-input-trace.contract.test.js)、[行内格式](../../packages/office-studio/tests/sheet-cell-inline-format.contract.test.js)、[真实工作台输入](../../packages/office-studio/tests/sheet-cell-inline-format.browser.test.js)、[边框](../../packages/office-studio/tests/rendering/spreadsheet-borders.test.js) 和 [渲染 surface](../../packages/office-studio/tests/rendering/render-surface.contract.test.js) 文件，没有新增散测试文件。浏览器草稿覆盖 180 字符连续 beforeinput/input、30 轮无变化事件、IME 候选/尾部重复输入和草稿 undo/redo；设备像素草稿覆盖 7 个 DPR、6 个编辑缩放及分数视口尺寸。草稿未执行，合成 IME 不作为真实系统输入法验收。

固定来源为 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`：`sheets-ui/src/controllers/editor/editing.render-controller.ts` 的编辑会话与提交语义；`engine-render/src/components/sheets/extensions/border.ts` 的 precisionScale / 半像素补偿和 `spreadsheet.ts` 视口缓存。本地使用实际 backing-store 整像素带改写，不冒称两后端内部实现等同。真实性能、完整含格式长文本、真实系统 IME、显示器切换及完整 Office 往返保持未验收，继续批量收尾后统一运行。

- [SHEET-02 Auto-Fill Evidence](#sheet-02-auto-fill)
- [SHEET-02 单元格局部移位、共享事务与确认入口](#sheet-02-cell-shift-transactions)
- [SHEET-02 编辑填充后的完整网格与鼠标命中](#sheet-02-edit-fill-guard-2026-11-28)
- [SHEET-02 / SHEET-04：合并、取消合并与分类清除](#sheet-02-merge-clear)

<a id="sheet-02-auto-fill"></a>

<a id="sheet-02-auto-fill--sheet-02-auto-fill-evidence"></a>

## SHEET-02 Auto-Fill Evidence

Review date: 2026-11-25（代码续作；未执行本批验证）
Reference revision: `dream-num/univer@eaf4cfa04fabdbcfc922c692f3450459f8a29546`

<a id="sheet-02-auto-fill--fixed-source-contract"></a>

### Fixed-source contract

The reference exposes `COPY`, `SERIES`, `ONLY_FORMAT`, and `NO_FORMAT` in `packages/sheets/src/services/auto-fill/type.ts`. `AutoFillService` starts with `SERIES`, then uses active hooks to choose the actual default; a single ordinary numeric seed prefers `COPY`. `packages/sheets/src/commands/commands/auto-fill.command.ts` registers auto-fill, copy-down/right and shrink-to-clear; `refill.command.ts` accepts `{ type }`. `AutoFillService.fillData()` returns success after applying a prepared fill and updates the menu even when content is equivalent. `rules.ts` and `tools.ts` define numeric/date, text-number, Chinese-number/weekday and cycling names. The Chinese multi-seed branch recognizes 一/二 and 五/六 as weekdays, while 十/十一 continue as Chinese numbers.

`packages/sheets-ui/src/controllers/auto-fill-ui.controller.ts` runs the same fill command for drag and double-click. Double-click uses adjacent data to detect a downward range, prefers the left neighboring column, falls back to the right, and stops before an already occupied source cell. `selection-shape-extension.ts` supplies the handle gesture and preview contract. CF and validation resource hooks follow the same fixed-version clipboard resource contracts; the local implementation reuses its existing clipboard resource projection.

<a id="sheet-02-auto-fill--local-implementation"></a>

### Local implementation

- `features/sheet-workbench/sheet-auto-fill.ts` prepares one detached model candidate for upwards/downwards/left/right extension or trailing-content clear. `sheet-fill-target.ts` supplies the same geometry to command, Facade and Canvas preview; ranges cannot expand both axes or both directions at once.
- `sheet-fill-series.ts` infers each row/column lane independently: numeric least-squares continuation rounded to five decimal places, geometric continuation with at least three matching seeds, numeric date serials, the last text-number segment and padding, Chinese numbers/weekdays, English weekdays/months, Chinese months, 时辰/天干/季度 loops. Unrecognized groups repeat their seed. A single ordinary number defaults to COPY; explicit SERIES remains available.
- COPY repeats complete content/style and translates relative formulas. SERIES generates recognized values and repeats unrecognized seeds. ONLY_FORMAT replaces the complete source style and applies CF/merge resources while retaining destination content and validation. NO_FORMAT generates/copies content and validation while retaining destination styles, CF and merge structure. The planner reuses `sheet-clipboard-cell.ts` and `sheet-clipboard-resources.ts`; formula cache, rich-text, sparkline, partial/backward resource tiles and per-cell formula anchors follow those shared contracts.
- Source/target filter-hidden rows are excluded; manually hidden and outline-hidden rows remain in the fill. Permissions are checked before preparation and publication. Partial merges and merges crossing filter holes are rejected. Non-format candidates are validated atomically; stop issues reject and warning/information issues remain in the detailed result.
- `api/sheet-fill-commands.ts` registers `sheet.command.auto-fill`, `refill`, `copy-down`, `copy-right` and `auto-clear-content`. `FRange.autoFill(target, applyType?)` uses the same command; `FOffice.Enum.AUTO_FILL_APPLY_TYPE` and public command/types are exported. Both `type` and `applyType` are normalized for refill; conflicting values are rejected.
- `sheet-fill-store.ts` keeps the transient original sheet, selection, user, unit/sheet IDs, revision and history receipt in Pinia. Refill replaces the exact applied top history entry and preserves the initial undo. Equivalent mode switches update the menu without manufacturing a content edit. An initially unchanged fill succeeds and updates the selection; its later changing refill creates a new entry, so it cannot amend an unrelated earlier edit. Later content revisions release the obsolete session. The transient session is absent from saved snapshots.
- `use-sheet-auto-fill.ts` captures host/revision before executing and only publishes a current prepared view. `ExcelWorkbench.vue` uses this bridge for Canvas, Ribbon and Ctrl/Cmd+D/R. `SpreadsheetCanvas.vue` displays `SheetFillOptions.vue`, an antdv-next Button/Dropdown with four modes, SERIES capability, selected state and focus restoration. Frozen-pane/viewport placement reuses `sheetClipboardOverlayPosition`; internal/external ConfigProvider and theme tokens continue to apply.
- `detectSheetFillDownEndRow()` retains left-first/right-fallback and treats raw 0/false as occupied. Double-click uses the shared inferred default. Shrink gestures clear only trailing content, and the existing viewport-edge scroll scheduler recalculates the same preview/target.
- The old `createSheetFillPlan()` is now a compatibility adapter to this same planner. The standalone controlled workbench uses the same model planner and its existing change/history callback; it does not create a private undo stack.

<a id="sheet-02-auto-fill--gaps-and-unverified-behavior"></a>

### Gaps and unverified behavior

- The synchronous source-plus-destination budget is 100,000 cells. Larger fills explicitly require the still-pending chunked Worker/Rust/WASM path; no large-range support or performance target is claimed.
- The standalone controlled workbench has no refill options because its external history currently does not supply an amendment receipt. This remains an interface/behavior gap, not a final scope reduction.
- All sequence families, mixed groups, reverse/wrapped boundaries, date calendar-unit behavior and formula edge cases still require unified comparison against samples. Numeric date serial continuation does not establish full calendar filling semantics.
- True Windows IME, theme/popup focus, frozen/merged placement, edge auto-scroll, permission changes, observer reentry and memory lifetime require browser verification. Model/Facade snapshot drafts are not independent Office export/reopen evidence.

<a id="sheet-02-auto-fill--historical-verification--2026-11-21-only"></a>

### Historical verification — 2026-11-21 only

- `pnpm.cmd exec vitest run packages/office-studio/tests/sheet-fill.contract.test.js`: 11 tests passed.
- `pnpm.cmd --filter @office-studio/office-studio check:types`: passed.
- `git diff --check` on changed implementation and test files: passed.

These historical results apply to the earlier implementation only. They do not validate the 2026-11-23 or 2026-11-25 changes.

<a id="sheet-02-auto-fill--2026-11-25-verification-drafts--none-executed"></a>

### 2026-11-25 verification drafts — none executed

- `tests/sheet-auto-fill-model.contract.test.js`: independent lanes, numeric/geometric/reverse series, Chinese/text/name families, formula/rich-text translation, format contracts, filter/manual/outline hiding, shrink clear, merge rejection, validation, permissions and budget; partial/backward CF/DV tiles in both axes preserve per-cell formulas.
- `tests/sheet-auto-fill-api.contract.test.js`: Facade/Enum/canonical command results, four-mode amendment and undo/redo, snapshots, cancellation/reentry, stale revisions/receipts, initially unchanged fill and equivalent switches.
- `tests/sheet-auto-fill-ui.contract.test.js`: prepared publication, current selection/options, shortcuts, equivalent switches without a second content callback, standalone host and preparation/reentry failures.
- `tests/sheet-auto-fill.browser.test.js` plus the updated selection-input fixture/browser draft: gesture, options, shortcuts, shrink, frozen positioning, theme and focus behavior. `sheet-fill.contract.test.js` now checks the shared planner behavior.

Per the user's deferred verification instruction, no tests, type checks, builds, Cargo/WASM, dev server, browser or benchmark were run. SHEET-02 remains **未验收**, with the gaps above preserved.

<a id="sheet-02-auto-fill--2026-11-23-编辑态填充柄续作未执行验证"></a>

### 2026-11-23 编辑态填充柄续作（未执行验证）

固定 v1.6.0 参考仍为上述提交。再次核对 `packages/sheets-ui/src/services/selection/selection-shape-extension.ts` 的 `_initialAutoFill()`、`_autoFillForPointerdown()`、`_autoFillForPointermove()` 和 `_autoFillMoving()`：填充柄独立命中，进入时显示 crosshair，拖动保留起始范围，源/目标坐标共用缩放和滚动变换，释放后提交，滚动与权限检查由手势和命令链共同处理。本次不推断上游编辑输入框与填充柄衔接的内部行为；本项目编辑态本来就画有填充方块，下面修复的是该可见入口无法操作的问题。

<a id="sheet-02-auto-fill--缺陷与本次代码"></a>

#### 缺陷与本次代码

- 原实现在编辑态继续显示 6px 方块，但指针命中使用 `!editingKey` 排除编辑态；方块的 `pointer-events: none` 还使靠内的一半落在 Ant Input 上，被普通指针处理器的 input/textarea 早退忽略。
- `rendering/spreadsheet/editor-layout.ts` 新增可见填充柄 clip 和 `hitCellEditorFillHandle()`。只命中可见方块，返回真实单格或合并源范围；不会把已滚出视口或被冻结分区裁掉的柄迁到另一单元格。
- `SpreadsheetCanvas.vue` 在根 `pointerdown.capture` 中先处理编辑柄，调用私有 `prepareFill` 回调。`ExcelWorkbench.prepareCanvasFillGesture()` 复用 `finishEdit()`，只有提交成功、未组合输入、未导航/切换宿主时才返回当前 sheet/revision 确认。原 `finish-edit` 事件继续用于输入失焦。
- `sheet-fill-gesture.ts` 独立保存选区快照，确认本次提交后的 revision、选区和已结束的输入会话；Canvas 使用原 pointer ID 穿过 Vue props 更新。失败提交、重入选区改变、新会话、sheet/revision 变化、Escape、pointercancel/lostcapture 均不能继续写目标范围。
- 正常和编辑态填充共用现有 `fill-selection → ExcelWorkbench.fillSelection → createSheetFillPlan` 数据/公式/验证/保护/内容历史路径。源编辑确认和目标填充是两个内容历史动作；取消拖拽保留已确认的源编辑。实际移动达到 3 CSS px 后才产生填充，单击方块不写邻格。
- 拖拽期间在视口边缘调用现有滚动调度，并重新计算填充目标和预览；pointerup 使用最终坐标。该接线尚无浏览器或性能测量。
- 输入仍为 `antdv-next` AutoComplete/Input/TextArea；方块是编辑器命中内核的视觉标记，不新增原生表单控件。悬浮状态可透过 Input 显示 crosshair。ExcelWorkbench 的内部 ConfigProvider 同时复用 `WORKBENCH_CONTROL_THEME`，保留外部主题 token 并统一菜单分隔线设置。

<a id="sheet-02-auto-fill--新草稿与边界"></a>

#### 新草稿与边界

- `tests/sheet-fill-gesture.contract.test.js`：选区快照隔离、提交 revision 确认、未结束/替换输入会话、相同工作表重入导航、活动拖拽失效。
- `tests/rendering/spreadsheet-editor-layout.test.js`：方块内外两半、不同缩放、合并源范围、冻结裁剪、离屏和非有限坐标。
- `tests/sheet-selection-input.browser.test.js`：同 pointer 提交/拖填、单击不填、公式引用、撤销/重做/内部快照重开、验证/命令取消/组合输入阻止填充、观察者重入、Escape 和后续选区改变。

按用户要求后置统一验证，本轮仅落盘及静态回读，**未启动 dev/浏览器，未执行测试、类型检查、构建、Rust/WASM 或基准**。前一节列出的 2026-11-21 历史验证不覆盖本轮修改。真实 Windows 输入法、边缘自动滚动、冻结/合并后的填充模型保真、明暗主题与焦点恢复、Office 写出/独立重开仍为未验收；当时保留的其他序列家族和填充后选项菜单缺口已在 2026-11-25 补代码，当前边界以上面的更新为准，仍未验收。

---

<a id="sheet-02-cell-shift-transactions"></a>

<a id="sheet-02-cell-shift-transactions--sheet-02-单元格局部移位共享事务与确认入口"></a>

## SHEET-02 单元格局部移位、共享事务与确认入口

记录日期：2026-11-26。固定参考 Univer v1.6.0，`E:\rust_test\univer`，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。状态：**实现与草稿已落盘，未验收**。本批续接[范围主题局部结构](SHEET-04-range-theme.md#sheet-04-range-theme-structure)，将现有局部移位迁入统一候选事务、公开命令和 Facade。按用户安排，测试、类型检查、构建、dev/浏览器、Rust/WASM 和性能基准全部后置。

<a id="sheet-02-cell-shift-transactions--固定来源与入口清点"></a>

### 固定来源与入口清点

| 固定来源 | 已静态核对的契约 |
| --- | --- |
| [insert-range-move-right.command.ts][sheet-02-cell-shift-transactions--insert-right]、[insert-range-move-down.command.ts][sheet-02-cell-shift-transactions--insert-down] | 显式 range 优先，隐式当前选区；重叠插入判断、横纵带、插入空白的样式、尾部容量、资源 interceptor 和内容历史。 |
| [delete-range-move-left.command.ts][sheet-02-cell-shift-transactions--delete-left]、[delete-range-move-up.command.ts][sheet-02-cell-shift-transactions--delete-up] | 删除选中格并移入尾部内容；关联范围更新、撤销和选择。 |
| [右移确认][sheet-02-cell-shift-transactions--confirm-right]、[下移确认][sheet-02-cell-shift-transactions--confirm-down]、[左移确认][sheet-02-cell-shift-transactions--confirm-left]、[上移确认][sheet-02-cell-shift-transactions--confirm-up] | 先读取首选区，再沿移动轴延伸到工作表尾部检查部分合并；纵向确认还检查筛选隐藏行。允许后异步调用核心命令。 |
| [insert.menu.ts][sheet-02-cell-shift-transactions--insert-menu]、[delete.menu.ts][sheet-02-cell-shift-transactions--delete-menu]、[schema.ts][sheet-02-cell-shift-transactions--schema] | 单元格右键的插入/删除父项、组内顺序、确认命令、基础范围/exclusive-range 显隐和 workbook/worksheet/range 权限状态。 |
| [f-range.ts][sheet-02-cell-shift-transactions--f-range]、[dimension.ts][sheet-02-cell-shift-transactions--dimension] | `insertCells/deleteCells` 返回 void；`Dimension.COLUMNS=0`、`ROWS=1`，分别对应右/左和下/上。 |
| [ref-range/util.ts][sheet-02-cell-shift-transactions--ref-util]、[utils.spec.ts][sheet-02-cell-shift-transactions--ref-tests]、[util-behavior.spec.ts][sheet-02-cell-shift-transactions--ref-behavior] | 局部带范围/引用变换，以及跨垂直带时的范围处理。源码与草稿设计是静态依据，不代表上游或本地实际运行一致。 |

| 动作 | 核心命令 | 确认命令 | 本地/固定右键位置 |
| --- | --- | --- | --- |
| 插入并右移 | `sheet.command.insert-range-move-right` | `sheet.command.insert-range-move-right-confirm` | 插入父项的第 3 子项；先插入行，再插入列。 |
| 插入并下移 | `sheet.command.insert-range-move-down` | `sheet.command.insert-range-move-down-confirm` | 插入父项的第 4 子项。 |
| 删除并左移 | `sheet.command.delete-range-move-left` | `sheet.command.delete-range-move-left-confirm` | 删除父项的第 3 子项；先删除列，再删除行。 |
| 删除并上移 | `sheet.command.delete-range-move-up` | `sheet.command.delete-range-move-up-confirm` | 删除父项的第 4 子项。 |

分类：**复用右键父项 2、移位子项 4、注册核心/确认命令 8、Facade 方法 2；新增常驻 Ribbon 根 0、插件扩展根 0、溢出根 0、独立上下文根 0。** 本地 Sheets 常规 schema 仍为 69 根。classic/grid 或 More 复用同一入口；命令、子项和草稿数不可相加当功能完成数量。

[sheet-context-menu.ts](../../packages/office-studio/src/components/spreadsheet/sheet-context-menu.ts) 已按上述子项顺序接四个确认 ID。范围保护仍按实际移位尾部禁用；执行端再次检查权限。纵向确认在筛选隐藏行存在时返回实际 Ant 错误反馈，不提交内容或先创建合并弹窗。核心命令与 Facade 保留显式范围的行为，不额外套用上游 UI 确认入口的筛选限制。

<a id="sheet-02-cell-shift-transactions--模块模型和候选事务"></a>

### 模块、模型和候选事务

责任归属为 SHEET-02 的 sheet edit/selection，依赖 COMMON-02/03/05、SHEET-04/08 和各范围资源。领域几何、业务 planner、API 注册与 UI controller 分开；内容权威仍是现有 WorkbookModel/内容历史，Canvas 视图不是第二份编辑引擎。

- [domain/sheet-cell-shift.ts](../../packages/office-studio/src/domain/sheet-cell-shift.ts) 定义 `SheetCellShiftEdit={axis,kind,start,count,bandStart,bandEnd}`、位置映射/逆映射、物理范围拆分和 Office 上限。物理片段不静默截断。
- [sheet-cell-shift-command.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-shift-command.ts) 校验范围、容量及来源坐标/字典 key，准备脱离原模型的完整候选，再判定部分合并确认。显式 range 独立归一化，即使同时传 ranges；隐式选区保留 activeRangeIndex，显式 selections/ranges 默认取最后一项。
- 插入空白只保留 direct patch、目录引用、reset mask 和 cell theme；值、公式、rich runs、链接、批注等内容跟随移动格。仅由默认/行列/范围主题提供样式的空白继续稀疏，不能冻成 direct。后续通过同一继承解析器刷新有效样式。
- 完整位于移动带内的合并直接变换，完整被删的合并删除；部分重叠或跨插删边界的合并先拆分候选，必须确认。权限覆盖移位尾部及每个被拆合并的完整原范围。
- [sheet-cell-shift-resources.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-shift-resources.ts) 读取原始坐标并只修改候选：公式/名称、迷你图源、内部普通/富文本链接、范围主题、CF/DV、保护规则、筛选、表格、图表绑定、透视和切片器。
- [formula-reference-areas.ts](../../packages/office-studio/src/features/formula/formula-reference-areas.ts) 是公式 token 扫描与局部结构变换的共用来源；带引号表名、绝对引用、跨表、外部/3D/整轴/结构化 token 按同一契约处理。CF/DV 分片重新基准相对公式，list literal/checkbox label 不当成引用。
- 连续矩形资源不能表示拆开后的范围时拒绝整次候选。表格列与筛选跟随整带；图表源字段/版本更新；透视源、字段、输出起点/矩形、generatedCellKeys 和 drill-down 失效同批处理；切片器字段依赖及 from/to 锚点跟随。删除图表完整源、透视完整源/输出起点或产生对象重叠时明确失败。
- 画布容量只为实际移后成员增长，包括无 cell 的图表源、透视源/输出/生成坐标和切片器锚点。行高列宽、手动隐藏、outline/freeze 仍为轴属性。不会因空白局部插入无条件增长整轴，也不静默丢弃超 Office 上限的内容。

[sheet-clipboard-changes.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard-changes.ts) 按归一化的 per-cell predicate/真实覆盖顺序计算规则差异，分片新 ID 不扩大保留片段的权限；规则重排保护真实交集，包括非相邻重复 predicate 的几何交换。候选还通过同一范围权限与 stop 数据验证，远端受保护公式/资源依赖也会拒绝整次操作。

<a id="sheet-02-cell-shift-transactions--api历史和-ui-宿主"></a>

### API、历史和 UI 宿主

[sheet-cell-shift-commands.ts](../../packages/office-studio/src/api/sheet-cell-shift-commands.ts) 注册八个 ID；[OfficeStudio](../../packages/office-studio/src/api/office-studio.ts) 装配；[Facade](../../packages/office-studio/src/api/facade.ts) 的 `FRange.insertCells/deleteCells` 使用正确 Dimension 并走同一核心命令，支持显式非活动工作表。非法 Dimension 明确报错。

API 在准备及提交前检查 unit/model identity、baseRevision、历史 generation、用户、宿主与权限。确认请求经 [events.ts](../../packages/office-studio/src/api/events.ts) 的 `SheetCellShiftConfirmationRequested` 发布，含独立请求 ID、目标范围、拆合并范围、内容/历史版本；未确认不进入内容历史。接受后一次 `commitWorkbook` 同步候选与选择历史，发布 `SheetStructureChanged` / `SheetValueChanged`。选区之前/之后与内容在同一历史记录，保存/重开使用既有内部快照链路。

[use-sheet-cell-shift.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-cell-shift.ts) 与 [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 接 API 或 standalone 共享 planner。standalone 先准备公式/自动行高视图再发布，同 ID 的宿主替换也检查原 identity/signature。Studio 在事件后再核对准确的 baseRevision+1；applyView 重入修改了未提交 view 时不回传该 view；选择、父回调和迟到回焦都检查 generation/当前发布。离开再返回相同 ID 不能授权旧候选。确认失败保留弹窗与可修复错误。

2026-11-26 用户报告工作台初始化时 `studio.events.on is not a function`。移位 controller 的订阅已改为现有 `EventHub.addEvent()`，保留 watcher 清理时的 `dispose()`；四个契约草稿文件中的八处同类旧调用也已迁移。补充真实 OfficeStudio 事件中心的初始化、替换 Studio 解绑与宿主销毁草稿。此次只做源码搜索和差异审阅，未执行测试或浏览器验证；其他控制台警告没有具体文本，尚未定位。

[SheetCellShiftConfirmationDialog.vue](../../packages/office-studio/src/components/spreadsheet/SheetCellShiftConfirmationDialog.vue) 使用 `antdv-next` Modal/Alert，复用统一 ConfigProvider/token。旧工作台的 cell-range pending、独立合并 Modal 和独立移位算法已移除；图表回焦、范围主题及 Canvas/Ant 输入的竞争弹层门禁保留。[sheet-cell-range-move.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-range-move.ts) 现在仅是旧 view 接口到共享 planner 的兼容适配，旧 move→reference helper 顺序仍只变换公式一次。

<a id="sheet-02-cell-shift-transactions--未运行草稿与静态核对"></a>

### 未运行草稿与静态核对

本批三个新文件共有 **57 条顶层 test 声明**，只按入口文本计数，循环子场景不另计。原范围主题基础 46、局部结构 32 是其他批次，不并入本批。

| 文件 | 草稿数 | 计划验证 |
| --- | ---: | --- |
| [sheet-cell-shift.contract.test.js](../../packages/office-studio/tests/sheet-cell-shift.contract.test.js) | 33（24 纯契约 + 9 API/Facade） | 四方向、范围优先、稀疏作者/公式/规则、容量/Office 边界、资源/筛选确认、权限/stop 验证、历史、内部重开与 observer 重入。 |
| [sheet-cell-shift-host.contract.test.js](../../packages/office-studio/tests/sheet-cell-shift-host.contract.test.js) | 16（11 standalone + 5 Studio） | 确认捕获、真实事件中心初始化/解绑、相同 ID/JSON 替换、切表/用户/激活 generation、prepare/apply/selection/observer 重入、过滤尾部及迟到回焦。 |
| [sheet-cell-shift.browser.test.js](../../packages/office-studio/tests/sheet-cell-shift.browser.test.js) + [fixture](../../packages/office-studio/tests/fixtures/sheet-cell-shift.html) | 8 | 真右键/活动非最后选区、取消/接受、较新内容/切表、受保护项禁用、筛选确认拒绝、暗色/grid 与 Ant 合成 composition。 |

同时静态修正既有 [cell-range move 草稿](../../packages/office-studio/tests/sheet-cell-range-move.contract.test.js)、[editor-store 历史草稿](../../packages/office-studio/tests/editor-store.contract.test.js) 的来源/公式兼容预期及 [右键草稿](../../packages/office-studio/tests/sheet-context-menu.contract.test.js) 的确认 ID/次序与轴 range 参数。这些原有 test 入口不计入新增 57。

已做只读源码/在途文件审阅、入口和声明计数、补实现与文档；**没有运行任何测试或类型/构建/Rust/WASM/浏览器/性能检查**。浏览器草稿强制 Canvas2D；合成 composition 不证明真实系统 IME。草稿里的内部保存重开也不证明 Office 文件保真。

<a id="sheet-02-cell-shift-transactions--实现差异和未完成目标"></a>

### 实现差异和未完成目标

- 固定 core handler 与 confirm 是异步实现，本地同步 boolean 配合确认事件；Facade 仍 void，但非法枚举、陈旧版本及准备失败可同步报错。固定 confirm 用首选区、core 隐式用最后选区；本地以显式 primary/实际 activeRangeIndex 捕获同一目标，避免确认和执行不同范围。差异已记录，运行效果未核实。
- 本地对跨插删边界的部分合并统一确认拆开，连续矩形资源拆分会拒绝；全部合并/复杂范围组合与上游实际结果仍待样本核验，不将此策略当成最终能力缩水。
- 普通 chart 当前只有绝对 pixel position；完整 drawing/media/组合对象锚点模型、线程评论的独立资源和所有扩展 interceptor 仍有缺口，不能宣称所有绘图/资源均已支持局部移位。
- 现行 CF/DV/主题矩形和对象重叠检查有 100,000 片段 / 5,000,000 工作量同步拒绝预算。这只是保护值，未由实测阈值证明；大样本索引、Worker/Rust/WASM 迁移、分块取消及传输/内存计量仍待实施和验收。
- UI 明暗主题、焦点恢复、真实 Windows IME、WebGPU 与 Canvas2D、大表/多表、权限动态变化、全部引用/资源组合及 Office XLSX 独立重开均未验收。跨客户端重基/权限/持久历史继续按[后端需求](../BACKEND_REQUIREMENTS.md)后置，不能由前端事件或内部 JSON 替代。

[sheet-02-cell-shift-transactions--insert-right]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/commands/insert-range-move-right.command.ts
[sheet-02-cell-shift-transactions--insert-down]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/commands/insert-range-move-down.command.ts
[sheet-02-cell-shift-transactions--delete-left]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/commands/delete-range-move-left.command.ts
[sheet-02-cell-shift-transactions--delete-up]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/commands/delete-range-move-up.command.ts
[sheet-02-cell-shift-transactions--confirm-right]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/commands/commands/insert-range-move-right-confirm.command.ts
[sheet-02-cell-shift-transactions--confirm-down]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/commands/commands/insert-range-move-down-confirm.command.ts
[sheet-02-cell-shift-transactions--confirm-left]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/commands/commands/delete-range-move-left-confirm.command.ts
[sheet-02-cell-shift-transactions--confirm-up]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/commands/commands/delete-range-move-up-confirm.command.ts
[sheet-02-cell-shift-transactions--insert-menu]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/menu/insert.menu.ts
[sheet-02-cell-shift-transactions--delete-menu]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/menu/delete.menu.ts
[sheet-02-cell-shift-transactions--schema]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/menu/schema.ts
[sheet-02-cell-shift-transactions--f-range]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/facade/f-range.ts
[sheet-02-cell-shift-transactions--dimension]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/core/src/types/enum/dimension.ts
[sheet-02-cell-shift-transactions--ref-util]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/services/ref-range/util.ts
[sheet-02-cell-shift-transactions--ref-tests]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/services/ref-range/__tests__/utils.spec.ts
[sheet-02-cell-shift-transactions--ref-behavior]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/services/ref-range/__tests__/util-behavior.spec.ts

---

<a id="sheet-02-edit-fill-guard-2026-11-28"></a>

<a id="sheet-02-edit-fill-guard-2026-11-28--sheet-02-编辑填充后的完整网格与鼠标命中"></a>

## SHEET-02 编辑填充后的完整网格与鼠标命中

日期：2026-11-28。状态：已修改，未验收。用户截图与进一步说明确认：填充值正常，但网格线与右侧、下方空白行列一起消失，显示范围恰好截至填充区域。用户同时要求保留输入中的右下角方块，以及同一次鼠标按下提交输入后继续拖动的交互。

<a id="sheet-02-edit-fill-guard-2026-11-28--维度根因与固定来源"></a>

### 维度根因与固定来源

固定版本为 Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。[sheet-snapshot-utils.ts](../../../univer/packages/core/src/sheets/sheet-snapshot-utils.ts) 中 `DEFAULT_WORKSHEET_ROW_COUNT` / `DEFAULT_WORKSHEET_COLUMN_COUNT` 为 1000 / 20，`mergeWorksheetSnapshotWithDefault` 物化缺省尺寸；[selection-shape-extension.ts](../../../univer/packages/sheets-ui/src/services/selection/selection-shape-extension.ts) 的填充拖动基于现有工作表和选区。填充范围不是工作表的完整尺寸。

本地旧 `createBlankSheet()` 未设置 `rowCount` / `columnCount`，显示适配层另以 100×26 缺省展示。[sheet-auto-fill.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-auto-fill.ts) 填充时却按 `Math.max(sheet.rowCount ?? 1, target.endRow + 1)` 和列的相同公式物化尺寸。因此省略维度的工作表从 C5 填至 C17 后，会持久化成 17×3；下一次视图与布局按这个显式尺寸裁剪，正好截断右侧和下方空白网格。这是静态可追踪的维度错误，不能描述成目标外内容被自动清空。

主线在 [domain/model.ts](../../packages/office-studio/src/domain/model.ts) 导出 `DEFAULT_SHEET_ROW_COUNT=1000` / `DEFAULT_SHEET_COLUMN_COUNT=20`，新建、公开快照、解析归一化和视图投影共用缺省值。Sheets 侧修改 [sheet-auto-fill.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-auto-fill.ts) 与 [sheet-fill.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-fill.ts)，仅在原维度缺省时使用这些常量，再与目标坐标取最大值。显式指定的小尺寸继续保持。

<a id="sheet-02-edit-fill-guard-2026-11-28--输入柄的真实鼠标命中"></a>

### 输入柄的真实鼠标命中

[SpreadsheetCanvas.vue](../../packages/office-studio/src/components/spreadsheet/SpreadsheetCanvas.vue) 原可视 `canvas-cell-fill-handle` 设置 `pointer-events:none`，小方块自身不能成为鼠标目标，完全依赖穿过 Ant 输入层后的几何命中。本批让现有编辑器内核方块接收 pointer、使用 crosshair 和 `touch-action:none`，直接复用 `onEditorFillPointerDown`。实际目标为方块时，来源取当前编辑单元格或合并格；输入层转发的事件继续使用原几何命中。

同一次按下先 `preventDefault/stopPropagation`，再通过 [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 的 `prepare-fill` 和原单元格命令提交输入，收到正向确认后继续同一 pointer 的拖动。组字、验证拒绝、事件改选、指针丢失和内容版本变化仍保留既有保护。没有隐藏或删除编辑柄；正常四方向填充、向内清除、四种选项、权限和内容历史仍沿用原实现。

用户随后确认“可以命中，但不能向下拖动”。主线查到第二个确定的误取消条件：[sheet-fill-gesture.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-fill-gesture.ts) 严格比较 `rangeType`，而 UI 的普通选区可以省略该属性，提交后 API 选区投影为显式 0。相同范围在提交后的 watcher 和 `canResumeSheetFillGesture` 中被当作切换，提前清除手势。固定 [rectangle.ts](../../../univer/packages/core/src/shared/rectangle.ts) 的 `Rectangle.equals` 明确将缺省与 `RANGE_TYPE.NORMAL` 视为等价，[typedef.ts](../../../univer/packages/core/src/sheets/typedef.ts) 的 NORMAL 为 0。现按 `??0` 比较，保留行/列/全表类型之间的区别，以及真正选择、版本和输入会话变化的取消。

Canvas 另在处理 `lostpointercapture` 前核对真实事件目标，子输入或控件冒泡的捕获丢失不再取消根宿主持有的手势。确认输入成功且上下文合法后，在稳定根宿主上检查并必要时重新建立 pointer capture，再转为 `fillDrag`；真实 pointerup/cancel 和根捕获失效仍结束手势。

方块属于 Canvas 编辑器命中内核，使用原有宿主 span；输入继续使用 `antdv-next` 的 AutoComplete / Input.TextArea 与统一主题。本批没有新增 Ribbon 常驻、扩展、上下文、溢出根或子菜单，也没有持久字段、公开 Facade 或 Worker/WASM 协议变化。

<a id="sheet-02-edit-fill-guard-2026-11-28--草稿与验证边界"></a>

### 草稿与验证边界

- [sheet-grid-extents.contract.test.js](../../packages/office-studio/tests/sheet-grid-extents.contract.test.js)：主线覆盖缺省、公开/领域/解析输入、旧无维度模型、填充后的 view/scene 空白网格、显式小尺寸和内部快照重开。
- [sheet-selection-input.browser.test.js](../../packages/office-studio/tests/sheet-selection-input.browser.test.js)：新增省略维度、C5 输入并同指针填到 C17，检查 1000×20、Canvas CSS/backing/viewport 尺寸、两条独立撤销和重做、F21 空白格可选择及内部快照重开；另对普通、多行和富文本输入执行真实 `elementFromPoint` 与鼠标按下/移动/抬起，检查方块可命中、根宿主持有 capture，以及子元素冒泡捕获丢失后仍能同指针续拖。既有组字与校验拒绝草稿继续保留。
- [sheet-fill-gesture.contract.test.js](../../packages/office-studio/tests/sheet-fill-gesture.contract.test.js)：主线补普通选区类型省略/显式 0 等价与行/列/全表区别的草稿。
- [sheet-auto-fill-model.contract.test.js](../../packages/office-studio/tests/sheet-auto-fill-model.contract.test.js)：新增沿两轴填充时目标外单元格、元数据、原模型与显式行列规模保持不变。

草稿均未运行。只读 SFC / TypeScript 语法解析、草稿 `node --check` 和限定 `git diff --check` 不构成验收。未执行测试、类型检查、前端或 Rust/WASM 构建、dev、浏览器、Office 二进制往返和性能基准；真实输入法、两渲染后端、用户场景与最终闭环仍未验收。内部 JSON 快照保存/重开不等于 XLSX 导出或独立 Office 重开。

---

<a id="sheet-02-merge-clear"></a>

<a id="sheet-02-merge-clear--sheet-02--sheet-04合并取消合并与分类清除"></a>

## SHEET-02 / SHEET-04：合并、取消合并与分类清除

记录日期：2026-11-22（Asia/Shanghai）。固定参考 Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`，本地只读路径 `E:\rust_test\univer`。开发进度：待统一验证；验收状态：**未验收**。按用户安排，本批仅实现和编写用例，没有运行测试、类型检查、构建、Rust/WASM、浏览器或性能验证。

<a id="sheet-02-merge-clear--1-入口与固定源码"></a>

### 1. 入口与固定源码

| 来源 | 已追踪契约与入口位置 |
| --- | --- |
| [Sheets schema](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/menu/schema.ts) | START / LAYOUT 的合并父菜单 order 9，grid r2c3；子项顺序为全部、垂直、水平、取消合并。MAIN_AREA、ROW_HEADER、COL_HEADER 的分类清除子项为内容、格式、全部。父菜单与子项分开计数，不新增 Ribbon 根声明。 |
| [共享 UI schema](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/ui/src/menu/schema.ts) | HISTORY 的清除格式 order 3、grid r2c2，与格式刷上下排列。本地开始 / 工具中的额外“清除内容”是项目扩展，不计为上游常驻入口。 |
| [merge.menu.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/menu/merge.menu.ts) | 父菜单激活态读末选区 primary 的合并状态；工作簿、工作表、值/样式及范围编辑权限和交叉选区影响禁用，绘图焦点影响显隐。 |
| [clear.menu.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/menu/clear.menu.ts) | 内容、格式、全部分开判断值/样式权限，不只依赖控件是否禁用。 |
| [add-worksheet-merge.command.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/commands/add-worksheet-merge.command.ts) | `AddWorksheetMergeCommand`、All/Vertical/Horizontal、`getClearContentMutationParamForRange` 和 `facadeMerge`：方向、首项内容、清非主格、重叠选项、确认和历史。`Dimension.COLUMNS = 0` 对应垂直，`ROWS = 1` 对应水平。 |
| [remove-worksheet-merge.command.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/commands/remove-worksheet-merge.command.ts) | 所有与请求选区相交的合并均移除；主格样式恢复到原区域，内容不回填；模型和选择变化组织撤销事务。 |
| [clear-selection-content.command.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/commands/clear-selection-content.command.ts)、[format](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/commands/clear-selection-format.command.ts)、[all](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/commands/clear-selection-all.command.ts) | 内容清除保留样式；格式和全部清除移除相交合并；筛选隐藏行从内容作用范围中排除，手动隐藏另行处理。 |
| [超链接拦截器](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-hyper-link/src/controllers/set-range.controller.ts)、[验证拦截器](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-data-validation/src/controllers/dv.controller.ts) | 三类清除都移除普通链接；clear-all 裁减验证范围。本次尚未确认对应条件格式 clear interceptor，不能将本地条件格式裁减写成已核实上游行为。 |
| [FRange](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/facade/f-range.ts) | `clear()` 缺省清全部；`contentsOnly` / `formatOnly` 只有恰好一个为真时单独清除。`merge/mergeAcross/mergeVertically` 缺省 defaultMerge=true、isForceMerge=false。 |

<a id="sheet-02-merge-clear--2-本地模型命令与-ui"></a>

### 2. 本地模型、命令与 UI

- [sheet-range-command.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-range-command.ts) 校验显式目标及合法坐标，提供矩形裁减、筛选行排除、权限与不相交矩形的稀疏单元格划分。
- [sheet-merge-command.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-merge-command.ts) 提供计划、预览及 model/view 两种适配。`sheet.command.merge`、`merge-all`、`merge-horizontal`、`merge-vertical`、`unmerge` 与固定版 add/remove-worksheet-merge 别名共用行为。
- [sheet-clear-command.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-clear-command.ts) 统一 `clear-content`、`clear-format`、`clear-all`、`clear-range` 及三种 clear-selection 别名。内容清除删除值、公式、缓存类型/显示、富文本、链接和迷你图；保留样式和未知 cell metadata，失效 formulaError。
- [sheet-range-editor-commands.ts](../../packages/office-studio/src/api/sheet-range-editor-commands.ts) 注册事务，显式 unitId/sheetId/ranges 优先，防止非活动表的 API 误改当前表；候选模型由 [sheet-range-editor-validation.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-range-editor-validation.ts) 验证后提交。
- [use-sheet-range-editor.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-range-editor.ts) 只管理 UI 请求及适配。Ribbon、Delete/Backspace、右键和 Facade 进入相同注册命令；独立工作台使用相同 feature 算法后交给宿主保存。
- [SheetMergeConfirmationDialog.vue](../../packages/office-studio/src/components/spreadsheet/SheetMergeConfirmationDialog.vue) 使用受控 `antdv-next` Modal / Alert，继承 ConfigProvider。取消不写历史；动画关闭后归焦。目标工作簿/工作表/运行实例切换或停用清理请求；确认保留原命令、目标、范围与 baseRevision，版本或权限变化拒绝提交并显示具体错误。

合并保留按行列顺序找到的首项非空完整单元格，包含 0、false、公式和富文本。搬移后的主格更新身份与坐标；非主格保留自身样式。独立 view 搬移使用显式 null/空边框/完整默认样式，避免 [excelViewAdapter.ts](../../packages/office-studio/src/services/excelViewAdapter.ts) 从旧主格继承链接、metadata 或样式。取消合并恢复主格样式，保留实际边框边与显式 null，不恢复被丢弃内容；撤销可恢复合并前全部数据。

权限覆盖请求范围和全部受影响的旧合并，即使请求只含其中一格。clear-all 裁减验证及条件格式后保留范围外资源，重定位相对公式；验证按序列化的首范围，条件格式按 Canvas 的行列最小范围定位，色阶/数据条/图标阈值公式亦重定位，绝对引用和列表/复选来源不移动。

`OfficeStudio.commitWorkbook` 对未显式要求重新计算且候选未变化的事务提前返回 false，避免无操作清除重算无关公式和新增历史。显式 recalculate 仍执行；该变化影响全部工作簿事务，集中验证须覆盖各 feature 的无操作和重算场景。

<a id="sheet-02-merge-clear--3-差异与未核实项"></a>

### 3. 差异与未核实项

| 项目 | 本地选择与未核实边界 |
| --- | --- |
| 首项内容 | 固定 helper 实际保留首项非空内容，Facade 注释写“左上格”。本地跟随 helper；不能仅按注释断言上游实际行为。 |
| 确认触发 | 上游检查非主格有内容，本地仅真正丢失内容数量大于 0 时确认。空主格只有一个 donor 时直接搬移并合并，不提示丢失。 |
| 重叠 | Facade 维持严格默认重叠拒绝；UI 可强制替换相交旧合并。重复同形 UI 合并是无操作。 |
| 资源 | 普通链接三种清除均移除；clear-all 对条件格式裁减是本地产品选择，尚无上游 interceptor 证据。线程评论、Note、图表等其他资源删除语义仍须逐项核实，不据本切片宣称已覆盖。 |
| 取消合并边框 | 本地保留非主格已有实际边和显式 null，并将主格外围边分配到原区域外围；不同于机械复制完整主格 border。Office 独立文件效果未验证。 |
| 选择 | 合并保留实际主格并从真实模型推导合并形状；取消合并通过统一内容历史将活动范围 primary 移到起点，undo / redo 还原各自完整选择。显式 API 目标不与该表当前选区相交时保留其选择；本地非末活动范围及确认期间选择切换的差异见下文。 |

<a id="sheet-02-merge-clear--4-用例与未运行的验收"></a>

### 4. 用例与未运行的验收

[sheet-range-editor.contract.test.js](../../packages/office-studio/tests/sheet-range-editor.contract.test.js) 已编写选项/别名、输入、矩形裁减、稀疏划分、方向、多选交叉、0/false/公式/富文本、确认原子性、扩展权限、边框恢复、旧模型适配、全表稀疏清除、筛选、资源/相对公式、Facade、版本冲突、验证拒绝、历史隔离和无操作重算用例。

[sheet-range-editor.browser.test.js](../../packages/office-studio/tests/sheet-range-editor.browser.test.js) 当前有 13 个静态调用声明（一个外层 for 注册 classic/grid 两项，按源码数组预计 14 个用例），包含真实 OfficeStudio / ExcelWorkbench / Canvas2D 的确认取消/接受与归焦、编辑历史和内部重开、Delete/右键/API、筛选与手动隐藏、版本/权限变化、多选取消合并、工作簿切换、暗色 classic/grid、独立 view 保真，以及清除格式和合并的输入会话。**全部尚未运行**，循环样本和声明数量不代表通过或功能完成。

本切片新增的可替换控件均为 `antdv-next`，未引入原生表单控件。主题、焦点、系统 IME、生产 WebGPU、实际 XLSX 导出及第三方 Office 重开均未验证；功能清单保持未验收。

<a id="sheet-02-merge-clear--5-性能与继续工作"></a>

### 5. 性能与继续工作

矩形裁减、移除集合和稀疏划分不按所选面积逐格清除，但尚未做同数据集前后基准，不能声称优化或性能达标。非默认样式的取消合并仍可能展开整块区域生成样式空格；巨量水平/垂直合并仍生成大量矩形；导入的重叠合并在稀疏划分阶段仍拒绝，完整诊断/恢复需继续补齐。紧凑范围样式、Worker/Rust/WASM 路径、取消与内存预算及真实大样本均未验收。

<a id="sheet-02-merge-clear--sheets-clear-formatting-dispatch-review"></a>

<a id="sheet-02-merge-clear--2026-11-27-starthistory-清除格式续核"></a>

### 2026-11-27 START/HISTORY 清除格式续核

固定 `ui.command.clear-formatting` 经 [共享格式刷 controller](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/ui/src/controllers/format-painter.controller.ts) 调用 `FormatPainterSessionService.clearFormatting`，再由 Sheets host 派发 `sheet.command.clear-selection-format`。命令生成 `s: null`；[cell-style.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/basics/cell-style.ts) 的 `handleStyle` 继续清目标 richText run 样式。

合并删除须读完整 interceptor 链路：[merge-cell.controller.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/controllers/merge-cell.controller.ts) 的 `_initCommandInterceptor` 同时处理 ClearSelectionFormat / All，移除相交 merge，并登记逆向 AddWorksheetMergeMutation。只看 clear 命令主体会漏掉该行为；本地格式清除移除相交合并已有固定源码依据，不登记为差异。

本地 [sheet-range-editor-commands.ts](../../packages/office-studio/src/api/sheet-range-editor-commands.ts) 已有真实 sheet clear ID、模型事务、过滤行与权限判断、内容历史及内部保存链路；[sheet-clear-command.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-clear-command.ts) 清作者样式、引用和已建模 run 字体，让目标恢复继承。Docs 在 Ribbon 适配中另映射到 `doc.command.clear-formatting`，OfficeStudio 尚未注册共享 `ui.command.clear-formatting`。该公开跨产品派发缺口由主线登记，本批保留有效 sheet / doc 路径，不增加仅指向 Sheets 的共享别名。

本节只补来源与差异，没有修改清除生产逻辑或增加验收结果。测试、浏览器、文件样本、真实输入法、主题 / 焦点和性能均未运行，状态仍为 **未验收**。

<a id="sheet-02-merge-clear--sheets-clear-formatting-input-session-review"></a>

<a id="sheet-02-merge-clear--2026-11-27-starthistory-清除格式输入会话续修"></a>

### 2026-11-27 START/HISTORY 清除格式输入会话续修

本批续核 START/HISTORY 第 4 根：固定 [ui/menu/schema.ts:35](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/ui/src/menu/schema.ts#L35) 的 clear-formatting 为 classic order 3、grid r2c2；本地 `sheet.command.clear-format` 保持相同位置与单按钮。常驻、插件扩展、上下文、溢出根和子项增量均为 0。

固定 [ClearFormattingMenuItemFactory:42](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/ui/src/menu/format-painter.menu.ts#L42) 的 disabled$ 读 session.canClear；[session:81–88](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/ui/src/services/format-painter/format-painter-session.service.ts#L81) 的能力与执行都依 active adapter.canStart。[Sheets host:76–83](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/controllers/format-painter/format-painter.controller.ts#L76) 复用 ClearSelectionFormatMenuItemFactory 的 disabled$；[menu-util:163/191/225](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/menu/menu-util.ts#L163) 默认不支持单元格编辑，检查可见编辑器、FX 焦点、绘图和权限。该真实链路给出输入禁用依据，不只根据按钮名称推断。

原本地清除格式按钮只依 hasSheet 禁用，`executeRibbon` 会先 finishEdit，因此可先提交输入草稿再清样式。[ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 现在复用已有 `canQuickFormatSelection`，包括活动工作台、可编辑的完整选区、单元格/公式输入、组字与绘图状态；将能力传入 [sheet-ribbon.ts](../../packages/office-studio/src/components/spreadsheet/sheet-ribbon.ts) 新增的可选内部 `clearFormatEditable`。清除格式按钮依该值禁用，`clearModeForCommand` 识别到 format 的 UI 命令在 finishEdit 前依同一能力返回，拦截本地 clear-format 和固定 clear-selection-format 两个 ID，不改变普通字体草稿能力。省略新增可选状态的原 Ribbon 调用方保留既有行为。

通过后的清除仍由 `use-sheet-range-editor` → 原注册 sheet clear 命令或 standalone view 计划完成，沿原过滤行、合并、权限、run 字体、内容历史和内部保存链路；公开 API、领域模型、命令 ID、事件字段、Office 和 Worker/WASM 协议没有新增。共享 `ui.command.clear-formatting` 尚未注册且跨产品派发缺口仍在，不能把这次 Sheets UI 接线登记为共享实现。`clear-range` 的可选 formatOnly 不属于本批两个入口的输入禁用修复。

本批只改上述两份生产文件、[原 Ribbon 合同草稿](../../packages/office-studio/tests/sheet-ui-ribbon.contract.test.js)、[原范围编辑浏览器草稿](../../packages/office-studio/tests/sheet-range-editor.browser.test.js)及本页，生产增量为 Excel `+2/-0`、Ribbon `+2/-1`，合计 `+4/-1`。合同新增 1 个声明，直接检查真实 schema 的独立能力、缺表禁用、原位置与实际 invocation；浏览器新增 1 个声明，含 production/standalone × cell/formula × classic/grid 八个输入样本，通过真实 Input/TextArea、原生禁用点击与真实 WorkbenchRibbon 的 `execute` 事件验证草稿/模型/版本/历史不变、合成 composition、明转暗、输入结束仍禁用、Esc 取消后清除、生产 undo/redo/内部 JSON 重开和 standalone 一次 view 发布/JSON 读回。既有权限变更用例补清除格式禁用和 execute 拒绝。事件直接经真实 Vue emitter 到 Excel，未给产品新增测试接口，也不将合成事件视为 Windows IME 验收。

当前静态声明为 Ribbon 合同 25、浏览器 12（含一个为 classic/grid 注册两个用例的外层 for；按源码数组预计 13 个浏览器用例），八个输入循环样本不另计独立声明；全部运行 0。可替换控件仍为原 `antdv-next` Button/Input/TextArea，复用统一 ConfigProvider/主题；[docs/llm.md](../llm.md) 的 Button Disabled 指引已查阅。只完成源码/diff 阅读与声明计数，静态语法/引用/文档收尾由主线统一；未运行测试、类型检查、构建、dev、浏览器、Rust/WASM、Office 或性能。原生 IME、实际主题/焦点、两个渲染后端、Office 独立重开与性能仍未验收，SHEET-02/04 状态不变。

<a id="sheet-02-merge-clear--2026-11-27-布局组合并续核"></a>

### 2026-11-27 布局组合并续核

本次重新按固定 [merge.menu.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/menu/merge.menu.ts)、[merge.menu.spec.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/menu/__tests__/merge.menu.spec.ts)、add / remove command 和 [handle-merge-operation.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/utils/handle-merge-operation.ts) 追踪布局组的合并根与四个子项。grid r2c3、classic order 9，子项仍按全部、垂直、水平、取消排列；与另外五个根的分类计数见 [布局组续核](SHEET-04-formatting.md#sheet-04-text-rotation-shrink-to-fit--2026-11-27-布局组续核)。

固定父菜单激活态只读末选区 `primary.actualRow / actualColumn` 在当前 worksheet 合并模型中的状态，不读可能过期的 selection merge 标志。上游测试明确覆盖：选区虽相交合并但主格普通时不激活、多选末段改变主格、合并主格及非主格、取消合并后的撤销重做、mutation、切表及无活动工作簿。本地原先用 `canUnmerge`（任一目标相交且可编辑）兼作 activated，本次主线复用 `use-sheet-range-editor.ts` 的 `merges` 与 `sheetRangeContainsCell` 增加 `primary()` / `mergeActive`，从 ExcelWorkbench 的 selectedKey 传入实际主格；`sheet-ribbon.ts` 仅将 activated 接到 mergeActive，保留 canMerge / canUnmerge 和真实命令协议。

执行核对继续保留既有实现与第 3 节的显式差异，没有改合并领域算法。全部 / 水平 / 垂直按模式生成矩形，重叠选项、首项内容及清除非主格进入同一个 model / view 计划；取消命令移除全部相交合并并恢复样式，真实事务提供撤销、重做与内部保存重开。权限覆盖目标及受影响旧合并，不用 activated 代替执行权限。固定父菜单在绘图焦点时隐藏，本地 `sheet-ribbon.ts` 已有 `hidden: state.drawingFocused`，原合同也覆盖五个布局根的绘图隐藏；先前“没有同等 hidden 接线”的记录有误，现已纠正。本地子项按可合并 / 可取消状态单独禁用，固定子项没有相同逐项 disabled 声明，该逐项能力判断仍为保留差异。

选择契约已读到具体来源：固定 `AddMergeRedoSelectionsOperationFactory` 保留原选区与 actual 主格并重建末选区的合并 primary，undo 恢复此前 selections；固定取消命令把末选区的 redo primary 改为该选区左上单格，undo 恢复原 selections。本地现已补取消合并的选择编排，UI 继续从真实模型重算 mergeActive；实现与保留差异见下一节，运行验收仍后置。

主线在 [sheet-ui-ribbon.contract.test.js](../../packages/office-studio/tests/sheet-ui-ribbon.contract.test.js) 及 [sheet-cell-layout.browser.test.js](../../packages/office-studio/tests/sheet-cell-layout.browser.test.js) 补 activated / 真实工作台 primary 草稿。按既定安排未运行测试、类型、构建、Rust/WASM、浏览器或 Office 样本；主题、焦点、IME、完整资源联动与性能仍未验收。本轮包含工作台状态及取消合并选择历史接线，不能将其作为 SHEET-02 / SHEET-04 整体验收。

<a id="sheet-02-merge-clear--合并选择与统一内容历史"></a>

#### 合并选择与统一内容历史

[office-studio.ts](../../packages/office-studio/src/api/office-studio.ts) 的 `commitWorkbook` 已持有完整 `selections.before / after`，统一历史执行时同步恢复模型与各自选择，并在内容事务结束后发布选择事件。本次复用该机制，没有增加选择历史、修改 selection store 或扩展公共输入。合并 Add 路径继续使用默认选择快照保留所有范围、activeRangeIndex 与 actual primary；[facade.ts](../../packages/office-studio/src/api/facade.ts) 的 `FWorksheet.getPrimaryCell` 从当时的 mergedRanges 推导合并形状及主格标志，撤销重做重新读取实际模型。

[sheet-range-editor-commands.ts](../../packages/office-studio/src/api/sheet-range-editor-commands.ts) 仅在取消合并注册中增加选择编排：当前选区与实际移除的合并相交时，将活动范围起点作为 after.primary，before 保留原完整多选和 actual primary。成功取消与内容变更进入同一历史项；undo 恢复原 primary / 范围，redo 恢复起点 / 范围。确认待定、取消、版本失败、权限失败和没有实际移除的无操作都不发布该 after 选择。

保留差异：固定版只在末选区持有 primary，本地允许非末 activeRangeIndex，取消后使用该活动范围起点并保留其他选区。固定取消命令即使显式目标不相交当前选择，也会重建当前末选区的 primary；本地仅编排与实际移除合并相交的选择，保留无关活动表及目标表的已保存选择。固定 Add helper 直接持有 selection 中的合并旗标，本地由模型推导真实形状，不保留过期旗标。确认请求仍捕获原目标范围与版本；接受时若仅选择发生变化，本地保存接受时的实际选择，不用捕获范围覆盖后来选择。隐藏 / 筛选轴继续遵循已有可见主格规则，未据此宣称所有上游选择细节或第三方 Office 行为都已验收。

[sheet-range-editor.contract.test.js](../../packages/office-studio/tests/sheet-range-editor.contract.test.js) 新增 3 个真实 Studio / Facade 合同草稿，分别包含三种合并模式的实际主格与形状、末段 / 非末活动范围的取消及完整 undo / redo、无相交显式 API 与非活动表选择隔离；扩展既有确认用例覆盖待定 / 取消 / 版本失败的选择原子性，以及选择切换后接受捕获范围的历史。主线已在独立 view 的 `context.applyView(candidate)` 与 `context.changed(...)` 之间，仅成功取消时调用 `resetPrimary()`；ExcelWorkbench 以实际 activeSelectionIndex 设置 selectedKey / selectionAnchor 到起点，归入同一次宿主历史。真实独立工作台的成功 / Add / 失败浏览器草稿由主线补充，运行验证继续后置，本节为实现与静态源码证据。

<a id="sheet-02-merge-clear--sheets-merge-input-session-review"></a>

<a id="sheet-02-merge-clear--2026-11-27-布局组合并输入会话续修"></a>

### 2026-11-27 布局组合并输入会话续修

本批继续合并父菜单与全部 / 垂直 / 水平 / 取消四个子项，保持 grid r2c3、classic order 9 和既有顺序。常驻、插件扩展、上下文、溢出根和子项计数增量均为 0。绘图焦点隐藏此前已接线，本批只纠正上节过期证据，没有重复添加显隐实现。

固定 [CellMergeMenuItemFactory:47–55](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/menu/merge.menu.ts#L47) 的 editDisabled 复用 `getCurrentRangeDisable$`；[menu-util:163/191–192](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/menu/menu-util.ts#L163) 缺省 supportCellEdit=false，检查可见单元格编辑器和 FX 焦点，[225–226](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/menu/menu-util.ts#L225) 继续检查绘图。父菜单还合并交叉选区与排他范围的禁用；本地沿已有 canMerge / canUnmerge 和权限判断，不宣称已完全复刻这些上游状态。

原本地父项和四个子项只依 fontEditable / canMerge / canUnmerge，普通单元格或公式输入时仍可用，`executeRibbon` 会先 finishEdit 提交草稿再打开合并确认。[ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 现复用 `canQuickFormatSelection`，包括活动工作台、完整选区权限、单元格/公式输入、组字与绘图状态；传入 [sheet-ribbon.ts](../../packages/office-studio/src/components/spreadsheet/sheet-ribbon.ts) 的可选内部 `mergeEditable`，使父项与四子项共同禁用。UI `executeRibbon` 在 finishEdit 前使用同一能力拦截 [SHEET_MERGE_COMMAND_IDS](../../packages/office-studio/src/features/sheet-workbench/sheet-merge-command.ts) 的 5 个本地命令和 6 个别名，迟到 execute 不提交草稿、不建确认请求、不改模型或历史。省略可选状态的原 Ribbon 调用方保留既有行为。

输入结束后的合并仍由 `use-sheet-range-editor` → 原 model / view 计划 → 注册命令和统一内容历史执行，确认取消/接受、首项 donor、真实 primary 的 activated、取消合并选择编排、权限与保存路径保持原契约。普通字体仍允许已有草稿格式行为；程序化 OfficeStudio / Facade 合并没有新增 UI 输入限制。公开 API、命令 ID、模型、事件字段、内容历史、Office 和 Worker/WASM 协议均无新增，只有可选内部 UI 能力。固定子项没有同样的逐项 disabled，本地保留 canMerge / canUnmerge 子项限制，未以此声称全量一致。

本批共上述两份生产文件、[原 Ribbon 合同草稿](../../packages/office-studio/tests/sheet-ui-ribbon.contract.test.js)、[原范围编辑浏览器草稿](../../packages/office-studio/tests/sheet-range-editor.browser.test.js) 和本页五文件；生产增量 Excel `+2/-0`、Ribbon `+7/-5`，合计 `+9/-5`。合同新增 1 个声明，检查五项禁用、可选状态、省略状态行为、缺表/字体权限、原位置、activated 和 canMerge / canUnmerge 的不同组合。浏览器新增 1 个声明，包含 production/standalone × cell/formula × classic/grid 八个循环样本，使用原 Input/TextArea、原生 disabled 点击和真实 WorkbenchRibbon 的 Vue execute emitter 覆盖全部 11 个 ID；断言普通输入/合成 composition/明转暗时草稿、模型、版本、历史、确认请求和 valueChanges 不变，composition 结束仍编辑时继续禁用，Esc 后真实确认一次，生产 undo/redo/内部 JSON 重开和 standalone 一次 view 发布/JSON 读回。未给产品新增测试接口，standalone 不以 OfficeStudio reopen 冒充宿主重开，也不把合成 composition 当作 Windows IME 验收。

当前静态声明为 Ribbon 合同 26、浏览器 13（一个外层 for 注册两个变体，按源码数组预计 14 个浏览器用例），全部运行 0。可替换控件仍为既有 `antdv-next` Button/Input/TextArea/Modal，复用统一 ConfigProvider 与主题，没有新表单或输入桥。仅做源码/diff 阅读与 rg 计数，静态语法/引用/文档收尾由主线统一；未运行测试、类型检查、构建、dev、浏览器、Rust/WASM、Office 或基准。真实系统 IME、明暗主题/焦点运行、WebGPU/Canvas2D、Office 独立文件重开和性能仍 **未验收**，SHEET-02/04 整体状态不变。

<a id="sheet-02-merge-clear--sheets-clear-content-input-session-review"></a>

<a id="sheet-02-merge-clear--2026-11-27-start工具-清除内容输入会话续修"></a>

### 2026-11-27 START/工具 清除内容输入会话续修

重新读取固定 [clear.menu.ts:45](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/menu/clear.menu.ts#L45) 的内容清除 factory：值编辑权限与排他范围影响禁用；其 [menu-util.ts:163/191–192](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/menu/menu-util.ts#L163) 缺省 supportCellEdit=false，单元格编辑器可见或公式编辑焦点时禁用。[内容清除命令](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/commands/clear-selection-content.command.ts#L36) 仍按可见范围、mutation 与 undo/redo 工作。本地开始 / 工具中的“清除内容”沿用此功能语义，属于既有项目扩展根，不声称固定版有同名 Ribbon 常驻根。本批新增根 0；当前工具组五根按数组顺序为保护范围、快捷键面板、搜索功能、清除内容、范围主题；清除内容保持第 4 项、grid r1c3 跨两行，classic 顺序不变。

原扩展根仅由 hasSheet 控制，普通单元格或公式输入时的 UI execute 会先 finishEdit 提交草稿，再清空选区。[ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 现向 [sheet-ribbon.ts](../../packages/office-studio/src/components/spreadsheet/sheet-ribbon.ts) 传可选内部 clearContentEditable=canQuickFormatSelection，根项结合缺表禁用；原调用方省略此状态时保留既有行为。提交前守卫由格式两项扩到 [SHEET_CLEAR_COMMAND_IDS](../../packages/office-studio/src/features/sheet-workbench/sheet-clear-command.ts) 的全部 7 个 ID，包含内容、格式、全部、clear-range 与 3 个别名。迟到 UI execute 不提交普通/组字草稿、不清值或格式，不改变模型、revision、历史或 standalone view。绘图焦点与权限沿既有 canQuickFormatSelection 判断，不增加上游没有的绘图隐藏。

输入退出后的内容清除仍经 [use-sheet-range-editor.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-range-editor.ts) → model/view 算法 → [注册事务](../../packages/office-studio/src/api/sheet-range-editor-commands.ts)；保留值/公式/缓存清理、样式及未知 metadata、筛选行排除、资源裁减、权限、内容历史和内部保存。程序化 OfficeStudio / Facade、Delete/Backspace 和右键的既有入口没有新增本 UI 会话限制；值/样式细分权限与排他范围的完整差异仍沿前文保留。仅修改同步 UI 能力和分发顺序，没有更换模型权威来源、公开命令/API/事件、历史格式或 Worker/WASM 协议。

本批五文件：上述两份生产文件、[原 Ribbon 合同草稿](../../packages/office-studio/tests/sheet-ui-ribbon.contract.test.js)、[原范围编辑浏览器草稿](../../packages/office-studio/tests/sheet-range-editor.browser.test.js) 和本页。生产增量 Excel +2/-1、Ribbon +2/-1，合计 +4/-2。合同新增 1 声明，检查可选状态、独立字体能力、缺表、五根顺序、位置及真实 invocation；浏览器新增 1 声明，在 production/standalone × cell/formula × classic/grid 八个循环样本中覆盖全部 7 个 ID 与 clear-range 的两种显式选项，断言普通输入、合成 composition、明转暗及组字结束仍编辑时不写内容/历史，Esc 后真实清值、样式与邻格保留、一次生产历史/standalone 发布、生产 undo/redo/内部 JSON 重开和 standalone JSON 读回。没有新增产品测试接口。当前 rg 计数为 Ribbon 29 声明/29 计划、范围编辑浏览器 14 声明/15 计划（其中 1 个外层 for 注册 classic/grid 两例）；八个输入循环样本不另计声明，全部运行 0。

本批可替换 UI 仍由既有 antdv-next Button/Input/TextArea/Modal 与统一 ConfigProvider 承载，没有新增表单或原生输入桥。只做源码/diff 阅读与 rg 计数；静态语法/引用收尾由主线统一，未运行测试、类型检查、构建、dev、浏览器、Rust/WASM、Office 或基准。合成组字不代表原生 Windows IME；内部 JSON 不代表 Office 文件往返。真实明暗主题/焦点、IME、WebGPU/Canvas2D、Office 重开及性能均保留 **未验收**，SHEET-02/04 总状态不变。

<a id="formula-bar-theme-border-2026-12-02"></a>

### 2026-12-02 公式栏边框与 Sheets 主题续修

按用户报告修复列头上方名称框及公式编辑区的边框。固定版 [FormulaBar.tsx](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/views/formula-bar/FormulaBar.tsx#L314) 保持名称框 100px、折叠 28px、展开 80px 和 borderless 公式编辑区；本地 [SheetFormulaBar.vue](../../packages/office-studio/src/components/spreadsheet/SheetFormulaBar.vue) 将布局边界和焦点反馈交给一个稳定外框，使用 `Input.styles.root/input`、`TextArea.styles.root/textarea` 明确清除内部 border、outline、boxShadow 和默认最小高度，避免普通 textarea 选择器漏掉组件包装及叠加键盘焦点轮廓。外框用当前 `lineWidth/controlOutlineWidth/controlOutline/colorPrimaryHover`，错误状态用 `lineWidthFocus/colorError`，不改变输入会话、快捷键、组字、提交或内容历史。

依据为 [本地组件文档](../llm.md) 的主题及 Input 语义样式章节，并实际核对本地 `antdv-next@1.8.3` 的 `dist/input/Input.d.ts`、`TextArea.d.ts`、`Input.js`、`TextArea.js` 和 `style/variants.js`。Context7 查询请求 1.8.3、返回最近的 1.8.0 文档，接口最终以本地 1.8.3 为准。

同步将 [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 的壳、标题、状态与错误/提示色改为本地 `theme.useToken()`；打印/水印预览用直接 token 桥；Canvas 格式刷光标及大纲活动按钮对比色消费主题；切片器部分选中与焦点消费同一作者样式调色板，不依赖外层不一定存在的 Ant CSS 作用域。文档内容的单元格、条件格式、形状及表主题颜色保持作者值，打印纸张白底属于输出内容。

在 [原输入浏览器专项](../../packages/office-studio/tests/sheet-selection-input.browser.test.js) 和 [原夹具](../../packages/office-studio/tests/fixtures/sheet-selection-input.html) 补一条真实交互草稿，覆盖 light/dark/custom accent、名称框/公式焦点、内层零边框与单外框焦点、28/80px、草稿与模型/历史不变。草稿未运行。只读检查 75 Vue、75 script、75 template、57 style、678 相对引用均无错误，未运行测试、类型、构建、dev、浏览器、Office 或性能。新增入口为 0，SHEET-02 与全部 65 组仍 **未验收**。

<a id="sheet-data-region-current-cell-2026-12-04"></a>

### 2026-12-04 稀疏数据查询、活动格及合并查询

续接保留此前图表页、公式引用和合并输入结果，本轮按固定 `eaf4cfa04fabdbcfc922c692f3450459f8a29546` 核对公开查询/选择组。对应 SHEET-02、SHEET-29、SHEET-30 与 COMMON-05/06。新增常驻、插件扩展、溢出、上下文和子菜单入口均为 0；以下是 10 个 Facade 方法，不计为新增 Ribbon 根或功能完成数。

| 固定公开入口 | 来源和可观察契约 | 本地领域/服务 |
| --- | --- | --- |
| `FRange.getDataRegion(dimension?)` | [f-range.ts:2814](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/facade/f-range.ts#L2814)：按上、下、左、右扩展相邻非空条带，循环至边界不变；ROWS/COLUMNS 只沿相应轴扩展 | [sheet-data-region.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-data-region.ts)：仅索引存储坐标，按需读取当前条带，不按矩形面积创建单元格 |
| `FRange.isBlank()` | [f-range.ts:2886](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/facade/f-range.ts#L2886) 及 [isNullCell:428](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/core/src/sheets/typedef.ts#L428)：空值/空字符串与仅格式空格为空，0/false/非空公式/共享公式来源/存在的文档正文不为空 | 同一模块 `isBlankSheetDataCell/sheetRangeIsBlank`，不使用显示缓存判断内容，不跳过隐藏或过滤行 |
| `FRange.offset(...)` | [f-range.ts:2968](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/facade/f-range.ts#L2968)：创建新普通范围，省略或显式 0 的尺寸保留原高度/宽度 | `offsetSheetRange`；不修改源范围、选区、视口或内容，不静默截断坐标 |
| `FRange.activateAsCurrentCell()` | [f-range.ts:2320](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/facade/f-range.ts#L2320)：只接受独立单格或恰等于完整合并的范围；保留包含目标的活动范围，发送单范围选择 operation | [sheet-current-cell-selection.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-current-cell-selection.ts) 只返回计划，由已有 `sheet.operation.set-selections` 发布；合并以主格为逻辑 primary，现有可见性投影处理隐藏代表格 |
| `FWorksheet.getDataRange/getLastRow/getLastColumn` | [f-worksheet.ts:2563](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/facade/f-worksheet.ts#L2563)、[ObjectMatrix.getRealRange:562](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/core/src/shared/object-matrix.ts#L562)：按实际存储行列取最小/最大坐标，包括格式空格；空表为 A1，last 为 0 基索引 | `sheetStoredDataRange`；以实现源码为准，固定方法注释中仅 J50 有值却示例 A1:J50 的文字与底层实际最小坐标有差异，不据注释强制 A1 起点 |
| `FWorksheet.getMergeData/getMergedRanges/getCellMergeData` | [f-worksheet.ts:1803/1822/1842](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/facade/f-worksheet.ts#L1803)：前两者返回所有合并的 FRange 数组；点查询命中后返回完整合并，未命中为 undefined | `sheetMergedData/sheetCellMergeData`，保持模型顺序和分离副本，公开 FRange 绑定由主任务统一接入 |

`SheetDataQueryAccess` 接收 `assertReadable/assertCurrent/signal`。blank 先授权完整请求范围；data-region 对实际探测的条带先检查权限，包括最后判断为空的边界，不能将不可读格当作空白。索引只枚举坐标，不预读其他区域的值；stored-range 和 merge-list 先检查全表查看权限，因为位置/数量本身也是查询结果。merge-point 先检查点，再检查命中合并的整个范围。检查前后保留 owner 当前性和取消检查，调用方提供 unit、sheet、revision、用户/权限上下文守卫。查询和 offset 不形成内容 mutation；活动格沿既有 operation，不增加内容历史。

公开 `si` 由 `metadata.publicSharedFormulaId` 保留，[sheet-image-public.ts](../../packages/office-studio/src/features/sheet-images/sheet-image-public.ts) 投影回 `cellData.si`；[sheet-clear-command.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-clear-command.ts) 的领域/standalone 两条内容清除路径同步移除该来源。`p={}` 和空文档的存在由 `metadata.publicBody` 保留，非空 canonical richText 和 image 也按对应公开正文判非空；解析器默认的空 richText 数组不凭空变成文档。此处保留共享公式来源，不宣称实现了另一套共享公式求值器。

固定 ObjectMatrix 还可保留 `cellData: {3:{}}` 这样的空行桶。新增 [sheet-sparse-storage.ts](../../packages/office-studio/src/domain/sheet-sparse-storage.ts) 以 `metadata.publicCellDataEmptyRows` 保留其行身份，stored-range 计入行边界且不虚构列；仅第 3 行空桶返回 A4，与 C8 共存返回 C4:C8。公开 writer 先恢复空桶再写实际单元格，给同一行增加单元格后不会覆盖内容。行插入/删除/移动/复制在 [sheet-axis-structure-command.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-axis-structure-command.ts) 与稀疏单元格变换同一候选事务中更新桶坐标；列操作不移动该行身份。输入归一化与 Facade 共享接线由主任务持有。

本地差异明确保留：offset 除固定版的负坐标检查，还拒绝非安全整数、负尺寸和超出 Excel 上限，保留显式 0 尺寸的既有契约；merge-point 也按本地表尺寸和合法整数验证。当前格激活与固定源码一致收敛到一个活动范围，不擅自保留其他多选矩形。所有返回的坐标对象、数组和回调范围均为独立副本。没有新增 UI 或原生输入桥，现有 Canvas/antdv-next 选择发布和焦点链路由主任务接线复用。

在既有 [领域选择契约](../../packages/office-studio/tests/sheet-selection.contract.test.js) 增加 18 个声明、[公开选择契约](../../packages/office-studio/tests/sheet-selection-api.contract.test.js) 增加 11 个声明：固定方向闭包、十字空起点、对角隔离、0/false/公式/si/p、格式空白、Office 极限稀疏范围、ACL 空边界与合并尾部、无关值不读取、当前性/取消、空行桶和结构历史、offset、跨表/工作簿当前格、多选收敛、完整合并及隐藏代表、registered operation 取消、内部/公开快照重开和内容历史。全部为 **未运行草稿**，不以静态断言作为通过结果。

当前仅进行源码、只读语法/引用和 diff 检查。测试、类型、前端构建、dev、浏览器、Cargo/Rust/WASM、Office 文件往返与性能基准均未执行。本轮同步 Facade 查询仍为 TypeScript 稀疏路径，超大索引的 Worker/Rust 调度、预算/宏任务让出及同数据集测量未交付；没有宣称大规模性能达标。真实选择/焦点、系统 IME、完整 WebGPU/Canvas2D、原生 Office 样本和所有 65 组仍 **未验收**。

<a id="sheet-custom-metadata-2026-12-04"></a>

### 2026-12-04 单元格、工作表及行列自定义元数据

继续同固定版本的公开 API 前序缺口，新增 12 个 Facade 方法对应真实模型和命令；常驻、插件扩展、溢出、上下文及子菜单根增量全部为 0。该组覆盖 SHEET-02/03/08/29/30 与 COMMON-05/06，不将方法数量当作功能完成数。

| 固定公开入口 | 固定来源/行为 | 本地接线 |
| --- | --- | --- |
| `FRange.setCustomMetaData/setCustomMetaDatas/getCustomMetaData/getCustomMetaDatas` | [f-range.ts:1122/1156/1187/1206](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/facade/f-range.ts#L1122)：广播或尺寸匹配的矩阵写入 `cell.custom`，首格/矩阵读取，缺失格返回 null；[set-range-custom-metadata.command.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/commands/set-range-custom-metadata.command.ts) 接 `{custom}` 或 `{custom}[][]` | [sheet-custom-metadata.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-custom-metadata.ts) 与 [sheet-custom-metadata-commands.ts](../../packages/office-studio/src/api/sheet-custom-metadata-commands.ts)，沿固定 `sheet.command.set-range-custom-metadata` 注册 ID |
| `FWorksheet.setCustomMetadata/getCustomMetadata` | [f-worksheet.ts:2675/2694](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/facade/f-worksheet.ts#L2675)：工作表级 `snapshot.custom`，undefined 清除 | 本地 `sheet.command.set-worksheet-custom-metadata` 和独立 reader |
| `FWorksheet.setRowCustomMetadata/setColumnCustomMetadata/getRowCustomMetadata/getColumnCustomMetadata` | [f-worksheet.ts:2713/2733/2753/2772](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/facade/f-worksheet.ts#L2713)：按轴索引读写 `row/column.custom`，缺失返回 undefined | 本地 `sheet.command.set-row-custom-metadata/set-column-custom-metadata`，每次明确捕获索引和值 |
| `FWorksheet.setRowCustom/setColumnCustom` | [f-worksheet.ts:1225/1762](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/facade/f-worksheet.ts#L1225)：索引映射转为 row/column data command | 共用上述两轴命令的 `customs` 映射路径，批量完成全部输入校验和权限检查后一次提交 |

领域状态复用 `cell.metadata.publicCustomMetadata`、`sheet.metadata.publicCustomMetadata` 及既有 `sheet.metadata.publicAxisData.{rowData,columnData}[index].custom`，不新建第二份内容历史。单元格广播逐格分离所有权，不覆盖值、公式、富文本、样式或其他来源；元数据独立存在时该格仍为内容空白，但按实际存储范围计入 `getDataRange()`。相同内容避免建立新事务；null 是显式值，sheet/axis 的 undefined 是删除，范围 getter 将缺失/null 按固定契约返回 null。

固定 `CustomData` 在 [core/sheets/typedef.ts:205](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/core/src/sheets/typedef.ts#L205) 定义为 `Nullable<Record<string, any>>`。本地定义 `SheetCustomMetadata/SheetCustomMetadataValue` 为明确 JSON 数据类型，完整保留对象、深层数组、null、布尔、有限数字和文本，拒绝 JSON 会吞掉或改变的深层 undefined、函数、符号、BigInt、Date/Map/Set、稀疏数组、循环引用、隐藏字段和访问器。`normalizeSheetCustomMetadataField` 在读取 custom 字段前检查 own descriptor；`assertWorkbookSheetCustomMetadata` 在 canonical 克隆前验证该组 author 字段，公开投影也在整本克隆前检查，不先丢字段再宣称保真。命令前置 parser 同样在 observer 参数签名前检查 DTO，避免签名遍历调用访问器。此类型边界比上游 `any` 严格，作为实际差异记录。

四个命令复用同一上下文解析和注册函数。range 授权完整范围；sheet 授权整表；row/column 授权完整轴范围；batch 不允许有任意一个被拒绝的轴后仍发布其他条目。提交前复查 unit/sheet/model identity、revision、用户及查看/编辑权限，并把检查交给统一事务的发布守卫；取消、非法输入、失效上下文或预算失败不写部分结果。读取沿前文 `sheetDataQuery` 与访问守卫，任何保护尾部均按完整查询范围判断。没有额外 UI、原生表单或输入桥。

历史差异：固定范围命令注释明确不支持 undo/redo，sheet 和单轴 setters 直接改模型；固定批量轴命令经 [set-row-data.command.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/commands/set-row-data.command.ts) / [set-col-data.command.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/commands/set-col-data.command.ts) 具有历史。本地按项目统一内容事务要求，四类写入均可撤销，一次 batch 为一次内容历史；不用直接改 Pinia 绕过 dirty、权限和保存。本轮没有占用通用 `set-row-data/set-col-data` 命令 ID，因为仅实现 custom 不能冒称支持其全部行列属性语义。

公开输入由主任务在 `model-utils` 接入 cell/sheet `custom`，只含 custom 的 cell patch 保留原内容，普通 scalar 值替换保留 custom。公开输出在 [sheet-image-public.ts](../../packages/office-studio/src/features/sheet-images/sheet-image-public.ts) 投影 cell/sheet custom 和 rowData/columnData custom；删除后不回填陈旧的 imported custom。[sheet-public-axis.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-public-axis.ts) 在克隆前验证 custom，且部分导入一轴保留另一轴已有来源。既有行列插删/移动/复制复用 archive 坐标变换；单元格 all 复制带源 custom，内容/格式特殊粘贴保目标 custom，清除内容保 custom，全清删除存储格。内部 canonical 与公开快照均走同一权威字段，不以内部快照宣称 Office 原生定义了对应语义。

同批补齐前文共享公式来源的内容失效：[sheet-clipboard-cell.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard-cell.ts) 的值/公式替换及 [excelViewAdapter.ts](../../packages/office-studio/src/services/excelViewAdapter.ts) 的实际单格编辑同步清 `publicSharedFormulaId`，仍保 custom。否则清成空值后可能继续被 `isBlank()` 当作共享公式来源。

新增 [自定义元数据契约草稿](../../packages/office-studio/tests/sheet-custom-metadata.contract.test.js) 共 20 个声明，包含 JSON 边界/禁止 getter 的零调用断言、独立副本、替换/删除/no-op、广播/矩阵原子性、内容/样式/富文本保留、ACL 完整范围、row/column 导入及结构复制、三种粘贴、普通编辑清 si、model-utils patch/canonical 校验、四类 Facade/固定命令/取消、撤销重做及 canonical/公开重开。全部 **未运行**；类型检查、构建、dev、浏览器、Rust/WASM、原生 Office 往返和性能未执行。

当前同步路径的明确预算为单次矩阵 250,000 格、metadata 64 MiB、深度 64，命令 observer 签名沿现有 100,000 DTO 节点结构预算。更大写入的 Worker/Rust 路径和自动分派仍为真实开发缺口，不能把预算错误当作完整大表能力；普通路径也未取得运行或性能验收。完整公共 cell-data patch 的其他字段合并语义、通用 row/col-data、原生 Office 行为和所有 65 组继续 **未验收**。

### 2026-12-04 Canvas 视觉、选区移动及输入光标续接

本批落盘细节与主任务的共享渲染、FormulaBar、Footer 改动汇总于 [Canvas 视觉与动画专题](#sheet-canvas-visual-animation-2026-12-04)。Sheets 子任务持有 `rendering/spreadsheet/**`、`SpreadsheetCanvas.vue` 及相应测试草稿；通用 dash/物理像素协议和两个渲染后端由主任务持有。该批没有增加 Ribbon 常驻、插件或溢出根节点；隐藏行列控制是按可视手动隐藏区间生成的 Canvas 头部上下文入口，每个可视区间一个 Ant Button，数量随模型与视口变化。

| 对照点 | 固定来源（均为 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`） | 本地实际改动 |
| --- | --- | --- |
| 常规选区、活动格及头部 | [selection/const.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/services/selection/const.ts)、[selection-control.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/services/selection/selection-control.ts) | 默认 primary.600，7% 选区和头部填色，整轴头部 30%；活动格/完整活动 merge 不填色；所有选区头部可见，唯一活动范围拥有填充柄。选区笔宽 1 CSS px，柄 6 CSS px，不随 zoom 加粗。头部字体 13px、灰色文字且居中；作者正文色保留，缺省正文和边框黑色。 |
| 点击移动 | [selection-render.service.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/services/selection/selection-render.service.ts)、上述 `selection-control.ts::_animateMove` | `selection-animation.ts` 实现 120ms 三次 ease-out；单普通左击、无修饰键、原单格/merge 且同冻结 pane 才动画。模型先进入目标，视觉插值 outline/handle；拖选、滚动、缩放、编辑、跨 pane 与 reduced-motion 停止移动动画，动画中不命中旧柄。 |
| 复制及格式刷 source | [selection-util.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/services/utils/selection-util.ts)、[format-painter.service.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/services/format-painter/format-painter.service.ts) | 二者共用 primary 实框 1.5 CSS px、10% 灰底、白色 3 CSS px 圆点 `[0,8]`，每动画帧 phase 加 0.6、超过 160 回零；按完整范围路径保留相位后在每个冻结 pane 裁剪。条件格式预览仍是独立静态 guide，不冒称其 fixed 最终动画已核实。 |
| 文本光标与选中文字 | [docs-ui/selection/text-range.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/services/selection/text-range.ts)、[engine-render/basics/range.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/engine-render/src/basics/range.ts) | 500ms 显/500ms 隐，默认 gray.1000 与 gray.0 按实际背景对比选择光标色，主题可覆盖两端色；选中文字使用 20% gray.1000。失焦、非折叠文字选择、IME、隐藏页面和 KeepAlive 停用不运行闪烁 timer；reduced-motion 为静态光标。闪烁只过滤已生成的 caret command，不反复 shape 富文本。Ant Input/TextArea 继续拥有输入和 IME 事件。 |
| 网格与作者边框的像素单位 | [engine-render/context.ts:184](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/engine-render/src/context.ts#L184)、[basics/draw.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/engine-render/src/basics/draw.ts)、[extensions/border.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/engine-render/src/components/sheets/extensions/border.ts) | 网格、普通头部边框及作者所有方向边框标记 `physicalPixelWidth:true`，由双后端消除 backing DPR，1/2/3 是物理像素；选区/复制仍是 CSS 像素。hair 使用 `[1,1]` 而非半粗实线；dotted `[2,2]`、dashed `[3,3]`，奇数 dash-dot 列表按 Canvas 规则重复后传统一分段器。作者 dash 长度随 zoom。 |
| 冻结线、手动隐藏提示及头部移动 | [freeze.render-controller.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/controllers/render-controllers/freeze.render-controller.ts)、[header-unhide.render-controller.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/controllers/render-controllers/header-unhide.render-controller.ts)、[header-move.render-controller.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/controllers/render-controllers/header-move.render-controller.ts) | 冻结线为边界前侧的 gray.300 实心 rect，厚度 `2*min(1,zoom)` CSS px，不使用像素取整，贯通头部；手动隐藏和零尺寸区间用 12/24px Ant Button/Tooltip，按完整轴授权后共用显示命令，裁剪到所属头部 pane，不合并 filtering/outline 原因。头部拖动采用 10% 黑预览与灰色 4px 目标线。 |
| 边缘自动滚动 | [engine-render/scroll-timer.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/engine-render/src/scroll-timer.ts)、[base-selection-render.service.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/services/selection/base-selection-render.service.ts)、[selection-shape-extension.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/services/selection/selection-shape-extension.ts) | `drag-scroll.ts` 使用 top/left 0、bottom15/right60 CSS px 阈值和超过阈值的距离/帧；共用选区、单轴头部、填充与公式选区拖动。冻结 origin 同一固定轴不滚动，fill/header-selection 离开冻结 pane 时按所选轴复位。原生滚动被边界钳住且没有实际位移时不续排 RAF。保持同一逻辑选区和内容历史链路。 |

校验标签默认底色改为 gray.100、缺省文字黑色，保作者/条件格式颜色；静态打印 checkbox 复用已有 `sheetCheckboxRect` 尺寸与对齐，使用作者色或 primary、勾选中间保留纸面色。编辑器交互 checkbox 仍由 Ant Checkbox 负责；本地静态打印几何为共享矩形/线段绘制，没有复刻 fixed `CheckboxShape` 的全部 Path2D 曲率，作为视觉差异保留。

`scene.ts` 先收齐各 pane 的稳定单元格命令，再追加选区、参考范围和移动覆盖层；`cellBackground` 只保留稳定前缀。点击动画、复制和格式刷 phase 都经 compose，保留同一个正文背景 owner；不在每帧重排单元格或重新 shape 字符。队列在隐藏页面、组件停用/销毁和无活动动画时停用；光标 timer 也随输入生命周期释放。以上是代码路径事实，**没有实测帧时间、长任务、内存或大样本基准，不宣称性能已优化或达标**。

草稿复用既有 `spreadsheet-merged-selection`、`spreadsheet-borders`、`spreadsheet-format-painter`、`spreadsheet-validation-cells`、`sheet-cell-rich-text-rendering`，补颜色/作者覆盖、活动 merge、冻结与多选柄、CSS/物理像素区分、120ms 插值、retained prefix、复制完整相位、隐藏大区间与冻结裁剪、滚动距离及轴限制、caret 显隐而布局不变的契约。两个既有输入浏览器文件新增 4 个声明：普通点击中间帧/立即模型/reduced-motion、复制/页面隐藏/KeepAlive 释放、边缘捕获与原生滚动边界、富文本 caret/blur/IME/reduced-motion；借助测试端 Canvas 帧观测和 Playwright Clock，不添加产品诊断 UI。所有草稿 **未运行**。

Context7 核对 Ant Button/Tooltip 与 Playwright Clock API；本地 Ant 为 1.8.3、Playwright 为 1.65.1，索引最近版本未覆盖对应 patch，前者返回 1.8.0 文档，后者回当前文档；仅按本地实际已有接口使用，并不把文档版本差异当作运行验收。此前只读解析覆盖本子任务 25 个脚本片段、1 个 Vue 模板、257 个相对引用，无解析/引用错误；后续物理像素与 retained 前缀变更再次定向收尾，实际统计以主任务最终记录为准。`git diff --check` 通过。测试、类型检查、构建、dev、浏览器、Rust/WASM、Office 往返和性能均未执行。

仍待实现/核实及统一验收：条件规则预览 fixed 的最终 guide 样式、作者双线边框交叉处的完整擦除/连接细节、冻结边界原点 1.5 倍与 hover/拖动控制、resize 实时参考线和工具提示、冻结跨区选择的全部源代码 crossing 历史组合，以及真实浏览器字体/DPR/IME、保存重开、原生 Office 与性能证据。以上不以本批代码落盘标记为完成。

<a id="sheet-canvas-visual-animation-2026-12-04"></a>

<a id="sheet-canvas-visual-animation-2026-12-04--excel-线条颜色与-canvas-动画对齐"></a>
## Excel 线条、颜色与 Canvas 动画对齐

日期：2026-12-04。响应用户“单元格高亮线条粗细、其它线条、文字颜色和 Canvas 动画不同”的反馈，按固定 Univer v1.6.0 `eaf4cfa04fabdbcfc922c692f3450459f8a29546` 核对和修改。状态：**实现落盘，未验收**；测试、类型、构建、浏览器和性能仍统一后置。

| 可观察行为 | 固定依据 | 本批修改 |
| --- | --- | --- |
| 普通选区与填充柄 | `sheets-ui/src/services/selection/const.ts:genNormalSelectionStyle`、`selection-control.ts:_updateLayoutOfSelectionControl`：primary.600，1 CSS px，7% 填充；柄 6px / 白边 1px，抵消 sheet scale | [selection.ts](../../packages/office-studio/src/rendering/spreadsheet/selection.ts)、[interaction-theme.ts](../../packages/office-studio/src/rendering/spreadsheet/interaction-theme.ts)、[scene.ts](../../packages/office-studio/src/rendering/spreadsheet/scene.ts)；选区/柄在屏幕 CSS 坐标绘制，DPR 由后端统一处理，作者边框继续按文档缩放 |
| 表头 / 网格 / 冻结线 / 正文色 | `engine-render/src/components/sheets/extensions/{row,column}-header-layout.ts`、`sheet.render-skeleton.ts`、`sheets-ui/src/controllers/render-controllers/freeze.render-controller.ts`：13px 表头，gray.900 / gray.50 / gray.200；默认网格混合 gray.200→gray.900 7%；冻结 gray.300，2px / max(1,scale) | 同一交互主题和 Canvas scene；所有选区覆盖的行列头高亮，整轴选区单列填充，保留单元格作者文字颜色，缺省正文回到黑色 |
| 高 DPI 的物理笔宽 | `engine-render/src/canvas.ts:162` 先设 DPR native transform，`context.ts:184/346` 的 `setLineWidthByPrecision` 按完整 native scale 抵消 DPR/zoom；普通选区 `_getScale` 使用 scene ancestor scale，保留 CSS px | 共享协议增加 `physicalPixelWidth`；网格/表头/作者单元格边框声明物理笔宽，选区和复制 UI 不声明。两个 driver 按各自实际 backing scale 绘制；冻结使用实心小矩形，低缩放 .2 CSS px 不被最小 1px 的 stroke quantization 放大 |
| 普通点击选区移动 | `selection-render.service.ts:_canAnimateSelection`、`selection-control.ts:_animateMove`：单控制框、单格或完整合并当前格、左击且无修饰键、同冻结 pane，120ms `1-(1-t)^3`；reduced motion 停止 | [selection-animation.ts](../../packages/office-studio/src/rendering/spreadsheet/selection-animation.ts) 与 [SpreadsheetCanvas.vue](../../packages/office-studio/src/components/spreadsheet/SpreadsheetCanvas.vue)；逻辑选区立即生效，仅插值视觉轮廓/柄；键盘、拖选、滚动、缩放不套点击缓动 |
| 复制框动画 | `selection-util.ts:createCopyPasteSelectionStyle`、`selection-control.ts:_startAntLineAnimation`、`engine-render/src/shape/dashedrect.ts`：蓝色 1.5px 实框，灰 10% 填充；白色 3px 圆头 `[0,8]` 点线，每请求帧向负相位移动 .6 CSS px，160 回绕 | 同 scene 构建蓝底框/白点层；[dashed-stroke.ts](../../packages/office-studio/src/rendering/dashed-stroke.ts) 在完整路径累计相位后裁剪，同冻结 pane 不重启相位，零长度圆头不能省略 |
| 两种绘制后端 | 上述固定 Canvas 虚线可观察契约；本地保留 WebGPU 优先 / Canvas2D 回退 | [contracts.ts](../../packages/office-studio/src/rendering/contracts.ts) 增加 `dash/dashOffset/lineCap`；[Canvas2D](../../packages/office-studio/src/rendering/canvas2d.ts) 与 [WebGPU](../../packages/office-studio/src/rendering/webgpu.ts) 共用路径分段。圆点在 GPU 生成真实三角形，不把点线降为静态长虚线；后端不各自启动定时器 |
| 公式栏与工作表标签 | `sheets-ui/src/views/formula-bar/FormulaBar.tsx`、`design/src/helper/class-utilities.ts`、`sheet-bar/sheet-bar-tabs/SheetBarItem.tsx`：gray.200 / 暗色 gray.600 分隔，actions 宽80px；标签常规 gray.900、活动 primary.700、500 字重、圆角/颜色过渡及标签作者色 | [SheetFormulaBar.vue](../../packages/office-studio/src/components/spreadsheet/SheetFormulaBar.vue)、[SheetFooter.vue](../../packages/office-studio/src/components/spreadsheet/SheetFooter.vue)，仍用 Antdv Next Input / TextArea / Button / Tooltip，样式取统一主题与 Ant token；不以改色覆盖作者文本 |

动画通过既有 requestAnimationFrame 合帧；静止且无复制/拖动/移动时不要求连续帧，visibility、KeepAlive、reduced motion、编辑和卸载需释放对应调度。单元格富文本光标按固定 Docs TextRange（Sheets 编辑复用该输入引擎）的 500ms on / 500ms off 生命周期补齐；输入法、焦点和输入重置仍需真实浏览器核验。

新增 UI/常驻 Ribbon 根为 0。用户此前反馈的导入合并单元格高亮完整性继续使用完整 merge 闭包与冻结 pane 投影；不能因本批线宽或动画改动回退为只画主格。内容命令、撤销、保存及跨单位光标与画布视觉分离。

拖选 / 填充 / 行列头拖动还对照 `engine-render/src/scroll-timer.ts:_autoScroll`：默认顶部/左侧阈值为 0、底部15px、右侧60px，速度按超界距离逐帧计算；冻结 pane 分轴限制及越界切换独立处理。普通滚轮保留即时滚动，只有明确带 duration 的程序化滚动才对应上游 cubic 语义，未给所有滚动强加缓动。

共享草稿：[虚线路径与 DPR 7 条](../../packages/office-studio/tests/rendering/dashed-stroke.contract.test.js)、[两个实际 driver 输出合同 3 条](../../packages/office-studio/tests/rendering/dashed-driver.contract.test.js)，均**未运行**。Sheets 自有 scene / 输入草稿与静态检查记录在 [SHEET-02]()。真实 WebGPU/Canvas2D、DPR 1/1.25/1.5/2、10%/100%/400% 缩放、深浅与自定义主题、合并跨冻结、复制/取消、连续快速点击/拖拽、IME/焦点、后台恢复及帧耗/内存未验收。GPU 圆点三角形与浏览器原生抗锯齿的最终效果仍需运行核对，未声称像素完全一致或性能达标。

<a id="sheet-text-to-columns-2026-12-04"></a>

<a id="sheet-text-to-columns-2026-12-04--sheet-02-文本分列"></a>
## SHEET-02 文本分列

状态：真实模型/命令及 Facade 接线在实现中，契约草稿未运行，**未验收**。不以本专题、公开方法数量或同步路径代替完整 Sheets/Pro 目标。固定参考版本为 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。

固定来源：

- [FRange.splitTextToColumns](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/facade/f-range.ts#L2462)：三个可选参数依次为 `treatMultipleDelimitersAsOne`、`delimiter`、`customDelimiter`，返回 void；同步执行 `sheet.command.split-text-to-columns`。
- [split-range-text.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/basics/split-range-text.ts)：`Tab=1/Comma=2/Semicolon=4/Space=8/Custom=16` 位掩码；自动识别统计含某分隔符的行数，平局按 Tab、Comma、Semicolon、Space，空间计数使用 trim 后文本，无命中默认 Tab。public rich body 优先并仅去掉最后的 CRLF。Custom 要求一个 UTF-16 code unit。
- [split-text-to-columns.command.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/commands/split-text-to-columns.command.ts)：单列源，输出相邻列，清除拆出单元格的正文/公式/共享公式/custom，保留目标样式，统一 undo/redo；容量不足时有插列 mutation。
- [simple-command-handlers.spec.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/commands/__tests__/simple-command-handlers.spec.ts#L656)：含 B 列源、越界扩列、值 mutation 和历史顺序的固定样例。

本地实现位于 [sheet-text-to-columns.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-text-to-columns.ts) 与 [sheet-text-to-columns-commands.ts](../../packages/office-studio/src/api/sheet-text-to-columns-commands.ts)。该组新增 Ribbon 常驻、插件、溢出和上下文根入口均为 0；本次跟踪的是固定 Facade API 和命令，不将 Microsoft 365 专有 Data 向导加入 fixed OSS 根节点计数。完整 UI 入口仍以顶部清单和后续真实工作台链路为准。

`planSheetTextToColumns` 独立于 Vue/Pinia/DOM，按 canonical 稀疏存储收集源文本，不为整列的空白行分配稠密矩阵。组合分隔符先转 UTF-16 字符类转义，正确处理 `]`、反斜线、换行等自定义字符；连续分隔符合并仅在显式开启时执行，不额外引入 CSV 引号解析或分隔字段类型猜测。结果保留字符串及中间空字段，未知分隔符位、非法布尔参数、多列源和超出 Excel 列上限在写入前拒绝。

规划先授权完整源范围，再授权实际输出矩形及将被覆盖的 spill anchor 相关 footprint。输出矩形包含选定起始行到最后实际文本行，不把最后行的相对索引当作绝对行号。任何目标 merge 均拒绝；部分 spill 子格通过统一内容编辑检查拒绝。`applySheetTextToColumns` 在单一候选中准备全部输出与 padding 清空后写入，保留各目标格样式、无关来源以及未拆分源单元格的完整 author model。真正拆分的格清除 rich body、richText、公式、共享公式 ID、custom、公式/原生缓存和过期 table value 来源；同范围其他输出只清对应内容，最后实际文本行之后保持不变。

命令的 DTO parser 在任何观察者签名遍历前使用 own descriptor 验证已知参数和范围，不调用 getter，拒绝对象/函数冒充数值或嵌套范围类型。命令共用 owner/history/revision/current-user 查询守卫，提交前复查完整目标读写权限与输入签名，统一 `commitWorkbook` 完成撤销重做、dirty 与持久状态；STOP 数据验证使整个候选失败。内容事件使用发布后的 workbook/revision/history 身份检查，观察者切换目标后不继续投递陈旧事件。No-op 和无文本源没有额外内容历史。

已知固定源码边界及本地实现差异：

| 固定代码可观察问题 | 本地选择 | 验收边界 |
| --- | --- | --- |
| `maxLength` 是数组长度，但目标 `endColumn = startColumn + maxLength` 多写一列 | 精确写到 `startColumn+width-1`，不改多余相邻格 | 模型草稿覆盖，尚无浏览器/Office 样本证据 |
| `lastRow` 是相对源起点索引，命令直接用作绝对目标行 | 使用实际最大文本行号，非零起始行正常输出 | 同上 |
| 未拆分源格的保留条件使用 `j===0` | 对任意源列的第一段，只有一段时保留完整源 cell | 同上；这是本地数据保留契约，未宣称已验证 Office 全部输入类型 |
| capacity 插入从旧 `maxColumn-1` 开始，可能搬动已有末列 | 只增大容量至实际输出末列，保持原列索引、宽度、引用和资源位置 | 输出区域会覆盖邻格，这是固定 API 的真实写入行为；没有借容量增长做无关轴移动 |
| 非文本源得到 undefined，固定矩形赋值可能清掉数值/布尔源格 | 未拆分/非文本源格保留，右侧既有输出 padding 按实际目标清空 | 明确差异，需 Office 样本统一核实 |

当前同步实现有 250,000 个输出/实际写入格和 64 MiB 文本输入预算；split 使用 `limit` 在超列数或超预算前停止收集结果，不先分配百万字段数组。整列但稀疏小结果可沿同一路径执行。**更大真实结果的 Worker/Rust/WASM 分派尚未接入，是开发缺口，预算拒绝不能作为完整大表交付。** 该批没有性能测量，不能声称已优化、已零拷贝或已达标；读取/候选克隆仍使用现有 JavaScript 模型。

[契约草稿](../../packages/office-studio/tests/sheet-text-to-columns.contract.test.js) 新增 11 个声明：固定 mask/按行计数和平局顺序、多个/自定义分隔符与连续合并、富文本正文来源、非零坐标和精确宽度、来源失效与目标样式、保留单段/数值源、稀疏整列读写范围、merge/ACL/spill 原子失败、取消/超列数/巨大字段数限制、getter 零调用、Facade/命令/撤销重做/重开/no-op/BeforeCommandExecute 取消/STOP 验证。它们是待执行草稿，没有以声明数推导覆盖率。

静态收尾：3 个新脚本解析及 17 个相对引用检查通过，11 个测试声明可解析；测试、类型检查、构建、dev、浏览器、Rust/WASM、Office 往返与基准均未执行。主任务持有 Facade/Enum/index 和 OfficeStudio 命令注册及 observer preflight；完整 UI、超同步预算计算链路、全部样本与运行验收仍需继续推进。


<a id="sheet-text-to-columns-onlyoffice-2026-12-04"></a>
### ONLYOFFICE 高级分列及 Worker 边界

2026-12-04 续接，**已实现未验收**，本批运行验证次数为 0。基线 `3ab0de1` 已含 OfficeStudio 注册、公开 enum/Facade、Data 入口、Rust/Worker 与覆写确认。本批补高级数字选项、冒号、单字段改写及复制/所有权纠错；继续使用既有 Univer 契约记录，不开展新一轮 Univer 扫描。

ONLYOFFICE 来源 `web-apps@f79972a400c3a696490094961772d1f86fac1b82`：`apps/spreadsheeteditor/main/app/controller/DataTab.js::onTextToColumn`（203 行附近）从 `asc_TextImport` 进入 `Common.Views.OpenDialog` 的 Columns 模式，再提交 `asc_TextToColumns(settings.textOptions)`。`apps/common/main/lib/view/OpenDialog.js` 的 298–340、465 行后定义分隔符和数字选项；`apps/spreadsheeteditor/main/app/view/AdvancedSeparatorDialog.js` 提供小数及分组符。源文件使用 AGPLv3 及附带条款。本分列批次以其行为为依据，未直接复制 Backbone/Common.UI 或 SDK 代码；使用现有命令、模型和 Ant 控件实现。

| 类别 | 入口及数量 | 生产映射 |
| --- | --- | --- |
| 常驻 | Data 数据组 1 个根入口，文本分列 | `sheet.operation.open-text-to-columns` 打开 Ant 对话框；提交共用命令与覆盖确认 |
| 扩展、溢出、上下文 | 本功能新增扩展根 0、溢出根 0、上下文根 0 | 同一 Ribbon schema 可配置显示和排序 |
| 分隔选项 | 分隔符 6 种：Tab/分号/逗号/空格/冒号/自定义；限定符 3 种：双引号/单引号/无 | 自定义为单个 UTF-16 单元；支持合并连续分隔符及无分隔符清理 |
| 数字选项 | 数字识别、小数分隔符、分组分隔符 | UI 默认启用数字识别；公开 API 默认保留 literal 文本行为 |
| API、命令 | 既有 `FRange.splitTextToColumns` 与 `splitTextToColumnsAsync`，共用权限、候选及提交 | enum 保持 `1/2/4/8/16`；冒号使用独立 `colonDelimiter`，不改变固定公开 enum |

UI [SheetTextToColumnsDialog.vue](../../packages/office-studio/src/components/spreadsheet/SheetTextToColumnsDialog.vue) 使用 Ant Modal/Form/FormItem/Checkbox/Input/Select/Progress/Alert；Table 仅用于最大 20 行、12 列、每格 4096 字符的预览，不替代 Canvas 编辑器。错误保留在对话框内；运行中仍可取消，IME 组合中暂时禁止取消。[use-sheet-text-to-columns.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-text-to-columns.ts)管理 owner、版本、权限、覆盖确认和关闭后的焦点恢复。

[领域服务](../../packages/office-studio/src/features/sheet-workbench/sheet-text-to-columns.ts)允许输出文本或带格式的数字；引号去除、单字段数字转换也能改写源格。数字识别复用 [number-input.ts](../../packages/office-studio/src/features/sheet-workbench/number-format-engine/number-input.ts)，显式指定的分组符严格匹配，空值禁用分组，空格/NBSP 按输入选项处理；未提供选项时保持原有地区行为。潜在公式文本和可能丢精度的长数字仍为文本。作者已有数字格式保留，仅无格式或 General 时接纳识别出的百分比、日期等格式；literal API 默认不转换。

[异步服务](../../packages/office-studio/src/features/sheet-workbench/sheet-text-to-columns-async.ts)在组装阶段按 4096 单元让出；大范围分隔解析交给 `office-compute::text_to_columns`。Rust 按 16384 单元 step，控制输入上限 64M UTF-16 单元和输出 16M 字段，配合任务预算、取消和过期拒绝。**数字识别仍调用同一个 TS 数字解析器，在结果组装时分块执行；不能宣称数字识别已迁入 WASM或存在实测加速。**

控制 DTO 使用协议 2；bulk 采用 `Uint32Array` 携带 UTF-16 与偏移。Rust 接收输入复制，stepper 消耗所有权，输出有效区间复制为独立 buffer 后由 Worker transfer。取消、异常及释放均处理 owner。分列真实复制计数为输入 `Number(textUnits>0)+1`、输出 `Number(textBytes>0)+2`；transfer 仍是 2 入/3 出，包含独立空 buffer。reader 拒绝 alias/subview/detached 输出，不能把 transfer 或 serde 描述为整条链路零拷贝。

草稿：[模型/Facade](../../packages/office-studio/tests/sheet-text-to-columns.contract.test.js)、[宿主/生命周期](../../packages/office-studio/tests/sheet-text-to-columns-host.contract.test.js)、[Worker/复制](../../packages/office-studio/tests/text-to-columns-compute.contract.test.js)、[真实 Data 工作台](../../tests/browser/sheet-data-toolbar.spec.ts)，以及 Rust `text_to_columns.rs` / `text_to_columns_wasm.rs`。覆盖数字、引号、严格分组、长数字、作者格式、API literal、覆盖确认、权限、撤销重开、owner 失效和大任务取消。**均未运行**；当前仅允许语法、引用、diff 只读检查和 Rust 源码格式化，构建、WASM、浏览器、Office 往返与基准后置。

补充纠错：分列输出的数字格式通过 `setSheetCellStyleProperties(..., { numberFormat })` 写入作者样式，使用候选 workbook 的有效样式上下文；不再把仅供视图使用的 `rawNumberFormat` 写进单元格当作持久化实现。只有有效格式为 General 时应用识别格式，保留已有作者格式。异步分列与去重共享 [deadline.ts](../../packages/office-studio/src/compute/deadline.ts)，覆盖准备、Worker、解码和提交，保持未验收。

<a id="sheet-axis-onlyoffice-2026-12-04"></a>
### ONLYOFFICE 冻结拖拽和行列尺寸反馈

2026-12-04 续接。状态：**已实现未验收**。上游入口为 `web-apps@f79972a400c3a696490094961772d1f86fac1b82` 的 `apps/spreadsheeteditor/main/app/controller/ViewTab.js:178`。指针链定点依据为 `onlyoffice-web-comp@99dbe255893b82fba46b82b337c571eb7d41f668` 内 `public/packages/onlyoffice/9.4.0-develop/sdkjs/cell/sdk-all.js`（9.4.0 build129）：`moveFrozenAnchorHandle/Done` → `gfj/hfj`（10483行附近）→ `nYj/elj`；`rdj` 在标题区命中冻结柄，`nYj` 绘制预览，`elj` 保留未拖动轴并调用 `qHb`，后者创建历史并重设滚动起点（10775–10778行附近）。`fpa/gpa` 位于10853–10856行附近。embedded SDK 只作行为依据，本批没有直接复制其代码；来源许可证和复用边界遵循[源码方案](../ONLYOFFICE_REFERENCE_AND_PERFORMANCE.md)。

入口增量：Ribbon 常驻/插件/独立溢出根均 **0**；Canvas 标题区 **2 个冻结拖柄**及行/列两类按可见轴重复的尺寸边界。不能把动态边界数当成功能数量。只在可编辑、非输入/IME/格式刷、普通表格画布和当前权限下启动；全部属于 Canvas 命中/绘制内核，无新增原生表单控件。

生产链：[axis-interaction.ts](../../packages/office-studio/src/rendering/spreadsheet/axis-interaction.ts) → [SpreadsheetCanvas.vue](../../packages/office-studio/src/components/spreadsheet/SpreadsheetCanvas.vue) → 共用 `sheet.command.delta-row-height/delta-column-width` 或 `sheet.command.set-frozen` → [尺寸命令](../../packages/office-studio/src/api/sheet-axis-dimension-commands.ts)/[冻结命令](../../packages/office-studio/src/api/sheet-freeze-commands.ts) → 原模型、内容历史、Facade/save。Standalone 使用相同尺寸服务和冻结 split 校验，再通过已有 history 发布。没有引入第二套撤销栈。

确认并修正：原 Canvas 未引用 preview/guide，现启用并关闭重复底层冻结线；resize 预览/提交共用分数像素值，未移动点击不再把自动行高改成手动；鼠标取消、捕获丢失、Escape、视口/文档/历史/用户/输入变化均清手势。拖动记录初始 owner 和选区，命令及提交边界复验，保留选中整行/列的批量调整规则。所有辅助色来自主题 token。冻结命中限制在标题，滚动后使用绝对模型边界，保留另一轴和已导入的非零 API 起点；仅在真实模型变更后重置相应滚动轴。

未运行草稿：[7个纯逻辑合同](../../packages/office-studio/tests/sheet-axis-interaction.contract.test.js)、[尺寸/冻结事务合同](../../packages/office-studio/tests/sheet-axis-dimensions.contract.test.js)新增1例、[实际工作台浏览器](../../packages/office-studio/tests/sheet-axis-dimensions.browser.test.js)新增5例，包含深色/grid、分数尺寸、静止点击、取消/版本失效、多轴冻结、一次历史及保存重开。模型保存重开草稿不等同真实 XLSX 往返。

未核实项：SDK `fpa/gpa` 的活动格相关半格偏置，本地当前采用最近可见边界；超大冻结范围、RTL、隐藏/合并/outline组合及真实 WebGPU/Canvas2D 像素、焦点/IME和性能。不能据本批声称全部轴行为或 ONLYOFFICE 视觉已等价。
