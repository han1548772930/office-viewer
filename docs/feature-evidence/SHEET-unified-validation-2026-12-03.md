# Sheets 统一验证续接记录（2026-12-03）

固定参考仍为 Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。本记录续接既有入口清点及实现，不重新计算按钮总数，不改变 Sheets、Docs 或 Pro 的完整交付范围。

## 已执行的定向验证

前一轮 Sheets 持有的单元与契约结果按文件去重为 **64 个文件、1935 个用例全部通过、失败 0、跳过 0**。以下续批新增及重跑结果逐项列出，尚未与这项历史统计重新去重相加。原始结果来自本次统一验证目录中的 Sheets / Charts 定向 JSON，未用较晚结束但较早加载旧代码的全量报告覆盖后续回归。

合并过程可用 [merge-sheets-evidence.mjs](../../test-results/unified-validation-2026-12-03/merge-sheets-evidence.mjs) 重现；[去重明细](../../test-results/unified-validation-2026-12-03/sheets-current-file-results-final.json) 每个文件记录实际来源。主任务接手的 `sheet-drawing-commands` 旧失败从该统计中排除，其实际回归由主任务单独汇报。

下表是该统计及浏览器证据的重点子集，彼此可能重叠，不能相加当作新的总数：

| 场景 | 实际结果 | 本次结果来源 |
| --- | --- | --- |
| 159 个 SmartArt 正式目录布局及身份/缓存/标签保真 | 160/160 通过 | [第十轮 Sheets 回归](../../test-results/unified-validation-2026-12-03/sheets-tenth-recheck.json) |
| 剪贴板 UI、异步文件拒绝、保留输入/导航/用户、实际 Worker/WASM | 66/66 通过 | [剪贴板 UI 最终回归](../../test-results/unified-validation-2026-12-03/sheets-clipboard-ui-final.json) |
| Canvas 切表、切片器/时间线释放与重载、旧 owner 拒绝 | 102/102 通过 | [Canvas 生命周期回归](../../test-results/unified-validation-2026-12-03/sheets-canvas-lifecycle-recheck.json) |
| 超链接命令、快速数据验证、整表保护冷加载后独立复跑 | 18/18 通过，无跳过 | [冷加载回归](../../test-results/unified-validation-2026-12-03/sheets-cold-load-recheck.json) |
| 数据验证弹层、来源/目标权限撤销与恢复、历史和焦点 lease | 31/31 通过 | [权限宿主回归](../../test-results/unified-validation-2026-12-03/sheets-validation-host-recheck.json) |
| 格式刷 5 个切表、3 个主题、8 个列表颜色编辑/历史/重开场景 | 定向 16/16 通过；其余 91 项本次未选中 | [组件定向回归](../../test-results/unified-validation-2026-12-03/sheets-painter-panels-recheck.json) |
| 正式工作台切产品/切表与隔离历史、恢复视口及 Canvas、工作表名称/隐藏 | 3/3 通过 | [正式工作台日志](../../test-results/unified-validation-2026-12-03/sheets-navigation-browser.log) |

正式工作台回归复用原 `office-workbench.spec.ts`，使用隔离端口 4194。日志显示 `3 passed`；PowerShell 对 webServer stderr 的包装命令返回 1，不能将该外层状态写为退出 0。其余上述 Vitest 定向命令的进程实际退出 0。

## 本次浏览器与提交回执收尾

| 场景 | 实际结果与选中范围 | 原始结果 |
| --- | --- | --- |
| 实际剪贴板浏览器入口 | 该文件完整 27/27 通过；同报告另外两个文件当时有失败，后续单独收尾 | [number/range/clipboard 初轮](../../test-results/unified-validation-2026-12-03/sheets-number-range-clipboard-recheck.json) |
| 数字格式、合并/保护等范围入口 | 两文件完整 69 项中先为 66 通过、3 失败；随后数字格式两项定向通过，最终 standalone 保护删除一项定向通过；69 个场景已有 66+2+1 个跨批通过证据 | [完整 69 项](../../test-results/unified-validation-2026-12-03/sheets-number-range-final.json)、[owner 定向结果](../../test-results/unified-validation-2026-12-03/sheets-number-range-owner-final.json)、[standalone 最后单项](../../test-results/unified-validation-2026-12-03/sheets-standalone-protection-dto-final.json) |
| 数据验证输入候选与 owner | 6 项定向通过，47 项未选中 | [validation-cell 定向](../../test-results/unified-validation-2026-12-03/sheets-validation-cell-recheck.json) |
| 打印保存后的 preview、后续编辑及撤销权限 | controller 完整 9/9、正式打印浏览器完整 6/6 通过 | [controller](../../test-results/unified-validation-2026-12-03/sheets-print-save-contract-final.json)、[正式打印](../../test-results/unified-validation-2026-12-03/sheets-print-final.json) |
| 大纲正式入口与切表旧弹窗 | 完整 7 项首轮 6 通过、1 失败；更新实际切表关闭契约后，该项定向 1/1 通过，七个场景有独立通过证据 | [完整大纲](../../test-results/unified-validation-2026-12-03/sheets-outline-final.json)、[切表定向](../../test-results/unified-validation-2026-12-03/sheets-outline-owner-final.json) |
| 正式快速数据验证 | 该组完整 6/6 通过；同报告另有打印/大纲旧失败，后续分别复验 | [正式入口批次](../../test-results/unified-validation-2026-12-03/sheets-formal-remainder.json) |
| 透视表/图面板 Boolean active 默认值 | 3 项与后续 3 项分别定向通过，不将未选中项计为通过 | [active](../../test-results/unified-validation-2026-12-03/sheets-pivot-active-recheck.json)、[inactive](../../test-results/unified-validation-2026-12-03/sheets-pivot-inactive-final.json) |
| 透视值显示与字段筛选 | 完整 206 项先为 155 通过、51 失败；49 个旧延迟 gate 失败在实际生产 owner/command 边界定向 49/49 通过，157 未选中；另外重复 normal 与 Excel day 60 两项定向 2/2 通过，204 未选中 | [完整报告](../../test-results/unified-validation-2026-12-03/sheets-pivot-show-as-field-filter-full.json)、[49 项回归](../../test-results/unified-validation-2026-12-03/sheets-pivot-gate-failures-final.json)、[no-op/day 60](../../test-results/unified-validation-2026-12-03/sheets-pivot-noop-day60-final.json) |
| 透视 host、字段筛选 controller 与严格提交回执 | 原 host/controller 共 98 项通过；新回执首轮 3 通过、5 为测试上下文错误，修正后新文件完整 8/8 通过 | [98 项及首轮回执](../../test-results/unified-validation-2026-12-03/sheets-pivot-owner-receipt-final.json)、[新回执 8/8](../../test-results/unified-validation-2026-12-03/sheets-pivot-receipt-recheck.json) |
| 工作表保护 JSON 删除、来源保留与 standalone 父历史 | 新 DTO 4 项与原保护 11 项完整 15/15 通过；实际 standalone 创建/删除/undo/redo/Canvas 焦点单项 1/1 通过，该文件另外 29 项本次未选中 | [保护 DTO/host](../../test-results/unified-validation-2026-12-03/sheets-protection-dto-recheck.json)、[实际 standalone 浏览器](../../test-results/unified-validation-2026-12-03/sheets-standalone-protection-dto-final.json) |

透视完整 206 个场景目前都已有上述不同批次的真实通过证据，**不是同一次完整 206 项全绿报告**。49 项回归的 JSON 为 `success: true`、两文件均 `passed`，日志为 `49 passed`；PowerShell 外层返回 1，未将外层状态虚报为退出 0。

## 修复及接口边界

- [sheet-smart-art-catalog.ts](../../packages/office-studio/src/features/sheet-shapes/sheet-smart-art-catalog.ts) 将同名形状与文本呈现节点的 role 纳入新对象稳定身份，保留既有可匹配对象 ID；未改变公共命令与模型协议。
- [use-sheet-clipboard.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-clipboard.ts) 在文件粘贴分支等待异步结果，使错误进入已有 UI 反馈；不削弱底层 stale 拒绝。测试接入显式共享计算客户端及正式公式重算 Worker。
- [use-slicer-canvas-data.ts](../../packages/office-studio/src/features/slicer/use-slicer-canvas-data.ts) 在模型和视图切表的过渡期返回空候选，无控件时不捕获严格面板 owner；命令层 stale guard 继续有效。实际工作台切换回归已通过。
- [sheet-validation-cell-host.contract.test.js](../../packages/office-studio/tests/sheet-validation-cell-host.contract.test.js) 使用 peer 的真实保护命令生成含 `permissionId` 的有效规则，再通过接收端现有历史/模型发布边界更新宿主。来源撤销/恢复沿当前弹层更新候选；目标撤销永久终止旧 owner，不暴露旧候选及保存选中值，不新增本地历史。
- 上述权限夹具只验证宿主到达模型后的缓存/权限边界，**不替代真实服务权限投影与双客户端测试**。生产创建者校验、唯一公式读取及候选身份契约未改。
- [sheet-format-painter.browser.test.js](../../packages/office-studio/tests/sheet-format-painter.browser.test.js) 通过实际 `studio.toggleDarkMode` 切换拥有 Studio 的工作台主题，standalone 同步外层 ConfigProvider。颜色、焦点及内容历史期望保持原验收要求。
- [CustomNumberFormatPanel.vue](../../packages/office-studio/src/components/spreadsheet/CustomNumberFormatPanel.vue) 在真实父异步回调内接收提交结果，以 applying/generation/selection 生命周期拒绝重复或过期回执；[ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 将数字格式 selection key 的缺省 `rangeType` 归一为 0，避免非语义变化提前作废已提交结果。
- [use-sheet-print.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-print.ts) 在来源 watcher 中先检查当前 preview 的完整 owner 契约，使保存产生的排队通知保留刚打开的有效 preview；后续真正编辑或权限撤销仍关闭旧 preview。controller 与正式打印回归均通过。
- [pivot-panel-browser-gates.js](../../packages/office-studio/tests/fixtures/pivot-panel-browser-gates.js) 延迟实际 mounted panel owner 的成员读取或 Studio 的实际命令入口，释放后继续原实现及 stale guard；不再延迟已退出生产路径的 Facade 方法。
- [pivot-table-panel-host.ts](../../packages/office-studio/src/features/pivot/services/pivot-table-panel-host.ts) 的 `execute` 返回是否接受提交，合法 no-op 返回 true，由 `changed()` 单独报告实际内容变化。Studio 回执同时匹配本次 Before 参数引用、命令 ID、工作簿及去除 signal 后的完整 DTO，并校验 current/uiCurrent；取消返回 false，失效拒绝。Standalone 同语义。面板/筛选传入自己的会话判断，no-op 不发内容变化。
- [excelViewAdapter.ts](../../packages/office-studio/src/services/excelViewAdapter.ts) 的 `ExcelSheetView.worksheetProtection` 增加可序列化删除协议：null 显式移除，undefined 保留原来源。完整模型投影中的无保护状态输出 null，领域模型仍归一为 undefined；只读权限/大纲/条件格式/剪贴板载体接受这项 DTO 状态，UI 入参和 font view→domain 边界归一为 undefined。真实 JSON 父回写、未提供字段保真、撤销/重做合同通过。
- [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 的 Studio 作者模型读取已接主任务的 `takePreparedWorkbookView`；只命中同一 raw 作者模型、私有 UI owner、unit/revision/region，candidate/plan 保持原转换。[use-sheet-format-painter.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-format-painter.ts) 先拒绝外部 unitId 再读取 revision，并使用注入的 Studio view reader。共享 publication/painter 契约由主任务记录。

本次 DTO 类型适配后，`pnpm exec vue-tsc -p packages/office-studio/tsconfig.json --noEmit` 实际退出 0，日志见 [source 类型回归](../../test-results/unified-validation-2026-12-03/sheets-protection-dto-types-recheck.log)。这不替代 tests tsconfig、完整前端构建、Rust/WASM 或 Office 验收。

本次收尾静态检查覆盖 13 个 TS/JS 文件及 114 个相对引用，失败 0；这两份 Sheets 文档的 102 个本地链接均存在，持有修改的 `git diff --check` 通过。以上仅为语法/引用/链接/diff 证据，不追加为行为验收计数。

## 尚在处理及未完成验收

standalone 工作表保护删除曾在 [删除定向报告](../../test-results/unified-validation-2026-12-03/sheets-standalone-protection-final.json) 失败；修正 JSON DTO 恢复旧规则后，[最终实际浏览器](../../test-results/unified-validation-2026-12-03/sheets-standalone-protection-dto-final.json) 单项通过、进程退出 0，覆盖创建后 cells 保真、一次父历史、undo/redo、右键移除后的第二父历史及 Canvas 焦点。该局部通过不代替真实服务权限和 Office 保护样本验收。

100001 个目标单元格的 Studio 格式刷正式独立回归此前在完整快照轮询中出现浏览器执行上下文销毁，[保留原失败报告](../../test-results/unified-validation-2026-12-03/sheets-large-painter-studio-recheck.json)。后续诊断使用同样目标规模、100010 个实际单元格，确认末格填充、mode off、undo 1/emits 1；[after-store 无 CPU 采样结果](../../test-results/unified-validation-2026-12-03/large-painter-diagnostic-studio-after-store.json) 记录 Windows 10.0.26300 / Ryzen 7 9800X3D / 33,878,798,336 bytes RAM / Edge 158.0.4370.45 / Canvas2D / 1800×900，动作 21,560 ms、末状态 heap 1,403,100,991 bytes、最长主线程任务 17,421 ms、最大帧间隔 17,439.2 ms。计算总计 2,627.4 ms，其中 Worker/WASM 1,473.3 ms；WASM 边界入站 2 次/400,008 bytes、出站 98 次/2,800,028 bytes，Worker 入站 12 次/7,402 bytes、出站 7 次/4,107,694 bytes。未把这些复制或 transferable 记作完整零拷贝。

这些结果仍未达到性能验收。后续行高失效、raw JSON clone、分片预备 view/cache 改动已经落盘，由主任务在重浏览器批次空闲后复测；不得将上面旧诊断值写为最新改动的结果。完整 undo/redo/重开、standalone 大范围、主线程与内存指标要求均保持不变。

本记录的局部通过不提升完整功能组为已验收。全项目类型、构建、Rust/WASM 浏览器绑定、完整浏览器入口、真实 Office 文件往返、打印/视觉和大样本性能仍由主任务与 Docs 子任务统一推进；未经对应真实样本或浏览器验证的条目保持“未验收”。尚无本续批同一数据集的完整端到端性能前后对照，不声称已优化或达标。

## 作者模型输入及 Slicer 回执续批

正式 [App.vue](../../examples/workbench/src/App.vue) 直接传入 `editor.state.workbook` 的 `studio-workbook-model`，父层不再同步建立投影视图。[workspace-unit-key.ts](../../examples/workbench/src/workspace-unit-key.ts) 按 raw history owner 建立工作台身份：内容快照变化保留实例，同 ID 重开并更换历史 owner 时重建实例。[workbook-workbench-view-source.ts](../../packages/office-studio/src/services/workbook-workbench-view-source.ts) 持有 raw 作者、Studio、unit、history owner、revision 和 region，由私有 owner 消费 prepared publication；同内容 revision 的视图状态变化保留 cells 身份，内容变化才消费新预备视图。Legacy / standalone DTO 路径保留。

切片器设置、缓存选项、连接和时间线写入在提交前保留完整 snapshot/source 校验，提交 callback 只判断面板 UI 会话；日期 bounds 读取的前后 current 校验保留。[pivot-table-panel-host.ts](../../packages/office-studio/src/features/pivot/services/pivot-table-panel-host.ts) 的 Slicer 回执除原 Before 参数引用及完整 DTO 外，还要求本次 `BeforeSlicerChange` 精确匹配 command、unit、hostSheet、slicer ID，且未取消。历史 owner 更换永久使旧会话失效。成功发布后的 `markSaved` 只有真实 savedRevision、modified 从 true 变 false、其他 root 字段身份保留时才延续会话；伪 dirty alias、嵌套复制或新历史 owner 均拒绝。

[slicer-panel-commands.ts](../../packages/office-studio/src/features/slicer/slicer-panel-commands.ts) 明确区分内容变化返回值与 acceptance：legacy add / items / timeline-range / clear / remove 命令通过域准入后允许 false no-op，其余命令的 false 为拒绝。合法 no-op 被接受，但 `changed()` 为 false，既不预备新快照也不写历史。新增 [Slicer 回执合同](../../packages/office-studio/tests/slicer-panel-receipt.contract.test.js) 19 项覆盖准入、错误类型、缺失或异域回执、取消、source/history/user/host/UI 失效、保存和 undo/redo。

[边框合同](../../packages/office-studio/tests/sheet-border-format.contract.test.js) 两处漏 await 的 `withStudio()` 已修，原全量报告的 unhandled error 因此转为可追踪的正式断言。固定版 [Univer FWorkbook](../../../univer/packages/sheets/src/facade/f-workbook.ts) 的 `undo()` / `redo()` 先 `focusUnit(this.id)` 再执行历史命令；本项目生产逻辑符合这一公开契约，测试修正为聚焦指定工作簿，并保留两个工作簿的内容及历史隔离检查，未修改生产历史实现。

续批按文件收取的完整结果如下；每个文件无未选中项，混合来源报告自身的失败不被抹除：

| 文件 | 通过 | 本次有效来源 |
| --- | ---: | --- |
| pivot-table-panel-receipt.contract.test.js | 8 | [Slicer 第三批](../../test-results/unified-validation-2026-12-03/sheets-slicer-receipts-third.json) |
| pivot-table-panel-host.contract.test.js | 11 | 同上 |
| slicer-connections-panel.contract.test.js | 35 | 同上 |
| slicer-settings-ui.contract.test.js | 64 | 同上 |
| slicer-timeline.contract.test.js | 12 | 同上 |
| timeline-settings-ui.contract.test.js | 97 | 同上 |
| timeline-filter.contract.test.js | 193 | 同上 |
| slicer-standalone-panel-host.contract.test.js | 14 | 同上 |
| slicer-panel-receipt.contract.test.js | 19 | [回执及边框最终批](../../test-results/unified-validation-2026-12-03/sheets-slicer-border-final.json) |
| sheet-border-format.contract.test.js | 38 | 同上 |
| sheet-font-properties.contract.test.js | 31 | [字体所在混合批](../../test-results/unified-validation-2026-12-03/sheets-slicer-font-current-first.json) |
| workbook-view-publication.contract.test.js | 8 | [作者输入合同](../../test-results/unified-validation-2026-12-03/sheets-author-input-contracts-first.json) |
| workbook-workbench-view-source.contract.test.js | 6 | 同上 |

原八个 Slicer / Pivot 文件为 **434 项**；加最终新回执为 **九文件 453 项**，再加边框为 **491 项**，再加字体 31 与作者输入 14 为 **13 文件 536 项**。这只是本续批按文件合并，失败 0、未选中 0，见 [逐文件结果](../../test-results/unified-validation-2026-12-03/sheets-author-slicer-current-file-results.json)；**不与前述旧 1935 相加**，也不声称所有混合来源批次整体通过。Slicer 第三批自身为 449/450，其唯一新回执 dirty 期望错误已由最终完整 19/19 替代；字体所在首批的其他 Slicer 旧失败同样保留在原报告中。

正式 App 浏览器 [第二轮 JSON](../../test-results/unified-validation-2026-12-03/sheets-author-app-browser-second.json) 与 [日志](../../test-results/unified-validation-2026-12-03/sheets-author-app-browser-second.log) 为 **7/7 通过、errors 为空、flaky 0、skipped 0**，覆盖作者 prop 输入、预备提交保留实例与 cells 身份、同 ID 重开、切产品/切表历史、视口、真实 XLSX 保存及失败导入。fixture 在 D7 验证身份后先返回 A1 再提交，undo / redo 均检查公式状态。PowerShell 外层退出 **1**，没有将其写成退出 0。

普通格式刷 [最终 JSON](../../test-results/unified-validation-2026-12-03/sheets-author-painter-browser-final.json) 与 [日志](../../test-results/unified-validation-2026-12-03/sheets-author-painter-browser-final.log) 为 **选中 3/3 通过、进程退出 0**：单击格式刷的内容/历史/undo/redo/重开、standalone 原位模型更新后的编辑及一次 echo、standalone 格式刷一次 change emission。文件共有 108 项，其中 **105 项本批未选中**，两个 100001 格大范围案例未计入此通过结果，完整性能验收另行记录。

作者 / Slicer 最终静态复查覆盖 **20 文件、350 个相对引用，失败 0**，包含 Vue SFC parse/compile、TS/JS transpile 与引用存在性；本记录和 Sheets readiness 的 **119 个本地链接均存在**。这只是静态证据，不增加行为验收计数。

## 作者 prop 路径的原 100001 格复测

原正式用例和 100001 个目标单元格、120 秒轮询 / 180 秒用例时限及全部断言均保留，两个案例分别执行：

| 宿主 | 实际结果 | 原始报告 |
| --- | --- | --- |
| Studio | 选中 0/1 通过、进程退出 1；27,896.6 ms 在完整 snapshot 轮询处报 `Execution context was destroyed` | [Studio 正式 JSON](../../test-results/unified-validation-2026-12-03/sheets-author-large-painter-studio-formal.json)、[日志](../../test-results/unified-validation-2026-12-03/sheets-author-large-painter-studio-formal.log) |
| standalone | 选中 0/1 通过、进程退出 1；183,969.1 ms 达到原 180,000 ms 用例超时 | [standalone 正式 JSON](../../test-results/unified-validation-2026-12-03/sheets-author-large-painter-standalone-formal.json)、[日志](../../test-results/unified-validation-2026-12-03/sheets-author-large-painter-standalone-formal.log) |

每份正式报告的另 107 项均本批未选中，没有将普通格式刷通过记成这两个大范围案例通过。

随后复用原无 CPU 采样诊断脚本，仍是 100001 个目标 / 100010 个实际单元格、Windows 10.0.26300 / Ryzen 7 9800X3D / 33,878,798,336 bytes RAM / Edge 158.0.4370.45 / Canvas2D / 1800×900。Studio [作者输入诊断](../../test-results/unified-validation-2026-12-03/large-painter-diagnostic-studio-author-input.json) 实际退出 0、无 crash/pageerror，末格填充 `#abcdef`、mode off、undo 1 / emits 1，通知为空。原同数据诊断与本次实测值分别保留：

| 指标 | 原 after-store 无采样诊断 | 作者 prop 输入诊断 |
| --- | ---: | ---: |
| 动作耗时 | 21,560 ms | 18,227 ms |
| 最长主线程任务 | 17,421 ms | 7,024 ms |
| 最大帧间隔 | 17,439.2 ms | 7,042.2 ms |
| 末态 JS heap | 1,403,100,991 bytes | 1,534,764,446 bytes |
| Worker/WASM 计算 | 1,473.3 ms | 1,347.3 ms |
| 计算含排队总计 | 2,627.4 ms | 2,539.4 ms |

本次主线程长任务合计 9,409 ms；WASM 边界入站 2 次 / 400,008 bytes、出站 98 次 / 2,800,028 bytes，Worker 入站 12 次 / 7,402 bytes、出站 7 次 / 4,107,694 bytes，prepared input copies 为 0。上述局部缓冲区复用不表示端到端零拷贝。

standalone 的原诊断第二次页面状态读取悬挂，超过脚本原 190,000 ms 预算后中断，外层退出 1，没有 final 指标。保留 [原日志](../../test-results/unified-validation-2026-12-03/large-painter-diagnostic-standalone-author-input.log) 和 [不完整观测记录](../../test-results/unified-validation-2026-12-03/large-painter-diagnostic-standalone-author-input-incomplete.json)。原脚本监听 fixture Studio 的 painter / compute，而实际 standalone 使用独立 painter store / range-task compute，不能把其观测到的 Studio `mode off` 推断为 standalone 完成。最后可读状态只有 9 格，不据此推断最终内容或内存。

两侧原正式案例仍失败，完整 undo/redo/重开、standalone 大范围和内存 / 主线程指标均保持未验收；诊断成功不替代正式验收，也不据此声称性能达标。汇总及失败来源见 [大范围验证明细](../../test-results/unified-validation-2026-12-03/sheets-author-large-painter-validation-summary.json)，图表定向修复完成后继续性能闭环。

## 图表对象、来源和透视图创建续批

原图表 11 个失败场景在 [第十四轮正式报告](../../test-results/unified-validation-2026-12-03/chart-repair-fourteenth.json) 及 [日志](../../test-results/unified-validation-2026-12-03/chart-repair-fourteenth.log) 为 **11/11 通过、失败 0、flaky 0、跳过 0、进程退出 0**。菜单几何 [完整合同](../../test-results/unified-validation-2026-12-03/chart-object-menu-placement-contract.json) 为 **8/8、退出 0**；原 manual rectangle [独立正式报告](../../test-results/unified-validation-2026-12-03/chart-menu-fourteenth.json) 为 **1/1、退出 0**。这些是不同定向范围，不相加为完整图表统计。

[ChartOverlay.vue](../../packages/office-studio/src/components/ChartOverlay.vue) 按作者内容和 revision 维护稳定的 `chartSnapshots`，统计发布不清除正在进行的 pointer；作者轮廓和数值轴 pointer 能同时存在。取消测试捕获实际 pointer ID，先证明错误 ID 不取消；undo 验证作者原始完整基线。点击辅助函数使用实际 clip 内可见交集普通点击并记录几何，未使用 force click。[chart-object-menu-placement.ts](../../packages/office-studio/src/features/charts/chart-object-menu-placement.ts) 与 Teleport 菜单共享 overlay viewport，验证 origin、表头裁切、手工 rectangle 和 zoom 等位置。Hierarchy mapping 保留稳定字段身份，settings popup 使用 body fixed 位置和实际可点击控件。

source 7 项与 gradient 2 项的 [第一轮](../../test-results/unified-validation-2026-12-03/chart-source-gradient-first.json)、[第二轮](../../test-results/unified-validation-2026-12-03/chart-source-gradient-second.json) 均为 **8/9、退出 1**。唯一剩余项为真实“数据透视图”面板：选择“关联已有透视表”，核对实际透视表 ID/标签，保留 40000 个来源样本和第 40000 项标记大小 17 的断言；创建后的原 15000 ms 成功状态断言仍失败。[第三轮正式单项](../../test-results/unified-validation-2026-12-03/chart-pivot-guard-formal-third.json) 同样失败，尚未以额外观察或缩样本替代正式通过。完整 61 项图表回归尚待剩余创建问题收敛后执行。

[pivot-chart-commands.ts](../../packages/office-studio/src/api/pivot-chart-commands.ts) 将高频协作式 `assertCurrent` 限定为实际模型身份、revision、history owner/generation、用户、导航和 signal；完整内容签名保留在 Before 观察者边界及最终 publication 的三个检查点，通过 `WorkbookCommitOptions.assertPublicationCurrent` 接入共享事务。原 `equivalentModelData` 完整内容检查继续执行。异步 chart preparation 期间及首轮快照复制让出后发生的原地修改也必须拒绝。新增四项保护场景后的 [完整 PivotChart Facade 合同](../../test-results/unified-validation-2026-12-03/pivot-chart-guard-contract-second.json) 为 **45/45、退出 0、无 unhandled error**；[第一轮 44/45](../../test-results/unified-validation-2026-12-03/pivot-chart-guard-contract-first.json) 的错误 gate 及 unhandled 原始结果仍保留。

[第一轮创建诊断](../../test-results/unified-validation-2026-12-03/chart-pivot-create-observed-first.json) 和 [第二轮创建诊断](../../test-results/unified-validation-2026-12-03/chart-pivot-create-observed-second.json) 均保留原 15 秒断言，失败后额外观察只用于定位，均退出 1。两轮均使用实际 160006 个作者单元格；第二轮 [阶段记录](../../test-results/unified-validation-2026-12-03/chart-pivot-create-observed-second-phases.json) 和 [CPU 摘要](../../test-results/unified-validation-2026-12-03/chart-pivot-create-observed-second-cpu-summary.json) 显示 snapshot/mutation 4065.9 ms、calculate 2982.6 ms、authored candidate 243.3 ms、publication preparation 3920.4 ms、publish 3055.2 ms，随后至 `commitChartChange` 返回还有 2174.0 ms。两次 derived refresh 分别 157.0/128.2 ms，formula candidate 610.0 ms。CPU 采样 19146.0 ms 中 idle 7978.4 ms、Vue traverse self 1499.0 ms、完整 contentSignature self 1341.3 ms；第一轮完整 contentSignature self 为 22154 ms。该局部热点变化不等于正式创建通过或性能验收。

第二轮默认分片仍为每 512 项或 8 ms 后通过 `setTimeout(0)` 让出，调度等待的修复由主任务持有。生成及提取脚本、JSON、日志、CPU profile 与无截图 trace 均保存在统一验证目录；调度修复、完整图表回归及两侧 100001 格正式格式刷仍待验收，不将历史诊断值标为新改动的结果。

## 快速越界拖动及格式刷继续收尾

[ChartOverlay.vue](../../packages/office-studio/src/components/ChartOverlay.vue) 的原生 hitbox 已捕获指针，但每次 move 仍通过公共 Canvas 的作者矩形重命中。预览不回写作者矩形，单次快速移动离开原矩形后，公共路由会在 capture 阶段 `stopPropagation`，window 的既有 drag owner 收不到事件。当前修复仅让已持有的同一 chart ID / pointer ID 的 `pointermove` 继续到原 owner；首次命中、其他指针、绘图分组和冻结路由保持原契约。既有 RAF 最新坐标合并、pointerup 最后应用、版本取消及释放继续生效。

新增 [三条真实浏览器用例](../../tests/browser/chart-fast-drag.spec.ts) 的 [第一轮正式报告](../../test-results/unified-validation-2026-12-03/chart-fast-drag-formal-first.json) 与 [日志](../../test-results/unified-validation-2026-12-03/chart-fast-drag-formal-first.log) 为 **3/3 通过、进程退出 0、flaky 0、跳过 0、顶层 errors 为空**。第一条在 mouse down 后单次跨越原 460×300 矩形，未 pointerup 就检查预览位置与作者/历史不变；再执行 32 次真实 move，最终仅一条内容历史，验证 undo、redo 和内部保存重开。另两条通过真实 `releasePointerCapture` / 下一原生 move 和 Escape，以及无关单元格编辑导致的 workbook revision 检查取消，不允许 pointerup 覆盖新内容。未使用 force click，沿用原 15000 ms expect / 60000 ms 用例限制。

原生指针和绘制附件已从 reporter JSON 提取到 [probe 摘要](../../test-results/unified-validation-2026-12-03/chart-fast-drag-formal-first-probe-summary.json) 及其逐条 JSON。第一条实际 33 个 move 全部仍被原 chart 捕获；三条 page errors 均为空。附件记录的长任务包含提交、撤销和重开阶段，不能据此声称拖动帧率或大样本内存达标。[同数据前后基准脚本](../../test-results/unified-validation-2026-12-03/benchmark-chart-fast-drag.mjs) 使用隔离 Vite load 读取 [修改前模块副本](../../test-results/unified-validation-2026-12-03/ChartOverlay-before-fast-drag.vue)，不临时覆盖共享生产文件；当前仅通过 `node --check`，**尚未运行基准**。

共享 `host-task-yield` 修复纳入后的 source / gradient [第三轮正式报告](../../test-results/unified-validation-2026-12-03/chart-source-gradient-third.json) 及 [日志](../../test-results/unified-validation-2026-12-03/chart-source-gradient-third.log) 仍为 **8/9、退出 1**，唯一失败保持大 PivotChart 创建后的原 15000 ms 成功状态断言，未降低 40000 个来源样本或末样本 size 17 的要求。本轮完整图表实际选中 **64 条**，包含新增快拖三条；[完整正式报告](../../test-results/unified-validation-2026-12-03/chart-unified-resumed-first.json) 及 [日志](../../test-results/unified-validation-2026-12-03/chart-unified-resumed-first.log) 已收取，结果为 **63 通过、1 失败、进程退出 1、10.7 分钟**。唯一失败仍为大透视图创建成功状态，不将其记录为完整通过。

standalone 格式刷 [host yield 基线诊断](../../test-results/unified-validation-2026-12-03/large-painter-diagnostic-standalone-host-yield-baseline.json) 与 [日志](../../test-results/unified-validation-2026-12-03/large-painter-diagnostic-standalone-host-yield-baseline.log) 在脚本 elapsed **77569 ms** 收到 renderer crash，进程退出 1。最后可读状态仍是 9 个作者格 / 9 个本地视图格、mode once、真实任务 85001 / 100001、JS heap 271250255 bytes。profile stop 随 crash 失败，**没有有效 CPU profile、final 内容或完成性能指标**；不把最后可读的 heap 当作峰值，也不推断 standalone 已完成。

[use-sheet-format-painter.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-format-painter.ts) 保留完整来源、确认、prepared、published 签名，改为 `JSON.stringify(toRaw(view))`；克隆和入站适配读取 raw DTO，Worker 结果按 `toExcelWorkbookViewAsync` 分片投影并保留每次让出的 owner / cancel 检查。[ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 将外部 replacement / 管理归属 watcher 与 standalone 原地 mutation watcher 分开；完整 equality 和副本仍走原 raw JSON 发布边界。新 [六条宿主合同](../../packages/office-studio/tests/sheet-format-painter-host.contract.test.js) 覆盖完整发布、原地作者修改、同 ID replacement、会话取消、合并确认和发布观察者重入，**目前仅草稿，未运行**。原两侧 100001 格正式案例及性能仍未验收。

本轮 [静态报告](../../test-results/unified-validation-2026-12-03/sheets-fast-drag-resumed-static.json) 为四文件 SFC script/template / TS parse 和 **263 个相对引用无错误**，`git diff --check` 通过；新增宿主合同单独 JS parse / 相对引用通过。静态检查不替代类型、构建、浏览器大范围、Office 或性能验收。

## 透视图面板提交回执复核

第三轮 source / gradient 与完整图表报告的失败上下文均显示图表已出现，而实际面板显示“内容、用户或历史已更改。当前草稿已保留，请重新读取后再应用。”，证据见 [完整回归失败上下文](../../test-results/unified-validation-2026-12-03/chart-unified-resumed-first-traces/chart-settings-source-the--74190--with-its-pivot-association/error-context.md)。该结果包含状态回执问题，不能仅归因于计算耗时。

[PivotChartPanel.vue](../../packages/office-studio/src/components/spreadsheet/PivotChartPanel.vue) 的 `execute` 会话回调原本调用 `currentSession(..., false)`。自己的内容发布后 revision 增加，原内容 owner 立即过期，回调因此拒绝自己的完成事件。[pivot-table-panel-host.ts](../../packages/office-studio/src/features/pivot/services/pivot-table-panel-host.ts) 已在计算与发布前检查原 owner，在回执阶段核对真实 Before 参数引用、命令 ID、工作簿和完整 DTO，并只接受自己的发布。现在面板回调传 `true`，与 [PivotTablePanel.vue](../../packages/office-studio/src/components/spreadsheet/PivotTablePanel.vue) 既有发布会话契约一致；所有来源读取仍检查原内容版本，外部编辑、导航、用户、历史或关闭仍使原会话失效。共享 host、模型事务和命令 DTO 未改。

新增 [九条面板回执合同](../../packages/office-studio/tests/pivot-chart-panel-receipt.contract.test.js) 通过 Vite 加载真实 `.vue`，在 Vue 内存 renderer 挂载原 setup 和 watcher，调用真实面板的 `mutate` / `assertReady` 和 Studio 命令。草稿覆盖插入/配置、单条历史、undo/redo/保存重开、精确保存回执、no-op、四类外部变更及发布观察者关闭；不渲染 DOM 或替代原生 Worker，浏览器验收仍使用原完整来源样本。**合同和修复后的浏览器回归均尚未执行；该项仍为未验收。**

回执续接的 [静态报告](../../test-results/unified-validation-2026-12-03/sheets-pivot-receipt-static.json) 覆盖七文件 SFC script/template、TS/JS parse 和 **287 个相对引用**，失败为零；[证据文件检查](../../test-results/unified-validation-2026-12-03/sheets-pivot-receipt-evidence-check.json) 的首轮 **109 个相对文件链接**均存在，未检查标题片段。快拖基准进一步记录实际隔离模块 load、WASM artifact SHA256；以 heldEndedAt 区分按住时的帧、长任务和 heap 样本，另记录包括 pointerup 提交的指标。脚本语法通过，仍未运行基准，静态结果不替代真实验收。

## 续接：回执挂载与格式刷夹具（未重跑）

[历史失败产物](../../test-results/unified-validation-2026-12-03/sheets-pivot-painter-host-receipts-first.json) 中九条透视图未通过 SFC setup，五条格式刷未进作者发布或 prepare。透视图内存 renderer 现注入 Vue SSR 编译器预期的模块记录上下文，不绕过真实面板 setup、命令或 watcher。格式刷种子此前仅写派生 `style`，而新单元格有作者 patch `authoredStyle: {}`，适配器据此忽略派生改动，运行的实际情况是无变化的格式刷；改为生产 `setSheetCellStyleProperties`，显式断言种子样式可见，并让没有进入 prepare 的测试直接报错而不是等待超时。原发布、撤销重做、权限和过期断言保留。上述修订未重跑，不替代大范围的正式结论。

TypeScript 工程将编辑器 `noEmit` 和 `tsconfig.build.json` 的纯声明输出分开。Rust/WASM 对旧 `wasm-second.log` 的未使用包装入口按调用归属移除或归入测试，并保留真正调用的平台依赖；原生 Parser 公开入口补合同草稿。未重跑类型检查、Cargo/WASM 或前端构建，不能认定警告已清零。
