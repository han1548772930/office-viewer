# Sheets 绘图组合、混合层级与工作台变换

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-21：绘图组合、仿射变换与混合层级](#sheet-21-drawing-groups-and-mixed-order)
- [SHEET-21 / SHEET-19 / SHEET-22：绘图工作台接线与作者几何](#sheet-21-drawing-workbench-affine)

<a id="sheet-21-drawing-groups-and-mixed-order"></a>

<a id="sheet-21-drawing-groups-and-mixed-order--sheet-21绘图组合仿射变换与混合层级"></a>

## SHEET-21：绘图组合、仿射变换与混合层级

记录日期：2026-11-26。状态：**实现及契约草稿已落盘，未验收**。

本批属于 SHEET-21「形状及绘图（含 Pro 目标）」中的组合、取消组合、混合层级、选区变换和删除子项；不将这些子项计为整个 SHEET-21 已完成。完整形状、连接器、文本及 Pro 目录仍在项目目标内。全工作台入口清点继续以 [顶部完整清单](TOP-RIBBON-PARITY-CHECKLIST-2026-11-21.md)、[Sheets 固定版源码清点](SHEET-RIBBON-SOURCE-INVENTORY-2026-11-21.md) 和 [功能对齐表](../UNIVER_FEATURE_PARITY.md) 为准。

原子任务新增 12 个实现文件、4 个契约草稿文件（**45 个 `test` 声明**）、1 个模型夹具和本文，共 18 个文件。中央模型、共享仿射数学、Canvas、ExcelWorkbench、Facade、包导出及工作表复制由主任务负责，不纳入这 18 个文件。后续主任务的共享选区/八项对齐/作者 affine/最终轴生命周期接线，以及固定 move-drawing/实际 skeleton 边界/1000ms 连续历史，初批 53 条、当前共 82 条新草稿及实际工作台夹具见[绘图工作台增量证据](SHEET-21-drawing-groups.md#sheet-21-drawing-workbench-affine)，均未运行。

本阶段遵从已有执行约束，仅进行了源码阅读、搜索、编辑和人工静态审阅。**没有运行测试、类型检查、构建、Vite/dev、浏览器、Rust/Cargo/WASM、服务、性能基准或 `git diff --check`**。测试声明、入口登记和 JSON 草稿均不能作为浏览器或 Office 文件验收证据。

<a id="sheet-21-drawing-groups-and-mixed-order--固定版来源与入口清点"></a>

### 固定版来源与入口清点

只读对照根目录：`E:\rust_test\univer`；固定版本 **v1.6.0**，commit **`eaf4cfa04fabdbcfc922c692f3450459f8a29546`**。

| 依据 | 固定源码路径与关键位置 | 本批追踪结论 |
| --- | --- | --- |
| 上下文标签、显隐、禁用 | `packages/drawing-ui/src/menu/group.menu.ts:30`、`arrange.menu.ts:27`、`locale/zh-CN.ts:112` | 组合父菜单根据 focus 和可组类型隐藏；组合不足两项禁用；取消组合无组选中禁用；排列无 focus 隐藏 |
| 分组与顺序 | `packages/drawing-ui/src/menu/schema.ts:63` | `DRAWING / OTHERS` 内组合父项 order 1、排列父项 order 2；子项顺序见下表 |
| operation 到业务命令 | `packages/drawing-ui/src/commands/operations/drawing-group.operation.ts:37`、`drawing-arrange.operation.ts:29` | 读取 focus、构造 group 更新或 order 通知，由 Sheets 插件接内容命令 |
| 可组类型与几何 | `packages/drawing/src/utils/drawing-group.ts`、`packages/core/src/types/interfaces/i-drawing.ts`、`packages/engine-render/src/basics/transform.ts` | 实际 helper 覆盖 image、shape、chart、slicer、timeline、group 六类；不能依据 operation 中旧注释的四类描述缩减目标 |
| 内容事务和撤销重做 | `packages/sheets-drawing-ui/src/commands/commands/group-sheet-drawing.command.ts:45`、`packages/sheets-drawing-ui/src/commands/commands/ungroup-sheet-drawing.command.ts:42`；`packages/sheets-drawing/src/commands/commands/set-drawing-arrange.command.ts:35`、`packages/sheets-drawing/src/commands/mutations/set-drawing-apply.mutation.ts` | 分组/取消分组接受 `parent / children` 更新；排列接受 `drawingIds` 加 action 或绝对 zOrder；一次内容命令对应一次历史 |
| 组模型、顺序和逆操作 | `packages/drawing/src/services/drawing-manager-impl.service.ts:609`、`:709`、`:739`、`:869`、`:968` | group 数据与 order 分离、按最高选中层登记组；分组和取消分组均可逆；绝对顺序 floor/clamp |
| 绝对层级边界 | `packages/core/src/common/drawing-order.ts:21` | 保留 NaN → 0、正 Infinity → 最末项、负 Infinity → 0 的公开归一化行为 |
| 保存/载入 | `packages/sheets-drawing/src/controllers/sheet-drawing.controller.ts:36`、`:92`、`:123` | 上游通过 `SHEET_DRAWING_PLUGIN` 保存 data + order；本批使用本项目领域状态，不复用 JSON1/上游私有服务 |

以下计数仅覆盖本批分组/排列子项。展示位置分类为：常驻 0、顶部扩展 0、溢出 0、**上下文父入口 2、上下文叶动作 6**。这些入口属于 drawing-ui 插件，但不再重复计入顶部扩展。画布浮条复用同一命令时应登记为另一个展示位置，不能再计为新的产品能力。

| 位置 / 顺序 | 标签 | 上游 operation ID | 本地内容 command ID | 状态契约 |
| --- | --- | --- | --- | --- |
| DRAWING / OTHERS / 1 | 组合 | `contextMenu.drawing-group` | 父入口 | focus 为空或有不可组类型时隐藏 |
| 组合 / 0 | 组合 | `drawing.operation.set-drawing-group` | `sheet.command.group-sheet-image` | 至少两个同父可编辑、可用、可组对象；拒绝祖先/后代重叠 |
| 组合 / 1 | 取消组合 | `drawing.operation.cancel-drawing-group` | `sheet.command.ungroup-sheet-image` | 至少一个组选中；保留混合选区中的非组对象 |
| DRAWING / OTHERS / 2 | 排列 | `contextMenu.drawing-arrange` | 父入口 | focus 为空时隐藏 |
| 排列 / 0 | 置于顶层 | `drawing.operation.set-drawing-arrange-front` | `sheet.command.set-drawing-arrange` | front；选中成员的相对顺序保持 |
| 排列 / 1 | 上移一层 | `drawing.operation.set-drawing-arrange-forward` | 同上 | forward；连续选中块移动一层 |
| 排列 / 2 | 置于底层 | `drawing.operation.set-drawing-arrange-back` | 同上 | back；选中成员的相对顺序保持 |
| 排列 / 3 | 下移一层 | `drawing.operation.set-drawing-arrange-backward` | 同上 | backward；边界无内容写入 |

本地另有 `sheet.command.transform-drawing-group` 和 `sheet.command.remove-sheet-drawings`，分别承担保留完整矩阵的组/多选变换和混合 Delete，**是本项目新增 ID**。固定上游 `SetSheetDrawingCommand` 的 ID 为 **`sheet.command.set-sheet-image`**，已属于图片宿主；没有虚构或重复注册 `sheet.command.set-sheet-drawing`。

本地菜单目录保存上游 operation ID，实际菜单、键盘和 API 进入共享的内容 command。本文没有将全部上游 operation 注册、商业形状菜单或 Pro 全目录声明为已兼容。

<a id="sheet-21-drawing-groups-and-mixed-order--领域状态几何与真实宿主"></a>

### 领域状态、几何与真实宿主

领域和算法文件：

- [sheet-drawings.ts](../../packages/office-studio/src/domain/sheet-drawings.ts)：typed ref、组、每工作表 drawingState 和 shape DTO。
- [drawing-group-types.ts](../../packages/office-studio/src/features/drawing-groups/drawing-group-types.ts)、[drawing-group-geometry.ts](../../packages/office-studio/src/features/drawing-groups/drawing-group-geometry.ts)：能力、请求、事务、完整仿射几何和组选框计算。
- [drawing-group-model.ts](../../packages/office-studio/src/features/drawing-groups/drawing-group-model.ts)：单父树、身份校验、paint/hit 顺序及组选中目标。
- [drawing-group-planner.ts](../../packages/office-studio/src/features/drawing-groups/drawing-group-planner.ts)、[drawing-group-transaction.ts](../../packages/office-studio/src/features/drawing-groups/drawing-group-transaction.ts)：组合、取消组合、排列、组/混合选区变换与前后状态 guard。
- [drawing-group-reconcile.ts](../../packages/office-studio/src/features/drawing-groups/drawing-group-reconcile.ts)：显式删除、空组清理和完整 subtree copy 映射。
- [drawing-group-commands.ts](../../packages/office-studio/src/features/drawing-groups/drawing-group-commands.ts)、[index.ts](../../packages/office-studio/src/features/drawing-groups/index.ts)：固定菜单目录、命令 ID 和模块导出。

矩阵 `{a,b,c,d,e,f}` 将对象局部 CSS 像素映射到**不含表头的工作表世界坐标**。复用主任务的 `domain/drawing-affine.ts`，保留旋转、反射、错切和非等比缩放，不通过角度/宽高的有损分解覆盖权威矩阵。组只保存世界选框和成员顺序，叶几何由真实 image/chart/shape 宿主提供；不缓存另一份组内子坐标。

root/member 均从底到顶，每个引用恰好一个父容器。typed kind 区分同 ID 的 image/chart；未知 kind、缺 owner、重复父、循环、过期状态/几何/revision 都拒绝。创建或复制组时额外拒绝与叶 ID 冲突。组合至少两成员，取消组合在原容器位置展开；组变换后取消组合不再次变换叶。显式删除可保留单成员组，并递归移除空组。

非连续成员 `[a,c]` 在 root `[a,b,c,d]` 中组合后得到 `[b,g,d]`，组成员保持 `[a,c]`。混合多选也可直接变换，无需先创建组；嵌套组每片叶最多一个 geometry patch。独立移动子对象时按子先父顺序重新拟合未直接变换的祖先选框。

[sheet-drawing-host.ts](../../packages/office-studio/src/features/sheet-drawings/sheet-drawing-host.ts) 已使用本项目实际 `WorkbookModel`：

| Owner | 读取与发布规则 |
| --- | --- |
| image | 用 `sheetImageDrawingGeometry` 和真实稀疏轴投影；用 `sheetImageWithDrawingGeometry` 发布；保留资源、源内 flip、替代文本和归一化 crop，更新兼容锚点 |
| chart | legacy position 减表头后读取；发布完整 drawingGeometry，兼容 position 写 AABB + 表头；保留 source/options/local size；native 正向变换 revision + 1，反向恢复原 guard revision并拒绝后续新内容 |
| shape | 读取/写回 `SheetDrawingShapeDTO.geometry`；source/style/text/metadata 仍属于 shape 作者 |
| slicer/timeline | 后续已接完整 author affine、真实 final axes、native command/history/事件、Ant 控件和混合组；`groupable/transformable` 已开放，lockedPosition 仍阻止变换，折叠 Both 保留作者但临时不可用。来源与 98/182 未运行草稿见[切片器增量](SHEET-25-slicer-interaction.md#sheet-25-slicer-timeline-affine) |

隐藏行列可能把 legacy Both 图片或无绝对布局的控制压为零尺寸。宿主保留原资源/锚点，提供仅供 state 的 1px 可逆 placeholder 并标记 `available:false`；调用方的 available callback 不能覆盖原生不可用状态。**绘制仍必须读取原生对象，不能画此 placeholder**。恢复显示后重新投影原锚点；选中不可用叶时组合/变换明确拒绝，排列或删除可以保留正确引用生命周期。

宿主先在 detached candidate 上创建/验证新 scene，再统一发布各 owner 和 state。权限范围使用完整 affine AABB，覆盖受影响组、后代与位移前后 footprint，加一次表头后进入本项目实际轴范围计算。Delete 展开组并只删除对应 owners，保留 Table/Pivot 源；主图表不可经组删除绕过。图表媒体清理由既有 `pruneChartImageResources` 在同一 candidate 中完成，其他 owner 仍引用的 mask 保留，最后 owner 删除时清注册表。

<a id="sheet-21-drawing-groups-and-mixed-order--命令历史与接线边界"></a>

### 命令、历史与接线边界

[sheet-drawing-commands.ts](../../packages/office-studio/src/api/sheet-drawing-commands.ts) 接受 typed selection、公开 drawing refs、groupId、frame/delta、action/zOrder、内容/历史版本、UI host、expectedSelection 和取消信号。公开 numeric kind 为 image 0、shape 1、chart 2、group 6、slicer 10、timeline 11；仅 ID 有歧义时拒绝。

公开 `drawings` 从首项推导未指定宿主；`parent / children` 组合批次从首 parent 或首 child 推导，并检查所有已声明 unit/sheet 一致。组合批次的初始选区来自实际 children，成功后选中全部新建外层组；不足两成员的 no-op 不继续变换不存在的组。canonical group 的 frame/delta 在组合后真实应用，仍只进入一次 `commitWorkbook` 内容历史。

API 捕获 workbook 实例、revision、历史 generation、用户与选区；在预览、发布和 prepareView 处重新检查。受影响图表复用既有 chart source/action 权限；切片器删除复用 `BeforeSlicerChange` 撤销钩子并在成功后发 `SlicerRemoved`。权限/guard 失败不写入内容历史或成功选区。

[sheet-drawing-selection.ts](../../packages/office-studio/src/api/sheet-drawing-selection.ts) 按 API / workbook / worksheet 缓存选区；非活动宿主不能写另一工作台，替换 owner 后旧 dispose 不能清新 owner。辅助选区记录按真实 content history 的 generation/revision 索引，并按保留的 undo/redo 条目裁剪；它不建立第二份内容历史。实际内容 Undo/Redo 仍由 OfficeStudio 快照事务统一承担。

主任务在 `api/office-studio.ts` 已接 registrar，已有图片 arrangement handler 委托本 runner，避免重复注册。后续已接 ExcelWorkbench scene/typed selection/完整顺序、Canvas 与 ChartOverlay 输入路由、七项 FWorksheet wrapper 和包出口，工作表复制也使用 typed subtree ID 映射；最终 native lifecycle 在 filter/auto-height 后执行并拟合祖先组框。新增八项对齐走 `sheet.command.align-sheet-drawings`，固定叶 operation ID 前缀已修正为 `sheet.operation`；方向键走固定 `sheet.command.move-drawing` 并复用实际 skeleton 边界和连续快照历史。具体文件、状态和未运行草稿见[工作台证据](SHEET-21-drawing-groups.md#sheet-21-drawing-workbench-affine)。**这些接线仍不作为实际浏览器编辑闭环的通过证据**。

实现差异：本项目用 Vue/Pinia 的应用状态、独立模型/planner 和原生 workbook 事务替代上游 DrawingManager/JSON1 mutation。上游 groupBaseBound 与 child 更新由其服务分解；本地以现有叶世界几何为权威，公开 group DTO 中 parent.transform 可作为目标 frame，ungroup 的 parent/children 作为结构快照身份检查，不重复应用其子 transform。全部上游 DTO 字段、operation 和 `SHEET_DRAWING_PLUGIN` 导入转换尚未做完整兼容验收。

<a id="sheet-21-drawing-groups-and-mixed-order--契约草稿清点"></a>

### 契约草稿清点

| 文件 | `test` 声明数 | 有意义的待执行场景 |
| --- | ---: | --- |
| [sheet-drawing-groups.contract.test.js](../../packages/office-studio/tests/sheet-drawing-groups.contract.test.js) | 16 | 非连续成员、typed 同 ID、坏图、嵌套命中、多组取消组合、父子重叠、稳定层级、NaN/Infinity、只读/不可用/控制能力、resize/shear/reflection、多选、逆事务及陈旧 guard |
| [sheet-drawing-reconcile.contract.test.js](../../packages/office-studio/tests/sheet-drawing-reconcile.contract.test.js) | 9 | singleton/empty 祖先、显式删除、缺媒体保留、完整嵌套 copy、缺映射/冲突拒绝、独立复制、显式矩阵与同事务源删除/新身份 |
| [sheet-drawing-host.contract.test.js](../../packages/office-studio/tests/sheet-drawing-host.contract.test.js) | 9 | 真实 native owner/轴、资源/样式保留、直接正反重放、后续 revision 拒绝、隐藏 Both、前后权限 footprint、Delete/主图保护、图表 mask 所有权 |
| [sheet-drawing-commands.contract.test.js](../../packages/office-studio/tests/sheet-drawing-commands.contract.test.js) | 11 | 实际 OfficeStudio registry/commit/history、选区 restore、JSON reopening、多批组、宿主推导、no-op/参数拒绝、delegated arrangement、stale/Abort/权限、切片器事件、主图/源权限、隔离和 registry undo/redo |
| [sheet-drawing-model-fixture.js](../../packages/office-studio/tests/fixtures/sheet-drawing-model-fixture.js) | 0 | 本项目模型、图表 definition、Table/Slicer 实际工厂和序列化媒体 DTO；HTTP 图片未抓取/解码，不是 Office 或浏览器验收样本 |

**45 个草稿均未运行。** 集成文件中的 Vite hooks 只是待执行代码，本阶段没有启动任何 server。草稿覆盖假设仍需实际运行并修正，不能记录为「已通过」。

<a id="sheet-21-drawing-groups-and-mixed-order--尚未验收与仍需实现"></a>

### 尚未验收与仍需实现

- 浏览器中混合选择、组内编辑、拖动/缩放/旋转/错切、多层嵌套、freeze/zoom、命中顺序、键盘 Delete、退出组及焦点恢复；Canvas2D/WebGPU 两后端与权限裁剪均未验收。
- 原子任务没有新增可替换 UI 控件。后续主任务的 Canvas 浮条/右键、图表输入桥/手柄及工作台夹具已静态核对为 `antdv-next`，使用 ConfigProvider/token；popup Escape/回焦和手柄 IME/修饰键保护已落盘。主题、焦点及 Windows 原生 IME 仍未运行验收，见[工作台证据](SHEET-21-drawing-groups.md#sheet-21-drawing-workbench-affine)。
- 完整 shape 作者能力（Pro 预设、箭头、连接器、路径/文本编辑等）不由本批 DTO/几何接线自动完成；仍按完整 SHEET-21 目标继续实现与验收。
- slicer/timeline affine 与五类 leaf/组已补入[切片器增量](SHEET-25-slicer-interaction.md#sheet-25-slicer-timeline-affine)；[Pro 多目标连接](SHEET-25-slicer-connectivity.md#sheet-25-slicer-connections)及其 UI/生命周期也已落盘，均未运行。Office major-axis、真实 UI/文件、完整交叉筛选成员状态/Pro API 和全部直接编辑仍需实现/验收。临时不可用或权限/位置锁拒绝不能缩减完整目标。
- 完整组对象 clipboard 未接线；纯模型 complete subtree copy recipe 不等于已实现组剪贴板。组操作 API/UI 和工作表复制映射已由主任务接入，真实 undo/redo、保存重开及组剪贴板仍需实现或验证。
- XLSX/DOCX/OOXML 等实际 Office 解析/写出、嵌套组和完整 affine 映射、crop/flip/资源及未知源数据保真未跑样本；JSON 草稿不能代替 Office 往返。没有依赖 Univer Server、Exchange 或商业 SDK。
- 大对象集合的主线程规划、命中/布局、Worker/Rust/WASM 路径选择、取消和内存生命周期尚无同数据集基准。本文没有声称性能改善、零拷贝或达到首屏/滚动/编辑/内存目标，WASM 与真实性能仍标「未验收」。

整体 SHEET-21、Pro、入口和文件闭环继续保留「未验收」；以上记录是阶段差异与真实缺口，不是目标范围缩减。

---

<a id="sheet-21-drawing-workbench-affine"></a>

<a id="sheet-21-drawing-workbench-affine--sheet-21--sheet-19--sheet-22绘图工作台接线与作者几何"></a>

## SHEET-21 / SHEET-19 / SHEET-22：绘图工作台接线与作者几何

记录日期：2026-11-26。状态：**开发代码与测试草稿已落盘，未验收**。

本批继续[绘图组合与混合层级](SHEET-21-drawing-groups.md#sheet-21-drawing-groups-and-mixed-order)，将共享选区、组/混合对象命令、图表作者坐标和图片最终轴投影接入实际工作台；同时接入[Sheets 图片剪贴板](SHEET-19-images.md)与[Docs 图片批量编辑](DOC-07-image-editing.md#image-batch)的公共出口。后续续作已接固定 `sheet.command.move-drawing`、实际工作表尺寸约束和连续微移历史。后续[切片器/时间线 affine 与 Ant 控件](SHEET-25-slicer-interaction.md#sheet-25-slicer-timeline-affine)已接五类叶/组、最终轴、native context 与 98/182 未运行草稿。完整形状、连接器、六类组合、Pro、Office 和性能目标保留，不能由本批接线关闭功能 ID。

遵循用户“先实现，后统一测试”的安排，本批只进行了源码读取、搜索、编辑、人工静态回读和组件文档查询。**没有运行测试、类型检查、构建、Cargo/Rust/WASM、Vite/dev、浏览器、服务、基准或 `git diff --check`。** 本文的命令和用例是待验证代码，不是执行结果。

<a id="sheet-21-drawing-workbench-affine--1-固定版来源与模块归属"></a>

### 1. 固定版来源与模块归属

上游只读检出为 `E:/rust_test/univer`，版本 **v1.6.0**，commit **`eaf4cfa04fabdbcfc922c692f3450459f8a29546`**。以下来源均指此固定版本。

| 来源 | 可复查的契约与本项目差异 |
| --- | --- |
| `packages/drawing-ui/src/menu/{schema,group.menu,arrange.menu,align.menu}.ts` | DRAWING/OTHERS 的组合、排列、对齐依次为 order 1/2/3；叶项为 2/4/8。对齐 operation 前缀实际为 `sheet.operation`，本批已修正菜单元数据中的八项 ID |
| `packages/drawing-ui/src/commands/operations/drawing-align.operation.ts` | AlignType 为字符串 0–8；八个叶 operation 转交 `sheet.operation.set-image-align`。handler 返回 true 后由共享 `DrawingUpdateController.onCommandExecuted` 监听实际处理，不能只凭 handler 返回值判断功能是否实现 |
| `packages/drawing-ui/src/controllers/drawing-update.controller.ts` | `DrawingUpdateController._drawingAlign / _applyAlignType / _sortDrawingTransform` 读取 transform frame，按整体 span/count 与一位小数步长规划分布，发布 `featurePluginUpdateNotification` 并刷新 transformer。`planDrawingAlign` 按这些坐标语义编排，最终压成一次本项目内容事务 |
| `packages/sheets-drawing-ui/src/controllers/sheet-drawing-update.controller.ts` | `SheetDrawingUpdateController._updateDrawingListener` 订阅 `featurePluginUpdate$`，保留 None 锚点或通过 skeleton 更新锚点，再执行 `SetSheetDrawingCommand`。这是 Sheets 的持久化适配链；不能据此推断 Docs 对齐未实现 |
| `packages/sheets-drawing-ui/src/controllers/shortcuts/drawing.shortcut.ts` | 绘图方向键/删除仅在 Sheets 绘图焦点下触发；公式栏、面板、形状文本输入排除。当前 Canvas、图表和共享绘图处理器保留输入法、文本输入、已消费事件及活动宿主保护 |
| `packages/sheets-drawing-ui/src/commands/commands/move-drawings.command.ts` | `sheet.command.move-drawing` 使用完整 transform bounding box、1px 平移、六位小数、skeleton 总尺寸和 None 锚点例外。已注册同一 ID；图片、图表和组选区共用 `planDrawingMove`，Shift 10px 是本项目扩展 |
| `packages/core/src/types/enum/direction.ts`、`packages/ui/src/services/undo-redo/undo-redo-group.service.ts` | Direction 是 UP/RIGHT/DOWN/LEFT = 0/1/2/3，timed 窗口为 1000ms。上游 drawing history 保存 delta，故用 append；本项目内容历史保存完整候选快照，保留第一份 undo、更新最终 redo，不能直接照搬仅替换一条 delta 的方案 |
| `packages/sheets-drawing/src/{controllers/sheet-drawing.controller.ts,facade/f-over-grid-image.ts}` | 保存 data/order，Facade 操作实际作者对象。这里保留本项目 typed drawingState 和真实 native owners，不复用上游内部服务或商业 SDK |

本项目模块职责遵守[完整架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture)：领域 ref/矩阵不依赖 Vue；`features/drawing-groups` 负责纯规划；`features/sheet-drawings` 连接模型 owner；`api` 负责权限、版本、事务和 Facade；Vue 工作台/Canvas 负责选区、命中、输入和 Ant 控件。几何与命令编排目前为有界主线程 TypeScript，未新增 Worker/WASM 接口；重计算和性能继续遵守[协议 2 与内存契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)。

<a id="sheet-21-drawing-workbench-affine--entry-inventory"></a>

<a id="sheet-21-drawing-workbench-affine--2-入口清点与真实处理器"></a>

### 2. 入口清点与真实处理器

总表见[顶部入口表](TOP-RIBBON-PARITY-CHECKLIST-2026-11-21.md)和[Sheets 来源清点](SHEET-RIBBON-SOURCE-INVENTORY-2026-11-21.md)。以下计数是本批涉及的展示位置，不能相加作为功能完成数。

| 分类 | 本地静态数量 | 边界 |
| --- | ---: | --- |
| 图片/背景常规 Ribbon 根 | 2 | 已存在于 `sheet-ribbon.ts`，本批纠正中央清单的旧记录；子菜单另计 4 |
| 共享绘图右键父入口 | 3 | 组合/排列/对齐；叶项 2/4/8，另有一个本地删除叶项，共 4 个顶层菜单节点、15 个叶动作 |
| 共享绘图 Canvas 浮条 | 4 | 组合/排列/对齐 Dropdown 和删除 Button；复用上述动作，不计为四个新增产品能力 |
| 本批新增常规/顶部扩展根 | 0 | 对齐、组操作和作者编辑由上下文呈现；没有创建新的常规 Ribbon tab |
| 独立 More 功能 | 0 | More 复用入口集合；动态插件/Pro 溢出完整数仍未核实 |
| Docs 图片批量常规根增量 | 0 | 选区/浮条/右键扩展见[Docs 批量入口清点](DOC-07-image-editing.md#image-batch)，不重复计入常规 Ribbon |

| 标签 / 分组 / 位置 | 标签与命令 | 显隐、状态与实际链路 |
| --- | --- | --- |
| INSERT/MEDIA，order 0，grid r1c1 跨两行；classic 媒体组首项 | 图片根 `sheet.menu.image`；子项 `sheet.command.insert-float-image`、`sheet.command.insert-cell-image` | 无活动 sheet 或不可编辑时禁用；`executeRibbon` → 图片 picker/preparation → 图片命令 → 模型/资源和既有内容历史 |
| VIEW/DISPLAY，order 0.5，grid r1c2 跨两行；classic 冻结之后 | 背景根 `sheet.menu.worksheet-background-image`；设置/删除命令 | 根检查 sheet 编辑能力，删除还检查背景存在；API 保存真实背景资源，历史/重开仍待验证 |
| DRAWING/OTHERS，order 1，子 0/1 | 组合/取消组合；`sheet.command.group-sheet-image` / `sheet.command.ungroup-sheet-image` | 组合至少两个可组成员；取消组合需组选中。Canvas Ant 菜单 → `useSheetDrawings` → registrar → detached planner/native owners → 一次 guarded commit |
| DRAWING/OTHERS，order 2，子 0–3 | 置顶/前移/置底/后移；`sheet.command.set-drawing-arrange` | 选中对象保持相对顺序；不可编辑禁用；边界 no-op 不写内容历史 |
| DRAWING/OTHERS，order 3，子 0–7 | 左/水平居中/右/上/垂直居中/下/水平分布/垂直分布；`sheet.command.align-sheet-drawings` | 共享选区至少两个可变换对象；所有对象权限/可用性在命令层再次检查；输入为字符串 AlignType，完整矩阵只平移 e/f |
| 共享 Canvas 浮条/右键与键盘 | 删除；`sheet.command.remove-sheet-drawings` | 组展开后删除选中 native owners，源 Table/Pivot 保留；只读普通方向键/删除被消费但不提交内容 |
| Sheets 绘图焦点下的方向键 / Facade | 移动；`sheet.command.move-drawing`，参数 `direction: 0/1/2/3`、可选 `step: 1/10` | 单图片、单图表、组和混合选择共用 registrar；Canvas 图片裁剪仍由裁剪会话消费方向键。此为键盘/API 入口，不新增 Ribbon 根或浮条控件 |

对齐菜单元数据的固定八项为 `sheet.operation.set-drawing-align-{left,center,right,top,middle,bottom,horizon,vertical}`；实际共享 UI 和 Facade 走本地 canonical 内容命令。没有把元数据记录误称为全部上游 operation 已注册。

人工回读当前常规 schema 后，Sheets 为 **71 根（30/7/11/17/6）**：INSERT 为 media 4 + cells 3，VIEW 为 display 4 + visibility 2。此前 69（30/6/11/17/5）是缺少图片/背景登记的旧清单；固定 OSS 仍为 63（30/9/12/6/6）。该数字包含条件项、排除 children/context，未执行 factory 或运行态装配。Docs 常规根保持 52（33/16/3）。

<a id="sheet-21-drawing-workbench-affine--3-共享选区工作台和公共-api"></a>

### 3. 共享选区、工作台和公共 API

- [use-sheet-drawing-selection.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-drawing-selection.ts) 用 typed refs 区分同 ID 的不同对象；去重、清理不存在的对象、排除已选父组的后代，additive 选择替换冲突祖先/后代。native 同步有重入保护。
- [sheet-drawing-selection.ts](../../packages/office-studio/src/api/sheet-drawing-selection.ts) 区分“从未发布”和“主动空选区”；按 Studio/unit/sheet 恢复。旧 owner 释放不清新 owner，选区只借用真实内容历史的 generation/revision，不建立第二套内容撤销栈。
- [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 提供真实 scene、完整叶顺序、能力、typed selection 与命令宿主；开始单元格编辑或选择表头清绘图选区。[SpreadsheetCanvas.vue](../../packages/office-studio/src/components/spreadsheet/SpreadsheetCanvas.vue) 与 [ChartOverlay.vue](../../packages/office-studio/src/components/ChartOverlay.vue) 共用这份选区和顺序。
- Canvas 判定真正顶层 owner，native chart DOM 只是输入桥；图片在图表 DOM 下方时仍按绘图 paint/hit 顺序接收事件。组/混合 pointerdown 后抑制延迟 click，避免将组重新选成单图表。
- [facade.ts](../../packages/office-studio/src/api/facade.ts) 已增加 `FWorksheet.groupDrawings / ungroupDrawings / transformDrawings / arrangeDrawings / alignDrawings / moveDrawings / removeDrawings`，`Enum.DrawingAlignType` 使用固定字符串，移动复用已有数值 `Enum.Direction`。bound unit/sheet/selection 在额外 transform 字段之后写入，不能被调用方重定向。
- Docs 的 `FDocument.alignImages / transformImages / arrangeImages / removeImages`、`Enum.DocumentImageAlignType` 和相关类型已接公共出口；布局 provider 和批量权限/历史由 Docs 模块实现，见[Docs 图片证据](DOC-07-image-editing.md#image-batch)。

<a id="sheet-21-drawing-workbench-affine--model-lifecycle"></a>

<a id="sheet-21-drawing-workbench-affine--4-作者几何最终轴投影与历史"></a>

### 4. 作者几何、最终轴投影与历史

[chart-drawing-affine.ts](../../packages/office-studio/src/features/charts/chart-drawing-affine.ts) 将 renderer local point、矩形四角、线轮廓和 pointer delta 投影到工作表/视口，反射、错切、旋转和作者 local size 均保留。先在 local frame 裁剪作者轮廓，再投影，避免旋转时外泄。native chart hitbox 使用完整叶顺序作 zIndex；标题、绘图区、元素浮栏及拖动使用同一投影。

冻结 pane 从 Canvas 命中同步交给 `routeCanvasEvent`，手势保存所用 pane；标题/plot/legend/content 的后续事件复用它。滚动、宿主/工作表切换和内容过期会取消旧手势。图表普通移动只提交 position，尺寸操作只提交 size，避免平移顺带改写 renderer 作者尺寸。普通单图表方向键现走统一 move 命令；公共 `chartDrawingKeyboardTranslation` 也委托同一 planner。尺寸/plot 手柄排除 composition、keyCode 229、Ctrl/Meta/Alt、已消费事件和过期/忙碌宿主。

[sheet-drawing-image-geometry.ts](../../packages/office-studio/src/features/sheet-drawings/sheet-drawing-image-geometry.ts) 对最终轴变化重投影未被本次作者/结构命令改过 placement 的 affine 图片。`reconcileWorkbookDrawingStates` 在公式、filter refresh 与 auto-height 之后运行，standalone `prepareAxisWorkbookView` 复用同一最终 reconcile。先前已改 placement 的图片跳过，避免同事务重复投影；之后重新拟合祖先组框并修正缺失 owner/order。

图片平移统一使用 `sheetImageWithDrawingGeometry`：local extent 与 a/b/c/d 未改变时保留作者 size/crop/rotation，只更新兼容锚点与 e/f；真正变换按既有完整 helper 发布。HTML/PNG 与剪贴板接线见[Sheets 图片证据](SHEET-19-images.md)，不把 PNG 编码记为 Office 往返。

对齐、组/混合 transform、排列和删除都先规划 detached candidate，再重新检查用户、内容实例/revision、history generation、宿主、选区、取消和前后占用范围权限，最后进入同一内容事务。no-op 不追加历史；内容 Undo/Redo 使用 OfficeStudio 既有文档隔离历史，选区恢复是辅助视图记录。

<a id="sheet-21-drawing-workbench-affine--keyboard-move"></a>

<a id="sheet-21-drawing-workbench-affine--41-统一移动与连续历史增量"></a>

#### 4.1 统一移动与连续历史增量

[drawing-group-move.ts](../../packages/office-studio/src/features/drawing-groups/drawing-group-move.ts) 对完整 affine bounds 求所有约束的交集，以同一个世界 delta 平移全部所选对象，保留 a/b/c/d、local extent、资源和组内距离；嵌套组的所有叶只变换一次。有 anchored 后代的组按其整个组框约束；None 图片的 `constrainMovement: false` 是临时 owner 能力，不写入 drawingState。

[sheet-drawing-move.ts](../../packages/office-studio/src/features/sheet-drawings/sheet-drawing-move.ts) 复用 `toExcelWorkbookView` 的实际行列数量及共享可见轴，含单元格扩展、filter、outline、auto-height 和默认宽高。它不再用 Excel 最大行列数量充当 skeleton 当前边界；几何统一排除 headers/scroll/zoom。极大或越界对象仍沿用固定 min/max clamp，包括零分量轴的纠偏，极端输入及最终边界保真待真实验证。None 对象仍受到本项目范围权限/最大可表示范围约束；不能将本批推断为任意位置均已验证。

[drawing-move-history.ts](../../packages/office-studio/src/features/drawing-groups/drawing-move-history.ts) 只保存一份最近 receipt 和 1000ms 窗口，内容快照继续由现有 history Store 管理。每次移动先准备、检查前后 footprint，再用 `commitWorkbook.amend` 保留第一次 undo 和最终 redo；没有丢弃中间移动结果或绕过权限。相同 typed 选区内换方向或 Shift 步长可继续同一 burst；超时、时钟倒退、内容/保存点/历史版本、用户、选区及 owner 变化开始新记录。其他命令、Undo/Redo 意图、workbook dispose 和 registrar 释放清除临时会话，不增设 timer 或第二份内容历史。

[sheet-drawing-selection.ts](../../packages/office-studio/src/api/sheet-drawing-selection.ts) 新增临时 selection generation：相同 typed ref 集的重复同步不改变代数，选择改走又恢复、owner 替换或释放会改变代数。旧 owner 释放仍不会改变新 owner。提交 receipt 用于选区辅助历史，过期内容/宿主/取消回调不能重新记录微移会话。单图片绘制/裁剪/输入仍在原 owner，普通微移通过 `nudge` 路由到共享命令；无 drawing scene 的独立图片 Canvas 保留既有几何更新接口。

<a id="sheet-21-drawing-workbench-affine--5-ant-控件与输入边界"></a>

### 5. Ant 控件与输入边界

本批涉及的图片/绘图浮条、图表输入桥、resize/plot 控件、上下文菜单、Tooltip/反馈及浏览器夹具使用 `antdv-next`，承接统一 ConfigProvider 和主题 token。Canvas 承担内容、轮廓、命中与拖动；没有引入原生表单控件或第二种 UI 库。

混合右键 Dropdown 使用唯一 `classes.root` 和 `popupRender` 处理 Escape。关闭时仅在焦点仍属于该 popup、host/sheet/revision/selection 未变化且组件仍活动时归还 Canvas；用户转移焦点后不抢回。内容、选区、视口、编辑、用户变化和 deactivate/unmount 关闭旧 popup。尺寸/plot 输入法保护已静态补齐，但原生 Windows IME、主题切换与实际焦点链尚未运行验收。

<a id="sheet-21-drawing-workbench-affine--contract-drafts"></a>

<a id="sheet-21-drawing-workbench-affine--6-主任务测试草稿"></a>

### 6. 主任务测试草稿

| 文件 | `test` 声明 | 参数化后计划场景 | 待验证的行为 |
| --- | ---: | ---: | --- |
| [chart-drawing-affine.contract.test.js](../../packages/office-studio/tests/chart-drawing-affine.contract.test.js) | 8 | 10 | affine 正反投影、local delta、边界微移、裁剪后轮廓和作者 local size |
| [sheet-drawing-align.contract.test.js](../../packages/office-studio/tests/sheet-drawing-align.contract.test.js) | 10 | 17 | 六种对齐、两种分布、固定 span/count/一位小数、嵌套与只读/不可用原子性 |
| [sheet-drawing-selection.contract.test.js](../../packages/office-studio/tests/sheet-drawing-selection.contract.test.js) | 9 | 9 | dedupe、父子冲突、native 重入、Studio/工作表切换、主动空选区、旧 owner 释放 |
| [sheet-drawing-final-image-geometry.contract.test.js](../../packages/office-studio/tests/sheet-drawing-final-image-geometry.contract.test.js) | 8 | 10 | 最终尺寸/filter/auto-height、隐藏 Both 恢复、placement 跳过、父组重新拟合 |
| [sheet-drawing-ui-facade.contract.test.js](../../packages/office-studio/tests/sheet-drawing-ui-facade.contract.test.js) | 9 | 9 | 真实 registry/Facade、单次历史、取消/权限/宿主 guard、最终轴提交、复制与内部重开 |
| [sheet-drawing-workbench.browser.test.js](../../packages/office-studio/tests/sheet-drawing-workbench.browser.test.js) | 12 | 12 | 实际工作台混合选择/对齐/组拖动与取消、resize/rotate、覆盖命中、冻结作者交互、主题/焦点/只读、批删；移动增量含混合/组/单图连续历史及输入/保存点屏障 |
| [sheet-drawing-move.contract.test.js](../../packages/office-studio/tests/sheet-drawing-move.contract.test.js) | 10 | 15 | 四方向、完整 bounds、混合共同边界、嵌套组、None、六位精度和批量拒绝 |
| [sheet-drawing-move-history.contract.test.js](../../packages/office-studio/tests/sheet-drawing-move-history.contract.test.js) | 7 | 7 | 1000ms 窗口、续期、receipt、保存/重开/内容/选区屏障和释放 |
| [sheet-drawing-move-facade.contract.test.js](../../packages/office-studio/tests/sheet-drawing-move-facade.contract.test.js) | 9 | 9 | 实际 registry/Facade/历史、各步结果、保存点、选区 owner、目的权限、取消和观察事件重入 |
| 合计 | **82** | **98** | 全部未运行；声明数和计划场景数不代表功能数或通过数 |

[sheet-drawing-workbench.html](../../packages/office-studio/tests/fixtures/sheet-drawing-workbench.html) 使用实际 OfficeStudio/Pinia/ConfigProvider/ExcelWorkbench/Canvas/ECharts、真实 PNG 和独立工作表。测试读取 native title/plot target，按 frozen pane 投影；没有打开浏览器。静态复核把历史草稿中的无变化“置顶”改为实际“置底”，并补手柄 composition/修饰键保护场景；仍须统一运行后修正夹具或实现。

浏览器文件原 9 条现为 **12 条**，增加混合连续微移/完整 undo-redo、affine 组在 zoom 下微移、单图共享命令及输入/保存点屏障 3 条。初始工作台批为 53/64，移动增量增加 29 条声明、34 个计划场景，故当前为 82/98。此前组合批 45 条、Docs 图片批新增 57 条、Sheets 图片批 66 条各在原证据记录，不并入本表。合成 composition 只测试事件保护，不能当作原生 Windows IME 验收。

<a id="sheet-21-drawing-workbench-affine--7-保留的缺口"></a>

### 7. 保留的缺口

- 全部真实 UI、内容/选择历史、保存重开、冻结/缩放、明暗主题、焦点、原生剪贴板、Windows IME 与两种 Canvas 后端均未验收。
- [slicer/timeline affine、五类叶/组、final axes 和 Ant 控件](SHEET-25-slicer-interaction.md#sheet-25-slicer-timeline-affine)已落盘但未运行，独立 98/182 草稿不并入本批 82/98；[Pro 多目标连接](SHEET-25-slicer-connectivity.md#sheet-25-slicer-connections)及其 UI/生命周期已另批落盘。完整 shape/connector/SmartArt 作者与渲染、交叉筛选成员状态/Pro API、Office major-axis 与真实文件仍有缺口；DTO 和临时拒绝不能作为最终交付。
- 组对象完整 clipboard、跨 workbook 依赖、Office affine/嵌套组/crop/资源写回与独立重开仍需实现或验证。
- 固定 `sheet.command.move-drawing`、实际 skeleton 范围与连续微移快照历史已落盘，尚未运行验收；极端组/None/越界修正和直接作者 resize 的最终效果仍需与固定行为核对。
- Docs 跨页 anchor 迁移、混合对象/非均匀变换、Office 资源与复杂 story/segment 组合仍保留，见 Docs 证据。
- 图片/绘图的批量规划、索引、布局、Worker/Rust/WASM、取消/内存与同数据集大样本指标尚无实测；没有声称优化、零拷贝或性能达标。

后端继续暂缓；持久 drawingState/affine/native owner、资源关系、Docs batch/segment 权限和原子确认需求同步到[后端需求](../BACKEND_REQUIREMENTS.md)。selection、preview、layout provider、popup/PNG ticket 和原生输入桥不进入第二份内容日志。
