# Sheets 实现收口与统一验证入口

更新：2026-12-03。固定参考为 `E:\rust_test\univer` 的 v1.6.0 / `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。复用 [既有顶部入口清点](SHEET-RIBBON-SOURCE-INVENTORY-2026-11-21.md) 和 [完整功能责任图](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture)，本续批不重新计数按钮。全部 30 个 Sheets 功能组保持 **未验收**。

本表是当前实现交接台账，区分已存在的生产链路、已确认的开发缺口与仅待运行验证。未在本续批持有模块内重新确认的旧专题缺口，不凭历史文字推断仍缺，也不宣称已闭环。跨模块事项由主任务核对共享实现；例如旧打印专题的“独立 PDF 未实现”已有 `crates/office-writer/src/pdf.rs` / `pdf_wasm.rs`，需验收实际调用链，不能继续把旧句子当当前无实现证据。

## 30 组交接

| ID | 现有链路与证据 | 本续批确认的开发工作 / 验证工作 | 归属 |
| --- | --- | --- | --- |
| SHEET-01 | [表生命周期](SHEET-01-worksheets.md)：名称、顺序、颜色、两级隐藏、复制与引用变换 | 本续批未新增核实开发缺口；跨表对象/来源复制、撤销及原生重开待统一验收 | 主任务共享 workbook 生命周期 |
| SHEET-02 | [选区与编辑](SHEET-02-selection-editing.md)：输入会话、填充、合并、清除、DPR 网格与连续快速输入 | [分数 DPR、闭合选框与冻结裁剪](SHEET-02-selection-editing.md#canvas-strokes-2026-12-03) 已改；真实 Windows IME、两后端、冻结下拖选/填充、权限及历史闭环待验收 | 主任务 Canvas / 输入桥 |
| SHEET-03 | [轴结构](SHEET-03-axis-structure.md)：行列插删、移动复制、尺寸与资源变换 | 图表当前公式来源须随既有结构变换重建；图表原生 anchor behavior 的结构编辑与写出需收口 | 主任务共享变换；Sheets 图表来源 |
| SHEET-04 | [格式](SHEET-04-formatting.md)、[范围主题](SHEET-04-range-theme.md)、[字体](SHEET-04-05-fonts-rich-text.md) | 字体上下标与大范围格式刷已有增量；完整复杂脚本/shaping 为共享文本事项，本续批新增路径待验收 | 主任务共享样式/文本；Sheets 增量证据 |
| SHEET-05 | [富文本输入](SHEET-04-05-fonts-rich-text.md)：运行轨迹、原生事件与同一单格历史 | 当前输入覆盖层及上下标须验证 Canvas/IME/保存；未把可输入或有运行字段当作复杂脚本已完成 | 主任务共享文本/输入桥 |
| SHEET-06 | [数字格式与地区货币](SHEET-06-regional-currency.md) | 本续批未新增核实开发缺口；日期系统、原始值/显示值及独立 Office 格式样本待验收 | 主任务值语义 / IO |
| SHEET-07 | [视图与冻结](SHEET-07-20-view-entry-review.md) | 六项冻结、网格线及原生 XLSX 已接；公开缩放和逐表恢复已有实现；[图表页居中、自动适应和手动缩放](SHEET-22-chart-editing.md#chart-sheet-page-2026-12-03)已落盘，原生 chart-sheet part 和双后端/Excel 仍未验收 | 主任务渲染 / 视图 |
| SHEET-08 | [剪贴板](SHEET-08-clipboard-ui-2026-11-22.md)、[跨簿依赖复制](SHEET-08-18-29-hidden-totals-copy-2026-11-29.md) | 原生图表已保留 canonical helper、公式/名称/依赖与 spill owner 重映射；[Chart 页对象剪贴板隔离](SHEET-07-20-view-entry-review.md#chart-sheet-clipboard-2026-12-03)已接，文本/HTML不写隐藏格，真实图表/图片复用对象命令；源ACL、原生剪贴板和重开待统一验收 | 主任务资源依赖；Sheets 图表/输入 |
| SHEET-09 | [计算选项](SHEET-09-calculation-controls.md)、[公式目录](SHEET-09-formulas-entry-review.md) | 动态及递归来源已接唯一公式引擎的只读 expression session；[跨表与函数参数拾取](SHEET-07-20-view-entry-review.md#sheet-reference-session-2026-12-03)已接作者会话/peer轮廓/权限/单历史，运行及文件重开待验收 | 主任务唯一公式引擎；Sheets 引用追踪 |
| SHEET-10 | [公式统一验证专题](SHEET-02-04-08-09-10-25-unified-validation-2026-12-01.md) | 目录存在不等于全语义覆盖；本续批未重盘公开函数，数组/spill/volatile/迭代与大样本按既有目录验证 | 主任务公式 / Worker |
| SHEET-11 | [过滤](SHEET-11-12-filter-sort.md)、[Office 条件](SHEET-11-filter-office.md)、[表级过滤](SHEET-11-18-table-filters.md) | 原生图表已按当前 manual/filter/table/outline 原因逐点屏蔽；动态引用同用当前源坐标，读取/写出与原生 Office 场景待验收 | Sheets 图表；主任务过滤权威结果 |
| SHEET-12 | [稳定排序](SHEET-11-12-filter-sort.md) | 本续批未新增核实开发缺口；排序后的公式、评论/图表源和资源变换、撤销及 Office 往返待验收 | 主任务范围事务 / Worker |
| SHEET-13 | [验证规则](SHEET-13-validation-rules.md)、[输入控件](SHEET-13-validation-controls.md)、[候选查询](SHEET-13-validation-query.md) | 本续批未新增核实开发缺口；全部输入路径、动态候选、日期/多选与原生保真待验收 | 主任务验证 / 输入桥 |
| SHEET-14 | [条件格式](SHEET-14-conditional-formatting.md) | 本续批未新增核实开发缺口；规则优先级、动态依赖、结构变换、两后端与 Office 样本待验收 | 主任务条件计算 / 样式 |
| SHEET-15 | [查找替换](SHEET-15-find-replace.md)、[替换及链接续修](SHEET-08-15-16-links-replace-completion-2026-11-30.md) | 本续批未新增核实开发缺口；方向、跨表、受保护替换、取消与单历史待验收 | 主任务索引 / 命令 |
| SHEET-16 | [单格与运行链接](SHEET-16-cell-hyperlink.md) | 本续批未新增核实开发缺口；原生链接、内部目标变换、真实弹层/焦点与保存重开待验收 | 主任务链接 / IO |
| SHEET-17 | [线程评论与服务工作台](SHEET-17-DOC-10-server-thread-workbench-2026-11-30.md) | 复杂范围变换、并发/持久用户及服务重启场景按当前共享实现验收，不能凭旧本地 datasource 成功判完成 | 主任务共享评论 / 协作 |
| SHEET-18 | [表结构](SHEET-18-table-structure.md)、[完整配置/API](SHEET-18-table-api.md)、[主题](SHEET-18-table-themes.md)、[汇总行](SHEET-18-table-totals.md) | 本续批未重新核实历史多格数组/未知样式差项；当前自动扩表、隐藏作者内容、转区域及原生依赖需统一验收 | 主任务表 / 引用 / IO |
| SHEET-19 | [图片](SHEET-19-images.md)、[水印](SHEET-19-watermarks.md) | OLE/附件与原生 drawing part 来源由主任务收口；真实裁剪/替换、权限、打印和保存样本待验收 | 主任务媒体 / drawing / IO |
| SHEET-20 | [十字高亮](SHEET-07-20-view-entry-review.md) | 16 色、底栏、公开 enable/disable、[同表/跨表与函数参数引用选区](SHEET-07-20-view-entry-review.md#sheet-reference-session-2026-12-03)已接；纯视图状态、冻结、IME、权限和两后端待验收 | 主任务视图 operation；Sheets 编辑会话 |
| SHEET-21 | [形状/SmartArt](SHEET-21-shapes-smartart.md)、[组合](SHEET-21-drawing-groups.md) | 完整几何/文本/复杂材质差项由共享 drawing 实现核对；不将保留 XML 算视觉实现 | 主任务共享 drawing；Docs 协调 |
| SHEET-22 | [图表目录](SHEET-22-chart-type-audit.md)、[编辑](SHEET-22-chart-editing.md)、[原生图表](SHEET-29-native-charts.md) | 本续批已收口确认的动态/递归源 ACL、隐藏点及复制依赖；独立 X 轴、系列日期、混合 2D/3D 和 tile/unscaled paint 已有实现，进入统一验证准备；[松手提交交接](SHEET-22-chart-editing.md#chart-drag-release-2026-12-03)、原生视觉/文件和性能未验收 | Sheets 图表独立模块 |
| SHEET-23 | [透视字段](SHEET-23-pivot-fields.md)、[值显示与位置](SHEET-23-24-pivot-values.md) | standalone production host / retained Worker 已接增量；真实字段工具与 Office cache/report 往返、取消与共享预算待验收 | Sheets 透视；主任务共享提交 / IO |
| SHEET-24 | [透视图](SHEET-24-pivot-charts.md)、[值显示](SHEET-23-24-pivot-values.md) | standalone 图源→公式→pivot→chart 一次父历史已有增量；UI 浏览器草稿及刷新/权限/undo/save/reopen 待验收 | Sheets 图表 / 透视；主任务事务 |
| SHEET-25 | [切片器](SHEET-25-slicer-interaction.md)、[连接](SHEET-25-slicer-connectivity.md)、[时间线](SHEET-25-timeline.md) | standalone 宿主接口已有增量；完整 Pro 日期/日历与自定义样式的未公开边界继续保留，当前生产交叉筛选与原生 parts 待验收 | Sheets 宿主；主任务过滤 / IO |
| SHEET-26 | [迷你图](SHEET-26-sparklines.md) | 专题保留大范围 Worker 与外部/命名/3D 源、日期轴差项，须主任务按当前算法核对；默认单项删除已接，运行待验收 | 主任务 sparkline / Worker |
| SHEET-27 | [大纲](SHEET-27-outlines.md) | 当前图表可见性复用折叠原因；大纲层级/汇总方向、相交保护、Office 与视图恢复待验收 | 主任务 outline；Sheets 图表消费 |
| SHEET-28 | [打印](SHEET-28-printing.md) | 当前独立 PDF writer 存在；矢量文字/完整材质及打印专用重布局核对共享生产链路，页资源/权限/取消/两后端/外部 PDF 待验收 | 主任务打印 / PDF / 共享绘制 |
| SHEET-29 | [原生图表 IO](SHEET-29-native-charts.md)、[全功能 IO 范围](../UNIVER_FEATURE_PARITY.md) | canonical helper 投影已替换旧 disjoint/重复 Y/多 bubble 五类组合限制；源隐藏缓存/axis grouping、真实 carrier/OPC 来源和独立 Office 全样本仍需完成或验收 | Sheets 图表 IO；主任务 parser / 资源 |
| SHEET-30 | [范围保护](SHEET-30-range-protection-toolbar.md) | 多范围及独立宿主增量已落，旧外包矩形/无 standalone 缺口不再作为当前结论；全部入口/异步 source ACL、服务/历史/Office 仍待验收 | 主任务权限 / 服务；Sheets 图表源 ACL |

## 图表当前确认的开发收口

1. `chart-native-source.ts` 从 canonical helper 的**当前公式**编译引用足迹。2026-12-03 新增 `chart-native-formula-source.ts`，用唯一公式引擎的 `createFormulaExpressionSession/readExpressionReference` 解析 INDIRECT/OFFSET/INDEX、选择分支、名称/结构化引用、导入别名和递归公式；`assertNativeSourceRead` 在动态参数及源值读取前校验 ACL，普通错误仍保留已读足迹。纯算术中继和合并源不再漏掉递归/完整几何；spill 子格检查实际 owner 坐标及当前范围，owner 超出图源也纳入权限。会话实际 `calculatedCells`、稀疏索引、足迹与 trace 共用预算，不调用 finish、不修改模型。服务/Facade/打印守卫沿已有 revision/signature/user 边界；运行待验收。
2. `chart-record-visibility.ts` 的逐系列 `hiddenPoints` 已进入 projection、zero normalization、aggregation/Top-N 与统计准备；`chart-input-preparation.ts` 显式阻止隐藏点被零值策略恢复。原生 helper/cache 的完整 Office 样本与结构变换仍待验收，不再将上述生产链路记为尚未实现。
3. `rightXAxis` 已接 TS/Rust、parser/writer、layout/draw/pointer、Ant 设置面板与 public config；`chart-x-axis.ts` 有混合 category/scatter 轴选择。各系列类别/typed `nameField`、23 类组合 type、趋势/误差 source selector 同属已有生产实现；独立 `catAx`/`valAx` 的复杂组合与 Office 轴交叉语义仍需实际文件验收。
4. `chart-date-axis.ts` 已保存各系列独立 `categoryDateValues`，并从全系列日期联合范围确定轴边界，未将所有 X 值替换为第一类别列。该链路与日期系统、隐藏点和逆序组合待验收。
5. `chart-3d.ts` 已按系列 descriptor 区分真实挤出与 depth=0 的平面系列，混合 2D/3D 已有实现、待验收。[Office path/radial gradient 与独立 patterned line](SHEET-29-native-charts.md#path-stroke-paint-2026-12-02) 已有 typed 领域、Ant 属性、共享 Canvas/WebGPU 几何、ECharts 共享桥及 Rust 读写。2026-12-03 复核现有 `chart-gradient-space.ts/chart-gradient-geometry.ts` 已实现 tileRect、相邻翻转和 scaled=false，继承 `chart-gradient-tiles.contract.test.js`；旧“tile/unscaled 未实施”不再作为当前开发缺口。部分 fill bounds、复杂 shape 与独立 Office 视觉仍须实际验收，公开 word/graph 流图样式不冒充 Office 原生路径类型。
6. `chart-candidate-transaction` 已有单次发布、undo/redo 与源变更拒绝草稿。2026-12-03 `chart-source-import.ts` 保留 helper 角色，旧 bindings 仅留来源；将 spill anchor/完整 footprint 加入同一依赖闭包和 ACL，重映射 owner sheetId，复制后复用同一来源追踪。新增 [native source 合同草稿](../../packages/office-studio/tests/chart-native-source.contract.test.js) 覆盖动态/递归/权限/地址/隐藏/数组/复制及内部重开；实际 canonical helper→源编辑→重算→chart→历史→Office 保存重开的完整样本仍需统一验收。无表头、行/列/disjoint、重复 Y、多级类别、多 bubble/custom-error/book-qualified cache 按各自来源合同验证，不将普通候选或 JSON 重开草稿当 Office 原生闭环。

## 持有文件与接口

- Sheets 持有 `src/features/charts/**` 的独立 engine/service/layout/draw、`workbookChartNativeData.ts` / `workbookChartNativeSource.ts` / `workbookCharts.ts` / normalizer 图表调用、独立 native chart parser/writer 文件与图表草稿、本台账及 Sheets 专题证据。
- 主任务持有 `parser.rs`、Rust `model.rs`、`sheet_shapes.rs`、`document_shapes.rs`、共享 drawing/OPC/OLE/附件、`SpreadsheetCanvas.vue`、共享 Office IO 装配与依赖锁文件。2026-12-03 统一验证已将 `ExcelWorkbench.vue`、格式刷 UI view reader、`pivot-table-panel-host.ts` 与保护 DTO 协议交接给 Sheets；共享 publication/model-utils 仍由主任务持有。未经交接不覆盖。
- 已协调 TS `domain/model.ts` 的 series `type` / `nameField`、趋势/误差 `seriesName` 与 `rightXAxis`；Rust `chart_options.rs` 同步 typed `name_field` / `right_x_axis`。
- `ChartComputePreparationContext.nativeSourceTrace` 与 `assertChartReadPermission(workbook, chart, userId, trace?)` 为内部接口；`undefined` 做完整追踪，`null` 仅用于异步追踪前的早期宿主/范围检查，已编译 trace 用于当前版本 continuation。禁止把 `null` 用作最终权限批准。
- 本续批新增内部 `ChartComputePreparationContext.assertNativeSourceRead`；共享引擎由主任务增加 `createFormulaExpressionSession`、`readExpressionReference` 的显式地址及 `calculatedCells`。公共 Facade、模型 schema、命令 ID 与 Worker/WASM 协议未变。

## 本续批验证状态

本续批初始开发收口时运行测试、类型检查、前端构建、Rust/WASM 检查、dev、浏览器、Office 往返和性能基准均为 0，这是进入统一验证前的历史状态。主任务现已进入统一验证，Sheets 最新定向证据见 [2026-12-03 统一验证续接记录](SHEET-unified-validation-2026-12-03.md)：按文件去重的 64 个单元/契约文件、1935 个用例通过，另有实际工作台及组件定向浏览器回归。大范围格式刷、全项目检查、Office 全样本及性能仍继续处理，未验收项保留在完整范围内。

统一验证续批已收尾真实数字格式异步回执、打印保存通知、大纲切表契约、透视 no-op 回执和实际 owner/command 延迟夹具。打印 9 个 controller/6 个正式浏览器、大纲 6+1 个独立场景、透视原 206 项的 155+49+2 个不同批场景、number/range 原 69 项的 66+2+1 个跨批场景均有通过证据，不虚报为同次全量报告。新增透视提交回执 8/8、保护 JSON DTO 与 host 15/15 通过，standalone worksheet 创建/删除/undo/redo/Canvas 焦点最终单项通过，source tsconfig 类型检查退出 0。完整 Office/IME/大样本性能仍未验收。最新原始报告、未选中范围和遗留失败见上述续接记录。

2026-12-03 初始收口静态检查：5 个图表生产文件和 1 个 JS 草稿共 6 文件，`scripts/validation/implementation-static.mjs` 检查语法及 83 个相对模块引用，失败 0；当时新增草稿 `node --check` 和持有文件 `git diff --check` 通过。2 份 Sheets 文档的 64 个本地链接均存在。当时草稿为 20 个 test 声明 / 23 个展开场景，未运行；这些历史结果仅为只读语法/引用/文档检查。后续真实测试结果按上述统一验证记录及原始报告核对，不把静态检查写为行为验收。
