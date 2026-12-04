# 实现交接与历史验证汇总

2026-12-04 实现续接：[分列高级导入选项](SHEET-02-selection-editing.md#sheet-text-to-columns-onlyoffice-2026-12-04)已补生产链路；[WASM 全范围核查](COMMON-11-wasm-performance.md#wasm-onlyoffice-review-2026-12-04)修正复制统计与 detached buffer 检查。Docs 字号、大小写和表格坐标亦有新修改。所有本批测试草稿和运行验收后置，历史通过结果不覆盖这些修改；ONLYOFFICE 全量对照及剩余实现继续推进。

整理：2026-12-04。最新执行目标见 [ONLYOFFICE 功能对照](../ONLYOFFICE_FEATURE_PARITY.md) 和 [项目开放配置契约](../../PROJECT_EXECUTION_STANDARD.md#office-extension-contract)。原共享/Sheets/Docs 三份交接合并于此，保留原日期、来源、接口和真实验证结果。

下文“已进入统一验证”“本轮已验证”等文字仅属于各节记录的历史版本。当前安排是先完成已有能力纠错及全部实现，再统一测试；历史通过结果不覆盖新目标或在途修改。65 组仍为原 Univer 范围，不能当作 ONLYOFFICE 全量功能数。

- [共享交接](#common-readiness)
- [Sheets 交接](#sheet-readiness)
- [Docs 交接](#doc-readiness)

<a id="common-readiness"></a>

<a id="common-readiness--共享能力实现收口与统一验证交接"></a>
## 共享能力实现收口与统一验证交接

2026-12-03 最新续接已锁定本批生产实现并恢复[统一批量验证](COMMON-unified-validation-2026-12-03.md#final-batch-2026-12-03)。新增共享模型/命令/视口及合并格选区见 [图表页](SHEET-22-chart-editing.md#chart-sheet-page-2026-12-03) 和 [合并格修复](SHEET-02-selection-editing.md#imported-merge-selection-2026-12-03)；[原生 XLSX chartsheet](SHEET-29-native-charts.md#native-chart-sheets-2026-12-03) 的读写、主图重建、保护守卫和扩展资源闭包已接，Docs 五边/相邻边框同批交接。原生密码解锁和未映射扩展交互等实际开发边界仍按专题保留；不能沿用历史“尾项已全部落盘”作为完整功能结论。新增代码以此次匹配产物及验证报告为准。

更新：2026-12-03。固定基线 Univer v1.6.0 / `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。
本表与 [Sheets 30 组](#sheet-readiness)、[Docs 23 组](#doc-readiness) 合为原完整 65 组责任表。
全部仍为未验收；“已接”仅说明当前生产调用链存在，不表示完整公开行为和组合验证通过。
旧专题中的待实施文字必须与最新代码及续节结合阅读，不能把过时缺口重新开发。

| ID | 当前生产链路及本次核实 | 实际开发收口 / 统一验证工作 |
| --- | --- | --- |
| COMMON-01 | 同一应用壳、Sheets / Docs、Ribbon、Canvas 和各产品 Footer；完整 palette/highlight、Facade 四个主题方法及独立挂载的自身 token 已接，见[主题专题](COMMON-01-02-workbench.md#workbench-full-theme-2026-12-03) | 实际明暗/完整自定义主题/RTL/窄屏/焦点/IME 与双后端组合待回归，不能由无固定 hex 判定验收 |
| COMMON-02 | 统一 command/mutation/operation、菜单和 Facade；本轮补[公开剪贴板 API/四事件](SHEET-08-clipboard-ui-2026-11-22.md#sheet-clipboard-public-facade-2026-12-02) | 新核对接口与历史 API 清点分开；取消、observer 异常、参数/权限重入及入口一致性待测，其余未核实 API 不宣称已齐 |
| COMMON-03 | 单格/Docs 输入会话、逻辑选区、共享历史、系统/portable 剪贴板；实时嵌入捕获和远程附件准备已有调用 | 新增纯 HTML 读取/取消草稿未运行；图片文件实际解码、系统激活、真实 Windows IME、跨簿资源/剪切与导航仍需完整矩阵 |
| COMMON-04 | ConfigProvider、Ant locale/token、方向/地区与字体；纯 Canvas 引擎由宿主传主题 DTO | 本轮 Vue/CSS 界面颜色迁移已落；打印纸张及作者内容色保留。字体/RTL/shaping、主题切换不改内容及 Teleport 作用域待验收 |
| COMMON-05 | 领域/公开快照、输入归一化、原子候选、内容历史/savepoint；修复 outline 常量导入 | [共享保存捕获](COMMON-10-embedded-unit-workbench-2026-11-30.md) 与新字段/资源须统一内部、公开、Office 重开；旧报告不覆盖新代码 |
| COMMON-06 | 范围/story/对象保护、服务端授权、provider 交集及权限变化广播已接 | 双身份、复制来源/异步撤销、对象尾部/多范围及服务重启继续回归，不能由 UI disabled 验收权限 |
| COMMON-07 | ntex/SQLite、确认日志、离线队列/重连、changeset 重基、presence 与评论，见[协作专题](COMMON-06-07-collaboration.md) | 结构/文本/资源并发和重放按真实双客户端验证；原子附件创建新增 SQL 中途失败/幂等/重启草稿，未运行 |
| COMMON-08 | 持久版本、快照/日志、历史查询与隔离 viewer 已存在 | 恢复广播、分页边界、历史媒体拥有者及服务重启按[版本专题](COMMON-08-09-history-comparison-2026-11-30.md)验收 |
| COMMON-09 | 语义比较、定位和恢复、Facade compareUnitData / prepareUnitComparison 已接 | 复杂资源/文本/结构和权限差异、恢复新版本与真实编辑器定位待测，旧 Office 结果不外推新模型 |
| COMMON-10 | 实时/快照嵌入、子工作台、lease、保存捕获、DOCX/XLSX carrier、原生 OLE/普通附件已有生产模块 | 本轮 HTML/远程附件复用已有捕获；原生 occurrence 名称/onlineUnit、link-only、跨 story、离线 Office 激活与来源 proof 组合仍需样本和验收 |
| COMMON-11 | WebGPU/Canvas2D、四 WASM、预算/取消/lease 已接；12-02 [定向打包](COMMON-11-wasm-performance.md#wasm-build-repair-2026-12-02)是历史验证。DrawingML 效果 Worker 已接四个 Rust 效果模块；迷你图新增分块 Rust/Worker 任务和宿主接线 | 当前新协议须统一重新生成匹配产物。完整分页 Worker 已调用同一完整布局；字体往返/过期/主线程、取消和内存仍需真实测量，不能把历史构建外推到本批 |
| COMMON-12 | 媒体/OPC 来源、附件目录、几何/剪贴板依赖、原生 shape/chart/group/SmartArt 与共享 registry 已存在；图表主题消费者与 Docs effect Worker 生产链已接 | 组合效果、复杂来源 proof、结构变换、Office 外部改写与大样本预算继续验收；保留 XML 不替代绘制 |

<a id="common-readiness--当前源码证据与进入统一验证的条件"></a>
### 当前源码证据与进入统一验证的条件

- `features/document/layout/document-text-preparation.ts` 的 `layoutModel` 在 Worker 可用时使用 `DocumentPaginationClient`；`document-pagination.worker.ts` 调用同一完整 `layoutDocumentCooperatively`，主线程提供真实度量。无 Worker 时才走同引擎本线程路径。不能继续把旧“完整分页 Worker 尚未接入”当现状。
- `services/office-server/src/store_attachment_creation.rs` 在同一 SQLite transaction 插入模型、初始快照、二进制与引用；`store_attachment_creation_tests.rs` 新增真实 SQL trigger 中途失败、重启和重试冲突草稿，未运行。
- Netlify 当前只配置示例静态站点；协作服务继续通过工作台连接，不把静态托管表述为服务端已部署。

两产品与共享模块的确认开发尾项已落盘，2026-12-03 进入统一验证；未核实的边界保持完整范围，由真实验证继续确认和修复。先生成匹配四 WASM，再按类型、合同、Rust/browser 绑定、前端构建、真实交互、Office、双客户端与同数据集性能执行，见 [本轮执行记录](COMMON-unified-validation-2026-12-03.md)。一个构建、接口数或文件数不证明全部功能完成。

<a id="sheet-readiness"></a>

<a id="sheet-readiness--sheets-实现收口与统一验证入口"></a>
## Sheets 实现收口与统一验证入口

更新：2026-12-03。固定参考为 `E:\rust_test\univer` 的 v1.6.0 / `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。复用 [既有顶部入口清点](SHEET-RIBBON-SOURCE-INVENTORY-2026-11-21.md) 和 [完整功能责任图](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture)，本续批不重新计数按钮。全部 30 个 Sheets 功能组保持 **未验收**。

本表是当前实现交接台账，区分已存在的生产链路、已确认的开发缺口与仅待运行验证。未在本续批持有模块内重新确认的旧专题缺口，不凭历史文字推断仍缺，也不宣称已闭环。跨模块事项由主任务核对共享实现；例如旧打印专题的“独立 PDF 未实现”已有 `crates/office-writer/src/pdf.rs` / `pdf_wasm.rs`，需验收实际调用链，不能继续把旧句子当当前无实现证据。

<a id="sheet-readiness--30-组交接"></a>
### 30 组交接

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

<a id="sheet-readiness--图表当前确认的开发收口"></a>
### 图表当前确认的开发收口

1. `chart-native-source.ts` 从 canonical helper 的**当前公式**编译引用足迹。2026-12-03 新增 `chart-native-formula-source.ts`，用唯一公式引擎的 `createFormulaExpressionSession/readExpressionReference` 解析 INDIRECT/OFFSET/INDEX、选择分支、名称/结构化引用、导入别名和递归公式；`assertNativeSourceRead` 在动态参数及源值读取前校验 ACL，普通错误仍保留已读足迹。纯算术中继和合并源不再漏掉递归/完整几何；spill 子格检查实际 owner 坐标及当前范围，owner 超出图源也纳入权限。会话实际 `calculatedCells`、稀疏索引、足迹与 trace 共用预算，不调用 finish、不修改模型。服务/Facade/打印守卫沿已有 revision/signature/user 边界；运行待验收。
2. `chart-record-visibility.ts` 的逐系列 `hiddenPoints` 已进入 projection、zero normalization、aggregation/Top-N 与统计准备；`chart-input-preparation.ts` 显式阻止隐藏点被零值策略恢复。原生 helper/cache 的完整 Office 样本与结构变换仍待验收，不再将上述生产链路记为尚未实现。
3. `rightXAxis` 已接 TS/Rust、parser/writer、layout/draw/pointer、Ant 设置面板与 public config；`chart-x-axis.ts` 有混合 category/scatter 轴选择。各系列类别/typed `nameField`、23 类组合 type、趋势/误差 source selector 同属已有生产实现；独立 `catAx`/`valAx` 的复杂组合与 Office 轴交叉语义仍需实际文件验收。
4. `chart-date-axis.ts` 已保存各系列独立 `categoryDateValues`，并从全系列日期联合范围确定轴边界，未将所有 X 值替换为第一类别列。该链路与日期系统、隐藏点和逆序组合待验收。
5. `chart-3d.ts` 已按系列 descriptor 区分真实挤出与 depth=0 的平面系列，混合 2D/3D 已有实现、待验收。[Office path/radial gradient 与独立 patterned line](SHEET-29-native-charts.md#path-stroke-paint-2026-12-02) 已有 typed 领域、Ant 属性、共享 Canvas/WebGPU 几何、ECharts 共享桥及 Rust 读写。2026-12-03 复核现有 `chart-gradient-space.ts/chart-gradient-geometry.ts` 已实现 tileRect、相邻翻转和 scaled=false，继承 `chart-gradient-tiles.contract.test.js`；旧“tile/unscaled 未实施”不再作为当前开发缺口。部分 fill bounds、复杂 shape 与独立 Office 视觉仍须实际验收，公开 word/graph 流图样式不冒充 Office 原生路径类型。
6. `chart-candidate-transaction` 已有单次发布、undo/redo 与源变更拒绝草稿。2026-12-03 `chart-source-import.ts` 保留 helper 角色，旧 bindings 仅留来源；将 spill anchor/完整 footprint 加入同一依赖闭包和 ACL，重映射 owner sheetId，复制后复用同一来源追踪。新增 [native source 合同草稿](../../packages/office-studio/tests/chart-native-source.contract.test.js) 覆盖动态/递归/权限/地址/隐藏/数组/复制及内部重开；实际 canonical helper→源编辑→重算→chart→历史→Office 保存重开的完整样本仍需统一验收。无表头、行/列/disjoint、重复 Y、多级类别、多 bubble/custom-error/book-qualified cache 按各自来源合同验证，不将普通候选或 JSON 重开草稿当 Office 原生闭环。

<a id="sheet-readiness--持有文件与接口"></a>
### 持有文件与接口

- Sheets 持有 `src/features/charts/**` 的独立 engine/service/layout/draw、`workbookChartNativeData.ts` / `workbookChartNativeSource.ts` / `workbookCharts.ts` / normalizer 图表调用、独立 native chart parser/writer 文件与图表草稿、本台账及 Sheets 专题证据。
- 主任务持有 `parser.rs`、Rust `model.rs`、`sheet_shapes.rs`、`document_shapes.rs`、共享 drawing/OPC/OLE/附件、`SpreadsheetCanvas.vue`、共享 Office IO 装配与依赖锁文件。2026-12-03 统一验证已将 `ExcelWorkbench.vue`、格式刷 UI view reader、`pivot-table-panel-host.ts` 与保护 DTO 协议交接给 Sheets；共享 publication/model-utils 仍由主任务持有。未经交接不覆盖。
- 已协调 TS `domain/model.ts` 的 series `type` / `nameField`、趋势/误差 `seriesName` 与 `rightXAxis`；Rust `chart_options.rs` 同步 typed `name_field` / `right_x_axis`。
- `ChartComputePreparationContext.nativeSourceTrace` 与 `assertChartReadPermission(workbook, chart, userId, trace?)` 为内部接口；`undefined` 做完整追踪，`null` 仅用于异步追踪前的早期宿主/范围检查，已编译 trace 用于当前版本 continuation。禁止把 `null` 用作最终权限批准。
- 本续批新增内部 `ChartComputePreparationContext.assertNativeSourceRead`；共享引擎由主任务增加 `createFormulaExpressionSession`、`readExpressionReference` 的显式地址及 `calculatedCells`。公共 Facade、模型 schema、命令 ID 与 Worker/WASM 协议未变。

<a id="sheet-readiness--本续批验证状态"></a>
### 本续批验证状态

本续批初始开发收口时运行测试、类型检查、前端构建、Rust/WASM 检查、dev、浏览器、Office 往返和性能基准均为 0，这是进入统一验证前的历史状态。主任务现已进入统一验证，Sheets 最新定向证据见 [2026-12-03 统一验证续接记录](SHEET-unified-validation-2026-12-03.md)：按文件去重的 64 个单元/契约文件、1935 个用例通过，另有实际工作台及组件定向浏览器回归。大范围格式刷、全项目检查、Office 全样本及性能仍继续处理，未验收项保留在完整范围内。

统一验证续批已收尾真实数字格式异步回执、打印保存通知、大纲切表契约、透视 no-op 回执和实际 owner/command 延迟夹具。打印 9 个 controller/6 个正式浏览器、大纲 6+1 个独立场景、透视原 206 项的 155+49+2 个不同批场景、number/range 原 69 项的 66+2+1 个跨批场景均有通过证据，不虚报为同次全量报告。新增透视提交回执 8/8、保护 JSON DTO 与 host 15/15 通过，standalone worksheet 创建/删除/undo/redo/Canvas 焦点最终单项通过，source tsconfig 类型检查退出 0。完整 Office/IME/大样本性能仍未验收。最新原始报告、未选中范围和遗留失败见上述续接记录。

2026-12-03 初始收口静态检查：5 个图表生产文件和 1 个 JS 草稿共 6 文件，`scripts/validation/implementation-static.mjs` 检查语法及 83 个相对模块引用，失败 0；当时新增草稿 `node --check` 和持有文件 `git diff --check` 通过。2 份 Sheets 文档的 64 个本地链接均存在。当时草稿为 20 个 test 声明 / 23 个展开场景，未运行；这些历史结果仅为只读语法/引用/文档检查。后续真实测试结果按上述统一验证记录及原始报告核对，不把静态检查写为行为验收。

<a id="doc-readiness"></a>

<a id="doc-readiness--docs-实现收口与统一验证交接"></a>
## Docs 实现收口与统一验证交接

日期：2026-12-03，续接 2026-12-02 实现清单。固定参考：Univer v1.6.0 / `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。

本清单续接现有实现与 [2026-12-01 真实验证报告](DOC-unified-validation-2026-12-01.md#当前缺口分类docs-合同与嵌入续接后)，不重新统计入口，不用历史通过数覆盖本轮改动。已进入统一验证；最新图片、清单、本地只读嵌入、注释、主题、物理页尾与正文注释引用的真实结果见 [2026-12-03 报告](DOC-unified-validation-2026-12-03.md)。独立 Word 矩阵继续修复和验收；23 组完整范围不变，各组仍缺完整组合验收。这不代表全部公开参数、Pro 和 Office 组合已经验收。

本轮静态检查、定向 Vitest、真实浏览器和原生 Rust 水印合同已执行，具体日志见下表。最终匹配 WASM 重建、全局类型/构建由主任务统一收口；Docs 真实 Word 水印矩阵及保存重开继续执行，性能尚未验收。真实 Windows IME、明暗主题/焦点、RTL、WebGPU/Canvas2D、权限、撤销重做、内部保存重开和独立 Office 重开仍按全局标准执行；浏览器模拟组合事件不代替操作系统输入法验收。

<a id="doc-readiness--docs-unified-regression-2026-12-03"></a>

<a id="doc-readiness--2026-12-03-本轮真实回归结果"></a>
### 2026-12-03 本轮真实回归结果

| 执行范围 | 实际结果与日志 | 证据边界 |
| --- | --- | --- |
| 本轮已知 Docs 合同失败回归 | 12 文件，273 / 273 通过；[日志](../../test-results/docs-unified-2026-12-03/docs-final-failures-regression.log) | 本轮失败文件定向回归，不能作为 23 组完整验收 |
| TOC、嵌入、打印定向 | 10 文件，250 / 250 通过；[日志](../../test-results/docs-unified-2026-12-03/docs-toc-embedded-print.log) | 与上一行有重叠，新增祖先 ACL、重复 hydration、样式映射也通过，不累加通过数 |
| Docs 工作台浏览器 | 6 / 6 通过；[日志](../../test-results/docs-unified-2026-12-03/docs-browser-final.log) | 真实 Canvas / Ant 控件、选择、组合事件单历史、粘贴、图片、表格和右键；不代替真实 Windows IME、所有主题/后端组合 |
| 原生水印家族 | 43 / 43 通过，exit 0；[日志](../../test-results/docs-unified-2026-12-03/watermark-family-verified.log) | 完整 native inverse、来源 freshness、空页、结构、两类 note、无文本表格及单一控件合同；不代替 Word 重排和字段更新 |
| 原生链接/书签事件顺序 | 1 / 1 通过；[日志](../../test-results/docs-unified-2026-12-03/page-flow-hyperlinks.log) | 已包含于原生家族，不额外计数 |

本轮生产修复包括 TOC 来源/祖先缓存事务与删除来源证据、story 格式/空字段缓存、note 纯结构的真实编辑入口、特殊字符后续输入状态和 page-flow 完整来源 proof。空 TOC 二次更新同时断言 `plan.changed === false` 和完整模型不变；执行 helper 的成功布尔值不用于替代 no-op 内容断言。原生 sanitized 结果与无水印 writer baseline 的完整 main-part signature 比较，第二节继承时物化的三份 story 引用随逆变换移除；不要求生成引用留下。

`docx_watermark_page_flow.rs` 将 `word/settings.xml` 纳入既有完整 native signature freshness 依赖，mixed content/comments/PI 外部改写合同仍严格拒绝。无文本表格投影从真实 original 子树计算派生 drawing ID，完整 inverse 一并消费派生 proof；草稿继续断言每份当前 drawing、恢复后的物理布局和原始行高/分页符，不放宽 parser 的 stale-source 守卫。四份最终 WASM 重建后再执行生产浏览器导出，旧 WASM 不作为本次 Rust 修改验收证据。

| ID | 现有真实链路与本轮变化 | 仍需实现 / 当前归属 | 本轮与剩余组合验证（分项结果见上） | 接口变化 |
| --- | --- | --- | --- | --- |
| DOC-01 | 文本/段落/节与原布局引擎；`document-text-preparation.ts::layoutModel` 已在有 Worker 时调用 `DocumentPaginationClient`，`document-pagination.worker.ts` 实际执行完整 `layoutDocumentCooperatively`；无 Worker 才使用同引擎回退 | 未发现需要另建分页 Worker 的开发项；原生源段落身份仍是权威 | 完整布局/字体/bidi/shaping、长文档取消/过期、UTF-16/RTL 命中、首屏、传输与峰值内存 | 沿用唯一完整布局任务协议，不再新建简化引擎 |
| DOC-02 | 局部字符/段落格式、typing marks、清除/继承已接命令与历史 | 本轮未发现新开发项 | 输入会话与混合选择、清除/继承、主题/IME、Office 格式重开 | 无新增 |
| DOC-03 | 分节/非等宽栏、有效 story、字段更新；奇偶空白页新增完整原生投影与逆恢复 | 原生 story 的媒体/图表/组合来源 proof 由主任务收口 | odd/even/nextPage、逻辑页号重置、三类 header/footer 关联与外部改写拒绝 | watermark blankPages 与 page-flow 来源扩展；story 变更由主任务协调 |
| DOC-04 | 大纲/折叠；完整 TOC 的样式/TC/SEQ 来源与真实书签，页码格式和 page-only 更新已接；`documentTocPageResultField` 已检查 `metadata.source.nestedInInstruction`，所有页结果消费共用该过滤 | 原 visible-result 开发项已在当前生产链落盘；未发现需重复实现的入口 | `\\t/\\f/\\l`、Roman/alpha/ordinal/relative/picture、嵌套 instruction 与结果、删除源/ACL/单历史/重开 | 内部 `documentTocPageResultField`，公开签名不变 |
| DOC-05 | 列表/复选、嵌套、继续/重启及原生编号来源链已存在 | 本轮未发现新开发项 | 段落分页首段保编号、续段不重复编号；Word 重开 | 无新增 |
| DOC-06 | 真实格模型、合并/嵌套/跨页；source cursor 写完整 native table fragments；current-row cell SDT 唯一 ID、cursor 所属和跨 vMerge 完整标题范围已接；真实无文本 cursor 和 single-owner 标题 bookmark/REF 已接；本轮结构留白追加完整 sourceHeight 与连续 consumedHeight 切片 | 已确认的 table/结构留白映射尾项已落盘，进入统一验证；不能由原 remap 重配 ID 推断绑定也安全 | 多格/纵向合并/嵌套/同行多次分页/重复标题、行高/结构留白续页、唯一 ID/绑定、实际 REF 更新和完整 native inverse/stale-source | PageAnchor.blockKind 扩展 table/structure；tableContinuation 的 sourceHeight 保留同一布局测量来源 |
| DOC-07 | 图片/裁剪/旋转/环绕/替换、来源与关系链已存在 | 本轮未发现新开发项；原生 story proof 归主任务 | 正文/格内/notes/stories、编辑后原生关系、独立 Word 改写 | 无新增 |
| DOC-08 | 真实链接与独立书签、范围变换、跳转/历史/写出已存在；TOC 使用同一 officeBookmarks | 本轮未发现新开发项 | TOC 来源书签改名/删除、同范围书签、跨表格源与原生目标跳转 | 无第二书签权威 |
| DOC-09 | 全文/story/table 搜索与替换、索引/定位/权限已存在 | 本轮未发现新开发项 | 跨 story/表格、过期结果、replace-all 单历史与受保护源 | 无新增 |
| DOC-10 | 文本锚点、回复/解决与持久评论服务已接；TOC 编辑复用锚点变换 | 本轮未发现新开发项；服务统一验证归主任务 | nested PAGEREF 下标题/页码独立锚点、并发/离线/重连/重启 | 无新增 |
| DOC-11 | 十类控件、属性/锁/父导航、整表/格内 SDT、原生部件库已存在；unbound inline 文本 SDT 可分片；conditional header 已用源书签与 IF/PAGE/PAGEREF 将水印留在完整 bound/atomic/repeating 控件之外；整表归属包含 binding 字段存在和 docPartObj；空片卸壳及单一原值 bookmark/REF 标题显示已接 | 已核实的 single-owner carrier 与 REF 投影已落盘；剩余拒绝场景列入统一组合验证，本轮没有新增确认的未接合法场景，不能将拒绝或 offset0 算完成 | inline/cell/row/repeated-header 唯一 ID、锁/绑定不丢失、REF 源范围/缓存与更新、条件页域、部件/主题/媒体组合独立 Word 重开 | 原值 REF 书签与 PAGEREF 物理 carrier 分开；派生 unbound fragment ID 共用 native allocator，不新建控件权威 |
| DOC-12 | 原生 footnote/endnote 引用、story、编号、分隔与布局已存在；真实 table/break/structure 来源均按 note host 保留；separator/continuationSeparator/continuationNotice 的真实 invocation 追加 sourceNoteId，分隔独占页引用普通 note 的实际 source 和实测页差 | 已确认的两类 note 无文本与分隔页来源尾项已落盘，进入统一验证；inspection 页继续明确拒绝 | PAGE/PAGEREF 更新与 Repaginate 后真实 note/超长 special story 物理页矩阵、重复标题与留白，原生引用/字段/bookmark 保真；实测页差和缓存页码不能代替 Word 验证 | noteDecorationSource 携带 sourcePageIndex/sourcePageNumber 与物理/逻辑页差；条件页眉分开保存源缓存和目标缓存 |
| DOC-13 | Code 语法/编辑/源文本、真实 tab 度量及原生 Code 链已存在 | 本轮未发现新开发项 | 原生 Code 跨页、bar/decimal/RTL/软硬换行、字段事件和重复页眉 | 无新增 |
| DOC-14 | 原块级 2–5 栏与节栏分离，非等宽与原引擎 source suffix 均衡已存在；已消费完整分页 Worker | 本轮未发现新开发项 | 同物理页跨栏不产生多余 watermark cut、容器/对象参与均衡、Office 重开 | 不增加第二分页引擎 |
| DOC-15 | LaTeX 编辑/测量/Canvas 及原生 OfficeMath 读写已存在 | 本轮未发现新开发项 | 行内/块级/嵌套容器与 notes/stories、字体/错误/原生重开 | 无新增 |
| DOC-16 | Quote 原生结构容器、进入退出/删除/粘贴/保存已存在 | 本轮未发现新开发项 | 容器内 TOC 源、字段/书签/SDT 跨页 inverse、Office 重开 | 无新增 |
| DOC-17 | Callout 图标/色彩/内容与 Canvas/Ant 属性/持久化链已存在 | 本轮未发现新开发项 | 嵌套表格、页流/TOC 源、主题与独立 Office 重开 | 无新增 |
| DOC-18 | 形状/连接器/组/SmartArt、原生 WPG/原生 chart merge 已存在；HEAD 已接 DrawingML graph 的 Rust 像素计算、Worker、异步 raster 和 Canvas 呈现 | 原生 story image/chart/group proof 由主任务收口；本轮没有确证需重做的效果 DAG 接线缺口 | 根/嵌套组、跨 story、混合图表/SmartArt/嵌入、效果组合/取消/预算/独立 Office 和第三方改写 | 共享 proof 接口归主任务；效果像素算法仅 Rust，传输/呈现成本分别计量 |
| DOC-19 | Docs 图表 theme 作者值、patch/历史、资源共享、Canvas/print/export 已接；[主题专题证据](DOC-19-charts.md)已补，本轮图表主题合同已通过定向回归 | 本轮未发现需重复开发的 Docs 主题链；共享图表引擎仍由 Sheets/主任务协调 | 已通过合同见本轮日志；完整主题/同图多drawing/独立 Office 与复杂 native chart 组合继续验收 | author.theme 与 public style.theme，运行注册不进入内容历史 |
| DOC-20 | 文本/图片水印、透明度/范围；native DML、普通段落/table/奇偶空白页、conditional header 和 guarded inverse 已落盘；本轮显式 break/冗余 page-section 复用、结构 minimum 留白、noteDecoration-only 来源已接；共享效果 DAG 的真实 Rust/Worker/raster 链已在 HEAD | 已确认的水印开发尾项已落盘，进入统一验证；复杂 retained/native-source 与来源组合仍须证据，不能将 retained source 或 unprojectedPages 为空算完成 | 条件域/锁定 INCLUDEPICTURE/Word 更新重排、逻辑页号重置、源映射生成顺序、Strict 真实文件、empty/break/structure/note 组合；完整 native inverse/stale-source、效果 DAG 与大样本 | breakSource/structureSource/noteDecorationSource、Continuation.sourceHeight 与源/目标条件缓存扩展；预算独立 |
| DOC-21 | 同一布局场景、字体/媒体准备及真实打印输出已存在 | Rust PDF 与公共命令入口由主任务收口 | 页范围/纸张/边距、全 story/note/图形、WebGPU/2D 几何及真实 PDF | PDF/Worker 协议归主任务 |
| DOC-22 | DOC/DOCX/已有 ODT 读取、真实 DOCX 写出和源保留已存在；新增 watermarks/table/empty-source/flow guarded reopen | 本轮已确认的原生来源映射按 DOC-06/11/12/20 落盘，统一验证修复归 Docs；共享 story/嵌入由主任务负责 | fresh 和 external-stale ZIP、完整 Writer→Parser→Word→Parser、public/internal snapshot | page-flow sidecar 版本1扩展，未知或不匹配的 source 不逆恢复 |
| DOC-23 | 八项真实文档/选区统计、完整分页 Worker 的阶段进度/取消/过期守卫已接生产 | 本轮未发现需要另建 Worker 的开发项 | 真页数/选择统计、长任务实测、关闭/替换文档与取消、传输与峰值内存 | 跟随唯一完整布局任务协议 |

<a id="doc-readiness--本轮明确开发项"></a>
### 本轮明确开发项

当前 Docs 独占 `features/document/**` 中本轮布局/水印、Docs 测试和专题证据。主任务已授权交接本轮 empty-source 的 `docx_watermark_page_flow.rs`、`docx_watermark_table_flow.rs`、`docx_watermark.rs`、`docx_watermark_conditional_header.rs`、`docx_structures.rs`、两个新增 flow 模块与 `docx.rs` 的 break/prepare_physical 接线区域；现有在途内容保持。native DML、效果内核、公共 page-flow、story/native-source、normalize baseline、PDF、共享布局协议及 DocumentCanvasViewport.vue 仍由主任务协调，Docs 不覆盖。

1. `docx_watermark_table_flow.rs::split_current_row` / `repeated_header` 与 `docx_watermark.rs::validate_table_cursor` 已实现 current-row cell SDT 唯一 ID、cursor 所属和跨 vMerge 完整标题范围，旧在途项改为组合验收。2026-12-03 复核确认原 `remap_repeated_identities` 重配所有 SDT id、复制 `dataBinding`，不能沿用“原 remap 已拒绝”的摘要假定；主任务随后已接 [docx_watermark_repeated_controls.rs](../../crates/office-writer/src/docx_watermark_repeated_controls.rs)，以原 owner 内成对 bookmark 和 dirty REF 字段派生完整重复显示，原 SDT/绑定/重复 owner 留在首片，源 markers 随真实 table replacement 逆恢复。当前进入组合验收。DOC-04 visible-result 过滤也已由 `documentTocPageResultField` 接到完整更新、page-only 与来源书签，不能重复列为未实现。
2. `docx_watermark_conditional_header.rs` 已实现真实源边界书签、IF/PAGE/PAGEREF 及锁定 INCLUDEPICTURE，不拆分完整 bound/atomic/repeating SDT 或 note。已核实的 single-owner carrier 选择与 REF 投影已接；`duplicate_wrapper` 的拒绝分支和 conditional carrier 是不同路径，剩余调用场景列入统一组合验证，本轮没有新增确认的未接合法场景。
3. 无新文本的正文/footnote/endnote 表格续页已通过真实 cursor 接到原生分片与条件书签；其后的实际 break、contentComplete 结构留白和 noteDecoration-only 页已在 [空页来源专题](DOC-20-21-watermark-print.md#doc-20-empty-source-pages-2026-12-03) 接齐本轮确认的尾项。不得沿用旧 `continuationOnly` / `noNativeTextAnchor` 标签笼统推定 note 缺失或把 offset0 当 PAGEREF 证据；源组合、完整 native ID 生成顺序及真实 Word Fields.Update / Repaginate / PAGEREF 仍未验证。
4. Strict DML、富文本/继承、warp、tile/path gradient 和效果图 schema/Rust IO 已有新生产代码，旧“全部未映射”记录不再适用。HEAD 已有 `DocumentShapeRasterOwner → renderSheetShapeRasterAsync → applyDrawingMLEffectRaster → OfficeComputeClient → compute.worker → create_drawingml_effects` 的真实链；Rust 编译命名引用/依赖顺序、拒绝循环并执行像素算法，Worker 分步让出、取消、上下文校验、独立输出和 finally 释放已接。本轮只读检查未发现需重复开发的接线；复杂 retained 分支、组合/Office 效果及端到端大样本仍待验收。
5. 真实 ZIP、nested PAGEREF/ACL/删除源草稿及 DOC-04/19/20 证据已补；草稿未运行。无文本 table Rust ZIP 草稿八条，本轮新增 empty-source Rust ZIP 九条及 JS 十二声明/十八展开；包含完整 source/inverse、单一控件、物理页差与外部改写断言。4096 page objects/patches 等有界拒绝和大样本性能必须单独验收。

本清单随已核实的开发项及时更新；最终统一验证失败需要修改生产代码时，状态仍区分“开发未完成”和“实现已接、待验收”。

<a id="doc-readiness--2026-12-03-docs-水印续页收口"></a>
### 2026-12-03 Docs 水印续页收口

[水印专题](DOC-20-21-watermark-print.md#doc-20-table-continuation-2026-12-03)记录本轮三个生产文件、无文本续页 table DTO 与 native 交接边界。`document-watermark-page-anchors.contract.test.js` 为十个声明、十四个展开草稿，覆盖普通 sibling 与绑定/原子/重复控件、空 binding/部件库、嵌套/行控件、行高留白真实计划、两类 note/重复标题、同页跨栏及陈旧来源。没有执行草稿或任何运行验收；原生分片、Word 页定位及效果 DAG 收口后统一验证。

本轮前端只读检查为五个 TS/JS 脚本、44 处相对引用、三份专题/清单的 73 个本地链接、一个新增显式锚点、三个固定上游来源路径，失败零；diff 检查通过。五脚本包含既有图表主题草稿的静态复核，未执行任何测试、类型检查或产物生成。

追加 [document_watermark_textless_table_tests.rs](../../crates/office-parser/src/document_watermark_textless_table_tests.rs) 的八条 Rust ZIP 草稿，并仅在父 page-flow 草稿末尾挂模块。覆盖真实 table blockKind/cursor、300px 行按累计 100/220px 切成 100/120/80px、exact/atLeast、条件书签位于 pageBreakBefore carrier、整表/物理 cell/row 的绑定 SDT 在首片或末片保留单一原身份、绑定/原子/重复标题的单一身份与绑定、dirty REF 的实际名称/成对源范围/完整 cache、footnote/endnote 与完整 vMerge 标题、外来地址/未测量边界及 source/header 外部改写拒绝整份 inverse。REF 读取兼顾 fldSimple 的 w:instr 与原生 instrText，不将原值范围书签当作 PAGEREF 物理页书签。完整原始表格/控件注册、样式和必要 customXml 与 baseline 进行真实逆投影比较；Rust 函数内循环不另计为额外测试。新增文件已使用 rustfmt 格式化和只读语法读取，草稿执行为零。

效果接线的十一处已跟踪文件经 `git diff --quiet HEAD -- <paths>` 确认与 HEAD 相同，既有两个合同文件不算本轮新增实现。证据路径为 [Docs raster owner](../../packages/office-studio/src/features/document/shapes/document-shape-raster.ts)、[共享效果 raster](../../packages/office-studio/src/features/sheet-shapes/drawingml-effect-raster.ts)、[Worker](../../packages/office-studio/src/compute/drawingml-effect.worker.ts) 和 [Rust graph planner](../../crates/office-compute/src/drawingml_effects_plan.rs) / [像素执行](../../crates/office-compute/src/drawingml_effects.rs)。命名引用、循环拒绝、预算、取消及释放的存在只证明生产链已接，不能代替组合效果、独立 Office 或性能验证。

追加静态结果：两个 Rust 文件只读语法通过，新草稿 100 列与空白检查通过；十九个父 helper 引用、一处模块挂载、八条 `#[test]` 声明和三份 Docs 文档的八十八个本地链接/锚点通过，diff 通过。未运行测试、类型、Cargo/WASM、构建、dev、浏览器、Office 或基准，全部新增功能保持未验收。

<a id="doc-readiness--docs-empty-source-static-2026-12-03"></a>

<a id="doc-readiness--2026-12-03-空页来源最终静态交接"></a>
### 2026-12-03 空页来源最终静态交接

[最新水印专题](DOC-20-21-watermark-print.md#doc-20-empty-source-pages-2026-12-03)记录 11 个生产 TS 与 8 个生产 Rust 文件的本轮接线：真实 break 前后页/栏、冗余 page-section 复用、结构 minimum 的 native row/column/测量进度以及两类 note 分隔 invocation。blockKind 扩展 break/structure；新增 breakSource/structureSource/noteDecorationSource，table cursor 增加 sourceHeight；源页和目标页的 conditional cache 分离，非零逻辑页差通过 dirty PAGEREF 算术投影。上述记录属于实现，尚无浏览器或 Office 验收结果。

新增 JS 草稿 [document-watermark-empty-pages.contract.test.js](../../packages/office-studio/tests/document-watermark-empty-pages.contract.test.js) 为 12 声明 / 18 展开，新增 Rust 草稿 [document_watermark_empty_page_tests.rs](../../crates/office-parser/src/document_watermark_empty_page_tests.rs) 为九条。既有 JS page-anchor 草稿十声明/十四展开只做静态复核，父 Rust page-flow 合同只追加新模块挂载。全部新增草稿未运行，不叠加历史通过数。

最终静态检查：13 个 TS/JS 文件、141 处相对引用零失败；10 个 Rust 文件仅使用 rustfmt --emit stdout / skip_children 读取语法，全部通过且不写出。新增 Rust 格式化和 100 列/空白检查通过；AST 核实 JS 十二声明/十八展开，Rust 九条声明。两份专题 104 个本地链接及其中 11 个锚点、实际源码路径、唯一 prepare_physical 调用、两个新生产模块与草稿挂载、diff 检查通过。未执行产品函数、测试、类型、前端/Cargo/WASM 构建、dev、浏览器、Office 或性能；本记录仅对应统一验证开始前的静态交接。

本轮已确认的 Docs 开发尾项已落盘，没有新增确认的未接生产模块；主任务可收口全局清单后进入统一验证。来源组合、nested break/空结构相邻、源映射生成顺序、Word 分页与字段更新、超长 special story/普通 note 页差、真实 Office 往返以及两渲染后端和大样本性能仍未验收，验证失败时继续补实现，不缩减完整范围。

<a id="doc-readiness--2026-12-02-docs-主题静态复核"></a>
### 2026-12-02 Docs 主题静态复核

依据 `docs/llm.md` 的 ConfigProvider / Consume Design Token 说明，复核 51 个 Docs Vue 文件。权限列表/错误、页眉页脚说明、表格属性说明与列表选择器由本地 `theme.useToken()` 或 `useRibbonTheme()` 向弹层内容提供变量，避免 Teleport 依赖外层 DOM。工作台字体、Canvas 背景、页阴影/边界、正文/story 选区、光标、搜索、IME、图形手柄和失败引导经 `DocumentSceneInteractionTheme` 消费宿主 token；选区在白纸上使用主题色半透明覆盖，作者文字和纸张业务颜色保持。

Vue 样式剩余颜色字面量为打印纸张白色；表格/文字/绘图作者值与语法着色另属文档内容。只读 SFC/TS/CSS 与相对引用检查为 51 Vue、52 脚本、51 模板、48 样式、519 引用，0 失败；另 3 个 TS/JS 文件 51 引用静态通过，diff 检查通过。新增 2 条场景 token/作者颜色保留草稿未运行，类型、测试、构建、浏览器、真实明暗主题/IME/打印/Office 与性能均仍后置，不能据此提升 23 组验收状态。

<a id="doc-readiness--2026-12-03-docs-正式生产验证续接"></a>
### 2026-12-03 Docs 正式生产验证续接

已进入统一验证，以上草稿运行零与统一后置是各次静态交接时的状态；当前真实证据以 [2026-12-03 验证报告](DOC-unified-validation-2026-12-03.md) 为准。最新前端四文件 73 / 73、其后 empty-pages 受影响补验 25 / 25、Parser 原生水印家族 52 / 52、Writer note 投影 4 / 4 和 common whole-note 1 / 1 均 exit 0，重叠合同不累加。2026-12-03 15:12（Asia/Shanghai）对应的 [Writer / Parser WASM SHA-256](../../test-results/docs-unified-2026-12-03/docs-watermark-note-projection-wasm.json) 已生成；正式生产浏览器 15 / 15，exit 0，覆盖 Writer→Parser 两次往返。

随后该 15:12 SHA 的真实 Word 16.0 / build 16.0.20625 的 Fields.Update / Repaginate / SaveAs2 与 PDF 均为 12 / 15，exit 1；exact-tall-table、empty-column-minimum 与 footnote-separator 通过。当时 atleast-tall-table 是编辑器 3 页 / Word 4 页，两种 note 手动分页是编辑器 2 页 / Word 1 页；此后的 DOC-06/12/20/21 三项生产修复已接线，等待匹配新 SHA 的正式验收。Word 保存文件的生产 Parser 重开首轮为 0 / 15：均成功解析，但 Word 原生图重写后 strict source 回退，作者 SDT ID、结构和注释 decoration 未通过完整图断言，DOC-22 保存重开仍未验收。

Docs 已接三项 Writer 页流修复，继续负责正式样本和 COM/PDF 复验；主任务收口 Word 原生图重写后的独立来源/资源等价适配，保持原始/current signature 与 native/media/layout stale guard。不能将解析成功、诊断变体页数或与旧 11 / 15 合并的结果写成完整 Office 验收。完整 23 组 Docs/Pro 范围、真实 Windows IME、全部主题/权限/双后端和端到端大样本组合仍须各自证据。

当前新增 [note-break 投影](../../packages/office-studio/src/features/document/watermark/document-watermark-note-break-projection.ts)统一有 / 无水印导出，消费真实 note 列剩余容量；[Writer](../../crates/office-writer/src/docx_watermark_note_break_projection.rs)保留作者 break 并投影两条原生 exact line，完整 note inverse 合并同 owner 子补丁，Parser 不发布普通零规则水印。新前端 19 / 19、受影响五文件 93 / 93、[Writer 最终回归](../../test-results/docs-unified-2026-12-03/docs-note-break-native-contract-final.log) 4 / 4 与 [Parser 最终回归](../../test-results/docs-unified-2026-12-03/docs-note-break-parser-contract-final.log) 3 / 3 均 exit 0，不能与旧 73 / 25 项累加。

atLeast 空续片使用完整上下边框补偿，exact 继续半边框；作者首片与真实内容保持。无作者 header/footer 继续最小合法原生行，恢复 standard footer 的诊断方案已撤回。对应 [table/story 合同](../../test-results/docs-unified-2026-12-03/docs-native-story-table-extents-seventh.log) 5 / 5 已通过。第八 / 九组两类 note × 四纸高 × 一 / 两个 break，各组 Word 与 PDF 作者落页 16 / 16、exit 0；仍为 diagnosticOnly，不更新正式 15 样本状态。新正式 Writer / Parser WASM 尚未重建，需同 SHA 重生成、生产浏览器、Word / PDF 全页及 expectedNoteTextPages、Word 保存文件 Parser 重开后再提升对应验收状态。

多栏正文尾注已按固定上游单栏全宽契约补 [native continuous section 投影](../../crates/office-writer/src/docx_watermark_endnote_sections.rs)，依据同一 section geometry 的真实引用 / suppressed destination，不改正确的 Canvas 尾注布局。全宽 native section 与已有 table / bookmark / blank 投影使用完整 body inverse；普通无水印 Source 不发布空 documentWatermark。TS / Rust 名义尾注表格宽度和共享十一案例已同步，前端两文件最新 [52 / 52](../../test-results/docs-unified-2026-12-03/docs-note-break-columns-contract-third.json)，此前红报告保留。标准 noEndnote late suffix 和完整 settings inverse 的 Writer / Parser 最新合同为 7 / 7、7 / 7，Parser suppression / columns 4 / 4，geometry 8 / 8；旧 Parser 缺诊断失败已回归。Writer 第四轮已实际刷新三栏首段两行和原作者 suppression true / false inverse，7 / 7、exit 0。第十四组旧诊断未保留正文多栏，撤销分栏保真解释；第十八至二十一组失败保留。第二十二组新 18 样本 COM 全通过，PDF 17 / 18，两 / 三栏正文后的尾注整句单行全宽检查通过；唯一剩余是 200px / 两栏 / 双 break 作者裁切。第二十三组 mode14 对照也 17 / 18，且会损失现代 / Pro 能力，明确不用于生产。第二十四组八个 mode15 结构性诊断已生成，COM / PDF 未运行。正式新 WASM、Office / 保存重开、IME、全主题 / 权限 / 双后端与大样本继续推进，不能以诊断代替全部 23 组。

<a id="doc-readiness--2026-12-03-续批canvas-线条与短页尾注未重验"></a>
### 2026-12-03 续批：Canvas 线条与短页尾注（未重验）

- [Canvas 线条](SHEET-02-selection-editing.md#canvas-strokes-2026-12-03)：共享像素裁切与 Docs 屏幕光标、对象、拖动导线、IME、传统表格线一起接入；旋转轮廓、现代/打印的作者线仍保留矢量形状。两个后端和实际显示缩放尚未重验。
- [短页尾注](DOC-12-footnotes-endnotes.md)：只对有原生/布局凭据的空分页投影改变 Writer，原 Word 版式/PDF 结果不能代替修复后 18 例重跑；Word 保存后生产 Parser 恢复仍待独立验证。


<a id="doc-readiness--2026-12-03-专项续接仅静态待统一验证"></a>
### 2026-12-03 专项续接（仅静态，待统一验证）

- [DOC-02 / DOC-05](DOC-05-checklist.md#doc-input-quick-list-and-heading-2026-12-03)：补开始标签对应的 5 个直输标题和 8 个列表转换、空列表 Enter 退级/退出；沿用现有文本和段落事务，入口根数不变。
- [DOC-11](DOC-11-controls.md#doc-11-selected-over-hovered-highlight)：补画布选中优先与悬停兜底，保留隐藏控件、命中、ACL、历史与打印分界。提示形状仍按物理片段；[悬停值触发器](DOC-11-controls.md#doc-11-hover-value-trigger-2026-12-03) 已在 `28d1ef9` 生产代码接入，继续待统一验证。
- 上述新变更只检查静态语法、引用和 diff。新增契约及浏览器草稿尚未执行；上文真实回归日志仍只属于当时的代码版本，不能充当本批验收。没有调整已暂存的 Word 独立重开/水印与尾注矩阵，也没有改动共享后端或 Rust。

<a id="doc-readiness--2026-12-03-续接补齐分隔线上下文与公开段落边框"></a>
### 2026-12-03 续接补齐：分隔线上下文与公开段落边框

[DOC-02 专题](DOC-02-paragraph-formatting.md#doc-02-horizontal-line-gap-border-2026-12-03) 已补 6 处原有上下文挂载、明确块身份的实际 gap 插入及非空公开段落下边框的正文/表格/story 布局和 Canvas/打印。常规 Ribbon 根增量 0；gap 不拆原块，复用现有单文档历史、内容控件 reconcile、host 与 source/session 守卫。新增 6 条合同声明和 2 条工作台浏览器草稿均未运行。

后续[原生边框续接](DOC-02-paragraph-formatting.md#doc-02-native-paragraph-border-2026-12-03)已补 `w:pBdr` 五边公开字段、作者单位/颜色/线型、compound 原生写出及 Parser→normalize→公开保存恢复。原生续批新增 Writer 4 / Parser 5 / JS 1 条草稿声明，全部未运行，六 Rust 仅语法读取及七 TS/JS 静态通过。

[五边布局续接](DOC-02-paragraph-formatting.md#doc-02-paragraph-border-groups-2026-12-03)继续补 top/left/right/between、完整五边相邻分组、原始细线与 compound、正文/表格/story 的同一 frame/spacing/painter、跨页竖线切片/续排、空段落与打印场景；补固定 th 色表和 native 重复源覆盖拒绝。入口增量 0；新增 17 条契约、2 条真实工作台和 2 条 Writer 草稿均未运行。未把派生绘制当作完整边框设置 UI 或 OOXML 全线型证明；完整上下文清点中其他子行为、独立 Word 页流/保存重开矩阵及真实 IME/主题/双后端/性能继续未验收。Docs 23 组和全局 65 组状态不提升，继续按用户要求先批量实现、后统一运行验证。

[固定入口与公共 API 核对](DOC-02-paragraph-formatting.md#doc-02-paragraph-border-public-api-2026-12-03)明确：限定 OSS/Pro 缓存未发现段落四边专用设置 UI，Word 式弹窗不作为首轮入口或进入验证的阻断；通用 `FDocumentParagraph.setStyle(IParagraphStyle)` / `doc.command.update-paragraph-style` 则是真实首轮契约。本地已补命令、边界/来源守卫、五边与文字同事务及既有本地 patch 的五边 source 写入，新增 8 条合同和 1 条工作台真实 Office 读写场景。四 WASM 统一生成后主任务已发出运行信号，验证记录见该专题与新日志目录；完整 Word 独立行为、IME、双后端与性能保持未验收。
