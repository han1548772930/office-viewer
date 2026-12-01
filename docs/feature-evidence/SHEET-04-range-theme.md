# Sheets 范围主题、编辑器与结构变换

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-04 范围主题九区段编辑与原子应用](#sheet-04-range-theme-editor)
- [SHEET-04 范围主题局部移位与剪切规则](#sheet-04-range-theme-structure)
- [SHEET-04 范围主题、目录与区域样式来源](#sheet-04-range-themes)

<a id="sheet-04-range-theme-editor"></a>

<a id="sheet-04-range-theme-editor--sheet-04-范围主题九区段编辑与原子应用"></a>

## SHEET-04 范围主题九区段编辑与原子应用

日期：2026-11-26。状态：**实现及 45 条新增测试草稿已落盘，未验收**。本批续接[范围主题目录与规则](SHEET-04-range-theme.md#sheet-04-range-themes)、[局部结构](SHEET-04-range-theme.md#sheet-04-range-theme-structure)和[移位共享事务](SHEET-02-selection-editing.md#sheet-02-cell-shift-transactions)。按用户安排先实现、后统一测试，没有执行测试、类型检查、构建、dev、浏览器、Cargo/Rust/WASM、基准或 `git diff --check`。

<a id="sheet-04-range-theme-editor--固定依据与入口"></a>

### 固定依据与入口

固定参考为 `E:\rust_test\univer`，Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。先用 `rg --files` 定位真实集中命令文件，再读取模型、服务和命令；没有引用不存在的按完整命令 ID 命名的源码路径。

| 已读取固定来源 | 可观察契约与实现差异 |
| --- | --- |
| `packages/sheets/src/models/range-theme-util.ts` | 九区段、稀疏作者样式、显式 false/null、逐边合并、JSON 与行列/首尾组合。固定 `IRangeThemeStyleItem` 主要是 bg/ol/bd/cl/ht/vt/bl；本地增加既有字体、换行、数字格式和布局属性的编辑。未知 ol 等字段保留，但不据此声称其绘制完整。 |
| `packages/sheets/src/models/range-theme-model.ts`、`services/range-theme.service.ts` | 内置/自定义目录、已使用规则、目录更新及资源生命周期。内置名字优先；本地 UI 编辑内置主题创建新名字的副本。 |
| `packages/sheets/src/commands/commands/register-range-theme.command.ts`、`unregister-range-theme.command.ts` | 注册、取消注册与工作簿内容历史。原四个命令继续可用；本地同内容注册是 no-op，旧配置由同一历史快照恢复。 |
| `packages/sheets/src/commands/commands/add-worksheet-range-theme.command.ts`、`delete-worksheet-range-theme.command.ts` | 设置/移除规则及撤销重做。本地给既有 set DTO 增加可选主题配置，将保存目录与应用规则作为一次事务；没有先注册再应用造成部分成功。 |
| `packages/sheets/src/models/range-themes/default.ts`、`build-in-theme.factory.ts` | 32 个内置主题。原目录、隐藏行条纹、首尾行为和来源继承继续使用已有 resolver。 |

固定 OSS 的 `sheets-ui/src` / `design/src` 未检索到对应九区段配置 UI；该公开能力以 API 为主，本地表单是工作台扩展。未将本地布局声称为固定版商业样式弹窗的逐像素复刻。

本批**常驻根增量 0、插件扩展根增量 0、溢出根增量 0、独立上下文根增量 0**。复用现有开始 → 工具第 3 项 `sheet.operation.open-range-theme`，classic/grid 位置不变；当前 Sheets 常规根仍为 69（30/6/11/17/5）。弹窗内的操作、区段和属性值不计作 Ribbon 根或已完成功能数量。

| 弹窗入口 | 分类与状态 | 实际操作 |
| --- | --- | --- |
| 主题 Select | 原 32 内置项和自定义目录项；编辑草稿时暂时禁用 | 原有主题应用走固定 set 命令。 |
| 编辑副本 / 编辑主题、新建主题 | 只改变临时草稿；组合输入期间禁用 | 内置创建唯一副本名；自定义默认编辑同名配置；新建从空配置开始。 |
| 区段 Select | 1 个选择器、9 个区段，顺序来自领域常量 | whole、first/second column、first/second row、header/last column、header/last row。条纹相位沿用 resolver，名称不代表被隐藏后重新编号的物理首行/列。 |
| 属性表单 | 每区段 16 项共用字段；颜色/字体/对齐/换行/数字格式/旋转/缩进/缩小适应 | 继承删除该作者属性；false、null 和无边框明确覆盖较低区段。wrap 与 shrink 以及角度与竖排保持既有布局互斥语义。 |
| 边框编辑 | 10 个已建模边/斜线位置；线型包含 14 个实际值与继承选项 | 修改当前边，保留其他边和未知扩展；颜色继承清除对应原始颜色别名。 |
| 清空区段、恢复初始配置、放弃编辑 | 仅草稿变更；不增加内容历史 | 清空区段保存 null，恢复复制打开时配置，放弃回到主题选择。 |
| 保存并应用 | 名字校验、内容/历史版本、宿主与全部影响范围权限通过后执行 | 在一次固定 set 命令中发布目录及规则，创建一次内容历史。 |

<a id="sheet-04-range-theme-editor--分层模型与事务"></a>

### 分层、模型与事务

归属按[完整工作台架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture)：九区段编辑 helper 和 workbook planner 属于 Sheets feature；Vue 只管理草稿、表单及命令调用，未增加解析、公式或文件写出内核。

[sheet-range-theme-editor-state.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-range-theme-editor-state.ts) 提供可独立测试的字段、区段、名字及边框编辑。编辑产生脱离原数据的候选，拒绝无效字体/枚举/配置，不修改正在打开的主题。颜色从继承或 theme/tint 来源改为具体值时清理对应旧来源，防止公共读回恢复已清除颜色；其余样式/主题 metadata 保留。顶部未知主题扩展的归一化也修正了没有 metadata 时对 undefined 的 JSON 克隆。

[sheet-range-theme-command.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-range-theme-command.ts) 新增共享 workbook planner 与发布 helper，Studio 和独立工作台共用。set 可携带 `rangeThemeStyleJson` 或原 builder：先归一化作者配置、准备目录、规则和权限范围，再发布。修改同名主题收集所有引用它的工作表/整条规则范围；移除/替换仍包含被移除规则的完整范围。相同目录和相同规则为 no-op；空选区不能经 set 偷先注册，remove/unregister 不能夹带保存配置。目录替换保留已有顺序与 own key，独立视图刷新所有已有目录投影，领域 worksheet 不增加视图目录副本。

[sheet-range-theme-commands.ts](../../packages/office-studio/src/api/sheet-range-theme-commands.ts) 捕获 workbook 模型身份、revision、history generation 与用户；执行前、候选准备后及 commit 更新回调检查当前性。commit 显式传入两个版本，预先完成 view 投影，沿用 sparse style inheritance，关闭无关公式重算。权限失败、序列化重入、历史重置或无效配置不能留下已注册但未应用的目录项。四个固定命令及现有 Facade 方法继续使用同一内容事务。

持久数据仍是 workbook `rangeThemes`、worksheet `rangeThemeRules` 和作者扩展；应用后的模型、dirty、撤销重做及内部 snapshot 重开使用既有路径。草稿、选择区段、边框位置、输入法状态、错误和焦点 generation 不进入模型或内容历史。

<a id="sheet-04-range-theme-editor--宿主与-ant-ui"></a>

### 宿主与 Ant UI

[use-sheet-range-theme.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-range-theme.ts) 的请求增加脱离模型的 `themeStyles`；确认捕获模型身份、内容/历史版本及 activation generation。独立模式还核对原 view 身份和 signature。切工作簿、工作表、Studio、活动状态或用户取消旧弹窗；准备时离开并返回同 ID 的新激活也不能发布旧候选。

Studio 回传只接受执行前 revision + 1、原历史 generation 及实际提交模型；applyView 后继续比对候选 signature，避免 observer 未提交的 view 修改污染模型。独立发布和延迟父回调也核对候选、身份及 generation。迟到关闭回调只向有效的当前宿主回焦点。

新增可选 DTO `expectedHistoryGeneration` 和 `host:{unitId,sheetId}`；host 约束只用于捕获的 UI，显式 Facade/API 后台工作表调用仍可执行。`confirmRangeTheme` / Ant confirm 增加可选第三参数作者草稿；旧仅选择主题及移除调用保持可用。新 workbook planner 是内部共享实现，本批未增加新的公开 Facade 方法。

[SheetRangeThemeDialog.vue](../../packages/office-studio/src/components/spreadsheet/SheetRangeThemeDialog.vue) 和新增[SheetRangeThemeStyleEditor.vue](../../packages/office-studio/src/components/spreadsheet/SheetRangeThemeStyleEditor.vue) 使用 `antdv-next` Modal、Form/FormItem、Input、InputNumber、Select、ColorPicker、Button、Alert 与现有 ConfigProvider / theme token。没有新增原生表单、contenteditable 或第二个画布输入桥。编辑已有主题后改成新名字只创建并应用新主题，说明文案同步改变，不误称更新所有旧引用。中英资源位于[range-themes.ts](../../packages/office-studio/src/i18n/sheets/locales/range-themes.ts)。

本批查询了 Context7 的 `antdv-next` 文档并沿用已有 `value-format="rgb"`、受控控件和 ColorPicker clear 用法。实际主题、弹层、键盘与中文输入法仍待统一验证；composition 只阻止未结束组合输入中的提交，不声称真实 IME 已验收。

<a id="sheet-04-range-theme-editor--修改文件与草稿"></a>

### 修改文件与草稿

源文件共 **8**：新增 editor-state、StyleEditor；修改共享 command、API command、use-sheet-range-theme、Dialog、style normalizer、locale。测试/fixture 共 **4**：三个新增文件及既有范围主题 fixture 的增量方法。未改 package/lock、Rust、后端服务或文件写出。

| 新草稿文件 | 静态 test 声明 | 验证意图 |
| --- | ---: | --- |
| [sheet-range-theme-editor.contract.test.js](../../packages/office-studio/tests/sheet-range-theme-editor.contract.test.js) | 26 = 17 纯契约 + 9 API/历史 | 九区段/继承/原始字段/边框、名字/无效输入、完整候选、全工作簿权限、一份历史及内部重开、重入/history reset/no-op。 |
| [sheet-range-theme-editor-host.contract.test.js](../../packages/office-studio/tests/sheet-range-theme-editor-host.contract.test.js) | 12 = 7 独立 + 5 Studio | 原子发布、请求目录隔离、同 ID 身份替换、用户/激活变化、跨表保护、observer/revision/history 和父回传保护。 |
| [sheet-range-theme-editor.browser.test.js](../../packages/office-studio/tests/sheet-range-theme-editor.browser.test.js)及[fixture](../../packages/office-studio/tests/fixtures/sheet-range-theme.html) | 7 | 真实工作台九区段/Ant 表单、修改所有引用、保护/版本、名字/合成 composition、grid/暗色/取消回焦、草稿恢复与保存。 |
| 合计 | **45，全部未运行** | 循环内参数不另计声明，也不计作功能完成数。 |

旧基础 46、局部结构 32、共享移位 56 是不同批次，本批不重复计算。只进行了源文件/文档读取、`rg` 检索、手工静态审阅、文本声明计数与文档写入；没有解析或执行本项目测试/组件/算法。

<a id="sheet-04-range-theme-editor--剩余缺口"></a>

### 剩余缺口

- 45 个新增及相关旧草稿、前端类型/构建、真实明暗主题、焦点恢复、权限变化、中文 IME 和 Canvas2D/WebGPU 均未运行/验收。浏览器草稿强制 Canvas2D，合成 composition 不代替真实系统输入法。
- 原样式来源 `ol`、完整 theme/tint、复杂 shaping 及全部混合态仍需补齐或验证；本地新增字号、缩进等扩展在内部模型保存，不冒称固定 `IRangeThemeStyleItem` 的所有公共 builder/writer 已覆盖这些扩展。
- 全套公开 snapshot 输出、XLSX 表/范围主题映射及本项目 parser/writer 的 Office 保存重开未验收。内部 JSON 不等同实际 Office 文件闭环。
- 大量规则索引、样式投影和布局的 Worker/Rust/WASM、取消、复制/内存计量及同数据集基准仍待实施/测量。本批只是有界交互和既有主线程 planner，不声称优化或达标；[WASM 平台契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)不变。
- 复杂复制/格式刷/填充/轴与局部移位组合、协作权限和服务持久化继续保留完整目标，见[后端需求](../BACKEND_REQUIREMENTS.md)。

SHEET-04、Sheets/Docs 与所有 Pro 的完整范围保持不变，本批状态为“未验收”。

---

<a id="sheet-04-range-theme-structure"></a>

<a id="sheet-04-range-theme-structure--sheet-04-范围主题局部移位与剪切规则"></a>

## SHEET-04 范围主题局部移位与剪切规则

记录日期：2026-11-26。固定参考 Univer v1.6.0，`E:\rust_test\univer`，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。续接[范围主题基础批次](SHEET-04-range-theme.md#sheet-04-range-themes)。状态：**实现与草稿已落盘，未验收**。按用户安排没有执行测试、类型检查、构建、浏览器/dev、Rust/WASM 或基准。

<a id="sheet-04-range-theme-structure--固定契约与入口"></a>

### 固定契约与入口

| 固定根下来源 | 核对内容 |
| --- | --- |
| `packages/sheets/src/commands/commands/insert-range-move-right.command.ts`、`insert-range-move-down.command.ts` | 当前范围/最后选区、重叠插入判断、局部横纵带、样式保留、尾部扩展、资源 interceptor 与同一内容历史。 |
| `packages/sheets/src/commands/commands/delete-range-move-left.command.ts`、`delete-range-move-up.command.ts` | 删除带与后续内容移位、选择跟随、资源 interceptor 与撤销。 |
| `packages/sheets/src/commands/commands/move-range.command.ts`、`commands/utils/handle-range.mutation.ts` | 来源先读取、目标覆盖、移动与资源更新同一操作。 |
| `packages/sheets/src/controllers/zebar-crossing.controller.ts`、`models/range-theme-model.ts` | 范围主题规则、范围资源变换及样式读取。具体局部拆分后的表头/隐藏行相位未做上游运行验证。 |
| `packages/sheets/src/facade/f-range.ts`：`insertCells` / `deleteCells`；`packages/sheets-ui/src/menu/schema.ts` | 四个局部移位命令的公开和上下文入口。 |

本批常规 Ribbon 根增量 **0**、新增上下文根 **0**。已有右键“插入/删除”子项分别指向 `sheet.command.insert-range-move-right/down` 与 `sheet.command.delete-range-move-left/up`；剪切/粘贴复用已有共享命令。本批只接主题规则的结构行为，不用子项数量证明完整功能。

<a id="sheet-04-range-theme-structure--模型与实现"></a>

### 模型与实现

[domain/model.ts](../../packages/office-studio/src/domain/model.ts) 的 `SheetRangeThemeRule` 增加可选 `styleRange`。`range` 表示真实物理成员，`styleRange ?? range` 表示逻辑表头、条纹和末行/末列起点；拆分或部分移动后保留逻辑范围，避免每个片段重新生成表头。移动到 A1 的片段可有负逻辑起点，逻辑范围必须包含真实成员，允许行坐标 `[-1_048_576, 2_097_151]`、列坐标 `[-16_384, 32_767]`，物理范围仍遵守 Office 上限。此字段是本地协议扩展，不能冒称上游原样字段。

[sheet-range-theme-structure.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-range-theme-structure.ts) 提供局部带、整轴和剪切 planner。局部移位先沿垂直方向分片，只变换选中带；整轴插删/移动/复制也变换逻辑几何。完整跨表移动可保留 ID，片段和冲突 ID 重映射，metadata 脱离原作者对象。插入会把已有物理成员移出 Office 上限时拒绝整次准备，不静默截断规则；未触及的带保持原规则。源数组不原地修改。

剪切先缓存原始来源，裁掉源与被覆盖的目标，再追加来源规则；同表重叠遵守同样次序。未注册的后层主题继续作为 blocker。无主题的来源会清掉目标相应主题成员。保留片段仍沿原逻辑位置解析，显式同名重新应用可保留 ID 并重新设置表头。

[sheet-range-theme-model.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-range-theme-model.ts) 校验/归一化与轴入口使用该 planner；[sheet-range-theme-resolver.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-range-theme-resolver.ts) 的 live、区域快照和 public style 读回统一读取逻辑范围。内部保存/重开保留该字段。

[sheet-cell-range-move.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-range-move.ts) 已在后续批改为共享 planner 的兼容适配，工作台/API 直接使用完整候选，详见[单元格移位事务](SHEET-02-selection-editing.md#sheet-02-cell-shift-transactions)。[sheet-clipboard.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard.ts) 仅在内部 cut + all 时移动作者规则；[sheet-clipboard-cell.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard-cell.ts) 保留对应 cell 的 raw direct/reference/reset/theme 来源，虚拟主题空白不创建 cell。普通 copy 仍固化有效格式，values-only 不移动主题规则。

[sheet-clipboard-data.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard-data.ts) 的 cut fingerprint 纳入相交原始规则，metadata/ID 的变化也使 pending cut 过期。[sheet-clipboard-changes.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard-changes.ts) 将实际主题成员/逻辑几何差异纳入权限与事件范围；只因分裂重映射 ID 而未改样式的保留片段不扩大权限范围。

算法按规则矩形工作，不遍历主题空白格。当前同步保护为 100,000 个片段与 5,000,000 次差异工作量，属于拒绝预算，不是测量阈值或性能达标证据；大量规则索引/Worker/Rust/WASM 和取消仍待实施。

<a id="sheet-04-range-theme-structure--草稿与-ui"></a>

### 草稿与 UI

| 文件 | 未运行草稿 | 计划验证 |
| --- | ---: | --- |
| [sheet-range-theme-structure.contract.test.js](../../packages/office-studio/tests/sheet-range-theme-structure.contract.test.js) | 26（21 纯契约 + 5 Facade） | 四方向/真实路径、边界与 malformed 逻辑几何、部分/重叠/跨表 cut、负起点、blocker、后续轴编辑、ID/来源、稀疏空白、fingerprint、权限、历史和内部重开。 |
| [sheet-range-theme-structure.browser.test.js](../../packages/office-studio/tests/sheet-range-theme-structure.browser.test.js) + [fixture](../../packages/office-studio/tests/fixtures/sheet-range-theme.html) | 6 | 真实 Ant 右键下移、Canvas cut/paste、稀疏作者格、历史、跨表 A1/内部重开、重叠、目标保护、暗色/grid 下动态主题与 Ant 输入回焦。 |

本批 **32** 个草稿，基础批次的 **46** 保持独立记录，合计 **78** 个未运行场景。未新增可替换 UI 控件；右键和输入复用现有 `antdv-next` 控件与 ConfigProvider。中文 IME、明暗主题、焦点与两渲染后端尚未实际验证。

<a id="sheet-04-range-theme-structure--未完成与未核实"></a>

### 未完成与未核实

- 后续[共享 cell shift/确认批](SHEET-02-selection-editing.md#sheet-02-cell-shift-transactions)已接四核心+四确认命令、Facade、完整候选/权限/验证、内容与选择历史、资源/事件及 revision/宿主保护；本批不再由工作台独立处理。56 个新草稿未运行，完整 drawing/media、所有资源组合与 Office/性能仍未验收，不能据接线宣称整个移位能力已闭环。
- `styleRange` 为本地扩展；隐藏行条纹、复杂多次拆分、逻辑起点经过所有轴组合及动态权限需要统一运行验证。原始规则顺序按本地后应用优先，不宣称等同上游 RTree 动态结果。
- 全套固定公开资源输出、XLSX 样式/default/theme/tint 映射及真实 Office 独立重开仍有缺口。内部 JSON 重开不代替 Office 验收。
- 普通 copy、填充和格式刷继续使用既有来源投影；所有跨模块组合、大样本传输/内存和性能仍未验收。后端与文件协议登记见[后端需求](../BACKEND_REQUIREMENTS.md)。

---

<a id="sheet-04-range-themes"></a>

<a id="sheet-04-range-themes--sheet-04-范围主题目录与区域样式来源"></a>

## SHEET-04 范围主题、目录与区域样式来源

记录日期：2026-11-26。固定参考 `E:\rust_test\univer`，Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。状态：**前端实现与草稿已落盘，未验收**。续接[默认样式与稀疏来源](SHEET-04-formatting.md#sheet-04-default-style-inheritance)和[公开样式读回](SHEET-04-formatting.md#sheet-04-public-style-readback)。按用户安排测试后置，本批没有运行测试、类型检查、构建、浏览器/dev、Cargo/Rust/WASM 或性能基准。

<a id="sheet-04-range-themes--固定依据与入口清点"></a>

### 固定依据与入口清点

以下路径均相对固定参考根，已静态读取；没有引用不存在的 `controllers/range-theme.controller.ts`。

| 来源 | 核实的契约 |
| --- | --- |
| `packages/sheets/src/models/range-theme-util.ts`：`RangeThemeStyle` | 九区段作者配置、getter/setter、JSON、按行列偏移与末行/末列/条纹状态组合。有效空 mask 返回空样式，无 mask 返回 null。 |
| `packages/sheets/src/models/range-themes/default.ts`、`build-in-theme.factory.ts` | default、default-last-row 与 30 个颜色配置，共 32 个内置主题；最后一行边框和各区段保持独立。 |
| `packages/sheets/src/models/range-theme-model.ts`：`SheetRangeThemeModel` | 内置/自定义目录、RTree 规则、隐藏/零高度/过滤行条纹、样式拦截与 `SHEET_RANGE_THEME_MODEL_PLUGIN` 资源。 |
| `packages/sheets/src/services/range-theme.service.ts` | 目录注册、规则应用/移除、已应用主题及内置名称查询。 |
| `packages/sheets/src/commands/commands/add-worksheet-range-theme.command.ts`、`delete-worksheet-range-theme.command.ts` | set/remove 固定命令与按工作簿的撤销重做。移除命中规则的整个应用范围。 |
| `packages/sheets/src/commands/commands/register-range-theme.command.ts`、`unregister-range-theme.command.ts` | 注册/取消注册命令、作者 JSON 与内容历史。固定 unregister handler 调用 Register mutation 的代码事实单独保留，本地按取消注册语义实现，不复制该调用。 |
| `packages/sheets/src/facade/f-workbook.ts`、`f-range.ts` | 目录、builder、注册、`useThemeStyle`、`removeThemeStyle` 与 `getUsedThemeStyle`；null/undefined 走移除。 |
| `packages/sheets/src/models/__tests__/range-theme-util.spec.ts`、`range-theme-model.spec.ts`、`services/__tests__/range-theme.service.spec.ts` | 区段组合、目录、范围和可见行契约参考；本批没有运行上游测试。 |

固定版该能力以 API 为主要入口。以下入口位置与本地数量保留 2026-11-26 基础批历史；当前位置见[输入会话与关闭回调续修](#sheet-04-range-themes--range-theme-input-session-review)。基础批新增本地常规 Ribbon 扩展 **1**，固定新增常规根 **0**、专用上下文根 **0**；主题 Select 的 32 个内置项及自定义项、弹窗三个操作按钮均不计作常规根。More 复用同一根，不另增加计数。

| 本地入口 | 标签/组与顺序 | classic/grid 位置 | 状态及命令 |
| --- | --- | --- | --- |
| `sheet.operation.open-range-theme` | 开始 → 工具，group order 40，第 3 项 | classic 在范围保护、清除内容之后；grid row 1、column 3、rowSpan 2，显示标签 | 无工作表、选区不可编辑、输入法组合中或已有范围主题弹窗时禁用；打开真实 Ant Modal，应用/移除共用下列固定命令。 |

基础批时本地 Sheets 常规根从历史 **68（29/6/11/17/5）** 增至 **69（30/6/11/17/5）**；当时 Home 分组为 clipboard 5、font 11、layout 6、number 5、tools 3。固定 OSS 仍为 63（30/9/12/6/6）。新增范围主题入口不替代 SHEET-18 的结构化表格，也不能用总数相同证明分组或功能完整。

<a id="sheet-04-range-themes--模型来源与真实行为"></a>

### 模型、来源与真实行为

[domain/model.ts](../../packages/office-studio/src/domain/model.ts) 保存 workbook `rangeThemes`、worksheet `rangeThemeRules`（稳定 ID、themeName、物理 CellRange 与扩展）。九区段为 whole、first/second/last row、first/second/last column、header row/column；[sheet-range-theme-style.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-range-theme-style.ts) 负责稀疏短字段/本地样式归一化、builder 与脱离模型 DTO。[sheet-range-theme-presets.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-range-theme-presets.ts) 保存冻结的 32 个固定配置。

[sheet-range-theme-resolver.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-range-theme-resolver.ts) 按真实物理范围与可见行解析。组合顺序为默认/行列 → 范围主题 → cell theme → 直接引用/reset/patch；边框逐边合并，显式 false/null 不被较低层覆盖。手动隐藏、零高度、筛选、表筛选及大纲折叠合并成紧凑 spans，不为百万行隐藏范围逐行分配集合或单元格。末行样式跟随最后可见行；隐藏表头不迁移到下一行，列条纹仍按物理列。

[sheet-range-theme-model.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-range-theme-model.ts) 在赋值前校验全部目录和规则；非法后续项、重复规则 ID、缺失目标工作表或目录名字不一致时不留下部分导入。公开资源导入转换 `rangeInfo.subUnitId` 和 start/endColumn，原始 rule 扩展保存在来源 metadata。特殊名称如 `__proto__` 使用 own key，目录更新保留已有顺序。

行列插删/移动/复制与工作表复制已接范围规则变换；删除耗尽规则，拆分和复制使用独立新 ID。区域样式快照保存已解析主题、原始坐标和可见行相位；缺目录的上层规则保存 `theme:null` blocker，源关闭或注销后复制读取不漏出较低层主题。现有剪贴板、格式刷和填充通过[sheet-style-region.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-style-region.ts) 使用该来源；仍需专门证明各跨模块操作及 Office 重开，不将接线等同全部闭环验收。

<a id="sheet-04-range-themes--命令facade权限和控件"></a>

### 命令、Facade、权限和控件

[sheet-range-theme-command.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-range-theme-command.ts) 提供 DTO 与共享 planner；[sheet-range-theme-commands.ts](../../packages/office-studio/src/api/sheet-range-theme-commands.ts) 注册四个固定命令：

| 命令 ID | 持久内容与权限 |
| --- | --- |
| `sheet.command.register-worksheet-range-theme-style` | 写入脱离 builder 的目录配置；检查所有使用该名字的工作表/规则范围权限，捕获 model 身份和 revision，拒绝序列化重入。 |
| `sheet.command.unregister-worksheet-range-theme-style` | 移除自定义目录，保留 dangling 作者规则；无自定义项为 no-op。重新注册可恢复其显示。 |
| `sheet.command.set-worksheet-range-theme-style` | 应用/替换范围规则；同范围同主题为 no-op；null/undefined 移除当前命中规则。 |
| `sheet.command.remove-worksheet-range-theme-style` | 按名字移除每个选区命中的一条规则；权限覆盖被移除规则的整个应用范围。 |

实际内容修改进入同一 workbook 内容事务、dirty 与撤销重做，关闭无关公式重算；只读/范围保护、无效参数、缺主题、陈旧 revision 均在发布前拒绝。Facade 提供固定目录、create/get builder、注册/注销以及范围 use/remove/read，内部保存/重开保留作者目录与规则。register 替换已有目录的撤销恢复旧配置，这是本地内容历史实现。

[use-sheet-range-theme.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-range-theme.ts) 同时支持 Studio 和独立工作台，捕获目标/内容版本或独立 view signature；准备、发布和回焦重新判断当前宿主。切工作表、文档、Studio 或停用工作台取消旧弹窗；生命周期 generation 防止迟到关闭回调在同 ID 的新激活会话夺焦点。错误保留弹窗及选择；移除时说明整个规则范围，保护尾部不可编辑时保持模型和历史。

[SheetRangeThemeDialog.vue](../../packages/office-studio/src/components/spreadsheet/SheetRangeThemeDialog.vue) 的基础批使用 `antdv-next` Modal、Form/FormItem、Select、Button、Alert 和统一主题 token；Canvas/公式输入继续使用现有 Ant 输入桥。弹窗 composition 状态阻止组合输入中提交；关闭后按当前性恢复焦点，其他异步粘贴/填充/格式刷、Ribbon 错误和弹层回焦路径增加范围主题 pending 判断。新增中英资源，其他语言使用英文 fallback。基础批时只有选择器；同日后续[九区段编辑](SHEET-04-range-theme.md#sheet-04-range-theme-editor)已落盘 Ant 字段、原子保存/应用及 45 个新草稿，仍未验收。

<a id="sheet-04-range-themes--差异与未核实项"></a>

### 差异与未核实项

- 固定 RTree 使用第一个搜索结果，具体可见重叠顺序未核实；本地选择后应用规则优先。exact range 换主题替换旧规则并保留 ID。
- remove/null 每个选区移除一条相交规则的整个范围；多选可以依次命中多条。不是只清选中子范围，也不承诺一次清掉所有重叠规则。
- 固定默认目录优先于同名自定义；本地保持该查找顺序。unregister 保留 dangling 规则，本地不渲染，重新注册恢复。
- builder getters/JSON 返回脱离模型 DTO；`ol` 等未建模字段能存/读，不等于已绘制或行为完整。
- 基础公开 snapshot resource 已导入；全套固定 snapshot 输出、XLSX 默认/范围主题与 theme/tint 映射、Office 独立重开尚未验收。
- [局部移位/剪切续作](SHEET-04-range-theme.md#sheet-04-range-theme-structure)已接物理/逻辑片段、内部 cut/all 作者规则与稀疏来源，新增 32 个未运行草稿；[共享移位/合并确认](SHEET-02-selection-editing.md#sheet-02-cell-shift-transactions)与[九区段编辑/历史及宿主 guards](SHEET-04-range-theme.md#sheet-04-range-theme-editor)也已落盘。复杂轴组合和全部复制/格式刷/填充跨模块闭环、动态权限及完整混合状态仍需实施或验证。
- 当前解析/样式命令属于 Sheets feature，Canvas 读取同一派生样式。未改 Worker 控制 DTO、WASM lease 或网络协议；大量规则索引、投影与布局 Worker/Rust/WASM 及取消路径仍待实现/验收。无真实大样本或复制/内存测量，不能声称已优化。

<a id="sheet-04-range-themes--草稿与验收状态"></a>

### 草稿与验收状态

下表保留基础批草稿数量；本次追加的范围主题输入与取消回焦场景见下一节。

| 文件 | 静态场景数 | 计划覆盖 |
| --- | ---: | --- |
| [sheet-range-theme.contract.test.js](../../packages/office-studio/tests/sheet-range-theme.contract.test.js) | 33（25 纯契约 + 8 Facade） | 目录/九区段/空 mask、稀疏继承、隐藏条纹/footer、重叠、blocker、原子导入、轴/工作表复制、权限、重入、历史和内部重开。 |
| [sheet-range-theme-host.contract.test.js](../../packages/office-studio/tests/sheet-range-theme-host.contract.test.js) | 7 | 独立工作台一次发布、陈旧内容、切宿主/迟到关闭、不完整规则权限、dangling 移除与准备/发布重入。 |
| [sheet-range-theme.browser.test.js](../../packages/office-studio/tests/sheet-range-theme.browser.test.js) + [fixture](../../packages/office-studio/tests/fixtures/sheet-range-theme.html) | 6 | 真实 Ribbon/Ant Modal/Canvas、内置/自定义、历史和内部重开、子范围移除、保护/陈旧目标、grid/暗色/Input 与 Escape。 |

基础批合计 **46 个未运行草稿**。静态阅读和链接/计数核对不提供测试通过结论；浏览器/真实中文 IME、两渲染后端、Office 样本、权限组合、完整保存及性能均保持未验收。全部 Sheets / Docs / Pro 范围保留，服务与文件协议增量见[后端需求](../BACKEND_REQUIREMENTS.md)。

<a id="sheet-04-range-themes--range-theme-input-session-review"></a>

<a id="sheet-04-range-themes--2026-11-27-输入会话与-ant-关闭回调续修"></a>

### 2026-11-27 输入会话与 Ant 关闭回调续修

固定 `add-worksheet-range-theme.command.ts`、`delete-worksheet-range-theme.command.ts`、`range-theme.service.ts` 与 Facade 的目录、应用/移除、内容历史和资源契约沿用基础批依据。没有证据支持同名固定 Ribbon factory；本地范围主题仍为扩展根，不能将本批 UI 禁用条件冒称上游菜单契约。

当前开始 / 工具的五根依次为保护范围、快捷键面板、搜索功能、清除内容、范围主题。本地 `sheet.operation.open-range-theme` 为第 **5** 项，order 4；classic 在清除内容后，grid r1c4 跨两行并显示标签。基础批第 3 项、r1c3 和 69 根属于历史记录。本次既有扩展根 1、新增常驻/扩展/上下文根及子项均 0；More 继续共用该根，主题目录和弹窗控件不算根入口。

[ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 复用 `canQuickFormatSelection`，组合范围主题 pending 和 cell-shift pending 得到 `canStartRangeTheme`，同时供 Ribbon 状态及执行入口使用。缺活动宿主、选区不可编辑、单元格/公式编辑、composition、绘图选区或上述弹窗等待期间，根禁用；迟到的 open、set、remove 三个既有 UI 请求在 `finishEdit` 前拒绝，保留输入草稿和内容历史。弹窗确认仍走原 hook 的确认路径，不受等待状态阻断。

`use-sheet-range-theme.ts` 的模型身份、revision、history generation、独立宿主及关闭归焦协议保持。取消原先等待 Dialog 的 closed 事件，但 Modal 使用了 `@after-close` 事件写法；本地安装的真实 API 为函数 prop：

| 本地来源 | 核实结果 |
| --- | --- |
| `node_modules/antdv-next/package.json:4` | 安装版本 1.8.3。 |
| `node_modules/antdv-next/dist/modal/interface.d.ts:68`、`Modal.js:286/525` | `afterClose?: () => void`，运行时声明为函数 prop；emits 仅 ok、cancel、update:open。 |
| `node_modules/.pnpm/@v-c+dialog@1.2.3_vue@3.5.45_typescript@6.0.3_/node_modules/@v-c/dialog/dist/DialogWrap.js:31`、`Dialog/index.js:43` | 关闭完成调用传入的 afterClose 函数，未发送同名事件。 |
| [docs/llm.md](../llm.md) 第 34405/34441 行 | Modal 属性表列 afterClose 函数，事件表仅列 ok/cancel。Context7 没有 1.8.3 索引，其当前文档只作补充，结论以已安装源码为准。 |

[SheetRangeThemeDialog.vue](../../packages/office-studio/src/components/spreadsheet/SheetRangeThemeDialog.vue) 改为 `:after-close="() => emit('closed')"`。关闭链为 Modal 真实回调 → Dialog closed → ExcelWorkbench afterRangeThemeClose → 原 hook 当前宿主检查 → Canvas focus；本批没有重写焦点或生命周期实现。

本次五文件为 ExcelWorkbench.vue、SheetRangeThemeDialog.vue、[原 Ribbon 合同草稿](../../packages/office-studio/tests/sheet-ui-ribbon.contract.test.js)、[原范围主题浏览器草稿](../../packages/office-studio/tests/sheet-range-theme.browser.test.js)和本页。生产增量 +6/-2，未新增模型、公共 API、命令 ID、内容历史源或 Worker/WASM 协议。该变更属于 Vue 主线程 UI 能力与回调适配；领域计算及原同步事务沿用原实现。

合同新增 1 声明，检查可选范围主题能力、禁用 invocation、原位置与保护根状态独立。浏览器新增 1 声明，在原 fixture 内覆盖 cell/formula × classic/grid 四个输入样本：普通输入和合成组字、明转暗时禁用真实控件并拒绝三个迟到 execute；Esc 后可正常打开，等待期间拒绝 set 重入，取消后检查 Canvas focus、A1 选区、模型与历史不变。循环样本不另计声明。当前 Ribbon **32 声明/32 计划**；范围主题浏览器 **7/7**，加基础纯契约/Facade 33 和宿主 7，本页范围主题草稿合计 **47**；全部运行 0。

Modal、Form/FormItem、Select、Button 与 Canvas/公式 Input/TextArea 继续使用 antdv-next 和现有 ConfigProvider/token，没有新增原生输入桥。只完成源码回读与声明/计划计数；统一语法/引用收尾由主线执行。测试、类型、构建、dev、浏览器、Rust/WASM、Office 文件与基准均后置。Windows 原生 IME、真实关闭动画归焦、完整主题状态、两渲染后端、独立宿主浏览器链、Office/服务保真及大样本仍 **未验收**；合成 composition 与内部 JSON 不替代这些证据。
