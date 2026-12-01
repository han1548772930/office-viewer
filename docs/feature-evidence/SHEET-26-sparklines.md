# 迷你图设置、分组与 Office 往返

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-26 迷你图 Office 读写与保存重开](#sheet-26-sparkline-office-roundtrip)
- [SHEET-26 迷你图设置、分组与数据区域](#sheet-26-sparkline-settings-and-groups)

<a id="sheet-26-sparkline-office-roundtrip"></a>

<a id="sheet-26-sparkline-office-roundtrip--sheet-26-迷你图-office-读写与保存重开"></a>

## SHEET-26 迷你图 Office 读写与保存重开

状态：实现续作，所有合同草稿、浏览器、Office 独立重开与性能均未验收。本批按“先实现，后统一测试”约定，只静态读取、编辑及编写草稿，没有运行测试、类型检查、构建、Rust/WASM、浏览器或基准。

<a id="sheet-26-sparkline-office-roundtrip--来源与契约"></a>

### 来源与契约

- Univer v1.6.0 OSS 基线为 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`；Pro 公开包配置：`.research.local/univer-1.6.0/packages/sheets-sparkline/lib/types/common/type.d.ts`。类型是 Line / Column / Winloss / Pie；独立极值、六类标记、轴、隐藏源、空值/非数字处理、线宽、主题、渐变及圆角均在本项目范围内。菜单和完整配置追踪另见 [设置与分组证据](SHEET-26-sparklines.md#sheet-26-sparkline-settings-and-groups)。
- 原生格式依据：[Microsoft Open XML SDK v3.3.0 x14 schema](https://github.com/dotnet/Open-XML-SDK/blob/v3.3.0/data/schemas/schemas_microsoft_com_office_spreadsheetml_2009_9_main.json)，2026-11-26 静态读取了 `SparklineGroup`、`Sparkline`、`SparklineTypeValues`、`SparklineAxisMinMaxValues` 和 `DisplayBlanksAsValues`。这是公开格式依据，未安装 SDK，也不是 Microsoft Excel 打开样本的证据。
- 原生仅有 `line`、`column`、`stacked`，分别对应本项目 line / column / winloss；原生 `span` 对应 connect。`minAxisType`、`maxAxisType` 各有 individual / group / custom，不能合并成一个旧 axis 开关。
- [Microsoft SparklineGroup 格式说明](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.office2010.excel.sparklinegroup?view=openxml-3.0.1) 的公开规范文本，2026-11-26 静态读取：`lineWeight` 以 points 计，范围 0..1584，缺省 0.75；`displayEmptyCellsAs` 缺省 **zero**。本项目 UI/Canvas 的 lineWidth 为 CSS px，按共用 4/3 单位转换；纯模型允许 0..2112，常用 UI 仍提供 1..4 并保留导入宽度。原生缺省不套用本项目新建配置的 gap。x14 颜色不得含 auto 属性；无法按有效格式保真的输入显式失败。
- `colorSeries / colorNegative / colorAxis / colorMarkers / colorFirst / colorLast / colorHigh / colorLow` 必须按 schema 顺序写入；颜色值与 markers / first / last / high / low / negative 的布尔标志独立。仅保留颜色不能证明标记行为已保真。

<a id="sheet-26-sparkline-office-roundtrip--实现边界"></a>

### 实现边界

读写共用 `office-io-common::sparkline_io` 的可序列化配置、引用校验、原生投影与来源校验。parser 的 Sidecar 只解析 OPC/工作表片段；writer 只将统一单元格模型投影为 x14 与本地扩展。领域模型的 `officeSource` 保存不含成员的原生分组模板、颜色基线及必要的主题/索引调色板；可编辑内容仍以单元格 SparklineSpec 为准。

本地扩展命名空间为 `urn:office-studio:sparklines:1`。它保存 Pie、主题名、渐变、圆角、非数字策略、inactive 极值、groupId 与完整可编辑配置；不会以跳过 Pie 冒充成功。原生投影签名只用于意外陈旧检测，不是安全签名。外部编辑/删除原生迷你图后，陈旧本地记录不得覆盖新原生内容或复活已删除成员。

<a id="sheet-26-sparkline-office-roundtrip--未运行合同草稿"></a>

### 未运行合同草稿

本轮静态补齐了两个已由 `cfg(test)` 模块引用的文件。手工逐函数登记，Rust 共用层 12 条、writer 8 条、parser 12 条、Vue 11 条，共 43 条测试声明，全部未运行，不将声明数当作能力验收。

- `crates/office-io-common/src/sparkline_io_tests.rs`：引用与默认值、独立标记/极值、主题及索引/alpha、来源预算与字段、投影签名、导入线宽与 Pie。
- `crates/office-writer/src/xlsx_sparkline_tests.rs`：分组及颜色顺序、精度/引号、原生与本地配置、来源冲突拆组、主题/调色板冲突、0/非整数/大线宽、晚失败不返回部分 XML。
- `crates/office-parser/src/sparkline_sidecar_tests.rs`：由 ZIP helper 构造 relocated OPC 与 Strict 片段；本项目真实 writer → parser 的合同草稿；外部原生修改/删除/移动、主题改色/无关改色刷新、重复来源及日期轴元数据保留。
- `packages/office-studio/tests/sparkline-office-source.contract.test.js`：UTF8 预算、DTO → normalizer、逐成员模板、整组/合并/拆组/改源与移动、插件资源保存重开、非法晚成员原子拒绝。

合成片段位于 `crates/office-parser/tests/fixtures/sparklines/`。theme/palette 是字段合同片段，不代表完整主题 schema 或 Office 打开已通过。Strict 草稿仅核验命名空间与 Sidecar，完整 Strict 的第三方 cell parser 支持仍未验收。旧 writer XML 精确断言、旧原生 parser 的源 qualifier 断言需要主任务同步迁移，未运行本批检查。

<a id="sheet-26-sparkline-office-roundtrip--未核实与后续验收"></a>

### 未核实与后续验收

- 合成 OOXML 与本项目 writer/parser 合同只能覆盖本项目链路；Microsoft Excel / LibreOffice 独立打开、编辑、保存以及第三方工具是否保留未知扩展均未执行。
- 日期轴及原生未知扩展保留在 Office source 中；本轮没有声明日期轴 Canvas 语义已完成。
- 对外部工作簿、三维引用和无法解析的命名/公式源，不伪造 A1 数据源；需继续补模型与引用求值支持。
- 主题、焦点、IME、Ant 控件以及 WebGPU / Canvas2D 下的真实保存重开仍留待统一验收；本轮无新增 UI 控件。
- 大分组、主题复制、Worker/WASM 传输和内存仍未实测，不声称已优化或全链路零拷贝。

---

<a id="sheet-26-sparkline-settings-and-groups"></a>

<a id="sheet-26-sparkline-settings-and-groups--sheet-26-迷你图设置分组与数据区域"></a>

## SHEET-26 迷你图设置、分组与数据区域

本批先实现，统一验证后置；所有测试均为未运行草稿，SHEET-26 保持“未验收”。

<a id="sheet-26-sparkline-settings-and-groups--固定来源和入口清点"></a>

### 固定来源和入口清点

参考 Univer v1.6.0，OSS 提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。Pro 依据是项目缓存 `.research.local/univer-1.6.0/packages/sheets-sparkline` 与 `sheets-sparkline-ui` 的公开 ES 和类型；仅静态研究，没有安装或运行商业 SDK。

| 类别、顺序与位置 | 入口、条件 | 命令与具体来源 |
| --- | --- | --- |
| Sheets 扩展，INSERT / MEDIA，order 5 | 插入迷你图；Sheets 可见，工作簿、工作表和目标区域权限共同决定禁用 | `sheet.operation.open-sparkline-selector`；UI `lib/es/index.js` 的 `Ft`、`Nt`、`Bt` |
| 主画布 DATA，order 5 | 迷你图子菜单，活动格包含迷你图且选择可配置时可见；编辑、删除两个子项 | `sheet.sparkline.context-menu-id` → `sheet.operation.open-sparkline-panel` / `sheet.command.remove-sparkline`；`It`、`Rt`、`Lt`、`zt`、`Bt` |
| 列头 / 行头 LAYOUT | 同一迷你图子菜单和编辑、删除子项，各是一处上下文挂载 | UI `Bt` 的 `COL_HEADER`、`ROW_HEADER` 分支 |
| 移动浮层 | 编辑、删除当前；按命中单元格与全组权限判断 | UI `Kt`、`on`；不是桌面 Ribbon 根项 |
| 数据区域选择器，从上到下 | 源数据区域、放置区域；确认前验证 item/group/none 放置关系 | `Pt`、selector 类型与 core `N` / `Se` |
| 基本设置，从上到下 | 类型（折线、柱形、胜负、饼图）；主题；系列颜色；线宽（折线）；渐变（折线）或圆角（柱形/胜负） | UI `Xt`；core `ISparklineGroupConfig`、`SparklineTypeEnum` |
| 标记，三行两列 | 第 1 行高值/首值，第 2 行低值/末值，第 3 行负值/所有标记；每项有显隐和颜色，颜色随启用显示；`markersPoint`（所有标记）仅折线适用，其余五类也支持柱形/胜负 | UI `Xt`、`Yt`；core `ISparklinePoints` |
| 基本管理 | 删除当前、删除整组；Pie 保留类型和管理，隐藏无意义风格 | UI `Xt` 的 `C` |
| 高级，第 1 组 | 合并组、拆分组；基于选中成员和现有成员数判定能力 | UI `Jt` 的 `H`、`W`；core `Ne` combine/unCombine 分支 |
| 高级，第 2 组 | 显示零轴、轴颜色（零轴启用时显示）、反向 | UI `Jt` 的 `F`、`I`、`L` |
| 高级，第 3 组 | 下限 individual/group/custom 与自定义值；再上限 individual/group/custom 与自定义值，两端独立 | UI `Jt` 的 `ce`、`z`、`B`；core `ISparklineExtremumConfig` |
| 高级，第 4 组 | 包含隐藏源、空白处理、非数字处理；两种缺失数据各有 spacing/zero/connect | UI `Jt` 的 `ne`、`V`；core `updateSparklineExtraNum` |
| 数据修改 API | 单项改源/移动、整组多范围改源/移动、全组设置、删除单项/整组 | core `facade/f-sparkline.d.ts`、`f-sparkline-group.d.ts`、`commands/commands/set-sheet-sparkline.command.d.ts` |

分类手工复核：本插件桌面扩展 Ribbon 根声明 1；主区、列头、行头上下文子菜单声明 3 处、子项挂载 6 处（编辑/删除 2 个唯一动作）；移动浮层 2 个动作，单独记录；没有发现本插件的 Docs、独立上下文 Ribbon Tab 或 More 根声明，不能据此推断完整工作台无此类入口。基本面板 20 个条件控件声明（标记显隐/颜色分别计，渐变/圆角为两个互斥声明），高级 12，选择器 2，共 34 个控件声明。选项值和布局变体不另算控件，不作为完成功能数量。

<a id="sheet-26-sparkline-settings-and-groups--实现契约"></a>

### 实现契约

以现有 `cell.sparkline` 为唯一持久数据；显式 `groupId` 的成员由工作表单元格派生，不另建分组注册表。设置更新命中组的全部成员；combine 只抽取选中成员、保留原组未选成员；uncombine 将选中成员独立成组；单项与整组改源/移动、当前与整组删除均产生一个原子 patch 计划。

上游放置关系：多个目标区域必须每个为单格；一个目标区域必须单行或单列；多个源区域必须各为单行/单列并一一配对；一个矩形源按目标总数等于源行数时逐行，否则逐列切分。来源 `N` / `Se`，不根据目标方向猜测切分。单项 reset 需要一个源和一个目标格。

本项目按 A1 字符串表达可序列化范围；源允许当前工作簿中的带引号工作表名和绝对引用，目标归属当前工作表。精确列/行边界、重复目标、分组一致性、整组权限和 revision/history/owner 应在提交前拒绝，失败不得部分修改。

已用有界静态提取确认上游核心命令是 `sheet.command.add-sparkline`、`sheet.command.remove-sparkline`、`sheet.command.set-sparkline`，UI 打开命令是 `sheet.operation.open-sparkline-selector` 与 `sheet.operation.open-sparkline-panel`。本项目统一内容命令保留 `sheet.command.set-sparklines`，操作种类在类型化 request 中表达；Root 负责公开 Facade、资源与事件兼容接线。

<a id="sheet-26-sparkline-settings-and-groups--当前实现与验证"></a>

### 当前实现与验证

本文件在开始编辑前记录清点。本子任务共涉及 13 个文件：本证据、6 个生产文件、4 个新增测试草稿和 2 个独立夹具。Root 的领域类型、正式 API/命令、资源/事件、工作台/scene/大纲接线和旧合同迁移不计入本子任务文件数。

| 文件 | 已落盘行为 |
| --- | --- |
| [sparkline-reference.ts](../../packages/office-studio/src/features/sparkline/sparkline-reference.ts) | A1、多区域、引号与双单引号转义、绝对/相对引用、当前工作簿工作表限定、Excel 行列边界及移动越界拒绝 |
| [sparkline-model.ts](../../packages/office-studio/src/features/sparkline/sparkline-model.ts) | 四图型、五预设及 custom、六标记、独立极值、隐藏/两种缺失数据、轴/线宽/渐变/圆角；纯插入/设置/合并/拆分/改源/移动/删除原子计划与分组一致性 |
| [sparkline-render.ts](../../packages/office-studio/src/features/sparkline/sparkline-render.ts) | 四类真实绘图命令、点颜色与并列极值、gap/connect/zero、跨表读取、隐藏源、大纲数组与新区间字段、独立组极值、源读权限和帧缓存 |
| [sparkline-panel-state.ts](../../packages/office-studio/src/features/sparkline/sparkline-panel-state.ts) | 快照/草稿、只发实际修改的 nested 字段、inactive custom 数值保留、临时空数字与严格发布校验、全组目标/新源权限与 owner context |
| [SparklineSettingsFields.vue](../../packages/office-studio/src/features/sparkline/SparklineSettingsFields.vue) | 按上游顺序的 Ant Form.Item/Select/Checkbox/ColorPicker/InputNumber/Button/Tooltip；基本、高级、三行两列标记、Pie 显隐及真实管理事件 |
| [SparklinePanel.vue](../../packages/office-studio/src/components/spreadsheet/SparklinePanel.vue) | Ant Modal/Form、多范围输入、编辑范围/主成员/数据操作、Facade 提交、false 留面板、拆并后重新读取；stale 保留草稿、generation/owner/IME 与弹窗/焦点保护 |

模型/服务与 UI 分层：单元格 `SparklineSpec` 持有唯一配置，分组信息每次从成员派生；planner 不写工作表，Panel 不直接写模型。设置与数据移动合并为同一请求，由 Root 的统一命令执行权限和版本检查并产生内容历史。`SparklineSettingsInput.extremumMin/extremumMax` 支持仅传 `value` 的 partial 输入，保留未修改 mode；持久化 Spec 的极值 mode 仍必填。混合组的 axis、point 与极值 patch 只包含实际改变字段。

画布输入使用 Ant Input/InputNumber，替换控件没有新增原生输入桥；主题来自统一 ConfigProvider 与 theme token，弹层保持注入主题。Panel 的内容历史按工作簿隔离；提交使用 `host: 'workbench'`、expectedRevision、historyGeneration 和 expectedUserId。迟到 Input、设置、管理、Modal cancel/reload/afterClose 回调带原会话；更换目标/Studio 后拒绝旧回调。成功才发 applied/close；真实 no-op false 保留草稿和面板。

渲染计算当前在 feature 的纯 TypeScript 层执行，输出共享 DrawCommand 供 Canvas2D/WebGPU 使用；帧内 sample/group 缓存避免重复读取，权限在 sample cache 命中之前重查，组极值缓存区分源权限。源隐藏读取覆盖 manual rowHiddenSpans/columnHiddenSpans、旧 outlineHiddenRows/Columns、新 outlineHiddenRowSpans/outlineHiddenColumnSpans 以及 filteredRows。大样本 Worker/Rust/WASM 路径、取消/lease/复制次数和内存指标尚未实现/验收，不能把帧缓存称为性能达标或零拷贝。

<a id="sheet-26-sparkline-settings-and-groups--测试草稿与状态"></a>

#### 测试草稿与状态

仅静态读取、编辑和编写草稿。本批未执行测试、类型检查、构建、Rust/WASM/Cargo、dev、服务、浏览器、基准、计数脚本、链接检查或 `git diff --check`。下面数量为手工按 test 声明与注册参数展开复核，表示未运行草稿，不表示通过数量或功能覆盖。

| 未运行草稿 | 声明 / 展开场景 | 对应行为 |
| --- | --- | --- |
| [sparkline-settings-and-groups.contract.test.js](../../packages/office-studio/tests/sparkline-settings-and-groups.contract.test.js) | 22 / 62 | 源维度配对、square 行优先、引号/绝对/边界、嵌套配置、全组设置、选中子集合拆并、删除、整组增减成员、移动+设置、冲突/失源/no-op/一致性 |
| [sparkline-render-settings.contract.test.js](../../packages/office-studio/tests/sparkline-render-settings.contract.test.js) | 18 / 30 | 空白/typed text、公式缓存/布尔、数组与 spans 隐藏、跨表/权限缓存、组极值权限变化、六标记/ties/反向、轴/正负柱/胜负/Pie/gradient/radius/finite geometry |
| [sparkline-panel-state.contract.test.js](../../packages/office-studio/tests/sparkline-panel-state.contract.test.js) | 15 / 22 | partial dirty patch、混合 mode、inactive value、空 custom、owner revision/history/user/host/dispose、完整成员/源/目标权限、一个历史事务与 false |
| [sheet-sparkline-settings.browser.test.js](../../packages/office-studio/tests/sheet-sparkline-settings.browser.test.js) | 21 / 35 | 真实 classic/grid Ribbon、三处 Canvas 右键、Ant 基本/高级、拆并/改源/删除/undo/native save-reopen、false/stale/reload/旧回调、合成 IME、主题/焦点及 Canvas2D 像素 |
| [sparkline-workbench-fixture.js](../../packages/office-studio/tests/fixtures/sparkline-workbench-fixture.js)、[sheet-sparkline-workbench.html](../../packages/office-studio/tests/fixtures/sheet-sparkline-workbench.html) | 夹具，不另计测试 | 独立原生模型；真实 Workbench/Pinia/Ant/Canvas 与受控生产 Panel；不修改共用 drawing 夹具，不启动浏览器 |

合同合计 55 个声明 / 114 个展开场景；浏览器 21 / 35；总计 76 / 149，全部未运行。旧 sparkline/API/parser 合同的迁移由 Root 负责，不重复计入。

<a id="sheet-26-sparkline-settings-and-groups--已知差异与剩余缺口"></a>

#### 已知差异与剩余缺口

- 上游 `wn` Pie 使用 signed sum；本项目使用数值绝对值分配扇区，避免负角度。这是明确实现差异，Microsoft Office 对应样本行为尚未核实。Pie 采用上游固定八色，不复用无意义的线样式。
- 上游线下 `.20 → .05` 渐变，本项目用 12 个带透明度的 polygon 区间近似；圆形标记与圆角柱也用 polygon。双渲染后端的一致性、裁剪、缩放与真实视觉仍未验证，不能宣称像素对齐。
- 移动浮层编辑/删除虽已清点，本子任务未实现或验证移动浮层；触摸、多选/移动 UI、所有上下文组合及复杂保护仍未验收。
- 本子任务不验收 Root 的正式枚举、Range 公共类型、Facade 返回结构、资源名称/序列化、事件参数和三处工作台接线；正式 API/资源/事件合同仍需统一阶段验证。
- native save-reopen 草稿只覆盖本项目原生快照。独立 XLSX/XLS 导入导出、扩展 OOXML 样式/分组/源引用、复杂历史文件和外部打开样本尚未验证；需要时扩展现有解析/写出链路，不能丢字段后声称完整支持。
- Windows 真实 IME、焦点/弹层竞态、主题、Canvas2D/WebGPU、复杂跨表/隐藏源与真实权限操作均未运行。合成 composition 草稿不替代真实输入法验收。
- 大样本解析/数据读取/组极值/渲染计算的 Worker/WASM 任务及性能/内存/取消指标仍缺；首屏、滚动、编辑、缩放、长任务和传输必须同数据集实测，当前没有达标结论。

SHEET-26 保持“未验收”；本批是实现与草稿落盘，不缩减完整 Pro 目标。

<a id="sheet-26-sparkline-settings-and-groups--media-sparkline-entry-review-2026-11-27"></a>

<a id="sheet-26-sparkline-settings-and-groups--2026-11-27-插入媒体入口与删除范围复核"></a>

### 2026-11-27 插入/媒体入口与删除范围复核

本轮静态读取同一固定版本的 Pro ES/类型、公开命令、分组 planner、Facade 和上下文能力判断。没有运行商业 SDK；测试、类型、构建、浏览器和性能检查继续统一后置。

| 固定入口 | 本次核实 |
| --- | --- |
| INSERT / MEDIA，order 5 | `Ft` → `sheet.operation.open-sparkline-selector`（`Nt`），确认后执行 AddSheetSparklineCommand；`Bt` 没有声明 `gridLayout`，不能由本地网格位置反推上游行列 |
| MAIN_AREA / DATA，order 5；COL_HEADER / LAYOUT；ROW_HEADER / LAYOUT | `It` 在三处挂载同一子菜单；编辑 `Rt`、删除 `Lt`，共 3 个上下文根挂载、6 个子项挂载、2 个唯一动作；移动浮层的 2 个动作另计 |
| 上下文显隐 `zt` | 恰好一个选区且有 primary，读取 `primary.actualRow/actualColumn` 的迷你图，并检查选区触达组的全部成员编辑权限；全组权限判断是固定契约 |
| 删除命令 `Me` | `sheet.command.remove-sparkline` 的 `isSingle` 默认 **true**；true 只删除选中成员，false 才删除触达的完整组；省略 ranges 时使用当前全部选区 |

来源：[sheets-sparkline-ui ES](../../.research.local/univer-1.6.0/packages/sheets-sparkline-ui/lib/es/index.js) 的 `Nt`、`Mt`、`Ft`、`It`、`Rt`、`Lt`、`zt`、`Bt`、`Kt`；[sheets-sparkline ES](../../.research.local/univer-1.6.0/packages/sheets-sparkline/lib/es/index.js) 的 `je`、`Me`、`Ne`、`U`。使用 UTF-8 静态解码，打开 selector 和上下文根 ID 的字符偏移分别为 3812、3322，核心 remove ID 的字符偏移为 12059；这些是字符定位，不是源码行号。类型参数依据 [remove-sheet-sparkline.command.d.ts](../../.research.local/univer-1.6.0/packages/sheets-sparkline/lib/types/commands/commands/remove-sheet-sparkline.command.d.ts)、[set-sheet-sparkline.command.d.ts](../../.research.local/univer-1.6.0/packages/sheets-sparkline/lib/types/commands/commands/set-sheet-sparkline.command.d.ts) 和 [common/type.d.ts](../../.research.local/univer-1.6.0/packages/sheets-sparkline/lib/types/common/type.d.ts)。

确定修复：[sparkline-public-commands.ts](../../packages/office-studio/src/api/sparkline-public-commands.ts) 原来将省略 `isSingle` 映射为 `scope: 'group'`，会删除选区外同组成员；现在仅显式 false 映射整组，其余映射 `scope: 'item'`。复用 [sparkline-model.ts](../../packages/office-studio/src/features/sparkline/sparkline-model.ts) 的真实 clear planner 和同一内容命令，不新增算法、模型或校验。面板与 [FSparklineGroup](../../packages/office-studio/src/api/sparklines.ts) 的显式整组删除保持原契约。

根任务已同步 UI 接线：已静态复读 [sheet-context-menu.ts](../../packages/office-studio/src/components/spreadsheet/sheet-context-menu.ts) 的删除项显式传 true，以及 [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 的 `removeContextSparklines` 将省略值补为 true；显式 false 的整组路径继续保留。[sheet-context-menu.contract.test.js](../../packages/office-studio/tests/sheet-context-menu.contract.test.js) 同步参数预期；[sheet-sparkline-settings.browser.test.js](../../packages/office-studio/tests/sheet-sparkline-settings.browser.test.js) 新增一个 cell/row 参数化声明，展开两个真实 Canvas 右键删除场景，检查未选同组成员、其他组、源内容和撤销/重做/原生快照重开。两个共享生产文件及对应草稿由根任务修改，没有新增 UI 控件；草稿均未运行。

[sparkline-public-facade.contract.test.js](../../packages/office-studio/tests/sparkline-public-facade.contract.test.js) 新增一个参数化声明，展开省略、显式 true、显式 false 三种真实命令场景：选中 G1、选区外同组成员 G2 保留或删除、独立 south 组保留、单次历史、撤销/重做、原生快照重开。草稿尚未运行；不据此声明 Office 文件、浏览器/真实 IME、移动浮层或多人协作通过。

本轮保留差异：桌面侧栏由上游 330 宽侧栏改写为本地 Ant Modal 设置会话；本地编辑入口额外要求数据源可读；不冒充固定 UI 布局或完整 Pro 验收。Worker/Rust/WASM 大样本计算、外部/命名/3D 源、日期轴 Canvas、实际 Office 样本和真实多人仍按已有证据保留缺口。

本轮静态检查：本证据的 25 条文件链接均存在；限定公开命令、对应合同和本证据三个修改文件的 `git diff --check` 通过。上述只核对链接与空白，不改变全部测试后置、SHEET-26 未验收的状态。
