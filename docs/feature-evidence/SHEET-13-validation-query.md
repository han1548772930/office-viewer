# Sheets 验证列表索引、查询、缓存与标签布局

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-13 INDEX 列表创建与数字格式候选](#sheet-13-list-source-index-numfmt-2026-11-28)
- [SHEET-13 验证列表缓存、Rust 查询与 Ant 虚拟弹层](#sheet-13-validation-list-cache-query-2026-11-28)
- [SHEET-13 / SHEET-03 验证标签、候选颜色与自动尺寸](#sheet-13-validation-tag-dimensions-2026-11-28)

<a id="sheet-13-list-source-index-numfmt-2026-11-28"></a>

<a id="sheet-13-list-source-index-numfmt-2026-11-28--sheet-13-index-列表创建与数字格式候选"></a>

## SHEET-13 INDEX 列表创建与数字格式候选

续接日期：**2026-11-27（Asia/Shanghai 客户端日期）**；文件名沿用前批日期。固定参考为 Univer **v1.6.0**，HEAD **eaf4cfa04fabdbcfc922c692f3450459f8a29546**。已落盘的实现、未运行草稿和实际静态检查分别记录，全部行为仍为 **未验收**。

本续段沿用 [顶部入口和列表规则清点](SHEET-13-validation-controls.md#sheet-13-quick-dropdown-date)、[共享动态来源](SHEET-13-validation-controls.md#sheet-13-checkbox-feedback-dropdown-2026-11-28) 与 [规则事务](SHEET-13-validation-controls.md#sheet-13-checkbox-rule-cells-worker-2026-11-28)，没有新增 Ribbon 根或商业依赖。

<a id="sheet-13-list-source-index-numfmt-2026-11-28--固定来源与差异"></a>

### 固定来源与差异

[list-validator.ts](../../../univer/packages/sheets-data-validation/src/validators/list-validator.ts) 的 `supportedFormula/isValidListFormula` 在创建时只识别 IF、INDIRECT、CHOOSE、OFFSET 四个函数节点，或直接区域引用；[固定测试](../../../univer/packages/sheets-data-validation/src/validators/__tests__/list-validator.spec.ts) 覆盖 reference/IF/OFFSET 并拒绝 SUM。该白名单不能证明共享引用求值器只支持四函数。本地此前已经能读取 INDEX reference，本续段在 [validation-engine.ts](../../packages/office-studio/src/features/sheet-validation/validation-engine.ts) 的创建语法判断中加入 INDEX，允许 `=INDEX($D$1:$D$4,0,1)` 经面板和真实规则命令创建单选或多选规则。引用、错误、选择器、名称和权限仍复用共享 formula engine；没有另写 INDEX evaluator。**这是本地明确的创建扩展，与固定四函数白名单存在差异**。Office 样本及线上 INDEX 创建行为尚未独立验收，不把此改动冒称固定版 Univer 的已有 authoring 行为。

固定 [list-validator.ts](../../../univer/packages/sheets-data-validation/src/validators/list-validator.ts) 的 `getRuleFormulaResultSet` 和 [dv-list-cache.service.ts](../../../univer/packages/sheets-data-validation/src/services/dv-list-cache.service.ts) 的 `_getRuleFormulaResultSet` 对非 string 且带 number format 的值调用 `numfmt.format`。缓存保存最终 `list/listWithColor/set/colorMap`，颜色按去重后的候选位置映射。`ListValidator.isValidType` 将目标实际值转为文字后与候选做忽略大小写的比较；[dropdown-manager.service.ts](../../../univer/packages/sheets-data-validation-ui/src/services/dropdown-manager.service.ts) 将 `item.label` 同时作为 label/value，`handleSave` 写入所选文字。没有把候选文字反解析后修改来源单元格。

本地采用同样的可观察值关系。例如源值 `0.25`、源格式 `0%` 生成 `25%`；选择控件提交文字 `25%`，源数字及其缓存不变。格式化来源不额外创建 raw-value alias：目标原始数字 `0.25` 即使显示为 `25%`，也按固定验证路径的 `String(actual)` 比较。多选保留本项目已声明的 CSV 存储，包含逗号的 regional label 会正确加引号；固定版所用 JSON list 序列化仍是已记录的差异。

<a id="sheet-13-list-source-index-numfmt-2026-11-28--实现边界"></a>

### 实现边界

[validation-engine.ts](../../packages/office-studio/src/features/sheet-validation/validation-engine.ts) 在同一 permission-aware reference 结果内按稀疏单元格行优先顺序读取当前 scalar。非字符串值使用 [sheet-style-inheritance.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-style-inheritance.ts) 的实际格式继承，以及 [sheet-number-format.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-number-format.ts) / [number-format-render.ts](../../packages/office-studio/src/features/sheet-workbench/number-format-render.ts) 的唯一格式化路径。日期系统来自 workbook；地域通过可选 `region` 传入，不把 stale `display` 当成候选。源字符串保持原文字，不按数字格式强制数值化。

本地默认 General 保留既有 `String(scalar)` 路径；有意义的格式才交格式引擎。不可解释的导入格式返回原始 scalar 文字，并保留源格式/显示/值，不伪造当前格式化结果。这些与固定分支的具体错误格式/显式 General 处理仍需样本核对。源 View 和完整 merge 先于 value/style getter；隐藏 source 或嵌套公式依赖不输出候选。

[validation-list-input.ts](../../packages/office-studio/src/features/sheet-validation/validation-list-input.ts) 将 reference 颜色按最终候选索引映射到 Ant 标签，保持第一项的大小写去重行为；此前 reference source 的颜色被遗漏，现已接入。`sheetDataValidationOptions` / `validateSheetDataValidationChanges`、`sheetValidationListOptions` / `sheetValidationCellFeedback` 均增加末尾可选 `region`，旧调用缺省仍为 zh-CN。typed widget/no-op 校验、Canvas popup、反馈和规则预览使用同一地域与 source reader。widget target 的 `userId` 是内部验证上下文，未进入持久快照或 Worker DTO。

共享 [office-studio.ts](../../packages/office-studio/src/api/office-studio.ts) 和 [facade.ts](../../packages/office-studio/src/api/facade.ts) 的候选/验证调用由主任务接入 `regionalSettings.region.value`；单格输入、自动填充、剪贴板和范围 editor validator 的 source policy/地域沿共享路径协调。 [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 的批量准备和重填验证也传入地域/用户 reader，`useSheetImages` 上下文接同一 `officeRegion`，standalone 图片替换/删除的数据验证不再遗失当前地域。后续必须统一核对全部编辑路径，不能由一个控件草稿推断全局一致性。

Canvas 仍绘制内容，Vue/`antdv-next` 的 Form/Input/Checkbox/Tag/Popover 负责可替换控件；没有以 Table、整页 contenteditable 或额外 native UI 替代编辑器。主题沿 ConfigProvider/token，真实明暗、回焦和 IME 尚未运行验收。

<a id="sheet-13-list-source-index-numfmt-2026-11-28--未运行草稿"></a>

### 未运行草稿

- [sheet-validation-source.contract.test.js](../../packages/office-studio/tests/sheet-validation-source.contract.test.js)：纯 INDEX 面板创建/再读、单/多选 source、regional decimal/percent、字符串不数值化、当前公式/旧 cache、去重颜色、1900 特殊日/1904 epoch、继承格式以及源 value/style getter 权限顺序。
- [sheet-data-validation-commands.contract.test.js](../../packages/office-studio/tests/sheet-data-validation-commands.contract.test.js)：真实 INDEX set、候选/颜色、选择命令、源编辑、文档隔离历史、内部保存重开与 hidden-source no-op 拒绝。
- [sheet-validation-input.contract.test.js](../../packages/office-studio/tests/sheet-validation-input.contract.test.js)：真实 regional typed 选择、一次值事件、no-op、undo/redo、源数字不变与独立内部重开。
- [sheet-checkbox-feedback.browser.test.js](../../packages/office-studio/tests/sheet-checkbox-feedback.browser.test.js) 和 [fixture](../../packages/office-studio/tests/fixtures/sheet-validation-cell.html)：classic/grid × single/multiple，Ant Checkbox/Tag、深色主题、含逗号数字文字、历史与内部重开；该草稿强制 Canvas2D，尚未运行，不覆盖 WebGPU 或真实 Windows IME。

新增 [sheet-checkbox-bulk-workbench.contract.test.js](../../packages/office-studio/tests/sheet-checkbox-bulk-workbench.contract.test.js) 复用真实 Studio 与 Vue effectScope，固定结果 transport 仅控制异步时机，覆盖 pending/进度/双提交/取消重试、panel/quick 失活、sheet/workbook/user/input 更换和 dispose。草稿编写中发现并修正旧取消任务晚到 progress 覆盖同 owner retry，以及 quick 离开再返回恢复资格的问题；取消绑定提交时的 panel owner，不能取消后出现的另一 owner。没有执行 runner 或接受草稿数量作为运行证据。

<a id="sheet-13-list-source-index-numfmt-2026-11-28--实际静态检查"></a>

### 实际静态检查

本续段只读解析快照覆盖 **68 文件、68 scripts、7 Vue templates、7 styles、592 imports、23 Node parses**；**22 个 JS 草稿文件、271 声明、467 计划场景，运行 0**。其中 source 为 **14/33**、data-validation commands **14/24**、validation input **20/41**、checkbox-feedback browser **19/42**、bulk workbench **7/14**，分别为声明/计划而非通过数量。locale 集合为 **19 × 42 keys**。仅解析 TS/JS/SFC/PostCSS、核对本地引用、文档来源/链接及限定 diff；没有测试 runner、类型检查、Rust/WASM 检查、构建、dev、浏览器或性能验收。

<a id="sheet-13-list-source-index-numfmt-2026-11-28--后续缺口"></a>

### 后续缺口

完整数组/spill 和高级引用仍属于共享 formula engine。后续[标签与尺寸](SHEET-13-validation-query.md#sheet-13-validation-tag-dimensions-2026-11-28)以及[内联缓存/Rust 查询/Ant 虚拟 UI](SHEET-13-validation-query.md#sheet-13-validation-list-cache-query-2026-11-28)已落盘；大来源的 Worker/Rust 求值与完整动态依赖缓存仍未完成。此段 scalar 格式化沿现有 TS 引擎，没有测量大来源性能；不得据此声称主线程、大样本或端到端性能达标。上述 68 文件、271/467 和 19×42 keys 是来源批历史快照，不覆盖后续追加。真正的 Office 导出/独立重开、两渲染后端、结构编辑/协作权限、真实地域切换/输入法/焦点及可复现性能证据全部仍未验收。

---

<a id="sheet-13-validation-list-cache-query-2026-11-28"></a>

<a id="sheet-13-validation-list-cache-query-2026-11-28--sheet-13-验证列表缓存rust-查询与-ant-虚拟弹层"></a>

## SHEET-13 验证列表缓存、Rust 查询与 Ant 虚拟弹层

续接日期：**2026-11-27**，文件名沿用前批日期。固定 Univer **v1.6.0 / eaf4cfa04fabdbcfc922c692f3450459f8a29546**。功能 ID 为 SHEET-13，计算/内存属于 COMMON-11；承接[标签与尺寸](SHEET-13-validation-query.md#sheet-13-validation-tag-dimensions-2026-11-28)、[日期与列表输入](SHEET-13-validation-controls.md#sheet-13-validation-cell-input-2026-11-28)和[格式化来源](SHEET-13-validation-query.md#sheet-13-list-source-index-numfmt-2026-11-28)。已有真实生产接线和未运行草稿，状态仍为**开发中、未验收**。

<a id="sheet-13-validation-list-cache-query-2026-11-28--1-固定来源与入口"></a>

### 1. 固定来源与入口

| 来源 | 已核实的契约 | 本地实现及差异 |
| --- | --- | --- |
| [ListDropDown.tsx][sheet-13-validation-list-cache-query-2026-11-28--list-ui] 的 SelectList/ListDropDown | 搜索、候选颜色、选择与 Edit；以 toLowerCase 过滤并强调首个匹配片段；普通列表逐项 map | Ant Form/Input、Checkbox/Tag 和 Listy 虚拟列表；Rust 查询完整候选后仅可见行生成控件/回调；匹配片段后续已接，见[续接](#sheet-13-validation-list-cache-query-2026-11-28--match-highlights) |
| [dv-list-cache.service.ts][sheet-13-validation-list-cache-query-2026-11-28--list-cache] 的 getOrCompute/markRuleDirty | unit→sheet→rule 候选/颜色缓存；规则更新、移除与公式结果事件失效 | 仅内联列表持续缓存并隔离用户/地域；动态引用继续唯一公式读取链，没有完整依赖 epoch |
| [dropdown-manager.service.ts][sheet-13-validation-list-cache-query-2026-11-28--dropdown-manager] 的 handleSave | 候选 label/value 关系及真实提交 | 选择继续既有 typed 命令、候选顺序和内容历史；CSV、多选保持打开等差异沿前批记录 |
| [shape/layout.ts][sheet-13-validation-list-cache-query-2026-11-28--tag-layout] 的 layoutDropdowns | 当前单元格宽度下 item 换行，自动宽取最大布局行宽 | 本批未改变标签自动尺寸算法，不把全部标签宽度相加 |
| 本地 [Listy 类型](../../node_modules/antdv-next/dist/listy/interface.d.ts)/[实现](../../node_modules/antdv-next/dist/listy/index.js) | antdv-next 1.8.3 的 items/itemRender/rowKey/virtual/scrollTo 与动态测量 | 本地已安装源码为准；Context7 当前文档用于交叉参照，该版本没有独立索引文档 |

本批没有顶部工作区修改。常驻、扩展、More 溢出、上下文根的**入口增量分别为 0**；没有商业 SDK。缓存、索引、控件与草稿数均不作为功能完成数。

<a id="sheet-13-validation-list-cache-query-2026-11-28--2-缓存与来源所有权"></a>

### 2. 缓存与来源所有权

[validation-list-cache.ts](../../packages/office-studio/src/features/sheet-validation/validation-list-cache.ts) 提供 SheetValidationListReadCache。默认最多 **64 条目 / 8MiB 估算保留量 / 每规则 65,536 候选**，按 unit/sheet/user/region 隔离；签名包含 rule ID/type/formula1/formula2。内联候选可跨无关 revision 复用，颜色/文字/模式变化使用新签名。超出保留预算跳过缓存，**不截断候选**。候选对象和数组就地冻结，没有再复制完整候选对象集合。

LRU 估算包含签名、文字/颜色及对象/索引开销；它限制保留量，不是已测浏览器 heap 峰值。缓存不持有 workbook、源单元格、规则或权限对象。签名 getter、提取期间 clear/切换 scope 后，旧结果不能写入新 scope。

[validation-cell-options.ts](../../packages/office-studio/src/features/sheet-validation/validation-cell-options.ts)、[反馈宿主](../../packages/office-studio/src/components/spreadsheet/use-sheet-validation-feedback.ts)和[单格宿主](../../packages/office-studio/src/components/spreadsheet/use-sheet-validation-cell.ts)已实际消费缓存；读取先检查目标、合并与来源 View，owner/revision/user/region 更换后丢弃旧结果。引用和动态来源每次通过共享公式读取链；完整数组/spill、依赖版本及 volatile epoch 仍未实现。

Popup current/queryContext 检查目标 View 与最终 generation。旧 owner 的 options/selected 返回空数组；View 撤销结束原 lease，Edit 拒绝仍保留合法草稿。入口 token 包含区域与 sequence；关闭后宿主、投影视图替换或区域切换同样更新 generation，切回原值不会授权旧入口/延迟回焦。inputSession 仍位于原 watcher index 6，成功结束输入的例外保持。

<a id="sheet-13-validation-list-cache-query-2026-11-28--3-计算域与协议-2"></a>

### 3. 计算域与协议 2

分层为 Vue 控件→[查询宿主](../../packages/office-studio/src/components/spreadsheet/use-sheet-validation-list-query.ts)→[查询服务](../../packages/office-studio/src/features/sheet-validation/validation-list-query.ts)→既有 OfficeComputeClient/Worker→Rust。查询只产生派生索引，不修改权威单元格、规则或内容历史。

| 接口或数据 | 契约 |
| --- | --- |
| kind | validationListQuery；所有端仍使用协议 **2** |
| 新必需 WASM 导出 | create_validation_list_query(offsets, textBytes, queryBytes, control)；缺失接口/旧产物明确失败，不回退旧 API 或替代 matcher |
| 输入 | Uint32Array offsets 为偶数**字节偏移**，长度 rows+1；textBytes/queryBytes 为保留孤立 surrogate 的精确 UTF-16LE |
| 参数/窗口 | rowCount/textByteLength/queryByteLength/start/count；正窗口 count、字节/rows/安全整数上界在 TS/Rust 验证 |
| 大小写 | JS 无参数 toLocaleLowerCase 后编码；Rust 不重做大小写或修复 surrogate |
| 算法 | offset 验证、KMP prefix/搜索分块；不跨行匹配；total 与指定命中窗口 indices 分离 |
| 取消 | 每 16,384 工作单位使用既有 compute_yield 宏任务让出并检查取消；同步创建/边界复制沿客户端 terminate/recreate 策略 |
| 输出 | 独立 Uint32Array/total；验证完整窗口、所有索引边界与严格递增后原子发布，无部分成功 |

TS 域代码是 [protocol](../../packages/office-studio/src/compute/validation-list-query-protocol.ts)、[tasks](../../packages/office-studio/src/compute/validation-list-query-tasks.ts)、[results](../../packages/office-studio/src/compute/validation-list-query-results.ts)。Rust 算法是 [validation_list_query.rs](../../crates/office-compute/src/validation_list_query.rs)，浏览器适配是 [validation_list_query_wasm.rs](../../crates/office-compute/src/validation_list_query_wasm.rs)。compute protocol/tasks/guards/client/worker/loader/index、TaskKind 和 Rust lib 已接线。

两端相同预算公式（字节）：

```text
input  = (rows + 1) * 4 + textBytes + queryBytes
output = min(max(0, rows - start), count) * 4
peak   = input * 2 + queryBytes * 2 + output * 2 + 8MiB
```

peak 包含 Worker JS/linear-memory 输入、KMP prefix、保留与独立窗口输出；源模型、候选对象、宿主 retained source 和 GPU 内存另计。准备阶段另有候选/折叠文本的保守 admission，不把该公式当作全应用峰值或已测达标。

WASM 适配复用 office-wasm-bridge 的 serde-wasm-bindgen 控制 DTO、js-sys TypedArray、wasm-bindgen-futures/web-sys 宏任务让出与 buffer 边界。普通 JS 输入必须复制到 linear memory；输出同步创建独立有效区间 copy 后释放 Rust owner，再 transferable。无跨 await lease、整块 WASM memory transfer 或额外 Rust Vec clone。元数据保留 controlDtoConversions、输入/输出次数和字节；空 buffer 的有效复制与 transport/准备次数分别计量，不称全链路零拷贝。

<a id="sheet-13-validation-list-cache-query-2026-11-28--4-查询宿主与实际虚拟-ui"></a>

### 4. 查询宿主与实际虚拟 UI

查询服务保留一份 packed source，按 **1024 labels / 32,768 UTF-16 units** 分块准备，映射每 **2048 indices** 让出并检查 owner/取消。默认 Worker 阈值暂为 **1024 options / 65,536 text units**；小查询保留原 case-fold/substring/order 契约，阈值未经基准。compute client 使用 copy ownership，准备复制、Worker transfer 和 WASM 必要复制分开计量。

宿主保留一个当前 source、一个完成结果缓存和惰性有界 client；以 immutable options+query 复用结果，无关 revision 保持 matches 身份，避免多选后拆掉虚拟列表。单个 shallowRef view 原子发布结果/忙态/错误/进度。state/capability getter、成功/错误发布、finally 重查 token/pending，旧任务重入不能清空后继 source/结果/忙态。关闭、View 丢失、source/owner 替换与卸载取消并释放派生数据/自有 client。错误保留 errorCode，重试使用当前合法上下文。

[SheetValidationCellControl.vue](../../packages/office-studio/src/components/spreadsheet/SheetValidationCellControl.vue)已使用 Ant **Listy，显式 virtual=true**，动态行高与主题尺寸。仅可见 itemRender 创建 Checkbox/Tag/事件闭包，没有全量 UI 回调数组。搜索草稿/稳定 query 分离，compositionEnd 后更新查询；Ant Spin/Progress/Alert/Retry 展示真实准备/查询进度及错误。Form/Input/Checkbox/Tag/Popover/Button 均为 antdv-next 控件，沿统一 ConfigProvider/token，无新增原生可替换 UI。

[导航控制器](../../packages/office-studio/src/components/spreadsheet/sheet-validation-list-navigation.ts)使用完整结果索引处理 ArrowUp/Down/Home/End；Ant Checkbox 使用 roving tabIndex。scrollTo 后等待有限动态测量帧，各 scroll/await/focus 检查 owner/query/revision/IME。卸载释放 RAF，nextTick 后检查组件活性，过期请求不能聚焦后继行。

选择继续 **sheet.command.commit-validation-list-input** 与原候选排序/类型/验证、文档隔离内容历史、内部保存；查询/搜索/导航不新增内容历史。Office 保真及真实 UI/IME 尚未验收。

<a id="sheet-13-validation-list-cache-query-2026-11-28--5-未运行草稿与静态证据"></a>

### 5. 未运行草稿与静态证据

| 草稿 | 声明 / 计划 | 目标场景 |
| --- | ---: | --- |
| [列表缓存](../../packages/office-studio/tests/sheet-validation-list-query.contract.test.js) | 9 / 20 | 内联身份/签名、LRU/预算、scope/权限与 clear/提取重入；引用不伪造持续缓存 |
| [查询协议/服务](../../packages/office-studio/tests/sheet-validation-list-query.contract.test.js) | 14 / 49 | UTF-16/locale、字节/窗口、独立 buffer、预算、实际 client ownership/计量、取消与所有索引边界/顺序 |
| [查询宿主/导航](../../packages/office-studio/tests/sheet-validation-list-query-host.contract.test.js) | 17 / 39 | source 重用、权限/卸载/惰性 client、成功/失败/finally 重入、虚拟索引/动态测量 |
| [Popup 宿主](../../packages/office-studio/tests/sheet-validation-cell-host.contract.test.js) | 20 / 31 | 原输入；内联身份/revision、View/region、关闭后投影视图替换再恢复的旧入口/延迟焦点；Studio/standalone×assignment/receiveView |
| [真实浏览器](../../packages/office-studio/tests/sheet-validation-cell.browser.test.js) | 23 / 45 | 原日期/列表；classic/grid 明暗、真实 Rust 长列表 End/Home/颜色/历史/内部重开、IME 稳定搜索和 Worker progress 切表取消 |
| [Rust 纯内核](../../crates/office-compute/src/validation_list_query/tests.rs) | 6 声明，运行 0 | 独立小窗口 oracle、KMP/步进、surrogate/不跨行、offset/形状/预算和消费状态 |
| [真实 WASM 绑定](../../crates/office-compute/tests/wasm_validation_list_query.rs) | 3 声明，运行 0 | Worker DTO、linear-memory 别名拒绝、复制/变更/grow/release、宏任务让出/重新创建 |

JS oracle/异步 adapter 仅在草稿中控制比较/时机，不是生产第二权威。[浏览器 fixture](../../packages/office-studio/tests/fixtures/sheet-validation-cell.html)只观测真实 OfficeComputeClient；缺少新查询 WASM 产物时长列表草稿失败，不 skip。既有 wasm-protocol-v2/slicer-member mocks 已补新必需接口，并独立覆盖遗漏查询绑定。

限定代码静态检查已通过：累计 **86 文件、86 scripts、7 Vue templates、7 styles、715 本地引用、28 Node 语法解析**；**27 JS 草稿、366 声明 / 663 计划，运行 0**。四个新增 Rust 文件和共享 lib/control 单独登记，累计 **10 Rust 文件**只读核对模块/接口路径与声明，不执行 Rust 编译或测试。

文档/来源/locale 静态检查已通过：**11 文档、278 本地链接（含 51 固定来源链接）、2 anchors、12 唯一固定 GitHub 源路径；19 locales×47 keys**，包含新增的 19×5 query keys。全部 **107 修改文件**的冲突标记、尾随空白和 replacement character 检查通过；限定 git diff --check 通过。固定参考 HEAD 正确且工作树无修改；这些结果只核对来源、语法、路径、文本与计数，不执行产品验证。

旧 76 文件/664 引用/319 声明/541 计划/19×42 keys 属于尺寸批历史快照，不覆盖本次缓存/查询或旧文件追加。当前没有运行测试、类型检查、构建、Rust/WASM 检查、dev、浏览器、Office 往返或性能基准，全部行为保持未验收。

<a id="sheet-13-validation-list-cache-query-2026-11-28--6-剩余实施与统一验收"></a>

### 6. 剩余实施与统一验收

1. 完整动态依赖/数组/spill、volatile epoch 与大来源求值仍属唯一共享公式引擎。当前查询在 Rust/Worker 分块，来源公式求值仍同步；查询迁移不表示来源引擎迁移。
2. 单个长字符串 toLocaleLowerCase 仍整串同步；编码/查询分块不能消除它。固定 Univer 使用 toLowerCase，本地保留原无参数 toLocaleLowerCase，默认 locale 差异仍需核实。匹配片段已在下述续接实现，运行验收仍后置。
3. 统一验证先生成匹配协议 2/新必需接口 WASM，再执行合同、Worker 绑定、真实 Listy/IME、两后端/主题/焦点/权限、编辑→历史→内部保存重开，以及 XLSX 导出/独立重开。
4. 用同一普通/大样本比较原查询、TS 小路径和 Worker/Rust 端到端路径，记录设备/浏览器/后端、规模/冷热、准备/查询/滚动/编辑帧、长任务、每类复制/transfer、JS/WASM/GPU 内存。未实测，不声称优化、全链路零拷贝或大样本达标。
5. Studio 的 refreshWorkbookAutoRowHeights currentUserId、detached sheetViewCellAt tables、Canvas 空白格/继承范围主题 table filter context 仍由主任务协调；本批未覆盖其在途文件，沿尺寸证据保留缺口。

<a id="sheet-13-validation-list-cache-query-2026-11-28--match-highlights"></a>

<a id="sheet-13-validation-list-cache-query-2026-11-28--7-搜索匹配片段续接"></a>

### 7. 搜索匹配片段续接

沿固定 SelectList 的首个匹配片段契约，[validation-list-highlight.ts](../../packages/office-studio/src/features/sheet-validation/validation-list-highlight.ts)将与查询相同的无参数 locale 折叠索引映射回原文字。在 Intl.Segmenter 可用时强调完整 grapheme，处理 İ 扩展、土耳其组合点收缩、立陶宛附加点、组合字符和 emoji ZWJ，保留原始 label/value。低层搜索仍可匹配 surrogate 单元，但 UI 不把成对 surrogate/完整 grapheme 拆为强调片段。没有 Segmenter 时沿已有文本布局的 code-point 回退，完整 grapheme 能力仍需补齐。

仅可见 itemRender 创建强调 span，颜色仍由原 Ant Tag 管理，字重使用统一主题 fontWeightStrong；没有新交互控件、候选/命令/历史或协议变化。助手只遍历命中前缀，不建立全量索引映射数组；整串折叠仍同步，未测性能，不称优化达标。query 草稿在 IME 中变化不改稳定搜索的强调片段，compositionEnd 后同步新结果。

新增[Unicode 强调合同](../../packages/office-studio/tests/sheet-validation-list-query.contract.test.js)包含固定边界与原文字重组、空/无匹配、土耳其/立陶宛及无 Segmenter 场景；既有真实浏览器草稿追加 IME 前后文字与主题字重检查。草稿未运行，上述 86 文件/366 声明/663 计划等为查询批静态快照，不覆盖此续接。

[sheet-13-validation-list-cache-query-2026-11-28--list-ui]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/views/dropdown/ListDropDown.tsx
[sheet-13-validation-list-cache-query-2026-11-28--list-cache]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-data-validation/src/services/dv-list-cache.service.ts
[sheet-13-validation-list-cache-query-2026-11-28--dropdown-manager]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-data-validation-ui/src/services/dropdown-manager.service.ts
[sheet-13-validation-list-cache-query-2026-11-28--tag-layout]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-data-validation-ui/src/views/widgets/shape/layout.ts

---

<a id="sheet-13-validation-tag-dimensions-2026-11-28"></a>

<a id="sheet-13-validation-tag-dimensions-2026-11-28--sheet-13--sheet-03-验证标签候选颜色与自动尺寸"></a>

## SHEET-13 / SHEET-03 验证标签、候选颜色与自动尺寸

续接记录日期：2026-11-27。固定 Univer v1.6.0：eaf4cfa04fabdbcfc922c692f3450459f8a29546。状态：**开发中，未验收**。本记录承接[日期与列表输入](SHEET-13-validation-controls.md#sheet-13-validation-cell-input-2026-11-28)、[复选框与反馈](SHEET-13-validation-controls.md#sheet-13-checkbox-feedback-dropdown-2026-11-28)、[列表源 INDEX 与数字格式](SHEET-13-validation-query.md#sheet-13-list-source-index-numfmt-2026-11-28)，不替代完整 Sheets / Docs / Pro 目标。

<a id="sheet-13-validation-tag-dimensions-2026-11-28--1-固定源码与入口"></a>

### 1. 固定源码与入口

| 固定来源 | 已核实的可观察契约 | 本次本地处理 |
| --- | --- | --- |
| [ListValidator][sheet-13-validation-tag-dimensions-2026-11-28--list-validator] skipDefaultFontRender/getExtraStyle/getOptionColor | 单选 default/custom 胶囊；arrow/text 保留普通文字并使用所选候选底色；OVERFLOW 转为 CLIP | 胶囊与普通文字分路；候选底色属于派生层，不改作者 fill；列表格不向邻格溢出 |
| [ListMultipleValidator][sheet-13-validation-tag-dimensions-2026-11-28--multiple-validator] | 多选 CSV 存储/读取，始终跳过默认 font，由独立 widget 绘制 | 保留引号、逗号、换行、无效现有值；本地 text 模式的普通文字是现有本地扩展 |
| [DropdownWidget][sheet-13-validation-tag-dimensions-2026-11-28--single-widget] calcCellAutoHeight/Width | 文字宽度扣除 icon/padding；自动高使用无限高度；text 模式交还普通文字测量 | 单选 arrow 普通文字绘制与 auto-fit 使用相同尾部槽；标签使用共享布局 |
| [DropdownMultipleWidget][sheet-13-validation-tag-dimensions-2026-11-28--multiple-widget] calcCellAutoHeight/Width | 两个自动尺寸入口共用 layoutDropdowns | 多选绘制和自动高/宽共用一份几何 |
| [shape/layout.ts][sheet-13-validation-tag-dimensions-2026-11-28--tag-layout] layoutDropdowns | item 按当前宽度换行；自动宽采用最大布局行宽度 | 保留 item 换行及最大行宽；补不同标签高度的同行排列 |
| [shape/dropdown.ts][sheet-13-validation-tag-dimensions-2026-11-28--tag-shape] | 标签底色、文字裁剪和装饰线 | polygon/text/line 使用同一 affine matrix，文字另有局部裁剪 |
| [DataValidationRenderController][sheet-13-validation-tag-dimensions-2026-11-28--dv-render] | AutoHeight/Width interceptor 与规则修改后的重算 | 添加/删除/范围和模式变化失效旧、新范围内的稀疏已填充行 |
| [DataValidationListCacheService][sheet-13-validation-tag-dimensions-2026-11-28--list-cache] | 按 unit/sheet/rule 缓存候选、颜色/索引；规则和公式结果变化失效 | 尺寸批时仅有单次操作缓存；后续[内联持续缓存与查询](SHEET-13-validation-query.md#sheet-13-validation-list-cache-query-2026-11-28)已落盘，动态依赖 epoch 和来源求值仍未完成 |

本批没有顶部 Ribbon 修改。常驻根、扩展根、More 溢出根、上下文根的**入口增量分别为 0**。新增 helper、标签数和草稿数均不计为功能完成数。原验证管理、快捷下拉和日期的入口来源仍见[验证入口](SHEET-13-validation-rules.md#sheet-13-data-validation)、[快捷入口](SHEET-13-validation-controls.md#sheet-13-quick-dropdown-date)。原 sheet.command.set-row-is-auto-height、sheet.command.set-col-auto-width、手动行高列宽及别名继续走共享命令和内容历史。

<a id="sheet-13-validation-tag-dimensions-2026-11-28--2-已落盘的本地实现"></a>

### 2. 已落盘的本地实现

- [validation-tag-layout.ts](../../packages/office-studio/src/features/sheet-validation/validation-tag-layout.ts) 是唯一标签布局。CSV 标签使用候选的 canonical spelling/颜色；未知现有值仍可见。单选 arrow/text 交还普通文字，default/custom 使用标签，多选保留逐 item 换行。
- 长标签内部换行服从单元格 wrap，显式换行总是保留。竖排保持完整 grapheme。旋转、缩进、居中不缩进和 shrink-to-fit 使用共享字体/几何；自动高忽略固定高度，自动宽不缩小、也不在标签内部换行。
- [validation-cell-tags.ts](../../packages/office-studio/src/rendering/spreadsheet/validation-cell-tags.ts) 用现有 matrix/localClip 生成共享 Canvas2D/WebGPU 命令。标签底色、文字、下划线和删除线整体旋转/缩小；只为相交标签和文字 fragment 发出命令，固定行高通过裁剪保留完整自然布局。
- [validation-cell-options.ts](../../packages/office-studio/src/features/sheet-validation/validation-cell-options.ts) 只对请求主格读取格式化候选。合并范围及全部来源均检查 View；同一规则在一次读取中求值一次，输出只有 label/color，不携带 workbook、源 DTO 或规则。显式空候选集合不回退为引用源颜色。
- [use-sheet-validation-feedback.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-validation-feedback.ts) 的 read/readTagOptions 共用已有前后 owner、模型、revision、内容历史 generation、用户和区域检查。前者保持 popup blocker，后者允许画布在弹窗打开时保留候选颜色；读取中切换上下文会丢弃完整结果。
- [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) → [SpreadsheetCanvas.vue](../../packages/office-studio/src/components/spreadsheet/SpreadsheetCanvas.vue) → [scene.ts](../../packages/office-studio/src/rendering/spreadsheet/scene.ts) 已传候选 reader。反馈与标签候选共用可见格/选中格坐标；scene 只消费候选结果，不新增列表公式求值。单选 arrow/text 颜色置于作者 fill 之后、现有条件格式 fill 之前；此顺序是本地选择，尚未在两后端验收。
- [sheet-auto-fit.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-auto-fit.ts) 标签和普通文字通过 sheetViewCellAt 测量有效继承样式。arrow 普通文字扣相同尾部槽；零宽度的列可重新自动适应，手动/大纲隐藏原因仍按共享可见性契约排除。
- [sheet-axis-dimensions.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-axis-dimensions.ts) 包含作者样式、目录引用、clear 属性、themeStyle、类型、缩进/对齐等尺寸签名。workbook 默认样式、目录、范围主题和表过滤造成的 zebra 样式变化会重算；引用列表源变化会失效相应目标范围。未改变的共享 worksheet 在构建完整 cell view 前跳过；确需修改其尺寸时先复制 worksheet，保护旧内容历史对象。
- [use-sheet-axis-dimensions.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-axis-dimensions.ts) 捕获用户、区域及同步上下文 generation。源 getter、候选测量或 prepareView 中的切换会在发布前丢弃候选；applyView 后的切换阻止旧通知，保存的 current 回调和 nextTick 焦点检查同一上下文。用户或区域切换会清除原尺寸弹窗；切回原值不会重新授权旧回调。共享 axis host 未被本批修改。

内容事务仍是唯一权威源。标签布局、反馈、候选 Map 和渲染矩阵不写快照。自动尺寸写入已有 rowAutoHeights/rowAutoHeightSpans/columnWidthSpans，由已有文档历史、内部保存及 Office 轴适配消费。**本批没有执行内部重开或 XLSX 往返，未确认文件保真**。

<a id="sheet-13-validation-tag-dimensions-2026-11-28--3-内部接口与共享接线"></a>

### 3. 内部接口与共享接线

新增均为可选内部接口，公共 workbook schema 和 Worker/WASM 协议没有本批增量：

| 接口 | 含义 |
| --- | --- |
| SheetValidationTagOptionsReader(positions) | 请求主格的只读候选 Map |
| SheetValidationTagOptionsAt(row, column) | 场景/尺寸消费已准备候选 |
| createSheetValidationTagOptionsResolver(workbook, sheetId, userId?, region?) | 在同步快照上下文按规则缓存；调用者负责 owner/revision 生命周期 |
| SheetAutoFitOptions.styleContext/validationTagOptions | 有效 workbook 样式和候选来源 |
| SheetAxisDimensionOptions.userId | 自动尺寸的来源 View 上下文 |
| refreshSheetViewAutoRowHeights(..., previousStyleContext?, invalidatedValidationRanges?) | 比较旧上下文及引用列表源失效 |

refreshWorkbookAutoRowHeights 已为每张表取 workbook 样式/候选。主动尺寸 API 的 [sheet-axis-dimension-commands.ts](../../packages/office-studio/src/api/sheet-axis-dimension-commands.ts) 已传入 candidate model 的 styleContext、currentUserId 和候选 resolver。standalone 分支已传 candidate view 的继承样式；仅自动尺寸/grow 通过既有 adapter 准备候选领域模型及 resolver，并用本地捕获的用户、区域和 generation 保护读取、准备、发布与后续回调。上述两个 caller 已落盘，运行验收仍后置。

共享 Studio/Facade 和 adapter 文件仍由主任务协调，本子任务未覆盖在途修改。Studio 对 refreshWorkbookAutoRowHeights 的调用尚需传入 currentUserId；detached sheetViewCellAt 默认样式上下文仍缺 tables，Canvas 空白格/继承范围主题的表过滤上下文尚待补齐。不得用本批服务函数或草稿记为这些共享缺口已完成。

<a id="sheet-13-validation-tag-dimensions-2026-11-28--4-尺寸与行为差异"></a>

### 4. 尺寸与行为差异

固定 multi shape 的 cell 横/纵 padding 为 6/6、tag 为 4/0、gap 为 4、icon slot 为 14；本地 cell 为 4/4、tag 为 6/3、gap 为 4、Ant 尾部槽为 22、圆角为 4。固定 glyph 高度来自 ascent/descent，本地标签使用共享 point→CSS-pixel fontSize 行盒。这些差异使本地标签有较大的纵向留白，本批保持绘制与测量一致，不声称像素相同。

固定 widgets 未显式处理标签旋转、缩进和缩小；本地将它们作为共享单元格样式扩展。长标签内部换行、不同高度的同行居中及文字 fragment 裁剪也按本地文本布局实现。字体、缩放、冻结合并、窄列、明暗主题、两绘制后端及真实交互仍待验收。

<a id="sheet-13-validation-tag-dimensions-2026-11-28--5-静态结果与未运行草稿"></a>

### 5. 静态结果与未运行草稿

本批只执行读取、语法、引用、计数检查：累计 **76 文件、76 段脚本、7 个 Vue 模板、7 段样式、664 处本地引用、25 次 Node 语法解析**通过，包含两个 caller 的最新接线及 standalone 上下文保护。没有执行产品功能、测试 runner、类型检查、前端构建、Rust/WASM 检查、dev、浏览器或基准。计数只覆盖本子任务静态文件集。

| 草稿 | 声明 / 计划 | 待执行行为 |
| --- | ---: | --- |
| [标签布局合同](../../packages/office-studio/tests/sheet-validation-tag-layout.contract.test.js) | 14 / 25 | CSV/颜色、源读取次数、权限、owner 重入、换行、不同高度、grapheme、旋转/缩进/隐藏箭头/缩小、独立尺寸几何、可见 fragment |
| [Canvas 验证格合同](../../packages/office-studio/tests/rendering/spreadsheet-validation-cells.contract.test.js) | 11 / 17 | 原标签/冻结合并；引用颜色、arrow/text 文字与裁剪、隐藏箭头、离屏 overflow、View 拒绝不调用候选 reader |
| [轴尺寸合同](../../packages/office-studio/tests/sheet-axis-dimensions.contract.test.js) | 29 / 38 | 原轴/权限/历史；规则范围、作者/引用/clear/theme 样式、表过滤 band、历史对象保护、源变化、真实 Studio 验证命令→同一尺寸历史→内部重开→手动尺寸；真实 Facade 继承字体/旋转自动列宽独立预期 68px；standalone 引用候选/无 ID，以及 getter/测量/准备/发布/延迟焦点/弹窗的用户和区域重入 |
| [复选框/反馈浏览器](../../packages/office-studio/tests/sheet-checkbox-feedback.browser.test.js) | 21 / 46 | 原复选框/反馈/源/Worker；新增 classic/grid 多选行高、列宽、Ant trigger、历史与内部重开 |

累计 24 份 JS 草稿为 **319 声明 / 541 计划例，运行 0**。standalone 新草稿使用 effectScope/shallowReactive，并在 finally 中释放 watcher 与可选 Studio。test.each 与外层 classic/grid 循环分开计算；声明数不是运行或功能覆盖证明。旧 74 文件、648 引用、311/527、68 文件、592 引用、271/467 和更早 67 文件结果仍为历史快照，不覆盖本批。

<a id="sheet-13-validation-tag-dimensions-2026-11-28--6-继续实施与统一验收"></a>

### 6. 继续实施与统一验收

1. 协调共享 Studio 的 currentUserId 与 adapter 的 table context；空白范围主题在 Canvas 上的表过滤继承仍属共享缺口。主动 API/standalone caller 已接线，运行验证留待统一阶段。
2. 与唯一公式引擎协调 array/spill、外部/结构化/动态引用的完整列表源。后续[列表缓存/查询批](SHEET-13-validation-query.md#sheet-13-validation-list-cache-query-2026-11-28)已接内联跨 revision 缓存、Rust/Worker 查询、取消/预算与 Ant 虚拟 UI；大来源求值和完整动态依赖 epoch 仍未实施，尺寸算法保持原最大布局行宽契约。上述 76 文件等数字只属于尺寸批历史快照。
3. 统一阶段执行合同、真实 Studio/浏览器闭环和 UI 核对；验证 Ant 控件主题、弹层、焦点、IME、冻结合并及两后端。本批没有新增原生可替换控件。
4. 用真实 XLSX 样本验收验证规则、颜色、行列尺寸及手动/自动模式的导出/独立重开；内部 JSON 草稿不替代 Office 验收。
5. 同一大样本记录源读取、标签布局、首屏/滚动/编辑/缩放、长任务、Worker/WASM 传输/复制和 JS/WASM/GPU 内存；未实测，不宣称优化或达标。

[sheet-13-validation-tag-dimensions-2026-11-28--list-validator]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-data-validation/src/validators/list-validator.ts
[sheet-13-validation-tag-dimensions-2026-11-28--multiple-validator]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-data-validation/src/validators/list-multiple-validator.ts
[sheet-13-validation-tag-dimensions-2026-11-28--single-widget]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-data-validation-ui/src/views/widgets/dropdown-widget.ts
[sheet-13-validation-tag-dimensions-2026-11-28--multiple-widget]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-data-validation-ui/src/views/widgets/dropdown-multiple-widget.ts
[sheet-13-validation-tag-dimensions-2026-11-28--tag-layout]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-data-validation-ui/src/views/widgets/shape/layout.ts
[sheet-13-validation-tag-dimensions-2026-11-28--tag-shape]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-data-validation-ui/src/views/widgets/shape/dropdown.ts
[sheet-13-validation-tag-dimensions-2026-11-28--dv-render]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-data-validation-ui/src/controllers/dv-render.controller.ts
[sheet-13-validation-tag-dimensions-2026-11-28--list-cache]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-data-validation/src/services/dv-list-cache.service.ts
