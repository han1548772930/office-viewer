# 切片器成员、样式、Canvas 交互与 Worker

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-25：成员窗口、Canvas caption 与 Date metadata 的 Worker/Rust/WASM 路径](#sheet-25-slicer-member-worker)
- [SHEET-25：切片器显示设置与排序 UI](#sheet-25-slicer-settings-ui)
- [SHEET-25：切片器与时间线样式资源](#sheet-25-slicer-style-resources)
- [SHEET-25 / SHEET-21：切片器、时间线 affine 与 Ant 画布控件](#sheet-25-slicer-timeline-affine)
- [SHEET-25：共享切片器的 typed 成员与 Table 原生限制](#sheet-25-slicer-typed-members)

<a id="sheet-25-slicer-member-worker"></a>

<a id="sheet-25-slicer-member-worker--sheet-25成员窗口canvas-caption-与-date-metadata-的-workerrustwasm-路径"></a>

## SHEET-25：成员窗口、Canvas caption 与 Date metadata 的 Worker/Rust/WASM 路径

记录日期：2026-11-26。状态：**实现、合同/浏览器/binding 草稿和基准入口已落盘，未验收**。

本轮仅静态读取与编辑；未执行测试、类型检查、构建、Cargo/Rust/WASM、dev、服务、浏览器、性能基准或 `git diff --check`。没有通过数、实测耗时、内存峰值或优化结论。此记录补充[共享缓存选项](SHEET-25-slicer-connectivity.md#sheet-25-slicer-cache-options)，不将计划用例数作为功能完成证明。

<a id="sheet-25-slicer-member-worker--固定来源与可观察契约"></a>

### 固定来源与可观察契约

固定 OSS：`E:/rust_test/univer` v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。以下发布类型/ES 仅作静态研究，没有安装或执行商业 SDK。

| 来源 | 本地保留的契约、差异与未核实项 |
| --- | --- |
| [FSheetSlicer.getItems](../../.research.local/univer-1.6.0/packages/sheets-slicer/lib/types/facade/f-slicer.d.ts)，约 438–455 行 | 防御性 raw typed window，默认 start=0/count=100，业务 cap 默认 200，真实 total；取消、source invalidation、unit/plugin disposal 拒绝；读取不改 selection/startItem。正式 getItems 没有加入 label/selected/partial 字段 |
| [SlicerMemberIndex.build/getWindow](../../.research.local/univer-1.6.0/slicer/lib/types/member-index.d.ts) | 建完整成员索引后按 availability/hide/dataAtTop 返回 bounded window；本地 typed 去重、最终排序与投影由 Rust 实现 |
| [cache enums/options](../../.research.local/univer-1.6.0/slicer/lib/types/definition.d.ts) | 三种 crossFilter 和四项共享 options；沿用已有 cache author/command/history/save 协议，没有另建过滤引擎 |
| `.research.local/univer-1.6.0/sheets-slicer/lib/es/plugin-Bf1aigaL.js` 的 `_comparator/_calendar/_getAvailability/_availableKeys`；具体研究结论见[前批记录](SHEET-25-slicer-connectivity.md#sheet-25-slicer-cache-options) | typed 次序 blank/number/date/string/boolean/error；显式 customListSort 生成长/短月份与星期，hide 优先于 AtTop，none 全部 hasData=true。普通文字继续本地 Intl.Collator numeric/base；上游全部 locale flags 尚未运行核实 |
| [原 Canvas layout](../../packages/office-studio/src/features/slicer/slicer-renderer.ts) 和 [caption item state](../../packages/office-studio/src/features/slicer/slicer-record-selection.ts) | 原工作台按 raw caption 合并同名 typed 项，hasData OR；checked/partial 来自所有源行。Canvas 模式保留这些本地 UI 契约，包括隐藏行参与 partial 和 Date ISO 原 caption；不改变正式 raw API |

本批没有新增顶部常驻、扩展、溢出或上下文入口；仍参考[顶部来源清点](SHEET-RIBBON-SOURCE-INVENTORY-2026-11-21.md)。UI 和 Pro 能力继续按完整项目范围交付。

<a id="sheet-25-slicer-member-worker--模块与三种查询"></a>

### 模块与三种查询

按[完整工作台架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture)与[WASM 平台契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)，计算属于 `office-compute`，七个 TypedArray 经既有协议 2 计算队列转移到真实 Worker；模型读取和小窗口投影属于 feature adapter，Vue/Pinia/Ant 不承担算法。

- `SlicerMemberQueryService.getItems`：真实 Worker 中产生 typed total/window，仅返回 `{ key, value: RecordValue, hasData }`。保留 defaults/cap/defensive value；输出不会改作者 selection、options 或 startItem。
- `getDisplayMemberWindow`：本地 Canvas API，返回 `{ total, items: { key, value, label, hasData, selected, partial }[] }`。Rust 先按 typed identity 去重、排序及 hide/AtTop，再在完整投影上折叠同 caption，最后取窗口。total 为 caption 数；同 caption 不会跨窗口重复。selected 表示全选，partial 表示混选，两者互斥。
- `getSourceMetadata(workbook, slicer, context, signal?)`：只扫描 typed Date，返回真实分组/来源信息和 fractional serial bounds；cached Date 有效，普通 number、ISO text、numeric text、cached error 不推测为日期。第四参数复用同一准备/等待/发布取消链。

正式 items 和本地 Canvas 共用 `queryMemberWindow`。返回的 first-occurrence source offsets 仅在内部使用；host 对最多 200 个代表行读取原 cell，恢复 typed value 与 `String(cell?.value ?? '')` caption，没有为 label/状态再扫全源。Date 的 ISO 原值因此不会被 serial caption 替换。

Canvas 全选/半选在完整源上按原 caption 聚合，独立于 typed 代表行和 hide 投影。同 typed Date 的 ISO/serial 原 caption 可以不同；部分行的 native predicate 结果也可以不同。先聚合源 caption 的 selected/unselected，才能保持原行为。显示 hasData 则由投影后的 typed 成员合并。

Root 正在接 Canvas 异步 view cache/controller、Facade 本地入口和 renderer 消费；完成状态需以 Root 的后续证据和正式对齐清单为准。本记录不把 controller、Ant 覆盖层、焦点、IME 或实际画布行为标为已验收。既有同步 `getSlicerDisplayMembers` 仍保留，亦用于明确的 JS 基准。

<a id="sheet-25-slicer-member-worker--协议字典与权威算法"></a>

### 协议、字典与权威算法

`kind='slicerMembers'`，`params.mode='items'|'canvas'|'metadata'`。`params` 明确 rowCount、dictionaryCount、textByteLength、start/count、locale 和四项 cache options。

| buffer | items/metadata | Canvas |
| --- | --- | --- |
| `values: Float64Array` | 每源行数值、Date serial、boolean 0/1；其余为 0 | 同一 typed 语义 |
| `states: Uint8Array` | blank0/number1/date2/string3/boolean4/error5 | 同一 typed 语义 |
| `textIds: Uint32Array` | rowCount，String/Error 的 raw dictionary ID；其余 UINT32_MAX | 2×rowCount：前段 raw IDs，后段每行 source-caption IDs；raw error 和显示 caption 可以不同 |
| `availability: Uint8Array` | 每源行 0/1 | bit0=hasData，bit1=selected；不存在两个冲突的来源状态引擎 |
| `textOffsets/textBytes/textRanks` | exact UTF-16LE 字典、Worker Intl ranks | raw text/captions 共用同一 interned 字典 |

UTF-16LE 保留 empty string、嵌入 null、emoji 和不同 lone surrogate，不通过 TextEncoder 替换造成 identity 合并。Rust 验证 dictionary exact interning、偏移、rank 和 typed row 数据；locale/calendar 相等 rank 仍保留不同 raw identities，稳定保留 source tie 顺序，降序不倒置相等项。

Worker 只承担 locale 边界：共享 Intl.Collator 与本地 calendar comparator，分块解码、稳定 merge 生成 rank。Rust 是 typed dedup、重复 availability OR、最终稳定排序、hide/AtTop、caption fold/tri-state、真实 total/window 和 typed Date bounds 的单一权威。none 忽略 hide 且 hasData=true；hide 优先于 AtTop。

两个结果 buffer 是 requested `indices:Uint32Array` 和 `hasData:Uint8Array`。items 输出 hasData 仍为 0/1；Canvas 输出 bit0=hasData、bit1=fully selected、bit2=partial，允许 0–5，拒绝 contradictory full+partial。metadata 返回真实 Date count/bounds、空数组、total=0。缺 Date 的 min/max 序列化为 null，桥接实际使用 `serialize_missing_as_null(true)`。

加载器要求真实 `create_slicer_members`，缺接口的旧产物明确拒绝；没有生产 JS fallback。需要后续统一重新构建 `public/compute`，本轮未构建或改写产物。

<a id="sheet-25-slicer-member-worker--所有权预算取消与平台调用"></a>

### 所有权、预算、取消与平台调用

主线程只准备源 typed columns、literal text/caption 字典与既有 availability/selection 谓词。每查询默认 256 MiB、服务最多 32 在途查询；准备期间累计所有 owner 的预留峰值，超预算拒绝。执行队列继续使用已有共享 `OfficeComputeClient`，无需为 task 单独创建新 worker pool。

两端预算公式相同，`r=rows,d=dictionaryCount,t=textByteLength`：

```text
I = (canvas ? 18 : 14)*r + 8*d + 4 + t
O = metadata ? 0 : 5*min(count,r)
estimatedPeak = 2*I + 128*r + 160*d + 2*t + 2*O + 8 MiB
```

这是 admission estimate，排除原模型 heap，不能报告为实测峰值。JS→Worker 转移七个独占 buffer；Rust copy-in 每个非空 buffer，最多七次、字节数为 I；输入 Vec 移入 owner，不 clone bulk。只复制有效 requested 输出，最多两次、实际字节数为 windowLength×5。空输出依然转移两个独立、可读的零长度 buffer；host 使用 caught zero-length constructor probe 拒绝 detached empty view。

Rust 复用 [bridge DTO](../../crates/office-wasm-bridge/src/dto.rs)、[buffer/lease](../../crates/office-wasm-bridge/src/buffers.rs) 和 [scheduler](../../crates/office-wasm-bridge/src/scheduler.rs)：`serde-wasm-bindgen` 实际转换 control DTO；`js-sys` 实际 copy/view/TypedArray；`compute_yield()` 实际进入共享 `wasm-bindgen-futures` Future/Promise 和 `web-sys` Worker/browser 宏任务让出。输出 helper 在 JS 分配后取得同步不可重入 lease，视图不跨 await；每次按当前 memory 重建，禁止转移整个 linear memory。

查询默认总 deadline 30 秒，包括源准备/排队/初始化/等待；准备和输出发布复查 unit、source revision、permission owner。等待期间有 owner-bound 50ms 复查，失效 abort 同一 signal。interval、timeout、abort listener、memory reservation 均在 finally 释放。Worker rank 和 Rust step 使用真实让出；candidate/result 均 finally free。较大的构造/copy/字典 hash 尚是单次调用，依赖现有 cancellation grace 后 kill/recreate 保证可取消，不宣称每个分配都可分块中断。

注入 Studio 的 computeClient 时 service dispose 只取消自己持有的 jobs，不 dispose 共享 client；自建 client 随 service 释放。返回结果校验 request/unit/revision/kind、维度、copy/transfer 统计和 owned window，过期或晚到结果不能发布。

<a id="sheet-25-slicer-member-worker--草稿清点与真实验证边界"></a>

### 草稿清点与真实验证边界

| 新增文件 | 静态声明 | 计划用例 | 覆盖范围；全部未运行 |
| --- | ---: | ---: | --- |
| [compute contract](../../packages/office-studio/tests/slicer-member-compute.contract.test.js) | 16 | 18 | packing、exact UTF-16、locale ranks/yield、shape/budget、transfer/detached/alias、owned output、context/copy stats、old artifact 拒绝、client cancel/stale/kill/reuse、Canvas raw/caption 分离、clone/短列/mode 错配与 packed tri-state |
| [native Rust](../../crates/office-compute/src/slicer/tests.rs) | 21 | 21 | 固定 typed representative expectations、OR、stable sort/ties、六种 options、total/tail/Date、malformed/failure/no partial output、steps/progress/consumption、Canvas 全局 fold/隐藏 partial/ISO Date/独立 error caption |
| [wasm-bindgen-test](../../crates/office-compute/tests/wasm_slicer.rs) | 8 | 8 | 专用 Worker 的真实 wasm32 binding、source copy、防 alias、memory.grow、独立输出 transfer/detach、control/budget、Future yield/drop/reuse、metadata/empty/null、Canvas packed output |
| [real Worker browser](../../packages/office-studio/tests/slicer-member-worker.browser.test.js) | 12 | 40 | 真实 OfficeComputeClient/Worker/WASM、fixed window、六种 options、3 locale×2 order、Table/Pivot predicates、cached Date metadata、empty 三模式、items/Canvas/metadata cancel、revision/owner/close/dispose、reuse、output release、全局 caption window 及六种 options 的 caption 顺序 |

本批新增独立文件共 **57 条声明 / 87 个计划用例，全部未运行**。浏览器 text case 内还有 customListSort true/false 子场景，Canvas case 内还有六种 options 子场景，均未另外重计。client contract 使用 port double 验证消息调度；source/Facade 原草稿用 [test-only reference client](../../packages/office-studio/tests/fixtures/slicer-member-compute-fixture.js)，明确没有执行 WASM。浏览器与 binding 另走真实产物，不能用 double 通过代替。

浏览器 late-result case 是将之前实际 Worker 返回的包故意重放给当前 handler，验证晚包 delivery guard；当前计算仍来自真实 WASM。source/permission 场景通过真实在途查询的 owner guard 失效，不证明整套应用权限 UI 已验收。

既有 [query contract](../../packages/office-studio/tests/slicer-member-query.contract.test.js) 当前 13 条声明 / 17 个计划用例，新增 bounded raw-caption lookup、全局 Canvas tri-state、metadata signal；旧 source/metadata/lifecycle 草稿亦迁移显式 test client/baseRevision。本文件总数单列，不与前批叠加。另改旧 cache-options source 草稿和 protocol-v2 mock module 的必需导出，未把已有声明计入上述 57/87。

<a id="sheet-25-slicer-member-worker--可复现基准草稿"></a>

### 可复现基准草稿

新增 [browser benchmark](../../tests/benchmarks/slicer-member-benchmark.mjs)、[HTML](../../tests/benchmarks/slicer-member-benchmark.html)、[CLI](../../scripts/benchmarks/slicer-member-benchmark.mjs)，共用 [deterministic dataset](../../packages/office-studio/tests/fixtures/slicer-member-worker-data.js)。版本 `typed-members-v1-lcg-1664525-1013904223`，seed `0x511ce2`；输出记录 row count、seed、版本与 exact UTF-16 checksum。输入包含六种 raw 类型、重复/空串/calendar aliases/lone surrogate/原生 Region availability。

后续统一验证时可执行（本轮未执行）：

```powershell
pnpm exec node scripts/benchmarks/slicer-member-benchmark.mjs --sizes 4096,16384,65536 --iterations 3 --locale en-US --channel msedge
```

items、Canvas、metadata 各用相同不变 Table，比较 main-thread JS baseline、每次新 Worker、warmup 后复用 Worker。记录 wall/query/source preparation、queue/compute、exact packed/copy/transfer bytes、frame intervals、主线程长任务、可用时 main JS heap/UA-specific memory、取消 rejection/真实 acknowledgement/recovery。默认 81 个 ordinary sample，warmup/cancellation 单列；没有执行或生成结果 JSON。

fresh Worker 不是保证磁盘冷启动。JS heap 和 admission estimate 不是 Worker resident/WASM peak；不支持的内存指标明确为 null。此夹具未挂载 Office Canvas，首屏、滚动、编辑、缩放、真实大文件/持续内存均保持“未验收”。

<a id="sheet-25-slicer-member-worker--文件归属与剩余缺口"></a>

### 文件归属与剩余缺口

本批共 **36 个文件**（含本证据和旧 cache-options 证据补录），未修改 Root 的模型/Facade/Studio 装配/renderer 或 UI 子任务文件：

- 计算新增：`compute/slicer-member-{protocol,tasks,results}.ts`、`compute/slicer-member.worker.ts`；修改 `compute/{protocol,tasks,guards,compute.worker,wasm.worker,index}.ts`。
- feature 新增：`features/slicer/slicer-member-{order,input,transport}.ts`；修改 `slicer-member-query.ts`、`slicer-cache-options.ts`。
- 平台/Rust：`platform/wasm/task-protocol.ts`、`office-wasm-bridge/src/control.rs`、`office-compute/src/lib.rs`，新增 `src/slicer.rs`、`src/slicer_wasm.rs`、`src/slicer/tests.rs`、`tests/wasm_slicer.rs`。
- 前端新增：`tests/slicer-member-compute.contract.test.js`、`tests/slicer-member-worker.browser.test.js`、`tests/fixtures/slicer-member-{compute-fixture,worker-data,worker-runtime}.mjs`、`tests/fixtures/slicer-member-worker.html`；修改 `slicer-member-query.contract.test.js`、`slicer-cache-options.contract.test.js`、`wasm-protocol-v2.contract.test.js`。
- 基准新增：`tests/benchmarks/slicer-member-benchmark.{html,mjs}`、`scripts/benchmarks/slicer-member-benchmark.mjs`；证据新增本文件，并补录 `SHEET-25-slicer-connectivity.md#sheet-25-slicer-cache-options`。

仍需统一类型/前端/Rust/binding/浏览器验证、重建产物，以及同一数据集真实大样本测量；在此之前保持未验收。Table/Pivot availability、native/retained selection 编译与源模型读取仍在主线程，Pivot 的既有 availability 可能同步重扫多个报告；没有将这些工作宣称为 WASM 化。旧 synchronous member helper 的其他消费者也需由 Root 完成核对。

本批没有新增生产 UI 可替换控件；Canvas Ant 输入/覆盖层、ConfigProvider 明暗 token、IME/焦点、Office 原生 slicer/cache parts、文件保真往返、协作权限/history 闭环及全部 Pro 最终功能仍按原完整范围验收，不因当前未验证而缩减。

---

<a id="sheet-25-slicer-settings-ui"></a>

<a id="sheet-25-slicer-settings-ui--sheet-25切片器显示设置与排序-ui"></a>

## SHEET-25：切片器显示设置与排序 UI

记录日期：2026-11-26。状态：**实现、合同和浏览器草稿已落盘，未验收**。

本批接通普通 Pivot/Table 切片器的八项 `SheetSlicerSettings`、共享 cache 四项选项、文档样式预览及实际提交边界保护。按用户要求先实现、最后统一测试：仅静态读取和编辑，没有执行测试、类型检查、构建、Rust/WASM、dev、服务、浏览器、基准、计数脚本、链接检查或 `git diff --check`。下文计划场景全部未运行。

<a id="sheet-25-slicer-settings-ui--固定来源与入口边界"></a>

### 固定来源与入口边界

固定 OSS：`E:/rust_test/univer` v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。本地已发布包是同版本静态研究资料，没有安装或运行商业 SDK。

| 精确来源 | 可观察契约及本地实现 |
| --- | --- |
| `.research.local/univer-1.6.0/slicer/lib/types/definition.d.ts` 第 78–87 行 `ISlicerViewConfig` | name、caption、rowHeight、startItem、columnCount、showCaption、lockedPosition、style；本地使用同名设置 DTO，保留可选作者值 |
| 同文件第 46–75 行 cache options | sortOrder、customListSort、crossFilter、hideItemsWithNoData 属共享来源字段 cache；本地独立 Ant Modal 提交同一 cache setter |
| `.research.local/univer-1.6.0/packages/sheets-slicer/lib/types/types.d.ts` 的 `SheetSlicerSettings`、PatchView/PatchCacheOptions | settings 是 view 配置，cache options 不属于某个 UI 草稿；本地不复刻内部 intent 或资源层级 |
| 同包 `facade/f-slicer.d.ts` 第 89–98、153–168、453–477、531–544 行 | getSettings/updateSettings、getCacheOptions/setCacheOptions、零基 setStartItem；本地正式接口采用这些名称，不引入 setSettings |
| `.research.local/univer-1.6.0/sheets-slicer-ui/lib/es/index.js` 的 `G.getSettings`、`pn`、`xn`、`kn` | 真实 getter、显示设置 dirty、caption 回退、列数/标题/锁定/样式设置；本地 Vue/Ant Form 维护受控草稿，行高保留 EMU 精度，而非保存 UI 整数显示值 |
| 同 ES 的 `gn/yn/wn` 与 `getSlicerPresentation` | 文档默认及内置/自定义样式；caption??name、showCaption=true、columnCount=1、locked=false 为派生值；本地缺省不写成显式作者默认值 |
| 同 ES 的 `lr/ur` | 四个上下文 Ribbon 根和三个 drawing context 项；本批复用既有设置根及 Drawer，不新增顶部根入口 |

入口分类继续见[连接 UI 清点](SHEET-25-slicer-connectivity.md#sheet-25-slicer-connections-ui)和[顶部来源清点](SHEET-RIBBON-SOURCE-INVENTORY-2026-11-21.md)。本批在既有设置根内新增“排序与无数据项”嵌套入口及“还原显示默认值”动作；不把字段数、按钮数或测试计划数当成功能完成证明。Timeline 保持独立展示/时间设置，不提供普通 Slicer settings/cache options；后续正式 Timeline 设置/日期筛选 UI 见[独立证据](SHEET-25-timeline.md#sheet-25-timeline-settings-ui)，不计入本文件的 40 声明 / 107 个未运行场景。

<a id="sheet-25-slicer-settings-ui--责任模块与实际行为"></a>

### 责任模块与实际行为

按[完整工作台架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture)，UI 位于 `components/spreadsheet`，可测试草稿/提交服务位于 `features/slicer`，权威模型、成员投影、校验、命令和内容历史复用既有服务。UI 仅编排主线程交互，没有新增权威排序/过滤引擎或 WASM bulk 协议；大型查询和性能仍受[WASM 平台与内存契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)约束。

- 显示设置读取真实 `getSettings()`。纯显示修改提交一次 `updateSettings(patch)` / `sheet.command.update-slicer-settings`；显示与布局/锚定/纵横比混合草稿继续一次 `updatePresentation` / `sheet.command.update-slicer-presentation`，不拆成两条内容历史。未变几何不回写投影 AABB。
- `SlicerPanelEditDraft` 归一化名称和文本标题，但保留 optional 作者缺省。标题显示 `caption ?? name ?? ''`；“使用名称作为标题”清 authored caption，改名称不同时写 caption。“还原显示默认值”保留 name、rowHeight 重置 24，清其余可选显示属性。
- 首个显示项 UI 从 1 计数，命令 startItem 从 0 计数。按钮高度保存 `round(px * 9525) / 9525` 的 EMU 精度。名称唯一性、caption/行高/列数/offset 校验复用正式 settings 校验；非法草稿不提交。
- `listSlicerStyleNames` 纳入文档自定义样式和内置目录。导入的未知引用作为“当前样式”保留，只有明确选择文档默认值才清作者引用。预览调用同一 `slicerPalette(style, type, theme, workbook)`，跟随文档资源及统一主题。
- “排序与无数据项”使用四个 Ant Select，读取真实 `getCacheOptions()`，一次 `setCacheOptions` / `sheet.command.patch-slicer-cache-options`。默认 sentinel 仅存在 UI；命令用 own undefined 清作者值，显式 false 保留。crossFilter=none 禁用 hide 开关但保留已有作者值。
- cache 弹窗维护独立 dirty、stale、busy 和 generation。外部来源/历史/用户/宿主变化或关闭/卸载后拒绝旧提交；重新读取允许新请求，旧 finally 不清新 busy。自己的真实 Before 命令按 normalized patch 对象身份识别，发布事件按已进入执行的请求及克隆 DTO 等价识别；外部同命令 ID/revision 不冒充自己的发布。
- cache 保存使未提交的父显示草稿 stale，保留输入到明确重新读取。读取、打开、重置草稿、取消、主题切换不直接写内容历史；模型提交的撤销、重做及保存继续使用文档唯一历史源。
- `withSlicerPanelCommandOwner` 在真实 `BeforeCommandExecute` 精确匹配本次 patch，并在 `BeforeSlicerChange` 再检查 captured owner/cache/UI generation。Facade 等待期间即使内容 revision 未变，历史清空或用户变化也拒绝旧命令；finally 释放两个监听。
- 父任务将公开 getInfo 改为正式 `ISheetSlicerInfo`，getSlicer/getSlicers 只返回普通切片器。本批合并 Panel/连接 state/夹具用本地 `getSlicerControl(s)` 和 `getModel()` 读取内部两类控制；正式显示/cache 服务继续普通 `getSlicer`、`getSettings` 和正式 setter。

<a id="sheet-25-slicer-settings-ui--ui主题与输入"></a>

### UI、主题与输入

本批可替换交互全部使用 `antdv-next`：Form/Form.Item、Input、InputNumber、Checkbox、Segmented、Select、Button、Popover、Modal、Drawer、Tooltip 和 Alert。图库样本仅为非交互装饰，按钮由库管理；Canvas 绘制、命中和选区继续既有编辑器内核。

Drawer/Modal 弹层和图库从统一 ConfigProvider / `theme.useToken()` 获取文字、背景、边界和选中颜色。cache 关闭后只向仍连接且 owner/宿主有效的 Ant 触发按钮归还焦点；顶层 Drawer 延续工作台 Canvas 焦点恢复协议。

显示 Form 捕获 composition，组合期间阻止提交、Enter/Escape 和非文本设置动作。来源变化时保留当前组合输入，compositionend 后 stale 草稿禁用。此次使用库 Input，没有新增原生文本桥。真实 Windows IME、Ant 关闭动画和最终焦点行为尚未运行验收。

<a id="sheet-25-slicer-settings-ui--文件与接口"></a>

### 文件与接口

| 文件 | 本批责任 |
| --- | --- |
| [SlicerPanel.vue](../../packages/office-studio/src/components/spreadsheet/SlicerPanel.vue) | 八项设置、caption fallback、默认清除、样式资源、cache 入口、受控草稿及 composition |
| [slicer-settings-panel-state.ts](../../packages/office-studio/src/features/slicer/slicer-settings-panel-state.ts) | 防御性设置读取、presence-aware 显示/几何 diff、校验、单次真实 setter |
| [slicer-cache-options-panel-state.ts](../../packages/office-studio/src/features/slicer/slicer-cache-options-panel-state.ts) | 防御性 cache 读取、UI sentinel、optional diff、真实 setter 与 prepared DTO 回调 |
| [slicer-panel-command-owner.ts](../../packages/office-studio/src/features/slicer/slicer-panel-command-owner.ts) | 两个实际命令边界的 captured owner 取消及监听释放 |
| [use-slicer-cache-options.ts](../../packages/office-studio/src/features/slicer/use-slicer-cache-options.ts) | 弹窗独立草稿、真实发布识别、stale/busy/generation、旧完成隔离 |
| [SlicerCacheOptionsDialog.vue](../../packages/office-studio/src/features/slicer/SlicerCacheOptionsDialog.vue) | 四个 Select、反馈、默认清除、提交/取消、主题与触发焦点 |
| [slicer-panel-state.ts](../../packages/office-studio/src/features/slicer/slicer-panel-state.ts)、[slicer-connections-panel-state.ts](../../packages/office-studio/src/features/slicer/slicer-connections-panel-state.ts) | 配合正式 Facade 分类接口迁移合并控制 lookup/list 与 raw model 读取 |
| [slicer-settings-ui-fixture.js](../../packages/office-studio/tests/fixtures/slicer-settings-ui-fixture.js) | 真来源、文档样式、可选作者设置与 March 上下文 |
| [slicer-connections-workbench.html](../../packages/office-studio/tests/fixtures/slicer-connections-workbench.html) | 真实 Ant/Canvas/Facade 宿主，settings/cache/displayMembers、patch presence 和等待 gate |
| [slicer-settings-ui.contract.test.js](../../packages/office-studio/tests/slicer-settings-ui.contract.test.js)、[slicer-settings-ui.browser.test.js](../../packages/office-studio/tests/slicer-settings-ui.browser.test.js) | 新批合同与浏览器草稿 |
| [slicer-connections-panel.contract.test.js](../../packages/office-studio/tests/slicer-connections-panel.contract.test.js)、[slicer-connections-ui.browser.test.js](../../packages/office-studio/tests/slicer-connections-ui.browser.test.js) | 旧草稿只迁移 raw 模型读取和纯 caption 的 settings 等待 gate；不增加旧批统计 |

正式 settings DTO 与 Facade/core 校验由父任务维护。本批新增服务接受 captured snapshot、optional 显示/cache patch 和当前 UI owner 回调；cache 的可选 `prepared` 回调只用于捕获实际 normalized command DTO。`updatePresentation(): Promise<this>` 拒绝抛错，两个正式 settings/cache setter 返回 boolean；服务正确处理这两种结果。

<a id="sheet-25-slicer-settings-ui--未运行草稿与样本"></a>

### 未运行草稿与样本

按 `rg -n '^test'` 读取声明并人工展开参数，没有执行计数脚本：

| 草稿 | 声明数 | 计划场景 | 状态 |
| --- | ---: | ---: | --- |
| `slicer-settings-ui.contract.test.js` | 21 | 64 | 全未运行 |
| `slicer-settings-ui.browser.test.js` | 19 | 43 | 全未运行 |
| 合计 | **40** | **107** | 不是通过数 |

合同草稿覆盖八项 getter/setter、纯/混合单事务、own undefined 与显式默认、名称唯一性和非法参数、文档自定义/未知样式、shared/独立 cache、四项排序/六种交叉显示组合、no-op/undo/redo/JSON 重开、权限、pending 来源/历史/用户/宿主/关闭/卸载、Before listener 重入、真实发布和旧 guard/finally。浏览器草稿覆盖 classic/grid、Pivot/Table、Ant 成员排序/隐藏、父草稿保留、焦点、主题、synthetic composition 和 Timeline 隔离。

真实样本复用[连接夹具](../../packages/office-studio/tests/fixtures/slicer-connections-fixture.js)：unit `slicer-connections-book`，source `source`，host `reports`，other `other`；A1:C5 Region/Date/Amount、North/South、10/20/30/40；普通/shared slicer、Timeline 与 Table 控制。March 上下文中 North 无数据、South 有数据；自身 North selection 保留，availability 排除自身字段筛选。JSON 保存重开不属于 XLSX/Office 验收。

新批草稿单列；不重计[连接 UI 旧批](SHEET-25-slicer-connectivity.md#sheet-25-slicer-connections-ui)、[cache 核心批](SHEET-25-slicer-connectivity.md#sheet-25-slicer-cache-options)、ΣValues 或其他字段筛选批。

<a id="sheet-25-slicer-settings-ui--未验收与剩余缺口"></a>

### 未验收与剩余缺口

1. 所有新旧合同、类型、前端/Rust/WASM 检查及实际编辑闭环尚未执行；合并 Facade 接口需要在父任务完成后统一验证。
2. Ant 真关闭动画/焦点、Windows 中文 IME、用户切换的生产响应式 UI、窄屏、WebGPU/Canvas2D 行为仍未验收；synthetic IME 草稿不能代替系统输入法。
3. 真实 XLSX 的 slicer/cache/style parts、排序 options、affine 布局与 native filter 的解析/写出及独立 Office 重开未验收；不以 JSON 替代文件保真。
4. 上游完整 locale/日历自定义排序、文档自定义样式管理与未公开 Pro 行为继续按完整范围追踪，本批只接已有文档样式资源和四项 cache options。
5. 大成员查询/排序的 Worker/Rust/WASM、取消、TypedArray leases、复制/传输字节、长任务、帧时间和真实内存/性能没有测量，保持未验收，不声称优化或端到端零拷贝。

上述事项继续属于完整 Sheets / Docs / Pro 交付范围，没有缩减为显示版或空入口。

---

<a id="sheet-25-slicer-style-resources"></a>

<a id="sheet-25-slicer-style-resources--sheet-25切片器与时间线样式资源"></a>

## SHEET-25：切片器与时间线样式资源

记录日期：2026-11-26。状态：**领域类型、样式目录、默认/状态投影、导入保留与草稿已落盘，未验收**。

按用户当前要求只做静态读取和编辑；未运行测试、类型检查、构建、Rust/WASM、dev、服务、浏览器、基准或 `git diff --check`。本文不把样式名、状态枚举或计划用例数量作为功能完成证明。

<a id="sheet-25-slicer-style-resources--固定公开来源"></a>

### 固定公开来源

OSS 基线为 `E:/rust_test/univer` v1.6.0、commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`；下列公开发布包均为 1.6.0 静态研究资料，没有安装或执行商业 SDK。

| 精确来源 | 公开事实与本地处理 |
| --- | --- |
| `.research.local/univer-1.6.0/slicer/lib/types/style.d.ts` 第 2–65 行 | 14 个 Slicer 内置名称、12 个 Timeline 内置名称；8 种 selected/hasData/hovered 组合与 7 种 Timeline 元素；文档默认值与自定义定义使用稳定名称引用 |
| 同包 `lib/es/index.js` 的 `De/Oe/ke/Ae/je/Me/Ne/Pe/Fe/Ie/Le/Re/ze/A/Be/Ve` | 名称保留原大小写/空白，非空且最多 255 字符；自定义重复按小写核对，精确内置名称不能覆盖；重复或未知状态拒绝；默认引用必须存在；未知扩展不进入格式投影 |
| `E:/rust_test/univer/packages/core/src/types/interfaces/i-style-data.ts` 的 IColorStyle、ITextDecoration、IBorderData，及 `packages/engine-render/src/components/docs/extensions/line.ts` 第 61 行 | 保留 rgb/theme、上划线 ol 和 10 个边框方向；ol 在固定渲染源码中为 overline，不能只存一种颜色后声称完整模型 |
| `.research.local/univer-1.6.0/slicer/lib/types/rendering/theme.d.ts` 与 ES 的 SlicerThemeService / `_defaultSlicerItem` / `_defaultTimelineElement` / `_resolveFormatting` | 样式定义与颜色主题分离；容器、表头、每种成员/时间元素各自先用主题/内置 palette 默认，再覆盖作者 formatting。本批提供稀疏作者投影；实际颜色与绘制由原 Canvas/Ant 管线接入 |
| 同 ES `on/sn`（parseSlicerResource） | 发布资源中有 slicerStyles/timelineStyles，且视图可保存可选 style。固定解析器遇到无效家族或未知引用拒绝整项资源；本地保留原数据与诊断，使另一有效家族可独立使用，这是明确实现差异 |
| `.research.local/univer-1.6.0/packages/sheets-slicer/lib/types/facade/f-workbook.d.ts` 第 32–55 行 | Workbook 样式列表返回去重的内置与已保存自定义名称，并返回防御性列表 |
| 同目录 `f-slicer.d.ts` 第 198–225 行与 `f-timeline.d.ts` 的 setStyle/clearStyle | setStyle 只改当前 view，clearStyle 写 own undefined、恢复文档默认；source/cache/filter 不改。验证、权限、内容历史、Before 取消与事件仍由主任务统一命令承担 |

本批没有新增顶部入口，既有样式 gallery/显示设置继续按[切片器连接 UI](SHEET-25-slicer-connectivity.md#sheet-25-slicer-connections-ui)、[时间线入口](SHEET-25-slicer-interaction.md#sheet-25-slicer-timeline-affine)及[顶部来源清点](SHEET-RIBBON-SOURCE-INVENTORY-2026-11-21.md)对齐。

<a id="sheet-25-slicer-style-resources--模块与实际服务"></a>

### 模块与实际服务

按[完整工作台架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture)，新 [slicer-styles.ts](../../packages/office-studio/src/domain/slicer-styles.ts) 保存公开 author DTO。主任务为 WorkbookModel 协调新增 `slicerStyles` / `timelineStyles`；视图 `SlicerModel.style` 仍为可选字符串，默认解析不把派生值写入作者视图。

[slicer-style-catalog.ts](../../packages/office-studio/src/features/slicer/slicer-style-catalog.ts) 保留既有内置常量，新增文档范围的 list/has/get/default helpers。列表按内置顺序后接作者顺序并去重；getter 与全状态 projection 返回防御性副本。`getSlicerStyleType` 保持八种状态身份，hasData 为 false 不会清掉 selected。缺少/未知 view 引用显示使用文档默认，再回退各 Light1；未知作者名称仍保留，并返回 unresolvedName。

Slicer 完整 projection 分开 wholeStyle/headerRowStyle/items，Timeline 分开 wholeStyle/headerRowStyle/elements，缺少作者区域是空稀疏对象。颜色主题、可用性/hover 状态与数据筛选继续由既有服务驱动，不增加第二套 filter authority。

新 [slicer-style-resources.ts](../../packages/office-studio/src/features/slicer/slicer-style-resources.ts) 实现：

- normalization 与 project：保留 bg/cl null、bd null 和各边框 null、ht/vt null；theme 0–11、上划线 ol 的 t 0–19、border s 0–13、ht 0–6、vt 0–3、bl 0/1。非法默认、重复名称、未知/重复状态和非法格式拒绝。
- `importSlicerStyleResources`：有效家族归一化；完整原资源保存在 `metadata.slicerStyleResourcesSource`，扩展、无效资源和未知控件引用写入 `metadata.slicerStyleResourceDiagnostics`。原 metadata 保留。重新打开维持最初来源和其诊断，来源保留不复活后来删除的有效资源。
- read 与 author mutations：资源 read 返回副本；set/upsert/remove/default 先完整验证再原子修改。author 编辑中的未支持扩展拒绝，导入继续保留。不能删除内置样式、仍被控件引用的自定义样式或保留为默认但已移除的样式。
- mutation 只增加有效样式变化的 view revision；添加未使用样式不动 view revision，显式视图 override 不因文档默认改变而变化。cache、selection、连接、原生 Table filter、报告和图表不改；boolean 表示是否变化，无变化不伪造内容修改。权限、历史、取消与事件由主任务接统一命令。

主任务负责 `model-utils.ts` / `workbookNormalizer.ts` 导入接线、公开 Facade/设置、默认创建、Canvas 和 Ant 控件。无效来源不能继续作为有效 styles 字段强制断言。本文只记录领域核心和草稿落盘，未单独宣称上述产品管线已通过。

<a id="sheet-25-slicer-style-resources--未运行草稿"></a>

### 未运行草稿

新 [slicer-style-fixture.js](../../packages/office-studio/tests/fixtures/slicer-style-fixture.js) 复用[七条真实稀疏 native/report 记录](../../packages/office-studio/tests/fixtures/pivot-filter-fixture.js)，包含原生 Table、普通/owned 多报告、shared cache views 与 Timeline；样式是依据公开 DTO 的合成样本。primary 自定义定义覆盖全部成员/时间状态、颜色/theme、上划线、十种边框方向和 null 重置。

[slicer-style-resources.contract.test.js](../../packages/office-studio/tests/slicer-style-resources.contract.test.js) 静态清点 **17 条 test 声明、76 个计划用例，全部未运行**：

| 草稿范围 | 计划用例 |
| --- | ---: |
| 内置+自定义列表、防御性、跨家族引用 | 2 |
| 八种 selected/hasData/hovered 身份与投影 | 8 |
| 全格式与 null 保留、完整状态区域 | 2 |
| 默认/显式/未知引用，不物化作者字段 | 2 |
| 非法 formatting 原子拒绝 | 20 |
| 两家族非法默认/重复/状态/定义拒绝 | 22 |
| 扩展来源保留、稳定重开 provenance | 2 |
| 无效家族独立保留 | 2 |
| 未解析 view 引用诊断 | 2 |
| 发布资源的独立 native control 数组 | 1 |
| domain model/raw snapshot 导入与 JSON 重开 | 2 |
| Pivot/Table 默认编辑的 view 与过滤权威 | 2 |
| 两家族 upsert/no-op/防御性/有效视图 revision | 2 |
| 内置/默认/in-use 删除拒绝与 unused 删除 | 2 |
| 可选资源清除及 no-op | 2 |
| author 扩展拒绝、import 源保留 | 2 |
| 跨工作簿与 metadata 隔离 | 1 |

本批计数不与缓存选项、typed selection 或 Values position 草稿重复；没有运行结果和通过数。

<a id="sheet-25-slicer-style-resources--剩余缺口"></a>

### 剩余缺口

1. 实际 setStyle/clearStyle 的权限、Before 取消、单次内容历史、shared-view 隔离、通知和 Facade 重开仍须统一命令/浏览器验收；纯 author-resource 服务不代表新增样式编辑 UI 已交付。
2. Canvas/Ant 的完整默认值、全部状态颜色、hover/no-data、明暗 theme、边框/上划线/对齐、ConfigProvider 与焦点/IME 由主任务接线。本批未新增 UI，也未启动浏览器验证。
3. 上游 Canvas `_resolveFormatting` 主要消费 bg/cl/bd/bl；本地保留 ol/ht/vt 模型不等于已验证其所有 Office 可观察效果。类型/theme 的 12 项实际色值与语言切换待真实样本核实。
4. 当前 Office parser/writer 的原生 Slicer/Timeline style parts、关系、默认样式和独立文件重开未验收。保留在 JSON/metadata 不可冒称原生 XLSX 样式往返已完成。
5. 本批有界样式 normalization/projection 使用 TypeScript，源保留需要副本；没有 Worker/WASM、大样本、复制计量或性能/内存测量。不声称优化、零拷贝或达标。[WASM 平台契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)仍适用。

以上缺口继续属于完整 Sheets / Docs / Pro 范围。

---

<a id="sheet-25-slicer-timeline-affine"></a>

<a id="sheet-25-slicer-timeline-affine--sheet-25--sheet-21切片器时间线-affine-与-ant-画布控件"></a>

## SHEET-25 / SHEET-21：切片器、时间线 affine 与 Ant 画布控件

记录日期：2026-11-26。状态：**实现和测试草稿已落盘，未验收**。

本批接续[共享绘图工作台](SHEET-21-drawing-groups.md#sheet-21-drawing-workbench-affine)，把真实 Table 切片器和日期 Pivot 时间线接入同一绘图模型、命令、权限、内容历史及 Canvas 输入。全部 Sheets / Docs / Pro 目标继续保留；没有将本切片视为整个 SHEET-25 或 SHEET-21 完成。

遵循用户“先实现，后统一测试”：只读取源码、查询组件文档、编辑、人工静态回读及统计测试声明。**未运行测试、类型检查、构建、Cargo/Rust/WASM、dev、服务、浏览器、基准或 `git diff --check`。** 下列场景和夹具没有执行；内部快照重开草稿不是独立 Office 文件验收。

<a id="sheet-25-slicer-timeline-affine--1-固定来源与实现边界"></a>

### 1. 固定来源与实现边界

OSS 只读来源为 `E:/rust_test/univer`，v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。Pro 仅静态读取项目缓存 `.research.local/univer-1.6.0/packages` 的发布类型与 ES 片段，没有安装或执行商业 SDK。

| 来源 | 已查阅契约及差异 |
| --- | --- |
| `packages/sheets-drawing/src/services/sheet-drawing.service.ts`、`sheet-drawing-placement.ts` | `ISheetSlicerDrawing` 参与 Sheet drawing；Position/Both/None 锚点与 rotation/skew/flip 为模型空间 placement。这里保持 header-free CSS px 的完整矩阵和正 local extent，兼容位置字段由作者几何派生 |
| `packages/drawing-ui/src/controllers/drawing-update.controller.ts` | `_commandExecutedListener` → `SetDrawingAlignOperation` → `_drawingAlign` / 排序 → feature notification；不能把返回 true 的 operation 当作完成。本项目使用共享纯 planner 和一次 guarded 内容事务 |
| `packages/sheets-drawing-ui/src/controllers/sheet-drawing-update.controller.ts` | `_updateDrawingListener` → skeleton placement → `SetSheetDrawingCommand`；最终可见轴和持久化属于 Sheet owner |
| `sheets-slicer/lib/types/services/slicer-drawing-placement.d.ts` | `applySlicerDrawingPlacement` 复用 Sheet drawing placement，并可读取 skeleton |
| `sheets-slicer/lib/types/commands/commands/update-slicer-presentation.command.d.ts` | `UpdateSlicerPresentationCommand` 同一可撤销事务更新 hosted settings 与可选 model-space placement；kind 区分 Slicer/Timeline，参数含 unit/host/view/drawing。该类型没有 literal command ID；不宣称本地五个内容 ID 与商业内部 ID 全部相同 |
| `sheets-slicer-ui/lib/types/controllers/slicer-drawing-render.controller.d.ts` | 明确 “Sheet owns drawing placement, grouping and Transformer selection; Canvas owns control interaction.”；包含 interactive/printing、取消旧 unit/control 与宿主检查。本项目 Sheet host 保存数据，Canvas 管命中/手势，Vue/Ant 管可替换控件 |
| `sheets-slicer-ui/lib/types/menu/menu.d.ts`、`lib/es/index.js` 的 `lr` / `ur` schema 片段 | 插入、粒度/设置、连接与快速样式入口分开；格式标签只在一个 DRAWING_SLICER 聚焦时显示。四个格式根的静态顺序见下一节；动态显隐及所有连接行为尚未验收 |
| Antdv Next 官方 Slider / Dropdown / Button 文档及本地 `dist/{slider,dropdown,button}` 类型 | Slider 使用 `change` / `changeComplete`、`tabIndex` / `ariaLabelForHandle`；Dropdown 使用受控 open、popupRender、autoFocus；Button 字色用 component token。见 [Slider 文档](https://github.com/antdv-next/antdv-next/blob/main/docs/src/pages/components/slider/index.en-US.md)、[Dropdown 文档](https://github.com/antdv-next/antdv-next/blob/main/docs/src/pages/components/dropdown/index.en-US.md) |

模块遵守[完整架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture)：`domain` 保存可序列化模型，`features/slicer` 管来源绑定、presentation 与控制布局，`features/sheet-drawings` 管 native owner/最终轴生命周期，`features/drawing-groups` 管纯规划，`api` 管事务/历史/权限，Vue 管工作台输入与 Ant 控件。没有新增 Worker/WASM 消息或依赖；几何和控件规划目前在主线程 TypeScript，较大绘图集合的计算域选择仍需按[协议 2 与内存标准](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)实测。

<a id="sheet-25-slicer-timeline-affine--entry-inventory"></a>

<a id="sheet-25-slicer-timeline-affine--2-入口清点与命令闭环"></a>

### 2. 入口清点与命令闭环

| 分类 | 可复查静态数量 | 状态 |
| --- | ---: | --- |
| 本地常规 Data/分析根 | 2，既有 | 切片器、时间线；本批增量 0，Sheets 常规总数仍 71（30/7/11/17/6） |
| 固定 Pro 切片器格式上下文根 | 4 | 快速样式、切片器设置、时间线设置、连接；不与常规根相加，不把两个条件设置项当作同时可见 |
| 本批顶部扩展 / 独立 More 根增量 | 0 / 0 | 没有新增工具栏产品能力；完整 Pro 动态装配与溢出数仍未核实 |
| Canvas 固定控件 slot 声明 | slicer 3、timeline 3 | 前者 clear/multiSelect/scroll，后者 clear/level/scroll；标题/滚动条件控制显示，不是六个独立业务功能 |
| Timeline level 菜单叶 | 4 | 年、季度、月、日，复用 presentation 内容命令 |
| Canvas 项目 / 日期周期 | 动态窗口 | 根据真实来源及可见区域派生；不能用样本项目数作为功能完成数 |
| 共享绘图浮条 / 右键 | 复用既有 4 控件 / 3 父项及删除 | 组、排列、对齐、删除仍共用[原命令](SHEET-21-drawing-groups.md#sheet-21-drawing-workbench-affine--entry-inventory)，不重复计数 |
| 范围边缘 / 外框 handles | 编辑器内核 | 时间范围两个边缘与共享 transform handles 由 Canvas 命中/拖拽，不是原生表单或 Table 替代编辑器 |

| 标签 / 顺序 / 位置 | 入口、状态与内容链路 |
| --- | --- |
| 本地 DATA/pivot（分析），group order 30；classic：透视表、透视图、切片器、时间线 | `sheet.operation.open-slicer` grid r1c2、`sheet.operation.open-timeline` r2c2；本批沿用既有 Panel 和 `sheet.command.add-slicer`。无来源/活动宿主或编辑权限的能力判断仍按既有工作台处理 |
| 固定 Pro 切片器格式 tab order 100，styles order 0 | `sheet.menu.slicer-quick-style` order 0，r1c1 跨两行；后续[连接 UI 批](SHEET-25-slicer-connectivity.md#sheet-25-slicer-connections-ui)已接上下文 tab/Ant 快速图库，真实运行未验收 |
| 固定 Pro 格式 options order 1 | `sheet.menu.slicer-settings` order 0 r1c1；`sheet.menu.timeline-settings` order 1 r1c1；`sheet.menu.slicer-connections` order 2 r2c1。后续[多目标连接批](SHEET-25-slicer-connectivity.md#sheet-25-slicer-connections)已接四条件根和 shared cache/linked/owned 替换，完整运行闭环仍未验收 |
| 切片器 clear、多选、项目；时间线 clear、周期/边缘、粒度 | clear → `sheet.command.clear-slicer-filter`；item → `sheet.command.set-slicer-items`；period/range → `sheet.command.set-timeline-range`；level → `sheet.command.update-slicer-presentation`。按钮/键盘复用同一 native 内容命令与真实 Table/Pivot 筛选 |
| 垂直/水平 Ant Slider、wheel、内容键盘滚动 | 派生窗口 preview → inverse affine 位置 → 最后一次 `sheet.command.update-slicer-presentation`；切片器存 startItem，时间线存真实日期 serial scrollPosition。preview 不进持久模型/历史 |
| 绘图组合、对齐、排列、移动和删除 | shared planner → `sheet-drawing-host` → native slicer/timeline → 一次内容历史；外框方向键走 `sheet.command.move-drawing`，Enter/Space 进入内容、Escape 退出。Ctrl/Shift 在项目控件上保留筛选语义，组对象/外框仍由共享绘图控制 |

完整入口对照见[顶部表](TOP-RIBBON-PARITY-CHECKLIST-2026-11-21.md)和[Sheets 来源表](SHEET-RIBBON-SOURCE-INVENTORY-2026-11-21.md)。本批没有用固定 slot 数或测试数关闭产品功能。

<a id="sheet-25-slicer-timeline-affine--3-模型最终轴命令及历史"></a>

### 3. 模型、最终轴、命令及历史

- [model.ts](../../packages/office-studio/src/domain/model.ts) 增加 `SlicerModel.drawingGeometry`。`position/size` 是行列字段，`layout` 是兼容像素 AABB；author local width/height 和六个矩阵系数是独立模型，不能把 `size.rows/columns` 当成像素尺寸。
- [slicer-drawing.ts](../../packages/office-studio/src/features/slicer/slicer-drawing.ts) 复用共享可见轴解析 placement。Position 平移基底，Both 按最终世界 AABB 做 X/Y 缩放和平移，None 保留绝对矩阵。完全折叠的 Both 留住正 author extent，临时 owner 不可用；展开后恢复投影。
- [sheet-drawing-host.ts](../../packages/office-studio/src/features/sheet-drawings/sheet-drawing-host.ts) 的 slicer/timeline 可组合、可变换；lockedPosition 阻止变换，None 不受 skeleton 移动约束。发布真实 native 模型，逆向按 revision 检查，不重复移动嵌套后代。
- [sheet-drawing-axis-geometry.ts](../../packages/office-studio/src/features/sheet-drawings/sheet-drawing-axis-geometry.ts)、[sheet-drawing-slicer-geometry.ts](../../packages/office-studio/src/features/sheet-drawings/sheet-drawing-slicer-geometry.ts) 在 final filter/auto-height 后、图片投影后、父组拟合前执行一次 slicer 投影；本次已明确修改的 author geometry 不再重投影。最终 axes、native geometry 和 group fitting 属于同一内容提交。
- [slicer-arrangement.ts](../../packages/office-studio/src/features/slicer/slicer-arrangement.ts) 将 native 排列委托共享 planner/host；权威顺序是 drawingState，不能再单独写 native zIndex 建立第二套层级。
- [office-studio.ts](../../packages/office-studio/src/api/office-studio.ts) 对五个 native mutation 捕获 workbook identity/revision、history generation、模型签名和用户；BeforeSlicerChange 后、candidate/prepareView 时重新检查，并检查所有改变控制的前后完整 footprint 的 View/Edit 能力。settled 事件的 payload 为每个监听器独立生成，保留已提交的 control revision；监听器重入或抛错不撤回已接受的编辑。
- [slicer-command-context.ts](../../packages/office-studio/src/api/slicer-command-context.ts) 导出 `expectedRevision?` / `host?: 'workbench'`，五个 `FSheetSlicer` mutation 均接入。默认 Facade 仍能操作绑定的 inactive unit；工作台调用显式要求 unit/sheet 活动。非法 host、版本过期、宿主切换及撤销钩子重入拒绝旧提交。
- [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 的 scoped helper 捕获 Studio/unit/sheet/user、绑定 Facade，提交及 await 后重新检查活动上下文。refresh 使用 prepared view，避免再做一次 auto-height；失败反馈只回到仍有效的宿主。presentation 的重复值不增加 revision/history，不能推断所有重复筛选动作都已有相同 no-op 语义。

<a id="sheet-25-slicer-timeline-affine--4-canvasant-控件焦点和取消"></a>

### 4. Canvas、Ant 控件、焦点和取消

[slicer-renderer.ts](../../packages/office-studio/src/features/slicer/slicer-renderer.ts) 保留 local 布局并提供完整 matrix/inverse；所有场景 primitive 使用共同 `matrix/localClip`，Canvas2D/WebGPU 共用 affine 裁剪。production 使用 `controlUI: 'antd'`，停止自绘 clear、多选、项目、周期 track、粒度菜单和滚动控件；默认 Canvas 分支供 print/export、非交互场景和旧契约消费。

[SlicerControlOverlay.vue](../../packages/office-studio/src/components/spreadsheet/SlicerControlOverlay.vue) 使用 Ant Button、Dropdown、Slider、Tooltip 与嵌套 ConfigProvider。作者 accent、选中文字色和 header 字色由主题/component token 派生，disabled/hover/focus 保留库行为。Slider 的 tabIndex 与 ariaLabelForHandle 放到真实 handle，冻结副本仅有一个 Tab target。Canvas 保留 caption、日期标签、选区/范围边缘、命中和拖拽内核。

[slicer-control-overlay.ts](../../packages/office-studio/src/features/slicer/slicer-control-overlay.ts) 复用同一 affine、冻结 pane、preview 与完整 leaf paint order。逐个减去更高可见 owner 的凸 footprint，CSS 使用 nonzero path；多个遮挡重叠不会因 even/odd 再露出控件。该行为以共有矩形 drawing hit footprint 为边界，复杂透明 shape 的逐路径命中并未由本批完成。

[slicer-canvas-gesture.ts](../../packages/office-studio/src/features/slicer/slicer-canvas-gesture.ts) 捕获 unit/sheet/model 签名、geometry、revision、user、viewport；世界移动、local resize、keepRatio 和逆 affine 滚动由纯 helper 派生。[slicer-control-selection.ts](../../packages/office-studio/src/features/slicer/slicer-control-selection.ts) 统一普通、Ctrl/Meta、多选、Shift 区间与 all→null，拒绝已失效 value/index/anchor。

`SpreadsheetCanvas.vue` 将 Ant pointer 转给 Canvas owner；项目/范围/clear/滚动/粒度事件携带捕获或当前 workbook revision。Slider pointer capture 期间仅改 preview，pointerup 才提交，释放 capture 前清 pointer ID 避免 lostpointercapture 重入。键盘 Slider 完成后保留 handle 焦点，keyup 前转移焦点会取消未提交 preview。Menu 显式 owner/outside pointer listener 在卸载时移除，deactivate/宿主/模型/选区/viewport 变化关闭旧菜单或取消手势；Escape 回焦检查原上下文。真实浏览器主题、原生事件顺序、Tab、焦点和 Windows IME 仍未验证。

<a id="sheet-25-slicer-timeline-affine--5-clipboard视图与文件边界"></a>

### 5. Clipboard、视图与文件边界

区域 clipboard 保留控制矩阵/正 local extent，粘贴对 chart/slicer/timeline 的 e/f 平移一次，完整 world AABB 决定是否完全包含；来源 Table/Pivot 按现有依赖规则处理。非法/奇异/非有限矩阵、零尺寸、伪造兼容 layout 和部分包含在 detached 规划前拒绝。values/formulas/formats/columnWidths 不夹带绘图对象。

[excelViewAdapter.ts](../../packages/office-studio/src/services/excelViewAdapter.ts) 双向 clone slicers，避免 view 与 authority 共用嵌套 geometry。内部快照保存/重开草稿保留源绑定、filter、affine 和组。没有携带可解析 Pivot 的跨 workbook timeline 仍拒绝；完整依赖迁移及组对象 clipboard 仍需实现，不能把拒绝保护记为跨 workbook 能力完成。

Office 继续复用本项目 parser/writer；本批未补齐 slicer/timeline affine、嵌套组、资源及所有 XLSX cache/parts 的独立文件往返，相关能力保持未验收，不引入 Univer Server/Exchange 或商业 SDK。

<a id="sheet-25-slicer-timeline-affine--contract-drafts"></a>

<a id="sheet-25-slicer-timeline-affine--6-未运行的草稿"></a>

### 6. 未运行的草稿

以下为人工回读并静态统计的新批，共 **98 条 test 声明 / 182 个参数化计划场景**。不是运行结果、功能计数或通过数；旧主任务 **82/98**、Sheets 图片 **66**、Docs 图片批 **57** 不并入本表，旧测试中的 host/排列断言更新也不重复计入。

| 文件 | 声明 | 计划场景 | 验证意图 |
| --- | ---: | ---: | --- |
| [sheet-slicer-drawing.contract.test.js](../../packages/office-studio/tests/sheet-slicer-drawing.contract.test.js) | 10 | 11 | 五种 leaf 与组、affine、lock、native arrangement、逆 revision、删除/作者保留 |
| [sheet-slicer-final-geometry.contract.test.js](../../packages/office-studio/tests/sheet-slicer-final-geometry.contract.test.js) | 10 | 13 | Position/Both/None、filter/auto-height/outline、折叠恢复、作者跳过、组框顺序 |
| [slicer-affine-canvas.contract.test.js](../../packages/office-studio/tests/slicer-affine-canvas.contract.test.js) | 11 | 22 | 旋转/反射/shear 命中、preview、pane、移动/resize/keepRatio、失效捕获 |
| [render-affine-command.contract.test.js](../../packages/office-studio/tests/render-affine-command.contract.test.js) | 7 | 9 | UV/local clip、winding、大平移、文本逆 bounds、Canvas2D 应用顺序 |
| [sheet-slicer-facade-history.contract.test.js](../../packages/office-studio/tests/sheet-slicer-facade-history.contract.test.js) | 19 | 53 | registry/Facade、历史/内部重开、Before/settled 重入、前后 View/Edit、五 mutation 版本/active host |
| [sheet-slicer-affine-clipboard.contract.test.js](../../packages/office-studio/tests/sheet-slicer-affine-clipboard.contract.test.js) | 8 | 17 | 区域 capture、copy/cut、AABB/矩阵/伪造拒绝、paste modes、未解析跨 workbook 依赖 |
| [slicer-control-overlay.contract.test.js](../../packages/office-studio/tests/slicer-control-overlay.contract.test.js) | 8 | 14 | affine/pane、多个重叠遮挡、owner order、View/available、nested group、Tab 去重 |
| [slicer-control-selection.contract.test.js](../../packages/office-studio/tests/slicer-control-selection.contract.test.js) | 6 | 15 | 普通/Ctrl/Meta/多选/Shift、all/empty、来源失效和纯派生 |
| [slicer-canvas-data.contract.test.js](../../packages/office-studio/tests/slicer-canvas-data.contract.test.js) | 4 | 10 | 反射/旋转/local scroll、preview/cancel、真实日期 offset、无 overflow |
| [sheet-slicer-drawing.browser.test.js](../../packages/office-studio/tests/sheet-slicer-drawing.browser.test.js) | 15 | 18 | Ant/native 项目/菜单/Slider、键盘外框/内容、Escape/焦点/主题、stale switch、混合组、冻结、历史/重开 |
| 合计 | **98** | **182** | **全部未运行** |

[slicer-drawing-model-fixture.js](../../packages/office-studio/tests/fixtures/slicer-drawing-model-fixture.js) 采用真实 Table 及 Date Pivot；scrollable 选项扩展为 48 项 Table 与连续 36 个月。Pivot 输出避开 Table，行列尺寸固定。[sheet-drawing-workbench.html](../../packages/office-studio/tests/fixtures/sheet-drawing-workbench.html) 的 `withSlicers` 保留默认三对象旧夹具，新增 control point、presentation、user remount 和真正 OfficeStudio/Pinia/Ant/Canvas 工作台路径。夹具未启动；真实 GPU、Office 文件、输入法和性能不能由静态源码证明。

<a id="sheet-25-slicer-timeline-affine--7-未完成与差异"></a>

### 7. 未完成与差异

- Both 的世界 X/Y AABB 锚点投影与 Office major-axis 行为尚未核实，非均匀/反射/shear/多层组的最终文件效果需真实样本对照。
- 所有新模型/命令/UI/保存重开草稿、Canvas2D/WebGPU parity、CSS 非矩形遮挡、控件事件顺序、主题/Tab/回焦、Windows IME 都保持未验收。
- 后续[连接批](SHEET-25-slicer-connectivity.md#sheet-25-slicer-connections)已补格式四根/Ant 快速图库、共享缓存与多目标连接、linked/owned 联动和[复制/结构生命周期](SHEET-25-slicer-connectivity.md#sheet-25-slicer-connections-lifecycle)；[SHEET-24 独立/关联创建与字段 API](SHEET-24-pivot-charts.md#sheet-24-owned-pivot-charts)、[创建/字段 UI](SHEET-24-pivot-charts.md#sheet-24-pivot-chart-ui)也已落盘，草稿均未运行。完整交叉筛选成员状态、日期/Pro API、缺依赖跨 workbook、同时创建表图/轴入口与 Office 仍需逐入口闭环。
- 完整 shape/connector 作者与绘制、组 clipboard、跨 workbook 依赖、Docs 跨页 anchor/混合对象/非均匀 affine、复杂 story 与 Office 资源仍保留完整目标。
- pane/owner 查询和凸多边形减法仍在主线程；遮挡碎片随更高 owner 增长，当前没有预算/Worker/Rust 大样本验证。未测设备、帧时间、long task、传输/复制及内存，不声称性能优化、达标或零拷贝。
- 后端继续暂缓；原子 native/affine/filter 变更、版本与 footprint 重验需求记录于[后端清单](../BACKEND_REQUIREMENTS.md)。selection、content focus、preview、popup、pointer capture 与 pane 属于临时 UI 状态。

---

<a id="sheet-25-slicer-typed-members"></a>

<a id="sheet-25-slicer-typed-members--sheet-25共享切片器的-typed-成员与-table-原生限制"></a>

## SHEET-25：共享切片器的 typed 成员与 Table 原生限制

记录日期：2026-11-26。状态：**模型、引擎及合同草稿已落盘，未验收**。

本批连接 Pivot raw filter 与共享 Slicer cache，保留同 caption 不同 scalar 类型的 partial 状态，并接入既有 Table 原生 filter。按用户要求只做静态读取与编辑，未运行测试、类型检查、构建、Cargo/Rust/WASM、dev、服务、浏览器、性能基准或 `git diff --check`。

<a id="sheet-25-slicer-typed-members--固定依据"></a>

### 固定依据

OSS 为 `E:/rust_test/univer` v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。公开 Pro 发布文本保存在项目 `.research.local/univer-1.6.0/packages/`，没有安装或执行商业 SDK。

| 固定包内来源 | 观察与本地差异 |
| --- | --- |
| `engine-pivot/lib/types/record-filter.d.ts`、`record-value.d.ts` | 原始值筛选区分类型，include/exclude/all 与显示文本分开。本地当前采用 `CellScalar`，日期/error 独立 identity 尚未完成 |
| `sheets-pivot/lib/types/record-filter-bridge.d.ts` | checked/partial 状态、manual filter 到 raw members 的桥接，`getSlicerSelectionFromPivotManualFilter(... current, isAll)`。本地用真实 records 投影，组 caption 不作为 raw identity |
| `sheets-slicer/lib/types/facade/f-slicer.d.ts` 第 405–460 行 | typed getSelection/setSelection、Table native restriction marker、已删除/未出现的显式成员保留及 bounded raw member window。当前实现底层 typed authority 和原生限制派生；正式 async bounded API 由后续主任务接入，不能以同步内部 getter 声称完整公开 API 已完成 |

UI 入口仍归[工作区来源清点](SHEET-RIBBON-SOURCE-INVENTORY-2026-11-21.md)和[切片器与时间线记录](SHEET-25-slicer-interaction.md#sheet-25-slicer-timeline-affine)维护。本批没有按按钮数认定完成。

<a id="sheet-25-slicer-typed-members--authority同步与公开核心接口"></a>

### authority、同步与公开核心接口

[model.ts](../../packages/office-studio/src/domain/model.ts) 新增 `SlicerCacheModel.recordSelection?: PivotRecordSelection`，`selectedItems` 仅为 legacy/display mirror。Pivot cache 的 raw state 是 authority；Table 原生 filter 是 authority。实现按[完整工作台架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture)置于以下模块：

- [slicer-record-selection.ts](../../packages/office-studio/src/features/slicer/slicer-record-selection.ts)：typed normalization/equality、caption 投影、checked/partial 派生及 partial edit planning。类型与值共同构成身份；重复和排序不产生内容变化。
- [slicer-connections.ts](../../packages/office-studio/src/features/slicer/slicer-connections.ts)：raw source values、原生 column filter 防御性 snapshot、来源校验与 legacy 规范化。
- [slicer-report-filter.ts](../../packages/office-studio/src/features/slicer/slicer-report-filter.ts)：所有连接报告先 staging，再统一发布；保留输出冲突原子性，普通、linked owner、owned report 使用同一透视引擎。
- [slicer-engine.ts](../../packages/office-studio/src/features/slicer/slicer-engine.ts)：共享 cache/view 更新、外部报告筛选同步、断开/重连、Table typed filter、condition UI 派生与保存重开数据。

内部可复用 exports 为 `readSlicerRecordSelection`、`readSlicerItemState`、`setSlicerRecordSelection`、`setSlicerItemStates`；连接模块提供 `getSlicerSourceValues` 与 `getSlicerTableNativeFilter`。主任务在原命令、权限、可取消事件、文档内容历史及 Facade 接线，未改 Worker/WASM 或 Office writer DTO。

实际语义：

- typed numeric `1` 不选择 text `"1"`，boolean `true` 不选择 text `"true"`，null 不选择 empty string。字符串 mirror 可相同，typed 冲突仍拒绝。
- 显示 caption 完整勾选选中当前所有 scalar 类型；partial 保留原 raw membership，切换其他按钮不扩大 partial。Canvas checked-all 且没有 partial 时清 member filter，空显示集合也如此；direct include-all 保持显式 include。
- `include` 空列表过滤全部；`all` 或 `exclude` 空列表清筛选。absent/deleted 的显式 raw 值保留，后续来源成员出现仍使用原 include/exclude 语义。
- 普通报告和 owned report 的 local field IDs 可不同，按 canonical source/cache fan-out。disconnect 保留报告旧筛选，reconnect 使用当前 raw cache，零连接状态可持久化。
- 同 raw 选择也处理来源 category 互斥，合法 grouped report 可保留自己的显示规则。所有输出规划先完成，拒绝不发布局部报告/cache。
- 旧字符串值有当前真实来源时映射 raw 类型；未观测到原类型的旧成员保留，typed getter 明确拒绝猜测。

<a id="sheet-25-slicer-typed-members--table-原生-filter-与-condition-ui"></a>

### Table 原生 filter 与 condition UI

既有 [sort-filter-engine.ts](../../packages/office-studio/src/features/sheet-sort-filter/sort-filter-engine.ts) 的 `SheetValueFilter` 增加可选 `selectionMode: 'include' | 'exclude'`；省略仍为 include。exclude 在原 `matchesCriteria` 中执行，不增加第二个原生 filter 引擎。[workbookAutoFilter.ts](../../packages/office-studio/src/parser/workbookAutoFilter.ts) 保留该 mode 并拒绝非法值。

typed Table getter 从原生 values 读取，忽略 stale caption/cache；setter 只替换自身列，保留其他列 native criteria 和 absent/deleted values。同步遇到非 values native filter 保留原配置，不把 restriction 误写成 all。

`compileSheetCellFilterCriteria(criteria)` 复用原生 cell/error 读取和 condition matcher。`readSlicerItemState` 对 native condition 用真实 own-column cells 派生 checked/partial；`readSlicerSelection` 返回该显示状态的 mirror，`getInfo` 与 Canvas 投影不会因 typed getter 的 restriction 拒绝而丢掉控件。partial Canvas 操作从真实 native predicate 投影既有 raw membership，再作为用户显式编辑替换为 native values；读操作不转换 native condition。

当前 `readSlicerRecordSelection` 对 native condition 明确拒绝无法表达的 raw selection；正式公开 restriction marker 由主任务接入。既有引擎尚不支持真正的 color/manual criterion；未知 kind 保留，UI matcher 不支持时仍拒绝，不能标为 color/manual 完成。

<a id="sheet-25-slicer-typed-members--未运行的合同草稿"></a>

### 未运行的合同草稿

[pivot-filter-fixture.js](../../packages/office-studio/tests/fixtures/pivot-filter-fixture.js) 包含总金额 280 的 7 条真实稀疏 records、两份普通报告、一个 linked、一个 owned、两个共享 views；Table fixture 使用同一原始数据和 native autoFilter。numeric `1`、boolean `true`、null 合计 90，另选 beta 合计 160；caption `"1"` 全选为 30，caption `"true"` 全选为 70。

| 草稿 | test 声明 | 展开计划用例 | 状态 |
| --- | ---: | ---: | --- |
| [slicer-record-selection.contract.test.js](../../packages/office-studio/tests/slicer-record-selection.contract.test.js) | 20 | 28 | 未运行 |
| [slicer-table-record-selection.contract.test.js](../../packages/office-studio/tests/slicer-table-record-selection.contract.test.js) | 11 | 13 | 未运行 |
| [slicer-record-selection-facade.contract.test.js](../../packages/office-studio/tests/slicer-record-selection-facade.contract.test.js) | 6 | 13 | 未运行 |
| 本记录合计 | 37 | 54 | 全部未运行 |

模型草稿含 collision identities、partial/exclude、checked-all、连接、来源 prune/new members、legacy、no-op、conflicting raw edits、worksheet output 冲突原子性与 JSON 重开。Table 草稿含 native authority、own-column replacement、condition partial UI、其他列保留、exclude parser fidelity。Facade 草稿经现有命令验证计划包括单次 history、undo/redo、cancel、linked/owned chart 与 shared view 通知、零连接 save/reopen；没有执行这些流程。

另见[日期/多类别合同记录](SHEET-23-pivot-fields.md#sheet-23-24-pivot-filter-categories-and-typed-members)：19 条声明、86 个计划用例。两份记录合并为 **56 条声明、140 个计划用例，全部未运行**，不与前一批 source lifecycle 重复计数。

<a id="sheet-25-slicer-typed-members--缺口与验收边界"></a>

### 缺口与验收边界

1. 正式 async bounded typed getItems/getSelection、RecordValue 日期/error authority 和公开 native restriction marker 尚未完整接入；此记录不把内部同步 API 视为正式公开 API 完成。
2. Table color/manual、隐藏表头、无数据 range、完整 Office typed cache identity 尚未验收。condition 派生只基于既有原生引擎支持的 criteria。
3. XLSX cache/filter/slicer parts、Office 导出/保存/重开、独立 Office 样本、固定上游运行行为仍缺。JSON 合同不能代替 Office 文件保真。
4. 当前路径在主线程 TypeScript；Worker/Rust/WASM、取消、TypedArray lease、复制次数/字节与真实性能/内存基准尚未完成。[WASM 平台与内存契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)仍适用，不声称优化、零拷贝或达标。
5. 本批核心未新增可替换 UI 控件；Canvas 输入/覆盖层的 `antdv-next`、ConfigProvider 主题、焦点与 IME 需要浏览器验收。所有测试和浏览器行为保持“未验收”。

以上均保留在完整 Sheets / Docs / Pro 交付范围内。
