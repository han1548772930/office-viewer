# WASM 平台、依赖、调度与性能证据

2026-12-04 本次批量续接：[文本/CSV记录导入](SHEET-text-import-2026-12-04.md)扩展既有textToColumns域，后续[迷你图/去重owner](#data-tools-wasm-owner-2026-12-04)补输出预算、可失败分配与消费状态。仅静态实现，全部运行和性能验收后置。

<a id="solver-wasm-owner-2026-12-04"></a>

后续补[Solver结构分析内存和输出预算](SHEET-solver-2026-12-04.md#solver-affinity-2026-12-04)：Worker估算计入结构证明及Rust 8MiB余量；copy_solution输出前预检，失败保留完整基。别名/共享输入、输出失败后grow/retry草稿已补，尚未运行，不能据此声称全WASM审查完成。

2026-12-04 新增[规划求解 WASM owner](SHEET-solver-2026-12-04.md)：`solver` 控制域、`create_linear_program`、累计维度/内存预检、公共 `copy_numbers_in` 受控输入、单一 tableau 分段枢轴及独立结果复制。部分枢轴期间保留上一个完整可行基和同次目标值，不发布半成品；失败/取消释放，输出复制失败可重试，禁止转移整个 linear memory。既有五库职责不变；本批调用 serde 控制转换、js-sys 数值输入/输出、已有 futures/web-sys 宏任务让出；新增 wasm-bindgen-test 草稿，未运行。输入矩阵和最终向量分别计量，公式子内核复制累计，Worker 参数向量属于结构化控制数据，不宣称全链路零拷贝。旧计算模块缺少新导出直接拒绝，统一阶段重建；全 WASM 代码审阅尚未完成。

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

<a id="goal-seek-worker-boundary-2026-12-04"></a>

2026-12-04 新增 [单变量求解的 Rust/Worker/命令闭环](SHEET-goal-seek-2026-12-04.md)：根数值 owner 用 typed DTO 交互，试值复用既有公式求值与 numeric/custom RPC，六个快照缓冲区只传入一次，暂停/单步/取消按请求上下文隔离。根 owner 没有 bulk copy，公式数值子任务仍按实际复制累计，快照 envelope 的 JSON codec 不属于 Rust 边界零复制指标。并修复已有文本分列/删除重复项被 Worker 入口白名单拒绝、结果 structuredResultMessages 错为 0 的两项生产接线错误。旧 WASM 产物缺少 `create_goal_seek` 时明确拒绝；新产物及全部运行验证后置，未声明性能改善或全域审查完成。

- [COMMON-11 compute benchmark evidence](#common-11-compute-benchmark)
- [COMMON-11 宏任务调度与同数据计算基准](#common-11-scheduler-benchmark-2026-12-01)
- [COMMON-11：WASM 打包与 Vite 重复导入修复](#common-11-wasm-build-and-vite-import-2026-11-29)
- [COMMON-11 / SHEET-29 / DOC-22 WASM 依赖与编译适配](#common-11-wasm-dependency-compatibility)
- [2026-12-02：wasm32 编译阻塞修复](#wasm-build-repair-2026-12-02)

<a id="utf16-wasm-owner-2026-12-04"></a>

## 2026-12-04：双向文本与塑形 UTF-16 输入统一

已确认错误：`document_bidi_wasm.rs` 自建 `copy_document_text_units` 仅检查 linear-memory 别名和 buffer 是否可读；未拒绝 SharedArrayBuffer，也未检验已附着但缩容后越界的具体视图。后者报告 length=0，原路径可能作为空文本成功。该函数还以普通 Vec 分配/清零后复制，绕过已有 Rust 1.100 稳定 allocator；`document_shaping_wasm.rs` 同样使用这条路径。

纠错：共享 [buffers.rs](../../crates/office-wasm-bridge/src/buffers.rs) 新增 `copy_text_units_in`，复用既有 ordinary/detached/alias/view 验证、checked UTF-16 字节预算及受控 `UninitializedBuffer<u16>`，同步复制初始化后才暴露 owner。[Bidi](../../crates/office-compute/src/document_bidi.rs)和[塑形](../../crates/office-compute/src/document_shaping.rs)保留 `RetainedBuffer<u16>` 到实际算法生命周期结束；原生 Vec 调用沿 `Into` 转换保留原所有权，不额外复制。两个 WASM 构造入口转调公共平台层，删除 Bidi 私有复制函数；UTF-16 代理对/孤立码元保持原值，UAX9 与 HarfRust 规则未改。

复制仍为一次实际 JS→WASM 入站，按 `2 * codeUnits` 计量；没有宣称零复制或实测提速。原有形状、双份输入/输出和工作量估算继续生效，GC、字体库内部中间对象和浏览器总峰值仍需统一测量。该修复属于全部 WASM 代码审查中的本地平台纠错，不是替换 ONLYOFFICE 文本引擎或声明全文排版等价。

草稿：[allocator 浏览器契约](../../crates/office-wasm-bridge/tests/browser_buffer_allocator.rs)新增 1 个 UTF-16 预算/子视图/代理码元/受控释放测试；[Worker 平台契约](../../crates/office-wasm-bridge/tests/worker_platform.rs)在 5 个现有测试扩展有效空数组、detached、resized OOB、linear-memory 别名、共享 buffer 和恢复后的实际字节计数；[Bidi 绑定](../../crates/office-compute/src/document_bidi_wasm.rs)既有 memory.grow/释放测试增加生产 job 实际保留字节。全部未运行；不支持 RAB/SAB 的浏览器分支仍明确标记未覆盖。

静态仅检查 Rust 语法/格式、旧符号引用消除和 diff；未执行 Cargo check/test、WASM 生成、浏览器或性能基准。状态：已纠错未验收。

本批收尾静态：截至单变量求解、Docs 三批宿主修正和 UTF-16 入口合并后的工作区，从 `3ab0de1` 起增量含未跟踪文件共 167 个 TS/JS 文件、2541 个相对引用零失败；15 份 Markdown、1540 个本地路径/锚点零失败；两个求解相关 Vue SFC 仅解析零错误；修改的 Rust 经 rustfmt 语法解析，diff 检查通过。新 UTF-16 owner/视图草稿和全部求解/Docs 草稿仍未运行；这些计数不是功能覆盖率或全 WASM 审阅完成证明。

<a id="wasm-build-repair-2026-12-02"></a>

## 2026-12-02：wasm32 编译阻塞修复

用户明确报告当前 WASM 打包失败，本轮按该要求提前复现和修复。`pnpm.cmd run build:wasm:all` 首次失败于 parser 的 7 处类型、名称遮蔽和借用错误，以及 writer 的 run properties 渲染缺参；修正后又发现 PDF xref 的十位偏移上限被推断为 wasm32 的 `usize`，已将序列化偏移显式转换为 `u64`。

- `document_shapes.rs` 的 Word drawing 判断改名 `is_word_drawing`，保留 Strict / Transitional 两种命名空间，消除与局部 `wp` 节点绑定冲突；补两个未运行语义草稿。
- `sheet_native_embeds.rs` 按 `XmlName` 的实际 name/namespace 判断 worksheet 路径。
- `sheet_shapes.rs` 在 owned XML 节点仍存活的闭包内读取并解析 native drawing ID，不返回借用字符串。
- `docx_embeds.rs` 与现有正文写出路径一样调用 `render(None)`。
- `pdf.rs` 只修当前既有 PDF writer 的 wasm32 兼容性；并非本轮新增 DOC 解析或新的 PDF 转换功能。

随后四包聚合 release 构建退出 **0**，parser / compute / writer / bridge 均完成 wasm-bindgen、wasm-opt 和各自 `public/` 输出。Parser 仍有旧 `restore`、`OfficeInput`、`decode` 三个未使用警告，未通过删除产品能力或 `allow(dead_code)` 隐藏。一次中间运行出现对 `.wasm-opt.wasm` 临时文件的二次优化失败；同版本源码 `wasm-pack v0.15.1/src/wasm_opt.rs:23–34` 会扫描输出目录内所有 `.wasm` 再重命名临时文件，后续完整重跑通过，未关闭优化器。没有足够证据将该次临时文件错误归因于本项目四个独立输出目录之间的竞争。

本结果只对应本轮修复后的当时源码。后续图表/效果内核改动仍需重新构建并验证，不继承本段通过结论。未运行功能测试、类型、前端构建、dev、浏览器、Office 或性能。现有两项用户在途改动（共享水印宏限定与 parser Cargo.lock）保留。

<a id="common-11-compute-benchmark"></a>

<a id="common-11-compute-benchmark--common-11-compute-benchmark-evidence"></a>

## COMMON-11 compute benchmark evidence

This record documents a reproducible measurement harness for the numeric sort/filter path. It is evidence for the Worker/WASM boundary and result parity; it does not claim that a performance target has been met.

Run it from the repository root with:

```powershell
node scripts/benchmarks/compute-benchmark.mjs --sizes 4096,16384 --iterations 2 --output docs/feature-evidence/benchmarks
```

The runner starts a Vite page, loads the built `public/compute/office_compute.js` module through the production `OfficeComputeClient`, runs the browser harness in Chrome, and writes a JSON record plus a Markdown table. The smoke contract is:

```powershell
pnpm test:benchmark:smoke
```

The smoke test uses 128 and 512 rows and checks that TypeScript and Worker/WASM results have identical indices, that the route remains TypeScript below the configured threshold, and that JSON/Markdown output includes the limitations.

The recorded run on 2026-11-20 used Windows 10 x64, headless Google Chrome 157, 16 logical processors, reported 32 GiB device memory, a 1440×900 viewport, and DPR 1. It used two numeric key columns generated deterministically from row index, with nulls at fixed intervals. Sort used ascending then descending keys with nulls last. Filter used `column 0 between -1000 and 1000`, `column 1 >= 0`, and `match=all`. Every measured sample reported `parity: true`.

The run produced these route observations:

| Rows | Default sort route | Default filter route | TypeScript sort P50 wall | New Worker sort P50 wall | Reused Worker sort P50 wall | New Worker filter P50 wall | Reused Worker filter P50 wall |
| ---: | --- | --- | ---: | ---: | ---: | ---: | ---: |
| 4096 | Worker/WASM | Worker/WASM | 0.5 ms | 22.0 ms | 0.8 ms | 22.2 ms | 0.5 ms |
| 16384 | Worker/WASM | Worker/WASM | 1.9 ms | 32.9 ms | 11.7 ms | 22.3 ms | 1.0 ms |
| 262144 | Worker/WASM | Worker/WASM | 48.4 ms | 2160.8 ms | 1263.4 ms | 677.0 ms | 326.2 ms |

The same harness also records a 64-row run where the default route remains TypeScript. The 262144-row record is useful for exposing packing and transfer costs: the sort sample had a 2.16 s wall time while the Worker client total was about 1.57 s, so kernel time alone is not an end-to-end optimization claim. These are single Chrome/device samples and are not enough to calibrate the threshold. The configured `minRows: 4096` therefore remains a provisional routing value and must stay exposed as a calibration parameter until the same workloads are measured across supported browsers, devices, data densities, and realistic workbook operations.

Each sample includes:

- wall-clock operation time;
- Worker kernel time, client queue/startup time, and client total time;
- exact TypedArray input/result and boundary byte counts;
- the client’s schema-based `estimatedPeakBytes` value;
- Chrome `usedJSHeapSize` before/after when available;
- `PerformanceObserver` long-task count, total, and maximum duration;
- a parity flag against an independent TypeScript stable numeric implementation.

Memory fields have explicit limits: `estimatedPeakBytes` is not resident WASM memory, JS heap deltas include garbage collection and browser scheduling noise, and JavaScript array storage is not inferred from the TypedArray byte count. The generated JSON files under `docs/feature-evidence/benchmarks/` are the authoritative raw records for each run.

<a id="common-11-compute-benchmark--protocol-2-and-chart-statistics-implementation-2026-11-24"></a>

### Protocol 2 and chart statistics implementation, 2026-11-24

Status: implementation in progress, **not accepted**. The numeric measurements above predate the rewritten bindings and do not validate the current artifacts. The user requested implementation first and unified testing later. This batch has not run tests, type checks, builds, Rust/WASM checks, browsers or benchmarks, and has not restarted the dev server. The files under `public/` still require regeneration before unified validation; Workers intentionally reject old WASM interfaces instead of falling back.

`create_chart_statistics` and the `chartStatistics` Worker domain now use the shared protocol 2 context, typed numeric/state/category buffers, authored job descriptors, explicit result ownership and copy/transfer metrics. Histogram, boxplot, Pareto, waterfall, trendline and error-bar calculations have native implementations and matching TypeScript planning/decoding. The loader requires the chart constructor as part of the current interface. Result validation checks field/slot/job identity, contiguous output ranges, dimensions, independent complete output buffers and consistent byte/count metrics; it does not claim numerical parity from descriptor validation alone.

`ChartStatisticsService` serializes a chart's complete preparation, Worker wait and decoding lifecycle, limits pending requests/cache estimates, removes queued source references on cancellation and prioritizes queued interactive work. An interactive view can promote an already queued background request. Each consumer has its own deadline covering preparation and queueing; the original consumer's timeout does not cancel another view that is still waiting. The shared Worker task is aborted when the last consumer leaves, with the compute client's cooperative cancellation and terminate/recreate fallback. Version/configuration invalidation and result-delivery observer reentry reject stale snapshots. Other calculation domains continue to share the bounded compute client. Cache/resident memory remains an admission estimate, and callers may retain an evicted snapshot outside the service's cache accounting.

The shared WASM input adapter distinguishes a legitimate empty buffer from a detached buffer through a caught zero-length Uint8Array constructor, before allocating or copying data. It rejects the current WASM linear-memory buffer. Independent output helpers copy only the requested slice before the owner is released; their temporary WASM view does not escape the synchronous adapter. These bindings and memory claims still require compilation and actual browser/Worker execution.

Pending validation drafts:

The chart descriptors additionally require `seriesPosition`, the index in the prepared series array. A source Y field may appear in multiple groups with different X/sample columns. Planning now expands every matching group for each authored trendline/error-bar slot; decoding keeps `{ configIndex, seriesPosition }` instead of overwriting a slot with the first group. Series positions must be unique, and job identity is `(kind, seriesIndex, slot)`. Expanded columns and jobs have hard admission limits before allocating bulk buffers. The TypeScript/Rust contracts have changed together and deliberately accept no older descriptor shape.

Progress delivery stops if an observer invalidates the entry and skips consumers detached by an earlier observer. The new group and observer contracts remain unexecuted, and the limits are admission estimates rather than measured resident memory.

| File | Intended coverage |
| --- | --- |
| `crates/office-compute/src/chart/tests.rs` | Native statistical arithmetic, edge values and model/parameter contracts |
| `crates/office-compute/tests/wasm_chart.rs` | Real structured controls, typed input ownership, authored slots, result consumption and memory.grow independence |
| `crates/office-wasm-bridge/tests/worker_platform.rs` | Subviews, precision, copy budgets, empty/detached buffers and linear-memory aliases |
| `packages/office-studio/tests/wasm-protocol-v2.contract.test.js` | Required interfaces, nested contexts, chart input/output transfers, malformed descriptors/metrics, cancellation and stale results |
| `packages/office-studio/tests/chart-statistics-compute.contract.test.js` | Shared preparation/planning/decoding and TypeScript/native-compatible data contracts |
| `packages/office-studio/tests/chart-statistics-service.contract.test.js` | Shared consumers, independent deadlines, queue cancellation/priority, permissions, cache and observer reentry |
| `tests/browser/compute-runtime.ts` and `compute-runtime.spec.ts` | Production client/Worker/WASM chart fixture, actual workbook source preparation/cache/recompute and 800,000-row cancellation/revision fixtures |

The deterministic three-sample binding fixture `[4, 7, 9]` declares 39 input bytes, three inbound copies/transfers, and 88 output bytes for histogram plus boxplot, with two outbound copies/transfers. These numbers are expected contracts in unexecuted drafts, **not new measured evidence**. Empty outputs still own separate transferable buffers and record zero payload copies. The large fixture is a cancellation/validity scenario, not a performance acceptance run.

Remaining measurement work includes realistic chart projection/aggregation and pivot/visibility costs on the main thread, source packing/decoding, end-to-end queue time, Canvas/WebGPU uploads and scrolling/editing/zoom frame times, long tasks, and actual JS/WASM/GPU memory. Histogram/boxplot job stepping still performs a whole statistical job synchronously; terminate/recreate remains necessary for a job that exceeds the cooperative cancellation grace period. The same datasets must be compared before/after on recorded devices/browsers/backends before any optimization or large-file acceptance claim.

---

<a id="common-11-scheduler-benchmark-2026-12-01"></a>

<a id="common-11-scheduler-benchmark-2026-12-01--common-11-宏任务调度与同数据计算基准"></a>

## COMMON-11 宏任务调度与同数据计算基准

状态：已完成此调度改动的浏览器合同和同设备对照；完整渲染性能与跨设备路由阈值仍未验收。

`office-wasm-bridge/src/scheduler.rs` 原先每次分块让出均创建 `setTimeout(0)`。
重复计时器受到浏览器最小间隔影响，增加了 Worker 排序的等待时间。现优先通过独立
MessageChannel 投递宏任务，保留计时器回退。Future 完成或提前销毁时，清除回调并关闭
两个端口；不遗忘 Closure、不共享任务回调，也不改计算协议、缓冲区所有权和计算算法。

新增 `crates/office-wasm-bridge/tests/browser_scheduler.rs` 验证完成任务释放、未完成 Future
销毁和 MessageChannel 不可用时回退。平台浏览器/Worker 共 16/16、计算浏览器/Worker
24/24 通过，包含原有取消、严格 DTO 和内存生命周期场景。

执行命令（变更前后参数相同）：

```powershell
pnpm.cmd exec node scripts/benchmarks/compute-benchmark.mjs --sizes 4096,16384,65536 --iterations 3 --channel msedge --output docs/feature-evidence/benchmarks
```

环境：Windows、Edge/Chromium 158、16 个逻辑处理器；浏览器报告内存 32 GiB，
视口 1440 × 900、DPR 1。每种数据量分别执行排序和筛选；TypeScript、冷 Worker、
复用 Worker 各 3 次，共 54 个样本。此处冷 Worker 指新实例，不表示磁盘缓存也清空。

| 行数 | 排序：变更前复用 Worker 中位数 | 排序：变更后 | 筛选：变更前 | 筛选：变更后 |
| --- | --- | --- | --- | --- |
| 4,096 | 0.6 ms | 0.8 ms | 0.3 ms | 0.4 ms |
| 16,384 | 10.8 ms | 1.7 ms | 0.5 ms | 0.6 ms |
| 65,536 | 166.6 ms | 46.9 ms | 42.3 ms | 44.5 ms |

全部样本的索引与 TypeScript 对照一致，变更后 54 个样本均未记录到主线程长任务。
65,536 行排序改善约 3.55 倍；筛选和最小样本没有改善。变更后同数据 TypeScript
65,536 行排序中位数仍为 5.5 ms、筛选为 0.2 ms，当前 4,096 行 Worker 路由阈值
继续标记为 provisional，不据此声称 Worker 端到端优于 TypeScript 或性能全面达标。

原始数据保留环境、每次耗时、Worker 执行/排队、传输字节、估计峰值内存和浏览器堆指标：

- [变更前](benchmarks/compute-2026-11-30T17-36-39-825Z.json)
- [变更后](benchmarks/compute-2026-11-30T17-44-20-741Z.json)

本基准不渲染工作表/文档，不能证明首屏、滚动、缩放、编辑帧时间和完整 Office 大文件
读写性能。上述项目与跨设备阈值校准继续保持未验收。

---

<a id="common-11-wasm-build-and-vite-import-2026-11-29"></a>

<a id="common-11-wasm-build-and-vite-import-2026-11-29--common-11wasm-打包与-vite-重复导入修复"></a>

## COMMON-11：WASM 打包与 Vite 重复导入修复

用户在运行 `pnpm dev` 时先报告找不到 wasm-pack，随后报告 WASM 编译错误与警告，并贴出 Vite 的 `Identifier HistorySavepoint has already been declared` 日志。本记录只覆盖这些构建问题；完整工作台功能、Office 往返、浏览器与性能仍未验收。

<a id="common-11-wasm-build-and-vite-import-2026-11-29--实际修改"></a>

### 实际修改

- 根 [package.json](../../package.json) 将 `dev` 接到 `build:wasm:all`，按 parser → compute → writer → bridge 顺序构建，任一失败即中止。wasm-pack 固定为项目开发依赖 0.15.1，[pnpm-workspace.yaml](../../pnpm-workspace.yaml) 允许它的必要安装脚本，锁文件由 pnpm 正常生成，无全局安装。
- [formula_calendar_reference_scan.rs](../../crates/office-parser/src/formula_calendar_reference_scan.rs)：适配 ZIP 9 的可失败文件名迭代，先完整拥有名称再读取条目；名称无法解码时保留计算 helper 并给出诊断，不能把不完整扫描当成无引用的证据。
- [formula_calendar_sidecar.rs](../../crates/office-parser/src/formula_calendar_sidecar.rs)：对解析 DTO 的 u16 列坐标使用 `u32::from` 无损转换，与引用索引和指纹类型一致。
- [xlsx_formula_calendar.rs](../../crates/office-writer/src/xlsx_formula_calendar.rs)：返回名称可能借用输入或投影，显式统一二者与返回值的生命周期。
- 逐调用核对后清理 shared/parser/compute/writer 的未使用导入、参数、不可达分支和过时私有包装；正文抽取、文本输出与透视断言专用辅助项用 `cfg(test)` 保留。StyleInput 继续接收 `metadata`，以显式 serde 名称保留该字段；没有全局禁用 Rust lint。
- [office-studio.ts](../../packages/office-studio/src/api/office-studio.ts)：删除 `HistorySavepoint` 的一处重复 type import，保留唯一 `history-types.ts` 导入。根因是有/无扩展名的两条 import 在同一模块绑定同名标识符。

<a id="common-11-wasm-build-and-vite-import-2026-11-29--已执行与未执行"></a>

### 已执行与未执行

针对用户明确报告的构建失败，提前执行 WASM release 构建；这属于统一验证后置规则的本次明确例外。四模块已分别通过，随后聚合入口也完整通过，包含 wasm-bindgen 与 wasm-opt。清理警告后的聚合输出记录为退出码 **0**、Rust error **0**、Rust warning **0**。

| 模块 | 真实生成目录 |
| --- | --- |
| office-parser | `public/wasm` |
| office-compute | `public/compute` |
| office-writer | `public/wasm-writer` |
| office-wasm-bridge | `public/wasm-bridge` |

构建输出中关于 Cargo `description/repository/license` 的缺省字段说明是 wasm-pack 的可选元数据 INFO；没有为消除这条信息杜撰许可证或仓库地址。构建不会发布包。

Vite 报错修复后，用项目已安装 Vite 的 `transformWithOxc` 转换实际 `office-studio.ts`，转换成功且 warnings 为空。只读扫描 **1,142** 份库与应用 TS/TSX/Vue 源文件的 import 绑定，重复绑定 **0**。用户现有 5174 开发服务器的该模块及筛选条件组件请求均返回 **HTTP 200**，没有启动第二个 dev，也没有运行浏览器交互。

单元/契约草稿、类型检查、前端完整构建、浏览器、Office 文件往返与性能基准仍后置；WASM 编译成功和 HTTP 200 不能替代上述功能验收。

---

<a id="common-11-wasm-dependency-compatibility"></a>

<a id="common-11-wasm-dependency-compatibility--common-11--sheet-29--doc-22-wasm-依赖与编译适配"></a>

## COMMON-11 / SHEET-29 / DOC-22 WASM 依赖与编译适配

记录日期：2026-11-28。状态：开发中，**未验收**。本批按用户此前明确要求修复 WASM 编译错误并更新依赖；仅必要的 wasm32 库编译检查提前执行，功能测试及统一验收顺序保持不变。

<a id="common-11-wasm-dependency-compatibility--实际依赖与改动"></a>

### 实际依赖与改动

版本以各 crate 的 Cargo.toml / Cargo.lock 为准。当前解析链直接采用 `quick-xml 0.42.0`、`zip 9.8.2`、`duke-pages 0.6.5` 和 `rxls 0.1.4`；上游传递依赖仍可带其他 quick-xml / zip 版本，不将其误报为本项目直接绑定。WASM 平台锁定 `wasm-bindgen 0.2.130`、`js-sys/web-sys 0.3.107`、`wasm-bindgen-futures 0.4.80`、`serde-wasm-bindgen 0.6.5`；浏览器绑定测试使用 `wasm-bindgen-test 0.3.80`。

已修改以下真实读写与共享路径：

- `crates/office-io-common/src`：字符串化 QName / Namespace、属性值规范化、XML 声明与 processing instruction 的新版 API，以及共享错误适配。
- `crates/office-parser/src`：XML 名称/属性与 ZIP 名称的新版 Result/Cow API，批注模块的可见性与导出，以及 sparkline 所有权移动；不替换 duke-pages / rxls 的读取链路。
- `crates/office-parser/src/table_sidecar.rs`：最后一处弃用的 `unescape_value()` 改为 `normalized_value(quick_xml::XmlVersion::Implicit1_0)`，保留属性实体与换行规范化语义。
- `crates/office-writer/src`：DOCX 源 XML、自定义 XML 与编号资源的新版 XML/ZIP API；writer 的 Cargo.lock 由 Cargo 正常生成。
- parser 内的条件格式、自定义 XML、文档格式/legacy/story/table、工作表尺寸/筛选/大纲/验证与 sparkline 往返草稿：ZIP `.name()` 显式解包 Result 并取得 owned 字符串；writer 自定义 XML 草稿对 `file_names()` 的每项先解包再过滤。这些是未运行的草稿兼容改动。

现有 document-format、dimension、pivot 与共享 XML 树读取路径已有 GeneralRef 分支；不因升级盲目删除或再添加第二条实体读取路径。此静态事实仍须由真实文档与属性/文本实体样本验证。

<a id="common-11-wasm-dependency-compatibility--已执行的检查"></a>

### 已执行的检查

恢复的原线程记录与本次复查均使用项目内 crate，未生成 public WASM 产物：

| 命令 | 结果 | 证据边界 |
| --- | --- | --- |
| `cargo check --manifest-path crates/office-parser/Cargo.toml --target wasm32-unknown-unknown --lib --message-format short` | 成功；2026-11-28 在最后 table 属性改动后再次执行，exit 0 | 检查生产库编译，不包含 cfg(test) 草稿或浏览器绑定执行 |
| `cargo check --manifest-path crates/office-compute/Cargo.toml --target wasm32-unknown-unknown --lib --message-format short` | 原线程同批成功 | 仅生产库编译；当前数值行为、Worker 与内存绑定仍未验收 |
| `cargo check --manifest-path crates/office-wasm-bridge/Cargo.toml --target wasm32-unknown-unknown --lib --message-format short` | 原线程同批成功 | Promise / DOM / TypedArray 的真实浏览器契约尚未执行 |
| `cargo check --manifest-path crates/office-writer/Cargo.toml --target wasm32-unknown-unknown --lib --message-format short` | 原线程同批成功 | 不证明 XLSX / DOCX 输出与独立重开保真 |

仍有既有 unused / dead-code 等警告，本批不扩大到无关清理。没有运行 Rust 测试、wasm-bindgen-test、前端测试、类型检查、构建、dev、浏览器、Office 往返或性能基准。

<a id="common-11-wasm-dependency-compatibility--待统一验证"></a>

### 待统一验证

统一验证阶段先生成协议 2 的 parser / compute / writer / bridge 产物；`public/` 现有生成物不由上述 cargo check 更新。随后编译并执行原生与 wasm32 测试草稿，验证 XML 实体/名称/属性、ZIP 名称、未知源 part 保留、DOCX/XLSX 往返，以及 Promise/取消、TypedArray lease、memory.grow 与 DOM/输入生命周期。旧数值基准不能验收这次依赖和绑定改写；性能仍使用相同数据集重新记录端到端耗时、传输复制及内存。

本记录只证明已落盘的兼容修复和以上编译结果；65 个功能组继续保持未验收。

关联：[功能清单](../UNIVER_FEATURE_PARITY.md)、[WASM 平台契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)、[既有基准及协议 2 草稿](COMMON-11-wasm-performance.md#common-11-compute-benchmark)。


<a id="wasm-onlyoffice-review-2026-12-04"></a>
## ONLYOFFICE 续接与全部 WASM 相关代码核查

2026-12-04 用户要求主要查看 ONLYOFFICE，同时检查已有实现和全部 WASM 相关代码。以下为范围和逐项进展；已读接口不等于整个 crate 已完成审阅，静态修改不等于真实 WASM 验收。

| 范围 | 本轮已读落点 | 进展及未完成项 |
| --- | --- | --- |
| `office-parser` | `wasm_api.rs`、输入 owner、`parser.rs` / CSV / DOCX/XLSX 入口、`parser.worker.ts` / `wasmAdapter.ts` 的协议 2、预算和 terminate 取消；rxls 0.1.4 原生文本限额及图表嵌入读取 | CSV `sep=` 已移植；`text_truncated` 成功发布已改为失败，正文工作簿和图表嵌入均共用完整性边界。超过底层限额的完整导入仍待实现；`maxWorkingBytes` 输入检查不能证明解压和模型总峰值受控 |
| `office-writer` | `wasm_api.rs`、`delimited.rs`、OPC / PDF 结果 owner、`export.worker.ts` / `pdf.worker.ts` | CSV 首格声明同形文本已保护；JSON/UTF-8、逐格式保真及峰值预算继续核查 |
| `office-compute` | `wasm.worker.ts` API、client/task/guard、`text_to_columns` / `sparkline` / `remove_duplicates` Rust、绑定和 Worker | 修复空数组复制计数、6 分隔符和输出所有权检查；新增去重 typed keys/稳定索引，shaping/bidi、公式、透视和其他计算继续逐项核查 |
| `office-wasm-bridge` | `control.rs` / `buffers.rs` / `retained_buffer.rs` / `scheduler.rs` / `dto.rs` / `strict_dto.rs` 及 TS 协议 | 核查 scoped view、DTO、lease 与 memory.grow；公共 `requireIndependentOutput` 已补 detached 检查；allocator、DOM、调度与全部调用者继续审阅 |
| `office-io-common` | 既有 CSV reader/number/writer 与新增 `delimited/separator_directive.rs` | 已移植 ONLYOFFICE `CSVReader::Impl::Read` 指定分支；其余 OOXML、资源、字体、容器模块继续核对 |
| Docs 和布局 Worker | text preparation → Rust bidi/shaping → pagination Worker，以及字体/LaTeX | Docs 子任务处理准备复制和布局；不能将分页 Worker 一概称为 Rust 内核 |
| 构建与生成物 | 根 `package.json`、parser/compute/writer/bridge 构建入口、`scripts/build-wasm-all.js` 与 public 生成物约定 | 仅核对入口和版本，不运行生成；统一验证时重新生成匹配 JS/WASM，旧产物不能验证新绑定 |

本轮初始静态范围计数（包含 crate 内测试，排除 target）：`office-parser` 153 个 Rust 文件，`office-writer` 166 个，`office-compute` 60 个，`office-wasm-bridge` 14 个，`office-io-common` 94 个。续接新增完整性、间距、异步输入预算及兼容设置草稿后，parser范围158个；writer新增兼容设置模块及绑定草稿后168个；compute范围62个、bridge15个、共享IO96个。这些是待审范围，不能作为已审或完成数量。

复制统计纠错：`BoundaryCopyStats::input/output` 只记录非空复制，TS `guards.ts` 原先固定分列 2 入/3 出、迷你图 4 入/5 出，空数组会误报协议错误。现由控制 DTO 推导输入计数，由返回有效区间推导输出计数，避免读取已被 transfer 分离的输入视图。transfer 仍传递独立空 buffer，计数与非空复制不同；offset/sentinel 数组仍按真实字节记录。

分列与迷你图结果 reader 增加完整 backing、独立 buffer、subview 和 detached 检查；共享 [task-protocol.ts](../../packages/office-studio/src/platform/wasm/task-protocol.ts)也拒绝已分离的空 buffer。协议要求完整独立输出，不能从一个 buffer 的不同视图冒充多个所有者。这些检查不代表浏览器可以从一个裸 buffer 自动判断任意 WASM linear memory，绑定端与 Worker 的所有权仍需共同保证。

新增或扩展草稿：[分列 compute](../../packages/office-studio/tests/text-to-columns-compute.contract.test.js)、[迷你图协议](../../packages/office-studio/tests/sparkline-samples-protocol.contract.test.js)、[共享协议 2](../../packages/office-studio/tests/wasm-protocol-v2.contract.test.js)及 Rust `text_to_columns_wasm.rs` / `sparkline_wasm.rs` 真实绑定用例。修复协议 mock 缺少 `create_text_to_columns` 的初始化前提。empty/detached/memory.grow、复制字节和 owner 释放均须在统一阶段执行，当前 **未运行**。

Rust 仅做源码格式化；未执行 Cargo check/test、wasm-bindgen-test、前端构建、浏览器、Office 往返或性能基准。ONLYOFFICE web-comp 的 Worker/FS/global 耦合差异见 [参考文档](../ONLYOFFICE_REFERENCE_AND_PERFORMANCE.md)，不引入第二权威引擎，也不声称已有性能收益。

### 完整性与其他计算结果的续查

rxls 0.1.4 的 `src/lib.rs::MAX_TEXT_BYTES` 为 256 MiB，`xlsx.rs` / `ods.rs` 等 reader 达到限额后以 `text_truncated` 标记部分结果；它没有在本项目使用的 `Workbook::open` 接口上暴露可调文本限额。原 `parser.rs` 只追加警告，会让缺失文本进入可保存模型。[workbook_reader.rs](../../crates/office-parser/src/workbook_reader.rs)现在在 sidecar 和模型投影前返回 `ParserFailure`，详情含 `WORKBOOK_TEXT_LIMIT`。普通工作簿、嵌入 Office 文件及 DOCX 原生图表工作簿读取共用该检查；[validation.ts](../../packages/office-studio/src/parser/validation.ts)也拒绝带 `textTruncated:true` 的成功 envelope。该修正阻止发布不完整内容，**不是超限大文本完整解析能力已经实现**，扩大可处理范围及受控流式恢复仍在完整目标内。

Rust 草稿覆盖部分结果拒绝、真实小型 XLSX Unicode 重开和原损坏格式错误；[parser-completeness.contract.test.js](../../packages/office-studio/tests/parser-completeness.contract.test.js)覆盖四种工作簿格式的 envelope 拒绝及正常归一化。限额触发的大样本、真实 parser WASM 和嵌入图表错误贯通仍待统一验证。

逐项继续读取排序、筛选、公式数值、公式 RPC、透视、sheet-range 和 DrawingML 效果的结果 reader。确认其余现有 chart/slicer/bidi/shaping/checkbox/list-query 或 formula snapshot 已有 detached 检查；补公式数值错误空结果、空排序/筛选索引、公式 RPC 和透视空 buffer 的检查，并要求 DrawingML 像素覆盖完整独立输出区间。[公共 view 检查](../../packages/office-studio/src/platform/wasm/task-protocol.ts)只判断普通、完整、未分离的 buffer；WASM memory 身份与多视图别名仍分别检查。新增 [结果所有权草稿](../../packages/office-studio/tests/compute-output-ownership.contract.test.js)，并扩展 [sheet-range 草稿](../../packages/office-studio/tests/sheet-range-worker.contract.test.js)。这些草稿未运行。

Docs 的输入打包、缓存复制、generation 和 pinned cache 预算修正见 [文本准备边界](DOC-text-preparation-boundaries-2026-12-04.md)。`preparation` 是独立计量域，没有修改 `ComputeResult.metrics` 或 Worker ABI，不将 JS 对象开销当作已测 TypedArray 字节。

继续读取共享 `buffers.rs` 后，确认 `copy_bytes_in/copy_numbers_in/copy_indices_in` 原先只拦截当前 WASM memory 和 detached，直接调用绑定时仍可收到 SharedArrayBuffer，与 TS 普通任务协议不一致。现统一拒绝非普通 ArrayBuffer（`WASM_INPUT_SHARED`），在保留区分配和复制计数之前失败；计算层映射为 `COMPUTE_INVALID_INPUT`。这不启用共享内存计算，未来 shared/atomic 协议仍需单独实现。扩展 [真实 Worker 绑定草稿](../../crates/office-wasm-bridge/tests/worker_platform.rs)覆盖空/非空共享字节、数字和索引输入；若运行环境不提供 SharedArrayBuffer，该分支输出 `NOT COVERED`，不能计为已覆盖，统一阶段须另在 COOP/COEP 环境运行。当前尚未执行。

### 去重任务与主线程准备截止时间

`removeDuplicates` 已接统一协议 2、client/tasks/guards、compute Worker、Rust `create_remove_duplicates` 及 `TaskKind`。输入为完整独立 `Uint32Array` 字典键，绑定调用共享 `copy_indices_in`，用 `RetainedBuffer<u32>` 持有而不重复 clone；输出 owner 通过一次有效区间 copy 生成独立索引再 transfer，finally 释放 owner。输出须首行 0、严格递增且在输入范围内；空输入输出也拒绝 detached/subview。非空正常链为 1 次入站复制和 1 次出站复制，字节分别为 keys 和实际保留索引长度；空区间计 0 次复制，传输/DTO 单独统计。

当前形状上限 1,048,576 行、16,384 键列、16M 键元素。TS/Rust 预算一致：`2*inputBytes + 2*maxOutputBytes + 72*rowCount + 8MiB`；主线程另计字典 UTF-16 与条目开销估算。工作分块让出通过既有 `compute_yield`；哈希碰撞逐行完整比较，内核不复制作者单元格。真实内存峰值/碰撞压力及取消延迟仍未测量。

[deadline.ts](../../packages/office-studio/src/compute/deadline.ts)使异步分列/去重的数据准备、Worker排队/计算、解码和内容发布共享单调截止时间，Worker只取得剩余时间；默认30秒可由现有runtime选项调整。同步阶段在安全边界检查超时，不能宣称抢占式取消。超时/取消的候选不提交，新增草稿覆盖准备超时与回传超时。

原协议2测试 fixture 和 `required` API 列表已增加 `create_remove_duplicates`；缺少新API的旧WASM产物仍明确拒绝。没有生成新产物或执行编译/运行；[去重 Worker 草稿](../../packages/office-studio/tests/remove-duplicates-compute.contract.test.js)、Rust绑定 `memory.grow`/释放/copy草稿及真实工作台往返均等待统一验证。此新增任务不代表其他WASM模块已全部审阅。

### 可调整缓冲区、可恢复分配错误和写出字符串预算

续接静态审阅确认：独立 `ArrayBuffer` 的零长度构造探针只发现 detached，不能发现 resizable buffer 缩小后越界的固定长度 TypedArray；后者的 length/byteLength 也变为0。共享 Rust [typed_array_access.rs](../../crates/office-wasm-bridge/src/typed_array_access.rs)通过可捕获的 TypedArray `values` 调用校验实际视图，再分配输入保留区；这是常数次边界检查，不扫描或复制 payload。合法空视图和调整后仍有效的 length-tracking 视图继续接受。新增错误 `WASM_BUFFER_OUT_OF_BOUNDS` 映射为 `COMPUTE_INVALID_INPUT`。

Rust 三类独立输出数组改用 `#[wasm_bindgen(constructor, catch)]`，把可捕获的 JS 构造异常转为 `WASM_MEMORY_LIMIT`。失败不增加复制统计、不消耗源 owner，成功后仍只做一次有效区间复制。固定 `wasm-bindgen 0.2.130` 的 [catch说明](https://github.com/wasm-bindgen/wasm-bindgen/blob/0.2.130/guide/src/reference/attributes/on-js-imports/catch.md)和本地 `js-sys 0.3.107` 的 `new_with_length` 声明是此次绑定依据；构造前没有捕获异常的调用不能以返回 `Result` 签名推断已经可恢复。本改动不保证浏览器进程级 OOM 可恢复。

TS [task-protocol.ts](../../packages/office-studio/src/platform/wasm/task-protocol.ts)共用 `isLiveArrayBufferView/isCompleteArrayBufferView`；任务入口、transfer、公式数值、排序/筛选、分列、迷你图、切片器、复选框及 Docs bidi/shaping 结果接受都已接入。输入 copy 模式保留合法 subview；输出/transfer 仍要求完整独立 backing，合法 DataView 读边界与 TypedArray 分开处理。没有修改协议版本或宣称任意裸 buffer 可检测全部 WASM 实例身份。

写出 [snapshot-budget.ts](../../packages/office-studio/src/platform/wasm/snapshot-budget.ts)按 UTF-16 码元计算实际 UTF-8 字节数，匹配代理对及孤立代理项替换语义，计数阶段不创建完整 TextEncoder 数组。[export.worker.ts](../../packages/office-studio/src/parser/export.worker.ts)在 JSON.parse 前检查输入，几何/透视适配后再次检查，同时计入仍持有的原/新字符串上界，核对返回inputBytes。后续已改为下节受控UTF-8入口，计入独立编码数组和WASM输入同时存活的两份字节；JSON对象、源XML、OPC parts、ZIP总峰值仍未完整受控，不能称总峰值已达标或限制已全部解决。

新增/扩展未运行草稿：[真实Worker绑定](../../crates/office-wasm-bridge/tests/worker_platform.rs)包含 resizable 缩小/恢复、确定性 JS 分配异常、owner重试与复制计数；[计算所有权](../../packages/office-studio/tests/compute-output-ownership.contract.test.js)覆盖 TS失效视图与输入拒绝；[写出字符串预算](../../packages/office-studio/tests/writer-snapshot-budget.contract.test.js)覆盖Unicode和原/新快照共存。当前只做静态检查和 rustfmt，未运行任何上述草稿。bridge 新增1个Rust源文件，范围由14增至15；仍不是已审数量。

2026-12-04 本次续接的静态快照：修改/新增 TS/JS **124文件、2230相对模块引用、0失败**；Vue **9文件、614引用、0失败**（SFC、script语法和模板内存解析，不emit、不类型检查）；修改Markdown **11文件、1202相对路径/锚点、0失败**；`git -c core.safecrlf=false diff --check`通过；共享缓冲区适配与Worker草稿已rustfmt。此前98个TS/JS、2047引用及8个Vue、499引用属于上一静态快照。上述数字不代表功能验收、全库审阅或测试通过；后续在途增量继续分别登记。此次未执行测试、类型、构建、Cargo/WASM、dev、浏览器、Office往返或性能基准。

### 解析让出后预算和写出UTF-8入口

2026-12-04继续审查确认，parser在初次预算检查后会宏任务让出，此时length-tracking输入可被调用者扩容。[wasm_api.rs](../../crates/office-parser/src/wasm_api.rs)的文件读取和文档快照归一化现均在实际copy时按 `min(maxInputBytes,maxWorkingBytes)`重验，避免较大的输入预算绕过较小的工作预算。新增[两个浏览器绑定草稿](../../crates/office-parser/src/wasm_api_tests.rs)，在future首次Pending后扩大RAB，断言在进入格式解析前返回内存预算错误；尚未运行。

writer原 `String` 参数会在进入函数前由wasm-bindgen编码并分配，Rust内的检查无法覆盖该分配。固定0.2.130的[String文档](https://github.com/wasm-bindgen/wasm-bindgen/blob/0.2.130/guide/src/reference/types/string.md)及绑定生成说明已通过Context7定点核对。现以 `write_office_utf8(kind, Uint8Array, control, options)`替换旧入口；[绑定](../../crates/office-writer/src/wasm_api.rs)先校验控制与预算，再宏任务让出，通过共享 `copy_bytes_in`检查alias/shared/detached/OOB并一次复制到RetainedBuffer。UTF-8验证借用该buffer，JSON解析不再创建第二个Rust String。实际copy的上限是 `min(maxInputBytes,maxWorkingBytes/2)`，计入JS输入与WASM输入并存；不接受失效视图冒充空快照。取消仍由writer Worker terminate/recreate完成，不把async包装称为内核可抢占。

Worker在预算成功后编码一次，新增 `metrics.encoding={utf8Conversions,utf8Bytes}`，与boundary复制和transport分开。入站一次、出站一次的字节计量保持；预分配检查并未实现整条链路零拷贝。结果copy前也检查独立JS输出与Rust容量同时存活的已知峰值；失败保留owner供重试且不增加copy次数。JSON对象、格式适配、OPC/ZIP内部中间量及其他字符串绑定仍需继续逐项处理；PDF标题的后续修正见下节。

[模块接口与加载器](../../packages/office-studio/src/parser/wasm-modules.ts)、生产Worker及三份现有浏览器草稿已同步使用新入口。协议仍为2，但缺少 `write_office_utf8` 的旧产物明确拒绝，不保留旧String回退；统一验证必须重建writer。新增[5个真实绑定草稿](../../crates/office-writer/src/wasm_api_tests.rs)覆盖实际DOCX写出、UTF-8/预算失败、让出后扩容、OOB输入、结果copy预算重试及输入owner释放；已有协议/字符串预算草稿同步扩充，全部未运行。

### 主线程DOM输入宿主的同步重入

继续审阅 [dom.rs](../../crates/office-wasm-bridge/src/dom.rs)确认：`focus_and_select`此前在focus后重验context和IME，但focus同步回调可替换相同长度的value、转移焦点，或禁用/移除宿主而不更新context。本地新增focus前后value一致和实际active element检查，拒绝把旧逻辑范围钳入新内容；闭合ShadowRoot从元素所属root核对，普通document焦点仍按owner document处理。保留现有unit/generation/revision、composition和监听dispose约束，不创建UI或第二份模型。

新增[3个浏览器绑定草稿](../../crates/office-wasm-bridge/tests/browser_platform.rs)覆盖同长度替换、disabled/detached/redirected焦点及closed-shadow textarea的UTF-16选区；web-sys新增ShadowRoot相关feature。当前项目搜索未发现该Rust DOM宿主由Vue生产输入路径调用，本次是已有平台API纠错，不能当成工作台输入/IME全链路验收。scheduler的MessageChannel、timer fallback及Drop清理已继续阅读，暂无新增代码结论；浏览器取消、资源释放和公平性仍须实测。

<a id="pdf-wasm-input-budget-2026-12-04"></a>

### PDF 标题字节入口与逐页输入预算

2026-12-04继续核查既有[PDF绑定](../../crates/office-writer/src/pdf_wasm.rs)，确认原 `create_pdf_writer(control,title:String)`同样在预算检查前由glue分配；逐页append只计WASM JPEG，遗漏仍存活的JS输入。现替换为 `create_pdf_writer_utf8(control,Uint8Array)`，先验证控制、65536字节标题上限和两份输入预算，再使用共享copy入口拒绝alias/shared/detached/OOB。`RetainedBuffer::into_vec`与 `String::from_utf8`移动原分配，没有第二个Rust标题副本。

[PDF流](../../crates/office-writer/src/pdf.rs)构造时计入外部标题数组；每页将JS JPEG与WASM JPEG一起传入所有reserve/write路径，扩容期间保留旧/新容量预算。绑定在复制前检查累计输入及剩余工作预算；页失败仍消耗owner并拒绝发布部分PDF。原生调用无JS副本，继续复用同一内核。输出copy仍使用统一ExportResult，禁止转交linear memory。

[标题准备](../../packages/office-studio/src/features/import-export/pdf/pdf-title-input.ts)在主线程创建Worker前及Worker编码前校验 `2*UTF16码元+2*UTF8字节`；仅编码一次，分配异常转稳定错误。Worker和客户端接新API及独立 `encoding`计量，旧String产物明确拒绝。复制次数仍为非空标题1次、每页1次和最终输出1次，页transfer单独计量。主线程字符串/Canvas/浏览器对象与GC滞留没有形成完整峰值模型；此修正覆盖显式存活buffer，不能宣称端到端内存或性能已达标。

新增未运行草稿：Rust原生2项（标题所有权移动、多页双输入峰值及预算失败）、真实WASM绑定3项（标题UTF-8/预算、OOB、逐页复制前拒绝及owner失效）、TS标题2项和客户端2项；已有复制计量及旧模块拒绝草稿同步调整。仅rustfmt和静态检查，全部未验收；统一阶段需要重新生成writer产物。

<a id="range-pivot-wasm-preflight-2026-12-04"></a>

### 范围游标失败重试与透视输入预检

继续审阅现有计算绑定，确认[范围游标](../../crates/office-compute/src/sheet_range_wasm.rs)原先先调用推进offset的 `next_batch`，随后才检查输出预算并复制；输出失败会跳过未发布单元格。现将同一[内核](../../crates/office-compute/src/sheet_range.rs)拆为只读prepare和成功consume：输出预算在生成前检查，可捕获的JS分配失败也不推进、不计copy，重试可取原批或更小批。Rust批结果改为fallible reserve；入口先校验轴形状、checked字节计数及JS/WASM输入与单批输出各两份的预算；原生调用还按实际轴capacity检查。不改Worker的7索引记录/顺序/负向填充语义。

[透视绑定](../../crates/office-compute/src/pivot_wasm.rs)原来按params估算预算后先copy、再由构造器检查真实长度。现真实values/states/labels形状和selection行数先检查；batch限制512 jobs、CSR外形及checked累计字节，复制前计入六组JS/WASM查询输入、既有table估算、scratch与双份输出。非法selection保留原表及原选中行；失败不把无效输入计为已复制。批次CSR内容、数值合法性仍由既有Rust内核负责，保留同一权威聚合实现。

新增范围原生2项及WASM3项草稿，覆盖prepare重试、容量/溢出、预算前失败、JS分配异常注入和位置不丢失；新增[透视绑定3项草稿](../../crates/office-compute/src/pivot_wasm_tests.rs)，覆盖伪造尺寸、非法selection/query保留原状态、双输入/输出预算及重试。全部未运行。固定wasm-bindgen0.2.130本地 `closure.rs`确认同步借用closure API；注入只在测试同步回调内替换构造器并finally恢复。未验证生成glue或真实浏览器异常路径。

此批不增加公共命令或WASM API名称；compute产物仍须在统一阶段重建。调用者长期保留多份独立批结果、透视索引/JS对象实际峰值与query取消延迟仍需审查和实测；没有据此声称全部WASM已审或性能达标。compute新增该测试文件后范围63个Rust文件，其他范围计数不变，范围数不等于已审数。

<a id="data-tools-wasm-owner-2026-12-04"></a>

### 文本记录、迷你图和去重的分配与输出契约

本轮批量阅读textToColumns、removeDuplicates、sparkline、checkbox、validationListQuery、slicer、chart和formulaNumeric的现有绑定路径；不将这8个绑定文件等同于对应全部算法或全WASM已审。复选框/列表/切片器/图表/公式绑定已有形状预检、共享输入copy及输出预算，此轮未对它们新增运行结论。分列记录模式的Rust/TS尺寸、输出行sentinel、取消和同一Worker生产链见[导入专题](SHEET-text-import-2026-12-04.md)。

[sparkline.rs](../../crates/office-compute/src/sparkline.rs) 原分段采样通过push和替换bucket数组触发隐式分配，且原生take_result之后还能再次取得空结果。本批在已校验预算后，按全任务输出上限和单序列scratch上限预先try_reserve_exact；输出values/x/indices/flags/offsets/summaries及selected/buckets都走可返回错误的预留，后续复用capacity。加入Failed/Consumed状态，坏样本不发布有效前缀，结果移动后拒绝重复消费/继续。算法的采样、隐藏值、空值、日期轴、极值标记和Pie数据语义保持原链，新增2个原生草稿检查完整/降采样/空序列组合、预算内不扩容、失败及一次消费。

[sparkline_wasm.rs](../../crates/office-compute/src/sparkline_wasm.rs) 的五个copy出口统一检查五个结果buffer的checked累计字节；[remove_duplicates_wasm.rs](../../crates/office-compute/src/remove_duplicates_wasm.rs) 同样在分配前复验实际索引输出。两者原入口已有理论输出预算，本批补齐出口防线；失败不计复制、不消耗结果，允许重试。迷你图step遇错误即释放inner，提前finish仍只拒绝未完成结果。新增2个真实WASM草稿覆盖组合输出预算、失败重试、memory.grow和独立返回；已有所有权草稿保留。

这些修正使用现有office-wasm-bridge的serde控制转换、RetainedBuffer输入、js-sys受控TypedArray复制、Worker宏任务让出及wasm-bindgen-test，不新增依赖或替代引擎。正常非空迷你图仍为4次入站/5次出站复制，去重为1次入站/1次出站复制；独立transfer及DTO分别计量。没有传出整个linear memory，也没有把预留容量变更称为端到端零拷贝或已实测优化。

Rust文件已rustfmt，测试草稿全部未运行，compute产物统一阶段重建。allocator实际峰值、失败注入、长样本取消延迟、多个owner共存/调用者长期保留结果、全部图表/公式内核审阅及同数据集性能对照仍待完成。

2026-12-04此次续接静态快照（基线 `3ab0de1`，涵盖续接中已由外部提交到 `d63dfbf` 的改动及当前工作区）：TS/JS **148文件、2374相对模块引用、0失败**；Markdown **13文件、1380相对路径/锚点、0失败**。`git diff --check`及新增源文件空白检查通过，修改Rust已rustfmt。Vue本批无新增控件改动，沿用此前9文件/614引用的历史静态记录，不把它当成最新全UI验收。全部测试草稿未运行，未执行类型、前端构建、Cargo/WASM检查、dev、浏览器、Office往返或性能基准。

<a id="xml-parser-wasm-budget-2026-12-04"></a>

### XML解析的结构、展开预算及owner释放

[XML数据导入](SHEET-text-import-2026-12-04.md#xml-data-import-2026-12-04)复用现有parse协议2：File ArrayBuffer向owner专属Worker转移一次；绑定经真实宏任务让出后copy_bytes_in，非空字节JS→WASM复制一次，发布serde控制DTO。输出没有独立二进制buffer复制，Worker以一次structuredResultMessages返回模型；这不等于输出零复制或已测得结构化结果字节。UI文件解码、文本→File编码及模型候选仍有额外内存与复制，尚无实测指标。

[xml_data.rs](../../crates/office-parser/src/xml_data.rs)在解码前、树构建前、记录展开和CellPayload物化前分别检查预算；输入16MiB，深度128，节点262144，矩形最多250000格并按控制DTO的maxWorkingBytes/maxOutputBytes进一步收缩。结构估算和每格保守开销是拒绝阈值，不是allocator实际总峰值。独立Worker取消/超时/owner过期时terminate；Rust同步循环未被宣称为可逐步取消。成功、解析失败、权限撤回和参数变更均finally释放独立parser，不影响主应用文件导入。

[WASM草稿](../../crates/office-parser/src/wasm_api_tests.rs)新增输出预算失败后再解析成功、复制计数；原有resizable输入草稿适配内部解析函数参数。六个native草稿包含UTF-16、非法XML/实体、嵌套展开、预算与真实XLSX值往返。均未运行，旧WASM产物未重建，完整parser/writer/compute内核及性能验收继续未完成。
