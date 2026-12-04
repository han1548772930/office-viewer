# WASM 平台、依赖、调度与性能证据

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [COMMON-11 compute benchmark evidence](#common-11-compute-benchmark)
- [COMMON-11 宏任务调度与同数据计算基准](#common-11-scheduler-benchmark-2026-12-01)
- [COMMON-11：WASM 打包与 Vite 重复导入修复](#common-11-wasm-build-and-vite-import-2026-11-29)
- [COMMON-11 / SHEET-29 / DOC-22 WASM 依赖与编译适配](#common-11-wasm-dependency-compatibility)
- [2026-12-02：wasm32 编译阻塞修复](#wasm-build-repair-2026-12-02)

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

本轮初始静态范围计数（包含 crate 内测试，排除 target）：`office-parser` 153 个 Rust 文件，`office-writer` 166 个，`office-compute` 60 个，`office-wasm-bridge` 14 个，`office-io-common` 94 个。续接新增 `workbook_reader.rs` 和段落间距来源/草稿两文件，parser 范围为 156 个；去重 kernel/binding 两文件使 compute 范围为 62 个。这些是待审范围，不能作为已审或完成数量。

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

写出 [snapshot-budget.ts](../../packages/office-studio/src/platform/wasm/snapshot-budget.ts)按 UTF-16 码元计算实际 UTF-8 字节数，匹配代理对及孤立代理项替换语义，不创建完整 TextEncoder 中间数组。[export.worker.ts](../../packages/office-studio/src/parser/export.worker.ts)在 JSON.parse 前检查输入，几何/透视适配后再次检查，同时计入仍持有的原/新字符串上界，核对返回 inputBytes。**这仅补已知字符串/入站字节预算**；JSON 对象、源 XML、OPC parts、ZIP和直接调用 String WASM API 的分配前预算仍未完整受控，不能称总峰值已达标或限制已全部解决。

新增/扩展未运行草稿：[真实Worker绑定](../../crates/office-wasm-bridge/tests/worker_platform.rs)包含 resizable 缩小/恢复、确定性 JS 分配异常、owner重试与复制计数；[计算所有权](../../packages/office-studio/tests/compute-output-ownership.contract.test.js)覆盖 TS失效视图与输入拒绝；[写出字符串预算](../../packages/office-studio/tests/writer-snapshot-budget.contract.test.js)覆盖Unicode和原/新快照共存。当前只做静态检查和 rustfmt，未运行任何上述草稿。bridge 新增1个Rust源文件，范围由14增至15；仍不是已审数量。

2026-12-04 本次续接的静态快照：修改/新增 TS/JS **124文件、2230相对模块引用、0失败**；Vue **9文件、614引用、0失败**（SFC、script语法和模板内存解析，不emit、不类型检查）；修改Markdown **11文件、1202相对路径/锚点、0失败**；`git -c core.safecrlf=false diff --check`通过；共享缓冲区适配与Worker草稿已rustfmt。此前98个TS/JS、2047引用及8个Vue、499引用属于上一静态快照。上述数字不代表功能验收、全库审阅或测试通过；后续在途增量继续分别登记。此次未执行测试、类型、构建、Cargo/WASM、dev、浏览器、Office往返或性能基准。
