# Rust 1.100 自定义分配器与保留缓冲

日期：2026-12-03。对应 COMMON-11、Sheets / Docs 的 Worker 计算和 Office IO。
本项实现和单项回归不代表 65 个功能组整组验收。

## 工具链与稳定 API

实际工具链为 `rustc 1.100.1 (20ddd0171 2026-11-25)`，完整 commit 为
`20ddd01716a87c0fcf06ae4752d85a4abc15bcdf`，host 为 `x86_64-pc-windows-msvc`。
项目新增 `rust-toolchain.toml` 固定 1.100.1，四个 WASM crate 声明 MSRV 1.100。
已有 Netlify 构建同样安装 1.100.1。

用户依据为 [Rust PR 156882](https://github.com/rust-lang/rust/pull/156882)。
官方来源核对使用本机工具链随附文档：
`share/doc/rust/html/src/core/alloc/mod.rs.html` 的 `Allocator` 及方法均标注
`stable(feature = "allocator_api", since = "1.100.0")`；
`src/alloc/alloc.rs.html` 的 `Global` 也标注同样稳定版本。
`src/alloc/vec/mod.rs.html` 的 `try_with_capacity_in` 等扩展仍标注
`unstable(feature = "allocator_ext", issue = "163177")`。
本实现直接使用稳定的 `Allocator`，没有启用 nightly 或 feature gate。
Context7 在精确补丁文档请求中仅返回最近索引 1.100.0，源码索引未完成，
不将其作为精确 1.100.1 API 证明。

## 实际调用与所有权

`office-wasm-bridge/src/buffer_allocator.rs` 的 `WorkerBufferAllocator` 实现
`allocate/deallocate/grow/grow_zeroed/shrink`，使用固定 16 个槽的线程内复用池。
缓存只复用相同 size/alignment，默认 resident 上限 768 MiB、缓存上限 32 MiB、
单块缓存上限 16 MiB。分配前按容量检查单缓冲预算和池总容量，必要时先释放无主缓存。
普通新增分配及重分配使用 `Global`；复用命中直接保留原 allocation。

`RetainedBuffer` 把该 allocator 的实际 allocation 持有到输入 owner 释放。
`copy_bytes_in/copy_numbers_in/copy_indices_in` 统一写入该存储；解析/快照归一化、
PDF 输入、聚合、排序筛选、公式数值、图表统计、透视、切片器、迷你图、验证列表、
复选框、范围游标、bidi/shaping 和 DrawingML 输入均沿用原数据/命令链路。
领域构造器同时接受已有 native Vec 和同一 RetainedBuffer，不新增求值器。

JS → WASM 仍是每个非空 TypedArray 一次入站复制；复用池不会减少这一必需复制。
入站容量先以 `MaybeUninit` 持有，由 js-sys 0.3.107 的实际 `copy_to_uninit`
一次完整初始化后才暴露 Rust 数值 slice，去除原先先清零再全量覆盖的重复写入。
API 依据是固定 Cargo 包 `js-sys-0.3.107/src/lib.rs` 的方法签名和长度断言；
该路径无 await，先拒绝 detached 和同实例 linear-memory alias，分配后再执行同步复制。
原输出临时 view → 独立 TypedArray → transferable 保留，整个 linear memory 不转移。
字体库需要普通 Vec 时按同一 Global allocation 的指针、长度和容量移交 ownership，
不复制；移交后该字体存储不再计入 managed pool，后续释放/增长归 Global。
已有普通 Vec 输入/输出同样保留其原 allocation，不能将这些 bytes 计作池内保留内存。

ByteLeaseBuffer 构造输入实际持有 RetainedBuffer；原 generation、memory epoch、
活跃 lease 的 dispose/copy/metadata 拒绝保留。任意 memory.grow 后旧 view 仍须拒绝并重建。
原 Rust `ByteLeaseBuffer::into_vec(self)` 在活跃 lease 拒绝后仍会 Drop 已消费的 owner；
改为 `take_vec(&mut self)`，拒绝保留 owner，成功时递增 generation 并无复制移交 allocation。
该方法没有生产调用方或 JS 导出；实际浏览器合同覆盖拒绝后 live bytes 保留、
结束 lease 后指针不变的成功移交及消费后禁止再次发放 lease。
池 trim 和调低缓存只释放无主槽；live 容量高于新 resident 上限时拒绝配置。
取消、错误和结果消费经 Rust Drop 归还输入；缓存保留有界，显式 trim 释放缓存。

## 计量边界

新增 `wasm_buffer_pool_metadata/wasm_trim_buffer_pool/wasm_configure_buffer_pool`。
容量、live/cache allocation 数、Global 新分配/释放、复用命中、失败和 ownership 移交
均有真实计数。`reallocation_peak_upper_bound_bytes` 是上界；不能据此声称实测峰值。
`peak_resident_bytes` 只计本层请求的容量，不包括其他 Rust allocation、malloc 元数据、
JS/Worker/GPU heap 或整个 WASM 页数。WASM memory 无法缩小页数，trim 不声称归还浏览器页。

## 验证与基准状态

- 新 native `tests/buffer_allocator.rs` 9 条合同：layout/零化/复用、live 别名、预算拒绝、
  cache 与槽界限、trim、零长/溢出、ownership 移交、growth/shrink/对齐/失败保留。
  已实际 9/9，exit 0：`root-allocator-native-first.log`。
- 新 `tests/browser_buffer_allocator.rs` 7 条 wasm-bindgen 浏览器合同：真实 TypedArray
  offset/复制、managed lease、memory.grow(1)、早期拒绝、异步拒绝释放和配置 DTO。
  增补全字节复用输入、数值 bit pattern 与 lease 拒绝/成功 ownership 移交。
  已实际 7/7；连同原 Window/Worker/调度 16 条共 23/23，exit 0：
  `root-allocator-bridge-browser-second.log`。首轮绑定编译发现两个旧 Vec 对比类型接线，
  改为完整 slice 对比后重跑；没有削弱完整内容断言。
- Compute native 全量实际 125/125，exit 0：`root-allocator-compute-native-second.log`。
  首轮编译发现公式排序工作区 owner swap 与两处泛型 collect 需明确类型；
  output 与 input 保持同一 RetainedBuffer owner 类型，结果最终以无复制 Global 移交。
  新 `tests/retained_inputs.rs` 四项真实 managed owner 跨排序/公式/筛选/取消/失败的
  native 集成合同当前待运行，Compute 浏览器绑定及四份生产重建仍待刷新。
- 冻结原生产 Compute / Bridge WASM 12 个文件及 SHA256，保存于
  `test-results/unified-validation-2026-12-03/allocator-before/manifest.json`，避免丢失真实基线。
- `scripts/benchmarks/allocator-benchmark.mjs` 使用同一输入的原生成 WASM 与新生成 WASM，
  100001 / 1000000 行、双键排序和筛选、冷 Worker 与交替顺序的五轮复用 Worker。
  记录实际初始化/传输/retain/任务时间、linear-memory 页数、managed live/cache、
  JS heap 采样、主线程长任务、设备与浏览器；逐元素比较完整输出，并验证边界复制与释放。
  当前未运行，没有性能改善或达标结论。

前端 PivotChart 大样本创建仍未通过原 15 秒要求，格式刷两侧 100001 格正式性能仍未验收。
不能用 allocator 单项结果替代这些端到端要求。
