# Docs 文本计算边界核查（2026-12-04，未验收）

本页承接用户“已有实现与缺失功能均按 ONLYOFFICE 核查、WASM 相关代码也需查看”的要求。此次实际读取 Docs 布局准备、分页 Worker、双向/字体塑形任务的调用方与 TypedArray 归属；不表示完整 Rust/WASM 核查已经完成。

## 已核实生产链路

`DocumentCanvasViewport → DocumentTextPreparation.layoutModel → DocumentPaginationClient → document-pagination.worker` 复用同一 TypeScript 分页 generator。分页 Worker 请求真实 measure、font、bidi、shape、math、nativeShape，不发布发现阶段临时估计结果。`DocumentTextPreparation` 将 bidi 和 shaping 发给现有 `OfficeComputeClient` / Rust/WASM；数学准备保持现有 MathJax 适配；无字体/缺字的 browser nativeShape 为既有浏览器完整方向片段度量回退。没有用新引擎替代同一权威模型。

已读文件：[document-text-preparation.ts](../../packages/office-studio/src/features/document/layout/document-text-preparation.ts)、[document-pagination.worker.ts](../../packages/office-studio/src/features/document/layout/document-pagination.worker.ts)、[document-shaped-text.ts](../../packages/office-studio/src/features/document/layout/document-shaped-text.ts)、[document-native-shaping.ts](../../packages/office-studio/src/features/document/layout/document-native-shaping.ts)、[document-text-layout.ts](../../packages/office-studio/src/features/document/layout/document-text-layout.ts)、[document-text-compute.contract.test.js](../../packages/office-studio/tests/document-text-compute.contract.test.js)。其中前三个适配的核心复制路径已逐句核对，完整 shaping、bidi、数学内核和所有分页分支尚不在本页完成断言中。

ONLYOFFICE 对照继续使用固定 `web-apps` 10.0 controller 与封装仓库 9.4.0 build 129 Word SDK。字号/词内范围实际函数证据见 [DOC-02](DOC-02-paragraph-formatting.md#doc-02-onlyoffice-font-step-and-case-2026-12-04)；同次 Word SDK 定点读到非断行空格/连字符插入和相关字符类，用于下一项换行行为对照。此次准备边界修正遵循本项目 WASM 所有权/预算契约，不声称 ONLYOFFICE 使用同一 Worker ABI。

## 确认差异与纠错

| 原实现差异 | 已落盘修正 | 计量边界 |
| --- | --- | --- |
| bidi 每段 `utf16` 临时分配再 `text.set`，随后再转移批缓冲 | 直接将各源字符串的 UTF-16 单元写入唯一批缓冲，paragraph/direction 数组一次填充 | `preparation.inputCopies/inputBytes` 统计三份 TypedArray 的物化；字符串编码属于复制，不称零拷贝 |
| 大段/批次直到 WASM 返回且 `.slice` 之后才发现 pinned cache 超预算 | 在打包/提交前计算本批所需缓存字节并调用既有 reserve；返回后也先 reserve 再复制 | 旧缓存淘汰规则和正在使用的 key 保护不变；预算为正整数，非法预算直接拒绝 |
| 主线程 bidi 结果 slices、shaping 文本/segment/font clone 不出现在已有回调 | `DocumentTextPreparationResult` 在原 ComputeResult 旁携带独立 `preparation` 对象 | input 为打包 TypedArray；output 为两份 bidi cache slices。shaping outline 继续引用已转移结果数组，typed output copy 为 0；JS 对象/字符串内存不计入该字节指标 |
| 度量回调使 owner clear 后仍可能报告旧进度；已捕获 shape measurer 可在 dispose 后登记 pending | 回调后立即重新检查 generation/current；shape 与 bidi 同样拒绝已释放 owner | 沿用 `DOC_TEXT_STALE` / `DOC_TEXT_DISPOSED`，不引入协议版本或错误枚举改动 |

`ComputeResult.metrics` 仍仅描述 compute client 准备、Worker transferable 和 JS/Rust 拷贝。新增 `preparation` 不能与其混算同一复制，也不包含底层整个 WASM linear memory：文本/字体新物化数组转移，注册字体原 bytes 保留，bidi 返回结果转为独立缓存 slices。shaping 已有 outline 直接持有转移后的 commands/coordinates，生命周期由准备缓存决定，未修改 Rust lease。

## 草稿和剩余项

新增 [document-text-preparation.contract.test.js](../../packages/office-studio/tests/document-text-preparation.contract.test.js) 五个草稿：UTF-16 astral/direction 打包与真实 transferable、host/compute 复制计量隔离和缓存独立性、超预算在任务提交前拒绝、回调清理 owner 的 stale 拒绝、captured measurer dispose、shaping 上下文偏移及注册字体所有权。测试中的 fake client 只验证 packet/归属，不声称模拟 Rust UAX9 或字体算法。

本阶段测试、类型检查、构建、Rust/WASM、浏览器与性能均未运行；此修改没有可复现前后基准，不能称性能已优化或达标。尚需统一测试大段/多段 pinned cache、任务取消/重入、字体输出缓存预算、真实 WASM memory.grow、复制/内存峰值和分页回退。NBSP/非断行连字符与软连字符条件显示修正见 [独立证据](DOC-nonbreaking-text-2026-12-04.md)，均不因本页边界检查自动获得验收。

本文件及准备模块已纳入同批静态检查：7 个 TS/JS 文件语法、34 个相对引用、Canvas script、解码浏览器 fixture、首版 15 个证据链接无失败；Docs 范围 `git diff --check` 通过。软连字符随后也已补条件显示实现，状态与后续静态记录见上述独立证据，仍未验收。
