# COMMON-11 宏任务调度与同数据计算基准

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
