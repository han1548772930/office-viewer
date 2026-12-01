# 图表运行时、透视绑定与批量路径验证

状态：以下真实测试通过；完整功能组及全部 Office 互操作、主题/输入法矩阵和大样本性能仍未验收。

来源沿用 [图表对象菜单](SHEET-22-chart-editing.md#sheet-22-chart-object-context-actions)、[元素编辑](SHEET-22-chart-editing.md#sheet-22-chart-element-direct-editing)
和 [透视图字段](SHEET-24-pivot-charts.md#sheet-24-pivot-chart-engine) 的固定 Univer v1.6.0 证据。
固定提交为 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`，并核对了
`E:/rust_test/univer/packages/sheets-drawing-ui/src/controllers/sheet-drawing-update.controller.ts`。
本地 Canvas/ECharts 路径按项目架构独立实现，没有引入上游商业运行时。

## 修复及真实效果

- 图表普通点击、轻微抖动及移回原位不再提交位置/尺寸历史，避免刚打开的对象菜单因一次无变化更新而失效。菜单 Escape 恢复实际图表焦点，F2 可以继续打开真实编辑面板。
- 热力图共享几何为单元格及标签携带真实系列/数据点身份，使图案路径仍可命中对应作者字段。
- `echarts-polygon-batch.ts` 将连续且具有相同颜色、裁剪和作者身份的多边形合并为原生向量路径，每段最多 32,768 个。不会跨文本、颜色、裁剪或数据点边界合并，不把图表转成不可编辑图片。
- 520×360 的六格图案热力图原来展开为 108,085 个顶层图形。CDP 暂停定位到 ECharts 的 `mappingByIndex` 匹配循环；批量路径后实际绘制、悬停、DPR 切换及释放场景通过。
- 桑基图内容组保持父组身份，移除图形时清除叶节点并复用空组，直到作者帧替换或画布释放。这样避免 ECharts 扁平模型残留子节点、重复删除及重新出现的子节点先于父组更新。连续拖动、取消、悬停、缓存和销毁均有真实浏览器回归。
- 透视报告发布保留 live report 身份，同时删除候选中已移除的可选字段。展开、层级切换和重置会真正清除旧折叠状态。
- 源行维度删除后，同一列值布局中的显式数值索引、系列样式、系列分类引用、映射及统计辅助字段跟随原字段移动；撤销、重做和重开保留其绑定。显式依赖已删除辅助字段的结构编辑仍拒绝，避免静默改绑。
- 日期筛选把缺省整日标记归一为 `false`，同语义条件不制造历史。普通无变化工作簿更新在派生准备前退出，显式重算仍调度真实计算。

## 已运行证据

| 范围 | 实际结果 | 原始报告 |
| --- | --- | --- |
| 图表组件浏览器 | 22 文件、125/125；按每个文件最新完整结果汇总 | `test-results/chart-validation-index.json`，各文件对应报告保留 |
| 批量路径顶点、顺序及边界 | 2/2，含 108,000 个多边形的完整顶点保留及作者身份边界 | `test-results/unified-polygon-identity-current.json` |
| 桑基图与弦图 | 10/10 | `test-results/unified-chart-sankey-group-final.json` |
| 热力图、箱线图、线/面积和 renderer | 24/24，含真实几何、像素、命中和释放 | `test-results/unified-chart-group-guides-final.json` |
| 透视层级和 Values 布局 | 167/167 | `test-results/unified-pivot-axis-values-fixed.json` |
| 透视源结构、明细及公共生命周期 | 99/99 | `test-results/unified-pivot-lifecycle-native-final.json` |
| 源绑定迁移、公式和公共 API | 58/58，公式使用生产 Worker 与真实 Rust/WASM | `test-results/unified-pivot-noop-formula-final.json` |

报告存在重叠，不能累加成覆盖率。图表目录中的早期失败保留为诊断记录，以索引列出的后续完整文件结果替代。

## 同数据路径基准

执行热力图浏览器文件中的 `batched pattern paths preserve pixels and mark hits`，在同一次浏览器会话内比较完全相同的六格源数据、图案、180×120 Canvas 与 DPR 1。
关闭标题和图例，保证小画布中测试点实际可见；其余四项热力图场景单独覆盖可见图例和悬停。

环境：Windows、AMD Ryzen 7 9800X3D、8 核/16 线程、约 32 GiB 内存，Edge/Chromium 158，ECharts Canvas2D。

| 路径 | 原生图形节点 | 本次同步 render |
| --- | --- | --- |
| 独立多边形参考 | 8,493 | 127.2 ms |
| 批量原生向量路径 | 61 | 15.4 ms |

命中身份相同；通道误差大于 2 的比例约 0.8044%，平均绝对通道误差约 0.455，差异来自路径抗锯齿合并。
浏览器堆采样为 159,378,745 → 210,247,999 字节，包含同时保留的两个表面、参考展开选项和临时读取数组，不能解释为单一路径常驻内存。
此测试没有 Worker/WASM 传输，字节数均为 0；长任务观察数组为空，但单次同步求值和观察器投递限制不能证明没有长任务。

这是一次受并行回归负载影响的局部采样，没有 P50/P95、完整滚动帧或大文件首屏数据，不能证明全工作台性能达标。
原始数据见 [chart-polygon-batch-2026-12-01.json](benchmarks/chart-polygon-batch-2026-12-01.json)。
