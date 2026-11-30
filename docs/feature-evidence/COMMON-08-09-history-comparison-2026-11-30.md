# COMMON-08 / COMMON-09 历史预览、语义对比与恢复

固定参考为 Univer v1.6.0 的 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。协议源码的 `packages/protocol/src/ts/universer/v1/history.ts` 定义版本列表、操作者和记录范围。v1.6.0 发布类型中的 `edit-history-ui/lib/types/services/history-ui.service.d.ts` 定义打开、选择版本和关闭会话，`edit-history/lib/types/facade/f-univer.d.ts` 和 `comparison/types.d.ts` 定义预计算、筛选、搜索、分页以及两侧独立定位。Sheets 和 Docs 分别核对 `sheets-history/lib/types/services/sheets-unit-comparison.adapter.d.ts` 和 `docs-history/lib/types/utils/doc-history-location.d.ts`。商业内部算法与在线交互细节继续核实。

- 协作面板和只读 Canvas 预览使用同一确认快照与历史作业。版本列表按日期分组并展示持久操作者。版本差异支持按工作表和分类筛选、搜索路径及前后值、分页和逐条定位。每个工作表使用版本中对应的名称和坐标，具有绘图位置的对象复用画布几何，删除或新增项只定位实际存在的一侧。Docs 文本差异保持 UTF-16 字符边界，单个文字运行内可高亮多处变化，非文本块保留滚动锚点。[比较查询](../../packages/office-studio/src/features/history/office-history-query.ts) · [文段比较](../../packages/office-studio/src/features/history/office-history-text.ts) · [预览](../../packages/office-studio/src/features/history/views/OfficeHistoryViewer.vue)
- Rust 后端按已保存的行列身份对齐受插删或移动影响的稀疏单元格。变更的单元格保留前后地址，缺少可用的结构身份时按坐标比较并报告降级。排除编辑视图、显示文本及未修改公式的计算缓存。输出序列化每 64 KiB 以及差异遍历每 512 节点检查取消和预算。[比较器](../../services/office-server/src/history_comparison.rs) · [行列身份](../../services/office-server/src/sheet_axis_identity.rs)
- 作业检查点持续检查身份有效性、取消和执行代次。文档确认版本或权限代数变化时重新核对作者模型与授权规则，最终发布和下载仍独立鉴权。真实耗时和内存待基准测量。[作业存储](../../services/office-server/src/store_jobs.rs)
- 可以从预览请求恢复确认版本。面板绑定实际文档、连接和会话。服务检查读取历史内容的权限、规则变更所需的管理权限及已有内容控件锁。恢复继续提交为新的确认版本并广播，同一连接重试复用确认丢失前的请求身份。关闭预览只取消该预览创建的后台作业，已存在的持久作业继续保留。[会话](../../packages/office-studio/src/features/history/office-history-session.ts) · [服务端恢复](../../services/office-server/src/store_content.rs)

本批没有新增 Ribbon 根。新增 Rust 比较器、服务权限、TypeScript 契约和双浏览器连接的恢复草稿。该批仍需验证实际 Canvas 交互、Office 样本、权限组合和大文件耗时。已确认版本的查询已公开，通用快照和 changeset 输入的 Univer Facade、完整区域与作者分类和 Docs 跨段对齐仍待实现。

[比较器草稿](../../services/office-server/src/history_comparison/tests.rs) · [TypeScript 契约](../../packages/office-studio/tests/office-history-comparison.contract.test.mjs) · [多人浏览器草稿](../../tests/browser/office-collaboration.spec.ts)
