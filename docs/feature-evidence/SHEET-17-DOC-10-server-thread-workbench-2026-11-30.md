# 共享评论线程与选区定位

2026-11-30，已接入协作面板，未验收。

固定 Univer v1.6.0 基线 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。核对 `packages/thread-comment/src/commands/commands/comment.command.ts`、`packages/thread-comment-ui/src/views/ThreadCommentTree.tsx` 和 `ThreadCommentPanel.tsx` 的线程根、回复、编辑、删除、解决过滤、角色和错误语义。

- 协作抽屉按根和回复身份展示同一 SQLite 线程，接入新增、回复、编辑、删除、解决、重新打开。写入前同步文档，使用已确认版本、原评论时间戳和实际用户授权。创作草稿复用提交 ID，服务对身份、正文与锚点一致的重试返回原记录。删除根时仍能查看剩余回复。 [Ant 评论面板](../../packages/office-studio/src/features/collaboration/views/OfficeServerThreads.vue) · [服务持久化](../../services/office-server/src/store_resources.rs)
- 已有单元格作者与 Docs 正文单一运行使用确切作者路径。Docs 字符范围按 UTF-16 校验标量边界。定位沿原 Sheets 选区和 Docs 输入选择命令，服务端复用已确认 changeset 移动或标记失效的锚点。 [线程与选区映射](../../packages/office-studio/src/features/collaboration/office-server-threads.ts)

新评论可以锚定空白格，清除单元格内容后保留定位。Docs 按有效文本段的 UTF-16 范围跨运行、跨段选取，支持带独立块树的页眉页脚、脚注和尾注等内容区。服务在确认事务内移动段落路径，重映射文字范围并校验全部实际作者权限。早期保存的单运行路径仍可通过原客户端定位。 [客户端锚点](../../packages/office-studio/src/features/collaboration/office-server-threads.ts) · [服务端锚点](../../services/office-server/src/comment_anchors.rs)

旧页眉页脚输入使用存储文本偏移，并在带页码等域对象的输入缓冲中还原。区分按实体 ID 授权的节、脚注和尾注。工作表的行列插入、删除、移动及复制复用现有轴变换，使用紧凑来源区间记录空白位置。提交后服务按原行列身份更新评论坐标，删除后撤销可以恢复定位。 [轴结构](../../packages/office-studio/src/features/sheet-workbench/sheet-axis-identities.ts) · [服务端坐标身份](../../services/office-server/src/sheet_axis_identity.rs)

更新空白格和跨运行为例，并增加跨段、带域页眉、结构命令及服务锚点草稿。独立 Canvas 挂签、富文本和提及、局部剪切排序与复杂文档分合段继续实现。运行测试留待统一验证。常规 Ribbon 根增量为 0。 [客户端草稿](../../packages/office-studio/tests/office-server-threads.contract.test.mjs) · [双用户浏览器草稿](../../tests/browser/office-collaboration.spec.ts)
