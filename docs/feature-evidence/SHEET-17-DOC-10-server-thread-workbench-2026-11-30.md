# 共享评论线程与选区定位

2026-11-30，已接入协作面板，未验收。

固定 Univer v1.6.0 基线 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。核对 `packages/thread-comment/src/commands/commands/comment.command.ts`、`packages/thread-comment-ui/src/views/ThreadCommentTree.tsx` 和 `ThreadCommentPanel.tsx` 的线程根、回复、编辑、删除、解决过滤、角色和错误语义。

- 协作抽屉按根和回复身份展示同一 SQLite 线程，接入新增、回复、编辑、删除、解决、重新打开。写入前同步文档，使用已确认版本、原评论时间戳和实际用户授权。创作草稿复用提交 ID，服务对身份、正文与锚点一致的重试返回原记录。删除根时仍能查看剩余回复。 [Ant 评论面板](../../packages/office-studio/src/features/collaboration/views/OfficeServerThreads.vue) · [服务持久化](../../services/office-server/src/store_resources.rs)
- 已有单元格作者与 Docs 正文单一运行使用确切作者路径。Docs 字符范围按 UTF-16 校验标量边界。定位沿原 Sheets 选区和 Docs 输入选择命令，服务端复用已确认 changeset 移动或标记失效的锚点。 [线程与选区映射](../../packages/office-studio/src/features/collaboration/office-server-threads.ts)

新增客户端 3 个契约草稿和服务 1 个契约草稿。空白格、跨运行或 story 的范围、Canvas 内联挂签、富文本和提及、复杂轴操作的锚点重基、独立浏览器和网络验收仍待继续。常规 Ribbon 根增量 0。 [客户端草稿](../../packages/office-studio/tests/office-server-threads.contract.test.mjs) · [服务草稿](../../services/office-server/src/store_tests.rs)
