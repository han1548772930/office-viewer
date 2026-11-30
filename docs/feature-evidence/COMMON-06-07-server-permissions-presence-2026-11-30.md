# 共享权限与远端选区

2026-11-30，开发中，未验收。

固定 Univer v1.6.0 提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。权限行为对照 `packages/ui/src/views/object-permission/ObjectPermissionButton.tsx` 的目标存在与可见性检查、`ObjectPermissionMembers.tsx` 的搜索与保留既有成员，以及 `packages/protocol/src/ts/universer/v1/authz.ts` 的协作者身份和规则管理。协作光标对照缓存 `.research.local/univer-1.6.0/packages/collaboration-client-ui/lib/types` 的 `models/cursor.d.ts`、`controllers/collab-cursor/{sheet,doc}-collab-cursor-entity.d.ts` 和 `views/components/CollabStatus.d.ts`，核实单位归属、工作表范围、文档文字范围、成员名/颜色和离开后的移除。闭源重基细节仍待核实。

- 共享权限面板可筛选及新增、编辑或删除真实规则。权限表单支持文档、工作表、单元格范围、对象和模型路径。应用使用打开时的 unit 和策略 generation。服务在 SQLite 提交 ACL 和审计记录，并直接返回该提交后的权限能力，随后通知其他连接。生成的策略直接更新同步会话、写入和输出权限守卫。 [Ant 权限表单](../../packages/office-studio/src/features/collaboration/views/OfficeServerPermissions.vue) · [同步插件](../../packages/office-studio/src/features/collaboration/office-server-plugin.ts) · [SQLite 策略](../../services/office-server/src/store_content.rs)
- 活动工作台的远端成员记录由已认证身份、独立临时客户端 ID 和 30 秒租期组成。Sheets 使用活动范围，Docs 发送正文或辅助内容区的逻辑文字坐标。客户端合并拖选更新、心跳续期，断开时在已发更新之后发送离开。服务时间用于本地过期计算，事件触发重新获取实际成员表。 [在线会话](../../packages/office-studio/src/features/collaboration/office-presence-session.ts) · [服务存储](../../services/office-server/src/store.rs)
- 工作台 Header 入口和协作面板使用 Ant Button、Tooltip、Avatar、Listy 与 Empty。两个编辑器将同确认版本的远端范围绘制在共享 Canvas 场景内。Sheets 复用冻结分区，Docs 复用可见行、页眉页脚及宿主裁剪。提交确认前的编辑坐标暂缓投影，权限限制的范围不绘制，打印场景省略临时光标。 [Sheets 场景](../../packages/office-studio/src/rendering/spreadsheet/presence.ts) · [Docs 场景](../../packages/office-studio/src/features/document/rendering/document-presence-scene.ts)

新增 8 个 TypeScript 契约声明、2 个 Rust 契约声明。已执行 TypeScript/SFC 只读语法和本地导入扫描、Rust 语法读取及脚本语法检查。合同、构建、浏览器、Office 和性能验收均留待统一测试。 [在线状态契约](../../packages/office-studio/tests/office-presence.contract.test.mjs) · [权限契约](../../packages/office-studio/tests/office-permission-rules.contract.test.mjs) · [服务契约](../../services/office-server/src/store_tests.rs)

仍需验证独立浏览器用户、网络重连、原生输入法、两个渲染后端、主题和焦点。跨确认版本的远端选区变换、结构化表格选择和多段选区呈现仍有差异。文档级查看授权与按范围的服务端投影、全部既有工具栏和对象权限入口仍需继续对齐。此次共享控件与路由未增加 Sheets 或 Docs 常规 Ribbon 根。

续批允许独立工作台在首次服务认证后绑定实际用户，并将该身份用于编辑器与权限上下文。显式配置用户的集成入口继续匹配既有身份。增量读取或在线事件确认查看权失效时，工作台遮蔽当前 Canvas 并释放子会话，临时离线继续使用已确认本地内容。Sheets 复制剪切命令与 Docs 的 Canvas 剪贴板入口接入单元级 Copy 授权。加入两条身份契约草稿及一条双浏览器草稿，对应真实 Rust 服务、两套凭据、分开授权复制和编辑、远端选区、离线重基、撤销查看权及 SQLite 重启恢复。执行留待统一测试。 [身份契约](../../packages/office-studio/tests/office-server-identity.contract.test.mjs) · [双浏览器草稿](../../tests/browser/office-collaboration.spec.ts)

## 行列结构和未确认单元格

固定版 `collaboration/lib/types/controllers/sheet-transform/sheet-transform.controller.d.ts` 注册 Sheets mutation 变换，`services/transform/transform.service.d.ts` 定义跨已应用变更的双向变换。本项目保存行列来源区间，用它重新定位普通单元格的值、格式和清除命令，包括原本为空的单元格。浏览器重连及撤销和服务端陈旧请求均复核原来和现在的单元格作者。原行列被删除、同一个作者已经变化或数据不能安全重定位时保留待确认事务供处理。客户端的确认前队列和服务端确认路径仍各自验证权限。 [客户端](../../packages/office-studio/src/features/collaboration/sync-sheet-cells.ts) · [Rust 服务](../../services/office-server/src/sheet_cell_rebase.rs)

固定版 `collaboration-client/lib/types/services/range-selection/sheet-transform-selections.service.d.ts` 与 `collaboration-client-ui/lib/types/services/text-selection/doc-transform-selections.service.d.ts` 依据 changeset 更新编辑器选区。服务在确认后按端点行列身份映射 Sheets 选区，按内容区、段落 ID 和 UTF-16 偏移映射 Docs 正文、已存页眉页脚和脚注尾注中的直属段落。客户端收到版本事件后拉取实际选区。作者被移除时只保留在线状态，映射不延长租期。 [选区映射](../../services/office-server/src/presence_rebase.rs)

增加四条客户端、三条 Rust 和现有双浏览器草稿中的插行场景。该实现覆盖普通单元格，公式和溢出、带结构引用的对象、两端同时操作行列、复杂选区移动以及 Docs 表格与 legacy 页眉页脚的跨版本光标仍需完整变换。既有 Ribbon 入口数量没有变化。 [客户端契约](../../packages/office-studio/tests/office-server-sheet-axis-rebase.contract.test.mjs) · [服务契约](../../services/office-server/src/store_tests.rs)
