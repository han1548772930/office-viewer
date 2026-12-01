# 协作服务、权限、身份与远端选区

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [独立服务、可选连接与持久同步](#common-06-07-08-09-12-server-plugin-2026-11-29)
- [共享权限与远端选区](#common-06-07-server-permissions-presence-2026-11-30)
- [COMMON-06 / SHEET-28：独立打印与导出能力](#common-06-sheet-28-output-permissions-2026-11-29)

<a id="common-06-07-08-09-12-server-plugin-2026-11-29"></a>

<a id="common-06-07-08-09-12-server-plugin-2026-11-29--独立服务可选连接与持久同步"></a>

## 独立服务、可选连接与持久同步

2026-11-29，开发中、未验收。恢复线程 `01a220e4-d3c8-7c12-af93-4ea1f6c3e654` 的最新用户要求：后端与同步作业 Web API 也要补齐；Office 转换由已有前端 Worker/Rust/WASM 完成，后端不再实现转换。先批量实现，再集中补测试、最后统一运行验证。

<a id="common-06-07-08-09-12-server-plugin-2026-11-29--固定来源与责任"></a>

### 固定来源与责任

固定 Univer v1.6.0 提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。参考只读仓库 `E:/rust_test/univer/packages/protocol/src/ts/universer/v1/{snapshot,history}.ts` 的确认、缺失变更、指定版本和恢复；`.research.local/univer-1.6.0/packages/collaboration-client-ui/lib/types/services/local-cache/web-local-cache.service.d.ts` 的身份隔离、未确认事务和离线日志；`edit-history-ui/lib/types/services/history-ui.service.d.ts` 的版本查询/读取/恢复。仅对齐公开语义；本项目 JSON HTTP/SQLite 不是 Univer 的私有传输协议。

服务为 [office-server](../../services/office-server/README.md) 的独立 Rust/ntex 进程，有真实 [main.rs](../../services/office-server/src/main.rs) 与 [lib.rs](../../services/office-server/src/lib.rs)，项目脚本 `pnpm server` 指向其 Cargo manifest。前端可选择实例化 [OfficeServerPlugin](../../packages/office-studio/src/features/collaboration/office-server-plugin.ts)；不实例化时继续本地文件编辑。转换仍走本项目原有 parser/writer WASM，不安装商业 SDK 或请求 Exchange。

来源细节：服务的 ntex4 State/server/response/WS API 据其当前发布源码核对，前端 Pinia4 与 Ant Modal 根据 Context7 官方资料和 [docs/llm.md](../llm.md) 核对。IndexedDB 事务提交依据 [complete 事件](https://developer.mozilla.org/en-US/docs/Web/API/IDBTransaction/complete_event)，日志独占 owner 使用 [Web Locks](https://developer.mozilla.org/en-US/docs/Web/API/Web_Locks_API)。这些是实现依据，不是执行验证。

<a id="common-06-07-08-09-12-server-plugin-2026-11-29--已落源码链"></a>

### 已落源码链

1. 服务的身份 token、SQLite 确认模型/changeset/快照/去重、ACL、评论、媒体和嵌入关系实际落库；内容与确认日志同一事务。数据目录取得排他进程锁才打开 SQLite 和恢复作业。详细路由、配置及真实边界见服务 README。
2. 作业为指定确认版本的 snapshot、revisionDiff、mediaManifest，有持久状态、真实结果字节、实际检查点取消/超时、失败和服务重启恢复；结果发布再次检查权限。请求执行和事件等待有界，作业使用独立线程。未增加 Office 转换端点。
3. [客户端](../../packages/office-studio/src/features/collaboration/office-server-client.ts) 校验协议1、身份、分页、变化序列、真实作业状态和响应字节预算；Bearer 不写离线日志，换凭据要求重建连接，退出/释放取消在途请求。
4. [同步会话](../../packages/office-studio/src/features/collaboration/sync-unit-session.ts) 保留 confirmed 与 pending，已发送 request 的 client/transaction/baseRevision/mutations 原样持久化并原样重试。增量按真实 revision 补取；事件仅触发补取，不当作内容确认。接收确认、更新日志和发布模型保持明确顺序。
5. [IndexedDB 日志](../../packages/office-studio/src/features/collaboration/sync-journal.ts) 按 server/user/unit 隔离，等待 transaction.complete 才称持久化。Web Locks 保同一日志 owner 独占，保存完在途日志才释放锁。现有会话可离线继续；API `open` 可从既有日志恢复，重连先核真实身份与权限。
6. [mutation diff/变换](../../packages/office-studio/src/features/collaboration/sync-mutations.ts) 按稳定作者 ID 定位集合，UTF-16 不切 surrogate pair；同位置插入使用 client/transaction 稳定顺序。复杂结构交集保留冲突。显式解决冲突前先持久保存旧 confirmed/pending/local 的恢复记录，再产生新事务；不会将错误变成成功，也不会覆盖服务版本日志。
7. [OfficeStudio](../../packages/office-studio/src/api/office-studio.ts) 增可选内容/输出能力 guard、ContentChanged 和确认候选入口；按精确本地 model/history generation 拒绝旧结果。原有 Pinia 内容历史是唯一撤销源，[historyStore](../../packages/office-studio/src/stores/historyStore.ts) 可绑定内容适配器，将本地 undo/redo 按当前作者重基为新修改，避免旧整份快照回退远端内容。关闭连接时退休这些适配历史，防止重新落回旧整份快照回调。
8. ACL 的客户端目标投影区分整体 capabilities 与各范围 grant；最终候选再次逐 mutation 检查，局部 deny 不直接把整本永久禁用。服务仍重验 ACL、作者保护和真实确认内容。打印/导出入口读取已连接的输出策略。
9. [Pinia 服务状态](../../packages/office-studio/src/features/collaboration/office-server-store.ts) 按文档保存连接、权限、版本、作业和评论；[Ant 面板](../../packages/office-studio/src/features/collaboration/views/OfficeServerPanel.vue) 接实际同步、重试、冲突恢复、副本下载、历史恢复、作业创建/查询/取消/结果下载和文档评论。文件菜单仅加本地应用入口“协作与版本”，不是固定 Univer Ribbon 新根。Form、Input、Select、Checkbox、Drawer、Modal、List、Progress、Tag、反馈均由 antdv-next/同一 ConfigProvider 主题管理。

快照/版本差异/媒体清单下载为真实 JSON，名称没有冒充 XLSX/DOCX/PDF。未确认编辑不会因网络发送成功而显示已保存；markSaved 针对成功确认且 pending 清空的实际文档 history savepoint，不取当前别的活动文档。

<a id="common-06-07-08-09-12-server-plugin-2026-11-29--数量检查与继续项"></a>

### 数量、检查与继续项

本批服务、接口与下级菜单不新增 Sheets/Docs 常规 Ribbon 根。此前冻结 Sheets76/Docs55、唯一函数215/8类仍保持其各自口径；在途 Docs 形状/SmartArt 单独冻结，不能提前计数。COMMON12/SHEET30/DOC23 共65组继续全部未验收。

本批没有新增测试，也未运行测试、类型检查、前端构建、Cargo build/check、WASM、dev、浏览器、Office 或性能。服务通过正常 `cargo generate-lockfile` 生成独立锁；ntex4.11.1 依赖的最低 Rust 为1.97，manifest 显式记录，不以未编译的源码宣称已经能启动。只读语法/引用/链接与 diff 的最终快照另附。

仍需继续：完整行列/公式/范围/对象/跨域结构 OT；多人相同身份对同一离线日志的独立 owner；细粒度 SDT/故事区与所有来源/目标权限；已有历史接入协作的完整无损迁移、协作 undo 的原选择回调及复杂字段缓存；媒体/嵌入和持久线程评论与原编辑器锚点 UI 全链；版本内容只读预览/差异高亮/完整管理 UI；大差异计算的 Worker/Rust 路径和传输/内存计量；全部多客户端、断网、崩溃、主题/焦点/IME、Office 与真实性能验收。当前明确冲突/未覆盖项不是目标缩减，也不代表该能力已完成。

---

<a id="common-06-07-server-permissions-presence-2026-11-30"></a>

<a id="common-06-07-server-permissions-presence-2026-11-30--共享权限与远端选区"></a>

## 共享权限与远端选区

2026-11-30，开发中，未验收。

固定 Univer v1.6.0 提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。权限行为对照 `packages/ui/src/views/object-permission/ObjectPermissionButton.tsx` 的目标存在与可见性检查、`ObjectPermissionMembers.tsx` 的搜索与保留既有成员，以及 `packages/protocol/src/ts/universer/v1/authz.ts` 的协作者身份和规则管理。协作光标对照缓存 `.research.local/univer-1.6.0/packages/collaboration-client-ui/lib/types` 的 `models/cursor.d.ts`、`controllers/collab-cursor/{sheet,doc}-collab-cursor-entity.d.ts` 和 `views/components/CollabStatus.d.ts`，核实单位归属、工作表范围、文档文字范围、成员名/颜色和离开后的移除。闭源重基细节仍待核实。

- 共享权限面板可筛选及新增、编辑或删除真实规则。权限表单支持文档、工作表、单元格范围、对象和模型路径。应用使用打开时的 unit 和策略 generation。服务在 SQLite 提交 ACL 和审计记录，并直接返回该提交后的权限能力，随后通知其他连接。生成的策略直接更新同步会话、写入和输出权限守卫。 [Ant 权限表单](../../packages/office-studio/src/features/collaboration/views/OfficeServerPermissions.vue) · [同步插件](../../packages/office-studio/src/features/collaboration/office-server-plugin.ts) · [SQLite 策略](../../services/office-server/src/store_content.rs)
- 活动工作台的远端成员记录由已认证身份、独立临时客户端 ID 和 30 秒租期组成。Sheets 使用活动范围，Docs 发送正文或辅助内容区的逻辑文字坐标。客户端合并拖选更新、心跳续期，断开时在已发更新之后发送离开。服务时间用于本地过期计算，事件触发重新获取实际成员表。 [在线会话](../../packages/office-studio/src/features/collaboration/office-presence-session.ts) · [服务存储](../../services/office-server/src/store.rs)
- 工作台 Header 入口和协作面板使用 Ant Button、Tooltip、Avatar、Listy 与 Empty。两个编辑器将同确认版本的远端范围绘制在共享 Canvas 场景内。Sheets 复用冻结分区，Docs 复用可见行、页眉页脚及宿主裁剪。提交确认前的编辑坐标暂缓投影，权限限制的范围不绘制，打印场景省略临时光标。 [Sheets 场景](../../packages/office-studio/src/rendering/spreadsheet/presence.ts) · [Docs 场景](../../packages/office-studio/src/features/document/rendering/document-presence-scene.ts)

新增 8 个 TypeScript 契约声明、2 个 Rust 契约声明。已执行 TypeScript/SFC 只读语法和本地导入扫描、Rust 语法读取及脚本语法检查。合同、构建、浏览器、Office 和性能验收均留待统一测试。 [在线状态契约](../../packages/office-studio/tests/office-presence.contract.test.js) · [权限契约](../../packages/office-studio/tests/office-permission-rules.contract.test.js) · [服务契约](../../services/office-server/src/store_tests.rs)

仍需验证独立浏览器用户、网络重连、原生输入法、两个渲染后端、主题和焦点。跨确认版本的远端选区变换、结构化表格选择和多段选区呈现仍有差异。文档级查看授权与按范围的服务端投影、全部既有工具栏和对象权限入口仍需继续对齐。此次共享控件与路由未增加 Sheets 或 Docs 常规 Ribbon 根。

续批允许独立工作台在首次服务认证后绑定实际用户，并将该身份用于编辑器与权限上下文。显式配置用户的集成入口继续匹配既有身份。增量读取或在线事件确认查看权失效时，工作台遮蔽当前 Canvas 并释放子会话，临时离线继续使用已确认本地内容。Sheets 复制剪切命令与 Docs 的 Canvas 剪贴板入口接入单元级 Copy 授权。加入两条身份契约草稿及一条双浏览器草稿，对应真实 Rust 服务、两套凭据、分开授权复制和编辑、远端选区、离线重基、撤销查看权及 SQLite 重启恢复。执行留待统一测试。 [身份契约](../../packages/office-studio/tests/office-server-identity.contract.test.js) · [双浏览器草稿](../../tests/browser/office-collaboration.spec.ts)

<a id="common-06-07-server-permissions-presence-2026-11-30--行列结构和未确认单元格"></a>

### 行列结构和未确认单元格

固定版 `collaboration/lib/types/controllers/sheet-transform/sheet-transform.controller.d.ts` 注册 Sheets mutation 变换，`services/transform/transform.service.d.ts` 定义跨已应用变更的双向变换。本项目保存行列来源区间，用它重新定位普通单元格的值、格式和清除命令，包括原本为空的单元格。浏览器重连及撤销和服务端陈旧请求均复核原来和现在的单元格作者。原行列被删除、同一个作者已经变化或数据不能安全重定位时保留待确认事务供处理。客户端的确认前队列和服务端确认路径仍各自验证权限。 [客户端](../../packages/office-studio/src/features/collaboration/sync-sheet-cells.ts) · [Rust 服务](../../services/office-server/src/sheet_cell_rebase.rs)

固定版 `collaboration-client/lib/types/services/range-selection/sheet-transform-selections.service.d.ts` 与 `collaboration-client-ui/lib/types/services/text-selection/doc-transform-selections.service.d.ts` 依据 changeset 更新编辑器选区。服务在确认后按端点行列身份映射 Sheets 选区，按内容区、段落 ID 和 UTF-16 偏移映射 Docs 正文、已存页眉页脚和脚注尾注中的直属段落。客户端收到版本事件后拉取实际选区。作者被移除时只保留在线状态，映射不延长租期。 [选区映射](../../services/office-server/src/presence_rebase.rs)

增加四条客户端、三条 Rust 和现有双浏览器草稿中的插行场景。该实现覆盖普通单元格，公式和溢出、带结构引用的对象、两端同时操作行列、复杂选区移动以及 Docs 表格与 legacy 页眉页脚的跨版本光标仍需完整变换。既有 Ribbon 入口数量没有变化。 [客户端契约](../../packages/office-studio/tests/office-server-sheet-axis-rebase.contract.test.js) · [服务契约](../../services/office-server/src/store_tests.rs)

---

<a id="common-06-sheet-28-output-permissions-2026-11-29"></a>

<a id="common-06-sheet-28-output-permissions-2026-11-29--common-06--sheet-28独立打印与导出能力"></a>

## COMMON-06 / SHEET-28：独立打印与导出能力

2026-11-29。未验收；先实现、后统一测试。该共享批为正在开发的 Sheets 打印提供实际权限边界，不把编辑锁等同于打印限制。

固定 v1.6.0 打印 API 的方法与生命周期来自缓存的 [f-workbook.d.ts](../../.research.local/univer-1.6.0/packages/sheets-print/lib/types/facade/f-workbook.d.ts) 和 [f-event.d.ts](../../.research.local/univer-1.6.0/packages/sheets-print/lib/types/facade/f-event.d.ts)。完整入口、页面配置和打印流程由原 Sheets 子任务实现；本篇只说明共享输出能力，不能当作完整打印或全部权限已完成。

[workbook-output-permissions.ts](../../packages/office-studio/src/features/sheet-protection/workbook-output-permissions.ts) 是当前 Studio 用户的输出能力缓存，Pinia 按 unit 隔离，分别管理 `print` 和 `export`。默认允许，可信 host 可通过 `OfficeStudioOptions.workbookOutputPermissions` 为相应 unit 初始化；受限宿主应明确传入其授权结果。配置与内容快照、dirty 和内容历史分离，更新只能通过权限管理员 operation，使用参数/owner/generation 的 BeforeCommand 前后冻结。same-ID 关闭重开重新应用 host defaults，版本代数不重用。它没有宣称提供服务端身份、持久 ACL 或约束应用外部已经持有的文件；这些仍由既有后端需求另行推进。

Studio 接口：`getWorkbookOutputPermissions`、`getWorkbookOutputPermissionGeneration`、`setWorkbookOutputPermissions`、`assertCanPrintWorkbook`、`assertCanExportWorkbook`。Facade 的 `getOutputPermissions/setOutputPermissions` 复用同一 operation。观察事件为 `WorkbookOutputPermissionsChanged`，返回独立对象，不伪造内容/值变更。

两个 assert 都继续检查真正的 worksheet / range view 权限，包含相交 merge 足迹；能力本身不绕过内容保护。显式目标是 `{sheetId, range?}`，行列范围有有界严格 DTO 检查。未给目标时，print 对可见 sheet 逐一校验；整本 XLSX export 包含隐藏 sheet，因而校验全部 sheet。可编辑与可输出各自判断，允许查看但不能编辑的工作表可以在 print 能力允许时打印。

[useWorkspaceController.ts](../../examples/workbench/src/useWorkspaceController.ts) 在捕获 workbook 文件前与下载边界检查 export 能力，并把 permission generation 纳入准备/写出/下载的 current 判断。输出权限变化后丢弃旧文件；不会通过保存副本把权限缓存塞进文档。

[九条未运行契约](../../packages/office-studio/tests/workbook-output-permissions.contract.test.js) 覆盖只读与打印分离、host deny / 管理员、独立可读范围、隐藏内容、事件/历史隔离、参数/重入、getter/洞/越界、same-ID owner 和取消。草稿运行 0，未验证浏览器打印、原生 PDF 或跨用户服务端行为。

后续 [Sheets 打印 controller](SHEET-28-printing.md#sheet-28-print-2026-11-29) 已按以上 capability / target / generation 接入；[原生 XLSX 页设置、打印区域/重复标题/页眉页脚/分页、printerSettings 与 ID 重绑](SHEET-28-printing.md#sheet-28-29-common-05-native-print-2026-11-29) 已从 None 占位推进到真实读写。Docs 共享打印与 export 则复用其现有 document permissionRules 的 print/export action，不建立第二套权限源。全部仍未验收，真实浏览器/文件/后端边界及本批明确的 native 缺口见专项记录。测试、类型、前端构建、Cargo/WASM、OXC、dev、浏览器、Office 和性能全部后置。
