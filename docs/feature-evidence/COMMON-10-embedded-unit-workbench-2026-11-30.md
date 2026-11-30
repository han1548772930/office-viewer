# 嵌入关系、实时子工作台与版本快照

2026-11-30，开展实现，未验收。

固定 Univer v1.6.0 基线 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。依据发布缓存 `.research.local/univer-1.6.0/packages/embed/lib/types/types/embed.d.ts`、`types/referenced-unit.d.ts`、`services/referenced-unit-catalog.service.d.ts`、`embed-unit-ui/lib/types/services/referenced-unit-viewer.service.d.ts` 和 `collaboration-embed/lib/types/resource-ref-provider.d.ts`。公开契约区分宿主位置、独立子 unit、快照物化、readonly/interactive 显示，以及打开和释放。原生宿主动作和协议细节继续核实。

- 协作面板已接实际关系创建、目录、打开和删除。实时引用按父/子权限打开独立 OfficeStudio 和 Canvas 编辑器，继续复用子文档的命令、同步队列、撤销记录与确认版本。版本快照通过已存确认版本生成实际模型并打开只读 Canvas 查看器。关闭、删除或撤销父查看权后释放子会话。 [嵌入面板](../../packages/office-studio/src/features/collaboration/views/OfficeServerEmbeddings.vue) · [实时子工作台](../../packages/office-studio/src/features/collaboration/views/OfficeEmbeddedReference.vue) · [会话宿主](../../packages/office-studio/src/features/collaboration/office-server-plugin.ts)
- 服务复用已持久化的关系与固定快照。目录只返回元数据，打开快照时获取单条模型，打开引用时重新核对来源查看权限。关系修改经过父文档 Edit 授权，创建时还核对子文档 View/Copy 及环。SQLite 提交后广播变化事件，客户端按需刷新目录。 [服务资源](../../services/office-server/src/store_resources.rs) · [HTTP 协议](../../services/office-server/README.md)
- Sheets 标签宿主依据固定版 `embed/lib/types/products/sheets/sheets-tab-anchor.d.ts`。从协作目录将已存在关系加入本地工作表生命周期命令，身份写在该表的作者 metadata 中，可用原工作表标签切换、重命名、移动和撤销重做。选中时在主编辑区打开嵌入子工作台或只读快照，切换或权限丢失时释放。已有相同来源标签时复用该标签。 [标签宿主](../../packages/office-studio/src/features/collaboration/views/OfficeEmbeddedSheetTab.vue) · [底栏](../../packages/office-studio/src/components/spreadsheet/SheetFooter.vue)

新增客户端 3 个契约声明和服务 1 个契约声明，覆盖来源校验、版本固定、父子独立、权限、删除、标签作者快照和标签撤销重做。运行验证留待统一测试。 [客户端草稿](../../packages/office-studio/tests/office-embedding.contract.test.mjs) · [服务草稿](../../services/office-server/src/store_tests.rs)

## 正文与浮动宿主

- 协作面板新增「插入正文块」和「插入浮动对象」。Docs 通过文档命令在选区位置分段，Canvas 支持双击，选中块后提供打开按钮。Sheets 复用工作表形状的定位、拖动、缩放、对象菜单和历史，默认锚定选区起点。两者打开同一实时或快照子工作台，关闭、父文档切换或权限变化时释放会话。 [插入命令](../../packages/office-studio/src/features/collaboration/office-server-plugin.ts) · [画布嵌入视图](../../packages/office-studio/src/features/collaboration/views/OfficeAnchoredEmbedding.vue)
- DOCX 将正文关系保存在真实段落书签及主文档关联的 OPC 部件中。XLSX 将标签地址存入限定工作表的隐藏定义名，并在浮动形状的 DrawingML 扩展中保留关系。导入重建工作台锚点，保留来源宿主身份。文件重开后可以在已连接的工作台验证原服务关系和当前权限。文件包含源标识和锚点，子文档内容继续由服务解析。 [原生锚点数据](../../crates/office-io-common/src/office_embed.rs) · [Office 归一化](../../packages/office-studio/src/parser/office-embedding-interop.ts)
- 新增 4 条前端契约和 2 条 Rust 文件往返草稿，覆盖插入、撤销重做、书签关系、工作表重绑定、授权目录、Unicode 和损坏片段。常规 Ribbon 根增量为 0。 [前端草稿](../../packages/office-studio/tests/office-embedding.contract.test.mjs) · [文件草稿](../../crates/office-parser/src/office_embed_roundtrip_tests.rs)

嵌入来自工作簿时，作者可以从已授权来源选择默认工作表。目录接口返回可见工作表的名称和稳定 subUnitId。该设置随正文块、绘图和标签保存在快照及 Office 锚点中，查看者临时切换子工作表不会改写作者设置。固定版就地显示、完整 FEmbed 增删改接口、Office OLE 自包含快照及独立 Office 重开后的交互仍待补齐或验证。本批未执行运行测试。 [目录路由](../../services/office-server/README.md) · [目标类型](https://cdn.jsdelivr.net/npm/@univerjs-pro/embed@1.6.0/lib/types/types/embed.d.ts)
