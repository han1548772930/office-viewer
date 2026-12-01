# 嵌入关系、实时子工作台与版本快照

2026-11-30，开展实现，未验收。

固定 Univer v1.6.0 基线 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。依据发布缓存 `.research.local/univer-1.6.0/packages/embed/lib/types/types/embed.d.ts`、`types/referenced-unit.d.ts`、`services/referenced-unit-catalog.service.d.ts`、`embed-unit-ui/lib/types/services/referenced-unit-viewer.service.d.ts` 和 `collaboration-embed/lib/types/resource-ref-provider.d.ts`。公开契约区分宿主位置、独立子 unit、快照物化、readonly/interactive 显示，以及打开和释放。原生宿主动作和协议细节继续核实。

- 协作面板已接实际关系创建、目录、打开和删除。实时引用按父/子权限打开独立 OfficeStudio 和 Canvas 编辑器，继续复用子文档的命令、同步队列、撤销记录与确认版本。版本快照通过已存确认版本生成实际模型并打开只读 Canvas 查看器。关闭、删除或撤销父查看权后释放子会话。 [嵌入面板](../../packages/office-studio/src/features/collaboration/views/OfficeServerEmbeddings.vue) · [实时子工作台](../../packages/office-studio/src/features/collaboration/views/OfficeEmbeddedReference.vue) · [会话宿主](../../packages/office-studio/src/features/collaboration/office-server-plugin.ts)
- 服务复用已持久化的关系与固定快照。目录只返回元数据，打开快照时获取单条模型，打开引用时重新核对来源查看权限。关系修改经过父文档 Edit 授权，创建时还核对子文档 View/Copy 及环。SQLite 提交后广播变化事件，客户端按需刷新目录。 [服务资源](../../services/office-server/src/store_resources.rs) · [HTTP 协议](../../services/office-server/README.md)
- Sheets 标签宿主依据固定版 `embed/lib/types/products/sheets/sheets-tab-anchor.d.ts`。从协作目录将已存在关系加入本地工作表生命周期命令，身份写在该表的作者 metadata 中，可用原工作表标签切换、重命名、移动和撤销重做。选中时在主编辑区打开嵌入子工作台或只读快照，切换或权限丢失时释放。已有相同来源标签时复用该标签。 [标签宿主](../../packages/office-studio/src/features/collaboration/views/OfficeEmbeddedSheetTab.vue) · [底栏](../../packages/office-studio/src/components/spreadsheet/SheetFooter.vue)

新增客户端 3 个契约声明和服务 1 个契约声明，覆盖来源校验、版本固定、父子独立、权限、删除、标签作者快照和标签撤销重做。运行验证留待统一测试。 [客户端草稿](../../packages/office-studio/tests/office-embedding.contract.test.js) · [服务草稿](../../services/office-server/src/store_tests.rs)

## 正文与浮动宿主

- 协作面板新增「插入正文块」和「插入浮动对象」。Docs 通过文档命令在选区位置分段，Canvas 支持双击，选中块后提供打开按钮。Sheets 复用工作表形状的定位、拖动、缩放、对象菜单和历史，默认锚定选区起点。两者打开同一实时或快照子工作台，关闭、父文档切换或权限变化时释放会话。 [插入命令](../../packages/office-studio/src/features/collaboration/office-server-plugin.ts) · [画布嵌入视图](../../packages/office-studio/src/features/collaboration/views/OfficeAnchoredEmbedding.vue)
- DOCX 将正文关系保存在真实段落书签及主文档关联的 OPC 部件中。XLSX 将标签地址存入限定工作表的隐藏定义名，并在浮动形状的 DrawingML 扩展中保留关系。导入重建工作台锚点，保留来源宿主身份。文件重开后可以在已连接的工作台验证原服务关系和当前权限。文件包含源标识和锚点，子文档内容继续由服务解析。 [原生锚点数据](../../crates/office-io-common/src/office_embed.rs) · [Office 归一化](../../packages/office-studio/src/parser/office-embedding-interop.ts)
- 新增 4 条前端契约和 2 条 Rust 文件往返草稿，覆盖插入、撤销重做、书签关系、工作表重绑定、授权目录、Unicode 和损坏片段。常规 Ribbon 根增量为 0。 [前端草稿](../../packages/office-studio/tests/office-embedding.contract.test.js) · [文件草稿](../../crates/office-parser/src/office_embed_roundtrip_tests.rs)

嵌入来自工作簿时，作者可以从已授权来源选择默认工作表。目录接口返回可见工作表的名称和稳定 subUnitId。该设置随正文块、绘图和标签保存在快照及 Office 锚点中，查看者临时切换子工作表不会改写作者设置。固定版就地显示、完整 FEmbed 增删改接口、Office OLE 自包含快照及独立 Office 重开后的交互仍待补齐或验证。本批未执行运行测试。 [目录路由](../../services/office-server/README.md) · [目标类型](https://cdn.jsdelivr.net/npm/@univerjs-pro/embed@1.6.0/lib/types/types/embed.d.ts)

<a id="continuation-2026-12-01"></a>

## 2026-12-01：Sheets 预览生命周期与冻结窗格工具栏

固定依据仍为 Univer v1.6.0 / `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。补充核对研究缓存 `.research.local/univer-1.6.0/packages/embed/lib/types/services/{embed-unit-lease.service,embed-unit-lease-policy.service,embed-host-lifecycle.service}.d.ts` 和 `types/host-context.d.ts` 的租约、宿主及权限契约。本次不新增 Ribbon 根入口，未修改共享协议或 snapshot/source 的既有优先级。

- [预览适配](../../packages/office-studio/src/features/sheet-workbench/sheet-embedding-preview.ts) 的内部 `SheetEmbeddingPreview` 增加 `active: Readonly<Ref<boolean>>`。本地 source 预览通过 `officeEmbedRuntimeFor(studio).acquireView()` 持有租约，dispose 释放；snapshot/server 复用已有 view.active。权限撤销、provider 注销、宿主锚点删除、源关闭和 abort 后不再返回可绘制模型；单个预览释放不关闭其他 reader 或应用持有的 child。
- [嵌入宿主](../../packages/office-studio/src/components/spreadsheet/SpreadsheetEmbeddingHost.vue) 在预览失效时显示状态并保留重试，现有 watcher 清理旧画布。
- [布局](../../packages/office-studio/src/features/sheet-workbench/sheet-embedding-layout.ts) 用 `renderRectPoints` 与 `clipRenderTexturePolygon` 计算工具栏在窗格中的真实多边形裁剪面积，替换旋转矩形 AABB 重叠面积。保留同投影合并、同面积时 live pane 优先及 fallback。

生命周期的独立文件已合并进 [preview 契约](../../packages/office-studio/tests/sheet-embedding-preview.contract.test.js)，合计 12 个展开用例（原 3 + 新 9）；[layout 契约](../../packages/office-studio/tests/sheet-embedding-layout.contract.test.js) 合计 16 个（原 13 + 新 3），覆盖投影合并、旋转区域和 tie/fallback。使用 Vitest `.js`；仅 `node --check` 与定向 diff 检查通过，草稿未执行。

持久依赖 bundle 与独立复制、真实 Office 保存/重开、IME、复杂几何、WebGPU 和性能仍未验收。本节实现及静态检查不代表嵌入能力完整验收。

## 2026-12-01：Docs 普通编辑、复制与辅助内容区的嵌入关系

固定依据：`E:/rust_test/univer/packages/docs/src/embed-host-anchor.ts:60`、`:87` 将单个 customBlock 字符与 drawing 的插入/删除组合为同一操作；`packages/docs-ui/src/services/clipboard/internal-fragment.ts:96`、`:224` 为正文和 note 中复制的 customBlock/drawing 生成新身份。基线仍为 v1.6.0 / `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。本地保留这些可观察边界，使用现有段落载体、关系资源和父文档内容历史实现；复制关系继续指向同一来源，子文档不因父载体删除而被删除。未新增 Ribbon 根入口。

- [嵌入编辑服务](../../packages/office-studio/src/features/document/services/document-embedded-edits.ts) 将被选中的旧多字符标签整体作为一个对象编辑，并排除半开选区边界处未选中的相邻对象。普通删除、跨段替换、表格内容清除和辅助内容区删除同步清理实际载体并软删除其匹配关系。将对象替换为与原标签完全相同的文本也会移除关系；仅设置文字格式仍保留对象。
- [文档命令](../../packages/office-studio/src/features/document/commands/document-commands.ts)、[独立范围 API](../../packages/office-studio/src/features/document/services/document-facade.ts) 和 [表格候选事务](../../packages/office-studio/src/features/document/commands/table-mutations.ts) 使用同一清理规则；相邻 Delete/Backspace 的最终候选仍检查被删除段落的权限。嵌入边缘的文字、多块内容、表格和注释插入保留原载体，将新内容放到相邻位置。
- [复制服务](../../packages/office-studio/src/features/document/services/document-embedded-copy.ts) 随富文本剪贴板只携带所选真实载体的关系，粘贴通过共享 `copyOfficeEmbedCarrier` 生成新关系并绑定新段落 ID，保留来源、清除运行时 child ID 与旧时间戳。正文、跨文档、嵌套表格和页眉页脚使用同一正常复制流程；辅助内容区提交只合入其真实载体新增的关系。
- [注释内容准备](../../packages/office-studio/src/features/document/notes/document-note-content.ts) 显式返回新关系并与 note 内容一起提交，避免临时绘图候选中的资源丢失。脚注/尾注及分隔内容替换、删除通过同一关系协调；父载体移除保留来源和其他载体。公开快照复用同一内容区时的 ID 冲突重绑定由共享输入适配继续处理，不能把未提供目标模型的临时块复制当作已完成的宿主关系提交。
- 新增 17 个草稿合入现有 [Docs 嵌入契约](../../packages/office-studio/tests/document-embedded-layout.contract.test.js)，统一使用 Vitest `.js`，未新增独立测试文件。覆盖删除/撤销/重做、保存重开草稿、旧标签、边缘输入、同源复制、跨文档、表格与页眉宿主、权限拒绝、相同文字替换、正反向半开选区、嵌套表格复制、note/分隔内容生命周期、独立范围 API 和直接表格候选事务。测试快照通过 `cloneModel` 处理响应式模型。

本批执行了纯语法解析、来源/调用引用核对和定向 diff 检查；未执行测试、类型检查、前端/Rust/WASM 构建、浏览器、真实 Office 往返或性能验证，新增行为均为**未验收**。既有嵌入运行验收记录仍保留，本批静态检查不替代新的运行验收。跨工作台 `self` 来源依赖捕获、共享运行租约和辅助宿主解析由共享模块另行记录。

## 2026-12-01：Sheets 工作表与区域复制的嵌入关系

固定发布缓存 `.research.local/univer-1.6.0/packages/embed/lib/es/index.js` 的 `EmbedCreationService.prepareCopyEmbed` 保留原 `source/ref`，更换 `embedId/hostAnchorId`，清除 `childUnitId/createdAt/updatedAt`；`EmbedHostLifecycleService.copyEmbed` 将锚点和关系放入同一正向/逆向事务。对应声明在 `embed/lib/types/services/embed-creation.service.d.ts` 和 `embed-host-lifecycle.service.d.ts`。这证明普通复制的引用语义，不将其解释为独立克隆子文档。Sheets 图像范围复制的包含/特殊粘贴规则另参考固定源码 `packages/sheets-drawing-ui/src/controllers/sheet-drawing-copy-paste.controller.ts`；它不是 Pro 嵌入完整范围复制的证据。

- [共享复制函数](../../packages/office-studio/src/features/embedding/office-embed-copy.ts) 返回独立 carrier 和 descriptor，保留来源、模式、显示目标、源元数据及已捕获快照，拒绝失效关系与类型不一致。仅有固定快照的锚点可独立复制；既无本地 source 又无快照的服务关系需要先捕获，不能伪造服务关系 ID。
- [工作表复制](../../packages/office-studio/src/features/sheet-workbench/sheet-worksheet-copy.ts) 为 SheetTab 和浮动嵌入重建关系与宿主锚点，并更新宿主 `subUnitId`。`worksheetCopyEmbeddingIds` 只选择被复制工作表的子对象，供上层捕获和权限检查。原工作表、引用来源与 snapshot 作者数据保持独立。
- [区域嵌入剪贴板](../../packages/office-studio/src/features/sheet-workbench/sheet-embedding-clipboard.ts) 将完整包含的浮动嵌入加入 `SheetClipboardSnapshot.embeddings`，捕获投影后的仿射几何，排除绝对放置、部分选中和缺失筛选行。普通与除边框粘贴创建新对象/关系；值、格式、公式、列宽及单格合并内容粘贴不增加宿主。剪切保持原关系身份，来源指纹包含嵌入变化，重新捕获真实源后才移除。
- [粘贴 planner](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard.ts) 返回最终 candidate metadata，使锚点和新 descriptor 随同一内容历史保存、撤回和替换粘贴模式。[资源变化范围](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard-workbook-resources.ts) 使用形状的实际仿射 footprint 校验新旧区域权限，包含超出单元格写入矩形的对象尾部。

测试归入现有 [工作表复制契约](../../packages/office-studio/tests/sheet-worksheet-copy.contract.test.js) 和 [portable 剪贴板契约](../../packages/office-studio/tests/sheet-clipboard-portable.contract.test.js)，均使用 Vitest `.js`，没有新增按修复拆分的测试文件。覆盖引用保留、新身份、快照独立、服务关系拒绝、跨簿 portable、剪切过期、特殊粘贴、筛选行、重复平铺、损坏关系、反射/剪切变换与实际 footprint 权限。仅做语法、相对引用及 diff 检查，草稿未执行。

上层复制动作的实时子文档捕获/权限、同源重复物化、完整混合绘图组跨表保组、真实历史/离线重开、Office 原生嵌入独立重开及大样本预算继续按共享后续批次核对；当前实现不代表上述场景或 COMMON-10 全量验收。

## 2026-12-01：共享保存捕获与输出权限续接

前轮已接入的 [共享捕获](../../packages/office-studio/src/features/embedding/office-embed-storage.ts) 由模型/公开 Facade 保存、工作台文件写出和本地嵌入导出入口复用。捕获父文档时，将实际活跃子文档的当前内容作为独立快照存入对应 carrier，保留原 source/ref；不修改作者模型或把子文档历史标为已保存。公开快照水合保留匹配关系的有效快照，本地默认 self provider 可在来源未加载时恢复其父持有的快照；自定义 provider 的加载和权限仍由该 provider 决定。

本批在已有 revision、generation、输出权限版本和用户校验外，显式记录并核对实际内容历史 owner，拒绝同 ID 重开后的旧捕获。归档子文档的 export/print 规则现在在父输出前直接验证，不能因为子文档尚未重新物化而跳过模型输出权限。父/子查看权限、范围/故事区完整可读性及复制权限继续走原统一判断。

区域 cut 同样捕获当前子内容并检查子 Copy 能力，避免写系统剪贴板时只带陈旧快照或绕过子权限；实际同簿粘贴仍重新捕获真实来源并保留原 carrier/relationship 身份，未把“剪切”改成新关系复制。对应授权拒绝、当前内容、单次移动与撤销草稿并入同一 API 合同文件，未运行。

新增 6 个展开草稿合入 [office-embed-api.contract.test.js](../../packages/office-studio/tests/office-embed-api.contract.test.js)：模型/公开两种父快照保存当前子内容、子 dirty/history 独立、离线 self 重开、编辑/输出权限变化/关闭重开导致捕获过期、自定义 provider 拒绝不由旧快照绕过，以及归档子文档的 export/print 拒绝。仅静态语法与引用检查，草稿未运行。真实离线/Office 重开、跨工作台来源冲突、完整混合组复制和大样本内存仍保持未验收；原生 Office 内独立编辑不由本批内部快照测试证明。

## 同日 Docs 续修：来源权限、真实故事区块与字段事务

[嵌入复制](../../packages/office-studio/src/features/document/services/document-embedded-copy.ts) 与 [块粘贴](../../packages/office-studio/src/features/document/services/document-block-paste.ts) 在候选发布前复用来源块的 View 与来源文档 Copy 判断，覆盖正文、表格和辅助故事区的直接 API 粘贴，拒绝时不改模型或历史。沿用固定 `docs/src/embed-host-anchor.ts` 的载体/关系原子性与 `docs-ui/src/services/clipboard/internal-fragment.ts` 的新复制身份；没有引入另一套关系或作者引擎。

`replaceSelectionText` 从命令实现提取到 [纯文字替换服务](../../packages/office-studio/src/features/document/services/document-text-replacement.ts)，原命令路径保留 re-export。带真实 blocks 的页眉页脚旧文字入口通过 [故事区块适配](../../packages/office-studio/src/features/document/services/document-story-block-edit.ts) 使用同一完整 scoped 文档替换，SDT、批注、书签、嵌入关系和字段随相同范围变换回写；避免只改旧 runs 后被 blocks 投影覆盖。

[section patch](../../packages/office-studio/src/features/document/services/section-header-footer.ts) 消费可序列化的临时 `blockEdits`，并在保存前移除。只改 pageFields 的旧入口按真实 native field ID 新增、移动、删除和刷新缓存；缓存刷新保留字段身份、变换后的 instruction packet 与跨段 endBlockId/endOffset。纯 header/footer 文字 setter 分别处理 literal 片段与独立字段，避免文字修改误删原生字段作者内容。锁和异常仍由原候选事务处理。

草稿继续合入 [既有 Docs 嵌入合同](../../packages/office-studio/tests/document-embedded-layout.contract.test.js)，覆盖来源权限原子拒绝、故事区真实文本、字段边界/缓存、SDT/批注/书签侧载、跨段字段源包，以及 model/save/public snapshot 不泄漏临时计划。未执行测试、类型、构建、浏览器或 Office 往返；没有新增 UI 控件或 Ribbon 根，完整真实故事区、原生 IME 和独立 Office 文件验收仍后置。
