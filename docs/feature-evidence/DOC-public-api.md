# Docs 公开 API、兼容语义与编辑闭环

整理：2026-12-04。将同日四份 API 批次记录按本功能域合并，保留源码、已实现项、未接项和未运行草稿。最新目标见 [ONLYOFFICE 功能台账](../ONLYOFFICE_FEATURE_PARITY.md)；Univer 公开兼容契约继续保留，不能直接用 ONLYOFFICE 私有模型或坐标替代。

- [段落与删除](#doc-paragraph-api-2026-12-04)
- [权限与节对象](#doc-permission-section-api-2026-12-04)
- [文档属性、页眉页脚与水平线](#doc-document-properties-rule-api-2026-12-04)
- [公开文本与范围替换](#doc-public-text-api-2026-12-04)

<a id="doc-paragraph-api-2026-12-04"></a>

<a id="doc-paragraph-api-2026-12-04--docs-稳定段落-api-与范围删除"></a>
## Docs 稳定段落 API 与范围删除

更新日期：2026-12-04。固定来源：`E:\rust_test\univer`，Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。状态：**未验收**；本批仅实现、补契约草稿和静态语法 / 引用 / diff 检查。测试、类型检查、构建、Rust/WASM、dev、浏览器、Office 往返和性能统一后置。

本批关联 DOC-02 / DOC-05 / DOC-22，不新增菜单或工具栏 UI，常驻、扩展、溢出、上下文入口增量均为 **0**。公共 API 方法计数不作为顶部入口或完整能力验收计数。

| 固定来源 | 可观察契约 |
| --- | --- |
| `packages/docs/src/facade/f-document-paragraph.ts` | 段落句柄每次按唯一 `paragraphId` 重读；`getSegmentId/getInfo/getRange/findText/findAllText/isListItem/isTask/setTaskChecked/remove`；搜索是 escaped literal Unicode RegExp，默认区分大小写，occurrence 为非负整数 |
| `packages/docs/src/facade/f-document.ts` | `findParagraphByText/findParagraphs(query.segmentId)/insertParagraph/appendParagraph/deleteRange`；插入独立 CR 段，尾部 CR/LF 受保护，范围删除不替换交互选区 |
| `packages/docs/src/facade/utils.ts` 的 `replaceBodyRange` | 复用 InsertTextCommand，`noNeedSetTextRange:true` / `textRanges:[]` / `isEditing:false` |
| `packages/docs/src/commands/commands/core-editing.command.ts` | `BuildTextUtils.selection.delete`；独立清理删除区绘图及 resources |
| `packages/core/src/docs/data-model/text-x/build-utils/text-x-utils.ts` | 跨越部分高级块 / 多栏边界时保护 sentinel，保留存活容器最后必需段落 / 分节标记；显式完整结构选择整体删除 |
| `packages/docs/src/facade/__tests__/f-document-paragraph.spec.ts` | 插入后旧句柄仍指向原段；重复文本靠 ID 区分；删除句柄失效；继承清单只写 direct listType；Unicode/segment 搜索；BLOCK_END 后插入不进入前代码块 |
| `packages/docs/src/facade/__tests__/f-document.spec.ts` | body / header 的绘图原子删除、资源清理和撤销重做；最终 CR/LF 保留 |

本地实现：

- [document-paragraph-actions.ts](../../packages/office-studio/src/api/document-paragraph-actions.ts) 实现稳定段落重读、当前 raw paragraph / paragraphIndex、literal `gu/giu` 搜索、列表 / 清单状态与 API 委派。主任务的 `facade.ts` 已接 10 个段落方法（含扩展 getInfo）及 5 个文档方法（含修正 append），另修正 query.segmentId；这些计数仅描述本批 API 触点。
- [document-paragraph-mutations.ts](../../packages/office-studio/src/features/document/services/document-paragraph-mutations.ts) 直接在实际 body / cell / story 容器独立插删，插入不重分配任何原段落 / 运行 ID；删除非末段使其句柄失效，最后保护 CR 的段落仅清空内容。复用字段、批注、脚注和 SDT 的结构协调。
- [document-body-paragraph.ts](../../packages/office-studio/src/api/document-body-paragraph.ts) 保留 sparse direct bullet，导入时记录可核对的 resolved baseline；任务赋值只改变 direct listType，未变的 listId / nestingLevel 继续继承。局部重编号或列表身份变化使 baseline 失效，按当前实际列表写出；checked 同值不建历史。
- [document-public-delete.ts](../../packages/office-studio/src/api/document-public-delete.ts) 对公开 UTF-16 坐标执行范围 clamp、终端 CR/LF 保护、完整结构识别、partial sentinel 保护和容器必需 CR 保护；通过临时结构坐标映射回唯一领域树。
- [document-public-range-mutation.ts](../../packages/office-studio/src/features/document/services/document-public-range-mutation.ts) 组合文字裁剪、完整段落 / 表格 / 高级块 / 绘图删除、右侧 surviving CR 身份、零显示注释引用移除。新 `preserveEndParagraph` 只服务公开删除，不改变既有键盘左段合并契约。
- `document-body-{types,codec,write}.ts` 的 `structures` 是不保存的临时模型引用索引，不是另一套 DTO 或领域权威。`document-editor-commands.ts` 用既有 detached candidate、字段 / 图形 / ACL、SDT 值归一化和数据绑定同步形成一个历史事务；新本地命令 ID 是本项目适配，不冒称上游有同名 insert/remove/public-range 命令。
- [document-api-input-selection.ts](../../packages/office-studio/src/api/document-api-input-selection.ts) 在相同真实宿主上映射被裁剪文字、CR 合并和被删除段落邻近位置，恢复真实表格选区。无关 body / story / stored / linked source 保持原归属；被删除宿主返回无位置。legacy story 通过字段投影与真实段落转换，保留零长度 PAGE / DATE 前后对象位置及 UTF-16 合法边界。
- 主任务 `office-studio.ts` 只为四个 API 命令且明确 `preserveInputSelection:true` 保留交互 session / typing marks；不把 API 目标发布为 UI 光标，不创建或复活无效 session。input store 增加默认 false 的第六参数，允许明确同 story 内位置映射；旧调用保持原行为。

契约草稿：[document-paragraph-actions.contract.test.js](../../packages/office-studio/tests/document-paragraph-actions.contract.test.js)，17 条，覆盖 stable ID / duplicate text、Unicode casefold / UTF-16、blank append、无文本目标插入/绘图删除、BLOCK_END gap、继承清单、段落移除 stale handle、右侧 CR、partial code / cell 结构、完整表格 / 绘图及资源撤销重做、header query、caret / marks、无效 session、ACL / inline / block locks、绑定 peers、legacy story 映射。**均未运行**。

已执行静态检查：初版 14 个实现 / 草稿文件 TypeScript parser parseDiagnostics 为 0，218 个相对 import 源路径存在，未加载产品模块、未执行类型检查；后续补充需以最终批静态记录为准。限定 tracked diff 空白检查通过。草稿声明数仅作清点。

差异与待核实：

- 本地模型要求独立结构旁的文本段有合法 CR。删除与存活非文本结构相邻且无法同容器合并的 CR 时保留该边界；固定 TextX 可以暂时只保留 section sentinel，本地尚需按 Office 样本核实二者是否产生可见差异。
- fixed 内部 `deleteSelectionTextX(insertBody:null)` 对纯删除还有“全部内容只剩隐式 CR/LF 时扩展整结构”的分支；public facade 本身传空 insertBody（非 null）。当前按 facade 的显式选择实现完整结构删；不把其他键盘 deletion expansion 宣称为本 API 已覆盖。
- 任意 range-marker-only 删除的外壳语义、跨容器锁组合、临时绑定外壳完整移除后的 scalar 传播、零长度注释实体及 legacy 输入的真实浏览器行为需统一验证；无浏览器 / 文件 / 真实大样本证据不标验收。
- 全部 Pro 入口、权限、Office 原生写出、桌面独立重开、IME、焦点、双渲染后端与性能仍遵循完整目标；本批不缩减范围。

<a id="doc-permission-section-api-2026-12-04"></a>

<a id="doc-permission-section-api-2026-12-04--docs-公开权限与节对象-api"></a>
## Docs 公开权限与节对象 API

更新日期：2026-12-04。固定基线为 `E:\rust_test\univer` 的 v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。状态：**未验收**；实现与契约草稿已落盘，运行验证统一后置。

关联 DOC-02 / DOC-05 / DOC-22 与工作台权限、布局能力。新增常驻、扩展、溢出和上下文 UI 入口均为 **0**。AST 静态清点为：`FDocumentPermission` 6 个方法、`FDocumentObjectPermission` 3 个方法、`FDocumentSection` 23 个公开方法（不含 constructor/private），另接 5 个文档节入口；该方法数不能代替入口清点或功能验收。

| 固定来源 | 本批核实契约 |
| --- | --- |
| `packages/docs/src/facade/f-document-permission.ts` | 文档 Edit/Copy/Print/Export/Comment 点、只读切换、child object edit facade 与批策略结果；对象查询同时受文档和当前父级权限上限约束 |
| `packages/docs/src/services/permission/document-permission.ts` | `section/<segment>/<id>`、`paragraph/<segment>/<id>`、`entity/<segment>/<type>/<id>` 编码；组件 URI 编码，不按原始 ID 的 slash 分割 |
| `packages/docs/src/services/permission/document-permission-resolver.ts` | 按当前段落、表格、story、note reference 与节解析父级；note 权限跟随其引用，linked header/footer 受所有真实引用节的上限约束 |
| `packages/docs/src/commands/commands/set-document-permission.command.ts` / `set-document-permissions.command.ts` | 子对象仅 Edit；all/owner/members；null 删除策略恢复继承；既有协作成员，不发送邀请 |
| `packages/core/src/services/permission/object-permission.service.ts` | 上游 Authz 可逐对象部分成功、refreshError 与写入结果分开；本项目不依赖该远端服务 |
| `packages/docs/src/facade/f-document-section.ts` | stable terminating sectionId、当前 index、explicit config/columns/page setup、nominal effective geometry、23 个公开方法、六种 header/footer reference 与 link、final descriptor 不可删除 |
| `packages/docs/src/facade/f-document.ts` | `getSections/getSection/getSectionAt/insertSectionBreak/insertColumnBreak`；Modern 返回无节，Traditional-only 编辑受 flavor 限制；nextSectionType 与插入同一次历史 |
| `packages/docs/src/commands/commands/update-document-section.command.ts` | 更新公开 descriptors；插入单个 SECTION_BREAK token，不额外插 CR；完整保留后节 descriptor 身份，顶层结构起点可插入、表格/高级块内部不可插入；remove 删除非末节的 terminator |
| `packages/docs/src/utils/section-columns.ts` | 几何单位为 96-DPI px，effective page/content size 是静态模型查询，不是假定物理分页结果 |

权限实现：

- [document-permission.ts](../../packages/office-studio/src/api/document-permission.ts) 注册固定公开命令 `doc.command.set-permission` / `doc.command.set-permissions`，公共 facade 复用本项目唯一 `DocumentPermissionRule` 与管理员历史事务。all/owner/members 转为既有规则的 allow/deny 与新增可选 `exceptUserIds`，没有第二份 policy 权威。
- owner 使用本地 `permissionAdminUserId`；members 必须来自 `bindDocumentPermissionMembers` 的实际 Unit 名册或模型 `documentCollaborators`，验证 collaborator ID / subject userID / role，不把在线 presence 当完整成员表。
- [document-permission-objects.ts](../../packages/office-studio/src/api/document-permission-objects.ts) 每次读取和写入重新解析 segment、真实树、节、对象与父级。段落、section、drawing/table/block、shape/chart、SDT 和 bookmark 必须存在且属于指定宿主。实体和段落继续使用全局唯一领域 ID；公开路径负责稳定身份与 segment 校验。
- [document-permissions.ts](../../packages/office-studio/src/features/document/permissions/document-permissions.ts) 仍为编辑、菜单、API、保存前检查的唯一解析器；新增 exceptUserIds 过滤、严格规则输入校验、canonical 宿主对象别名与公开 sectionId alias。普通段落编辑、内联绘图、表格、story 和 note 使用真实权限目标。
- snapshot 读入、保存、UI 规则 normalize 和命令复制保留 exceptUserIds。主任务接 FDocument/FDocumentParagraph/FDocumentSection 权限 getter 与 BeforeCommandExecute guard，并将 Copy 点接到既有 `assertCanCopyContent` 权限权威。
- 本地批更新在确认全部目标 / 策略后单次提交，返回 `succeeded` / `failed:[]`。与上游远端逐对象 Authz 的差异是**本项目本地事务原子提交**；没有远端写入与回读，因此不制造部分成功或 refreshError，也不宣称外部登录授权已经实现。

节实现：

- [document-section-facade.ts](../../packages/office-studio/src/api/document-section-facade.ts) 实现 23 个方法及文档节遍历 / 插入适配，显式配置与 effective geometry 分开查询，段落、节和页眉页脚句柄按稳定 ID 重读。
- [document-section-commands.ts](../../packages/office-studio/src/api/document-section-commands.ts) 使用本地适配命令 `doc.command.section-api`，保留其与固定命令 ID 的差异。复用现有 `documentToPublicSnapshot` / `documentFromPublicInput` 与正文解析桥，真实变换 section/column token、paragraph/field/SDT/structure 坐标、references 与资源；没有另建节树。
- 公开节 descriptor 表示前节终点，本地 break block 表示后节起点；[document-public-section-id.ts](../../packages/office-studio/src/features/document/model/document-public-section-id.ts) 明确两者映射。decoder 处理公开 sectionId 恰为本地虚拟 `first` 或与 paragraph ID 同名的情况，为引入块保留独立可重开的 local ID 与 public alias。
- 复用已有 `univerBodyParagraphSource.terminated:false` 表达 section/column token 前未终止文本，不为中间插入分节额外制造 CR。公开段落查询仅返回有真实 CR descriptor 的段落。
- geometry 更新在读入候选后通过现有 `documentEffectiveSectionSetup` 检查正 content area 与栏宽；权限检查包含当前公开节与变更真实块；原有 block SDT、story locks、comments 与字段桥在同一 detached candidate 检查。
- Header/footer 的 default/first/even 三种 header 与三种 footer 都按真实资源 ID 创建、链接与取消链接；独立副本经现有公开内容认领 / ID 重映射桥进入模型，保留正文和其他 story。最终节不可 remove；已有后节句柄在前节被删除或插入后仍按 public ID 定位。

契约草稿均**未运行**：

- [document-permission-facade.contract.test.js](../../packages/office-studio/tests/document-permission-facade.contract.test.js)：8 条，覆盖真实编辑命令拒绝、文档/对象上限、管理员历史、输出/批注点、members/owner、sparse exclusions 保存重开、null 恢复继承、既有 deny 上限、非法 batch/member/admin/segment、当前 section 父级、BeforeCommandExecute reentry。
- [document-section-facade.contract.test.js](../../packages/office-studio/tests/document-section-facade.contract.test.js)：10 条，覆盖 detached 描述、explicit/effective geometry、columns/history/save/reopen、中间插入无 CR、前后 sectionId 稳定、remove/undo/redo、六 variant 创建/link/unlink、顶层结构边界、flavor/invalid geometry、legacy0/public0一致性、隐藏story view deny、真实 section policy 与 stale command 拒绝。
- 同批段落草稿 17 条，见[段落专题](#doc-paragraph-api-2026-12-04)。三份合计 35 条，不是测试通过数量；后续属性/水平线另 8 条见[该批专题](#doc-document-properties-rule-api-2026-12-04)。

已运行仅静态 parser/import 检查：截至该批中间记录 28 个 Docs 实现/草稿文件 parseDiagnostics 为 0，363 个相对 import 路径存在，三草稿当时声明数为 32；随后补 1 个无文本目标草稿，最终数以末批静态记录为准。未加载产品模块、未执行类型检查、构建、Rust/WASM、测试或 dev。

待核实与真实剩余差异：

- 本地管理员身份与成员名册是现有本项目权限边界，不代表已接远端身份认证、跨设备 Authz 回读、邀请或网关策略；对应协作服务按完整目标继续验收。
- Shared linked header 的所有节上限、note reference 移动、源 public/local section alias 在复杂 Office 样本下仍需实测；不以静态 target 集合推断所有交互闭环已通过。
- 本地栏数沿既有几何预算最多 45，栏宽要求正数；上游 `setColumnProperties` 的输入允许零栏宽再由布局决定。本项目对零栏宽的兼容需后续按实际 Office/固定样本明确。
- 本批 snapshot bridge 是可观察契约适配，复杂 field/SDT/comment/shape/chart/嵌入资源、linked/unlinked story 的锁组合、临时绑定 scalar 与输入 session 仍需真实回归；不宣称原生 Office 完整往返、真实双渲染、IME、焦点和性能已达标。
- 文档级 flavor/getHeaderFooterOptions/ensurePageHeader/Footer 与 insertHorizontalRule 公共 facade 已在[后续源序批次](#doc-document-properties-rule-api-2026-12-04)接线，仍未验收。
- 所有 Pro 能力维持完整目标与统一验收标准，没有因本批未验收缩减最终范围。

<a id="doc-document-properties-rule-api-2026-12-04"></a>

<a id="doc-document-properties-rule-api-2026-12-04--docs-文档属性页眉页脚与水平线-api"></a>
## Docs 文档属性、页眉页脚与水平线 API

更新日期：2026-12-04。固定基线 `E:\rust_test\univer` v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。状态：**未验收**；本批仅实现、契约草稿和静态检查，所有运行验证继续后置。

本批新增常驻 / 扩展 / 溢出 / 上下文 UI 入口均为 **0**。只接 8 个固定文档公开方法：`getDocumentFlavor/isTraditional/isModern/ensurePageHeader/ensurePageFooter/getHeaderFooterOptions/setHeaderFooterOptions/insertHorizontalRule`。它们不替代[全入口清点](TOP-RIBBON-PARITY-CHECKLIST-2026-11-21.md)或完整 Pro 实现验收。

固定来源：

- `packages/docs/src/facade/f-document.ts` 的 flavor 三个方法：公共 UNSPECIFIED=0 / TRADITIONAL=1 / MODERN=2；false isModern 不等于 traditional。
- 同文件 `_getHeaderFooterCreateInfo`：页索引 0 且开启 useFirstPageHeaderFooter 选 first；其余按物理序号偶数且 evenAndOddHeaders 开启选 even；否则 default。ensure 返回真实 header/footer segment，已有资源不重复建历史。文档级 HF 允许 Unspecified，Modern 拒绝。
- 同文件 `getHeaderFooterOptions/setHeaderFooterOptions`：marginHeader/marginFooter 使用 px，选项为 BooleanNumber；通过真实 header/footer 命令修改现有模型。
- 同文件 `insertHorizontalRule`：一次插入一个 CR，带新的 paragraphId 及 borderBottom，返回可查询/修改/移除的真实 FDocumentParagraph。默认 width 1 pt / padding 5 pt / color #CDD0D8 / SOLID。
- `packages/docs/src/facade/utils.ts` 的 `replaceBodyRange`：noNeedSetTextRange=true，API 编辑不强制抢占 interactive selection。
- `packages/docs/src/facade/f-document-paragraph.ts`：paragraphId 属于 surviving CR；中间插入新 CR 时新段拥有左侧 prefix，原句柄继续指向右侧 suffix。

实际实现：

- [document-document-properties.ts](../../packages/office-studio/src/api/document-document-properties.ts) 与 [document-public-flavor.ts](../../packages/office-studio/src/features/document/model/document-public-flavor.ts) 统一 flavor 判定，复用现有 legacy project0 与 explicit public0 的区别。节查询/节命令同样使用该函数，避免 isTraditional 为 true 而 getSections 返回空。
- 文档级 HF 复用上一批 `doc.command.section-api` 与现有 snapshot/body 解析写出桥，仅为 fixed 的 Unspecified legacy 场景开启明确标志；Modern 保持公开契约拒绝。default/first/even 三种 header 与三种 footer 都是可由段落 API 编辑、保存和重开的真实 segment。
- 节查询、header options 和 ensure 的读取先检查既有 `assertDocumentSnapshotViewPermission`，覆盖隐藏 first/even story 和 note 资源，不从 getModel 暴露未授权辅助内容。snapshot 权限集合新增公开 sectionId alias，空节也受 view 约束。
- [document-horizontal-rule-api.ts](../../packages/office-studio/src/api/document-horizontal-rule-api.ts) 将公开 offset 定位到实际段落或 table/structured gap，使用本地 `doc.command.insert-public-rule` 适配命令。命令 ID 与固定 insert-text 内部路径不同，保留该差异。
- [document-horizontal-rule-api.ts 服务](../../packages/office-studio/src/features/document/services/document-horizontal-rule-api.ts) 与既有 text replacement 在单个候选内插入带边框的 CR，左 prefix 取新 ID，右 CR / 原 paragraphId 保留；字段、书签、SDT 和批注用现有真实范围变换，真实结构 gap 则独立插入段落。
- 水平线保持普通段落 + borderBottom，`documentPublicHorizontalRule` provenance 仅阻止空段被 decoder 变成不可由段落 API 读取的旧 divider block。空段仍可编辑/删除，Canvas 复用已有五边段落边框布局与绘制，不新增边框权威或空操作按钮。
- 主任务共享 `office-studio.ts` 扩展 preserveApiInput 到该明确 API 命令。独立输入 helper 根据插入点把原选区映射到左 prefix / 右 suffix，保留 typing marks；空模型命令 envelope 使用瞬时占位选择，实际插入服务仍创建真实段落，不创建无效 input session。
- 本批静态顺带修正 section `setColumnProperties([])` 的单栏表示，清空列定义不会从保留的 document style 恢复旧多栏；explicit/equal/single 来源在查询时保持不同含义。

契约草稿 [document-properties-rule-api.contract.test.js](../../packages/office-studio/tests/document-properties-rule-api.contract.test.js) 8 条，覆盖三种 flavor、六 HF variant / 重复 ensure / 历史 / 保存重开、Unspecified/Modern 区别、空边框段落真实返回/移除/布局调用、中间 CR 的 prefix/suffix 身份、caret/marks、header owner 与 footer/body 保留、非法 border 与内容锁原子拒绝。**均未运行**。

节草稿另新增 2 条：legacy local0 与 explicit public0 的一致查询、隐藏 story view deny 对 section/header getters 的约束。当前四份草稿总计 43 条（paragraph17 + permission8 + section10 + properties8），是静态声明计数，不是通过数量。

真实剩余差异与待验收：

- 参数与模型转换尚未运行类型检查、单元 / 合同 / 浏览器、Rust/WASM、前端构建、Office 原生样本或性能基准；当前不声称真实 Canvas 已可见、完整 IME、焦点、双渲染、文件保真或性能达标。
- 复杂 SDT / 跨段 field / 零显示注释引用 / data binding peers 与水平线拆段的组合需统一验收，不能凭插入按钮或 getBody 字段推断完成。
- `getCustomBlockLayout` 固定源码只是 customBlocks 的 `{blockId,startIndex,index}` 模型序查询，已交主任务最小接线；不应把它当 physical layout。`getDocumentDataModel` 返回上游内部类，本项目实际域模型/公共桥尚非该内部类的兼容实现；Facade dispose 的资源生命周期也需后续统一补齐，不能虚报固定 FDocument 全部接口完成。
- 与[段落专题](#doc-paragraph-api-2026-12-04)、[权限/节专题](#doc-permission-section-api-2026-12-04)中的差异和未核实项共同保留；所有 Docs 与 Pro 范围仍按完整目标推进。

<a id="doc-public-text-api-2026-12-04"></a>

<a id="doc-public-text-api-2026-12-04--docs-公开文本与范围替换闭环"></a>
## Docs 公开文本与范围替换闭环

更新日期：2026-12-04。固定源码 `E:\rust_test\univer` v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。状态：**未验收**；实现、契约草稿和静态语法 / 引用检查已落盘，运行验证统一后置。

新增常驻 / 扩展 / 溢出 / 上下文 UI 入口均为 **0**。本批修正 5 个既有公共方法的实际路径：FDocument.insertText、项目扩展 replaceRange、FDocumentParagraph.setText/appendText、FDocumentTextRange.setText；不将方法数量当作顶部清点或完整功能验收。

固定来源与差异：

- `packages/docs/src/facade/f-document.ts:insertText`、`f-document-paragraph.ts:setText/appendText`、`f-document-text-range.ts:setText` 均调用 `facade/utils.ts:replaceBodyRange`，使用真实公开 `body.dataStream` UTF-16 坐标。
- `utils.ts:buildPlainTextInsertBody` 把 CRLF / LF / CR 归一为 CR，每个新 CR 生成独立 paragraphId；当前右侧 surviving CR 仍保留原 paragraphId。
- `utils.ts:replaceBodyRange` 派发固定 `doc.command.insert-text`，`noNeedSetTextRange:true/textRanges:[]/isEditing:false`。本项目复用唯一领域编辑引擎，使用本地适配命令 `doc.command.replace-public-range`；**事件/命令 ID 与上游不同**，不宣称外部 event ID 完全兼容。
- `packages/docs/src/commands/commands/core-editing.command.ts` 经 `BuildTextUtils.selection.delete` 清理选择内绘图实体；公开范围不受本地旧 synthetic flatten 的“跨 cell / 非文本块永久拒绝”限制。
- structural sentinel 与容器必需 CR 行为继续参照[段落范围专题](#doc-paragraph-api-2026-12-04)中的固定 TextX 规则。

实际实现：

- [document-public-text.ts](../../packages/office-studio/src/api/document-public-text.ts) 将公开 body 坐标解析成一次性 deletion plan 与真实 point / beforeBlockId / afterBlockId，提前生成新 CR IDs。完整结构被选择删除时，插入点映射到存活真实文本边界，不回退文档首光标。
- [document-public-text-mutation.ts](../../packages/office-studio/src/features/document/services/document-public-text-mutation.ts) 在同一个 detached candidate 内组合范围删除和 plain text 插入，共用现有权限、内容锁、字段、书签、SDT、批注、note / drawing 协调、binding peers、历史与保存链。
- [document-text-replacement.ts](../../packages/office-studio/src/features/document/services/document-text-replacement.ts) 的公开 CR 插入分支支持多段：new CR 之前的 prefix / 中间段获得新 ID，最后 suffix 仍用原 paragraphId。正常键盘 Enter、交互 typing overrides 与本地命令语义保持独立；空列表的“再次 Enter 退出列表”不会误吞 API 的新 CR。
- table / 高级块边界可放入独立正文；没有 CR 的 plain suffix 使用已有 `univerBodyParagraphSource.terminated:false` 表达，不把 raw text 强塞进表格或靠额外 CR 改写公开内容。
- [document-api-input-selection.ts](../../packages/office-studio/src/api/document-api-input-selection.ts) 在原位置上先映射删除、再映射插入，避免把中间 offset 提前 clamp 到较短后文；multiline 后保留原 suffix ID，prefix 输入位置迁移到新真实段。主任务 `office-studio.ts` 已将该 API command 加入明确 preserveInputSelection 分支。
- 主任务 FDocument.insertText/replaceRange 接线统一调用该叶子，Paragraph/TextRange 继续共用它。FDocument 的 getCustomBlockLayout 已由主任务按固定纯模型序语义接线，不表示物理排版。

契约草稿 [document-public-text.contract.test.js](../../packages/office-studio/tests/document-public-text.contract.test.js) 当前 15 条，前 10 条覆盖多种换行/new CR IDs、setText/appendText 右侧 ID、跨段原子替换、caret/marks、表格前未终止文本、BLOCK_END gap、完整表格替换插入位置、header owner / undo / save/reopen、锁与 UTF-16 原子拒绝、BeforeCommandExecute reentry；追加 5 条覆盖下述注释资源闭环。**全部未运行**。

旧草稿语义同步：`document-input-session.contract.test.js` 的 CJK pending override 用例改走真实 interactive command；跨 cell 用例改为清选中文本并保 grid，包含 image token 的公开 range 改为删除真实图并保右侧段；facade stale BeforeCommandExecute 观察本地适配命令。`document-paragraph-public-style.contract.test.js` stale handle 改为被删除 CR 的左段 a，右段 b 按固定 surviving CR 应存活。修改依据是固定模型行为，未运行任何测试来“调通过”。

静态记录：外部 checkpoint 已提交前批 35 个 Docs 文件；本批此前 parser/import 清点为 10 个在改 Docs TS/JS、147 个相对 import，错误 0，其中 touched 旧脚本声明共 56（不是新增测试数量）。本脚本现 15 条，与前四份新草稿 43 合计 **58 条新草稿**。注释续修后的限定语法、引用、链接和 diff 结果在下文单列，不继承旧计数。未加载产品模块、未执行类型检查、构建、Rust/WASM、测试或 dev。

<a id="doc-public-text-api-2026-12-04--独立故事区中的注释引用删除与回收"></a>
### 独立故事区中的注释引用删除与回收

静态追踪发现 `documentModelForBlockHost` 刻意不带全局 footnotes/endnotes；旧 public plan 对零显示 run 调用 `deleteDocumentNote(scoped, ...)` 会直接返回 false，而正常引用删除后的资源回收也只看到局部树。因此“复用 note 协调”的既有概括不足以证明该链路完整，此次补真实实现。

- [document-public-range-mutation.ts](../../packages/office-studio/src/features/document/services/document-public-range-mutation.ts) 按真实 run ID 和 note identity 删除选中的空实体。移除前计算 source/future note reference ranks，共用 SDT、字段/书签和批注的既有变换，保留没有选择的相邻引用，清理祖先 HTML 缓存。局部树不直接处置全局 note body。
- [document-editor-commands.ts](../../packages/office-studio/src/api/document-editor-commands.ts) 在 host 应用回完整 detached candidate 后，先使用原模型的 `removeDeletedDocumentRepeatingNoteScopes` 检查被删除 note body、嵌套 note、SDT 和字段锁并回收所属 anchors，再调用 `reconcileDocumentNotesAfterStructure` 更新实际 reference ownership 与编号，随后才进入控件值/binding/事务发布。完整提交仍使用既有 `documentNoteMutationPermissionTargets` 检查 note entity、故事区和段落权限。
- 补丁覆盖五个既有 public structural IDs：insert/remove paragraph、delete-public-range、insert-public-rule、replace-public-range；不新增 UI 根入口、公开保存 DTO 或 Worker/WASM 协议。该工作属于 DOC-01/03/08/11/12 与 COMMON-05/06 的领域事务协调，复用现有树与范围引擎，无新增计算权威。
- 追加五条契约草稿分别覆盖：页眉空引用及嵌套 scope/SDT/批注清理与 undo/redo/save/reopen；普通页眉引用替换；note host 内空嵌套引用及相邻字段 ranks；note/嵌套 story/content control/被删除 note 字段锁的原子拒绝；note entity edit deny。参数化循环不额外计为声明数；真实运行、Office、IME、焦点和复杂媒体/权限样本仍未验收。

本次续修静态结果：10 个 Docs TS/JS、156 个相对 import、8 个本专题本地链接、15 个 public-text 草稿声明，parser / 路径 / 链接错误 0；限定 tracked `git diff --check` 退出 0。仅使用 TypeScript parser 读取语法和导入字符串，没有执行产品模块或草稿。

仍需完整目标内后续实现 / 验收：

- 本地事件 ID 和固定 insert-text 的公共路由差异，若最终要求完全兼容 event observers，应在统一命令路由适配，不应复制另一文本引擎或悄悄冒称兼容。
- 仅选择 range-marker wrapper / 任意未建模自定义范围的外壳语义、跨容器复杂字段、临时绑定 scalar 来源、零显示实体和 mixed native resources 必须通过统一实际样本检查；不把 DTO 存在视为真实交互闭环已通过。
- `getDocumentDataModel` 的内部类兼容及 Facade dispose 生命周期仍待后续；浏览器、Office 往返、IME、焦点、双渲染、Worker/WASM 和真实性能指标均未验收。
- 完整 Sheets / Docs / Pro 与既有所有 feature IDs 继续维持目标，不因当前草稿后置而缩减范围。
