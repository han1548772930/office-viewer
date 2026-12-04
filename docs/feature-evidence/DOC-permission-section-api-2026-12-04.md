# Docs 公开权限与节对象 API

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
- 同批段落草稿 17 条，见[段落专题](DOC-paragraph-api-2026-12-04.md)。三份合计 35 条，不是测试通过数量；后续属性/水平线另 8 条见[该批专题](DOC-document-properties-rule-api-2026-12-04.md)。

已运行仅静态 parser/import 检查：截至该批中间记录 28 个 Docs 实现/草稿文件 parseDiagnostics 为 0，363 个相对 import 路径存在，三草稿当时声明数为 32；随后补 1 个无文本目标草稿，最终数以末批静态记录为准。未加载产品模块、未执行类型检查、构建、Rust/WASM、测试或 dev。

待核实与真实剩余差异：

- 本地管理员身份与成员名册是现有本项目权限边界，不代表已接远端身份认证、跨设备 Authz 回读、邀请或网关策略；对应协作服务按完整目标继续验收。
- Shared linked header 的所有节上限、note reference 移动、源 public/local section alias 在复杂 Office 样本下仍需实测；不以静态 target 集合推断所有交互闭环已通过。
- 本地栏数沿既有几何预算最多 45，栏宽要求正数；上游 `setColumnProperties` 的输入允许零栏宽再由布局决定。本项目对零栏宽的兼容需后续按实际 Office/固定样本明确。
- 本批 snapshot bridge 是可观察契约适配，复杂 field/SDT/comment/shape/chart/嵌入资源、linked/unlinked story 的锁组合、临时绑定 scalar 与输入 session 仍需真实回归；不宣称原生 Office 完整往返、真实双渲染、IME、焦点和性能已达标。
- 文档级 flavor/getHeaderFooterOptions/ensurePageHeader/Footer 与 insertHorizontalRule 公共 facade 已在[后续源序批次](DOC-document-properties-rule-api-2026-12-04.md)接线，仍未验收。
- 所有 Pro 能力维持完整目标与统一验收标准，没有因本批未验收缩减最终范围。
