# Docs 文档属性、页眉页脚与水平线 API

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
- 与[段落专题](DOC-paragraph-api-2026-12-04.md)、[权限/节专题](DOC-permission-section-api-2026-12-04.md)中的差异和未核实项共同保留；所有 Docs 与 Pro 范围仍按完整目标推进。
