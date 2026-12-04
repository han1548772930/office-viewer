# Docs 公开文本与范围替换闭环

更新日期：2026-12-04。固定源码 `E:\rust_test\univer` v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。状态：**未验收**；实现、契约草稿和静态语法 / 引用检查已落盘，运行验证统一后置。

新增常驻 / 扩展 / 溢出 / 上下文 UI 入口均为 **0**。本批修正 5 个既有公共方法的实际路径：FDocument.insertText、项目扩展 replaceRange、FDocumentParagraph.setText/appendText、FDocumentTextRange.setText；不将方法数量当作顶部清点或完整功能验收。

固定来源与差异：

- `packages/docs/src/facade/f-document.ts:insertText`、`f-document-paragraph.ts:setText/appendText`、`f-document-text-range.ts:setText` 均调用 `facade/utils.ts:replaceBodyRange`，使用真实公开 `body.dataStream` UTF-16 坐标。
- `utils.ts:buildPlainTextInsertBody` 把 CRLF / LF / CR 归一为 CR，每个新 CR 生成独立 paragraphId；当前右侧 surviving CR 仍保留原 paragraphId。
- `utils.ts:replaceBodyRange` 派发固定 `doc.command.insert-text`，`noNeedSetTextRange:true/textRanges:[]/isEditing:false`。本项目复用唯一领域编辑引擎，使用本地适配命令 `doc.command.replace-public-range`；**事件/命令 ID 与上游不同**，不宣称外部 event ID 完全兼容。
- `packages/docs/src/commands/commands/core-editing.command.ts` 经 `BuildTextUtils.selection.delete` 清理选择内绘图实体；公开范围不受本地旧 synthetic flatten 的“跨 cell / 非文本块永久拒绝”限制。
- structural sentinel 与容器必需 CR 行为继续参照[段落范围专题](DOC-paragraph-api-2026-12-04.md)中的固定 TextX 规则。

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

## 独立故事区中的注释引用删除与回收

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
