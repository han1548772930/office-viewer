# Docs 稳定段落 API 与范围删除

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
