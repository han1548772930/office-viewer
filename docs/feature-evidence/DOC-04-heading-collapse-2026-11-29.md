# DOC-04 现代文档标题折叠

日期：2026-11-29 / Asia/Shanghai。状态：**已落盘、未验收**。复用既有大纲、目录和输入/历史实现，完整 Docs / Sheets / Pro 目标保持不变。后续[原生 DOCX 折叠属性映射](DOC-04-22-native-heading-collapse-2026-11-29.md)已补作者 flag 的 Rust 解析/写出与未运行草稿；该进度与本文初批快照分开。

## 固定源码与入口清点

参考 `E:\rust_test\univer`，Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。该能力实际位于 docs / docs-ui / engine-render；没有独立的 `docs-heading-collapse` 包，不能以包名或缺少该目录判断功能不存在。

| 来源 | 已核实契约 |
| --- | --- |
| [set-heading-collapsed.command.ts](../../../univer/packages/docs/src/commands/commands/set-heading-collapsed.command.ts) | `doc.command.set-heading-collapsed`，参数 `{unitId, paragraphId, collapsed}`；只适用 MODERN，真实唯一段落、非空可折叠范围、外层可见与目标权限判断；布尔元数据进入 RichTextEditingMutation 与内容历史。隐藏当前选择时迁回标题段尾。 |
| [heading-sections.ts](../../../univer/packages/engine-render/src/components/docs/view-model/heading-sections.ts) | Heading 1–5，以后一个同级/更高级标题或独立流末尾为边界；表格单元格和现代栏独立；保留嵌套折叠状态。 |
| [heading-sections.spec.ts](../../../univer/packages/engine-render/src/components/docs/view-model/__tests__/heading-sections.spec.ts) | 子状态、独立栏、继承样式/直接正文覆盖、传统模式与非标题 flag 不生效。 |
| [doc-heading-collapse.service.ts](../../../univer/packages/docs-ui/src/services/doc-heading-collapse.service.ts) | 只在现代正文可见且有内容的标题旁挂载控件；隐藏选区归一到外层可见标题，激活后归还编辑器焦点。 |
| [heading-collapse-shape.ts](../../../univer/packages/docs-ui/src/views/heading-collapse-shape.ts) | 上游 Canvas 控件宽 24 / 高 28、位于首行左侧，折叠向右/展开向下，hover 提示延迟 500ms；滚动/缩放/离开重置临时状态。 |
| [break-line.command.ts](../../../univer/packages/docs-ui/src/commands/commands/break-line.command.ts)、[doc-delete.command.ts](../../../univer/packages/docs-ui/src/commands/commands/doc-delete.command.ts) | 折叠标题 Enter 先展开再拆段；边界 Backspace/Delete 优先展开隐藏内容，避免直接删除不可见相邻段落。 |
| [set-heading-collapsed.command.spec.ts](../../../univer/packages/docs/src/commands/commands/__tests__/set-heading-collapsed.command.spec.ts) | 快照、子级状态、undo/redo、文字不变与远端 mutation 场景；本项目无实际协作服务验收，不由这些源测试推断本地多人功能。 |

本批常驻 Ribbon、插件扩展 Ribbon、上下文 Ribbon、溢出根和菜单叶增量均 **0**；新增的是动态正文覆盖控件：每个当前可见且有折叠内容的标题 1 个。页面中实际个数随文档/滚动/折叠变化，不能固定成 Ribbon 数量或功能完成总数。固定命令 1，按钮/鼠标/键盘/API 共用它；19 locale 的 collapse/expand 标签来自固定 docs-ui locale。

## 已落盘的真实链路

- [heading-collapse.ts](../../packages/office-studio/src/features/document/headings/heading-collapse.ts) 以既有 `metadata.headingCollapsed` 为持久标志，读取现代模式和 Heading 1–5。构建独立流边界、唯一身份索引及隐藏内容到外层可见标题的映射；只投影布局需要的结构，不删除作者模型、不清子标题 flag、不复制所有文本/媒体。表格、续格、栏和结构容器保留独立内部流。普通文字或传统模式中的 flag 保留但无折叠效果。
- 同一纯模型提供可见 textTargets、隐藏选区归一、状态/权限/内容锁检查、命令 mutation。折叠选择覆盖的隐藏内容时迁回标题段尾；其他隐藏端点按外层可见标题归一。源正文、对象和子级标志保留，错误在 mutation 前拒绝。
- [document-layout.ts](../../packages/office-studio/src/features/document/layout/document-layout.ts) 在原 `layoutDocumentWithNotes` 前使用结构共享投影，正文/表格/图片/高级块实际不进入隐藏区的布局绘制与命中；[document-note-layout.ts](../../packages/office-studio/src/features/document/layout/document-note-layout.ts) 可接作者模型的编号 marker map，折叠不会让后续可见编号被重新从 1 计数。派生布局不成为第二份持久文档模型。
- [document-commands.ts](../../packages/office-studio/src/features/document/commands/document-commands.ts) 接固定命令以及 Enter/边界删除行为。Enter 的展开和拆段在同一候选事务中完成；单次边界删除只展开而不删除隐藏文字。与固定内部多次 mutation 编排不同，本地保留一次用户操作的原子性和源内容保护。
- 新 [document-heading-commands.ts](../../packages/office-studio/src/api/document-heading-commands.ts) 接固定 flat 参数；无效模式、缺失/重复/隐藏/空标题、权限/锁或幂等请求返回 false。typed 显式请求继续走原文档命令、版本、权限及错误契约。[FDocument.setHeadingCollapsed](../../packages/office-studio/src/api/facade.ts) 复用同一个注册，不能绕过只读。主任务在 [office-studio.ts](../../packages/office-studio/src/api/office-studio.ts) 的文档方法区接注册/BeforeCommand owner guard 与统一内容历史。
- [document-input-commands.ts](../../packages/office-studio/src/api/document-input-commands.ts) 和 [document-input-store.ts](../../packages/office-studio/src/features/document/stores/document-input-store.ts) 在公开选区/模型重排时归一不可见正文位置。不存在的输入会话不因折叠被制造；独立 story/辅助内容输入保持原作用域。折叠的内容历史通过 [document-history-cache.ts](../../packages/office-studio/src/features/document/services/document-history-cache.ts) 可选 afterPublish 回调恢复 undo 前隐藏选区、redo 后标题选区；默认调用及 TOC retained pair/amend/字段缓存 rebase 责任保持。
- [DocumentHeadingCollapseOverlay.vue](../../packages/office-studio/src/components/document/DocumentHeadingCollapseOverlay.vue) 使用 **antdv-next Button / Tooltip**，沿用 ConfigProvider 主题、禁用/hover/focus。位置复用 Canvas 首行/表格裁剪/缩放/视口，控件基准 24×28，提示延迟 0.5 秒。按钮用 Lucide 方向图标，与上游手绘三角像素不同；这是可替换 UI 的项目技术选择。按下捕获源模型/输入代次，点击前重新核实；组字、失活、拖动离开或模型变化拒绝旧操作。Enter/Space 激活使用同命令。
- [DocumentCanvasViewport.vue](../../packages/office-studio/src/components/document/DocumentCanvasViewport.vue) 实际装配覆盖层；可见方向/文首文尾和 Ctrl+A 使用可见目标，隐藏文字仍保留在作者模型与保存数据中。[DocumentWorkbench.vue](../../packages/office-studio/src/components/DocumentWorkbench.vue) 在 standalone/公共模型更新和大纲导航时归一隐藏位置；输入/IME/权限与焦点恢复复用现有链路，工具栏根数量不变。
- [locales.ts](../../packages/office-studio/src/features/document/headings/locales.ts) 提供固定 19 locale 的两个标签，仅在 [office-i18n.ts](../../packages/office-studio/src/i18n/office-i18n.ts) 加 feature import / messages spread。公开 snapshot 原有 `document-body-paragraph.ts` 读写 `headingCollapsed`，本批复用该契约；内部保存和公开 JSON 重开保留完整隐藏段落及 flag。

本批计算仍在 TypeScript 的模型/布局域；没有新增 Worker/WASM 协议、网络服务或第二套权威历史。没有实测性能、长文档主线程耗时、内存或两后端证据，不作优化达标声明。

## 同日大纲续项：Title、嵌套段落与主题

固定来源为 [DocSideMenu.tsx](../../../univer/packages/docs-ui/src/views/DocSideMenu.tsx) 的 `headingParagraphs`、`paragraphMenus`、`menus`、`findActiveHeading` 和 `handleClick`，以及 [SideMenu.tsx](../../../univer/packages/docs-ui/src/views/SideMenu.tsx)。上游读取完整正文 paragraphs，排除 NORMAL_TEXT / SUBTITLE；真实 TITLE 存在时不用文档名称再造一项。滚动优先选可见标题，再回溯到首个可见段落之前的标题；点击使用真实 paragraph bound。标题来源、虚拟标题和嵌套地址分别核对，不能只按标题文字证明导航完整。

本次生产修改为四份：

- [document-outline.ts](../../packages/office-studio/src/features/document/services/document-outline.ts)：按作者模型的全树段落顺序收集标题，包含表格单元格、续格、分栏和结构容器。当前 `paragraph + metadata.namedStyleType: title` 是真实 Title；Subtitle 和仅有旧 source 的正文仍排除。真实 Title 优先于虚拟文档名，虚拟 ID 避让嵌套 ID。`DocumentOutlineItem` 增加可选 `target` / `sourceOrder`，保留原 `blockId` 和根 `blockIndex`；active 计算使用真实段落顺序，表格标题保留 root/row/col/cellBlockId。新增纯服务 `documentOutlineParagraphBounds` 将真实 Canvas 行按段落合并，再按作者段落顺序组织边界；隐藏/未知/无效行不冒充标题布局。
- [document-viewport.ts](../../packages/office-studio/src/features/document/layout/document-viewport.ts)：表格行额外发布可选 `firstVisibleParagraphId`，同时保留 `firstVisibleBlockId` 的表格根含义；根段落的 DTO 不添加该字段。列内普通段落仍直接使用自身 blockId，没有另一套地址体系。
- [DocumentWorkbench.vue](../../packages/office-studio/src/components/DocumentWorkbench.vue)：点击真实 Title、单元格和栏内标题都用完整地址更新同一输入选择并滚动真实段落，隐藏标题归一到可见父标题而不清 flag。滚动高亮接真实段落边界和固定版的可见标题优先规则；显式点击目标在仍可见时保持高亮。导航先检查活动输入、composition 和目标 View 权限，辅助内容退出失败不继续改正文选择，模型/API 改变后不执行旧焦点请求；导航不写内容历史。编辑被禁止但仍可查看的文档允许阅读导航，不能把 Edit 与 View 混为一个条件。
- [DocumentOutline.vue](../../packages/office-studio/src/components/document/DocumentOutline.vue)：大纲面板、标题/正文、活动/悬浮/禁用/焦点和浮动阴影改用统一 `theme.useToken()`；所有按钮和 Tooltip 使用 antdv-next，项目 ConfigProvider 负责明暗主题。组合输入时实际导航按钮禁用，方法侧也拒绝失活/禁用激活；浮动大纲监听实际 ownerDocument，在 KeepAlive 失活和卸载时释放，重激活重新绑定；异步恢复按钮焦点核对当前源模型，文档 ID 切换清理旧焦点项。接口仅增加可选 `disabled`。

Antdv 依据为项目缓存的官方 [主题文档](https://www.antdv-next.com/docs/vue/customize-theme.md)（`docs/llm.md` 中 `useToken` / ConfigProvider 章节）及已安装库；Context7 本次返回月配额耗尽，未将该失败写成接口已获线上确认。没有新增依赖或安装商业 SDK。

差异明确保留：本地 Heading 6 延用既有模型支持；固定版命名标题主要为 Heading 1–5。上游没有 bound 的隐藏标题点击无动作，本地采用归一到外层可见标题；显式目标在可见时保持活动，避免短页不产生滚动导致刚点击即丢高亮。宽表实际遮挡与停靠判定、完整权限遮蔽、跨 Document/KeepAlive、原生 IME 和复杂分页仍须独立运行验收，本批不把纯服务草稿当作这些场景已通过。常驻、扩展、上下文、溢出 Ribbon 根与菜单叶增量均为 0。

## 未运行草稿与检查

| 文件 | 草稿覆盖意图 |
| --- | --- |
| [document-heading-collapse.contract.test.mjs](../../packages/office-studio/tests/document-heading-collapse.contract.test.mjs) | 父子/同级边界、独立表格/栏、源文字/对象保留、可见 Canvas 行与编号、前后向选择、非现代/非标题/空/重复/隐藏拒绝、ACL/内容锁、Enter/Delete/Backspace、Studio 单历史与 undo/redo 选区、公开快照重开/子标志和 BeforeCommand 取消/改选。10 条声明，包含循环场景，未将循环自动计入固定计划数量。 |
| [document-heading-collapse.browser.test.mjs](../../packages/office-studio/tests/document-heading-collapse.browser.test.mjs) | classic/grid、明暗主题、真实 Ant 折叠按钮/Canvas 行、隐藏光标迁回和 undo 恢复、键盘激活/子级状态/保存重开、组合输入禁用、只读和失活控件；续项补真实 Title、cell/column 地址、隐藏导航迁回、无内容历史及只读阅读导航。4 条声明 / 5 个字面量 each 展开计划；合成 composition 不等于原生 Windows IME 验收。 |
| [document-outline.contract.test.mjs](../../packages/office-studio/tests/document-outline.contract.test.mjs) | 原 11 条加 4 条声明：真实 Title 优先、Subtitle/旧 source 排除、嵌套与续格 canonical 地址/顺序/active、嵌套 ID 避碰、真实布局行合并/可见标题。共 15 条声明，未运行。 |
| [document-viewport.contract.test.mjs](../../packages/office-studio/tests/document-viewport.contract.test.mjs) | 原 7 条加 1 条声明：cell 同时报告根/paragraph ID，根行不添加字段，零高度视口不产生假目标。共 8 条声明，未运行。 |
| [document-outline.browser.test.mjs](../../packages/office-studio/tests/document-outline.browser.test.mjs) | 原 3 条加 2 条声明：作者 Title 实际按钮、ConfigProvider 明暗 token、实际 Ant 导航按钮禁用/恢复且无非法派发；fixture 外部按钮同步使用 Ant Button。共 5 条声明，未运行。 |

折叠初批静态快照为 19 个生产/草稿文件、20 段脚本、3 个 Vue 模板和 999 处本地 import/export 路径；parser 错误 0、两份 mjs `node --check` 通过。大纲续项后的本子任务限定快照为 **24 个生产/草稿文件、26 段脚本（含 2 段 fixture）、4 个 Vue 模板、4 个样式块、1001 处本地 import/export 路径，语法/模板/样式/重复 import 绑定/引用错误 0**；五份 mjs 的 `node --check`、两份 DOC-04 证据的 61 条本地链接/源码路径和限定 diff 空白检查通过。本子任务没有执行业务模块或测试；主线处理用户明确要求的 Vite/WASM 检查另有共享证据，不混记为本批浏览器与 Office 验收。测试、类型检查、前端构建、浏览器、Office 与性能基准继续后置，全部功能保持未验收。

## 尚未验收或继续缺口

- 真实 Windows IME、字体加载、RTL/缩放/窄视口、表格/续格复杂布局、鼠标捕获/主题焦点、同 ID 远端替换与两 Canvas 后端需统一运行验证。
- 本文初批 Rust 中尚无 `headingCollapsed` / `w15:collapsed` 专用 authored flag 映射；同日后续[原生 DOCX 批](DOC-04-22-native-heading-collapse-2026-11-29.md)已补 parser/details→metadata、最终 pPr 写出显式真假和源属性保留。真实字节草稿未运行、独立 Office 重开未验收；现代结构容器的底层 writer 仍有明确开发缺口，不能用公共 JSON 或简单正文投影宣称完整 Office 往返。真实服务端 changeset 并发同样继续按完整交付范围推进。
- 大纲列出完整标题；点击隐藏标题归一到外层可见标题，不自动清除上层或子级作者 flag。超链接、查找结果、复杂对象选择、完整范围复制/剪切及字段缓存修改后的历史光标映射还需补更深层交叉场景，不能用基础隐藏选区样例证明全部覆盖。
- 快照历史的选择回调复用原文档权限/模型替换顺序；on-open 字段缓存发生在同一选中段落并改变字符长度时的准确历史光标映射仍待专项核实。原 TOC 快照 pair/amend 行为保持，不把静态引用检查当作该回归已通过。
