# Docs 标题大纲、折叠与正文目录

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [DOC-04 / DOC-22 原生 DOCX 标题折叠属性](#doc-04-22-native-heading-collapse-2026-11-29)
- [DOC-04 现代文档标题折叠](#doc-04-heading-collapse-2026-11-29)
- [DOC-04 目录入口、原生字段与内容事务](#doc-04-table-of-contents)
- [DOC-04 目录插入命令与对话框目标](#doc-04-toc-insertion-command-dialog-2026-11-28)
- [DOC-04 目录插入后的完整布局与历史合并](#doc-04-toc-layout-history-2026-11-28)

<a id="doc-04-22-native-heading-collapse-2026-11-29"></a>

<a id="doc-04-22-native-heading-collapse-2026-11-29--doc-04--doc-22-原生-docx-标题折叠属性"></a>

## DOC-04 / DOC-22 原生 DOCX 标题折叠属性

日期：2026-11-29 / Asia/Shanghai。状态：**实现已落盘、全部运行验收后置**。本批承接[现代标题折叠与大纲](DOC-04-outline-toc.md#doc-04-heading-collapse-2026-11-29)，修复作者模型修改 flag 后只保留旧 source XML、没有原生写出和重开映射的缺口。没有新增 Ribbon、菜单、快捷键或第二套历史；入口计数各口径增量均为 0。

<a id="doc-04-22-native-heading-collapse-2026-11-29--规格与已核实边界"></a>

### 规格与已核实边界

固定 Univer v1.6.0 提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`：

- [i-document-data.ts](../../../univer/packages/core/src/types/interfaces/i-document-data.ts) 的 `IParagraph.headingCollapsed?: boolean` 是公开持久模型；[set-heading-collapsed.command.ts](../../../univer/packages/docs/src/commands/commands/set-heading-collapsed.command.ts) 用固定 `doc.command.set-heading-collapsed` 把显式布尔值写入段落 mutation。
- 此接口只说明 Univer 模型与命令；DOCX 映射是本项目依据下面官方格式契约独立实现，不推断 Univer Server 的私有转换算法。

本日读取的 Microsoft 官方资料：

| 来源 | 用于本批的可观察/格式契约 |
| --- | --- |
| [MS-DOCX 2.5.1.3 collapsed](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/febd52df-c880-4a38-85b9-d61e19c71e46) | 元素属于 `http://schemas.microsoft.com/office/word/2012/wordml`；放在段落 pPr，值为真时后续更低级别内容在打开文档时折叠。页面更新日期 2026-08-18。 |
| [DefaultCollapsed / Val](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.office2013.word.defaultcollapsed?view=openxml-3.0.1)、[Word 2012 schema](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/d416013d-c112-44fa-8bef-7819b8898117) | 元素通常序列化为 `w15:collapsed`，类型是主 WordprocessingML 的 CT_OnOff；值属性为 **`w:val`**，不能把 `w15:val` 当作同一个 expanded name。Office 2013+ 契约。 |
| [MS-OE376 ST_OnOff](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/a75c8fb9-134d-433a-9ce6-8e3905566a30) | `1/true/on` 与 `0/false/off` 分别表示真和显式假；不存在元素与显式假保持不同的模型状态。 |
| [MS-DOCX 2.2.9 pPr Extensions](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/92be37ad-3576-46b8-a3f9-78d0770c60e2) | 扩展所在命名空间前缀需要出现在 Markup Compatibility 的 Ignorable 属性中。 |
| [Microsoft Support：Collapse or expand parts of a document](https://support.microsoft.com/en-us/word/collapse-or-expand-parts-of-a-document?ad=en&rs=en-us&ui=en-us) | Word 临时展开/收起与“默认折叠后保存重开”是不同状态；Word 网页版可显示为展开，不能据此证明原生属性未保存。 |

本地明确选择：持久 `headingCollapsed` 对应 DOCX 的默认折叠属性。该选择与仅临时改变 Word 视图不同；不宣称跨所有 Office 兼容程序都有相同折叠 UI。

| 数据状态 | 解析/作者模型 | 写出行为 |
| --- | --- | --- |
| 当前段落和继承链都无属性 | 不添加 `metadata.headingCollapsed` | 作者未设置时沿原 source/style 处理，不凭空新增折叠节点 |
| `<w15:collapsed/>` 或 `w:val="1/true/on"` | `true` | 作者 flag 为 true 时写显式 `w:val="1"` |
| `w:val="0/false/off"` | `false`，不能因 truthy/缺省值变成 true | 作者 flag 为 false 时写显式 `w:val="0"`，覆盖旧 source 或样式中的 true |
| 其他命名空间的同名节点/属性 | 不当作该原生布尔属性 | 保留未知 source，按 expanded name 只更新真正的折叠元素与主 Word val |
| 非法布尔值/重复折叠节点 | 解析映射有明确错误诊断，原 source 保留 | 有作者 flag 时拒绝非法或重复源，不静默丢未知属性后报告成功 |

<a id="doc-04-22-native-heading-collapse-2026-11-29--真实数据链路与文件归属"></a>

### 真实数据链路与文件归属

主线已将以下 Docs Rust 文件及新模块交接给本子任务；主线此批只修改 Sheets filter Rust。没有覆盖主线的 `HistorySavepoint` 或其他共享 import。

- 新 [document_heading_source.rs](../../crates/office-parser/src/document_heading_source.rs)：复用现有有界 namespace-aware XML reader，读取直接 pPr 的 expanded name，忽略 rPr、pPrChange 和其他命名空间中的同名元素。保留无属性/真/显式假，解析样式默认、默认段落样式与 basedOn 链；直接 false 覆盖继承 true，循环继承和重复/非法布尔有明确错误。无 collapsed 且无继承信息的普通段落快速返回，不重复建立 XML 树。
- [document_paragraph_source.rs](../../crates/office-parser/src/document_paragraph_source.rs)：在原 source provenance 恢复内挂新读取器，以既有真实 `part/story/note/node` 地址定位段落，遍历实际提取块子树。写入 `BlockDetails::Raw` 的可选 `details.headingCollapsed`，保留原 `sourceFormat/propertiesXml/namespaces` 及所有其他 details。表格、续格和辅助 story 使用各自实际 source 地址，不按文字相同或列表位置猜测关联。
- [documentNormalizer.ts](../../packages/office-studio/src/parser/documentNormalizer.ts)：显式校验新 details 字段为 boolean，映射到既有 `block.metadata.headingCollapsed`。表格、续格、页眉页脚、注释等调用同一段落 normalizer 的块流继承该映射；不在组件解析 XML，不从旧 source 字符串猜当前 flag。
- 新 [docx_heading.rs](../../crates/office-writer/src/docx_heading.rs)：最终 pPr 的小型适配层。作者未设置时返回原结果；作者设置后只更新当前直接折叠元素的 `w:val`，保留该元素的未知属性/内容、其他命名空间同名节点、pPr 属性、tabs、历史 pPrChange 和其他来源。为新增节点与 MC Ignorable 分配不冲突的本地前缀；不重绑原前缀，不依赖文档根声明，因此单元格/辅助 part 同样可序列化。
- [docx.rs](../../crates/office-writer/src/docx.rs)：在既有 `block_paragraph_properties` 完成源属性/样式合并后调用上述适配，防止旧 source 覆盖新 false。所有已有真实 paragraph 写出路径共用它；普通正文和表格/续格、页眉页脚/note 块树无需另一套 flag 业务。
- [docx_story.rs](../../crates/office-writer/src/docx_story.rs)：旧富文本段落投影也调用同一适配；source 快照比较纳入作为作者数据的 `metadata.headingCollapsed`，避免只改此值被误判为来源未变而重放旧 XML。

唯一持久模型仍为现有领域 block metadata；新 parser 字段只在已有 details DTO 内增加一个可选 boolean，未改 schemaVersion、Worker/WASM protocolVersion、Facade 命令或内存 lease。Rust 文件仍在本项目内、现有解析/写出 Worker 负责调用；没有新增依赖、商业 SDK 或网络服务。XML/serde 转换不声明为零拷贝，未测性能。

<a id="doc-04-22-native-heading-collapse-2026-11-29--模式与未完成的-office-边界"></a>

### 模式与未完成的 Office 边界

| 场景 | 本批行为与边界 |
| --- | --- |
| 原生 DOCX 导入后的默认传统分页工作台 | 保留 true/false；现有 Univer 对齐规则使传统 Canvas 仍显示完整内容，不因一个源属性静默切到现代模式 |
| 用户切到现代模式或现代快照重开 | 既有 Heading 1–5 投影使用同一 flag，隐藏选择迁回、子状态、权限和历史接线沿用前批 |
| 传统/现代作者模型导出 DOCX | 不按 flavor 丢弃 flag；Word 的默认折叠属性完整序列化，独立程序的显示效果待验收 |
| 表格/续格及已有辅助块流 | 解析按真实宿主地址，写出复用 paragraph 适配；已有真实字节往返草稿已补，尚未运行 |
| 现代 columns / quote / callout / code 结构容器 | 同日后续已接[真实布局表格、块级 SDT、当前原生内容水合和锁重映射](DOC-13-14-16-17-office-layout.md#doc-13-14-16-17-22-native-structures-2026-11-29)；下游仍由既有段落 writer 写出子标题标记。该链路及新增草稿均未运行，不能据此验收完整容器或其子标题的 Office 往返 |

没有独立 Word/LibreOffice 重开、真实编辑 UI、两 Canvas 后端或大样本结果；源 XML 留存、内部 JSON 重开和本批代码存在都不代替 Office 功能验收。此前字段缓存修改后的历史光标映射、复杂跨 feature 选择与真实协作仍是前批未完成项。

<a id="doc-04-22-native-heading-collapse-2026-11-29--未运行草稿与静态检查"></a>

### 未运行草稿与静态检查

| 文件 | 新增声明与覆盖意图 |
| --- | --- |
| [document_heading_source_tests.rs](../../crates/office-parser/src/document_heading_source_tests.rs) | **5 条**：隐式真/显式真假与缺失、strict/别名前缀/foreign val、样式继承覆盖、历史/run/同名扩展排除及错误；真实 writer→DOCX ZIP→Duke-backed parser 的正文/表格/续格/header/legacy-footer 值；import true→作者 false→重开与未知属性保留 |
| [docx_heading_tests.rs](../../crates/office-writer/src/docx_heading_tests.rs) | **4 条**：原生 val/本地 Ignorable、未知属性/foreign同名节点/历史pPr保留、前缀冲突、非法作者值及重复源拒绝 |
| [document-heading-office-source.contract.test.js](../../packages/office-studio/tests/document-heading-office-source.contract.test.js) | **5 条**：DTO 布尔映射、不重读 stale XML、表格内独立值、传统/现代显示差异、统一历史/公开快照重开与源保留、非法类型拒绝 |

合计新 **14 条声明，全部未运行**；循环覆盖未冒充已经执行的独立用例数。静态范围：两份 TS/mjs 脚本的 parser 语法、重复 import 绑定及 26 处本地引用错误 0；mjs `node --check` 通过。读取七份 Rust 文件并核对 21 条 `#[path]` 模块路径存在；这不是 Rust 语法、类型或编译检查。限定 tracked diff 空白检查通过。

最终限定文本检查覆盖本批 11 份代码/草稿/文档：两份 DOC-04 证据的 48 条本地链接/固定源码路径存在，新增 Rust 草稿静态计数 9 条；空白/冲突标记及 tracked diff 检查错误 0。

随后主线只读语法收尾发现 `document_heading_source_tests.rs` 一处 Rust 不支持的逗号并列 `let`，已拆为两条语句。按主线明确要求对上述七份 Rust 逐文件执行 `rustfmt --edition 2024 --emit stdout --config skip_children=true <file>`，仅解析语法并丢弃格式化 stdout，不改源文件；**7 份解析通过、语法错误 0**，修复文件的限定 diff 检查通过。该结果覆盖新增草稿与生产模块，不是类型/借用检查、编译、测试或功能验收。

**没有执行测试、类型检查、前端构建、Rust/WASM 编译检查、dev、浏览器、Office 或基准。** 主线前批为用户明确报错执行的构建验证例外已结束，本批仅增加上述明确要求的只读语法检查。DOC-04/DOC-22 继续未验收。

---

<a id="doc-04-heading-collapse-2026-11-29"></a>

<a id="doc-04-heading-collapse-2026-11-29--doc-04-现代文档标题折叠"></a>

## DOC-04 现代文档标题折叠

日期：2026-11-29 / Asia/Shanghai。状态：**已落盘、未验收**。复用既有大纲、目录和输入/历史实现，完整 Docs / Sheets / Pro 目标保持不变。后续[原生 DOCX 折叠属性映射](DOC-04-outline-toc.md#doc-04-22-native-heading-collapse-2026-11-29)已补作者 flag 的 Rust 解析/写出与未运行草稿；该进度与本文初批快照分开。

<a id="doc-04-heading-collapse-2026-11-29--固定源码与入口清点"></a>

### 固定源码与入口清点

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

<a id="doc-04-heading-collapse-2026-11-29--已落盘的真实链路"></a>

### 已落盘的真实链路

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

<a id="doc-04-heading-collapse-2026-11-29--同日大纲续项title嵌套段落与主题"></a>

### 同日大纲续项：Title、嵌套段落与主题

固定来源为 [DocSideMenu.tsx](../../../univer/packages/docs-ui/src/views/DocSideMenu.tsx) 的 `headingParagraphs`、`paragraphMenus`、`menus`、`findActiveHeading` 和 `handleClick`，以及 [SideMenu.tsx](../../../univer/packages/docs-ui/src/views/SideMenu.tsx)。上游读取完整正文 paragraphs，排除 NORMAL_TEXT / SUBTITLE；真实 TITLE 存在时不用文档名称再造一项。滚动优先选可见标题，再回溯到首个可见段落之前的标题；点击使用真实 paragraph bound。标题来源、虚拟标题和嵌套地址分别核对，不能只按标题文字证明导航完整。

本次生产修改为四份：

- [document-outline.ts](../../packages/office-studio/src/features/document/services/document-outline.ts)：按作者模型的全树段落顺序收集标题，包含表格单元格、续格、分栏和结构容器。当前 `paragraph + metadata.namedStyleType: title` 是真实 Title；Subtitle 和仅有旧 source 的正文仍排除。真实 Title 优先于虚拟文档名，虚拟 ID 避让嵌套 ID。`DocumentOutlineItem` 增加可选 `target` / `sourceOrder`，保留原 `blockId` 和根 `blockIndex`；active 计算使用真实段落顺序，表格标题保留 root/row/col/cellBlockId。新增纯服务 `documentOutlineParagraphBounds` 将真实 Canvas 行按段落合并，再按作者段落顺序组织边界；隐藏/未知/无效行不冒充标题布局。
- [document-viewport.ts](../../packages/office-studio/src/features/document/layout/document-viewport.ts)：表格行额外发布可选 `firstVisibleParagraphId`，同时保留 `firstVisibleBlockId` 的表格根含义；根段落的 DTO 不添加该字段。列内普通段落仍直接使用自身 blockId，没有另一套地址体系。
- [DocumentWorkbench.vue](../../packages/office-studio/src/components/DocumentWorkbench.vue)：点击真实 Title、单元格和栏内标题都用完整地址更新同一输入选择并滚动真实段落，隐藏标题归一到可见父标题而不清 flag。滚动高亮接真实段落边界和固定版的可见标题优先规则；显式点击目标在仍可见时保持高亮。导航先检查活动输入、composition 和目标 View 权限，辅助内容退出失败不继续改正文选择，模型/API 改变后不执行旧焦点请求；导航不写内容历史。编辑被禁止但仍可查看的文档允许阅读导航，不能把 Edit 与 View 混为一个条件。
- [DocumentOutline.vue](../../packages/office-studio/src/components/document/DocumentOutline.vue)：大纲面板、标题/正文、活动/悬浮/禁用/焦点和浮动阴影改用统一 `theme.useToken()`；所有按钮和 Tooltip 使用 antdv-next，项目 ConfigProvider 负责明暗主题。组合输入时实际导航按钮禁用，方法侧也拒绝失活/禁用激活；浮动大纲监听实际 ownerDocument，在 KeepAlive 失活和卸载时释放，重激活重新绑定；异步恢复按钮焦点核对当前源模型，文档 ID 切换清理旧焦点项。接口仅增加可选 `disabled`。

Antdv 依据为项目缓存的官方 [主题文档](https://www.antdv-next.com/docs/vue/customize-theme.md)（`docs/llm.md` 中 `useToken` / ConfigProvider 章节）及已安装库；Context7 本次返回月配额耗尽，未将该失败写成接口已获线上确认。没有新增依赖或安装商业 SDK。

差异明确保留：本地 Heading 6 延用既有模型支持；固定版命名标题主要为 Heading 1–5。上游没有 bound 的隐藏标题点击无动作，本地采用归一到外层可见标题；显式目标在可见时保持活动，避免短页不产生滚动导致刚点击即丢高亮。宽表实际遮挡与停靠判定、完整权限遮蔽、跨 Document/KeepAlive、原生 IME 和复杂分页仍须独立运行验收，本批不把纯服务草稿当作这些场景已通过。常驻、扩展、上下文、溢出 Ribbon 根与菜单叶增量均为 0。

<a id="doc-04-heading-collapse-2026-11-29--未运行草稿与检查"></a>

### 未运行草稿与检查

| 文件 | 草稿覆盖意图 |
| --- | --- |
| [document-heading-collapse.contract.test.js](../../packages/office-studio/tests/document-heading-collapse.contract.test.js) | 父子/同级边界、独立表格/栏、源文字/对象保留、可见 Canvas 行与编号、前后向选择、非现代/非标题/空/重复/隐藏拒绝、ACL/内容锁、Enter/Delete/Backspace、Studio 单历史与 undo/redo 选区、公开快照重开/子标志和 BeforeCommand 取消/改选。10 条声明，包含循环场景，未将循环自动计入固定计划数量。 |
| [document-heading-collapse.browser.test.js](../../packages/office-studio/tests/document-heading-collapse.browser.test.js) | classic/grid、明暗主题、真实 Ant 折叠按钮/Canvas 行、隐藏光标迁回和 undo 恢复、键盘激活/子级状态/保存重开、组合输入禁用、只读和失活控件；续项补真实 Title、cell/column 地址、隐藏导航迁回、无内容历史及只读阅读导航。4 条声明 / 5 个字面量 each 展开计划；合成 composition 不等于原生 Windows IME 验收。 |
| [document-outline.contract.test.js](../../packages/office-studio/tests/document-outline.contract.test.js) | 原 11 条加 4 条声明：真实 Title 优先、Subtitle/旧 source 排除、嵌套与续格 canonical 地址/顺序/active、嵌套 ID 避碰、真实布局行合并/可见标题。共 15 条声明，未运行。 |
| [document-viewport.contract.test.js](../../packages/office-studio/tests/document-viewport.contract.test.js) | 原 7 条加 1 条声明：cell 同时报告根/paragraph ID，根行不添加字段，零高度视口不产生假目标。共 8 条声明，未运行。 |
| [document-outline.browser.test.js](../../packages/office-studio/tests/document-outline.browser.test.js) | 原 3 条加 2 条声明：作者 Title 实际按钮、ConfigProvider 明暗 token、实际 Ant 导航按钮禁用/恢复且无非法派发；fixture 外部按钮同步使用 Ant Button。共 5 条声明，未运行。 |

折叠初批静态快照为 19 个生产/草稿文件、20 段脚本、3 个 Vue 模板和 999 处本地 import/export 路径；parser 错误 0、两份 mjs `node --check` 通过。大纲续项后的本子任务限定快照为 **24 个生产/草稿文件、26 段脚本（含 2 段 fixture）、4 个 Vue 模板、4 个样式块、1001 处本地 import/export 路径，语法/模板/样式/重复 import 绑定/引用错误 0**；五份 mjs 的 `node --check`、两份 DOC-04 证据的 61 条本地链接/源码路径和限定 diff 空白检查通过。本子任务没有执行业务模块或测试；主线处理用户明确要求的 Vite/WASM 检查另有共享证据，不混记为本批浏览器与 Office 验收。测试、类型检查、前端构建、浏览器、Office 与性能基准继续后置，全部功能保持未验收。

<a id="doc-04-heading-collapse-2026-11-29--尚未验收或继续缺口"></a>

### 尚未验收或继续缺口

- 真实 Windows IME、字体加载、RTL/缩放/窄视口、表格/续格复杂布局、鼠标捕获/主题焦点、同 ID 远端替换与两 Canvas 后端需统一运行验证。
- 本文初批 Rust 中尚无 `headingCollapsed` / `w15:collapsed` 专用 authored flag 映射；同日后续[原生 DOCX 批](DOC-04-outline-toc.md#doc-04-22-native-heading-collapse-2026-11-29)已补 parser/details→metadata、最终 pPr 写出显式真假和源属性保留。真实字节草稿未运行、独立 Office 重开未验收；现代结构容器的底层 writer 仍有明确开发缺口，不能用公共 JSON 或简单正文投影宣称完整 Office 往返。真实服务端 changeset 并发同样继续按完整交付范围推进。
- 大纲列出完整标题；点击隐藏标题归一到外层可见标题，不自动清除上层或子级作者 flag。超链接、查找结果、复杂对象选择、完整范围复制/剪切及字段缓存修改后的历史光标映射还需补更深层交叉场景，不能用基础隐藏选区样例证明全部覆盖。
- 快照历史的选择回调复用原文档权限/模型替换顺序；on-open 字段缓存发生在同一选中段落并改变字符长度时的准确历史光标映射仍待专项核实。原 TOC 快照 pair/amend 行为保持，不把静态引用检查当作该回归已通过。

---

<a id="doc-04-table-of-contents"></a>

<a id="doc-04-table-of-contents--doc-04-目录入口原生字段与内容事务"></a>

## DOC-04 目录入口、原生字段与内容事务

Reference revision: `dream-num/univer@eaf4cfa04fabdbcfc922c692f3450459f8a29546`
Fixed workspace: `E:\rust_test\univer`, Univer v1.6.0. Review batch: 2026-11-23～2026-11-24 / Asia/Shanghai.

2026-11-28 续接：[目录插入命令与对话框目标](DOC-04-outline-toc.md#doc-04-toc-insertion-command-dialog-2026-11-28) 补固定 insert 命令、公开 flat 参数和对话框陈旧目标守卫；该批仅静态检查，仍未验收。以下早期批次执行说明保留为历史记录。

状态：**未验收，开发中／待验证**。本批仅静态读取、编辑、rg 和文档查询；测试、类型检查、构建、Rust/WASM、浏览器、格式／语法／diff 检查、HTTP 链接检查和性能基准均未执行。此前批次的通过数量不能证明当前实现，也不能据此认定目录或全部 Docs/Pro 完成。

<a id="doc-04-table-of-contents--upstream-source-comparison"></a>

### Upstream source comparison

**Review scope:** Insert/update/delete UI, menu registration, command dispatch, TOC/PAGEREF fields, heading/bookmark targets, layout metadata, selection context, localization package, and plugin registration in `docs-toc-ui` and `docs-toc`, plus local candidate transactions, native context hydration, history, and workbench input. 此清点只覆盖 TOC 插件，不能代替全部 Docs、Sheets、Pro 和其他扩展的入口总表。

现代正文标题折叠属于同一 DOC-04 功能组，来源、动态覆盖入口、模型/命令/布局/选择与未运行草稿另见[标题折叠记录](DOC-04-outline-toc.md#doc-04-heading-collapse-2026-11-29)，不混入本文 TOC Ribbon 根计数。

The insert menu and selection guards are in [menu/menu.ts][doc-04-table-of-contents--menu] and [menu/schema.ts][doc-04-table-of-contents--schema]. The insertion entry is under the Insert tab (`ribbon.insert`), `ribbon.insert.cell` group, order 7, grid row 1/column 1/showLabel. It is a submenu with automatic and custom insertion. The inspected menu accepts traditional body documents; unit edit permission, a valid collapsed body selection outside an existing TOC, and absence of a story segment determine availability. The custom configuration offers 1 through 9 heading levels, four formats, page-number visibility, right alignment, and four tab leaders. classic 沿注册顺序进入组，实际宽度和 More 呈现尚未实测。

[table-of-contents-dialog.operation.ts][doc-04-table-of-contents--operation] opens custom insertion and update dialogs. Update offers pageNumbersOnly/entireTable. [TableOfContentsRibbonController][doc-04-table-of-contents--ribbon-controller] shows contextual tab `ribbon.table-of-contents` order 100, Manage group order 0, only while selection is within a TOC. Update is order 0/grid row 1/column 1/rowSpan 2; delete is order 1/row 1/column 2/rowSpan 2, both showLabel. Main-area Layout reuses update order -1 and delete order -0.5. Update menu/command explicitly check TOC locked; delete menu only checks unit edit, and the delete command has no matching explicit TOC locked check. 本地更严格的锁保护属于实现差异，不能写成上游两项都显式按锁禁用。

分类计数：常驻核心根 **0**、插件扩展根 **1**、上下文根 **2**、专用溢出根 **0**；插入子菜单叶 **2**、Layout 复用呈现 **2**、更新模式 **2**。根、叶、对话框控件和复用呈现分别计数，不以按钮数证明功能完成。

The content model and mutations are in [table-of-contents.command.ts][doc-04-table-of-contents--commands], with [command contracts][doc-04-table-of-contents--command-tests]. Entries use tab-separated page references, paragraph tab-stop leaders, heading/bookmark hyperlinks and PAGEREF fields; TOC uses FIELD/customRange. Insertion/update resolve `skeleton.pages[pageIndex].pageNumber`, the section's logical label. Update may repaginate up to three times; an accurate page-only result/cache does not create content history. 后续[迭代布局与同历史接线](DOC-04-outline-toc.md#doc-04-toc-layout-history-2026-11-28)已落盘，所有条目来源／数字标签格式及真实运行验收仍未完成。

The setting and update views are [InsertTableOfContentsDialog.tsx][doc-04-table-of-contents--insert-dialog] and [TableOfContentsDialog.tsx][doc-04-table-of-contents--update-dialog]. [Highlight controller][doc-04-table-of-contents--highlight-controller] draws active-body TOC fill at primary.600/alpha 0.08 and an alpha 0.8 outline with four-pixel padding, radius 2 and evented:false. Selection, skeleton and current-unit changes update its geometry. [layout-ruler.ts][doc-04-table-of-contents--layout-ruler] measures following text before fitting an END tab, relative to column/cell origin; [font-and-base-line.ts][doc-04-table-of-contents--font-baseline] repeats a measured leader inside the original tab glyph. 本地已有 Canvas 接线候选，尚未运行验收。The fixed command, [operation][doc-04-table-of-contents--operation-tests], [Ribbon][doc-04-table-of-contents--controller-tests], [insert][doc-04-table-of-contents--insert-tests] and [update][doc-04-table-of-contents--update-tests] view tests were used for static contract comparison only, not executed.

[plugin.ts][doc-04-table-of-contents--plugin] defines `UniverDocsTocUIPlugin` (`DOCS_TOC_UI_PLUGIN`) with dependencies on Docs, render engine, Docs TOC and Docs UI. It registers dialogs, commands, menu schemas, contextual Ribbon and highlight controllers. Its availability follows application plugin registration; it is counted as a plugin extension rather than a resident core root.

<a id="doc-04-table-of-contents--local-entry-and-command-mapping"></a>

### Local entry and command mapping

| Surface | Upstream | Local reviewed state |
| --- | --- | --- |
| Insert entry | Insert tab > `ribbon.insert.cell`, submenu `doc.menu.insert-table-of-contents`; operation `doc.operation.insert-table-of-contents` → `doc.command.insert-table-of-contents` | Local `document-ribbon.ts`/`DocumentWorkbench.vue` keep automatic/custom under CELL order 7 and shared domain guards. As of 2026-11-28 both invoke the canonical insert command; the public flat adapter shares the existing content transaction. Automatic supplies the localized title; custom omits it. Complete post-insertion iterative repagination remains incomplete; see the continuation evidence. |
| Update entry | Contextual `ribbon.table-of-contents` > Manage; `doc.operation.open-table-of-contents-dialog` → `doc.command.update-table-of-contents` | Ribbon and Layout use shared full/page-only capability and reason. Dialog dispatches the existing content command using current layout pages' logical pageNumber; parity blanks/unready/invalid labels are not replaced with guessed physical labels. Source selection, model, epoch and composition guard stale requests. |
| Delete entry | Contextual ribbon and Layout; `doc.command.delete-table-of-contents` | Delete availability is separate from update, so an unsupported reconstruction can retain safe deletion. The command prepares a detached structural candidate, validates selection, all affected paragraphs/entities and final ACL, and protects native field/SDT locks. |
| Selection and flavor | Selection observables and traditional-document guards in `docs-toc-ui/src/menu/menu.ts` | `documentTocIdForSelection()` determines whether the selection stays inside a single TOC. `supportsDocumentTableOfContents()` defaults unspecified local flavor to traditional and hides/disables TOC for explicit modern flavor. |
| I18n | `docs-toc-ui` plugin locale namespace has 19 locale files in this revision | Feature-owned strings cover all 19 workbench locales, including insertion, update, delete, automatic title, preview and configuration options. |

<a id="doc-04-table-of-contents--local-implementation"></a>

### Local implementation

- [document-toc.ts](../../packages/office-studio/src/features/document/toc/document-toc.ts) generates TOC/PAGEREF instructions, paragraph result ranges, stable heading/row/field identities and options metadata. Eligible headings/list numbering are read from the model; existing TOC rows are excluded from heading collection. Full/page-only/delete prepare candidates before publication; unchanged results do not append history.
- Generated PAGEREF source.parentFieldId explicitly names its current TOC outer; result fields set nestedInInstruction:false. Full rebuilding no longer copies a removed intermediate parent's identity into a surviving page field. When an outer owner lies outside the replaced TOC rows, the original outer is restored first and generated page results then bind to its final ID, so the builder's temporary outer cannot remain their parent. New page-only fields likewise name their real outer and update its containsNestedFields flag. [document-toc-edit.ts](../../packages/office-studio/src/features/document/toc/document-toc-edit.ts) reconciles the final explicit parent graph: a deleted/non-containing parent can be replaced only by a surviving containing ancestor from the explicit chain; otherwise parentFieldId becomes null. Explicit roots remain roots and missing provenance stays missing; equal/empty ranges are accepted only with an acyclic graph. These are candidate-model contracts, not Office writer round-trip evidence.
- [document-text-fields.ts](../../packages/office-studio/src/features/document/model/document-text-fields.ts) saves instruction/cache/lock/source and UTF-16 half-open ranges, including endBlockId. [document-toc-edit.ts](../../packages/office-studio/src/features/document/toc/document-toc-edit.ts) migrates fields, SDT/parent shells, comments and backward selections through structural edits; unsafe partial boundaries are rejected. Titles and page-number lengths can change together while numeric run formatting/source remain mapped.
- [document-toc-command.ts](../../packages/office-studio/src/features/document/toc/document-toc-command.ts) shares `prepareDocumentTocAction`/`documentTocActionState` across Ribbon, Layout and [document-commands.ts](../../packages/office-studio/src/features/document/commands/document-commands.ts), with independent full/page-only/delete reasons and final candidate ACL. Content history is owned by the existing document command transaction.
- [DocumentTableOfContentsDialog.vue](../../packages/office-studio/src/components/document/DocumentTableOfContentsDialog.vue), [DocumentWorkbench.vue](../../packages/office-studio/src/components/DocumentWorkbench.vue) and [document-ribbon.ts](../../packages/office-studio/src/components/document/document-ribbon.ts) connect insertion/settings/update/delete with antdv-next controls and shared ConfigProvider. [DocumentCanvasViewport.vue](../../packages/office-studio/src/components/document/DocumentCanvasViewport.vue) handles Ctrl/Command + Canvas navigation to actual headings and forwards reactive theme.useToken().token.colorPrimary to the scene; body/story input remains antdv-next Input.TextArea. Configuration preview and scene commands alone do not prove actual Canvas pixels.
- [toc/locales.ts](../../packages/office-studio/src/features/document/toc/locales.ts) supplies 19 feature locales composed by office-i18n. Visual/localized UI review remains pending.

<a id="doc-04-table-of-contents--native-field-context-hydration"></a>

### Native field context hydration

[document-native-toc.ts](../../packages/office-studio/src/features/document/toc/document-native-toc.ts) exports `hydrateDocumentTocsFromNativeFields()` with recognized/retained/unmapped reports. Shared [documentNormalizer.ts](../../packages/office-studio/src/parser/documentNormalizer.ts) invokes it after body ranges and bookmark provenance, saving `metadata.nativeTocHydration`. Hydration changes context metadata only, preserving visible text, field instruction/cache, source XML, modified and history.

- Complete, continuous top-level text paragraph TOCs use the real outer field ID. PAGEREF instructions resolve real heading IDs or unique start bookmarks (`childIndex:0`); bookmarks take precedence over same-named heading IDs. Text similarity is never used to infer a target. A row without PAGEREF can use its unique real internal link.
- Native `\o "2-4"` minimum/maximum levels, `\h/\z/\u`, global `\n`, space `\p` and known source right-tab leaders are read. Unsupported source/switch, per-level page suppression, custom separator or different leaders record a full-update reason and retain original caches.
- Page-only reads actual PAGEREF rather than global showPageNumbers; it accepts `\h` and limited ARABIC/MERGEFORMAT. Missing/ambiguous/unmapped unlocked targets or unsupported numeric/position formats reject publication. Locked unresolved PAGEREF is skipped before target validation, allowing other valid unlocked page fields to update.
- Partial/native instruction-only ranges, overlapping TOCs, ranges across objects/tables and unconverted relative nestedFields remain preserved and reported. Full deletion has its own structural/ACL/lock checks, independent of unsupported reconstruction semantics. Existing app-created TOC metadata is retained; native-owned metadata can be rederived. Instruction changes invalidate old update metadata until rehydration.

Local paragraph IDs/serializable field ranges differ from upstream segment/customRange internals. 本地 full/delete 的原生字段和 SDT 锁保护比固定上游删除入口更严格；这是来源／事务保护差异，完整 Office 锁规则仍待样本核实。

<a id="doc-04-table-of-contents--canvas-tabs-context-highlight-and-selection-candidate"></a>

### Canvas tabs, context highlight and selection candidate

- [document-toc-layout.ts](../../packages/office-studio/src/features/document/toc/document-toc-layout.ts) finds the actual tab immediately before a same-paragraph PAGEREF. Supported native right stops take precedence over instruction options, including a retained tab whose cache differs from \p settings. Source positionTwips is divided by 15 to obtain CSS pixels at 96 dpi. The source was checked against duke-pages 0.6.0 ParagraphTabStop.position_twips / parse_paragraph_tab_stops_from_xml: local registry C:\Users\15487\.cargo\registry\src\index.crates.io-1949cf8c6b5b557f\duke-pages-0.6.0\src\model.rs and src\parse\util.rs. This is the backend's real twips field, not points or preconverted pixels.
- [document-text-layout.ts](../../packages/office-studio/src/features/document/layout/document-text-layout.ts) measures following text before positioning the right tab. Insufficient remaining space wraps before the tab; its text/offset/end stay the original single UTF-16 character. Measured dots/dashes/underline/none, plus retained native middleDot, use transient LayoutGlyph.tab decoration. Repeated text is shortened when its measured advance would exceed the gap. [document-paragraph-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-layout.ts) converts column-relative stops to line origins after first/ordinary indents, and rewraps the unplaced suffix with original offsets when column width changes.
- New/full-generated TOC hierarchy spacing now uses paragraph indentStart in CSS pixels; legacy indent is zero. The previous builder wrote pixel values to a legacy indent count that layout multiplied by 24, making an 18px level-two inset become 432px. This fixes generated/full-updated styles; automatic migration of older JSON snapshots remains unimplemented/unverified.
- [document-scene.ts](../../packages/office-studio/src/features/document/rendering/document-scene.ts) sends leader text through the shared Canvas2D/WebGPU TextCommand path and its maxWidth/clip. A decorated none tab emits no substitute spaces. Existing hitTestDocument/caretRect use the same expanded tab glyph, so the left/right halves map to tab.offset/tab.end; leader characters never become document text or saved layout state.
- A valid selection inside one TOC highlights all its body rows. Fill precedes text and outline follows text, before the caret; each command uses page clipping, viewport filtering and zoom. Empty/parity-blank pages, table cell targets, invalid UTF-16 points, story editing and inactive surfaces do not receive TOC context paint. Model/layout/selection/theme changes reuse the existing draw scheduling.
- 本地使用 ConfigProvider 的 colorPrimary，而不是上游调色板 primary.600。Fill 是逐行矩形；outline 按物理页、section fragment 和栏分组，四周留 4px，使用现有矩形命令，无 radius 2。这些是明确的布局／主题实现差异，未宣称像素复刻。无合法显式 source stop 时，生成目录按 options/当前行右边界布局；原生缓存缺少 stop 的这条推导仍待 Office 样本核实。未知 leader、left/center/decimal/clear 等显式 stop 保留原 source 且不被猜成配置的点线；通用制表位、numeric overflow/right-indent 兼容政策还未完整接入。

<a id="doc-04-table-of-contents--unverified-and-incomplete-behavior"></a>

### Unverified and incomplete behavior

- Supported TOC right-tab/leader and context-highlight paths are implemented candidates, **unaccepted**. Real fonts, multi-column/page movement, zoom, theme, pixels, hit testing and input focus still need execution. General/unsupported native stop behavior, older snapshot indent migration and complex table/native TOCs remain incomplete.
- Native partial/complex ranges, more TOC entry sources/switches and full Roman/other page-label formats remain to implement or verify. [Insertion/manual repagination and shared history](DOC-04-outline-toc.md#doc-04-toc-layout-history-2026-11-28) now await versioned complete Canvas/font layouts and cap updates at three; public flat update/delete reuse real range IDs and typed transactions, and the fixed dialog operation uses an actual lifetime-bound Ant modal host. Runtime acceptance remains pending. Logical numeric labels are connected; a stale/unready layout must retain unavailable state.
- All lock/ACL/reentrant observer combinations, dialog/theme/focus and native Windows IME need browser verification. Synthetic composition events are not native IME evidence.
- Internal JSON save/reopen preserves modeled fields/metadata, but DOCX→parse→edit→DOCX→independent Office reopen is unverified. Native parser/writer/Worker/Rust changes are shared in-flight work; this record does not mark their checks passed.
- TOC/layout work remains mainly main-thread TypeScript. Real long-document measurements, frame times, long tasks, transfers, memory and Worker/Rust/WASM comparison are absent; no performance improvement is claimed.

<a id="doc-04-table-of-contents--pending-verification-drafts"></a>

### Pending verification drafts

| Draft | Intended coverage |
| --- | --- |
| [document-table-of-contents.contract.test.js](../../packages/office-studio/tests/document-table-of-contents.contract.test.js) | Insert/full/page-only/delete, field/row identity, numeric formatting, SDT/comments/backward selection, locks/ACL/no-op, Ribbon/Layout independent reasons, logical restart/parity blank/unready page labels. |
| [document-native-toc.contract.test.js](../../packages/office-studio/tests/document-native-toc.contract.test.js) | Real-range hydration, bookmarks/source retention, idempotency/minimumLevel, unsupported source with safe page/delete, partial/nontext/duplicate bookmarks/UTF-16, locked missing targets, instruction invalidation and relative nestedFields. |
| [document-native-toc-import.contract.test.js](../../packages/office-studio/tests/document-native-toc-import.contract.test.js) | Parser DTO→normalizer→native context wiring; not native Office file round-trip. |
| [document-toc-field-parent.contract.test.js](../../packages/office-studio/tests/document-toc-field-parent.contract.test.js) | Full replacement of an intermediate parent, restoration of an outside outer owner with its original ID and generated page parents, page-only parent creation, deletion of descendants with surrounding ancestors retained, explicit roots/missing provenance, equal/empty range ancestor repair and cycle rejection. No writer or Office reopen was executed. |
| [document-toc-canvas.contract.test.js](../../packages/office-studio/tests/document-toc-canvas.contract.test.js) | Four configured leaders, native middleDot/4800 twips→320px, shared page right edges and 18px hierarchy, narrow/long titles, unchanged UTF-16/model, real hit/caret geometry, measured overflow, full-TOC page/column highlight, theme/viewport/clip/zoom/story and parity-blank guards. Scene contracts are not pixel acceptance. |
| [document-section-layout.browser.test.js](../../packages/office-studio/tests/document-section-layout.browser.test.js) | Existing Vue/ConfigProvider/FDocument/Edge fixture now reads the mounted Canvas getLayout, clicks both tab halves, checks numeric typing marks/zoom/Ctrl navigation, reads context pixels via Canvas→scratch Canvas2D drawImage, changes primary/theme and body/story context, and rerenders through full/page-only dialog→history→internal reopen. WebGPU capture behavior and real pixels are unverified. Invalid-target update disabled/delete available across Ribbon and Layout remain included. No service/browser was started. |

All added/changed drafts are **unexecuted**. No type/build/Rust/WASM/browser/diff/HTTP/performance result is reported for this batch. Fixed source paths/version were statically compared, but network link reachability was not checked. Status remains **not accepted**; the complete Sheets, Docs and Pro delivery scope is unchanged.

[doc-04-table-of-contents--schema]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-toc-ui/src/menu/schema.ts
[doc-04-table-of-contents--menu]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-toc-ui/src/menu/menu.ts
[doc-04-table-of-contents--plugin]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-toc-ui/src/plugin.ts
[doc-04-table-of-contents--commands]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-toc/src/commands/table-of-contents.command.ts
[doc-04-table-of-contents--operation]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-toc-ui/src/commands/table-of-contents-dialog.operation.ts
[doc-04-table-of-contents--ribbon-controller]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-toc-ui/src/controllers/table-of-contents-ribbon.controller.ts
[doc-04-table-of-contents--highlight-controller]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-toc-ui/src/controllers/table-of-contents-highlight.render-controller.ts
[doc-04-table-of-contents--layout-ruler]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/engine-render/src/components/docs/layout/block/paragraph/layout-ruler.ts
[doc-04-table-of-contents--font-baseline]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/engine-render/src/components/docs/extensions/font-and-base-line.ts
[doc-04-table-of-contents--insert-dialog]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-toc-ui/src/views/InsertTableOfContentsDialog.tsx
[doc-04-table-of-contents--update-dialog]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-toc-ui/src/views/TableOfContentsDialog.tsx
[doc-04-table-of-contents--command-tests]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-toc/src/commands/__tests__/table-of-contents.command.spec.ts
[doc-04-table-of-contents--operation-tests]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-toc-ui/src/commands/__tests__/table-of-contents-dialog.operation.spec.ts
[doc-04-table-of-contents--controller-tests]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-toc-ui/src/controllers/__tests__/table-of-contents-ribbon.controller.spec.ts
[doc-04-table-of-contents--insert-tests]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-toc-ui/src/views/__tests__/InsertTableOfContentsDialog.spec.tsx
[doc-04-table-of-contents--update-tests]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-toc-ui/src/views/__tests__/TableOfContentsDialog.spec.tsx

---

<a id="doc-04-toc-insertion-command-dialog-2026-11-28"></a>

<a id="doc-04-toc-insertion-command-dialog-2026-11-28--doc-04-目录插入命令与对话框目标"></a>

## DOC-04 目录插入命令与对话框目标

日期：2026-11-28 / Asia/Shanghai。状态：**开发中、未验收**。本记录补充[既有目录证据](DOC-04-outline-toc.md#doc-04-table-of-contents)，不代替完整 Sheets / Docs / Pro 清单。

<a id="doc-04-toc-insertion-command-dialog-2026-11-28--固定源码与入口计数"></a>

### 固定源码与入口计数

固定来源：`E:\rust_test\univer`，Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。

| 来源 | 本批核实的可观察契约 |
| --- | --- |
| [docs-toc/src/commands/table-of-contents.command.ts](../../../univer/packages/docs-toc/src/commands/table-of-contents.command.ts) | 固定插入 ID `doc.command.insert-table-of-contents`；公开扁平参数；正文折叠选区、避开已有 TOC；级别截断并限制 1–9；插入后更新目录，后续最多三次更新共用 historyGroup。 |
| [docs-toc-ui/src/commands/table-of-contents-dialog.operation.ts](../../../univer/packages/docs-toc-ui/src/commands/table-of-contents-dialog.operation.ts) | automatic 传本地化 title，custom 不传 title；成功才关闭设置对话框。 |
| [docs-toc-ui/src/menu/menu.ts](../../../univer/packages/docs-toc-ui/src/menu/menu.ts) 与 [menu/schema.ts](../../../univer/packages/docs-toc-ui/src/menu/schema.ts) | Insert / CELL、order 7、grid row 1 / col 1 / showLabel，automatic / custom 两项；传统正文、选区和编辑权限决定状态。 |
| [docs-toc-ui/src/controllers/table-of-contents-ribbon.controller.ts](../../../univer/packages/docs-toc-ui/src/controllers/table-of-contents-ribbon.controller.ts) | contextual 目录管理页及 update/delete；原有坐标和显隐规则见既有证据。 |

本批入口根增量 **0**，新增内容命令 ID **1**。既有分类不变：常驻核心根 **0**、插件扩展根 **1**、上下文根 **2**、专用溢出根 **0**；插入子菜单叶 **2**、Layout 复用呈现 **2**、更新模式 **2**。命令、叶项、对话框控件和呈现副本分别计数，数量不代表验收。

<a id="doc-04-toc-insertion-command-dialog-2026-11-28--已落盘的实现候选"></a>

### 已落盘的实现候选

- [document-toc-command.ts](../../packages/office-studio/src/features/document/toc/document-toc-command.ts) 新增同源插入状态与 detached plan。验证传统正文、真实折叠 UTF-16 光标、顶层段落、已有 TOC、锁定字段、目标 edit 和被复制标题 view 权限；校验类型、有限级别和正整数逻辑页码。标签按 own-property 读取，避免 `toString` 标题 ID 读取原型成员。无标题或无效上下文拒绝，源模型不变。
- [document-commands.ts](../../packages/office-studio/src/features/document/commands/document-commands.ts) 接固定命令，复用 insertBlocks 与字段 / 内容控件 / 评论迁移；先在副本完成结构和最终 ACL 检查再发布。[content-control-editing.ts](../../packages/office-studio/src/features/document/services/content-control-editing.ts) 将该 ID 分类为文字输入，沿用既有 finalizer 和陈旧 inputGeneration 拒绝。
- 新 [document-toc-commands.ts](../../packages/office-studio/src/api/document-toc-commands.ts) 接公开扁平参数。省略对象按 `{}` 处理，仅从已有、有效且 revision 匹配的正文无 host 会话取得光标；不创建默认输入点。构造同一 DocumentEditorCommandRequest，带 expectedRevision / expectedHistoryGeneration / inputGeneration，复用原子 commit。typed `{command,selection}` 返回原结果对象；flat 返回 changed 布尔；缺失文档或有效正文会话返回 false。
- 共享 [office-studio.ts](../../packages/office-studio/src/api/office-studio.ts) 由主任务接线：LABELS 循环跳过重复 ID、显式注册 wrapper；BeforeCommandExecute 前捕获文档 owner、history owner/generation、revision、输入 generation、用户及活动文档，拒绝观察者改选、同 ID 重开和切换。先物化首次历史再捕获身份；无文档不提前读取 revision。[index.ts](../../packages/office-studio/src/index.ts) 导出固定 ID、flat DTO 和领域 request。
- [DocumentWorkbench.vue](../../packages/office-studio/src/components/DocumentWorkbench.vue) 的 automatic/custom 均执行固定命令。automatic 带本地化标题，custom 不附加标题；只有 automatic 提前检查默认 level 3 的标题，因此仅有 level 4+ 时仍能打开 custom。插入 / 更新对话框捕获文档、API、history、revision、输入和 selection；失效目标拒绝，切换或同 ID 更换 Studio 关闭旧草稿。
- [DocumentTableOfContentsDialog.vue](../../packages/office-studio/src/components/document/DocumentTableOfContentsDialog.vue) 保持 antdv-next Form / Modal / Select / Checkbox，补主题化 Alert、disabled、composition 守卫。失败或 BeforeCommand 取消保留设置与错误，父层成功后才关闭；关闭后仅向仍有效目标恢复焦点。

模块归属：领域目录计划 → 内容命令 → 既有 Studio 文档隔离事务 / 历史 → Vue / antdv-next 视图。本批计算仍在主线程 TypeScript，未新增 Worker / WASM 协议或第二套权威引擎；没有性能测量和优化声明。

<a id="doc-04-toc-insertion-command-dialog-2026-11-28--静态检查与后置草稿"></a>

### 静态检查与后置草稿

已执行只读 TS/JS parser、Vue SFC/template parser、本地 import/export 路径检查：**12 个文件、13 段脚本（含 1 段浏览器夹具）、2 个 Vue 模板、677 条本地引用，错误 0**。包含本批 Docs 文件与已接线共享 API / index。该结果仅为语法与引用检查，不是类型检查、构建或行为验收。

两份 DOC-04 证据的 **41 个本地链接**均存在；本批已跟踪文件的限定 `git diff --check` 和新文件尾部空白 / 末尾换行检查通过。外部网页未做 HTTP 验证。

| 未运行草稿 | 声明 / 计划展开用例 | 覆盖意图 |
| --- | --- | --- |
| [document-toc-insertion-command.contract.test.js](../../packages/office-studio/tests/document-toc-insertion-command.contract.test.js) | 10 / 27 | 固定命令、光标拆段、TOC/PAGEREF 父关系、标题、级别、缺失标签、原型 ID、错误 DTO、上下文、ACL、字段锁和源模型不变。 |
| [document-toc-insertion-runtime.contract.test.js](../../packages/office-studio/tests/document-toc-insertion-runtime.contract.test.js) | 9 / 13 | 真实 Studio/FDocument、typed/flat、取消/改选/同 ID 重开/活动切换、版本守卫、文档隔离历史、undo/redo、公开 JSON 保存重开；省略参数与无输入会话。 |
| [document-section-layout.browser.test.js](../../packages/office-studio/tests/document-section-layout.browser.test.js) 本批增量 | 5 / 6 | classic/grid 真实菜单、取消保留草稿、规范事件、undo/redo/快照；陈旧光标、level 4+ 修正、同 ID Studio 更换、更新拒绝后重试。 |

数量来自 AST 静态声明和字面量 test.each 展开。**运行 0**；未启动测试、类型检查、构建、Rust/WASM、dev、浏览器、Office 或性能基准。真实 IME、焦点、主题、两种 Canvas 后端和页面像素均未验收。DOCX / 独立 Office 重开未验收，JSON 草稿不代替其证据。

<a id="doc-04-toc-insertion-command-dialog-2026-11-28--未完成项与差异"></a>

### 未完成项与差异

后续[完整布局与历史合并](DOC-04-outline-toc.md#doc-04-toc-layout-history-2026-11-28)已接插入后的最多三次完整布局重建和同一历史，以及真实 Canvas/font provider；同记录续批接手动全文/只页码最多三次、公开 flat update/delete 与真实公共对话框 operation 宿主。公开 flat 插入/更新改为异步等待真实布局，没有宿主返回 false；delete 无布局依赖，typed 显式模型命令仍保留同步能力。上文 flat 返回布尔及草稿计数属于该轮历史快照，后续 wrapper 返回 Promise 的最终布尔。运行验证仍未执行，复杂原生来源、所有边界及全部公开行为等价仍有缺口。

本地 malformed DTO、源标题 view ACL、原生字段 / SDT 锁和事务保护较固定上游更严格，这是实现差异。复杂原生 TOC、更多来源 / 开关、Roman 等页码标签、旧快照缩进迁移及通用制表位继续按既有清单推进。完整交付范围不变，所有功能保持未验收。

---

<a id="doc-04-toc-layout-history-2026-11-28"></a>

<a id="doc-04-toc-layout-history-2026-11-28--doc-04-目录插入后的完整布局与历史合并"></a>

## DOC-04 目录插入后的完整布局与历史合并

日期：2026-11-28 / Asia/Shanghai。状态：**已落盘、未验收**。续接线程 `01a220b5-b017-7723-b522-04979a516e34`，沿用[插入命令与入口清点](DOC-04-outline-toc.md#doc-04-toc-insertion-command-dialog-2026-11-28)。全部功能及 Pro 范围保持不变。

<a id="doc-04-toc-layout-history-2026-11-28--固定来源与数量"></a>

### 固定来源与数量

只读参考仓库 `E:\rust_test\univer`，v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。

| 来源 | 可复查契约 |
| --- | --- |
| [docs-toc/src/commands/table-of-contents.command.ts](../../../univer/packages/docs-toc/src/commands/table-of-contents.command.ts) | `InsertTableOfContentsCommand` 先等待完整排版，插入后调用更新；`updateTableOfContents` 最多三次，每次修改后等待新布局，插入与后续更新共用 historyGroupId。`waitForCompleteLayout` / `waitForNextCompleteLayout` 的布局等待超时为 30 秒。 |
| [docs-toc-ui/src/commands/table-of-contents-dialog.operation.ts](../../../univer/packages/docs-toc-ui/src/commands/table-of-contents-dialog.operation.ts) | automatic/custom 复用插入命令；既有分组、显隐、布局和成功关闭语义不变。 |
| [core/src/services/undoredo/undoredo.service.ts](../../../univer/packages/core/src/services/undoredo/undoredo.service.ts) | 内容历史按 unit 隔离；本项目借用已有 exact-top amendment，保留一次用户撤销的可观察效果。 |

本批新增常驻、插件扩展、上下文、溢出根和子菜单均为 **0**，未新增公式名称。沿用既有目录插件根 1、上下文根 2、automatic/custom 子项 2；API、布局事件和内部任务状态不计作 UI 功能入口。Docs 常规根 54 / 三分类数量与上批相同；计数不作为行为验收。

<a id="doc-04-toc-layout-history-2026-11-28--生产链路与边界"></a>

### 生产链路与边界

- [DocumentCanvasViewport.vue](../../packages/office-studio/src/components/document/DocumentCanvasViewport.vue) 在现有 `layoutDocument` 权威路径发布 `layout-state`：`source / layoutGeneration / fontVersion / complete / layout / engine`。开始计算、组字、字体加载、失活和卸载发布 pending；只有当前模型的非预览、非 inspection、字体就绪结果可发布 complete。当前实际 engine 为 **main-thread**，没有新建布局 Worker，也不把同步排版描述为已完成 Worker 优化。
- 字体监听绑定实际宿主的 `FontFaceSet`，覆盖 loading/loadingdone/loadingerror、首次 ready 和卸载释放。字体代次变化重建测宽缓存，避免已缓存的后备字体宽度继续用于新字体。 [document-text-layout.ts](../../packages/office-studio/src/features/document/layout/document-text-layout.ts) 的 `createTextMeasurer` 增加可选宿主 `Document`，默认调用兼容；Canvas 的测宽与字体状态使用同一宿主。
- [DocumentWorkbench.vue](../../packages/office-studio/src/components/DocumentWorkbench.vue) 将实际 Canvas publication 与当前 FDocument、模型 revision 和 history generation 绑定。只在源模型相同或首次归一化数据相同时映射权威模型；组字、失活、模型/宿主切换及同 ID reopen 不接受旧结果。未就绪时禁用插入并不提供旧页码。临时布局、字体代次、provider 和监听均不写入文档快照。
- 新 [document-toc-layout.ts](../../packages/office-studio/src/api/document-toc-layout.ts) 提供 `bindDocumentTocLayout`、版本化 read/subscribe、当前 owner 判断、等待与释放。等待同时检查 source 身份、unit、revision、history generation、布局代次和完整性；同步完成早于订阅的情况重新读取。等待有 30 秒上界，取消、替换、关闭和卸载释放监听/timer。
- [document-toc-commands.ts](../../packages/office-studio/src/api/document-toc-commands.ts) 保留 typed UI 的同步结果，并调度插入后的重排；公开 flat 命令通过异步 `executeCommand` 等待真实完整布局、用实际页码插入，再等待后续重排。没有布局宿主返回 false，不把调用者的数字当作渲染器；`executeCommandSync` 对 flat 参数拒绝。typed/headless 显式文档命令仍可构造模型，其后续排版结果为 unavailable。
- 新 [document-toc-pagination.ts](../../packages/office-studio/src/api/document-toc-pagination.ts) 从插入前后稳定 TOC 身份确定目标，最多执行三次完整更新。每次读取新布局后经原命令、ACL、字段/内容控件锁和候选事务发布，保持插入后光标。更晚的内容、选区、活动文档、用户、输入代次、保存、撤销重做、历史/模型替换或 owner 失效停止旧任务。BeforeCommand hooks 改变布局/字体/请求参数也不能授权旧候选。
- [office-studio.ts](../../packages/office-studio/src/api/office-studio.ts) 将内部不可序列化 amendment capability 接入原文档事务；外部 JSON 不能指定任意历史条目。 [document-history-cache.ts](../../packages/office-studio/src/features/document/services/document-history-cache.ts) 合并时保留最初 undo 与同一 snapshot pair，并在成功发布后更新 after，因此后续 on-open 字段缓存 rebase 仍覆盖最终 redo。失败、取消和无变化不增加空历史。
- [FDocument.bindTocLayout](../../packages/office-studio/src/api/facade.ts) 公开真实 renderer provider 绑定；[index.ts](../../packages/office-studio/src/index.ts) 导出 provider/publication/result 类型及 `waitForDocumentTocPagination`。任务结果区分 settled/limit/canceled/unavailable/rejected；临时状态不改持久模型。

全部可替换控件沿用 `antdv-next` 与现有 ConfigProvider，本批未新增原生表单控件。新增 Canvas layout publication、字体监听与 DOM 测宽属于平台/排版边界，纯 TOC 模型与事务不依赖 DOM。未改变 Worker/WASM 协议和权威计算域，不声明端到端性能优化。

<a id="doc-04-toc-layout-history-2026-11-28--未运行草稿"></a>

### 未运行草稿

| 文件 | 覆盖意图 |
| --- | --- |
| [document-toc-insertion-runtime.contract.test.js](../../packages/office-studio/tests/document-toc-insertion-runtime.contract.test.js) | 真实 Studio/FDocument：插入后完整布局与页码、光标、单次 undo/redo、保存重开；flat async/无宿主拒绝、pending/过期布局、三次非收敛上界、保存/改选/撤销/owner/同 ID reopen 取消、hook 内字体失效与监听释放。旧 flat 草稿同步断言已修正为 await/rejects。 |
| [document-field-cache.contract.test.js](../../packages/office-studio/tests/document-field-cache.contract.test.js) | amendment 保留原 undo，字段 cache rebase 使用最终 redo；未发布或发布抛错不污染 retained pair。 |
| [document-toc-pagination.browser.test.js](../../packages/office-studio/tests/document-toc-pagination.browser.test.js) | classic/grid、明暗主题、真实 Ant 目录菜单 → Canvas 布局 → 页码 → 单历史 undo/redo；FontFaceSet pending/complete/代次和不写内容历史。合成字体事件不等于真实网络字体、宿主浏览器和 Windows IME 验收。 |

当前阶段仅执行只读语法、引用、来源路径、文档链接与 diff 检查；草稿均未运行。测试、类型检查、前端构建、Rust/WASM、dev、浏览器、Office 往返及性能基准全部后置。最终静态检查范围与结果交接主任务记录。

本批静态快照：14 份生产/草稿文件、15 段脚本（含 1 段浏览器夹具）、2 份 Vue 模板和 841 处本地 import/export 路径通过只读 parser/引用检查；三份 mjs 的 `node --check` 通过。三份 DOC-04 证据的 60 处本地链接及限定 `git diff --check` 通过；最初 parser 因根目录没有直接导出的 `@vue/compiler-sfc` 退出，改用已安装 Vue 的 `vue/compiler-sfc` 后完成检查，没有安装新依赖。测试草稿声明/字面量 each 展开为 runtime **15/22**、字段缓存历史 **6/6**、浏览器 **2/3**；这三个数字分别属于各文件，历史字段缓存文件的原 4 条未计为本批新增。

<a id="doc-04-toc-layout-history-2026-11-28--继续缺口"></a>

### 继续缺口

- 手动 update / flat update-delete 已在下述续批接线；真实运行验收仍未执行，不由插入路径或静态检查推断整个 DOC-04 已完成。
- 复杂原生 TOC 来源/开关、部分段落字段、更多页码格式、通用制表位与旧快照迁移保留原缺口。当前数值页码不代表 Roman 等格式完整支持。
- 文档布局仍在主线程；长文档的 Worker/Rust 热点迁移、真实字体加载/错误、跨宿主测宽、IME/焦点、两种渲染后端、Office 独立重开及可复现性能/内存证据未验收。
- 三次之后仍不收敛返回 limit，拒绝第四次内容修改；这不是完整排版精度或所有 Office 样本已达标的声明。

<a id="doc-04-toc-layout-history-2026-11-28--手动更新与删除续批"></a>

### 手动更新与删除续批

继续读取固定 `IUpdateTableOfContentsCommandParams`、`IDeleteTableOfContentsCommandParams`、`updateTableOfContents`、`DeleteTableOfContentsCommand`，以及 [TOC menu](../../../univer/packages/docs-toc-ui/src/menu/menu.ts)、[上下文 Ribbon controller](../../../univer/packages/docs-toc-ui/src/controllers/table-of-contents-ribbon.controller.ts) 和 [更新对话框 operation](../../../univer/packages/docs-toc-ui/src/commands/table-of-contents-dialog.operation.ts)。固定 update DTO 为 `{ unitId?, rangeId?, mode?: 'pageNumbersOnly' | 'entireTable' }`，缺省为全文；delete DTO 为 `{ unitId?, rangeId? }`。显式 rangeId 独立于当前光标；未传 ID 则由当前正文范围起点取得目标。更新等待完整排版，删除没有该依赖。

- 新 [document-toc-action-commands.ts](../../packages/office-studio/src/api/document-toc-action-commands.ts) 单独注册两个既有 ID。typed UI 请求继续返回同步 DocumentEditorCommandResult；公开 flat 走异步 executeCommand，直接 sync 调用拒绝。rangeId 支持实际外层 TOC 字段 ID 及领域内部稳定 ID；原生外层 owner 位于目录行外时，通过其真实字符范围解析唯一目录，拒绝缺失/歧义目标。
- flat update 将 `entireTable` 映射到既有领域 `all`，`pageNumbersOnly` 保持只更新页码，初次执行后最多再更新两次，总计至多三次；插入后的重排仍保留三次上界。每个手动更新只创建自己的初始历史，后续 amendment 不并入更早的插入或其他用户编辑。已准确的 page-only 返回 true，不增加空历史、不清除输入格式。
- flat delete 复用同一领域锁、权限、字段/SDT/评论与选区映射事务，无需 renderer；取消同文档旧页码任务。显式目标更新/删除保留独立正文光标或 story 输入及 typing marks；没有输入会话时不制造默认会话。上述源目标、用户、活动文档、历史、输入与布局版本均在异步等待后复核。
- [document-commands.ts](../../packages/office-studio/src/features/document/commands/document-commands.ts) 的 delete 请求增加可选 `preserveInputSelection`，沿用 update 同一显式目标语义；权限与锁由完整目标目录、变更块和字段实体检查，不因光标位于别处跳过。`office-studio.ts` 原事务为这类显式正文目录动作保留独立 story/辅助 host 输入；两个 ID 从通用注册循环移到专用 adapter，BeforeCommand owner 保护扩到三条目录命令。
- `document-toc-layout.ts` 在等待返回与下一微任务之间再次检查 exact publication，拒绝已换字体/布局的旧页码。插入与手动更新复用此检查；提交观察者已关闭文档时，不会为了后台任务重新物化已关闭的 history。
- `DocumentWorkbench.vue` 在布局 pending 时禁用两种更新；删除仍读取实际目录锁/权限而不等待布局。 [document-ribbon.ts](../../packages/office-studio/src/components/document/document-ribbon.ts) 的上下文和右键更新入口改用固定 `doc.operation.open-table-of-contents-dialog`，本地旧 operation 仍兼容到同一对话框。没有增加根项、叶项或占位按钮。

本续批的公共 **内容命令** DTO 和异步结果已接线。新增 [document-toc-dialog-editors.ts](../../packages/office-studio/src/api/document-toc-dialog-editors.ts) 将固定 `doc.operation.open-table-of-contents-dialog` 实际注册到 Studio，`FDocument.bindTocDialogEditor` / `openTableOfContentsDialog` 与 Workbench 的真实 Ant 对话框相连。打开前复核正文目录、模型/输入/历史、真实布局及可用更新权限；失活、卸载、关闭、同 ID reopen 或新 owner 替换使旧能力失效。工具栏/右键/API 复用这一 operation，legacy 本地 ID 只作视图别名；操作本身不修改内容或历史。

malformed DTO、ACL/锁与原生保真失败使用本项目明确异常，比固定部分 false 路径严格；目标缺失、无 renderer 或等待取消返回 false。所有可替换控件继续使用 antdv-next。

追加未运行草稿：runtime 的全文/只页码、实际 field rangeId、默认目标、无输入会话、独立 story/typing marks、锁/权限、取消/陈旧 guard、无 renderer 更新拒绝、无 renderer 删除、三次总上界和单历史；真实 dialog operation 的权限/输入/布局、owner 替换、BeforeCommand 改选与同 ID 释放；浏览器的 classic/grid 实际更新对话框→全文重排→删除→undo/redo、公开 operation 打开 Ant Modal 与失活/重激活；原领域 Ribbon 草稿改为固定 operation ID。运行验证继续为 0；后续统一静态快照另记，不以此前 14 文件结果覆盖本续批。

手动更新/删除及公共对话框续批静态快照：**20 个生产/草稿文件、21 段脚本、2 个 Vue 模板、963 条本地 import/export 引用和 3 份证据的 67 处本地链接，错误 0**；4 份 mjs `node --check` 与限定 `git diff --check` 通过。草稿声明/字面量 each 展开分别为 runtime **27/38**、字段缓存 **6/6**、浏览器 **4/6**、既有领域 TOC **34/34**；领域文件只调整原入口 ID，没有新增 34 个功能。上述仅语法/路径/文档和计数检查，不包括类型、构建或任何运行验收。
