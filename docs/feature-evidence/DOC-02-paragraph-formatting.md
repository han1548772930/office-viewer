# Docs 段落、命名样式、上下标与分隔线

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [DOC-02 分隔线命令、边框与保存](#doc-02-horizontal-line)
- [DOC-02 段落缩进、行距与段前后间距](#doc-02-paragraph-spacing-indent)
- [DOC-02 Vertical Alignment Evidence](#doc-02-vertical-align)
- [Docs 命名段落样式](#doc-named-paragraph-styles)

<a id="doc-02-horizontal-line"></a>

<a id="doc-02-horizontal-line--doc-02-分隔线命令边框与保存"></a>

## DOC-02 分隔线命令、边框与保存

记录日期：2026-11-27。状态：**已落盘、未验收**。关联 DOC-02 段落格式、DOC-03 story 和 DOC-22 读写。本批补生产实现与契约草稿，只做静态阅读、限定 diff 和路径核对；未运行测试、类型检查、构建、浏览器/dev、Rust/WASM 或基准。

<a id="doc-02-horizontal-line--固定来源与入口"></a>

### 固定来源与入口

参考只读仓库 `E:\rust_test\univer`，Univer v1.6.0，固定提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。没有新增线上演示或 Office 文件样本证据。

| 固定来源 | 已读契约 |
| --- | --- |
| [menu/schema.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/menu/schema.ts) | INSERT → MEDIA 的分隔线为 order 4、grid r2c5；classic 按组内 order 排序。正文段落、内容 gap、空段落、表格块和段落工具菜单另有上下文挂载。 |
| [menu/menu.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/menu/menu.ts) | `HorizontalLineFactory` 为 Button、ReduceIcon、`docs-ui.toolbar.horizontalLine`；无有效 Docs range 时禁用，非 Docs 单元时隐藏。 |
| [menu/paragraph-menu.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/menu/paragraph-menu.ts) | 空段落的 `EmptyParagraphHorizontalLineMenuItemFactory` 执行 horizontal-line；`InsertHorizontalLineBellowMenuItemFactory` 执行 bellow。两个 factory 本身没有额外 disabled/hidden observable；实际位置由父菜单上下文决定。 |
| [doc-horizontal-line.command.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/commands/commands/doc-horizontal-line.command.ts) | `doc.command.horizontal-line` 转发 BreakLineCommand，默认 width 1、padding 5、RGB #CDD0D8、SOLID。`doc.command.insert-horizontal-line-bellow` 优先消费 DocContentInsertService 的结构 gap，否则使用当前 paragraph.startIndex + 1。 |
| [break-line.command.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/commands/commands/break-line.command.ts) | 复用 RichTextEditingMutation 和既有选区/段落拆分；水平线参数进入段落生成。InsertGap 与文字插入是不同路径。 |
| [docs/utils/paragraphs.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs/src/utils/paragraphs.ts) | 参数最终写入 `paragraphStyle.borderBottom`，并设置 `spaceBelow: { v: 10 }`；没有独立的 horizontalLine 段落字段。新段继承原 styleId、bullet 和段落属性，先删除旧 borderBottom。 |

按 schema 的静态挂载分别记录，不能把这些数量解释为功能验收或运行态可见总数：

| 分类 / 标签 | 父位置与顺序 | 命令 | 当前本地接线 |
| --- | --- | --- | --- |
| 常驻顶部 / 分隔线 | INSERT → MEDIA，order 4，r2c5 | horizontal-line | [document-ribbon.ts](../../packages/office-studio/src/components/document/document-ribbon.ts) 的 `doc-divider` 已由主任务改为真实 ID；根、分组和位置保留 |
| 段落右键 / 下方插入 → 分隔线 | PARAGRAPH → LAYOUT → INSERT_BELLOW_MENU_ID，子项 order 3 | bellow | 命令已注册；对应完整右键子项仍待接线 |
| 内容 gap / 分隔线 | DOC_CONTENT_INSERT_MENU_ID → LAYOUT，order 3 | bellow | 结构 gap 的 consumeInsertRange 路径待接线 |
| 空段落菜单 / 分隔线 | EMPTY_PARAGRAPH_MENU_ID → LAYOUT，order 4 | horizontal-line | 命令已注册；专用菜单待接线 |
| 表格块右键 / 下方插入 → 分隔线 | DOC_TABLE_BLOCK_MENU_ID → LAYOUT → INSERT_BELLOW_MENU_ID，子项 order 3 | bellow | 表格结构 gap 和专用入口待接线 |
| 段落浮动插入 / 分隔线 | DOC_PARAGRAPH_T_INSERT_MENU_ID → quickBottom，order 5 | horizontal-line | 专用浮动入口待接线 |
| 段落浮动下方插入 / 分隔线 | DOC_PARAGRAPH_T_INSERT_BELOW_MENU_ID → quickBottom，order 5 | bellow | 专用浮动入口待接线 |

本切片为 **1 个常驻顶部根、0 个插件扩展顶部根、0 个独立溢出根、6 个上下文子项挂载**。同一根的 classic/grid 和共享 More 呈现不重复计数。当前三个本地命令 ID 包括一个保留的旧别名，不代表三个功能。完整顶部与 Pro 范围继续按[工具栏台账](../UNIVER_TOOLBAR_PARITY.md)和[完整功能清单](../UNIVER_FEATURE_PARITY.md)核对。

<a id="doc-02-horizontal-line--本地模型事务与数据"></a>

### 本地模型、事务与数据

[document-commands.ts](../../packages/office-studio/src/features/document/commands/document-commands.ts) 保留 `doc.command.insert-divider`，新增真实 `doc.command.horizontal-line` 和 `doc.command.insert-horizontal-line-bellow`；[document-editor-commands.ts](../../packages/office-studio/src/api/document-editor-commands.ts) 统一注册，Facade 和顶部复用同一文档候选与内容历史。

horizontal-line 复用既有 `insertBlocks`，分隔线置于拆分后的 head 与可编辑 tail 之间，作者文字、样式、字段和内容控件走既有变换。bellow 在公开命令入口将 focus 转为当前作用域段落结尾的折叠范围，再执行 horizontal-line；权限、内容锁和控件 affinity 检查使用这个实际插入范围。API 事件与单次内容历史保留调用的 bellow ID。结构表格选区需要合法文字位置，当前明确拒绝；没有用空操作代替结构 gap。

主任务同步补齐 [document-ribbon.ts](../../packages/office-studio/src/components/document/document-ribbon.ts) 的 `documentCommandFromRibbon`，适配 horizontal-line、bellow 和原别名；顶部按钮同步 `editingDisabled`。这保证真实 Ribbon ID 能进入既有执行路径，不能仅以 schema 中的 ID 更新判断接线完成。

[document-horizontal-line.ts](../../packages/office-studio/src/features/document/model/document-horizontal-line.ts) 提供 `DocumentHorizontalLineBorder` 和默认边框。沿用已有 `DocumentBlock.type = 'divider'` 与 `metadata.documentDividerBorder`，没有第二套领域树。border getter 供解析、写出和两条布局路径复用；新增 `LayoutDivider.style` 为可选的 solid/dot/dash，没有更改 DrawCommand 或 Worker/WASM 协议。段后 10 在本地 CSS px 模型中记为 `10 × 4/3`，写回公开默认 NumberUnit 仍为 `{ v: 10 }`。

[document-body-paragraph.ts](../../packages/office-studio/src/api/document-body-paragraph.ts) 将空 borderBottom 段落归一为 divider，保留 width、padding、color、dashStyle 和来源未知属性。归一发生在标题/列表解析之后，避免继承状态覆盖分隔线；列表的公开来源保留，divider 不新增列表求值引擎。非空 borderBottom 段落保持真实文字；即使旧 Office 来源扩展声明 divider，也按当前段落文字与类型恢复，避免写出时丢弃新文字。入口拒绝负 width/padding 和非 0–3 的 dashStyle；内部不重复校验。

[document-body-write.ts](../../packages/office-studio/src/api/document-body-write.ts) 的 divider 分支复用 paragraph writer，写当前 borderBottom，并保留源边框未知字段。默认 SOLID=1、DOT=2、DASH=3；公开 UNSPECIFIED=0 在本地渲染为 solid，写出归一为 1，这项枚举差异尚未用独立 Office 样本核实。[document-body-source.ts](../../packages/office-studio/src/api/document-body-source.ts) 将 documentDividerBorder 列为派生字段，不在公开 Office 来源扩展中另存一份边框状态。

<a id="doc-02-horizontal-line--布局canvas-与界面"></a>

### 布局、Canvas 与界面

[document-block-layout.ts](../../packages/office-studio/src/features/document/layout/document-block-layout.ts) 与 [document-block-measurement.ts](../../packages/office-studio/src/features/document/layout/document-block-measurement.ts) 共用边框，线条厚度来自 width，纵向位置来自 padding，占位高度为 `max(18, padding × 2 + width)`。正文/story 分页与表格测量使用同一数据；已有 note separator 的宽度比例、位置和颜色规则保留。

[document-scene.ts](../../packages/office-studio/src/features/document/rendering/document-scene.ts) 按缩放后的厚度绘制实线，按同一 DrawCommand 分段绘制点线和虚线；width 0 不绘制。Canvas2D/WebGPU 继续消费同一场景，没有新增渲染后端、传输或性能声明。

本批没有新增 UI 控件。主任务的顶部按钮仍使用统一 Ribbon/`antdv-next` 路径和 ConfigProvider 主题。明暗主题、classic/grid 溢出、点击后的焦点恢复、真实输入法与画布交互尚未执行验收。

<a id="doc-02-horizontal-line--契约草稿与剩余验收"></a>

### 契约草稿与剩余验收

[document-horizontal-line.contract.test.js](../../packages/office-studio/tests/document-horizontal-line.contract.test.js) 新增 **9 个 test 声明，全部未运行**。草稿调用真实 OfficeStudio/FDocument、codec、content controls、story host、布局与场景；覆盖两个插入模式及旧别名、作者文字和样式、单次历史/undo/redo/save、默认边框、非默认边框和未知字段、标题/列表继承、非空段落来源恢复、边界拒绝、正文/单元格线型与厚度、内容锁/权限拒绝和 header story 隔离。主任务在 [document-toolbar-state.contract.test.js](../../packages/office-studio/tests/document-toolbar-state.contract.test.js) 另补真实 Ribbon → 适配 → 领域插入、旧别名/bellow 和禁用态草稿，也未运行。

以下保留为缺口和未验收项：

- 上下文右键、空段落、浮动工具和结构 gap 仍需完整接线。bellow 的段落结尾路径不能作为 DocContentInsertService.consumeInsertRange 的验收。
- 本地显式 divider 加可编辑 tail 与固定版带 borderBottom 的段落拆分、继承样式/列表以及 InsertGap 语义存在结构差异；所有位置、编号标记与编辑体验仍需浏览器及公开样本核对。
- 初批非空段落的下边框只保留数据；后续[五边布局续接](#doc-02-paragraph-border-groups-2026-12-03)已接四边与 between 的真实派生绘制，完整边框编辑与实际验收仍按下文边界记录。
- 本批只补公开 body 和快照路径，真实 DOCX 解析/写出、独立 Office 重开、段落边框未知属性和线型保真尚未验收。
- 正文、表格、story、note 的生产输入闭环、主题、焦点、Windows IME 与大样本性能/内存未测量。没有运行结果，不能把契约草稿或静态接线标为已验收。

限定 `git diff --check` 通过；新增文件无尾随空白。静态核对 15 个文档本地链接、6 个固定源码链接、两个新源文件的 8 个相对 import 和两个契约的 19 个 SSR 模块路径，均存在。静态检查只证明本批 diff、导入和引用路径可复查；整个 DOC-02、Docs/Sheets 及 Pro 功能的完整交付目标保持不变。

<a id="doc-02-horizontal-line--doc-horizontal-line-code-input"></a>

<a id="doc-02-horizontal-line--code-选区禁用与迟到输入命令续修2026-11-27"></a>

### CODE 选区禁用与迟到输入命令续修（2026-11-27）

状态：**已落盘、未验收**。本批继续 INSERT / MEDIA 的既有分隔线根；常驻、插件扩展、独立溢出和上下文入口增量均为零，原 1 个顶部根与 6 处上下文挂载继续保留。固定版本、命令 ID、order 4、grid r2c5 和三个既有命令/别名没有变化。

固定 [HorizontalLineFactory](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/menu/menu.ts#L1412) 使用 [disableMenuWhenNoDocRange](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/menu/menu.ts#L331)，除无范围、文档 Edit 权限外，会检查所有相交的 CODE text ranges，交集使用包含边界的 `<=`。只读取 focus 的代码块祖先会漏过跨块和反向范围，不能据此认定对齐。固定 [horizontal-line / bellow](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/commands/commands/doc-horizontal-line.command.ts) 仍复用 BreakLineCommand；bellow 的结构 gap 语义保持原待实现项。

[document-ribbon.ts](../../packages/office-studio/src/components/document/document-ribbon.ts) 的同步 `documentRibbonSelectionHasCode` 复用现有 orderedSelection / textTargets、表格选区目标和 documentBlockChildContainers，按整个选区的目标身份遍历 CODE 及其子内容，包含正反向跨块、零偏移边界、引用中的 CODE 和表格范围。可选内部 `DocumentRibbonContext.selectionHasCode` 驱动既有分隔线根；旧调用方继续支持原 structuredBlock/code 状态。[DocumentWorkbench.vue](../../packages/office-studio/src/components/DocumentWorkbench.vue) 缓存此派生结果，使用当前 editingModel 和 selection；传统独立 story 不误读正文 CODE。原输入、权限和主题禁用继续生效，没有增加模型字段或第二套范围引擎。

Workbench 的原 inactive/composition 守卫增加 `doc.command.horizontal-line`、`doc.command.insert-divider` 和 `doc.command.insert-horizontal-line-bellow`，在迟到 Ribbon 回调进入 mutation 前返回。正常插入、别名、内容权限、Facade 命令、文档历史和保存路径继续复用既有实现；公共 API、领域模型、Worker/WASM 及跨边界协议未变。

既有 [toolbar-state 契约草稿](../../packages/office-studio/tests/document-toolbar-state.contract.test.js) 增加两处 each 声明、十个计划案例，使用真实 wrap-structured-block 创建 CODE / quote 和真实表格范围，覆盖七种正文/嵌套/边界方向及三个表格范围；原七场景另核对旧上下文禁用判定。[Home 浏览器草稿](../../packages/office-studio/tests/document-home-colors.browser.test.js) 增加两个正反向范围案例，使用真实 FDocument 生成 CODE，实际 Ribbon 禁用分隔线，移出 CODE 后实际插入并撤销，核对代码内容、历史与焦点。原 Home/Story 的六个合成 composition 案例和 Home 两个 KeepAlive 失活案例追加三个迟到命令，核对模型、命令事件和历史保持；没有新增这些案例的数量。[Story 草稿](../../packages/office-studio/tests/document-story-input.browser.test.js) 的四个场景覆盖 flat/rich 及 classic/grid 和初始主题。合成 DOM composition 不作为真实 Windows IME 证据。

按 AST 读取全部 test 声明并展开 each 与显式外层 for，当前 toolbar-state 为 **22 声明 / 36 计划**，Home 为 **31 / 43**，Story 为 **27 / 57**。本批增量分别为 2/10、1/2、0/0；此前 20/26 与 30/41 属上一批快照。未修改的 [horizontal-line 契约](../../packages/office-studio/tests/document-horizontal-line.contract.test.js) 保持 9/9，[toolbar 浏览器草稿](../../packages/office-studio/tests/document-toolbar.browser.test.js) 保持 24/29。AST 只作计数；本批测试、类型检查、构建、dev、浏览器、Rust/WASM、服务及基准执行均为 **0**，统一生产语法、引用、链接和 diff 收尾由主线完成。

本批没有新增产品 UI；既有 Ribbon、输入桥与主题继续沿 Vue / `antdv-next` / ConfigProvider。完整浏览器运行、主题/RTL、焦点与原生 IME、性能/内存均未验收。当时尚缺的六处上下文/gap、非空段落绘制及 native 五边读写已在下述续批接入，完整继承及独立 Office 文件行为继续未验收，未以禁用与输入守卫标为完成。

<a id="doc-02-horizontal-line-gap-border-2026-12-03"></a>

### 2026-12-03 六处上下文、结构间隔与非空段落下边框

状态：**已接入，未验收**。继续读取本节固定的 `paragraph-menu.ts`、`schema.ts`、`doc-horizontal-line.command.ts`、`break-line.command.ts` 与 `docs/utils/paragraphs.ts`；绘制参照固定 `engine-render/src/components/docs/document.ts::_drawParagraphBorders` 的原始作者线宽、段落缩进和下边距。该实现没有宣称复制上游内部段落流或全部 Word 边框样式。

| 原有上下文挂载 | 本地菜单位置 | 命令与目标 |
| --- | --- | --- |
| 段落右键下方插入 | `layout-below` | bellow；明确 `afterBlockId` |
| 内容间隔插入 | `content-insert` | bellow；明确 `afterBlockId` |
| 空段落菜单 | `empty-paragraph` | horizontal-line；当前文本选区 |
| 段落浮动插入 | `quick-insert` | horizontal-line；当前文本选区 |
| 段落浮动下方插入 | `quick-insert-below` | bellow；明确 `afterBlockId` |
| 表格块下方插入 | `table-below` | bellow；完整表格 ID |

此前确认缺失的 6 处上下文子项由 [document-structure-ribbon.ts](../../packages/office-studio/src/components/document/document-structure-ribbon.ts) 挂到既有 Ant Dropdown/Menu/Drawer。经典和窄屏沿用同一菜单定义；叶项的 order 分别保留普通 3、空段落 4、quick 5。现有结构/图片扩展的相对顺序保持，分隔线入口不另算常规根；本批为 **0 个常规根、6 处上下文子项补接**，不是 6 个功能组验收。

[document-ribbon.ts](../../packages/office-studio/src/components/document/document-ribbon.ts) 与[公开命令边界](../../packages/office-studio/src/api/document-editor-commands.ts) 对三个既有 ID 的可选 `afterBlockId` 做非空/类型/长度检查；[document-commands.ts](../../packages/office-studio/src/features/document/commands/document-commands.ts) 复用原文档事务和辅助 host，不新增命令身份。新的[结构间隔服务](../../packages/office-studio/src/features/document/services/document-horizontal-line-insertion.ts) 把 divider 放在指定块的同一容器后，既有右段落可编辑时复用它，否则新增输入段落。它保留原表格、段落、字段及容器内容，不先拆最后一格；目标已经删除则拒绝。结构 gap 不吸收到左侧完整控件；落在完整块控件内部时仍由同一 reconcile 校验和拒绝内容锁。`DocumentWorkbench` 的右键调用复用捕获的 source/host/session，失效菜单不重新套用当前选区。

[documentParagraphBottomBorder](../../packages/office-studio/src/features/document/model/document-horizontal-line.ts) 从现有 `univerBodyParagraphSource` 和继承来源读取 `borderBottom`，显式 width 0 优先于继承。非空 public body 在导入时同样校验边线值，作者文字、未知 border 属性及公开重开来源保持。[正文/notes/story 布局](../../packages/office-studio/src/features/document/layout/document-block-layout.ts)和[格内测量](../../packages/office-studio/src/features/document/layout/document-block-measurement.ts)共用[最终源行映射](../../packages/office-studio/src/features/document/layout/document-paragraph-border.ts)，生成已有 `LayoutDivider`、保留物理页/栏/clip，并把 padding + width 纳入实际高度。边线横向范围采用当前段落缩进与所在列/单元格宽度，Canvas 与打印仍使用相同 dividers；[场景](../../packages/office-studio/src/features/document/rendering/document-scene.ts) 不再把作者 divider 强加到最小 1px，缩放保持真实线宽，未给作者边线增加编辑提示的 pixelSnap。

原无参数 horizontal-line、别名及 bellow 的旧文本插入路径保持。本地仍用独立 divider 表达插入的空边框段落，与上游单一文本流存在结构差异。该续批新增下边框绘制覆盖公开段落来源；后续 native 五边读写、四边/相邻段落 between 和 fixed compound 墨带接线见下两节，主题及全部 Word 样式仍待独立核实，不能将单边数据保留当作完整段落边框编辑器。没有新增 WASM、Worker DTO 或第二套布局引擎，也没有性能改善声明。

[horizontal-line 合同草稿](../../packages/office-studio/tests/document-horizontal-line.contract.test.js) 新增 6 条声明，覆盖原块保留、右段落复用、表格与嵌套容器、控件内外边界、6 挂载/坏参数/失效 owner、非空/继承/显式零下边框及作者细线宽度；[真实工作台草稿](../../packages/office-studio/tests/document-structured-workbench.browser.test.js) 新增 2 条，覆盖表格 Ant 菜单、单历史/undo/redo/保存重开、完整容器之后插入和陈旧菜单拒绝。均未运行；测试、类型、构建、Rust/WASM、dev、浏览器、Office 和基准继续后置。

该批只读静态检查：13 份 TS/JS 脚本及 231 处相对引用、1 份工作台 SFC 的脚本/模板及 168 处相对引用、1 份内嵌浏览器 JS 夹具、三份专题/交接中的 186 个本地链接均无失败；限定 `git diff --check` 通过。无类型求值、测试执行或代码产物输出；不以静态结果提升功能验收。

<a id="doc-02-native-paragraph-border-2026-12-03"></a>

### 2026-12-03 原生 DOCX 边框来源与写出续接

状态：**已接入，未验收**。本节接续上一批确认的 `docx.rs` 硬编码缺口。固定 `core/src/types/interfaces/i-document-data.ts` 明确公开 `borderTop/borderLeft/borderBottom/borderRight/borderBetween`，`IParagraphBorder` 含 width/padding/color/dashStyle 及原生 style；`engine-render/src/components/docs/page-borders.ts::getDocumentBorderBands` 给出 single/double/triple、三种 small-gap compound 的实际墨带。原生映射使用 OOXML `w:pBdr` 的对应五个子项，宽度为八分之一 pt，space 为整数 pt；未将默认尺寸推断成文件中的作者值。

- [Writer 专属适配](../../crates/office-writer/src/docx_paragraph_borders.rs) 在 [docx.rs](../../crates/office-writer/src/docx.rs) 完成原 source styles、heading 与结构 pPr 后，按当前作者来源覆盖同名边。divider 优先当前 `documentDividerBorder`，否则使用公开/继承来源及本地默认；颜色、宽度、padding、dot/dash 都进入原生属性，不再固定 AAB3BF/6/1。非空段落的五字段和原生 compound style 也使用这条路径，零宽或明确 null 写 `w:val="nil"` 以覆盖继承，输入不合法或超出 native 单位界限则拒绝。
- 未改变的 [Parser 原生投影](../../crates/office-parser/src/document_paragraph_borders.rs) 与当前公开值相同且完整 sourceFormat 存在时，Writer 保留原生边，避免丢失 themeColor/tint/shade、shadow/frame、未知属性及其他边。仅编辑宽度时维持原主题绑定；明确改色才移除旧主题色属性。新增/编辑宽度按 `round(px × 6)` 写 sz，padding 按 `round(px × 3/4)` 写 space；Word 的整数单位存在量化，例如本地默认 5px padding 写 4pt，重开读实际 16/3px，不能声称任意小数在原生单位中完全无损。
- [paragraph source 入口](../../crates/office-parser/src/document_paragraph_source.rs) 从每个实际编辑 host 的段落原 XML 读取五边、nil、dash、compound style，合成真实 styles/defaults/basedOn 继承并解析主题 tint/shade。保留 Strict/Transitional expanded names；重复边/非法属性不猜测，完整 pPr 来源继续保留并报告投影诊断。新 DTO 为 `details.officeParagraphBorders:{version:1,borders}`，属于来源投影，没有新增 Worker 控制协议。
- [normalizeDocument](../../packages/office-studio/src/parser/documentNormalizer.ts) 记录 `documentParagraphBorderSource` 作为原生来源；[共享 getter](../../packages/office-studio/src/features/document/model/document-horizontal-line.ts) 优先当前公开显式值和继承值，再读取该 native 基线。公开[段落写出](../../packages/office-studio/src/api/document-body-paragraph.ts) 输出同样五个作者字段，内部/公开保存后重开仍可读取；基线不覆盖当前显式清除。
- 下边框和空 divider 的 double/triple/thickThinSmallGap/thinThickSmallGap/thinThickThinSmallGap 由固定带宽表进入原布局，透明间隙计入真实高度，墨带仍使用同一 dividers、Canvas 和打印。原 native style 不在固定墨带表内时保留其数据/原生写出，绘制保持上游该函数的空带契约。本节当时只接其余三边及 between 的原生字段读写；后续 Canvas 与相邻合并见[五边布局续接](#doc-02-paragraph-border-groups-2026-12-03)，完整编辑器仍未验收。

[Writer 草稿](../../crates/office-writer/src/docx_paragraph_borders_tests.rs) 为 4 条：真实 ZIP 作者 divider、非空五边/compound、未编辑原生保原及 width-only 主题绑定、明确清除/非法参数。[Parser 草稿](../../crates/office-parser/src/document_paragraph_borders_tests.rs) 为 5 条：继承/独立边/nil、真实 Writer→Parser 空/非空、Strict/重复拒绝、真实来源连续两次写读、实际主题 tint 投影。现有 [JS 合同](../../packages/office-studio/tests/document-horizontal-line.contract.test.js) 增 1 条 native DTO→归一化→公开保存/重开→复合墨带及显式零优先草稿。共计 10 条新增声明，均未运行。

四个新 Rust 源/草稿已限定 rustfmt；六个受影响 Rust 文件仅通过只读语法读取，七份 TS/JS 与 88 处相对引用静态通过，限定 diff 通过。未执行 Cargo 检查、测试、类型检查、WASM/前端构建、浏览器、Office 或基准；待生成同版本 WASM 后实际验证全部 native host、源样式/主题、作者单位、Word 改写、真实页面和历史/权限组合。本节不改变 65 组未验收状态。

<a id="doc-02-paragraph-border-groups-2026-12-03"></a>

### 2026-12-03 四边、between 与相邻段落分组的真实布局

状态：**已接入，未验收**。本批不新增 Ribbon、上下文或公共命令根入口，常驻 / 扩展 / 溢出 / 上下文入口增量均为 0；继续沿用既有段落公开格式、编辑命令、单文档历史和保存路径。

固定依据均来自 `E:\rust_test\univer` 的 v1.6.0 commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`：

| 来源 | 本批采用的可观察契约 |
| --- | --- |
| `packages/engine-render/src/components/docs/layout/tools.ts::hasSameParagraphBorderSet / updateParagraphBorders` | 五边完整定义相等才合组；color.rgb / th、width、padding、dashStyle、style 参与判断；组首 top、组内 between、组尾 bottom，左右边随实际文本行；零高浮动锚点不新增墨线，保留页与目标页更新不重复组首/尾 |
| `packages/engine-render/src/components/docs/layout/block/paragraph/linebreaking.ts::_getParagraphBorderSpacing` | traditional 使用 top padding + 全 compound extent；匹配前段的 between 只留 padding；bottom/between 留 padding + 全 extent；modern 提升不足的段前/后间距，不修改作者模型 |
| `packages/engine-render/src/components/docs/document.ts::_drawParagraphBorders` | traditional 水平附加 2 CSS px 与左右半墨带外扩；正首行缩进不收窄 frame，hanging 计入；between 包括作者段后间距；原生 compound 依递增坐标画交替墨带/透明带 |
| `packages/engine-render/src/components/docs/page-borders.ts::getDocumentBorderBands` 与 `layout/__tests__/tools.spec.ts` 的相邻/零高/retained-page 用例 | double/triple/三种 small-gap 沿用固定带宽表；未列入的 native style 保留数据并输出空带；真实分页不自动增加内部 top/bottom |
| `packages/engine-render/src/components/docs/layout/style/color.ts::getColorStyleForCanvas`、`packages/core/src/shared/common.ts::getColorStyle` 与 `types/const/theme-color-map.ts::THEME_COLORS[OFFICE]` | bare RRGGBB 归一为 #RGB，auto 使用默认黑色，公开 color.th 按固定 Office 表解析；th 仍参与作者边框分组身份 |

本地链路与实际差异：

- [document-horizontal-line.ts](../../packages/office-studio/src/features/document/model/document-horizontal-line.ts) 统一解析当前公开值、继承值与 native baseline；显式 null / width 0 继续抑制对应边。完整五边比对增加 native themeColor/tint/shade 身份，避免已解析成相同 RGB 的不同原生主题值误合并。公开 th 使用固定 Office 色表，已有原生主题仍优先使用 Parser 按文件主题解析的 RGB；空 divider 的公开保存保留原 th。带有匹配 generated provenance 的 quote 左线仍由原容器绘制，避免重复；作者显式修改后按普通段落左边框绘制。未知 authorHint 不参与几何分组，数据仍原样保存。
- [document-paragraph-border.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-border.ts) 提供同一 sibling 范围的 border plan 与物理行 painter。正文、独立 cell、story、嵌套结构各自拥有范围；表格/图片/显式 page/column/section token 结束相邻组。实际自动跨页/跨栏保留原组首和组尾；多 band 环绕片段只生成一组物理左右边，零高行跳过。
- [document-paragraph-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-layout.ts)、[document-block-layout.ts](../../packages/office-studio/src/features/document/layout/document-block-layout.ts) 将首行 inset 与 bottom/between 墨带纳入 wrap / fragment / widow / keep / note-floor 所用的实际高度；[document-pagination-layout.ts](../../packages/office-studio/src/features/document/layout/document-pagination-layout.ts) 的 keep 链与 successor opening 使用同一 plan。布局和测量均不回写作者间距或文本。
- [document-block-measurement.ts](../../packages/office-studio/src/features/document/layout/document-block-measurement.ts) 让 table/story/嵌套块复用同一边框 plan；使用相对 frame offset 保持后续平移正确。`LayoutDivider.vertical / paragraphBorderSide` 表达真实竖向路径和语义边；`LayoutLine` 上的 frame/continuation 字段及 `DocumentBlockSourceContinuation.paragraphs.borderLeading / borderTop` 仅为派生数据，不进入公开模型或 WASM 控制协议。
- [document-table-measurement.ts](../../packages/office-studio/src/features/document/layout/document-table-measurement.ts) 保留作者边框进入单元格内边距的空间，墨线按真实 cell 裁剪，文字仍按内容区裁剪；插入分页 gap 只伸展跨越它的竖向路径，横向墨带保留原 stroke width。[document-table-layout.ts](../../packages/office-studio/src/features/document/layout/document-table-layout.ts) 将竖线按物理页条带截取；[document-table-reflow.ts](../../packages/office-studio/src/features/document/layout/document-table-reflow.ts) 在改变 wrap 宽度的续排里保留 cut 所在段落的剩余首部间隔，后续 sibling 不被提前标记 started。[column-balance coverage](../../packages/office-studio/src/features/document/layout/document-column-balance-coverage.ts) 比较语义边/方向/真实 stroke thickness，不把竖线长度误当作者线宽。
- [document-auxiliary-layout.ts](../../packages/office-studio/src/features/document/layout/document-auxiliary-layout.ts) 给 story 传入真实 traditional/modern 上下文，横向裁剪允许作者 border padding/clearance，纵向继续受实际 story bounds 约束。[document-body-paragraph.ts](../../packages/office-studio/src/api/document-body-paragraph.ts) 不再把带 top/left/right/between 的空段落降成仅 bottom 的 divider，保留其可编辑空文本行和所有边框；单独底线的既有 divider 行为保留。
- [document-scene.ts](../../packages/office-studio/src/features/document/rendering/document-scene.ts) 依据方向在相应轴绘制 solid/dot/dash，native compound 按原始细带宽缩放，auto 颜色解析为黑色。打印继续由 [document-print-scene.ts](../../packages/office-studio/src/features/document/printing/document-print-scene.ts) 的同一 `sceneFromDocument` 接收真实布局，未创建第二条边框 renderer。
- [native border writer](../../crates/office-writer/src/docx_paragraph_borders.rs) 另补两项窄边界：显式覆盖遇到多 pBdr 或同名边时返回稳定错误，未修改源仍原样保留；公开 th 写出与 Canvas 一致的固定 RGB，作者显式颜色不再继承无关 native theme binding。[Writer 草稿](../../crates/office-writer/src/docx_paragraph_borders_tests.rs) 新增 2 条声明，覆盖重复源的拒绝/原样保留和全部 12 个固定主题索引；这两项不替代已有 native 五边读写矩阵。

本地作者边框保留原始宽度和分数坐标，不套用 `_drawBorder` 的 traditional viewport 设备像素吸附；这是与 fixed 上游的显式绘制差异，独立 Word/PDF 视觉与两后端结果待验。当前接入五边数据的派生布局，不据此宣称新建完整边框设置 UI、支持 OOXML 全部艺术/波浪等线型或通过完整 Office 桌面版行为矩阵。

新增 [paragraph-border 契约草稿](../../packages/office-studio/tests/document-paragraph-borders.contract.test.js) **17 条**声明：完整五边/theme 分组、固定主题色/原始身份、缺 between、当前覆盖/显式抑制、正文/cell/story 范围、显式/自动分页、可编辑空段落、compound 与细线、首行/hanging、长段/长表格、gap 保厚度、cut 首部保留、modern、零高与环绕片段、打印路径及编辑/undo/redo/公开保存重开。原 [horizontal-line 草稿](../../packages/office-studio/tests/document-horizontal-line.contract.test.js) 的 bottom path 位置和 native 五边断言按固定 center/band 契约校正；[真实工作台草稿](../../packages/office-studio/tests/document-structured-workbench.browser.test.js) 新增 **2 条**，覆盖 Canvas 正文/cell/header、主题、真实输入、单历史/保存重开、长段物理页与实际 DOCX Writer→Parser 重开。以上草稿全部未运行；旧测试日志不能作为本批代码的验收凭据。

本批 18 个 TS/JS 文件 / 188 处相对引用、1 个嵌入式浏览器脚本 / 25 个模块引用、121 个文档链接及 8 个 fixed 源路径静态通过；确认 17 条新 JS 与 Writer 当前 6 条声明（本批新增 2 条），限定 diff 通过，两个受改 Writer 叶子/草稿已限定 rustfmt。不运行测试、类型检查、前端构建、Cargo/WASM、dev、浏览器、Office 或性能基准。真实 Windows IME、主题/RTL、Canvas2D/WebGPU、原生 style/theme 单位与 Word 独立保存/重开、全部边框场景和性能仍未验收；DOC-02 与全局 65 组状态不提升。

<a id="doc-02-paragraph-border-public-api-2026-12-03"></a>

### 固定入口核对与公共段落样式 API 续接

2026-12-03 对本批已经读取的固定源码和 v1.6.0 Pro 缓存做限定只读核对，没有重新清点全部工作台。`docs-ui/src/menu/schema.ts`、`menu/paragraph-menu.ts`、`views/paragraph-setting/Setting.tsx` 的真实入口包含 horizontal-line/bellow 与对齐、缩进、间距、换行设置，**没有段落四边设置对话框或专用四边菜单**。30 个已缓存 `docs-*` ES 包及 878 个 `.d.ts` 的限定比对只发现 `docs-table-ui.ribbon.border` 等表格边框入口，未发现段落边框专用 UI。这一结论限于所核实的固定源码与缓存，不能推导未查公开材料的所有 Pro UI。

因此上一交接中“完整四边设置 UI 尚需开发”应明确为 Office 式补充设想，不作为当前首轮固定入口对齐或进入统一验证的阻断；本批不另建无上游入口的 Office 四边弹窗。五边公开数据与 API、真实布局和原生文件行为仍属于首轮范围。

固定 `packages/docs/src/facade/f-document-paragraph.ts::setStyle(IParagraphStyle)` 实际执行 `packages/docs/src/commands/commands/update-document-paragraph-style.command.ts` 的 **`doc.command.update-paragraph-style`**。命令校验同一 unit/segment、唯一 paragraphId 和精确 start/end，复用 `RichTextEditingMutation`，段落与可选 textStyle 合成一个历史项；`core/src/docs/data-model/paragraph-style.ts::getDocumentParagraphStyleForUpdate` 保留完整字段并覆写当前作者 patch。`IParagraphProperties` 的五边字段来自 `core/src/types/interfaces/i-document-data.ts`，所以不存在专用四边 UI 不等于可以省略通用 API。

本地限定收尾：

- [document-paragraph-style.ts](../../packages/office-studio/src/api/document-paragraph-style.ts) 新增该真实公共命令、固定字段白名单、NumberUnit/枚举/五边/文字格式校验及 source/revision/history/user/参数守卫。使用现有公开流索引校验目标，调用既有 `executeDocumentCommand(format-paragraph)` 的真实权限/内容锁路径，在 `commitDocument` 的同一 detached candidate 应用段落和 textStyle 后原子发布。header/footer segment、真实 table cell 与独立文档历史继续使用原宿主路由。
- [facade.ts](../../packages/office-studio/src/api/facade.ts) 补 `FDocumentParagraph.setStyle`；原 `setParagraphStyle` 接受五边 patch。对象已删除或边界失效时返回 false；请求不合法或权限/锁拒绝时沿既有异常路径原子拒绝。[office-studio.ts](../../packages/office-studio/src/api/office-studio.ts) 注册真实 command ID，并在 BeforeCommandExecute 前捕获来源，监听器不能重定向或偷偷改写该请求。
- [document-settings.ts](../../packages/office-studio/src/features/document/services/document-settings.ts) 区分既有面板字段 `DOCUMENT_PARAGRAPH_STYLE_FIELDS` 与完整命令 patch 字段，避免 UI 状态索引扩展成不存在的边框本地模型。五边只覆写既有 `univerBodyParagraphSource.paragraph.paragraphStyle`，继续由同一 getter、布局与 Writer 消费；不加入第二份权威 `block.style` 边框。公开 false 分页值保持显式，source 未建模字段保留；未对本批外的 shading、frame、所有东亚/段落扩展字段宣称已经实现全部布局行为。
- 原生 line style 不在固定 `getDocumentBorderBands` 表内时仍保留/写出并输出空墨带；不因这条公共 API 的存在把复杂原生线型绘制提升为完成。[content-control overlay 引用](../../packages/office-studio/src/components/document/DocumentCanvasViewport.vue) 同步补实际已 expose 的 `openSelectedValue(): boolean` 类型。

新增 [public paragraph style 合同](../../packages/office-studio/tests/document-paragraph-public-style.contract.test.js) **8 条声明**，覆盖五边+文字单历史/事件、源模型唯一性、精确边界/陈旧目标、cell/header、无效输入原子拒绝、false 分页、ACL/内容锁、监听器重入及可编辑空段落；[工作台浏览器](../../packages/office-studio/tests/document-structured-workbench.browser.test.js) 再增 **1 条**公共 setStyle→Canvas 组变化→undo/redo→公开保存→真实 DOCX Writer/Parser 重开闭环。本地 API 新增 1 个固定公共命令 ID，顶部/上下文 UI 根入口增量仍为 0。

统一验证已由主任务在四 WASM 匹配生成后显式开启，日志统一放入 `test-results/final-batch-2026-12-03/`，覆盖并取代本批最初的“仅静态”执行状态。当前已取得的结果以该目录真实日志为准；尚未完成的完整 Word 独立矩阵、IME、双后端与性能不据此前合同或自写自读结果提升。

<a id="doc-02-paragraph-border-validation-2026-12-03"></a>

### 本批统一验证的实际结果

| 实际执行范围 | 结果与证据 |
| --- | --- |
| 最终 public style 8、paragraph border 17、horizontal line 16 条合同 | **3 文件 / 41 项通过，exit 0**；[docs-contract-last.log](../../test-results/final-batch-2026-12-03/docs-contract-last.log)。使用工作区根 Vite 配置和 `server.watch: null`，未提高原 30s hook 预算 |
| 设置、设置状态、Facade、quote 分页、table 改宽续排、table layout 的既有合同 | 首轮 6 文件 / 90 项通过；加上述修复后 41 项，9 文件共 **131 个不同用例**得到通过结果。[首轮记录](../../test-results/final-batch-2026-12-03/docs-contract-first.log)包含当时另外 3 个草稿失败，均由最终 41 项复跑覆盖；不把两个集合重复加总 |
| 真实 Ant table-below gap、content-gap 陈旧菜单、body/cell/header 五边 Canvas、长段物理分页和公共 setStyle | **5 项通过，exit 0**；[docs-border-browser-final.log](../../test-results/final-batch-2026-12-03/docs-border-browser-final.log)。浏览器实际执行输入、主题切换、undo/redo、保存重开和真实 DOCX Writer→Parser；日志中的其余 59 项为名称筛选未运行，不计已覆盖 |
| 尾注结构宽度与正文不等宽栏 | **1 项通过，exit 0**；[docs-endnote-width-targeted.log](../../test-results/final-batch-2026-12-03/docs-endnote-width-targeted.log)。同时断言目的节尾注全内容宽 500 / 原生 7500 twips、正文 quote 窄栏 120 / 原生 1800 twips，以及真实正文列仍为 1800。仅修草稿，未改尾注生产语义、Word 独立作者落页或旧矩阵期望 |

初次执行纠正了草稿自身的四类问题：quote 插入 divider 后允许已生成的 keepNext 链正确终止，用真实 `clearDocumentQuotePagination` 分别还原前后作者值再比较；克隆 cell 段落分配独立 run ID，不放宽生产身份检查；锁定控件使用真实 `lock: 'contentLocked'`；保存重开比较真实公开 body/tableSource 内容，而不是运行修订号、undefined 或回读来源元数据。Writer 草稿使用允许 XML 声明的已有 parser，并按实际 `Element.children()/attribute()` 读取 namespace 语义，不假设 XML 属性顺序。

在一次合同重跑中，2 个 Vite beforeAll 超时后出现 SSR transport disconnected，该轮 **98 通过 / 33 未执行**，不是通过记录；[docs-contract-final.log](../../test-results/final-batch-2026-12-03/docs-contract-final.log)保留真实失败。随后按根配置/关闭 watcher 的明确修复获得上述最终 41/41。没有靠放宽断言、延长 hook 预算或旧日志替代失败。

以上仅证明所列合同和浏览器场景。DOC-02 全组仍未验收：真实 Windows IME、所有 DPR/RTL、Canvas2D/WebGPU 同场景比较、独立 Word 编辑保存重开、复杂/艺术边框样式及可复现性能/内存基准继续保留；真实 DOCX 自写自读不替代独立 Word 验收。

---

<a id="doc-02-paragraph-spacing-indent"></a>

<a id="doc-02-paragraph-spacing-indent--doc-02-段落缩进行距与段前后间距"></a>

## DOC-02 段落缩进、行距与段前后间距

记录日期：2026-11-27。状态：**已落盘、未验收**。关联 DOC-02 格式、DOC-05 列表缩进和 DOC-03 页眉页脚宿主。本批只实现、编写契约草稿及静态核对；未运行测试、类型检查、构建、浏览器/dev、Rust/WASM 或性能基准。

<a id="doc-02-paragraph-spacing-indent--固定来源与入口清点"></a>

### 固定来源与入口清点

参考仓库 `E:\rust_test\univer`，Univer v1.6.0 固定提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。本批没有新增线上演示或 Office 文件证据。

| 固定来源 | 已读契约 |
| --- | --- |
| [menu/schema.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/menu/schema.ts) | START → LAYOUT 只有对齐、三种列表、页眉页脚五根；本地直接缩进、行距和段距不是固定顶部同形入口。段落设置挂 MAIN_AREA → LAYOUT order 0、PARAGRAPH → LAYOUT order 0、EMPTY_PARAGRAPH → LAYOUT order 0；后者组 order 1。 |
| [menu/context-menu.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/menu/context-menu.ts)、[段落设置 operation](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/commands/operations/doc-paragraph-setting-panel.operation.ts) | `sidebar.operation.doc-paragraph-setting-panel` 打开面板；Docs 上下文可见，Edit 权限决定禁用。 |
| [menu/menu.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/menu/menu.ts) | `AlignMenuItemFactory.value$` 与四个对齐按钮 `activated$` 共用 `getParagraphStyleAtCursor`：取 active range 或首个 range，按 startOffset、segmentId 找段，未求全选区共同值。 |
| [menu/paragraph-menu.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/menu/paragraph-menu.ts)、[ParagraphMenu.tsx](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/views/ParagraphMenu.tsx) | `doc.menu.paragraph-t.align` 下的 indent 组 order 1；增加/减少顺序 0/1，ID 为 `doc.menu.paragraph-t.indent.increase/decrease`。执行转发段落设置命令，将当前段 indentFirstLine 加减 20，最小 0。 |
| [paragraph-setting/Setting.tsx](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/views/paragraph-setting/Setting.tsx)、[hook/utils.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/views/paragraph-setting/hook/utils.ts) | 面板按 segmentId 取正文或 header/footer，再取范围中的段落；对齐、缩进、段距、行距字段均读 paragraph[0]。行距 metrics 也取首段。 |
| [paragraph-setting/line-spacing.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/views/paragraph-setting/line-spacing.ts)、[ParagraphWordWrapSetting.tsx](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/views/paragraph-setting/ParagraphWordWrapSetting.tsx) | auto 倍率 1–5；atLeast/exact 数值 1–100；换规则优先实际 glyph/line metrics。wordWrap 为独立字段。 |
| [doc-paragraph-setting.command.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/commands/commands/doc-paragraph-setting.command.ts) | `doc-paragraph-setting.command` 支持 segmentId，保留 paragraph 后 patch，进入 RichTextEditingMutation；historyAction 为 FormatParagraph。snapToGrid 在参数中，本批读取的两边面板都没有对应可见控件。 |
| [core const.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/core/src/types/const/const.ts) | 默认 lineSpacing 1.5、spaceAbove 0、spaceBelow 12。 |

以下是 [document-ribbon.ts](../../packages/office-studio/src/components/document/document-ribbon.ts) 中本批四个根的清点，归本地 Home → `doc-layout-extensions`（段落工具，group order 4）。classic 顺序由 [ribbon-schema.ts](../../packages/office-studio/src/platform/ribbon/ribbon-schema.ts) 的稳定 order 排序决定；四项默认 order 0，更多样式 order 10。

| 标签 / ID | grid | classic 顺序 | 命令与参数 | 状态 |
| --- | --- | --- | --- | --- |
| 减少缩进 / doc-indent-less | r1c1 | 1 | `doc.command.change-paragraph-indent`，direction -1 | 编辑上下文及实际变化段落 capability 决定禁用 |
| 增加缩进 / doc-indent-more | r2c1 | 2 | 同命令，direction 1 | 同上 |
| 行距 / doc-line-height | r1c2 | 3 | `doc.command.format-paragraph`，spacingRule auto、lineHeight | 六个倍率：1、1.15、1.5、2、2.5、3；exact/atLeast 显示规则与数值 |
| 段落间距 / doc-paragraph-spacing | r2c2 | 4 | 同命令，spaceBefore 或 spaceAfter | 段前/段后两个子菜单；各七项 0、6、8、12、18、24、36，显示当前值选中态 |

分类计数：本批 **0 个固定常驻顶部根、4 个本地扩展顶部根**，加上上批更多样式，该组共 5 根；行距 6 个选项，段距 2 个子菜单/14 个叶，不能把选项当根。没有新增独立溢出功能；宽度不足时仍由共享 Ribbon 对同一根做溢出。固定相关上下文为段落设置 1 个唯一根/3 个挂载，以及对齐缩进子菜单 1 根，其中本批相关缩进叶 2 个。没有把固定上下文缩进叶算作顶部常驻根。

固定基础段落面板有 10 个逻辑字段、13 个业务交互控件。本地 [DocumentParagraphSettingsPanel.vue](../../packages/office-studio/src/components/document/DocumentParagraphSettingsPanel.vue) 有 14 个逻辑字段、17 个业务交互控件：四个对齐按钮、四个缩进数字、两个段距数字、行距规则 Select、行距数字、wordWrap 和四个分页 Checkbox。关闭按钮另计。四个分页字段为 [DOC-16 已有扩展](DOC-13-14-16-17-office-layout.md#doc-16-quote-pagination)，不是新增的四个固定根。

<a id="doc-02-paragraph-spacing-indent--模块命令及本批修正"></a>

### 模块、命令及本批修正

按 [完整工作台架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture)，能力归 `features/document` 的模型、命令与服务。Vue 只读当前状态和发命令；计算仍是现有同步 TypeScript 小型交互，没有新 Worker/WASM 控制 DTO、缓冲区或内存协议。后续重计算迁移继续遵守 [WASM 平台与内存契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)。

[document-commands.ts](../../packages/office-studio/src/features/document/commands/document-commands.ts) 本批新增内部复用 `prepareDocumentParagraphIndent`。按钮 capability 和真实执行都先计算实际变化段落，再检查其编辑权限和整段内容锁；所有检查完成后才移除导入编号缓存和修改缩进。检查复用 [document-text-formatting.ts](../../packages/office-studio/src/features/document/services/document-text-formatting.ts)，没有复制锁规则或引入新命令协议。

正文普通段缩进继续修改 indentFirstLine，步长 20、范围 0–100；带编号段继续修改自己的列表深度，并保留相对编号定义的有符号偏移。已到边界、不发生变化的锁定段不阻止其他段变化。跨段任何实际变化目标被锁时，前段样式、编号深度、导入 marker 缓存、runs 和选区都保持原值。范围继续采用现有半开段落语义，末点为后一段 offset 0 时不修改后一段。

行距和段距沿用真实 `doc.command.format-paragraph`。已有实现先检查每个整段内容锁，准备全部 style/metadata，并通过 [document-settings.ts](../../packages/office-studio/src/features/document/services/document-settings.ts) 应用 patch，随后统一提交；本批没有重造服务或改动该算法。规则切换复用 [document-paragraph-settings-state.ts](../../packages/office-studio/src/components/document/document-paragraph-settings-state.ts)，具体行高仍由现有 Canvas 布局消费。

<a id="doc-02-paragraph-spacing-indent--首段状态宿主与界面"></a>

### 首段状态、宿主与界面

固定顶部对齐读选区起始段；固定段落设置面板读 paragraph[0]。原本地面板基准取 selection.focus，跨段前向选择会显示末段；legacy header/footer 时还会读取休眠正文范围，并因 legacyStoryActive 禁用面板。[DocumentWorkbench.vue](../../packages/office-studio/src/components/DocumentWorkbench.vue) 已统一 `paragraphContext`，从当前编辑 host 的首个选中段读取段落样式、行距和字号；表格选区读取首个实际文字目标。打开 legacy 段落设置时通过已有 `activateStoryBlockEditing` 迁移至 block host。面板和顶部对齐共用该起点，命令仍通过原执行路径；[document-toolbar.browser.test.js](../../packages/office-studio/tests/document-toolbar.browser.test.js) 与 [document-story-input.browser.test.js](../../packages/office-studio/tests/document-story-input.browser.test.js) 已补对应草稿，全部未运行。

命令早已支持既有 host。`documentModelForBlockHost` 将 legacy story locks 投影为当前内容区的 content control；本批缩进预备因此复用相同整段锁判断。链接到前节、权限和输入法限制仍由已有宿主/输入路径负责，没有另建 legacy 执行协议。

面板 Form/FormItem、Button、InputNumber、Select、Checkbox、Tooltip/反馈全部来自 `antdv-next`；本批没有新增或改写 UI 控件。共享 ConfigProvider 和主题 token 路径保留，明暗主题、禁用状态、焦点恢复和真实 IME 尚未运行验收。

<a id="doc-02-paragraph-spacing-indent--数据历史与保存差异"></a>

### 数据、历史与保存差异

[document-editor-commands.ts](../../packages/office-studio/src/api/document-editor-commands.ts) 已注册缩进和段落格式命令；工作台与 [FDocument.formatParagraph](../../packages/office-studio/src/api/facade.ts) 都进入这一路径。公共 API 的 paragraphId/segmentId 转成现有 host/range；[OfficeStudio](../../packages/office-studio/src/api/office-studio.ts) 使用候选文档和按文档隔离的历史。FDocument.undo/redo 复用同一历史，save 输出公开快照并记录 savepoint；本批只追踪源码，不能视为生产历史、保存/重开或 Office 文件验收。

本批记录以下真实实现差异与未核实项：

- 固定上下文缩进取当前段数值并以一个 patch 应用；本地多段从各段自己的数值加减。固定 handler 只截断到最小 0，本地同时遵守设置面板的 100 上限。
- 固定默认段后间距为 12，本地段落设置默认状态为 8；倍率 1.5、段前 0 一致。保留既有本地默认，本批没有擅自修改所有新文档样式。
- 规则转换均优先真实 metrics；无 metrics 时固定源码使用 DEFAULT_STYLES/default spacing，本地使用当前字号 ×4/3，并截断到输入范围，精度也有差异。
- [document-body-style.ts](../../packages/office-studio/src/api/document-body-style.ts) 将公开非 auto lineSpacing 导入时乘 4/3、写出时乘 3/4；本地领域/UI 为 px。固定设置 hooks 直接读写 scalar。该公开 DTO/排版单位差异尚未用浏览器或独立 Office 样本核实，本批不声称完全一致。
- snapToGrid 参数的可见入口、完整继承、signed 导入缩进和低于 1 的导入 auto 倍率，需按来源另行验收；不能仅凭导入值绕过固定面板的现有范围。

<a id="doc-02-paragraph-spacing-indent--草稿静态核对与未验收"></a>

### 草稿、静态核对与未验收

[document-paragraph-indent.contract.test.js](../../packages/office-studio/tests/document-paragraph-indent.contract.test.js) 原有 7 个 test 声明，本批新增 5 个，共 12 个，全部未运行。新增覆盖锁外 caret/部分选区、后段锁的原子拒绝及前段导入编号缓存、缩进边界的锁段不变化、正反向半开范围、真实 story host 的锁/正文与其他段隔离。草稿直接调用生产实现，没有 Mock。

本批限定 diff 检查通过；核对 12 个 test 声明、16 个本地链接和 12 个固定源路径，链接/源文件均存在，新增文档无尾随空白。尚需统一运行契约、跨模块历史/save/reopen、classic/grid 浏览器、主题/焦点/Windows IME、真实 Office 读写样本，以及普通/大样本性能和内存指标。未完成实测继续保留**未验收**，本记录不缩减 Docs 或 Pro 的完整交付范围。

---

<a id="doc-02-vertical-align"></a>

<a id="doc-02-vertical-align--doc-02-vertical-alignment-evidence"></a>

## DOC-02 Vertical Alignment Evidence

Status: **Not accepted**. This evidence covers superscript and subscript only. It does not establish complete DOC-02 parity.

<a id="doc-02-vertical-align--reference"></a>

### Reference

- Fixed Univer commit: `eaf4cfa04fabdbcfc922c692f3450459f8a29546`.
- `packages/docs-ui/src/menu/schema.ts` registers `SetInlineFormatSubscriptCommand` and `SetInlineFormatSuperscriptCommand` in the Docs START/FORMAT group.

<a id="doc-02-vertical-align--local-behavior"></a>

### Local behavior

- Inline runs use `verticalAlign: 'subscript' | 'superscript'`. Normal baseline is stored without a vertical-alignment value. A `baseline` patch clears the direct field and legacy metadata field, then adjacent equivalent runs compact together.
- Ribbon commands use `doc.command.format-text`. Selected text is persisted through document history. At a collapsed caret the format remains pending until text is inserted.
- HTML snapshots use `<sub>` and `<sup>`, and browser DOM import restores their run formatting.
- Canvas layout measures superscript and subscript glyphs at 65 percent size. Canvas rendering offsets their baselines while preserving the line height.
- DOCX writes native `w:vertAlign` values. The first-class run field takes precedence over the legacy `metadata.verticalAlign` value.

<a id="doc-02-vertical-align--verification"></a>

### Verification

- Vertical-alignment, document-command, toolbar-state, Canvas, and Facade contract tests passed, 39/39.
- `document-toolbar.browser.test.js` passed, 9/9. It covers selected-range formatting, toggling back to baseline, undo/redo, collapsed-caret pending formatting, and browser DOM HTML roundtrip.
- `pnpm.cmd exec vue-tsc -b` passed.
- `pnpm.cmd build` passed.
- `cargo fmt --check --manifest-path crates/office-writer/Cargo.toml` passed.
- `cargo test --manifest-path crates/office-writer/Cargo.toml` passed, 39/39.

<a id="doc-02-vertical-align--unverified"></a>

### Unverified

- Production Writer WASM build and writer-to-parser browser roundtrip are unverified. `pnpm.cmd build:writer` could not start because `wasm-pack` is not installed in this environment.
- Reopening the generated DOCX in a desktop Office application has not been tested.
- Full DOC-02 parity remains unaccepted. Font families, sizes, colors, highlighting, paragraph formatting, mixed ranges, and their Office import/export behavior require their own evidence.

---

<a id="doc-named-paragraph-styles"></a>

<a id="doc-named-paragraph-styles--docs-命名段落样式"></a>

## Docs 命名段落样式

功能：DOC-02，关联 DOC-04 / DOC-05 / DOC-22。更新日期：2026-11-27。
固定基线：`dream-num/univer@eaf4cfa04fabdbcfc922c692f3450459f8a29546`，本地 `E:\rust_test\univer`。
状态：未验收；本轮实现与测试草稿已落盘，运行验证统一后置。

<a id="doc-named-paragraph-styles--固定源码与入口"></a>

### 固定源码与入口

| 来源 | 可复查契约 |
| --- | --- |
| `packages/ui/src/views/font-size/interface.ts` 的 `HEADING_LIST` | 依次为 Normal、Title、Subtitle、Heading 1–5，共八项 |
| `packages/docs-ui/src/menu/schema.ts` 的 `SetParagraphNamedStyleCommand.id` | START 字体组，order 5.5；grid row 1 / column 1 / columnSpan 2 / width 80 / minWidth 72 |
| `packages/docs-ui/src/menu/menu.ts` 的 `HeadingSelectorMenuItemFactory`、`getParagraphStyleAtCursor` | 选择器执行命名样式命令；当前值取 active range 的 startOffset 所在段落，缺少命名样式时取 Normal；显隐按文档类型、禁用按可用范围 |
| `packages/docs-ui/src/commands/commands/set-heading.command.ts` 的 `SetParagraphNamedStyleCommand` | 命名样式与 outlineLevel 分开存储，重设段落间距/行距；段落样式 patch 不清除 bullet，编辑进入 RichTextEditingMutation；通过 segmentId 作用于 header/footer |
| `packages/docs-ui/src/commands/commands/list.command.ts` 的 `ListOperationCommand` / `ChangeListTypeCommand`；`packages/core/src/docs/data-model/text-x/build-utils/paragraph.ts` 的 bullet switch/set | 设置、切换及取消列表保留 paragraph / paragraphStyle，沿用独立的 bullet.nestingLevel；标题与命名样式不会被列表操作清除 |
| `packages/core/src/types/const/const.ts` 的 `NAMED_STYLE_MAP`、`NAMED_STYLE_SPACE_MAP` | Title 26 pt 加粗、Subtitle 15 pt 灰色、Heading 1–5 为 20/18/16/14/12 pt 加粗；正文使用全局默认样式 |

本地 `doc-block-style` 是一个常驻根入口，八个选择项均执行 `doc.command.set-paragraph-named-style`，参数为 `namedStyle`。classic 保持 120px 选择器，grid 使用以上布局元数据。标题 6 与引用保留在更多段落样式扩展入口。本轮调整既有入口的状态和行为，不新增根入口；完整分类仍见[顶部清单](TOP-RIBBON-PARITY-CHECKLIST-2026-11-21.md)。

<a id="doc-named-paragraph-styles--本轮实际实现"></a>

### 本轮实际实现

- `document-model.ts` 在 `metadata.namedStyleType` 保存稳定样式键，保留段落 ID、文本、运行 ID、缩进、对齐以及无关字符属性。Normal / Title / Subtitle 保持普通段落，Heading 1–5 更新标题级别。
- 应用命名样式时，编号和项目符号保留 listId、preset、自定义 numbering definition，并将列表深度保存在独立的 `metadata.numberingLevel`，避免标题级别覆盖列表层级。旧式列表缺少列表资源时补默认 preset 身份。清单保留 `checklist` 类型、列表层级、listId 和 checked 状态。
- 设置列表、切换预设及取消列表同样保留 `metadata.namedStyleType` 和字符/段落格式。标题首次启用列表从深度 0 开始，即使共享相邻标题列表实例；已有编号标题切换预设沿用独立的 `metadata.numberingLevel`，标题 `level` 保留。取消仅移除列表属性，恢复原有标题类型/级别；普通列表继续以 `level` 表示列表深度，清单沿用现有类型并在取消时恢复命名标题。复用 `blockHasNumbering`、`blockNumberingLevelIndex`、`blockListLevel` 和已有编号复制/清理逻辑，不新增模型或协议。
- `document-commands.ts` 先收集全部可设置样式的目标段落，对每个整段检查编辑权限与内容锁，全部通过后再修改，避免最后一段拒绝时已改动前面的段落。沿用半开文本范围与真实表格结构选区。
- 导出 `documentNamedParagraphStyleState(model, selection, permissionContext?)`，返回 `{ available, reason? }`；菜单状态和命令复用同一个目标收集及整段权限/锁判断。Ribbon context 的对接字段为 `namedStyleDisabled` / `namedStyleDisabledReason`，工作台接线与共享工具区一并完成。
- `document-toolbar-state.ts` 新增 `namedStyle`，按排序后范围的起始段落显示样式；`blockStyle` 的混合态、字符混合态及清单状态保持独立。
- `document-story-formatting.ts` 在现有选区格式结果中返回 `namedStyle`，复用归一化选区和 `storyBuffer.literalOffsets`，读取起始段落的 `metadata.namedStyleType`，缺省取 Normal；`documentStoryToolbarState` 将该值传给 Ribbon。六种 header/footer story 使用同一读取路径，PAGE 缓存仍在输入桥中占一个对象位置。
- `DocumentWorkbench.vue` 对 legacy story 复用 `documentBlockHostSelectionFromLegacyRange`、`documentModelForBlockHost` 和 `documentNamedParagraphStyleState` 判断整段权限/锁；选择器不再因 legacy story 永久禁用，仍受当前可编辑状态、IME composing 和前节链接约束。执行沿用 `execute()` 已有的 `activateStoryBlockEditing()` 与同一命名样式命令。新 story block host 原本已支持该命令；首次 legacy 块编辑沿用现有迁移和兼容投影，不新增模型、命令 ID 或跨边界协议。
- `document-ribbon.ts` 读取 `namedStyle`，将 heading1–5 映射到既有 H1–H5 选项值；有序/无序列表按真实 listPreset 显示激活态，编号标题继续显示编号按钮状态。

样式选择器继续使用共享 `RibbonItem.vue` 中的 `antdv-next Select / Tooltip`，不新增原生表单或 Canvas 输入桥。主题、焦点恢复、输入法与两种渲染后端的实际交互仍待统一验证。

<a id="doc-named-paragraph-styles--已有导入与写出边界"></a>

### 已有导入与写出边界

旧记录中的“Ribbon 未接命名样式”和“Title / Subtitle 无导入或写出”已过时：

- `packages/office-studio/src/parser/documentNormalizer.ts` 已按 styleId 识别 Title / Subtitle，存入 `metadata.namedStyleType`；普通标题级别仍由 headingLevel 映射。
- `crates/office-writer/src/docx.rs` 的 `paragraph` 已写出 Title / Subtitle 的 `w:pStyle`，并按 heading block 写出 Heading1–6；列表编号属性独立写出。
- `crates/office-parser/src/parser.rs` 已有 `writer_title_subtitle_and_east_asian_font_reopen_as_independent_properties` 草稿，检查写出重读后的 styleId 与中西文字体槽。本轮未执行该测试。

这些已有适配不代表任意自定义命名样式、继承链或清单标题均能保真往返。

<a id="doc-named-paragraph-styles--草稿验证与剩余项"></a>

### 草稿、验证与剩余项

本轮脚本声明数为：`document-named-paragraph-style.contract.test.js` 16 条、`document-toolbar-state.contract.test.js` 15 条、`document-toolbar.browser.test.js` 14 条。新增内容覆盖八种样式、列表身份和层级、清单状态、整段锁/权限原子性、半开范围、表格选区、反向混合选区、撤销重做、JSON 重载及 Canvas 清单切换。legacy story 新增三个合同草稿，覆盖六种 story 的反向选区/PAGE 对象偏移和第二段 caret 回读、八种样式的既有 host 命令复用及字段/正文/其他 story/末段保留，以及整段内容锁、段落权限和真实分节链接的原子拒绝。列表反向操作另新增三个合同草稿，覆盖八种命名样式在三种列表按钮下的启用/取消、共享相邻标题列表而新段从深度 0 开始、半开末段保留、十二种预设的独立深度、导入/无命名键标题取消，以及 story host 命名标题/字段缓存/正文/其他 story 保留。

`document-toolbar.browser.test.js` 夹具沿用已有的外部 history 数组；它只为组件交互编写草稿，不作为生产统一历史、持久保存或 Office 互操作已通过的证据。所有测试、类型检查、构建、Rust/WASM、浏览器和性能基准本轮均未运行，未启动 dev。

`document-story-input.browser.test.js` 补充三个命名样式计划用例：classic/grid 各一个真实 Studio 场景，覆盖选区值回读、命令迁移、正文/字段保留、生产历史撤销重做、`FDocument.save()` 后新 Studio 重开；另一个 synthetic composition 场景检查选择器禁用且不增加历史。草稿均未运行，真实 Windows IME、列表按钮与命名样式交互、生产保存闭环和 Office 独立重开仍未验收；合同中的 JSON 重载不作为保存或 Office 独立重开的验收证据。

本轮已阅读限定实现与测试 diff、复核真实 Table 构造函数和 Select/选项文案；legacy 补充复核真实分节构造、story 块迁移、字段投影和既有工作台执行路径。上述七个实现/测试文件及本记录已有 `git diff --check` 退出码 0；legacy 补充的 story formatting、toolbar state、named-style 合同和本记录四个文件的限定 `git diff --check` 及本地文档链接检查均通过。测试声明数仅作草稿统计。

列表反向操作补充阅读固定版 bullet switch/set、既有 numbering/list 模型与 scoped host 调用；命令、合同草稿及本记录三个文件的限定 `git diff --check` 与本地文档链接检查通过。运行验证仍统一后置。

历史旧文档记录过命名样式合同 3/3、Studio 类型检查及限定 diff 检查通过。测试脚本及实现已变化，该记录仅保留历史来源，不作为本轮结果。

剩余项：

- 当前运行模型未区分继承样式与显式字符格式，应用命名样式仍会写入字号/加粗，并按样式设置颜色；Normal 使用本地固定正文默认值。默认样式继承与真实字号/间距单位效果继续核实。
- 清单标题保留清单类型，其大纲/目录语义及原生 DOCX 写出尚未闭环；自定义编号标题的完整控件状态继续核实。
- 列表与命名样式的双向命令修正已落盘；编号/标题混合选区、完整增强列表模式、真实工具栏交互、生产历史和 Office 编号往返仍需运行验收。
- 上游 header/footer segment 对应的本地 story 命名样式状态与 legacy 接线已落盘；真实工作台的选区迁移、IME/焦点恢复、撤销重做、保存重开和 Office 文件往返仍未验收。
- 自定义 OOXML 样式、源样式继承、独立 Office 重开、生产历史与保存闭环、明暗主题、Windows IME、Canvas2D/WebGPU 和大样本性能保持未验收。
