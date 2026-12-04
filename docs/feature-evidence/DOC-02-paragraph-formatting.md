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

<a id="doc-02-onlyoffice-font-step-and-case-2026-12-04"></a>

### 2026-12-04 ONLYOFFICE 字号增减新增与大小写纠错（未验收）

本批接续前线程已落盘的五种大小写命令和测试，不重新扫描 Univer。按 ONLYOFFICE Home 左到右核查，确认本地原先缺少增大/减小字号入口及对应实际命令，现补入；大小写属于已有功能纠错。本文旧运行记录均不代表本批通过。

#### 固定来源和入口清点

- `web-apps` commit `f79972a400c3a696490094961772d1f86fac1b82`：[Toolbar view:340](https://github.com/ONLYOFFICE/web-apps/blob/f79972a400c3a696490094961772d1f86fac1b82/apps/documenteditor/main/app/view/Toolbar.js#L340) 的 `btnIncFontSize` / `btnDecFontSize`、533 的 `btnChangeCase`，2178/2179/2188 注入对应 Home slot；[Toolbar controller:1317](https://github.com/ONLYOFFICE/web-apps/blob/f79972a400c3a696490094961772d1f86fac1b82/apps/documenteditor/main/app/controller/Toolbar.js#L1317) 调用 `FontSizeIn` / `FontSizeOut`，1527 调用 `asc_ChangeTextCase`。上游按 paragraph/header/richEdit/plainEdit/previewReview/viewForm/lostConnect/disableOnStart/docLock/viewMode 多原因禁用。
- 实际 SDK 定点读取 `E:\rust_test\onlyoffice-web-comp\public\packages\onlyoffice\9.4.0-develop\sdkjs\word\sdk-all.js` 与 `sdk-all-min.js`。资源文件头为 **9.4.0 build 129**，所属固定封装提交 `99dbe255893b82fba46b82b337c571eb7d41f668`；不将其与 web-apps 10.0 私有枚举宣称兼容。SHA-256 分别为 `4194573B1A9F673E4C543A3B61D2CD6A908022F19212251557FDC8FF0DB82FAC`、`2E2F661276DDC6ECA01CE2F5302BF1DED3C7F60BC5DF10BE961DAAD9392BBE91`。
- SDK `FontSizeIn/FontSizeOut → NUc/OUc → KB → di/gi → Hp`：8–72 使用 `8,9,10,11,12,14,16,18,20,22,24,26,28,36,48,72`；小字号采用整数步进，72 以上按 10 进位，增大上限 300，减小下限 1，72–80 减小回 72。它不同于字体选择器的中文/西文字号菜单。KB 对词内 caret 扩展至词边界后恢复 caret，边界处使用输入格式。
- SDK `f[Asc.kb.g8a/e7a]` 绑定 `rie/qie`，常量为 221/219，Ctrl=true、Shift=false；Mac 增加 Meta 版本，即 `Ctrl/Meta+]` / `Ctrl/Meta+[`。本地遵循该来源，不把已有无 Shift 的 Comma/Period 上下标混为字号命令。

| 根入口/子项 | 分类与计数 | 本地位置 | 命令/状态 |
| --- | --- | --- | --- |
| 增大字号、减小字号 | 常驻 2 根；扩展/独立溢出/上下文 0 | Home / 字体与样式；classic order 8.1/8.2；grid r1c9/r1c10 | `doc.command.change-font-size`，direction 1/-1；活动输入、IME、当前正文/辅助 host ACL 与扩词锁共同判断 |
| 更改大小写 | 常驻 1 根、菜单 5 叶；本批新增根 0 | 同组 classic order 9.5；grid r2c9 | `doc.command.change-text-case`，sentence/lower/upper/capitalize/toggle；沿用正文/辅助 host 字符格式状态 |
| 文档字体资源 | 已有扩展根，数量不变 | 为腾出新增位置从 grid r1c10 移至 r1c11、跨两行；classic order 10 | 原资源命令不变 |

以上为本次小范围入口计数，不是完整 Home 或产品完成证明；全局清单由主线合并。全部按钮继续通过共享 Ribbon 的 `antdv-next Button/Tooltip`、ConfigProvider 与主题 token 渲染。

#### 本地生产链路

[document-font-size.ts](../../packages/office-studio/src/features/document/model/document-font-size.ts) 将已观察到的字号数值规则表达为独立类型化函数，保留分段大小写之外的原 run 属性。`documentFontSizeSelection` 仅在词内 caret 扩词，使用 `Intl.Segmenter` 的词边界；不同语言的 SDK 词边界尚未逐样本核对。没有复制/打包 SDK、字体或第二套编辑器；规则实现不依赖 SDK 私有名称，未新增包依赖。来源、版本及 SDK 权利边界沿用[源码复用文档](../ONLYOFFICE_REFERENCE_AND_PERFORMANCE.md#2-仓库版本与实际职责)：web-apps 为 AGPLv3，web-comp 根许可证不能替代随包 SDK 的具体许可。本批按观察到的规则在既有模型独立实现，未把压缩 SDK 源码搬入生产目录。

[document-commands.ts](../../packages/office-studio/src/features/document/commands/document-commands.ts) 增加方向命令，通过现有 `formatText` / `formatDocumentRunRange` 逐 run 计算，支持反向、多段、混合字号和表格结构选区的空单元格。扩词前验证原 UTF-16 范围，扩词后重新核对 ACL/内容控件锁；未改变长度、选区、段落/字段/书签/批注地址。空 note/formula/image 实体保持身份。命令仅修改现有格式模型，历史、保存和 Office writer 沿原路径。

[document-input-commands.ts](../../packages/office-studio/src/api/document-input-commands.ts) 的 `prepareCollapsedDocumentInputFormat` 接受可选 pending marks：词内 caret 返回至内容命令；词边界、空段落只更新输入会话，可连续增减并由下一次输入继承，不制造内容历史。主线 Studio、Facade `changeFontSize(direction, selection, {story?, host?})` 和 Workbench 接同一命令。

[document-story-formatting.ts](../../packages/office-studio/src/features/document/services/document-story-formatting.ts) 覆盖六种页眉页脚的 literal run 与 PAGE 等缓存 run；legacy story 使用真实输入缓冲范围，rich story 延续 block host 的锁/权限与投影。可序列化临时 `DocumentStoryBlockFormat` 增加 `fontSizeDirection`，由已有 section mutation 消费，未增加持久 DTO 或 Worker/WASM 协议。零长度字段缓存仍更新其作者样式。正文/辅助 host 和 story 各自暴露按扩词范围检查的 capability，供 Ribbon 使用。

[DocumentCanvasViewport.vue](../../packages/office-studio/src/components/document/DocumentCanvasViewport.vue) 在 body 和 legacy story 输入桥接入 SDK 的方括号快捷键，校验当前桥、焦点、组字、只读与对象选区；继续使用 `antdv-next TextArea`。工作台失活和延迟 Ribbon 回调由现有统一 execute 守卫处理。

[document-text-case.ts](../../packages/office-studio/src/features/document/services/document-text-case.ts) 修复选区首字符前包含空脚注/公式 run 时错误把首个空实体当成替换字符的问题；现在仅替换真实字符、原样重新插入边界实体一次。可见自定义脚注字母标签不转换，并用等长 case-ignorable 占位排除其对句首判断的影响；在扩词前拒绝 surrogate pair 内 caret。命令请求统一使用同一模式/locale 校验。

#### 草稿与剩余验证

新增 [document-font-size.contract.test.js](../../packages/office-studio/tests/document-font-size.contract.test.js) 的字号边界、混合/反向选区、扩词锁、连续 Facade 输入偏好、空表格单元格、权限/UTF-16、一次 undo/redo、公开 save 重开、六种 legacy story 缓存、rich story、辅助 host 与 Ribbon 草稿；已有 [document-text-case.contract.test.js](../../packages/office-studio/tests/document-text-case.contract.test.js) 增加三个 note/Unicode 回归草稿，[document-story-input.browser.test.js](../../packages/office-studio/tests/document-story-input.browser.test.js) 增加 3 个声明/5 个计划案例，覆盖 classic/light、grid/dark、两种输入桥、Ctrl/Meta 快捷键、词内/边界行为、真实 Studio 历史、内部 saveModel 重开、组合输入及失活拒绝。

本批运行结果 **0**：测试、类型检查、构建、Rust/WASM、dev/浏览器、Office 文件与性能验证全部后置；浏览器中的 `saveModel` 重开只属内部领域模型，不冒称公开格式或原生 Office 往返。静态语法、引用和 diff 检查另记主线本批结果。样式继承、复杂脚本的独立字号槽、各语言词边界、超 300 的原生样本、真实 IME、焦点/主题和大样本仍需统一验收，DOC-02 总体保持未验收。

<a id="doc-02-onlyoffice-paragraph-2026-12-04"></a>

### 2026-12-04 ONLYOFFICE 段落缩进、间距与清除格式纠错（未验收）

本批继续原线程，仅定点读取固定 ONLYOFFICE 来源及现有实现。前文 Univer 的“普通段 first-line +20、max100、行距1–5/1–100”保留为来源历史，本节覆盖本地最终实现，不再以旧记录作为当前行为。没有重新扫描 Univer。

#### 固定证据与入口计数

`web-apps` 固定提交 `f79972a400c3a696490094961772d1f86fac1b82`：`apps/documenteditor/main/app/controller/Toolbar.js:1385,1392` 调用 `DecreaseIndent/IncreaseIndent`，1789调用 `put_PrLineSpacing(AUTO,value)`，1797–1814调用并回读四个 add/remove paragraph spacing API，2049调用 `ClearFormating`。`view/Toolbar.js:646–665` 的行距菜单含6倍率、段落设置入口和段前/段后切换项。

`ParagraphSettings.js:93–95,130–172,209–270,349–355`：规则切换重置为auto=1、least/exact=5mm；auto允许0.5–132，物理行距最小0.3mm；段前/后spinner最大55.88cm，左右/首行缩进±55.87cm，悬挂非负。本地领域继续使用px，按96/25.4换算，不能把数值直接当mm。

SDK为本页字号证据已固定的 `sdk-all.js` / `sdk-all-min.js`（封装提交 `99dbe255893b82fba46b82b337c571eb7d41f668`，9.4.0 build129，hash与许可边界同前节）。本次独立表达观察到的规则，没有复制SDK代码段、运行时、字体或资源：

- `IncreaseIndent/DecreaseIndent → J3b/X1b → OL`：编号段调整level；普通段读 `Lb.Sb.Ea` 左缩进，按12.5mm向下一/上一档取整，负值先归零，交 `TB({Ea:...})`，不修改首行Te或右缩进Ra。实际函数没有本地旧100px上限。
- `lUi/kUi/J5i/I5i → HMd`：第一选中段落实际间距决定是否操作；增加值取第一段基础样式正间距，否则12pt；全选段使用同一值。`L2i/K2i`也读首段，混合选择不能用统一值或任意段推断菜单标签。
- `ClearFormating → Dke → zH(true,true)`同时清段落与字符直接格式，`dF`清段落，字符格式对象处理文字/输入。原本地找不到词范围就拒绝，导致空段及空白处不能清段落；本批修复。复杂继承样式清除未凭函数名认定等价。

| 本地入口 | 位置及计数变化 | 命令 |
| --- | --- | --- |
| 清除格式 | 已有Home grid r2c2；新增根0 | clear-formatting |
| 减少/增加缩进 | 已有段落扩展grid r1c1/r2c1、classic1/2；新增根0 | change-paragraph-indent |
| 行距 | 已有扩展grid r1c2；6倍率不变 | format-paragraph |
| 段落间距 | 已有扩展grid r2c2；新增叶2（段前/段后增加或删除）；原2子菜单、14数值叶保留 | toggle-paragraph-spacing及原format-paragraph |
| 段落设置侧栏 | 原Ant Form/InputNumber/Select，新增控件0 | format-paragraph |

本批只新增两项菜单叶，没有新增常驻/溢出/上下文根；数量不是产品完成证明。Ant控件仍依赖统一ConfigProvider/token与原IME/只读/权限守卫。

#### 生产链路与边界

[document-paragraph-indent.ts](../../packages/office-studio/src/features/document/model/document-paragraph-indent.ts) 实现12.5mm档位、导入非整数/浮点边界、负值归零及旧indent×24。原 [document-commands.ts](../../packages/office-studio/src/features/document/commands/document-commands.ts) 普通段只改indentStart，保留首行/右缩进/悬挂/段落类型；列表level路径保留。全部变化先检查权限和整段锁，继续使用半开/反向/表格/辅助host目标规则。移除旧内部 `DOCUMENT_PARAGRAPH_INDENT_MAXIMUM=100`，超过100px的普通段仍可增加。

[document-paragraph-spacing.ts](../../packages/office-studio/src/features/document/model/document-paragraph-spacing.ts) 新增 `toggle-paragraph-spacing {position:'before'|'after'}`，复用format-paragraph原子事务。首段有间距则清零，否则取已知named style/文档defaultStyle正间距或16px。模型尚无完整任意自定义OOXML样式继承图，所以自定义样式基础间距仍需导入证据/样本，不声称与SDK Dcd全等。[document-toolbar-state.ts](../../packages/office-studio/src/components/document/document-toolbar-state.ts) 提供首段paragraphSpacing状态，正文及legacy故事都计算；[document-ribbon.ts](../../packages/office-studio/src/components/document/document-ribbon.ts)动态标签。`FDocument.toggleParagraphSpacing(position,selection,host?)`与菜单/注册共用命令能力和历史，legacy故事沿原block host迁移，公开导出DocumentParagraphSpacingPosition。

[document-settings.ts](../../packages/office-studio/src/features/document/services/document-settings.ts) 接受有限有符号左右/首行坐标，不再把物理长度压至100px。auto行距0.5–132，least/exact最小0.3mm；非负段前/后和悬挂取消旧100px限制。[document-paragraph-settings-state.ts](../../packages/office-studio/src/components/document/document-paragraph-settings-state.ts) 换规则采用上游1x/5mm默认；[DocumentParagraphSettingsPanel.vue](../../packages/office-studio/src/components/document/DocumentParagraphSettingsPanel.vue)的Ant输入范围按上游单位适配，显示px。模型API不以spinner边界裁剪导入坐标。auto before/after、contextual spacing等完整源属性仍保留缺口。

[document-clear-formatting.ts](../../packages/office-studio/src/features/document/services/document-clear-formatting.ts)保留词内路径，无词caret仍清所在段落，先验原UTF16及整段锁，支持flat/rich故事和空段。新增 [prepareDocumentClearFormattingInput](../../packages/office-studio/src/api/document-input-commands.ts)，仅collapsed且无词范围返回checked location/default marks；它不替代内容mutation。Studio先提交段落事务，revision/generation/活动owner仍匹配才发布显式highlight清除和baseline；取消、观察者重入导航不被旧结果覆盖。Workbench不再立即clearInputMarks覆盖该patch；standalone清内容后保留默认输入格式。原prepareCollapsedDocumentInputFormat继续专供字符/字号纯输入偏好，不接clear。

本批无compute/WASM ABI变化，不引入第二引擎。段落尺寸仍触发现有分页准备、Worker/Rust字体计算与布局；上一批displayText仅为布局投影，text/offset/end保持源地址。本批未跑实际Worker/字体/内存测量。

#### 草稿与剩余项

新增 [document-paragraph-spacing-toggle.contract.test.js](../../packages/office-studio/tests/document-paragraph-spacing-toggle.contract.test.js) 4例：首段混合/反向、默认/命名样式、整段锁原子性、半开边界、story迁移、Facade历史/公开save。更新 [document-paragraph-indent.contract.test.js](../../packages/office-studio/tests/document-paragraph-indent.contract.test.js)旧预期并新增档位/负坐标/旧inset用例；[document-settings.contract.test.js](../../packages/office-studio/tests/document-settings.contract.test.js)、[document-paragraph-settings-state.contract.test.js](../../packages/office-studio/tests/document-paragraph-settings-state.contract.test.js)、[document-toolbar-state.contract.test.js](../../packages/office-studio/tests/document-toolbar-state.contract.test.js)同步范围和菜单解析。

[document-clear-formatting.contract.test.js](../../packages/office-studio/tests/document-clear-formatting.contract.test.js)新增4例（空白/空段、UTF16/锁、Studio事务+后续输入、取消/重入）；[document-story-formatting.contract.test.js](../../packages/office-studio/tests/document-story-formatting.contract.test.js)新增flat/rich空白故事1组。[document-story-input.browser.test.js](../../packages/office-studio/tests/document-story-input.browser.test.js)更新已有4个缩进场景预期，新增正文/flat空白清除2例、段前标签与生产撤销1例。saveModel只是内部模型重开，不是DOCX往返。

测试/类型检查/build/Rust/WASM/dev/浏览器/Office往返/性能全部未执行。任意样式继承、复杂编号缩进、真实混合方向/多页布局、超宽/负缩进、会话重入及真实IME、原生Office写出继续未验收；本批不声称性能优化或全量达标。

本批实际静态结果：22个TS/JS语法及1302个相对引用、2个Vue script及176个相对引用、解码浏览器fixture、18个本节文件链接均零失败；涉及Docs及协调共享文件的`git diff --check`通过。没有执行测试或类型检查。清除输入默认继续复用现有story默认9pt（正文取文档defaultStyle），该已有故事默认与任意导入Office样式的等价性仍待验证；本批没有借此推定所有样式继承已完成。

<a id="doc-02-contextual-auto-spacing-2026-12-04"></a>

### 2026-12-04 相同样式与自动段落间距、继承来源接线（未验收）

本节续接上批，覆盖上文“auto before/after、contextual spacing 缺口”及自定义 DOCX 样式间距恢复的对应部分。没有重新清点 Univer。全部修改仍处实现阶段，以下生产代码和草稿不等于真实 Office/浏览器验收。

#### 固定来源与已确认差异

固定 `web-apps` 提交同前节。`apps/documenteditor/main/app/view/ParagraphSettings.js:154,173` 的段前/后输入允许 Auto，331/339 调用 `put_LineSpacingBeforeAfter`，345 调用 `put_AddSpaceBetweenPrg`，482/521–523 读取 `ContextualSpacing` 并保留 mixed。原本地公开段落 DTO 已接受 `beforeAutoSpacing/afterAutoSpacing/contextualSpacing`，但 `documentParagraphStyleFromBody`、领域模型和实际布局没有消费；保留原始 JSON 不能证明该能力已实现。

固定 SDK `sdk-all-min.js` 的 `GWi/N3i` 映射 `Su` 为 contextual；`d_j` 调用 `FW`。`Crf` 的 Auto 仅设置 `IA/Qz=true`，数值设置同时写 `Dj/xh`、清除相应 Auto 与行单位字段。`sdk-all.js` 的 `AscWord.nJ.SRc/aoc` 自动距离为 **14pt**；`Xh` 对相邻段落用 `max(previousAfter,currentBefore)-previousAfter` 计算本段额外段前量，按样式 ID 抑制相应 contextual 侧，同样式且同编号实例抑制对应 Auto 侧；host 起始自动段前为零、单元格末尾自动段后为零。数值相等不等于相同样式。

另确认 `L2i/K2i` 与 `HMd` 的增删菜单读取存储的 `Dj/xh`，并不以 Auto 派生的14pt判断；`gK({Dj/xh},false)` 保留每个段落的 Auto 标志。因此本地增删命令继续按首段存储数值决定标签/目标，保留每段 Auto；用户在数值输入或 `format-paragraph` 显式设置段前/后数值时才关闭相应 Auto。二者不可合成一条“所有数值操作都清Auto”规则。

SDK版本、hash和许可边界沿用前节：本批独立表达观察到的行为，没有复制压缩SDK代码、运行时、字体或资源。上游跨复杂容器/表格样式及兼容模式行为仍需原生样本核实。

#### 入口与生产链路

已有段落设置侧栏新增 **3个 Ant Checkbox/FormItem**：自动段前、自动段后、不在相同样式段落间添加间距；未新增 Ribbon 常驻/扩展/溢出/上下文根，原有两项物理距离输入保留。Auto 模式或模式混合时相应数值输入不可编辑，取消 Auto 后恢复作者数值。三个开关支持 mixed、只读和原有IME/权限/整段锁守卫，复用 `doc.command.format-paragraph`、同一历史与保存链路；中英文字段由统一翻译表提供。Checkbox 与混合状态接口参考 Context7 的 [Antdv Next官方文档](https://github.com/antdv-next/antdv-next/blob/main/docs/src/pages/components/checkbox/index.en-US.md)，主题与弹层仍经原 ConfigProvider/token。

- [document-paragraph-spacing.ts（模型）](../../packages/office-studio/src/features/document/model/document-paragraph-spacing.ts) 区分显式物理距离与Auto模式，记录公开继承开关的显式写入；toggle使用公开已解析 `basedOn` 或 `officeParagraphSpacingSource.inherited` 的基础间距，已手动切换内置命名样式时采用当前样式值。`document-settings.ts` 与命令共享校验/原子提交；不向模型回写布局距离。
- [document-body-style.ts](../../packages/office-studio/src/api/document-body-style.ts)、[document-body-paragraph.ts](../../packages/office-studio/src/api/document-body-paragraph.ts)、[document-paragraph-style.ts](../../packages/office-studio/src/api/document-paragraph-style.ts) 映射三个开关，保留缺省与显式false；公开 `basedOn` 仍复用原解析器，`univerParagraphPaginationResolution` 增加 flags baseline/authored、resolved styleId及基础间距。未改动的继承flag不会被保存成直接格式；同值显式API写入仍保留。手动命名样式/清除格式记录当前样式身份，公开保存移除旧custom styleId；布局不把旧来源ID误当成当前样式。
- [document-paragraph-spacing.ts（布局）](../../packages/office-studio/src/features/document/layout/document-paragraph-spacing.ts) 统一传统段落间距合并、contextual/Auto及编号实例比较。由 [document-paragraph-border.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-border.ts) 接入正文、keep-chain预估、表格内容测量、辅助host及打印共用布局；边框空间继续保留独立计算。非传统模式保留原本的距离累加模式，三个作者开关仍参与各侧距离。正文显式break、表格与结构宿主阻断同级邻接。单元格测量明确传递真正末尾以抑制Auto段后，非单元格host不借用该规则。
- [document-page-stories.ts](../../packages/office-studio/src/features/document/layout/document-page-stories.ts) 与 [story-rendering.ts](../../packages/office-studio/src/features/document/services/story-rendering.ts) 保留legacy段落metadata身份并采用同一规则；[document-note-layout-common.ts](../../packages/office-studio/src/features/document/layout/document-note-layout-common.ts) 的首行预估采用同一间距及边框起始量。富story、note、textbox走原块布局，没有新增权威排版引擎或WASM ABI。

主任务协同落盘：[domain/model.ts](../../packages/office-studio/src/domain/model.ts) 增加三可选boolean；[documentNormalizer.ts](../../packages/office-studio/src/parser/documentNormalizer.ts) 读取 Duke `style.spacing.beforeAutoSpacing/afterAutoSpacing` 和顶层 `contextualSpacing`，拒绝非法类型并保留显式false。Rust原有 Duke 已解析/继承这些字段，本批没有新增重复解析器。[document_paragraph_spacing_source.rs](../../crates/office-parser/src/document_paragraph_spacing_source.rs) 复用现成 `story_style_sheet`/`ParsedStyleSheet`，输出 `details.officeParagraphSpacingSource={version:1,inherited:{spaceBeforePx,spaceAfterPx,三个可选boolean},styleId?}`；normalizer校验并复制至同名metadata，覆盖body/table/header/textbox来源。

[docx.rs](../../crates/office-writer/src/docx.rs)、[docx_default_style.rs](../../crates/office-writer/src/docx_default_style.rs) 写出 Auto/contextual 并保留数值与显式false；[docx_source_story.rs](../../crates/office-writer/src/docx_source_story.rs) 分别更新 before/after/line/auto 属性，避免改一侧间距就无条件清两侧Auto。legacy未映射属性继续保留原始来源。二进制DOC尚未新增任意自定义样式基础间距来源，复杂table style inheritance未凭普通basedOn认定完成。

#### 草稿与未验收项

新增 [document-paragraph-auto-spacing.contract.test.js](../../packages/office-studio/tests/document-paragraph-auto-spacing.contract.test.js) **9例**：传统相邻最大值与源不变、同样式/不同样式/单侧抑制/显式break、14pt与首段/同编号、表格末尾Auto、legacy页眉布局、公开basedOn/默认styleId/显式false/同值写入/基础间距恢复、命令混合/半开/锁、真实Studio历史和保存重开、Duke DTO正常/非法值与baseline保留。更新设置默认值草稿。新增 [document-story-input.browser.test.js](../../packages/office-studio/tests/document-story-input.browser.test.js) **1例**，通过真实Ant侧栏开关修改legacy页眉，检查数值输入状态、其他story隔离、撤销重做、焦点及内部saveModel重开。

主任务补 [document_paragraph_spacing_source_tests.rs](../../crates/office-parser/src/document_paragraph_spacing_source_tests.rs)、[docx_source_story_tests.rs](../../crates/office-writer/src/docx_source_story_tests.rs) 及 `docx_default_style.rs` 中的Rust草稿：现成styles继承、字段独立来源合并、body/table/header writer→parser。全部草稿未运行。无测试、类型检查、build、Rust/WASM、dev、浏览器、Office往返或性能结果。

剩余必须核实：跨物理页/栏顶部的兼容间距、复杂嵌套表格/容器的外部邻段contextual规则、条件表格样式继承、二进制DOC自定义样式baseline，以及真实中英文混排/空段/边框/多页/IME与主题/焦点。普通同级邻接与当前host边界已有实现，不能据此宣称所有Word兼容选项与复杂样式继承已等价；DOC-02保持未验收，无性能优化或全量完成声明。

本批实际只读静态检查：**19个TS/JS文件、259个相对引用，1个Vue script及6个相对引用，解码后的浏览器fixture、19个本节本地证据链接均零失败**；9个contract声明已按文本计数。涉及文件的 `git diff --check` 通过。未执行任何测试、类型检查、构建、Rust/WASM或运行时验证。

<a id="doc-02-physical-frame-spacing-2026-12-04"></a>

### 2026-12-04 物理页、栏首段前间距与重排来源（未验收）

本节继续修正上一节列出的物理页/栏顶部间距；未新增工具栏或侧栏入口，常驻、扩展、溢出及上下文入口计数均增加0。原有段落属性、同一命令/历史/公开保存与原生写出保持作者数值，本批只改变派生布局，不把被抑制的间距写回文档。

#### 上游依据及适用边界

固定 `onlyoffice-web-comp` 提交、SDK 9.4.0 build129、两份 SDK hash 与许可边界沿用前节。定点查阅 `public/packages/onlyoffice/9.4.0-develop/sdkjs/word/sdk-all.js` 的 `ZD` 与 `PD` 及对应首行/边框调用；本地独立表达观察到的行为，没有复制压缩实现。

- `ZD` 同时控制段落首行与边框的段前量。参数中的相对段落片段与 `Gi` 返回的实际物理页不是同一坐标：分栏可能改变相对片段而不换物理页。
- 相对片段为0时，前一个有效流元素不存在、仍在同一或更晚物理页、不是段落、或拥有节属性时，保留段前量；前段结束在较早页时抑制。不能把所有“栏首”一概归零。
- `PD/$F/Ktb` 区分真正续行、初始空片段和只有手动换页/换栏的片段。正文第一节的首行因自动换页、keep/widow或空间预留迁移到后续帧时抑制；手动内容break与段落 `pageBreakBefore` 不是同一种边界。
- 后续节在其实际起始物理页上的迁移保留段前量，后续页迁移抑制。普通非Document宿主使用自身分支；表格单元格不能直接套正文页首归零规则。SDK还专门区分 `AscFormat.H9` 多帧宿主，本批不声称覆盖全部绘图容器兼容语义。
- SDK明确存在兼容版本不高于14时、`pageBreakBefore` 保留段前量的分支。该批落盘时尚无已经核实的兼容版本传递契约，先实现现代正文分支；后续共享mode契约及旧版本分支见[兼容版本与单元格分页补充](#doc-02-compatibility-cell-pagination-2026-12-04)，仍须实际验收。

#### 生产链路

[document-section-flow.ts](../../packages/office-studio/src/features/document/layout/document-section-flow.ts) 记录初始、自动换页、自动换栏、内容break、段前分页及节边界。首行起始来源只引用当前派生栏对象，区分“原本在此栏开始”与“首行尚未放置就迁移”。`paragraphSpaceBefore` 结合正文/辅助宿主、真实节首页和当前位置返回有效值。`ensureRoom/keepContentTogether` 的可选重新计量回调在每次换帧后更新所需高度，避免旧段前量把可容纳首行的新栏再次跳过；重排与独立栏分支复制真实节首页映射。

[document-pagination-layout.ts](../../packages/office-studio/src/features/document/layout/document-pagination-layout.ts) 将有效段前量接入普通首行、keepLines、keepNext及widow预估；keep链只调整当前开头，后续段仍按相邻边界规则合并。迁移即重新处理，即使栏宽不变。装饰容器的预排将原始首行帧交给子段，避免父容器提前换页后丢失迁移依据。

[document-block-layout.ts](../../packages/office-studio/src/features/document/layout/document-block-layout.ts) 与 [document-paragraph-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-layout.ts) 把段前量纳入实际首行占高，在字体实测、图片环绕、脚注页下限或widow规则再次迁移时重新判定；续行不重复添加。图片/图形/图表锚点与首行环绕使用同一有效起始位置；同帧避障消耗垂直空间不会重新恢复已抑制的段前量。原边框起始量保持独立，文本UTF16位置与模型格式不变。

[document-layout-types.ts](../../packages/office-studio/src/features/document/layout/document-layout-types.ts) 的 `LayoutLine.paragraphSpaceBefore` 和 [document-column-balance-coverage.ts](../../packages/office-studio/src/features/document/layout/document-column-balance-coverage.ts) 的首行续排值只属于派生布局/重放。源片段从文档中间开始时，原先已抑制的开头不能被误当成“文档首段”而恢复，也不能丢失原来有效的Auto/相邻合并结果。没有新增文档字段、Facade方法或Worker/WASM任务ABI。

[document-footnote-layout.ts](../../packages/office-studio/src/features/document/layout/document-footnote-layout.ts)、[document-footnote-story-flow.ts](../../packages/office-studio/src/features/document/layout/document-footnote-story-flow.ts)、[document-note-layout-common.ts](../../packages/office-studio/src/features/document/layout/document-note-layout-common.ts) 明确辅助宿主；尾注已有辅助segment及富story的原host元数据继续复用。单元格及嵌套表格仍由原独立内容测量/续排行为处理，不在外部正文页首抹掉单元格自身段前量。

#### 草稿与验证状态

新增 [document-paragraph-frame-spacing.contract.test.js](../../packages/office-studio/tests/document-paragraph-frame-spacing.contract.test.js) **13个未运行契约草稿**：文档首段fixed/Auto与源不变、自动分页、显式page/column及连续break、现代pageBreakBefore、keepNext同页换栏与后继间距、keepLines/widow与源偏移、长段续页、自然栏首与空初始帧迁移差异、后续节首页/续页、装饰容器、辅助/非传统模式、嵌套单元格、栏重放保留抑制结果及精确源覆盖。它们调用真实布局链路，没有以按钮可见或空测试替代行为断言。

本批尚无浏览器、Office样本/往返或性能验收。旧兼容版本、连续节起始归属的复杂导入样本、跨容器外部邻段/条件表格样式、全部多帧绘图宿主，以及浮动对象/边框/脚注重排的真实Office等价性继续未验收；本批不声称全量完成或性能达标。

本批实际静态检查：**10个TS/JS文件语法、119个相对引用、10个本节本地证据链接均零失败**；13个契约声明已按文本计数，涉及文件的 `git diff --check` 通过。未执行测试、类型检查、前端构建、Rust/WASM、dev、浏览器、Office往返或性能基准。

<a id="doc-02-pagination-keeps-2026-12-04"></a>

### 2026-12-04 四项分页属性、长 keepNext 链与真实首行/后继预留（未验收）

本节延续已有四分页开关的生产链路，重点修正预排与实际分页不一致。上文页首间距事实继续复用；本节还纠正上一节来源文件名：`ZD/PD` 核心实现位于固定 `sdk-all.js`，不是含API桥的 `sdk-all-min.js`。没有重新扫描 Univer，也没有修改兼容模式默认值。

#### 入口、固定来源与差异

固定 `web-apps` 的 `ParagraphSettingsAdvanced.js:343–380,939–943` 分别向 `_changedProps` 写 `PageBreakBefore/KeepLines/WidowControl/KeepNext`，回读时把 null/undefined 显示为mixed。模板 `ParagraphSettingsAdvanced.template` 的 Line & Page Breaks 为2×2：第一行左段前分页、右段中不分页，第二行左孤行控制、右与下段同页；第三行另有禁止行号，未计入这四项。此处为高级对话框扩展叶4；本批新增常驻/扩展/溢出/上下文入口均0。本地原有四个Ant Checkbox/FormItem继续共用 `doc.command.format-paragraph`，布局呈现不同不自动算功能错误。

固定封装仓库、SDK版本与hash沿用前节；本次只定点核对四项的字段和分页调用：

- `sdk-all.js` 的公开映射 `gqe/oBe` 对应 KeepLines=`Ls`，`hqe/pBe` 对应 KeepNext=`Zs`，`ire/yCe` 对应 WidowControl=`Dv`，`Aqe/uJd` 对应 PageBreakBefore=`ov`。对应设置函数写历史后标记重排；没有将四项合成一个总开关。
- `XG` 在首片段溢出时按 keepLines/孤行与兼容版本处理首行回退；分页主循环也检查最后孤行并回溯。即使初步测量可容纳，实际浮动对象/行布局仍参与判断，不能只在输入属性时或整栏预估时检查。
- `vs` 在后继起始片段为空时沿有效前驱 `Zs` 链回溯，停于节属性、已跨多个片段或显式边界；这里没有“只处理前32段”的语义。既有 Univer 证据中的32段约束保留为来源历史，本地当前功能以完整可容纳链为目标，32只作协作让出间隔。
- `AscWord.Table=Gf`，表格 `Gf.Pm` 与段落 `RG` 都调用 `vs`。因此正文段落的 keepNext 也约束紧随的表格起始片段。本地原先把所有非文本后继都截断，不能称为与上游一致。

四项已有领域boolean/校验、缺省继承与显式false、公开BooleanNumber、同值作者来源、半开选区/内容锁、混合状态及历史链路，本次未发现需复制另一套命令的理由。既有引用块自动生成与作者覆盖机制继续保留。旧compatibility≤14/15+、表格内段落的完整优先级、行号等其他高级能力仍须按各自契约继续完成，不从四个开关名称推定验收。

#### 实际修正与计算边界

[document-pagination-layout.ts](../../packages/office-studio/src/features/document/layout/document-pagination-layout.ts) 的 keep链改为生成器，每32个成员报告进度，逐段复用 `measureDocumentParagraphSteps`。可容纳链不会因第33段被截断；只有已知高度（扣除可能抑制的首段before）超过真实页面容量才结束无效后缀测量。显式break/后段pageBreakBefore继续截断。更新了原 [document-quote-pagination.contract.test.js](../../packages/office-studio/tests/document-quote-pagination.contract.test.js) 的32断言，它验证让出间隔而不是功能上限。

[document-paragraph-flow-measurement.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-flow-measurement.ts) 在首行尚未发布时，使用实际当前页浮动障碍与生产行包装器测量单/双环绕带、可变行高、后续上下环绕空隙及note页下限。测量不移动光标、不发布文字、不改变图片锚点；超过实际整页容量后有限结束。每个真实帧只做一次keep预检，源偏移必须前进；同物理行的多个带按一行计高。

[document-paragraph-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-layout.ts) 将实际行测量用于keepLines/keepNext首行承诺；没有浮动障碍时复用已有测量。超高段在满高新栏放宽以有限推进，不删除文本。 [document-block-layout.ts](../../packages/office-studio/src/features/document/layout/document-block-layout.ts) 提供当前栏的尾部保留回调，移到不同栏宽后重测后继keepLines/widow opening/边框与间距，实际行循环及换帧继续刷新，避免上一栏估计把段尾和后继拆开。[document-section-flow.ts](../../packages/office-studio/src/features/document/layout/document-section-flow.ts) 新增只读当前页障碍判断，复用现有边界及让出流程。

[document-table-opening.ts](../../packages/office-studio/src/features/document/layout/document-table-opening.ts) 从现有表格测量取得首个可显示的行/对象，包含并行单元格相交行、可容纳的不可拆首行、表格段前量和offset。预排keep链和实际段尾保留共用此高度；超高不可拆行仍沿既有表格有限分片，不创建第二套表格布局。原表格cell自身的四项分页规则未在本批实现；“段落后接表格”与“表格内段落分页”是不同覆盖面。

本批仍处现有Docs布局计算域，复用同一模型、测量、Canvas及分页Worker链路；没有新增主线程UI算法、模型字段、公开Facade接口、Rust或WASM任务ABI。内部变化为keep扫描常量重命名成 `DOCUMENT_KEEP_NEXT_YIELD_INTERVAL`、`layoutDocumentParagraphSteps` 的尾部高度可接受回调，及新增两个布局测量模块。新增预测会增加复杂浮动段测量工作，未做相同数据集实测，不声称性能已优化。

#### 草稿、检查与剩余项

新增 [document-pagination-keeps.contract.test.js](../../packages/office-studio/tests/document-pagination-keeps.contract.test.js) **9个未运行契约草稿**：40段可容纳链与协作进度、80段超高有限推进、单带keepLines、双带和后续上下避障、不同宽度续栏的后继保留、段落后接可拆/不可拆表格、长前段与超高表格首片段、显式break/pageBreakBefore优先、四属性混合状态/独立历史/公开保存重开。调用现有真实布局和Studio命令链，不用渲染快照充数。

现有纯段落widow及pageBreakBefore草稿继续复用，本批没有凭它们宣称复杂多带孤行、后继自身浮动对象、整条keep链成员被独立障碍改变的回溯、表格内keep/widow、跨节/跨note优先级已全等。原生兼容版本和Office文件往返由共享链路继续协调；真实浏览器、打印、Office样本、IME/主题/焦点及性能验收仍后置。所有本批功能保持未验收。

本批实际只读静态结果：**8个TS/JS语法文件、83个相对引用、8个本节本地证据链接均零失败**；9个新契约声明已按文本计数，涉及tracked文件的 `git diff --check` 通过。没有运行测试、类型检查、前端构建、Rust/WASM、dev、浏览器、Office往返或性能基准。

兼容契约协调补记：该批结束时共享原生契约尚在主任务处理中。定点核实 `sdk-all.js` settings构造令 `SSc=AscCommon.sad`，`iS()/OIa()`回读该值；`sdk-all-min.js` 定义 `sad=12`、`gUd=12`、`ODa=14`、`Zta=15`，因此SDK内存未设置mode时默认为12，不是15。OOXML序列化 `$gk` 存在写出上下文 `qid===false` 时采用15的分支，qid完整来源未核实。后续共享契约和布局接入见[下一节](#doc-02-compatibility-cell-pagination-2026-12-04)，本段保留协调时点，不作为当前缺口重复计数。

<a id="doc-02-compatibility-cell-pagination-2026-12-04"></a>

### 2026-12-04 兼容版本、段前分页间距与单元格分页属性（未验收）

本节接续前两节，接入已协调的文档兼容设置并修正单元格非首段的 keepLines。四项分页属性沿原有Ant Form/Checkbox、格式命令、权限、历史及公开保存路径；本批新增常驻/扩展/溢出/上下文入口均0，没有新增UI依赖、Facade方法或另一套排版引擎。

#### 固定来源及已核实的宿主区别

沿用 `onlyoffice-web-comp` 提交 `99dbe255893b82fba46b82b337c571eb7d41f668`、SDK 9.4.0 build129及前节hash/许可证记录，定点读取 `public/packages/onlyoffice/9.4.0-develop/sdkjs/word/sdk-all.js` 的 `ZD/PD/RG/XG/vs` 和Document/Cell映射，常量定义见 `sdk-all-min.js`。本地按观察到的语义独立实现，没有复制压缩SDK函数、引入商业SDK或更换权威模型。

- `ZD` 在段落尚未输出首行的迁移中，对兼容版本≤14且 `ov`（pageBreakBefore）为true保留段前间距；随后再次迁移仍走该例外，不只看最近一次换页原因。缺省设置为12已由settings构造及常量核实；15采用前节现代规则。此分支不把普通自动溢出也改为保留。
- `AscWord.Document=df`，单元格内部内容是 `Ff`，cell的 `n8a` 与内容/段落的 `jv` 委托确认表格宿主身份。`vs` 入口要求 `a.Ba instanceof df`，因此单元格 keepNext 不进入正文前驱链回溯；正文段落后接表格仍按前节实现。
- 两处孤行回溯分支要求段落父级为Document。`RG` 的 pageBreakBefore 仅处理Document或正文block-level SDT祖先，普通表格单元格不满足该条件。本地保留单元格上的作者flag及保存能力，不借用正文两行/整页回溯。
- `XG` 的 keepLines 在≤14分支遇到 `a.jv()` 为true时不回退；≥15且存在前驱 `a.eo`、初始片段时允许退回段落开头。普通单元格首段没有前驱，不按这条规则整段搬移；非首段可能搬移，超高段已输出实际首片段后不能永远被重新保留。`YG` 的数学特殊情况尚未完整核实。

以上来源证明的是相应宿主分支，不据此宣称所有复杂表格/SDT/数学对象的分页优先级已等价。

#### 共享契约与本地生产链路

主任务落盘的 [document-compatibility.ts](../../packages/office-studio/src/features/document/model/document-compatibility.ts) 提供 `documentCompatibilityMode`，读取 `metadata.documentCompatibility={version:1,mode?:u32,sourceXml?:string}`，mode缺省返回12。原生DTO经 [documentNormalizer.ts](../../packages/office-studio/src/parser/documentNormalizer.ts) 投影到同一元数据，公开snapshot验证复用该契约；原生 `settings/compat` 读写与来源子树保留由 [document_compatibility.rs](../../crates/office-io-common/src/document_compatibility.rs) 和 [docx_compatibility.rs](../../crates/office-writer/src/docx_compatibility.rs) 负责。本节仅消费这项共享契约，没有增加第二个默认值来源或layout-only持久化字段；原生往返未在本批运行。

[document-section-flow.ts](../../packages/office-studio/src/features/document/layout/document-section-flow.ts) 将兼容mode接入有效段前量判断；[document-pagination-layout.ts](../../packages/office-studio/src/features/document/layout/document-pagination-layout.ts) 与 [document-block-layout.ts](../../packages/office-studio/src/features/document/layout/document-block-layout.ts) 在预排、装饰首段和实际首行路径传入解析后的 pageBreakBefore。12/14例外保留原物理间距/Auto计算结果，15抑制；作者值和普通自动分页规则不被改写。

[document-layout-types.ts](../../packages/office-studio/src/features/document/layout/document-layout-types.ts) 的派生display携带mode与默认keepLines，正文/辅助布局通过 [document-auxiliary-layout.ts](../../packages/office-studio/src/features/document/layout/document-auxiliary-layout.ts) 等现有入口传给嵌套测量。[document-block-measurement.ts](../../packages/office-studio/src/features/document/layout/document-block-measurement.ts) 为传统模式下≥15的非首cell段落、未输出首行且keepLines解析为true的情况生成软保留区间；继承defaultStyle，显式false覆盖。区间包含有效段前、首尾边框及文本高度，排除独立段后距离；不会写入作者模型或保存数据。每个直接内容容器有自身前驱边界，嵌套表格的cell重新判断首段。

[document-table-measurement.ts](../../packages/office-studio/src/features/document/layout/document-table-measurement.ts) 区分硬性行/图片和可放宽的row/paragraph区间。段落区间记录首个实际行的结束位置，坐标随嵌套偏移、裁剪及插入页间留白同步变换；只消耗开头留白不算输出首行。原始行、单元格、合并owner及source continuation继续复用。[document-table-layout.ts](../../packages/office-studio/src/features/document/layout/document-table-layout.ts) 优先把可容纳非首段移到后续帧，超高段先换到完整栏再按真实行有限拆分；输出首行后不重新保留其后缀，不同栏宽由原source continuation重新测量。不可拆row保持既有优先级。

并行cell可能在某个kept段起点处跨越另一cell的首行；满高栏仍不能放置该前缀时，本地先放宽段落偏好，再按完整行推进，避免无限空页。超高对象兜底同时包住与其相交的peer行，修正只输出一行就消耗另一cell未显示后缀的风险。这里是保源且有限推进的本地冲突处理，尚需真实Office样本核对精确优先级，不以此认定复杂并行表格全等。[document-table-opening.ts](../../packages/office-studio/src/features/document/layout/document-table-opening.ts) 与 [document-note-layout-common.ts](../../packages/office-studio/src/features/document/layout/document-note-layout-common.ts) 的首对象预留同步区分软保留与硬行，避免把整段误当单个字形。

本批仍在既有Docs布局计算域，Canvas及分页Worker复用同一实现；没有新增Rust计算任务、WASM内存视图或跨线程ABI。共享mode原生IO由主任务负责，适用既有类型化DTO/Worker协议；没有新增性能达标声明。

#### 草稿、静态检查与保留缺口

[document-paragraph-frame-spacing.contract.test.js](../../packages/office-studio/tests/document-paragraph-frame-spacing.contract.test.js) 新增2个契约草稿，文件合计15个声明：无原生来源/无mode/12/14/15的段前分页间距、再次引用页迁移与普通自动分页区别。原现代模式fixture显式指定15，避免把缺省值误当15。

新增 [document-table-paragraph-pagination.contract.test.js](../../packages/office-studio/tests/document-table-paragraph-pagination.contract.test.js) **13个未运行契约草稿**：缺省及12/14/15/16；首cell段不回退；其他三flag保留；defaultStyle继承/显式false/非传统模式；超高段与UTF16覆盖；宽窄双向续栏；仅开头留白及真实首行后的source continuation；嵌套cell；并行错位行；不可拆row；冲突keep前缀；相交超高peer行；四flag真实命令历史和公开save重开。断言调用生产布局与Studio，不以静态区间声明替代编辑闭环。

本批运行验证全部后置。保留未验收：复杂数学 `YG`、block-level SDT特殊祖先、表格条件样式继承、并行/合并cell互相冲突的多段keep与精确Office分页、复杂跨note/节优先级、二进制DOC兼容来源、真实浏览器/打印/原生文件往返及性能。前节列出的多带孤行、后继浮动对象和完整keep链障碍回溯仍未由本批覆盖。没有把有限实现批次作为DOC-02全量完成，也不据静态检查声称行为验收。

本批实际只读静态结果：**12个TS/JS语法文件、151个相对引用、16个本节本地证据链接均零失败**；frame-spacing合计15个、cell-pagination新增13个契约声明已按文本计数，涉及tracked文件的 `git diff --check` 通过。未执行测试、类型检查、前端构建、Rust/WASM、dev、浏览器、Office往返或性能基准。

<a id="doc-02-obstacle-pagination-2026-12-04"></a>

### 2026-12-04 多环绕带孤行控制与 keep 链后继浮动对象（未验收）

本节继续前节明确保留的环绕与分页缺口，没有重新清点工具栏或Univer源码。入口仍为既有四项Ant分页开关及同一命令/Facade/历史链，新增常驻、扩展、溢出、上下文入口均0。改动仅在现有Docs布局计算域、草稿和本文；领域模型、原生DTO、Rust与Worker/WASM任务ABI均未变。

#### 定点源码与本地确认差异

固定仓库提交、SDK 9.4.0 build129和hash沿用前节。定点读取 `sdk-all.js` 的 `RG` 实际行循环、`XG`、`vs`、`Fwc/H7b` 及 `HD.Mf`：

- `Mf` 是一个物理行内的多个水平range，不能把左右环绕片段各计作一整行。尾孤行路径检查当前结束行是续片段首行，然后向前回退；回退还要求前一物理行 `Mf.length<=1`。多range前行有明确跳过条件，不应把它强行变成与普通整行一样的两行尾段。
- 本地原多带分支每放一行就预留下一行，未判断是不是尾孤行，长段即使后面还有多行也会在页末少放一行。多带结束后改用仅当前单带宽度的缓存行数，也可能把仍然能放的前段误判为不足两行。
- `vs` 在后继首片段为空后沿同级有效keepNext前驱链回溯，`Fwc`记录起止成员；不存在“后继带float就不参与”的豁免。原本地keep链仅按整栏文本宽测量，没有纳入后继自带图形/图片/图表，也未把链中成员的障碍传给后续成员。前驱末片段的后继高度只按栏对象缓存，漏掉同栏不同结束Y处的障碍。

SDK还有Document父级、首/续片段索引、前驱、break标志、`YG`和drawing记录等条件。本节按已确认的物理行/多range例外修正生产路径，不把有限定点证据解释成全部Word分页优先级已经全等；`YG`的完整对象语义仍须继续核实。

#### 实际生产修改

[document-paragraph-flow-measurement.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-flow-measurement.ts) 扩展原有实际行探测：支持起始Y、源offset/物理lineIndex、行数/高度上限和临时障碍查询；输出每个物理行的占高、UTF16起止、片段数及note页下限。每行仍调用生产 `measureDocumentImageTextRowSteps`，包括实际字体高度引起的重测和垂直避让；不消耗flow cursor、不发布图像、不注册真实障碍。widow只探测本帧容量外的两行以区分“只有一行尾段”和“后面仍有多行”；keep超过整页容量即可终止，不无限扫描全文。

[document-pagination-rules.ts](../../packages/office-studio/src/features/document/layout/document-pagination-rules.ts) 接受可选的物理行片段数，尾孤行回溯采用SDK明确的前一行多range例外。原普通行、超高行及不可行两行组合的有限推进继续复用。[document-paragraph-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-layout.ts) 对有障碍且启用widow的段落按实际行规划本帧一次，随后按全局物理lineIndex输出，跨单带/多带重测不把左右片段计成多行；去掉每行强行预留下行的旧逻辑。换帧后重新测量，首行段前、边框、note页下限与UTF16 continuation继续沿原机制。

新增 [document-paragraph-floating.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-floating.ts) 抽取原生产浮动图片、图形、图表及group主对象的纯锚点几何。实际放置继续由paragraph layout登记障碍、绑定origin并发布图像；预测只获得相同的rectangle/obstacle，不修改模型或结果数组。避免为预估另造与Canvas生产布局不同的定位公式，保留group主身份及图片锚点source range。

[document-section-flow.ts](../../packages/office-studio/src/features/document/layout/document-section-flow.ts) 的只读 `imageWrapBandsAt` 可附加临时障碍及派生栏几何。[document-pagination-layout.ts](../../packages/office-studio/src/features/document/layout/document-pagination-layout.ts) 用它逐成员测量keep链，后续成员看到前驱留下的障碍；后继的keepLines、widow两行opening、垂直top-bottom留白及note页下限都采用实际物理行。装饰容器预测采用真实内边距坐标。若障碍使本页链超高，而无障碍基线原本可容纳，则先尝试新帧重测；完整新栏上仍无法容纳时保留有限拆分。表格后继继续使用现有table opening，不把表格替换为段落测量。

[document-block-layout.ts](../../packages/office-studio/src/features/document/layout/document-block-layout.ts) 将段尾回调扩为可选contentHeight，按当前片段结束Y而非仅栏宽计算与缓存后继占高；不同物理栏清理缓存。实际首段keep、普通/多带尾行及嵌入块在传递尾部预留时都提供同一结束坐标。后继自身float和既有障碍由同一纯锚点函数与实际行探测处理，长前段的尾行可与后继opening一起迁移。此处没有增加公共配置项或作者字段。

这些改动增加复杂环绕段落的预测工作。当前只做有界窗口和同栏同结束Y复用，尚无同数据集基准，不声称性能已经优化或达标。

#### 草稿与未覆盖部分

新增 [document-paragraph-obstacle-pagination.contract.test.js](../../packages/office-studio/tests/document-paragraph-obstacle-pagination.contract.test.js) **12个未运行契约草稿**：长多带段正常填满5行；多range尾孤行例外；多带到单带的两行尾段；双range首段计为一行；后继own-float的keepLines/widow；top-bottom垂直清空；链中成员障碍向后传递；旧页外部障碍导致整链新帧重测；长前段末片段按结束Y预留；pageBreakBefore截断；宽窄双向栏后继预留；纯预测不发布锚点/不改cursor/不重复UTF16来源。既有无障碍分页、段前兼容、表格/故事与图形定位草稿继续作为统一验证阶段的回归范围。

明确保留：后继负Y或页面相对锚点反向影响已经排好的前驱、真正需要跨已提交成员回溯的复杂多对象固定点、动态脚注反复改变当前页容量、目的页不同栏宽改变最终尾行数量、源手动break与floating drawing记录的所有SDK例外、数学/SDT/跨节精确优先级，以及真实浏览器/打印/Office文件和性能。当前链预测减少已确认的错误预留，但不是SDK全部回溯机制的完成声明。本节功能全部未验收，未执行测试、类型检查、构建、Rust/WASM、dev或运行时验证。

其中目的栏异宽尾行计数在[后续目的帧补充](#doc-02-destination-widow-2026-12-04)继续实现；前述记录保留该批结束时点，当前已覆盖及仍依赖动态宿主的边界以后节为准。

本批实际只读静态结果：**8个TS/JS语法文件、78个相对引用、8个本节本地证据链接均零失败**；12个新契约声明已按文本计数，涉及tracked文件的 `git diff --check` 及2个新增文件的行尾空白检查通过。没有运行测试、typecheck、构建或其他运行时验证。

<a id="doc-02-destination-widow-2026-12-04"></a>

### 2026-12-04 目的页/栏异宽的真实尾孤行判断（未验收）

本节只推进前节已确认的目的栏重包缺口，入口及分类计数均不变，未增加UI、模型、Facade、Rust或Worker/WASM协议字段。模块仍归属现有Docs布局域，保留原Canvas、命令、历史及源offset体系。

#### 来源与错误触发

继续使用固定 `onlyoffice-web-comp` 提交 `99dbe255893b82fba46b82b337c571eb7d41f668` 的 SDK 9.4.0 build129；hash、许可证与复用方式沿用前文。定点复查 `sdk-all.js` 的段落 `Pm/RG`、`H7b`、`kaa`：`RG` 从上一片段实际结束行取得下一片段起点，在实际行完成路径检查结束行是否等于该片段首行；`H7b`记录源段及回退行，重新进入布局。`kaa` 使用片段 `fR(e)` 的 `ha/ga/Ie/Og` 与实际range，而不是拿前一栏缓存行数当下一栏结果。前一行多range、Document祖先与其他条件沿用前节的已核实边界。

本地原先按当前栏折行后的“剩1行/剩2行”判断尾孤行。80px栏中的两行进入200px栏可能合成一行；更宽目的栏甚至要求一起移动数个源行。相反，200px栏的一行进入80px栏已是两行，不应再多退一行。改变栏宽的连续节续页也存在同一问题。仅在下一栏重新绘制文本不能修正已提交的上一栏切点。

#### 本地生产链路

[document-section-flow.ts](../../packages/office-studio/src/features/document/layout/document-section-flow.ts) 新增内部只读 `nextParagraphFrame`，返回确定的目的page、column、location、可用整页高度及已有障碍。同页取实际下一栏，按当前装饰容器inset计算派生坐标；普通正文续页复用拆出的 `pageGeometry/sectionGeometry`，与真实append/create使用同一构造和已知脚注预留校验。预览不append页面、不改变fragment编号、cursor、usedHeight或full标志。段前间距判断接受可选目的帧，整片段移动时仍走同一兼容/节首页规则。

自定义 `pageFrame`、页转换回调和auxiliary segment可能创建外部物理页、重排注释或推进父容器，不能为预测直接调用。跨这种页面边界时返回“尚无确定目的帧”，不执行带副作用的provider；同页已有下一栏仍可预览。这里是明确的动态宿主依赖，不是从完整交付范围删除注释、独立分栏或其他宿主的能力。

新增 [document-paragraph-widow-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-widow-layout.ts) 在本帧首行发布前，以候选切点的真实UTF16后缀和目的栏宽度重测至多两个物理行。若后缀实际只有一行，沿当前帧的真实源行边界向前退，直到目的栏容纳两行，同时尽量保留本帧至少两行；可能需退多于一个源行。当前一行是多range时保留固定SDK例外。已知note页下限及目的高度是更强约束，放不下两行时保留有限推进。

若所有更小移动都会让当前帧只剩一行，只在目的帧实际容纳整个尚未发布的后缀时整体移动；该探测以目的高度为上限，候选回退每32步协作让出。完整首次段落移动还会用前节纯浮动锚点函数预测新位置，并从同页临时障碍中排除旧的未提交锚点；部分续段保持原图像owner，不重复迁移已提交浮动对象。目的帧的首段前量仍由flow统一返回，预测不向作者属性回写抑制结果。

[document-paragraph-flow-measurement.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-flow-measurement.ts) 增加目的帧对象高度上限，继续注入同一生产row wrapper，字体、图片、tabs、硬换行及实际环绕都沿原源测量。[document-pagination-rules.ts](../../packages/office-studio/src/features/document/layout/document-pagination-rules.ts) 将“在当前宽度检查尾孤行”改为可选内部策略；存在确定目的帧时由真实后缀重测替代，不能同时再执行旧的当前宽度退行判断。

[document-paragraph-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-layout.ts) 将这项决策接入有障碍或目的栏异宽的实际帧计划，在首次提交当前帧前调整切点；所有续排仍按现有全局物理lineIndex和UTF16 source cursor推进。[document-block-layout.ts](../../packages/office-studio/src/features/document/layout/document-block-layout.ts) 为未提交整段移动提供同一目的帧间距回调，已存在的单/多带、keep、边框、note等路径保持共用。不能得到确定目的帧时继续已有分页逻辑，并保持该覆盖面未验收。

#### 草稿、边界与验收状态

新增 [document-paragraph-destination-widow.contract.test.js](../../packages/office-studio/tests/document-paragraph-destination-widow.contract.test.js) **12个未运行契约草稿**：80→200移一个源行、80→320移多个源行、200→80不多退行、剩余片段整体搬移、目的帧段前抑制、目的栏独有障碍、末栏到次页首栏、连续节新页边距、UTF16与硬换行覆盖、目的高度不足的有限推进、预览与真实几何/预留/inset一致且无副作用、自定义provider/钩子不被预测触发。测试草稿调用真实段落布局、flow换栏和生产测量，未以结构快照替代源文本与分页断言。

仍待实现：自定义有副作用provider或动态注释页转换的确定性预览/回放接口；负向锚点影响已提交前文和复杂多对象固定点；动态脚注容量变化、跨更强note页下限及后继浮动keep预留的联合回溯；SDK数学/SDT、drawing记录及全部手动break特殊条件。普通正文和已确定同页栏几何的异宽路径已有实现，完整动态宿主与精确Office行为仍未验收。没有运行浏览器、Office往返或性能测量，不声称布局性能已优化或全量完成。

本批实际只读静态结果：**7个TS/JS语法文件、60个相对引用、7个本节本地证据链接均零失败**；12个新契约声明已按文本计数，涉及tracked文件的 `git diff --check` 及2个新增文件的行尾空白检查通过。未运行测试、类型检查、前端构建、Rust/WASM、dev、浏览器、Office往返或性能基准。

其中自定义页面、普通脚注/尾注和独立分栏的确定性几何在[后续宿主页预览补充](#doc-02-host-frame-preview-2026-12-04)继续实现；超页分隔故事的回放依赖仍明确保留，不能将本节的动态宿主限制解释为最终范围缩减。

<a id="doc-02-host-frame-preview-2026-12-04"></a>

### 2026-12-04 自定义宿主页、注释与独立分栏的确定性目的帧（未验收）

本节延续前批目的帧接口，复用已记录固定SDK的“按下一片段实际range判断尾孤行”行为，不重新扫描上游。固定仓库、SDK版本、hash与许可证沿用前节；新增代码是本项目现有布局实现的拆分与适配，没有复制新的上游文件或引入第二套引擎。新增常驻、扩展、溢出和上下文入口均0；UI、领域模型、作者序列化字段、Facade及Worker/WASM ABI均不变。当前计算仍属于既有Docs布局域，运行时验收和性能测量后置。

#### 生产链路与内部协议

[document-section-flow.ts](../../packages/office-studio/src/features/document/layout/document-section-flow.ts) 增加内部 `previewPageFrame(localIndex)`，只允许宿主显式提供不提交页面/不推进父flow的几何函数；原 `pageFrame` 仍负责实际提交。`nextParagraphFrame` 在同一 `pageGeometry/sectionGeometry` 构造上使用预测帧，仍校验已知正文脚注预留，并应用原容器inset；不触发page-start、overflow或实际provider。`previewPhysicalPage` 可读取已提交物理页或计算普通正文的未来页，保留尺寸、逻辑页码、节内页号与40000页预算，不append或改变当前节。未知动态宿主页返回未确定状态。

目的帧增加 `cursor`，区分物理栏顶部与已排定续页装饰之后的正文起点；auxiliary segment增加纯 `previewPrefixHeight`，实际 `prefixHeight/onPageStart` 继续负责记录和发布。有限非负前缀与现有页底预留一起计算剩余高度。[document-paragraph-widow-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-widow-layout.ts) 用目的cursor开始真实源后缀重包、可用空间判断和整段浮动锚点预测，避免把尾注续页分隔区当成可用正文空间。

新增 [document-note-frame-provider.ts](../../packages/office-studio/src/features/document/layout/document-note-frame-provider.ts)，将注释的局部页→物理页选择、奇偶空白跳过及预算校验集中到同一提供器。`preview` 使用已知前驱和纯geometry builder，不写indices/frames，不扩展正文；`read` 才追加必要物理页并登记归属。尚无已提交局部前驱时预测返回未确定，跳序提交拒绝。实际消费和预测复用同一几何公式，派生装饰测量缓存允许填充，但模型、输出数组、正文页面和cursor不被预测修改。

[document-footnote-layout.ts](../../packages/office-studio/src/features/document/layout/document-footnote-layout.ts) 将普通脚注的实际节分栏、自动跟随正文栏宽、分隔/续页提示高度、最小正文预留及maximumContentHeight迁入共用builder，生产note flow同时连接read/preview。这样已存在的不同宽物理页或可确定的未来普通正文页可参与尾孤行决策。最终注释坐标平移、beneathText/pageBottom位置、预留迭代和真实note owner继续使用已提交frames。

[document-endnote-layout.ts](../../packages/office-studio/src/features/document/layout/document-endnote-layout.ts) 为普通有界分隔路径补上纯续页前缀测量，与实际appendSeparator共用同一宽度、节与分隔类型。预测仅得到目的cursor；真正换页时才发布分隔对象、记录prefix并消耗flow。预留的continuationNotice继续由原segment页底回调处理。

[document-structural-layout.ts](../../packages/office-studio/src/features/document/layout/document-structural-layout.ts) 的独立分栏把父帧捕获与纯目的帧预览分开：已捕获帧直接读取，尚未捕获的紧邻下一帧递归请求父flow预测；只有实际child provider才推进父栏并捕获。child width、内边距和可用高度共用转换，支持嵌套独立分栏；maximumContentHeight取对应父帧捕获值，避免取后来已经推进的父flow。另修正同物理页不同父栏的内容结束归属：按当前child页面对象的局部序号定位，不再用重复的physical index误取前栏。容器source completion继续对应真实父栏。

[document-footnote-story-flow.ts](../../packages/office-studio/src/features/document/layout/document-footnote-story-flow.ts) 同样复用原始脚注帧提供器，避免普通/超页故事保留两套物理页分配公式；其装饰故事分页仍含有overflow/page-start回放，**不因此获得确定目的帧**。`DocumentNoteStoryPagination` 必须知道注释正文在本页是否已有实际进展，还会跨多页输出分隔故事和续页提示；固定高度前缀无法代表该状态机。本批保留其真实分页链路，不调用回放钩子进行预测，不宣称已补齐该联合回溯。

#### 草稿、剩余依赖与验证状态

新增 [document-host-frame-preview.contract.test.js](../../packages/office-studio/tests/document-host-frame-preview.contract.test.js) **15个未运行契约草稿**：自定义provider异宽实际切点与提交次数；重复预览/inset一致；未来注释页预览与提交几何相同；前驱/页预算；未知动态正文宿主；奇偶空白跳过；普通auxiliary前缀/页底预留；非法前缀；overflow故事钩子拒绝预测；未来普通页编号；普通脚注异宽与owner；短脚注不产生幽灵正文页；普通尾注续页分隔cursor与源文本；短独立栏不推进父栏；独立/嵌套分栏跨同页异宽父栏及正确结束归属。测试使用生产布局与实际源文本、位置、owner和提交计数断言；声明存在不表示已运行或行为验收通过。

仍待实现/统一验收：超页分隔及续页提示故事的确定性状态回放；动态脚注预留改变已提交正文容量后的联合回溯；后继浮动对象反向影响前文的固定点；目的页变窄使原有界装饰转为超页故事时的宿主切换；SDK更强note页下限、数学/SDT、手动break与drawing全部特殊优先级。普通脚注/尾注的有界几何、独立栏预览已接入生产链路，但全部功能保持**未验收**。没有运行测试、类型检查、构建、Rust/WASM、dev、浏览器、Office往返或性能基准，不声称已达成完整Office分页等价或性能提升。

本批实际只读静态结果：**8个TS/JS语法文件、72个相对引用、8个本节本地证据链接均零失败**；15个新契约声明已按文本计数，涉及tracked文件的 `git diff --check` 及2个新增文件的行尾空白检查通过。未运行测试、类型检查、构建或其他运行时验证。

其中目的页收窄后的普通尾注动态切换、普通正文未来脚注页选择在[后续动态装饰补充](#doc-02-dynamic-note-decoration-2026-12-04)继续推进；尚不能预测任意超页装饰状态机或未知自定义脚注页序列。

<a id="doc-02-dynamic-note-decoration-2026-12-04"></a>

### 2026-12-04 目的页收窄后的注释装饰故事切换（未验收）

本节继续前批明确保留的目的页收窄缺口。沿用已记录固定SDK的实际目的帧、注释正文进展和分隔故事证据，未新扫Univer或ONLYOFFICE全库；生产切换复用本项目既有 `DocumentNoteStoryPagination` 与块布局，不另造装饰渲染器。当前改动仅涉及Docs布局、契约草稿及本文，UI入口计数、模型、Facade、历史、保存格式和Worker/WASM ABI均不变。

#### 已确认的触发与生产改动

连续节可以在旧的宽物理页上开始，同时规定下一个真实页面使用更窄边距。普通脚注原先只检查已经存在的正文页，漏掉这个可确定的未来物理页；普通尾注只在分组开始时按当前宽度选择一次有界装饰模式。一个在320px下只有两行的分隔段落，到了80px下可能需要六行，不能继续作为固定页首高度消耗或压成负的正文容量。

[document-footnote-layout.ts](../../packages/office-studio/src/features/document/layout/document-footnote-layout.ts) 在选择宿主时把现有 `previewPhysicalPage` 可确定的下一普通正文页纳入检查。该页沿当前连续节配置构造，与真正append使用同一几何；预览不追加正文页。在这个未来尺寸下分隔/续页提示已超出容量时，整个本次注释派生布局进入既有真实装饰故事路径，保留source spans、note owner、续页分隔和页底预留。若短脚注最终没有抵达该页，真实provider仍不创建它。未知自定义未来页序列尚无这一保证，未伪装为可确定。

[document-endnote-layout.ts](../../packages/office-studio/src/features/document/layout/document-endnote-layout.ts) 增加实际页首切换：每次发布separator/continuationSeparator之前按目的页宽度和扣除正文脚注后的容量重新判断。超出有界容量时，先解除固定前缀和尾部notice预留，接入既有装饰故事的overflow/page-start回调，再在实际页框内分页输出正确的初始或续页分隔。当前正在append的note body保留原源cursor，已经输出的正文不重放；各note的raw layout在append之前登记，分页状态机能判断真实进展并抑制装饰自身跨页时的递归重复。

动态切换可以发生在已输出部分注释之后，也可以发生在“初始separator＋首个正文行”因剩余空间不足而一起换到窄页之后。前者以continuationSeparator进入状态机，后者以separator进入，不凭分页次数虚构正文续页。切换后的装饰携带当前真实note ID；页首无正文进展时仍由原状态机避免重复分隔。切换前的普通页继续按原有界结果发布notice，切换后的页由状态机发布，最终集合合并，避免同一故事在两条路径各发布一次。

[document-note-story-pagination.ts](../../packages/office-studio/src/features/document/layout/document-note-story-pagination.ts) 新增真实调用的 `appendContinuationSeparator` 进入点，复用既有append guard及来源登记。该方法供已在普通模式输出部分正文的尾注切入，同一状态机继续处理后续分隔和提示的跨页内容，没有新建空回放接口。

[document-section-flow.ts](../../packages/office-studio/src/features/document/layout/document-section-flow.ts) 的 `previewPrefixHeight` 现在可返回undefined，含义是该目的页需要有状态故事分页；`nextParagraphFrame` 此时返回未确定，不调用实际钩子，也不将未确定前缀默认为0。新增内部 `pageContentCapacity(page)` 提供扣除正文脚注、尚未扣除当前auxiliary装饰的容量，使同一notice不同时计入容量扣减和“分隔＋notice是否超页”判断。实际切换页重建当前auxiliary区，使用解除旧预留后的真实高度；源内容仍由相同段落/表格/容器内核继续输出。

#### 草稿与仍未完成部分

新增 [document-note-dynamic-decoration.contract.test.js](../../packages/office-studio/tests/document-note-dynamic-decoration.contract.test.js) **11个未运行契约草稿**：undefined前缀拒绝预测且不触发钩子；普通尾注在窄续页切换且源区间完整；状态切换预测不发布输出；首个尾注换页后仍使用初始separator；notice自身在窄页超高；正文脚注预留参与容量；短尾注无幽灵页；连续节未来脚注页选入真实故事路径；短脚注不创建保守预测页；尾注完成后正文正确续排；实际跨界note拥有续页装饰。草稿断言真实源区间、完整分隔故事、页内几何、note owner、页面数量和后续正文位置，不以提示消息或渲染快照代替生产行为。

仍未完成：任意有副作用/未知未来序列的自定义脚注provider在后续才暴露超页装饰时的事务式回放或动态切换；超页装饰故事状态机本身的纯目的帧预测；动态脚注改变已提交正文容量后的联合回溯；浮动对象反向作用、SDK数学/SDT和手动break等组合优先级。本节提供真实尾注切换及普通正文脚注未来页选择，没有解决全部动态宿主，也未把这些依赖从完整范围删除。所有新增行为保持**未验收**，未执行运行测试、类型检查、构建、Rust/WASM、浏览器、Office文件或性能基准。

本批实际只读静态结果：**5个TS/JS语法文件、43个相对引用、5个本节本地证据链接均零失败**；11个新契约声明已按文本计数，涉及tracked文件的 `git diff --check` 及1个新增文件的行尾空白检查通过。未运行测试、类型检查、构建或其他运行时验证。

其中未知自定义脚注帧在实际出现后才发现超页装饰的动态切换，见[后续自定义脚注宿主补充](#doc-02-custom-footnote-story-2026-12-04)；超页状态机的纯预览与正文容量联合回溯仍未完成。

<a id="doc-02-custom-footnote-story-2026-12-04"></a>

### 2026-12-04 未知自定义脚注目的帧的原地故事续排（未验收）

本节沿用前文固定SDK和ONLYOFFICE注释行为依据，不重新扫描上游。已确认的本地错误是：有副作用的自定义正文page provider可以在实际换页时才返回更窄或容量更低的页面；普通脚注的有界frame builder此时可能直接抛出“分隔内容未留下正高度”，此前的一次性宿主选择无法覆盖任意未来序列。不能为解决这个错误在预测时调用外部提交provider，也不能重放已经发布的正文或丢弃装饰尾部。

当前批次使用同一模型、源cursor、页预算与既有故事内核完成实际边界上的续排切换，不引入事务回滚协议。UI入口计数、作者字段、保存格式、Facade、命令/历史和Worker/WASM ABI不变；新增与修改模块均在现有Docs布局域。

#### 实际生产路径

[document-footnote-layout.ts](../../packages/office-studio/src/features/document/layout/document-footnote-layout.ts) 的纯frame builder现在同时返回派生的bounded/story模式。只有实际 `provider.read` 已取得目标物理页并提交归属后，才允许设置story起始页、安装overflow/page-start回调，并按该页的真实分隔类型开始现有 `DocumentNoteStoryPagination`。当前 `appendDocumentBlocks` 的源位置保持连续；raw note layout在append之前登记，状态机继续按实际正文进展抑制装饰自身跨页的重复分隔。

新页可以是第一续页，也可以是在若干普通宽续页之后才暴露的窄页；已进入story模式的stream保持该模式，避免后来页面变宽时重新套用固定前缀并重复发布分隔。每次note append更新真实source note ID，续页装饰保留所属note。正文provider只在真实物理页append中调用，不通过重排当前note来重放外部宿主。未知未来帧仍不预测，但抵达后已有实际生产处理。

[document-note-frame-provider.ts](../../packages/office-studio/src/features/document/layout/document-note-frame-provider.ts) 增加 `previewPrepared`，让调用方检查派生模式；它仍不提交indices/frames或追加正文页。普通脚注预测发现候选需要story模式时返回未确定，**不改变活跃stream模式或安装回调**。已提交的局部页现在直接复用原prepared frame，后续模式变化不能重新解释旧页的前缀与归属，也不会再次计算或覆盖旧frame。

[document-section-flow.ts](../../packages/office-studio/src/features/document/layout/document-section-flow.ts) 将 `previewPhysicalPage` 扩展到显式提供 `previewPageFrame` 的自定义宿主紧邻下一页。仍沿相同 `pageGeometry` 构造，不调用实际provider；缺少纯preview、存在未知页转换钩子/auxiliary状态或跳过尚未提交的中间页时，保持未确定。普通正文未来页的已实现规则不变。这样普通脚注既可使用确定的自定义下一帧，又不会把任意未知未来序列当作可完整预测。

[document-footnote-story-flow.ts](../../packages/office-studio/src/features/document/layout/document-footnote-story-flow.ts) 抽取真正共用的 `publishDocumentFootnoteStoryPages`：完整story stream与由普通模式切入的story后缀使用同一真实usedHeight、最小正文预留、pageBottom/beneathText放置、坐标平移、clip、note/decoration发布和来源集合。普通前缀仅发布已提交bounded帧，story后缀仅发布其实际物理页；包含只有装饰的页面，避免重复发布和漏掉装饰预留。该抽取保持既有故事实现的算法，没有新增第二套发布公式。

#### 草稿、静态证据与剩余范围

新增 [document-footnote-custom-frame.contract.test.js](../../packages/office-studio/tests/document-footnote-custom-frame.contract.test.js) **11个未运行契约草稿**：未知第一窄续页切换；后续才变窄；仅预测第三页时不提前改变第二页模式；prepared模式预览无提交；模式切换后旧frame稳定；显式纯自定义物理页预览与真实提交一致；短注释不创建未来页；奇偶空白只提交一次且无注释输出；实际跨界note拥有装饰；重新变宽后仍只走一次故事发布；beneathText和多栏注释的共享发布。草稿检查外部provider严格递增且每个实际页仅提交一次、完整UTF16源区间、完整装饰故事、owner、预留和页内几何，不以接口存在或diagnostic替代正文输出。

仍未完成：超页装饰故事状态机本身的纯目的帧预览；根据目的页最终note/story位置回退已提交的上一片段以获得精确Office尾孤行效果；动态脚注容量改变正文后的联合回溯；浮动对象反向影响及数学/SDT/drawing/手动break组合优先级。自定义provider本身抛错或违反物理索引/页预算时仍传递真实错误，本节未增加外部副作用回滚承诺。所有新增功能保持**未验收**，未运行测试、类型检查、构建、Rust/WASM、浏览器、Office往返或性能基准。

本批实际只读静态结果：**5个TS/JS语法文件、42个相对引用、5个本节本地证据链接均零失败**；11个新契约声明已按文本计数，涉及tracked文件的 `git diff --check` 及1个新增文件的行尾空白检查通过。未运行测试、类型检查、构建或其他运行时验证。

其中超页注释故事的纯预测及确定目的位置驱动的源切点调整，在[后续纯故事试排补充](#doc-02-note-story-preview-2026-12-04)接入；未知帧、父栏候选cursor尚未提交和正文容量联合回溯仍保留未完成状态。

<a id="doc-02-note-story-preview-2026-12-04"></a>

### 2026-12-04 超页注释故事的纯目的帧试排与候选源切点（未验收）

本节只推进既有Docs布局缺口，未重新清点UI或全量扫描Univer。常驻、扩展、溢出、上下文入口新增均0；模型、作者字段、保存格式、Facade、命令/历史和Worker/WASM ABI不变。生产修改仍在原Docs布局计算域，试排不是第二套文档引擎。

#### 定点ONLYOFFICE依据与边界

固定 `onlyoffice-web-comp` 提交、SDK 9.4.0 build129、hash及许可证沿用前文。本批定点复查 `sdk-all.js` 的 `RG`、自由函数 `oaa`、`XG` 和 `Xd.H7b`：`RG` 将实际行底 `Ua[ib].ga + Xb[da].Xa` 交给 `oaa`；后者以真实剩余高度布局分隔和各footnote片段，保留未完成续段，特定首注释不可放条件返回false；`XG` 可调用 `Xd.H7b(a,b-1)` 记录段落/行回退。`Xd.H7b` 对应记录 `s4c/CLd` 的状态对象，不是同名 `y.H7b=function(a)` 段落属性setter。可复查字符串偏移分别为 `RG` 5390612、调用点5401650、`oaa` 6563088、`XG` 5406534、回退状态对象5570685；偏移仅用于该固定文件。

这些证据说明目的位置不能只由固定separator高度推断，候选行底与实际注释故事进展会影响结果。本批采用本项目相同块内核作派生试排，先在源切点提交前判断可确定的目的位置；未声称等价实现了SDK全部已提交内容回退或note/body联合布局状态。

#### 本地生产协议与接入

[document-section-flow.ts](../../packages/office-studio/src/features/document/layout/document-section-flow.ts) 增加内部 `DocumentFlowTransitionRequest`（候选cursor、afterContent）、显式 `previewNextFrame` 及私有派生 `createPreviewBranch`。试排复制当前物理框、实际栏宽/间距、已用高度、候选cursor、inset、已知预留、页码/fragment和障碍归属到独立flow；未来页仅经过纯provider，不触达实际 `pageFrame` 或原flow的提交钩子。最多探索64个未来帧，缺少纯帧或超过试排预算抛内部未确定信号；真正布局仍按原40000页预算继续。普通几何错误继续传播，未将错误一概吞成“未确定”。

新的 `physicalPagePreviewSequence` 为连续虚拟页保存私有前驱，既可构造普通正文页，也可逐个请求显式纯自定义帧；已有物理页只读复用。该序列同样限制64个新增页，包含奇偶空白，避免为了跳过空白无限投机。当前单页 `previewPhysicalPage` 契约继续保留。若auxiliary预测之外还有未建模的外部page-start/overflow钩子，或options预测之外还有未知auxiliary钩子，`nextParagraphFrame` 保持未确定，不能绕过另一层宿主。

[document-note-frame-provider.ts](../../packages/office-studio/src/features/document/layout/document-note-frame-provider.ts) 增加真正使用的 `previewSequence`：复制局部索引/已提交frame映射，推进仅属于该次试排的物理页前驱，复用同一frame builder与奇偶空白选择。试排中的局部页2不会变成live provider的已提交前驱；实际note frames、正文pages和模式状态不被预测登记。

[document-note-story-pagination.ts](../../packages/office-studio/src/features/document/layout/document-note-story-pagination.ts) 在纯分支运行同一 `beforePageOverflow/onPageStart` 状态机及真实notice/continuationSeparator追加。当前已提交raw note继续作为正文进展依据；仅对候选切点的当前页记录“该切点将输出正文”的派生假设，不向live结果插入伪行。afterContent=false的整段移动不会凭空触发notice。装饰自身正在输出时不递归预测；装饰恰好结束在栏底时，试排继续到下一可用帧，不在纯装饰页重复分隔。其notice页、分隔类型、临时输出全部留在试排实例。

[document-footnote-story-flow.ts](../../packages/office-studio/src/features/document/layout/document-footnote-story-flow.ts) 将脚注装饰begin/end auxiliary包裹抽成实际共用的 `appendFootnoteStoryDecoration`；完整脚注故事与试排调用相同入口。完整story stream挂接纯页序列及目的帧预测。[document-footnote-layout.ts](../../packages/office-studio/src/features/document/layout/document-footnote-layout.ts) 在未知目的帧触发实际story切换后也安装同一预测能力；尚未切换时保持前批有界规则。试排输出使用新建的临时layout，不进入真正注释内容、装饰和预留集合。

[document-endnote-layout.ts](../../packages/office-studio/src/features/document/layout/document-endnote-layout.ts) 在原完整故事模式及动态切换后的auxiliary segment挂接相同纯状态机，保留当前source note ID。候选分支只复用只读prefix/reservedBottom语义和实际story append，不复制实际publication数组。

[document-paragraph-widow-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-widow-layout.ts) 将每个候选源切点的真实物理行占高累计成结束cursor，再请求完整故事之后的目的page/column/cursor/高度。回退源行后会重新试排，因为notice在原页还剩多少位置可能改变它跨几页、separator最终落在哪个宽度。确定目的帧后仍以真实UTF16后缀、原生产行wrapper与至多两行判断尾孤行；整段移动另用原cursor和afterContent=false，段前规则按其实际目的帧重算。某个候选在目的帧放不下时，不再假定更早切点必然同样放不下；动态位置可继续寻找。未知试排结果回到已有有限分页，不把未知当作0高度或无装饰。

[document-paragraph-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-layout.ts) 对有状态目的位置采用逐候选计划，不能缓存一个与结束Y无关的未来帧。源切点在当前帧首行发布前确定，真实append仅提交选中的行，因此已确定路径无需重放外部provider或撤回已发布前段。所有实际字形、浮动owner和source cursor仍由原布局输出。[document-structural-layout.ts](../../packages/office-studio/src/features/document/layout/document-structural-layout.ts) 在独立子栏尚未把候选结束Y提交给父flow时拒绝推断父级有状态换页，已捕获帧仍可复用；该嵌套协议未完成，不能用父栏旧cursor假装精确预测。

#### 草稿、剩余缺口和验证状态

新增 [document-note-story-preview.contract.test.js](../../packages/office-studio/tests/document-note-story-preview.contract.test.js) **10个未运行契约草稿**：脚注/尾注超页notice及separator预测与实际目的帧一致；无正文整段移动不生成装饰；候选正文进展无伪行；候选结束Y改变目的cursor；真实宽目的页驱动源切点由5行退到2行并保持两行尾段；未知纯帧不提交外部宿主且真实分页可继续；64帧预算；note虚拟前驱不进入live provider；物理序列不越过未知钩子；auxiliary预测不绕过其他外部钩子。草稿比较完整源文本、几何、fragment、预留高度、输出数组及实际提交次数，而非仅比配置结构。

仍未完成：未知纯帧或预测预算外的真实目的位置出现后，回退已经提交的前段；正的剩余高度不足以放下实际首行时，首行度量与下一实际目的帧的进一步联动；独立子栏结束Y向父故事预测的完整协议；动态脚注容量与正文位置的联合回溯（现有正文/注释64轮派生固定点仍保留，未改写为已完全解决）；浮动对象反向影响及数学/SDT/drawing/手动break组合优先级。纯试排增加额外布局工作，尚无同数据集性能实测，不声称性能已优化或达标。全部新增行为保持**未验收**，未运行测试、类型检查、构建、Rust/WASM、dev、浏览器、Office往返或性能基准。

本批实际只读静态结果：**10个TS/JS语法文件、94个相对引用、10个本节本地证据链接均零失败**；10个新契约声明已按文本计数，涉及tracked文件的 `git diff --check` 及1个新增文件的行尾空白检查通过。未运行测试、类型检查、构建或其他运行时验证。

其中“目的帧剩余高度为正但不足实际首行”的后续推进，已在[首行占高补充](#doc-02-note-opening-preview-2026-12-04)接入；未知帧后的已提交内容回退及正文容量联合回溯仍保留。

<a id="doc-02-note-opening-preview-2026-12-04"></a>

### 2026-12-04 注释故事目的帧首行不足的继续推进（未验收）

本节沿用前节固定ONLYOFFICE `RG → oaa → XG` 的实际行底/剩余容量依据及文件来源记录，不重新扫描上游。已确认本地触发是：分隔故事结束后尚余10px，下一注释实际行需要20px；前批纯试排只跳过剩余0px的帧，会把10px帧当作最终目的位置。实际行输出会继续换栏/换页，因此上一片段的尾孤行判断可能使用了错误的栏宽和目的行数。

修改仍限Docs布局计算与草稿/证据。无新UI入口、作者字段、持久化、Facade、命令/历史或Worker/WASM ABI；没有引入另一套行测量或注释状态机。

#### 实际生产修改

[document-note-story-pagination.ts](../../packages/office-studio/src/features/document/layout/document-note-story-pagination.ts) 的纯故事目的帧增加内部 `advanceForOpening(height)`。它仅持有该次预测的私有flow；首行占高不足时只前进一帧，再返回新几何，由调用方按实际新宽度/对象高度重测。装饰自身没有产生note正文进展，因此继续经过纯装饰页时不会重复notice/continuationSeparator。每个预测帧缓存其后继，同一高度或另一超出当前余量的高度重复请求不会重复推进虚拟provider；仍能用较小高度读取原帧。函数不序列化、不发布到layout/model，并不提供修改live flow的接口。

未知下一纯帧或超过原试排预算返回undefined，缓存该次未确定结果；真实生产provider、注释行、装饰数组及notice/separator集合都不被预测修改。非法的非正、非有限首行占高直接拒绝，不能借由NaN跳过容量判断。非预期的真实几何错误仍传递，不一概吞掉。

[document-section-flow.ts](../../packages/office-studio/src/features/document/layout/document-section-flow.ts) 抽取原 `ensureRoom` 的完整空栏超高行阈值为只读 `oversizedRowThreshold`，真实布局与预测共用同一条件：有正栏容量、真实column-start、物理内容区顶部、去除已知prefix后等于整页可用高度，且行高确实超过该阈值。超过整页容量的不可拆行在完整空栏上仍允许一次放置，不因预测追求“必须装下”而无限创建虚拟页；部分空栏、装饰之后的余量和脚注正文预留造成的受限栏不能被误当作完整空栏。真实 `ensureRoom` 行为保持原条件，复用的目的在于避免两处各写一种超高规则。

[document-paragraph-widow-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-widow-layout.ts) 在每个候选切点先通过已有生产行wrapper获得真正首行高度，包含有效首段前量、边框leading、内联对象/字体高度与环绕产生的垂直避让。若首行比当前目的余量高且该目的帧提供纯后继，则继续推进并从**同一UTF16源起点**在新栏宽、fullContentHeight、cursor和障碍上重新测量；整段移动同时重算目的段前与未提交浮动锚点。不会沿用旧宽度的行高或偷偷消费源字符。

最终可放首行的目的帧进入原真实后缀两行判断，因而“80px来源栏尾部在装饰10px余量后实际到达200px页”能够在上一帧发布前退源切点，避免把最终只有一行的尾段漏判。途中每次虚拟推进协作让出；后续候选仍保留各自独立的故事试排。若完整空栏允许超高行一次放置，则停止推进并保留有限分页，不将它误判成可容纳两行的正常尾段。

#### 草稿、范围和状态

新增 [document-note-opening-preview.contract.test.js](../../packages/office-studio/tests/document-note-opening-preview.contract.test.js) **9个未运行契约草稿**：脚注/尾注10px余量继续到20px首行且无重复装饰；10px行恰好容纳；实际200px终点将原5行切点退到4行并留下两行尾段；每帧后继缓存且原快照仍能回答小高度请求；余量之后未知帧不提交宿主且真实分页继续；150px不可拆行在100px完整空栏只放置一次；非法首行高度；推进后更宽行包含较大字体时重测实际行高；UTF16代理对与硬换行来源连续。草稿断言真实源文本、位置、页数、外部provider提交序列和状态不变，不以接口存在替代生产行为。

仍未完成：纯provider未知或预算外目标实际出现后回退已提交前段；首行能放下但尾部间距、两行opening、其他note页下限或后继keep联合要求继续移动时的完整目的联动；独立子栏候选结束Y向父故事的完整协议；动态正文/脚注容量联合回溯；浮动对象反向作用与数学/SDT/drawing/手动break组合优先级。新增继续预测会增加测量次数，尚无同数据集性能实测，不声称性能达标。所有新增行为保持**未验收**；未运行测试、类型检查、构建、Rust/WASM、dev、浏览器、Office往返或性能基准。

本批实际只读静态结果：**4个TS/JS语法文件、30个相对引用、4个本节本地证据链接均零失败**；9个新契约声明已按文本计数，涉及tracked文件的 `git diff --check` 及1个新增文件的行尾空白检查通过。未运行测试、类型检查、构建或其他运行时验证。

其中首行可放但两行opening、完整尾部、当前后缀note floor及可行keep要求继续推进的确定场景，在[后续联合要求补充](#doc-02-note-joint-requirement-2026-12-04)实现；未知目的帧后的已提交内容回退、后继自身note floor与全链联合回溯仍保留。

<a id="doc-02-note-joint-requirement-2026-12-04"></a>

### 2026-12-04 注释目的帧的两行开头、尾部、引用页下限与keep联合要求（未验收）

本节继续前批剩余的确定性目的帧条件，依据仍是固定SDK `RG/oaa/XG` 的实际行底、剩余注释容量和可回退源行记录，来源/版本/hash见前节，不重新扫描上游。本地此前只用第一行高度决定是否推进；例如30px剩余空间能放20px第一行，却放不下两个20px行，或单个20px最终行及15px尾部。引用页下限也可能要求跳过一个有足够高度的页。只判断首行容量会让目的行数与实际源放置分离。

无新增UI入口、公共Facade、模型字段、作者序列化或Worker/WASM ABI；新增内部要求由原Docs布局域消费，不绕过权限或修改源作者属性。

#### 生产实现与复用

[document-section-flow.ts](../../packages/office-studio/src/features/document/layout/document-section-flow.ts) 的派生目的帧增加内部 `advanceForRequirement({height,referenceFloor,keepTogether})`，原 `advanceForOpening` 保留并转发单行要求。高度和引用页下限分别校验有限正数/非负安全整数。[document-note-story-pagination.ts](../../packages/office-studio/src/features/document/layout/document-note-story-pagination.ts) 把页下限置于容量条件之前：即使当前帧装得下，未到引用所属物理页也继续推进；每次只前进一个真实虚拟帧，再由调用方重测新宽度，仍复用前批后继缓存、64帧预算和纯装饰页不重复notice的状态机。

[document-pagination-rules.ts](../../packages/office-studio/src/features/document/layout/document-pagination-rules.ts) 抽取实际keep规则为 `documentKeepContentRequirement`：可行组合保留全高；超出整页组合先到完整栏再放宽；带固定宿主顶部空间且无法通过同样的新空页解决的组合不无限推迟。真实flow的 `keepContentTogether` 与纯目的帧使用同一函数，完整空栏超高行条件仍来自前批同一阈值。抽取未改变原实际keep语义，避免预测另写一套更强的永久不放置要求。

[document-paragraph-widow-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-widow-layout.ts) 对每个候选后缀最多探测两行，保留容量以外的第二物理行以判断“第一行可放、两行开头不可放”。使用现有 `planDocumentParagraphFragment` 计算目的opening要求，停用只按当前宽度推断的尾孤行回退；完整后缀把目的尾部一并加入。如果前两行高度在整页内可行，二者中较大的note floor按真实生产两行opening规则一起约束；整段未发布移动且启用keepLines/keepNext时，使用完整可行组合和相关引用页下限。每次推进仍从同一UTF16边界重包，不将虚拟行输出到结果中。

完整后缀的尾部预留不再沿用来源栏的固定数值。[document-paragraph-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-layout.ts) 将原尾部回调扩为可选目的帧参数，真实布局调用保持原形式；[document-block-layout.ts](../../packages/office-studio/src/features/document/layout/document-block-layout.ts) 在预测时用目的cursor＋实际后缀高度计算后继起点，保留原endInset、border trailing和tailRoom的组合规则。目的计算不写来源栏缓存，避免相同Y但不同物理栏共享错误结果。

[document-pagination-layout.ts](../../packages/office-studio/src/features/document/layout/document-pagination-layout.ts) 的 `documentParagraphSuccessorHeight` 支持可选目的page/column/location/fullContentHeight：后继段落在实际目的宽度重包，keepLines可行性、widow两行opening、前后间距和边框沿原公式；后继自带浮动对象使用目的锚点，环绕合并目的已有障碍，整段移动的未提交前驱障碍也通过派生frame参与测量。表格后继同样以目的宽度和最大对象高度调用现有table measurement/opening。此处修正的是已确认的来源宽度误复用，不把后继所有引用页下限或任意长keep全链回溯声明完成。

确定目的帧上的“完整尾行＋尾部”或两行opening不能放时，纯分支继续到下一可行帧，其实际宽度与剩余高度参与来源切点回退。来源行仍在当前片段首行发布前确定，避免通过外部provider重放来制造已提交回退；真正未知目的帧出现后的撤回/重排仍未实现。

#### 草稿、静态与剩余范围

[document-note-opening-preview.contract.test.js](../../packages/office-studio/tests/document-note-opening-preview.contract.test.js) 本批新增**9个未运行契约草稿**，该文件由9个增至**18个声明**：两行及尾部要求推进与真实ensureRoom一致；note floor与真实advanceToPage一致；keepNext后继80px/200px的80px/40px高度差及实际放置；完整尾部使原5行切点退到4行并保留两行尾段；超高keep到完整栏后有限放宽；表格后继目的宽度；多次虚拟页下限推进无副作用；真实引用glyph在后缀中保留物理页下限与连续源范围；非法note floor不推进。原9个首行不足、UTF16、超高行和未知后继草稿保留。草稿仅落盘，未执行。

仍未完成：未知纯帧/预算外目标实际出现后已提交前段的撤回与回放；后继自身note floor与多成员keep链的联合目的约束；目的两行之后还有内容时涉及页末再次断开的完整固定点；独立子栏候选结束Y与父故事预测协议；动态正文/脚注容量联合回溯；浮动对象反向作用及数学/SDT/drawing/手动break全部优先级。预测新增重测次数，尚无同数据集性能证据，不声称性能优化或达标。全部新增行为保持**未验收**，未运行测试、类型检查、构建、Rust/WASM、dev、浏览器、Office往返或性能基准。

本批实际只读静态结果：**8个TS/JS语法文件、83个相对引用、8个本节本地证据链接均零失败**；关联草稿文件18个声明（本批新增9个）已按文本计数，涉及tracked文件的 `git diff --check` 及1个尚未tracked草稿文件的行尾空白检查通过。未运行测试、类型检查、构建或其他运行时验证。

<a id="doc-02-note-chain-fragments-2026-12-04"></a>

### 2026-12-04 后继引用页下限、完整可行 keep 链和连续目的片段合批（未验收）

本批合并前节三个确定性缺口：后继自身 note reference floor 丢失、多成员 keepNext 尾部只算直接后继、目的页只看最初两行而漏掉后续再次分段。沿用前文固定 ONLYOFFICE `RG → oaa → XG` 的实际行底、注释剩余容量与源行回退证据，以及 `vs/Fwc` 的 keep 链回退记录；版本、源码路径、hash 和许可记录不变，不重新扫描 Univer 或 SDK。算法独立适配现有模型与行测量，不引入另一套排版权威。没有新增 UI、Facade、作者字段、内容历史或 Worker/WASM ABI。

#### 共享约束及真实生产放置

[document-pagination-layout.ts](../../packages/office-studio/src/features/document/layout/document-pagination-layout.ts) 新增内部 `documentParagraphSuccessorRequirement`，同时返回高度和引用页下限。初始 keep 预检与末片段后继使用同一 `measureKeepChainSteps`：累计所有可容纳的链接成员，最后无链接成员按 keepLines 或 widow opening 规则测量；每个成员使用实际目的宽度、Y、fullContentHeight、已有障碍和该成员自己的浮动对象。后续成员继承前面成员的浮动障碍。表格通过现有 table measurement/opening 计入首个真实可见片段及其引用 glyph 页下限。显式 break 和 pageBreakBefore 截断链。完整链超出物理容量时放宽为直接后继可行 keep/opening，并保留原邻接边框上下文；不把已放宽的远端引用强拉到开头。数字高度接口保留为内部便利包装。

[document-block-layout.ts](../../packages/office-studio/src/features/document/layout/document-block-layout.ts) 将上述结构化结果与 endInset、border trailing、tailRoom 合并后传入现有段落布局；目的帧测量不污染实际栏缓存。[document-paragraph-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-layout.ts) 在整段 keep、普通末段、实际环绕行和嵌入行放置前消费后继 referenceFloor，页位置变化后重新度量。可行的最后一行与后继共同受物理页下限约束；前两行受同一页下限时仍按现有 widow opening 一起移动。无环绕完整段落的自有引用也从真实 glyph 汇总，不能写成固定0。以上不是只返回预览数据，真实 append 路径已接入。

#### 多目的帧路线与回传约束

[document-section-flow.ts](../../packages/office-studio/src/features/document/layout/document-section-flow.ts) 的派生帧增加 `nextAfterContent(height)`，0表示尚未放置源内容的移动，正值表示候选片段实际占高。每个候选保存有限的占高路线，重新从原始纯分支重放到目的帧；候选之间不共享已消费 cursor 或装饰状态，旧快照仍可回答较小要求，同路线结果缓存。功能以不可枚举内部能力挂在几何快照上，不进入序列化 DTO。普通分页、同页多栏和注释故事共用此协议；遇到未托管外部钩子仍只返回可确定的同页下一栏或 unknown，不调用实际 page provider。保留64个未来帧预算和超高行有限进展规则。

[document-note-story-pagination.ts](../../packages/office-studio/src/features/document/layout/document-note-story-pagination.ts) 通过上述路线使用同一个真实装饰状态机，只在正占高候选已放置后标记该物理页有 note 内容。每个目的片段都能按其结束Y触发 notice/continuationSeparator，纯装饰页不会凭空生成正文进展；真实 note 行、装饰结果和宿主提交序列不被试排发布。

[document-paragraph-widow-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-widow-layout.ts) 不再固定只测两个目的行。每帧使用真实 source offset、宽度、实际行高及障碍测至容量加两个越界物理行，再用同一 fragment planner 决定可放片段。保留实际 note floors、多范围行例外和完整后缀尾部要求；之后通过 `nextAfterContent` 继续预测真正剩余来源。后续孤行无法在本帧通过退行或可容纳的整段移动解决时，显式将未解决约束返回上层候选，允许原始切点继续退行。中间栏与来源同宽但更后面改变宽度的场景也进入该路径，不能因第一目的栏宽度相同就略过。每次调用设256次测量候选预算；预算耗尽或未知纯帧返回已有有限分页，不把未定结果记为完整支持。

#### 草稿与待验收范围

[document-note-opening-preview.contract.test.js](../../packages/office-studio/tests/document-note-opening-preview.contract.test.js) 新增12个未运行草稿，由18增至30个声明：可行多成员链和终端引用实际同页；超高前驱末段与后继引用；表格首片段引用；三种显式 break 与 pageBreakBefore 截断；超高链不传播远端引用；各成员目的障碍；多个目的帧重复装饰与实际几何；不同占高候选隔离；未知下一帧/非法占高；长 UTF16 文本多次宽度变化无重复丢失；后续未解决孤行跨两行中间帧回传；中间成员自有 float 延续到后继且不发布图片。

[document-paragraph-destination-widow.contract.test.js](../../packages/office-studio/tests/document-paragraph-destination-widow.contract.test.js) 新增2个未运行草稿，由12增至14个声明：80→80→320多栏中后续单行约束回传到原始5行切点，使原始片段保留4行并在末栏留两行；普通多栏候选路线不改变实际 usedHeight/cursor，几何与真实前进一致。

仍未完成：未知纯帧或64帧/256候选预算之外目的位置实际出现后的已提交内容撤回/重放；独立子栏候选结束Y与父故事完整协议；正文/脚注动态容量联合回溯（原64轮派生固定点仍保留）；浮动反向影响及数学/SDT/drawing/手动break完整优先级。重复纯路线及更深后缀测量会增加计算，尚无同数据集性能实测，不声称性能优化或达标。所有新增行为保持**未验收**，草稿未运行，未执行类型检查、前端构建、Rust/WASM、dev、浏览器、Office往返或基准。

本批实际只读静态结果：**8个TS/JS语法文件、87个相对引用、8个本节本地证据链接均零失败**；两份草稿分别30和14个声明，本批合计新增14个；涉及文件 `git diff --check` 与草稿行尾空白检查通过。以上仅语法/引用/链接/文本计数，没有执行测试或类型检查。

<a id="doc-02-column-parent-replay-2026-12-04"></a>

### 2026-12-04 独立子栏父故事候选位置与未知目的帧段落回退合批（未验收）

本批接续前节已记录的子栏候选结束Y缺失和未知目的帧出现后的前段回退，沿用固定 SDK `RG/oaa/XG` 的实际行底、注释装饰和源行撤回依据，不重新扫描上游。额外确认本地实际错误：独立子栏通过父 provider 换页时，父 flow.cursor 可能仍停在该结构行顶部；续页提示因此使用了旧Y。后排兄弟栏还可能继续使用先排栏已触发全宽 notice 的区域。上述行为在同一布局域修正，不添加 UI、命令、Facade、模型字段或 Worker/WASM ABI。

#### 内部回退事务和已提交目的帧

[document-section-flow.ts](../../packages/office-studio/src/features/document/layout/document-section-flow.ts) 增加派生 `checkpoint()`，保存当前页/节/栏的对象身份与几何、光标/编号/边界、已占用状态、内边距和障碍。已有页不复制 glyph 或作者模型；恢复后复用原当前页和栏对象。任何 beforePageOverflow/onPageStart 或父级重接钩子必须显式提供 checkpoint；未知外部钩子不被擅自重放。显式拒绝检查点的 bounded-to-story 切换也不被当作可恢复。

实际 page provider 首次提交的局部帧单独保留，纯目的帧预测优先读取同节已提交帧。恢复后同编号/同节/同奇偶状态重用该帧，不再次调用外部 pageFrame。内部 replayPageFrame 仅用于恢复独立子栏与受控父流的归属关系，父流仍使用自身已提交帧缓存。未知预览与新帧发现分别计数，重排只有获得了新真实几何时才能继续；纯预测仍遵守既有帧/候选预算。

[document-layout-checkpoint.ts](../../packages/office-studio/src/features/document/layout/document-layout-checkpoint.ts) 保留派生输出数组身份和追加前长度，覆盖行、单元格、图片、分隔线、标题、表格/容器/结构来源、注释内容/装饰及诊断。恢复截断本轮追加，新增的可选数组恢复为原未定义状态，不复制已有字形。该工具只适用于当前 append 路径，不宣称能够撤销任意已发布结果的原地编辑。

[document-block-layout.ts](../../packages/office-studio/src/features/document/layout/document-block-layout.ts) 在可发现 provider 帧且启用 widow 的段落前捕获上述事务。首次真实跨页完成后，如果本轮遇过未知预测且获得新目的帧，恢复该段落的派生输出和流，从原 UTF16 continuation 重排，实际已提交目的几何使前段切点可重新决定。每轮必须发现新帧，最多64轮；不重复作者命令或内容历史。段落内部异常恢复受控派生状态后继续抛出原错误。来源段前/尾部栏缓存一起清空，避免恢复后沿用另一帧的测量。

[document-note-story-pagination.ts](../../packages/office-studio/src/features/document/layout/document-note-story-pagination.ts) 的检查点同时恢复 noticePages、separatorKinds、pending/assumed content 和装饰输出，避免保留失败候选的 notice 或重复 separator。[document-footnote-story-flow.ts](../../packages/office-studio/src/features/document/layout/document-footnote-story-flow.ts) 的完整脚注故事、[document-footnote-layout.ts](../../packages/office-studio/src/features/document/layout/document-footnote-layout.ts) 已完成动态切换后的故事，以及 [document-endnote-layout.ts](../../packages/office-studio/src/features/document/layout/document-endnote-layout.ts) 完整/已切换尾注故事均接入。尚未切换的有界故事没有伪造 checkpoint，模式切换前后整体回退仍列为缺口。

#### 子栏与父故事的真实/预测联动

[document-structural-layout.ts](../../packages/office-studio/src/features/document/layout/document-structural-layout.ts) 在子栏真实溢出前将候选结束Y同步到当前父帧，并考虑该帧已布局兄弟栏的占高。纯预测携带同一候选Y和 afterContent 到父故事，再将父目的页、cursor、剩余高度与障碍投影为当前独立栏的宽度和水平padding；后继 advanceForRequirement/nextAfterContent 同样沿父路线逐帧转换。嵌套独立栏按相同协议逐级传递，而不是用父栏旧光标推断。

多个子栏局部帧可映射到同一物理页的不同父栏，继续以局部页对象位置定位，不按重复物理页号推断。真实全宽故事 notice 关闭该父结构行时记录 contentBottom；后排兄弟栏沿同一正文截止位置续排，避免与已发布 notice 重叠。子段落回退同时恢复父受控流和该结构行 frames/endings/contentEnds 映射，重接已分配父帧后再按新候选Y真实放置装饰。既有块最小高度、容器输出和最终编辑地址仍走原生产布局。

#### 草稿、剩余问题与验收状态

新增 [document-column-parent-replay.contract.test.js](../../packages/office-studio/tests/document-column-parent-replay.contract.test.js) **14个未运行契约草稿**：未知宽目的页把5行前段回退为4行且provider只提交一次；检查点保留实际对象身份；追加数组/可选字段恢复；未托管外部钩子拒绝回放；UTF16多帧与尾部预留对比已知纯provider；标题和浮动对象无重复；脚注/尾注装饰回退；子栏真实/候选结束Y；未知子栏父装饰和地址恢复；嵌套双层传递；同物理页不同父栏；兄弟栏与全宽notice不重叠；provider异常恢复；无需跨页的子栏不额外分配。草稿比较源文本、实际几何、装饰集合、对象身份和provider提交序列，未运行。

仍未完成：有界故事尚未切换时发生模式改变的整体回退；未提供显式检查点的外部钩子和任意宿主副作用；外部提供者已经分配但最终重排不再使用的物理页资源回收；超过64重排轮或原64帧/256候选预测预算的任意长距离回溯；多个兄弟栏与全宽notice位置的全局最紧凑固定点（本批按已提交共享截止位置保证不重叠）；正文/脚注容量联合回溯；浮动反向影响及数学/SDT/drawing/手动break完整优先级。新增缓存/恢复/重测的性能与内存尚无实测，不声称已优化。全部新增行为保持**未验收**，未执行测试、类型检查、构建、Rust/WASM、dev、浏览器、Office往返或基准。

本批实际只读静态结果：**9个TS/JS语法文件、87个相对引用、9个本节本地证据链接均零失败**；新草稿14个声明，涉及tracked文件 `git diff --check` 和2个新增文件的行尾空白检查通过。证据文本无编码替换异常。以上仅静态语法/引用/文本检查，不是类型检查或运行验收。

<a id="doc-02-note-mode-replay-2026-12-04"></a>

### 2026-12-04 有界注释切换故事分页的事务闭合与空尾页收尾（未验收）

本批处理前节明确保留的模式切换整体回退和项目内未使用尾页。沿用固定 ONLYOFFICE `RG/oaa/XG` 的实际剩余容量、注释故事和源行回退依据，以及已有源码/许可证记录，不重新扫描上游。确认本地原动态切换直接改写 hook，回退到前段时无法同时还原模式与回调；只恢复cursor和输出不足。另有纯序列遇窄页激活故事后又遇宽页时，若继续使用live尚未切换的模式，会生成错误的有界几何。这些均在现有布局服务修正，无UI、命令、Facade、作者模型或Worker/WASM ABI变更。

#### 真实页首规则与纯模式隔离

[document-footnote-layout.ts](../../packages/office-studio/src/features/document/layout/document-footnote-layout.ts) 将有界→故事激活改为稳定 beforePageOverflow/onPageStart/previewNextFrame 钩子；provider只准备几何，不再在读取过程中改写回调。帧携带内部 noteStory 标志，真实进入帧后按该标志激活正确 separator 或 continuationSeparator。检查点从有界阶段开始就恢复 firstPage 与同一注释分页状态机、装饰输出，因此未知目的几何首次提交后，整个当前段落可退回切换前重新确定源切点。后继已提交帧仍复用原几何，重新进入时会再次正确激活模式。

脚注纯 page sequence 自己记住模式是否已激活；后续宽页仍按故事容量准备，不能回落到live旧的有界模式。纯预览不改变真实 firstPage、provider索引/frames、装饰数组或外部页面分配。初始有界页和切换后的完整故事仍使用原共享 publication，避免同页重复输出固定分隔和故事分隔。

[document-endnote-layout.ts](../../packages/office-studio/src/features/document/layout/document-endnote-layout.ts) 同样使用稳定钩子，检查点一起恢复 storyStartPage、prefix高度映射、separatorPages和分页装饰状态。纯有界页首只消费真实测得的prefix；切换时创建与实际路径一致的全宽auxiliary section，再由原生产块布局展开超页分隔故事。原本通过未知prefix终止预测的已知目的页，现在可以跟随确定的模式转换；真正未知provider仍返回未知并使用前批受控回退。

[document-note-story-pagination.ts](../../packages/office-studio/src/features/document/layout/document-note-story-pagination.ts) 纯预览支持内部 `DocumentNoteStoryPreviewMode`，每个候选独立持有 active 状态、页首激活、bounded prefix和可选全宽section切换。已激活路径继续运行同一 beforePageOverflow/onPageStart 状态机；仅有候选正文进展才产生notice，不把模式切换本身当作note正文。各候选的auxiliary prefix/reservedBottom闭包同样独立，不读取被另一个候选修改的模式。

[document-section-flow.ts](../../packages/office-studio/src/features/document/layout/document-section-flow.ts) 增加帧内部 noteStory 读取及纯 replay auxiliary 几何覆盖。已提交目的帧被复用时，纯序列仍观察该前驱，使模式状态不会跳过窄页；几何本身继续优先采用已提交版本。相关类型只用于派生布局，不进入作者快照或公共Facade。

#### 项目尾页收尾及外部资源边界

同一flow增加 `auxiliaryPageFinalizer()`，在注释处理前记录原正文页数和活动位置，完成后从尾部移除本次新增且未在最终reservation中使用、未被正文/障碍占用、section占高为0的项目页。原有空页、已占用页、真实注释或装饰使用页均保留。全部新增页都被移除时恢复原正文page/column对象与cursor；保留部分新页时恢复最后实际保留帧的编号和位置。

外部provider已经发生的分配不伪造撤销：其几何仍在受控缓存中，后续实际追加或纯物理页序列复用，避免重复调用pageFrame。脚注完整故事与混合有界/故事路径都在最终reservation汇总后调用收尾。这闭合项目内无用途空尾页的呈现和状态，不宣称能释放外部服务未提供释放协议的资源。

#### 草稿与剩余范围

新增 [document-note-mode-replay.contract.test.js](../../packages/office-studio/tests/document-note-mode-replay.contract.test.js) **12个未运行契约草稿**：真实脚注/尾注未知模式切换对比纯provider完整几何；窄→宽后模式不回落；短note的推测激活无live副作用；后来note拥有分隔故事；独立子栏和多栏footnote模式回退；checkpoint保留noteStory元数据；空尾页恢复原正文cursor；保留实际使用页；不移除已占用或原有空页；回收后保留帧可被纯序列和真实追加复用。草稿核对源UTF16覆盖、分隔输出和外部分配序列，未执行。

[document-note-dynamic-decoration.contract.test.js](../../packages/office-studio/tests/document-note-dynamic-decoration.contract.test.js) 更新一个既有草稿：已知有界→故事目的帧现在应可被纯预测解析，继续要求不发布装饰或增加物理页；不再以此前的“返回undefined”作为预期行为。

仍未完成：未托管外部钩子的任意副作用回退与外部分配资源释放协议；超过64重排轮或原64帧/256候选预算的任意长距离回溯；多个独立兄弟栏与全宽notice的全局最紧凑固定点；正文/脚注动态容量联合回溯（仍为原64轮派生固定点）；跨段落/表格/结构行的任意已提交链整体回退；浮动反向影响及数学/SDT/drawing/手动break完整优先级。缓存、重测和恢复的性能/内存尚无同数据集实测，不声称优化或达标。全部行为保持**未验收**；未执行测试、类型检查、构建、Rust/WASM、dev、浏览器、Office往返或基准。

本批实际只读静态结果：**6个TS/JS语法文件、56个相对引用、6个本节本地证据链接均零失败**；新增草稿12个声明，涉及tracked文件的 `git diff --check` 与新增草稿行尾空白检查通过，证据文本无编码替换异常。未运行测试或类型检查。

<a id="doc-02-block-group-capacity-2026-12-04"></a>

### 2026-12-04 keep链、整表、结构行事务与重复联合容量回退（未验收）

本批基于提交 `7af7730` 继续，保留此前模式回退、帧复用和空尾页收尾；未修改共享模型或全局清单。沿用固定ONLYOFFICE `RG/oaa/XG` 源行回退和 `vs/Fwc` keep链依据，不重新扫描SDK或Univer。已确认原事务只包裹单段正文：段前/keep预检已发生，先排的keep成员、表格首片段和兄弟结构栏也可能已经输出；后继失败或新目的几何出现时只撤回最后一个段落不能恢复完整关联范围。正文/注释联合迭代则仅有64轮上限，没有识别实际重复容量状态后的源行回退。

#### 原始块区间事务

新增 [document-block-transaction.ts](../../packages/office-studio/src/features/document/layout/document-block-transaction.ts)，以原始块索引确定事务区间：相邻文本keepNext链连同直接承接表格属于一组；普通整表和结构容器各自作为完整来源事务，但仍允许内部正常跨页。pageBreakBefore、显式分页/分栏截断相邻链；分节符单独执行，嵌套分节的容器也不参与整组回放，因为分节回调/均衡可能修改此前不属于该组的几何。嵌套遍历遵守64层限制。

[document-block-layout.ts](../../packages/office-studio/src/features/document/layout/document-block-layout.ts) 将检查点上移到每组的prepareDocumentBlockPagination、ensureRoom、段前及容器内边距之前，使用前批同一flow和append输出检查点。新provider帧出现后整组从原来源重排，表格/结构不必先调用段落预览才获得回退资格；已分配帧继续复用。错误恢复整组追加的标题、图片、表格单元格/片段、容器和结构来源，再传播原错误，保留组之前已有对象身份。一次重排必须发现新实际帧，最多64轮；达到预算记录明确派生诊断，不伪报已确定最优分页。

区间执行保留完整原blocks数组和原index，段落边框邻接、编号marker、第一段/第一表continuation、最后块endInset及图片输入锚点都按原位置计算。marker和图片锚点索引每次append只建立一次，未因为拆区间而逐组重扫整个blocks。原单段内部重试移除，由外层组事务统一承担，避免前段和尾段各自恢复形成两套状态。

#### 正文与注释容量的重复状态处理

新增 [document-note-capacity.ts](../../packages/office-studio/src/features/document/layout/document-note-capacity.ts)。记录的只有引用物理页、reservation、脚注/尾注notice集合、separator类型和实际编号结果，不保留整份布局或作者模型。引用页下限变化会开启新的状态序列；未出现实际重复状态时不增加额外分页要求。

当同一页下限条件下完整状态发生循环，比较循环内真正变化的容量/notice/separator/引用页，定位受影响页上的引用，按编号源顺序选择最后一个可回退的正文引用，将其派生页下限提高一页。嵌套note引用沿现有host关系追溯到可达正文owner；没有正文owner、来源关系循环或已经达到物理页预算时保持未解决，不伪造可编辑目标。该处理不会永久扩大reservation，也不修改作者引用、note内容或编号设置。

[document-note-layout.ts](../../packages/office-studio/src/features/document/layout/document-note-layout.ts) 在原真实正文→尾注→脚注→实际引用/编号比较链上接入该回退结果，下一轮仍通过原 paragraph keep、表格切片和结构布局执行。只有原全部稳定条件满足才结束；总体64轮预算和未收敛诊断保留。该实现闭合可识别循环的源行退让，不能据此声称任意内容的全局最紧凑分页或所有容量场景都已验收。

#### 草稿和真实剩余

新增 [document-block-group-capacity.contract.test.js](../../packages/office-studio/tests/document-block-group-capacity.contract.test.js) 的**15个未运行草稿**覆盖：keep链/table分组和断点；表格provider异常撤回先排keep成员；整表重排的单元格、表头和UTF16来源；多成员链/heading去重；后排兄弟栏失败恢复整个结构行；嵌套表格/结构未知宽度；嵌套分节外部回调不重复；已有continuation不重放前缀；容量循环选择最后负责引用；非重复变化不强加页下限；页下限变化清除旧循环；notice/separator循环；嵌套引用追溯正文；无正文owner/页预算边界；真实正文、表格和长footnote每页编号的集成来源保真。

仍未完成：跨分节回调/列均衡和未托管外部副作用的整组回退；任意已提交远端组之间的全局回溯；多个独立兄弟栏与全宽notice的最紧凑固定点；非重复但超过预算的联合容量序列；复杂浮动反向影响、数学/SDT/drawing/手动break完整优先级；外部已分配资源释放协议。当前识别循环后的引用退让不证明所有Office样本位置一致，全部相关行为保持**未验收**。未运行测试、类型检查、构建、Rust/WASM、dev、浏览器、Office往返或性能基准；没有性能达标声明。

本批实际只读静态结果：**5个TS/JS语法文件、48个相对引用、5个本节本地证据链接均零失败**；新增草稿15个声明，涉及tracked文件 `git diff --check` 与3个新增文件的行尾空白检查通过，证据文本无编码替换异常。未运行测试或类型检查。

<a id="doc-02-segment-note-progress-2026-12-04"></a>

### 2026-12-04 同节远端块段回退与注释依赖进展预算（未验收）

本批继续前节原始块组和联合容量实现，沿用固定 ONLYOFFICE `RG/oaa/XG` 的源行回退、实际注释空间依据及既有来源/许可证记录，没有重新扫描 Univer 或 SDK。已确认两个本地限制：同一次 append 内先前独立块组无法在后排组发现新目的帧后重新考虑；固定64轮会截断每轮仍有新注释依赖到达的合法来源链。本批修正这些机制，不将有限回退和进展预算称为完整 Office 优先级矩阵或全局最紧凑分页。

#### 同一安全块段统一恢复

[document-block-transaction.ts](../../packages/office-studio/src/features/document/layout/document-block-transaction.ts) 在既有 keep链/整表/结构来源分组上增加连续安全块段。一个段可包含多个独立段落、完整表格和结构容器；其内部仍按原正常分页，不会因共同恢复而强制全部 keepTogether。显式分页、分栏、分节和含嵌套分节的来源组均截断回退范围；段落 pageBreakBefore 继续保留真实分页效果，不需要创建外部副作用边界。

[document-block-layout.ts](../../packages/office-studio/src/features/document/layout/document-block-layout.ts) 在该段首次预检之前取得受控flow及append输出检查点。后排独立组真实发现目的帧后，前面已追加的安全组从原始来源重新执行；后排组异常则撤回该段全部新增几何，保留更早独立append已经发布的数组和对象。已有provider帧仍复用，不重复外部分配。分节回调、列均衡和嵌套分节容器在段外执行，不能被回放重入。

同flow嵌套容器沿用外层恢复owner，避免重复建立相同事务；独立子栏flow仍保留自身受控回退，因为它可能在同一物理页切换父栏而不产生新的父provider页。每次重试仍必须发现新的真实provider帧，最多64轮。原数组索引、边框邻接、编号、continuation和最终endInset继续原路径；本批没有添加公共配置、作者模型、命令、Facade或Worker/WASM ABI。

#### 根据实际来源进展延长联合迭代

新增 [document-note-convergence.ts](../../packages/office-studio/src/features/document/layout/document-note-convergence.ts)。从现有真实引用label/host构造可达依赖：正文或story来源为根，note宿主为父；脱离来源、循环关系和linked非活动story不能获得预算。每个来源只有在自身和父来源的真实引用均到达时获得一次到达额度；其引用物理页、编号、reservation、脚注/尾注notice及separator连续相同，且本轮父来源也稳定时，再获得一次稳定额度。额度仅表示允许继续派生计算，不表示整个note故事或文档已经稳定。

基础预算64轮；每个可达来源最多增加2轮，总轮数上限4096，来源数上限250000，保留原40000物理页限制。来源首次到达/稳定的集合和上一轮紧凑状态占用与note数量成比例，不保留布局历史。持续增大的页码/引用下限、任意容量改变、失联后再次出现或曾稳定状态反复震荡都不能重新获得额度，因此允许超过64轮的依赖传播，同时不把漂移误认为无限进展。原 [document-note-capacity.ts](../../packages/office-studio/src/features/document/layout/document-note-capacity.ts) 重复容量处理仍保持独立的64份状态上限。

[document-note-layout.ts](../../packages/office-studio/src/features/document/layout/document-note-layout.ts) 将预算接入原正文、尾注、脚注、story刷新和全部联合稳定条件；上一轮actualLabels直接作为下一轮同一来源的编号输入。没有新额度或达到硬轮次上限时，诊断记录实际计算次数和本次上限。诊断明确保留源文档和注释，而不是声称未收敛输出已展示所有note内容；未达到来源的note区域仍可能需要后续计算。每轮正文分页仍由原generator提供进度/让出点。

#### 草稿和剩余范围

新增 [document-segment-note-progress.contract.test.js](../../packages/office-studio/tests/document-segment-note-progress.contract.test.js) **17个未运行草稿**，包括：独立组安全段与断点；后排table新几何重排前组、provider提交唯一；后排失败恢复整段并保留更早对象；嵌套容器失败撤回；分节回调单次执行；嵌套分节隔离；continuation和尾部inset；80次非重复依赖传播；父/子容量稳定先后；持续页码漂移停止；旧稳定状态不重复获额；循环/孤立来源无额度；story真实到达及linked排除；物理页无效边界；编号/notice/separator变化影响稳定；大量来源仍受4096硬上限；真实生产分页器中72层导入note引用链的区域到达、UTF16来源覆盖和作者内容不变。嵌套note样本使用真实导入来源结构，未改变公共插入命令仅允许正文引用的规则。

仍未完成：跨独立append、分节回调/列均衡及未托管外部副作用的全局回溯；多个独立兄弟栏与全宽notice的最紧凑固定点；没有上述有限来源进展、但仍需更长计算的非重复容量序列及4096轮以上依赖；长于64状态窗口的任意容量循环；复杂浮动反向影响、数学/SDT/drawing/手动break完整优先级；外部已分配资源释放协议。所有实现和草稿保持**未验收**，没有执行测试、类型检查、构建、Rust/WASM、dev、浏览器、Office往返或性能基准，不能据此声称性能改善。

本批实际只读静态结果：**6个TS/JS语法文件、49个相对引用、6个本节本地证据链接均零失败**；新增草稿17个声明，涉及tracked文件 `git diff --check` 与4个新增文件的行尾空白检查通过，证据文本无编码替换异常。以上不包含类型检查或运行验收。
