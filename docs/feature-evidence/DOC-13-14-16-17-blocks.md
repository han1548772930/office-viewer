# Docs 代码、多栏、引用和标注块的模型与交互

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [DOC-13 / DOC-14 / DOC-16 / DOC-17 Canvas 交互与辅助内容区实施记录](#doc-13-14-16-17-canvas-interactions)
- [DOC-13 / DOC-14 / DOC-16 / DOC-17 Code 字体、语法与段落弹层实施记录](#doc-13-14-16-17-code-popmenus)
- [DOC-13 / DOC-14 / DOC-16 / DOC-17 结构块静态实施记录](#doc-13-14-16-17-structured-blocks)

<a id="doc-13-14-16-17-canvas-interactions"></a>

<a id="doc-13-14-16-17-canvas-interactions--doc-13--doc-14--doc-16--doc-17-canvas-交互与辅助内容区实施记录"></a>

## DOC-13 / DOC-14 / DOC-16 / DOC-17 Canvas 交互与辅助内容区实施记录

记录日期：2026-11-25。状态：**未验收，前端开发中**。这是 [结构块初批记录](DOC-13-14-16-17-blocks.md#doc-13-14-16-17-structured-blocks) 的第二批补充。按用户安排，前端和测试草稿先推进，后端及运行验证后置；本批没有运行测试、类型检查、构建、浏览器/dev、Cargo/WASM 或性能基准。

本批接通结构块浮动菜单、段落插入菜单、多栏调宽、尺寸配置、代码块水平滚动，以及页眉/页脚顶层结构块和表格内结构块的布局路径。代码接线与草稿不是产品验收证据；全部 Pro 能力、Office 互操作、主题/IME 和真实性能仍在交付范围内。

本文为第二批实施快照。后续的 21 语言真实词法、Code 字体/More、六种段落及表格下方/mobile 入口见 [第三批记录](DOC-13-14-16-17-blocks.md#doc-13-14-16-17-code-popmenus)，全部仍未验收。

<a id="doc-13-14-16-17-canvas-interactions--1-固定依据与可复查差异"></a>

### 1. 固定依据与可复查差异

OSS 固定参考为 `E:\rust_test\univer` 的 Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。Pro 依据为本项目 `.research.local/univer-1.6.0/packages` 发布包的类型、公开命令及可读 ES 分发代码，没有将这些包加入生产依赖。

| 依据 | 已核对的可观察契约 | 本批实现 / 差异 |
| --- | --- | --- |
| OSS [column.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/engine-render/src/components/docs/layout/block/column.ts)，默认值与 `createColumnGroupSkeleton`（49–83 行）、`calculateColumnGroupLayout`（225 行） | 默认水平内边距 8、最小高度 72；子栏有真实左右 margin，组高度至少达到 minHeight；宽度与 SHRINK/STACK 分开计算 | 默认和显式尺寸接入同一布局度量；超大正文 minHeight 占用后续物理 frame。采用本项目树与分页引擎，运行行为未验收 |
| Pro [resize-handle.d.ts](../../.research.local/univer-1.6.0/packages/docs-column-ui/lib/types/services/resize-handle.d.ts)、[resize-interaction.d.ts](../../.research.local/univer-1.6.0/packages/docs-column-ui/lib/types/services/resize-interaction.d.ts)、[resize render controller](../../.research.local/univer-1.6.0/packages/docs-column-ui/lib/types/controllers/render-controllers/column-resize.render-controller.d.ts) | 以组 ID、分界索引、left/top/height 命中真实分界；拖动 delta 转成 resize 命令；上游最小可见高度常量为 72 | 本地分界来自布局容器；移动只显示 guide，释放提交 widthRatios。保留相邻比例总和与其他栏权重，使用同一宽度算法反求比例；最低拖动宽度为 24 px 并尊重 minWidth。显式 minHeight 小于 72 时，手柄按实际容器高度绘制，与上游最小可见高度规则有差异 |
| Pro [FDocumentColumnGroup](../../.research.local/univer-1.6.0/packages/docs-column/lib/types/facade/f-document-column-group.d.ts) | 组有 2–5 栏；宽度修改走同一内容 mutation/undo/collaboration；声明仅支持 modern，traditional 的读写有显式限制 | 本项目接同一内容命令和历史。padding/minHeight 的 pt getter/setter 是本地 Facade 扩展。当前允许已有组进入本地传统分页与辅助 host；这属于实现差异，模式限制和 Office 语义还需验证 |
| Pro [Code render controller](../../.research.local/univer-1.6.0/packages/docs-code-ui/lib/types/controllers/docs-code-render.controller.d.ts)、[Code menu](../../.research.local/univer-1.6.0/packages/docs-code-ui/lib/types/views/menu.d.ts) 与初批 schema 清点 | 有块/控件命中、语言和字体弹层，受编辑权限约束；语言命令为 `docs-code.command.update`；固定目录 21 项 | 第二批浮动菜单修改语言、wrap、行号；第三批已接真实字体命令和桌面/mobile 弹层，见后续记录。本地长行滚动使用视图投影，上游滚动 DTO 和运行行为仍未核实 |
| 初批 [六种 paragraph/context 挂载](DOC-13-14-16-17-blocks.md#doc-13-14-16-17-structured-blocks--22-quote--callout--code-的-paragraph-context-挂载) 与 Column `F` schema | 当前段落、下方插入、空段、快速插入/编辑以及表格下方入口分别挂载，不能把重复 schema 计成常规根 | 第二批提供真实段落 `＋` 与共用命令解析；第三批已补六种挂载、表格下方和移动 Drawer，实际行为仍未验收 |

公开功能规格继续见初批记录的 Code、Column、Quote、Callout 文档链接。本批没有新增在线演示或 Microsoft Office 文件样本验证。

<a id="doc-13-14-16-17-canvas-interactions--2-本地入口计数与命令闭环"></a>

### 2. 本地入口计数与命令闭环

本批没有增加常规 Ribbon 根。当前 [document-ribbon.ts](../../packages/office-studio/src/components/document/document-ribbon.ts) 常规根人工静态计数为 **52（home 33 / insert 16 / view 3）**，包含 hidden，不包含 children 或 context；该数字不是功能完成数量。

下表保留第二批入口快照；第三批 Code 结构菜单改为九根，字体/语言/More 为三个触发控件，段落挂载分类和顺序以第三批记录为准。

| 类别 | 当前本地入口 | 计数口径 |
| --- | --- | --- |
| 结构上下文 Ribbon | 属性、保留内容并移除容器、在块后继续输入、删除块和内容 | 4 根，沿用初批；按当前结构块显示 |
| 浮动结构区 | 属性按钮、更多菜单按钮 | 2 个控件；每个可见物理实例不计成新功能 |
| Quote / Callout 结构菜单 | 上述四动作 | 各 4 个根 |
| Code 结构菜单 | 语言 submenu、wrap、行号，再加上述四动作 | 7 个根；语言选择另计 |
| Column 结构菜单 | 当前栏右侧添加、删除当前栏和内容、等宽，再加上述四动作 | 7 个根；5 栏禁用添加，2 栏禁用删栏 |
| 固定 Code 语言目录 | plaintext、javascript、typescript、json、markup、css、markdown、yaml、sql、bash、python、java、c、cpp、csharp、go、rust、ruby、php、swift、kotlin | 21 项；当前来源的未知语言或旧 `plain` alias 会额外保留一项 |
| 段落 `＋` | “将选段设为”“在段落下方插入” | 2 个 submenu 根；每个含 Quote/Callout/Code 3 个动作和 2–5 栏 4 个选择，共 14 个叶动作。分栏分组不当成常规根 |
| 调宽 / Code 滚动 | 每个实际栏边界的 separator、每个可见 nowrap Code 分片的 Slider | 动态几何实例，不作为静态菜单根或功能数量 |

[document-structure-ribbon.ts](../../packages/office-studio/src/components/document/document-structure-ribbon.ts) 集中生成上下文和段落目录，`documentStructureCommandFromMenu()` 被 Ribbon、右键及浮动菜单共用。

| 用户操作 | 统一本地命令 | 数据效果 / 历史 |
| --- | --- | --- |
| 当前选段设为结构块 / 多栏 | `wrap-structured-block` / `wrap-column-group` | 包裹真实子块，保留来源运行；沿用命令权限、锁、字段和内容历史 |
| 在段落下方插入 | `insert-structured-block` / `insert-column-group`，显式 `afterBlockId` | 创建真实块和输入段落 |
| Code 语言、换行、行号 | `update-code-settings` | 修改实际 Code 配置，源段落保留 |
| 添加、删除当前栏、等宽 | `add-column` / `remove-column` / `update-column-group` | 添加真实段落，删除明确使用 `keepContents:false`，等宽提交全 1 比例 |
| 指针调宽 | `update-column-group` | pointermove 只有 guide；pointerup 一次真实命令。Escape/pointercancel、模型/选区/host/缩放/失活变化撤销未提交手势 |
| 键盘调宽 | `update-column-group` | 左右键 8 px，Shift 加大为 24 px；每次进入同一命令 |
| Code 水平滚动 | 无内容命令，局部视图状态 | 改变绘制/命中/输入投影；不修改模型、不建立内容历史、不写入保存结果 |

表内短名均为 `doc.command.<短名>`。属性 operation 只打开有明确 blockId 的真实面板；菜单和手柄没有空操作、提示消息替代功能或第二套内容历史。

<a id="doc-13-14-16-17-canvas-interactions--3-尺寸公共-api-与-body-保真"></a>

### 3. 尺寸、公共 API 与 body 保真

领域 `DocumentColumnGroup.horizontalPadding?` / `minHeight?` 使用 CSS px；默认常量位于 [document-structural-blocks.ts](../../packages/office-studio/src/features/document/model/document-structural-blocks.ts)，分别为 8 和 72。[document-structural-layout.ts](../../packages/office-studio/src/features/document/layout/document-structural-layout.ts) 继续重导出，既有导入兼容。

[DocumentStructuredBlockPanel.vue](../../packages/office-studio/src/components/document/DocumentStructuredBlockPanel.vue) 使用 `FormItem` / `InputNumber` 提供尺寸字段，提交经 [DocumentWorkbench.vue](../../packages/office-studio/src/components/DocumentWorkbench.vue) 进入 `wrap-column-group` 或 `update-column-group`。正文、多栏嵌套和表格相对测量读同一 `documentColumnMetrics()`。

[document-columns.ts](../../packages/office-studio/src/api/document-columns.ts) 新增插入 options 的两个字段，及 `getHorizontalPadding` / `setHorizontalPadding`、`getMinHeight` / `setMinHeight` 和 `describe()` 对应字段。Facade 使用 pt，控制 DTO/领域/Canvas 使用 CSS px，只转换一次（乘 4/3）；有效默认读值为 6 pt / 54 pt。非法插入 gap 仍回退既有默认；非法 gap 更新和两个新尺寸的显式非法值拒绝。

[document-body-structures.ts](../../packages/office-studio/src/api/document-body-structures.ts) 按既有 NumberUnit 归一化协议读取尺寸；[document-body-read.ts](../../packages/office-studio/src/api/document-body-read.ts) 保留来源及解析基线。尺寸未改变时保留作者数值/单位和附加来源字段，改变后写 `{ v: <CSS px>, u: 3 }`；新字段显式提供 null 或无效单位会拒绝，避免静默丢弃。字号/参考长度变化后的全部相对单位组合仍需验证。

这些接口是前端控制与领域数据；后端 DTO、Rust/WASM、协作和二进制读写需求由主任务维护 [BACKEND_REQUIREMENTS.md](../BACKEND_REQUIREMENTS.md)，本批没有后端实现或 Office 独立重开证据。

<a id="doc-13-14-16-17-canvas-interactions--4-code-的源布局投影命中与输入"></a>

### 4. Code 的源布局、投影、命中与输入

[document-code-scroll.ts](../../packages/office-studio/src/features/document/layout/document-code-scroll.ts) 从权威布局读取 Code 容器、内容 clip 和所有物理分片的最大横向 extent。key 区分 body 与 story/note/decoration host；同一块的分片共用 offset 和最大滚动量。

[DocumentCanvasViewport.vue](../../packages/office-studio/src/components/document/DocumentCanvasViewport.vue) 保存 `sourceLayout` 和局部 `codeScrollOffsets`，通过 `projectDocumentCodeScroll()` 产生绘制/命中/输入布局。向父级 emit 的 layout 仍是 sourceLayout；Overlay 的 Slider 最大值来自 `sourceEditingLayout`，避免从已滚动投影再计算导致最大值缩小。

投影复制需要变化的 line/glyph/marker 坐标，使用同一 Map 让主 lines、pageContent、auxiliary、note 和 header/footer 索引共享同一投影 line。源布局和模型不被移动。行号使用固定 `gutterX` / `gutterClip`，[document-scene.ts](../../packages/office-studio/src/features/document/rendering/document-scene.ts) 在文字全滚出时仍能画可见行号；[document-layout.ts](../../packages/office-studio/src/features/document/layout/document-layout.ts) 的可见命中矩形保留短/空 Code 行的可点击区域。

光标可达性由 `documentCodeCaretScrollOffset()` 读取原始 glyph 坐标，先滚入 Code 内容，再进入既有文档滚动路径。`caretRect` 的 clip 钳制继续使用同一投影。nowrap Code 留 24 px 底部空间承载 `antdv-next Slider`，wrap Code 保持 8 px；Slider 配置 `aria-label-for-handle` 与 `changeComplete` 完成事件。

第二批 tokenizer 仅补 plaintext→plain、markup→html alias；第三批已替换为固定 Prism 1.30.0 的 21 项对应词法，并保留真实容器和 legacy paragraph 的作者 language 原值。未知 grammar 在本地视图按纯文本回退，七种 Canvas 色类继续保留；复杂语法、字体和源码组合仍未验收，见第三批记录。

<a id="doc-13-14-16-17-canvas-interactions--5-辅助-host-的真实结构块布局"></a>

### 5. 辅助 host 的真实结构块布局

静态回读发现旧 `layoutDocumentAuxiliaryBlocks()` 把顶层 Quote/Callout/Code/Columns 落入普通空 runs 分支，顶层表格也未收集 `measured.containers`。本批已替换这条路径。

新增 [document-block-measurement.ts](../../packages/office-studio/src/features/document/layout/document-block-measurement.ts)，从既有表格内容测量提取 `measureDocumentBlockCollections()`：共享段落、结构递归、Code nowrap/tab/行号、Column padding/minHeight、图片输入锚点、嵌套表格和 clip 的相对几何。调用方提供真实 body/cell target 与表格测量回调；领域数据不依赖 DOM，不增加第二套表格权威引擎。

[document-table-measurement.ts](../../packages/office-studio/src/features/document/layout/document-table-measurement.ts) 复用该内核，保留 table cell margin、owner、rowSpan/exact row、continuation、分页切口和 `tableDepth`。原 `intersectTableRect` / `translateTableLine` / `translateTableRect` 以兼容导出继续可用；共享 line 平移还处理 Code gutter 坐标。

[document-auxiliary-layout.ts](../../packages/office-studio/src/features/document/layout/document-auxiliary-layout.ts) 直接测量顶层真实块，收集所有 containers 和表格 fragment；统一转换 page、host、section、line/glyph/marker、clip 和 table row 坐标。footer 根据实际内容高度底部对齐；PAGE/NUMPAGES 显示仍在副本中刷新并映回缓存的源 UTF-16 坐标。`documentLayoutForBlockHost()` 返回该 host 的 lines 和 containers，并同步 pageContent，供浮动操作、调宽、命中和输入共用。

正文超大 Column minHeight 会占用真实后续页面/栏，包括无文字的中间 frame。表格内与辅助故事的溢出、裁剪、重复表头、继承页眉/页脚和独立 inspection 的运行行为仍待验收；本批不宣称这些场景全部已验证。

<a id="doc-13-14-16-17-canvas-interactions--6-会话控件与主题"></a>

### 6. 会话、控件与主题

[document-structured-canvas.ts](../../packages/office-studio/src/features/document/controllers/document-structured-canvas.ts) 的目标捕获 root source 身份、克隆选区/host 和输入 session；standalone 保存源快照。提交前核对 modelRevision、generation、有效状态、位置和 host。Overlay、Viewport、Workbench 三端都检查当前目标，再进入既有 `execute()`；旧源/输入会话、选区变化、composition 和失活不沿用旧操作。

Workbench 的代码属性面板保存明确 `codeDialogBlockId`，右键结构动作也保存打开时的目标。嵌套结构属性按 params.blockId 找到真实块，避免提交时临时选中另一个 Code 或父容器。

新增浮动区使用 `antdv-next Button / Dropdown / Tooltip / Slider`，属性面板使用既有 `Modal / Form / FormItem` 和对应输入组件。控件继承统一 ConfigProvider，布局装饰与手柄使用 `theme.useToken()` 的主题变量；没有新增原生表单控件。DOM separator/guide 是 Canvas 编辑器的命中和拖拽几何。正文/辅助输入继续由既有 `antdv-next Input.TextArea` 桥承载。

本批静态核对了主题 token、禁用条件、取消监听和焦点恢复调用。明暗弹层、焦点、真实 Windows IME、触控、窄屏和低缩放 Slider 均未运行验证；合成 composition 草稿不构成真实输入法验收。

<a id="doc-13-14-16-17-canvas-interactions--7-测试草稿与未验收项"></a>

### 7. 测试草稿与未验收项

新增 **2 份契约草稿**，扩展 **3 份既有草稿**，本批新增 **26 个用例**，全部未执行。

| 草稿 | 本批新增范围 |
| --- | --- |
| [document-structured-canvas.contract.test.js](../../packages/office-studio/tests/document-structured-canvas.contract.test.js) | 9 个：尺寸/超大正文与表格分页、源不变/索引共享/命中、光标与 clamp、host/分片 key、调宽比例与 minWidth、陈旧会话、共享菜单解析、语言 alias |
| [document-structured-auxiliary-layout.contract.test.js](../../packages/office-studio/tests/document-structured-auxiliary-layout.contract.test.js) | 6 个：顶层结构真实文字、表格 containers/clip/cell target、footer 底部对齐、物理 host 命中和光标、结构内 PAGE 源坐标、gutter/marker 平移 |
| [document-structured-body-layout.contract.test.js](../../packages/office-studio/tests/document-structured-body-layout.contract.test.js) | 2 个：原 NumberUnit 保持、改变转 px；非法尺寸失败且输入不变 |
| [document-structured-facade.contract.test.js](../../packages/office-studio/tests/document-structured-facade.contract.test.js) | 2 个：pt/px 默认/插入/更新、一次历史与 undo/redo/保存重开；非法插入/更新无发布 |
| [document-structured-workbench.browser.test.js](../../packages/office-studio/tests/document-structured-workbench.browser.test.js) | 7 个：拖动 preview/释放一次/Escape、键盘调宽、主题和尺寸持久、Slider 最大值稳定与末端真实输入、真实菜单、旧浮动动作、页眉调宽/属性/重开；挂实际 Canvas + ConfigProvider + antdv-next |

本批仅通过 UTF-8 源码阅读、`rg`、`git status` / `git diff` 做静态核对，并修正了 Slider handle 标签、辅助空 runs 路径和容器遗漏。没有测试通过、类型通过、构建通过或浏览器成功记录。

仍需继续完成或验收：

1. 第三批已接六种 paragraph/PopMenu、表格下方、mobile Drawer、Code 字体/语言/More；全部基础菜单组合、真实触控和运行态 More 溢出仍未验收。Quote/Callout 的常规分组位置差异保持初批记录。
2. 第三批已接固定 21 项对应词法；复杂语言和全部源/配置组合、手动滚动后的光标显示、拖动与触控、低缩放、重复/嵌套物理片段和真实 IME 仍未验收。
3. Column modern/traditional 模式契约、超大 minima 的完整分页/裁剪、继承辅助故事、表格 continuation/repeated header、全部数据资源与权限组合；上游手柄 72 px 最小可见高度差异。
4. Quote keepLines/widowControl/相邻 keepNext 的生成、作者恢复及共享分页已在 [第四批](DOC-13-14-16-17-office-layout.md#doc-16-quote-pagination) 落盘，未运行验收；复杂分页兼容、复制粘贴结构组合、相对单位参考变化、DOCX/DOC 解析/写出和 Office 独立重开仍待补或验收。
5. 规定的前端、Rust/WASM 与浏览器检查；同一数据集的首屏、滚动、编辑、缩放、主线程长任务、传输复制和内存测量。当前共享测量和投影是 TypeScript 前端路径，没有新增 Worker/WASM 任务或零拷贝/性能达标证据。

中央对齐表和后端需求由主任务维护。本记录保留真实开发状态及未验收项，不能以入口或草稿数量替代完整功能验收。

---

<a id="doc-13-14-16-17-code-popmenus"></a>

<a id="doc-13-14-16-17-code-popmenus--doc-13--doc-14--doc-16--doc-17-code-字体语法与段落弹层实施记录"></a>

## DOC-13 / DOC-14 / DOC-16 / DOC-17 Code 字体、语法与段落弹层实施记录

记录日期：2026-11-25。状态：**未验收，前端开发中**。这是 [初批结构块](DOC-13-14-16-17-blocks.md#doc-13-14-16-17-structured-blocks) 和 [第二批 Canvas 交互](DOC-13-14-16-17-blocks.md#doc-13-14-16-17-canvas-interactions) 的第三批补充。按当前用户安排先实现和编写草稿，后端与统一运行验证后置；本批没有运行测试、类型检查、构建、浏览器/dev、Cargo/WASM 或性能基准。

本批落盘固定 21 项语言的真实词法、Code 字体命令与 Ant 属性弹层、六种 paragraph 挂载及表格下方入口。入口和草稿数量只描述清点口径；不代表 Docs、全部 Pro、Office 文件或性能验收已完成。

<a id="doc-13-14-16-17-code-popmenus--1-固定依据与实现差异"></a>

### 1. 固定依据与实现差异

OSS 固定为 `E:\rust_test\univer`，Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。Pro 来源为本项目 `.research.local/univer-1.6.0/packages` 的公开发布包类型与可读 ES，未将这些商业包加入产品依赖。动态公开规格继续见初批记录，本批没有新增可访问演示或 Office 文件验证。

| 可复查来源 | 观察到的契约 | 本地实现 / 差异 |
| --- | --- | --- |
| [set-font-family.command.d.ts](../../.research.local/univer-1.6.0/packages/docs-code-ui/lib/types/commands/set-font-family.command.d.ts)；[Code ES](../../.research.local/univer-1.6.0/packages/docs-code-ui/lib/es/index.js) 中 `Vt` / `docs-code.command.set-font-family` | 只接受 FontService 的 MONOSPACE；按 unitId/blockId 校验 Code 和权限；给所属全部段落的 `paragraphStyle.textStyle.ff` 和 textRuns 写真实字体，通过内容 mutation 提交 | `doc.command.set-code-font-family` 设置每个段落、Latin/EA run 字体和段落默认，沿用候选、锁、权限及内容历史。增加 EA 字体为本地适配；不是单独的高亮外观配置 |
| OSS [font.service.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/ui/src/services/font.service.ts)，`FontCategory.MONOSPACE`（60、111、119、120、138、202、205、216、220 行） | 固定九种默认等宽字体；宿主可登记分类字体 | 本地九种目录加已有 Windows 默认 Consolas/Cascadia Code/monospace，并提供显式等宽注册 API。登记不加载字体文件，真实字体可用性和度量仍需验收 |
| [DocsCodeFontFamilyPicker](../../.research.local/univer-1.6.0/packages/docs-code-ui/lib/types/views/font-family-picker/DocsCodeFontFamilyPicker.d.ts)、[桌面 render controller](../../.research.local/univer-1.6.0/packages/docs-code-ui/lib/types/controllers/docs-code-render.controller.d.ts)、[mobile controller](../../.research.local/univer-1.6.0/packages/docs-code-ui/lib/types/controllers/mobile/docs-code-render.controller.d.ts)、[MobileDocsCodeLanguagePicker](../../.research.local/univer-1.6.0/packages/docs-code-ui/lib/types/views/language-picker/MobileDocsCodeLanguagePicker.d.ts) | 真实块命中、字体/语言选择回调，桌面 popup 与移动弹层分别挂载，受内容权限约束 | 桌面使用 Ant Popover/Dropdown，宽度不大于 640 的宿主使用底部 Ant Drawer。More 提供语言、换行、行号、缩进和真实内容动作；具体弹层布局与上游有差异，全部触控/运行态溢出仍未核实 |
| Code ES 的固定语言目录、`Wt` / `Kt` / `Jt` 与 [languages.d.ts](../../.research.local/univer-1.6.0/packages/docs-code-ui/lib/types/common/languages.d.ts) | 21 项；上游实际调用 Prism.tokenize，展平嵌套 Token 为源码范围，按类型取色；未知 grammar 回退 JavaScript | 本地固定 Prism 1.30.0，装载所有非纯文本 grammar，嵌套展平为 UTF-16 分区。保留既有七种 Canvas 色类，未知 grammar 在视图中按纯文本显示，作者 language 原值保留；这两项为明确差异 |
| OSS [ParagraphMenu.tsx](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/views/ParagraphMenu.tsx)（412–435、897–909 行）；[paragraph-menu.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/menu/paragraph-menu.ts)；[初批六挂载及 Column schema](DOC-13-14-16-17-blocks.md#doc-13-14-16-17-structured-blocks--22-quote--callout--code-的-paragraph-context-挂载) | 空段快速插入、普通/结构块快速编辑、内容/下方插入、表格菜单区分目标；Callout 隐藏 Code/Quote 转换，Code/Quote 隐藏 Callout；Column 编辑有四个独立操作 | 本地按相同分支生成当前/下方菜单，保留上述转换显隐和组/栏身份；普通右键另保留已有“将选段设为”的选区语义。表格下方 Column 有直接上游依据；本地 Quote/Callout/Code 表后入口是便利扩展，未认定为上游相同注册 |

Context7 曾查询 Ant 与 Prism API；Prism 查询返回的新版文档不作为本批版本依据。实际接口以本地 `prismjs@1.30.0` 源码/components.json、`@types/prismjs@1.26.5` 和 `antdv-next` 声明为准。

<a id="doc-13-14-16-17-code-popmenus--2-入口分类顺序和状态"></a>

### 2. 入口分类、顺序和状态

常规 Ribbon 根仍为 **52（home 33 / insert 16 / view 3）**，人工静态计数包含 hidden、排除 children/context。本批没有新增常规根。结构上下文 Ribbon 沿用四根；当前 Code 结构菜单由第二批七根变为九根（语言、wrap、行号、字体、More，加属性/unwrap/exit/remove），Quote/Callout 各四根，Column 七根。

以下只清点本批四类结构功能在挂载中的贡献，不是完整 Docs 菜单总数。classic/grid 常规位置未变；这些入口属于 paragraph、上下文或局部弹层，不能计入常驻根。

| 本地挂载 | 实际宿主 | 分组顺序 | 声明计数与状态 |
| --- | --- | --- | --- |
| `layout-below` | 文档右键“在下方插入” | 分栏、Callout、Quote、Code | 4 根 / 7 叶；显式 afterBlockId，不能在已有栏内嵌套新组 |
| `content-insert` | 当前内容末尾 `＋`，包含辅助 host | 分栏、Callout、Quote、Code | 4 根 / 7 叶；定位最终结构分片或段落末行 |
| `empty-paragraph` | 空段右键“插入内容” | 分栏、Callout、Quote、Code | 4 根 / 7 叶；只对空文本段落显示 |
| `quick-insert` | 空段 `＋` / 移动“段落” | 分栏、Code、Quote、Callout | 4 根 / 7 叶；包裹明确的当前段落，移动端同一目录 |
| `quick-edit` | 普通/结构段落 `T` / 移动“段落” | Code、Quote、Callout；栏内追加添加栏、删栏、删组、等宽 | 3 个结构根，最多追加 4 个栏操作；按当前结构隐藏转换项，当前类型 activated；Code 只允许完整文本段落 |
| `quick-insert-below` | `T` 的“在段落下方插入” | 分栏、Code、Quote、Callout | 4 根 / 7 叶；下方容器能力独立于当前光标是否在栏内，组后允许另一个组 |
| `table-below` | 最终可见 table fragment 的 `＋`；表格选区右键 | 分栏、Callout、Quote、Code | 4 根 / 7 叶；Column 为上游贡献，其余为本地扩展；按 clip 后矩形定位，不显示空 clip 或 continuedAfter 分片 |

每个分栏 submenu 有 2/3/4/5 四个选择。quick-edit 的栏操作绑定真实 `columnGroupId`/`columnId`，不会把内层 Code ID 传给栏命令；5 栏禁添加、2 栏禁删栏，保留既有菜单禁用差异。所有动作仍由执行时权限/内容锁确认，生成目录不等于授予能力。

Code 桌面浮动区为字体、语言、More 三个 Ant 触发控件，移动端相同三个触发控件进入 Drawer；Quote/Callout/Column 保持属性和 More 两控件。语言目录固定 21 项，旧 plain 或作者未知值额外显示；字体目录固定 12 项，未登记的当前作者字体额外保留为禁用选项，避免无声替换。物理分片、触发控件和菜单子项分别计数，不重复当作产品功能。

<a id="doc-13-14-16-17-code-popmenus--3-命令事务与公开接口"></a>

### 3. 命令、事务与公开接口

新增两个实际编辑命令，已同时纳入 `DocumentStructureCommand`、ID 分类和 [document-editor-commands.ts](../../packages/office-studio/src/api/document-editor-commands.ts) 标签/注册路径：

| 操作 | 共用命令 | 实际数据与历史 |
| --- | --- | --- |
| Code 字体 | `doc.command.set-code-font-family` | 整块段落/run 字体与默认；检查等宽登记、文本锁及实体/段落权限，一次内容历史 |
| Code More | `doc.command.update-code-settings` | language/wrap/showLineNumbers/tabSize 四字段同一 patch；菜单解析不再丢掉第二及后续字段 |
| 完整 Code 属性 | `doc.command.update-code-block`，新增可选 fontFamily | 文本、设置、字体同一候选；现代容器与旧 paragraph metadata 路线都转发字体；失败不发布部分文本/运行 |
| 结构转换 | `doc.command.convert-structured-block` | 保留容器/子段落 ID、内容和资源；Code/Callout 配置保存在 `metadata.documentStructuredTypeSources`，再次转换可恢复；离开 Quote 清理可确认的生成边框 |
| 当前/下方插入与栏操作 | wrap/insert structured、wrap/insert column、add/remove column、remove structured、update column | 显式 blockIds/afterBlockId/组/栏身份进入已有命令，不直接在 Vue 中修改模型 |

`FDocumentCode` 新增 `getFontFamily()` / `setFontFamily()`，describe 返回 fontFamily；`DocumentCodeInsertOptions` 和 `DocumentCodeBlockData` 增加可选 fontFamily。insert/wrap Code 同样接受字体，非 Code 拒绝该字段。[document-code-fonts.ts](../../packages/office-studio/src/features/document/code-blocks/document-code-fonts.ts) 提供公开 `registerDocumentCodeFontFamilies()`（返回可重复调用的解除函数）和 `DocumentCodeFontFamilyOption`；[index.ts](../../packages/office-studio/src/index.ts) 同时导出固定语言目录及其类型。

字体权威数据仍在段落/run，不把 fontFamily 塞入仅四字段的 Code config。明确设置当前首 run 字体时也会统一其它混合 runs；只改语言/More 时不抹平混合字体。已撤销登记的作者字体继续可读和保存，但重新设置要先登记或选择可用字体。

[document-body-paragraph.ts](../../packages/office-studio/src/api/document-body-paragraph.ts) 写真实 `paragraphStyle.textStyle.ff` 并合并其它作者来源字段；既有 textRuns 编解码写 ff/EA 字体。快照和 body 往返有草稿，Office 二进制与独立重开仍未验收。新增 metadata 字段及字体 DTO 的后端/协作传输需求由主任务维护。

<a id="doc-13-14-16-17-code-popmenus--4-真实语法与源码保真"></a>

### 4. 真实语法与源码保真

新增 [document-code-tokenizer.ts](../../packages/office-studio/src/features/document/code-blocks/document-code-tokenizer.ts)，替换旧九语言共同 regex。Prism 默认 markup/css/clike/javascript 加其余 grammar，按 TS→JS、Markdown→markup、C++→C、PHP→markup-templating 的实际依赖顺序装载，目录中 plaintext 返回纯文本。

递归访问 Token 的字符串/数组/嵌套内容，并处理 alias/插值。输出为完整、不重叠的 UTF-16 start/end/text 分区，保留 LF 规范化、emoji、组合字、tab 与转义；既有 Canvas 从同一源码范围取七类颜色，不生成或保存高亮 HTML。别名仅用于 grammar 选择，查询只接受目录自身的键，`constructor` / `toString` / `__proto__` 等作者值不会误用对象原型。`normalizeCodeLanguage()` 现在保留非空作者字符串及大小写/空白，旧 metadata 更新合并未知字段。

[document-code-prism-config.ts](../../packages/office-studio/src/features/document/code-blocks/document-code-prism-config.ts) 在 lexer 导入前设置 manual/disableWorkerMessageHandler，模块也列入包的 sideEffects，防止构建器丢掉初始化。只使用 tokenize，不接管 DOM 高亮或本项目 Worker 消息。本批通过 pnpm.cmd 安装固定 prismjs/types，使用 `--ignore-scripts`；依赖安装不是测试/构建结果。

语法仍是当前 TypeScript/主线程前端路径，没有新 Worker/WASM token 任务，也没有大样本词法性能、内存或 bundle 体积实测。

<a id="doc-13-14-16-17-code-popmenus--5-ant-控件目标与焦点"></a>

### 5. Ant 控件、目标与焦点

新增 [DocumentCodeControls.vue](../../packages/office-studio/src/components/document/DocumentCodeControls.vue) 和 [DocumentStructuredPopMenus.vue](../../packages/office-studio/src/components/document/DocumentStructuredPopMenus.vue)；修改 [DocumentCodeBlockPanel.vue](../../packages/office-studio/src/components/document/DocumentCodeBlockPanel.vue)、[DocumentStructuredOverlay.vue](../../packages/office-studio/src/components/document/DocumentStructuredOverlay.vue)、[DocumentWorkbench.vue](../../packages/office-studio/src/components/DocumentWorkbench.vue) 和 [document-structure-ribbon.ts](../../packages/office-studio/src/components/document/document-structure-ribbon.ts)。可替换控件全部来自 antdv-next Form/FormItem、Select、Input/Input.TextArea、InputNumber、Switch、Button、Popover、Dropdown、Menu、Drawer、Modal、Tooltip、Divider；输入桥沿用 Ant Input.TextArea。

新弹层继承现有统一 ConfigProvider，局部布局使用 Overlay 的主题 token；Canvas 绘制/命中、调宽 separator/guide 保留编辑器内核职责。Code 全属性面板可按打开意图聚焦字体、语言或缩进字段，已静态确认 Modal 的 afterOpenChange 和 Drawer 的 close/focusable 接口。

2026-11-27 补充桌面 Code 浮动触发器边界小修，状态仍为**未验收**。固定 [Code ES](../../.research.local/univer-1.6.0/packages/docs-code-ui/lib/es/index.js) 中 `_shouldDrawLanguageButton` 分支的字体、语言均调用 `pn`：宽度 70–118px，文本绘制也限宽。本地沿用 Ant small Button 的尺寸，仅将这两个桌面触发器上限设为 118px，并允许按工具栏剩余空间收缩；通过 Button `classes.content` 约束实际文本 span 的省略，Ant Tooltip 在悬浮或聚焦时显示完整值。字体、未知 language 作者值与命令载荷保持完整，移动 Drawer 入口沿用原布局。

[DocumentStructuredOverlay.vue](../../packages/office-studio/src/components/document/DocumentStructuredOverlay.vue) 复用原 left 定位结果，maxWidth 改为 viewport.width − left − 8px，修正原来预留 290px、却允许整个 viewport 宽度的矛盾；top、目标捕获和焦点恢复逻辑未变。既有 [document-structured-workbench.browser.test.js](../../packages/office-studio/tests/document-structured-workbench.browser.test.js) 新增 1 个未执行草稿：真实登记的长字体、作者未知语言与右侧代码块样本，覆盖 classic/light 与 grid/dark 的工具栏/按钮/文本边界、hover 尺寸、完整 Tooltip、真实 Popover 取消与输入焦点，以及保存重开保留原值。浏览器夹具补导入与产品相同的 Ant reset；新增草稿不计入第三批原有 56 个用例，也不代表字体实际加载或运行态验收。

打开时捕获 source、选区、host、revision/generation；提交、取消恢复焦点和内容动作再核对。换模型/选区/host、禁用、失活、缩放或 viewport 尺寸改变会取消未提交弹层。移动 Drawer 禁用自动返回旧触发按钮，由当前有效目标恢复 Canvas 输入焦点；旧目标不恢复焦点。实际焦点顺序、Popover/Select 事件顺序、触控、明暗主题和真实 Windows IME 仍需浏览器验收。

<a id="doc-13-14-16-17-code-popmenus--6-草稿静态核对与剩余缺口"></a>

### 6. 草稿、静态核对与剩余缺口

新增 **2 份契约草稿**，扩展 **4 份既有草稿**，本批新增 **56 个用例**；另调整旧 Code 返回值/语言保真预期和旧语言弹层浏览器选择器。全部未执行。

| 文件 | 本批新增草稿 |
| --- | --- |
| [document-code-blocks.contract.test.js](../../packages/office-studio/tests/document-code-blocks.contract.test.js) | 27：21 种真实语言样例；嵌套插值、嵌入脚本/CSS、多行/转义、UTF-16/emoji/空输入、alias/未知作者值与来源保真 |
| [document-structured-popmenus.contract.test.js](../../packages/office-studio/tests/document-structured-popmenus.contract.test.js) | 13：7 挂载实际执行，分组/显隐、原容器转换、嵌套 Code 的栏目标、下方容器能力、完整 More patch 和权限/不存在目标原子性 |
| [document-structured-facade.contract.test.js](../../packages/office-studio/tests/document-structured-facade.contract.test.js) | 8：实际 OfficeStudio 注册/事件/一次历史、font/More/source 联合事务、内容锁/权限/取消/无效参数、自定义登记解除、legacy 混合 runs、转换/undo/redo/body/保存重开 |
| [document-structured-canvas.contract.test.js](../../packages/office-studio/tests/document-structured-canvas.contract.test.js) | 1：字体改变真实 glyph 度量、命中和 Canvas scene.font，逻辑 ID/源码不变；使用可复现人工度量，不是浏览器字体或性能验收 |
| [document-structured-workbench.browser.test.js](../../packages/office-studio/tests/document-structured-workbench.browser.test.js) | 第三批 7：实际 Canvas/Ant 桌面字体/More、移动 Drawer、取消/旧目标、T/空段插入、表格后真实 Quote/Column、辅助 header 内容插入；新增 table/blank 样本及 cellBlockId 几何定位。2026-11-27 另增 1 个桌面触发器边界草稿，见第 5 节；第 7 节再增 2 个声明 / 4 个计划案例，第 8 节再增 1 个声明 / 2 个计划案例 |
| [document-code-blocks.contract.test.js](../../packages/office-studio/tests/document-code-blocks.contract.test.js) | 更新旧 fontFamily 返回值和未知 language 不再丢失的预期，没有新增用例 |

静态核对仅为 UTF-8 源码阅读、rg、git status/diff 和声明/来源核对；未执行测试、类型、构建或浏览器。修正了命令标签缺项、legacy 字体漏转发、混合字体同首值无操作、table clip 锚点、Drawer 默认焦点竞争及语言别名原型键误识别；原型键断言并入既有语言保真草稿，56 个新增用例的口径不变。草稿数量不是已通过记录。

本次补充前的三批证据中，105 个本地相对链接（初批 45 / 第二批 32 / 第三批 28）与其中 7 个 Markdown 锚点曾按文件存在性及标题/显式锚点静态核对，无缺失。2026-11-27 子任务收尾时没有重新执行整表链接核对；随后主线已完成本轮统一语法、引用、文档链接/锚点和空白检查，范围与结果见[顶部控件静态收尾](../UNIVER_TOOLBAR_PARITY.md#top-ribbon-control-sizing)。远程链接、在线演示和运行态行为没有验证。

剩余工作保持原完整范围：

1. **Quote 分页**：[第四批](DOC-13-14-16-17-office-layout.md#doc-16-quote-pagination) 已落盘四项段落属性、Quote keepLines/widowControl/相邻 keepNext、作者恢复、共享布局/命令/历史/公共 body 和 Ant 面板；新增 37 个草稿全部未执行。原生 DOCX / Office 样本、复杂对象/多栏/notes 分页兼容及性能仍未验收，未标完整完成。
2. **入口和模式**：全部 paragraph/PopMenu 的真实显示、触控、More 运行态溢出、与基础标题/列表/表格菜单的完整组合，以及 Column modern/traditional、继承故事/分页/嵌套场景尚未验收；常规 Quote/Callout 分组位置差异沿用初批记录。
3. **语法和字体**：所有语言复杂/超长样例、原生字体/自定义字体加载与混合 Latin/EA/RTL、七色类和上游细分类的差异、真实 IME、缩放/滚动后编辑仍需样本。
4. **内容与 Office**：完整字段/控件/批注/note/表格/资源组合、结构复制粘贴、DOC/DOCX 解析写出、Office 独立重开、权限/协作与历史传输仍未验收。
5. **平台与性能**：规定前端/Rust/WASM/浏览器检查，WebGPU/Canvas2D、首屏/滚动/编辑/缩放、Worker/WASM 复制/取消与内存、大样本前后基准均未执行。本批不声称性能优化或整条链路零拷贝。

中央对齐表与 BACKEND_REQUIREMENTS 由主任务维护。本证据只记录前端真实落盘、接口和未验收项，不把临时后置工作改为交付范围缩减。

<a id="doc-13-14-16-17-code-popmenus--code-panel-composition-and-column-readonly"></a>

<a id="doc-13-14-16-17-code-popmenus--7-2026-11-27-code-属性组合输入与多栏数只读补充"></a>

### 7. 2026-11-27 Code 属性组合输入与多栏数只读补充

状态：**未验收**。本次只补三个现有生产组件、一个既有浏览器草稿和本证据；三个组件新增 22 行、删除 6 行，不含 Workbench 中此前批次的在途改动。没有新增常驻、扩展、溢出或上下文入口，原入口分类计数不变。

入口依据仍为固定 [Code ES](../../.research.local/univer-1.6.0/packages/docs-code-ui/lib/es/index.js) 的 `Pt/Ft/It/M` 菜单分支（常驻 order 7 / r1c7、浮动 order 12）及六个 paragraph 挂载；Column 沿用[初批 paragraph schema 记录](DOC-13-14-16-17-blocks.md#doc-13-14-16-17-structured-blocks--22-quote--callout--code-的-paragraph-context-挂载)的菜单插入命令。组合输入期间的取消、提交和迟到重开规则是本地交互补充，上游真实 IME 行为尚未核实。

| 修改文件 | 落盘行为与接口 |
| --- | --- |
| [DocumentCodeBlockPanel.vue](../../packages/office-studio/src/components/document/DocumentCodeBlockPanel.vue) | 沿用 Ant Form/Input.TextArea，记录 compositionstart/end，同步发出新增内部事件 `composition-change(boolean)`；组合期间禁用应用、取消、关闭图标、Escape 和遮罩关闭。键盘 capture 同时处理 isComposing/keyCode 229；迟到 afterOpenChange 不转移组合输入焦点；关闭后 apply 不发出提交。 |
| [DocumentWorkbench.vue](../../packages/office-studio/src/components/DocumentWorkbench.vue) | 接入该组合状态并在失活时清除；所有 Code 打开路径共用 openCodeBlockPanel 的组合守卫，applyCodeBlock 同时拒绝关闭状态和组合状态。原目标、候选、权限、内容历史与焦点恢复继续走既有链路。 |
| [DocumentStructuredBlockPanel.vue](../../packages/office-studio/src/components/document/DocumentStructuredBlockPanel.vue) | 栏数 InputNumber 的 disabled 改为 `readOnly || !!block`，避免插入态显式 false 覆盖 Form 的只读上下文；已有组仍通过原栏操作修改数量。 |

真正提交仍由 `applyCodeBlock` → document-commands → document-structure-commands → [updateDocumentStructuredCodeBlock](../../packages/office-studio/src/features/document/services/document-code-editing.ts) 发布完整候选，包含源码、配置、字体、控件/绑定和辅助 host；保存仍用 [document-output.ts](../../packages/office-studio/src/api/document-output.ts) 编码公开 body、story 与插件资源。本次没有领域 DTO、公开 API、存储格式或 Worker/WASM 协议增量；新增的 composition-change 只在两个 Vue 组件之间传递。

[document-structured-workbench.browser.test.js](../../packages/office-studio/tests/document-structured-workbench.browser.test.js) 新增 2 个 test 声明，各按 classic/light 与 grid/dark 注册，共 **4 个计划案例**。Code 草稿使用真实 Canvas 右键、Ant 输入和实际 Modal/Workbench 回调，覆盖组合中的四类迟到重开、提交/取消/焦点回调、Escape/遮罩、完整输入状态、命令事件和历史不变；结束组合后真实提交一次历史，再撤销、重新打开后取消，调用迟到回调，最后重做和保存重开。取消后的目标仍有效，关闭守卫不会被旧 revision 条件掩盖。Column 草稿覆盖背景 Canvas 组合导致的实际禁用、栏数 4 的草稿保留、恢复后的真实四栏插入、原段落 ID、一次历史、撤销/重做和保存重开。

本次仅用 Babel AST 解析计数，整个该浏览器文件为 **29 个 test 声明 / 31 个计划案例 / 0 个运行结果**；test 回调内部的场景循环不另计注册案例。上述 4 个计划案例不计入第三批原有 56 个新增用例。已回读本次源码和 diff；统一静态检查由主任务收尾，未运行测试、类型检查、构建、dev/服务、浏览器、Rust/WASM、Office 文件样本或性能基准。Ant 主题、焦点恢复和真实 Windows IME 仍未验收，全部 Pro 与完整工作台范围保持不变。

<a id="doc-13-14-16-17-code-popmenus--structured-modal-lifecycle"></a>

<a id="doc-13-14-16-17-code-popmenus--8-2026-11-27-结构属性-modal-生命周期接线"></a>

### 8. 2026-11-27 结构属性 Modal 生命周期接线

状态：**未验收**。从 Insert 与结构上下文继续追踪后，本次只修改 CodePanel、StructuredBlockPanel、原浏览器草稿和本证据。相对第 7 节交接时的组件版本，生产新增 5 行、删除 2 行；常驻、扩展、溢出和上下文根增量均为 0。

实际版本来自本项目 `node_modules/antdv-next/package.json:4` 的 `1.8.3`。已安装的 `dist/modal/interface.d.ts:68/70/112` 声明 afterClose、afterOpenChange 函数 props 和 focusTriggerAfterClose；`dist/modal/Modal.js:286/290/441` 声明对应 props，165–207 行的 restProps 将两个生命周期函数传给 Dialog，525 行的 emits 仅为 ok/cancel/update:open。上述路径都位于 `node_modules/antdv-next`。Context7 返回的 [Modal API](https://github.com/antdv-next/antdv-next/blob/main/docs/src/pages/components/modal/index.en-US.md) 同样区分 props 与事件，但文档索引没有覆盖 1.8.3，返回 main 文档不能作为本项目安装版本验证。

[DocumentCodeBlockPanel.vue](../../packages/office-studio/src/components/document/DocumentCodeBlockPanel.vue) 将原事件监听改为 `:after-close` / `:after-open-change`，让现有 closed 事件和字体/语言/缩进的初始焦点函数接到真实动画生命周期；[DocumentStructuredBlockPanel.vue](../../packages/office-studio/src/components/document/DocumentStructuredBlockPanel.vue) 同样使用 afterClose 函数 prop。两者关闭默认旧触发器焦点归还，由现有 Workbench 的 closeStructureDialog 核对目标后恢复 Canvas 输入。原 composition-change、命令、候选、权限、撤销重做和保存链路继续复用，Vue 事件签名、公开 API、领域模型与 Worker/WASM 协议没有增量。

[document-structured-workbench.browser.test.js](../../packages/office-studio/tests/document-structured-workbench.browser.test.js) 的既有组合输入草稿改为引用实际 afterOpenChange prop；另新增 1 个 test 声明，classic/light 与 grid/dark 外层展开为 **2 个计划案例**。各案例从真实文档名称 Input 获得打开前焦点，经既有 Ribbon operation 分别打开 Code 字体、Code 缩进和多栏属性，检查真实动画结束后的字段焦点；编辑源码/栏间距草稿后取消，检查模型、选区、历史不变并恢复 Canvas 输入焦点。没有手动调用生命周期函数来代替新草稿中的真实关闭流程。Quote/Callout 共用面板的取消场景和未接入工作台打开意图的 language 焦点没有新增专项草稿。

仅解析 AST 计数后，当前整个浏览器文件为 **30 个 test 声明 / 33 个计划案例 / 0 个运行结果**；上节 29/31 是此前交接快照，内部场景循环仍不另计注册案例。已回读本次源码与 diff；统一静态检查由主任务收尾。测试、类型、构建、dev/服务、浏览器、Rust/WASM、Office 文件和基准全部后置，真实主题、动画、焦点与 Windows IME 仍未验收；本次接线修正不代表 Insert、结构功能或全部 Pro 已完成。

---

<a id="doc-13-14-16-17-structured-blocks"></a>

<a id="doc-13-14-16-17-structured-blocks--doc-13--doc-14--doc-16--doc-17-结构块静态实施记录"></a>

## DOC-13 / DOC-14 / DOC-16 / DOC-17 结构块静态实施记录

记录日期：2026-11-25。状态：**未验收，前端开发中**。本阶段按用户要求先实现、后统一验证，后端暂缓。本轮没有执行测试、类型检查、构建、Cargo/WASM、浏览器、dev 或性能基准。

本记录覆盖代码块、多栏组、引用块和 Callout 的前端模型、命令、属性面板、Facade、body 编解码及测试草稿。入口计数说明清点口径，不作为完整功能证明；Pro 全部能力、Office 互操作和真实性能要求保持在交付范围内。

本文的初批开发快照由后续 [Canvas 交互与辅助内容区记录](DOC-13-14-16-17-blocks.md#doc-13-14-16-17-canvas-interactions) 和 [Code 字体、语法与段落弹层记录](DOC-13-14-16-17-blocks.md#doc-13-14-16-17-code-popmenus) 补充；新增浮动/段落菜单、尺寸、调宽、Code 滚动、字体/语法和辅助排版均仍未验收。

2026-11-29 追加[原生 DOCX 结构投影、当前内容重建和锁边界记录](DOC-13-14-16-17-office-layout.md#doc-13-14-16-17-22-native-structures-2026-11-29)。下文“本轮未接二进制”仅描述本初批；新增 writer/parser/normalizer 链路和草稿已经落盘，但尚无测试运行或独立 Office 重开验收。

<a id="doc-13-14-16-17-structured-blocks--1-依据与模块边界"></a>

### 1. 依据与模块边界

- OSS：只读仓库 `E:\rust_test\univer`，Univer v1.6.0，固定提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。
- Pro：项目研究缓存 `.research.local/univer-1.6.0/packages/{docs-code,docs-column,docs-quote,docs-callout}` 及相应 `-ui` 包。采用发布包的类型、公开命令和可读 ES 分发代码作行为依据，不将缓存包加入生产依赖。
- 公开规格：[代码块](https://docs.univer.ai/zh-CN/guides/docs/features/code)、[多栏](https://docs.univer.ai/zh-CN/guides/docs/features/columns)、[引用](https://docs.univer.ai/zh-CN/guides/docs/features/quote)、[Callout](https://docs.univer.ai/zh-CN/guides/docs/features/callout)。链接属于动态规格；本轮静态核对本地发布包，未新增在线演示或 Office 样本验证。
- 执行规则：[项目架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture)、[参考规则](../UNIVER_REFERENCE_RULES.md)、[功能清单](../UNIVER_FEATURE_PARITY.md)、[渲染/WASM 契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)。

领域权威数据为 `DocumentModel` 的真实块树、段落运行、控件/字段/注释及来源 metadata。Vue/`antdv-next` 负责 UI；结构命令和服务负责候选事务；纯 TypeScript 布局产生 Canvas 场景。已有渲染后端接收同一布局；本次未增加 Rust/WASM 布局引擎，也未证明主线程布局或缓冲传输满足大样本标准。

可直接复查的 Pro 来源：

| 能力 | 入口源码 / 声明 | Facade 声明 |
| --- | --- | --- |
| Code | [ES schema 与 factory](../../.research.local/univer-1.6.0/packages/docs-code-ui/lib/es/index.js)、[schema 导出](../../.research.local/univer-1.6.0/packages/docs-code-ui/lib/types/menu/schema.d.ts) | [FDocumentCode](../../.research.local/univer-1.6.0/packages/docs-code/lib/types/facade/f-document-code.d.ts) |
| Column | [ES schema 与 factory](../../.research.local/univer-1.6.0/packages/docs-column-ui/lib/es/index.js)、[schema 导出](../../.research.local/univer-1.6.0/packages/docs-column-ui/lib/types/menu/schema.d.ts) | [FDocumentColumnGroup](../../.research.local/univer-1.6.0/packages/docs-column/lib/types/facade/f-document-column-group.d.ts)、[FDocumentColumn](../../.research.local/univer-1.6.0/packages/docs-column/lib/types/facade/f-document-column.d.ts) |
| Quote | [ES schema 与 factory](../../.research.local/univer-1.6.0/packages/docs-quote-ui/lib/es/index.js)、[schema 导出](../../.research.local/univer-1.6.0/packages/docs-quote-ui/lib/types/menu/schema.d.ts) | [FDocumentQuote](../../.research.local/univer-1.6.0/packages/docs-quote/lib/types/facade/f-document-quote.d.ts) |
| Callout | [ES schema 与 factory](../../.research.local/univer-1.6.0/packages/docs-callout-ui/lib/es/index.js)、[schema 导出](../../.research.local/univer-1.6.0/packages/docs-callout-ui/lib/types/menu/schema.d.ts) | [FDocumentCallout](../../.research.local/univer-1.6.0/packages/docs-callout/lib/types/facade/f-document-callout.d.ts) |

<a id="doc-13-14-16-17-structured-blocks--2-固定版-pro-入口清点"></a>

### 2. 固定版 Pro 入口清点

<a id="doc-13-14-16-17-structured-blocks--21-常规-ribbon扩展及浮动挂载"></a>

#### 2.1 常规 Ribbon、扩展及浮动挂载

以下符号来自相应 `-ui/lib/es/index.js`。ES 分发文件为单行，复查时使用表内符号、导出名和属性片段。`lib/types/menu/schema.d.ts` 可核对 schema 导出名称。

| ID | 包与符号 | 标签 key / 分组 | classic 顺序 / grid 位置 | 命令 ID | 状态来源 |
| --- | --- | --- | --- | --- | --- |
| DOC-17 | `docs-callout-ui`：`st` / `ct` / `lt` | `docs-callout-ui.menu.callout`；INSERT → MEDIA | order 5；row 2 / column 6 | `docs-callout.command.insert` | `V`：Docs 类型显隐、页眉页脚编辑禁用；浮动 `at` 还隐藏 block-range 选区 |
| DOC-16 | `docs-quote-ui`：`Ge` / `Ke` / `qe` | `docs-quote-ui.menu.quote`；INSERT → MEDIA | order 6；row 1 / column 6 | `docs-quote.command.insert` | `z`：Docs 类型显隐、页眉页脚编辑禁用；浮动 `We` 还隐藏 block-range 选区 |
| DOC-13 | `docs-code-ui`：`Pt` / `Ft` / `It` | `docs-code-ui.menu.code`；INSERT → MEDIA | order 7；row 1 / column 7 | `docs-code.command.insert` | `M`：Docs 类型显隐、页眉页脚编辑禁用；浮动 `kt` 还隐藏 block-range 选区 |
| DOC-14 | `docs-column-ui`：`F`，导出 `DocsColumnUIMenuSchema` | `docs-column-ui.menu.column` | 仅确认 paragraph context schema，无该包常规 Ribbon 根声明 | `doc.command.menu-insert-column-group` → `doc.command.insert-column-group` | `Ie` / `Ve`：有效文档、可解析插入偏移、当前位置不处于已有栏内 |

Quote / Callout / Code 的 `rootMenuSchema` 分别另在 `FLOAT_TOOLBAR_MENU_POSITION → FLOAT_TEXT_STYLE_MENU_ID` 挂载插入项，order 10 / 11 / 12。合并 schema 中出现相同片段不重复计为新常规根。Column 桌面和 mobile 插件各注册相同 `F`，不能双计为两个入口集合。

<a id="doc-13-14-16-17-structured-blocks--22-quote--callout--code-的-paragraph-context-挂载"></a>

#### 2.2 Quote / Callout / Code 的 paragraph context 挂载

每个包均有下列六个插入挂载。表中的顺序依次为 Quote / Callout / Code。

| 挂载路径 | 动作 / 命令后缀 | 顺序 | factory 状态 |
| --- | --- | --- | --- |
| `PARAGRAPH → LAYOUT → INSERT_BELLOW_MENU_ID` | 在下方插入；`insert-below` | 6 / 5 / 7 | Docs 类型显隐；页眉页脚编辑禁用 |
| `PARAGRAPH → DOC_CONTENT_INSERT_MENU_ID → LAYOUT` | 在下方插入；`insert-below` | 6 / 5 / 7 | 同上 |
| `PARAGRAPH → EMPTY_PARAGRAPH_MENU_ID → LAYOUT` | 插入；`insert` | 6 / 5 / 7 | 同上 |
| `PARAGRAPH → DOC_PARAGRAPH_T_INSERT_MENU_ID → quickBottom` | 插入；`insert` | 3 / 4 / 2 | 同上 |
| `PARAGRAPH → DOC_PARAGRAPH_T_EDIT_MENU_ID → quickBottom` | 插入；`insert` | 4 / 5 / 3 | 同上 |
| `PARAGRAPH → DOC_PARAGRAPH_T_INSERT_BELOW_MENU_ID → quickBottom` | 在下方插入；`insert-below` | 3 / 4 / 2 | 同上 |

Code 另有 `PARAGRAPH → LAYOUT → docs-code-ui.menu.language` submenu 根，order 0；`At` / `jt` 要求当前 paragraph target 是 CODE blockRange。`Nt` 按目录 `j` 注册 21 个选择，命令为 `docs-code.command.update`，参数 `{ config: { language } }`：plaintext、javascript、typescript、json、markup、css、markdown、yaml、sql、bash、python、java、c、cpp、csharp、go、rust、ruby、php、swift、kotlin，顺序 0–20。语言选择自身按 Docs 类型显隐。

<a id="doc-13-14-16-17-structured-blocks--23-column-的完整-f-schema"></a>

#### 2.3 Column 的完整 `F` schema

| `PARAGRAPH` 下的挂载路径 | 标签 / 命令 | 顺序与状态 |
| --- | --- | --- |
| `LAYOUT → INSERT_BELLOW_MENU_ID` | 分栏；menu insert 的 `.below` 入口 | order 3；`P` 解析下方插入偏移 |
| `EMPTY_PARAGRAPH_MENU_ID → LAYOUT` | 分栏；menu insert | order 3；`N` 解析当前插入偏移 |
| `DOC_CONTENT_INSERT_MENU_ID → LAYOUT` | 分栏；menu insert 的 `.below` 入口 | order 3；`P` |
| `DOC_PARAGRAPH_T_INSERT_MENU_ID → insert` | 分栏；menu insert | order 1；`N` |
| `DOC_PARAGRAPH_T_INSERT_BELOW_MENU_ID → insert` | 分栏；menu insert 的 `.below` 入口 | order 1；`P` |
| `DOC_TABLE_BLOCK_MENU_ID → LAYOUT → INSERT_BELLOW_MENU_ID` | 分栏；menu insert 的 `.below` 入口 | order 3；`P` |
| `DOC_PARAGRAPH_T_EDIT_MENU_ID → quickBottom` | `docs-column-ui.menu.addColumn`；`doc.command.add-column` | order 6；`Xe` 隐藏无栏内光标或已 5 栏；在当前栏右侧添加 |
| 同上 | `docs-column-ui.menu.deleteColumn`；`doc.command.delete-column` | order 7；`Ze` 隐藏无栏内光标或不足 3 栏 |
| 同上 | `docs-column-ui.menu.deleteColumnGroup`；`doc.command.delete-column-group` | order 8；`Qe` 隐藏无栏内光标 |
| 同上 | `docs-column-ui.menu.equalWidth`；`doc.command.resize-column-group` | order 9；`$e` 隐藏无栏内光标；提交全 1 的 widthRatios |

`N` 是 BUTTON_SELECTOR，picker `M` 的 `qe` 为 `[2,3,4,5]`，主按钮默认 2 栏。`A` / `Ge` 从 explicit offset、contentInsertRange、paragraph target、collapsed selection 依次取得偏移，再归一化到段落末尾并检查可插入性。factory 未单独声明 disabled 不表示绕过命令权限；命令结果仍须校验。

<a id="doc-13-14-16-17-structured-blocks--24-可复查计数与未清点范围"></a>

#### 2.4 可复查计数与未清点范围

| 分类 | 此四包静态计数 | 口径 |
| --- | ---: | --- |
| 常规 Pro Ribbon 根 | 3 | Quote / Callout / Code 各 1；Column 0 |
| 浮动 text-style 插入挂载 | 3 | 与常规 Ribbon 分开 |
| paragraph/context 插入挂载 | 24 | 三种结构块各 6，Column 6 |
| Column context 结构操作 | 4 | 添加、删除栏、删除组、等宽 |
| Code context 语言 submenu 根 | 1 | 子选择另计 |
| Code 语言选择 | 21 | 目录 `j`；不是 21 个 Ribbon 根 |
| Column picker 栏数 | 4 | 2–5；同 picker 的重复挂载不倍增目录数 |

上述计数覆盖导出 schema，不包含每个 Canvas PopMenu / 移动浮动组件内部的全部动作、动态实例数量和运行态 More 溢出。相关 `views/menu.d.ts`、PopManager 注册和颜色/语言浮层仍需逐项追踪并验收，不能据此标记全部 Pro 入口完成。

<a id="doc-13-14-16-17-structured-blocks--3-本地入口和真实命令"></a>

### 3. 本地入口和真实命令

[document-ribbon.ts](../../packages/office-studio/src/components/document/document-ribbon.ts) 保留常规代码块入口（MEDIA，order 7，grid 1/7），在 INSERT 的“高级块”组提供引用、Callout、多栏三根：order 0 / 1 / 2，grid 1/1、2/1、1/2 跨两行。多栏含 2–5 栏和“设置比例和间距”五个子项，START 的块样式子菜单还有引用入口。这是本地当前布局差异：引用/Callout 尚未移到上游 MEDIA 1/6 与 2/6，多栏提供了额外常规入口；不能称布局完全对齐。

[document-structure-ribbon.ts](../../packages/office-studio/src/components/document/document-structure-ribbon.ts) 为命中的真实块注册四个上下文 Ribbon 动作，并在右键和浮动菜单保留四个共同动作：属性、保留内容并移除容器、在块后继续输入、删除块和内容。Ribbon grid 顺序为属性 1/1、unwrap 1/2、exit 2/2、remove 2/1。第二批增加 Code 语言/换行/行号和 Column 增删/等宽菜单，逐类计数见 [后续记录](DOC-13-14-16-17-blocks.md#doc-13-14-16-17-canvas-interactions--2-本地入口计数与命令闭环)。禁用来自编辑权限、活动输入会话和 composition；命令还执行自身校验。

本地此四项能力对应 4 个常规根、5 个多栏子项、1 个既有 START 块样式子项和 4 个结构上下文 Ribbon 动作。右键/浮动的共同结构动作仍为 4 个，Code 和 Column 现各为 7 个条件菜单根，语言子项和段落插入另计；完整口径见后续记录。没有执行运行态 More 溢出统计。

| 用户动作 | 本地命令 / 服务 | 实际数据效果 |
| --- | --- | --- |
| 包裹引用/Callout/代码 | `doc.command.wrap-structured-block` | 移动真实段落/子块进入容器；半开区间不吞入下一段 offset 0；保持内部运行 |
| 插入结构块 | `doc.command.insert-structured-block` | 创建真实子段落，CRLF/CR 归一化；Facade 支持明确公共偏移 / paragraph ID |
| 移除容器 / 删除内容 / 退出 | `unwrap-structured-block` / `remove-structured-block` / `exit-structured-block` | 保留并迁出内容、移除内容资源、或创建/定位块后真实段落；不存在空回调 |
| 引用线条/文字颜色 | `doc.command.update-quote-style` | 容器线颜色进 metadata；文字颜色修改真实 runs，受锁/权限校验 |
| Callout 属性/文字 | `doc.command.update-callout` | 图标、显示、颜色、边框、圆角、padding/尺寸配置；未明确改变文字色时保留混合运行颜色 |
| 代码源/配置 | `update-code-block` / `update-code-settings` | 同一源编辑服务更新真实段落、语言、行号、tabSize、wrap |
| Tab / Shift+Tab | `doc.command.indent-code-block` | UTF-16 范围的降序 edits；一份外层候选和一条内容历史；保留反向选区和运行样式 |
| 创建/配置多栏 | `insert-column-group` / `wrap-column-group` / `update-column-group` | 2–5 栏、稳定组/栏 ID、比例、间距、最小宽度、fixed/auto、shrink/stack |
| 添加/移除/移动栏 | `add-column` / `remove-column` / `move-column` | 添加真实输入段落；最少保留 2 栏；删除可保留内容或一并删除；不允许跨栏字段被反转 |
| 栏文字/插段 | `set-column-text` / `insert-column-paragraph` | LF 分隔的真实多个段落；插入已有嵌套段落前保留其真实容器；第一段保留请求 ID |

表中没有域前缀的短名均为 `doc.command.<短名>`。UI operation 只打开面板或将意图转入上述统一命令，Facade / Ribbon / 右键 / Tab 不分别修改模型。

<a id="doc-13-14-16-17-structured-blocks--4-事务权限输入会话和-ui"></a>

### 4. 事务、权限、输入会话和 UI

[document-structure-commands.ts](../../packages/office-studio/src/features/document/commands/document-structure-commands.ts) 对候选模型完成控件范围、字段端点/锁、TOC 父关系、批注锚点、注释故事与重新编号的处理；验证 story 和权限后发布。删除完整块控件由整体结构 reconcile 判断锁，inline 控件在删除资源阶段检查。有保留子块时清除其祖先派生 HTML；失败不发布部分候选。代码源编辑使用既有 [document-code-editing.ts](../../packages/office-studio/src/features/document/services/document-code-editing.ts) 与内容绑定服务。

命令通过 `DocumentCommand` / `applyDocumentEditorCommand` 进入 OfficeStudio 既有候选、事件、输入会话和按文档隔离的内容历史。新 `remove-structured-block`、`update-quote-style`、`indent-code-block`、`set-column-text`、`insert-column-paragraph` 已纳入注册和标签。模型级函数不另建历史栈；保存仍使用既有 `FDocument.save()` / savepoint。本地快照闭环的运行验证尚未执行。

[DocumentWorkbench.vue](../../packages/office-studio/src/components/DocumentWorkbench.vue) 打开面板时捕获 API 身份、unit、model revision、history/input generation、selection、block host。提交和关闭后的焦点恢复都重新验证上下文，拒绝旧 revision、重开后的 API、切换选区、失活和 composition。standalone 还检查模型对象、内容快照、父 modelValue 身份和输入 epoch，允许无文档 ID；同内容新对象也不能沿用旧设置目标。纯检查函数在 [document-structure-panel-state.ts](../../packages/office-studio/src/components/document/document-structure-panel-state.ts)。

新增 [DocumentStructuredBlockPanel.vue](../../packages/office-studio/src/components/document/DocumentStructuredBlockPanel.vue) 和修改过的 [DocumentCodeBlockPanel.vue](../../packages/office-studio/src/components/document/DocumentCodeBlockPanel.vue) 均使用 `antdv-next` Modal / Form / FormItem / Input / InputNumber / Select / Switch / ColorPicker / Checkbox / Button / Tooltip / Alert。样式使用 `theme.useToken()`，由应用统一 ConfigProvider 继承主题。画布输入继续使用 `antdv-next Input.TextArea`；本次没有新增原生表单控件或整页 contenteditable。明暗弹层、真实 Windows IME、焦点恢复和窄屏行为尚未运行验证。

<a id="doc-13-14-16-17-structured-blocks--5-facade公共偏移与持久化"></a>

### 5. Facade、公共偏移与持久化

- [document-structured-blocks.ts](../../packages/office-studio/src/api/document-structured-blocks.ts)：`FDocumentStructuredBlock` / `FDocumentQuote` / `FDocumentCallout` / `FDocumentCode`，提供 ID、查询、范围、逐段落文字、配置/颜色、插入、unwrap/remove/exit。包装只持有文档与 ID，每次重新解析当前模型，拒绝跨文档段落。
- [document-columns.ts](../../packages/office-studio/src/api/document-columns.ts)：`FDocumentColumnGroup` / `FDocumentColumn` / `DocsColumnPositions`，提供组/栏查询、配置、比例/间距、添加删除移动、逐栏文字/格式/段落和公开范围。Facade gap 及第二批新增的 horizontalPadding/minHeight 使用 pt，领域/Canvas 使用 CSS px（乘 4/3）；非法插入 gap 使用默认，非法 setGap 及新尺寸拒绝。Facade deleteColumn 使用 `keepContents:false`，对应公开破坏性删除；UI 可选择保留合并。
- [facade.ts](../../packages/office-studio/src/api/facade.ts) 的 Docs 方法接入这些包装；[index.ts](../../packages/office-studio/src/index.ts) 导出包装及相关配置、查询、范围和结构命令类型。未复制第二套 OfficeStudio / 历史实现。
- [document-body-write.ts](../../packages/office-studio/src/api/document-body-write.ts) / [document-body-codec.ts](../../packages/office-studio/src/api/document-body-codec.ts) 继续输出/读取真实结构标记、`blockRanges`、`columnGroups`、Code/Callout 配置及 officeStudio 来源。Column 范围扫描跳过栏间非打印 rangeStart/rangeEnd，并匹配嵌套 column 标记。

`DocumentBodyParagraphPosition.spans` 的 **source 是公开 stream 偏移，target 是段落局部 UTF-16 偏移**；writer 内部暂存 map 与输出 position 方向不同。公共 range 的文字相交判断使用 source，flat → public 使用 target。注释标签在本地可占多字符、公开占一个 U+FFFC，按 affinity 映射两端，不能混用线性等长映射。方向已在 [document-body-types.ts](../../packages/office-studio/src/api/document-body-types.ts) 注释，调用链位于 [document-public-body.ts](../../packages/office-studio/src/api/document-public-body.ts)。

逐栏 `getText()` 返回用 LF 拼接的普通段落文字；`getTextRange().getText()` 遵守既有公开契约，返回原始 dataStream 切片，包含 CR 段落标记和可能的非打印结构标记。两种 API 不共用文字预期。

Quote 左边框来源由 [document-structured-appearance.ts](../../packages/office-studio/src/features/document/model/document-structured-appearance.ts) 管理。实际导入来源为 `metadata.univerBodyParagraphSource.paragraph.paragraphStyle`，兼容旧直接结构；修复此前漏读 `.paragraph` 的颜色问题。writer 写真实 `paragraphStyle.borderLeft`，同时在导出 paragraph 的 officeStudio.metadata 写 `documentQuoteBorderSource: { version:1, quoteId, generated, original? }`，不修改输入模型。重复保存/重开仍保留引用前的作者边框；unwrap 仅在 quoteId 与当前 generated 边框都匹配时恢复 original 或移除 generated。没有来源、作者独立改过边框或来源不匹配时保留原边框，不能推断所有上游 borderLeft 都由 Quote 产生。

本轮保存/重开只涉及前端 body 和领域快照草稿。DOCX / DOC 二进制来源映射、真实写出、Office 独立重开不在本轮已证实能力内，仍需 DOC-22 适配及样本验收。

<a id="doc-13-14-16-17-structured-blocks--6-布局与代码编辑边界"></a>

### 6. 布局与代码编辑边界

[document-structural-layout.ts](../../packages/office-studio/src/features/document/layout/document-structural-layout.ts) 和 [document-table-measurement.ts](../../packages/office-studio/src/features/document/layout/document-table-measurement.ts) 保留内层 Code 的 containerId / 语言 / 行号标注，外层容器不覆盖它们。`wrap:false` 保持长逻辑行，tab 用测得的空格宽度建立 tab stop，源中仍是一个 UTF-16 tab。渲染使用既有 Code tokenizer 和 Canvas 容器装饰，未把高亮 HTML 变为唯一内容模型。

Column SHRINK 保持声明的 gap 与最小宽度，只压缩超过最小宽度的部分；不足容纳所有 minima 时允许实际溢出，不能无声改 gap。STACK 在不足容纳 minima 时纵向排列并使用整个宿主宽度。算法依据固定 OSS [column.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/engine-render/src/components/docs/layout/block/column.ts) 的 `calculateColumnGroupLayout` / `compressToFit`，本地保持自己的树/节流布局；不声称已经完成性能优化。

<a id="doc-13-14-16-17-structured-blocks--7-测试草稿与本轮静态检查"></a>

### 7. 测试草稿与本轮静态检查

初批四份草稿及后续新增/扩展草稿均**未执行**；Canvas/辅助布局草稿和 26 个新增用例见 [第二批记录](DOC-13-14-16-17-blocks.md#doc-13-14-16-17-canvas-interactions--7-测试草稿与未验收项)，Code/PopMenu 的 56 个新增用例及接口见 [第三批记录](DOC-13-14-16-17-blocks.md#doc-13-14-16-17-code-popmenus--6-草稿静态核对与剩余缺口)，Quote/段落分页的 37 个新增草稿见 [第四批记录](DOC-13-14-16-17-office-layout.md#doc-16-quote-pagination--6-草稿数量静态核对与剩余缺口)。初批范围如下：

| 文件 | 有意义的预期范围 |
| --- | --- |
| [document-structured-blocks.contract.test.js](../../packages/office-studio/tests/document-structured-blocks.contract.test.js) | 半开/反向 wrap、颜色与混合 runs、字段/控件锁失败原子性、批注/note 删除与迁移、2–5 栏/ID/嵌套多行插入/字段反转、Tab/Shift+Tab/emoji |
| [document-structured-body-layout.contract.test.js](../../packages/office-studio/tests/document-structured-body-layout.contract.test.js) | body 往返与输入不变、Quote 边框来源恢复、嵌套栏/SDT 标记、SHRINK/STACK、nowrap/tab、嵌套 Code、公共偏移/单 token note、standalone 会话身份 |
| [document-structured-facade.contract.test.js](../../packages/office-studio/tests/document-structured-facade.contract.test.js) | 实际 OfficeStudio/FDocument 命令与撤销、快照保存重开、颜色/配置、pt/px、逐栏段落/范围、取消/权限/跨文档错误 |
| [document-structured-workbench.browser.test.js](../../packages/office-studio/tests/document-structured-workbench.browser.test.js) | 实际 Canvas + ConfigProvider + antdv-next、Tab 历史、旧 revision/重开拒绝、无 ID standalone/相同父快照替换、明暗控件/焦点、合成 composition 保护 |

本轮逐份静态阅读了以上草稿与相关调用链，并修正 TextRange 的 CR dataStream 预期。使用 `git status` / `git diff`、UTF-8 源码阅读、`rg` 和只读 Python 提取 Pro schema 进行检查；这些不是测试通过记录。浏览器草稿的合成 composition 不能作为真实 Windows 输入法验收；尚未补专门的“内容绑定改变缩进计划”失败草稿。

<a id="doc-13-14-16-17-structured-blocks--8-剩余缺口"></a>

### 8. 剩余缺口

1. **入口与交互**：Quote/Callout 本地组位置与上游 MEDIA 有差异；第三批已接六种 paragraph 挂载、表格下方、Code 字体/语言/More 和 mobile Drawer。完整基础菜单组合、触控和运行态溢出仍未验收，具体来源及表后便利扩展见第三批记录，不能用四动作或入口数量证明全部 Pro 对齐。
2. **代码块**：第三批以固定 Prism 1.30.0 替换旧九语言 regex，装载固定 21 项对应 grammar，真实容器和旧 paragraph metadata 都保留未知作者语言；新增真实整块字体命令、Facade 和 Ant 弹层。七类 Canvas 颜色、未知 grammar 纯文本回退与上游有差异，复杂语言/字体/IME 和运行态行为仍需验收。长行滚动投影、裁剪、命中与光标路径继续保留，见第二、第三批记录。
3. **引用分页**：第四批已落盘四项段落属性、Quote keepLines / widowControl / 相邻 keepNext 生成及作者恢复、共享分页/命令/历史/公共 body 接线，全部未运行验收。原生 DOCX 四项读写、Office 样本和复杂 keep 兼容场景仍需实现或验收，见 [第四批记录](DOC-13-14-16-17-office-layout.md#doc-16-quote-pagination)。
4. **多栏**：第二批已接上游默认 minHeight 72、horizontalPadding 8、显式尺寸、拖拽/键盘调宽及等宽上下文，并补正文/表格/辅助 host 真实布局路径。traditional/modern 限制、上游手柄最小可见高度差异、超大 minHeight 和全部嵌套/分页场景仍未验收，见第二批记录。不得把代码接线推断成所有模式闭环。
5. **保真**：上游导入的 Quote 边框若没有本地来源记录，无法确认引用前边框，保留为未核实作者格式；Office 二进制映射、字段/控件/note/表格混合文件、独立重开、复制粘贴全部结构组合还需样本。
6. **验证**：前端类型、构建、四份草稿、真实浏览器/IME、主题/焦点、WebGPU/Canvas2D、Office 文件和大样本性能均未运行。首屏、滚动、编辑、缩放、主线程长任务、Worker/WASM 复制与内存无本轮实测，继续未验收。

2026-11-29 续接补[DOC-13/22 字体 Tab 度量、原生停站与默认间隔](DOC-13-code-layout.md#doc-13-22-code-tab-metrics-2026-11-29)：统一代码段首基准、真实浏览器字体准备、嵌套表格测量/原生投影和保存重开草稿，移除 writer 固定 8px 网格；新增 34 声明 / 35 展开用例，运行 0。随后补[原生 right/center 与前导符](DOC-13-code-layout.md#doc-13-22-native-code-tab-alignment-2026-11-29)，新增 10 声明 / 13 展开，运行 0；十进制/bar/未知停站及 Office/性能仍有明确缺口。

2026-11-29 第十三批续接见[表格跨内容区与结构后代](DOC-06-tables.md#doc-06-13-22-table-host-facade-2026-11-29)：结构内表格发现、批量命令后代、所有权与资源过滤改为共用完整树 visitor，新增草稿覆盖 nested locks/fields/ACL；全部运行 0。

中央功能清单由主任务维护；本证据记录真实前端改动和待完成项，不将开发进度改写为产品验收。
