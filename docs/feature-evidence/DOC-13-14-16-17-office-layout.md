# Docs 结构容器原生保真、宿主宽度与引用分页

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [DOC-13 / 14 / 16 / 17 / 22 原生结构容器续接](#doc-13-14-16-17-22-native-structures-2026-11-29)
- [DOC-13 / 14 / 16 / 17 / 22 结构宿主宽度与原生响应式投影](#doc-14-22-native-structure-widths-2026-11-29)
- [DOC-16 Quote 与段落分页：第四批前端实现记录](#doc-16-quote-pagination)

<a id="doc-13-14-16-17-22-native-structures-2026-11-29"></a>

<a id="doc-13-14-16-17-22-native-structures-2026-11-29--doc-13--14--16--17--22-原生结构容器续接"></a>

## DOC-13 / 14 / 16 / 17 / 22 原生结构容器续接

日期：2026-11-29。状态：**开发中、未验收**。本批先实现并补草稿，只运行只读语法、引用、来源路径、文档链接、计数和 diff 检查；未运行测试、类型检查、前端构建、Cargo/WASM、dev、浏览器、Office 往返或性能基准。

同日续批已补[实际 section/story/cell 宿主几何、原生 stack/shrink 和 sectionLayout.geometry 重开](DOC-13-14-16-17-office-layout.md#doc-14-22-native-structure-widths-2026-11-29)。下文关于“当前仅首个 page 宽度、stack/shrink 未映射”的初批缺口由续批实现和更具体边界替代，所有运行验收仍后置。

<a id="doc-13-14-16-17-22-native-structures-2026-11-29--依据与边界"></a>

### 依据与边界

沿用[结构块完整入口清点](DOC-13-14-16-17-blocks.md#doc-13-14-16-17-structured-blocks)、[Canvas/辅助宿主](DOC-13-14-16-17-blocks.md#doc-13-14-16-17-canvas-interactions)、[Code 属性与字体](DOC-13-14-16-17-blocks.md#doc-13-14-16-17-code-popmenus)及[原生标题属性](DOC-04-outline-toc.md#doc-04-22-native-heading-collapse-2026-11-29)。固定上游仍为 Univer v1.6.0，`E:\rust_test\univer` 的提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`，没有新增 Ribbon 根入口或函数。

Pro 数据/公开行为来源：研究缓存 `.research.local/univer-1.6.0/packages/{docs-code,docs-column,docs-quote,docs-callout}/lib/types` 的 Facade/模型，以及对应 `-ui` 发布包的菜单。具体路径与符号已在原清点列明。本批借鉴其容器数据、独立栏和配置，不安装商业 SDK。

原生映射参考 Microsoft 的 [Word 表格](https://learn.microsoft.com/en-us/office/open-xml/word/working-with-wordprocessingml-tables)、[段落](https://learn.microsoft.com/en-us/office/open-xml/word/working-with-paragraphs)、[块级 SDT 内容](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.sdtcontentblock?view=openxml-3.0.1)、[表格边框](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tableborders?view=openxml-3.0.1)和[单元格边距](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tablecellmargindefault?view=openxml-3.0.1)。这些公开资料说明 OOXML 结构；当前没有以 Word/LibreOffice 实测证明像素或交互等价。

所属为 Docs 模型/IO 适配：前端领域树继续权威，Rust writer 在既有写出 Worker 内消费 JSON 快照并生成原生树；所有资源 planner 随后读取同一投影树。没有增加 Worker 消息、共享 IO DTO、WASM 导出或第二套权威文本/公式引擎。跨边界 JSON/UTF-8、TypedArray 及 ZIP 复制继续计量，未声称端到端零拷贝或实测优化。

<a id="doc-13-14-16-17-22-native-structures-2026-11-29--原生表示"></a>

### 原生表示

| 结构 | 当前原生写出 | 重建使用的数据 |
| --- | --- | --- |
| columns | 单行无框表格，2–5 个真实单元格独立流；比例列宽、gap/padding 单元格边距、minHeight 原生 atLeast 行高 | 当前表格的真实各 cell.blocks；当前列宽/边距/行高更新相应配置 |
| quote | 一个真实内容单元格和原生左边框；不是一段回退文本 | 当前子块、表格/图片、原生线色与保留的原生属性 |
| callout | 有图标时两个单元格：真实图标段落与正文；无图标时一个单元格；原生底色/边框/边距 | 当前图标和正文；有额外文字/对象/锚点时保留普通表格 |
| code | 真实等宽文本段落；开启行号时独立行号单元格；wrap/段距/原生 tab stops | 当前正文段落/配置；行号被编辑时保留普通表格 |

所有容器均以普通块级 richText SDT 包裹真实表格，tag 为 `office-structure:v1:<kind>`。复用 `customXml/office-content-controls.xml` 的现有属性来源条目；`metadata.officeStructure={version:1,kind,block,presentation}` 只保留容器属性、配置及外观基线，主动去掉 children、runs 和 columns[].blocks。实际文字、图片、嵌套表格、字段、列表和用户 SDT 均走原生内容和既有资源 writer。

原生容器 ID 作为投影 table ID，原作者段落保持自身 ID。空或只有对象且没有输入锚点的内容组会增加真实空段落，重开后保留为可编辑空子块；这是一项数据归一化，不把原容器正文藏在 JSON 回退中。100,000 作者块、64 层结构和 8 MiB 容器属性预算会明确拒绝越界；原生表格/SDT/ZIP 还继续执行各自的既有预算。

body、实际输出的 header/footer 六类 story、普通 footnote/endnote 及 active/dormant 特殊 note story 使用同一投影。特殊 note 的相同原生/公开身份先用既有去重契约确定唯一逻辑 owner，活动/休眠别名回写同一投影，避免重复生成 SDT。链接到前节的暂存 header/footer 不生成未输出的内部控件；这不证明其休眠内容已经有完整的 Office 持久化映射。

<a id="doc-13-14-16-17-22-native-structures-2026-11-29--重开属性来源和锁"></a>

### 重开、属性来源和锁

[documentNormalizer.ts](../../packages/office-studio/src/parser/documentNormalizer.ts) 先执行现有原生 SDT 水合，再执行 [documentStructures.ts](../../packages/office-studio/src/parser/documentStructures.ts)。容器属性来源必须通过原有 sdtPr/sdtEndPr 属性签名，且当前 SDT 必须拥有唯一完整布局表格。Word 修改正文不会恢复旧文字；Word 修改 tag、alias、lock 或未知 SDT 属性导致签名失效时，保留当前普通表格和原 SDT，不应用旧容器配置。

成功重建后移除自己的内部边界控件，用户控件仍保留并重新连接真实父级；原生边界属性保存在 `metadata.officeStructureBoundary`，原生 table/row/cell 属性骨架和当前作者基线保存在 `metadata.officeStructureNative`。两者均不保存旧 children 正文。文本编辑后仍可复用原生外观；显式配置改变时保留原生属性 capsule，受管理的几何/外观值再由既有 table adapter 合并。原生当前字体和未改 tab 配置的当前 native tab stops 保留；显式字体/tabSize 改变才应用新设置。

当前边界自身有内容/外壳锁时保持真实表格+SDT，以现有控件服务执行锁，不能移除控件后绕过锁。新增/合并行、用户 row SDT 拥有布局行、图标/行号自身拥有内联控件、批注、书签、超链接、注释引用或锁端点时也保留真实内容和来源。解除这些条件后才可按规则重建；不能把这些保留路径记成结构模式的完整编辑验收。

旧 flat story locks 在写出时按原作者段落 ID、本地 UTF-16 端点和现有 page-field input-object 坐标重映射，包含插入图标/行号前后的换行；前端水合执行反向映射。穿过装饰但端点在作者段落上的锁保持作者端点；端点在装饰本身的锁保持普通表格。代理对拆分、反向/无宿主端点拒绝，原 note-boundary 和字段范围继续使用既有实现。

辅助 story 的来源 guard 仅允许当前同一真实宿主内、保留完整 expanded-name 属性的原生 SDT；每个证明只能消费一次。锁、alias、tag、sdtEndPr 和未知命名空间属性均参与比较。已映射 wrapper 内的当前内容仍递归检查，drawing/修订/未知对象等既有未映射来源继续拒绝；带未映射 wrapper attributes 的来源不会被放行。

<a id="doc-13-14-16-17-22-native-structures-2026-11-29--修改模块和草稿"></a>

### 修改模块和草稿

生产文件：

- writer 投影与适配：[docx_structures.rs](../../crates/office-writer/src/docx_structures.rs)、[docx_structure_layout.rs](../../crates/office-writer/src/docx_structure_layout.rs)、[docx_structure_code.rs](../../crates/office-writer/src/docx_structure_code.rs)、[docx_structure_locks.rs](../../crates/office-writer/src/docx_structure_locks.rs)、[docx.rs](../../crates/office-writer/src/docx.rs)。
- 辅助边界：[docx_block_hosts.rs](../../crates/office-writer/src/docx_block_hosts.rs)、[docx_story.rs](../../crates/office-writer/src/docx_story.rs)、[docx_story_source_guard.rs](../../crates/office-writer/src/docx_story_source_guard.rs)。
- parser 与归一化：[document_content_controls.rs](../../crates/office-parser/src/document_content_controls.rs) 仅挂载实际包草稿；[documentStructures.ts](../../packages/office-studio/src/parser/documentStructures.ts)、[documentStructureLocks.ts](../../packages/office-studio/src/parser/documentStructureLocks.ts)、[documentNormalizer.ts](../../packages/office-studio/src/parser/documentNormalizer.ts)。

本批新增 **43 条草稿声明，运行 0**：

| 文件 | 新增声明 | 范围 |
| --- | ---: | --- |
| [docx_structures_tests.rs](../../crates/office-writer/src/docx_structures_tests.rs) | 16 | 四类型真实 native XML、属性不存正文、资源/字段/标题/用户控件、所有输出宿主、锁/字段偏移、样式来源、空块/预算/身份及普通文档契约 |
| [docx_story_source_guard_tests.rs](../../crates/office-writer/src/docx_story_source_guard_tests.rs) | 4（文件共 11） | 真实当前 SDT/属性保留、宿主隔离、陈旧/重复证明、wrapper 内未映射内容 |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 5 | writer→真实 ZIP→Duke parser；native 文字/列宽/alias/扩展属性变更、辅助 story 与用户控件 |
| [document-structures-office.contract.test.js](../../packages/office-studio/tests/document-structures-office.contract.test.js) | 16 | 四类水合、实际 normalizer 顺序、当前内容/外观/嵌套/锁/父级、source fallback、共享历史/公开重开 |
| [document-structured-workbench.browser.test.js](../../packages/office-studio/tests/document-structured-workbench.browser.test.js) | 2（文件共 38） | 水合后的真实 Canvas Code/Quote 编辑、历史、布局、主题和公开重开 |

[合成原生夹具](../../packages/office-studio/tests/fixtures/document-native-structures.js) 提供当前 table/SDT/DTO，浏览器草稿没有调用 Rust/WASM 或真正 Office。Rust 包编辑模拟外部应用修改真实 XML，同样不替代独立 Word/LibreOffice 重新应用和重开。

<a id="doc-13-14-16-17-22-native-structures-2026-11-29--静态结果与仍需完成"></a>

### 静态结果与仍需完成

最终静态核对：12 个 Rust 文件以只读 `rustfmt --emit stdout --config skip_children=true` 解析通过；6 个 TS/mjs 文件及 1 段浏览器内嵌脚本解析通过，25 处 Rust 模块路径、66 处本地 import 和三份本批证据的 85 个相对链接均存在，错误 0。`git diff --check` 通过（只有既有 LF/CRLF 提示）。没有执行这些测试模块、类型检查或产品代码，最终状态仍为未验收。

以下保留为真实差异或未完成项，不缩减目标：

- Word 使用真实 layout table，现代独立栏没有 Word 媒体查询；续批已根据实际 section/story/cell 几何写静态 stack 行或保 minima 的 shrink 溢出，并补原生节几何重开。多消费页/续页动态变化、非等宽原生节栏及真实样本验收仍见续批缺口，不能声称所有 Office 布局等价。
- Callout 圆角及半透明边框没有等价的普通 Word 表格属性；配置仍保留，原生边框颜色走既有颜色合成。Code tab 的固定字符宽换算由[后续真实字体度量链路](DOC-13-code-layout.md#doc-13-22-code-tab-metrics-2026-11-29)替代，仍未验收；行号单元格不是 Word 的编辑器行号 gutter，长行/分页、语法着色、辅助故事换行等效果尚未独立测量，不能声称像素等价。
- 非标准拓扑、装饰拥有额外语义、原生锁边界和 source 签名失效时，保留真实普通表格/SDT，结构专用交互仍需相应进一步映射；未知对象/修订等原有 story 来源缺口仍明确拒绝导出。活动之外暂存的 linked header/footer 仍需其独立 Office 来源策略。
- 作者配置变动会重新应用相应受管理的表格外观，未知属性 capsule 保留；对 Word 独立改变的所有受管理属性是否符合最终产品交互，仍需逐项文件样本核对。
- 全套新增草稿、真实 Rust→WASM→Worker→normalizer→Canvas→编辑→DOCX 保存的集成链，以及 Windows IME、主题/焦点、WebGPU/Canvas2D、Word/LibreOffice、普通/大样本性能和内存均待统一验证。没有上述结果，不把本批计为 DOC-13/14/16/17/22 或全部 65 组验收完成。

本批未新增 UI 控件，继续复用 Vue/antdv-next 编辑桥、原属性面板、统一 ConfigProvider 和主题；上述浏览器交互仍属于未运行草稿。

---

<a id="doc-14-22-native-structure-widths-2026-11-29"></a>

<a id="doc-14-22-native-structure-widths-2026-11-29--doc-13--14--16--17--22-结构宿主宽度与原生响应式投影"></a>

## DOC-13 / 14 / 16 / 17 / 22 结构宿主宽度与原生响应式投影

日期：2026-11-29。状态：**开发中、未验收**。续接[原生结构容器批](DOC-13-14-16-17-office-layout.md#doc-13-14-16-17-22-native-structures-2026-11-29)，本轮直接补生产链路和草稿；测试、类型检查、构建、Cargo/WASM、dev、浏览器、Office 与性能继续后置。新增入口、Ribbon 根和函数均为 0，全部 65 组仍未验收。

<a id="doc-14-22-native-structure-widths-2026-11-29--固定依据与实际问题"></a>

### 固定依据与实际问题

参考仍为 Univer v1.6.0、`E:\rust_test\univer@eaf4cfa04fabdbcfc922c692f3450459f8a29546`。

- 固定 OSS `packages/engine-render/src/components/docs/layout/block/column.ts`：`calculateColumnGroupLayout`、`shouldStack`、`allocateHorizontalWidths`、`compressToFit`。先扣 gap，再按比例分配；不足最小宽度时 STACK 纵排，SHRINK 仅压缩超过 minima 的部分，仍不足时保留真实溢出。
- 固定 `packages/core/src/types/interfaces/i-document-data.ts`：`ColumnResponsiveType` / `IColumnGroup`。Pro 发布类型 [.research.local/univer-1.6.0/packages/docs-column/lib/types/facade/f-document-column-group.d.ts](../../.research.local/univer-1.6.0/packages/docs-column/lib/types/facade/f-document-column-group.d.ts) 继续给出 modern、2–5 个独立栏与同一内容 mutation 契约。入口完整清点沿用[结构块记录](DOC-13-14-16-17-blocks.md#doc-13-14-16-17-structured-blocks)，未重复把菜单数当能力证明。
- OOXML 的列属性依据 Microsoft [Columns](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.columns?view=openxml-3.0.1) 和 [Word 列定义实现说明](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/ef7027d4-e05d-473b-8777-dcc2aee91935)。等宽/非等宽列有不同属性来源；Word 默认 equalWidth 为 true。原生静态表格无法据此被称作具有 Canvas 的动态响应式能力。

上批投影恒用文档 page 的宽度，按 cell 顺序猜列、没有完整处理合并和继承 margin；已有 native sectPr 也重复使用全局 page。更窄的节栏或单元格可能因此得到过宽结构。原生 column group 未先扣 gap，且在最小宽度不足时直接拒绝，未实现既有 Canvas 的 stack/shrink 结果。本批修这些具体断点。

<a id="doc-14-22-native-structure-widths-2026-11-29--共用几何和实际输出"></a>

### 共用几何和实际输出

[docx_section_geometry.rs](../../crates/office-writer/src/docx_section_geometry.rs) 为 native sectPr 和结构投影提供同一内部 Plan。与前端 `documentEffectiveSectionSetup` 对应：传统模式按所在节覆盖页尺寸/边距；没有覆盖时用 model.page，不把前一节设置错误地全局套用。modern 使用当前文档宽度与既有 `200/3` CSS px 固定页边距规则。0 页边距保持为 0。

| 宿主 | 投影采用的宽度 |
| --- | --- |
| 正文根结构 | 当前逻辑节的正文宽度，扣等宽节栏 gap 后再除 columnCount |
| 当前独立 header/footer 六种 story | 所在节整段正文区宽度，不再误用单个正文栏 |
| 多节链接的同一原生 story | 该源 story 所有实际消费节的最窄整段正文宽度；仅输出一份 source/control |
| 普通 table/cell、水平合并、竖向 continuation | 与真正 native writer 共用 validated Grid、colspan 和本地 twip 舍入；再扣 cell margin 或 table.cellMargin |
| quote / callout / code 内部 | 使用其真实 native cell 内宽；Quote 左 inset、Code 44px gutter 和 wrap:false 底部空间与当前 Canvas 规则接齐 |
| 独立 columns 内部 | 用当前 host 先分配各栏，再扣该栏 horizontalPadding；stack 时使用每行对应的整段宽度 |
| footnote | 按引用所属节、有效脚注列数及同一 gap 规则算正文列宽；同一 note 跨多个引用节取最窄静态宽度 |
| endnote | docEnd 使用最后节整段正文宽；sectEnd 根据延期标志确定实际逻辑目标节 |
| 全局特殊 note story | 采用所有节的最窄整段正文宽，active/dormant 仍共用原有来源去重 |

已有普通表格即使不含现代结构也使用相同 host width。`docx_table.rs::projection_cells` 复用其真实合并网格、列宽和 margin adapter；不再依赖 `columnIndex ?? 0` 或用存储 cell 个数代替逻辑列数。正文分节写出使用各自真实 page、边距、方向、等宽 `<w:cols>`、显式页码起始及 header/footer 距离；`unspecified` 分节类型保持未显式指定，不输出非法枚举。

这是名义排版与 Office 格式投影，未执行字体度量或物理分页计算。Word 自己的自动表格布局/分页、note 续页跨不同物理页宽、多个消费页复用同一 story 的动态重排仍需独立验收。选择最窄静态宽度用于单个原生部件，不能据此宣称 Word 与每一页 Canvas 自动重排完全相同。

<a id="doc-14-22-native-structure-widths-2026-11-29--stack--shrink-的可编辑-native-策略"></a>

### stack / shrink 的可编辑 native 策略

`docx_structure_layout.rs::column_layout` 与既有 Canvas 按同一数学契约分配语义栏宽：

1. 先从当前 host 扣 `gap × (栏数−1)`；按 widthRatio 分配并应用 minWidth。
2. 只从超过 minima 的部分按比例压缩。SHRINK 不改 gap、不裁掉 minima；不足时原生表格有真实水平溢出。
3. STACK 超过阈值时写 **N 行 × 1 列**真实布局表格，每个单元格仍只拥有本栏当前子块；gap 作为行底部 cell margin，atLeast 行高包含该段 gap。相同的原生块级 SDT 包裹完整表格。
4. 水平模式把 gap 的一半分配给相邻 cell 的物理宽度与 margin，使实际正文起点/内宽对应 Canvas 的语义栏宽。极小几何受 Word 至少一 twip 的原生网格粒度约束，不能宣称亚 twip 像素一致。

`metadata.officeStructure.presentation` 增加内部 `mode`、`hostWidth` 与属性级 rows 基线；`officeStructureNative` 保存 hostWidth。页面/节/父 cell 可用宽度改变后，重新按当前配置投影，可以 horizontal ↔ stacked 转换；转换仍按作者栏顺序保留当前 children 和 native 属性 capsule，不把正文恢复为 JSON 回退。

`documentStructures.ts` 现在可从来源明确的 N 行单列表格重建 columns。当前多出/删除的行、合并、用户 row SDT 等不具唯一作者映射时仍保留当前普通表格/控件。重建后的 Canvas 继续按当前 frame 调 `documentColumnWidths` 动态排布；原生文件保存的是该次几何 Plan 的静态结果。回到更宽的工作台，不以文件旧 stack mode 强迫 Canvas 永久纵排。

原生当前列宽变更扣除原生 gap 分配后再更新 widthRatio，避免把间距当作栏内容比例。未改宿主宽度和受管理配置时保留当前 native 外观；宽度或对应设置改变时重新应用受管理几何，未知 table/row/cell 属性来源继续保留。

<a id="doc-14-22-native-structure-widths-2026-11-29--原生重开接口"></a>

### 原生重开接口

在已有 Docs `DocumentSectionLayoutPayload` / `DocumentSectionLayoutDto` 中新增可选 `geometry`，版本 1；包括 page 尺寸、四边距、方向、等宽列数/间距/分隔、显式页码起始及 sectionStart 来源。Rust [document_section_geometry.rs](../../crates/office-parser/src/document_section_geometry.rs) 根据实际 namespace 读取当前 sectPr，不由 Vue 或正则猜 XML。

[documentSectionGeometry.ts](../../packages/office-studio/src/parser/documentSectionGeometry.ts) 先验证 DTO，再由 [documentNormalizer.ts](../../packages/office-studio/src/parser/documentNormalizer.ts) 设置首个真实 page 和每个 section.setup。节布局仍按已有 marker 归属，未把 sectionStart 按猜测索引重接到错误 marker。完整 sectPr 原文继续保留在既有 source DTO。

本批落盘时节模型只表达等宽栏。后续同日的[非等宽节栏批](DOC-03-columns-pagination.md#doc-03-12-22-explicit-section-columns-2026-11-29) 已补逐栏模型、Canvas、原生读写和静态可确定的缺省 gap（CT_Columns 720 twips / CT_Column 0）。本段原先的这两项缺口由续批替代；缺失 explicit width 或未映射 Word 内容仍保留 source 并拒绝覆盖。再续的[均衡与来源迁移批](DOC-03-columns-pagination.md#doc-03-12-14-22-column-balance-source-migration-2026-11-29) 补两个已核实旧 flag 的导出候选迁移，[旧快照打开批](DOC-22-office-preservation.md#doc-03-22-legacy-snapshot-open-2026-11-29) 已接入共享 Rust 水合与真实异步创建/文件导入。各项仍未验收，完整范围保持不变。

没有变更 Worker/WASM envelope、导出函数、shared crate 或 bulk buffer 协议。主线同时修改 parser `CellPayload` 其他区域；本子任务仅改 `DocumentSectionLayoutPayload` 和新增 Docs geometry 类型的对应区域，没有整体替换文件。

<a id="doc-14-22-native-structure-widths-2026-11-29--草稿静态检查及剩余工作"></a>

### 草稿、静态检查及剩余工作

本续批新增 **24 条草稿，运行 0**；与上批的 43 条分别计数：

| 文件 | 本批新增 | 范围 |
| --- | ---: | --- |
| [docx_structure_width_tests.rs](../../crates/office-writer/src/docx_structure_width_tests.rs) | 12 | 相同 8 案例、每节和各 story、链接源、合并/continuation、nested gutter/columns、note 目标、stack/shrink、缩页重投影、modern 和普通表格 |
| [document_section_geometry.rs](../../crates/office-parser/src/document_section_geometry.rs) | 3 | strict/别名/foreign、0 边距、非法/重复值、非等宽来源标记 |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 2（文件共 7） | writer→真实 ZIP→Duke parser 的每节几何及 stack 当前内容/descriptor |
| [document-structure-widths.contract.test.js](../../packages/office-studio/tests/document-structure-widths.contract.test.js) | 6 | 共享案例、实际 Canvas section/cell、stack 当前水合、变化拓扑保留、geometry normalizer/Canvas 和错误边界 |
| [document-structured-workbench.browser.test.js](../../packages/office-studio/tests/document-structured-workbench.browser.test.js) | 1（文件共 39） | 水合 stack 后窄 Canvas、responsive 历史、真实输入及公开保存重开 |

[共享案例数据](../../tests/fixtures/docs/column-layout-cases.json) 含 8 个固定输入/期望，用于两端数学契约核对；目前只解析数据，未执行任何业务算法。[原生夹具](../../packages/office-studio/tests/fixtures/document-native-structures.js) 扩展 stacked rows。上批两条旧宽度预期已按真实语义栏宽与物理 gap 调整，并未用一次语法检查宣称测试通过。

最终静态核对本批 23 文件：11 个 Rust 文件只读 rustfmt 解析、9 个 TS/mjs 文件及 1 段内嵌脚本解析通过；26 个 Rust 模块路径、83 处本地 import、两份本批证据的 39 个相对链接和 3 个固定源码路径均存在。共享 JSON 解析为 8 案例；文本和 `git diff --check` 通过（仅既有 LF/CRLF 提示），错误 0。没有运行测试、类型、构建或产品代码。

未完成或未验收：实际 Word/LibreOffice 的布局表格拆页与溢出、同源多节动态故事宽度、物理 note 续页跨不同宽度、普通 auto 表格的字体/内容固有宽度、原有 Callout 圆角/透明度和 Code 语法/行号显示差异。非等宽节栏/缺省 gap、最后文本片段异宽均衡、两个已知旧 flag 的导出迁移及旧快照打开时的 Rust 水合已由上述续批补生产链路与草稿，仍未验收；writer 尚无逐物理栏分页，取最窄静态栏宽，复杂对象均衡仍需实现。新增全链路草稿、Windows IME/主题/焦点、两渲染后端、真实 Office 重开和大样本性能/内存全部后置。本几何批没有新增可替换 UI；续批分节字段采用 Ant 控件和统一主题。

---

<a id="doc-16-quote-pagination"></a>

<a id="doc-16-quote-pagination--doc-16-quote-与段落分页第四批前端实现记录"></a>

## DOC-16 Quote 与段落分页：第四批前端实现记录

记录日期：2026-11-25。状态：**已落盘、未验收，前端开发中**。这是 [结构块初批](DOC-13-14-16-17-blocks.md#doc-13-14-16-17-structured-blocks)、[第二批 Canvas 交互](DOC-13-14-16-17-blocks.md#doc-13-14-16-17-canvas-interactions) 和 [第三批 Code / PopMenu](DOC-13-14-16-17-blocks.md#doc-13-14-16-17-code-popmenus) 的补充。按当前用户安排先实现、后统一验证，后端暂缓；本批没有运行测试、类型检查、构建、浏览器/dev、Cargo/Rust/WASM 或性能基准。

本批实现四项段落分页属性、Quote 自动生成规则及作者格式恢复、共享正文/notes 分页路径、Ant 段落设置控件和 Facade 命令接线。以下说明真实代码范围及草稿，不能视为全部 Docs / Pro、Office 文件或性能验收完成。

<a id="doc-16-quote-pagination--1-固定上游依据与入口口径"></a>

### 1. 固定上游依据与入口口径

参考 Univer v1.6.0，OSS 提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`，仓库 `E:\rust_test\univer`；Pro 类型和可读 ES 位于本项目 `.research.local/univer-1.6.0/packages`。缓存只用于研究，不作为生产商业 SDK 依赖。本批未新增在线演示或 Microsoft Office 文件验证。

| 来源 | 可观察契约 | 本地处理与差异 |
| --- | --- | --- |
| Pro [FDocument Quote 插入声明](../../.research.local/univer-1.6.0/packages/docs-quote/lib/types/facade/f-document.d.ts)，71–90 行 | Quote 每段写 `keepLines=TRUE`、`widowControl=TRUE`，直接相邻段落写 `keepNext=TRUE`，末段 FALSE；能容纳时传统模式保持整体，超高可拆，Modern / Unspecified 只保留属性 | 插入、包裹和转换进入 Quote 自动生成；显式 break、table 和嵌套对象截断直接文本邻接；超高按实际行高拆分 |
| Pro [docs-quote ES](../../.research.local/univer-1.6.0/packages/docs-quote/lib/es/index.js)，`b()` / `x()`、插入 `z`、退出 `B`、解包 `V`、样式 `H` / `S()` | 三项由插入 mutation 合并；Quote style 公开项为 lineColor / textColor；退出路径清理 keep 样式 | 保留既有颜色命令；本地用明确来源恢复引用前格式，保留作者覆盖，避免删除不能确认由 Quote 生成的属性；这属于更保守的保真差异 |
| OSS [IParagraphStyle](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/core/src/types/interfaces/i-document-data.ts#L1310)，1310–1357 行 | `keepLines`、`keepNext`、`pageBreakBefore`、`widowControl`；undefined 继承、FALSE 覆盖继承；传统模式应用 | 领域使用可选 boolean；公共 body 接收 boolean / BooleanNumber，作者写出为 0 / 1；四项均纳入 patch 和默认格式校验 |
| OSS [DocumentFlavor](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/core/src/types/interfaces/i-document-data.ts) | 0 Unspecified、1 Traditional、2 Modern、3 DrawingML | 公共来源及新切换使用 1；旧本地无公共来源的 0 保留传统兼容，导出公共快照转为 1；公共 0 保留不应用 |
| OSS [linebreaking.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/engine-render/src/components/docs/layout/block/paragraph/linebreaking.ts) 与 [quote-block-layout.spec.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/engine-render/src/components/docs/layout/block/paragraph/__tests__/quote-block-layout.spec.ts) | keepLines / keepNext / widow 优先关系、32 段扫描预算、显式 break 边界、可容纳和超高样本 | 初版保留32段上限；2026-12-04已按[ONLYOFFICE续修](DOC-02-paragraph-formatting.md#doc-02-pagination-keeps-2026-12-04)改为32段让出间隔及实际容量停止，避免截断可容纳长链；完整优先级仍未验收 |
| Pro [Quote UI schema](../../.research.local/univer-1.6.0/packages/docs-quote-ui/lib/es/index.js)，初批 [根及六种挂载清点](DOC-13-14-16-17-blocks.md#doc-13-14-16-17-structured-blocks--2-固定版-pro-入口清点) | 常规 INSERT → MEDIA，order 6，grid row 1 / column 6；六种 paragraph 挂载及 desktop/mobile PopMenu | 沿用前三批入口和命令；本批没有新增 Quote 分页专属 Ribbon 根 |

本批的四个 Checkbox 属于已有通用段落设置面板的**作者便利扩展**，不是上游新增的四个 Quote 根入口。常驻、扩展、溢出、上下文入口和 classic/grid 位置仍采用前三批清点口径；不以控件数量证明功能完成。已有 Quote / Callout 的常规分组布局差异仍保留。

<a id="doc-16-quote-pagination--2-模块归属模型和公开-body"></a>

### 2. 模块归属、模型和公开 body

按 [完整工作台架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture)，责任归 `features/document`：Vue 面板只发 patch；命令和服务管理作者内容；领域保存可序列化属性；layout 输出派生坐标。App.vue、store、解析器未新增业务。本批分页计算仍是现有主线程 TypeScript 路径；没有新增 Worker/WASM 控制或内存协议，也没有将其称为大样本性能方案。后续迁移仍受 [WASM 平台与内存契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract) 约束。

| 文件 | 本批作用 |
| --- | --- |
| [model.ts](../../packages/office-studio/src/domain/model.ts) 的 Docs 段落定义 | 新增四个可选 boolean；不写页号或 layout 坐标 |
| [document-paragraph-pagination.ts](../../packages/office-studio/src/features/document/model/document-paragraph-pagination.ts) | 字段目录、默认值解析、传统模式判断、Quote 来源生成/作者脱离/恢复/重算 |
| [document-default-style.ts](../../packages/office-studio/src/features/document/model/document-default-style.ts)、[document-settings.ts](../../packages/office-studio/src/features/document/services/document-settings.ts) | 默认格式与 patch 接受四项；非法数字、字符串、null 等领域值拒绝；同值 API 写入仍记录作者格式 |
| [document-body-style.ts](../../packages/office-studio/src/api/document-body-style.ts)、[document-body-paragraph.ts](../../packages/office-studio/src/api/document-body-paragraph.ts) | 公共字段读写、直接/继承/解析基线来源；未修改的继承值不 flatten 成直接格式，作者同值写入可写出 |
| [document-body-source.ts](../../packages/office-studio/src/api/document-body-source.ts) | 将分页解析基线列为派生来源，避免冒充作者 Office 字段 |
| [document-input.ts](../../packages/office-studio/src/api/document-input.ts)、[document-output.ts](../../packages/office-studio/src/api/document-output.ts) | 公共模式来源标记及旧本地 0 → 公共 Traditional 1 兼容 |
| [index.ts](../../packages/office-studio/src/index.ts) 的 Docs 导出区域 | 导出分页字段、解析/模式 helper 及类型 |

`documentParagraphStyleToBody(style, source?, resolution?)` 增加可选第三参数。保留未知 raw 字段及未改的直接/继承表达；没有来源基线时，已知作者分页属性写 BooleanNumber。导入命名样式先解析当前值并保存 baseline；默认/命名样式后续 live 更新的完整继承闭环仍待补和验收。

新持久 metadata：

- 文档 `documentFlavorContract: 'univer'` 区分公共模式契约。
- Quote `documentQuotePaginationManaged: 1` 标记本地受管理的规则。
- 段落 `documentQuotePaginationSource` 保存 version、quoteId、每项 generated / original / originalDirect / originalBaseline / originalAuthored、overrides。
- 段落 `univerParagraphPaginationResolution` 保存 version、inherited、baseline、可选 authored，属于解析来源信息。

生成规则只归属于相应 Quote。Enter / 合并 / 插入 / 删除后在同一候选中重算相邻与末段；显式作者操作，包括同值写入，使该项脱离后续自动重写。解包、移出受管理 Quote、转换离开 Quote 时，只恢复仍与 generated 匹配且来源归属可确认的属性；独立作者改动和没有可信来源的导入 keep 属性保留。body 通过 officeStudio.metadata 传递来源，使多次保存/重开后的恢复有信息依据。协作/后端保留这些扩展字段的需求由主任务维护，本批未实现原生 DOCX 来源映射。

<a id="doc-16-quote-pagination--3-命令facade内容锁与历史"></a>

### 3. 命令、Facade、内容锁与历史

[document-structure-commands.ts](../../packages/office-studio/src/features/document/commands/document-structure-commands.ts) 在 `wrap-structured-block`、`insert-structured-block`、`convert-structured-block` 进入 Quote 时生成规则；离开 Quote / unwrap 清理来源并恢复作者值。新建普通段落不从默认格式复制四项成直接格式，而由解析 helper 继续继承。

[document-commands.ts](../../packages/office-studio/src/features/document/commands/document-commands.ts) 在存在受管理 Quote 时，对候选执行编辑 → 分页重算 → 内容锁/变更权限检查 → 原子发布。段落格式命令先准备全部 style 与独立 metadata；任一目标失败时不提交部分格式。没有另建内容历史源，继续使用 OfficeStudio 按文档隔离的 undo / redo / savepoint。

[document-text-formatting.ts](../../packages/office-studio/src/features/document/services/document-text-formatting.ts) 对分页属性发生变化的整段检查前/后模型的 content control 锁，覆盖“插入点在锁外，但重算会改锁定段”的情况。现有锁定字段对段落格式的语义仍待确认，不能将此描述为已覆盖全部字段锁。

[document-facade.ts](../../packages/office-studio/src/features/document/services/document-facade.ts) 使用共用 paragraph patch 校验和作者标记。[facade.ts](../../packages/office-studio/src/api/facade.ts) 新增本地 `FDocument.formatParagraph(paragraphId, patch, segmentId='')`，按稳定段落 ID 和 note host 调用真实注册 `doc.command.format-paragraph`；`FDocumentParagraph.setParagraphStyle()` 改走同一路径。

可观察接口差异：

- paragraph API 事件从旧未注册的 `doc.command.set-paragraph-style` 变为已有共享 `doc.command.format-paragraph`。
- `{ field: undefined }` 继续是 no-op，不作为清除继承格式；四项真正设置值使用 boolean。
- `getParagraphStyle()` 保持原领域 style 形状，不无条件补四个 false；UI/布局通过 helper 解析默认值。
- 多段格式现在检查整段 content control 锁；不以局部选区绕开段落属性影响范围。

<a id="doc-16-quote-pagination--4-共享分页与装饰边界"></a>

### 4. 共享分页与装饰边界

新增 [document-pagination-rules.ts](../../packages/office-studio/src/features/document/layout/document-pagination-rules.ts) 和 [document-pagination-layout.ts](../../packages/office-studio/src/features/document/layout/document-pagination-layout.ts)，接入 [document-section-flow.ts](../../packages/office-studio/src/features/document/layout/document-section-flow.ts)、[document-paragraph-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-layout.ts)、[document-block-layout.ts](../../packages/office-studio/src/features/document/layout/document-block-layout.ts)。正文和 notes 使用同一 flow / preflight / line layout。

已写规则：

1. 传统模式 `pageBreakBefore` 在已有实际内容时转下一物理页；当前已是空页边界时复用，不制造二次空页。显式 page/column/section break 仍保持自身语义。
2. 可容纳的 keepLines 段或 keepNext 相邻链整体移到可用页/栏。初版最多32段的限制已由[2026-12-04续修](DOC-02-paragraph-formatting.md#doc-02-pagination-keeps-2026-12-04)替换为分批让出、按实际容量停止；后接表格首片段也参与预留，显式break和后段pageBreakBefore仍截断。
3. keepNext 链末段没有 keepLines 时只预留其一行开头；有 widowControl 时预留两行。超高前段的最后可行分片为后段开头预留空间。
4. 超高 keepLines 段在满高栏开始后允许拆分；使用真实可变行高，尽量避免首/末片段仅一行。只能容纳一行或超高单行时允许有限推进。
5. Quote 在消费外间距和捕获装饰起点前，以缩窄后的实际宽度与上下 padding 预检；能容纳的组一起移动。只有 padding 的新栏不误判为已有内容，避免超高 Quote 再跳一空页。
6. 可容纳的组合结合 note reference floor 整体移动；后续行仍遵守 reference floor。section columns 与正文共享规则；header/footer 固定 bounds 不等同正文物理分页。

[document-block-measurement.ts](../../packages/office-studio/src/features/document/layout/document-block-measurement.ts) 复用共用段落行测量，减少预测/实际两套 wrapping；[document-structural-layout.ts](../../packages/office-studio/src/features/document/layout/document-structural-layout.ts) 集中 decorated Insets，并向最后子段传 bottom padding。共用测量保留 UTF-16、不同字体行高、列表 marker、tab/目录页号 tab、Code 配置、note label；发生实际栏宽变化时只重排未放置文本后缀。

object-led 容器的预检只保证首个可见内容能开始；没有宣称完整实现 table-cell keep/widow、所有复杂对象/row 的 Word 分页优先级。本批复用真实段落/对象测量属于代码整合，没有端到端性能测量，不能称为已优化或达标。

<a id="doc-16-quote-pagination--5-ant-ui主题焦点与输入"></a>

### 5. Ant UI、主题、焦点与输入

[DocumentParagraphSettingsPanel.vue](../../packages/office-studio/src/components/document/DocumentParagraphSettingsPanel.vue) 在已有 Form / FormItem 中加入四个 `antdv-next Checkbox`：段中不分页、与下段同页、孤行控制、段前分页。显示 mixed / aria-checked，沿用即时单字段 patch 和 composition 暂存。说明文字明确传统模式应用，其他模式仍保留作者值。没有新增原生表单控件。

[document-paragraph-settings-state.ts](../../packages/office-studio/src/components/document/document-paragraph-settings-state.ts) 补完整 UI 默认值；[document-toolbar-state.ts](../../packages/office-studio/src/components/document/document-toolbar-state.ts) 的正文及 stories mixed 比较先解析四项默认值；[DocumentWorkbench.vue](../../packages/office-studio/src/components/DocumentWorkbench.vue) 的面板状态使用同一解析，传统模式切换写公共 1；[document-settings.ts locales](../../packages/office-studio/src/i18n/docs/locales/document-settings.ts) 增加中英文标签。

控件由统一 ConfigProvider 继承 theme；新增说明颜色使用 `theme.useToken()` 的 colorTextSecondary，边界/背景继续使用既有 token。关闭面板沿用当前 Canvas 输入焦点恢复，正文输入保持 `antdv-next Input.TextArea`。明暗主题、disabled/mixed、焦点和合成 composition 有草稿；真实 Windows IME、窄屏、触控及 WebGPU/Canvas2D 实际渲染均未运行验收。

<a id="doc-16-quote-pagination--6-草稿数量静态核对与剩余缺口"></a>

### 6. 草稿数量、静态核对与剩余缺口

本批新增 **1 份契约草稿**、扩展 **2 份既有集成/浏览器草稿**，新增 **37 个 test 声明**，全部未执行。另同步旧 settings 默认值预期和两个旧 Code→Quote 草稿，正确区分保留原 runs / ID 与新增 Quote 分页属性；这些调整不另计新增用例。

| 草稿 | 本批新增 |
| --- | --- |
| [document-quote-pagination.contract.test.js](../../packages/office-studio/tests/document-quote-pagination.contract.test.js) | 25 个：四项校验、默认/FALSE、命名来源、BooleanNumber、作者恢复、移出/相邻/break、重复 body 往返、模式、真实行高 widow、fit/oversized 段/Quote、hit offsets、keepNext 首尾、物理 break、section columns、真实 reference floor 路径、Enter、多段内容锁 |
| [document-structured-facade.contract.test.js](../../packages/office-studio/tests/document-structured-facade.contract.test.js) | 6 个：共享 command/history、Enter/merge、公共快照恢复、同值作者格式、锁/非法值/cancel、Quote→Code undo |
| [document-structured-workbench.browser.test.js](../../packages/office-studio/tests/document-structured-workbench.browser.test.js) | 6 个：真实工作台 fit/Canvas 命中、四个 Ant 控件和 mixed/中英/主题/history/focus、合成 composition、公共模式/body 重开恢复、超高装饰分片、真实 Canvas Enter/undo/redo/重开 |

浏览器草稿仍使用该文件的内联 fixture，新增 `?pagination=fitting|oversized`、`flavor` 和 `locale` 变体，没有另建不存在的 HTML fixture。fixture 对外保存/重开允许选择当前段落，避免分页场景强制选择 Code。全部草稿数量只描述可审阅代码，不是测试通过或行为覆盖完成记录。

静态工作仅为 UTF-8 阅读、rg、git status/diff、声明与本地链接/锚点核对；修正旧转换草稿预期和共享引用。未运行任何类型、测试、构建或浏览器命令。

仍需统一验证或继续实现：

1. 所有新增/修改源文件的类型、前端与契约/集成/浏览器运行验证；各控件主题、焦点恢复、真实 IME；两种渲染后端的实际 frame、hit 和编辑闭环。
2. DOCX 真二进制四项 `<w:keepLines>` / `<w:keepNext>` / `<w:widowControl>` / `<w:pageBreakBefore>` 读写、Quote 来源保真及 Word 独立重开样本。后端按用户安排暂缓，不能用 body 草稿代替 Office 文件证据。
3. table-cell keep/widow、复杂 row/嵌套对象、Word compatibility 11–14 与 15+、嵌套多栏 notes、极端 padding/超高单行、连续节不同宽度和全部分页优先级样本。
4. 默认/命名样式 live 更新继承完整闭环；全项目 notes/outline/toc 既有旧 0 判断尚未统一，本批只处理分页 helper、公共输入/输出及模式切换。
5. header/footer 固定 bounds 的保真边界；字段 locked 对整段格式的语义；所有权限、粘贴/复制、撤销组合、协作来源和历史冲突。
6. Worker/Rust/WASM 分页计算迁移与取消/内存协议、真实普通/大样本首屏/滚动/编辑/缩放/任务指标。本批没有设备、浏览器、帧时间、长任务、复制字节或内存实测，继续**未验收**。

中央功能清单和后端需求由主任务维护，本记录不缩减 Docs / Pro 完整范围。
