# DOC-13 / 14 / 16 / 17 / 22 原生结构容器续接

日期：2026-11-29。状态：**开发中、未验收**。本批先实现并补草稿，只运行只读语法、引用、来源路径、文档链接、计数和 diff 检查；未运行测试、类型检查、前端构建、Cargo/WASM、dev、浏览器、Office 往返或性能基准。

同日续批已补[实际 section/story/cell 宿主几何、原生 stack/shrink 和 sectionLayout.geometry 重开](DOC-14-22-native-structure-widths-2026-11-29.md)。下文关于“当前仅首个 page 宽度、stack/shrink 未映射”的初批缺口由续批实现和更具体边界替代，所有运行验收仍后置。

## 依据与边界

沿用[结构块完整入口清点](DOC-13-14-16-17-structured-blocks.md)、[Canvas/辅助宿主](DOC-13-14-16-17-canvas-interactions.md)、[Code 属性与字体](DOC-13-14-16-17-code-popmenus.md)及[原生标题属性](DOC-04-22-native-heading-collapse-2026-11-29.md)。固定上游仍为 Univer v1.6.0，`E:\rust_test\univer` 的提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`，没有新增 Ribbon 根入口或函数。

Pro 数据/公开行为来源：研究缓存 `.research.local/univer-1.6.0/packages/{docs-code,docs-column,docs-quote,docs-callout}/lib/types` 的 Facade/模型，以及对应 `-ui` 发布包的菜单。具体路径与符号已在原清点列明。本批借鉴其容器数据、独立栏和配置，不安装商业 SDK。

原生映射参考 Microsoft 的 [Word 表格](https://learn.microsoft.com/en-us/office/open-xml/word/working-with-wordprocessingml-tables)、[段落](https://learn.microsoft.com/en-us/office/open-xml/word/working-with-paragraphs)、[块级 SDT 内容](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.sdtcontentblock?view=openxml-3.0.1)、[表格边框](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tableborders?view=openxml-3.0.1)和[单元格边距](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tablecellmargindefault?view=openxml-3.0.1)。这些公开资料说明 OOXML 结构；当前没有以 Word/LibreOffice 实测证明像素或交互等价。

所属为 Docs 模型/IO 适配：前端领域树继续权威，Rust writer 在既有写出 Worker 内消费 JSON 快照并生成原生树；所有资源 planner 随后读取同一投影树。没有增加 Worker 消息、共享 IO DTO、WASM 导出或第二套权威文本/公式引擎。跨边界 JSON/UTF-8、TypedArray 及 ZIP 复制继续计量，未声称端到端零拷贝或实测优化。

## 原生表示

| 结构 | 当前原生写出 | 重建使用的数据 |
| --- | --- | --- |
| columns | 单行无框表格，2–5 个真实单元格独立流；比例列宽、gap/padding 单元格边距、minHeight 原生 atLeast 行高 | 当前表格的真实各 cell.blocks；当前列宽/边距/行高更新相应配置 |
| quote | 一个真实内容单元格和原生左边框；不是一段回退文本 | 当前子块、表格/图片、原生线色与保留的原生属性 |
| callout | 有图标时两个单元格：真实图标段落与正文；无图标时一个单元格；原生底色/边框/边距 | 当前图标和正文；有额外文字/对象/锚点时保留普通表格 |
| code | 真实等宽文本段落；开启行号时独立行号单元格；wrap/段距/原生 tab stops | 当前正文段落/配置；行号被编辑时保留普通表格 |

所有容器均以普通块级 richText SDT 包裹真实表格，tag 为 `office-structure:v1:<kind>`。复用 `customXml/office-content-controls.xml` 的现有属性来源条目；`metadata.officeStructure={version:1,kind,block,presentation}` 只保留容器属性、配置及外观基线，主动去掉 children、runs 和 columns[].blocks。实际文字、图片、嵌套表格、字段、列表和用户 SDT 均走原生内容和既有资源 writer。

原生容器 ID 作为投影 table ID，原作者段落保持自身 ID。空或只有对象且没有输入锚点的内容组会增加真实空段落，重开后保留为可编辑空子块；这是一项数据归一化，不把原容器正文藏在 JSON 回退中。100,000 作者块、64 层结构和 8 MiB 容器属性预算会明确拒绝越界；原生表格/SDT/ZIP 还继续执行各自的既有预算。

body、实际输出的 header/footer 六类 story、普通 footnote/endnote 及 active/dormant 特殊 note story 使用同一投影。特殊 note 的相同原生/公开身份先用既有去重契约确定唯一逻辑 owner，活动/休眠别名回写同一投影，避免重复生成 SDT。链接到前节的暂存 header/footer 不生成未输出的内部控件；这不证明其休眠内容已经有完整的 Office 持久化映射。

## 重开、属性来源和锁

[documentNormalizer.ts](../../packages/office-studio/src/parser/documentNormalizer.ts) 先执行现有原生 SDT 水合，再执行 [documentStructures.ts](../../packages/office-studio/src/parser/documentStructures.ts)。容器属性来源必须通过原有 sdtPr/sdtEndPr 属性签名，且当前 SDT 必须拥有唯一完整布局表格。Word 修改正文不会恢复旧文字；Word 修改 tag、alias、lock 或未知 SDT 属性导致签名失效时，保留当前普通表格和原 SDT，不应用旧容器配置。

成功重建后移除自己的内部边界控件，用户控件仍保留并重新连接真实父级；原生边界属性保存在 `metadata.officeStructureBoundary`，原生 table/row/cell 属性骨架和当前作者基线保存在 `metadata.officeStructureNative`。两者均不保存旧 children 正文。文本编辑后仍可复用原生外观；显式配置改变时保留原生属性 capsule，受管理的几何/外观值再由既有 table adapter 合并。原生当前字体和未改 tab 配置的当前 native tab stops 保留；显式字体/tabSize 改变才应用新设置。

当前边界自身有内容/外壳锁时保持真实表格+SDT，以现有控件服务执行锁，不能移除控件后绕过锁。新增/合并行、用户 row SDT 拥有布局行、图标/行号自身拥有内联控件、批注、书签、超链接、注释引用或锁端点时也保留真实内容和来源。解除这些条件后才可按规则重建；不能把这些保留路径记成结构模式的完整编辑验收。

旧 flat story locks 在写出时按原作者段落 ID、本地 UTF-16 端点和现有 page-field input-object 坐标重映射，包含插入图标/行号前后的换行；前端水合执行反向映射。穿过装饰但端点在作者段落上的锁保持作者端点；端点在装饰本身的锁保持普通表格。代理对拆分、反向/无宿主端点拒绝，原 note-boundary 和字段范围继续使用既有实现。

辅助 story 的来源 guard 仅允许当前同一真实宿主内、保留完整 expanded-name 属性的原生 SDT；每个证明只能消费一次。锁、alias、tag、sdtEndPr 和未知命名空间属性均参与比较。已映射 wrapper 内的当前内容仍递归检查，drawing/修订/未知对象等既有未映射来源继续拒绝；带未映射 wrapper attributes 的来源不会被放行。

## 修改模块和草稿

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
| [document-structures-office.contract.test.mjs](../../packages/office-studio/tests/document-structures-office.contract.test.mjs) | 16 | 四类水合、实际 normalizer 顺序、当前内容/外观/嵌套/锁/父级、source fallback、共享历史/公开重开 |
| [document-structured-workbench.browser.test.mjs](../../packages/office-studio/tests/document-structured-workbench.browser.test.mjs) | 2（文件共 38） | 水合后的真实 Canvas Code/Quote 编辑、历史、布局、主题和公开重开 |

[合成原生夹具](../../packages/office-studio/tests/fixtures/document-native-structures.mjs) 提供当前 table/SDT/DTO，浏览器草稿没有调用 Rust/WASM 或真正 Office。Rust 包编辑模拟外部应用修改真实 XML，同样不替代独立 Word/LibreOffice 重新应用和重开。

## 静态结果与仍需完成

最终静态核对：12 个 Rust 文件以只读 `rustfmt --emit stdout --config skip_children=true` 解析通过；6 个 TS/mjs 文件及 1 段浏览器内嵌脚本解析通过，25 处 Rust 模块路径、66 处本地 import 和三份本批证据的 85 个相对链接均存在，错误 0。`git diff --check` 通过（只有既有 LF/CRLF 提示）。没有执行这些测试模块、类型检查或产品代码，最终状态仍为未验收。

以下保留为真实差异或未完成项，不缩减目标：

- Word 使用真实 layout table，现代独立栏没有 Word 媒体查询；续批已根据实际 section/story/cell 几何写静态 stack 行或保 minima 的 shrink 溢出，并补原生节几何重开。多消费页/续页动态变化、非等宽原生节栏及真实样本验收仍见续批缺口，不能声称所有 Office 布局等价。
- Callout 圆角及半透明边框没有等价的普通 Word 表格属性；配置仍保留，原生边框颜色走既有颜色合成。Code tab 的固定字符宽换算由[后续真实字体度量链路](DOC-13-22-code-tab-metrics-2026-11-29.md)替代，仍未验收；行号单元格不是 Word 的编辑器行号 gutter，长行/分页、语法着色、辅助故事换行等效果尚未独立测量，不能声称像素等价。
- 非标准拓扑、装饰拥有额外语义、原生锁边界和 source 签名失效时，保留真实普通表格/SDT，结构专用交互仍需相应进一步映射；未知对象/修订等原有 story 来源缺口仍明确拒绝导出。活动之外暂存的 linked header/footer 仍需其独立 Office 来源策略。
- 作者配置变动会重新应用相应受管理的表格外观，未知属性 capsule 保留；对 Word 独立改变的所有受管理属性是否符合最终产品交互，仍需逐项文件样本核对。
- 全套新增草稿、真实 Rust→WASM→Worker→normalizer→Canvas→编辑→DOCX 保存的集成链，以及 Windows IME、主题/焦点、WebGPU/Canvas2D、Word/LibreOffice、普通/大样本性能和内存均待统一验证。没有上述结果，不把本批计为 DOC-13/14/16/17/22 或全部 65 组验收完成。

本批未新增 UI 控件，继续复用 Vue/antdv-next 编辑桥、原属性面板、统一 ConfigProvider 和主题；上述浏览器交互仍属于未运行草稿。
