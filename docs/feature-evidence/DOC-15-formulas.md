# Docs LaTeX 编辑、模板、菜单与原生 OfficeMath

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [DOC-15 / DOC-22 公式排版与原生 OfficeMath](#doc-15-22-native-officemath-2026-11-30)
- [DOC-15 LaTeX 编辑、公开范围与快照资源](#doc-15-latex-editing)
- [DOC-15 段落、浮动入口与移动公式编辑](#doc-15-latex-popmenus-mobile)
- [DOC-15 LaTeX 模板与上下文 Ribbon](#doc-15-latex-templates-ribbon)

<a id="doc-15-22-native-officemath-2026-11-30"></a>

<a id="doc-15-22-native-officemath-2026-11-30--doc-15--doc-22-公式排版与原生-officemath"></a>

## DOC-15 / DOC-22 公式排版与原生 OfficeMath

2026-11-30 续接。固定 Univer v1.6.0 基线为 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。本次没有增加常驻 Ribbon、上下文 Ribbon 或模板项。公式仍使用现有插入、编辑、删除和转文本命令，已有 11 类 / 71 个模板沿原清点。固定发布包的 `docs-latex/lib/types/common/type.d.ts`、`facade/f-document-latex.d.ts` 与 `services/ratex-render.service.d.ts` 确认公开配置为 inline、范围 ID 与可编辑源文本分离，渲染服务提供有缓存的显示列表。本项目原有 block 模式及 Office 文件能力继续独立记录。[已有入口清点](DOC-15-formulas.md#doc-15-latex-templates-ribbon)

- MathJax 4.1.3 的本地公式结果加入有主人的布局缓存，同一排版使用的向量与语法错误均计入预算并保留到后续分页 pass。公式数超过 512 时，合法的错误展示仍可收敛。用户更换文档或输入上下文后，早期请求终止或因版本失效而拒绝发布。Canvas 与打印继续使用同一公式向量及纹理实现。未测量跨 Worker 字节与布局耗时。
- DOCX 导出在已有 detached 候选上通过公式 Worker 重新取得当前 MathML，扫描正文、表格和保存中的辅助故事区。Rust writer 写出可编辑的 `m:oMath` 或 `m:oMathPara`，包含分式、根式、上下标、极限、定界符、矩阵、文本和若干样式。精确 TeX 通过有指纹的 ignorable XML 保留原空白与换行，Office 改变公式后以当前原生节点还原源文本。无可映射的 MathML 仍走原有带诊断的内容控件回退。
- DOCX 导入复用现有 ZIP 投影与唯一 Duke 读取。原生公式替换为 U+FFFC 后沿现有 UTF-16 地址、字段、注释和书签路径归一为可编辑公式，原生 XML 以版本化元数据保存。内部快照的公式自定义范围扩展保留原生来源，更新源文本移除旧的公式来源绑定。文件源标签与公开 inline 配置分离。

修改范围包括 `office-io-common/src/document_math_source.rs`、`office-parser/src/document_math.rs` 与 `document_shapes.rs` 的共用原生对象投影、`office-writer/src/docx_math.rs` 与 `docx.rs` 的公式 run 分支、Docs LaTeX 工作区及导出候选、公开范围和读入偏移投影。增量接口限内部 `documentMathRef`、公式范围上的 `officeStudio.latexNative` 和 detached 公式准备上下文。

新增 1 条共享 Rust 来源契约、3 条真实 DOCX Rust 往返草稿、2 条 Worker 契约草稿，另更新 1 条已有 detached 导出草稿。当前进行只读语法与 diff 检查。DOC-15 / DOC-22 仍为未验收。

复杂原生 math 样式、少数 MathML 节点与非标准原生结构、第三方编辑器保存后原 TeX 注解的保留、Word 与独立读写器样本、主题与输入法、两渲染后端和大文档性能均需要后续验收。
<a id="doc-15-22-native-officemath-2026-11-30--带标签矩阵对齐公式和部件公式"></a>

### 带标签矩阵、对齐公式和部件公式

MathJax `mlabeledtr` 的标签写入实际 OfficeMath 矩阵的指定侧列，普通行保留空标签槽。`mpadded` 中的水平和垂直虚框分别保存 `zeroAsc/zeroDesc` 与 `zeroWid`。当前原生 `eqArr` 的运算符对齐点重建为 `aligned` 的实际列，部分边框和斜线通过 MathJax 的 `enclose` 或取消线显示。未改变的原生公式继续保留 OfficeMath 来源。模型和写出分别回读锁定 MathJax 4.1.3 和 Word Open XML 规格。[写出](../../crates/office-writer/src/docx_math.rs) · [读取](../../crates/office-parser/src/document_math.rs) · [Word 对齐属性](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.math.alignment?view=openxml-3.0.1) · [Word 虚框属性](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.math.phantomproperties?view=openxml-3.0.1)

Word 部件库的公式复用正文的原生 OfficeMath 标记和原子水合。作者部件导出准备包括其文字块中的公式，嵌套库部件中的图片关系指向实际 Word 媒体路径。新增两条原生公式草稿，部件草稿补公式和图片，Rust 语法格式及定向 diff 检查通过。运行、真实 Word 二次编辑、复杂标签位置和独立虚框组合仍未验收。[原生公式草稿](../../crates/office-parser/src/document_math_roundtrip_tests.rs) · [部件往返草稿](../../crates/office-parser/src/document_glossary_roundtrip_tests.rs) · [部件证据](DOC-11-controls.md#doc-11-22-native-glossary-2026-11-30)

---

<a id="doc-15-latex-editing"></a>

<a id="doc-15-latex-editing--doc-15-latex-编辑公开范围与快照资源"></a>

## DOC-15 LaTeX 编辑、公开范围与快照资源

记录日期：2026-11-26。状态：**实现与测试草稿已落盘，未验收**。本批按用户“前端优先，先实现、后统一测试”的要求推进；没有执行测试、类型检查、构建、dev、浏览器、Cargo/Rust/WASM 或性能基准。本记录不将完整 TeX、Office 数学公式转换或全部上游上下文入口标为完成。

后续 [段落 / 浮动 / 移动 popup 批](DOC-15-formulas.md#doc-15-latex-popmenus-mobile)已落盘五个有效挂载、移动编辑 / 删除、public / local popup operation 与运行时 owner，新增 42 条声明 / 80 个计划用例，均未运行；本记录的 43 条仍按前批口径保留。

本记录保留前批公式编辑阶段的实现与缺口。后续 [LaTeX 模板与上下文 Ribbon](DOC-15-formulas.md#doc-15-latex-templates-ribbon) 已落盘 11 类 / 71 个模板、上下文分类及其 11 个根入口，并补矩阵、重音和极限等目录所需解析 / 布局分支；下文“模板尚未实现”等描述属于前批时点。后续批新增 47 条静态测试声明，计划展开 117 个用例，均未运行，与本记录的 43 条草稿分开统计；完整 TeX / OMML / Worker、真实 UI 与性能缺口继续保留，状态仍为未验收。

<a id="doc-15-latex-editing--1-固定依据与来源"></a>

### 1. 固定依据与来源

OSS 基线为 `E:\rust_test\univer` 的 v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`，本次只读复核 HEAD 与该提交一致。LaTeX Pro 的契约依据为本项目缓存的 v1.6.0 发布类型和 ES 代码，未安装商业 SDK；闭源排版算法不视为已知实现。

| 来源 | 本批核实的契约 |
| --- | --- |
| [公开 LaTeX 规格](https://docs.univer.ai/zh-CN/guides/docs/features/latex) | 功能目标；页面内容变化、完整演示和 Office 样本仍需统一验收时复核 |
| [common/type.d.ts](../../.research.local/univer-1.6.0/packages/docs-latex/lib/types/common/type.d.ts)、[common/const.d.ts](../../.research.local/univer-1.6.0/packages/docs-latex/lib/types/common/const.d.ts) | 公开 `kind` 和 `displayMode` 均只允许 `inline`；资源名 `DOC_LATEX_PLUGIN`，内容为 `{ formulas: { [rangeId]: config } }` |
| [命令声明](../../.research.local/univer-1.6.0/packages/docs-latex/lib/types/commands/latex.command.d.ts)、[ES 注册与动作实现](../../.research.local/univer-1.6.0/packages/docs-latex/lib/es/index.js) | 插入、更新、删除、转文本四命令；真实 source 保存在 `dataStream`，`CUSTOM5` / `wholeEntity=true`，原始 `startIndex/endIndex` 两端 inclusive |
| [Facade 类型](../../.research.local/univer-1.6.0/packages/docs-latex/lib/types/facade/types.d.ts)、[FDocument](../../.research.local/univer-1.6.0/packages/docs-latex/lib/types/facade/f-document.d.ts)、[FDocumentLatex](../../.research.local/univer-1.6.0/packages/docs-latex/lib/types/facade/f-document-latex.d.ts) | 查询、描述、更新、删除和转源文本；公开范围 `endOffset` exclusive，正文 `segmentId=''`，页眉页脚带 segment ID |
| [段落扩展](../../.research.local/univer-1.6.0/packages/docs-latex/lib/types/facade/f-document-paragraph.d.ts)、[范围扩展](../../.research.local/univer-1.6.0/packages/docs-latex/lib/types/facade/f-document-text-range.d.ts) | `appendLatex` / `replaceWithLatex` 共用文档范围及命令契约 |
| [UI schema](../../.research.local/univer-1.6.0/packages/docs-latex-ui/lib/types/menu/schema.d.ts)、[UI ES 注册](../../.research.local/univer-1.6.0/packages/docs-latex-ui/lib/es/index.js) | Insert → Media，order 8，grid row 2 / column 7；右键 order 13；另有段落 Layout 与公式上下文 Ribbon |
| [模板目录](../../.research.local/univer-1.6.0/packages/docs-latex-ui/lib/types/common/formula-templates.d.ts)、[上下文 Ribbon 控制器](../../.research.local/univer-1.6.0/packages/docs-latex-ui/lib/types/controllers/docs-latex-contextual-ribbon.controller.d.ts) | 前批时点尚未完整实现；后续 11 类 / 71 模板及上下文入口的逐项来源与实现见 [模板批证据](DOC-15-formulas.md#doc-15-latex-templates-ribbon--1-固定依据与逐入口清点) |

11 类模板为 fractions、scripts、radicals、integrals、large-operators、brackets、functions、accents、limits-logarithms、operators、matrices。模板类别数不是独立功能完成数。

<a id="doc-15-latex-editing--2-本批入口与统一命令"></a>

### 2. 本批入口与统一命令

本批接线的本地入口分类：常驻插入入口 1 项；公式右键菜单 3 项；Canvas 双击编辑 1 条交互路径；公开内容命令别名 4 项。classic / grid 属于同一个常驻入口的呈现变体，不重复计数。此编辑批时点，段落 Layout、公式上下文 Ribbon、模板目录、溢出和移动端入口尚未完整逐项核实及实现；后续上下文与模板增量见 [模板批入口清点](DOC-15-formulas.md#doc-15-latex-templates-ribbon--1-固定依据与逐入口清点)。本批数字不能充当 DOC-15 全量入口计数。

| 动作 | 本地 canonical command | v1.6.0 公开别名 | 结果与失败边界 |
| --- | --- | --- | --- |
| 插入公式 | `doc.command.insert-latex-formula` | `docs-latex.command.insert-formula` | 插入一个公式 atom；可替换合法文本范围；继承字符样式及 pending marks；成功产生一次内容历史 |
| 更新公式 | `doc.command.update-latex-formula` | `docs-latex.command.update-formula` | 保留稳定 range / run ID、替换原 source；错误、锁或取消不提交部分内容 |
| 删除公式 | `doc.command.remove-latex-formula` | `docs-latex.command.remove-formula` | 删除目标 atom，保存时删除对应 modeled 配置 |
| 转源文本 | `doc.command.replace-latex-formula-with-text` | `docs-latex.command.replace-formula-with-text` | 用原始 source 或调用者指定文本替换 atom，重映射相关锚点 |
| 打开编辑器 | `doc.operation.open-latex` | 本地 UI operation | 打开 Ant 弹窗，不独立产生内容历史 |

Canonical 命令通过现有文档命令、候选模型与内容历史执行；Facade、右键和弹窗复用这些命令。权限判断涵盖目标范围、内容控件锁和字段锁。菜单禁用状态与实际执行前校验共用服务；禁用按钮本身不视为功能闭环证明。

<a id="doc-15-latex-editing--3-权威模型坐标与保存"></a>

### 3. 权威模型、坐标与保存

领域模型的公式为一个 U+FFFC 文本 atom，run metadata 保存 version 1、原始 `latex` 与本地 display mode。原始 source 保留首尾空白、CR/LF/tab；不以预览文本或布局数据作为持久模型。

公开 body 输出将 atom 展开为真实 source，建立 source UTF-16 范围与本地 atom 偏移映射；`CUSTOM5` 自定义范围用 inclusive `startIndex/endIndex`，Facade 用 exclusive `endOffset`。公式 source 内部不能作为插入或替换边界；source 中结构控制字符、坏 range ID、非 wholeEntity、重叠范围或配置冲突按整体输入错误处理。未支持的数学语法保留原 source，以可选择、可修复的错误公式进入编辑器。

更新保留导入身份；实际复制/粘贴使用现有 copier 分配独立身份。表格、合并续格、多栏和容器内公式按真实 text target 遍历；正文、页眉页脚与 note 通过对应 block host 使用同一命令。源文本内部多样式与复杂嵌套组合的精确保真仍未核实。

`DOC_LATEX_PLUGIN` named 资源优先于 `latexFormulas` 兼容输入 aliases。导出依据当前 live ranges 重建配置，删除后不以旧 wrapper 恢复公式；nested wrapper 保留各自未知字段并刷新对应配置，未修改输入 source。删除最后公式时，有未知字段的空 wrapper 保留。多 wrapper、资源冲突和真实保存重开仍待运行草稿验证。

本地 `block` 公式是扩展，不宣称 v1.6.0 有公开 block kind。公开插件配置始终输出 `{ latex, kind: 'inline', displayMode: 'inline' }`，本地 block mode 通过本项目 body 扩展保留。普通文字进入独立公式段后清理陈旧 block marker，HTML 只把真正单独的 block atom 作为整段公式写出，避免吞掉旁边普通文本。

<a id="doc-15-latex-editing--4-canvas输入与布局"></a>

### 4. Canvas、输入与布局

公式两侧单击、右键均选择完整 atom；拖选按方向保留完整 atom。命中校验 layout 的 clip、真实 run ID、target 和 source offset，拒绝陈旧布局误选。双击先发布选区，等待 Vue 更新后捕获新输入 session，同时保留选择前的内容 revision 约束，再请求弹窗编辑。

弹窗提交、菜单执行和焦点恢复均检查 source、host、selection、session generation 与 revision；standalone 模式也校验 source identity / snapshot。命令失败保留 source 草稿和可操作错误；成功后若 observer 已导航到其他位置，保留其新位置并拒绝过期焦点恢复。该路径已接线，尚未执行浏览器验收。

LaTeX 编辑器使用 `antdv-next` 的 Modal、Form / FormItem、Select、Input.TextArea 与 Alert；没有新增原生表单控件或其他组件库。弹层与预览颜色取统一 ConfigProvider 的 token。内容 Canvas 错误框颜色来自 `token.colorError`；Canvas 2D / WebGPU 使用同一 scene primitives，预览面板目前使用 Canvas 2D。

本批没有新增原生输入桥；文档输入继续复用现有 Ant 输入及会话适配。Input.TextArea composition 期间抑制 Escape 和 Ctrl/Cmd+Enter 提交，最终输入后再恢复提交。synthetic composition 草稿仅验证 guard，不能代替真实 Windows IME、焦点和主题验收。

本地数学布局仍是有限手写语法：修正空格后脚本、分组后脚本、text-group 空格、重复脚本报错位置与 code point 读取；错误偏移使用原始 UTF-16。分式、根式、脚本 primitives 按 ascent / descent 包围，混合文本行按共同 baseline 安排 glyph，绘制保留上下标偏移、underline / strike。没有公式的普通行保留原有 baseline 规则。复杂字体度量、完整 TeX 数学排版仍未实现。

<a id="doc-15-latex-editing--5-文件归属及公开接口变化"></a>

### 5. 文件归属及公开接口变化

下列路径均相对 `packages/office-studio/src`；其与前批已有变更在同一工作区保留，没有覆盖或清理 Sheets / Charts 在途文件。

| 层 | 本批主要文件 |
| --- | --- |
| 公式模型与纯算法 | `features/document/latex/latex-formula.ts`，`features/document/model/document-model.ts` |
| 命令与能力 | `features/document/commands/document-latex-commands.ts`、`document-commands.ts`；`api/document-editor-commands.ts` |
| Canvas 请求与命中 | `features/document/controllers/document-latex-canvas.ts`；`features/document/layout/document-latex-hit.ts`、`document-text-layout.ts`、`document-layout-types.ts`；`features/document/rendering/document-scene.ts` |
| 公开范围、Facade 与 segment | `api/document-latex.ts`、`document-latex-commands.ts`、`document-segments.ts`、`document-public-body.ts`、`facade.ts`、`office-studio.ts`；`index.ts` |
| Body codec / 资源读写 | `api/document-body-latex.ts`，body codec/read/write/ranges/source/types 等适配文件；`document-input-common.ts`、`document-input.ts`、`document-note-body.ts`、`document-output.ts`、`document-output-notes.ts`、`document-plugin-resources.ts` |
| UI 与 locale | `components/document/DocumentLatexPanel.vue`、`DocumentCanvasViewport.vue`、`document-latex-menu.ts`；`components/DocumentWorkbench.vue`；`i18n/docs/locales/document-latex.ts`、`i18n/office-i18n.ts` |

新增公开 `FDocumentLatex`、公式参数 / range / info 类型、四个命令别名；FDocument 接入插入、查询和 segment 范围方法，FDocumentParagraph / FDocumentTextRange 接入 `appendLatex` / `replaceWithLatex`。

**共享读取行为变化：** `documentPublicParagraphs().text` 改为对应公开 `dataStream` slice，使段落文本与公开 LaTeX source offsets 一致；调用者不再得到本地 U+FFFC atom 作为公式文本。该变化涉及 `getParagraphInfos` / 段落读取，应在后续共享 Facade 回归中核验。

**Segment 变化：** 页眉页脚 public ID 使用 `writePublicDocumentStories` 的保存 ID 分配作为唯一依据，支持同原始 header ID 的独立 host 及保存生成的 `office:headerId:first:firstPageHeader` alias；public ID 优先，local host ID / alias fallback。此查询路径会编码 stories，尚未测量调用代价，不宣称性能已优化。

<a id="doc-15-latex-editing--6-未运行的测试草稿"></a>

### 6. 未运行的测试草稿

2026-11-26 通过只读文本清点确认四份新文件包含 **43 条**顶层 `test(...)` 声明。声明数仅用于可复查计数，不能证明覆盖率或运行通过。

| 草稿 | 条数 | 预期覆盖 |
| --- | ---: | --- |
| [document-latex-editing.contract.test.js](../../packages/office-studio/tests/document-latex-editing.contract.test.js) | 16 | 原始空白、真实错误偏移、unicode、字符 marks、稳定身份 / 实际复制、精确 atom 选区、容器 / 栏 / 表格续格、锁 / 权限、锚点、block marker、布局几何、clip / stale 请求和菜单 |
| [document-latex-body.contract.test.js](../../packages/office-studio/tests/document-latex-body.contract.test.js) | 10 | 原始公开 stream / range、换行、错误 source、坏边界 / 结构标记、本地 block 扩展、删除不复活、复制 ID、named 优先及 nested wrapper 未知字段 |
| [document-latex-facade.contract.test.js](../../packages/office-studio/tests/document-latex-facade.contract.test.js) | 9 | 真命令 / 内容历史、公开范围、参数 guards、保存重开、pending marks、取消 / 锁、observer 导航、shared header aliases 与 note body |
| [document-latex-workbench.browser.test.js](../../packages/office-studio/tests/document-latex-workbench.browser.test.js) | 8 | 真实 Canvas 单击 / 双击 / 右键、弹窗失败保留、stale selection、observer、synthetic composition / 主题、错误修复 / 锁、辅助 hosts、standalone 快照替换 |

浏览器夹具为 [document-latex.html](../../packages/office-studio/tests/fixtures/document-latex.html)，挂载真实 DocumentWorkbench 与 Ant ConfigProvider，含 invalid / locked / auxiliary / standalone 场景；本批没有启动夹具或浏览器。

旧 `document-latex.contract.test.js` 的 6 条与旧 `document-latex.integration.contract.test.js` 的 1 条保持原有草稿，不计入本批新增 43 条，也未在本批执行。验收时必须运行并修正草稿假设，尤其辅助 host 激活、shared header aliases、弹层焦点、source 内部格式与资源多 wrapper 组合。

<a id="doc-15-latex-editing--7-验证结果与剩余目标"></a>

### 7. 验证结果与剩余目标

已执行的检查仅为只读源码 / diff 人工查看、固定 HEAD 复核、草稿声明计数和本记录链接 / 文件存在性核对。没有 TypeScript / Vue 解析器、测试 runner、构建器、浏览器或 Rust/WASM 执行结果；所有行为、UI、Office 与性能验收仍未通过验证。

| 剩余目标 | 当前缺口与后续边界 |
| --- | --- |
| 全部上下文及模板入口 | 公式 Ribbon 与 11 类模板见 [模板批](DOC-15-formulas.md#doc-15-latex-templates-ribbon)，段落 Layout、quickBottom / insert、浮动及移动 popup 的五挂载 / 双动作见 [第三批](DOC-15-formulas.md#doc-15-latex-popmenus-mobile)；入口、状态、溢出及持久化仍未运行验收 |
| 完整数学排版 | 后续批已补矩阵 / accents / limits 等目录所需分支，见 [算法与绘制边界](DOC-15-formulas.md#doc-15-latex-templates-ribbon--4-算法绘制与平台边界)；完整 TeX 语法、数学字体 / shaping、样式与宏环境仍有缺口，保留公开源与可编辑模型 |
| Office 互操作 | 原生 DOCX / OMML 读取写出与真实 Office 样本保真尚缺；扩展本项目 parser / writer，不依赖 Univer Server / Exchange |
| 跨功能保真 | source 内部多样式、复杂对象组合、批注 / 字段 / 内容控件、跨容器复制与资源冲突要统一验证并补实现 |
| Worker / Rust / WASM | 数学布局仍在主线程 TypeScript；数学计算域的版本化输入 / primitive 输出、取消、字体版本、buffer ownership / lease 和复制计量未实现 |
| 真实 UI 与输入法 | 明暗主题、Modal 关闭及 observer 焦点、真实 Windows IME、两种 Canvas 后端及辅助 host 切换未验收 |
| 大样本性能 | 首屏、滚动 / 编辑 / 缩放、数学布局、主线程长任务、Worker 传输与 JS/WASM/GPU 内存均未测量 |

前端公式编辑不依赖新增服务端。本项目已有 Office 解析 / 写出链路的 OMML 能力需求及协作 / 版本资源同步仍应由中央 [后端需求](../BACKEND_REQUIREMENTS.md)保留，并按用户要求后置；此记录未改动中央台账或后端实现。

<a id="doc-15-latex-editing--8-中央清单同步条目"></a>

### 8. 中央清单同步条目

主任务同步 DOC-15 到本记录，保留“未验收”；入口台账记录四 canonical / public 命令、三个本地右键动作及双击路径，明确公开 inline / 本地 block 差异和未完成上下文模板。COMMON-03 / COMMON-05 与 DOC-01 / DOC-03 / DOC-12 的共享证据应注明公开段落 source 文本、segment alias 与 named plugin 资源读取行为变化。43 个未运行草稿、完整 TeX / OMML / Worker / UI / 性能缺口分别保留，不能合并成“完整公式已支持”。

以上是前批同步口径；最新中央同步还需关联 [模板批记录](DOC-15-formulas.md#doc-15-latex-templates-ribbon--8-剩余工作与中央同步)，记录常规 Ribbon 根新增 0、上下文分类 1 / 根 11 / 目录项 71，以及该批 47 条声明 / 117 个计划用例。入口与草稿数量均不作为功能验收证明。

---

<a id="doc-15-latex-popmenus-mobile"></a>

<a id="doc-15-latex-popmenus-mobile--doc-15-段落浮动入口与移动公式编辑"></a>

## DOC-15 段落、浮动入口与移动公式编辑

记录日期：2026-11-26。状态：**实现与测试草稿已落盘，未验收**。续接 [公式编辑批](DOC-15-formulas.md#doc-15-latex-editing) 与 [71 模板 / 上下文 Ribbon 批](DOC-15-formulas.md#doc-15-latex-templates-ribbon)。本批先按固定来源清点剩余挂载，再在已有公式模型、命令、内容历史和保存协议上接线；下面的行为是实现说明，尚无运行验收证据。

按用户要求，本阶段不运行测试、类型检查、构建、dev、浏览器、Cargo/Rust/WASM、基准或 `git diff --check`。源码读取和文档记录不构成功能验收。

<a id="doc-15-latex-popmenus-mobile--1-实现前的固定入口清点"></a>

### 1. 实现前的固定入口清点

OSS 参考为 `E:\rust_test\univer` 的 v1.6.0，固定提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。Pro 来源是项目缓存的 [docs-latex-ui v1.6.0 ES](../../.research.local/univer-1.6.0/packages/docs-latex-ui/lib/es/index.js)，本批只读取文本，没有执行商业包。

`W` 是普通公式入口 factory，`xt` 在 `W` 基础上增加结构 block range 显隐。它们均调用 `B.id = docs-latex.operation.open-formula-popup`，关闭 operation 为 `pt.id = docs-latex.operation.close-formula-popup`。标题 / tooltip 为 `docs-latex-ui.menu.formula`，icon 为 `FunctionIcon`。

| 自上而下的宿主 / 分组 | 上游入口 / order | factory 与状态 | 本批目标 |
| --- | --- | --- | --- |
| `ContextMenuPosition.PARAGRAPH → doc.menu.empty-paragraph → ContextMenuGroup.LAYOUT` | open popup / 8 | `W`；非 Docs hidden；header/footer editing disabled | 空段落 Layout 公式入口 |
| `doc.menu.paragraph-t.insert → quickBottom` | open popup / 4 | `W`；同上，quickBottom 是当前插入段的快捷操作 | 空段落插入菜单的快捷公式入口 |
| `doc.menu.paragraph-t.insert → insert` | open popup / 3 | `W`；同上，使用菜单捕获的文本范围 | 插入子菜单公式入口 |
| `doc.menu.paragraph-t.edit → quickBottom` | open popup / 5 | `W`；同上 | 非空段落编辑菜单的快捷公式入口 |
| `doc.menu.float-toolbar → doc.menu.float-text-style` | open popup / 13 | `xt`；另隐藏落在任一结构 block range 的文字选区 | 文字选择后的浮动公式入口 |

以上是 **5 个有效挂载点**，不是 5 个独立公式功能。浮动文字样式同时出现在 `Dt[float-text-style]` 与 `Et[float-toolbar][float-text-style]`；控制器 `Z` 的 `mergeMenu(Dt)` / `appendRootMenu(Et)` 是两条注册路径，不能重复计为两个可见浮动入口。`Tt` 的常规 Insert / Media order 8、grid row 2 / column 7 已在前两批接线，本批常规 Ribbon 根增量为 0；此前 11 个上下文 selector 和 71 个模板不重复计算。

OSS 名称与作用域来源：`packages/docs-ui/src/menu/paragraph-menu.ts` 的 `EMPTY_PARAGRAPH_MENU_ID`、`DOC_PARAGRAPH_T_INSERT_MENU_ID`、`DOC_PARAGRAPH_T_EDIT_MENU_ID`；`packages/docs-ui/src/menu/menu.ts` 的 `FLOAT_TOOLBAR_MENU_POSITION`、`FLOAT_TEXT_STYLE_MENU_ID`、`disableMenuWhenHeaderFooterEditing`、`hideMenuWhenSelectionInBlockRange`；`packages/docs-ui/src/menu/schema.ts` 的 empty/Layout 与 insert/edit quickBottom；`packages/docs-ui/src/views/ParagraphMenu.tsx` 的菜单捕获范围与执行后恢复。

上游 popup 服务 `z` 从真实 selection 读取 source，formula range 使用保存的原始 LaTeX，普通文本选区作为新公式初稿。popup open 不先写入文档。类型依据为 [formula-popup.operation.d.ts](../../.research.local/univer-1.6.0/packages/docs-latex-ui/lib/types/commands/operations/formula-popup.operation.d.ts)，其显式 `startIndex/endIndex` 为 inclusive 范围，`selection.startOffset/endOffset` 为 exclusive 范围。

移动来源为 ES `Vt._captureFormulaPointer`：`DocMobileElementMenuService.capture` 提供 **编辑、删除 2 个动作**，编辑走同一 open popup，删除走 `docs-latex.command.remove-formula`；`Ht._createFormulaPopup` 使用 `docs-latex-ui.mobile-formula-dialog`，maskClosable=false。移动版与桌面是相同模型、命令及模板目录的呈现变体，不能重复增加公式类型或常规 Ribbon 根。

本地继续保留已支持的表格 / header / note host 编辑：相对上游 `W` 的 header/footer 禁用，本项目按真实 host、字段 / 控件锁和权限判断。上游 `isTextRangeInAnyBlockRange` 见固定 OSS `packages/docs-ui/src/menu/menu.ts:430`，判断的是 `body.blockRanges` 相交，不把所有原生表格一概当作 block range；本地原生表格内文字仍可使用公式浮动入口。

本批五处都不是常规 Ribbon 根；classic/grid 不新增 row/column。空段 Layout、quickBottom 和 insert 子菜单使用各自菜单位置与 order，浮动文字样式是单个扩展按钮；移动端两个动作使用同一模型的单行按钮组。动态显隐、最终菜单位置与两种 Ribbon 变体仍需运行验证。

| 本批分类 | 有效增量 | 口径 |
| --- | ---: | --- |
| 常规 Ribbon 根 / 上下文 Ribbon selector | 0 / 0 | 前两批的常规 Insert 根、1 分类 / 11 selector 不重计 |
| 段落右键 Layout | 1 | open popup / order 8 |
| 空段插入 quickBottom / insert 子菜单 | 1 / 1 | 同一 open popup，order 4 / 3 |
| 非空段编辑 quickBottom | 1 | 同一 open popup，order 5 |
| 浮动文字样式扩展 | 1 | order 13；两条上游注册路径合计一个有效入口 |
| 有效挂载合计 | **5** | 菜单与浮动挂载；不是五个独立数学功能 |
| 移动元素操作 | **2** | 编辑、删除，单列，不并入五个挂载或 Ribbon 根 |
| 模板目录 / 新增 More 根 | 0 / 0 | 复用既有 71 模板；不新增目录或溢出根 |

<a id="doc-15-latex-popmenus-mobile--2-实现与接口"></a>

### 2. 实现与接口

本批属于 DOC-15 的 controller / API / view 层。公式模型、数学 parser / layout、命令及内容历史沿用前两批；没有改 Rust crate、Worker 协议或另建数学权威引擎。新增 popup target 是主线程运行时对象，包含源模型身份、unit、选区、host、初稿与版本，不进入快照或跨 Worker 传输。

| 责任 | 文件与落盘行为 |
| --- | --- |
| operation DTO | [document-latex-popup.ts](../../packages/office-studio/src/features/document/controllers/document-latex-popup.ts)：public/local open / close 常量、request / target / text-range 类型及参数校验 |
| source 范围与权限 | [API popup resolver](../../packages/office-studio/src/api/document-latex-popup.ts)、[latex-formula.ts](../../packages/office-studio/src/features/document/latex/latex-formula.ts)、[feature commands](../../packages/office-studio/src/features/document/commands/document-latex-commands.ts)：解析 public offsets / range ID / segment，复用原子边界、字段 / 控件锁和权限，读取真实 source 初稿 |
| runtime owner | [document-latex-popup-editors.ts](../../packages/office-studio/src/api/document-latex-popup-editors.ts)：按 studio / unit 隔离，替换 force-close、旧 handle 不移除新 owner，unit / studio 销毁清理 |
| API 接线 | [API commands](../../packages/office-studio/src/api/document-latex-commands.ts)、[document-latex.ts](../../packages/office-studio/src/api/document-latex.ts)、[facade.ts](../../packages/office-studio/src/api/facade.ts)、[office-studio.ts](../../packages/office-studio/src/api/office-studio.ts)、[index.ts](../../packages/office-studio/src/index.ts)：注册 operation、导出原子范围检查与 runtime 类型、Facade bind / open / close、销毁释放；共享文件只改 Docs 区段 |
| 入口与视图 | [document-latex-menu.ts](../../packages/office-studio/src/components/document/document-latex-menu.ts)、[DocumentWorkbench.vue](../../packages/office-studio/src/components/DocumentWorkbench.vue)、[DocumentStructuredPopMenus.vue](../../packages/office-studio/src/components/document/DocumentStructuredPopMenus.vue)、[DocumentStructuredOverlay.vue](../../packages/office-studio/src/components/document/DocumentStructuredOverlay.vue)：五挂载、捕获目标、移动双动作、共同命令与 stale guards |
| 编辑与主题 | [DocumentLatexPanel.vue](../../packages/office-studio/src/components/document/DocumentLatexPanel.vue)、[DocumentLatexTemplateGallery.vue](../../packages/office-studio/src/components/document/DocumentLatexTemplateGallery.vue)、[Docs locale](../../packages/office-studio/src/i18n/docs/locales/document-latex.ts)：initialSource / editorKey / compact、source 重开重置、窄屏布局与英 / 简繁标签 |

注册 `docs-latex.operation.open-formula-popup`、`docs-latex.operation.close-formula-popup`，保留本地别名 `doc.operation.open-latex`、`doc.operation.close-latex`。FDocument 新增 `bindLatexPopupEditor`、`openLatexPopup`、`closeLatexPopup`；方法名是本地 UI 扩展，上游对应的是已核实的 operation ID。新增公共导出为 operation 常量、`DocumentLatexPopupOperationRequest`、`DocumentLatexPopupTextRange`、`DocumentLatexPopupTarget`、editor / handle 类型。

参数保留 inclusive `startIndex/endIndex` 和 exclusive `selection.startOffset/endOffset`，二者同时提供时检查一致性。固定 OSS `packages/core/src/sheets/typedef.ts:766` 的 ITextRange.direction 支持 none / forward / backward；也接受 ITextRangeParam 的 segmentId、segmentPage、isActive、rangeType 元数据。嵌套 / 顶层 segment 与 page 必须一致，backward 保留 anchor / focus 方向；RECT 在文字 popup resolver 中明确拒绝。省略 collapsed 是本地宽容扩展，提供时必须与范围一致。

普通选区使用实际文字，包括空格、完整 UTF-16 字符和组合字符；完整公式 atom 展开为原 LaTeX。读取先拒绝原始越界 / 已删除点，避免通用 `orderedSelection` 把错误范围夹回其他位置；拒绝跨段、表格结构选区和切开的 surrogate pair。public 范围仍先通过 `assertDocumentLatexAtomicRange`，不接受公式 source 中间的半个范围。初稿包括展开后的 source 使用 65,536 code units 预算。

打开 / 关闭只改变编辑器和输入位置。真正写入仍是既有 insert / update / remove / replace-with-text 内容命令，复用权限、单一历史和保存链路；打开不先创建段落或公式。quickBottom 使用捕获的当前文本范围，本批没有增加 after-block 内容 mutation。无 owner 时 open 返回 false，close 可返回 true；编辑器可拒绝普通 close，例如 composition 期间。

Workbench 的渲染模型经过 `normalizeDocument` 克隆，不能拿它与 API 权威模型作对象相等判断。本批用 `api.getModel() === target.source` 守护 API 身份，另捕获当前 UI 快照；nextTick 前后同时核对 unit、revision、history generation、input generation、host、选区、owner、active 与 IME 状态。选区比较复用 `sameDocumentInputLocation`，不靠对象属性排列。停用 / 卸载 force-close 并递增 opening generation，防止短暂重新激活让旧 queued open 复活；关闭命令异常保留 draft 并显示反馈。

<a id="doc-15-latex-popmenus-mobile--3-ui输入和移动边界"></a>

### 3. UI、输入和移动边界

全部可替换控件使用 `antdv-next`，复用统一 ConfigProvider / token。Canvas 继续负责内容、命中和选择；source 输入沿用 Ant Input.TextArea 及最小原生 selection 桥。

菜单采用受控 Dropdown / Menu，移动菜单采用 Drawer，浮动动作使用 Button / Tooltip；既有代码控件继续使用 Popover / Ant Form。此前已通过 Context7 `/antdv-next/antdv-next`，请求版本 1.8.3 核对 controlled open、popup container 和 destroyOnHidden 接口，本批没有安装 UI 依赖或修改锁文件。

移动公式动作、结构 toolbar 和段落按钮放进同一 flex 停靠布局，按实际行高排列，避免三处都固定在 bottom 8px。公式 Modal 使用窄屏宽度、可滚动 body、大尺寸页脚按钮和 maskClosable=false；与前批一致保留非阻塞 Modal，让顶部 11 类模板仍可点击。小屏模板排两列，目录保持同一 71 项。

source 使用 Ant Form / Form.Item / Select / Input.TextArea，preview 仍为 Canvas。原生操作仅用于 TextAreaRef 暴露元素的 selectionStart / selectionEnd / setSelectionRange：组件没有公共 source-range setter，此桥不另建 textarea 或持久化内容。composition / draft generation、readonly 与 focus 恢复沿用同一编辑会话。已静态查看本批 UI，未引入原生表单控件或其他 UI 库；主题、焦点、真实 IME 与移动尺寸没有运行验收。

本地浮动公式在非空单段文字选区显示，完整 atom 使用公式编辑上下文；已识别结构节点 / 保留 block-range source 时隐藏。普通原生表格文字继续可用。与上游只按 body.blockRanges 判断相比，本地列组采用结构上下文隐藏；range 型 SDT / 未知结构组合、辅助 segment 的最终显隐仍待核实。浮动文字样式本批仅补 LaTeX 扩展，不冒称已补齐完整浮动字体格式工具栏。无 API 的 standalone 继续支持当前选区 / 公式 ID 初稿，显式 public offsets / segment 由 FDocument 路径处理。

<a id="doc-15-latex-popmenus-mobile--4-测试草稿与验收"></a>

### 4. 测试草稿与验收

| 本批新增草稿 | 静态 test 声明 | 计划展开用例 | 覆盖意图 |
| --- | ---: | ---: | --- |
| [document-latex-popup.contract.test.js](../../packages/office-studio/tests/document-latex-popup.contract.test.js) | 12 | 42 | 五挂载 / 同命令、真实 source 与 atom、Unicode / 越界 / 跨段 / 预算、完整范围参数及错误 |
| [document-latex-popup-facade.contract.test.js](../../packages/office-studio/tests/document-latex-popup-facade.contract.test.js) | 16 | 20 | public / local / Facade、方向与 source offsets、owner 隔离 / 替换 / 销毁、revision / history / input guards、锁 / 取消、header / note、真实 apply / undo / redo / save |
| [document-latex-popmenus.browser.test.js](../../packages/office-studio/tests/document-latex-popmenus.browser.test.js) | 14 | 18 | 五实际入口与保存闭环、同屏重开、关闭失败保留 draft、queued open 停用、observer / IME、移动双动作 / 短屏尺寸 / 主题、host 与内容锁 |
| 合计 | **42** | **80** | 全部未运行；计划展开不是收集 / 通过结果 |

source / menu 的参数声明分别展开 5 / 3 / 2 / 5 / 4 / 17 用例，加 6 个单项，共 42；Facade 两处三项参数声明使 16 条展开为 20；浏览器五入口参数声明使 14 条展开为 18。单个 test 内的场景循环不额外算用例。

复用 [document-latex.html](../../packages/office-studio/tests/fixtures/document-latex.html)，新增 `?entrances` 空段 / 普通文字 / quote / table 文字样本，以及 fixture-only open / close / range、queued bounce、observer 导航与 close 取消 hooks；用 KeepAlive 提供真实停用 / 激活路径。默认公式、invalid / locked / auxiliary / standalone / grid 场景保留，但整个夹具尚未重新运行。

更新旧 [document-latex-editing.contract.test.js](../../packages/office-studio/tests/document-latex-editing.contract.test.js) 的 context edit 预期为已核实 public open operation；这是旧声明的假设更新，不计入本批 42 条。前批 43 条、模板批 47 条 / 117 计划用例与本批分开统计，原有 7 条也不合并成本批新增。

本批只做源码 / 实现文本阅读、声明计数、已知来源与路径整理；没有运行 Vue / TypeScript 解析器、test runner、构建器、dev、浏览器、Rust/WASM 或基准，也没有执行 `git diff --check`。草稿中的合成 composition 仅准备 guard 回归，不证明 Windows 原生 IME。实际菜单装配、Office 文件重开、明暗主题 / 焦点 / 输入法和真实性能都保持未验收。

<a id="doc-15-latex-popmenus-mobile--5-剩余目标"></a>

### 5. 剩余目标

完整 TeX / shaping / 数学字体、宏环境、原生 DOCX / OMML、数学 Worker / Rust / WASM 和取消 / lease / 复制预算仍在完整范围内。真实主题、焦点、Windows IME、浏览器交互、Office 样本及大样本性能尚未验收。本批不改中央清单、后端或 package / lock。

跨 source 多样式、字段 / 评论 / SDT / 复杂嵌套、note decoration、共享 header aliases 与重开资源冲突尚需统一验证；本批五入口接线不替代这些验收。当前 source seed / 数学布局仍走主线程 TypeScript，不声称已优化、Worker 零拷贝或大文档达标。

前端 popup 不要求新增服务端。OMML 解析 / 写出、协作版本中的 source / named resource 同步等后置需求继续由主任务保留在 [后端需求](../BACKEND_REQUIREMENTS.md)，沿用本项目解析 / 写出链路，不依赖 Univer Server / Exchange。

<a id="doc-15-latex-popmenus-mobile--6-向主任务交付"></a>

### 6. 向主任务交付

中央 Docs / 工具栏 / 顶部清单可关联本记录，登记常规根增量 0、五个有效菜单 / 浮动挂载和移动 2 动作，保留此前 1 分类 / 11 selector / 71 模板，以及本批 42 声明 / 80 计划用例的独立口径。COMMON-03 / COMMON-05 的输入与 runtime owner 边界发生接口扩展，不能据此验收其他功能组。

本批实现与草稿到此收尾，不自动开下一批；状态为未验收，保留完整 TeX / Office / Worker / UI / 性能目标。

---

<a id="doc-15-latex-templates-ribbon"></a>

<a id="doc-15-latex-templates-ribbon--doc-15-latex-模板与上下文-ribbon"></a>

## DOC-15 LaTeX 模板与上下文 Ribbon

记录日期：2026-11-26。状态：**前端实现与测试草稿已落盘，未验收**。本批续接 [公式编辑、公开范围与资源](DOC-15-formulas.md#doc-15-latex-editing)，完成固定目录及其源码插入路径，不代表完整 TeX、Office 数学互操作或 DOC-15 全量完成。

按用户先实现、后统一测试的要求，未执行测试、类型检查、构建、dev、浏览器、Cargo/Rust/WASM 或基准。以下核对是读取源文件、声明计数和文本比较；没有加载或执行商业包及本项目 parser/layout。

<a id="doc-15-latex-templates-ribbon--1-固定依据与逐入口清点"></a>

### 1. 固定依据与逐入口清点

OSS 为 `E:\rust_test\univer` 的 v1.6.0，固定提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。Pro 依据为本项目缓存的 v1.6.0 发布 ES 和类型；不安装商业 SDK，不把其数学内核视为本项目已有实现。

| 来源 | 静态核实的契约 |
| --- | --- |
| [docs-latex-ui ES](../../.research.local/univer-1.6.0/packages/docs-latex-ui/lib/es/index.js) 的 `H / mt / V / U / vt / yt / bt / St / Ct / wt` | 71 个模板、11 类及顺序、源字符串、预览字符串和首占位；category menu ID 为 `docs-latex-ui.ribbon.menu.${category}`，gallery component ID 为 `docs-latex-ui.component.formula-gallery.${category}` |
| [模板类型](../../.research.local/univer-1.6.0/packages/docs-latex-ui/lib/types/common/formula-templates.d.ts)、[模板插入类型](../../.research.local/univer-1.6.0/packages/docs-latex-ui/lib/types/common/insert-formula-template.d.ts) | 模板字段及 source-range planner；选中源码替换首占位后光标停在整段插入内容后，空选区选中首占位 |
| [Ribbon 常量](../../.research.local/univer-1.6.0/packages/docs-latex-ui/lib/types/const/ribbon.d.ts)、[上下文控制器](../../.research.local/univer-1.6.0/packages/docs-latex-ui/lib/types/controllers/docs-latex-contextual-ribbon.controller.d.ts) | formula popup 打开时显示并激活上下文 tab，关闭时隐藏；不是公式 atom 被选中就永久显示 |
| ES `Nt / Ft / z.requestTemplateInsert / K` | 操作 `docs-latex.operation.insert-formula-template` 仅改当前 popup draft；无打开 popup 或坏 ID 返回 false；上下文生命周期与 draft owner 一致 |
| ES `W / xt / Tt / Et / Dt` | 常驻 Insert/Media order 8、grid row 2 / column 7；浮动文字样式 order 13；段落 Layout order 8，插入 quickBottom order 4、insert order 3，编辑 quickBottom order 5 |
| [公开公式规格](https://docs.univer.ai/zh-CN/guides/docs/features/latex) | 完整产品目标；线上演示、真实 Office 数学文件与最终效果尚待统一验证 |

本批静态逐项比较本地目录与 ES 中 71 次 `H(category,id,String.raw...)`：**类别、ID、源文本、预览文本、首占位 UTF-16 起止均一致，差异 0**。比较只解读字符串字面量与占位符，没有运行 ES、TeX 或本项目算法。下表展开具体 source，供后续复查。

本地入口口径：

- 常规 Ribbon 新增 **0** 根。已有 `doc-latex` 仍在 Docs 52（Home 33 / Insert 16 / View 3）的 Insert/Media 中，不能重复增加常驻计数。
- 新增独立上下文 tab **1**、group **1**、selector 根 **11**，目录选择项 **71**。classic / grid 是同一集合的两种呈现，不相加。
- 弹窗内增设类别 Select **1** 和同目录 gallery；它复用 71 模板，不再计作 71 个 Ribbon 根或新的模板集合。
- 既有公式右键 3 项、双击路径保持前批口径；本批没有新增段落 Layout、quickBottom、insert、移动和浮动文字样式挂载。常规溢出走共享 Ribbon 宿主，尚未实际验收。

上下文 tab ID 为 `docs-latex-ui.ribbon.formula`，order 100，contextual=true；group ID 为 `docs-latex-ui.ribbon.group.formula`，order 0。classic 依下表 order 排序；grid 的 row / column / rowSpan 如下，每项 showLabel=true。

| classic order | 类别 | selector ID | 模板子项数 | grid row / column / rowSpan |
| ---: | --- | --- | ---: | --- |
| 0 | `fractions` | `docs-latex-ui.ribbon.menu.fractions` | 4 | 1 / 1 / 2 |
| 1 | `scripts` | `docs-latex-ui.ribbon.menu.scripts` | 4 | 1 / 2 / 2 |
| 2 | `radicals` | `docs-latex-ui.ribbon.menu.radicals` | 3 | 1 / 3 / 2 |
| 3 | `integrals` | `docs-latex-ui.ribbon.menu.integrals` | 6 | 1 / 4 / 2 |
| 4 | `large-operators` | `docs-latex-ui.ribbon.menu.large-operators` | 6 | 1 / 5 / 2 |
| 5 | `brackets` | `docs-latex-ui.ribbon.menu.brackets` | 8 | 1 / 6 / 2 |
| 6 | `functions` | `docs-latex-ui.ribbon.menu.functions` | 8 | 1 / 7 / 2 |
| 7 | `accents` | `docs-latex-ui.ribbon.menu.accents` | 8 | 1 / 8 / 2 |
| 8 | `limits-logarithms` | `docs-latex-ui.ribbon.menu.limits-logarithms` | 6 | 1 / 9 / 2 |
| 9 | `operators` | `docs-latex-ui.ribbon.menu.operators` | 12 | 1 / 10 / 2 |
| 10 | `matrices` | `docs-latex-ui.ribbon.menu.matrices` | 6 | 1 / 11 / 2 |

上下文根显隐由编辑器 open 状态决定；disabled 同步捕获目标是否有效、当前 edit 权限/锁与 IME composing。实际操作入口再次检查，不依赖按钮禁用作为唯一防线。关闭时恢复打开前的有效 tab；共享 Ribbon 处理已失效分类回退。浏览器生命周期和窄屏溢出未验收。

<a id="doc-15-latex-templates-ribbon--2-全部-71-个源模板"></a>

### 2. 全部 71 个源模板

首占位使用 **0 起始 UTF-16、end exclusive**。source 包含的空格、反斜线、`&` 与矩阵换行命令均保留；本地语义标签可本地化，source 不翻译。所有预览 source 与该表 source 相同。

| 模板 ID | 类别 | LaTeX source | 首占位源码 | [start, end) |
| --- | --- | --- | --- | --- |
| `fraction-basic` | `fractions` | <code>\frac{a}{b}</code> | <code>a</code> | [6, 7) |
| `fraction-expression` | `fractions` | <code>\frac{a+b}{c+d}</code> | <code>a+b</code> | [6, 9) |
| `fraction-derivative` | `fractions` | <code>\frac{\mathrm{d}y}{\mathrm{d}x}</code> | <code>y</code> | [16, 17) |
| `fraction-partial` | `fractions` | <code>\frac{\partial f}{\partial x}</code> | <code>f</code> | [15, 16) |
| `script-superscript` | `scripts` | <code>a^{b}</code> | <code>a</code> | [0, 1) |
| `script-subscript` | `scripts` | <code>a_{b}</code> | <code>a</code> | [0, 1) |
| `script-combined` | `scripts` | <code>a_{b}^{c}</code> | <code>a</code> | [0, 1) |
| `script-left-right` | `scripts` | <code>{}_{a}^{b}c_{d}^{e}</code> | <code>c</code> | [10, 11) |
| `radical-square` | `radicals` | <code>\sqrt{a}</code> | <code>a</code> | [6, 7) |
| `radical-nth` | `radicals` | <code>\sqrt[n]{a}</code> | <code>a</code> | [9, 10) |
| `radical-nested` | `radicals` | <code>\sqrt{\sqrt{a}}</code> | <code>a</code> | [12, 13) |
| `integral-basic` | `integrals` | <code>\int f(x)\,\mathrm{d}x</code> | <code>f(x)</code> | [5, 9) |
| `integral-bounded` | `integrals` | <code>\int_{a}^{b} f(x)\,\mathrm{d}x</code> | <code>f(x)</code> | [13, 17) |
| `integral-double` | `integrals` | <code>\iint f(x,y)\,\mathrm{d}x\,\mathrm{d}y</code> | <code>f(x,y)</code> | [6, 12) |
| `integral-triple` | `integrals` | <code>\iiint f(x,y,z)\,\mathrm{d}V</code> | <code>f(x,y,z)</code> | [7, 15) |
| `integral-contour` | `integrals` | <code>\oint f(z)\,\mathrm{d}z</code> | <code>f(z)</code> | [6, 10) |
| `integral-contour-bounded` | `integrals` | <code>\oint_{C} f(z)\,\mathrm{d}z</code> | <code>f(z)</code> | [10, 14) |
| `large-sum` | `large-operators` | <code>\sum_{i=1}^{n} a_i</code> | <code>a_i</code> | [15, 18) |
| `large-product` | `large-operators` | <code>\prod_{i=1}^{n} a_i</code> | <code>a_i</code> | [16, 19) |
| `large-coproduct` | `large-operators` | <code>\coprod_{i=1}^{n} A_i</code> | <code>A_i</code> | [18, 21) |
| `large-union` | `large-operators` | <code>\bigcup_{i=1}^{n} A_i</code> | <code>A_i</code> | [18, 21) |
| `large-intersection` | `large-operators` | <code>\bigcap_{i=1}^{n} A_i</code> | <code>A_i</code> | [18, 21) |
| `large-logical-product` | `large-operators` | <code>\bigwedge_{i=1}^{n} P_i</code> | <code>P_i</code> | [20, 23) |
| `bracket-parentheses` | `brackets` | <code>\left(a\right)</code> | <code>a</code> | [6, 7) |
| `bracket-square` | `brackets` | <code>\left[a\right]</code> | <code>a</code> | [6, 7) |
| `bracket-braces` | `brackets` | <code>\left\{a\right\}</code> | <code>a</code> | [7, 8) |
| `bracket-angle` | `brackets` | <code>\left\langle a\right\rangle</code> | <code>a</code> | [13, 14) |
| `bracket-absolute` | `brackets` | <code>\left&#124;a\right&#124;</code> | <code>a</code> | [6, 7) |
| `bracket-norm` | `brackets` | <code>\left\&#124;a\right\&#124;</code> | <code>a</code> | [7, 8) |
| `bracket-floor` | `brackets` | <code>\left\lfloor a\right\rfloor</code> | <code>a</code> | [13, 14) |
| `bracket-ceiling` | `brackets` | <code>\left\lceil a\right\rceil</code> | <code>a</code> | [12, 13) |
| `function-sine` | `functions` | <code>\sin\left(a\right)</code> | <code>a</code> | [10, 11) |
| `function-cosine` | `functions` | <code>\cos\left(a\right)</code> | <code>a</code> | [10, 11) |
| `function-tangent` | `functions` | <code>\tan\left(a\right)</code> | <code>a</code> | [10, 11) |
| `function-logarithm` | `functions` | <code>\log\left(a\right)</code> | <code>a</code> | [10, 11) |
| `function-natural-logarithm` | `functions` | <code>\ln\left(a\right)</code> | <code>a</code> | [9, 10) |
| `function-exponential` | `functions` | <code>\exp\left(a\right)</code> | <code>a</code> | [10, 11) |
| `function-minimum` | `functions` | <code>\min\left(a,b\right)</code> | <code>a</code> | [10, 11) |
| `function-maximum` | `functions` | <code>\max\left(a,b\right)</code> | <code>a</code> | [10, 11) |
| `accent-hat` | `accents` | <code>\hat{a}</code> | <code>a</code> | [5, 6) |
| `accent-bar` | `accents` | <code>\bar{a}</code> | <code>a</code> | [5, 6) |
| `accent-vector` | `accents` | <code>\vec{a}</code> | <code>a</code> | [5, 6) |
| `accent-dot` | `accents` | <code>\dot{a}</code> | <code>a</code> | [5, 6) |
| `accent-double-dot` | `accents` | <code>\ddot{a}</code> | <code>a</code> | [6, 7) |
| `accent-overline` | `accents` | <code>\overline{a+b}</code> | <code>a+b</code> | [10, 13) |
| `accent-underline` | `accents` | <code>\underline{a+b}</code> | <code>a+b</code> | [11, 14) |
| `accent-overbrace` | `accents` | <code>\overbrace{a+b+\cdots+z}^{n}</code> | <code>a+b+\cdots+z</code> | [11, 23) |
| `limit-basic` | `limits-logarithms` | <code>\lim_{x \to a} f(x)</code> | <code>f(x)</code> | [15, 19) |
| `limit-one-sided` | `limits-logarithms` | <code>\lim_{x \to a^{+}} f(x)</code> | <code>f(x)</code> | [19, 23) |
| `limit-infinity` | `limits-logarithms` | <code>\lim_{x \to \infty} f(x)</code> | <code>f(x)</code> | [20, 24) |
| `logarithm-base` | `limits-logarithms` | <code>\log_{a}\left(b\right)</code> | <code>b</code> | [14, 15) |
| `minimum-conditioned` | `limits-logarithms` | <code>\min_{x \in S} f(x)</code> | <code>f(x)</code> | [15, 19) |
| `maximum-conditioned` | `limits-logarithms` | <code>\max_{x \in S} f(x)</code> | <code>f(x)</code> | [15, 19) |
| `operator-plus-minus` | `operators` | <code>a \pm b</code> | <code>a</code> | [0, 1) |
| `operator-multiply` | `operators` | <code>a \times b</code> | <code>a</code> | [0, 1) |
| `operator-divide` | `operators` | <code>a \div b</code> | <code>a</code> | [0, 1) |
| `operator-not-equal` | `operators` | <code>a \ne b</code> | <code>a</code> | [0, 1) |
| `operator-approximately` | `operators` | <code>a \approx b</code> | <code>a</code> | [0, 1) |
| `operator-less-equal` | `operators` | <code>a \le b</code> | <code>a</code> | [0, 1) |
| `operator-greater-equal` | `operators` | <code>a \ge b</code> | <code>a</code> | [0, 1) |
| `operator-element` | `operators` | <code>a \in A</code> | <code>a</code> | [0, 1) |
| `operator-not-element` | `operators` | <code>a \notin A</code> | <code>a</code> | [0, 1) |
| `operator-subset` | `operators` | <code>A \subseteq B</code> | <code>A</code> | [0, 1) |
| `operator-union` | `operators` | <code>A \cup B</code> | <code>A</code> | [0, 1) |
| `operator-intersection` | `operators` | <code>A \cap B</code> | <code>A</code> | [0, 1) |
| `matrix-2x2` | `matrices` | <code>\begin{matrix} a &amp; b \\ c &amp; d \end{matrix}</code> | <code>a</code> | [15, 16) |
| `matrix-3x3` | `matrices` | <code>\begin{matrix} a &amp; b &amp; c \\ d &amp; e &amp; f \\ g &amp; h &amp; i \end{matrix}</code> | <code>a</code> | [15, 16) |
| `matrix-parenthesized` | `matrices` | <code>\begin{pmatrix} a &amp; b \\ c &amp; d \end{pmatrix}</code> | <code>a</code> | [16, 17) |
| `matrix-bracketed` | `matrices` | <code>\begin{bmatrix} a &amp; b \\ c &amp; d \end{bmatrix}</code> | <code>a</code> | [16, 17) |
| `matrix-braced` | `matrices` | <code>\begin{Bmatrix} a &amp; b \\ c &amp; d \end{Bmatrix}</code> | <code>a</code> | [16, 17) |
| `matrix-determinant` | `matrices` | <code>\begin{vmatrix} a &amp; b \\ c &amp; d \end{vmatrix}</code> | <code>a</code> | [16, 17) |

<a id="doc-15-latex-templates-ribbon--3-数据命令历史和保存边界"></a>

### 3. 数据、命令、历史和保存边界

领域权威数据保持前批公式 atom 和原 source；模板目录与 draft owner 不进入文档快照。顶部类别 gallery、弹窗内 gallery 和公开调用都使用同一 source planner。

| 入口 / 接口 | 行为与边界 |
| --- | --- |
| `docs-latex.operation.insert-formula-template`、本地 alias `doc.operation.insert-latex-template` | 进入已注册 API operation，使用 unit 与可选 revision/history guards，再请求当前 draft sink；不产生内容历史 |
| 本地扩展 `FDocument.bindLatexTemplateEditor(insert)` | 按 OfficeStudio/unit 绑定运行时 source editor，返回 `dispose()/isCurrent()`；新 owner 替换旧 owner，旧 handle 的 dispose 不删除新 owner |
| 本地扩展 `FDocument.insertLatexTemplate(templateId)` | 调用同一 public operation；无 editor / 无效模板返回 false；UI sink 对 stale target、host、权限和 composing 返回 false |
| source planner `insertDocumentLatexTemplate` | 遵循上游空选区/已有选区行为；有限整数范围按上游 clamp；非整数和切开 surrogate pair 的范围明确拒绝 |
| Ant source draft | 保留选区并插入 source；nextTick 恢复占位或光标前确认 open、readonly、composing、draft generation 与 source 内容 |
| 应用公式 | 继续使用 `doc.command.insert-latex-formula` 或 `doc.command.update-latex-formula`；其余删除/转源文本沿用前批 canonical 命令 |
| 关闭 unit / studio | 先清理对应 owner；重建相同 unit ID 不复用已关闭 editor。关闭弹窗、API 更换和组件卸载通过 watcher cleanup dispose |
| nested/story/segment 保存 | 沿用已有捕获 target、host 和 canonical apply，保持稳定公式 ID、CUSTOM5、named `DOC_LATEX_PLUGIN` 及公开 source offsets；新增草稿覆盖表格、header 和 note 重开，尚未运行 |

template operation 的作用域是当前 unit 的临时 editor；header/note/表格的内容写入位置由该 editor 原先捕获的真实 host/selection 决定，再经过 canonical 内容事务。未新增第二份内容历史或另一套 segment 保存协议。

运行时句柄、原生 textarea ref、Canvas 和组件实例均不进入模型或 Pinia 的持久状态。公开 inline 与本地 block 扩展的区别沿用前批记录，不能把本地 block 视为已确认的 Pro 公开 displayMode。

<a id="doc-15-latex-templates-ribbon--4-算法绘制与平台边界"></a>

### 4. 算法、绘制与平台边界

数学 parser / typed AST / layout 已从 `latex-formula.ts` 拆到纯模块，旧导出路径保持。目录所需分支增加：

| 类型 / 命令 | 本地实现与仍待验收的限制 |
| --- | --- |
| 分式、左右上下标、根式 | 保留分子/分母、空基项左右 scripts 和 indexed sqrt；nested 共享 baseline |
| 积分及大型运算符 | `int/iint/iiint/oint` 及 `sum/prod/coprod/bigcup/bigcap/bigwedge`；积分 bounds 放侧面，large limits 置上下 |
| 函数、极限与对数 | roman 函数名、`lim/min/max` 条件范围及原 source；不实现数值求值 |
| 可伸展定界符 | `left/right`、绝对值/范数/尖括号/取整等；按高度放大字形，不是完整 TeX delimiter assembly |
| 重音 | hat/bar/vec/dot/ddot/overline/underline/overbrace；双点的横向测量纳入宽度，避免短 operand 的 dots 越出公式框；overbrace 用分段线近似 |
| 矩阵 | `matrix/pmatrix/bmatrix/Bmatrix/vmatrix/Vmatrix`；真实行列单元布局、最大列宽、行间距及 nested cells；Vmatrix 是目录之外已有独立语法扩展 |
| 文字与样式 | roman/bold/italic/sans/monospace、text-group 空白、显式数学 spacing、code point 与原始 UTF-16 错误位置 |
| 预算及错误 | 单次 source 65,536 UTF-16、sequence 解析项预算 16,384、readSequence 嵌套预算 64；坏环境、未配对结束符、预算/测量失败显式报错；这不是完整 AST 内存字节预算 |

这些是可审阅实现分支；没有运行全模板 parser/layout 草稿，不能将 71 条静态源匹配宣称为全模板数学效果已验收。完整数学 shaping、font ascent/descent、数学字距、复杂 script positioning、TeX style 和宏环境仍有缺口。`displaystyle/textstyle` 当前只消费声明，不完整实现其排版语义；默认普通数学字母/嵌套字体的精确效果尚待补齐。

正文继续输出共用 text/line draw commands，供现有 Canvas2D / WebGPU scene 使用。新共享预览是 **Canvas2D**，取 ConfigProvider token、DPR 和实际 Canvas 文本宽度；字体 ready/loadingdone 与 resize 触发重画，卸载移除监听，迟到回调检查 disposed。未宣称预览使用 WebGPU。

模块归属遵循 [完整工作台架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture)：模型/源保持在 document feature，纯 parser/layout 与组件分离，UI 只编排 draft 和命令。当前解析与数学布局仍是主线程有界 TypeScript，未接入数学 Worker/Rust/WASM 域；[WASM 平台与内存契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)中的版本化控制 DTO、字体版本、取消、lease/释放、memory.grow 视图和复制计量属于后续工作。此批没有引入 WASM buffer 或声称端到端零拷贝/性能达标。

<a id="doc-15-latex-templates-ribbon--5-ant-ui-与输入技术依据"></a>

### 5. Ant UI 与输入技术依据

新增及修改交互控件均为 `antdv-next`：Modal、Form/FormItem、Select、Input.TextArea、Button、Tooltip、Alert。Canvas 只绘制公式预览和编辑内容，不替代 Form 或文本输入。gallery 的 Form 与 source Form 是 sibling，避免 nested forms。

Input.TextArea 使用实际 v1.8.3 的 `TextAreaRef.nativeElement` 找到它自己的 textarea，读取 selectionStart/End 并调用 setSelectionRange。该公开 ref 可 focus/blur，但没有公开 source-range setter，因此保留这段最小原生 selection 桥；没有新增原生 textarea 或自行管理控件树。source/ref 只属于当前临时 editor。compositionEnd 延后到 nextTick，并检查 composition generation，避免旧结束事件清掉新 composition；打开动画焦点恢复同样避开 composing。

为允许编辑期间使用顶部上下文 Ribbon，Modal 设置 mask=false、scrollLock=false、focus trap=false，wrap pointer-events none / dialog auto；source draft 与内容目标 guards 仍保留。此选择与上游 range-attached popup 有布局差异，**尚未验证实际弹层点击、键盘、关闭和焦点恢复**。

本地 gallery 为三列、描述标签/tooltip 与 Ant Button，使用 440px 宿主、90px 项高和局部滚动；上游 desktop gallery 420px、min-height 80px，aria-label 为类别+source。本地 label 使用中文/英文语义名称，中文简繁体已覆盖 71 项与 11 类；源码 tooltip 保留。类别 icon 统一 Lucide Sigma，与上游 11 个专用数学 icon 不同。布局、可发现性、主题、可访问性与 IME 效果仍待统一浏览器验收。

<a id="doc-15-latex-templates-ribbon--6-修改文件与接口"></a>

### 6. 修改文件与接口

路径均相对 `packages/office-studio/src`，保留其他 Docs / Sheets / Charts 在途改动；没有改 package/lock、后端或中央清单。

| 责任 | 主要文件 |
| --- | --- |
| 纯目录、parser、layout、类型 | `features/document/latex/latex-templates.ts`、`latex-parser.ts`、`latex-layout.ts`、`latex-types.ts`；`latex-formula.ts` 保持旧路径 re-export 与模型逻辑 |
| runtime owner 与 operation | `api/document-latex-template-editors.ts`、`document-latex-commands.ts`、`facade.ts`、`office-studio.ts` |
| 上下文及 UI | `components/document/document-latex-ribbon.ts`、`document-ribbon.ts`、`DocumentLatexTemplateGallery.vue`、`DocumentLatexPreview.vue`、`DocumentLatexPanel.vue`；`components/DocumentWorkbench.vue` |
| locale / 公共入口 | `i18n/docs/locales/document-latex.ts`、`index.ts` |

新增公共导出：目录、类别/模板/插入结果类型、planner/getters/category guard、public/local template operation 常量、operation/request 类型和 runtime handle 类型。FDocument 的 bind/insert 方法是本地 UI 扩展，未冒称上游同名 Facade。Math AST 新增节点是解析/布局内部接口，模型仍保存原始 latex。前批 `documentPublicParagraphs().text` / segment alias 读取变化继续见 [前批证据](DOC-15-formulas.md#doc-15-latex-editing--5-文件归属及公开接口变化)。

<a id="doc-15-latex-templates-ribbon--7-新增未运行草稿与统计口径"></a>

### 7. 新增未运行草稿与统计口径

| 草稿 | 静态 test 声明 | 计划展开用例 | 内容 |
| --- | ---: | ---: | --- |
| [document-latex-templates.contract.test.js](../../packages/office-studio/tests/document-latex-templates.contract.test.js) | 11 | 81 | 一个目录循环声明展开 71 模板，另 10 条目录/source-range/UTF-16/locale 合约 |
| [document-latex-math-layout.contract.test.js](../../packages/office-studio/tests/document-latex-math-layout.contract.test.js) | 14 | 14 | 矩阵、定界符、根指数、limits、integral、重音、font、预算、错误与共用绘制协议 |
| [document-latex-template-facade.contract.test.js](../../packages/office-studio/tests/document-latex-template-facade.contract.test.js) | 12 | 12 | unit/studio owner、替换与销毁、revision/history guards、取消/no-op、canonical apply、稳定 ID 及 nested/header/note 保存 |
| [document-latex-templates.browser.test.js](../../packages/office-studio/tests/document-latex-templates.browser.test.js) | 10 | 10 | 真实 Ant/Canvas、上下文生命周期、Modal 打开时点顶部、source 占位/替换、grid 11 类、unicode、composition/stale、辅助 hosts、standalone 与预览主题 |
| 合计 | **47** | **117** | 全部未运行，计划展开数不是通过数 |

复用 [document-latex.html](../../packages/office-studio/tests/fixtures/document-latex.html)，新增 fixture-only API template 请求与 grid 参数。修正前批 text-group AST 草稿为 styled.value，并把旧未闭合 matrix 用例描述改为当前语义；没有执行这些草稿。前批新增 43 条和原有 7 条不计入本批 117。

静态核对确认目录 71、分类计数、上游 string/offset 匹配、菜单 ID 和文件路径；没有 Vue/TypeScript 解析器、test runner、浏览器、文件重开或性能执行结果。浏览器草稿的 synthetic composition 只检查 guard，不代表真实 Windows IME 验收。

<a id="doc-15-latex-templates-ribbon--8-剩余工作与中央同步"></a>

### 8. 剩余工作与中央同步

- 本模板批时点的段落 Layout、insert/edit quickBottom、insert、浮动文字样式与移动 popup 缺口，已在 [后续五挂载 / 移动双动作批](DOC-15-formulas.md#doc-15-latex-popmenus-mobile)落盘；该批新增 42 条声明 / 80 个计划用例，仍未运行，窄屏溢出和最终交互继续待验收。
- 全模板预览、复杂数学字体/样式、宏/环境、脚本位置、完整 TeX shaping 与更广语法仍未验收，部分尚待实现。
- DOCX/OMML 原生解析写出、真实 Office 数学样本、资源与内部 source 多样式的互操作保真仍有缺口；复用本项目 parser/writer，由主任务保留后置需求。
- 数学 Worker/Rust/WASM、取消/版本/字体缓存/内存/复制预算和大样本性能仍待实现与测量。
- 真实明暗主题、Modal 与 Ribbon 弹层顺序、焦点恢复、IME、辅助 host、内容锁和 observer/stale 回归均未验收。

中央清单由主任务同步两份 DOC-15 证据，记录常规根无增量、1 上下文分类/11 根/71 目录项、本模板批 47 条测试声明/117 个计划用例及前编辑批 43 条声明的独立口径；继续保留“未验收”。模板/入口数量不能作为数学功能完成、Office 保真或性能达标证明。此批到此收尾，不扩大到下一批。

以上保留模板批口径。最新入口同步还需关联 [popup 批记录](DOC-15-formulas.md#doc-15-latex-popmenus-mobile--6-向主任务交付)，五个有效挂载、移动 2 动作与该批 42 声明 / 80 计划用例分别计数，不重复增加 selector 或模板。
