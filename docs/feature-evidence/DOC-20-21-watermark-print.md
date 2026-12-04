# Docs 实例水印、作者水印与分页打印

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [DOC-20 / DOC-21 / DOC-22 作者水印、原生投影与分页打印](#doc-20-21-22-author-watermark-print-2026-11-29)
- [DOC-20 实例水印接入 Docs Canvas 顶层](#doc-20-instance-watermark-canvas-2026-11-29)
- [DOC-20 整表控件归属与无文本续页](#doc-20-table-continuation-2026-12-03)
- [DOC-20 无文本表格原生合同草稿](#doc-20-textless-table-rust-contracts-2026-12-03)
- [DOC-20 空页、结构留白与注释分隔页来源](#doc-20-empty-source-pages-2026-12-03)
- [DOC-20 / DOC-21 / DOC-22 本轮统一回归](#doc-20-unified-regression-2026-12-03)

<a id="doc-20-unified-regression-2026-12-03"></a>

## DOC-20 / DOC-21 / DOC-22 本轮统一回归

日期：2026-12-03。当前已进入统一验证，以下为本轮实际执行结果；后文“未运行草稿”和“验证后置”属于各节当时的历史记录，当前执行状态以本节及后续实际日志为准。完整水印/打印/Office 组合、真实 Word 重排和性能仍未验收。

- 原生 `document_watermark::tests` 家族 **43 / 43 通过**，exit 0；[真实日志](../../test-results/docs-unified-2026-12-03/watermark-family-verified.log)。包含无文本 table 原生 ZIP、break/空结构、两类 note 与 decoration 来源、完整 original/native inverse、单一绑定/原子/重复控件、外部改写拒绝；不据此声称 Word 页定位与字段更新已验收。
- Docs 工作台浏览器 **6 / 6 通过**；[真实日志](../../test-results/docs-unified-2026-12-03/docs-browser-final.log)。真实 Canvas/Ant 输入、选择、图片/表格/粘贴及右键链路；组合事件测试不代替真实 Windows IME。
- 本轮 Docs 失败合同定向 **273 / 273**、TOC/embedded/print 定向 **250 / 250** 通过；[前者日志](../../test-results/docs-unified-2026-12-03/docs-final-failures-regression.log)、[后者日志](../../test-results/docs-unified-2026-12-03/docs-toc-embedded-print.log)。范围有重叠，不累计为独立验收数；完整范围见 [Docs 清单](IMPLEMENTATION_READINESS.md#doc-readiness--docs-unified-regression-2026-12-03)。

本轮确认并修复 page-flow 完整 freshness 的 settings 依赖和无文本表格派生 drawing proof。`word/settings.xml` 使用既有完整 signature 检查 mixed content/comments/PI；原始作者子树未包含的投影 drawing 从真实集合差求得，随完整 inverse 消费其派生 proof。测试继续比较完整原始 part/native signature、每份 drawing 和 restored physical-layout proof、原始行高及分页符。第二节继承时物化的 header/footer 引用以无水印 writer baseline 的完整 main-part signature 验证逆变换，不保留不属于作者源的派生引用。

note 纯 break/结构内容接受真实 page/column break、拒绝独立 section 设置；需要编辑入口时追加真实空段落并保留全部原块。空页与打印草稿从实际 remap 来源/页几何核对，奇偶空白页使用真实逻辑编号条件。最终匹配 WASM 重建与真实 Word 各 story `Fields.Update` / `Repaginate` / `SaveAs2` 后的生产 parser 重开仍在执行，未完成之前保留未验收。

本轮新增真实 Office 矩阵入口为 [浏览器 fixture](../../packages/office-studio/tests/fixtures/document-watermark-office.js)、[Playwright 合同](../../tests/browser/document-watermark-office.spec.ts) / [配置](../../tests/browser/document-watermark-office.playwright.config.ts)、[Word COM](../../scripts/validation/document-watermark-word-matrix.ps1) 和 [逐页 PDF 检查](../../scripts/validation/document-watermark-word-pdf.py)。15 场景覆盖三类水印、正文/连续空页/奇偶空白页/逻辑重置、两种行高与绑定重复标题、空栏 minimum、两类 note break、separator-only 与 notice-only。fixture 使用生产字体准备、唯一完整布局和真实 Writer/Parser Worker/WASM；源 DOCX 与无水印 baseline 均记录 SHA-256，Word 各 story 更新后记录源 bookmark 的物理/逻辑页、真实 native SDT/绑定与 REF，再保存 DOCX 和 PDF。PDF 逐页读取实际显示的 image occurrence 并保留 PNG；只枚举 ZIP 媒体资源不代替渲染验收。

COM 使用 [Document.Repaginate](https://learn.microsoft.com/en-us/office/vba/api/word.document.repaginate)、[Fields.Update](https://learn.microsoft.com/en-us/office/vba/api/word.fields.update)、[Range.NextStoryRange](https://learn.microsoft.com/en-us/office/vba/api/word.range.nextstoryrange) 与 [WdInformation](https://learn.microsoft.com/en-us/office/vba/api/word.wdinformation) 的公开契约，`Information(3)` 为不受手动编号影响的物理页，`Information(1)` 为调整后的逻辑页。具体调用经 MicrosoftDocs/VBA-Docs 对应 API 原文复核。PDF 使用 PyMuPDF 的 [Page.get_image_info](https://pymupdf.readthedocs.io/en/latest/page.html#Page.get_image_info) 实际显示 occurrence，不把只列资源的 `get_images` 当作实际页显示证据；Context7 官方源文档已复核，安装版本随真实报告记录。这些脚本的存在只证明验收入口已补，未通过的场景仍未验收。

<a id="doc-20-21-22-author-watermark-print-2026-11-29"></a>

<a id="doc-20-21-22-author-watermark-print-2026-11-29--doc-20--doc-21--doc-22-作者水印原生投影与分页打印"></a>

## DOC-20 / DOC-21 / DOC-22 作者水印、原生投影与分页打印

日期：2026-11-29。第十二批，状态：**开发中、未验收**。本批把作者水印接到持久模型、统一命令、权限、内容历史、Ant 编辑器、分页 Canvas、DOCX 与同源打印；没有把生成过绘图、写过 sidecar 或未运行的测试草稿记成验收。测试、类型检查、前端 / Rust / WASM 构建、dev、浏览器、Office 真实重开及性能仍全部后置。

<a id="doc-20-21-22-author-watermark-print-2026-11-29--来源与入口归属"></a>

### 来源与入口归属

固定 Univer v1.6.0 commit：`eaf4cfa04fabdbcfc922c692f3450459f8a29546`，只读 `E:\rust_test\univer`。

| 来源 | 已核实事实与本地差异 |
| --- | --- |
| `packages/watermark/src/plugin.ts` | 固定插件把同一实例 controller 注册到 SHEET / DOC；此前第十一批已接全实例 Docs 图层。本批持久作者规则独立于该实例配置。 |
| `packages/watermark/src/controllers/watermark.render.controller.ts` | storage / config / user 驱动独立水印图层；不据此虚构固定版文档级作者命令。 |
| `packages/engine-render/src/components/sheets/watermark/watermark-layer.ts`、`util.ts`、`constants.ts` | 复用已核实的透明度、旋转、起点、重复和平铺相位契约；本地共享光栅已实现选中用户字段。 |
| [Microsoft Anchor 公开语义](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.wordprocessing.anchor?view=openxml-3.0.1) | 浮动绘图锚在文字中，可以相对纸张定位。段落续页的后续字符位置不等于独立物理页锚；本地只对页面上真实新段落生成页范围原生图。 |
| [Microsoft Tile](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.tile?view=openxml-3.0.1)、[Picture BlipFill](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.pictures.blipfill?view=openxml-3.0.1) | 原生透明 PNG 使用 DrawingML picture fill / tile、偏移与缩放，显式 dpi=96。字体和图片先用编辑器同源光栅准备，不在 Rust 猜字宽。 |
| 本地 `node_modules/antdv-next/dist/modal/interface.d.ts` | Modal 关闭后回调是 `afterClose` prop，不是 `after-close` emit。本批两个 Docs Modal 及共享水印 Modal 已改成 callback prop，以触发实际关闭后的回焦。 |

顶部新增**本地作者扩展根 1 项**，不是固定 OSS / Pro 的新增声明：插入 → 更多（分组 order 3），批注两项之后，标签“作者水印”，`doc-author-watermark`，命令 `doc.operation.edit-document-watermarks`；classic order 2，grid row 1 / column 2 / rowSpan 2 / showLabel。view 权限控制能否打开；输入组合 / 失活时禁用，编辑权限不足时只读查看。编辑命令为 `doc.command.set-document-watermarks`。本地 Docs 常规根从上一批 54 到 55，固定常规根 38 不变；上下文、插件、溢出和动态挂载仍按原分类，按钮数不表示完成。

打印继续使用已有“打印文档”根、应用头部入口与 `doc.command.print`；新设置 Modal 不新增 Ribbon 根。本批没有改固定上游常规根、上下文根或声明总数。

<a id="doc-20-21-22-author-watermark-print-2026-11-29--模型命令与页面闭环"></a>

### 模型、命令与页面闭环

- [document-watermark.ts](../../packages/office-studio/src/domain/document-watermark.ts)：`version:1 / rules[]`；每规则持有 ID、document / section / pages 范围、behindText / inFrontOfText、共享文字 / 图片 / 当前用户配置。pages 为从 1 开始的**物理页**，不跟随逻辑 PAGE 重置。顺序是叠放顺序。
- [document-watermark-model.ts](../../packages/office-studio/src/features/document/watermark/document-watermark-model.ts)：JSON descriptor 先验拒绝 getter、symbol、洞数组、undefined、非有限数及循环；先验后克隆，256 规则、64 层、16 MiB 聚合来源、40000 物理页上限。ID 为非空、至多512 UTF-16、无控制字符。
- [document-watermark.ts](../../packages/office-studio/src/features/document/watermark/document-watermark.ts)、[document-watermark-permissions.ts](../../packages/office-studio/src/features/document/watermark/document-watermark-permissions.ts)：文档 / 节 / 水印实体 / 对应页眉实体共同参与权限；重排同内容对象也检查对象权限。删除分节符把规则迁到最近的前一存活节，保留 ID 和顺序，在整候选上检查两端权限。归一化拒绝悬空节。
- [document-watermark-commands.ts](../../packages/office-studio/src/api/document-watermark-commands.ts)、[document-editor-commands.ts](../../packages/office-studio/src/api/document-editor-commands.ts)：flat Facade 与 wrapped editor 共用全局事务，不借受保护文字光标代替作者对象权限，不造正文。取消、源变化、revision / history / input / user 变化拒绝旧候选。主线已接 `FDocument.getWatermark / setWatermark / bindWatermarkEditor / openWatermarkEditor` 与公共 `officeStudio.watermark`。
- [DocumentWatermarkDialog.vue](../../packages/office-studio/src/components/document/DocumentWatermarkDialog.vue)、[use-document-watermark-editor.ts](../../packages/office-studio/src/components/document/use-document-watermark-editor.ts)：Ant Form、Select、InputNumber、Button、Modal；增删、排序、范围、层级，子 Modal 复用完整 [SheetWatermarkDialog.vue](../../packages/office-studio/src/components/spreadsheet/SheetWatermarkDialog.vue) 的类型 / 样式 / 上传 / 预览。外层应用才提交一次内容历史；取消、IME、失活、换文档、权限撤销、异步解码都带 owner。共享 Modal 新增 title / readOnly，保留原媒体、用户及 no-op profile 契约。
- [DocumentWorkbench.vue](../../packages/office-studio/src/components/DocumentWorkbench.vue)、[document-commands.ts](../../packages/office-studio/src/features/document/commands/document-commands.ts)：全局提交后复核 history、revision 和输入位置，保护事件回调重入；作者 no-op 不增加历史、不清 typing marks，standalone 走同业务命令。
- [document-watermark-page-cache.ts](../../packages/office-studio/src/features/document/watermark/document-watermark-page-cache.ts)、[use-document-author-watermark.ts](../../packages/office-studio/src/components/document/use-document-author-watermark.ts)、[document-author-watermark-scene.ts](../../packages/office-studio/src/features/document/rendering/document-author-watermark-scene.ts)：只准备可见纸张，以规则和纸张尺寸区分可变 Canvas 来源；behind 位于纸张后 / 正文前，front 位于正文后 / caret前。inspection host不替代正文物理页。实例 null不删除作者配置，实例图层仍是独立视口层。

<a id="doc-20-21-22-author-watermark-print-2026-11-29--docx--解析协议"></a>

### DOCX / 解析协议

| 文件 | 实际生产链路 |
| --- | --- |
| [document-watermark-export.ts](../../packages/office-studio/src/features/document/watermark/document-watermark-export.ts)、[document-watermark-preparation.ts](../../packages/office-studio/src/features/document/watermark/document-watermark-preparation.ts) | detached candidate 的 `officeDocumentWatermarkTiles[]` 持有 ruleId / PNG / 几何 / authorFingerprint。逐对象取消、deadline、陈旧与聚合预算校验；不写 live model / 历史。主线 `exportService` 已在代码字体准备后接入。 |
| [document-output-fonts.ts](../../packages/office-studio/src/features/document/services/document-output-fonts.ts)、[document-watermark-page-anchors.ts](../../packages/office-studio/src/features/document/watermark/document-watermark-page-anchors.ts) | 正文、story、note 实际字体 / Unicode sample准备后调用相同 layout；派生 `officeDocumentWatermarkPageAnchors:{anchors,unprojectedPages}`。原生页图只选 offset=0的新真实段落。 |
| [document_watermark.rs](../../crates/office-io-common/src/document_watermark.rs) | 严格作者 / Source / 绘图 / story关联 DTO、来源预算与命名空间，typed JSON作者指纹复用共享模块；native freshness不忽略任何扩展，`w:t`等空白文本也参与。指纹用于新鲜度，不是数字签名或身份认证。 |
| [docx_watermark.rs](../../crates/office-writer/src/docx_watermark.rs)、[docx.rs](../../crates/office-writer/src/docx.rs) | document / section规则写真实header DrawingML anchor、PNG关系、平铺 / 非平铺、behindDoc和顺序；首张 / 普通 / 偶数变体包含真实投影。页范围在当前layout能找到新段落的正文 / footnotes / endnotes位置写真实相对纸张图。剩余页给逐页 warning及保留作者源。 |
| [opc.rs](../../crates/office-writer/src/opc.rs) | 局部XML重写；需要拆开继承header时捕获**加水印前**的完整native XML与关系快照，物化继承副本，避免二次消费字段、控件、书签或media planner。快照保持原关系基址。 |
| [document_watermark.rs](../../crates/office-parser/src/document_watermark.rs) | 先解析真实OPC可达main / header / footnotes / endnotes、docPr ID、rId、完整绘图内容指纹和实际媒体指纹。未通过任何一项的整规则不恢复、不删图；当前原生修改 / 删除优先。安全部件重定位只在完整证明唯一时匹配，允许 `.data`等后缀，不按名称或 `word/`前缀盲删。 |
| 同一reader / 主线parser | 精确去掉已证明的drawing专用run或drawing字节范围，以及不再被任何节点引用的派生image关系。生成 `sanitized_package`，主线在唯一Duke parse之前接入，让模型提取和后续story来源都用同包；原输入envelope大小 / 文件名保留。 |
| 同一Source / reader | header去投影后整内容指纹仍相同、且前一story内容也相同，才恢复原链接并去掉物化副本的headerReference。physical_layout_sources绑定原生正文 / note / 节几何；外部改正文 / 页几何后不应用旧pages规则，保留当前原生图。 |
| [documentWatermarks.ts](../../packages/office-studio/src/parser/documentWatermarks.ts)、[document_custom_xml.rs](../../crates/office-parser/src/document_custom_xml.rs) | DTO `version / author? / sectionIndices? / projections / storyLinks?`；最后按真实节索引映射领域ID。作者sidecar按根和namespace归为编辑器来源，避免当用户customXML重复保留。 |

`sanitized_package`有256 MiB解压总量、50000部件和受限来源 / 媒体预算；重封装涉及解压、字符串和ZIP输出复制，保留原包与临时包同时存活，**不是零拷贝**。已知额外快照、PNG、TypedArray / Worker / WASM边界复制仍需统一基准逐项计量。

<a id="doc-20-21-22-author-watermark-print-2026-11-29--真实分页打印"></a>

### 真实分页打印

- [document-print-task.ts](../../packages/office-studio/src/features/document/printing/document-print-task.ts)：纯设置 `all / pages / current`、物理页、逆序、份数、彩色 / 灰度、1–4倍页面质量；有取消、deadline、陈旧判断和宏任务让出。
- [document-print-preparation.ts](../../packages/office-studio/src/features/document/printing/document-print-preparation.ts)、[document-print-permissions.ts](../../packages/office-studio/src/features/document/printing/document-print-permissions.ts)：完整字体准备后用编辑同源layout，选择真实物理页；检查独立print权限以及实际正文、表格、图片、继承story、note与作者对象view权限。按所选页准备真实图片、作者tile和实例tile，拒绝缺媒体后拿占位图充输出。
- [document-print-scene.ts](../../packages/office-studio/src/features/document/printing/document-print-scene.ts)、[document-print-output.ts](../../packages/office-studio/src/features/document/printing/document-print-output.ts)：复用 [document-scene.ts](../../packages/office-studio/src/features/document/rendering/document-scene.ts) 与 WebGPU优先 / Canvas2D回退。打印模式去选区、caret、目录编辑高亮和纸张阴影。两个版本化水印layer在页间复用，页面结果编码后放入隔离frame，按节纸张大小命名 `@page`；只到浏览器print被调用，不宣称实体打印或PDF成功。
- [DocumentPrintDialog.vue](../../packages/office-studio/src/components/document/DocumentPrintDialog.vue)、[use-document-print-editor.ts](../../packages/office-studio/src/components/document/use-document-print-editor.ts)、[document-print-commands.ts](../../packages/office-studio/src/api/document-print-commands.ts)、[document-print-editors.ts](../../packages/office-studio/src/api/document-print-editors.ts)：Ant设置、真实进度、取消、IME和关闭后回焦。Facade / Ribbon / API复用一个命令和owner。generation、用户、权限、源模型、文档及输入切换取消旧任务；主线已接专门注册、Before / After、owner身份、dispose与`assertCanPrint`。
- [document-print.ts](../../packages/office-studio/src/features/document/services/document-print.ts) 已替换原先单section的HTML打印；不再从 `documentHtml()`制造一张无限高页面。

打印已知缓存预算计入tile、已知解码图片、页面表面和编码结果；浏览器 / 字体 / GPU内部驻留、峰值与大样本长任务尚无测量，**不得声称内存达标或已优化**。当前layout仍沿用既有主线程计算；大型文档的Worker / Rust布局路径仍是后续实现与基准缺口。

<a id="doc-20-21-22-author-watermark-print-2026-11-29--草稿与只读检查"></a>

### 草稿与只读检查

以下均为**未运行草稿**，不计验收通过。AST计数按 `test`与`test.each`外层声明；Rust函数内case循环不扩成额外测试。

| 文件 | 声明 / 展开 | 覆盖意图 |
| --- | --- | --- |
| [document-author-watermark.contract.test.js](../../packages/office-studio/tests/document-author-watermark.contract.test.js) | 17 / 29 | 严格JSON、预算、范围、权限、顺序、节迁移、图层、Facade / single history / snapshot、Before取消 / 输入陈旧、OPC索引。 |
| [document-print-layout.contract.test.js](../../packages/office-studio/tests/document-print-layout.contract.test.js) | 10 / 17 | 设置、物理页 / 逻辑页重置、纸张、实际来源view、print / export独立、同场景、段落锚与续页gap、取消、story链接。 |
| [document-author-watermark.browser.test.js](../../packages/office-studio/tests/document-author-watermark.browser.test.js) | 7 / 9 | Ant完整编辑、真实图片上传、物理scope / 层级、单历史、公有重开、IME / readonly / owner / KeepAlive、真实2D / GPU打印场景、隔离print输出与实际writer / parser Worker/WASM。无真实adapter时GPU场景单列skip。 |
| [document_watermark_tests.rs](../../crates/office-parser/src/document_watermark_tests.rs) | 8 / 8 | 真实ZIP / 原生图、当前图 / 媒体 / 删除优先、relocate、正文页图、UTF16 / 未知owner拒绝、空白页gap、正文 / 几何陈旧、继承rich header字段事件不被二次消费。 |
| [document-watermark.html](../../packages/office-studio/tests/fixtures/document-watermark.html) | 夹具，0声明 | 复用真实Workbench、记录真实作者缓存与render surface、只在测试夹具拦浏览器print以检查页结果；支持实际Office Worker重开。原第十一批声明数不回写。 |

本批Docs自有 **42 / 63**，累计前十一批184 / 224后为 **226 / 287**，执行0。主线独立 [document-print-shared.contract.test.js](../../packages/office-studio/tests/document-print-shared.contract.test.js) 当前9 / 9不重复算入此42 / 63；主线其他共享草稿也分别登记。

主线已对本批途中文件做只读TS / SFC / template / CSS AST、相对引用、文档链接、Rust语法和diff检查；之后新增的native freshness、继承header快照与本证据仍交主线做最后统一只读检查。Docs已单独对4个watermark Rust模块及`docx.rs / opc.rs`执行 `rustfmt --edition 2024 --emit stdout --config skip_children=true`语法读取，对4份mjs草稿做TS AST计数：未调用测试入口、类型检查、构建、Cargo、WASM、dev或浏览器。

<a id="doc-20-21-22-author-watermark-print-2026-11-29--未完成与未验收"></a>

### 未完成与未验收

1. 物理pages原生投影：奇偶空白页、只含跨页续段的页、当前无新原生段落锚的部分结构仍缺真实投影；不通过新增文字、改分节、逻辑PAGE IF或仅sidecar替代。Word / LibreOffice重分页与本地layout也尚无一致性验收。
2. continuous共享纸张中，section规则目前匹配该页任一section片段；可能叠多节规则，与Word header最后节可观察语义仍需样本核实。
3. 普通原生水印的独立作者识别、VML传统水印、第三方软件改写DrawingML后恢复可编辑配置、浮动图的完整反推仍未完成；当前未经证明的图按既有drawing / source保真链保留，绝不盲删或拿旧sidecar覆盖。
4. 不同section header物化、图片平铺 / 像素DPI / 层级、字段 / 控件 / note、复杂表格、主题 / 只读 / IME / 焦点、两个后端以及真实Office往返全未运行。
5. 打印仅通过浏览器系统对话框及另存PDF；独立PDF编码器、系统打印机状态、大样本内存 / 长任务与全部高级绘图可打印闭环还需继续实现 / 验收。

以上缺口保持在完整目标内；第十二批不替代剩余Docs或全部65组的实现目标。

---

<a id="doc-20-instance-watermark-canvas-2026-11-29"></a>

<a id="doc-20-instance-watermark-canvas-2026-11-29--doc-20-实例水印接入-docs-canvas-顶层"></a>

## DOC-20 实例水印接入 Docs Canvas 顶层

日期：2026-11-29。状态：**开发中、未验收**。本批接入主线共享实例水印、现有 `SheetWatermarkRenderCache` 与真实 Docs 重绘链，不增加独立内容历史或另一份水印光栅算法。没有新增顶部入口、领域持久字段、Office / Worker 协议或商业依赖；全部 65 组仍未验收。测试、类型、前端 / Rust / WASM 构建、dev、浏览器、Office 和性能继续后置。

续接：[第十二批作者水印、原生投影与分页打印](DOC-20-21-watermark-print.md#doc-20-21-22-author-watermark-print-2026-11-29) 已继续实现领域作者规则与输出链；下文“没有作者字段”等描述保留第十一批当时状态，不据后续实现改写本批历史计数或验收结论。

<a id="doc-20-instance-watermark-canvas-2026-11-29--固定来源和范围"></a>

### 固定来源和范围

固定 Univer v1.6.0：`eaf4cfa04fabdbcfc922c692f3450459f8a29546`，只读 `E:\rust_test\univer`。本批读取以下真实源码：

| 路径 / 符号 | 已核实事实 |
| --- | --- |
| `packages/watermark/src/plugin.ts::_initRenderDependencies` | 同一 WatermarkRenderController 注册给 UNIVER_SHEET / UNIVER_DOC；另列 SLIDE / BASE 不属于本轮产品范围 |
| `packages/watermark/src/controllers/watermark.render.controller.ts` | 创建独立 WatermarkLayer；读取全局存储、监听共享配置变化；userInfo 使用运行时当前用户，变化后标记主组件 dirty |
| `packages/engine-render/src/components/sheets/watermark/watermark-layer.ts` | layer 保存配置 / image / user，渲染时调用共用 renderWatermark；增量 dirty bounds 使用真实 clip |
| `packages/engine-render/src/components/sheets/watermark/util.ts` | 文字 / 图片 / userInfo 使用 Canvas 尺寸、x/y、repeat、spacing、角度与 alpha 绘制。固定版 userInfo 当前执行 name，email / phone / uid 分支仍被注释；本项目共享渲染已独立实现配置选中的字段，不把它们说成固定版已执行 |
| `packages/engine-render/src/components/sheets/constants.ts` | 水印 layer index 为 10，与内容层分离 |

本批不新增 Ribbon / 菜单项，常驻、扩展、溢出、上下文入口增量均为 0。固定 Facade `FOffice.addWatermark` / `deleteWatermark` 的实例级操作与本项目共享 Pinia 配置由主线负责；本批修复它们只影响 Sheets、Docs 没有真实画布层的断点。

本地当前 `DocumentModel` 没有 watermark 字段，Docs 也没有已实现的持久作者水印 / 原生水印映射。本批的 Workbench `watermark` 参数是调用者提供的呈现回退，不能当作 JSON / DOCX 作者水印能力。实例 `undefined` 委托该参数；`null` 显式隐藏；模型覆盖参数。实例配置和 user context 均不写入文档内容。

<a id="doc-20-instance-watermark-canvas-2026-11-29--生产链路与共享边界"></a>

### 生产链路与共享边界

| 文件 | 真实改动 |
| --- | --- |
| [DocumentWorkbench.vue](../../packages/office-studio/src/components/DocumentWorkbench.vue) | 通过主线 FDocument 只读桥读取实例配置；按 API owner 和 generation 显式 watch，避免将大配置克隆绑定到每次正文变化；提供可选 watermark / watermarkUser 参数，向 Canvas 传有效呈现和 owner |
| [DocumentCanvasViewport.vue](../../packages/office-studio/src/components/document/DocumentCanvasViewport.vue) | 使用同一共享缓存；watch 只触发 draw，不重新提交模型 / 历史；正文场景和 content-control 场景完成后最后追加水印；失败反馈使用已有 ConfigProvider 下的 antdv-next Alert |
| [use-document-watermark-canvas.ts](../../packages/office-studio/src/components/document/use-document-watermark-canvas.ts)（新） | 仅负责 Vue owner / 配置 / 用户 / 视口 / 缓存生命周期；mounted / activated 同步，owner 变化及 deactivated 清除并取消旧任务，unmounted dispose |
| [document-watermark-scene.ts](../../packages/office-studio/src/features/document/rendering/document-watermark-scene.ts)（新） | 在同一 RenderScene 尾部追加视口 0 / 0 的 image 命令，携带实际尺寸和 sourceVersion；不再次施加已入光栅的旋转 / alpha |

主线独占的 [facade.ts](../../packages/office-studio/src/api/facade.ts) 新增 `FDocument.getInstanceWatermark()` / `instanceWatermarkGeneration` 只读桥，先检查 unit 仍存在，再读现有 Studio 接口。本批只消费，不重复计为 Docs 修改文件。共享初始化、操作、存储、模型、光栅、取消、预算和真实 XLSX 读写仍由主线 / Sheets 负责，不复制到 Docs。

API owner 同时用于 Canvas 缓存归属；相同文档 ID 换 Studio / Facade 后仍取消旧 owner 的准备任务。无 Facade 的独立挂载以原 document ID / model 作为 owner。缓存复用共享的真实图片下载 / 解码、字体等待、取消 token、像素与绘制预算。变更配置、关闭 / 失活和更换文档不会把过期图片异步结果写回当前层。JS 光栅 / 解码资源随 cache 释放；GPU image cache 仍按既有 renderer 预算淘汰和 surface dispose 管理，本批不宣称失活时所有 GPU 资源立即清零。

水印相对编辑视口固定；文档缩放、纸张 / 页眉页脚、正文滚动、选区、光标、内容控件和对象层保持现有坐标与命中协议。视口 resize 生成对应尺寸的缓存 source / version。Canvas2D 和 WebGPU 消费同一命令与透明光栅；WebGPU 路径仍有既有中间 Canvas 拷贝与纹理上传，不宣称全向量 GPU 或零拷贝。

新增交互控件仅为 antdv-next Alert，没有新原生表单 / 自绘按钮；现有文字输入仍为 Ant 输入桥，未改 IME 或焦点逻辑。主题 / 焦点 / 真实系统 IME 和两后端的实际表现仍未验收。

<a id="doc-20-instance-watermark-canvas-2026-11-29--草稿与静态证据"></a>

### 草稿与静态证据

| 文件 | 新增声明 / 展开 | 关注点 |
| --- | ---: | --- |
| [document-watermark-scene.contract.test.js](../../packages/office-studio/tests/rendering/document-watermark-scene.contract.test.js)（新） | 8 / 11 | 顶层命令位于内容 / caret / 控件之后、三种缩放 / 滚动、缺 raster 保原、resize / version；真实 Facade generation、跨文档共享且历史 / revision 不变、脱离副本 / Studio 隔离、关闭 unit 拒绝 |
| [document-watermark-workbench.browser.test.js](../../packages/office-studio/tests/document-watermark-workbench.browser.test.js)（新） | 8 / 9 | classic / grid 实际 Canvas 消费、Ant 输入 / 历史 / 重开、回退 / 显式隐藏 / 委托、旧图任务与 owner、KeepAlive / resize / 相位、运行时用户、Ant 错误恢复、两后端真实提交；无可用 adapter 的 WebGPU 场景单列 skip |
| [document-watermark.html](../../packages/office-studio/tests/fixtures/document-watermark.html)（新） | 浏览器夹具，非测试声明 | 真实 Workbench / Studio / FOffice，追踪实际缓存 source 到 Canvas drawImage / GPU copy 的消费；不向产品增加测试专用状态或方法 |

本批 **16 声明 / 20 展开，运行 0**；前十批 168 / 204，累计 **184 声明 / 224 展开，运行 0**。共享主线另增的 bridge / 初始化测试独立统计，不在此重复累加。

最终只读静态覆盖 8 文件：4 生产、2 草稿、1 HTML 夹具、1 专项文档。7 段 TS / mjs / SFC / HTML 内嵌脚本语法、2 份 SFC template AST、2 份 CSS 语法及 206 处本地 import / export 已核对；主线两个 bridge 签名存在。8 个文档本地链接、5 个固定上游路径存在，5 份来源与固定提交无差异；文本和 `git diff --check` 通过。没有执行 vue-tsc、SFC 编译、构建、产品函数、测试或浏览器，不能外推实际验收。

本批尝试 context7 获取 Vue 文档时返回月额度已满，随后读取 Vue 官方 [watch / reactivity API](https://vuejs.org/api/reactivity-core.html#watch) 与 [生命周期 API](https://vuejs.org/api/composition-api-lifecycle.html#onunmounted)。本地 Vue 声明为 `^3.5.44`；按显式 source watch 和 setup 同步注册 / 自动停止、onUnmounted 手动释放外部资源的契约实现，不执行框架编译。官方文档与源码静态证据均不代替真实生命周期 / 输入验收。

<a id="doc-20-instance-watermark-canvas-2026-11-29--尚未完成与未验收"></a>

### 尚未完成与未验收

- Docs 持久作者水印、命令 / 专用 UI、JSON / 公开 snapshot 映射、原生 DOCX 导入导出、页 / 节范围、真实打印 / PDF 水印尚未实现；`watermark` 呈现参数和全局存储不能替代这些能力。
- 全实例配置的 Docs 文件保存 / 原生导出行为继续与主线协调，本批没有将实例配置注入文档快照，也没有承诺文件携带该层。
- 共享 cache 的视口预算失败后重试、字体变化、跨 owner / 失活 / 卸载、迟到图片、只读 / IME / 焦点、主题和双后端均需统一运行验证。共享 source 的失败状态沿现有缓存语义保留，实际恢复场景不能由一个静态 watch 推断完成。
- 实际独立应用 / Office 重开和大样本数据、耗时 / 帧时间 / 长任务 / 传输 / JS-WASM-GPU 内存未测，未声明性能优化或完整 DOC-20 验收。

完整 Sheets / Docs / Pro 范围和所有最终验收要求保持。

---

<a id="doc-20-table-continuation-2026-12-03"></a>

## DOC-20 整表控件归属与无文本续页

日期：2026-12-03，续接 2026-12-02 实现，状态：未验收。当前普通段落/对象/表格/奇偶空白页 page-flow、note/控件条件页眉和 guarded inverse 已存在；上述 2026-11-29 的全部缺失描述保留历史时点，当前剩余归属以 [Docs 收口清单](IMPLEMENTATION_READINESS.md#doc-readiness) 为准。本轮新增常驻、扩展、溢出及上下文入口均为零。

固定来源沿用 v1.6.0 `packages/watermark/src/plugin.ts`、`controllers/watermark.render.controller.ts` 及 `packages/engine-render/src/components/sheets/watermark` 的同一水印配置/图层契约。物理页切分是本项目 Office 投影责任：既有 `document-block-continuation.ts` 的 source cursor 与 `LayoutTableFragment` 为唯一来源，不能由文字长度或缓存 PAGE 值构造第二套分页。

| 修改文件 | 本轮真实前端变化 |
| --- | --- |
| [document-watermark-native-owner.ts](../../packages/office-studio/src/features/document/watermark/document-watermark-native-owner.ts) | 只要 dataBinding 字段存在即保持单一原生身份，包含 docPartObj；整表归属检查遍历所有 descendant，包括 sibling cell、行 wrapper、嵌套表、续格与重复标题。选中普通左格文字仍会识别右格/标题中的绑定或原子控件 |
| [document-watermark-table-flow.ts](../../packages/office-studio/src/features/document/watermark/document-watermark-table-flow.ts) | 同一 published fragment/source cursor 同时服务 line 与无文本页路径，返回完整 row/rowId/consumedHeight/complete/paragraphs/tables、repeatHeader 和页内 top；同页第二栏不新增物理 cut，note host 按种类及 ID 隔离 |
| [document-watermark-page-anchors.ts](../../packages/office-studio/src/features/document/watermark/document-watermark-page-anchors.ts) | 整表需要单一身份时，文本/图片/分隔线使用现有 headerPageField carrier。上述内容均无合法锚时，正文及匹配 footnote/endnote 的物理表格续页使用 blockId:tableId、blockKind:table、offset:0、真实 tableContinuation 与 lineTop；note、single-owner、placement 保留条件页眉参数 |

table offset0 仅是 DTO 占位，不能直接当作源表起点 PAGEREF 证据。主任务负责 Rust 消费 cursor、实际物理分片边界、书签宿主及 guarded inverse，并保持 bound/atomic/repeating SDT 的单一身份约束。`duplicate_wrapper` 对非空单一 owner 的拒绝不证明重复标题的 `remap_repeated_identities` 也拒绝；2026-12-03 生产复核发现后者重配全部 SDT id 并复制绑定，随后已通过 [真实原值 bookmark/REF 投影](../../crates/office-writer/src/docx_watermark_repeated_controls.rs) 处理：原 owner 保持单一，重复显示包含 dirty REF 与完整缓存。前端 fallback 和原生端六模块已接，进入统一验证前复核；不能因 unprojectedPages 变为空便标为完成。其后的显式 break、结构留白和注释分隔页来源已在本专题末节接线；组合与真实 Office 页定位仍未验收。

[document-watermark-page-anchors.contract.test.js](../../packages/office-studio/tests/document-watermark-page-anchors.contract.test.js) 为十个声明、十四个展开草稿：绑定/日期/图片/重复控件 sibling、无关表隔离、行 wrapper/嵌套控件、空 binding/部件库、行高留白实际锚计划、绑定无文本 table、两类 note/repeated-header、同页跨栏和失效来源。模型前后相等断言检查前端准备不改作者；所有草稿未运行。

本轮前端只读检查为五个 TS/JS 脚本、44 处相对引用、三份专题/清单的 73 个本地链接、一个新增显式锚点、三个固定来源路径，失败零，diff 通过；其中包含既有图表主题草稿静态复核。类型、前端/Rust/WASM 构建、dev、浏览器、真实 Word Fields.Update/Repaginate、Office 重开、两渲染后端和性能仍统一后置。效果 DAG 的 Rust 像素执行/Worker/raster 已在 HEAD 接齐，本轮只读核实的十一处文件与 HEAD 相同，旧“在途”改为组合验收；复杂 retained/native-source 分支仍需逐项证据。没有新增 UI 控件，本轮不改变既有 Ant 输入/属性界面，但其主题、IME 和焦点仍需最终回归。

<a id="doc-20-textless-table-rust-contracts-2026-12-03"></a>

### DOC-20 无文本表格原生合同草稿

日期：2026-12-03。新增 [document_watermark_textless_table_tests.rs](../../crates/office-parser/src/document_watermark_textless_table_tests.rs)，并在 [父 page-flow 合同](../../crates/office-parser/src/document_watermark_page_flow_tests.rs) 末尾挂载；父 helper 与既有合同正文保持。八条 Rust `#[test]` 为未运行草稿，函数内 fixture/case 循环不扩成额外测试。

| 原生合同 | 实际断言 |
| --- | --- |
| 两次行高留白续页 | blockKind:table / 真实 row/rowId/cursor；300px 的 exact/atLeast 行按累计 consumedHeight 100/220px 分为 100/120/80px，即原生 1500/1800/1200twips；原文本只留在来源片段，两个 carrier 有真实 pageBreakBefore |
| 条件页眉源 | 从实际 header instrText 提取 PAGEREF 名称，逐个定位到物理 pageBreakBefore carrier 的 bookmarkStart/End；排除源表首段 offset0 书签；完整 PAGE/锁定 INCLUDEPICTURE 及 header inverse |
| 绑定控件归属 | 整表、物理 tc、tr 控件分别覆盖文本位于首片或末片；只有原始 SDT/id/dataBinding 和原锁，完整原 table/control registry 与 baseline 逆投影相等 |
| 原子/重复控件 | date/dropDownList/checkbox/repeatingSection/repeatingSectionItem 的正文 owner 保持单一，表格仍产生三片，书签保持在控制外 |
| 重复标题控件 | 标题跨完整两行 vMerge，正文无文本两次续页；bound/date/checkbox/repeatingSection/repeatingSectionItem 的标题每片完整，但只有原 owner/id 和至多一次 binding；从 fldSimple w:instr 或 instrText 提取 REF 名称，定位唯一成对原值 bookmark，检查 dirty、源值与完整 cache，真实 inverse 保留来源 |
| 脚注与尾注 | 唯一 note 和正文 reference；同一 note 内三片、完整 merged header、实际源 carrier 和表格/样式/文档逆投影 |
| 非法来源 | 外来 table/row/paragraph、非零占位 offset、page0、未测量 lineTop、非法 owner/height、重复 complete 与 UTF-16 surrogate 内切点拒绝输出 |
| 外部改写 | 修改正文实际 source bookmark 或 header PAGEREF 后保留当前原生 art，拒绝整份旧 inverse；不发布部分逆恢复 |

只有这些合同实际执行后才记录 ZIP 验证结果；真实 Word Fields.Update/Repaginate、PAGEREF 在 note/重复标题/行高空白页的物理定位、REF 随原控件值更新、Office 保存重开与性能仍单独验收。当前无文本 carrier 和 single-owner 重复标题的生产 Rust 已由主任务接线并进行统一验证前复核；不以草稿存在或拒绝分支充当完整功能完成。

新增 Rust 文件已按 `.agent/AGENTS.md` 使用 rustfmt 格式化。追加静态结果为两个 Rust 文件只读语法、新草稿 100 列/空白、十九个父 helper、一处模块挂载、八条声明、三份文档八十八个本地链接/锚点与 diff 全部通过；测试、Cargo/WASM、类型、构建、dev、浏览器及基准运行均为零。共享效果 DAG 的 HEAD 调用链及待组合验收依据见 [Docs 收口清单](IMPLEMENTATION_READINESS.md#doc-readiness)。

<a id="doc-20-empty-source-pages-2026-12-03"></a>

## DOC-20 空页、结构留白与注释分隔页来源

日期：2026-12-03。本轮已确认的开发尾项已接入生产，状态仍为未验收；常驻、扩展、溢出和上下文入口增量均为零。固定 Univer 来源沿用上述 v1.6.0 水印插件和共享图层。新增来源协议属于本项目真实分页与 Office 投影责任，未声称是 Univer 私有算法或已验证的 Word 分页行为。

| 来源与文件 | 实际实现 |
| --- | --- |
| [布局类型](../../packages/office-studio/src/features/document/layout/document-layout-types.ts)、[break 执行](../../packages/office-studio/src/features/document/layout/document-block-layout.ts)、[结构布局](../../packages/office-studio/src/features/document/layout/document-structural-layout.ts)、[栏均衡](../../packages/office-studio/src/features/document/layout/document-column-balance.ts) | 实际分页发布 transient sourceBreaks / structureFragments，记录 break 前后物理页与栏、page/column/none transition 及冗余 page/section 复用；结构 fragment 记录完整原始 rowHeight、累计 consumedHeight、contentComplete 和 stacked 作者 columnId。均衡提交同步替换来源，不建立第二分页模型 |
| [note 来源保留](../../packages/office-studio/src/features/document/layout/document-note-layout-common.ts)、[脚注](../../packages/office-studio/src/features/document/layout/document-footnote-story-flow.ts)、[尾注](../../packages/office-studio/src/features/document/layout/document-endnote-layout.ts) | 两类 note 的分组、测量、host tagging 和平移保留容器及上述来源。真实 separator / continuationSeparator / continuationNotice invocation 携带 sourceNoteId；超长分隔内容产生的真实物理页保留普通 note 归属，不作为独立 inspection 页丢弃 |
| [break source](../../packages/office-studio/src/features/document/watermark/document-watermark-break-flow.ts)、[structure source](../../packages/office-studio/src/features/document/watermark/document-watermark-structural-flow.ts)、[decoration source](../../packages/office-studio/src/features/document/watermark/document-watermark-note-decoration-flow.ts)、[page anchors](../../packages/office-studio/src/features/document/watermark/document-watermark-page-anchors.ts) | 原有文本/对象/table 路径后，按实际 break、contentComplete 结构留白、真实注释分隔 invocation 选择 carrier；拒绝 inspectionHost 和陈旧 kind/row/column/geometry。分隔页引用所属普通 note 的真实已布局来源，附 sourcePageIndex/sourcePageNumber/physicalPageDelta/pageNumberDelta，不在重复 special story 放重复书签 |
| [原生 empty flow](../../crates/office-writer/src/docx_watermark_empty_page_flow.rs)、[page flow](../../crates/office-writer/src/docx_watermark_page_flow.rs)、[DOCX 接线](../../crates/office-writer/src/docx.rs) | 原 break paragraph 前后生成无文字、1 twip exact line 的真实 bookmark carrier；只归一化已证明冗余的唯一 page break，原 section XML 保留。完整原始 paragraph 进入 guarded inverse；table replacement 中的 nested break 同样保留来源。staging namespace 为内部控制数据，strip 后才捕获实际 proof |
| [结构 native 来源](../../crates/office-writer/src/docx_structures.rs)、[table flow](../../crates/office-writer/src/docx_watermark_table_flow.rs)、[watermark planner](../../crates/office-writer/src/docx_watermark.rs) | 从本次真实 officeStructure boundary 校验作者 container/row/column 并读取实际 native paragraph；不由前端猜生成 ID。Continuation.sourceHeight 保存完整测量源高度，连续切片扣除先前 consumedHeight，原文本与单一 owner 保持来源归属 |
| [原生 decoration 校验](../../crates/office-writer/src/docx_watermark_note_decoration_flow.rs)、[条件页眉](../../crates/office-writer/src/docx_watermark_conditional_header.rs) | 严格验证 note 种类、实体、源 block membership、owner/carrier 和物理/逻辑页差。table carrier 使用 sourcePageIndex；条件域分别保存源页缓存与目标页缓存。零页差沿用 PAGE/PAGEREF，非零页差用嵌套公式 PAGEREF sourceBookmark 加逻辑页差，字段 dirty，可由 Word 更新 |

这些来源仅存在于派生布局与 detached export DTO，不写入作者内容历史。Office 侧 carrier 和来源 marker 复用完整 guarded inverse；原生 source/header/special-story 改写后的旧 inverse 拒绝行为已有草稿，尚未执行。没有新增 UI 控件，主题、IME、焦点及现有 Ant 输入仍随统一浏览器回归验证。

新增 [document-watermark-empty-pages.contract.test.js](../../packages/office-studio/tests/document-watermark-empty-pages.contract.test.js) 为 **12 声明 / 18 展开、运行 0**，使用生产 layoutDocument 和确定性 measurer：连续中间/末尾空页、两种 page/section 复用、同页 columnBreak、空 quote/callout/code/columns、horizontal 400px 源行按 0/160/320px 进度、stacked row/column 与前行 gap、两类 note 的来源保留/平移、真实 separator-only/notice-only 页、陈旧来源与 inspection 拒绝、既有空 paragraph 的 offset0 回归。

新增 [document_watermark_empty_page_tests.rs](../../crates/office-parser/src/document_watermark_empty_page_tests.rs) 为 **9 条 Rust 草稿、运行 0**；[父合同](../../crates/office-parser/src/document_watermark_page_flow_tests.rs) 仅追加模块挂载。实际 ZIP 草稿检查 break carrier 和原 token、normalization inverse、columnBreak、四类空结构的 native input paragraph、horizontal/stacked row 切片、原文本/单一控件、两类 note 的 separator/notice PAGEREF 算术、非法来源及 source/header/separator 外部改写拒绝整份 inverse。

本轮只读静态结果：11 个生产 TS 与两份 JS 草稿共 13 文件、141 处相对引用，语法/引用失败零；8 个生产 Rust 与两个 Rust 草稿文件仅用 rustfmt --emit stdout / skip_children 读取语法，10 文件通过、无写出。新增 Rust 文件已按 100 列格式化。声明/展开、文档链接/锚点、来源路径与 diff 的最终静态结果见 [Docs 交接清单](IMPLEMENTATION_READINESS.md#doc-readiness--docs-empty-source-static-2026-12-03)。未运行产品函数、测试、类型检查、前端/Cargo/WASM 构建、dev、浏览器、Office 或性能。

统一验证须覆盖来源组合、nested break 与空结构相邻、逻辑页号重置、完整 note/控件/重复标题、源映射生成顺序以及真实 Word Fields.Update / Repaginate 后的 PAGEREF 物理定位。尤其超长 special story 与普通 note 的页差来自本项目实测布局，尚无 Word 等价证据。完整 Writer→Parser→独立 Office→Parser、WebGPU/Canvas2D、复制字节与峰值内存/大样本性能保持未验收；草稿或 unprojectedPages 为空不能替代验收。

### 2026-12-03 统一验证修复

以上运行零与旧未接线描述为当时记录，当前以 [2026-12-03 实际验证报告](DOC-unified-validation-2026-12-03.md)为准。首轮前端分页/引用合同 37 / 37、Rust 原生水印家族 48 / 48；本轮追加完整 separator invocation 后为前端四文件 73 / 73、empty-pages 后续 25 / 25、Parser 52 / 52、Writer 4 / 4 与 common 1 / 1，彼此重叠不累加。匹配新生产代码的 Writer / Parser WASM 已重建并保留 SHA-256。新增 [完整物理尾页切点](../../packages/office-studio/src/features/document/watermark/document-watermark-page-flow-cuts.ts)没有 rule/drawing，不扩大水印范围；最后 pageBreak 后的未覆盖空页仍有可逆无文本载体。[正文注释引用来源](../../packages/office-studio/src/features/document/watermark/document-watermark-note-reference-source.ts)和 [Rust 校验](../../crates/office-writer/src/docx_watermark_note_reference_source.rs)使用实际 reference glyph 所在页，保留 note-body source cursor；Word note-story PAGEREF 的引用页语义与物理注释页分开。

[separator projection](../../packages/office-studio/src/features/document/watermark/document-watermark-note-decoration-projection.ts)只消费真实布局 invocation、block/UTF-16 边界与物理几何；[Rust](../../crates/office-writer/src/docx_watermark_note_decoration_projection.rs)把完整作者 special story 放入对应 ordinary note，保持单一真实 note marker，保存同 part 的整 note inverse。重复内容的[分段域引用](../../crates/office-writer/src/docx_watermark_repeated_field_references.rs)和 [VML/OLE 身份](../../crates/office-writer/src/docx_watermark_repeated_legacy_ids.rs)同步重配，不依赖硬编码的 7/8/5 段分页。[空续行补偿](../../crates/office-writer/src/docx_watermark_table_flow.rs)现按 hRule 区分：exact 空续片扣实际半上下边框，atLeast 空续片扣完整上下边框，两者均扣前置 1 twip carrier；原文字/图片/字段行、首片和无分片表格保持。无作者[空 stories](../../crates/office-writer/src/docx_story.rs)的 header/footer 均使用 1 twip exact 最小合法段落，恢复 standard footer 的诊断方案已撤回。对应 table/story 原生合同已为 5 / 5，exit 0。whole note 仅允许[精确 footnotes/endnotes part 和 native id/type](../../crates/office-io-common/src/document_watermark_page_flow.rs)，原始签名与 stale-source/media 守卫保持。

正式 Word/PDF 首轮 8 / 15、补尾页后 11 / 15；2026-12-03 15:12（Asia/Shanghai）正式 SHA 的生产浏览器为 15 / 15、Word/PDF 为 12 / 15，Word 保存重开首轮为 0 / 15。随后两种 note 手动分页与 atLeast 分支已修复接线，但尚未用新 WASM 重生成正式样本；作者状态恢复与包级来源等价由主任务收口。完整报告与冻结失败证据见上述验证报告，不能由合同或诊断文件宣布全部水印已验收。

### Word `SaveAs2` 来源守卫复查（仅静态）

按[冻结 Word 矩阵](../../test-results/docs-unified-2026-12-03/docs-watermark-note-projection-word-immutable.json)的 `sourcePath` / `sourceSha256` / `roundtripPath` 对了 15 对。15 个原生导出的 SHA-256 都吻合；Word 将作者来源重命名为 `customXml/itemN.xml`，但从主部件 OPC 关系定位后，15 份解码的 `Source` 内容均未改。原始和重保存 ZIP 均不含 `documentWatermarkPackageProof`；[0/15 重开报告](../../test-results/docs-unified-2026-12-03/docs-watermark-note-projection-word-reopen.json)没有走当前包级等价分支。

- 旧 `document_watermark_page_flow::restore` 先按 receipt 的部件名取当前 XML。11 例在这一层缺件：首个缺件分别是 `customXml/office-tables.xml`（2）、`customXml/office-content-controls.xml`（2）、`word/header5.xml`（6）和 `word/officeWatermarkBlankfooter1.xml`（1）。`bound-repeated-header` 中 controls/tables 的 payload 文本仍在 `customXml/item2.xml` / `item3.xml`；`docPr=1610612736` 的图由 `word/header1.xml` 移到 `word/header2.xml`，原 `header1.xml` 已是另一张图。不能只按同名部件或按图 ID 回放。
- 其余 4 例部件齐全，但 `word/document.xml` 中 receipt 的 `(docPr=1610612736, rIdOfficeWatermark1)` 不再匹配：`logical-reset` 变为 `rId14`，`image-subset` / `text-subset` / `user-subset` 变为 `rId8`。其中 `image-subset` 的 `officeDocumentWatermark1.png` 与重命名后的 `image1.png` 字节完全相同；解析关系并比较展开后的绘图 XML，差异仅是 `r:embed`、新增 `wp14:anchorId/editId` 和移除 `mc:Ignorable`。已将这个有实物证据的改写补进 `document_watermark_package_proof_tests.rs` 的未运行草稿；仍要求完整包级等价及原有原生守卫通过，现有媒体变更拒绝合同保留。
- 这不是整包等价证明。`bound-repeated-header` 的 `word/document.xml` 投影签名 `185a136c7470ff16` 变为 `5ca89b864f7aaef7`；原生 `w:sdtPr/w:id=1` 未变，仅属性子项换序，不能据此把解析器生成的 ID 当成作者 ID。`endnote-break` 的原生尾注及正文引用 ID 同步由 `1` 改为 `2`，续注提示由 `-2` 改为 `1`。设置、编号及样式签名也有变化。本次不改生产规范化或原始/投影/来源守卫；统一验证需用同一 Writer/Parser 源码导出含包级证明的样本，再采集 `SaveAs2` 后图校验或原生守卫的首个失败阶段。

[note-break 几何](../../packages/office-studio/src/features/document/watermark/document-watermark-note-break-projection.ts)从同一真实 note 列布局发布 availableHeight；[导出](../../packages/office-studio/src/features/document/watermark/document-watermark-export.ts)在有水印的 PageAnchorPlan 和无水印 transient officeDocumentNoteBreakProjections 两种入口复用同一字体 / Worker 布局链。[Rust 叶子投影](../../crates/office-writer/src/docx_watermark_note_break_projection.rs)保留作者 page break，以剩余容量的一半设置 break 前与段尾的两条原生行，严格核对 note owner、block/native ID、物理页顺序与几何预算。整 note inverse 合并同 owner 的 table/bookmark/decoration 补丁；内部 marker 在最终 OPC 前移除，普通 Source 的零规则 Author 不作为 documentWatermark 发布。

新前端 note-break 合同 19 / 19，受影响五文件 93 / 93；Writer 四条与 Parser 三条最终定向回归均通过且 exit 0，重叠旧合同不累加。第八组真实前端几何和第九组真实 Rust Writer 无水印导出各覆盖两类 note × 四种纸高 × 一 / 两个 break；Word COM 与 PDF 作者物理落页各组均 16 / 16，所有 COM 已释放。两组均为 diagnosticOnly；正式 15 样本仍待同一 Writer / Parser 新 SHA、生产浏览器、Word Fields.Update / Repaginate / SaveAs2、PDF 全物理页 / 作者文字与保存文件 Parser 重开。旧 PDF 12 / 15 未覆盖新增 expectedNoteTextPages。真实 Windows IME、完整主题 / 权限 / 双后端与大样本性能继续保持未验收。

多栏尾注后续按固定 Univer [endnote-layout.ts](../../../univer/packages/engine-render/src/components/docs/layout/endnote-layout.ts) 的全宽 / 单栏契约收口。[native section 叶子](../../crates/office-writer/src/docx_watermark_endnote_sections.rs) 已接 docEnd / sectEnd 与 suppressed destination、原作者段落 / 末尾表格 carrier 和完整 body inverse；共享 TS / Rust 尾注名义表格宽度同步使用 destination content width。前端两文件最新 52 / 52，新增八项核对多栏正文、全宽尾注和物理 break；此前红报告保留。标准 noEndnote 读写 / late suffix 与完整 settings inverse 的 Writer / Parser 新合同均为 7 / 7，Parser suppression / columns 4 / 4，geometry 8 / 8；Writer 第四轮已刷新最新三栏几何与原作者 suppression 的 true / false inverse，7 / 7、exit 0。第十四组旧实验未保留正文多栏，撤销分栏保真结论；第十八至二十一组失败保留。第二十二组新生产 Writer 样本 Word COM 18 / 18，PDF 17 / 18；两 / 三栏后的尾注长句均在同一 PDF 行，实际全宽通过。唯一差异是 200px / 两栏 / 双 break 页底裁切。mode14 第二十三组也仅 17 / 18，且按 MS-DOCX §2.3.5 会损失 repeatingSection / commentsExtended 等现代能力，不进入生产。第二十四组八个 mode15 结构性诊断已准备，尚未运行。原生 / 媒体 / 布局 / 来源和整 settings part 守卫保持；正式新 SHA / Office / Parser 保存重开仍未验收，详见 [当前验证报告](DOC-unified-validation-2026-12-03.md)。
