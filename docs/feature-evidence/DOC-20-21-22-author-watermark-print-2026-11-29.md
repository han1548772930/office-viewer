# DOC-20 / DOC-21 / DOC-22 作者水印、原生投影与分页打印

日期：2026-11-29。第十二批，状态：**开发中、未验收**。本批把作者水印接到持久模型、统一命令、权限、内容历史、Ant 编辑器、分页 Canvas、DOCX 与同源打印；没有把生成过绘图、写过 sidecar 或未运行的测试草稿记成验收。测试、类型检查、前端 / Rust / WASM 构建、dev、浏览器、Office 真实重开及性能仍全部后置。

## 来源与入口归属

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

## 模型、命令与页面闭环

- [document-watermark.ts](../../packages/office-studio/src/domain/document-watermark.ts)：`version:1 / rules[]`；每规则持有 ID、document / section / pages 范围、behindText / inFrontOfText、共享文字 / 图片 / 当前用户配置。pages 为从 1 开始的**物理页**，不跟随逻辑 PAGE 重置。顺序是叠放顺序。
- [document-watermark-model.ts](../../packages/office-studio/src/features/document/watermark/document-watermark-model.ts)：JSON descriptor 先验拒绝 getter、symbol、洞数组、undefined、非有限数及循环；先验后克隆，256 规则、64 层、16 MiB 聚合来源、40000 物理页上限。ID 为非空、至多512 UTF-16、无控制字符。
- [document-watermark.ts](../../packages/office-studio/src/features/document/watermark/document-watermark.ts)、[document-watermark-permissions.ts](../../packages/office-studio/src/features/document/watermark/document-watermark-permissions.ts)：文档 / 节 / 水印实体 / 对应页眉实体共同参与权限；重排同内容对象也检查对象权限。删除分节符把规则迁到最近的前一存活节，保留 ID 和顺序，在整候选上检查两端权限。归一化拒绝悬空节。
- [document-watermark-commands.ts](../../packages/office-studio/src/api/document-watermark-commands.ts)、[document-editor-commands.ts](../../packages/office-studio/src/api/document-editor-commands.ts)：flat Facade 与 wrapped editor 共用全局事务，不借受保护文字光标代替作者对象权限，不造正文。取消、源变化、revision / history / input / user 变化拒绝旧候选。主线已接 `FDocument.getWatermark / setWatermark / bindWatermarkEditor / openWatermarkEditor` 与公共 `officeStudio.watermark`。
- [DocumentWatermarkDialog.vue](../../packages/office-studio/src/components/document/DocumentWatermarkDialog.vue)、[use-document-watermark-editor.ts](../../packages/office-studio/src/components/document/use-document-watermark-editor.ts)：Ant Form、Select、InputNumber、Button、Modal；增删、排序、范围、层级，子 Modal 复用完整 [SheetWatermarkDialog.vue](../../packages/office-studio/src/components/spreadsheet/SheetWatermarkDialog.vue) 的类型 / 样式 / 上传 / 预览。外层应用才提交一次内容历史；取消、IME、失活、换文档、权限撤销、异步解码都带 owner。共享 Modal 新增 title / readOnly，保留原媒体、用户及 no-op profile 契约。
- [DocumentWorkbench.vue](../../packages/office-studio/src/components/DocumentWorkbench.vue)、[document-commands.ts](../../packages/office-studio/src/features/document/commands/document-commands.ts)：全局提交后复核 history、revision 和输入位置，保护事件回调重入；作者 no-op 不增加历史、不清 typing marks，standalone 走同业务命令。
- [document-watermark-page-cache.ts](../../packages/office-studio/src/features/document/watermark/document-watermark-page-cache.ts)、[use-document-author-watermark.ts](../../packages/office-studio/src/components/document/use-document-author-watermark.ts)、[document-author-watermark-scene.ts](../../packages/office-studio/src/features/document/rendering/document-author-watermark-scene.ts)：只准备可见纸张，以规则和纸张尺寸区分可变 Canvas 来源；behind 位于纸张后 / 正文前，front 位于正文后 / caret前。inspection host不替代正文物理页。实例 null不删除作者配置，实例图层仍是独立视口层。

## DOCX / 解析协议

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

## 真实分页打印

- [document-print-task.ts](../../packages/office-studio/src/features/document/printing/document-print-task.ts)：纯设置 `all / pages / current`、物理页、逆序、份数、彩色 / 灰度、1–4倍页面质量；有取消、deadline、陈旧判断和宏任务让出。
- [document-print-preparation.ts](../../packages/office-studio/src/features/document/printing/document-print-preparation.ts)、[document-print-permissions.ts](../../packages/office-studio/src/features/document/printing/document-print-permissions.ts)：完整字体准备后用编辑同源layout，选择真实物理页；检查独立print权限以及实际正文、表格、图片、继承story、note与作者对象view权限。按所选页准备真实图片、作者tile和实例tile，拒绝缺媒体后拿占位图充输出。
- [document-print-scene.ts](../../packages/office-studio/src/features/document/printing/document-print-scene.ts)、[document-print-output.ts](../../packages/office-studio/src/features/document/printing/document-print-output.ts)：复用 [document-scene.ts](../../packages/office-studio/src/features/document/rendering/document-scene.ts) 与 WebGPU优先 / Canvas2D回退。打印模式去选区、caret、目录编辑高亮和纸张阴影。两个版本化水印layer在页间复用，页面结果编码后放入隔离frame，按节纸张大小命名 `@page`；只到浏览器print被调用，不宣称实体打印或PDF成功。
- [DocumentPrintDialog.vue](../../packages/office-studio/src/components/document/DocumentPrintDialog.vue)、[use-document-print-editor.ts](../../packages/office-studio/src/components/document/use-document-print-editor.ts)、[document-print-commands.ts](../../packages/office-studio/src/api/document-print-commands.ts)、[document-print-editors.ts](../../packages/office-studio/src/api/document-print-editors.ts)：Ant设置、真实进度、取消、IME和关闭后回焦。Facade / Ribbon / API复用一个命令和owner。generation、用户、权限、源模型、文档及输入切换取消旧任务；主线已接专门注册、Before / After、owner身份、dispose与`assertCanPrint`。
- [document-print.ts](../../packages/office-studio/src/features/document/services/document-print.ts) 已替换原先单section的HTML打印；不再从 `documentHtml()`制造一张无限高页面。

打印已知缓存预算计入tile、已知解码图片、页面表面和编码结果；浏览器 / 字体 / GPU内部驻留、峰值与大样本长任务尚无测量，**不得声称内存达标或已优化**。当前layout仍沿用既有主线程计算；大型文档的Worker / Rust布局路径仍是后续实现与基准缺口。

## 草稿与只读检查

以下均为**未运行草稿**，不计验收通过。AST计数按 `test`与`test.each`外层声明；Rust函数内case循环不扩成额外测试。

| 文件 | 声明 / 展开 | 覆盖意图 |
| --- | --- | --- |
| [document-author-watermark.contract.test.mjs](../../packages/office-studio/tests/document-author-watermark.contract.test.mjs) | 17 / 29 | 严格JSON、预算、范围、权限、顺序、节迁移、图层、Facade / single history / snapshot、Before取消 / 输入陈旧、OPC索引。 |
| [document-print-layout.contract.test.mjs](../../packages/office-studio/tests/document-print-layout.contract.test.mjs) | 10 / 17 | 设置、物理页 / 逻辑页重置、纸张、实际来源view、print / export独立、同场景、段落锚与续页gap、取消、story链接。 |
| [document-author-watermark.browser.test.mjs](../../packages/office-studio/tests/document-author-watermark.browser.test.mjs) | 7 / 9 | Ant完整编辑、真实图片上传、物理scope / 层级、单历史、公有重开、IME / readonly / owner / KeepAlive、真实2D / GPU打印场景、隔离print输出与实际writer / parser Worker/WASM。无真实adapter时GPU场景单列skip。 |
| [document_watermark_tests.rs](../../crates/office-parser/src/document_watermark_tests.rs) | 8 / 8 | 真实ZIP / 原生图、当前图 / 媒体 / 删除优先、relocate、正文页图、UTF16 / 未知owner拒绝、空白页gap、正文 / 几何陈旧、继承rich header字段事件不被二次消费。 |
| [document-watermark.html](../../packages/office-studio/tests/fixtures/document-watermark.html) | 夹具，0声明 | 复用真实Workbench、记录真实作者缓存与render surface、只在测试夹具拦浏览器print以检查页结果；支持实际Office Worker重开。原第十一批声明数不回写。 |

本批Docs自有 **42 / 63**，累计前十一批184 / 224后为 **226 / 287**，执行0。主线独立 [document-print-shared.contract.test.mjs](../../packages/office-studio/tests/document-print-shared.contract.test.mjs) 当前9 / 9不重复算入此42 / 63；主线其他共享草稿也分别登记。

主线已对本批途中文件做只读TS / SFC / template / CSS AST、相对引用、文档链接、Rust语法和diff检查；之后新增的native freshness、继承header快照与本证据仍交主线做最后统一只读检查。Docs已单独对4个watermark Rust模块及`docx.rs / opc.rs`执行 `rustfmt --edition 2024 --emit stdout --config skip_children=true`语法读取，对4份mjs草稿做TS AST计数：未调用测试入口、类型检查、构建、Cargo、WASM、dev或浏览器。

## 未完成与未验收

1. 物理pages原生投影：奇偶空白页、只含跨页续段的页、当前无新原生段落锚的部分结构仍缺真实投影；不通过新增文字、改分节、逻辑PAGE IF或仅sidecar替代。Word / LibreOffice重分页与本地layout也尚无一致性验收。
2. continuous共享纸张中，section规则目前匹配该页任一section片段；可能叠多节规则，与Word header最后节可观察语义仍需样本核实。
3. 普通原生水印的独立作者识别、VML传统水印、第三方软件改写DrawingML后恢复可编辑配置、浮动图的完整反推仍未完成；当前未经证明的图按既有drawing / source保真链保留，绝不盲删或拿旧sidecar覆盖。
4. 不同section header物化、图片平铺 / 像素DPI / 层级、字段 / 控件 / note、复杂表格、主题 / 只读 / IME / 焦点、两个后端以及真实Office往返全未运行。
5. 打印仅通过浏览器系统对话框及另存PDF；独立PDF编码器、系统打印机状态、大样本内存 / 长任务与全部高级绘图可打印闭环还需继续实现 / 验收。

以上缺口保持在完整目标内；第十二批不替代剩余Docs或全部65组的实现目标。
