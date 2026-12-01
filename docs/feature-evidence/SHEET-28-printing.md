# Sheets 分页打印、截图与 Office 页设置

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-28 / SHEET-29 / COMMON-05：原生打印读写与共享输出接线](#sheet-28-29-common-05-native-print-2026-11-29)
- [SHEET-28 Sheets 打印、分页与截图生产链路](#sheet-28-print-2026-11-29)

<a id="sheet-28-29-common-05-native-print-2026-11-29"></a>

<a id="sheet-28-29-common-05-native-print-2026-11-29--sheet-28--sheet-29--common-05原生打印读写与共享输出接线"></a>

## SHEET-28 / SHEET-29 / COMMON-05：原生打印读写与共享输出接线

日期：2026-11-29。所有功能未验收；全部新增测试为草稿、运行 0。本批继续原 Sheets / Docs 两子任务，主任务负责共享协议、文件读写和结构依赖；不把 JSON 字段存在或系统打印窗口调用记为功能等价。

<a id="sheet-28-29-common-05-native-print-2026-11-29--来源与归属"></a>

### 来源与归属

固定 Univer v1.6.0 commit 为 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。打印公开合同已读取项目缓存的 [types](../../.research.local/univer-1.6.0/packages/sheets-print/lib/types/common/types.d.ts)、[manager](../../.research.local/univer-1.6.0/packages/sheets-print/lib/types/services/sheet-print-manager.service.d.ts) 和 [Facade](../../.research.local/univer-1.6.0/packages/sheets-print/lib/es/facade.js)。缓存只用于研究，没有安装商业 SDK。

固定 Facade 的 `updatePrintConfig/updatePrintRenderConfig` 更新同一实例 manager，属于不改变内容历史的配置；作者页面设置在本项目单独走 `sheet.command.set-print-settings`。固定 6 个 Workbook 方法、FRange.getScreenshot、9 枚举和 6 事件的清点见 [Sheets 打印记录](SHEET-28-printing.md#sheet-28-print-2026-11-29)。公开 `Infinity` 和 `startColumn/endColumn` 只在 JS 边界转换，持久 JSON 存 `null` 和 `startCol/endCol`。事件不能经 JSON 克隆把 Infinity 变回 null。

SpreadsheetML 原生映射参考 Microsoft 的 [PageSetup](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.pagesetup?view=openxml-2.9.1)、[PageSetupProperties](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.pagesetupproperties?view=openxml-3.0.1)、[HeaderFooter](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.headerfooter?view=openxml-3.0.1)、[页眉字段代码](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.evenheader?view=openxml-2.9.1) 和 [RowBreaks](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.rowbreaks?view=openxml-2.9.1)。这些支持文件结构选择，不代替本项目真实 Excel/LibreOffice 重开验收。

后续页眉图片来源对照 Microsoft [legacyDrawingHF](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.legacydrawingheaderfooter?view=openxml-2.9.1) 和 [VML ImageData](https://learn.microsoft.com/en-us/windows/win32/vml/msdn-online-vml-imagedata-element)。本项目保留完整 native VML，不把当前 Canvas 不理解的 VML 外观改成矩形或删图片。

模块依赖为 `domain DTO → feature 命令/任务 → 统一快照 → export Worker → Rust writer/common`；parser 用当前 OPC 来源恢复导入 DTO，TS 归一化生成当前文档 ID 后再重绑打印设置。没有在组件实现 Office 写出或创建第二套打印作者模型。

<a id="sheet-28-29-common-05-native-print-2026-11-29--已落原生链路"></a>

### 已落原生链路

| 层 | 文件 | 实际行为 |
| --- | --- | --- |
| 共享有限契约 | [sheet_print.rs](../../crates/office-io-common/src/sheet_print.rs) | version1、严格字段/枚举/坐标/结构/字节预算，CSS px↔inch；native XML 片段、来源指纹与唯一打印作者；未复用旧版本 WASM 兼容分支 |
| 原生写出 | [xlsx_print.rs](../../crates/office-writer/src/xlsx_print.rs)、[xlsx.rs](../../crates/office-writer/src/xlsx.rs) | 11 纸张、custom物理尺寸、方向、scale/fit、pageOrder、四边距、grid/headings/居中、起始页号、真实 oddHeader/oddFooter、手动 row/colBreaks；pageSetUpPr 与 outline/filter 的 sheetPr 合并 |
| 打印定义名 | [xlsx_defined_names.rs](../../crates/office-writer/src/xlsx_defined_names.rs) | 本地 `_xlnm.Print_Area/Print_Titles` 一个 owner；多个绝对区域、重复行/列、冻结标题默认映射；显式空区域清旧定义名；与作者普通定义名共容器，保真实 scope |
| 原生来源读取 | [sheet_print_sidecar.rs](../../crates/office-parser/src/sheet_print_sidecar.rs)、[xlsx_parts.rs](../../crates/office-parser/src/xlsx_parts.rs) | OPC 发现当前 workbook/worksheet/custom XML；按 namespace 和真实路径流式选片段，不建 sheetData 树；localSheetId 按含 chart sheet 的真实 workbook 次序，native sheetId 用于指纹所属判断 |
| native printerSettings | 同上 common/reader/writer | 真实 internal typed 关系读取 DEVMODE 原始 bytes、预算和字节指纹；再写出时创建真实 binary part/ContentType，重绑专用 r:id 防与 chart/hyperlink/table 冲突；不丢 r:id 指向的资源或生成死关系 |
| native 页眉图片 | [common resources](../../crates/office-io-common/src/sheet_print_resources.rs)、[parser resources](../../crates/office-parser/src/sheet_print_resources.rs)、同一 writer | legacyDrawingHF→VML→image 的当前可达关系；原 VML 与实际图片 bytes/MIME/extension、external URL 均保留；真实部件/ContentTypes/关系再生成，未知非image依赖或相对src没有适配时明确失败，不输出死链接 |
| 导入 ID 重绑 | [workbookPrintSettings.ts](../../packages/office-studio/src/parser/workbookPrintSettings.ts)、[workbookNormalizer.ts](../../packages/office-studio/src/parser/workbookNormalizer.ts) | author ID/native sheetId/name → 当前 `${documentId}-sheet-${index}`；重绑 settings.sheets 和 subUnitIds，拒重复/缺失 owner；隐藏表也保；公式日历 helper 不当普通打印 sheet |
| 原生未解析边界 | [sheet-print-office-source.ts](../../packages/office-studio/src/features/sheet-print/sheet-print-office-source.ts) | unknown paper、dynamic area/titles、多页 fit、rich/first/even header、partial break 等保原来源并明确标诊断；只有同字段有效配置被显式替换才解除对应诊断 |

普通全局页眉预设按固定包：workbook 左上、worksheet 右上、date/time 左下组合、page 右下。自定义六区字段复用动态语义；`&` 作为文本双写，不允许用户文字注入 Office 字段。原生头尾长度超过 255 UTF-16 单位明确拒绝，不能截断作者文字。

`sheet.metadata.printOfficeSource` 保留 `{version,native,baseline,unresolved,sheetName,officeSheetId}`。`native` 保存完整已选打印节点、打印定义名、可选 printerSettings 和 headerFooterDrawing；原生未编辑的未知属性与 first/even 头尾不被重新生成的已知字段覆盖。baseline 是当时完整有效配置；省略全局 targets 和大 watermark 媒体，避免按 sheet 再复制同份作者媒体。

作者在全局单份 `customXml/officeSheetPrint.xml`，通过 workbook 的 internal customXml 关系引用；来源记录 native sheetId 和当前全部打印片段/定义名/打印机 bytes 的组合指纹。只有全部已记录原生投影仍匹配才恢复精确作者选项；外部修改/删除时以当前 native 字段推导新设置，旧作者放入 `metadata.printOfficeSource.retainedAuthors`，不复活陈旧区域或页边距。新增普通 sheet 单独推导 native 默认，旧作者不会串到已删除 owner。指纹是陈旧检测，不是安全签名。

<a id="sheet-28-29-common-05-native-print-2026-11-29--结构历史和显式清除"></a>

### 结构、历史和显式清除

[sheet-print-resources.ts](../../packages/office-studio/src/features/sheet-print/sheet-print-resources.ts) 已接入共享 worksheet remove/copy、axis structure resources 和 worksheet references：

- 删除 worksheet 同候选清 settings.sheets 和所有该表 target；副本带本地页面/区域/标题/分页，目标选择成员保持原本显式集合。
- 行列插入/删除/移动/复制使用现有稀疏轴 reference/resource 算法移动打印区域、重复标题、分页坐标和 explicit target；打印区域被全部删掉保留 `[]`，planner 明确报空，不能回退整表。
- 原生未知打印公式用同一公式 lexer/ref mapper 改写，不用字符串替换猜引用。自动结构变更另维护 diagnosticBaseline，不把自动坐标变化冒充用户已替换原生未解析语义。
- 显式作者 reset 在同一已有历史候选里同时移除 printSettings、native 来源和保留 Print_Area/Print_Titles；普通 metadata/定义名保留。公共 view 省略保留，显式 null 走同一 reset。

所有新作者设置继续用原内容历史；实例打印配置不进入 dirty、作者历史或文件快照。单独的打印/导出能力见 [COMMON-06](COMMON-06-07-collaboration.md#common-06-sheet-28-output-permissions-2026-11-29)。

<a id="sheet-28-29-common-05-native-print-2026-11-29--docs-共享打印和作者水印接线"></a>

### Docs 共享打印和作者水印接线

主任务已把 `doc.command.print` 从 generic 内容命令注册排除，使用 [专用注册](../../packages/office-studio/src/api/document-print-commands.ts) 和 [editor bridge](../../packages/office-studio/src/api/document-print-editors.ts)。Before/After 检查纯 DTO、参数签名、model owner、revision、history/input generation、用户、active 文档/模式与绑定 editor identity；关闭同 ID 重开或 Before listener 替换宿主不能把旧请求投到新 owner。

`FDocument.bindPrintEditor/print` 接真实宿主；partial 设置保留省略的 currentPage，不能提前填 1 覆盖当前物理页。`getOutputPermissions/outputPermissionGeneration/assertCanPrint/assertCanExport` 复用已有 document `permissionRules` 的 print/export action，未另建冲突 ACL；打印不要求 edit。原生文件 export 校验全部 body/story/note/watermark 的 view，打印具体页范围由统一 page-target 适配再查。根工作台捕获、异步 current 与下载也接该权限。

Docs 原生作者水印 reader 已在唯一 Duke parse 前恢复：先核验原 OPC/drawing/media，再把已证明派生图从 detached ZIP 移除，唯一 parse_docx 与所有后续 story reader 同用该 owned 输入。原输入 bytes/文件名/包大小不变；payload.documentWatermark 为真实恢复 DTO。它产生临时 ZIP 的必要复制和峰值，不能称零拷贝。详细作者/打印/物理页投影由 Docs 子任务的后续专项记录说明。

`exportService` 的同一 generation/AbortController/deadline/current/预算/user 先准备代码字体，再准备作者水印，丢弃传入的旧 transient tiles。实例层仍是独立 UI/print 层，本批没有把它写回 Docs 作者快照或宣称 native DOCX 自动包含该全局实例层。

<a id="sheet-28-29-common-05-native-print-2026-11-29--草稿静态检查与剩余缺口"></a>

### 草稿、静态检查与剩余缺口

本批主任务草稿分开统计：

| 草稿 | 声明 | 运行 |
| --- | ---: | ---: |
| [common print](../../crates/office-io-common/src/sheet_print_tests.rs) | 10 | 0 |
| [真实 ZIP writer/parser](../../crates/office-parser/src/sheet_print_roundtrip_tests.rs) | 19 | 0 |
| [import ID/source](../../packages/office-studio/tests/sheet-print-import.contract.test.js) | 7 | 0 |
| [结构与 reset](../../packages/office-studio/tests/sheet-print-resources.contract.test.js) | 7 | 0 |
| [Docs shared print](../../packages/office-studio/tests/document-print-shared.contract.test.js) | 9 | 0 |
| 本篇新增合计 | 52 | 0 |

此前 root 的 Sheets shared print 7 条和 output-permission 9 条另计；Sheets/Docs 子任务的生产、浏览器与 native 草稿也独立计数。测试数量不等于产品功能数量。

中途只读快照 468 在途文件、309 脚本、23 模板、19 样式、3475 本地引用、1767 文档链接，errors=[]/transforms=0；94 Rust 仅 rustfmt 语法读取及 diff 检查通过。该快照早于 printerSettings 和后续物理水印在途改动，不能冒称最终检查。没有执行测试、类型、前端构建、Cargo/WASM、OXC、dev、浏览器、Office、性能，也不外推旧四 WASM 零警告结论。

尚未完成或未验收：

1. Native Excel 的 print-only watermark、page-end 对齐、精确 locale 日期时间样式及跨 sheet 的 global/sheet 页号差异，不能用普通常显 drawing 替代打印投影；作者 sidecar 保留不等于 native 外观支持。
2. 原生 rich/page-variant header、dynamic Print_Area/Titles、多页 fit、partial break、comments/errors/blackAndWhite/draft/printer-defaults 的完整浏览器语义仍有缺口；现保 source 并阻止误打印，后续继续实现。
3. 原生页眉图片 `&G` / legacyDrawingHF VML 和 drawingHF DrawingML 与标准 image 关系已接真实来源读写。共享 XML 字段为 `drawingXml`，两种 owner 分别在 `headerFooterDrawing` / `headerFooterDrawingml`，保留 drawingHF 的 lho/lhf 等 slot 属性；DrawingML 输出独立 header owner，避免与普通网格 drawing 混淆。Canvas 对这些来源的解释与完整 header variant 外观仍未齐，保 source 并明确阻止误打印。`&G` 缺失实际 owner、非 image 私有依赖和无关系的相对 src 尚需完整适配，不能只存标记声称支持。
4. Office printer binary 原样保留不代表浏览器可以执行设备私有 DEVMODE。Strict 转换、OPC relocation、外部重编码/重分页、worksheet 删除/复制/轴结构、作者撤销/重做/重开、真实打印/PDF/IME/主题及两渲染后端都待统一验收。
5. 原生流式选片段/预算不等于实测性能。尚无设备/浏览器/数据规模、耗时/帧/长任务、Worker/WASM transfer 或真实峰值内存的前后基准。

完整 65 组继续未验收；上述开发边界不改变完整交付范围。

随后只读快照 474 在途文件、311 脚本、23 模板、19 样式、3497 引用、1791 链接 errors=[]，97 Rust 仅语法读取和 diff 通过；该快照包含 VML 生产及新增 ZIP 草稿，但仍早于后续文档与子任务改动，运行验收仍为 0。

---

<a id="sheet-28-print-2026-11-29"></a>

<a id="sheet-28-print-2026-11-29--sheet-28-sheets-打印分页与截图生产链路"></a>

## SHEET-28 Sheets 打印、分页与截图生产链路

日期：2026-11-29。状态：已实现本批链路，**全部未验收**。本文件不将静态检查、未运行草稿、系统打印对话框调用或页面 PNG 当成浏览器/Office/PDF/性能验收。主任务的原生 XLSX 读写和结构依赖使用同一 `WorkbookModel.printSettings`，其实现及草稿由主任务独立记录。

<a id="sheet-28-print-2026-11-29--固定来源与入口清点"></a>

### 固定来源与入口清点

OSS 固定仓库：`E:/rust_test/univer`，v1.6.0 commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。Pro 研究读取项目缓存的 `@univerjs-pro/sheets-print@1.6.0`，未安装或依赖商业 SDK。

| 分类 | 数量 | 固定声明、位置与可观察合同 | 来源 |
| --- | ---: | --- | --- |
| Sheets 常驻 Ribbon 根 | 1 | `sheet.menu.print`；START / OTHERS；order `.01`；grid row1 col3、rowSpan2、columnSpan2、showLabel；classic 同一根入口 | [固定 ES](../../.research.local/univer-1.6.0/packages/sheets-print/lib/es/index.js)、[纯静态整理](../../.research.local/univer-1.6.0/sheets-print.pretty.js) 中 `Nn` / `Rn` / `Cn` |
| Ribbon 子项 | 2 | `sheet.operation.print-open`（order0，“打印”）；`sheet.operation.open-print-grid-sidebar`（order1，“分页”） | 同上 `J` / `jn` |
| 主区域右键扩展根 | 1 | `sheet.operation.screenshot`，MAIN_AREA / OTHERS，order2.1；按 view/copy/range view 判断 | 同上 `Dn` / `Ln` / `Rn` |
| 新增快捷键 | 1 | Ctrl/Cmd+P，sheet editor focused；打开打印配置 | 同上 `pr` |
| overflow 专属根 / 上下文 Ribbon 根 | 0 / 0 | 此包固定 schema 未声明这两类根；不据此推导其他 Pro 包没有入口 | 同上 |
| 布局 / 渲染公开配置 | 12 / 7 字段 | 四范围、纸张/方向/缩放、冻结重复、边距、数量限制；网格/对齐、六区页眉页脚和可选打印水印 | [固定 types](../../.research.local/univer-1.6.0/packages/sheets-print/lib/types/common/types.d.ts) |
| 公开 Facade / FRange 方法 | 6 / 1 | updatePrintConfig、updatePrintRenderConfig、print、openPrintDialog、closePrintDialog、saveScreenshotToClipboard；getScreenshot | [固定 Facade](../../.research.local/univer-1.6.0/packages/sheets-print/lib/es/facade.js)、[Workbook types](../../.research.local/univer-1.6.0/packages/sheets-print/lib/types/facade/f-workbook.d.ts)、[Range types](../../.research.local/univer-1.6.0/packages/sheets-print/lib/types/facade/f-range.d.ts) |
| 枚举 / 事件 | 9 / 6 | PrintArea/Align/PaperSize/PaperMargin/Scale/Direction/Freeze/HeaderFooter/HeaderFooterSymbol；Before/Open、Before/Confirmed、Before/Canceled | 同上 Facade |
| 页眉页脚预设 / symbols | 5 / 15 | 标题、表名、日期、时间、页码；六区文本字段动态替换 | [固定 locale](../../.research.local/univer-1.6.0/packages/sheets-print/lib/es/locale/zh-CN.js)、types、静态整理 `X` / `_renderHeaderFooter` |

本地已有清除内容和范围主题位于 home/tools grid3、4，与固定打印 grid3跨2列相交。本批保留两入口并移到5、6，打印采用固定位置；classic 使用原顺序与 `.01`。此处记录的是声明分类计数，不能作为完整功能完成证明。打印 Dialog 的分页导航、设置字段和命令并不额外算成 Ribbon 根。

打印批冻结点：对本地 `tabs/groups/items` 做只读AST结构展开，非公式常规根65，函数目录215项/8类别+常用投影共9根，合计Sheets常规根74（上批73+打印1）；本批Ribbon子项增量2、主区域右键扩展增量1、上下文Ribbon根增量0、overflow专属增量0。Docs数量由Docs主线另行冻结，不从本批推导。AST计数没有调用createSheetRibbon或执行产品模块。

固定 manager `fn` 只有一份实例 `_layoutConfig/_renderConfig`，不按 unit 分表。固定 Facade 的两个 `updatePrint*` 直接更新 manager，不进入内容命令/历史。因此本地用 api 实例共享临时 override，并在打印目标工作簿的独立作者设置上叠加；显式“保存页面设置”才走作者命令。公开 `Infinity` 只在 JS DTO 入出边界出现，持久模型存 `null`。

固定截图 `getRangeImage` 同步 Canvas 真绘、1.5倍输出并保留1输出像素边缘、默认不含行列标题；截图命令复制首个选区到 PNG ClipboardItem。系统 print 是异步资源准备后调用浏览器打印窗口，不证明用户实际打印或保存。

<a id="sheet-28-print-2026-11-29--本批已落实现"></a>

### 本批已落实现

| 层 | 实际文件 | 行为与边界 |
| --- | --- | --- |
| 单一作者模型 | [sheet-print.ts](../../packages/office-studio/src/domain/sheet-print.ts)、[normalizer](../../packages/office-studio/src/features/sheet-print/sheet-print-model.ts) | 版本化严格 JSON、UTF-16、getter/symbol/循环/预算校验；工作簿+逐表页面/区域/重复标题/手动分页/起始页码；不持久 Canvas、任务、权限或实例配置 |
| 命令与实例服务 | [commands](../../packages/office-studio/src/features/sheet-print/sheet-print-commands.ts)、[registration](../../packages/office-studio/src/api/sheet-print-commands.ts)、[editor owners](../../packages/office-studio/src/api/sheet-print-editors.ts) | set 单次历史、no-op；clear 原生来源；runtime layout/render/preview operations；多工作簿实例配置共享、独立作者/历史；宿主替换先移除旧owner再dispose，clear完整释放并聚合错误 |
| 布局计算 | [planner](../../packages/office-studio/src/features/sheet-print/sheet-print-layout.ts) | 四范围与独立选区、显式多个打印区域；SparseAxisIndex 全 Office 网格；纸张/边距/fit/custom、手动分页、重复行列、页序、隐藏处理；超大单行列按offset切片不截掉后半；repeat标题计入maxRows/Columns；空printAreas显式拒绝 |
| 内容准备 | [preparation](../../packages/office-studio/src/features/sheet-print/sheet-print-preparation.ts) | 实际字体/富文本字体、合并格图片、浮动图片、图表共享统计Worker/WASM、切片器成员Worker、迷你图来源和水印tile；只准备实际相交对象；任务取消/过期/失败释放所有自有资源；原生未知语义调用主任务helper阻止误输出 |
| 页面场景 | [scene](../../packages/office-studio/src/features/sheet-print/sheet-print-scene.ts)、[checkbox](../../packages/office-studio/src/features/sheet-print/sheet-print-checkbox.ts)、[headers](../../packages/office-studio/src/features/sheet-print/sheet-print-header-footer.ts) | 同一单元格/数字格式/CF/富文本/图片/迷你图/绘图次序场景按fragment裁剪投影；复选框输出为真实静态勾选几何；可选行列标题、六区页眉页脚和顶层透明水印；剔除编辑选区/填充柄 |
| 形状输出 | [shape raster](../../packages/office-studio/src/features/sheet-print/sheet-print-shapes.ts) | SVG Path2D及已列出的常见预设真实轮廓，保留affine/text；未映射预设/自定义调整点明确错误，无矩形占位；完整SHEET形状工作台仍是后续目标 |
| 浏览器输出 | [output](../../packages/office-studio/src/features/sheet-print/sheet-print-output.ts) | 共享createRenderSurface优先WebGPU、Canvas2D回退，同页scene→PNG Blob→独立iframe；page CSS尺寸/零边距、named pages；全部准备后再次检查版本/权限才print；afterprint/取消/卸载/错误释放URL/frame/bitmap，迟到surface同样释放；可由系统打印保存PDF |
| 预览/设置 | [controller](../../packages/office-studio/src/components/spreadsheet/use-sheet-print.ts)、[Dialog](../../packages/office-studio/src/components/spreadsheet/SheetPrintDialog.vue)、[Settings](../../packages/office-studio/src/components/spreadsheet/SheetPrintSettings.vue)、[Preview](../../packages/office-studio/src/components/spreadsheet/SheetPrintPagePreview.vue)、[Grid panel](../../packages/office-studio/src/components/spreadsheet/SheetPrintGridPanel.vue) | antdv-next Modal/Drawer/Tabs/Form/输入/选择/反馈/分页；真实页面Canvas优先WebGPU并回退Canvas2D；全部配置可操作；异步旧任务取消，准备/进度/错误可观察；关闭按原宿主恢复焦点 |
| 工作台接线 | [ExcelWorkbench](../../packages/office-studio/src/components/ExcelWorkbench.vue)、[Ribbon](../../packages/office-studio/src/components/spreadsheet/sheet-ribbon.ts)、[grid drawing](../../packages/office-studio/src/features/sheet-print/sheet-print-grid.ts) | 同命令供Ribbon、快捷键、Facade、侧栏；打印Modal期间阻止编辑/剪贴板/绘图并避免他处抢焦点；分页辅助线通过同一冻结pane绘制 |
| 截图 | [screenshot](../../packages/office-studio/src/features/sheet-print/sheet-print-screenshot.ts)、[Canvas host](../../packages/office-studio/src/components/spreadsheet/SpreadsheetCanvas.vue)、[context menu](../../packages/office-studio/src/components/spreadsheet/sheet-context-menu.ts) | FRange真绘同步PNG，复选框/图片/图表/切片器/形状/水印同场景；可选行列标题；128MiB/尺寸/250k格预算；未挂载返回false，必要媒体未就绪有具体错误；ClipboardItem消费实际PNG字节并复查owner |

固定 zh-CN 自定义字段已核实：DateA YYYY-MM-DD、B MM-DD、C 本地短日期、D MM月DD日、E YYYY/MM/DD；TimeA HH:mm:ss、B HH:mm、C本地秒时间、D本地分钟时间。同job共用captured Date。五个普通预设按固定位置：workbook左上、worksheet右上、date/time左下、page右下。非中文locale使用Intl，不宣称逐个固定locale完全等价。

<a id="sheet-28-print-2026-11-29--权限持久化与异步边界"></a>

### 权限、持久化与异步边界

- 打印由主任务独立 `WorkbookOutputPermissions.print` 管理，不能用编辑权限替代；只读可print用户可以调临时设置。作者保存另外要求全部sheet view/edit。截图走view/copy/range权限和宿主的复制能力 evaluator，不能借打印权限绕过复制。
- 最终打印targets包含正文、重复标题与交叉corner；相交合并范围、整幅绘图、chart/sparkline/checkbox/slicer来源分别检查。取消/关闭无需仍有打印权限。
- 每个job捕获studio/unit/sheet/source身份、revision、内容history generation、user/profile/locale、output permission generation、instance watermark generation、runtime generation。导航/权限/来源改变即拒旧结果并释放。
- Print `void` Facade的host立即返回布尔并启动内部caught Promise；异步失败进入可观察error并settled false，不以未处理Promise隐藏失败。Confirmed表示浏览器打印窗口被调用，不是打印完成。
- 全局水印只应用于脱离作者的打印候选，不改作者历史；打印专用水印可显式null禁用，不能当作常显drawing写入sheet。
- 作者设置经同一模型、命令、view、公开snapshot和主任务native IO保存/重开；本批未运行重开或Office样本。动态Print_Area/Title、未知纸张/富页眉等原生未解析项保留source，只有相关有效设置明确改变才由shared helper解除诊断。

<a id="sheet-28-print-2026-11-29--计算传输与资源口径"></a>

### 计算、传输与资源口径

页计划为主线程TypeScript稀疏轴查询+每32页/每目标宏任务让出；**未接打印专用Rust/WASM分页kernel**。图表和切片器统计复用已有Worker/Rust/WASM，未建立第二套统计权威引擎。大型打印的源view转换、逐页scene与主线程布局仍待同数据集测量后迁移，不能声称已满足大文件标准。

默认任务10k页（可配置最大100k），配置32MiB，字体组合512，单页250k可见格；准备预算默认256MiB，截图128MiB。估算media/shape/watermark backing、chart cache与commands，并在output中加入resident资源、页Canvas/viewport、已解码页面及累计PNG编码尺寸。输出水印使用task-owned稳定Canvas+sourceVersion，逐页重用上传身份；这些是拒绝阈值与保守估算，不是浏览器真实峰值或性能达标证明。

PNG编码、base64/Clipboard字节重建和iframe图像解码包含复制；页面buffer未声称零拷贝；从未transfer WASM linear-memory。此批无新增依赖。

<a id="sheet-28-print-2026-11-29--检查与草稿"></a>

### 检查与草稿

静态检查与最终计数在冻结后填写。当前已完成一次29份脚本语法、6份Vue模板与6份样式编译、472处本地引用检查，零错误；后续新增草稿尚需最终重计。

本方未运行草稿：model12、layout13、editors8、commands5、controller8、scene6、raster7、output6、preparation7，共72条；browser6条。主任务的shared/import/resources/native草稿另计，不混入本方数量。

覆盖真实规则的草稿文件：`packages/office-studio/tests/sheet-print-{model,layout,editors,commands,controller,scene,raster,output,preparation}.contract.test.mjs`；[browser suite](../../tests/browser/sheet-print.spec.ts)、[browser config](../../tests/browser/sheet-print.playwright.config.ts)、[真实Ant/Canvas fixture](../../packages/office-studio/tests/fixtures/sheet-print.html)。均未执行，mock几何/生命周期不证明像素、IME、WebGPU、系统打印或Office正确。

没有执行测试、类型检查、前端构建、Rust/WASM检查/生成、dev、浏览器、Office往返或性能基准，符合本阶段“先实现、统一验证后置”的安排。

<a id="sheet-28-print-2026-11-29--尚未完成与统一验收项"></a>

### 尚未完成与统一验收项

1. 原生独立PDF/矢量输出未实现；当前系统“保存为PDF”是实际浏览器打印路径。混合纸张named-page、系统页眉页脚和浏览器分页需实测；应用不假称能控制所有系统打印偏好。
2. 完整形状预设、adjustments、复杂fill/stroke/text和Office自定义形状语义未齐；相交未支持形状可观察拒绝，作者数据保留。图表特殊图片材质、复杂外部字体等仍依赖各共享引擎能力，不能据按钮声称完整保真。
3. 其他locale的日期时间逐格式、部分原生rich header/page variants/comments/errors/black-and-white/draft、多页fit等仍由未解析诊断标记；不静默丢原样信息。
4. 同步截图仅已挂载sheet、已准备必需资源；超预算/未准备可返回false并具体反馈，异步大范围截图仍需独立计划。截图clip/受保护溢出、跨表公式/迷你图依赖、rich validation tag、复杂绘图/样式需浏览器样本继续核对。
5. 预览WebGPU/Canvas2D输出一致性、主题/焦点/IME、Cancel、宿主替换、权限变化、作者undo/redo与重开、真实Office/XLSX/PDF外部样本均未验收。系统打印是外部效果，统一阶段用fixture拦截最终调用并另做人工实际打印/PDF保存。
6. 未做设备/浏览器/渲染后端/普通与大样本的前后基准，未测首屏、分页耗时、帧时间、主线程长任务、Worker/WASM传输、JS/GPU/WASM真实内存；无优化/达标结论。

以上缺口继续属于完整目标，不能以此缩为展示版或永久禁用能力。
