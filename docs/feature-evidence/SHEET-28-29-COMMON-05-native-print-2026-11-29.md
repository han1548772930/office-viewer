# SHEET-28 / SHEET-29 / COMMON-05：原生打印读写与共享输出接线

日期：2026-11-29。所有功能未验收；全部新增测试为草稿、运行 0。本批继续原 Sheets / Docs 两子任务，主任务负责共享协议、文件读写和结构依赖；不把 JSON 字段存在或系统打印窗口调用记为功能等价。

## 来源与归属

固定 Univer v1.6.0 commit 为 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。打印公开合同已读取项目缓存的 [types](../../.research.local/univer-1.6.0/packages/sheets-print/lib/types/common/types.d.ts)、[manager](../../.research.local/univer-1.6.0/packages/sheets-print/lib/types/services/sheet-print-manager.service.d.ts) 和 [Facade](../../.research.local/univer-1.6.0/packages/sheets-print/lib/es/facade.js)。缓存只用于研究，没有安装商业 SDK。

固定 Facade 的 `updatePrintConfig/updatePrintRenderConfig` 更新同一实例 manager，属于不改变内容历史的配置；作者页面设置在本项目单独走 `sheet.command.set-print-settings`。固定 6 个 Workbook 方法、FRange.getScreenshot、9 枚举和 6 事件的清点见 [Sheets 打印记录](SHEET-28-print-2026-11-29.md)。公开 `Infinity` 和 `startColumn/endColumn` 只在 JS 边界转换，持久 JSON 存 `null` 和 `startCol/endCol`。事件不能经 JSON 克隆把 Infinity 变回 null。

SpreadsheetML 原生映射参考 Microsoft 的 [PageSetup](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.pagesetup?view=openxml-2.9.1)、[PageSetupProperties](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.pagesetupproperties?view=openxml-3.0.1)、[HeaderFooter](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.headerfooter?view=openxml-3.0.1)、[页眉字段代码](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.evenheader?view=openxml-2.9.1) 和 [RowBreaks](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.rowbreaks?view=openxml-2.9.1)。这些支持文件结构选择，不代替本项目真实 Excel/LibreOffice 重开验收。

后续页眉图片来源对照 Microsoft [legacyDrawingHF](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.legacydrawingheaderfooter?view=openxml-2.9.1) 和 [VML ImageData](https://learn.microsoft.com/en-us/windows/win32/vml/msdn-online-vml-imagedata-element)。本项目保留完整 native VML，不把当前 Canvas 不理解的 VML 外观改成矩形或删图片。

模块依赖为 `domain DTO → feature 命令/任务 → 统一快照 → export Worker → Rust writer/common`；parser 用当前 OPC 来源恢复导入 DTO，TS 归一化生成当前文档 ID 后再重绑打印设置。没有在组件实现 Office 写出或创建第二套打印作者模型。

## 已落原生链路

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

## 结构、历史和显式清除

[sheet-print-resources.ts](../../packages/office-studio/src/features/sheet-print/sheet-print-resources.ts) 已接入共享 worksheet remove/copy、axis structure resources 和 worksheet references：

- 删除 worksheet 同候选清 settings.sheets 和所有该表 target；副本带本地页面/区域/标题/分页，目标选择成员保持原本显式集合。
- 行列插入/删除/移动/复制使用现有稀疏轴 reference/resource 算法移动打印区域、重复标题、分页坐标和 explicit target；打印区域被全部删掉保留 `[]`，planner 明确报空，不能回退整表。
- 原生未知打印公式用同一公式 lexer/ref mapper 改写，不用字符串替换猜引用。自动结构变更另维护 diagnosticBaseline，不把自动坐标变化冒充用户已替换原生未解析语义。
- 显式作者 reset 在同一已有历史候选里同时移除 printSettings、native 来源和保留 Print_Area/Print_Titles；普通 metadata/定义名保留。公共 view 省略保留，显式 null 走同一 reset。

所有新作者设置继续用原内容历史；实例打印配置不进入 dirty、作者历史或文件快照。单独的打印/导出能力见 [COMMON-06](COMMON-06-SHEET-28-output-permissions-2026-11-29.md)。

## Docs 共享打印和作者水印接线

主任务已把 `doc.command.print` 从 generic 内容命令注册排除，使用 [专用注册](../../packages/office-studio/src/api/document-print-commands.ts) 和 [editor bridge](../../packages/office-studio/src/api/document-print-editors.ts)。Before/After 检查纯 DTO、参数签名、model owner、revision、history/input generation、用户、active 文档/模式与绑定 editor identity；关闭同 ID 重开或 Before listener 替换宿主不能把旧请求投到新 owner。

`FDocument.bindPrintEditor/print` 接真实宿主；partial 设置保留省略的 currentPage，不能提前填 1 覆盖当前物理页。`getOutputPermissions/outputPermissionGeneration/assertCanPrint/assertCanExport` 复用已有 document `permissionRules` 的 print/export action，未另建冲突 ACL；打印不要求 edit。原生文件 export 校验全部 body/story/note/watermark 的 view，打印具体页范围由统一 page-target 适配再查。根工作台捕获、异步 current 与下载也接该权限。

Docs 原生作者水印 reader 已在唯一 Duke parse 前恢复：先核验原 OPC/drawing/media，再把已证明派生图从 detached ZIP 移除，唯一 parse_docx 与所有后续 story reader 同用该 owned 输入。原输入 bytes/文件名/包大小不变；payload.documentWatermark 为真实恢复 DTO。它产生临时 ZIP 的必要复制和峰值，不能称零拷贝。详细作者/打印/物理页投影由 Docs 子任务的后续专项记录说明。

`exportService` 的同一 generation/AbortController/deadline/current/预算/user 先准备代码字体，再准备作者水印，丢弃传入的旧 transient tiles。实例层仍是独立 UI/print 层，本批没有把它写回 Docs 作者快照或宣称 native DOCX 自动包含该全局实例层。

## 草稿、静态检查与剩余缺口

本批主任务草稿分开统计：

| 草稿 | 声明 | 运行 |
| --- | ---: | ---: |
| [common print](../../crates/office-io-common/src/sheet_print_tests.rs) | 10 | 0 |
| [真实 ZIP writer/parser](../../crates/office-parser/src/sheet_print_roundtrip_tests.rs) | 19 | 0 |
| [import ID/source](../../packages/office-studio/tests/sheet-print-import.contract.test.mjs) | 7 | 0 |
| [结构与 reset](../../packages/office-studio/tests/sheet-print-resources.contract.test.mjs) | 7 | 0 |
| [Docs shared print](../../packages/office-studio/tests/document-print-shared.contract.test.mjs) | 9 | 0 |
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
