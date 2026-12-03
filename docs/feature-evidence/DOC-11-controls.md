# Docs 内容控件、表格单元格与原生部件库

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [DOC-11 / DOC-22 Word 文档部件库](#doc-11-22-native-glossary-2026-11-30)
- [DOC-11 内容控件：公开入口、模型契约与本批实现证据](#doc-11-content-controls)
- [DOC-11 整表、单元格内重复与原生单元格控件](#doc-11-native-table-cell-controls-2026-11-30)

<a id="doc-11-22-native-glossary-2026-11-30"></a>

<a id="doc-11-22-native-glossary-2026-11-30--doc-11--doc-22-word-文档部件库"></a>

## DOC-11 / DOC-22 Word 文档部件库

状态为未验收。本批在既有内容控件属性窗口中加入按库和类别选择部件，沿注册命令、内容锁和文档历史写入正文。顶部入口、顺序和数量沿用固定版清点。固定 Univer v1.6.0 的 `ISdtRangeProperties.docPart` 公开 gallery、category 和 unique，`docs-sdt-ui` 的控件定义使用 Quick Parts、General 和 false，当前发行窗口提供这三项属性。部件选择和原生库往返参考 WordprocessingML 规格。[固定核心类型](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/core/src/types/interfaces/i-document-data.ts) · [固定 Pro 发行来源 S3](DOC-11-controls.md#doc-11-content-controls) · [SdtContentDocPartObject](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.sdtcontentdocpartobject?view=openxml-3.0.1)

- 从真实 DOCX 主文档卷的关系找到 `glossaryDocument`，共同的 OPC 依赖闭包保留原始 XML、隐式样式资源及内外部关系。解析层用实际部件内容和原所属关系解析可编辑段落和表格，纯占位部件留在原生资源中。规范化后保存部件 ID、名称、库、类别、说明和内容块供选择。[Rust 导入](../../crates/office-parser/src/document_glossary.rs) · [模型归一化](../../packages/office-studio/src/parser/documentNormalizer.ts) · [Word GlossaryDocument](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.glossarydocument?view=openxml-3.0.1)
- 属性窗使用 Ant Select，过滤当前库及类别。应用时核对控件、库条目及权限，沿同一文档事务复用富内容粘贴和控件属性 mutation。单段部件保留原控件真实文本范围，多块部件使用完整块范围，完整段落控件可升级为块范围。一次保存可同时应用部件及草稿属性，沿原文档历史撤销、重做。[属性表单](../../packages/office-studio/src/components/document/DocumentContentControlPanel.vue) · [部件服务](../../packages/office-studio/src/features/document/services/document-glossary.ts) · [统一命令](../../packages/office-studio/src/api/document-content-control-commands.ts)
- 原生读写区分 `w:docPartObj` 与 `w:docPartList`。原始部件库在 DOCX 中以实际 Word part 写出，关系目标随包名重绑，内部关系 ID 保留。按 Word 的 `docPartUnique` 定义将属性标为“内置部件”，同一部件可复用于多个控件。[SDT 导入](../../crates/office-parser/src/document_content_controls.rs) · [Word 部件写出](../../crates/office-writer/src/docx_glossary.rs) · [DocPartUnique](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.docpartunique?view=openxml-3.0.1)

通过定向 Rust 语法格式化、Vue SFC 解析、TypeScript 只读语法检查、`node --check` 和 `git diff --check`。增加两条 Rust 草稿，覆盖真实 OPC 寻址、部件内容、水合原生类型、二次写出和错误来源。增加一条命令和一条浏览器草稿，覆盖库过滤、带样式插入、内容锁、复用、历史、焦点和内部重开。统一运行、Word 编辑回写和大样本性能仍待验证。[Rust 草稿](../../crates/office-parser/src/document_glossary_roundtrip_tests.rs) · [命令草稿](../../packages/office-studio/tests/content-control-command-integration.contract.test.js) · [浏览器草稿](../../packages/office-studio/tests/document-content-control-workbench.browser.test.js)

<a id="doc-11-22-native-glossary-2026-11-30--当前内容归档与库管理"></a>

### 当前内容归档与库管理

属性窗提供保存当前控件内容为部件、重命名和删除。保存时检查实际内容的查看与复制权限，在同一文档历史登记独立块和运行标识。重命名及删除分别更新本地库条目，撤销恢复该条目，后续应用点仍从实际内容读取。应用多块部件到行内控件时，先在同一候选中用现有段落编辑命令隔离控件段落，再切换到完整块范围和复用粘贴命令，周围的文字继续保留。[属性表单](../../packages/office-studio/src/components/document/DocumentContentControlPanel.vue) · [部件服务](../../packages/office-studio/src/features/document/services/document-glossary.ts)

库编辑后，DOCX 出口在实际 glossary XML 中重命名或移除当前原生条目，用当前文档写出器将作者段落和表格生成真实 `w:docPartBody`。原始部件根的编辑使用实际位置索引，原权限、移除历史和未知本机条目保留在相应来源。作者库名称按 Word 的 `DocPartGalleryValues` 映射；控件的 gallery 过滤仍保留公开字符串属性。[原生写出](../../crates/office-writer/src/docx_glossary.rs) · [Word Gallery 枚举](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.docpartgalleryvalues?view=openxml-3.0.1)

额外增加一条 Rust 草稿、两条命令草稿和一条浏览器草稿，覆盖实际作者表格、原生条目重命名/移除、历史和部分 Unicode 段落。定向语法和 diff 检查通过。整表、单元格内重复和物理外壳另有独立证据。[Rust 草稿](../../crates/office-parser/src/document_glossary_roundtrip_tests.rs) · [命令草稿](../../packages/office-studio/tests/content-control-command-integration.contract.test.js) · [浏览器草稿](../../packages/office-studio/tests/document-content-control-workbench.browser.test.js) · [整表和原生单元格范围](DOC-11-controls.md#doc-11-native-table-cell-controls-2026-11-30)

<a id="doc-11-22-native-glossary-2026-11-30--独立样式编号与域"></a>

### 独立样式、编号与域

- 混合库按现有部件的实际 OPC 样式和编号内容保留原 ID，另给冲突的作者样式、编号、抽象编号及图片编号分配 ID。作者 XML 中的样式继承、编号引用和图片关系同步更新。关系别名指向原生成的实际图片部件，保留每个库自己的图片标记。含独立样式的图库为作者段落分配显式的主文档默认样式；仅重命名或删除原生条目时仍复用原资源。[样式与编号合并](../../crates/office-writer/src/docx_glossary_resources.rs) · [Office 部件库关系](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.packaging.glossarydocumentpart?view=openxml-3.0.1)
- 读回部件时使用实际库关系解析段落样式、主题和列表定义。部件份数、正文列表及同一部件的各次插入使用独立的列表身份，每次插入内部仍按原有列表分组。整段列表留在部件块内，部分段落捕获沿选中的富文本写入，保持原内容控件的权限及历史。[解析](../../crates/office-parser/src/document_glossary.rs) · [模型归一化](../../packages/office-studio/src/parser/documentNormalizer.ts) · [粘贴时的编号](../../packages/office-studio/src/features/document/services/document-block-paste.ts)
- 原生域复用正文的逻辑文本范围、字段指令和缓存提取。作者库与正文复用字段身份映射，分别从真实 `w:docPartBody` 和正文段落取值，保留 UTF-16 范围和域锁。[取值](../../crates/office-parser/src/document_text_fields.rs) · [字段计划](../../crates/office-writer/src/docx_text_fields.rs)

增加两条 Rust 草稿和一条命令草稿，覆盖冲突样式和编号、原生条目二次保存、独立插入列表及原生/作者域锁与 UTF-16 结果范围。模板级图库、独立主题的跨目录继承、浮动对象及复杂结构字段继续待补。Office 独立重开、浏览器交互和大文件性能待运行验收。[Rust 草稿](../../crates/office-parser/src/document_glossary_roundtrip_tests.rs) · [命令草稿](../../packages/office-studio/tests/content-control-command-integration.contract.test.js)

<a id="doc-11-22-native-glossary-2026-11-30--继承资源和条件域"></a>

#### 继承资源和条件域

- 图库缺少样式、编号或主题时，按正文的实际 OPC 关系读取，并将实际资源闭包保留为图库依赖。删改正文列表后，原有部件的编号及媒体依赖随图库写出。原始图库主题与作者文档主题不同时，写出保留原始图库主题，并为作者条目和作用到它的样式、编号写入实际主题字体、着色和边框颜色。字体采用拉丁、东亚及复杂文字槽，结合已声明的脚本或直接字体。未知或复杂 DrawingML 主题叠加、非默认颜色方案映射及模板库继续留待实现。[图库关系](../../crates/office-parser/src/document_glossary.rs) · [主题属性解析](../../crates/office-writer/src/docx_glossary_theme.rs)
- 图库中没有可见缓存的嵌套指令保留在外层原生域代码中，外层 IF 等域继续提供自己的真实结果范围。保存当前可见结果时核对嵌套边界及外层文字，回写原有内层域。指令区带可见缓存、跨段指令与需要重新绑定书签目标的嵌套指令仍有缺口。新增三条原生文件草稿，覆盖源编号独立保存、异主题原生域和同一条件域结果编辑。[原生域解析](../../crates/office-parser/src/document_text_fields.rs) · [域写出](../../crates/office-writer/src/docx_text_fields.rs) · [原生文件草稿](../../crates/office-parser/src/document_glossary_roundtrip_tests.rs)

---

<a id="doc-11-content-controls"></a>

<a id="doc-11-content-controls--doc-11-内容控件公开入口模型契约与本批实现证据"></a>

## DOC-11 内容控件：公开入口、模型契约与本批实现证据

状态：**未验收**。本记录覆盖内容控件 Pro 插件的公开入口和本批实现；不表示 DOC-11、Docs 工作台或 Pro 功能整体完成。本轮按用户要求先实现、后统一测试，未执行测试、类型检查、构建、Cargo/WASM 检查、dev、浏览器或基准。

第四批更新日期：2026-11-25。共享普通文本提交、内部边界 affinity、连续输入、temporary 卸壳后的光标恢复及 custom XML 标量同步已接线。完整 block range 与连续 table row range 的插入、重复项复制/删除、group 结构锁和结果选区已落盘；复制同时重映射表格/续格、字段、图片锚点、内容控件、注释内容与批注身份，删除同事务清理被移除资源。inline 注释编号长度变化使用真实 note/run trace，不以单纯文本差异猜新选区。图片空输入锚点标记、派生 line 和短图 caret 裁剪已接入。父级导航、图片上传、重复项结果均保留 host/revision/generation 守卫；导入的同范围控件已保留来源顺序并用于无显式 parentId 的父级导航，父区 properties 浮层仍有缺口。代码与测试草稿均未运行，不能据此标记结构、引用、焦点、绑定、图片或 DOC-11 闭环已验收。

关联：[功能对齐清单](../UNIVER_FEATURE_PARITY.md)、[引用规则](../UNIVER_REFERENCE_RULES.md)、[执行标准](../../PROJECT_EXECUTION_STANDARD.md)、[渲染与计算标准](../RENDERING_AND_COMPUTE_STANDARD.md)。

<a id="doc-11-content-controls--注释与分隔故事的控件所有权补充"></a>

### 注释与分隔故事的控件所有权补充

2026-11-25 新增 `prepareDocumentNoteContentWithControls`，让 note / 三个 settings decoration 的块树和 SDT 使用实际 clipboard copy map 一起复制，包含 parentId、blockRange、tableRowRange 的表格行、字段与图片 live anchors；未知 nested source metadata 保持来源值。`contentControls` 与来源 content 同次提供，`decorationContentControls` 是 settings 请求临时 payload，不进入持久化模型。foreign parent/范围/实时锚点、非法 UTF-16、临时 story-lock 控件或后续第二个故事无效均拒绝整批候选；完整替换遵守所有锁并保留外部控件/批注段。

活动/默认/额外特殊故事使用真实 `noteDecoration` host 与独立检查 Canvas，不造普通注释编号/引用。公开额外定义使用 `metadata.univerNoteDecorationSource` 的字符串 ID，原生 `decorationSource` 保留数字 ID 与部件/XML；二者各自校验，替换保留旧来源。scoped view 独立于 edit，检查/preview/panel/nav 已接本地判断；权限目标选择包含 note/decoration 段落和实体。整个 Canvas 内容遮蔽和服务 ACL 仍有缺口。

新增 `tests/document-note-controls.contract.test.js`、`tests/document-note-controls.contract.test.js`、`tests/document-note-pagination.contract.test.js` 与真实 Workbench 的 `tests/document-note-workbench.browser.test.js`，更新 notes 与 permissions 契约草稿；均未运行。Notes / Settings Modal 完全关闭回调用 `antdv-next` 的 `afterClose` prop，关闭默认 trigger 焦点归还，由工作台输入会话守卫处理。Canvas 保留库管理的 TextArea；本地 1.8.3 exposed focus 不转发参数，因此只在其实际 textarea 上使用原生 `focus({preventScroll:true})`。真实动画/焦点/主题/IME/Office 文件样本均未验收。完整说明见 [DOC-12 注释证据](DOC-12-footnotes-endnotes.md)。

<a id="doc-11-content-controls--来源与版本"></a>

### 来源与版本

| 编号 | 实际查阅来源 | 可复查锚点与用途 |
| --- | --- | --- |
| S1 | `E:/rust_test/univer`，Univer v1.6.0，固定提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546` | `packages/core/src/types/interfaces/i-document-data.ts:592–672`：`SdtKind`、`SdtLock`、`SdtPlacement`、`ISdtRangeProperties`、`ISdtCustomRange`。公开模型包含 11 种类型，直接插入排除 `repeatingSectionItem`。 |
| S2 | `.research.local/univer-1.6.0/packages/docs-sdt-ui/package.json` | 包名 `@univerjs-pro/docs-sdt-ui`、版本 `1.6.0`；公开发行包的构建提交与固定 OSS 提交是否一致未核实。此缓存用于查阅，没有把商业 SDK 添加到本项目依赖。 |
| S3 | `.research.local/univer-1.6.0/packages/docs-sdt-ui/lib/es/index.js` | `docs-sdt-ui.menu.insert`、插入数组 `ln`、schema 对象 `Tn` / `En`、`InsertSdtMenuFactory` 和上下文菜单工厂对应导出、13 个选中控件 UI 命令。文件为压缩发行产物；按字符串锚点复查，不把压缩内部变量当稳定 API。 |
| S4 | 同包 `lib/types/menu/{schema,menu}.d.ts`、`lib/types/commands/{insert-sdt,sdt-ribbon}.command.d.ts`、`lib/es/locale/zh-CN.js` | schema 名称、`InsertableSdtKind`、选中控件命令参数，以及下表中文标签。 |
| S5 | `.research.local/univer-1.6.0/packages/docs-sdt/package.json`、`lib/types/commands/{sdt-properties,update-sdt-value,repeating-sdt}.command.d.ts`、`lib/es/index.js` | `@univerjs-pro/docs-sdt@1.6.0`；`rangeId` / `unitId` / `segmentId`、属性和值修改、重复节命令、绑定同步接口。`doc.command.update-sdt-properties` 与 `doc.command.remove-sdt` 的发行代码证明 wrapper lock 在 remove 时检查，不统一禁止属性修改。 |
| S6 | [Univer 内容控件公开规格](https://docs.univer.ai/zh-CN/guides/docs/features/content-controls) | 功能清单已有的公开规格链接。最新网页与 v1.6.0 的差异、真实公开演示和 Microsoft Office 文件样本本轮尚未重新核对，不能作为已经完成交互验收的证据。 |
| S7 | 已读取的 `antdv-next@1.8.3` 本地 DatePicker / Form / Checkbox 类型与实现；Context7 的 Dayjs 文档 `/iamkun/dayjs` | DatePicker 实际接收 Dayjs，change 第二参提供日期字符串；`valueFormat` 不保证对传入 ISO 字符串做适配。Dayjs 的非严格解析会归一化日期，因此保留独立的严格 ISO 校验，不通过 `toISOString()` 转换本地日期。 |
| S8 | [Microsoft Open XML `TemporarySdt`](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.temporarysdt?view=openxml-3.0.1)，2026-11-24 已读取 | 规格说明 parent structured document tag 在 contents modified 后被移除；卸壳保留内部内容。固定 S1 存在 `temporary` 字段，S3 公开临时开关；本轮未在 S5 发行代码找到自动卸壳运行时，不能推断其内部算法。项目以实际文本或显式语义值变化触发，no-op 和纯格式候选保持壳；此选择尚未用 Word 行为验收。 |
| S9 | [Microsoft Open XML `SdtContentDropDownList`](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.sdtcontentdropdownlist?view=openxml-3.0.1)，2026-11-24 已读取 | 下拉内容不可直接编辑，无论 locking；选择已有列表项允许。普通输入候选拒绝改变下拉正文，显式选择命令校验保存值与显示标签。 |
| S10 | [Microsoft Open XML `SdtContentDate`](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.sdtcontentdate?view=openxml-3.0.1)，2026-11-24 已读取 | date 可为单 run / paragraph / cell，日期格式应用于其内容；FullDate 的语义为 Last Known Date。手输无效文本的具体 Word 状态未实测，项目保留原文字并单独保存最后有效 ISO 日期，属于实现策略。 |
| S11 | [Microsoft Open XML `SdtContentComboBox`](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.sdtcontentcombobox?view=openxml-3.0.1)，2026-11-24 已读取 | 可选择列表项或输入自由文字。项目普通输入保存实际文字，不从重复显示标签猜保存值；显式选择仍保留项的保存值。 |
| S12 | [Microsoft Open XML Office2010 `SdtContentCheckBox`](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.office2010.word.sdtcontentcheckbox?view=openxml-3.0.1)，2026-11-24 已读取 | 单字符内容、checked 状态与 checked / unchecked glyph。Microsoft 规格的缺省字体是 MS Gothic，本项目按 S3 四预设使用 Segoe UI Symbol；自定义字符和字体可保存，真实 Windows 字体行为未验收。 |
| S13 | Context7 官方 Vitest `/vitest-dev/vitest` 与 Playwright `/microsoft/playwright` 文档，2026-11-24 已读取 | Vitest beforeAll / afterAll 支持 awaited 清理，hook timeout 为数字；浏览器草稿使用 `60_000`。Playwright `keyboard.insertText` 只产生 input，合成 `dispatchEvent` 是 untrusted，不能作为真实操作系统 IME 验收。 |
| S14 | S1 固定仓库 `packages/core/src/docs/sdt-binding.ts`、`packages/core/src/docs/__tests__/sdt-binding.spec.ts` | `getSdtBindingKey` 仅对 storeItemID 忽略大小写，XPath 和原始 prefixMappings 均参与 key；`getSdtBindingValue` 区分占位空值、布尔状态、ISO 日期、列表保存值和文字。单元草稿未在本轮运行。 |
| S15 | S5 的 `lib/types/commands/update-sdt-value.command.d.ts` 及 `lib/es/index.js` 中 `function V(e,t)`、`function H(e)`；S3 的 `doc.command.reset-selected-sdt-placeholder` | 公开 `synchronizeSdtBindings` 要求 peers 合入原始编辑、caret 和 undo 数据；发行代码遍历 body/header/footer/note，使用来源标量 Map、placeholder fallback 与文字选区变换。Map 的后遍历源会覆盖同 key 先前源；复选接受 `true` / `1`，其他字符串置 false。`H` 采用 nullish fallback，显式空 prompt 不被替换；选中控件 UI reset 则要求 truthy `properties.placeholder`，已 showingPlaceholder 时返回 false。本项目保留 UI reset 的默认限制，仅绑定 fallback 允许有效空 prompt。只读取有界片段，不依赖压缩变量作为 API。 |
| S16 | Context7 `/vuejs/core` 的 scheduler / apiWatch、Vitest hooks 文档，2026-11-24 已读取 | Vue `nextTick` 在当前 DOM/job flush 后运行，`flush: 'sync'` 监听立即执行；这些只支撑草稿的模型同步与结果焦点守卫，不是已运行的交互证据。文档返回 main 来源，本地版本以 pnpm 锁与源码为准。 |
| S17 | 本地 `node_modules/typescript/lib/lib.dom.d.ts`，TypeScript `6.0.3`，2026-11-25 静态读取 | `DOMParser.parseFromString`、`XMLSerializer.serializeToString`、`XPathEvaluatorBase.evaluate`、`XPathResult` 的实际声明。用于核对平台适配的 XML/XPath 接口；类型存在不证明浏览器行为通过。XML 节点身份与 scalar alias 规则是本项目实现选择，未冒称上游内部算法。 |
| S18 | Context7 `/websites/vuejs_guide` 返回的 [Vue 模板引用](https://vuejs.org/guide/essentials/template-refs)与 [DOM 更新时序](https://vuejs.org/guide/essentials/reactivity-fundamentals#dom-update-timing)，2026-11-25 已读取 | `script setup` 默认私有，父组件使用的公开方法须由 `defineExpose` 暴露；`nextTick` 等待 DOM 更新。用于核对 Ribbon → Canvas 公开方法及延迟 focus 的接线，版本以项目 pnpm 锁为准，文档查阅不构成浏览器验证。 |
| S19 | S3 的 `lib/es/index.js` 中 `function Wt(e)` / 公开导出 `selectedParentRange`、`doc.operation.select-parent-sdt`，以及 S4 的 `sdt-ribbon.command.d.ts`，2026-11-25 有界读取；2026-11-27 回读本地 `src/api/document-body-ranges.ts`、`src/features/document/model/content-control-source-order.ts` 与 `src/features/document/controllers/content-control-interaction.ts`（均位于 `packages/office-studio/`） | 上游按最小包含范围选择父区；严格包含或同范围且 customRanges 数组索引更后才算父区。操作保留 `segmentId` / `segmentPage`，替换选区、关闭原浮层并选择父区的 `properties` 模式。本项目显式 parentId 权威，保留 host、真实 table 坐标和 pageAffinity。导入以 `metadata.univerBodySdtOrder: { version: 1, order }` 保留原 customRanges 索引，公开重开优先保留既有合法来源；无显式父时，同范围只采用合法、唯一且比子控件更后的来源顺序。缺失或重复来源不以本地 ID/数组排序猜父关系，严格包含仍可选父。本地已传递 properties 模式并取消值浮层，完整父区属性浮层仍未实现，运行验收未完成。 |
| S20 | S1 固定仓库 `packages/docs-drawing-ui/src/commands/commands/insert-image.command.ts:27`、`src/controllers/render-controllers/doc-drawing-update.render-controller.ts:160` 与 S3 的 `doc.command.change-selected-sdt-picture`，2026-11-25 有界读取 | 选中图片 SDT 的 UI 命令保留 segmentId，将范围交给 insert-float-image；公开 insertDocImage 捕获原始范围，在 file picker、ImageIo 和解码之后重复合法性/disposed 检查。本项目使用本地单图上传和持久 image block + paragraph anchor，逐阶段检查请求/API/模型/host/选区/会话；multiple、完整 floating/drawing/Office 环绕仍未验收。 |
| S21 | 本地 `antdv-next@1.8.3` 的 `dist/modal/interface.d.ts`、`Modal.js`；Context7 `/antdv-next/antdv-next` 返回的 [Modal API](https://github.com/antdv-next/antdv-next/blob/main/docs/src/pages/components/modal/index.en-US.md)，2026-11-25 已读取 | `afterClose` 是完全关闭后调用的 callback prop，Modal emit 不包含 afterClose；`focusTriggerAfterClose` 可关闭默认 trigger 归还。本项目使用 `:after-close` 和已有结果 focus token。请求传入版本 1.8.3，文档索引显示 1.8.0、返回 main，实际接口以本地 1.8.3 类型与实现为准；未做真实焦点/动画验证。 |
| S22 | S5 的 `lib/types/commands/repeating-sdt.command.d.ts`、`lib/es/index.js` 中 `buildDuplicateRepeatingItemUpdate` / `buildDeleteRepeatingItemUpdate` / `buildDeleteRepeatingRowsUpdate` 对应有界片段；S3 selected repeating 命令和菜单工厂，2026-11-25 已读取 | 普通项目复制生成新的 customRange/ooxml/paragraph ID，更新包含范围和 caret；删除 row 路径用真实 table rows JSONX mutation、保留 segmentId，并在删整表时按剩余长度限制 caret。上游普通复制排除 row/cell/table，row 仅走结构删除。本项目在同一注册命令内独立实现完整块与连续行结构复制/删除，row 复制入口是明确实现差异；结果使用提交后的实际块/行/字符身份。上游分支和本地草稿均未执行。 |

S1–S5 用于查阅公开架构、入口、交互与类型契约。本项目按 Vue / Canvas / 项目服务模型重新实现，不依赖 Univer Server、Exchange 或其私有协议。

<a id="doc-11-content-controls--清点口径"></a>

### 清点口径

只统计 DOC-11 插件的公开入口，不混入整个 Docs / Sheets Ribbon，也不把浮层内的取消、保存、日期格子或列表编辑按钮算作功能根。来源 S3 / S4 的根与菜单叶采用不同维度，不能相加后作为功能完成证明。

| 类别 | 根数 | 菜单叶数 | 说明 |
| --- | ---: | ---: | --- |
| 基础常驻 DOC-11 入口 | 0 | 0 | 内容控件入口来自 Pro 扩展。 |
| Pro 扩展常驻入口 | 1 | 10 | Docs INSERT / CELL 中的内容控件插入根与种类选择。 |
| Pro 扩展上下文入口 | 13 | 0 | 选中内容控件时的 3 个上下文组。具体外观、锁定、日期格式和复选样式的选项另列。 |
| 专用溢出根 | 0 | 0 | 此插件 schema 未定义独立 overflow 根；窄视口由工作台布局处理，未进行浏览器核对。 |

可复查结果为 **1 个插入根、10 个插入叶、13 个上下文根**。UI 操作根对应 14 个命令 ID：1 个插入命令按 `kind` 区分 10 种类型，另有 13 个选中控件命令。

<a id="doc-11-content-controls--常驻插入入口"></a>

### 常驻插入入口

根：`docs-sdt-ui.menu.insert`，中文“内容控件”，位置 INSERT / CELL，order `7.1`，grid `row:2,column:1,showLabel:true`。非 Docs 文档隐藏。子项共用上游 `doc.command.insert-sdt`，参数 `{ kind }`；本项目 UI 的 `doc.operation.insert-content-control` 最终调用注册的 `doc.command.add-content-control`，使用 `{ unitId, control, host? }`。

classic 布局按 INSERT / CELL 分组和下列数组顺序排列；发行 schema 没有给各菜单叶指定独立 grid 单元格，不能凭空补一个位置。创建条件是可编辑的有效选择及对应宿主；实际禁止范围、权限和锁检查由本项目模型/命令再次执行。

| 顺序 | 上游中文标签 | `kind` | 观察到的模型/后续链路 | 实现边界与状态 |
| --- | --- | --- | --- | --- |
| 1 | 富文本 | `richText` | UTF-16 范围、占位、格式保留、锁与临时属性 | 单段落/单 cell 与完整 block range 插入、共享输入、占位及 temporary 卸壳已落盘；完整块包含表格/图片时保留结构，跨 cell 或部分跨段选择拒绝而不丢内容。同绑定标量随同事务同步，完整结构/Office 样本未验收。 |
| 2 | 纯文本 | `text` | `text.multiLine`、占位、锁与临时属性 | 值命令支持多行开关与 LF 归一化；共享提交已接 prepare / finalize / bindings，首次占位替换、内部边界、temporary/no-op 和连续输入已有接线；持久跨结构模型仍需补齐。未验收。 |
| 3 | 图片 | `picture` | 持久化 image block、尺寸、原锚点、占位恢复 | 服务、image 几何和真实 antd 单图上传已接注册命令、延迟请求与结果选区守卫；读取/解码/历史/Office 样本与结构嵌套均未验收。 |
| 4 | 复选框 | `checkbox` | checked、两种 Unicode 字符与字体、正文替换 | 本批创建/切换/样式更新真实写入正文与 checked/value/checkbox 状态。未验收。 |
| 5 | 组合框 | `comboBox` | 列表项保存值与显示文字；允许自由值 | antd AutoComplete 浮层和列表属性编辑已有实现。未验收。 |
| 6 | 下拉列表 | `dropDownList` | 列表值必须属于项；显示名与保存值分离 | antd Select 浮层、增删排序/重复值校验、当前值删除拒绝已有实现。未验收。 |
| 7 | 日期选取器 | `date` | fullDate、显示格式/区域/日历/存储格式 | 本批 Dayjs DatePicker 适配、严格 ISO、格式化/区域与日历映射已有实现。非 Gregorian 细节和文件样本未验收。 |
| 8 | 重复节 | `repeatingSection` | 初始 item、容器/后代 ID、复制删除、范围变换 | inline、完整 block range 和连续 table row range 的初始 item、结构复制/删除、资源重映射与真实结果选区已落盘；独立 whole-cell/whole-table 重复容器仍有缺口。所有路径未验收。 |
| 9 | 组合 | `group` | 显式 parentId；嵌套范围与独立编辑 | 单段落、完整块及连续行 group 已落盘；内容锁只允许真实 child control 内编辑，mutation 后核对全部 outside signature，包含普通 cell/续格输入与资源。全部运行时场景未验收。 |
| 10 | 构建基块 | `docPartObj` | gallery/category/unique 与占位 | 属性保存已有；部件库选择、部件复用/唯一语义和真实插入闭环尚未实现。未验收。 |

本项目部分已有译名使用“分组”“文档部件”“日期”，与 S4 的“组合”“构建基块”“日期选取器”有差异；这不改变类型 ID。是否统一最终用户译名仍需在完整 Docs 清点中核对。

<a id="doc-11-content-controls--上下文入口"></a>

### 上下文入口

tab `docs-sdt-ui.ribbon.contentControl`，order `110`，仅选中内容控件时出现。classic 布局使用组序和条目序；grid 使用表内 r/c。菜单工厂的显隐/禁用是上游观察值，本项目仍需补充文档权限、宿主和输入 session 判断。

| 组（order） | 条目（order；grid） | 上游标签 / schema key 尾部 | 上游命令 ID | 显隐 / 禁用 | 本项目最终注册链路 |
| --- | --- | --- | --- | --- | --- |
| value（0） | 0；r1c1 | 复选框样式 / `checkbox-style` | `doc.command.set-selected-sdt-checkbox-style` | 仅 checkbox，content lock 时隐藏 | `doc.command.update-content-control`，正文字符/字体随 checkbox 属性更新。 |
| value（0） | 1；r1c1 | 更换图片 / `change-picture` | `doc.command.change-selected-sdt-picture` | 仅 picture | `doc.command.replace-picture-content-control-image`，项目本地上传与 image block 服务。 |
| value（0） | 2；r1c1 | 日期格式 / `date-format` | `doc.command.set-selected-sdt-date-format` | 仅 date | `doc.command.update-content-control`，非占位日期会重写显示正文，内容锁拒绝。 |
| value（0） | 3；r1c2 | 恢复占位符 / `reset-placeholder` | `doc.command.reset-selected-sdt-placeholder` | 有 placeholder 才显示；已显示占位或 content lock 时禁用 | `doc.command.reset-content-control-placeholder`；Ribbon、Canvas 与实际值命令共用 capability，另核对支持类型、祖先锁、权限、宿主和输入状态。 |
| value（0） | 4；r1c1 | 允许换行 / `multiline` | `doc.command.toggle-selected-sdt-multiline` | 仅 text；activated 跟随 multiLine | `doc.command.update-content-control`。值命令校验已有，跨段落普通输入语义尚未完整。 |
| value（0） | 5；r2c1 | 编辑后移除 / `temporary` | `doc.command.toggle-selected-sdt-temporary` | 仅 text/richText；activated 跟随 temporary | 属性、共享普通提交和实际编辑卸壳已接线；显式卸壳后使用 revision / generation 守卫恢复 caret，复杂嵌套绑定级联的 caret 映射仍有边界。未验收。 |
| behavior（1） | 0；r1c1 | 外观 / `appearance-control` | `doc.command.set-selected-sdt-appearance` | 选中控件；value 跟随 appearance | `doc.command.update-content-control`；本批 Canvas 支持 boundingBox/tags/hidden。 |
| behavior（1） | 1；r2c1 | 锁定 / `lock-control` | `doc.command.set-selected-sdt-lock` | 选中控件；value 跟随 lock | `doc.command.update-content-control`；内容锁/控件锁独立，所有实际修改再次检查。 |
| behavior（1） | 2；r1c2 | 属性 / `properties` | `doc.command.open-selected-sdt-properties` | 选中控件 | antd Modal / Form；差异 patch 最终执行 `doc.command.update-content-control`。 |
| behavior（1） | 3；r2c2 | 删除内容控件 / `remove` | `doc.command.remove-selected-sdt` | wrapper lock 时禁用 | `doc.command.remove-content-control`；保留正文并删除壳，锁/后代检查由服务执行。 |
| actions（2） | -1；r1c2 | 选择上层控件 / `select-parent` | `doc.operation.select-parent-sdt` | 无父控件禁用 | 显式 parentId、最小严格包含或有效来源顺序的同范围父区经 helper 解析完整表格位置；Workbench 核对 host/revision/generation 并复用输入焦点恢复，不进入内容历史。无效目标、输入失活或 IME 禁用；缺失/歧义来源不猜父关系，完整父区属性浮层仍未复现。未验收。 |
| actions（2） | 0；r1c1 | 复制 / `duplicate-item` | `doc.command.duplicate-selected-repeating-sdt-item` | 上游仅 repeatingSectionItem；row/cell/table 不显示 | `doc.command.duplicate-repeating-section-item`；本项目 inline/完整块/连续行共用候选与注册命令，row 显示是独立增强；cell/table 尚未实现。未验收。 |
| actions（2） | 1；r2c1 | 删除项目 / `delete-item` | `doc.command.delete-selected-repeating-sdt-item` | 上游仅 repeatingSectionItem；cell/table 不显示 | `doc.command.delete-repeating-section-item`；inline/完整块/连续行删除真实结构和资源，保留合法 caret。未验收。 |

schema key 的完整前缀为 `docs-sdt-ui.ribbon.`。三组分别是 `docs-sdt-ui.ribbon.value`、`.behavior`、`.actions`。全部 13 根均纳入清点；上游当前隐藏的 row/cell/table 类型同样属于本项目完整目标，不能据此删掉最终能力。

选择项：

- 复选预设：Cross `2612 / 2610`、Check `2611 / 2610`、Minimal `2713 / 25A1`、Round `25CF / 25CB`，字体都是 `Segoe UI Symbol`。
- 日期格式：`yyyy-MM-dd`、`yyyy/MM/dd`、`M/d/yyyy`、`dd MMM yyyy`、`MMMM d, yyyy`。
- 外观：`boundingBox`、`tags`、`hidden`；标签分别为边界框、开始/结束标记、不显示标记。
- 锁：`unlocked`、`sdtLocked`、`contentLocked`、`sdtContentLocked`；项目还兼容旧 `controlLocked` 别名。

属性表单包含 type / OOXML ID 的只读显示、alias / tag / appearance / lock / color / placeholder，text 的 multiLine / temporary，date 的 format / locale / calendar / storage，列表项，repeatingSection 的 sectionTitle / doNotAllowInsertDelete，docPart 的 gallery / category / unique，已有 dataBinding 的 xpath / storeItemID。本批在保留这些字段的基础上加入列表逐项编辑、添加、删除、排序和自定义复选字符/字体；没有把 XML dataBinding 属性保存等同绑定求值完成。

<a id="doc-11-content-controls--本批实现及边界协议"></a>

### 本批实现及边界协议

| 层 | 本批文件 | 责任与实际实现 |
| --- | --- | --- |
| 标量领域服务 | `packages/office-studio/src/features/document/services/content-controls.ts` | create/update/setValue/setChecked/reset 在 detached candidate 中校验，完成正文、字段与范围变化后发布；图片 reset 的恢复、尾段合并或后续检查失败不会泄漏结构改动。值、复选与 reset 接入编辑同步，完全同值不重写正文/dirty/temporary；已经显示 prompt 的 reset 保持 no-op。列表保存值改变即使显示相同仍为实际编辑。替换复用共享 run splitter，保留边界零长实体。两种范围 transformer 可卸掉实际跨段落的 unlocked temporary 并重接后代；persistent、wrapper-locked 和不可换行类型仍受模型限制。 |
| 普通输入候选服务 | `packages/office-studio/src/features/document/services/content-control-editing.ts` | prepare 最深占位控件的完整逻辑选区；按 body / table cell / header / footer / note 段落 ID 和 UTF-16 同步 value、checked、dateValue、placeholder 和 binding dirty；约束下拉、组合、复选及图片直接文字编辑。显式 reset 的 `placeholderText` 校验 prompt/value/正文一致，不把日期或列表 prompt 当作保存值；日期清 `dateValue` 并留最后有效 ISO。temporary 实际内容或占位状态变化卸壳、wrapper lock 保壳、后代接最近存续 parent。控制计划与字体/host 兼容投影先全部成功再发布。 |
| 标量绑定编排 | `packages/office-studio/src/features/document/services/content-control-bindings.ts` | 来源 DTO 保留 detached control、raw key 和语义 scalar；包括预先卸壳 temporary、表格实际来源和显式 value/reset。raw-key legacy peers 与实际 XML node peers 共用候选同步、锁/权限、级联、选区变换与缓存发布；冲突拒绝整批。直接 peer echo 不再次写 XML，其他实际变化才可级联。所有检查结束后才 commit XML session 并发布候选。显式 temporary caret 使用存续 peer 的实际显示/range，可核对同段落不相交 alias；已卸壳的异 key alias 和复杂嵌套仍有边界。 |
| 表格来源投影与协议 | `packages/office-studio/src/features/document/model/document-table-text-origin.ts`、`packages/office-studio/src/features/document/commands/table-mutations.ts` | DFS 投影包括 object-only/空 cell 与 stored continuation containers；每格来源记录 table/cell 身份、anchor row/column、order 和语义 value。新增文本段落的结构 LF 仅进入 text edit，不混入 temporary scalar。binder 校验原始/候选格身份、顺序、值、段落数、UTF-16、分隔符和完整宿主文字；同 offset 不同空格插入按存储顺序核对，重叠普通范围拒绝。 |
| custom XML 模型/会话/平台 | `packages/office-studio/src/domain/document-custom-xml.ts`、`packages/office-studio/src/features/document/services/document-custom-xml-bindings.ts`、`packages/office-studio/src/platform/dom/custom-xml-runtime.ts` | 共享层已有 `DocumentCustomXmlPart` 结构校验和 detached XML/XPath runtime；会话以实际节点 key 合并 aliases，写前捕获已匹配 peer，值谓词失配时保留本事务原节点，新匹配胜出。storeItemID 与 XPath 都非空才激活绑定；缺少其中一项保留 dormant 配置，不以 cachedResult 伪造 XML 源。serialize/cache patch 全部准备成功才发布，失败/释放会话不能再提交。DOM handle 不进入领域快照。当前使用有界主线程浏览器 XPath 1.0；未实现或证明 Worker/WASM 的 XML 路径与性能。 |
| 共享提交接线 | `packages/office-studio/src/api/document-content-control-commands.ts`、`packages/office-studio/src/api/document-editor-commands.ts`、`packages/office-studio/src/api/office-studio.ts` | 已静态核对普通输入 prepare → mutation → control finalize → bindings → scoped permission → 发布；表格 whole-cell 输入拒绝内部 active ID。显式 value/checked/list/reset 与属性更新使用注册命令和同一候选历史。内容历史重放在发布前复查当前权限并克隆候选；XML-only 与绑定属性变化不能仅依赖正文差异判断权限。 |
| 数据源公开扩展与包验证 | `packages/office-studio/src/api/document-custom-xml-commands.ts`、`packages/office-studio/src/api/facade.ts`、`packages/office-studio/src/features/document/services/document-custom-xml-validation.ts`、`document-custom-xml-candidate.ts` | `FDocument.getCustomXmlParts()` 返回 detached 部件；`setCustomXmlParts(parts, options)` 返回 `this`，注册 `doc.command.set-custom-xml-parts` 返回 boolean。完整数组、XML/properties/OPC 关系、revision/history generation、编辑权限及激活绑定引用的 store 均校验。constructor 与通用候选边界同样校验；任意 mutate 改 XML 或 store/XPath/prefixMappings 时从 XML 刷新 peers，不能绕过映射校验。显式 setter 可强制刷新同值 XML，XML/缓存/关联内容仍合入同一权限与内容历史候选；尚未运行验证。 |
| 表示与属性验证 | `packages/office-studio/src/features/document/services/content-control-presentation.ts`、`packages/office-studio/src/features/document/services/content-control-properties.ts` | Unicode 码点/字体、列表唯一值、严格 ISO、日期 token/引号/转义/短月名/weekday、Intl 日历映射；明确四位年 Gregorian mask 反解析和格式化回验，支持 locale 月名/星期大小写，拒绝猜 yy 世纪或非 Gregorian 显示输入。runtime 属性 DTO 只允许可保存数据；属性差异提交和字段/位置冲突检查。 |
| 命令契约 | `packages/office-studio/src/features/document/commands/content-control-command-types.ts`、`packages/office-studio/src/features/document/commands/content-control-command-state.ts` | 复选/日期/列表浮层和 Ribbon reset 共用 typed 值命令；picture 与 repeatingItem state 使用同一宿主/权限上下文及真实服务的锁、section flag 与范围判断，返回 available/reason。普通 reset 只允许 text/richText/date/dropDownList/comboBox/picture 的非空 prompt，已经 showingPlaceholder 时不可再执行；wrapper lock 仍允许值/reset/picture 修改并保壳。复制/删除项目的自身 wrapper lock 则按既有服务拒绝，删除还检查后代锁。 |
| 几何 | `packages/office-studio/src/features/document/layout/content-control-geometry.ts` | 使用段落或 cell ID、UTF-16、已有 glyph/line DTO；换行、空范围、页复制、裁剪、图片块边界和 parent depth 排序。完全空裁剪不产生可见 fragment，反向命中选择最内层。 |
| Canvas scene | `packages/office-studio/src/features/document/rendering/content-control-scene.ts` | boundingBox 与真实开始/结束括号，hidden 保留模型/命中但不画边界；使用现有 RenderScene 供项目 Canvas 渲染器处理缩放/滚动/裁剪。复选符号作为正文绘制。 |
| 交互控制器 | `packages/office-studio/src/features/document/controllers/content-control-interaction.ts` | delayed request 校验完整源模型、宿主和输入会话。SelectionForId / ParentSelection 从 textTargets 解析完整 table 点并校验 UTF-16；显式 parentId 权威，缺 ID 可解析最小严格包含范围，排除 synthetic story lock。value edit selection helper 复用合法范围 helper；已卸壳 temporary 先核对完整段落的绑定 peer 编辑，再按可核对单段落差异恢复 collapsed end caret。reset 的 XML scalar 为 `''`，来源正文则使用实际 prompt，避免把 prompt 当成绑定值。同步命令返回后克隆有效会话为 focus token；下一 tick 核对 unit/host/revision/generation/当前选区，再只聚焦当前输入桥。invalid / 多次 revision 推进 / 宿主删除 / 失活拒绝。 |
| 可替换 UI | `packages/office-studio/src/components/document/DocumentContentControlOverlay.vue`、`packages/office-studio/src/components/document/DocumentContentControlPanel.vue` | Checkbox / DatePicker / Select / AutoComplete / Form / FormItem / Button / Tooltip / Popover / Modal / Input / ColorPicker 均使用 antdv-next；控件配色取统一 ConfigProvider token。属性 Panel 接收可选 `readOnly`，Form disabled、显式子控件 disabled、草稿修改处理器与保存前后守卫共用这个上下文；异步验证后再次检查 IME 合成状态，取消保持可用。没有新增原生输入桥。 |
| 画布装配 | `packages/office-studio/src/components/document/DocumentCanvasViewport.vue` | geometry/scene/overlay 接入；IME preview 使用已有 executeDocumentCommand 和同步服务，准备完整 placeholder 选区并检查内容锁/权限。捕获 explicit activeControlId、source selection、host/session，预览卸壳不改变真实控件身份，compositionend 仍走共享命令。公开 `executeContentControlCommand(request)` 复用 overlay dispatch，并在 nextTick 核对结果 focus token；token 在命令返回后被动读取会话，不为旧 source 续期。 |
| Ribbon / Workbench 接线 | `packages/office-studio/src/components/DocumentWorkbench.vue`、`packages/office-studio/src/components/document/document-ribbon.ts` | reset 经 Canvas 同一事件进入注册命令；“选择上层控件”使用同一 host 的完整 parent range，版本不变且 generation 只推进一次才设 active ID/滚动。图片弹窗捕获 API/source/selection/host/session，各上传阶段和提交时复查，changed 后解析新合法锚点；no-op/取消不重新选择。普通重复项直接调用既有注册命令，携带 expectedRevision/inputGeneration，按提交后新增 ID 或合法 caret 恢复。所有结果发布后复查 API/revision/generation/host/选区；观察者较新状态不被旧 active ID 或滚动覆盖。现有 focus token 和输入监听负责延迟焦点，不给陈旧会话续期。插图弹窗使用 antd Form/Input/Upload/Button/Alert/Modal，afterClose 绑定为 prop；主题和真实 IME/焦点未验证。 |

组件不解析或写出 Office 文件；标量模型服务不依赖 DOM。几何复用布局 DTO，不另建权威布局引擎。重解析/写出和大布局的 Rust/Worker/WASM 职责沿用项目架构，本批不增加新的 Worker 二进制或 WASM 内存协议。

Canvas 新增 `activeContentControlId?: string` 和两个事件：

```ts
'content-control-selection': DocumentContentControlSelectionRequest
'content-control-command': DocumentContentControlCommandRequest

interface DocumentContentControlSelectionRequest {
  controlId: string
  selection: DocumentSelection
  source: DocumentModel                 // 完整源模型；不是 host scoped view
  host?: DocumentAuxiliaryBlockHost     // undefined 明确为 body
  inputSession?: DocumentInputSession
}
```

命令 request 在以上字段之外携带 typed `command`，允许 `doc.command.set-content-control-checked`、`doc.command.set-content-control-value`、`doc.command.select-content-control-item` 和 `doc.command.reset-content-control-placeholder`。浮层先发 selection，等待 Vue 更新，再重新捕获输入 session；Ribbon reset 则在真实按钮动作开始时捕获当前 source/session，并调用 Canvas 暴露的 `executeContentControlCommand(request)`。不把选择之前的 generation 用于确认。初次 selection 可以没有输入 token，有 token 时仍核对；有 API 的 command 必须有有效 token。选择、源模型或 host 变化、控件删除、权限拒绝、输入不可用、正文/宿主合成输入、失活和弹层锚点离开可视范围都会取消 pending editor；浮层内部 IME 合成期间保留草稿并禁止确认。确认后由 Canvas 和 Workbench 再检查源模型、宿主、权限和 session，补 `unitId` 后进入项目注册命令。Workbench 提交完成后再检查预期 revision 和重新捕获的 generation；观察者重入改变选区或再提交内容时，不恢复旧请求的选区。`DocumentRibbonContext.selectedContentControl` 新增可选 `resetPlaceholderDisabledReason`，来自共享能力的拒绝原因，不是另一个状态引擎。

属性面板保存读取最新 API 控件，只有用户真正改变的字段才进入 patch。当前值改变但未改动的属性不会被旧表单覆盖；位置/类型或所提交字段已变化会拒绝保存。候选式发布与全模型深克隆增加复制成本；尚无大样本测量，不能称为性能优化或内存达标。

父区导航的内部 helper：

```ts
declare function documentContentControlSelectionForId(
  model: DocumentModel, controlId: string, host?: DocumentAuxiliaryBlockHost,
): DocumentSelection | undefined
declare function documentContentControlParentSelection(
  model: DocumentModel, controlId: string, host?: DocumentAuxiliaryBlockHost, pageAffinity?: number,
): { controlId: string; selection: DocumentSelection } | undefined
```

helper 只返回逻辑点，不把 host 写进 DocumentSelection；调用端在输入会话中保留 host。显式父必须位于同一内容区并真实包含子范围，inline 范围还须位于同一段落；失效 ID、跨内容区、字符中间或越界范围返回 undefined，不向其他候选偷偷回退。无显式父时，同范围导入控件使用保留的 `univerBodySdtOrder`，合法且唯一的来源顺序决定最近父区；缺失或歧义来源只允许严格包含，不猜同范围父关系。选择无内容提交，复用 `onSelection` 与 `applyInputState`；提交后被动读取会话，不为观察者的陈旧/失效状态重新续期。Workbench 已透传 properties 模式，Overlay 据此取消值草稿；本项目保持 Canvas 输入焦点，属性仍由 Ribbon“属性”入口打开。S19 的完整父区属性浮层仍待实现，来源顺序、公开保存重开和浏览器导航仍未运行验收。

普通输入候选接口：

```ts
interface DocumentContentControlEditOptions {
  origin: 'text-input' | 'control-value'
  controlId?: string
  placeholderText?: string           // 仅显式 reset；允许绑定 fallback 的空 prompt
  selection?: DocumentSelection       // prepare 后、正文修改前的逻辑选区
  activeControlId?: string            // 显式 inside affinity，不从非空首尾位置猜测
}
declare function prepareDocumentContentControlTextInputSelection(
  model: DocumentModel, selection: DocumentSelection, options?: { controlId?: string },
): DocumentSelection
declare function synchronizeDocumentContentControlsAfterEdit(
  before: DocumentModel, draft: DocumentModel, options: DocumentContentControlEditOptions,
): DocumentContentControlEditResult
// 返回 changedControlIds / removedTemporaryControlIds / retainedLockedTemporaryControlIds
```

`documentContentControlCommandIsTextInput` 明确分类 insert-text、delete、paste-blocks、table-set-cell-text、table-set-range-text、replace-range 六种普通内容输入；format、属性命令、字段缓存刷新不自动卸壳。普通非空范围首尾插入按 half-open 范围视为外部；显式合法控件 ID 可指定内部插入。空控件必须携带源 selection，避免把全部同位置控制区都当成输入目标。祖先一起增长；临时祖先卸壳后存续子区的身份和未知 metadata 保留。

两种底层范围 transformer 的末尾新增向后兼容 `ContentControlRangeEditOptions = { activeControlId?: string }`：block 变体为第 8 参，body range 变体为第 7 参。自身及祖先获得内部首尾 insertion affinity；完整删除 active 内容保留空范围供 synchronize 判断 persistent / temporary / wrapper lock，单行类型换行仍拒绝。无 ID 保留 half-open 行为，非法 ID / 范围 / 父级关系提前拒绝；已经被普通结构转换移掉的 temporary 也重新检查源内容锁和祖先锁，不能因候选内已无外壳而绕过检查。共享调用端仍需透传同一合法 ID，不能只在最终同步服务传入后补救早拒。

普通日期输入成功反解析时保存 ISO。无效输入保留正文到 `value`，清掉 `dateValue`，把最后有效 ISO 留在 `metadata.contentControlLastKnownDate`；清空日期也保留最后有效值。这不是已观测的 Word 行为，S10 仅提供 Last Known Date 语义依据。严格 ISO 可直接接受，即使配置非 Gregorian 显示；非 Gregorian 反解析、时代和二位年份仍待实现/验收。显式日期命令必须提供 ISO 或空值，不能用任意 raw 文本伪造日期。

复选字体变化计划会先克隆受影响辅助内容区并用已有 `projectDocumentStoryBlocks` 准备 runs / paragraphs / pageFields 兼容投影；所有检查成功后原子更新候选权威 blocks 和投影。主段落、table cell、辅助 host 不维护第二份控件引擎。这里存在额外候选/host 克隆，复制次数与字节尚未测量。

本记录写入时已静态核对：显式 setValue / setChecked、Canvas IME 候选预览和共享普通输入均调用准备/同步服务。`api/document-editor-commands.ts` 已在独立候选中串联 prepare、正文 mutation、control finalize、bindings 与全部变化目标权限；`api/office-studio.ts` 提交该结果选区并使用统一内容历史。`DocumentWorkbench.vue` 在预期 revision/generation 与 host guard 后调用 `documentContentControlSelectionAfterValueEdit(request, currentModel)`，既可选择存续控件也可发布已卸壳 temporary 的可核对 collapsed caret；Canvas 使用结果会话的 focus token。非空边界 inside affinity 和完整删除的合法 active ID 已透传；所有路径仍未运行。

persistent 控件完成内部输入后，其新 caret 可正好位于 endOffset；Workbench 已在 checked commit 后核对返回范围并保留实际存续控制区的 active ID，temporary 已移除则清掉 ID。普通 `onSelection` 清旧 ID，不能从任意新 caret 位于边界就猜内部身份。该连续输入与完整删除后再输入已有浏览器草稿，接线已落盘但未执行。

绑定来源与事务协议：

```ts
interface DocumentContentControlBindingOriginTextEdit {
  startOffset: number
  endOffset: number
  text: string
  tableCell?: { tableId: string; cellId: string; row: number; column: number; order: number; value: string }
}
interface DocumentContentControlBindingSource {
  readonly control: DocumentContentControl // detached snapshot，不保留 DOM/旧候选引用
  readonly key: string
  readonly value: string
}
interface DocumentCustomXmlBindingSession {
  applySources(sources: readonly DocumentContentControlBindingSource[]): readonly DocumentContentControlBindingSource[]
  bindings(): readonly DocumentCustomXmlControlBinding[]
  refresh(): readonly DocumentCustomXmlControlBinding[]
  commit(): void
  dispose(): void
}
```

这些是 feature 内部协议，没有新增公共 index 导出。`originTextEdits` 一旦提供始终校验，即使此次无需恢复已消失的 source。表格 DTO 的 `value` 是真实格内容，`text` 可包含 materialize 段落需要的 LF；用 UTF-16 edit range 重建完整宿主，不依赖重复文本的 longest-prefix diff。已经预先卸壳的格内 temporary source 使用对应 cell 语义值；显式 scalar 命令可传 `sourceControlId/sourceValue`，普通输入可传 finalizer 的 detached removed controls。

有 `customXmlParts` 时，会话按大小写折叠 store ID 找实际部件，并用当前 XPath 1.0 首个匹配节点作为标量目标；单个 leaf text/CDATA 与其唯一父叶元素共用 node key。storeItemID 和 XPath 均非空的绑定才激活；不完整配置保留 dormant，不因为其 cachedResult 声称已更新原生数据源。激活 source 的来源冲突、相互覆盖节点、无效 XML/XPath、缺 store/源 node、后续锁/权限或无效列表值全部拒绝候选。原本未匹配的非 source 保留内容和缓存，不造节点，相关 Office 行为未核实；已匹配后失配的别名仅在本事务保留写前节点。尚无 `customXmlParts` 的 legacy snapshot 只执行严格 raw-key peer 同步和 `dirty:true`，不能宣称已经写 XML；显式配置空部件列表时仍激活的 source 因缺 store 拒绝。constructor/通用 mutate/setter 共用候选验证；XML 或映射字段变化先刷新关联内容，再以同一权限和历史原子提交。

本项目列表保存值权威、显示标签不反推 ID；ISO 日期独立于 mask，checkbox 只接受 `true/1/false/0/空`，保留节点原有 `1` 字符串而不经 peer echo 改为 `true`。S15 的来源 Map 覆盖与宽松布尔 fallback 未照搬，本项目拒绝冲突和非法 scalar，属于可观察差异，尚待真实对照。reset 第三参仍默认 false；仅绑定空值恢复使用 true，按 S15 nullish fallback 保留 `''`，日期/列表 prompt 不被当成 ISO/项值，reset 的实际变化遵守 temporary 与 wrapper lock。

`refreshCustomXml:true` 忽略 UI sources，以替换后的 XML 刷新当前映射；缓存及 XML-only 改动也核对所属段落/story/entity 权限。普通 editor 使用 binder 的精确 `textEdits` 变换原始选区；显式 temporary value 命令保持既有 boolean 签名，snapshot helper 校验完整段落和存续 peer 的实际坐标后恢复 caret。helper 内部第六参 `sourceText?: string` 仅提供 reset 来源实际 prompt，关联 scalar 仍为 `''`。异 key 的 temporary peer 已无最终锚点、交叉或多层级联无法完全重建时不恢复旧焦点；完整精确 trace 通道仍需实现。

数据源扩展的实际签名已静态核对：

```ts
FDocument.getCustomXmlParts(): DocumentCustomXmlPart[]
FDocument.setCustomXmlParts(parts: readonly DocumentCustomXmlPart[], options?: {
  expectedRevision?: number
  expectedHistoryGeneration?: number
}): this
// doc.command.set-custom-xml-parts: { unitId, parts, expectedRevision?, expectedHistoryGeneration? } → boolean
```

setter 默认捕获当前 revision/history generation；getter 先检查查看权限再返回 detached 部件。fluent 返回值不能用作 changed 标志，草稿通过模型版本和内容历史检查实际变更与同值 no-op；没有向浏览器 evaluate 结果返回 Facade 对象。该命令是本项目本地公开扩展，不增加固定版 Univer 的 Ribbon 根入口统计。

<a id="doc-11-content-controls--历史与持久化"></a>

### 历史与持久化

最终业务命令通过 `OfficeStudio` 的文档提交和按文档隔离的内容历史执行，支持 BeforeCommandExecute 取消。普通选区、展开浮层与取消草稿不写内容历史。服务的正文/属性/相邻范围在同一个候选内提交；表格内控件从权威 model 重读 paragraph，不继续使用发布前的旧 table/block 引用。

`FDocument.getSnapshot()` / `save()` 已由主任务改为公开 `UniverDocumentData` 返回值；普通内容控件/custom XML 契约与浏览器草稿使用 `saveModel()` / 重新构造 `OfficeStudio` 验证本地 `DocumentModel` 保存入口。既有 `content-control-parent.contract.test.js` 另有公开 `save()` 后重排 customRanges 再重开的来源顺序草稿，尚未运行。内部快照重开**不是 DOCX 文件往返验证**，也不能代替公开 Body/snapshot 验证。本次主任务另行扩展项目 Rust parser/writer 的 SDT、story 和 note 数据链；本记录不能把这些尚未运行检查和文件样本的在途改动标为已经保真。`rawSdtPr` / `rawSdtEndPr`、未知 metadata、dataBinding 和内容控件范围保留于项目模型，XML 未知语义和跨结构写出仍须用 Office 样本验收。

<a id="doc-11-content-controls--未运行的测试草稿"></a>

### 未运行的测试草稿

| 文件 | 有意义的断言范围 | 状态 |
| --- | --- | --- |
| `packages/office-studio/tests/content-control-presentation.contract.test.js` | 复选字符/字体和相邻范围、补充平面 Unicode、四个预设、wrapper/content/祖先锁、LF/UTF-16、日期名称/字面量/非法参数、列表 CRUD/顺序/当前值删除、combo 自由值、调用者隔离、runtime DTO 原子拒绝、属性冲突和 permissionRules、table cell 真实正文 | 草稿；未运行。 |
| `packages/office-studio/tests/content-control-geometry.contract.test.js` | 换行/空范围/end caret、emoji、同范围嵌套、cell 目标、空/部分裁剪、重复页 affinity、image 几何、hidden/tags 和 Canvas 缩放/滚动 | 草稿；未运行。 |
| `packages/office-studio/tests/content-control-editing.contract.test.js` | temporary/no-op/纯格式、祖先/内容/wrapper 锁和重接、预先删壳不能绕内容锁、完整 placeholder 首输、empty/首尾 inside affinity、两个 planner 的非空边界内部/外部换行与完整删除空壳语义、UTF-16、checkbox glyph/font 及后续非法控件的原子拒绝、Gregorian 反解析/Last Known Date、combo 自由值/下拉拒绝、table cell/range/matrix、body/header/footer/note 隔离和兼容字体投影、跨 host/重复 ID、边界零长实体 | 草稿；未运行。 |
| `packages/office-studio/tests/content-control-interaction.contract.test.js` | table 的 child/parent 完整坐标与 detached 结果、显式父优先/失效不回退、legacy 最小严格包含、同范围显式关系边界、跨段落/host/越界/UTF-16/synthetic story lock 拒绝和 header/note 内 table；reset 支持类型/非空 prompt/已显示占位、内容/祖先/wrapper 锁/权限/宿主；temporary prompt caret 与存续 wrapper-locked 范围；卸壳后带前后正文的 emoji end caret、存续/no-op 范围、周围文字改变拒绝、结果会话复制隔离、no-op/cancel、观察者选择当前光标、陈旧 revision/generation、输入无效、文档/host/disabled/辅助块删除拒绝 | 草稿；未运行。 |
| 既有 `packages/office-studio/tests/content-control-parent.contract.test.js` | 三个同范围导入控件按原始来源顺序导航、显式父权威/失效不回退、缺失/非法/重复来源不猜父、native note 边界严格包含、body/header 来源隔离、header/note table 与 row 选区 pageAffinity、value/properties 焦点 token 区分、公开导入来源校验、公开 `save()` 重排 customRanges 后重开保留父级关系且内容历史不变 | 草稿；本轮仅回读，未运行。 |
| `packages/office-studio/tests/content-control-history.contract.test.js` | 真实 Facade 注册命令与 OfficeStudio CommandExecuted 事件、单事务、撤销重做/内部保存重开、普通 temporary/placeholder/date/combo、same-value revision/savepoint/redo、不合法下拉/取消/段落与 note entity 权限、历史隔离、header/footnote 普通输入及字体兼容投影 | 草稿；未运行，不能用静态接线推断通过。 |
| `packages/office-studio/tests/content-control-command-integration.contract.test.js` | 普通 command prepare/finalize、真实段落/cell 与辅助 host、active ID/边界、temporary 与 placeholder、下拉/锁拒绝、取消和单候选历史 | 草稿；未运行。 |
| `packages/office-studio/tests/content-control-bindings.contract.test.js` | raw key/语义 scalar、六类 host、单历史/内部保存重开、same-value redo、冲突/后续权限回滚、替换与代码源编辑、temporary source、nullish 空 prompt、date/list reset 和最后有效 ISO、图片 reset 后续失败不泄漏恢复；cell/range/matrix 的真实来源、空/对象格/相同 offset 的 DFS 顺序/分隔符/负面 DTO、materialize cell 的字段缓存与 locked 回滚；显式 caret 校验实际存续 peer 显示/坐标 | 草稿；未运行。 |
| `packages/office-studio/tests/document-custom-xml-bindings.browser.test.js` | 浏览器真实 XPath、命名空间/leaf text alias、header/temporary、单历史/内部保存重开、布尔 lexical `1`、空 XML/prompt、无效源/冲突/后续锁/权限/列表回滚、cache-only 权限、值谓词失配/重匹配、不匹配非 source 保留、显式 temporary alias/不同节点显示/清空及 reset 来源 prompt caret、XML-source refresh、fluent setter、revision/history no-op 与 getter 隔离 | 草稿；未运行。已静态核对最终 setter/getter 签名；这里未启动浏览器。 |
| `packages/office-studio/tests/document-content-control-workbench.browser.test.js` | 真实 Workbench + OfficeStudio + antd 复选/日期/列表/组合输入、table 上层选区完整坐标/模型历史不变/header 同范围父 host/焦点恢复/DocumentInputStateChanged 观察者改写保留新 generation；temporary 属性/普通输入/卸壳后继续输入和 emoji caret、Ribbon reset 与同段落 XML alias 的 combo/reset/取消/观察者选区及内容重入/能力状态、persistent 合法内部连续输入/完整删除后再输入、same-value date、完整 placeholder 合成 IME/重复 input 抑制/取消/旧 DOM 节点、普通 header/note 输入、键盘/焦点、弹层过期、观察者重入、权限/属性只读、自定义复选、wrapper lock、classic/grid 明暗主题、内部保存重开；模型同步采用 Vue sync watcher，命令观察使用 CommandExecuted，额外断言 listener errors 为空 | 草稿；未运行。 |
| 既有 `content-controls.contract.test.js`、`content-control-boundaries.contract.test.js` | 修正复选插入会缩为持久化单字符后的 fixture offsets；table 引用从权威模型重读；祖先锁夹具在创建 checkbox 后锁定 | 修改草稿；未运行。 |

实际执行仅有文件读取、搜索、公开规格/工具文档查阅、改动读取和编辑落盘。没有运行测试草稿、类型或构建；没有浏览器、系统剪贴板、Windows 真实输入法、DOCX/Word 样本、两渲染后端或性能证据。

<a id="doc-11-content-controls--剩余缺口与完整目标"></a>

### 剩余缺口与完整目标

- temporary 实际内容编辑、reset、共享普通文本提交、显式卸壳后的可核对 collapsed caret 已接线；复杂多 key/nested、异 key alias peer 同时卸壳及精确 edit trace 仍需实现，完整浏览器/历史闭环未验收。
- 日期、复选、组合和下拉的共享普通输入、value / checked / dateValue / showingPlaceholder / dirty、边界 inside affinity 和合法 active ID 连续输入已有接线；取消/观察者重入、真实 IME 和全部输入路径仍未验证。
- 范围模型已有单段落 UTF-16、完整 block range 和连续 table row range。块/行 richText、repeatingSection/item、group 的结构插入、复制/删除和普通输入约束已落盘；部分跨段选择、跨 cell 控件、独立 whole-cell/whole-table 重复容器、全部结构组合与 Office 样本仍有必须继续处理的边界。新增草稿不表示结构功能已验收。
- “选择上层控件”已接完整 table 点、辅助 host、pageAffinity 和输入版本守卫；导入及公开重开保留 S19 的 customRanges 来源顺序，无 parentId 的同范围导航已按合法且唯一的来源接线。无来源或来源歧义时不猜父关系。properties 模式状态及取消值浮层已有接线，完整父区属性浮层仍未实现；来源契约和 table/header/观察者改写草稿未运行，公开保存重开、滚动定位、焦点与真实浏览器交互未验收。
- docPartObj 的导入部件选择、复用、内置标记和库管理见 [DOC-11 / DOC-22 部件库](DOC-11-controls.md#doc-11-22-native-glossary-2026-11-30)。基础 scalar custom XML 读写、XPath 1.0 aliases、缓存/权限/整批候选同步及独立数据源 getter / fluent setter / 命令已落盘。混合样式和字段的复杂部件、完整 Office 关系和来源保真、多节点重复绑定及跨结构控件仍未验收。
- 内容控件与 native fields、嵌套图片、linked story、权限变更/历史跳转、取消后的焦点等需要真实集成场景；本批草稿的覆盖不代表这些场景已通过。
- 非 Gregorian 日历、地区历法/时代格式、全部 Office 日期格式与真实 Windows 字体/IME 未验收。
- 大量控件的几何扫描、候选复制、header 重复页、图片内存和 XML 主线程任务未测量。XML baseline 是有界主线程平台适配，尚未实现或基准验证 Worker/Rust/WASM 路径；额外遍历、clone、序列化和整段文字重建都不能称为优化。未记录首屏、滚动、编辑、缩放、长任务、Worker/WASM 复制字节/次数、峰值内存等指标，性能状态保持未验收。
- DOCX 读写、Word 文件重开、未知 SDT XML 保真和 Pro 对照演示均未执行。本记录不缩减完整功能范围，不把缺口改成永久禁用、提示消息或展示入口。

<a id="doc-11-content-controls--sdt-custom-checkbox-ribbon"></a>

<a id="doc-11-content-controls--2026-11-27-自定义复选符号的-ribbon-状态"></a>

### 2026-11-27 自定义复选符号的 Ribbon 状态

状态：**未验收**。固定 v1.6.0 的 S3 `docs-sdt-ui/lib/es/index.js` 中 `dn` / `SdtCheckboxStyleMenuFactory` 按 checkedState.value 的大写十六进制匹配四个预设，未匹配时显示 Cross；`En` 将其挂到内容控件 value 组 order 0 / grid r1c1。上游该工厂不比较未选中字符或字体，这仍是明确的实现差异。

本地已有 [contentControlCheckboxStyle](../../packages/office-studio/src/features/document/services/content-control-presentation.ts) 同时识别真实选中/未选中符号与字体，并忽略失配的旧 metadata；自定义字符或字体返回 undefined，属性面板据此显示 Custom。此前 [document-ribbon.ts](../../packages/office-studio/src/components/document/document-ribbon.ts) 再回退 Cross，会把本地真实自定义样式显示成“叉号”；本次仅改这一行，使用 null 值和“自定义”占位，复用 [RibbonItem.vue](../../packages/office-studio/src/platform/ribbon/RibbonItem.vue) 的既有 Ant Select 值/占位协议。四个可执行预设、原属性按钮、显隐/锁条件和所有入口计数不变，没有添加不可执行的 Custom 菜单项。

属性修改、复选切换、一次候选发布、按文档隔离历史及 saveModel 重开继续使用已有命令/模型链路；服务、公开 API、DTO、存储和 Worker/WASM 协议没有增量。[content-control-presentation.contract.test.js](../../packages/office-studio/tests/content-control-presentation.contract.test.js) 已有四种精确字符对与陈旧 preset metadata / 作者字体的真实实现草稿，本次没有新增服务或测试文件。

[document-content-control-workbench.browser.test.js](../../packages/office-studio/tests/document-content-control-workbench.browser.test.js) 的原自定义复选声明改为 classic/light 与 grid/dark 两个计划案例，新增断言复用真实属性表单、Canvas 复选和 Ribbon：保存 `1F7E2` / Segoe UI Emoji 后绘制 🟢，显示“自定义”，Cross 选项未被选中；Escape 取消菜单保留完整模型和内容历史；原撤销/重做及 saveModel / OfficeStudio 重开保留符号、字体和该展示状态。生产改动为 +1/-1 行，原浏览器草稿 +21/-1 行。

仅用 Babel AST 解析计数：HEAD 为 **49 个 test 声明 / 53 个计划案例**，当前为 **49 个声明 / 54 个计划案例 / 0 个运行结果**。新增的是原声明外层展开后的 1 个计划案例，内部场景循环不另计。已回读源码与 diff；统一静态检查由主任务收尾，测试、类型、构建、dev/服务、浏览器、Rust/WASM、Office 文件和基准均后置。真实主题、菜单/焦点/IME 与文件保真仍未验收；本次状态修正不代表 DOC-11 或全部 Pro 功能完成。

<a id="doc-11-content-controls--sdt-date-format-lock-state"></a>

<a id="doc-11-content-controls--2026-11-27-日期格式的编辑与锁状态"></a>

### 2026-11-27 日期格式的编辑与锁状态

状态：**未验收**。按 S3 `En` 的值组顺序核对更换图片 `bn` / `on`（order 1）、日期格式 `mn` / `Zt`（order 2）和恢复占位符 `_n` / `en`（order 3）。图片与占位恢复的现有菜单继续调用本地能力判断、注册命令、候选发布及历史链路，本次没有改变这些入口。`mn` 只对日期控件显示五种格式，没有日期格式禁用判断；`Zt` 有 fullDate 时调用 UpdateSdtValueCommand，无 fullDate 时更新属性。本地菜单的禁用条件是与既有锁契约一致的明确差异，不声称上游菜单已有相同判断。

本次生产增量仅三行：[document-ribbon.ts](../../packages/office-studio/src/components/document/document-ribbon.ts) 的选中控件上下文增加可选 `dateValue`，日期 Select 接入已有 `editingDisabled`，并复用 [DocumentContentControlPanel.vue](../../packages/office-studio/src/components/document/DocumentContentControlPanel.vue) 的“内容锁、非占位、非空日期值”判断；[DocumentWorkbench.vue](../../packages/office-studio/src/components/DocumentWorkbench.vue) 透传真实日期值。菜单在无编辑权限、输入会话停用或组合输入期间禁用；`contentLocked` / `sdtContentLocked` 下的有效日期也禁用。`sdtLocked` / `controlLocked` 仍只保护外壳删除，保留格式属性修改。五个选项、命令 ID、顺序及 grid r1c1 不变，入口计数不变。

占位日期即使保留旧 ISO 值也只改格式属性，不重写占位文字；空值或缺失 `dateValue` 同样保留格式编辑。[content-controls.ts](../../packages/office-studio/src/features/document/services/content-controls.ts) 已在模型入口拒绝非法 ISO 日期值，内部不增加重复校验；[content-control-editing.ts](../../packages/office-studio/src/features/document/services/content-control-editing.ts) 的普通输入遇到未解析文字会保留正文与 value、清除 dateValue。此时菜单允许更新格式属性，不把原文字伪装成有效日期。属性候选、内容锁/祖先锁拒绝、权限、单次历史及 saveModel 重开继续使用原命令与服务；公开 API、领域模型、存储和 Worker/WASM 协议没有改动，仅内部 Ribbon 上下文增加一个字段。

[document-content-control-workbench.browser.test.js](../../packages/office-studio/tests/document-content-control-workbench.browser.test.js) 新增两个声明，分别展开 classic/light 与 grid/dark，共四个计划案例。草稿覆盖 wrapper lock 下真实格式化、Escape 取消、一次历史、撤销/重做、saveModel 重开、两种内容锁与权限禁用、组合输入开始时的禁用和模型历史不变；另一声明覆盖占位符、DatePicker 清空及普通输入未解析文字在内容锁下只改格式属性。这里使用真实 OfficeStudio、Workbench、Ant Select / DatePicker 与 Canvas 输入桥，没有新增 fixture 服务或 Mock 引擎。

仅执行源码与 diff 回读及 Babel AST 计数：本次前为 **49 个声明 / 54 个计划案例**，当前为 **51 个声明 / 58 个计划案例 / 0 个运行结果**；HEAD 为 49 / 53。内部锁场景循环不另计注册案例。统一静态检查仍由主任务收尾；测试、类型、构建、dev/服务、浏览器、Rust/WASM、Office 文件和基准均后置。日期菜单在祖先锁、字段权限及辅助区重入下的全部状态、真实主题/焦点/Windows IME 和 Office 文件保真仍未验收，不能据此标为 DOC-11 完成。

<a id="doc-11-content-controls--sdt-multiline-temporary-edit-state"></a>

<a id="doc-11-content-controls--2026-11-27-多行与临时属性的编辑状态"></a>

### 2026-11-27 多行与临时属性的编辑状态

状态：**未验收**。按 S3 `En` 值组继续核对多行 `hn`（order 4 / grid r1c1）与临时属性 `gn`（order 5 / grid r2c1）。上游前者仅 text 显示，后者仅 text / richText 显示，激活值缺失时均为 false；`Qt` / `$t` 分别切换 text.multiLine / temporary，并经 `qt` 调用 UpdateSdtPropertiesCommand。两工厂没有编辑禁用判断。本地保留类型、激活状态、命令 ID 和布局顺序，增加菜单与既有编辑状态一致的禁用行为，作为明确实现差异记录。

生产只修改 [document-ribbon.ts](../../packages/office-studio/src/components/document/document-ribbon.ts) 的两行，在“允许换行”“编辑后移除”中接入 `disabled: context.editingDisabled`。Workbench 已提供编辑权限、输入会话及组合输入状态，[RibbonItem.vue](../../packages/office-studio/src/platform/ribbon/RibbonItem.vue) 的既有 forward 会拒绝禁用入口。内容锁、外壳锁和属性修改分别沿用原语义：锁定内容不禁止这两个属性更新，禁止删除控件不禁止属性更新，temporary 的属性切换不会立即卸壳。没有新增命令、服务、接口或协议。

两个属性继续通过 [DocumentWorkbench.vue](../../packages/office-studio/src/components/DocumentWorkbench.vue)、Facade update 和 [document-content-control-commands.ts](../../packages/office-studio/src/api/document-content-control-commands.ts) 的单次候选/权限/内容历史事务保存。[content-control-editing.ts](../../packages/office-studio/src/features/document/services/content-control-editing.ts) 的普通输入仍要求 text 的 multiLine=true 才接受换行，temporary 在真实内容变化后卸壳；属性或同值更新保留控件，有外壳锁时实际内容编辑保留 temporary 外壳。本次未修改这些服务行为。

[document-content-control-workbench.browser.test.js](../../packages/office-studio/tests/document-content-control-workbench.browser.test.js) 增加两个声明，分别展开 classic/light 与 grid/dark，共四个计划案例。草稿从真实 Ribbon 按钮切换属性，检查锁定正文不变、激活状态、每次修改单独历史、撤销/重做、saveModel 重开、wrapper lock 下仍可操作及转为 richText 后仅保留 temporary 入口；另一个声明通过真实 BeforeCommandExecute 取消两个切换，检查模型、历史、CommandExecuted 与激活状态不变，并核对权限拒绝和 compositionstart 后两个按钮禁用。此前普通输入卸壳草稿继续保留，未用这次按钮检查代替内容编辑闭环。

本次只执行源码/diff 回读和 Babel AST 计数：前为 **51 个声明 / 58 个计划案例**，当前为 **53 个声明 / 62 个计划案例 / 0 个运行结果**；HEAD 为 49 / 53。生产增量 +2/-2 行，入口计数不变。统一静态检查由主任务在最终冻结状态执行，运行验证继续后置；真实主题/焦点/Windows IME、换行输入、临时控件复杂嵌套及 Office 文件行为仍未验收。

<a id="doc-11-content-controls--sdt-behavior-edit-state-and-lock-alias"></a>

<a id="doc-11-content-controls--2026-11-27-行为组的编辑状态与外壳锁显示"></a>

### 2026-11-27 行为组的编辑状态与外壳锁显示

状态：**未验收**。继续按 S3 `En` 行为组核对外观 `fn`（order 0 / grid r1c1）、锁定 `pn`（1 / r2c1）、属性 `vn`（2 / r1c2）和删除内容控件 `Cn`（3 / r2c2）。`fn` / `pn` 使用三种外观与四种锁状态，并经 `Yt` / `Xt` 调用属性命令；`vn` 打开真实属性对话框；`Cn` 按外壳锁禁用，`nn` 调用 RemoveSdtCommand 后清除选中控件。S4 的公开 SetSelectedSdtAppearanceCommand / SetSelectedSdtLockCommand 类型与此一致，S1 的 SdtLock 只有四种标准值。本地 `controlLocked` 是原有外壳锁别名，不是新增上游选项。

本次仅修改 [document-ribbon.ts](../../packages/office-studio/src/components/document/document-ribbon.ts) 四行：外观和锁定 Select 接入既有 `editingDisabled`，删除按钮在原外壳锁条件上合入该状态；锁定 Select 沿用 [DocumentContentControlPanel.vue](../../packages/office-studio/src/components/document/DocumentContentControlPanel.vue) 的既有显示映射，把 controlLocked 显示为 sdtLocked 对应的“禁止删除控件”。[domain/model.ts](../../packages/office-studio/src/domain/model.ts)、属性校验及外壳锁集合原本均接受该别名；此次不改存储值，不新增第五个菜单选项或兼容服务。属性按钮保留查看能力；编辑权限被拒绝时，原 Form 的 readOnly 继续禁用字段与保存，同时允许取消。

现有 Workbench / Facade 继续使用注册的 update-content-control / remove-content-control 和单次候选、权限及文档历史事务。[content-controls.ts](../../packages/office-studio/src/features/document/services/content-controls.ts) 的 removeDocumentContentControl 只移除控件外壳和允许移除的后代外壳，保留正文；contentLocked 不禁止这种卸壳，sdtLocked / sdtContentLocked / controlLocked 继续拒绝删除。属性锁、内容锁与删除锁没有被合并，也没有新增 API、服务或协议。深层后代外壳锁及全部宿主的删除菜单能力仍需单独核对，不能只凭本轮顶层条件认定完成。

[document-content-control-workbench.browser.test.js](../../packages/office-studio/tests/document-content-control-workbench.browser.test.js) 新增三个声明，各展开 classic/light 与 grid/dark，共六个计划案例。草稿检查别名的真实 Ant Select 选项状态、Escape 不修改模型、属性表单无变更保存和 saveModel 重开保留 controlLocked；权限拒绝时三个修改入口禁用而属性可查看、只读字段/保存及取消，以及 compositionstart 时三个入口禁用且模型历史不变；删除场景检查三种外壳锁下按钮与正文不变、contentLocked 下真实卸壳、一次历史、撤销/重做及内部保存重开。使用原 OfficeStudio/Workbench/Ant 控件和 Canvas 输入桥，没有新增测试 fixture 服务。

本次只执行源码与 diff 回读及 Babel AST 计数：前为 **53 个声明 / 62 个计划案例**，当前为 **56 个声明 / 68 个计划案例 / 0 个运行结果**；HEAD 为 49 / 53。生产增量 +4/-4 行，入口数量、顺序及公开命令不变。最终冻结后由主任务统一静态检查，全部运行验证继续后置。真实主题/弹层/焦点/Windows IME、复杂嵌套/辅助宿主的删除与属性行为，以及 DOCX/Word 保存重开仍未验收。

<a id="doc-11-content-controls--sdt-parent-properties-session"></a>

<a id="doc-11-content-controls--2026-11-30-父控件属性与输入会话"></a>

### 2026-11-30 父控件属性与输入会话

固定版来源 S3 的 `SelectParentSdtOperation` 替换选区、关闭值浮层并把父控件标记为 `properties` 模式。`OpenSelectedSdtPropertiesCommand` 单独打开宽 640 的有遮罩窗口，遮罩点击不会关闭。本地保留两个入口的顺序、适用条件和分工。表格父控件使用真实单元格段落坐标，同范围页眉父控件保留辅助宿主和来源判定。

属性窗在打开时保存控件 ID、文档、宿主、选区、模型版本和输入会话。宿主、控件或选区切换及查看权限丢失会关闭窗口。在同一位置发生版本变更时，草稿进入只读状态。表单校验结束后复核上下文，保存调用原属性命令并携带明确的宿主和版本条件，使用同一文档历史事务。显式取消可清理输入法组合状态，组合期间 Escape 不触发关闭。保存或取消后，Ant Modal 关闭回调按仍有效的输入会话恢复 Canvas 焦点。Ant 窗口的关闭与焦点接口按锁定的本地 1.8.3 声明确认，Context7 提供的上游页面用于查阅接口解释。固定版另有窗口拖动能力，仍待对照。[工作台](../../packages/office-studio/src/components/DocumentWorkbench.vue) · [属性表单](../../packages/office-studio/src/components/document/DocumentContentControlPanel.vue) · [Antdv Next Modal](https://github.com/antdv-next/antdv-next/blob/main/docs/src/pages/components/modal/index.en-US.md)

浏览器草稿扩展了表格和页眉父控件场景，覆盖分别打开窗口、保存到真实父控件、一次历史和焦点恢复。新增版本变化与外部选区切换场景，并扩展组合输入草稿检测 Escape 和显式取消。Vue SFC 解析、`node --check` 和定向 `git diff --check` 已通过。交互、真实 Windows IME、主题和 Office 样本尚待统一验证。[浏览器草稿](../../packages/office-studio/tests/document-content-control-workbench.browser.test.js)

---

<a id="doc-11-native-table-cell-controls-2026-11-30"></a>

<a id="doc-11-native-table-cell-controls-2026-11-30--doc-11-整表单元格内重复与原生单元格控件"></a>

## DOC-11 整表、单元格内重复与原生单元格控件

状态为未验收。固定 Pro 来源 S3 的上下文入口区分 `inline`、`block`、`row`、`cell` 和 `table`，原生物理单元格项目不提供复制及删除。Word 要求 `repeatingSection` 的直接结构成员为 `repeatingSectionItem`，原生单元格级 SDT 对应一个物理单元格。本地以完整块范围支持真实整表和单元格内容重复，同时保留导入的物理单元格外壳。[固定 Pro 来源 S3](DOC-11-controls.md#doc-11-content-controls) · [MS-DOCX repeatingSection](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/b1768ff2-c9fe-4660-86e5-73cd8c94b0a0) · [Word SdtContentCell](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.sdtcontentcell?view=openxml-3.0.1)

- 明确的整表选择使用包含实际表格块的重复节，一个重复项复制一张完整独立的表。复制登记新的表、行、格、块和运行标识，以及相应内容资源。全宽的普通行选择仍沿连续物理行命令。伪造的不完整整表选择会被拒绝。[插入控制器](../../packages/office-studio/src/features/document/controllers/content-control-insertion.ts) · [块复制](../../packages/office-studio/src/features/document/services/repeating-content-control-blocks.ts)
- 单个真实单元格的结构选区可插入重复节。重复项与物理单元格的其他内容轨道隔离，在实际单元格容器内复制或删除块。选区查询按完整格口找实际输入段落，跨不相邻内容容器的范围拒绝应用。[表格实际选区](../../packages/office-studio/src/features/document/model/document-table-selection.ts) · [块复制](../../packages/office-studio/src/features/document/services/repeating-content-control-blocks.ts)
- 从 DOCX 行中的实际 `w:sdtContent/w:tc` 恢复原生单元格级范围。写出校验范围仍覆盖同一格的全部内容，使用原控件属性和父链包裹真实 `w:tc`。普通单元格内块控件继续写在该格的内容层。原生物理单元格项保留固定版的操作约束和现有内容编辑入口。[读入](../../crates/office-parser/src/document_content_controls.rs) · [原生控件写出](../../crates/office-writer/src/docx_content_controls.rs) · [表格写出](../../crates/office-writer/src/docx_table.rs)

通过草稿语法和定向 diff 检查。增加两条命令契约、两条计划浏览器用例和一条 Rust 原生文件草稿，覆盖坐标、结构与标识、历史、真 `w:tc` 外壳及回读。复杂合并续格、无文字锚点的格、Office 编辑重开、Windows IME、渲染及性能仍待统一验证。[契约草稿](../../packages/office-studio/tests/content-control-blocks.contract.test.js) · [浏览器草稿](../../packages/office-studio/tests/document-content-control-workbench.browser.test.js) · [原生文件草稿](../../crates/office-parser/src/document_table_roundtrip_tests.rs)

<a id="doc-11-native-table-cell-controls-2026-11-30--空白合并续格"></a>

#### 空白合并续格

读取真实外壳后，Rust 标记由物理单元格或行内控件实际占用的空段。归一化保留该段和物理行的输入地址，未被控件占用的空白续格继续与合并锚点共用显示。结束于嵌套表的真实单元格在写出时需要尾段，读取完整格范围时识别作者写出的合成尾段标记。新增一条真实 DOCX 和一条模型归一化草稿，覆盖空白续行内 SDT、`w:vMerge`、逻辑空白范围及重新定位。完整复杂对象、Word 独立重开与浏览器操作仍待验收。[原生映射](../../crates/office-parser/src/document_content_controls.rs) · [表格归一化](../../packages/office-studio/src/parser/documentTables.ts) · [契约草稿](../../packages/office-studio/tests/document-table-import.contract.test.js)

<a id="doc-11-native-table-cell-controls-2026-11-30--物理单元格中的复合绘图"></a>

#### 物理单元格中的复合绘图

读取富文本或父结构控件时，按实际块与运行核对 Word 对象。独立图片、行内图片、已水合形状与图表各自使用对应作者。有完整成员在同一控件地址的原生 Word 组只计一个物理对象，缺少成员继续保留精确来源。转存仍由真实 `w:tc` 外壳包裹文字和 WPG。合并续格只有对象时保留对应运行和输入位置，形状编辑使用同一内容权限与控件锁。新增一个模型及命令草稿和一个真实 DOCX 写出重开草稿，覆盖组合成员、锁定拒绝与原生组。标量图片控件仍沿独立图片块的替换流程，跨控件的原生绘图组合和通用 DrawingML 未知对象的独立编辑待补，运行及 Word 客户端验收继续后置。[导入归一化](../../packages/office-studio/src/parser/documentContentControls.ts) · [编辑草稿](../../packages/office-studio/tests/document-native-content-controls.contract.test.js) · [原生文件草稿](../../crates/office-parser/src/document_shapes_roundtrip_tests.rs)

### 2026-12-03 内容控件屏幕描边

状态：**未验收**。固定 v1.6.0 的 S1 `ISdtRangeProperties` 公开 `appearance` / `color`，S3 `fn` / `doc.command.set-selected-sdt-appearance` 提供 `boundingBox`、`tags`、`hidden`。S3 `SdtHighlightRenderController` 的 `_update` 在编辑场景优先高亮当前选中控件，其次是悬停项；`_createTags` 画起止标记，`hidden` 清除高亮。这证明外观是屏幕提示，不是文档内容线；未据此推断 Univer 的像素对齐算法。当时本地仍绘制可见控件的常驻边线，并按片段画框；触发时机已由下节续接。

[内容控件场景](../../packages/office-studio/src/features/document/rendering/content-control-scene.ts) 给矩形边框和起止括边启用既有 `pixelSnap`，由 Canvas2D / WebGPU 统一处理 backing 像素，不提前舍入 CSS 坐标；保持活动态、作者颜色、真实首尾片段、裁剪和命中几何。入口仅在 [DocumentCanvasViewport](../../packages/office-studio/src/components/document/DocumentCanvasViewport.vue) 追加；[打印场景](../../packages/office-studio/src/features/document/printing/document-print-scene.ts) 不调用它。正文制表线、脚尾注分隔线、分栏线、容器边线和作者斜线不属于此提示，未修改。

[契约草稿](../../packages/office-studio/tests/content-control-geometry.contract.test.js) 覆盖 125% 缩放、分数滚动、部分裁剪、跨三行的真实首尾标记、作者色及活动态/非活动态矩形，保留隐藏控件无描边但可命中的检查。只做静态检查；实际 DPR 下两种渲染后端、操作触发时机和打印仍待统一验收。


<a id="doc-11-selected-over-hovered-highlight"></a>

#### 2026-12-03 选中优先、悬停兜底

状态：**已接入，未验收**。固定 S3 `@univerjs-pro/docs-sdt-ui@1.6.0` 的 `lib/types/controllers/sdt-highlight.render-controller.d.ts` 和 `lib/es/index.js` 发行实现：`_update` 先取当前 unit/segment 的显式选中且完整包含的范围，否则按有效选区起点取内层控件，再尝试 popup service 报告的悬停控件；若胜出的控件为 `hidden` 则清空，不回退。`boundingBox` 有区间浅色填充／边框，`tags` 仅起止标记；选中和悬停的描边透明度分别为 0.85/0.48，区间填充为 0.06/0.035。源码/缓存与固定版本见 [S1–S3](#doc-11-content-controls)。

- [画布入口](../../packages/office-studio/src/components/document/DocumentCanvasViewport.vue) 和 [屏幕提示绘制](../../packages/office-studio/src/features/document/rendering/content-control-scene.ts) 不再给未选中、未悬停的控件绘制常驻边线。指针离开、取消、切换宿主和卸载清理悬停；滚动、缩放与重新排版使用当前几何再命中，不缓存旧片段。同一页眉页脚重复渲染时，提示按交互页定位。框形仍按可见物理片段及其 clip 绘制，而不是用全范围外接大框跨列或跨页；主题色、原作者色及物理像素吸附保留。
- 区间提示与可编辑目标分开：[屏幕选中解析](../../packages/office-studio/src/features/document/services/content-controls.ts) 可以按范围起点选中内层；明确选中的父控件仍优先。`hidden` 仍保留[原命中几何](../../packages/office-studio/src/features/document/layout/content-control-geometry.ts)，没有改变编辑、锁、值承载、打印或内容历史。悬停时的值下拉触发器（上游 `_createTrigger`）不在本次描边修改中；现有值入口、Popup 及其权限校验维持原状。底层 Canvas 后端、模型数据和常规／上下文根入口增量均为 0。
- [契约草稿](../../packages/office-studio/tests/content-control-geometry.contract.test.js) 覆盖闲置、悬停、选中优先、隐藏选中不回退、重复 story 的页亲和、嵌套反向选区、剪裁与打印隔离；[浏览器草稿](../../packages/office-studio/tests/document-content-control-workbench.browser.test.js) 读取实际 Canvas2D 画笔调用并核对选区、指针离开和历史未变。实际 Canvas2D 与 WebGPU、真实 DPR 像素和 PDF/打印均未执行验收。

<a id="doc-11-hover-value-trigger-2026-12-03"></a>

#### 2026-12-03 悬停值触发器交接复核

状态：**已接入，未验收**。续接线程 `01a23bae-db76-78a1-85c4-cd60faa5aad0` 时复核当前 `28d1ef9`，确认前子任务的值触发器已随该提交落盘；上一节“悬停值触发器不在本次修改中”只描述之前的描边批次。本节补交接证据，不把既有实现计作本轮新增能力。

固定 S3 `lib/es/index.js` 的 `SdtHighlightRenderController._update/_createTrigger` 与 `SdtPopupService`：选中范围优先于悬停；胜出范围为 `date`、`dropDownList`、`comboBox` 且内容未锁时，沿范围边界生成日历/下拉按钮，指针进入 anchor 后维持悬停，点击才打开值编辑。`hidden` 不显示按钮。这里是上下文浮层，常规与上下文 Ribbon 根数增量均为 0。

- [DocumentCanvasViewport.vue](../../packages/office-studio/src/components/document/DocumentCanvasViewport.vue) 的 `contentControlValueTarget`、`contentControlHoverAt` 与 `setContentControlAnchorHovered`，按当前权威几何、物理页及 host 选一个目标；选区拖动、IME、绘图手势、失活时清理。离开画布到旁边 Ant 按钮允许 180ms 过渡，按钮悬停取消清理；滚动/缩放/排版变化重新命中。
- [documentContentControlValueAnchor](../../packages/office-studio/src/features/document/layout/content-control-geometry.ts) 从被选物理页的可见片段生成一个 24px 按钮，并在视口右缘移到左边或夹紧。与固定实现按范围高度生成按钮存在尺寸差异；没有越过裁剪选另一个隐藏页的片段。该几何不写内容模型或历史。
- [DocumentContentControlOverlay.vue](../../packages/office-studio/src/components/document/DocumentContentControlOverlay.vue) 使用既有 Ant Button/Popover/Form/DatePicker/Select/AutoComplete、统一 token 和原值命令。点击先选择准确的 host/page 并重新捕获输入 generation；悬停转选中保持同一 Popover，`Alt+ArrowDown` 可打开当前选中值，Escape/取消恢复合法焦点。提交仍走共享内容权限、控件锁和文档历史；source/host/selection/权限改变即取消旧草稿。
- 已有[几何草稿](../../packages/office-studio/tests/content-control-geometry.contract.test.js)和[工作台草稿](../../packages/office-studio/tests/document-content-control-workbench.browser.test.js)覆盖唯一胜出按钮、跨按钮间隙、隐藏/锁/拖选、键盘打开、共享页眉第二物理页提交及历史。当前未执行；真实 Windows IME、主题/动画/焦点、Canvas2D/WebGPU 和 Office 组合仍未验收。

<a id="doc-11-hover-value-trigger-validation-2026-12-03"></a>

#### 2026-12-03 本批定向浏览器验收记录

四 WASM 匹配生成且主任务发出统一运行信号后，使用实际 MS Edge / Playwright、Vue 工作台与 Ant 控件执行 **6 项，全部通过，exit 0**：[docs-control-browser-final.log](../../test-results/final-batch-2026-12-03/docs-control-browser-final.log)。执行范围为 DatePicker 的 Dayjs/ISO/格式化文字及单历史、内容锁、唯一值按钮的 hover→selected 转换、跨按钮间隙、Escape/取消/键盘 `Alt+ArrowDown`、隐藏控件/拖选，以及第二物理页 header 共享值的真实命令提交。另一个场景明确关闭 WebGPU，观察真实 Canvas2D driver 的 fillRect 画笔调用，确认 idle 无常驻墨线、选中优先、当前物理点重新进入后的 hover fallback、hidden 不回退和历史不变。该场景证明 Canvas2D 实际画笔路径，不宣称完成所有 DPR 像素或双后端比较。

本轮类型检查发现 Canvas 对 overlay ref 只声明 `cancelInteraction`，已补齐组件原本实际 expose 的 `openSelectedValue(): boolean`；没有新增值命令或 UI 根入口。首次浏览器失败对应草稿未等物理 layout、reload 后未建立真实输入会话及 Ant Select 的隐藏 a11y option 与可见文字重复匹配，已改为等待真实坐标/输入状态、准确选择可见 option 内容。input session 切换会清理旧 hover owner，测试在当前物理点重新进入后验证 fallback，不沿用失效坐标。第二轮只剩该重入预期，最终 6/6 完整覆盖修复后的同一场景；保留前两轮日志，不用旧结果覆盖。

该文件共 77 条声明，日志中其余 71 条为本次名称筛选未执行，不计本批运行覆盖。DOC-11 全组状态不提升；真实 Windows IME、完整主题/RTL/DPR/动画、WebGPU 同场景、打印/PDF 与 Office 独立读写矩阵继续未验收。
