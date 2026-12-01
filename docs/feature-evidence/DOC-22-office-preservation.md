# Docs 原生表格、编号、XML 与旧快照恢复

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [DOC-03 / 22 旧内部快照的 Rust 逐栏水合与真实打开入口](#doc-03-22-legacy-snapshot-open-2026-11-29)
- [DOC-11 / DOC-22：原生内容控件与自定义 XML 数据源](#doc-22-native-custom-xml)
- [DOC-05 / DOC-22 原生编号资源映射](#doc-22-native-numbering-resources)
- [DOC-06 / DOC-22 原生表格读写与来源保留](#doc-22-native-tables)

<a id="doc-03-22-legacy-snapshot-open-2026-11-29"></a>

<a id="doc-03-22-legacy-snapshot-open-2026-11-29--doc-03--22-旧内部快照的-rust-逐栏水合与真实打开入口"></a>

## DOC-03 / 22 旧内部快照的 Rust 逐栏水合与真实打开入口

日期：2026-11-29。状态：**开发中、未验收**。续接[连续节均衡与导出迁移批](DOC-03-columns-pagination.md#doc-03-12-14-22-column-balance-source-migration-2026-11-29)，本批补该文明确登记的“旧内部快照打开时尚无 Rust 来源水合”。全部 65 组仍未验收；测试、类型检查、前端构建、Cargo/WASM、dev、浏览器、Office 与性能均后置。

固定 Univer v1.6.0 `eaf4cfa04fabdbcfc922c692f3450459f8a29546` 的 `ISectionColumnProperties`、`section.ts::_fitColumnProperties`、既有 Docs 清点与命令依据沿用[逐栏批](DOC-03-columns-pagination.md#doc-03-12-22-explicit-section-columns-2026-11-29)。本批不增加 Ribbon 根或商业 SDK；`.office.json` 为本项目内部快照入口，不冒称是 DOCX 转换或 Univer 的私有快照格式。

<a id="doc-03-22-legacy-snapshot-open-2026-11-29--断点与共享-rust-边界"></a>

### 断点与共享 Rust 边界

现有 `OfficeStudio` constructor / `createDocument` → `documentFromInput` → `normalizeDocument` 是同步模型入口，现有 parser Worker 只调用 `parse_office`。因此旧快照即使保留原生非等宽 XML，仍可能只携带旧等宽 `columnCount/gap`，Canvas 在导出前一直缺少真正逐栏字段；前批只在 writer owned 候选修复它，没有修真实打开路径。

现在迁移策略集中到 [office-io-common/document_section_migration.rs](../../crates/office-io-common/src/document_section_migration.rs)。其 typed native-reader 回调返回 count/gap/逐栏定义/完整 cols 来源，策略负责精确旧 flag、版本、唯一 marker、当前作者值与 typed baseline、一致性预算及多节原子发布。writer 的 [docx_section_legacy_geometry.rs](../../crates/office-writer/src/docx_section_legacy_geometry.rs) 变成现有 XML 适配器；parser 的 [document_snapshot.rs](../../crates/office-parser/src/document_snapshot.rs) 复用真实 `document_section_geometry::read`。没有两份迁移权威或前端 XML 解析。

parser 直接解析输入 JSON 的 owned `Value`，仅补可证明的 section setup、来源和已解决标志；保留当前 blocks/runs、comments、notes、权限、媒体、原生来源等其它快照数据。正文不经过 DOCX 写出再重读，不由旧来源恢复旧文本。旧标志仍仅为日志中实际核实的 `explicitSectionColumnWidths` / `implicitSectionColumnGap`；unknown flag、缺 explicit width、未映射 Word 内容、来源版本错误和冲突作者设置保持显式失败。

<a id="doc-03-22-legacy-snapshot-open-2026-11-29--新增异步接口与生命周期"></a>

### 新增异步接口与生命周期

Rust 新增 `normalize_document_snapshot(Uint8Array, TaskControl)` Promise 导出，结果 `{ context, normalization: { snapshot, migratedSections }, transfer }`。控制与计量沿用统一协议 2、`kind=parse`；没有新 task kind 或另一套 envelope 版本。`wasm-bindgen-futures` 宏任务让出、共享 `serde-wasm-bindgen` DTO、`js-sys` 字节输入、`web-sys` Worker 平台和内存别名拒绝均走现有 bridge。

[document-snapshot.worker.ts](../../packages/office-studio/src/parser/document-snapshot.worker.ts) 与 [document-snapshot-preparation.ts](../../packages/office-studio/src/features/document/services/document-snapshot-preparation.ts) 提供独立的有界单 Worker 通道，覆盖 request/unit/revision、预算、旧产物缺接口、完整结果和复制统计检查、读取/计算超时、AbortSignal、替代任务、owner current 判断、错误与结构化进度。取消同步 Rust 内核时真正 terminate Worker，丢弃晚结果；未声称其同步 JSON/XML 内核可在调用内部接收取消消息。

新增公开入口：

- `OfficeStudio.createDocumentAsync(input, makeCurrent, options)` / `FOffice.createDocumentAsync(input, options)`：完成 Rust 准备和当前性检查后，才调用原同步创建事务。取消、dispose、重复 ID、来源错误不发布部分文档、DocCreated 或历史。
- [createOfficeStudioAsync](../../packages/office-studio/src/api/office-studio-async.ts)：在 constructor 前恢复初始旧快照；普通 `new OfficeStudio` 和 `createDocument` 对完整快照继续同步。
- `prepareDocumentSnapshotInput`：只检查 typed 旧标志和当前字段是否缺失来分派 Rust；完整逐栏或当前来源 capsule 表达作者意图时不擅自重解析或冻结等宽选择。
- `openDocumentSnapshotFile`：内部 `.office.json` 字节直接送 Rust；文件读取在分配 Worker 前可取消、超时并校验 size/预算，完整任务耗时包含读文件。快照恢复后进入原 content model/history 管道，派生水合不伪造内容撤销记录。

只有确需来源恢复的旧内部快照，同步入口抛 `DOCUMENT_SNAPSHOT_PREPARATION_REQUIRED` 并明确指向异步入口；不会先发布等宽画布再异步替换内容，也没有把普通 `createDocument` 改成 Promise。实际 async 接口仍需按公开 Facade 的长期 API 目录另行核实，本批清楚标记为本项目新增准备能力。

`OfficeStudio` 的独立 document creation controllers 在 dispose 时全部 abort。准备回调执行后再次验证 alive/current；原模型与输入始终分离。文件导入由 [parserStore.ts](../../packages/office-studio/src/stores/parserStore.ts) 根据 `.office.json` 路径分派，结果保持 `ImportedOfficeModel` 的 task provenance 在持久模型之外；现有 EditorStore 执行替换、active unit、干净 history 和来源通知。生产 Docs Ant Upload 和应用壳 Ant Upload 均增加该后缀；Canvas 控件、输入桥和 ConfigProvider 不新增替代实现。

<a id="doc-03-22-legacy-snapshot-open-2026-11-29--内存和兼容边界"></a>

### 内存和兼容边界

API 模型输入同步 JSON 编码为独立 UTF-8 buffer，捕获完整源数据后才让出；文件输入直接读取独立 buffer。Worker 使用 transferable 转入缓冲区，Rust 有一次入站线性内存复制、一次 JSON parse，输出走结构化 DTO/structured message。WASM `transfer.inputCopies/inputBytes/jsonConversions` 只统计该边界；主线程 clone/JSON.stringify/TextEncoder、浏览器 structured clone 和 heap 峰值尚未实测。`outputBytes=0` 表示没有二进制出站 buffer，另记 `structuredResultMessages=1`，不能解释为结果没有大小或整条链路零拷贝。

`ParserWasmModule` 现在必须暴露新端点，旧产物明确 `WASM_API_MISSING`，不探测后回退 JavaScript XML。统一验证时必须重建 parser/WASM 和匹配前端；本批没有生成新产物。为实际浏览器绑定草稿增加 parser 的 wasm32 dev dependency `wasm-bindgen-test=0.3.80`，与项目 bridge/compute 的版本一致；依赖解析、lock 更新与编译全部按后置安排执行，未手工改锁文件。

<a id="doc-03-22-legacy-snapshot-open-2026-11-29--草稿与检查"></a>

### 草稿与检查

本批新增 **21 个测试声明，运行 0**；浏览器的 1 个参数化声明按 API/file 展开两例，共 22 例。前批 7 个 writer 迁移草稿继续覆盖共享策略，未重复增加计数。

| 文件 | 新增 | 场景 |
| --- | ---: | --- |
| [document_snapshot_tests.rs](../../crates/office-parser/src/document_snapshot_tests.rs) | 8 | 当前正文/资源、gap 缺省、baseline、当前作者意图、Strict/foreign、拒绝/无迁移、真实 DOCX 重开、同一共享夹具 |
| [document_snapshot_worker.rs](../../crates/office-parser/tests/document_snapshot_worker.rs) | 4 | 实际 Worker Promise/DTO、复制统计、协议/task kind、WASM 自身 memory view 拒绝、入站预算 |
| [document-snapshot-open.contract.test.js](../../packages/office-studio/tests/document-snapshot-open.contract.test.js) | 8 | 同步/异步分派、创建发布与 history、factory/重开、cancel/dispose、stale/unit/copy、读文件 deadline、预算/旧产物、superseded/晚结果 |
| [document-section-layout.browser.test.js](../../packages/office-studio/tests/document-section-layout.browser.test.js) | 1（文件共 31） | 真 WASM 恢复、Ant Upload→生产 import、Canvas 实际栏位/输入、历史、公开重开 |

[共享旧快照](../../tests/fixtures/docs/legacy-section-snapshot.json) 同时用于 Rust、TS 和浏览器，原 body 保留，目标逐栏为 100/240 px，第一栏后间距 20 px；mock Worker 契约只验证前端编排，不伪装成 Rust 或 Office 验收。既有协议草稿的 parser mock 增加新必需端点，原错误版本预期保持。

最终只读静态覆盖本批 31 文件，错误 0：10 个 Rust 文件使用只读 rustfmt 解析，13 个 TS/mjs、2 个 SFC 脚本/模板和 1 段浏览器内嵌脚本解析；732 个本地 import/export、77 个 Rust 模块路径（4 显式/73 默认）、2 个 Rust 夹具引用、1 个新 Worker 路径和 63 个文档相对链接存在。JSON 夹具、Cargo TOML、文本及 `git diff --check` 通过，仅既有 LF/CRLF 提示。测试、类型、构建、真实 Worker/Canvas、Office 与性能仍未运行。没有新增原生可替换表单控件，也没有因为缺产物将目标降为仅同步或仅等宽。

<a id="doc-03-22-legacy-snapshot-open-2026-11-29--剩余工作"></a>

### 剩余工作

本批补齐的是旧内部快照的 Rust 来源恢复及真实打开入口，仍需统一验证新旧快照、后续编辑意图、跨节共享来源、损坏/超大 JSON、取消/替代/销毁竞态、真实 Windows IME/主题、两渲染后端、Office 与性能/内存。未知来源、缺宽和冲突仍按原规则拒绝；没有推断出尚未知的 Office 尺寸。

复杂对象/现代 column group/表格参与的异宽均衡、全局最优均衡、writer 按真实物理栏分页投影、共享 story 动态几何等前批缺口继续保留；完整范围不缩减。

---

<a id="doc-22-native-custom-xml"></a>

<a id="doc-22-native-custom-xml--doc-11--doc-22原生内容控件与自定义-xml-数据源"></a>

## DOC-11 / DOC-22：原生内容控件与自定义 XML 数据源

核对日期：2026-11-25。基线为 Univer v1.6.0，固定提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。状态：开发中、未验收；用户要求先实现后统一测试，本批未执行测试、类型检查、构建、Rust/WASM、浏览器或基准。

<a id="doc-22-native-custom-xml--固定来源与可观察契约"></a>

### 固定来源与可观察契约

- `E:/rust_test/univer/packages/core/src/docs/sdt-binding.ts` 的 `getSdtBindingKey`：只有非空 `storeItemID` 与 `xpath` 同时存在才激活数据绑定。
- `E:/rust_test/univer/packages/core/src/docs/__tests__/sdt-binding.spec.ts`：单独 store、单独 XPath、空配置是休眠绑定，不应按激活绑定要求其数据源存在。
- `E:/rust_test/univer/packages/core/src/types/interfaces/i-document-data.ts`：SDT 属性、XML 数据源和绑定配置与文档内容属于同一持久模型。十类控件入口、父子控件、锁与 UI 来源见 [DOC-11 清单](DOC-11-controls.md#doc-11-content-controls)。
- 本地固定 `duke-pages 0.6.0/src/parse/paragraph.rs`、`src/model.rs::FormFieldRunNode` 只给出简化 SDT 投影；原始 `sourceXml` 不等于本项目已接入全部控件属性和结构范围。
- WordprocessingML 的 `w:sdtPr/w:dataBinding`、`w:sdtContent`、`w15:repeatingSection`、`w15:repeatingSectionItem` 及 OPC customXml 关系是本项目原生适配目标；Pro 内部实现未公开，不能将本地算法写成上游实现事实。

<a id="doc-22-native-custom-xml--已落盘的数据链"></a>

### 已落盘的数据链

- 领域 `DocumentCustomXmlPart` 保存 Unicode XML、真实 part/store 身份、properties、关系、相关二进制 part、UTF-8/UTF-16 编码和 BOM。共享 Rust `document_custom_xml` 校验 OPC 名称、内容类型、关系图、缺资源、URI 别名歧义和有界资源。
- Parser 从真实 DOCX ZIP 读取数据源及依赖；writer 按项目 OPC 资源图写回。共享关系、循环相关资源、非规范 ZIP 名与 URI 关系名分别处理，不将业务 XML 误认为本项目 sidecar。
- 构造、create、XML source setter、binding setter 与普通候选事务接入资源/绑定校验。激活绑定刷新同一 store/XPath 的控件；候选失败不发布局部文本、资源、历史或字数更新。
- XML 编辑和内容控件命令复用权限、父级内容锁、输入会话守卫与文档内容历史。source getter 返回隔离副本；快照只保留一份权威 `customXmlParts`。
- 休眠配置按已提供字段校验类型和长度；只有激活绑定才要求明确数据源匹配，并写原生 `w:dataBinding`。这与“已配置即激活”不同，不能把空 XPath 当作错误绑定。
- 共享 namespace-aware XML reader 的保留树 admission budget 为 64 MiB，另有 16 MiB 输入、节点与深度上限。记录的是估算收费，不是实测 heap、性能优化或全链路零拷贝证据。

<a id="doc-22-native-custom-xml--本批测试草稿"></a>

### 本批测试草稿

- `packages/office-studio/tests/document-custom-xml.contract.test.js`
- `packages/office-studio/tests/document-custom-xml-bindings.browser.test.js`
- `packages/office-studio/tests/document-custom-xml-candidate.browser.test.js`
- `crates/office-io-common/src/document_custom_xml_tests.rs`
- `crates/office-parser/src/document_custom_xml_roundtrip_tests.rs`
- `crates/office-writer/src/docx_custom_xml_tests.rs`

草稿覆盖 namespace/XPath、休眠配置、候选原子性、权限/锁、getter 隔离、历史/快照、真实 ZIP 资源图、编码/BOM 与 writer→parser reopen。全部未执行，不能作为浏览器或文件互操作通过的证据。

<a id="doc-22-native-custom-xml--尚未闭合的边界"></a>

### 尚未闭合的边界

- 原生 SDT 完整 DTO、UTF-16 文本宿主映射、跨段/单元格/表格控件和真实 row SDT 正在接线；仅 XML 数据源重开不证明绑定控件重开。
- 文档打开时目前验证资源和绑定，尚未自动刷新绑定文本。部分 setter/common commit 路径可能重复解析，未测端到端成本。
- 休眠绑定现在保留于项目 JSON 快照；未输出原生 `w:dataBinding`，尚无专用 DOCX 保真 sidecar，不宣称 Office 重开保留。
- external custom XML store 获取策略、非 OPC 相对 XML/schemaLocation 引用迁移、XML 1.1 与浏览器一致性、复杂富文本/图片绑定细项仍需补齐。
- 原生图形/表格/控件属性与 namespace 的完整 Office 行为、独立 Office 样本重开、大样本内存/取消/传输和 IME/主题/焦点均未验收。

后续统一验证需分别核对解析、编辑、撤销重做、JSON 保存重开、真实 DOCX 导出及独立重导入；测试通过与全部功能目录覆盖是两项独立要求。

---

<a id="doc-22-native-numbering-resources"></a>

<a id="doc-22-native-numbering-resources--doc-05--doc-22-原生编号资源映射"></a>

## DOC-05 / DOC-22 原生编号资源映射

更新：2026-11-24。状态：开发中，未验收。此记录描述源码已落盘的资源适配，不把测试草稿、依赖声明或接口当作文件保真验收。

固定参考：Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。`E:\rust_test\univer\packages\docs-ui\src\commands\commands\list.command.ts` 的 `ListOperationCommand` / `ChangeListTypeCommand` 使用选区 `segmentId`、`getSelfOrHeaderFooterModel()` 和 `getRichTextEditPath()`，将列表操作写入对应正文或页眉页脚 segment 的统一 rich-text mutation。参考命令是 `doc.command.list-operation` / `doc.command.change-list-type`，不是全篇字符串替换。Pro 增强列表仍按 [DOC-05 清单列表记录](DOC-05-checklist.md) 和固定公开规格继续展开。

本项目列表与序列求值仍使用既有文档模型和 `docx_numbering.rs`；此次新增的是 Office 原生来源的资源依赖映射。原生表格条件样式、页眉页脚段落及样式继承中的 `numPr` 不再因编号依赖直接拒绝写出。

<a id="doc-22-native-numbering-resources--来源与边界"></a>

### 来源与边界

`officeSource.numbering` 保存实际 `partName/xml/relationshipsXml/resources`；媒体包含规范包路径、内容类型与标准 Base64。DOCX 读取编号所在 part 及其真实媒体字节，外部图片链接保留关系，读取过程不获取远程资源。DOC 复用 Duke 为同一模型生成的 `OoxmlPackage`；其 Word 编号资源属于合成适配，不能宣称是原始 DOC XML。ODT 原始来源不允许冒充原生 Word 编号。

共用适配位于 [document_numbering_source.rs](../../crates/office-io-common/src/document_numbering_source.rs)，解析位于 [parser 编号来源](../../crates/office-parser/src/document_numbering_source.rs)，写出位于 [writer 编号 registry](../../crates/office-writer/src/docx_source_numbering.rs)、[依赖图](../../crates/office-writer/src/docx_source_numbering_dependencies.rs) 和 [媒体映射](../../crates/office-writer/src/docx_source_numbering_media.rs)。前端验证在 [documentOfficeSource.ts](../../packages/office-studio/src/parser/documentOfficeSource.ts)。新增 Base64 依赖的锁文件由最终依赖解析正常生成，未手改。

写出先预留当前列表生成的 num、abstractNum、numPicBullet 与 VML ID，再按使用者可达依赖导入源资源；样式、实例、抽象、图片项目符号、pStyle/rStyle、styleLink/numStyleLink、级别覆盖和主题引用使用同一个 registry。编号 0 是抑制标记，不要求源编号。styleLink/pStyle/样式 numPr 的合法关联回链与真正的 numStyleLink 委托循环分开处理；basedOn 与委托循环拒绝，来源对象保留。

媒体使用独立输出路径；重复引用同一源媒体只写一次，关系 ID 和 VML shape/type/spid 避让。styles、numbering、theme 的最终打包推迟到所有当前消费者准备完成后，避免后准备的表格样式落在已经打包的资源之外。

单 XML 和单媒体各限 16 MiB，编号 XML、关系与媒体合计限 32 MiB，媒体项限 1024。路径、重复媒体、未知字段、Base64 填充及字节预算在 Rust 和 TypeScript 边界拒绝；读取失败保留可读取的 XML/资源并记录 resourceErrors。Base64 编码/解码与 OPC 输出存在必要复制，此链路不称为零拷贝。

<a id="doc-22-native-numbering-resources--尚未执行的验证"></a>

### 尚未执行的验证

- common 草稿覆盖关系路径、规范 Base64、重复媒体和未知字段。
- writer 草稿覆盖 ID 冲突、条件表样式和 story 共用实例、级别覆盖、合法回链、继承的 numStyleLink 委托、图片关系/直接 src、默认 VML 图片类型、缺失媒体、循环和编号抑制。
- parser ZIP 草稿覆盖非默认 owner 路径、内部真实字节、外部链接以及缺失资源诊断；[DOCX 草稿](../../crates/office-parser/src/document_numbering_roundtrip_tests.rs) 覆盖表格条件样式与页眉段落共用编号、打包媒体及 Duke 重开。
- [TypeScript 草稿](../../packages/office-studio/tests/document-numbering-model.contract.test.js) 覆盖来源保留、编辑/历史/内部重开、预算与非法输入。

按用户要求以上草稿未运行；测试、类型、前端和 Rust/WASM 构建、浏览器、Office 独立打开及真实性能测量都留待统一验证。资源图不是完整 OOXML schema 验证器，重复必需子节点、复杂 DrawingML/VML/扩展及原生 Office 可观察效果仍待核实。页眉页脚和注释真实块树、表格/控件/字段跨 host 写出继续接线，不能由此次编号适配推断所有列表或所有 story 已完成。

---

<a id="doc-22-native-tables"></a>

<a id="doc-22-native-tables--doc-06--doc-22-原生表格读写与来源保留"></a>

## DOC-06 / DOC-22 原生表格读写与来源保留

2026-11-29 第十三批续接见[表格跨内容区与结构后代](DOC-06-tables.md#doc-06-13-22-table-host-facade-2026-11-29)，其中原生新增 3 条 DOCX writer → Duke parser 草稿覆盖 14 辅助表格和外部 header 改动隔离，运行 0；完整 Office/浏览器/性能继续未验收。

更新：2026-11-24。开发中，**未验收**。本批按用户要求先实现、后统一验证；只读取源码、修改实现和编写测试草稿，未执行测试、类型检查、构建、Rust/WASM 检查、浏览器、dev 或基准。

<a id="doc-22-native-tables--来源与责任边界"></a>

### 来源与责任边界

- 固定 Univer：`E:\rust_test\univer`，v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。Docs 表格与 Pro 入口、分组、命令及公开 Facade 依据见 [DOC-06 入口清单](DOC-06-tables.md#doc-06-enhanced-tables)。所有 Docs / Sheets Pro 能力继续在范围内。
- 公开对照：[Docs 表格](https://docs.univer.ai/zh-CN/guides/docs/features/table)、[Office 转换规则](../UNIVER_REFERENCE_RULES.md#12-exchange-office-互操作对照入口)。转换由本项目 `duke-pages` → parser DTO → 领域模型 → `office-writer` 实现，不依赖 Univer Server、Exchange 或商业 SDK。
- 当前解析依赖 `duke-pages 0.6.0`；本地 `src/parse/table.rs` 解析 `gridSpan` / `vMerge`、解析行格样式，`src/structured.rs` 提取逻辑列与正文。其 `indexed_cell_property_tokens` 只保留 `hMerge`，没有折叠旧式横向合并，本项目补独立适配。
- 计算/格式算法位于 Rust 读写层和独立领域模块，Vue / `antdv-next` 负责可替换 UI。界面、IME、Canvas、权限、历史与富文本粘贴验收由 DOC-06 对应证据记录；此文不将 IO 代码等同于整组产品完成。

<a id="doc-22-native-tables--已写入的实现"></a>

### 已写入的实现

- `crates/office-io-common/src/document_table_source.rs`、`chart_xml.rs`：有预算的 namespace-aware XML、原生表格/拓扑 signature、作者 source entry 校验。
- `crates/office-parser/src/document_block_extraction.rs`：在真实 Duke 提取路径临时锚定空段、不可见字符和仅对象段，返回前移除内部 bookmark，保留稳定正文位置。
- `crates/office-parser/src/document_table_sidecar.rs`、`document_table_merges.rs`：实际物理行、嵌套表、表/行/格原生属性与 namespace 上下文；作者来源身份核对；旧式 `hMerge` 的逻辑格与正文归一化。
- `packages/office-studio/src/parser/documentTables.ts`、`documentNormalizer.ts`：compact anchor grid、真实列宽/行高、表头、列类型与下拉选项、原生属性 baseline 和来源 metadata；非法跨度、重叠、空洞及越界显式拒绝。
- `crates/office-writer/src/docx_table{,_styles}.rs`、`docx_source_tables.rs`：一个网格驱动原生表格、合并、物理续行与嵌套表；CSS px → twips，真实列宽及父格可用宽度；表/行/格样式、条件表格样式、theme 和 style ID 冲突重映射。
- 编号、正文字段、notes 和 controls 递归消费表格真实正文容器；`docx_field_topology.rs` 维护跨容器字段的安全边界。文档输入 session 已接入模型替换后的结构范围与稳定段落 ID 重新定位。

<a id="doc-22-native-tables--协议来源与重新保存"></a>

### 协议、来源与重新保存

- `columnIndex` 表示逻辑列；`TextTarget.col` 表示该行 `cells` 的存储索引。完全被跨行合并覆盖的物理行保留 `cells: []`，不创建假格、不夹取跨度。
- 作者扩展位于 `customXml/office-tables.xml`，namespace 为 `urn:office-studio:document-tables:1`；`ov:key`、tableId、native signature 与 topology signature 共同核对身份。文本变化保留作者设置，几何/样式变化使用当前 native，拓扑变化只保留显式 stale provenance。
- 属性与 signature 使用 namespace + local name，完整 expanded attributes 参与签名；同名扩展属性不能冒充 Word 属性。`hMerge` 已纳入 topology signature。
- 非空跨行续格使用 `style.nativeContinuationContent[offset] = { version: 1, ownerCellId, rowId, colSpan, blocks, source }`。以稳定 `rowId` 定位，offset 只作映射位置；当前 native 正文重建来源，旧 sidecar 不会复活被外部删除的文字。writer 的 `content_groups()` 按物理行/逻辑列顺序供正文、字段、编号、notes 和 controls 共用。
- 旧式同一行 `hMerge restart/continue` 折叠为一个逻辑 `columnSpan`，正文按成员顺序并入 owner，保留每段 ID 与 source refs。按折叠后的完整列区间重新核对 `vMerge`，一次物理行只增加一次 rowspan；孤立续格、非连续成员与不匹配的纵向区间拒绝。
- 原始横向成员的属性、resolved style、cell ID 与 block ID 保留为 `nativeProperties.sourceHorizontalMerge`，领域层将其保存在 `style.nativeHorizontalMergeSource` 的物理行来源记录中。它只作 provenance，不决定当前网格或恢复旧文字，也不进入正 offset 的纵向续格协议。
- 横向归一化后的 `tcW` / `tcBorders` 通过 `rewriteProperties` 重写，`gridSpan` 和 `vMerge` 由实际领域网格写出；不继续使用首成员的窄宽度。标准现代 `gridSpan` 表达替代 legacy `hMerge`，原始成员属性仍保留。

<a id="doc-22-native-tables--预算与测试草稿"></a>

### 预算与测试草稿

- writer：10,000 物理行、512 逻辑列、整篇 1,000,000 grid slots、32 层、10,000 表；作者 metadata 共 16 MiB。归一化与 legacy merge adapter 也核对各自逻辑网格预算。预算存在不代表峰值内存或大样本性能已达标。
- 测试草稿：`crates/office-parser/src/document_table_roundtrip_tests.rs`、`document_table_merges.rs`；`crates/office-writer/src/docx_table_tests.rs`、`docx_source_tables_tests.rs`；`packages/office-studio/tests/document-table-import.contract.test.js`。
- 草稿覆盖真实 writer → Duke parser、覆盖行/嵌套表、来源身份与外部改动、namespace 冒名、续格正文/字段/列表、legacy 横纵合并、原始段落顺序、成员 provenance 和再次写出宽度。全部未运行；独立 Office 重开、浏览器编辑/撤销重做和 IME 尚未验证。
- XML/metadata 树转换和正文拼接会产生必要的对象/文本分配；没有整条链路零拷贝或性能优化达标的声明。复制字节、Worker/WASM 峰值内存及同数据集前后对照留待统一基准。

<a id="doc-22-native-tables--剩余差异与未核实项"></a>

### 剩余差异与未核实项

- 原生 table/paragraph style 的 `numPr` 仍需导入原 numbering 资源并重映射 ID；当前明确拒绝 `DOCX_TABLE_STYLE_NUMBERING_UNMAPPED`，不能把拒绝路径标为支持完成。
- `gridBefore/gridAfter` 不规则行、零/塌缩列、零 exact height、tracked row/cell/property revisions 与样式编号仍须补齐。
- legacy 横向成员不一致的纵向状态、分段边框和复杂原生样本的 Office 可观察效果尚未核实；当前矩形区间规则及现代 span 输出需要实际文件验证。
- story 的完整 table blocks、跨 story 复杂 SDT/字段/批注/编号相交与富文本粘贴等编辑闭环继续由 Docs 模块实现；此批不能代替这些能力验收。
- 无真实大样本、浏览器或 Office 样本验证，DOC-06、DOC-22 和整个工作台保持未验收。
