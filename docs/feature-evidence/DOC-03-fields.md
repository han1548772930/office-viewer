# Docs 原生字段、指令包与显示锁

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [DOC-03/22：原生字段锁与平坦故事区自动显示](#doc-03-22-native-field-display-locks-2026-11-29)
- [Docs 原生跨段域指令与嵌套代码](#doc-03-22-native-instruction-packets-2026-11-30)
- [DOC-22 正文原生字段与段落来源保留](#doc-22-native-fields)

<a id="doc-03-22-native-field-display-locks-2026-11-29"></a>

<a id="doc-03-22-native-field-display-locks-2026-11-29--doc-0322原生字段锁与平坦故事区自动显示"></a>

## DOC-03/22：原生字段锁与平坦故事区自动显示

日期：2026-11-29。状态：**生产链路已接通，未验收；新增 8 条草稿声明 / 13 个展开用例，运行 0。**

接续[结构化故事区字段显示](DOC-13-code-layout.md#doc-03-13-22-code-field-display-2026-11-29)。已有页眉页脚入口、命令和 FIELD 模型沿该专项的固定 v1.6.0 来源，不新增 Ribbon/上下文入口或 UI 控件；全部 65 组未验收及完整 Pro 范围保留。本批冻结后不开始下一批。

<a id="doc-03-22-native-field-display-locks-2026-11-29--行为来源与选择"></a>

### 行为来源与选择

Microsoft [Field.Locked](https://learn.microsoft.com/en-us/office/vba/api/word.field.locked) 明确锁定字段不能更新其结果；[FieldChar.FieldLock](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.fieldchar.fieldlock?view=openxml-3.0.1) 将 `w:fldLock` 定义为字段不应重新计算。原生字段锁与 SDT contentLocked 是不同属性，不能用内容控件锁冻结实时页码，也不能忽略实际原生字段锁。

固定 Univer [header-footer-field.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/engine-render/src/components/docs/layout/header-footer-field.ts) 已核实按页面派生数值及格式，但其该函数没有读取 native locked/nested 属性。本项目本批依据 Word 的公开语义补原生缓存保护，明确记录这一行为差异；没有将静态源码阅读当成真实 Word 打开/保存验收。

此前本项目结构化 header/footer 已使用 `documentFieldAutomaticRefreshBlocked`，而平坦 story 的字符串和 Canvas 均直接调用不检查该状态的数值解析器，导致相同 native locked PAGE 在不同宿主显示不同结果。

<a id="doc-03-22-native-field-display-locks-2026-11-29--生产改动"></a>

### 生产改动

- 新 [document-field-refresh.ts](../../packages/office-studio/src/features/document/model/document-field-refresh.ts) 承载原有 native flag、锁、嵌套来源和自动刷新判定。它只接收可序列化属性，不依赖 DOM、故事区或整篇字段拓扑。
- [document-text-fields.ts](../../packages/office-studio/src/features/document/model/document-text-fields.ts) 复用同一实现并保留原名称重导出；已有命令、字段刷新、结构化布局和锁能力判断的调用合同保持。显式布尔 false 仍覆盖 immutable source 的标志；实际 retained nestedFields 不能仅靠清除一个可选标志变为安全。
- [document-page-field-result.ts](../../packages/office-studio/src/features/document/model/document-page-field-result.ts) 对数值自动显示先应用同一判定。原生锁/嵌套阻止时返回原缓存；未阻止时继续使用真实 page/count 与有序格式 switch。输入允许已有锁/嵌套/source 字段，不改领域模型。
- 因 [story-rendering.ts](../../packages/office-studio/src/features/document/services/story-rendering.ts) 与 [section-header-footer.ts](../../packages/office-studio/src/features/document/services/section-header-footer.ts) 共用此解析器，平坦字符串、实际多运行 Canvas、输入对象范围与结构化故事区保持相同保护。缓存的字体、颜色、链接、UTF-16 范围、源数据和内容历史不因派生显示变化而改写。

SDT 内容锁仍按既有独立权限/锁服务处理：未锁定的数值字段继续实时显示；原生 locked 或 retained nested 来源才阻止这里的自动结果替换。没有 UI 控件、命令 ID、domain/model.ts、公共 index/DTO、Worker/WASM 或依赖修改。

<a id="doc-03-22-native-field-display-locks-2026-11-29--草稿与静态检查"></a>

### 草稿与静态检查

| 文件 | 新增声明 / 展开 | 覆盖 |
| --- | ---: | --- |
| [document-story-field-results.contract.test.js](../../packages/office-studio/tests/document-story-field-results.contract.test.js) | 4 / 9 | 六种 native lock/nested 来源在字符串、运行与 Canvas 中保缓存；锁定结果的混合格式/输入对象；显式 false 的来源覆盖；SDT 内容锁与原生字段锁分离 |
| [document-structured-workbench.browser.test.js](../../packages/office-studio/tests/document-structured-workbench.browser.test.js) | 2 / 2（文件现 54 / 56） | 实际注册 set-section-header-footer 命令解锁、单历史/撤销重做、内部保存及 Office 重开恢复 live 页码；保持锁定的真实 Office 重开场景 |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 2 / 2（文件现 25） | 真正 `w:fldLock`、缓存与指令写出/重开；外部修改真实 header XML 解锁后使用当前原生标志 |

新增草稿均未运行。只读静态收尾覆盖本批 8 个修改文件：5 份 TS/mjs、1 份 Rust、2 份证据；5 段脚本与 1 段浏览器内嵌模块语法、47 处本地 import/export、Rust 解析、1 处测试模块注册、17 个相对文档链接及空白/diff 均无错误，仅既有 LF/CRLF 提示。没有执行测试、类型、构建、dev、浏览器、Office 或性能。

<a id="doc-03-22-native-field-display-locks-2026-11-29--仍需继续"></a>

### 仍需继续

多级嵌套和跨段字段、所有数字/语言格式、num/list 停站、隐含 leader、复杂内联对象与分页/避让、RTL/shaping 的缺口沿前批继续。本批只补自动显示一致性，没有声称已提供全部字段锁 UI 或完整字段编辑器。

实际 Office/LibreOffice、两渲染后端、跨页/栏编辑、打印、Windows IME/焦点/主题和大样本性能/内存未运行。八批累计新增 **134 条草稿声明 / 159 个展开用例，运行 0**；累计计数不替代任何功能组验收。

---

<a id="doc-03-22-native-instruction-packets-2026-11-30"></a>

<a id="doc-03-22-native-instruction-packets-2026-11-30--docs-原生跨段域指令与嵌套代码"></a>

## Docs 原生跨段域指令与嵌套代码

日期：2026-11-30。状态：实现及测试草稿落盘，未验收。

固定版来源继续使用 `univer@eaf4cfa04fabdbcfc922c692f3450459f8a29546` 的 `packages/engine-render/src/components/docs/layout/header-footer-field.ts`、`packages/core/src/docs/data-model/document-data-model.ts` 以及既有 DOC-03/DOC-22 域范围证据。OOXML 指令、缓存和分隔符是本项目解析/写出链路中的文件保真契约，不能由普通文本或静态页码替代；本项没有新增 Ribbon 根。

当前 reader 已把真实 `fldChar`、`instrText`、嵌套 `fldSimple` 和隐藏缓存归档到 instructionPacket。此次补齐下游：packet 锚点跟随导入归一化、原生编号/注释引用投影、文本编辑、整块复制及只复制结果范围的剪贴板裁剪；代码段被普通可见文本打断时，将完整代码迁移到结果起点，保留新输入文字。无效来源、逆序、代理对拆分和跨段可见内容均显式拒绝。

真实 DOCX writer 使用相同段落与累计注释引用坐标重建 begin、多个代码片段、可选 separate 及 end。代码可以跨空段，隐藏嵌套缓存不进入可编辑正文。嵌套与普通代码共用原始样式及命名空间恢复；父与嵌套指令中的书签目标都由包级名称映射更新。拓扑检查使用真实 begin 位置，防止合法结果范围掩盖物理代码交叉。无分隔符的域允许空结果，不能接受伪造的非空缓存。

实现：[packet 模型](../../packages/office-studio/src/features/document/model/document-field-instruction-packet.ts)、[范围与编辑](../../packages/office-studio/src/features/document/model/document-text-fields.ts)、[剪贴板裁剪](../../packages/office-studio/src/features/document/services/document-clipboard-ranges.ts)、[导入投影](../../packages/office-studio/src/parser/documentTextProjection.ts)、[代码写出](../../crates/office-writer/src/docx_native_field_code.rs)、[域计划](../../crates/office-writer/src/docx_text_fields.rs)、[物理拓扑](../../crates/office-writer/src/docx_field_topology.rs)。内部快照保留原代码和来源，原生写出不依赖侧载应用 JSON 来代替 Word 域。

新增 6 条 [TS 草稿](../../packages/office-studio/tests/document-field-instruction-packet.contract.test.js)及 3 条 [Rust 往返草稿](../../crates/office-parser/src/document_text_fields_roundtrip_tests.rs)，覆盖跨段、隐藏嵌套缓存、锁、稳定身份、Unicode 编辑、复制/裁剪及拒绝错误坐标。仅做只读 TS/SFC 语法和 diff 检查，并按项目规范格式化所改 Rust 文件；未执行测试、类型、构建、浏览器、实际 Office 或性能基准。真实 DOC/DOCX 上传、复杂对象关系的代码片段和独立 Office 重分页仍须统一验证。

---

<a id="doc-22-native-fields"></a>

<a id="doc-22-native-fields--doc-22-正文原生字段与段落来源保留"></a>

## DOC-22 正文原生字段与段落来源保留

更新：2026-11-24。状态：实现中，**未验收**。本批只静态阅读与修改代码、编写测试草稿；没有执行测试、类型检查、构建、Rust/WASM、浏览器或文件重开。用户要求先完成实现，再统一验证。

固定参考为 `E:/rust_test/univer` 的 v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。`packages/core/src/types/interfaces/i-document-data.ts` 中的 `IFieldRangeProperties` 区分指令、结果、锁定、指令文本样式和 `instructionParts`；`IFieldCustomRange` 允许结果内嵌套字段。`packages/docs-toc/src/commands/table-of-contents.command.ts` 的生成/更新路径保存 TOC 外层和 PAGEREF 内层，并按范围更新。本项目使用段落 ID 与半开 UTF-16 偏移表达可见结果，使用原生 DOCX 字段边界写出，不复用 Univer 内部数据流哨兵。

| 文件 | 本批实际变化 |
| --- | --- |
| [document_block_extraction.rs](../../crates/office-parser/src/document_block_extraction.rs) | 在真实 duke-pages 提取前为可能被过滤的正文/表格空段落加临时书签，提取后从源模型和输出移除。扫描正文、对象内容及其他 story 的真实书签名称，避免移除原有同名前缀书签。 |
| [parser.rs](../../crates/office-parser/src/parser.rs) | 正文解析调用该适配，再走已有 sidecar 和原生字段恢复；仍使用真实 duke-pages 解析模型。 |
| [document_text_fields.rs](../../crates/office-parser/src/document_text_fields.rs) | 保留字段身份、指令 XML、锁定、结果范围和 `parentFieldId`，新增原 XML 开始顺序 `beginSequence`。当前 runs 是导出结果的权威来源，导入 `cachedResult` 仅是来源缓存。 |
| [docx_field_topology.rs](../../crates/office-writer/src/docx_field_topology.rs) | 按显式父身份构建字段树。`null` 是显式根，缺少父来源才推断几何嵌套；检查悬空、自引用、循环、包含范围和兄弟交叉。父子可以为空或拥有相同范围。嵌套上限为 512，迭代遍历避免递归栈耗尽。 |
| [docx_text_fields.rs](../../crates/office-writer/src/docx_text_fields.rs) | 以字段树的 DFS 顺序生成同优先级开/关事件，保留父开→空子→父关、首尾空子与等范围父子。相邻根先关后开。结果语言使用实际树深度。 |
| [document_text_fields_roundtrip_tests.rs](../../crates/office-parser/src/document_text_fields_roundtrip_tests.rs) | 新草稿覆盖无书签空字段、跨空段结果、空/等范围父子、首尾空子、相邻空根和无效父图的实际 DOCX 导出/重开。 |

duke-pages 的本机版本为 0.6.0；具体依据是 `C:/Users/15487/.cargo/registry/src/index.crates.io-1949cf8c6b5b557f/duke-pages-0.6.0/src/structured.rs::without_empty_blocks`、`has_paragraph_content` 与 `model.rs::ParagraphBookmark`。依赖会过滤不可见正文并扁平化仅对象段落，因此本项目在提取边界保留可寻址段落，而不是在导入后凭字段偏移补造文本。

Docs TOC 的结构重建同时修复旧 PAGEREF 的显式父身份，生成页码归属当前 TOC 外层；详见 [DOC-04](DOC-04-outline-toc.md#doc-04-table-of-contents)。这些事务与 Rust 写出仍待统一集成验证。

剩余缺口：指令区内的嵌套字段及被依赖投影进正文的隐藏代码文本当前仍保留来源并明确拒绝不安全导出，尚未完成与 `instructionParts` 等价的编辑/投影/写出闭环；其他 story 的空段适配、字段与复杂 SDT/批注/编号/对象相交、原生 Office 独立重开及大样本性能仍未验收。本文不表示 DOC-22 或完整工作台功能已经完成。
