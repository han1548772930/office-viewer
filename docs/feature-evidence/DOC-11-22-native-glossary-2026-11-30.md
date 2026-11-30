# DOC-11 / DOC-22 Word 文档部件库

状态为未验收。本批在既有内容控件属性窗口中加入按库和类别选择部件，沿注册命令、内容锁和文档历史写入正文。顶部入口、顺序和数量沿用固定版清点。固定 Univer v1.6.0 的 `ISdtRangeProperties.docPart` 公开 gallery、category 和 unique，`docs-sdt-ui` 的控件定义使用 Quick Parts、General 和 false，当前发行窗口提供这三项属性。部件选择和原生库往返参考 WordprocessingML 规格。[固定核心类型](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/core/src/types/interfaces/i-document-data.ts) · [固定 Pro 发行来源 S3](DOC-11-content-controls.md) · [SdtContentDocPartObject](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.sdtcontentdocpartobject?view=openxml-3.0.1)

- 从真实 DOCX 主文档卷的关系找到 `glossaryDocument`，共同的 OPC 依赖闭包保留原始 XML、隐式样式资源及内外部关系。解析层用实际部件内容和原所属关系解析可编辑段落和表格，纯占位部件留在原生资源中。规范化后保存部件 ID、名称、库、类别、说明和内容块供选择。[Rust 导入](../../crates/office-parser/src/document_glossary.rs) · [模型归一化](../../packages/office-studio/src/parser/documentNormalizer.ts) · [Word GlossaryDocument](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.glossarydocument?view=openxml-3.0.1)
- 属性窗使用 Ant Select，过滤当前库及类别。应用时核对控件、库条目及权限，沿同一文档事务复用富内容粘贴和控件属性 mutation。单段部件保留原控件真实文本范围，多块部件使用完整块范围，完整段落控件可升级为块范围。一次保存可同时应用部件及草稿属性，沿原文档历史撤销、重做。[属性表单](../../packages/office-studio/src/components/document/DocumentContentControlPanel.vue) · [部件服务](../../packages/office-studio/src/features/document/services/document-glossary.ts) · [统一命令](../../packages/office-studio/src/api/document-content-control-commands.ts)
- 原生读写区分 `w:docPartObj` 与 `w:docPartList`。原始部件库在 DOCX 中以实际 Word part 写出，关系目标随包名重绑，内部关系 ID 保留。按 Word 的 `docPartUnique` 定义将属性标为“内置部件”，同一部件可复用于多个控件。[SDT 导入](../../crates/office-parser/src/document_content_controls.rs) · [Word 部件写出](../../crates/office-writer/src/docx_glossary.rs) · [DocPartUnique](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.docpartunique?view=openxml-3.0.1)

通过定向 Rust 语法格式化、Vue SFC 解析、TypeScript 只读语法检查、`node --check` 和 `git diff --check`。增加两条 Rust 草稿，覆盖真实 OPC 寻址、部件内容、水合原生类型、二次写出和错误来源。增加一条命令和一条浏览器草稿，覆盖库过滤、带样式插入、内容锁、复用、历史、焦点和内部重开。统一运行、Word 编辑回写和大样本性能仍待验证。[Rust 草稿](../../crates/office-parser/src/document_glossary_roundtrip_tests.rs) · [命令草稿](../../packages/office-studio/tests/content-control-command-integration.contract.test.mjs) · [浏览器草稿](../../packages/office-studio/tests/document-content-control-workbench.browser.test.mjs)

## 当前内容归档与库管理

属性窗提供保存当前控件内容为部件、重命名和删除。保存时检查实际内容的查看与复制权限，在同一文档历史登记独立块和运行标识。重命名及删除分别更新本地库条目，撤销恢复该条目，后续应用点仍从实际内容读取。应用多块部件到行内控件时，先在同一候选中用现有段落编辑命令隔离控件段落，再切换到完整块范围和复用粘贴命令，周围的文字继续保留。[属性表单](../../packages/office-studio/src/components/document/DocumentContentControlPanel.vue) · [部件服务](../../packages/office-studio/src/features/document/services/document-glossary.ts)

库编辑后，DOCX 出口在实际 glossary XML 中重命名或移除当前原生条目，用当前文档写出器将作者段落和表格生成真实 `w:docPartBody`。原始部件根的编辑使用实际位置索引，原权限、移除历史和未知本机条目保留在相应来源。作者库名称按 Word 的 `DocPartGalleryValues` 映射；控件的 gallery 过滤仍保留公开字符串属性。[原生写出](../../crates/office-writer/src/docx_glossary.rs) · [Word Gallery 枚举](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.docpartgalleryvalues?view=openxml-3.0.1)

额外增加一条 Rust 草稿、两条命令草稿和一条浏览器草稿，覆盖实际作者表格、原生条目重命名/移除、历史和部分 Unicode 段落。定向语法和 diff 检查通过。整表、单元格内重复和物理外壳另有独立证据。[Rust 草稿](../../crates/office-parser/src/document_glossary_roundtrip_tests.rs) · [命令草稿](../../packages/office-studio/tests/content-control-command-integration.contract.test.mjs) · [浏览器草稿](../../packages/office-studio/tests/document-content-control-workbench.browser.test.mjs) · [整表和原生单元格范围](DOC-11-native-table-cell-controls-2026-11-30.md)

## 独立样式、编号与域

- 混合库按现有部件的实际 OPC 样式和编号内容保留原 ID，另给冲突的作者样式、编号、抽象编号及图片编号分配 ID。作者 XML 中的样式继承、编号引用和图片关系同步更新。关系别名指向原生成的实际图片部件，保留每个库自己的图片标记。含独立样式的图库为作者段落分配显式的主文档默认样式；仅重命名或删除原生条目时仍复用原资源。[样式与编号合并](../../crates/office-writer/src/docx_glossary_resources.rs) · [Office 部件库关系](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.packaging.glossarydocumentpart?view=openxml-3.0.1)
- 读回部件时使用实际库关系解析段落样式、主题和列表定义。部件份数、正文列表及同一部件的各次插入使用独立的列表身份，每次插入内部仍按原有列表分组。整段列表留在部件块内，部分段落捕获沿选中的富文本写入，保持原内容控件的权限及历史。[解析](../../crates/office-parser/src/document_glossary.rs) · [模型归一化](../../packages/office-studio/src/parser/documentNormalizer.ts) · [粘贴时的编号](../../packages/office-studio/src/features/document/services/document-block-paste.ts)
- 原生域复用正文的逻辑文本范围、字段指令和缓存提取。作者库与正文复用字段身份映射，分别从真实 `w:docPartBody` 和正文段落取值，保留 UTF-16 范围和域锁。[取值](../../crates/office-parser/src/document_text_fields.rs) · [字段计划](../../crates/office-writer/src/docx_text_fields.rs)

增加两条 Rust 草稿和一条命令草稿，覆盖冲突样式和编号、原生条目二次保存、独立插入列表及原生/作者域锁与 UTF-16 结果范围。模板级图库、独立主题的跨目录继承、浮动对象及复杂结构字段继续待补。Office 独立重开、浏览器交互和大文件性能待运行验收。[Rust 草稿](../../crates/office-parser/src/document_glossary_roundtrip_tests.rs) · [命令草稿](../../packages/office-studio/tests/content-control-command-integration.contract.test.mjs)

### 继承资源和条件域

- 图库缺少样式、编号或主题时，按正文的实际 OPC 关系读取，并将实际资源闭包保留为图库依赖。删改正文列表后，原有部件的编号及媒体依赖随图库写出。原始图库主题与作者文档主题不同时，写出保留原始图库主题，并为作者条目和作用到它的样式、编号写入实际主题字体、着色和边框颜色。字体采用拉丁、东亚及复杂文字槽，结合已声明的脚本或直接字体。未知或复杂 DrawingML 主题叠加、非默认颜色方案映射及模板库继续留待实现。[图库关系](../../crates/office-parser/src/document_glossary.rs) · [主题属性解析](../../crates/office-writer/src/docx_glossary_theme.rs)
- 图库中没有可见缓存的嵌套指令保留在外层原生域代码中，外层 IF 等域继续提供自己的真实结果范围。保存当前可见结果时核对嵌套边界及外层文字，回写原有内层域。指令区带可见缓存、跨段指令与需要重新绑定书签目标的嵌套指令仍有缺口。新增三条原生文件草稿，覆盖源编号独立保存、异主题原生域和同一条件域结果编辑。[原生域解析](../../crates/office-parser/src/document_text_fields.rs) · [域写出](../../crates/office-writer/src/docx_text_fields.rs) · [原生文件草稿](../../crates/office-parser/src/document_glossary_roundtrip_tests.rs)
