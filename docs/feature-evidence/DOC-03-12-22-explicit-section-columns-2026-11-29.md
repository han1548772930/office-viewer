# DOC-03 / 12 / 22 非等宽节栏与原生缺省间距

日期：2026-11-29。状态：**开发中、未验收**。续接[实际宿主几何批](DOC-14-22-native-structure-widths-2026-11-29.md)，覆盖节栏而非现代块级 column group。测试、类型检查、构建、Cargo/WASM、dev、浏览器、Office 和性能仍按用户要求后置；全部 65 组保持未验收。

## 固定依据

Univer v1.6.0 固定提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`，只读检出 `E:\rust_test\univer`：

- `packages/core/src/types/interfaces/i-document-data.ts` 的 `ISectionColumnProperties` / `ISectionBreakBase.columnProperties` 原本就定义逐栏 `width`、`paddingEnd`（CSS px）。本批补本项目丢失的逐栏定义，不将其描述为上游缺少功能。
- `packages/engine-render/src/components/docs/layout/model/section.ts::_fitColumnProperties`：宽度总和超宿主时按比例缩宽并清空间距；宽度能放下但间距超预算时只按比例缩间距；余宽不自动填满，最后一栏间距不参与布局。与现代块级 2–5 栏的 ratio/minWidth/stack/shrink 算法分开。
- 入口沿用既有 Docs 清点的“分节设置”上下文项、`sidebar.operation.doc-section-setting-panel` 和 `doc.command.set-section-setup`。未增加 Ribbon 根入口或复制命令/历史。侧栏增加 Ant 等宽开关与逐栏宽度/间距字段，保持原来的节选择、页设置和权限入口。

Office 依据为 ECMA [标准页](https://ecma-international.org/publications-and-standards/standards/ecma-376/)、[2016 第五版 Part 1 原始包](https://ecma-international.org/wp-content/uploads/ECMA-376-1_5th_edition_december_2016.zip) 中实际读取的 `wml.xsd`，以及 Microsoft [Columns](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.columns?view=openxml-3.0.1) / [Word 列定义说明](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/ef7027d4-e05d-473b-8777-dcc2aee91935)。原始摘录与下载地址缓存于 [section-columns.json](../../.research.local/ecma-376-2016/section-columns.json)。

| 原生字段 | 本批核实的语义 |
| --- | --- |
| `CT_Columns@space` | XSD 缺省 720 twips，即 48 CSS px；不再按未知值拒绝 |
| `CT_Column@space` | XSD 缺省 0；与全局 space 分开读取 |
| `CT_Column@w` | 可选，但无缺省宽度；缺失不能制造尺寸 |
| `CT_Columns@num` | XSD 缺省 1；非等宽时以真正 col 元素数确定栏数 |
| `CT_Columns/col` | XSD 上限 45；本地节栏 count 从旧 12 扩展为 45 |
| `equalWidth` | Word 缺省 true；等宽时子 col 的宽度不活动但保留来源 |

原始 ZIP SHA256：`9d0bcad9cf06054785b03762fcfadbf6bab7e54a5f9d69434e34b7fd464d4129`；XSD SHA256：`44fc2233c5df2cfbe0b3b50e7024bd8412ec99dfe7176313ef58845fdec5498d`。这是静态格式依据，不是运行 Office 的验收。

## 模型、命令与 Canvas

领域 `DocumentSectionSetup` 和可选 native geometry DTO 增加 `columnProperties?: Array<{ width; paddingEnd }>`、`columnSource?: { version: 1; xml: string }`。Rust DTO 为 `DocumentSectionColumnPayload`。沿用 geometry version 1 的可选扩展，没有新 Worker/WASM envelope、导出函数或 bulk-buffer 协议。

唯一前端几何 helper [document-section-columns.ts](../../packages/office-studio/src/features/document/model/document-section-columns.ts) 校验 1–45 个定义、正栏宽、非负间距和有限预算，并按固定源码拟合。[document-settings.ts](../../packages/office-studio/src/features/document/services/document-settings.ts) 的 effective setup 提供实际 `columns`；模型保留作者请求尺寸，派生布局不反写源数组。普通本地新建等宽 gap 仍为 18 px；Office 缺省值由 reader 显式填入 48 px。

`applyDocumentSectionSetupPatch` 复制调用者数组。传逐栏数组时同步 count；明确只传 count/gap 表达切回等宽，清除旧数组。仅修改页边距或尺寸继续保留逐栏作者设置；其他节的定义不被清除。命令、权限、文档隔离的历史、内部保存、公开保存和重开复用既有事务。

[document-section-flow.ts](../../packages/office-studio/src/features/document/layout/document-section-flow.ts) 使用每一栏真实的 x/width 换行和换栏；页 frame 可以覆盖独立等宽或逐栏几何，现代 column-group 的一栏 fork 不继承正文节栏。尾注/分隔辅助段使用整段宽度。脚注 columnCount=0 的普通及跨页分隔故事两条流继承实际逐栏数组，初始化 scoped flow 也保留该数组，避免用不活动的全局 gap 错误构造等宽栏。明确脚注列数仍沿用现有独立等宽覆盖行为。

公开 body [document-body-section.ts](../../packages/office-studio/src/api/document-body-section.ts) 保留真正逐栏宽度、全部间距和每项未知属性。`officeStudio.sectionColumnsMode` 区分本地生成的 equal / explicit，避免等宽公开重开被固定成绝对尺寸；`sectionColumnSource` 只保存属性 XML。切等宽会重算公开逐栏描述，不能因旧 count/gap 相同而继续暴露旧非等宽宽度。

[DocumentSectionSettingsPanel.vue](../../packages/office-studio/src/components/document/DocumentSectionSettingsPanel.vue) 使用 Ant Form/FormItem、Switch、InputNumber 和 Alert。draft/props 深复制，逐栏输入过滤 null/string/非有限数值；反馈由 Ant token 驱动，未增加原生表单桥。现有 Canvas/IME 输入桥和统一 ConfigProvider 继续复用，主题、真实 Windows IME 和焦点结果仍未运行验证。

## 原生读写与作者尺寸保留

[document_section_geometry.rs](../../crates/office-parser/src/document_section_geometry.rs) 根据当前实际 namespace/属性读取 non-equal col，支持 Strict 和前缀别名，排除同名 foreign 元素/属性；保留 namespace 完整的当前 `<w:cols>` 属性 capsule。缺失或非正 col 宽度保留原 XML 并登记 `missingExplicitSectionColumnWidth`；无当前可用宽度则不猜测。来源出现未映射的 Word 正文子节点时登记 `unmappedNativeSectionColumnContent`。writer 对这些来源继续拒绝，不能用近似等宽结果覆盖。

[docx_section_geometry.rs](../../crates/office-writer/src/docx_section_geometry.rs) 的 Plan 使用同一拟合数学，输出真正的 `<w:cols w:equalWidth="0"><w:col w:w="…" w:space="…"/>…</w:cols>`。保留未知 root/col 属性、外来扩展子节点和 dormant 等宽子定义，仅改受管理的当前值；验证完整来源 XML 后再进入导出，不把缺 width 的定义写为零或一 twip。最后 gap 在 Canvas 中不占空间，但原请求保留于模型和 native 属性。

只有请求尺寸确实需要拟合时，写出属性 namespace `urn:office-studio:section-columns:1` 的 `author` JSON：`{ version:1, hostTwips, native:[[widthTwips,spaceTwips],…], columns:[原请求] }`。局部 namespace 与 MC Ignorable 避让已有 prefix，重复写出不重复声明。该对象不含正文、旧 XML 或递归来源。

重开仅在当前 equalWidth=false、页宽/左右边距全部能确认、hostTwips 及每项当前 native width/space 与基线一致时恢复请求尺寸。外部修改栏宽、间距、页宽、边距或切等宽后，当前原生值优先，旧作者 JSON 不覆盖后来的编辑。没有完整 host 上下文时同样使用当前 native 值。内部快照/公开 body 保留原请求；真实 Office 文件保存的是拟合后的原生尺寸以及可失效的属性来源。

原生结构投影、普通表格和继承脚注中，writer 尚未物理分页确定内容最终落在哪一非等宽栏，因此使用所在节最窄的 fitted 栏宽作为静态保证。Canvas 按当前实际栏动态布置。header/footer 仍使用整段内容宽度，链接共享 story/note 取最窄实际消费者；这项策略不能被称为与 Word 各物理页完全相同。

## 草稿与静态检查

本批新增 **33 个测试声明，运行 0**；其中浏览器的 1 个参数化声明有 classic/grid 两例，展开共 34 个用例。共享数据的 8 行不是额外 8 个测试声明。

| 文件 | 新增声明 | 范围 |
| --- | ---: | --- |
| [docx_section_columns_tests.rs](../../crates/office-writer/src/docx_section_columns_tests.rs) | 6 | 同源 8 案例、原生属性、equal 覆盖、作者基线/namespace、body/note/story 宽度、非法输入 |
| [document_section_geometry.rs](../../crates/office-parser/src/document_section_geometry.rs) | 7（文件共 10） | XSD 缺省、缺 width、Strict/foreign、作者新鲜度、损坏来源、未映射 Word 内容、count/switch；另更新 1 个旧预期 |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 3（文件共 10） | 真实 writer→ZIP→Duke reader 的当前逐栏、拟合元数据及外部编辑、缺省 gap |
| [document-section-columns.contract.test.mjs](../../packages/office-studio/tests/document-section-columns.contract.test.mjs) | 11 | 同源几何/Canvas 换行、frame、数组所有权、公开 body、normalizer、page resize、两种脚注流 |
| [document-section-layout-api.contract.test.mjs](../../packages/office-studio/tests/document-section-layout-api.contract.test.mjs) | 4（文件共 16） | 命令/历史、内部与公开重开、equal 不复活旧源、多节隔离及原子拒绝 |
| [document-section-layout.browser.test.mjs](../../packages/office-studio/tests/document-section-layout.browser.test.mjs) | 2（文件共 29） | Ant 真实侧栏、classic/grid 与明暗、Canvas 输入/焦点、历史和公开重开、equal 后缩放页宽 |

[共享固定预期](../../tests/fixtures/docs/section-column-cases.json) 覆盖不等宽保留余宽、比例压 gap、宽度溢出比例拟合、精确满宽、最后 gap 忽略、单个显式栏、三栏位置与无 gap。旧 [document-settings.contract.test.mjs](../../packages/office-studio/tests/document-settings.contract.test.mjs) 的两项草稿按 45 栏及 geometry budget 更新。

最终只读静态覆盖本批 22 文件，错误 0：5 个 Rust 文件以 `rustfmt --emit stdout --config skip_children=true` 解析；13 个 TS/mjs 文件、1 个 SFC 脚本/模板及 1 段浏览器内嵌脚本解析；82 处普通本地 import、1 个显式 Rust 模块路径、3 个固定源码路径和本专项/上批文档的 32 个相对链接均存在，JSON 为 8 案例。SFC 未发现原生可替换控件。文本与 `git diff --check` 通过，只有既有 LF/CRLF 提示。未执行产品算法，不将这些检查称为类型、Cargo 或行为通过。

## 仍未完成或未验收

- 后续[连续节均衡与来源迁移批](DOC-03-12-14-22-column-balance-source-migration-2026-11-29.md) 已补最后文本片段按源后缀重新度量的异宽均衡；对象边界、全局最优与全部实际结果仍未验收。
- writer 的自动分页所在栏未知，按最窄静态栏宽投影；单个共享 story/note 的动态宽度和普通 auto table 的固有内容宽度仍有已记录差异。
- 缺失 explicit width、未知 Word 内容仍保留来源并拒绝覆盖；上述续批已按精确旧名和当前 native/typed baseline 补导出候选迁移，再续的[旧快照打开批](DOC-03-22-legacy-snapshot-open-2026-11-29.md) 接入 shared Rust 来源水合和真实异步创建/文件导入。未知旧名、冲突作者设置仍拒绝，不在前端静默清 flag；实际行为仍未验收。
- 亚 twip 粒度与极窄栏的原生布局、真实 Word/LibreOffice、Office 导出重导入、Ant 主题/焦点/Windows IME、两渲染后端和全部新增草稿均未验收。性能、内存、传输和大样本没有实测，不声称已优化或达标。

前批 Callout 原生圆角/透明度、Code 语法/行号和其它完整工作台缺口继续保留，本批不改变最终范围。
