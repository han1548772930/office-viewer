# DOC-04 / DOC-22 原生 DOCX 标题折叠属性

日期：2026-11-29 / Asia/Shanghai。状态：**实现已落盘、全部运行验收后置**。本批承接[现代标题折叠与大纲](DOC-04-heading-collapse-2026-11-29.md)，修复作者模型修改 flag 后只保留旧 source XML、没有原生写出和重开映射的缺口。没有新增 Ribbon、菜单、快捷键或第二套历史；入口计数各口径增量均为 0。

## 规格与已核实边界

固定 Univer v1.6.0 提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`：

- [i-document-data.ts](../../../univer/packages/core/src/types/interfaces/i-document-data.ts) 的 `IParagraph.headingCollapsed?: boolean` 是公开持久模型；[set-heading-collapsed.command.ts](../../../univer/packages/docs/src/commands/commands/set-heading-collapsed.command.ts) 用固定 `doc.command.set-heading-collapsed` 把显式布尔值写入段落 mutation。
- 此接口只说明 Univer 模型与命令；DOCX 映射是本项目依据下面官方格式契约独立实现，不推断 Univer Server 的私有转换算法。

本日读取的 Microsoft 官方资料：

| 来源 | 用于本批的可观察/格式契约 |
| --- | --- |
| [MS-DOCX 2.5.1.3 collapsed](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/febd52df-c880-4a38-85b9-d61e19c71e46) | 元素属于 `http://schemas.microsoft.com/office/word/2012/wordml`；放在段落 pPr，值为真时后续更低级别内容在打开文档时折叠。页面更新日期 2026-08-18。 |
| [DefaultCollapsed / Val](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.office2013.word.defaultcollapsed?view=openxml-3.0.1)、[Word 2012 schema](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/d416013d-c112-44fa-8bef-7819b8898117) | 元素通常序列化为 `w15:collapsed`，类型是主 WordprocessingML 的 CT_OnOff；值属性为 **`w:val`**，不能把 `w15:val` 当作同一个 expanded name。Office 2013+ 契约。 |
| [MS-OE376 ST_OnOff](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/a75c8fb9-134d-433a-9ce6-8e3905566a30) | `1/true/on` 与 `0/false/off` 分别表示真和显式假；不存在元素与显式假保持不同的模型状态。 |
| [MS-DOCX 2.2.9 pPr Extensions](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/92be37ad-3576-46b8-a3f9-78d0770c60e2) | 扩展所在命名空间前缀需要出现在 Markup Compatibility 的 Ignorable 属性中。 |
| [Microsoft Support：Collapse or expand parts of a document](https://support.microsoft.com/en-us/word/collapse-or-expand-parts-of-a-document?ad=en&rs=en-us&ui=en-us) | Word 临时展开/收起与“默认折叠后保存重开”是不同状态；Word 网页版可显示为展开，不能据此证明原生属性未保存。 |

本地明确选择：持久 `headingCollapsed` 对应 DOCX 的默认折叠属性。该选择与仅临时改变 Word 视图不同；不宣称跨所有 Office 兼容程序都有相同折叠 UI。

| 数据状态 | 解析/作者模型 | 写出行为 |
| --- | --- | --- |
| 当前段落和继承链都无属性 | 不添加 `metadata.headingCollapsed` | 作者未设置时沿原 source/style 处理，不凭空新增折叠节点 |
| `<w15:collapsed/>` 或 `w:val="1/true/on"` | `true` | 作者 flag 为 true 时写显式 `w:val="1"` |
| `w:val="0/false/off"` | `false`，不能因 truthy/缺省值变成 true | 作者 flag 为 false 时写显式 `w:val="0"`，覆盖旧 source 或样式中的 true |
| 其他命名空间的同名节点/属性 | 不当作该原生布尔属性 | 保留未知 source，按 expanded name 只更新真正的折叠元素与主 Word val |
| 非法布尔值/重复折叠节点 | 解析映射有明确错误诊断，原 source 保留 | 有作者 flag 时拒绝非法或重复源，不静默丢未知属性后报告成功 |

## 真实数据链路与文件归属

主线已将以下 Docs Rust 文件及新模块交接给本子任务；主线此批只修改 Sheets filter Rust。没有覆盖主线的 `HistorySavepoint` 或其他共享 import。

- 新 [document_heading_source.rs](../../crates/office-parser/src/document_heading_source.rs)：复用现有有界 namespace-aware XML reader，读取直接 pPr 的 expanded name，忽略 rPr、pPrChange 和其他命名空间中的同名元素。保留无属性/真/显式假，解析样式默认、默认段落样式与 basedOn 链；直接 false 覆盖继承 true，循环继承和重复/非法布尔有明确错误。无 collapsed 且无继承信息的普通段落快速返回，不重复建立 XML 树。
- [document_paragraph_source.rs](../../crates/office-parser/src/document_paragraph_source.rs)：在原 source provenance 恢复内挂新读取器，以既有真实 `part/story/note/node` 地址定位段落，遍历实际提取块子树。写入 `BlockDetails::Raw` 的可选 `details.headingCollapsed`，保留原 `sourceFormat/propertiesXml/namespaces` 及所有其他 details。表格、续格和辅助 story 使用各自实际 source 地址，不按文字相同或列表位置猜测关联。
- [documentNormalizer.ts](../../packages/office-studio/src/parser/documentNormalizer.ts)：显式校验新 details 字段为 boolean，映射到既有 `block.metadata.headingCollapsed`。表格、续格、页眉页脚、注释等调用同一段落 normalizer 的块流继承该映射；不在组件解析 XML，不从旧 source 字符串猜当前 flag。
- 新 [docx_heading.rs](../../crates/office-writer/src/docx_heading.rs)：最终 pPr 的小型适配层。作者未设置时返回原结果；作者设置后只更新当前直接折叠元素的 `w:val`，保留该元素的未知属性/内容、其他命名空间同名节点、pPr 属性、tabs、历史 pPrChange 和其他来源。为新增节点与 MC Ignorable 分配不冲突的本地前缀；不重绑原前缀，不依赖文档根声明，因此单元格/辅助 part 同样可序列化。
- [docx.rs](../../crates/office-writer/src/docx.rs)：在既有 `block_paragraph_properties` 完成源属性/样式合并后调用上述适配，防止旧 source 覆盖新 false。所有已有真实 paragraph 写出路径共用它；普通正文和表格/续格、页眉页脚/note 块树无需另一套 flag 业务。
- [docx_story.rs](../../crates/office-writer/src/docx_story.rs)：旧富文本段落投影也调用同一适配；source 快照比较纳入作为作者数据的 `metadata.headingCollapsed`，避免只改此值被误判为来源未变而重放旧 XML。

唯一持久模型仍为现有领域 block metadata；新 parser 字段只在已有 details DTO 内增加一个可选 boolean，未改 schemaVersion、Worker/WASM protocolVersion、Facade 命令或内存 lease。Rust 文件仍在本项目内、现有解析/写出 Worker 负责调用；没有新增依赖、商业 SDK 或网络服务。XML/serde 转换不声明为零拷贝，未测性能。

## 模式与未完成的 Office 边界

| 场景 | 本批行为与边界 |
| --- | --- |
| 原生 DOCX 导入后的默认传统分页工作台 | 保留 true/false；现有 Univer 对齐规则使传统 Canvas 仍显示完整内容，不因一个源属性静默切到现代模式 |
| 用户切到现代模式或现代快照重开 | 既有 Heading 1–5 投影使用同一 flag，隐藏选择迁回、子状态、权限和历史接线沿用前批 |
| 传统/现代作者模型导出 DOCX | 不按 flavor 丢弃 flag；Word 的默认折叠属性完整序列化，独立程序的显示效果待验收 |
| 表格/续格及已有辅助块流 | 解析按真实宿主地址，写出复用 paragraph 适配；已有真实字节往返草稿已补，尚未运行 |
| 现代 columns / quote / callout / code 结构容器 | 同日后续已接[真实布局表格、块级 SDT、当前原生内容水合和锁重映射](DOC-13-14-16-17-22-native-structures-2026-11-29.md)；下游仍由既有段落 writer 写出子标题标记。该链路及新增草稿均未运行，不能据此验收完整容器或其子标题的 Office 往返 |

没有独立 Word/LibreOffice 重开、真实编辑 UI、两 Canvas 后端或大样本结果；源 XML 留存、内部 JSON 重开和本批代码存在都不代替 Office 功能验收。此前字段缓存修改后的历史光标映射、复杂跨 feature 选择与真实协作仍是前批未完成项。

## 未运行草稿与静态检查

| 文件 | 新增声明与覆盖意图 |
| --- | --- |
| [document_heading_source_tests.rs](../../crates/office-parser/src/document_heading_source_tests.rs) | **5 条**：隐式真/显式真假与缺失、strict/别名前缀/foreign val、样式继承覆盖、历史/run/同名扩展排除及错误；真实 writer→DOCX ZIP→Duke-backed parser 的正文/表格/续格/header/legacy-footer 值；import true→作者 false→重开与未知属性保留 |
| [docx_heading_tests.rs](../../crates/office-writer/src/docx_heading_tests.rs) | **4 条**：原生 val/本地 Ignorable、未知属性/foreign同名节点/历史pPr保留、前缀冲突、非法作者值及重复源拒绝 |
| [document-heading-office-source.contract.test.mjs](../../packages/office-studio/tests/document-heading-office-source.contract.test.mjs) | **5 条**：DTO 布尔映射、不重读 stale XML、表格内独立值、传统/现代显示差异、统一历史/公开快照重开与源保留、非法类型拒绝 |

合计新 **14 条声明，全部未运行**；循环覆盖未冒充已经执行的独立用例数。静态范围：两份 TS/mjs 脚本的 parser 语法、重复 import 绑定及 26 处本地引用错误 0；mjs `node --check` 通过。读取七份 Rust 文件并核对 21 条 `#[path]` 模块路径存在；这不是 Rust 语法、类型或编译检查。限定 tracked diff 空白检查通过。

最终限定文本检查覆盖本批 11 份代码/草稿/文档：两份 DOC-04 证据的 48 条本地链接/固定源码路径存在，新增 Rust 草稿静态计数 9 条；空白/冲突标记及 tracked diff 检查错误 0。

随后主线只读语法收尾发现 `document_heading_source_tests.rs` 一处 Rust 不支持的逗号并列 `let`，已拆为两条语句。按主线明确要求对上述七份 Rust 逐文件执行 `rustfmt --edition 2024 --emit stdout --config skip_children=true <file>`，仅解析语法并丢弃格式化 stdout，不改源文件；**7 份解析通过、语法错误 0**，修复文件的限定 diff 检查通过。该结果覆盖新增草稿与生产模块，不是类型/借用检查、编译、测试或功能验收。

**没有执行测试、类型检查、前端构建、Rust/WASM 编译检查、dev、浏览器、Office 或基准。** 主线前批为用户明确报错执行的构建验证例外已结束，本批仅增加上述明确要求的只读语法检查。DOC-04/DOC-22 继续未验收。
