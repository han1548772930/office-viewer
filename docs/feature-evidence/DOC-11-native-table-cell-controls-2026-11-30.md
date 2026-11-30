# DOC-11 整表、单元格内重复与原生单元格控件

状态为未验收。固定 Pro 来源 S3 的上下文入口区分 `inline`、`block`、`row`、`cell` 和 `table`，原生物理单元格项目不提供复制及删除。Word 要求 `repeatingSection` 的直接结构成员为 `repeatingSectionItem`，原生单元格级 SDT 对应一个物理单元格。本地以完整块范围支持真实整表和单元格内容重复，同时保留导入的物理单元格外壳。[固定 Pro 来源 S3](DOC-11-content-controls.md) · [MS-DOCX repeatingSection](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/b1768ff2-c9fe-4660-86e5-73cd8c94b0a0) · [Word SdtContentCell](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.sdtcontentcell?view=openxml-3.0.1)

- 明确的整表选择使用包含实际表格块的重复节，一个重复项复制一张完整独立的表。复制登记新的表、行、格、块和运行标识，以及相应内容资源。全宽的普通行选择仍沿连续物理行命令。伪造的不完整整表选择会被拒绝。[插入控制器](../../packages/office-studio/src/features/document/controllers/content-control-insertion.ts) · [块复制](../../packages/office-studio/src/features/document/services/repeating-content-control-blocks.ts)
- 单个真实单元格的结构选区可插入重复节。重复项与物理单元格的其他内容轨道隔离，在实际单元格容器内复制或删除块。选区查询按完整格口找实际输入段落，跨不相邻内容容器的范围拒绝应用。[表格实际选区](../../packages/office-studio/src/features/document/model/document-table-selection.ts) · [块复制](../../packages/office-studio/src/features/document/services/repeating-content-control-blocks.ts)
- 从 DOCX 行中的实际 `w:sdtContent/w:tc` 恢复原生单元格级范围。写出校验范围仍覆盖同一格的全部内容，使用原控件属性和父链包裹真实 `w:tc`。普通单元格内块控件继续写在该格的内容层。原生物理单元格项保留固定版的操作约束和现有内容编辑入口。[读入](../../crates/office-parser/src/document_content_controls.rs) · [原生控件写出](../../crates/office-writer/src/docx_content_controls.rs) · [表格写出](../../crates/office-writer/src/docx_table.rs)

通过草稿语法和定向 diff 检查。增加两条命令契约、两条计划浏览器用例和一条 Rust 原生文件草稿，覆盖坐标、结构与标识、历史、真 `w:tc` 外壳及回读。复杂合并续格、无文字锚点的格、Office 编辑重开、Windows IME、渲染及性能仍待统一验证。[契约草稿](../../packages/office-studio/tests/content-control-blocks.contract.test.mjs) · [浏览器草稿](../../packages/office-studio/tests/document-content-control-workbench.browser.test.mjs) · [原生文件草稿](../../crates/office-parser/src/document_table_roundtrip_tests.rs)

### 空白合并续格

读取真实外壳后，Rust 标记由物理单元格或行内控件实际占用的空段。归一化保留该段和物理行的输入地址，未被控件占用的空白续格继续与合并锚点共用显示。结束于嵌套表的真实单元格在写出时需要尾段，读取完整格范围时识别作者写出的合成尾段标记。新增一条真实 DOCX 和一条模型归一化草稿，覆盖空白续行内 SDT、`w:vMerge`、逻辑空白范围及重新定位。完整复杂对象、Word 独立重开与浏览器操作仍待验收。[原生映射](../../crates/office-parser/src/document_content_controls.rs) · [表格归一化](../../packages/office-studio/src/parser/documentTables.ts) · [契约草稿](../../packages/office-studio/tests/document-table-import.contract.test.mjs)

### 物理单元格中的复合绘图

读取富文本或父结构控件时，按实际块与运行核对 Word 对象。独立图片、行内图片、已水合形状与图表各自使用对应作者。有完整成员在同一控件地址的原生 Word 组只计一个物理对象，缺少成员继续保留精确来源。转存仍由真实 `w:tc` 外壳包裹文字和 WPG。合并续格只有对象时保留对应运行和输入位置，形状编辑使用同一内容权限与控件锁。新增一个模型及命令草稿和一个真实 DOCX 写出重开草稿，覆盖组合成员、锁定拒绝与原生组。标量图片控件仍沿独立图片块的替换流程，跨控件的原生绘图组合和通用 DrawingML 未知对象的独立编辑待补，运行及 Word 客户端验收继续后置。[导入归一化](../../packages/office-studio/src/parser/documentContentControls.ts) · [编辑草稿](../../packages/office-studio/tests/document-native-content-controls.contract.test.mjs) · [原生文件草稿](../../crates/office-parser/src/document_shapes_roundtrip_tests.rs)
