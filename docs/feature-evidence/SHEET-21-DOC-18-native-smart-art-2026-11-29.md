# SHEET-21 / DOC-18 原生 SmartArt DiagramML

2026-11-29。**开发中、未验收**。本记录只描述本批实际落盘的原生 IO 和明确的接线合同；不把四部件存在、菜单或缓存计为完整 SmartArt 验收。按用户最新安排，先批量实现，再集中补测试；本批没有新增或运行测试，没有执行类型、前端构建、Cargo/WASM、OXC、dev、浏览器、Office 或性能验证。

## 固定来源

- Univer v1.6.0 OSS commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`，Pro 类型/程序采用固定 `.research.local/univer-1.6.0/packages/engine-shape/lib/types/shape-type.d.ts` 中 `ISmartArtDefinitionInstruction/Parameter`、完整 topology/presentation/definitions 合同，以及同目录 `smart-art/smart-art-layout-program.d.ts`、`smart-art-model.d.ts`、`smart-art-enum.d.ts`。有序 parameters 是权威，attributes 是按名称最后值的派生投影；不能用 map 覆盖 namespaced 同名参数。
- Microsoft 公开 [Diagrams](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/c36c1152-3aec-45e5-8f16-936da2678e5d)、[Diagram Layout part](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/ec96c9e0-757a-4f24-9725-c52d3c34e310)、[CT_DataModelExtBlock](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/66cc6c59-45c6-438e-82ba-7d67de771f68)、[2008 Diagram schema](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/e1b56dd5-305b-4b3b-a983-28df1d4ffc3f) 和 [Image Recoloring 原生扩展示例](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/f26151ec-9197-4a20-96f3-2d104642cbe5)，本批读取日期 2026-11-29。
- 对照 Microsoft 官方 Open XML SDK 的 [DiagramML schema 描述](https://github.com/dotnet/Open-XML-SDK/blob/main/data/schemas/schemas_openxmlformats_org_drawingml_2006_diagram.json) 与 [diagramDrawing schema 描述](https://github.com/dotnet/Open-XML-SDK/blob/main/data/schemas/schemas_microsoft_com_office_drawing_2008_diagram.json) 的元素/属性/序列。这是读取官方公开规范材料，不是安装或调用商业 SDK；链接是当日公开描述，不冒称固定 Univer 的内部实现。

## 实际实现

新增八个生产模块：

| 层 | 文件 | 责任 |
| --- | --- | --- |
| common | [smart_art_instructions.rs](../../crates/office-io-common/src/smart_art_instructions.rs) | 有界程序解析；保参数顺序、scope、未知 namespace；检查 attributes 派生一致性；按 parameters 顺序生成 XML |
| common | [smart_art_data.rs](../../crates/office-io-common/src/smart_art_data.rs) | ptLst/cxnLst、document/content/assistant/transition/presentation 点、真实 parOf/presOf、节点文字、属性、布局变量和完整 point program；同步当前树而保留独立拓扑 |
| common | [smart_art_drawing.rs](../../crates/office-io-common/src/smart_art_drawing.rs) | 用同一 shape reader/writer、preset/custom geometry engine 和 native group decoder 读写真实 dsp:drawing；文字独立 txXfrm、padding、style reference；完整 affine 矩阵 |
| common | [smart_art_native.rs](../../crates/office-io-common/src/smart_art_native.rs) | 标准 data/layoutDef/styleDef/colorsDef 与 Microsoft drawing cache 的类型、完整来源和资源证明、graphicData/relIds 及真实 XLSX graphicFrame |
| writer | [smart_art_package.rs](../../crates/office-writer/src/smart_art_package.rs) | 真实 ZIP 四部件/缓存/媒体/typed relationship、story/drawing owner、部件和关系 ID 分配 |
| writer | [xlsx_smart_art.rs](../../crates/office-writer/src/xlsx_smart_art.rs) | 已绑定资源的原生 anchor、完整 fingerprint；不再走普通 image writer |
| parser | [smart_art_package.rs](../../crates/office-parser/src/smart_art_package.rs) | 从当前 relIds 读取实际 OPC 部件、类型与媒体；优先当前 native；有界读取和 package target 校验 |
| parser | [sheet_smart_art.rs](../../crates/office-parser/src/sheet_smart_art.rs) | standalone graphicFrame、嵌套 group 的 local SmartArt 作者、完整依赖证明、精确来源恢复和旧作者 provenance |

XLSX 由主任务接 `xlsx_shapes` 优先调用 `write_shape`、`sheet_shapes` 的当前 group decoder 调 `read_embedded`，普通 resource collector 跳过 DiagramML relIds 并收完整 typed proof；主 parser 在既有 shape restore 后恢复 standalone SmartArt。DOCX 由 Office 保真任务独占接入 `docx_shapes/document_shapes`：其真实 Word host 包共享 `graphic_data`，不能转成 WPS 普通形状后标记 SmartArt。

`shapeData.smartArt` 仍是唯一作者。`metadata.officeSmartArtSource` 保留当前 native parts、baseline 和 themeXml，只有对应的实际 native frame 和全部 XML/媒体/theme 证明匹配才能恢复精确作者。当前外部文字、点/连接、布局、样式、颜色或 cache 修改进入当前 native 解析；旧作者仅保留 `retainedShapeAuthors`。被删除的 frame 不会仅因作者来源而复活。`officeSmartArtSource` 不冒用普通 `officeShapeSource`，避免普通 replay 把 synthetic 矩形当成真实图。

数据、布局、快速样式、颜色各写自己的标准 MIME、标准 relationship，缓存写 `application/vnd.ms-office.drawingml.diagramDrawing+xml` 及 Microsoft `diagramDrawing` relationship。缓存通过 dataModel 的真实 `dsp:dataModelExt` 引用，并同时建立实际宿主关系。图片/链接属于使用它的真实 DiagramML part，DOCX 页眉/页脚/note 不借正文 rId 表。可恢复证明覆盖四 XML、缓存和实际使用媒体；XML 前缀/属性顺序和无关缩进不误作语义变化。

矩阵在子对象的 width/height 局部空间映射到 SmartArt viewport，存在时权威；读 native nested group 后保真实 world affine。写出非正交 frame 使用两个标准 rotation/scale/flip 的真实 group/child 变换分解，继续复用现有几何字典和 writer，不复制 preset evaluator。custom 缓存输出 `source.geometry`，使用真实 `custGeom`；不再用 rect 或 metadata 代替自定义形状。独立 textGeometry 也保其 viewport affine，写入 `dsp:txXfrm` 时转换到其实际 native parent。

预算沿用最多 10000 原生对象、语义点/连接各最多 10000、完整来源/资源 32 MiB、单媒体 8 MiB、单 XML 16 MiB、XML 深度 128、逻辑树深度 64。shear 新增的真实缓存 group 计入原生对象预算。UTF-8/XML、serde 和 ZIP 有必要复制；未测峰值、取消延迟或吞吐，不宣称零拷贝或性能达标。

## 接口与当前边界

writer `smart_art_package::write(package, owner, shape, native_id)` 返回 `WrittenDiagram { graphic_data, ids, resources, unmapped }`。部件已写入 Package，resources 仅供完整 proof，不得再次交普通媒体 writer。XLSX 的 `write_shape` 包装成 `WrittenSmartArt { native, fingerprint }`。

parser `smart_art_package::parts(archive, owner, graphic_data)` 提供 typed parts/proof；`read(..., viewport, theme_xml)` 额外产生 canonical smart_art 和 NativeSource。`sheet_smart_art::read_embedded` 返回按真实 native u32 ID 绑定的 local Shape，统一 native group decoder 再乘父 world affine，不能重复变换。当前 theme merge/证明要读取 `officeSmartArtSource.themeXml`。

这些项仍需继续实现或统一验收，未缩减目标：

- 没有 Microsoft cache 的原生图保完整 data/definitions，并给出 `SMART_ART_NATIVE_LAYOUT_REQUIRES_EVALUATION`；须在 Office 导入准备中调用 Sheets 的同一标准 layout evaluator 生成当前 presentation。旧作者缺 definitions.layout 也须从固定目录迁移；Rust writer明确要求真实 layoutDef，不退回 presentation-only。
- 缺 quickStyle/colorStyle 标准定义时，当前代码生成真实 styleDef/colorsDef，采用当前颜色和主题 style refs，并记录 `SMART_ART_NATIVE_STYLE_FROM_CURRENT_APPEARANCE` / `SMART_ART_NATIVE_COLORS_FROM_CURRENT_APPEARANCE`。这不是未知 Office quickStyle 算法或全部效果等价的证明；159 layout 工厂/切换及完整样式目录由 Sheets 任务继续提供标准程序。
- 原生 point 的完整文字/未知扩展保在 native programs 和实际部件，未改可原样重放；修改复杂结构文字、未知 mixed XML、完整 theme/effect 的 Canvas 解释和其他 typed 资源仍须相应适配，不能把来源保留记作完整编辑等价。
- 任意独立文字 frame 相对其形状 native parent 仍为 shear 时，标准单个 txXfrm 无法直接表达，现有 writer明确拒绝有损覆盖；普通形状的独立 text.geometry 原生适配由共享 shape/Word 任务继续接入。极端 affine/EMU 边界与数值误差尚无运行证据。
- 全部模型/命令/权限/历史、内部保存、XLSX/DOCX 独立重开、外部 Office 编辑/删除、复杂组、IME/UI/主题及性能验收均未执行。

本批只读 `rustfmt --edition 2024 --emit stdout --config skip_children=true` 对新增文件进行语法读取，以及引用/限定 diff 检查。语法读取不是类型、编译或行为验证。测试声明与实际验收保持分开；本批新测试 **0**、运行 **0**，全部功能组仍未验收。

