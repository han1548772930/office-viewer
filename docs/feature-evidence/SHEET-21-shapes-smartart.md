# Sheets 形状、SmartArt 与原生绘图保真

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-21 / SHEET-29 / COMMON-05 形状共享边界与原生文件](#sheet-21-29-common-05-native-shapes-2026-11-29)
- [SHEET-21 / DOC-18 原生 SmartArt DiagramML](#sheet-21-doc-18-native-smart-art-2026-11-29)
- [SHEET-21 Canvas 手柄与 SmartArt 实现增量（未验收）](#sheet-21-handle-smartart-2026-11-29)
- [SHEET-21 / SHEET-19 形状与连接器续接证据](#sheet-21-shapes-2026-11-29)

<a id="sheet-21-29-common-05-native-shapes-2026-11-29"></a>

<a id="sheet-21-29-common-05-native-shapes-2026-11-29--sheet-21--sheet-29--common-05-形状共享边界与原生文件"></a>

## SHEET-21 / SHEET-29 / COMMON-05 形状共享边界与原生文件

状态：**未验收、开发中**。2026-11-29 继续同 Sheets / Docs 两个子任务。此记录只描述已落的共享代码；形状 Ant UI、完整公开 Facade、SmartArt 布局与后续原生适配仍在推进，不能以 DTO、菜单或测试声明计为完成。

<a id="sheet-21-29-common-05-native-shapes-2026-11-29--固定来源与责任"></a>

### 固定来源与责任

固定 Univer v1.6.0 OSS commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。公开形状来源为研究缓存 `.research.local/univer-1.6.0/packages/{sheets-shape,engine-shape,engine-shape-ui}`，新 engine-shape 已按真实 1.6.0 包与 npm sha512 核对，不混用旧 1.5.2 包。精确 Facade 声明与行号见 [本地清点](SHEET-21-shape-facade-v1.6.0.txt)，其中 Worksheet 3 个唯一方法，FSheetShape placement 3，FShape 64、FConnectorShape 17（含 4 override）、FShapeText 19 分别计数，不相加为产品功能完成数。

DrawingML 依据 Microsoft 公开 [Spreadsheet Shape](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.spreadsheet.shape?view=openxml-3.0.1)、[Transform2D](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.transform2d?view=openxml-3.0.1)、[CustomGeometry](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.customgeometry?view=openxml-3.0.1)、[Scene3D](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.scene3dtype?view=openxml-3.0.1) 与 [Shape3D](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.shape3dtype?view=openxml-3.0.1)。本批未安装、执行商业 SDK。

Sheets 子任务持有 shape feature、Ant UI/Canvas、独立命令/Facade 文件与标准几何字典；主任务持有领域 DTO 的共享挂载、OfficeStudio/根 Facade/index、公共快照、parser/writer 和总清单。单一作者仍为 `SpreadsheetSheet.shapes: SheetDrawingShapeDTO[]`；geometry/source/placement/shapeData 各有确定职责，不新增另一个权威绘图列表。

<a id="sheet-21-29-common-05-native-shapes-2026-11-29--已落共享链路"></a>

### 已落共享链路

- [shape input](../../packages/office-studio/src/features/sheet-drawings/sheet-drawing-shape-input.ts) 在克隆前检查 shapes 字段 descriptor 和完整有限 JSON，拒绝 getter、非有限值、错宿主和重复 ID；model-utils、OfficeStudio 候选、view 和公共输入共用。legacy style/text 迁移到 shapeData，原作者保留在来源 metadata。
- [OfficeStudio](../../packages/office-studio/src/api/office-studio.ts) 注册独立 shape commands 并释放；Before 前捕获安全 DTO 签名、model owner、revision、历史代数、用户、活动宿主、单元格/对象选择与对象选择代数、editor binder 身份、AbortSignal 身份/取消态。监听器不能修改参数、切换选择或同 ID 重开后把旧请求转向新对象。根 Worksheet 接 insertShape/getShape/getShapes，详细对象 API 在子任务独立文件，尚不能据此宣称全部固定方法验收。
- [公共快照](../../packages/office-studio/src/features/sheet-images/sheet-image-public.ts) 同时生成 `SHEET_SHAPE_PLUGIN` 内容与 drawing manager 的 type 1 frame；canonical extension 保精确 affine/source。注入已有文档 encode/decode，避免 feature 反向依赖根 Facade。公共 importer 在资源归一化后再初始化统一 drawing state；未归一化来源保留，不能因新 exporter 删除未知图形。
- [Office 导出适配](../../packages/office-studio/src/features/sheet-drawings/sheet-shape-office-export.ts) 在现有 writer Worker 使用同一 preset/custom/SVG evaluator。普通 preset 写原生参数几何；SVG/custom 与剪切形状生成实际数值路径。transient `officeShapeGeometry/officeShapeTransform/officeShapeUnmapped` 只在 detached writer DTO 中出现，不进入模型、内容历史或公开快照。
- 单元格 placement 的当前 effective frame 仅供导出投影；原作者 affine 与 source 仍保留。剪切椭圆弧按最多 22.5° 分段转 cubic，文字剪切和 guide/调整柄展开有显式诊断，不能宣称原生完全等价。数值路径使用独立高精度 w/h，文字矩形与连接站点按原生尺寸生成比例 guide，防 CSS px / EMU 混用。

<a id="sheet-21-29-common-05-native-shapes-2026-11-29--实际-xlsx-读写"></a>

### 实际 XLSX 读写

共享 [sheet_shape.rs](../../crates/office-io-common/src/sheet_shape.rs) 和独立 geometry/paint/native-reader 模块负责原生 XML；[xlsx_shapes.rs](../../crates/office-writer/src/xlsx_shapes.rs) 复用现有 charts/watermark 的同一 wsDr owner、原生 ID 与 OPC Package；[sheet_shapes.rs](../../crates/office-parser/src/sheet_shapes.rs) 经实际 worksheet/drawing/media/customXml 关系恢复。

已落：preset/custom paths、guide/adjustments、文本/富运行/链接、填充/渐变/图案/图片、线宽/dash/cap/join/箭头、旋转/翻转、绝对/单/双格锚点、对象名/描述/显隐/可选择、阴影/发光/软边/反射及 camera/light/backdrop/bevel/extrusion/contour 的原生投影。此为代码映射，未证明第三方 Office 或 Canvas 效果等价。

真实图片写独立媒体和 typed relationship；外部 URL 只保链接，不 fetch。源作者通过 `customXml/officeSheetShapes.xml` 关联到当前 native sheetId/objectId，只有当前 anchor、全部使用资源及所需 theme 的指纹匹配才精确恢复。原生文字/几何/资源/theme 被外部修改时当前 native 优先，旧作者进入 retainedShapeAuthors，不复活旧外观或已删除对象。新文档重绑 worksheet ID；原生身份不直接用作当前 domain ID。

未知原生语义附真实 anchor/resources/theme/baseline；未修改可真实回写，有未解释语义时拒绝覆盖，避免丢失来源后声称成功。group anchor 已保实际 XML 与媒体，写回时统一重编号全部子对象与连接引用。随后已补 shape-only 新建嵌套组合的真实 grpSp：子对象保 world affine，group child space 不重复变换；整个形状 owner/使用资源/theme 证明后恢复精确作者组图。外部改组时当前真实 XML/资源优先，旧 shape 作者和 group state 仅保历史来源，跨再次导出也不复活。外部任意组完整编辑归一化、混合 chart/image/slicer 组合仍缺，不能算全部 group 完成。冲突主题、未知资源关系、缺图片或 native theme 外部依赖明确失败；没有把普通 sp/grpSp 标为 SmartArt 数据图等价。

SmartArt 随后补[同一 presentation helper](../../packages/office-studio/src/features/sheet-shapes/sheet-smart-art-presentation.ts) 的真实缓存输出：父 affine/viewport、子旋转/翻转、连接站点、文本、图片均生成对应 native presentation 对象，cached group 有独立真实 ID，按完整 grpSp/资源证明恢复唯一逻辑作者，外部修改缓存则只保当前组与旧作者来源。明确输出 `SHEET_SMARTART_NATIVE_PRESENTATION_ONLY`；这条缓存链不等于原生 DiagramML data/layout/quickStyle/colors 图，独立 textGeometry/padding 仍单列未映射，完整数据图继续开发。

后续已接[两产品共用 native group decoder](../../crates/office-io-common/src/sheet_shape_group_read.rs)：标准纯形状/连接器嵌套组按 off/ext/chOff/chExt、旋转和翻转展开真实 world affine，connector ID 使用当前实际对象映射。外部修改的组、SmartArt presentation cache 不再一律退回 raw anchor；可解释的纯形状组成为当前可编辑 children/graph，旧作者/旧SmartArt只进 provenance，不恢复过时逻辑图。未知 group effects/mixed image/chart/slicer 仍保完整 native anchor，继续完整 adapter。组成员只携其实际使用资源，聚合作者32MiB；flattened group 来源回写真实 world transform，非正交 frame 仍须共享数值路径准备。5条新共享草稿未运行，既有15条ZIP草稿中3条按当前真实行为调整预期，没有伪造通过结果。Docs 的 WPS/WPG、同一decoder与真实owner接线另见[专项](DOC-18-drawings.md#doc-18-22-common-05-native-shapes-2026-11-29)。

预算：最多 10000 形状/对象、作者与聚合来源 32 MiB、单媒体 8 MiB；沿用有界 XML 片段和 worksheet 流式 drawing 选择，不构造整张 sheetData 树。JSON 源、base64 与 ZIP 输出仍有必要复制；Worker 多了真实 JS parse/stringify，已计入 jsonConversions，不能声称零拷贝或已优化。峰值和真实大样本性能仍未测。

<a id="sheet-21-29-common-05-native-shapes-2026-11-29--草稿与静态检查"></a>

### 草稿与静态检查

| 主任务草稿 | 声明 | 运行 |
| --- | ---: | ---: |
| [克隆前与快照/view](../../packages/office-studio/tests/sheet-shape-shared-input.contract.test.js) | 5 | 0 |
| [共享命令、native DTO 与公共资源](../../packages/office-studio/tests/sheet-shape-shared-io.contract.test.js) | 9 | 0 |
| [原生 XML 合同](../../crates/office-io-common/src/sheet_shape_tests.rs) | 13 | 0 |
| [共享 native group 仿射/身份/媒体](../../crates/office-io-common/src/sheet_shape_group_tests.rs) | 5 | 0 |
| [真实 ZIP writer/parser](../../crates/office-parser/src/sheet_shapes_roundtrip_tests.rs) | 15 | 0 |
| 合计 | 47 | 0 |

Docs shared table host 的 7 条草稿、Docs 子任务和 Sheets 自有草稿分别统计，不重复计入。中途只读快照 93 在途文件、49 scripts、1 template、1 style、1220 引用、1002 链接、28 Rust 语法，errors=[]、productExecutions=0；早于后续 Facade/3D/草稿和文档，不能作为最终检查。

本阶段仍不执行测试、类型检查、前端构建、Cargo/WASM、OXC、dev、浏览器、Office 重开或性能基准。全部 65 功能组保持未验收。Sheets [作者形状首批](SHEET-21-shapes-smartart.md#sheet-21-shapes-2026-11-29)已冻结常驻根+2、context13，常规根由此前74/55更新为 **Sheets76/Docs55**；Docs第十五批仍在途，不提前计入，唯一函数仍215/8类。

后续只读快照111文件、58 scripts、2模板/2样式、1471引用、1158链接和31 Rust语法读取 errors=[]，早于末轮来源预算/向量图片和文档更新，仍不是运行结果。

尚需：完整 native group/SmartArt、原生 theme/style/effects/vector image 的 Canvas 解释、结构化形状文字的完整原生表达、angular gradient/even-odd 等特定路径、跨产品宿主/跨文档依赖与全部运行/Office/性能验收。没有将这些缺口改写为最终范围缩减。

---

<a id="sheet-21-doc-18-native-smart-art-2026-11-29"></a>

<a id="sheet-21-doc-18-native-smart-art-2026-11-29--sheet-21--doc-18-原生-smartart-diagramml"></a>

## SHEET-21 / DOC-18 原生 SmartArt DiagramML

2026-11-29。**开发中、未验收**。本记录只描述本批实际落盘的原生 IO 和明确的接线合同；不把四部件存在、菜单或缓存计为完整 SmartArt 验收。按用户最新安排，先批量实现，再集中补测试；本批没有新增或运行测试，没有执行类型、前端构建、Cargo/WASM、OXC、dev、浏览器、Office 或性能验证。

<a id="sheet-21-doc-18-native-smart-art-2026-11-29--固定来源"></a>

### 固定来源

- Univer v1.6.0 OSS commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`，Pro 类型/程序采用固定 `.research.local/univer-1.6.0/packages/engine-shape/lib/types/shape-type.d.ts` 中 `ISmartArtDefinitionInstruction/Parameter`、完整 topology/presentation/definitions 合同，以及同目录 `smart-art/smart-art-layout-program.d.ts`、`smart-art-model.d.ts`、`smart-art-enum.d.ts`。有序 parameters 是权威，attributes 是按名称最后值的派生投影；不能用 map 覆盖 namespaced 同名参数。
- Microsoft 公开 [Diagrams](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/c36c1152-3aec-45e5-8f16-936da2678e5d)、[Diagram Layout part](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/ec96c9e0-757a-4f24-9725-c52d3c34e310)、[CT_DataModelExtBlock](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/66cc6c59-45c6-438e-82ba-7d67de771f68)、[2008 Diagram schema](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/e1b56dd5-305b-4b3b-a983-28df1d4ffc3f) 和 [Image Recoloring 原生扩展示例](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/f26151ec-9197-4a20-96f3-2d104642cbe5)，本批读取日期 2026-11-29。
- 对照 Microsoft 官方 Open XML SDK 的 [DiagramML schema 描述](https://github.com/dotnet/Open-XML-SDK/blob/main/data/schemas/schemas_openxmlformats_org_drawingml_2006_diagram.json) 与 [diagramDrawing schema 描述](https://github.com/dotnet/Open-XML-SDK/blob/main/data/schemas/schemas_microsoft_com_office_drawing_2008_diagram.json) 的元素/属性/序列。这是读取官方公开规范材料，不是安装或调用商业 SDK；链接是当日公开描述，不冒称固定 Univer 的内部实现。

<a id="sheet-21-doc-18-native-smart-art-2026-11-29--实际实现"></a>

### 实际实现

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

<a id="sheet-21-doc-18-native-smart-art-2026-11-29--接口与当前边界"></a>

### 接口与当前边界

writer `smart_art_package::write(package, owner, shape, native_id)` 返回 `WrittenDiagram { graphic_data, ids, resources, unmapped }`。部件已写入 Package，resources 仅供完整 proof，不得再次交普通媒体 writer。XLSX 的 `write_shape` 包装成 `WrittenSmartArt { native, fingerprint }`。

parser `smart_art_package::parts(archive, owner, graphic_data)` 提供 typed parts/proof；`read(..., viewport, theme_xml)` 额外产生 canonical smart_art 和 NativeSource。`sheet_smart_art::read_embedded` 返回按真实 native u32 ID 绑定的 local Shape，统一 native group decoder 再乘父 world affine，不能重复变换。当前 theme merge/证明要读取 `officeSmartArtSource.themeXml`。

这些项仍需继续实现或统一验收，未缩减目标：

- 没有 Microsoft cache 的原生图保完整 data/definitions，并给出 `SMART_ART_NATIVE_LAYOUT_REQUIRES_EVALUATION`；须在 Office 导入准备中调用 Sheets 的同一标准 layout evaluator 生成当前 presentation。旧作者缺 definitions.layout 也须从固定目录迁移；Rust writer明确要求真实 layoutDef，不退回 presentation-only。
- 缺 quickStyle/colorStyle 标准定义时，当前代码生成真实 styleDef/colorsDef，采用当前颜色和主题 style refs，并记录 `SMART_ART_NATIVE_STYLE_FROM_CURRENT_APPEARANCE` / `SMART_ART_NATIVE_COLORS_FROM_CURRENT_APPEARANCE`。这不是未知 Office quickStyle 算法或全部效果等价的证明；159 layout 工厂/切换及完整样式目录由 Sheets 任务继续提供标准程序。
- 原生 point 的完整文字/未知扩展保在 native programs 和实际部件，未改可原样重放；修改复杂结构文字、未知 mixed XML、完整 theme/effect 的 Canvas 解释和其他 typed 资源仍须相应适配，不能把来源保留记作完整编辑等价。
- 任意独立文字 frame 相对其形状 native parent 仍为 shear 时，标准单个 txXfrm 无法直接表达，现有 writer明确拒绝有损覆盖；普通形状的独立 text.geometry 原生适配由共享 shape/Word 任务继续接入。极端 affine/EMU 边界与数值误差尚无运行证据。
- 全部模型/命令/权限/历史、内部保存、XLSX/DOCX 独立重开、外部 Office 编辑/删除、复杂组、IME/UI/主题及性能验收均未执行。

本批只读 `rustfmt --edition 2024 --emit stdout --config skip_children=true` 对新增文件进行语法读取，以及引用/限定 diff 检查。语法读取不是类型、编译或行为验证。测试声明与实际验收保持分开；本批新测试 **0**、运行 **0**，全部功能组仍未验收。

---

<a id="sheet-21-handle-smartart-2026-11-29"></a>

<a id="sheet-21-handle-smartart-2026-11-29--sheet-21-canvas-手柄与-smartart-实现增量未验收"></a>

## SHEET-21 Canvas 手柄与 SmartArt 实现增量（未验收）

本记录续接 [形状首批](SHEET-21-shapes-smartart.md#sheet-21-shapes-2026-11-29)，没有替代完整目标。固定源码为 `E:/rust_test/univer` v1.6.0、commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。研究 npm 声明包位于忽略目录 `.research.local/univer-1.6.0/packages`。只读 AST 提取、JSON 计数和链接检查不代表运行验收。

<a id="sheet-21-handle-smartart-2026-11-29--来源和机器清单"></a>

### 来源和机器清单

- [生成器](../../scripts/generate-sheet-smart-art-catalog.mjs)只读 TypeScript AST、标准 DiagramML 指令声明、可观察模板缓存及公开目录事实，不 import/执行商业 bundle；[逐 ID 清单](SHEET-21-smartart-catalog-1.6.0.json)记录包内容 SHA256、版本、159 IDs、类别、145 缓存变体及残余 IDs。
- 固定 `engine-shape/lib/types/smart-art/{smart-art-layout-program,smart-art-layout-template,smart-art-operation,smart-art-topology-profiles.generated,smart-art-color-style,smart-art-quick-style}.d.ts`；`shape-editor-ui/lib/types/views/smart-art/{smart-art-layout-catalog.generated,smart-art-layout-gallery-catalog.generated,SmartArtRibbonControl,SmartArtTextPane}.d.ts`。
- 颜色程序同时参考 Microsoft 的 [Tint](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.tint?view=openxml-3.0.1)、[Shade](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.shade?view=openxml-3.0.1)、[LuminanceModulation](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.luminancemodulation?view=openxml-3.0.1) 可观察语义；按有序声明处理tint/shade、alpha、HSL hue/sat/lum、通道和gamma转换，保原definitions。
- AST 声明事实：catalog 159 unique；gallery 215行/159 unique，分类 `list38/process47/cycle16/hierarchy13/relationship37/matrix4/pyramid4/picture32/timeline9/team4/textCard11`；program159/55530 rows；cache159/145 variants/4887子对象；semantic153；topology159；quick14/color38。缺 catalog/program/cache IDs 为0，六个没有独立 semantic overlay 的 IDs 保留在机器清单中，没有把overlay缺席推断成能力缺席。
- 固定 `ShapeTypeEnum` 和上批普通 picker188/9、常驻76及普通context13计数不变。本批普通常驻根增量0。SmartArt 本地专属上下文为共享create/layout/style/reset四个控件根加原有两个advanced入口；固定 `sheets-shape-ui` bundle没有注册这些SmartArt根，故本地tab采用 `office-studio.ribbon.smart-art-design`，不冒用已核实的普通context计数。

<a id="sheet-21-handle-smartart-2026-11-29--已写入实现"></a>

### 已写入实现

1. `shape-edit-handles.ts` 与 `use-sheet-shape-handles.ts`：adjustment inverse、实际 guide clamp、端点与路径点、真实site吸附、Alt解绑、drag/keyboard临时预览、取消、单commit、revision/history/user/host/view/selection守卫和old/candidate完整依赖范围权限。坏几何连接点报告unresolved，不吞权限回调异常。
2. `sheet-smart-art-catalog.ts`：完整159创建、215分组gallery、每个默认节点树与编辑能力、exact topology缓存匹配；145变体保持独立。仅匹配其真实树与方向时使用缓存；其它结构走本项目独立程序引擎。
3. `sheet-smart-art-program.ts`、`sheet-smart-art-layout-geometry.ts`、`sheet-smart-art-program-presentation.ts`：标准layoutDef decoder；axis/point type/st/cnt/step、condition、choose、forEach/ref、presOf、native layout variables；linear/snake/cycle/hierarchy/composite/shape/text/connector/pyramid十类算法与命名约束/规则；稳定有界presentation IDs。约束跨命名后代二次求解，保作者完整definitions/topology。具体复杂分支仍须继续按残余矩阵核实，不宣称159种动态布局等价。
4. `sheet-smart-art-topology.ts`、`sheet-smart-art-text.ts`：保持document/presentation/transition点、连接ID/程序/变量；移动保关系，删除只清退休节点与绑定；逻辑文字与presentation paragraph binding双向同步；多节点共享文本框、未绑定段落、富文本、样式直改和字号模式；reset重新取布局默认格式。完整public17种operation映射到同一canonical命令，另有batch保证文字窗格拆分单历史。
5. `sheet-smart-art-styles.ts`：14 quick/38 color真实修改fill/stroke/text/effects并生成标准styleDef/colorsDef；保图片资源与文本直改标志。`sheet-shape-effects.ts`与renderer接实际glow、bitmap alpha soft-edge/reflection、camera派生投影、depth和bevel。完整DrawingML灯光/透视/材质/预设视觉仍在逐项核实，不能因DTO和画法存在就宣称完整等价。
6. `sheet-smart-art-presentation.ts`：普通/自定义几何共用唯一引擎；presentation.geometry/textGeometry可选matrix权威，不再重复rotation/flips；独立文本frame映射为 `SheetShapeText.geometry`（text-local→shape-local），render/public/conversion保持。renderer同转换复用同一presentation投影与连接关系。
7. `sheet-smart-art-import.ts`：无native cache时从真实author layoutDef生成派生presentation，独立返回projection说明，不改source基线。`sheet-smart-art-office.ts`只在detached Office准备阶段补已知catalog缺失definitions；未知原生程序由原始IO/诊断保留。原生四部件与matrix写出由独立native任务维护。
8. Sheets picker/Panel/Ribbon/TextPane均为`antdv-next`，含布局/样式、树编辑、图片替换/裁剪、presentation几何。Canvas子对象双击进入、命中、move/resize/rotate、adjustment/connector控制点、单commit预览、取消、权限守卫、Ant文本输入和浮动工具。冻结pane与独立text matrix共用实际投影，owner更换使未提交编辑失效。
9. 六种绘图owner共用typed `SheetDrawingProperties`，写回各作者；没有新增第二份state.properties。对象列表按真实root/group顺序展示shape/image/chart/slicer/timeline/group，属性/排列共用命令；组visible/selectable继承到render/hit/Ant控制区与打印。新命令 `sheet.command.update-drawing-properties` 保完整范围权限、历史和可撤销持久化；Before/native字段水合由root接线。
10. `sheet-smart-art-compute.ts`/`sheet-smart-art.worker.ts`复用同一程序引擎，专用Worker任务带document/revision/history/user/author签名、超时/AbortSignal/terminate和两任务上限；API有异步操作，Sheets UI节点数>128分流并在提交前校验作者与操作proof。128为未基准验证的实现参数。记录structured-clone入/出各一次及序列化字节，绝非整链零拷贝；64MiB模块/目录预留与JSON倍率均为预算估计，不是已测JS heap。Rust批量几何/约束路径仍须继续，未声称Worker实现已满足全部WASM要求。

<a id="sheet-21-handle-smartart-2026-11-29--验证状态与残余"></a>

### 验证状态与残余

- 最新只读全局快照：348文件/247 scripts/3774引用，AST/Vue解析与引用错误0；58自有文件identifier-only import扫描无unused。此数字会随其它任务写入变化，不是累计功能统计。
- 上批40草稿仍保留；本批此前已写的18手柄contract、5history、4browser共27声明仅`node --check`，未执行。按用户最新“先实现，再批量加测试”，当前不再新增草稿。
- product tests、typecheck、build、Cargo/WASM、dev、浏览器、Office往返、性能/大样本均未运行。159布局全部未验收，机器清单保全部acceptancePendingIds；动态分支/拓扑与视觉的实现核实也单列，不把数据缺ID为0当成功能覆盖证明。
- 继续项包括：复杂命名约束、分支及布局绘制顺序的逐定义核对；所有scene/material/灯光/透视预设可观察效果；Canvas子对象完整键盘与IME/冻结pane交互；native独立文字相对shear及其它Office未知内容保真；大型图Rust批量几何/约束路径与可复现预算/取消基准。统一补测试和统一运行验收仍在这些实现之后。

<a id="sheet-21-handle-smartart-2026-11-29--原线程恢复后的程序与文字输入续接"></a>

### 原线程恢复后的程序与文字输入续接

本续接保留工作树原有 style-program 接线，不重写已有作者。实现依据仍是固定 v1.6.0 的 layout/operation/SmartArtRibbonControl 声明及上述程序数据；另在2026-11-29读取 Microsoft 的 [ForEach](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.diagrams.foreach?view=openxml-3.0.1)、[LayoutNode](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.diagrams.layoutnode?view=openxml-3.0.1)、[Constraint](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.diagrams.constraint?view=openxml-3.0.1) 和[官方DiagramML schema描述](https://github.com/dotnet/Open-XML-SDK/blob/main/data/schemas/schemas_openxmlformats_org_drawingml_2006_diagram.json)。标准属性是独立实现依据，不视为掌握上游闭源布局算法。

- `sheet-smart-art-program.ts`：多阶段 `axis/st/cnt/step` 在每个当前数据点的集合内选择，之后再拼接结果；此前对扁平化全集提前截断会漏掉后续父节点。迭代参数检查原始start整数，负start越界不再钳回首项。`forEach.ref`继承目标参数并合并本次覆盖；`choose`命中后不继续求值其它分支。原生point变量优先于layout默认 `varLst`。
- 同一逻辑树按实际 `parOf`关系、`parTransId/sibTransId`及point.connectionId匹配过渡点；不会把指向同一target的 `presOf`关系误当父子关系。真实/派生末尾过渡通过 `hideLastTrans=0/false`进入选择；增加`none`轴、普通/非普通筛选和后代过渡选择。完整presentation点轴与所有混合数据集仍待继续核对，不能据此宣称标准选择器全部等价。
- `sheet-smart-art-layout-geometry.ts`：命名约束分别受 `self/ch/des`约束，匹配失败不退回父frame；重复命名引用优先关联同一数据点。`val=INF/NaN`保为非有限请求并跳过，不把它错误解释成父尺寸；有限几何继续有界。composite调整命名节点时，同point的 `moveWith`附属子树保持相对位移。`chOrder=t`进入反向子节点绘制顺序，`zOrderOff`在最终绘制次序上叠加。
- `sheet-smart-art-catalog.ts`和程序presentation共用 `resolveSheetSmartArtStyleProgram`，匹配缓存新生成的对象也按当前definitions中的style label解析颜色/样式；保留旧对象直改、富文字和styleReference。仅缺少相应definition时才按catalog样式ID生成样式，避免已导入原生definition被同名本地预设覆盖。完整主题style-matrix与所有效果仍在前述残余内。
- 新增 `sheet-smart-art-capabilities.ts`，Ribbon、Ant面板和文字窗格共用添加/升降级/移动能力判断；降低与添加上级检查整个当前子树，避免只检查选中节点导致超过maxDepth。权威mutation仍复验真实树及深度，不以UI禁用代替命令约束。
- `use-sheet-smart-art-canvas.ts`与`SpreadsheetCanvas.vue`：Ant文字桥在composition失焦时保草稿，在compositionend后的输入更新完成后提交；owner/revision/history/user/selection/viewport变化使旧输入失效，权限拒绝或同步异常保留草稿和错误。异步回焦绑定实际编辑session。Tab只消费无系统修饰键的子对象切换，空presentation不做模零索引。
- `SheetSmartArtTextPane.vue`：输入法期间的blur延到compositionend之后处理，保原节点文字作者事务；新增节点的异步Worker发布后再回焦真实节点，组件销毁取消挂起回焦。所有输入与结构控件继续为`antdv-next`，沿用宿主ConfigProvider，无新增常驻/context根。
- 同一续接补环形 `ctrShpMap=fNode` 的实际首节点中心映射和蛇形 `endCnv`受显式尺寸约束时的换行、`off=ctr`末行居中；保原固定/均衡分支。程序文字按真实LTR/RTL选对应段落/子文字对齐参数，尊重逻辑节点alignment直改，`autoTxRot=upr`用独立文字frame保持直立。参照[CenterShapeMappingValues](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.diagrams.centershapemappingvalues?view=openxml-3.0.1)及[BreakpointValues](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.diagrams.breakpointvalues?view=openxml-3.0.1)的公开定义；参数组合与独立Office样本仍须统一验收。
- `sheet-shape-effects.ts`及共享renderer把`inner`阴影与外阴影分开，用实际路径裁切、反向轮廓和作者blur/angle/distance生成内侧遮阴；反射使用作者direction的距离向量并扩展横向/纵向位图边界，避免只向下反射且裁切水平偏移。阴影scale/skew、真实透视与所有light/material分支仍在开发范围；本项只描述当前实际算法，未做视觉或运行等价验收。

本续接没有新增测试。已有草稿保持未运行；测试、类型检查、前端构建、Cargo/WASM、OXC、dev、浏览器、Office重开和性能全部后置。限定自有13份生产文件的只读检查为13脚本/4模板/176本地引用，错误0，productExecutions=0；diff通过。最终全局数量由主线独立记录；159布局和全部65功能组仍未验收。复杂层级/蛇形/环形算法的参数组合、完整rule.fact解释、所有theme/light/material/透视效果、真实Windows IME/冻结pane及大任务Rust路径继续推进。

<a id="sheet-21-handle-smartart-2026-11-29--显式主题计算上下文续接"></a>

### 显式主题计算上下文续接

2026-11-29继续读取固定SmartArt程序与`shape-type.d.ts`的theme/styleReference合同，并核对Microsoft [FontScheme](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.fontscheme?view=openxml-3.0.1)、[DrawingML主schema](https://github.com/dotnet/Open-XML-SDK/blob/main/data/schemas/schemas_openxmlformats_org_drawingml_2006_main.json)中clrScheme/fontScheme/fmtScheme及style reference的公开定义。

- 新`sheet-smart-art-theme.ts`从当前shape的`metadata.officeSmartArtSource.themeXml`、其次`officeShapeSource.themeXml`解析严格/过渡DrawingML namespace。纯解析器可用于Window/Worker/headless，不使用Worker没有的DOMParser；XML实体/属性/标签/多根/namespace有显式校验，不执行DTD或实体声明。来源16MiB、节点100000/深度128；派生缓存最多8项、来源加序列化数据32MiB并冻结。缓存字节不是实测JS堆峰值，仍须后续基准。
- 派生`SheetSmartArtTheme`保存颜色、major/minor字体与脚本补充字体、填充/背景填充/线条/效果样式矩阵和sourceSignature，仅作为显式计算options。原始definitions和真实来源XML保持作者，不将派生RGB重新覆盖native schemeClr；固定catalog的显式RGB常量仍保原源码契约。
- `sheet-smart-art-style-program.ts`将当前style label中的fillRef/lnRef/effectRef/fontRef解析到同一主题矩阵，支持phClr、有序color transforms、none/solid/gradient/pattern、线宽/虚线/端点/连接、effects/scene/sp3d字段。字体按latin/eastAsian/complex-script及真实脚本选择，已有作者文字覆盖仍优先。复杂主题图片关系、clrMap覆盖和全部物理effects仍须继续；存在数据字段或适配分支不作为最终等价证据。
- 同步`applySheetSmartArtOperation`、`layoutSheetSmartArt`、matching cache、程序presentation、无native cache导入、Facade单次/update/async、UI/standalone及Canvas候选都显式传同一主题。主线`api/sheet-shape-commands.ts`同步取原作者主题，Docs命令由Docs子任务接同一helper；未新增domain作者字段。
- 专用SmartArt Worker协议提升到2，request显式携带可克隆theme，context增加themeSignature；input序列化字节和估计工作预算包含主题。prepared结果校验作者、操作及主题三项签名，宿主/revision/user/selection仍复验；不兼容旧Worker1。必要structured-clone复制仍计量，不宣称零拷贝或达标。
- 共享`SheetSmartArtPanel.vue`纠正Ant Tabs内容slot为`contentRender`/`item`。依据`docs/llm.md`和Context7返回的[官方Tabs文档](https://github.com/antdv-next/antdv-next/blob/main/docs/src/pages/components/tabs/index.en-US.md)；Context7没有1.8.3独立索引，服务返回现行文档，未据此声称实际UI已运行。

本主题续接限定23份SmartArt相关脚本只读语法及165处引用通过，productExecutions=0，diff通过。新增测试0，所有类型/构建/Worker/WASM/浏览器/Office/性能验证后置；原目录和根数量保持，所有65组仍未验收。后续程序/主题资源增量另列，不能用本快照覆盖它们。

---

<a id="sheet-21-shapes-2026-11-29"></a>

<a id="sheet-21-shapes-2026-11-29--sheet-21--sheet-19-形状与连接器续接证据"></a>

## SHEET-21 / SHEET-19 形状与连接器续接证据

日期：2026-11-29。状态：实现中、未验收。当前阶段仅实现和静态审阅，测试、类型检查、构建、WASM、浏览器、Office 往返与性能均后置。此前摘要中的 SHEET-20/19 形状简称在本台账更正：完整架构编号为 **SHEET-21**（SHEET-20 是十字高亮），图片裁剪扩展归 SHEET-19。

<a id="sheet-21-shapes-2026-11-29--固定依据"></a>

### 固定依据

- OSS `E:\rust_test\univer`，v1.6.0 / `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。
- 固定研究包 `.research.local/univer-1.6.0/packages/{sheets-shape,sheets-shape-ui,shape-editor-ui,shape-editor,engine-shape}/lib/types` 与 `lib/es/index.js`，均1.6.0。没有安装、导入或运行商业 SDK。补充 `shape-editor` 归档22758字节并校验distribution SHA512；快速样式公开配置为shape28、line12、text5，共45项，当前普通形状gallery使用前两类40项。
- `engine-shape`旧研究目录中另有1.5.2归档，已排除；新增1.6.0归档2508204字节并核对 npm distribution SHA512。
- 代码检索经纯 TypeScript AST 格式化后保存在相同研究目录的 `*.pretty.js`。本文行号是这些可复查研究副本；类型引用行号见 [Facade 清单](SHEET-21-shape-facade-v1.6.0.txt)。解析研究代码没有执行商业bundle。
- 普通预设几何独立采用 [Apache POI 5.4.1 固定公开标准数据](../../third_party/apache-poi-shapes/SOURCE.md)，按许可证保留源XML、LICENSE、NOTICE；本项目Python生成187个 DrawingML 定义，全部17种guide运算、3622 guides、320 paths、243调整柄。不是复制商业引擎算法。

<a id="sheet-21-shapes-2026-11-29--顶部与上下文入口清点实现前固定"></a>

### 顶部与上下文入口清点（实现前固定）

统计口径：Tab/Group中的根节点，内置控件内按钮、gallery项、右键项、浮动区分别统计；classic/grid是同一入口的两种布局，不累加。常驻Pro根2项；shape-format上下文根13项；drawing右键新增2项；picker188行/9组。没有从这些数量推断功能完成。

固定 `sheets-shape-ui.pretty.js:257–360`：

| 分类/组（顺序） | 根入口/命令 | grid | classic/条件 |
| --- | --- | --- | --- |
| INSERT / MEDIA | 插入形状 `sheet.command.menu-insert-shape`，order3 | factory未单独声明位置 | 同组order3；Sheets GRID/CHART可用；工作簿/表编辑权限 |
| INSERT / OTHERS | 对象列表 `sheet.operation.open-shape-object-list-panel`，order0 | r1c1，跨2行，标签 | 常驻；同工作簿/表编辑权限；固定command type实际为COMMAND |
| shape-format / quick-styles（0） | 快速样式 `sheet.operation.apply-shape-quick-style`，order0 | r1c1，标签 | 单形状焦点；普通形状与公式框样式类别匹配 |
| 同上 | 更改类型 `sheet.operation.update-shape-type`，order1 | r2c1，标签 | 单形状焦点；连接器禁用类型更改 |
| style（1） | `sheets-shape-ui.ribbon.shape-format.style-control` | r1c1跨2行 | 填充、轮廓组合控件 |
| text（2） | `sheets-shape-ui.ribbon.shape-format.text-control` | r1c1跨2行 | 单普通形状文字；连接器不编辑文字 |
| arrange（3） | `sheet.menu.shape.flip-horizontal` → `sheet.command.toggle-shape-flip` | r1c1 | 单形状焦点，flipH |
| 同上 | `sheet.menu.shape.flip-vertical` →同命令 | r2c1 | flipV |
| 同上 | 前移一层 / 后移一层 | r1c2 / r2c2 | 共用绘图arrange命令、边界与权限 |
| 同上 | 置于顶层 / 置于底层 | r1c3 / r2c3 | 同上 |
| formula（4） | `...shape-format.formula-control` | r1c1跨2行 | formulaBinding存在才显示 |
| advanced（5） | `sheet.operation.open-sheet-shape-format-panel` | r1c1，标签 | 单形状焦点 |
| 同上 | floating toolbar toggle | r2c1，标签 | 临时UI operation，不写内容历史 |
| drawing右键 / OTHERS | 水平/垂直翻转 | 无grid，order4/5 | 同上flip，非新增Ribbon根 |

上下文tab精确ID `sheets-shape-ui.ribbon.shape-format`，order100。13根的组分布2+1+1+6+1+2。固定 `sheets-shape-ui.pretty.js:527` 移动/浮动操作区另有样式、编辑文字（普通非公式/连接器）、删除、水平翻转、垂直翻转五项。`shape-editor-ui` 只提供共享控件，不能把导出组件总数当上下文根数；SmartArt宿主schema需由各产品注册逐项核对，仍在清点。

形状picker固定 `shape-editor-ui.pretty.js:105` / `shapeTypeOptions`：

| 分组顺序 | 项数 | 备注 |
| --- | ---: | --- |
| line | 9 | 直线、straight/bent/curved connector、单双向箭头变体 |
| rectangle | 9 | 矩形和剪切/圆角变体 |
| basicShape | 43 | 包含横排/竖排文本框两项 |
| blockArrow | 27 | 方块箭头与箭头标注 |
| equationShape | 6 | 六种数学符号 |
| flowchart | 28 | 流程图 |
| starAndBanner | 20 | 星、旗帜、卷轴、波形 |
| callout | 16 | 标注 |
| other | 30 | 动作按钮、其他预设 |
| 合计 | 188 | 包含重复几何和参数变体 |

静态集合核对：固定 `ShapeTypeEnum` 189项；187项有普通几何，另外`none`（空几何）/`smartArt`（复合宿主）。188个picker行全部映射到标准几何；其guide逐顺序引用未发现缺失内建变量。此为只读数据计数/引用检查，未执行几何引擎或功能测试。

<a id="sheet-21-shapes-2026-11-29--格式面板内置控件及浮动区完整目标"></a>

### 格式面板、内置控件及浮动区完整目标

以下不是额外Ribbon根，也不因已有DTO就视为实现：

| 来源 | 内控目标 |
| --- | --- |
| `ShapeStyleRibbonControl` / im | 填充与轮廓两按钮；颜色、透明度、无填充、渐变、图片、线型 |
| `ShapeTextRibbonControl` / cm | 字体、字号/增减、B/I/U/删除线、文字填充/背景、水平4/垂直3、编号/项目符号 |
| `ShapeEditPanel` / Uf | 样式/位置两Tab；填充、线条、文本框 |
| `ShapeFillEditor` / Pf | 无/纯色/渐变/图片；颜色/透明度；线条不显示fill |
| `FillStyleTabsEditor` / pl | 渐变种类、角度、色标/位置/透明度；图片源/拉伸/平铺/裁剪 |
| `ShapeLineEditor` / Rf | 无线/实线、颜色、透明度、宽度、连接线圆角；8可见dash、3cap、3join、4sketch；6箭头种类×3大小×起止端 |
| `ShapeTextBoxEditor` / Hf | 横竖方向、无/缩小/形状适应三autofit、wrap、四内边距、垂直居中 |
| `$p` effects菜单 | shape/text效果，阴影/光晕/柔化/倒影/3D的全部预设与属性需跟进对应catalog；不能保DTO就标生效 |
| `ShapeFloatingToolbar` / Tp | fill/stroke/font/typography/textfill/textbackground/wrap/group/layer/delete/panel及extensions |
| `useFormulaShapeToolbar` / Cf | 编辑公式、数字格式、动画checkbox；引用必须有工作表/表限定；依赖重算及异步guard |
| `SmartArtCreateGraphicRibbonControl` / Sg | add-after/below/assistant、删除、升降级、上下移动、方向、文字窗格 |
| `SmartArtLayoutRibbonControl` / Cg | 完整布局gallery、类别/可用性 |
| `SmartArtStyleRibbonControl` / wg | 颜色与快速样式gallery |
| `SmartArtResetRibbonControl` / Tg | 重置、转换为形状，保持原子历史 |
| Sheets position panel | 宽高/旋转/位置、放置模式、锚点与选择/层级；具体控件清点继续 |

溢出：本包没有独立专属More根；宽度溢出由共享Ribbon宿主保留同一入口；浮动更多是另一套交互，不能重复算Ribbon根。插件扩展：图片“裁剪为形状”复用picker并排除线组，归SHEET-19；公式形状与SmartArt控件仍须按真实注册宿主追踪，不计入本处13普通上下文根。

<a id="sheet-21-shapes-2026-11-29--当前模型服务命令与边界"></a>

### 当前模型、服务、命令与边界

- 唯一作者为 `SpreadsheetSheet.shapes:SheetDrawingShapeDTO[]`，变换/来源/placement/shapeData同一owner。legacy style/text仅入站读，归一到shapeData，原样在metadata保留；无第二套类型/调整值权威。
- `features/sheet-shapes` 分离严格normalizer、静态catalog、DrawingML guide evaluator、SVG parser、放置投影、连接器、Canvas raster、public投影/输入、SmartArt树与layout服务、native导出瞬时投影。
- 命令通过 `api/sheet-shape-commands.ts` 注册。命令输入先descriptor完整DTO检查，AbortSignal独立。修改按版本/历史/用户/宿主和前后范围校验；`OfficeStudio.commitWorkbook`一个事务。UI binder为实例/工作簿所有，不共享跨文档状态。
- `api/shapes.ts` 为共享live Facade，`ShapeHandleHost`负责当前投影read/list、patch、arrange、remove、SmartArt转换和live handle；`api/sheet-shapes.ts`保留Worksheet宿主与原构造，并单独提供placement。Docs使用同一个共享paint/text/connector内核，不能伪造sheetId。固定Facade共有Worksheet3 unique、FSheetShape3、FShape64、FConnector17（含override）、FShapeText19；声明清单记录真实签名，存在未接行为不能按方法数量报完成。
- 公共`SHEET_SHAPE_PLUGIN`只含`{[sheetId]:[{id,name?,shapeType,shapeData}]}`；完整frame在`SHEET_DRAWING_PLUGIN` drawingType1。`officeSheetShapeProjection`同时比较fixed内容、frame、transform、两种marker及exact author；FNV64加长度只用于变更比较，不是安全签名。只有全部匹配才恢复精确扩展；外部编辑覆盖旧扩展，旧作者来源保留。公开资源默认替换同ID canonical缓存；明确的canonical作者输入可选独立authority合同。不能归一的当前公开行保资源/诊断与previousAuthors，不继续画旧canonical冒充当前内容。只替换已消费或现有canonical ID；未识别资源行继续保留。
- `sheet-shape-native.ts` 仅在detached Office导出适配添加瞬时`officeShapeGeometry/officeShapeTransform/officeShapeDiagnostics`；普通preset原生、SVG和custom用同一evaluator展开数值路径。shear做真实路径投影；文字shear无法原生表达、弧转三次近似、guide展开均明确诊断，原作者通过native来源保留。
- 画布/范围截图/打印使用共享raster；最终WebGPU优先/2D合成。可见/可选状态、轮廓命中、共享绘图选区/冻结分区/混合层级复用既有内核。当前主线程TS大批几何仍待Worker/Rust迁移与实测阈值，不能称已达性能目标。

<a id="sheet-21-shapes-2026-11-29--本次恢复后的真实修正"></a>

### 本次恢复后的真实修正

1. Ant格式面板、选择器、Ribbon、对象列表和文字对话框接到同一命令。Panel放置方式只发kind，由宿主按真实行列axes推marker；描边颜色避免生成strict DTO拒绝的undefined。Canvas双击直接携带命中对象ID；floating-toolbar operation实际控制形状浮条显隐，不写内容历史。共新增常驻根2、上下文根13（分类口径如前）；本地常规声明承接打印批74到76，不增加固定OSS63，不代表验收完成。
2. `shape-affine-transform.ts`统一setter/update/旋转/翻转，保留局部坐标basis，通过matrix缩放调整尺寸。旋转/反射作者分解在列方向相符时保留，允许placement正向缩放，外部改变方向后失效。`shape-adjustments.ts`按真实guide范围clamp，并投影固定public调整柄字段；仍未接Canvas调整柄拖拽。
3. Connector fixed依据另核对 `engine-shape.pretty.js:7869–7883`：getter返回`{point:host-world,binding}`，`getRoutePoints()`只返回中间点；setter由host-world转local，解绑保可见点，arrow返回数字枚举。通用pick由数值path决定shape内容命中，可命中作者frame外的连接线路径；新增paneLayouts可选includeOutsideFrame只用于此候选路径，不改变其他调用。
4. `sheet-shape-dependencies.ts`收incoming connector依赖、引用目标及真实world route范围。shape命令检查old/candidate edit footprint和目标view footprint；SmartArt转形状先解绑存活外部连接。主线shared drawing remove/transform也接相同解绑/派生范围，需由草稿和后置验证确认整个闭环。
5. `sheet-shape-text-model.ts`把plain/runs转为共享Doc blocks；`sheet-shape-text-edit.ts`用Docs `format-text` / `format-paragraph`修改真实富文本并保链接、原结构和未知public ts。`FShapeText.setTextStyle`复用现有`documentRunStyleFromBody`，Panel/Ribbon文字格式通过textPatch走同一命令；文本框Facade输出固定horz/vert、noAutoFit/normAutoFit和none/square枚举。字体/方向、换行与复杂段落的真实画布效果仍未运行验收。

共享UI允许Docs直接使用host-neutral shape：格式面板支持showPlacement=false与placement slot；Ribbon允许注入宿主commandIds；Picker/Color/Preview/TextDialog不引入worksheet身份。Preview使用零host offset，未把网格header画入图标。

本次自有新增草稿（与主线shared-input/shared-io分开计数，全部未运行）：

| 文件 | 声明 / 计划用例 | 覆盖 |
| --- | ---: | --- |
| `sheet-shape-geometry-authoring.contract.test.js` | 15 / 15 | 仿射/反射/缩放hint、范围clamp、极坐标柄、guide、SVG、native路径extent、连接解绑、placement、grapheme/富文本、frame外命中 |
| `sheet-shape-public-projection.contract.test.js` | 10 / 10 | exact proof、属性顺序、内容/transform/两marker冲突、扩展单改、资源替换/authority、unresolved、错误owner |
| `sheet-shape-facade-history.contract.test.js` | 12 / 12 | 无sheetId宿主、同一patch、world endpoints/route/arrows、ITextStyle、textbox枚举、live移除、单历史、删除解绑、保护route、stale/getter |
| `sheet-shape-workbench.browser.test.js` | 3 / 3 | 不同目标双击、Ant真实marker、synthetic composition、历史与重开；不声称原生IME/WebGPU/Office验收 |
| 合计 | 40 / 40 | 执行0 |

<a id="sheet-21-shapes-2026-11-29--当前未完成及验收边界"></a>

### 当前未完成及验收边界

完整目标继续包含：格式面板/Ribbon全部固定内控；对象列表所有绘图owner（当前只有shapes）；Canvas调整柄/端点/site拖拽、取消和单历史；每个图案/渐变/图片属性、阴影/光晕/倒影/柔化/3D/sketch实际绘制；全部SmartArt布局catalog与语义程序/拓扑保真、完整public SmartArt/通用RichTextValue合同；公式形状依赖重算与动画；连接线路由/碰撞/圆角；完整富文本表格/图片/LaTeX绘制、resize/ellipsis/autofit；异步远程图片准备；跨表复制与混合native组合。当前category基础SmartArt布局、字段或方法存在均不能视为这些能力完成。

上述40自有草稿不替代完整schema预算、复杂拓扑、native样本、跨模块复制和渲染/性能场景。统一验收还需类型/构建/Rust/WASM、IME/焦点/主题、WebGPU失效回退、Office独立重开及同数据集性能。当前没有功能通过结论。

只读检查：本次中间快照扫描全部在途190文件、128段脚本、11模板、8样式、2396处本地引用、1162个文档链接，错误0、产品执行0；此计数包含并行任务，不能当本feature文件数。27份本feature core/API的identifier-only import扫描unused0；4测试文件和1fixture的`node --check`仅语法通过。相关已跟踪文件`git diff --check`无空白错误，仅LF/CRLF提示。后续代码静态结果以最终交接为准；这些不等同类型正确、测试通过或真实交互验收。
