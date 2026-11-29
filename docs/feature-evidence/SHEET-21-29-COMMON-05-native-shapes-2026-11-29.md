# SHEET-21 / SHEET-29 / COMMON-05 形状共享边界与原生文件

状态：**未验收、开发中**。2026-11-29 继续同 Sheets / Docs 两个子任务。此记录只描述已落的共享代码；形状 Ant UI、完整公开 Facade、SmartArt 布局与后续原生适配仍在推进，不能以 DTO、菜单或测试声明计为完成。

## 固定来源与责任

固定 Univer v1.6.0 OSS commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。公开形状来源为研究缓存 `.research.local/univer-1.6.0/packages/{sheets-shape,engine-shape,engine-shape-ui}`，新 engine-shape 已按真实 1.6.0 包与 npm sha512 核对，不混用旧 1.5.2 包。精确 Facade 声明与行号见 [本地清点](SHEET-21-shape-facade-v1.6.0.txt)，其中 Worksheet 3 个唯一方法，FSheetShape placement 3，FShape 64、FConnectorShape 17（含 4 override）、FShapeText 19 分别计数，不相加为产品功能完成数。

DrawingML 依据 Microsoft 公开 [Spreadsheet Shape](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.spreadsheet.shape?view=openxml-3.0.1)、[Transform2D](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.transform2d?view=openxml-3.0.1)、[CustomGeometry](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.customgeometry?view=openxml-3.0.1)、[Scene3D](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.scene3dtype?view=openxml-3.0.1) 与 [Shape3D](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.shape3dtype?view=openxml-3.0.1)。本批未安装、执行商业 SDK。

Sheets 子任务持有 shape feature、Ant UI/Canvas、独立命令/Facade 文件与标准几何字典；主任务持有领域 DTO 的共享挂载、OfficeStudio/根 Facade/index、公共快照、parser/writer 和总清单。单一作者仍为 `SpreadsheetSheet.shapes: SheetDrawingShapeDTO[]`；geometry/source/placement/shapeData 各有确定职责，不新增另一个权威绘图列表。

## 已落共享链路

- [shape input](../../packages/office-studio/src/features/sheet-drawings/sheet-drawing-shape-input.ts) 在克隆前检查 shapes 字段 descriptor 和完整有限 JSON，拒绝 getter、非有限值、错宿主和重复 ID；model-utils、OfficeStudio 候选、view 和公共输入共用。legacy style/text 迁移到 shapeData，原作者保留在来源 metadata。
- [OfficeStudio](../../packages/office-studio/src/api/office-studio.ts) 注册独立 shape commands 并释放；Before 前捕获安全 DTO 签名、model owner、revision、历史代数、用户、活动宿主、单元格/对象选择与对象选择代数、editor binder 身份、AbortSignal 身份/取消态。监听器不能修改参数、切换选择或同 ID 重开后把旧请求转向新对象。根 Worksheet 接 insertShape/getShape/getShapes，详细对象 API 在子任务独立文件，尚不能据此宣称全部固定方法验收。
- [公共快照](../../packages/office-studio/src/features/sheet-images/sheet-image-public.ts) 同时生成 `SHEET_SHAPE_PLUGIN` 内容与 drawing manager 的 type 1 frame；canonical extension 保精确 affine/source。注入已有文档 encode/decode，避免 feature 反向依赖根 Facade。公共 importer 在资源归一化后再初始化统一 drawing state；未归一化来源保留，不能因新 exporter 删除未知图形。
- [Office 导出适配](../../packages/office-studio/src/features/sheet-drawings/sheet-shape-office-export.ts) 在现有 writer Worker 使用同一 preset/custom/SVG evaluator。普通 preset 写原生参数几何；SVG/custom 与剪切形状生成实际数值路径。transient `officeShapeGeometry/officeShapeTransform/officeShapeUnmapped` 只在 detached writer DTO 中出现，不进入模型、内容历史或公开快照。
- 单元格 placement 的当前 effective frame 仅供导出投影；原作者 affine 与 source 仍保留。剪切椭圆弧按最多 22.5° 分段转 cubic，文字剪切和 guide/调整柄展开有显式诊断，不能宣称原生完全等价。数值路径使用独立高精度 w/h，文字矩形与连接站点按原生尺寸生成比例 guide，防 CSS px / EMU 混用。

## 实际 XLSX 读写

共享 [sheet_shape.rs](../../crates/office-io-common/src/sheet_shape.rs) 和独立 geometry/paint/native-reader 模块负责原生 XML；[xlsx_shapes.rs](../../crates/office-writer/src/xlsx_shapes.rs) 复用现有 charts/watermark 的同一 wsDr owner、原生 ID 与 OPC Package；[sheet_shapes.rs](../../crates/office-parser/src/sheet_shapes.rs) 经实际 worksheet/drawing/media/customXml 关系恢复。

已落：preset/custom paths、guide/adjustments、文本/富运行/链接、填充/渐变/图案/图片、线宽/dash/cap/join/箭头、旋转/翻转、绝对/单/双格锚点、对象名/描述/显隐/可选择、阴影/发光/软边/反射及 camera/light/backdrop/bevel/extrusion/contour 的原生投影。此为代码映射，未证明第三方 Office 或 Canvas 效果等价。

真实图片写独立媒体和 typed relationship；外部 URL 只保链接，不 fetch。源作者通过 `customXml/officeSheetShapes.xml` 关联到当前 native sheetId/objectId，只有当前 anchor、全部使用资源及所需 theme 的指纹匹配才精确恢复。原生文字/几何/资源/theme 被外部修改时当前 native 优先，旧作者进入 retainedShapeAuthors，不复活旧外观或已删除对象。新文档重绑 worksheet ID；原生身份不直接用作当前 domain ID。

未知原生语义附真实 anchor/resources/theme/baseline；未修改可真实回写，有未解释语义时拒绝覆盖，避免丢失来源后声称成功。group anchor 已保实际 XML 与媒体，写回时统一重编号全部子对象与连接引用。随后已补 shape-only 新建嵌套组合的真实 grpSp：子对象保 world affine，group child space 不重复变换；整个形状 owner/使用资源/theme 证明后恢复精确作者组图。外部改组时当前真实 XML/资源优先，旧 shape 作者和 group state 仅保历史来源，跨再次导出也不复活。外部任意组完整编辑归一化、混合 chart/image/slicer 组合仍缺，不能算全部 group 完成。冲突主题、未知资源关系、缺图片或 native theme 外部依赖明确失败；没有把普通 sp/grpSp 标为 SmartArt 数据图等价。

SmartArt 随后补[同一 presentation helper](../../packages/office-studio/src/features/sheet-shapes/sheet-smart-art-presentation.ts) 的真实缓存输出：父 affine/viewport、子旋转/翻转、连接站点、文本、图片均生成对应 native presentation 对象，cached group 有独立真实 ID，按完整 grpSp/资源证明恢复唯一逻辑作者，外部修改缓存则只保当前组与旧作者来源。明确输出 `SHEET_SMARTART_NATIVE_PRESENTATION_ONLY`；这条缓存链不等于原生 DiagramML data/layout/quickStyle/colors 图，独立 textGeometry/padding 仍单列未映射，完整数据图继续开发。

后续已接[两产品共用 native group decoder](../../crates/office-io-common/src/sheet_shape_group_read.rs)：标准纯形状/连接器嵌套组按 off/ext/chOff/chExt、旋转和翻转展开真实 world affine，connector ID 使用当前实际对象映射。外部修改的组、SmartArt presentation cache 不再一律退回 raw anchor；可解释的纯形状组成为当前可编辑 children/graph，旧作者/旧SmartArt只进 provenance，不恢复过时逻辑图。未知 group effects/mixed image/chart/slicer 仍保完整 native anchor，继续完整 adapter。组成员只携其实际使用资源，聚合作者32MiB；flattened group 来源回写真实 world transform，非正交 frame 仍须共享数值路径准备。5条新共享草稿未运行，既有15条ZIP草稿中3条按当前真实行为调整预期，没有伪造通过结果。Docs 的 WPS/WPG、同一decoder与真实owner接线另见[专项](DOC-18-22-COMMON-05-native-shapes-2026-11-29.md)。

预算：最多 10000 形状/对象、作者与聚合来源 32 MiB、单媒体 8 MiB；沿用有界 XML 片段和 worksheet 流式 drawing 选择，不构造整张 sheetData 树。JSON 源、base64 与 ZIP 输出仍有必要复制；Worker 多了真实 JS parse/stringify，已计入 jsonConversions，不能声称零拷贝或已优化。峰值和真实大样本性能仍未测。

## 草稿与静态检查

| 主任务草稿 | 声明 | 运行 |
| --- | ---: | ---: |
| [克隆前与快照/view](../../packages/office-studio/tests/sheet-shape-shared-input.contract.test.mjs) | 5 | 0 |
| [共享命令、native DTO 与公共资源](../../packages/office-studio/tests/sheet-shape-shared-io.contract.test.mjs) | 9 | 0 |
| [原生 XML 合同](../../crates/office-io-common/src/sheet_shape_tests.rs) | 13 | 0 |
| [共享 native group 仿射/身份/媒体](../../crates/office-io-common/src/sheet_shape_group_tests.rs) | 5 | 0 |
| [真实 ZIP writer/parser](../../crates/office-parser/src/sheet_shapes_roundtrip_tests.rs) | 15 | 0 |
| 合计 | 47 | 0 |

Docs shared table host 的 7 条草稿、Docs 子任务和 Sheets 自有草稿分别统计，不重复计入。中途只读快照 93 在途文件、49 scripts、1 template、1 style、1220 引用、1002 链接、28 Rust 语法，errors=[]、productExecutions=0；早于后续 Facade/3D/草稿和文档，不能作为最终检查。

本阶段仍不执行测试、类型检查、前端构建、Cargo/WASM、OXC、dev、浏览器、Office 重开或性能基准。全部 65 功能组保持未验收。Sheets [作者形状首批](SHEET-21-shapes-2026-11-29.md)已冻结常驻根+2、context13，常规根由此前74/55更新为 **Sheets76/Docs55**；Docs第十五批仍在途，不提前计入，唯一函数仍215/8类。

后续只读快照111文件、58 scripts、2模板/2样式、1471引用、1158链接和31 Rust语法读取 errors=[]，早于末轮来源预算/向量图片和文档更新，仍不是运行结果。

尚需：完整 native group/SmartArt、原生 theme/style/effects/vector image 的 Canvas 解释、结构化形状文字的完整原生表达、angular gradient/even-odd 等特定路径、跨产品宿主/跨文档依赖与全部运行/Office/性能验收。没有将这些缺口改写为最终范围缩减。
