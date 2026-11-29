# DOC-18 / DOC-22 / COMMON-05 形状命令、真实 DOCX 与原生组合

2026-11-29。**开发中、未验收**。继续原 Sheets / Docs 两个子任务；此记录只描述主任务共享接线，Docs 第十五批 UI、模型和自有草稿见[形状专项](DOC-18-shapes-2026-11-29.md)，不重复计算。测试、类型、前端构建、Cargo/WASM、OXC、dev、浏览器、Office 和性能全部后置。

## 来源、归属和计数

固定 Univer v1.6.0 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`，Pro 发布类型、schema 和 Facade 来源沿用专项记录。`FDocument.insertShape/getShape/getShapes` 接通独立 Docs host adapter；共用 FShape/FConnectorShape/FShapeText 的实现，不制造 sheetId，不复制另一套形状引擎。UI 控件由子任务用 `antdv-next` 装配。

Word 原生映射复核了 Microsoft 的 [CT_WordprocessingShape](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/69190647-27d1-4890-8089-a8aca57becb9)、[CT_WordprocessingGroup](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/c89701a2-99ac-4948-b84f-1eaecc69dfa0)、[嵌套 GroupShape](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.office2010.word.drawinggroup.groupshape?view=openxml-3.0.1)及 [wp14 百分比位置](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/1a38a99a-16ae-420d-8c79-23dc2e922717)。顶层 wps/wpg 在 graphicData 下省略 cNvPr，使用 wp:docPr；子对象保各自 cNvPr，嵌套组用 wpg:grpSp，连接属性用 wps:cNvCnPr。此为规范映射，未进行独立 Office 验收。

本主线不新增常规 Ribbon 根。Sheets 第一形状批已冻结根 +2，为 **76 / Docs55**；Docs 第十五批常驻 2 / context12 的来源已清点，尚未冻结，不提前增加当前 Docs 根数。picker188/9、preset187、固定方法和测试声明分别统计；唯一函数215/8类、全部65功能组未验收。

## 共享命令、输入和生命周期

- `api/document-shape-input.ts` 在 clone 前检查 shapes/drawingState descriptor 与有限 JSON，挂到 ensureDocumentId、公共 snapshot source/input/output。`DocumentModel.shapes` 是唯一实时作者，真实 U+FFFC run 只持引用。
- OfficeStudio 注册7个领域命令和独立10个 UI command/operation ID。前置监听器前冻结 model owner、revision、history owner/generation、原始 DTO、当前用户/活动文档、输入代数/host；UI 再核对真实 selection/input 和 editor binder 身份。嵌套业务请求进入同一领域命令及内容历史。
- `FDocument.bindShapeEditor` 绑定独立 UI 宿主；单文档关闭和实例 dispose 均清理。getShape/getShapes、snapshot、print/export 使用真实 shape entity/paragraph/host 的 view 权限；commit/undo 使用形状变更与已有 note 权限目标。
- 普通文字删除/拆并/移动后的 shape reconcile 在 normalize 前处理 owner/atom 差集、位置重绑、连接解绑和空组合清理；root 提交边界继续检查，不能通过删除一个 FFFC 留下孤立作者。
- `DOC_SHAPE_PLUGIN`、drawings/customBlocks 及内部 extension 复用 Docs 自己的 rich text codec。只有当前 fixed frame/content/anchor/host/order 证明匹配才精确恢复 canonical；外部当前值优先，未知来源不当实时作者。

## 实际 DOCX 链路

[共享来源合同](../../crates/office-io-common/src/document_shape.rs)、[writer](../../crates/office-writer/src/docx_shapes.rs)、[group writer](../../crates/office-writer/src/docx_shape_groups.rs)、[parser](../../crates/office-parser/src/document_shapes.rs)共用现有 OPC、DrawingML geometry/paint 和媒体关系。没有把 sidecar 当图形本身。

1. writer 在真实 shapeAtom 的 run 位置输出 wps:wsp / wpg:wgp、实际 preset/custom/SVG 数值路径、填充/轮廓/效果及 Word txbxContent 文字。图片写实际 media part，链接走当前 story owner 的 typed relationship；不用正文的 rId 表给页眉或 note 绑定资源。
2. wp:inline / wp:anchor 保5种 wrapping、H/V各8种定位基准、offset/align/percent、距离/侧别/层级及 overlap/layoutInCell/lockAnchor。百分比用真正 wp14:pctPosHOffset / pctPosVOffset；H both/distribute 目前按现有 Canvas 的中心位置投影并诊断，原作者仍由证明保留，不能称该二值的 Office 语义完全等价。
3. 当前可组合的同段、同 host、同 placement 纯形状根输出一个真正 wpg，多层组合输出 grpSp。子对象使用已经明确的 affine，不重复应用父变换；真实空 bookmark 记录各成员原正文位置，不写可见占位文本。重开仅在对应 native group 存在并证明后将 bookmark 还原为真实引用；缺 bookmark 时从现存组位置恢复所有成员，删除组不由 bookmark/来源复活。
4. `customXml/officeDocumentShapes.xml` 对当前 drawing、使用资源和 theme 做匹配证明。外部文字、几何、媒体或主题变化使用当前 WPS/WPG，旧作者仅保 provenance。原生纯形状组经[共享仿射 decoder](../../crates/office-io-common/src/sheet_shape_group_read.rs)生成当前 children/group；保完整未知 Word source 供未修改真实回写。
5. parser 在唯一 Duke parse 前核验 native，并把真实 drawing 改成带来源 token 的临时 FFFC。watermark 清理后的同一 package 同时供 Duke、story/note/field reader 使用；parse 后按真实 SourceAddress 和 UTF-16 边界恢复引用，没有另 parse 一份模型猜段落。
6. [TS import](../../packages/office-studio/src/parser/documentShapes.ts)在正文、6个 story、note/decoration 块树完成后重绑实际 paragraph/run/host。多个显式 editable host 引用同 native part 时，克隆独立作者、连接引用及组标识；普通 linkToPrevious 不复制。未映射 mixed graph 保来源，不把悬空 refs 放进实时状态。来源 shape/state 不再重复放进 metadata.source。
7. [native identity helper](../../packages/office-studio/src/features/document/shapes/document-shape-native-source.ts)供 import 和业务复制共用，只重绑 ID/host/anchor/connector，保留原 geometry/paint/frame 的语义差异。移动复制不能借重置 baseline 回放旧坐标。

Word 文字当前映射多段、基本字体/大小/粗斜体/下划线/删除线、对齐、Tab/换行和真实 hyperlink；复杂 Word 文字/表格/字段/额外格式仍保完整来源并诊断，不能当完整结构化文字已实现。

## 预算与未完成项

原生对象最多10000，作者聚合32MiB、单媒体8MiB；story 先流式查找 drawing，没有形状的 story 不因新模块的16MiB树限制失败。有形状时当前整 story XML parse 仍有16MiB上限；共用 part 作者复制累计32MiB。不是大文件性能验收。

仍需完整 DiagramML data/layout/quickStyle/colors、跨段/混合 image/chart 组合、所有外部 WPG 类型和未知原生编辑、完整结构化文字/文字独立几何。未解释 mixed WPG 当前保整个 XML/resources，writer 对尚无 host adapter 的来源拒绝有损写出，是继续开发的缺口；未把拒绝或诊断当功能完成。完整 RTL/shaping、Office 改写及全部真实 UI/IME/焦点/主题、往返和性能验收继续保留。

## 草稿与检查

| 主任务 Docs 草稿 | 声明 | 运行 |
| --- | ---: | ---: |
| [真实 DOCX writer/parser](../../crates/office-parser/src/document_shapes_roundtrip_tests.rs) | 20 | 0 |
| [导入 owner、连接、组和来源身份](../../packages/office-studio/tests/document-shape-native-import.contract.test.mjs) | 7 | 0 |
| 合计 | 27 | 0 |

两产品共用的 native group 数学/身份/资源5条草稿只计入 [Sheets 主线47条](SHEET-21-29-COMMON-05-native-shapes-2026-11-29.md)，不再次相加；Docs 子任务和 Sheets 自有草稿独立。14辅助 host、4种浮动样式是草稿内展开输入，不等于新增功能组或测试通过数量。

中途完整只读快照：相对 `d01253c` 213文件、149段脚本、16模板、11样式、2671处本地引用、1162相对链接和40份Rust语法，errors=[]、productExecutions=0。此快照早于最后身份 helper、草稿和文档，不冒称最终检查；后续以续接记录的实际快照为准。没有执行任何产品、测试、类型或构建命令。
