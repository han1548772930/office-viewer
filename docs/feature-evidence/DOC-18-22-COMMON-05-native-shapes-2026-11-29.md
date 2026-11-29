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

## 第四子任务：原生依赖、混合组与富文本续接

本节记录随后四子任务分工中的 DOCX 保真实现，替换前文“当前 mixed WPG 一律拒绝写出”“只映射基础 Word 文本”“同段纯形状组”的旧代码事实；整体仍为开发中、未验收。用户随后明确先批量完成实现，再集中补测试，因此本实现批没有新增或执行测试草稿。此前20条 Rust 草稿维持未运行，不外推为覆盖本节。

规范来源补查 Microsoft [CT_GraphicFrame](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/8ae0d876-8e2a-405f-b9c1-3e777d3f8a40)、[Grouped Graphical Objects](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/93dfd142-15e0-4653-ab77-02cee470ccff)及 [WordprocessingShape schema](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/f73ea06d-4749-4611-b20b-755df087eb21)。WPG 的 picture、graphicFrame、嵌套 grpSp 是不同真实成员；WPS schema 没有 txXfrm，不能把 DiagramML 的独立文字变换直接写入 WPS。固定 Univer 入口及 Pro 类型依据继续沿用前文固定 v1.6.0 来源，没有添加 Ribbon 根或把对象种类计为功能完成数。

已落生产实现：

- [document_drawing_package.rs](../../crates/office-io-common/src/document_drawing_package.rs)建立实际 OPC 关系闭包，保留每个内部 part 的 MIME、原字节和 typed relationships，包含图片、chart、嵌入 XLSX、样式、颜色、SmartArt 四部件/缓存与未知扩展依赖。循环只访问一次；上限为单 part 16MiB、合计64MiB、2048个 part，形状作者仍受已有32MiB约束。只对实际引用闭包作证明，不以一个 drawing XML 指纹假设其图表数据没有被外部修改。
- [docx_drawing_package.rs](../../crates/office-writer/src/docx_drawing_package.rs)重绑真实 story owner、内部绝对 OPC target、外部 relationship 及图形/连接器 ID。二进制/子 XML 留在真正 OPC part；重复保存使用有界新文件名，避免保留路径不断嵌套增长。主任务另将同一 closure capture/materialize 接到共享 Package，不引入第二个 Office 转换服务。
- [document_shapes.rs](../../crates/office-parser/src/document_shapes.rs)将无法完整 typed 解码的当前 WPG/其他 graphicalData 绑定一个真实 U+FFFC 作者和完整 XML/closure；当前真实文件可以再次输出 native object。它不再只留 `nativeDocumentDrawings` 并使所有新导入 mixed 组都拒绝导出。旧内部快照若仅有无位置的该 metadata、缺实际引用，仍明确拒绝猜位置；重新打开原 Office 文件会使用新的实际引用链，此历史迁移尚有缺口。
- 当前可解释 WPG 同时解码 WPS、图片、chart graphicFrame 和 DiagramML graphicFrame。唯一 shape/chart 作者分别进入 `DocumentModel.shapes/charts`，图片进入现有 imageAtom；解析 marker 分别为 documentShapeRef、documentImageRef 和 documentChartRef。各成员原真实文字位置由各自 bookmark 保留，支持跨段同内容区；native drawing 删除后不根据 bookmark 或来源复活成员。跨不同定位基准的组仍保个体 native drawing/作者图并诊断，尚未等价为一个完整原生组。
- [docx_shape_groups.rs](../../crates/office-writer/src/docx_shape_groups.rs)把真实图片、形状、图表和 SmartArt 成员写到同一个 WPG，递归组保持 grpSp。Source 的 GroupProjection 增加 images/imageIds、charts/chartIds 和 packageFingerprint；成员真内容、作者图和全部 native 资源均匹配才恢复精确作者。图片完整仿射成为 `DocumentImage.drawingGeometry`，geometry 修改参与组证明，不把 metadata baseline 随移动重设。shear 使用共享 SVD 拆成原生 affine group 与实际图片/graphicFrame，未栅格化。
- [document_shape_text.rs](../../crates/office-parser/src/document_shape_text.rs)在同一已打开 Duke package、样式和实际 part 关系上解析 txbxContent 片段，借用同一 source model 后完整恢复。继续使用项目现有块提取、table/paragraph/field 适配；不第二次 parse_docx、不用第二个外层 model 猜实际段落。临时 officeDocumentShapeText 经主任务同一 normalizer 回调进入 `shapeData.text.document`，不保第二份实时作者。
- [docx_shape_text.rs](../../crates/office-writer/src/docx_shape_text.rs)通过正文同一 `context.blocks/runs/table` 生成富 txbxContent，图片使用实际 relationship；主任务已将各 text.document.blocks 加入编号/表格/字段等共享准备。`text.geometry` 的 text-local→shape-local affine 写成实际透明 WPS 文本框，与实际几何形状进入一个 WPG；不输出不合法的 WPS txXfrm。共享 DiagramML 自己的 dsp:txXfrm 由 SmartArt 任务实现。
- [docx_shape_native_merge.rs](../../crates/office-writer/src/docx_shape_native_merge.rs)对现有 WPS 定向替换 geometry/fill/stroke/effects/text/placement，保未修改字段、table、图片和未知扩展。整体未知 WPG 的移动/尺寸通过包裹真实原组变换，填充/轮廓/效果只更新对应当前成员属性；没有把未知组重建成空矩形后写出。
- [docx_document_images.rs](../../crates/office-writer/src/docx_document_images.rs)复用现有 block image/imageAtom，写真实图片、裁剪、翻转、环绕与完整仿射。原图片属性与 closure 保留在来源，替换媒体或变换不静默清空原生效果。主任务已接正文和全部 story/note 的 writer hooks；同 part 多 host 身份重绑由主任务 importer 承担。
- [document_charts.rs](../../crates/office-parser/src/document_charts.rs)复用 native_chart 解析器读取当前 chart part、样式与真实嵌入工作簿数据，linked/literal 图用当前缓存向量；完整 native XML 和 closure 同时保留。typed DTO 是独立字段/记录及公共 chart presentation，不制造 worksheet owner。超出当前 typed 数据预算或未解释原生图时保整原生对象，未声称已经具备完整 typed 编辑。
- [docx_document_charts.rs](../../crates/office-writer/src/docx_document_charts.rs)复用本项目 XLSX chart writer，将作者数据写入真实嵌入 XLSX，并通过 c:externalData/package relationship 连接真实 chart part。图表在 WPG graphicFrame 中保旋转/仿射；内容和样式未修改时重放当前完整资源图，单独移动不覆盖 native chart 内容。原生 data/settings 修改后的所有未知 chart XML 属性局部合并仍需后续补齐，不能据此宣称复杂 chart 保真已全覆盖。
- 通用 name/description/visible/selectable 进入真实 wp:docPr 的 name/descr/hidden 和 a:graphicFrameLocks.noSelect；组内 chart/SmartArt 的 cNvPr/cNvFrPr 同步这些属性。当前 native 导入恢复实际值，来源重放会同步当前作者值；组合外层不继承首个隐藏成员，单成员隐藏不会把整个组隐藏。

所有转换仍运行在现有 parser/writer Worker 路径；本批没有额外主线程算法、商业 SDK、DOM 控件或第二套图表引擎。完整包/图片 JSON 与 base64 有必要复制，未提供端到端性能或零拷贝声明。

剩余工作包括：旧无实际引用内部快照的确定性迁移、跨不同定位基准的真实组合、完整未知成员 Canvas/typed 编辑、native chart data/settings 修改时的全部局部属性合并、复杂 txbx 内 SDT/批注/嵌入对象的所有来源准备、独立文字几何在 Office 改写后的语义折回及第三方 Office 视觉/重开。随后应集中补 closure 缺 part/循环/外部修改、图文图表/DiagramML混合组、多 host、删除/复制/移动、shear、富表格/图片/字段与独立 text geometry 草稿，再按统一安排运行测试、类型、构建、Rust/WASM、浏览器、Office 和性能验收。

实现中只读快照曾到326文件、226段脚本、22模板、15样式、3562本地引用、1200链接及66份 Rust 语法，errors=[]、productExecutions=0；该快照不覆盖其后尾项，最终只读结果由续接主线记录。所有65组继续未验收。

本子任务尾项实际执行只读审计 `node .research.local/office-readonly-audit.mjs --rust --since d01253c`：346文件、245段脚本、24模板、16样式、3766本地引用、1210链接、67份 Rust 语法，errors=[]、productExecutions=0；指定文件 `git diff --check` 通过。该数字含同时在途的其他子任务，仅证明当时读到的语法/引用/链接，不是类型、编译、行为、Office 或性能结果。后续再有改动需以新的静态快照为准。
