# SHEET-21 Canvas 手柄与 SmartArt 实现增量（未验收）

本记录续接 [形状首批](SHEET-21-shapes-2026-11-29.md)，没有替代完整目标。固定源码为 `E:/rust_test/univer` v1.6.0、commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。研究 npm 声明包位于忽略目录 `.research.local/univer-1.6.0/packages`。只读 AST 提取、JSON 计数和链接检查不代表运行验收。

## 来源和机器清单

- [生成器](../../scripts/generate-sheet-smart-art-catalog.mjs)只读 TypeScript AST、标准 DiagramML 指令声明、可观察模板缓存及公开目录事实，不 import/执行商业 bundle；[逐 ID 清单](SHEET-21-smartart-catalog-1.6.0.json)记录包内容 SHA256、版本、159 IDs、类别、145 缓存变体及残余 IDs。
- 固定 `engine-shape/lib/types/smart-art/{smart-art-layout-program,smart-art-layout-template,smart-art-operation,smart-art-topology-profiles.generated,smart-art-color-style,smart-art-quick-style}.d.ts`；`shape-editor-ui/lib/types/views/smart-art/{smart-art-layout-catalog.generated,smart-art-layout-gallery-catalog.generated,SmartArtRibbonControl,SmartArtTextPane}.d.ts`。
- 颜色程序同时参考 Microsoft 的 [Tint](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.tint?view=openxml-3.0.1)、[Shade](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.shade?view=openxml-3.0.1)、[LuminanceModulation](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.luminancemodulation?view=openxml-3.0.1) 可观察语义；按有序声明处理tint/shade、alpha、HSL hue/sat/lum、通道和gamma转换，保原definitions。
- AST 声明事实：catalog 159 unique；gallery 215行/159 unique，分类 `list38/process47/cycle16/hierarchy13/relationship37/matrix4/pyramid4/picture32/timeline9/team4/textCard11`；program159/55530 rows；cache159/145 variants/4887子对象；semantic153；topology159；quick14/color38。缺 catalog/program/cache IDs 为0，六个没有独立 semantic overlay 的 IDs 保留在机器清单中，没有把overlay缺席推断成能力缺席。
- 固定 `ShapeTypeEnum` 和上批普通 picker188/9、常驻76及普通context13计数不变。本批普通常驻根增量0。SmartArt 本地专属上下文为共享create/layout/style/reset四个控件根加原有两个advanced入口；固定 `sheets-shape-ui` bundle没有注册这些SmartArt根，故本地tab采用 `office-studio.ribbon.smart-art-design`，不冒用已核实的普通context计数。

## 已写入实现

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

## 验证状态与残余

- 最新只读全局快照：348文件/247 scripts/3774引用，AST/Vue解析与引用错误0；58自有文件identifier-only import扫描无unused。此数字会随其它任务写入变化，不是累计功能统计。
- 上批40草稿仍保留；本批此前已写的18手柄contract、5history、4browser共27声明仅`node --check`，未执行。按用户最新“先实现，再批量加测试”，当前不再新增草稿。
- product tests、typecheck、build、Cargo/WASM、dev、浏览器、Office往返、性能/大样本均未运行。159布局全部未验收，机器清单保全部acceptancePendingIds；动态分支/拓扑与视觉的实现核实也单列，不把数据缺ID为0当成功能覆盖证明。
- 继续项包括：复杂命名约束、分支及布局绘制顺序的逐定义核对；所有scene/material/灯光/透视预设可观察效果；Canvas子对象完整键盘与IME/冻结pane交互；native独立文字相对shear及其它Office未知内容保真；大型图Rust批量几何/约束路径与可复现预算/取消基准。统一补测试和统一运行验收仍在这些实现之后。

## 原线程恢复后的程序与文字输入续接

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

## 显式主题计算上下文续接

2026-11-29继续读取固定SmartArt程序与`shape-type.d.ts`的theme/styleReference合同，并核对Microsoft [FontScheme](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.fontscheme?view=openxml-3.0.1)、[DrawingML主schema](https://github.com/dotnet/Open-XML-SDK/blob/main/data/schemas/schemas_openxmlformats_org_drawingml_2006_main.json)中clrScheme/fontScheme/fmtScheme及style reference的公开定义。

- 新`sheet-smart-art-theme.ts`从当前shape的`metadata.officeSmartArtSource.themeXml`、其次`officeShapeSource.themeXml`解析严格/过渡DrawingML namespace。纯解析器可用于Window/Worker/headless，不使用Worker没有的DOMParser；XML实体/属性/标签/多根/namespace有显式校验，不执行DTD或实体声明。来源16MiB、节点100000/深度128；派生缓存最多8项、来源加序列化数据32MiB并冻结。缓存字节不是实测JS堆峰值，仍须后续基准。
- 派生`SheetSmartArtTheme`保存颜色、major/minor字体与脚本补充字体、填充/背景填充/线条/效果样式矩阵和sourceSignature，仅作为显式计算options。原始definitions和真实来源XML保持作者，不将派生RGB重新覆盖native schemeClr；固定catalog的显式RGB常量仍保原源码契约。
- `sheet-smart-art-style-program.ts`将当前style label中的fillRef/lnRef/effectRef/fontRef解析到同一主题矩阵，支持phClr、有序color transforms、none/solid/gradient/pattern、线宽/虚线/端点/连接、effects/scene/sp3d字段。字体按latin/eastAsian/complex-script及真实脚本选择，已有作者文字覆盖仍优先。复杂主题图片关系、clrMap覆盖和全部物理effects仍须继续；存在数据字段或适配分支不作为最终等价证据。
- 同步`applySheetSmartArtOperation`、`layoutSheetSmartArt`、matching cache、程序presentation、无native cache导入、Facade单次/update/async、UI/standalone及Canvas候选都显式传同一主题。主线`api/sheet-shape-commands.ts`同步取原作者主题，Docs命令由Docs子任务接同一helper；未新增domain作者字段。
- 专用SmartArt Worker协议提升到2，request显式携带可克隆theme，context增加themeSignature；input序列化字节和估计工作预算包含主题。prepared结果校验作者、操作及主题三项签名，宿主/revision/user/selection仍复验；不兼容旧Worker1。必要structured-clone复制仍计量，不宣称零拷贝或达标。
- 共享`SheetSmartArtPanel.vue`纠正Ant Tabs内容slot为`contentRender`/`item`。依据`docs/llm.md`和Context7返回的[官方Tabs文档](https://github.com/antdv-next/antdv-next/blob/main/docs/src/pages/components/tabs/index.en-US.md)；Context7没有1.8.3独立索引，服务返回现行文档，未据此声称实际UI已运行。

本主题续接限定23份SmartArt相关脚本只读语法及165处引用通过，productExecutions=0，diff通过。新增测试0，所有类型/构建/Worker/WASM/浏览器/Office/性能验证后置；原目录和根数量保持，所有65组仍未验收。后续程序/主题资源增量另列，不能用本快照覆盖它们。
