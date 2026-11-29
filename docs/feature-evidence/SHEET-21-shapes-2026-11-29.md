# SHEET-21 / SHEET-19 形状与连接器续接证据

日期：2026-11-29。状态：实现中、未验收。当前阶段仅实现和静态审阅，测试、类型检查、构建、WASM、浏览器、Office 往返与性能均后置。此前摘要中的 SHEET-20/19 形状简称在本台账更正：完整架构编号为 **SHEET-21**（SHEET-20 是十字高亮），图片裁剪扩展归 SHEET-19。

## 固定依据

- OSS `E:\rust_test\univer`，v1.6.0 / `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。
- 固定研究包 `.research.local/univer-1.6.0/packages/{sheets-shape,sheets-shape-ui,shape-editor-ui,shape-editor,engine-shape}/lib/types` 与 `lib/es/index.js`，均1.6.0。没有安装、导入或运行商业 SDK。补充 `shape-editor` 归档22758字节并校验distribution SHA512；快速样式公开配置为shape28、line12、text5，共45项，当前普通形状gallery使用前两类40项。
- `engine-shape`旧研究目录中另有1.5.2归档，已排除；新增1.6.0归档2508204字节并核对 npm distribution SHA512。
- 代码检索经纯 TypeScript AST 格式化后保存在相同研究目录的 `*.pretty.js`。本文行号是这些可复查研究副本；类型引用行号见 [Facade 清单](SHEET-21-shape-facade-v1.6.0.txt)。解析研究代码没有执行商业bundle。
- 普通预设几何独立采用 [Apache POI 5.4.1 固定公开标准数据](../../third_party/apache-poi-shapes/SOURCE.md)，按许可证保留源XML、LICENSE、NOTICE；本项目Python生成187个 DrawingML 定义，全部17种guide运算、3622 guides、320 paths、243调整柄。不是复制商业引擎算法。

## 顶部与上下文入口清点（实现前固定）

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

## 格式面板、内置控件及浮动区完整目标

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

## 当前模型、服务、命令与边界

- 唯一作者为 `SpreadsheetSheet.shapes:SheetDrawingShapeDTO[]`，变换/来源/placement/shapeData同一owner。legacy style/text仅入站读，归一到shapeData，原样在metadata保留；无第二套类型/调整值权威。
- `features/sheet-shapes` 分离严格normalizer、静态catalog、DrawingML guide evaluator、SVG parser、放置投影、连接器、Canvas raster、public投影/输入、SmartArt树与layout服务、native导出瞬时投影。
- 命令通过 `api/sheet-shape-commands.ts` 注册。命令输入先descriptor完整DTO检查，AbortSignal独立。修改按版本/历史/用户/宿主和前后范围校验；`OfficeStudio.commitWorkbook`一个事务。UI binder为实例/工作簿所有，不共享跨文档状态。
- `api/shapes.ts` 为共享live Facade，`ShapeHandleHost`负责当前投影read/list、patch、arrange、remove、SmartArt转换和live handle；`api/sheet-shapes.ts`保留Worksheet宿主与原构造，并单独提供placement。Docs使用同一个共享paint/text/connector内核，不能伪造sheetId。固定Facade共有Worksheet3 unique、FSheetShape3、FShape64、FConnector17（含override）、FShapeText19；声明清单记录真实签名，存在未接行为不能按方法数量报完成。
- 公共`SHEET_SHAPE_PLUGIN`只含`{[sheetId]:[{id,name?,shapeType,shapeData}]}`；完整frame在`SHEET_DRAWING_PLUGIN` drawingType1。`officeSheetShapeProjection`同时比较fixed内容、frame、transform、两种marker及exact author；FNV64加长度只用于变更比较，不是安全签名。只有全部匹配才恢复精确扩展；外部编辑覆盖旧扩展，旧作者来源保留。公开资源默认替换同ID canonical缓存；明确的canonical作者输入可选独立authority合同。不能归一的当前公开行保资源/诊断与previousAuthors，不继续画旧canonical冒充当前内容。只替换已消费或现有canonical ID；未识别资源行继续保留。
- `sheet-shape-native.ts` 仅在detached Office导出适配添加瞬时`officeShapeGeometry/officeShapeTransform/officeShapeDiagnostics`；普通preset原生、SVG和custom用同一evaluator展开数值路径。shear做真实路径投影；文字shear无法原生表达、弧转三次近似、guide展开均明确诊断，原作者通过native来源保留。
- 画布/范围截图/打印使用共享raster；最终WebGPU优先/2D合成。可见/可选状态、轮廓命中、共享绘图选区/冻结分区/混合层级复用既有内核。当前主线程TS大批几何仍待Worker/Rust迁移与实测阈值，不能称已达性能目标。

## 本次恢复后的真实修正

1. Ant格式面板、选择器、Ribbon、对象列表和文字对话框接到同一命令。Panel放置方式只发kind，由宿主按真实行列axes推marker；描边颜色避免生成strict DTO拒绝的undefined。Canvas双击直接携带命中对象ID；floating-toolbar operation实际控制形状浮条显隐，不写内容历史。共新增常驻根2、上下文根13（分类口径如前）；本地常规声明承接打印批74到76，不增加固定OSS63，不代表验收完成。
2. `shape-affine-transform.ts`统一setter/update/旋转/翻转，保留局部坐标basis，通过matrix缩放调整尺寸。旋转/反射作者分解在列方向相符时保留，允许placement正向缩放，外部改变方向后失效。`shape-adjustments.ts`按真实guide范围clamp，并投影固定public调整柄字段；仍未接Canvas调整柄拖拽。
3. Connector fixed依据另核对 `engine-shape.pretty.js:7869–7883`：getter返回`{point:host-world,binding}`，`getRoutePoints()`只返回中间点；setter由host-world转local，解绑保可见点，arrow返回数字枚举。通用pick由数值path决定shape内容命中，可命中作者frame外的连接线路径；新增paneLayouts可选includeOutsideFrame只用于此候选路径，不改变其他调用。
4. `sheet-shape-dependencies.ts`收incoming connector依赖、引用目标及真实world route范围。shape命令检查old/candidate edit footprint和目标view footprint；SmartArt转形状先解绑存活外部连接。主线shared drawing remove/transform也接相同解绑/派生范围，需由草稿和后置验证确认整个闭环。
5. `sheet-shape-text-model.ts`把plain/runs转为共享Doc blocks；`sheet-shape-text-edit.ts`用Docs `format-text` / `format-paragraph`修改真实富文本并保链接、原结构和未知public ts。`FShapeText.setTextStyle`复用现有`documentRunStyleFromBody`，Panel/Ribbon文字格式通过textPatch走同一命令；文本框Facade输出固定horz/vert、noAutoFit/normAutoFit和none/square枚举。字体/方向、换行与复杂段落的真实画布效果仍未运行验收。

共享UI允许Docs直接使用host-neutral shape：格式面板支持showPlacement=false与placement slot；Ribbon允许注入宿主commandIds；Picker/Color/Preview/TextDialog不引入worksheet身份。Preview使用零host offset，未把网格header画入图标。

本次自有新增草稿（与主线shared-input/shared-io分开计数，全部未运行）：

| 文件 | 声明 / 计划用例 | 覆盖 |
| --- | ---: | --- |
| `sheet-shape-geometry-authoring.contract.test.mjs` | 15 / 15 | 仿射/反射/缩放hint、范围clamp、极坐标柄、guide、SVG、native路径extent、连接解绑、placement、grapheme/富文本、frame外命中 |
| `sheet-shape-public-projection.contract.test.mjs` | 10 / 10 | exact proof、属性顺序、内容/transform/两marker冲突、扩展单改、资源替换/authority、unresolved、错误owner |
| `sheet-shape-facade-history.contract.test.mjs` | 12 / 12 | 无sheetId宿主、同一patch、world endpoints/route/arrows、ITextStyle、textbox枚举、live移除、单历史、删除解绑、保护route、stale/getter |
| `sheet-shape-workbench.browser.test.mjs` | 3 / 3 | 不同目标双击、Ant真实marker、synthetic composition、历史与重开；不声称原生IME/WebGPU/Office验收 |
| 合计 | 40 / 40 | 执行0 |

## 当前未完成及验收边界

完整目标继续包含：格式面板/Ribbon全部固定内控；对象列表所有绘图owner（当前只有shapes）；Canvas调整柄/端点/site拖拽、取消和单历史；每个图案/渐变/图片属性、阴影/光晕/倒影/柔化/3D/sketch实际绘制；全部SmartArt布局catalog与语义程序/拓扑保真、完整public SmartArt/通用RichTextValue合同；公式形状依赖重算与动画；连接线路由/碰撞/圆角；完整富文本表格/图片/LaTeX绘制、resize/ellipsis/autofit；异步远程图片准备；跨表复制与混合native组合。当前category基础SmartArt布局、字段或方法存在均不能视为这些能力完成。

上述40自有草稿不替代完整schema预算、复杂拓扑、native样本、跨模块复制和渲染/性能场景。统一验收还需类型/构建/Rust/WASM、IME/焦点/主题、WebGPU失效回退、Office独立重开及同数据集性能。当前没有功能通过结论。

只读检查：本次中间快照扫描全部在途190文件、128段脚本、11模板、8样式、2396处本地引用、1162个文档链接，错误0、产品执行0；此计数包含并行任务，不能当本feature文件数。27份本feature core/API的identifier-only import扫描unused0；4测试文件和1fixture的`node --check`仅语法通过。相关已跟踪文件`git diff --check`无空白错误，仅LF/CRLF提示。后续代码静态结果以最终交接为准；这些不等同类型正确、测试通过或真实交互验收。
