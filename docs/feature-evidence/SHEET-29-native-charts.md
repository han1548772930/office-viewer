# SHEET-22 / SHEET-24 / SHEET-29 原生图表读写

更新：2026-12-03。历史原生读写批从 2026-11-24 开始；当前实现收口见本页后续记录及 [Sheets 交接](IMPLEMENTATION_READINESS.md#sheet-readiness)。整体仍未验收。实现阶段的草稿后置安排已转入统一验证，下节分别记录本批真实通过项、失败修复和未覆盖边界；历史段落保留其当时状态。

<a id="native-chart-sheets-2026-12-03"></a>

## 2026-12-03 原生 XLSX 图表页读写与主图重建

固定公开依据为缓存 v1.6.0 的 [IChartSheetSnapshot](../../.research.local/univer-1.6.0/packages/sheets-chart/lib/types/models/chart-sheet-snapshot.d.ts)、[ChartSheetService](../../.research.local/univer-1.6.0/packages/sheets-chart/lib/types/services/chart-sheet.service.d.ts) 与 [页面尺寸声明](../../.research.local/univer-1.6.0/packages/sheets-chart/lib/types/common/chart-sheet-page.d.ts)，继续采用已有 [图表页命令及 Canvas 实现](SHEET-22-chart-editing.md#chart-sheet-page-2026-12-03)。本批没有增加 Ribbon、菜单或新的图表类型入口，常驻/扩展/上下文根增量均为 **0**。Office 宿主按 Microsoft 公开的 [Chartsheet](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.chartsheet?view=openxml-3.0.1)、[ChartSheetView](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.chartsheetview?view=openxml-3.0.1) 与 [ChartSheetProperties](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.chartsheetproperties?view=openxml-3.0.1) 结构独立实现；2026-12-03 实际读取上述三页，不推断 Univer 私有转换协议或声称 Excel 已实测。

- [Writer 宿主适配](../../crates/office-writer/src/xlsx_chart_sheets.rs) 和 [统一 XLSX 入口](../../crates/office-writer/src/xlsx.rs) 将版本化 `officeChartSheet` 输出为真实 `xl/chartsheets/sheetN.xml`、chartsheet workbook relationship 和 chartsheet MIME；源 Grid 仍为独立 worksheet。主图在 drawing 和 rootOrder 中排首，附属图、图片、背景图片、形状、嵌套组合、SmartArt 和水印继续走已有原生绘图/资源链路。图表页的背景节点按原生 children 顺序插入，不能落到页眉绘图前或 XML 根外。
- [OPC 清单](../../crates/office-parser/src/xlsx_parts.rs) 将 worksheets 与 chartsheets 分类保存，既有公式、表格、outline 消费者仍只接 Grid；[原生宿主读取](../../crates/office-parser/src/chart_sheet_sidecar.rs) 在图表/图片/形状恢复前补齐标签、按真实 workbook 顺序重排，并读取活动页、显隐、tabColor、缩放、fit 与原生属性/保护。图表、图片、组合、SmartArt、水印及打印 sidecar 同时扫描两种宿主，按实际关系解析 relocated parts，不依赖固定目录或旧 UUID。
- [Parser DTO](../../crates/office-parser/src/model.rs) 新增可选 `chartSheet`：`primaryChartIndex`、`zoomToFit`、`nativeProperties/nativeProtection/nativeViews`、`nativeProtected` 与 `nativeExtras`。原生主图以实际 drawing ordinal 表达；[归一化](../../packages/office-studio/src/parser/workbookCharts.ts) 只在该图成功导入后绑定新生成的 chart ID，保留原 DTO 作来源。缺主图、无效标志或未解决主图会明确拒绝导入，不将图表页当空白 Grid。
- 原生 content/objects 保护会映射到现有 `worksheetProtection` 编辑能力与候选事务守卫；当前用户不被赋予该原生锁的所有权，查看仍可用。仍保存 password/hash 等原始 XML，导出继续使用原生保护。这里实施的是保守的整页编辑限制；**Office 密码验证/解锁 UI 和分别放行 content/objects 的更细粒度策略尚未实现**，不能声称原生保护完整交互已完成，也不能只凭 XML 保留允许受保护图表被编辑。
- 自定义视图、legacyDrawing、webPublishItems、extLst 及其他宿主节点保存在 `nativeExtras`；复用已有 `document_drawing_package` 的有界 OPC 闭包保留它们实际引用的 XML/二进制/外链和子关系，写出由 `materialize_drawing_dependencies` 重绑定关系及资源。保留节点不能覆盖可编辑的主图、属性、打印或网格字段。**这些来源的原生结构/资源保留已接通，Office customSheetViews 的工作台切换编辑、未知扩展业务语义及 VML 对象编辑未因此获得实现**；不可把来源往返等同于这些功能可编辑。
- [打印写出](../../crates/office-writer/src/xlsx_print.rs)、[公共读取器](../../crates/office-io-common/src/sheet_print.rs) 和 [打印导入](../../crates/office-parser/src/sheet_print_sidecar.rs) 共用真实宿主路径。chartsheet 使用合法 pageMargins/pageSetup/headerFooter 与打印机/页眉媒体关系；worksheet 特有 printOptions/pageSetUpPr、fit 属性、分页符和网格打印名称在生成 native proof 前投影为图形页面，原始精确 print author 继续保存在已校验来源，存在语义投影时返回具体 warning。未放松旧 source fingerprint 判断。
- 图表页包含 cells、合并、表格、透视输出/源或网格规则时明确拒绝导出；原生 OLE 的 worksheet-only oleObjects 适配也明确拒绝，**图表页 OLE 可编辑/原生输出仍是具体开发缺口**。这些拒绝保留原模型与来源，避免静默丢弃，不代表相关 Pro 范围被删除。普通 Grid 的对应链路继续使用既有实现。

新增 [8 条 Rust 真实 ZIP/writer→parser 契约](../../crates/office-parser/src/chart_sheet_roundtrip_tests.rs)，覆盖 typed 部件、主图优先、源 Grid、native 重排/fit/显隐/tabColor、relocated part、精确打印 author 和打印机字节、图片/背景/组合、原生属性/保护、未知扩展的传递资源重绑定与拒绝丢失。统一验证阶段定向 **8/8 通过、0 忽略**，662 项过滤不计通过，日志见 [native 定向结果](../../test-results/final-batch-2026-12-03/sheets-native-chart-pages-fixed.log)。扩展 [4 条前端导入契约](../../packages/office-studio/tests/workbook-chart-io.contract.test.js)，覆盖 ordinal→新 ID、缺主图拒绝、完整 DTO+图源几何及受保护页 Facade 编辑拒绝；该文件最终 **11/11 通过**，见 [图表导入结果](../../test-results/final-batch-2026-12-03/sheets-chart-io-fixed.log)。[稀疏合并范围契约](../../packages/office-studio/tests/sheet-axis-dimensions.contract.test.js) 另新增 1 条：只存主格、合并延伸到默认轴以外时按合法末端扩展 rowCount/columnCount，不枚举区域格；该文件已在 [Sheets 定位轮](../../test-results/final-batch-2026-12-03/sheets-focused-contracts.log) 通过，相关用户高亮修正见 [SHEET-02](SHEET-02-selection-editing.md)。上述定位轮与主任务全量测试重叠，不重复累计数量。

实际失败修复包括：合法 chartsheet 跳过 worksheet 专用 CF 来源扫描（其 grid CF 在前置验证中明确拒绝）；背景图片的 owner-relative `r:id` 片段在真实宿主命名空间内解析，再按 chartsheet 顺序插入。打印草稿补齐六个必填页眉页脚文本键、图片草稿明确 absolute anchor；原生保护 Facade 断言等待真实异步拒绝，避免未处理 Promise。没有放宽 XML 前缀检查、CF 规则校验或保护策略以通过测试。

已执行只读 TypeScript/JavaScript 语法与相对引用检查、Rust 语法解析及三个新 leaf 的限定 rustfmt。统一阶段的类型/前端/四 WASM 构建、浏览器汇总由主任务记录于 [统一验证](COMMON-unified-validation-2026-12-03.md)；独立 Microsoft Office 重开、真实大样本性能/内存和上述实际开发缺口仍未完成。新增数据接口没有扩大 Worker 任务或产生 UI 控件；本批无性能达标、零拷贝或整体功能验收声明，SHEET-22/24/29 和完整 65 组保持 **未验收**。

## 来源与范围

- 固定 OSS：E:\rust_test\univer，v1.6.0，eaf4cfa04fabdbcfc922c692f3450459f8a29546。目录、设置和入口依据另见 [SHEET-22 审计](SHEET-22-chart-type-audit.md)。
- 固定发布类型 .research.local/univer-1.6.0/packages/engine-chart/lib/types/types.d.ts 的 IChartContext.plotVisibleOnly 明确声明缺省保留历史 true；这是公开声明，尚未核验上游运行效果。
- 本项目独立使用传统 SpreadsheetML/DrawingML 图表和 OPC 关系读写，没有使用 Univer Server、Exchange 或商业 SDK。
- 共享目录覆盖 barChart/bar3DChart/lineChart/line3DChart/areaChart/area3DChart/pieChart/pie3DChart/doughnutChart/ofPieChart/scatterChart/radarChart/bubbleChart/stockChart 共 14 种 XML plot。方向、堆积、百分比、3D、饼图拆分和组合系列分别映射；14 是 XML 节点口径，不表示 45 个目录入口已完成。

## 本批落盘

- crates/office-io-common/src/chart_{kind,options,color,xml}.rs：共享分类、强类型配置、颜色和有限预算的 XML/signature。
- crates/office-writer/src/xlsx_chart{,_series,_style,_bindings,_source,_warnings}.rs、xlsx.rs：原生系列/轴/图例/标签/趋势线/误差线和组合图；source manifest 保留原始嵌套设置，不建立第二份权威计算引擎。
- crates/office-parser/src/native_chart.rs、pivot_sidecar.rs、parser.rs：独立 chart part 读取、关系及 pivot 绑定、原生 drawing 几何保留、HSL lightness 和按 XML 顺序执行并逐步 clamp 的 alpha/color transforms。twoCellAnchor.editAs 进入 drawing behavior。
- packages/office-studio/src/parser/workbookCharts.ts、workbookNormalizer.ts：源工作表重映射，native ordinal → field identity，custom-error 源范围、bubble size/OHLC、完整设置和稀疏 anchor/EMU 几何。twoCellAnchor editAs=absolute 仍从单元格计算位置。
- 无法映射的对象登记 metadata.unresolvedOfficeCharts，原始 DTO/XML 保留在 sheet source；writer 拒绝静默遗漏图表。

## 原始名称系列设置

- 固定发布类型 `types.d.ts` 的 `seriesStyleMap` 和 `chart-builder/configuration/cartesian-series.d.ts` 的 `ChartPublicSeriesSelector`、本项目设置入口及字段映射依据见 [SHEET-22 审计 P13](SHEET-22-chart-type-audit.md)。本项目以 `options.namedSeries: { name, style }[]` 持久化；名称按原始源匹配，保留大小写、空白及空字符串，显示别名不改变 selector。精确名称、重名和未活动源的边界是本地规则，尚未核验固定版上游运行效果。
- 原生写出按全系列 → 数值字段 → 原始名称覆盖深合并；组合类型和主/次轴在覆盖与当前可见性筛选后校验。辅助表规划只读取角色，隐藏系列的绘图约束在重新变为活动源时生效。
- 分组 Bubble 使用真实 group 名；普通空 header 使用 `Series ${field + 1}`，未分组 Bubble 保留空 header。HLC/OHLC 的逻辑名为 `最高 / 最低 / 收盘`，字段设置共用 `closeIndex`，原生三个/四个向量仍分别引用其实际源字段。
- 重复配置名称返回 `CHART_NAMED_SERIES_DUPLICATE`；一个 selector 命中多个活动源返回 `CHART_NAMED_SERIES_AMBIGUOUS`。暂未活动的名称设置继续保留，且不套用到显示别名。
- 原始 options 已由 `AuthoredChartOptions { typed, source }` 包装层完整保存。typed surface 未映射的嵌套路径返回 `CHART_NATIVE_UNMAPPED_SETTING`，包括 Series/Point/Mapping 扩展；manifest 的保留不能作为 native Office 渲染等价的证明。
- parser 对相同 plot 的多个主/次轴节点保留原类型，例如两组 `bubbleChart`；只有不同 plot kind 才判组合。独立多源 Bubble 的完整领域导入适配仍是剩余项。

## 真实 helper 绑定

分组气泡、多字段分类、当前隐藏数据、按零值以及缺省气泡大小使用隐藏辅助工作表的真实公式引用；cache 不是唯一数据来源。

- 每个图表单独 helper，工作表名/ID 避让。A1 marker、隐藏状态和经核对的 manifest 共同恢复 ownership；原始 key 与重开后的 chart ID 分开，再次导出重建并复用经证明的 owner。marker 不匹配的用户数据不会被覆盖。
- 当前样本按手动隐藏、像素尺寸/零尺寸、worksheet filter 的 filteredRows、table filter 的存储 filteredRows 和折叠 outline 取舍。字段保留原始 identity；分类或 bubble/stock 主角色隐藏时输出零系列的原生空图。
- 分组用 EXACT 保持大小写；数字和对应 ECMAScript 字符串按同一组。ryu-js 负责数字文本身份；formula 引用组头。
- Y 的按零值与 X、size、自定义 error 的缺失状态有独立 vector key；组外样本保持 #N/A 掩码。缺省 size=1 也有公式引用，Y 编辑后不只依赖过期 literal cache。
- helper 已排除当前不可见数据，native plotVisOnly=0 允许 Office 读取隐藏辅助表；原始 authored plotVisibleOnly 保留。直接绑定继续使用 authored 缺省 true。
- helper 整本预算：1,000,000 cells / 64 MiB 文本；公式至多 8192 bytes，单元格文本至多 32767 UTF-16 units。预算不等于端到端内存或性能验收。

## P12 日期轴、轴标题与悬停设置

- 固定 v1.6.0 `chart-ui/lib/es/index.js` 的轴设置组件分别写 `axes[axis].titleStyle` 和 `titleAlignment`；`engine-chart/lib/types/enum.d.ts` 声明 `start/center/end`。`axis-title.operator.d.ts::applyAxisTitleStyle` 没有公开运行时，端点位置、反向轴与最终文字盒对齐仍未核实；本项目采用沿逻辑轴的位置语义，不将原生 `a:pPr@algn` 当作等价定位。
- `chart_options.rs` 增加 Axis/DepthAxis 的 `titleStyle/titleAlignment`、Mapping 的 `useDateAxis` 和 AxisPointer 四个样式字段。原生标题写入实际字体/颜色；位置字段留在经 signature 核对的作者 manifest，并返回 `CHART_NATIVE_AXIS_TITLE_POSITION`。外部原生标题恢复字体，不从段落文字对齐编造端点位置。
- `excel_date.rs` 和 `xlsx_chart_dates.rs` 使用工作簿日期系统；有效 numeric serial、严格 ISO 日历/时间/时区文字、serial 0 和 fictitious serial 60 有明确规则。数值/ISO 日期走现有公式 helper 的独立日期 vector；Y 的 zero 策略不会把缺失日期变为 epoch 0，分组外 X 样本仍是缺失。日期 helper 按当前文字语法生成真实源引用，语法形状变化需在工作台重新准备，numeric text 使用 Office locale 的 VALUE 转换并记录 `CHART_NATIVE_DATE_BINDINGS`。
- 普通 2D 分类日期写 `dateAx`、`baseTimeUnit=days` 和 `cat/numRef/numCache`；XY 写格式化 `valAx` 与独立 X 公式 vector；parser 从外部 `dateAx` 恢复 `useDateAxis`。3D/pivot 保留 date numeric labels 和作者配置，当前仍用分类轴，elapsed spacing 返回 `CHART_NATIVE_DATE_CATEGORY_SPACING`，宿主原生几何适配仍待实现。子日粒度在 Office 日期轴上的最终间隔、自动刻度和零日期标签未经过独立样本验证。
- 悬停 AxisPointer 是工作台渲染交互配置，写出保留完整作者字段并返回 `CHART_NATIVE_AXIS_POINTER`；没有将保留字段声称为原生 Office 悬停行为。
- `chart-input-preparation.ts` 在聚合/Top N 后同步投影 X/size；合并行坐标冲突或 synthetic Others 返回缺失坐标，Others 即使只归并一行也不带独立原始 record。日期血缘和日期坐标已计入 `chart-compute-memory.ts` admission estimate，此估算不是实测 heap/复制数据。
- 草稿增加 `tests/fixtures/charts/date-serials.json`，IO/TS 共用日期语义夹具；`chart-date-axis.contract.test.js`、writer helper 日期测试、parser 原生日期轴/真实 XLSX 读回测试覆盖相应协议。均未运行。图表浏览器编辑/撤销/保存、Office 重开及真实内存基准仍未验收。

## 待统一验证的草稿

### P14 渐变、纹理、原生差异与缓冲所有权

- 固定 v1.6.0 `engine-chart/lib/types/types.d.ts`、`chart-ui/lib/es/index.js` 的 paint 配置与工作台入口依据见 [SHEET-22 审计](SHEET-22-chart-type-audit.md)。本批原生适配参考 DrawingML 的 `a:gradFill/a:lin/a:gsLst`、`a:pattFill` 和 `c:plotArea/c:layout/c:manualLayout`；没有将原始配置保存等同于 Office 视觉等价。
- `chart_color.rs` 的 solid/linear-gradient 类型与 `chart_options.rs` 的 Series/Point paint 校验保留 2–256 个 stops、有限坐标、0–1 offset/opacity、CSS 颜色和未知字段拒绝。54 种 pattern preset 由共享枚举校验；`fillPattern` 缺省继承，显式 `null` 取消继承，两者分开读写。
- `xlsx_chart_paint.rs` / `xlsx_chart_paint_tests.rs` 写线性渐变角度、按 offset 排序的 stops、逐 stop alpha、纹理及 plot manual layout；作者原顺序留在经 signature 校验的 manifest。automatic gradient 的派生 stops 不写回作者 options；负柱与主/次反向轴按实际 series paint 单独处理。
- `native_chart.rs` / `native_chart_paint_tests.rs` 按 DrawingML namespace 识别渐变与布局，拒绝非法角度、非法 stops 和 namespace 碰撞。path/radial 渐变、无法等价的 fill bounds 和 patterned line stroke 保留源 XML并给出具体差异。当前诊断包括 `CHART_NATIVE_GRADIENT_GEOMETRY`、`CHART_NATIVE_GRADIENT_FILL_BOUNDS`、`CHART_NATIVE_AUTOMATIC_GRADIENT_UNMAPPED`、`CHART_NATIVE_PATTERNED_LINE_STROKE`。
- `workbookCharts.ts` 每次按宿主重新生成 `metadata.officeChartDifferences[chartId] = { index, reasons }`，原因去重；无差异时移除旧记录。非数组/null、空洞/继承项、非字符串或空原因不会生成半条成功记录，而是进入 unresolved；原始 DTO/XML 仍保存在 `sheet.source.charts`。
- `xlsx_chart.rs` 的 prepared numeric/date/category vectors 用 `Cow::Borrowed` 引用同一 ChartInput owner；直接数值读取只分配数值 vector，不再同时生成无用途的字符串数组。系列、统计和 string/number caches 直接追加到同一 chart part；默认 bubble size literal 用迭代器生成。XML escape 按字符串区间追加，避免全量 escaped cache/manifest 副本。所有 cache/series 追加检查 16 MiB 上界及 `try_reserve`，拒绝非有限 numeric cache；没有声称整个 writer 已零拷贝。
- signature 校验临时追加 closing 后解析再 truncate，不复制整份 XML；`chart_xml.rs::parse_with_reserved_nodes` 预留 manifest 的 3 个节点，使 writer 与最终 parser 使用同一 300000 nodes / 128 depth 上界。最终 part 仍有 16 MiB 限额。
- 增加 `xlsx_chart_buffer_tests.rs` 的 owner 指针、zero 策略源不变、Unicode/entities、共享 part 字节上界和 NaN/Inf 草稿；`native_chart_roundtrip_tests.rs` 增加 writer → 独立 parser 的显式/自动渐变、stop alpha、plot layout、pattern/null 继承草稿；`workbook-chart-io.contract.test.js` 增加 differences 成功/清理/拒绝草稿。全部未运行。
- 当前仍存在作者 manifest 的 JSON Value/字符串及样式局部字符串、signature XML 树等分配；整条写出峰值、复制字节、真实 Office 重开及图内视觉/几何等价均未验收，不据静态借用路径宣称性能达标。

### P15 瀑布图计算读取与权限边界

- `chart-tasks.ts` / `chart-results.ts` 使用协议 2 的多系列 `waterfallLayout`。密集控制数组校验逐 own index 拒绝空洞/继承项；额外 series identity / total-column 控制字节计入预算，结果 tuples、buffers、counts 与输入身份均验证。累计布局由 Rust `office-compute/src/chart/waterfall.rs` 产生，TS 无第二份生产累计引擎。
- 本地 `FChart.getComputedData/getComputedLayout/getComputedRenderCommands` 共用 Studio 的 `ChartStatisticsService`，多读复用一个任务，返回 clone，读取不写内容历史；这些是本地扩展，不增加固定上游 Facade 数量。
- 异步 continuation 再检查 signal 取消、unit/chart 身份、user、workbook revision、chart signature，并重新判断宿主/源 worksheet 与 source range 查看权限；不改内容 revision 的 ACL 更新同样受约束。非空 waterfall 没有合法 computed cache 时同步 layout/render 返回 `COMPUTE_NOT_READY`。
- `sheet.command.add-chart/update-chart/remove-chart` 在候选 mutator 中按真实图表宿主 `sheetId` 检查编辑权限，避免直接命令绕过 Facade 或只比较 worksheet 内容的保护路径。历史重放及其他批量对象入口继续按统一发布保护核对。
- Root 草稿为 `chart-waterfall-layout.contract.test.js` 和 `chart-computed-facade.contract.test.js`：硬编码独立 tuple、transfer 后入站 detached、完整输出拒绝、共享任务/cache clone、取消/版本/ACL 的 resolve→continuation 窗口。图表侧草稿和 Nn 默认行为详见 [SHEET-22 审计](SHEET-22-chart-type-audit.md)。均未执行。

- crates/office-writer/src/xlsx_chart_bindings.rs：grouped zero/raw errors/default size、当前行隐藏原因、多字段分类、主角色隐藏空图与刷新、ownership/reuse 和稀疏大源预算。
- crates/office-writer/src/xlsx_chart_series.rs：名称覆盖后的组合/次轴、隐藏后重新生效的约束、空名、精确分组名称、配置重名和活动源歧义、显示别名及 stock 逻辑字段继承。
- crates/office-writer/src/xlsx_chart_warnings.rs：未知顶层/嵌套控件保留、路径诊断和真实 native manifest 写出。
- crates/office-parser/src/native_chart.rs：饱和色 luminance、逐 transform clamp/alpha 顺序。
- crates/office-parser/src/native_chart_roundtrip_tests.rs：真实 XLSX writer → 独立 parser、组合系列/统计/轴/未知嵌套设置、namedSeries 组合覆盖和双轴 grouped bubble helper。
- packages/office-studio/tests/workbook-chart-io.contract.test.js：field remap、EMU/sparse geometry、ownership proof、unresolved reason、两种源方向和可见性缺省。

全部草稿未运行，Office 重开、浏览器编辑/历史和性能闭环未验证。

## 剩余差异与未核实项

- canonical helper 已有 literal/unbound、headerless/disjoint、多个独立 native bubble series、重复 Y field 及扩展组合的导入投影；旧五类限制已由后续实现替代，见 [当前交接](IMPLEMENTATION_READINESS.md#sheet-readiness)。这些不是本续批新增实现，真实文件和独立 Office 重开仍待验收。
- table filter 的 stored filteredRows 可能陈旧，尚需将本项目唯一 filter evaluator 的当前结果接入 export preparation；不能宣称表筛选源即时导出已经验收。
- aggregation/top-N、非饼图百分比标签仍缺 native formula adapter；独立 tick 样式/长度、circle radar、smooth area、rose/half pie 等有明确诊断。
- marker、hole、bubble scale、3D 尺寸和 stock gap 的 native 限制会 clamp。manifest 保存原值不等于 Office 表现完全相同。
- helper 的新增组、源可见性变化和数字分类的 Office 文本转换存在刷新/格式边界，返回 warning；仍需 Office 样本核验。
- drawing behavior 已解析，领域图表仍以像素 position/size 编辑；轴结构变换和再次 native 写出 behavior 闭环尚未完整。
- per-chart color map override、其他 DrawingML 色彩变换及原生类型专属完整参数还须补齐。
- path/radial 渐变、patterned line、tileRect/翻转及 scaled=false 已有真实几何/读写实现，见后续记录；非标准方向/部分图型的 fill bounds、复杂 shape 与独立 Office 视觉仍有差异或待验收。
- 无实测性能、复制/峰值内存和独立 Office 验证，保持未验收。

<a id="path-stroke-paint-2026-12-02"></a>

## 2026-12-02 Office 路径渐变与独立纹理描边

固定 Pro `engine-chart/lib/types/chart-builder/chart-color.d.ts` 的公开颜色仍是 `string | IChartLinearGradient`，`types.d.ts` 的 DeepPartial 将线性颜色作为原子值；本续批没有将径向颜色冒称该版本公开 API。Office 侧依据实际读取的 Microsoft [PathGradientFill](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.pathgradientfill?view=openxml-3.0.1)、[FillToRectangle](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.filltorectangle?view=openxml-3.0.1) 和 [GradientStop](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.gradientstop?view=openxml-3.0.1) Remarks，日期 2026-12-02：path 为 circle/rect/shape；fillToRect 四边是相对 tile 的百分比，正值内缩、负值外扩，焦点可以为区域或一个点。公开 Office 路径作为本项目 `path-gradient` 扩展，不替换原线性构造器。

`ChartPathGradient` 保存路径、四边 focus 与原始有序 stops；TS/Rust 验证普通对象、有限 Office 百分比、非反向 focus、色标数/范围/alpha，控制 DTO 不包含渲染器对象。公共 `chartPathGradient`、Builder/nullable patch/description/internal snapshot 都复用该领域类型与既有候选/历史。Ant 颜色属性可真实编辑路径类型、焦点与色标；线条属性增加独立 `border/line.fillPattern`，与已有表面/标记 `fillPattern` 分开。既有线性接口、根入口数和 Worker/WASM 协议不变。

`chart-path-gradient.ts` 将外部色阶 0 到焦点色阶 1 映射为矩形、椭圆和实际三角化形状的路径场；区域焦点不会被压成一个点。`chart-gradient-geometry.ts` 将场自适应分成有界三角形，最多 262144 条绘制指令，预算失败不发布该次 append 的部分结果。旋转标签保逆变换；环形/扇形共享完整形状三角形；3D 面复用作者空间。所有命令沿已有 Canvas2D/WebGPU 后端，ECharts 对不能用其单点 radial 表达的 Office 路径与纹理线条使用同一共享图形桥。柱/条/线/面积/饼、XY/气泡/雷达、stock 及现有特殊填充宿主均接真实绘制，独立描边纹理沿实际线条宽度和 dash 裁剪，前景/背景 alpha 不重复叠乘。wordCloud/graph/flow 的公开专属样式没有因此伪造一个 Office 图型。

Rust `chart_color.rs/chart_options.rs`、`native_chart_paint.rs/native_chart.rs` 与 `xlsx_chart_paint.rs/xlsx_chart_style.rs` 读写真实 `a:gradFill/a:path/a:fillToRect`、色标和 `a:ln/a:pattFill`；Strict 的 detached namespace 归一化复用原入口。线纹理不再误投影为表面填充，已实现项不再产生旧 PATH_UNMAPPED/PATTERNED_LINE_STROKE 诊断；tile/unscaled 的后续实现见下节，无效纹理和未能映射的布局仍保具体诊断与来源。原生 angle/比例舍入、复杂凹形 focus、抗锯齿边界、Office 各图型 fill bounds 仍需真实样本对照，不能从几何代码或 XML 保留推出像素等价。

新增 [路径/纹理合同草稿](../../packages/office-studio/tests/chart-path-gradient.contract.test.js)，复用 [公开 Builder/历史/保存专项](../../packages/office-studio/tests/chart-explicit-gradient-facade.contract.test.js)，并扩展 Rust paint、Strict/Transitional 和实际 ZIP writer→parser 草稿。覆盖区域/中心焦点、ellipse/rect/shape 差异、独立 alpha、模型保原、预算失败、六类真实图形输出、undo/redo 和保存重开。所有新增草稿均未运行；只做语法/引用与 rustfmt 只读核对，测试、类型、构建、dev、浏览器、Office 和基准继续后置。没有性能优化或零拷贝达标声明，SHEET-22/29 与完整 65 组保持 **未验收**。

<a id="native-source-close-2026-12-03"></a>

## 2026-12-03 当前来源、权限与跨簿依赖收口

固定 OSS 的 `packages/engine-formula/src/functions/lookup/{indirect,offset,index}/index.ts` 将动态地址保持为 reference，并保留调用格的行列上下文；固定发布 `engine-chart/lib/types/types.d.ts::IChartContext.plotVisibleOnly` 的默认 true 继续作为公开声明依据。本项目复用既有公式求值器解析这些引用，不推断闭源 chart runtime 如何实现追踪。顶部目录、命令 ID 和入口计数没有变化。

`chart-native-formula-source.ts` 为一次当前图源准备复用 `createFormulaExpressionSession`。`readExpressionReference` 使用真实 helper/owner 地址及导入别名；范围策略在 INDIRECT 文本、OFFSET/INDEX 参数、选择分支、公式依赖和最终源值读入前校验。直接转发到公式格、纯算术中继与合并区域也用同会话追踪，避免读取未经许可的旧缓存；拒绝、取消和预算错误保留原始原因。普通计算错误保留已经读取的足迹，计算数组不虚构一个工作表坐标作为可见性来源。

`chart-native-source.ts` 保持现有 affine spans 压缩，动态 reference 和合法 spill 子格映射到当前源点；源行/列的手动隐藏、筛选、表级筛选及 outline 折叠同用 `chartSourceVisibility`。spill owner 必须属于当前 helper，坐标/offset/保存 footprint 一致；owner 在图源之外仍进入读取权限，当前返回范围缩小时拒绝旧子格。`ChartStatisticsService` 与公开/打印准备守卫均接内部 `assertNativeSourceRead`，继续在 continuation 检查当前 owner 和完整足迹。稀疏公式索引、实际 `calculatedCells` 的 48 字节/格保守估值、读域与 trace 共用预算；估算不是实测内存。没有调用 finish，没有修改作者模型、计算缓存或内容历史。

跨簿导入原先将 helper 标志只放进 `chartDependencyImport.sourceMetadata`，复制后丢失当前来源追踪。`chart-source-import.ts` 现在保留 `officeNativeChartData.version=1` 的角色和 veryHidden，旧 bindings 留在 provenance；合法 spill 的 anchor/完整当前 footprint 进入同一依赖闭包和 ACL，owner sheetId 同其他依赖一起重映射。复制后的公式、名称、动态别名、隐藏原因与内部保存重开沿现有模型/候选事务，不从原工作簿取可变数据。

继承的 tile/unscaled 收口已在现有 `chart-gradient-space.ts/chart-gradient-geometry.ts`：真实 tileRect、负 tile 索引、相邻翻转、scaled=false 的角度和按实际图形裁剪；Rust 颜色/paint 读写及 Ant 属性已有对应字段，`chart-gradient-tiles.contract.test.js` 也已存在。本续批只更新旧缺口描述，不重复改写这套实现。Office 图型的 fill bounds、复杂凹形/焦点和抗锯齿效果仍须真实样本核验。

新增 [当前原生来源合同草稿](../../packages/office-studio/tests/chart-native-source.contract.test.js) 覆盖两种源方向、独立隐藏点、动态/命名/表源、R1C1 实际地址、选择分支、递归拒绝、合并/空白/参数 ACL、别名、spill 映射及收缩、取消/owner/数组预算、跨簿角色/owner 重映射和内部重开、服务在 Worker 分配前拒绝。草稿尚未运行。实际 UI 编辑→重算→图表→undo/redo→Office 导出/独立重开及真实性能仍在统一验证范围内；JSON 重开不作为 Office 互操作证据。SHEET-08/09/11/22/29/30 和全部 65 组仍 **未验收**。
