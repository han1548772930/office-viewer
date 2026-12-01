# 图表标题、副标题、图例与线面样式

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-22 / SHEET-24：通用图例选择、换行与位图宿主交互](#sheet-22-legend-selection-wrap)
- [SHEET-22：折线与面积的 Line / Smooth / Step](#sheet-22-line-and-area-styles)
- [SHEET-22 / SHEET-24：标题真实命中、Ant 浮栏与拖动提交](#sheet-22-title-direct-editing)
- [SHEET-22 / SHEET-24：主、副标题对象配置与四边绘制](#sheet-22-title-subtitle-contract)

<a id="sheet-22-legend-selection-wrap"></a>

<a id="sheet-22-legend-selection-wrap--sheet-22--sheet-24通用图例选择换行与位图宿主交互"></a>

## SHEET-22 / SHEET-24：通用图例选择、换行与位图宿主交互

2026-11-25。本轮是图表局部前端实现，全部保持 **未验收**。仅静态阅读源码、补丁和 `git diff --check`；没有运行测试、类型检查、构建、开发服务、浏览器、Rust/WASM 或性能基准。45 项图型目录和下述测试草稿不代表完整图表能力已经完成。

<a id="sheet-22-legend-selection-wrap--固定来源与入口"></a>

### 固定来源与入口

- 固定 Univer 源为 `E:\rust_test\univer`，v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。商业包只作本地静态参考，没有安装商业 SDK 或调用其服务。
- [ChartLegendSection 声明](../../.research.local/univer-1.6.0/packages/chart-ui/lib/types/editor/sections/ChartLegendSection.d.ts) 包含 position、wrap、selectMode、visualMapType 和字体字段。[chart-ui ES](../../.research.local/univer-1.6.0/packages/chart-ui/lib/es/index.js) 的 `Gs` / `Xs` / `Qs` 记录了相关显隐条件：wrap 只用于上/下位置，Heatmap 不显示通用换行/选择，组合饼图不显示选择。
- [engine-chart 归档](../../.research.local/univer-1.6.0/archives/engine-chart-1.6.0.tgz) 中 `package/lib/es/index.js` 默认 `legend.selectMode = 'close'`；`xAe = {single:'single', multiple:'multiple', close:false}` 转换到渲染器选择模式。`R8` 对水平 wrap 使用 plain，其余使用 scroll；WordCloud（类型 512）直接跳过通用图例。
- [公开配置类型](../../.research.local/univer-1.6.0/packages/engine-chart/lib/types/chart-builder/chart-types.d.ts) 的 `ChartLegendSpec = boolean | IChartLegendOptions`，字体 color/fontSize/bold/italic/family 为顶层字段。[Builder](../../.research.local/univer-1.6.0/packages/engine-chart/lib/types/facade/f-chart-builder-base.d.ts) 与 [FChart](../../.research.local/univer-1.6.0/packages/engine-chart/lib/types/facade/f-chart.d.ts) 声明 setLegend/clearLegend；[Facade Enum](../../.research.local/univer-1.6.0/packages/engine-chart/lib/types/facade/f-enum.d.ts) 使用 `ChartSelectModeEnum`、`ChartLegendPositionEnum`，位置包含 Hide。
- 本轮在现有图表上下文设置内新增 **2 个作者配置行**：图例换行、图例选择模式，各有独立恢复动作。选择模式有 single/multiple/close 三个值；值数量不计成功能数量。静态行序为现有显隐、位置、换行、选择模式；Heatmap 原有 visualMapType 行继续保留。未新增常驻 Ribbon、扩展或溢出根入口，完整顶部工作区清点仍以[图表审计](SHEET-22-chart-type-audit.md)为准；固定版完整行列布局和最终视觉顺序未验收。
- Heatmap 已有 continuous/piecewise selector 及其 API。本轮复查上游 visualMap 为 `selectedMode:false, calculable:false, realtime:false`，没有添加虚构的色阶点击过滤。
- 本地 ECharts 锁定 6.1.0（package.json 与 pnpm-lock）。Context7 的 `/apache/echarts-doc` 用于 selectedMode、legendSelect/legendToggleSelect、legendScroll、plain/scroll 和组件注册参考；最终查询指定 6.1.0，但返回 master 文档。较早 6.0.0 查询已纠正，文档查询不是本地运行验证。

<a id="sheet-22-legend-selection-wrap--模块归属作者配置与视图状态"></a>

### 模块归属、作者配置与视图状态

- [model.ts](../../packages/office-studio/src/domain/model.ts) 只增加 `ChartLegendSelectMode` 和可选 `legend.selectMode` / `legend.wrap`。现有 `legend.font` 继续是规范化持久结构；没有保存 renderer 对象、函数或选择名称。
- [chart-legend.ts](../../packages/office-studio/src/features/charts/chart-legend.ts) 集中类型能力、配置校验、字体归一化、图例项目、几何和派生视图过滤。公开 setLegend 接受 boolean、对象、Hide 和扁平字体字段，也保留本地 nested font。nested font 替换本地字体对象；同时给出扁平字段时，扁平字段优先。字段校验在候选替换前完成，字体解除调用者引用，顶层字体不会由该 API 写入持久 legend。
- [chart-engine.ts](../../packages/office-studio/src/features/charts/chart-engine.ts) 复用上述校验，并去除恢复操作产生的 undefined 图例字段。[facade.ts](../../packages/office-studio/src/api/facade.ts) 的 Builder/FChart setLegend 和 clearLegend 使用同一配置路径；Builder clear 删除草稿配置，live clear 明确清除字体、选择模式和换行，再恢复该图型默认显隐/位置，避免被旧配置的合并逻辑保留。Hide 规范化为 visible=false，保留原有位置。[index.ts](../../packages/office-studio/src/index.ts) 导出 `ChartLegendPositions`、`ChartLegendSelectModes`、`ChartLegendSpec`，Facade 以固定上游 Enum 名暴露这些值。
- 作者配置仍经 detached draft / `sheet.command.add-chart`、`sheet.command.update-chart` → OfficeStudio 内容事务，沿用权限、按文档历史和保存模型。本轮没有另建图例内容命令或权威计算引擎。
- [echarts-renderer.ts](../../packages/office-studio/src/features/charts/echarts-renderer.ts) 单独拥有 selected names 与 scrollDataIndex。图例点击、分页是 view operation，不产生内容 mutation、撤销记录、文档 revision 或保存字段；只读可见图表允许这些查看操作。新名字默认可见，旧名字按同名保留，删除的名字丢弃；single 始终选中恰好一个有效名称，multiple 可以全部关闭，close 禁止选择并保持分页可用。
- 同名有效选择/当前分页保留于缓存重绘、尺寸、DPR、主题和来源刷新；改变模式重建该模式的默认选择。关闭并重开宿主会重新建立初始视图选择，仅作者配置保存。没有声称图例 view state 已进入协作、远端广播或内容历史。
- 功能归属为 charts 的模型适配/纯几何与主线程位图视图交互；重建只消费既有 derived/prepared statistics，不启动 Worker/WASM 求解。`chart-derived.ts` 的 optional legendSelection 只用于派生视图，未加入作者 DTO 或 Worker 请求。布局仍使用既有纯计算/Worker 边界，本轮未改 WASM 平台协议或线性内存所有权。

<a id="sheet-22-legend-selection-wrap--实际绘制与输入接线"></a>

### 实际绘制与输入接线

- [chart-settings-controls.ts](../../packages/office-studio/src/features/charts/chart-settings-controls.ts) 以既有 ChartSettingsFields 的 `antdv-next` Form.Item / Select / Switch / Button 接入新增行。显隐与恢复按类型/位置判断；没有新增原生可替换输入控件。继承统一 ConfigProvider/token，主题、焦点恢复与 IME 仍需浏览器验收。
- [chart-layout.ts](../../packages/office-studio/src/features/charts/chart-layout.ts) 与 [chart-draw.ts](../../packages/office-studio/src/features/charts/chart-draw.ts) 共用图例项目与固定槽位几何；`chartPlotFrame` 新增可选 legendCount 参数。[chart-relation-layout.ts](../../packages/office-studio/src/features/charts/chart-relation-layout.ts) 提供真实分类数，使 Worker 预排布和显示图例的预留区域一致。
- [echarts-option.ts](../../packages/office-studio/src/features/charts/echarts-option.ts) 统一 native legend；共享 DrawCommand 路径用空 native pie series 提供图例名称和 action 契约，图表实际内容继续由共享 Canvas 场景绘制。重建过滤真实 marks/指针可命中对象，不用提示消息模拟功能。原生日期轴和 Radar 的指示线复用初始绘制范围、类别位置和雷达范围，只替换视图数据，防止过滤后另算范围而错位。
- 柱/线/散点等按系列过滤，饼/漏斗/仪表按分类过滤。普通柱图剔除无 points 的系列槽位；Boxplot 的样本分布和异常点可分别过滤。Waterfall 过滤实际角色 marks/相邻 connectors，保留已有累计结果、原类别和布局边界。Relation 过滤分类节点/连带边，未分类节点继续可见并保留节点索引/坐标。Sankey 过滤节点/连带边、隐藏命中带并保留拓扑索引；[chart-sankey-interaction.ts](../../packages/office-studio/src/features/charts/chart-sankey-interaction.ts) 的 optional baseScene 保存未过滤的拖动位置。空 graph scene 继续保留内容 group 和恢复所需 view metadata。
- TreeMap/Sunburst/Chord/WordCloud 不绘通用图例。Heatmap 保留自身色阶，不接通用 selection；组合饼图隐藏 selection。没有把这些固定类型条件当成未实现能力的永久禁用替代。
- [echarts-legend.ts](../../packages/office-studio/src/features/charts/echarts-legend.ts) 隔离真实 Canvas 命中适配，沿 `findHover().topTarget` 的祖先读取锁定 ECharts 6.1 的 `__legendDataIndex` 和 `pagePrev/pageNext` 名称。它们是 **内部实现依赖**，不是公开 API；升级依赖必须复核。原生 data 名称序列保留重复/空项以维持索引，selection 按有效名称去重；同名项联动。
- [ChartOverlay.vue](../../packages/office-studio/src/components/ChartOverlay.vue) 先命中图例，再判断对象拖动。按下/释放须命中同一项目且屏幕移动不超过 4 px，才能执行；图例交互不 emit update-chart。native action/setOption/refresh 失败时保留旧选择、分页和指针场景，失效缓存并重绘旧视图，同时反馈错误。恢复时保留同一作者帧内的 Sankey 拖动位置与 Relation viewport。

<a id="sheet-22-legend-selection-wrap--本地差异与未核实项"></a>

### 本地差异与未核实项

- 图例文字使用有界固定槽位和 truncate，使纯 Worker 布局不依赖 DOM 字体测量。水平 wrap 超过约 40% 画布高度预算时退回 scroll，保证入口可分页到达；侧向图例使用 scroll。它与上游按 native 文本尺寸排布有差异，超长文本、字体 fallback、极小图表、分页按钮空间和实际换行效果未验收。
- 百分比堆积过滤目前保留 prepared 百分比，没有确认上游隐藏系列后是否重新归一化至 100%。3D 的真实 marks 会过滤，但各变体系列槽位/投影布局尚未逐图核验。
- Waterfall/Sankey/Relation 保留原始累计或布局是当前 view 契约；上游选择后重排/累计语义、转图型前后行为和全部 45 图型闭环仍未核实，不能标为全部通过。
- 内部图例命中适配、分页 clipping、空/重复名称、single 初始过滤、原生与共享图表外观一致性、Relation 标签命中、故障恢复、权限可见性与跨宿主 Docs 图表接线均缺运行证据。
- 没有执行任何性能对照。view 过滤和重绘仍分配 JS 数组与新命令；没有声称零拷贝、主线程长任务消除、首屏/帧时间或大样本内存达标。

<a id="sheet-22-legend-selection-wrap--测试草稿与验证状态"></a>

### 测试草稿与验证状态

- [chart-legend.contract.test.js](../../packages/office-studio/tests/chart-legend.contract.test.js)：10 个草稿，覆盖配置原子校验/字体解除引用/扁平归一化/clear、名称选择、类型显隐、wrap 预留、native hit 索引、日期/Radar 指示线范围、真实共享 marks、分类/Candle、graph 过滤和 Waterfall 累计保留。
- [chart-legend.contract.test.js](../../packages/office-studio/tests/chart-legend.contract.test.js)：2 个草稿，覆盖上游 Enum 名、Builder boolean/object/Hide/flat font/clear、live 内容历史与内部 JSON 保存重开、view state 不持久化。后续需要正常 OfficeStudio/WASM/platform 环境，未执行。
- [chart-legend.browser.test.js](../../packages/office-studio/tests/chart-legend.browser.test.js) 与 [fixture](../../packages/office-studio/tests/fixtures/chart-legend.html)：4 个草稿，计划覆盖真实 ECharts Canvas hit、native/shared filtering、分页/缓存、只读 Overlay 的缩放/滚动点击与拖动取消、主题/DPR 后新位图尺寸、部分 action 故障后的旧视图重绘。fixture 明确将图表放入工作簿，并供应 preparedData 隔离 WASM 就绪；它不是完整 Workbench、WebGPU 或真实 Worker 求解验收。
- 已完成源码/diff 静态审阅、相关 tracked 改动的 `git diff --check` 和本记录 26 个本地链接的存在性检查，未报告空白错误或缺失链接；新增文件另外静态阅读。所有草稿、类型/前端/Rust/WASM、浏览器/焦点/IME、XLSX/DOCX/native Office 文件样本和大样本基准均未运行，继续标记 **未验收**。
- Sheets、Docs、Pro 完整工作台目标持续有效；本轮局部前端补充和后端后置均不构成范围缩减。

---

<a id="sheet-22-line-and-area-styles"></a>

<a id="sheet-22-line-and-area-styles--sheet-22折线与面积的-line--smooth--step"></a>

## SHEET-22：折线与面积的 Line / Smooth / Step

状态：**P18 前端实现及 34 个新增测试草稿已落盘，未验收**。日期：2026-11-26。本批继续 [P17 图表面板 route](SHEET-22-chart-editing.md#sheet-22-chart-edit-panel-routing)，将真实线型控件接入二维折线、面积、组合系列和既有三维投影；不以控件出现、草稿数量或内部 JSON 保留证明全部功能完成。

<a id="sheet-22-line-and-area-styles--固定来源与入口清点"></a>

### 固定来源与入口清点

对照 Univer **v1.6.0**，commit **`eaf4cfa04fabdbcfc922c692f3450459f8a29546`**。基础源码在 `E:\rust_test\univer`；Pro 依据为本项目固定版本的公开 ES / 类型快照，没有安装或运行商业 SDK。

| 已读取来源 | 可复查的公开契约 | 本地处理 / 未核实项 |
| --- | --- | --- |
| [chart-ui ES](../../.research.local/univer-1.6.0/packages/chart-ui/lib/es/index.js) 的 `Ui`、`Ji` 和 `ic / ChartLineAndAreaSection` | `Ui=[Line,Area,Scatter,Combination]`；`ic` 按 Scatter 或 `baseOn(Line/Area)` 判断；线型选项为 Line / Smooth / Step；写入 `{...area,lineStyle}`，保留其他 area 字段；空值选项 Break / Link / Zero | 本地按家族接入 11 个 Line / Area / Combination 图型，Scatter 只保留空值处理。能力声明与 `ic` 判断存在不同层次，Combination 的上游最终装配 / 真实效果没有完全核实 |
| [enum.d.ts](../../.research.local/univer-1.6.0/packages/engine-chart/lib/types/enum.d.ts)，AreaLineStyle 约 437 行、InvalidValueType 约 228 行 | 字符串枚举 `line/smooth/step` 和 `zero/break/link` | 使用同一作者值和公开枚举，不用布尔 smooth 替代三种线型 |
| [area.d.ts](../../.research.local/univer-1.6.0/packages/engine-chart/lib/types/chart-builder/configuration/area.d.ts) | `setAreaLineStyle` / `clearAreaLineStyle` 配置操作 | 本地专用 patch 复用已有 options / chart update |
| [f-area-chart-builder.d.ts](../../.research.local/univer-1.6.0/packages/engine-chart/lib/types/facade/builders/f-area-chart-builder.d.ts)；[f-area-three-d-chart-builder.d.ts](../../.research.local/univer-1.6.0/packages/engine-chart/lib/types/facade/builders/f-area-three-d-chart-builder.d.ts) | 二维、三维面积 builder 均有 set / clear；二维类型注释明确 clear 恢复点间直线 | 本地通用 ChartConfigBuilder 提供 set / clear，并扩展到所有适用 Line / Area / Combination；不声称 builder 类层次与上游相同 |
| [f-chart.d.ts](../../.research.local/univer-1.6.0/packages/engine-chart/lib/types/facade/f-chart.d.ts)；[f-chart-builder-base.d.ts](../../.research.local/univer-1.6.0/packages/engine-chart/lib/types/facade/f-chart-builder-base.d.ts) | live / builder 的 `setInvalidValueStrategy` / `resetInvalidValueStrategy`，枚举名 ChartInvalidValueType；builder 类型注释明确 reset 恢复 Break | 本地 reset 清除覆盖后采用 break；live 写方法沿用 `Promise<this>` 和真实异步命令，公开类型中的同步 `this` 返回语义与本地存在差异 |
| [ChartLineAndAreaSection.d.ts](../../.research.local/univer-1.6.0/packages/chart-ui/lib/types/editor/sections/ChartLineAndAreaSection.d.ts) | 线型 section 和可注入控件呈现方式 | 使用统一 `antdv-next` Form / Select / Button；不复制 React 或商业控件实现 |
| [ECharts 官方 line 配置](https://github.com/apache/echarts-doc/blob/master/en/option/series/line.md)，本批经 Context7 查阅 | `step` 支持 start / middle / end，`smoothMonotone` 支持 x / y | native adapter 用 `step:'middle'`、`smooth:true`、`smoothMonotone:'x'`。middle 与本地三次插值是本项目实现选择，不冒称已核实 Univer 内部算法 |

未发现可读取的固定 `engine-chart` ES 实现，当前依据包括其公开类型、`chart-ui` ES 和官方 ECharts 文档。上游内部平滑算法、Step 转折位置、属性 section 注入的默认配置、Combination 最终渲染及 3D 视觉结果仍需可访问演示 / Office 行为和真实样本补证；公开 builder 的 clear / reset 基准已由类型注释核实。缺少内部实现不缩减范围。

本批分类计数：**新增常驻 Ribbon 根 0、插件扩展根 0、溢出根 0、独立上下文菜单根 0**；复用 P17 的 `lineAndArea` route 1。属性编辑区替换旧二维面积开关，提供 **线型 Select 1（3 个值）和恢复默认动作 1**；复用空值 Select 1（3 个值）。按本地目录复查，4 个 Line、6 个 Area 和 1 个 Combination 支持线型，另 1 个 Scatter 只支持空值 section。这些值、动作和图型不能相加作为功能总数。

| 属性入口 | 本地位置与顺序 | 显隐 / 禁用 / 命令 |
| --- | --- | --- |
| 折线与面积线型 | 样式 → 图型专属设置；3D 相机 / 深度控件和柱条间距控件之后，其他图型专属项之前；Line / Area / Combination 的 route 同时展开 common、type、series 并聚焦 `area.lineStyle` | 按 Line / Area / Combination 家族显示，包括堆积、百分比、3D；Scatter 不显示。面板 disabled / busy / 权限沿用现有门禁；选择只改 draft，应用走 `sheet.command.update-chart` |
| 折线与面积线型恢复默认 | 同一 Form.Item 的既有 Ant Button | 新 lineStyle 或旧 smooth 有作者值时可执行；清除两者并保留其他字段；同一次应用进入内容历史 |
| 空值处理 | 样式 → 标题、图例与外观中的既有 Select | Scatter 的 lineAndArea route 聚焦 `invalidValueStrategy`；Break / Link / Zero 保持原数据准备与命令路径 |

本批没有更改顶部 classic / grid 根位置；属性抽屉布局复用已有清点与表单，不新增另一个 Ribbon 清点基线。

<a id="sheet-22-line-and-area-styles--实际行为与分层"></a>

### 实际行为与分层

作者字段为 `options.area.lineStyle?: 'line'|'smooth'|'step'`。保留可序列化未知字段；值在 UI / Builder / Facade / options 边界校验。新线型优先于旧 `area.smooth`；专用写入和 reset 清除旧开关，避免保存重开后重新激活。仅 patch 旧 smooth 时退出新 lineStyle 模式，保留原调用的面积语义。与线型无关的 patch、切换到暂不使用该配置的图型都保留作者值。

旧 smooth 仅作用于实际面积系列。旧 Combination 可能是面积平滑、折线直线：Select 不伪选单一全局值，表单明确说明继承状态；显式选择后统一作用于其线 / 面积系列。`FChart.getAreaLineStyle()` 是本地全局读便捷方法；旧 Combination 的单个系列有效值应结合 `getInfo()` / `resolveChartAreaLineStyle(chart,seriesType)` 判断，不把它当作上游 mixed-state API。

二维和三维使用同一纯线段几何：Line 为原端点；Step 在 middle 同时切换顶边和堆积底边；Smooth 使用加权单调三次插值，每段 12 个区间，保留端点并限制在对应端点值域。不跨 Break / Zero 缺口借邻点，Link 可跨缺口；日期优先使用 sequenceIndex，兼容逆序、不规则间距和重复 X。重复 X 的 Smooth 回退直线。

二维画布绘制真实采样线段与面积填充，保留正负交叉拆分、系列 / 数据点样式、渐变、标记和数据标签；面积底边使用同一采样，不把阶梯顶边配上斜底边。Combination 柱形继续原路径。native ECharts 映射实际 smooth / step / connectNulls、堆积和百分比配置；native 与本地平滑实现的像素 / 曲率细节尚未对照验收。

三维先生成世界空间的完整系列坐标和共享线型，再投影，保留相机、分类 / 日期、深度、堆积、百分比和原始标记锚点。曲线细分面只绘制两条纵向边线，避免内部接缝；边线透明度只应用一次。隐藏或零线宽的三维 Line 不绘制带状面，标记仍由原路径处理。3D 继续是本项目投影 Canvas 场景，不宣称 ECharts 原生 3D 或图内 WebGPU 已验收。

Scatter 不增加连线：Break / Link 仍是散点；Zero 可将缺失 Y 转零，缺失 X 无法定位，继续排除。该行为在契约 / 浏览器草稿中使用真实准备与渲染入口，不以 UI 文案替代算法。

路径为 **Ant Select / Button → settings draft → chartSettingsPatch → chart.update / sheet.command.update-chart → 文档隔离的历史与模型 → 数据准备 / Canvas → 内部 JSON 保存重开**。线型仅改变作者绘制，`chartSettingsBindingKey` 继续复用已有准备数据；空值策略属于数据绑定依赖。没有新增解析器、第二套统计引擎、Worker 协议、WASM 内存接口或后端服务。

<a id="sheet-22-line-and-area-styles--修改文件与公开接口"></a>

### 修改文件与公开接口

本批涉及 **22 个文件：13 源码、7 测试 / fixture、2 证据**。P18 新增 3 个源码、4 个测试文件和本证据；其余为现有图表归属文件的局部修改。共享 Facade、领域类型和 index 仅修改图表局部；中央清单由主任务同步。本批未改 ExcelWorkbench、package / lock、Rust 或 Office writer。

| 源码 | 实际改动 |
| --- | --- |
| [chart-line-and-area.ts](../../packages/office-studio/src/features/charts/chart-line-and-area.ts)（新增） | 公共枚举、默认值、类型能力、边界校验、有效线型和专用 patch |
| [chart-line-and-area-settings-controls.ts](../../packages/office-studio/src/features/charts/chart-line-and-area-settings-controls.ts)（新增） | 真实 Select / reset 描述、适用性、旧 Combination 继承状态 |
| [chart-line-path.ts](../../packages/office-studio/src/features/charts/chart-line-path.ts)（新增） | 可独立测试的连接判断、直线 / 阶梯 / 单调曲线与上下边界 |
| [model.ts](../../packages/office-studio/src/domain/model.ts) | `ChartAreaLineStyle`、`ChartInvalidValueStrategy`、`ChartLineAndAreaOptions`，兼容旧 smooth |
| [chart-option-validation.ts](../../packages/office-studio/src/features/charts/chart-option-validation.ts) | 新线型枚举验证，保留已有作者校验 |
| [chart-options.ts](../../packages/office-studio/src/features/charts/chart-options.ts) | 新字段、旧开关和 explicit undefined 的 merge / reset 规则 |
| [chart-type-settings-controls.ts](../../packages/office-studio/src/features/charts/chart-type-settings-controls.ts) | 替换二维面积 Switch，接入统一线型 Select |
| [chart-edit-panel-route.ts](../../packages/office-studio/src/features/charts/chart-edit-panel-route.ts) | 11 个适用图型聚焦真实线型；Scatter 保留空值定位 |
| [chart-draw.ts](../../packages/office-studio/src/features/charts/chart-draw.ts) | 二维真实线型 / 面积底边、共享缺口连接和渐变 bounds |
| [echarts-option.ts](../../packages/office-studio/src/features/charts/echarts-option.ts) | native smooth / smoothMonotone / middle step，保留数据和系列语义 |
| [chart-3d.ts](../../packages/office-studio/src/features/charts/chart-3d.ts) | 世界空间共享几何、采样面积填充、纵向边线和透明度处理 |
| [facade.ts](../../packages/office-studio/src/api/facade.ts) | FOffice 枚举、Builder / live set / clear、空值 set / reset、本地读方法 |
| [index.ts](../../packages/office-studio/src/index.ts) | 导出枚举、默认值、能力 / 解析函数及 3 个领域类型 |

公开新增：`FOffice.Enum.ChartAreaLineStyle`、`ChartInvalidValueType`；Builder 与 FChart 的 `setAreaLineStyle(value)` / `clearAreaLineStyle()`、`setInvalidValueStrategy(value)` / `resetInvalidValueStrategy()`；FChart 的 `getAreaLineStyle()` / `getInvalidValueStrategy()`。Builder 同步返回 this，live 写方法返回 `Promise<this>`。专用线型方法拒绝不适用的 Scatter / Column 等类型；通用 options 可保留暂不参与当前图型的配置。get 方法及通用 Line / Combination 线型 setter 是本项目便捷扩展，不冒称上游所有 facade 类均有同名签名。

<a id="sheet-22-line-and-area-styles--草稿与验收状态"></a>

### 草稿与验收状态

新增 **34 个场景草稿**，按实际 `test` 入口手工计数；循环参数不另计，改写 P17 原入口也不另计：

| 新测试文件 | 场景 | 实际验证意图 | 运行 |
| --- | ---: | --- | --- |
| [chart-line-and-area.contract.test.js](../../packages/office-studio/tests/chart-line-and-area.contract.test.js) | 13 | 枚举 / 适用性 / 无效输入，未知字段，legacy 优先 / reset，真实控件 writer / draft / binding，旧 Combination 混合态，双边 Step、断点外邻点、逆序 / 重复日期和连接错误 | 未运行 |
| [chart-line-and-area-rendering.contract.test.js](../../packages/office-studio/tests/chart-line-and-area-rendering.contract.test.js) | 8 | native 与共享 Canvas 真实几何，堆积 / 百分比上下边界，组合柱形 / 次轴，空值三策略，逆序 / 重复日期，3D 面 / 边线 / 透明度和 Scatter 缺失 X / Y | 未运行 |
| [chart-line-and-area-facade.contract.test.js](../../packages/office-studio/tests/chart-line-and-area-facade.contract.test.js) | 6 | Builder / 枚举 / 输入隔离，单次真实更新、内容历史、数据读与 JSON 重开，权限 / veto / 无效值，类型切换、跨 workbook 历史和关闭文档 | 未运行 |
| [chart-line-and-area.browser.test.js](../../packages/office-studio/tests/chart-line-and-area.browser.test.js) | 7 | 真 ExcelWorkbench / Ant Select、Line 曲线、面积 / 组合 Step、空值和 Scatter、3D reset / undo / redo / JSON、ConfigProvider 明暗 / 回焦、IME 导航与一次提交 | 未运行 |

另改 [P17 route 契约](../../packages/office-studio/tests/chart-edit-panel-route.contract.test.js) 的原第 8 个场景及 [P17 route 浏览器](../../packages/office-studio/tests/chart-edit-panel-routing.browser.test.js) 的原第 4 个场景，使其定位 / 编辑真实 `area.lineStyle`；**P17 原新增 33 个草稿数量不变**。[chart-object-actions.html](../../packages/office-studio/tests/fixtures/chart-object-actions.html) 增加可选 rows / nativeOptions，保存真实 ECharts option，并通过真实 FChart 提供 scene / data / shape / invalidValues 观察；未替换计算器、Canvas、编辑器或 Ant 控件。另一修改证据为 [P17 后续记录](SHEET-22-chart-editing.md#sheet-22-chart-edit-panel-routing)。

涉及的可替换 UI 全部复用 `antdv-next` Form / FormItem / Select / Button、既有 Drawer / Collapse 和输入组件，走统一 ConfigProvider / token；没有新增原生表单或输入桥。浏览器草稿关闭 navigator.gpu，验证意图为 Canvas2D；IME 场景使用合成 composition / input 事件，不能代替真实系统输入法验收。

本批只执行文件 / 固定来源读取、`rg` 检索、手工静态审阅和源码 / 文档写入。**未执行测试、类型检查、构建、浏览器、dev / Vite、Cargo / WASM、基准、服务验收或 `git diff --check` 等自动检查；未提交、发布、更新依赖或修改锁文件。** 所有草稿、焦点 / 主题 / IME、真实文件和性能仍为未验收。

<a id="sheet-22-line-and-area-styles--剩余缺口"></a>

### 剩余缺口

1. 34 个新增草稿及相关旧草稿尚未运行。所有图型、普通 / 大样本、字体 / DPR、明暗主题、焦点恢复、真实 OS 输入法、读取权限改变、缓存 / 取消和设备失效仍待统一浏览器验收；不能把静态作者路径当作运行证明。
2. 上游属性 section 注入默认值、Step 转折位置、平滑曲率、Combination 最终装配和 3D 视觉结果未完全核实。本地 line / break 恢复基准与公开 builder clear / reset 注释一致；middle Step 和加权单调插值是明确的本地实现选择，仍须固定演示与 Office 可观察行为对照，不虚报等价内部实现。
3. 本批未扩展可编辑 XLSX 线型适配、Office 读取或写出。既有 [xlsx_chart_warnings.rs](../../crates/office-writer/src/xlsx_chart_warnings.rs) 约 35 行已记录传统原生面积无 smooth-boundary 设置；新的 `area.lineStyle`，尤其 Step 的原生映射、诊断及真实 Excel 重开仍待本项目解析 / writer 补齐。保留作者 JSON / manifest 或导出图片均不能替代 Office 验收。
4. P17 的全部 Canvas element 命中 / 直接编辑、任意 runtime seriesId 对照，以及 P16 的 chart-sheet、GRID / CHART paste placement、跨 workbook 来源依赖和一般 drawing 闭环仍继续在完整前端范围内，本批不将它们记为完成。
5. 首屏、滚动、编辑、缩放、线段采样、Worker / WASM 任务、跨边界字节、帧时间、长任务和内存尚无同数据集实测。当前纯几何仍在既有 TypeScript 绘制层，特别大数据的预算、路径阈值和 Worker / Rust 接入仍需基准决定；不声称性能已优化、已达标或全链路零拷贝。

以上仍属于完整 Sheets / Docs / Pro 对齐目标，状态保持“未验收”，没有缩减范围。

---

<a id="sheet-22-title-direct-editing"></a>

<a id="sheet-22-title-direct-editing--sheet-22--sheet-24标题真实命中ant-浮栏与拖动提交"></a>

## SHEET-22 / SHEET-24：标题真实命中、Ant 浮栏与拖动提交

2026-11-25，接续[标题对象配置与四边绘制](SHEET-22-chart-text-layout.md#sheet-22-title-subtitle-contract)。本批代码和测试草稿已落盘；所有场景保持 **未验收**。按用户当前“先实现、后统一验证”安排，本批没有执行测试、类型检查、构建、开发服务、浏览器、Rust/WASM、性能基准、`git diff --check` 或自动链接检查。

<a id="sheet-22-title-direct-editing--固定来源与分类清点"></a>

### 固定来源与分类清点

固定仓库 `E:\rust_test\univer` 为 v1.6.0、commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。以下字符 offset 属于已静态读取的固定 ES 文件，不是新版文档或运行证据：

| 来源 | 已核实的入口、状态和数据契约 |
| --- | --- |
| [chart-ui ES](../../.research.local/univer-1.6.0/packages/chart-ui/lib/es/index.js)，`hs` 91523、`ql` 182316 | title/subtitle hit 映射为 `scope=title` 与独立 `titleKey`；解析到这两个标题目标时显示浮动菜单。 |
| 同文件 `Su` 约 189900–191150、`bu`、`ku` 198850 | 第一行文字；主标题第二行五个位置值；字号（含恢复→null）、颜色、主标题对齐、粗体、斜体。副标题浮栏没有位置/对齐控件，完整属性面板仍有副标题对齐。onChange 调用 adapter.setState 的对象 patch。 |
| 同文件 `ju` 199650；[浮栏类型](../../.research.local/univer-1.6.0/packages/chart-ui/lib/types/float-menu/types.d.ts)、[元素选择类型](../../.research.local/univer-1.6.0/packages/chart-ui/lib/types/float-menu/chart-element-selection.d.ts) | host 提供 view state、尺寸适配、close/openFullPanel 协议。存在 ACTION.MORE 常量，但 `ku` 没有渲染 More 按钮，本批不据常量创建入口。 |
| [engine-chart 归档](../../.research.local/univer-1.6.0/archives/engine-chart-1.6.0.tgz)，`package/lib/es/index.js`：`S5` 1644853、`C5` 1645955、`w5` 1647031 | 主/副 graphic 带 `info.chartElementHit.kind`、silent=false 和 pointer cursor；左右逐字纵排，上下为水平文字；共同 graphic 替代 native title。 |
| 同一 ES：`C5`、`Z6` 约 1532700；归档 `package/lib/types/types.d.ts:642` 的 IChartTitleStyle/ILabelStyle | 水平 manualLayout 使用 left/top × chart width/height，手动文字按 left 对齐，不再用自动 wrap width。类型包含 manualLayout 和继承 rotate，但 C5 rotation 固定为 0，侧向 S5 没有读取它们。 |
| 同一 ES：`g7`/`v7` 1672300–1673150、`x7` 1673950 | 事件提供 hit、真实边界及 localPoint；edit mode 有悬停/固定边框，点击固定选择。整个 ES 中 manualLayout 的 3 个命中都属于读取绘制，未查到标题拖动写入协议。 |

这是上下文标题组的清点，不新增常驻 Ribbon、插件扩展或溢出根项。两个命中目标不是两个按钮，文字行数也不是入口数。固定浮栏共 12 个值/切换控件（主标题 7、副标题 5），另有 2 个字号恢复子动作；它们分别如下，保持分组顺序：

| 目标 | 文字行 | 第二行与字体组 | 显隐/禁用与提交 |
| --- | --- | --- | --- |
| 主标题 | 文字 | 位置 → 字号/恢复 → 颜色 → 对齐 → 粗体 → 斜体 | 命中已有可绘制标题后显示；Hide 移除整个主/副标题块；作者能力受工作表权限和文档版本约束。 |
| 副标题 | 文字 | 字号/恢复 → 颜色 → 粗体 → 斜体 | 独立 subtitle 目标，浮栏无位置/对齐；使用相同权限、版本与作者命令。 |

本地增加的浮栏值控件为主/副各一个旋转输入，共 2 个；自动位置恢复各一个，共 2 个。文字 Apply/关闭是各两个宿主动作，共 4 个；Ant ColorPicker 的颜色清除是 2 个字段子动作，其上游等效入口未核实。属性面板另增 rotate、manual 开关、left、top 四个控件/标题，共 8 个本地属性控件。拖动、双击聚焦和 Shift+Enter 输入是交互行为，单独记录，不计作上游已证实新增 Ribbon 入口；这些数值均不证明功能完成。

<a id="sheet-22-title-direct-editing--模块计算域与边界"></a>

### 模块、计算域与边界

对照[完整工作台架构](../../PROJECT_EXECUTION_STANDARD.md#workbench-architecture)与[WASM 平台契约](../RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)：作者字段属于 charts 领域模型；文字槽/对象 patch/命中多边形属于 charts 的可测试逻辑；ECharts/ZRender 度量属于浏览器 Canvas 适配；浮栏和输入属于 Vue/Ant 视图；内容提交仍由既有 command/service/history 编排。

本批没有新增 Worker/WASM DTO、内存 lease、文件转换或另一套权威计算引擎。小型指针命中留在前端，本批没有端到端基准来宣称它优于 Worker/WASM。大图表准备继续走现有统计与作者事务链路；Office 写回和复杂布局保真仍待后端及文件样本验收。

<a id="sheet-22-title-direct-editing--实际前端行为"></a>

### 实际前端行为

- [chart-titles.ts](../../packages/office-studio/src/features/charts/chart-titles.ts) 继续保持 title/subtitle 字符串与独立 style；对象 patch 接受 manualLayout、rotate，显式 undefined 恢复对应作者字段。水平手动标题不自动换行、采用左对齐；自动标题仍保留既有有界文字槽，手动条目不占自动标题边带。四边、纵排和多行文字都按一个锚点旋转并裁剪到 chart frame。
- [chart-title-interaction.ts](../../packages/office-studio/src/features/charts/chart-title-interaction.ts) 接收明确的标题元数据和引擎测量结果，裁剪真实旋转多边形、解析 title/subtitle 优先级、生成 Canvas 选中线条和归一化拖动锚点。命中不按显示字符串猜测，也不按字符宽度估计。owner/workbook/sheet/chart/revision/snapshot 共同限制作者会话。
- [echarts-option.ts](../../packages/office-studio/src/features/charts/echarts-option.ts) 给两个标题目标生成稳定 graphic ID、kind/info 和可命中的 graphic；native 内容与 shared DrawCommand 内容均使用它。标题旋转沿用共享渲染协议的顺时针角度；ECharts 的负角度与 ZRender 变换约定一致。旋转标题的 maxWidth 处理与既有 Canvas2D/WebGPU 文本协议一致，仍按 frame 裁剪。
- [echarts-renderer.ts](../../packages/office-studio/src/features/charts/echarts-renderer.ts) 按稳定 ID 从 ZRender 的实际 Text 获取 getBoundingRect/getComputedTransform，随后生成裁剪多边形；标题选择层和悬停层使用相同测量。完整重绘与 shared 图例 rebuild 都重新测量，内容局部重绘保留标题。公开 getTitleHit/getTitleTarget 返回 chart-local CSS 坐标，不包含模型修改。
- [ChartOverlay.vue](../../packages/office-studio/src/components/ChartOverlay.vue) 在标题 → 图例 → Sankey 内容 → 整图移动的顺序命中；单击选择并画 Canvas 边框，双击或选中后 Enter 聚焦标题 Ant 输入。标题拖动超过 4 个屏幕像素才产生暂态 preview；指针松开后将最后一个 manualLayout patch 提交一次，提交期间保留 preview，失败回到作者状态。图表 position/size 不随标题拖动修改。
- [ChartTitleFloatMenu.vue](../../packages/office-studio/src/features/charts/views/ChartTitleFloatMenu.vue) 使用 Ant Form/FormItem、Input.TextArea、InputNumber、ColorPicker、Select、Button、Tooltip、Alert 和宿主 ConfigProvider/theme token。标题字号/颜色/粗斜体由现有字体继承计算；副标题浮栏保持无位置/对齐。Apply、Enter、有效失焦或格式动作合并待提交文字、数值和颜色为一个对象 patch。数值逐键输入只更新暂态值，字号/旋转 Enter 或步进动作才提交；ColorPicker 以 changeComplete 提交最终颜色，避免一次拖色发出半途内容命令。Shift+Enter 保留换行。
- Input 的组合输入期间只保留文字草稿，不提交 Enter，也不因格式按钮生成半个词；compositionend 读 Ant 现有 TextArea 节点的最终值。Esc、换目标、外部指针、滚动、缩放、主题/字体变化、失去窗口焦点、宿主卸载/切换等结束当前选择并丢弃未提交草稿。关闭后只向仍存在的原宿主 chart Button 恢复焦点；已被移除输入的迟到事件捕获旧选择 token，不能修改另一标题或复用的 chart ID。
- 工具栏只读时可查看已有文字/状态，作者控件禁用；权限失效和文档/图表变化取消未提交拖动。已经松开/Apply 的内容请求复用既有准备事务的权限/版本检查，视图关闭不另造一套 Promise 撤销协议。Canvas 完全裁掉已选手动文字时，浮栏沿作者锚点保持自动恢复按钮可访问；这不会在不可见位置生成标题命中。
- 标题删除键走标题组清除，不删除整个图表；空文字/Hide 提交后关闭浮栏。恢复自动位置只清当前 manualLayout，保留文字、字体、旋转与另一标题。

统一作者路径为 `FOffice.getWorkbook(unitId) → FWorkbook.getSheetBySheetId → FWorksheet.getChartById → FChart.update → sheet.command.update-chart`，复用现有准备事务、工作表权限、内容历史和内部 JSON 保存/重开。浮栏、对象 API、属性面板和拖动共用 chartTitlePatch/作者命令；hover/selection 不写 revision/history。没有以提示消息或空操作替代这条路径。

<a id="sheet-22-title-direct-editing--接口与文件"></a>

### 接口与文件

- [model.ts](../../packages/office-studio/src/domain/model.ts) 在标题 style 增加 `manualLayout?: { left:number; top:number }` 和 `rotate?:number`；[校验](../../packages/office-studio/src/features/charts/chart-option-validation.ts)要求完整、有限的 0..1 锚点对和 -360..360 角度，非法对象在候选提交前拒绝。
- [chart-settings-controls.ts](../../packages/office-studio/src/features/charts/chart-settings-controls.ts) 增加两标题的旋转/手动位置/坐标与独立恢复；选择主标题预设位置同时清其手动锚点，作为同一次属性 patch。
- [index.ts](../../packages/office-studio/src/index.ts) 补导出 ChartTitleManualLayout、ChartTitleKind、ChartTitleObjectSpec；既有 Builder/live FChart spec 类型自动接受新增字段，live Promise<this> 返回语义保留。本批无需改 Facade 源码、主工作台或 OfficeStudio。
- `chartTitleCommands` 返回带 chart-local 识别元数据的 TextCommand 子类型；共享 DrawCommand、跨 Worker 协议、ChartOverlay 的既有 emit payload 和文件 DTO 没有改动。

本批共涉及 16 个文件：上述 10 个代码文件（含新 interaction helper/Ant 浮栏），下列 4 个测试/fixture 文件，以及本文与[上批证据](SHEET-22-chart-text-layout.md#sheet-22-title-subtitle-contract)。中央功能清单由主任务协调更新。

<a id="sheet-22-title-direct-editing--差异与未核实项"></a>

### 差异与未核实项

1. 已核实固定标题命中、浮栏、水平 manualLayout 读取。固定 ES 未证明标题拖动写入或 rotate 绘制；本批标题拖动、旋转和侧向 manualLayout 是本地 Office 行为扩展，仍待公开行为/Office 样本核实，不计作已证实上游新入口。
2. 上游文字 onChange 立即 setState；本地采用组合输入/文字编辑会话，再经一次作者命令提交。上游字号恢复传 null；本地传 undefined 恢复继承。TextArea/Shift+Enter 为保留本地多行标题的输入扩展。
3. 本地限定手动锚点为 0..1、拖动归一化并夹紧；固定类型没有声明这一区间。手动水平标题不自动换行会改变多行自动居中标题的对齐/分行，这是明确手动布局语义；模型中的完整文字仍保留。
4. 字体默认值、自动断行/code point 估算、复杂脚本 shaping、grapheme/RTL、轴标题/PlotArea 碰撞延续上批差异。真实命中使用引擎测量不表示整个字体布局或所有碰撞已经验收。
5. 45 图型/全部变体、Docs 嵌入图表、协作 ACL、公共事件的所有交互路由、真实 OS 输入法、触屏/多指、窄屏浮栏/弹层、WebGPU/Canvas2D 的实际输入闭环、Office 导入写回/独立重开均未验收。内部 JSON 草稿不能替代 XLSX/DOCX 保真。
6. 新建标题元素的入口、本批没有核实的 full-panel/More 路由以及其他图表元素的浮栏仍由完整图表清点继续追踪；没有将它们从 Pro 目标删除，也没有把当前局部实现标为完整 SHEET-22 交付。
7. 标题扫描、DrawCommand/metadata、ZRender 度量及多边形有 JS 分配；没有真实大样本、复制/传输、主线程长任务或内存测量，性能状态仍为未验收。

<a id="sheet-22-title-direct-editing--测试草稿与依据"></a>

### 测试草稿与依据

新增 16 个场景，均未运行：

| 文件 | 新增数量 | 计划验证的行为 |
| --- | --- | --- |
| [chart-titles.contract.test.js](../../packages/office-studio/tests/chart-titles.contract.test.js) | 8 | 手动锚点/旋转校验与解除引用、独立恢复、手动/自动边带与完整文字、多行旋转/稳定 ID/native/shared 元数据、真实标签识别、裁剪命中/重叠优先级、Canvas 线条/拖动边界、作者上下文隔离。 |
| [chart-titles.contract.test.js](../../packages/office-studio/tests/chart-titles.contract.test.js) | 2（文件总计 5） | Builder 双标题字段解除引用/原子失败/独立恢复；live 一次 text/manual/rotate 作者提交、Undo/Redo、JSON 重开和恢复自动位置。 |
| [chart-title-interaction.browser.test.js](../../packages/office-studio/tests/chart-title-interaction.browser.test.js) 与 [fixture](../../packages/office-studio/tests/fixtures/chart-title-interaction.html) | 6 | 实际 Canvas 命中与 Ant 输入/格式同次提交、IME/Esc/焦点、拖动 preview/单次历史/JSON、只读/权限丢失/public veto、视图/宿主隔离、侧向/旋转/多行及图例 rebuild 后命中。 |

fixture 使用真实 OfficeStudio、Facade、ChartOverlay、Ant、ECharts 和 Canvas2D driver；preparedData 仅隔离绘制准备，作者命令仍需要后置的真实 Worker/WASM。这些是浏览器场景草稿，不是已经执行的完整工作台或两种渲染后端验收。组合事件草稿不能替代操作系统输入法实测。

Input/TextArea 的 composition 事件、nativeElement/focus 来自 Context7 获取的 [Antdv Next 官方当前源码文档](https://github.com/antdv-next/antdv-next/blob/main/packages/antdv-next/src/input/TextArea.tsx)，具体签名以本地 [TextArea.d.ts](../../node_modules/antdv-next/dist/input/TextArea.d.ts) 为准；颜色提交使用同次 Context7 查阅的 [ColorPicker changeComplete/valueFormat 契约](https://github.com/antdv-next/antdv-next/blob/main/docs/src/pages/components/color-picker/index.en-US.md)与本地 [interface.d.ts](../../node_modules/antdv-next/dist/color-picker/interface.d.ts)。只使用已有 Ant 节点的焦点/文本选区能力，没有新增原生表单控件。真实边界依据本地 [ZRender 6.1.0 Text.js](../../node_modules/.pnpm/zrender@6.1.0/node_modules/zrender/lib/graphic/Text.js) 的 getBoundingRect（112，实际 child rect union）与 [Transformable.js](../../node_modules/.pnpm/zrender@6.1.0/node_modules/zrender/lib/core/Transformable.js) 的负旋转约定（113）。依赖文档和静态源码均不是运行证据。

前端 Ant 迁移、主题、焦点与 IME 已在本批接线；真实行为及类型/前端/Rust/WASM 检查全部留待统一验证。本批没有重新执行检查，也没有声称性能、Office 保真或完整 Sheets/Docs/Pro 目标已完成。

---

<a id="sheet-22-title-subtitle-contract"></a>

<a id="sheet-22-title-subtitle-contract--sheet-22--sheet-24主副标题对象配置与四边绘制"></a>

## SHEET-22 / SHEET-24：主、副标题对象配置与四边绘制

2026-11-25。接续[图例批](SHEET-22-chart-text-layout.md#sheet-22-legend-selection-wrap)的相邻属性入口。本轮只落盘前端代码、测试草稿并作静态审阅，全部保持 **未验收**；没有运行测试、类型检查、构建、开发服务、浏览器、Rust/WASM 或性能基准。不将配置行数或测试草稿数量当成功能验收。

<a id="sheet-22-title-subtitle-contract--固定来源与入口清点"></a>

### 固定来源与入口清点

- 固定 Univer 为 `E:\rust_test\univer`，v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`；商业包只作本地静态参考。
- [公开配置类型](../../.research.local/univer-1.6.0/packages/engine-chart/lib/types/chart-builder/chart-types.d.ts) 声明 `ChartTitleSpec = string | IChartTitleOptions` 和 `ChartSubtitleSpec = string | IChartSubtitleOptions`。主标题对象包含 text、visible、position、alignment 及扁平 color/fontSize/bold/italic/family；副标题没有独立 visible/position，包含 text、alignment 和字体。[Builder](../../.research.local/univer-1.6.0/packages/engine-chart/lib/types/facade/f-chart-builder-base.d.ts) 与 [FChart](../../.research.local/univer-1.6.0/packages/engine-chart/lib/types/facade/f-chart.d.ts) 均有 setTitle/clearTitle/setSubtitle/clearSubtitle。
- [Enum](../../.research.local/univer-1.6.0/packages/engine-chart/lib/types/enum.d.ts) 的 TitlePositionEnum 包含 Top/Bottom/Left/Right/Hide，LabelAlignEnum 包含 Left/Right/Center；[Facade Enum](../../.research.local/univer-1.6.0/packages/engine-chart/lib/types/facade/f-enum.d.ts) 对应 `ChartTitlePositionEnum`、`ChartLabelAlignEnum`。
- [ChartTitleSections 声明](../../.research.local/univer-1.6.0/packages/chart-ui/lib/types/editor/sections/ChartTitleSections.d.ts) 与 [UI ES](../../.research.local/univer-1.6.0/packages/chart-ui/lib/es/index.js) 的 `Zc`（字符 offset 143662）、`Qc`（144787）明确给出主标题文字 → 五个位置值 → 字体/对齐，副标题文字 → 字体/对齐；Hide 通过 visible=false 表达，选择其他位置同时恢复 visible=true。`Jc` 的主标题字体默认字号 16、居中，副标题字号 14、UI 对齐默认 left。
- [engine-chart 归档](../../.research.local/univer-1.6.0/archives/engine-chart-1.6.0.tgz) 中 `package/lib/es/index.js` 的 `rne`（约 55914）区分字符串与对象，将 visible=false 映射为 `titles.titlePosition=hide`，对象的未给出字段不覆盖原值；`nne` 清主标题和 titlePosition。`Die`/`Oie`（82820/82841）记录 set/clear；Facade ES 的 Builder 与 live FChart 都调用这些操作。
- 同一归档的 `gke`（1534375）按四边预留标题空间，`w5`（1647031 附近）隐藏 native title 并生成共同 graphic：Hide 隐藏主、副标题整个块。`S5`（1644853）在左右位置逐字纵排，主标题靠外，副标题向内；`C5`（1645955）在上下位置按独立对齐绘制，Bottom 的副标题在主标题上方。`x5` 提供副标题的内向偏移。运行源码的水平默认对齐为 center，侧向默认继承 textStyle.align=left，与部分 UI 默认显示不同；最终公开效果尚未运行核实。
- 本地现有标题/副标题文字只有字符串 API，字体已有表单但无组清除；本轮新增 **3 个上下文配置行**（主标题位置、主标题对齐、副标题对齐），给 2 个既有文字行和 10 个字体叶行补恢复动作，共 15 个恢复入口，其中 2 个整组、13 个字段目标。位置/对齐的选择值不是功能数。没有新增常驻 Ribbon、扩展或溢出根入口，完整清点仍受[图表审计](SHEET-22-chart-type-audit.md)约束。

<a id="sheet-22-title-subtitle-contract--作者模型命令历史与重开"></a>

### 作者模型、命令、历史与重开

- [model.ts](../../packages/office-studio/src/domain/model.ts) 添加 `ChartTitlePosition`、`ChartTextAlignment`、`ChartTitleStyleOptions`、`ChartSubtitleStyleOptions`，只扩展既有 options.titleStyle/subtitleStyle；旧 title/subtitle 字符串和旧字体快照保持兼容，没有改成另一份嵌套文本权威模型。
- [chart-titles.ts](../../packages/office-studio/src/features/charts/chart-titles.ts) 集中公开 spec → 本地 patch、有效字体、纯几何与 TextCommand。字符串只改文字，对象按给出的字段更新，显式 text=undefined 只清文字；clear/undefined 清该标题的文字和样式整组，保留另一标题和 appearance。扁平字体归入对应 style，候选先校验再替换并解除输入引用。继续采用模型既有的 100000 字符边界，没有缩减旧文本范围。
- [chart-option-validation.ts](../../packages/office-studio/src/features/charts/chart-option-validation.ts) 校验 visible、位置与主/副 alignment；非法字体/颜色/位置在候选提交前拒绝。副标题公开 API 不接受独立 visible/position；保存模型仍按既有规则保留可序列化的未知字段，没有把未识别数据丢弃后声称保真。
- [facade.ts](../../packages/office-studio/src/api/facade.ts) 的 Builder/live FChart 扩展 setTitle/setSubtitle 并增加 clearTitle/clearSubtitle，复用原有 `sheet.command.update-chart`、权限、按文档内容历史与准备事务。空对象没有内容提交；非法对象在调用内容命令前拒绝。Builder 同步返回自身，live 继续遵循本项目 Promise<this> 契约，不声称与上游同步 live 返回类型相同。
- [index.ts](../../packages/office-studio/src/index.ts) 导出 ChartTitlePositions/ChartTextAlignments、spec 和领域 style 类型；FOffice.Enum 使用固定上游名称。Builder build/getInfo 继续是本地字符串 + style 结构；describe 也沿用既有本地投影，未改为上游嵌套 title DTO。
- 属性编辑继续 detached draft → 一次 Apply → 既有内容命令；恢复文字会清文字/字体/对齐/位置整组，恢复字号/字体/颜色/粗体/斜体/对齐/位置只清对应覆盖。图例 selected/page 和 Canvas 指示器仍属于 renderer view，标题配置不写入这些 transient 状态。清主标题后副标题采用默认 Top，符合共享位置恢复的本地契约。
- 内部 JSON 保存/重开可以表达全部新增作者字段，其真实历史/重开行为目前只有未运行草稿。XLSX/DOCX/DrawingML 的写回映射未在本轮扩展或运行，不能把内部 JSON 保留当作原生 Office 等价。

<a id="sheet-22-title-subtitle-contract--表单canvas-与计算归属"></a>

### 表单、Canvas 与计算归属

- [chart-settings-controls.ts](../../packages/office-studio/src/features/charts/chart-settings-controls.ts) 将主标题文字/位置/对齐、副标题文字/对齐接在现有图例之前。字号/字体等读有效继承值，恢复只清作者覆盖。[ChartSettingsFields.vue](../../packages/office-studio/src/features/charts/views/ChartSettingsFields.vue) 使用这些配置及恢复目标，继续由 `antdv-next` Form.Item/Input/InputNumber/Select/Switch/ColorPicker/Button 承载，统一 ConfigProvider/token；没有新增原生可替换输入。图例字体面板同时复用 chartHasLegend，WordCloud 与其他无通用图例图型一致隐藏该面板。
- [chart-layout.ts](../../packages/office-studio/src/features/charts/chart-layout.ts) 用共同标题几何向 Top/Bottom/Left/Right 预留空间；手动 PlotArea 的绝对作者比例保持原值。左右标题逐 Unicode code point 纵排；上下标题按有界行宽换行。主/副文字各自对齐、字体与颜色，副标题沿对应边向内部偏移；Hide 不画标题块，也不预留其区域。
- [chart-draw.ts](../../packages/office-studio/src/features/charts/chart-draw.ts) 与 [echarts-option.ts](../../packages/office-studio/src/features/charts/echarts-option.ts) 共用 TextCommand，不再由两份 title/subtext 配置决定几何。native 内容也追加共同 graphic，保留轴标题、日期轴、边框和 Heatmap 色阶 graphic；默认标题颜色统一，主题只改变无作者颜色的有效值。
- [chart-legend.ts](../../packages/office-studio/src/features/charts/chart-legend.ts) 的槽位可用宽度扣除左右标题带；native 与纯 DrawCommand 图例按对应标题边向内排列。它延续[图例批](SHEET-22-chart-text-layout.md#sheet-22-legend-selection-wrap)的选择/分页与故障恢复契约，没有将标题重绘变成 view mutation 或重复计算统计。
- [chart-heatmap-draw.ts](../../packages/office-studio/src/features/charts/chart-heatmap-draw.ts) 在原图表 frame 内派生扣除标题带的色阶 frame，更新 continuous bar、piecewise swatch 与相应 hit 矩形；外部 frame/裁剪协议保持原图表坐标。绘制、指示器和 native Heatmap 都消费同一个色阶布局。布局预留按扣除侧向标题后的宽度计算分段色阶行数，避免仅移动画面而留下旧命中区域。
- 这些逻辑属于 charts 模型适配/纯布局/Canvas chrome。Worker 可复用同一纯几何，浏览器平台层负责实际 Canvas 位图；未改 Worker DTO、WASM 平台或内存 lease 协议，没有增加第二套权威求解器。字体几何不访问 DOM，不在 Vue 组件中解析文件或求解公式。

<a id="sheet-22-title-subtitle-contract--已知差异与未验收范围"></a>

### 已知差异与未验收范围

- 为旧快照保留本地 14px 主标题/11px 副标题及主标题默认 bold；它与固定版水平 16/14px、侧向不同默认字号有差异，字体作者字段与全局继承可明确覆盖。侧向未作者指定对齐时本地仍居中，与 `S5` 的默认 left 有差异；本地表单显示值与其绘制保持一致。
- 采用纯 code point 宽度估算、字间换行和 frame 裁剪，不能宣称复制了上游 native 字体测量、单词换行或像素外观。viewport 放不下时以有界行数/省略号绘制，原文字完整保留在模型。已处理 surrogate pair 的末尾截断；grapheme/ZWJ/复杂脚本整形、字号极大/极小画布、轴标题碰撞和完整 RTL 未验收。
- 本批配置阶段未包含 graphic title/subtitle 命中与浮栏。2026-11-25 的[标题交互续作](SHEET-22-chart-text-layout.md#sheet-22-title-direct-editing)已接实际文字边界、Ant 浮栏、直接输入和拖动单次提交，全部仍未验收。固定版已核实命中/浮栏及水平 manualLayout 读取；没有找到标题拖动写入或 rotate 绘制，续作将拖动/旋转和侧向手动位置明确记为本地扩展。手动 PlotArea 保持作者几何。
- 跨宿主 Docs 图表、协作/ACL 的全部上下文、原生 Office 样本和 45 个图型逐变体仍缺证据。没有安装商业 SDK、调用 Univer Server 或缩减 Pro 范围。
- 没有性能优化实测。文字扫描、换行、标题带和 DrawCommand 都有 JS 分配；大样本首屏、滚动、编辑、缩放、Worker/WASM 任务、传输与内存指标保持未验收，不声称零拷贝或帧时间达标。

<a id="sheet-22-title-subtitle-contract--草稿与静态检查"></a>

### 草稿与静态检查

- [chart-titles.contract.test.js](../../packages/office-studio/tests/chart-titles.contract.test.js)：7 个草稿，覆盖 spec 原子校验/解除引用、旧字符串局部更新/清除、四边与 Hide、继承/独立恢复、native/shared 标题一致与 Heatmap graphic 保留、文本边界/code point/手动 PlotArea、两种色阶的矩形/命中避让。
- [chart-titles.contract.test.js](../../packages/office-studio/tests/chart-titles.contract.test.js)：本批原有 3 个草稿，覆盖固定 Enum、Builder 对象/字符串/独立清除，live 一次内容操作的 Undo/Redo/内部保存重开和非法/空配置的原子边界；[交互续作](SHEET-22-chart-text-layout.md#sheet-22-title-direct-editing)另增 2 个，总计 5 个，均未运行。后续运行需要正常 OfficeStudio/WASM 平台。
- [chart-titles.browser.test.js](../../packages/office-studio/tests/chart-titles.browser.test.js) 与 [fixture](../../packages/office-studio/tests/fixtures/chart-titles.html)：3 个草稿，计划覆盖真实 ECharts Canvas 文本、实际 ChartSettingsFields 的 Ant 控件→Apply→内容历史→JSON 重开、主题/DPR 后新位图与 Input 焦点。preview 使用 preparedData 隔离统计准备，Apply 使用真实 public chart update；不是完整 Workbench/WebGPU、真实 Office 文件或性能验收。
- 上批执行时，tracked 改动的 `git diff --check` 未报告空白错误，当时 27 个本地链接检查找到目标；本次交互续作没有重跑，结果不覆盖新增文件或链接。草稿、类型、前端、Rust/WASM、浏览器/焦点/真实 IME、文件样本与性能均未运行，全部继续 **未验收**。
- 完整 Sheets/Docs/Pro 工作台目标仍有效；本轮标题局部前端实现、已知差异和后端后置不构成最终范围缩减。
