# Sheets 输入、剪贴板、公式与时间线统一验证

日期：2026-12-01。续接原线程 `01a22c44-bc7d-7533-93d1-1b002101ca6f`。
固定参考：Univer v1.6.0，`eaf4cfa04fabdbcfc922c692f3450459f8a29546`。
本记录只验收下列合同，全部 65 个功能组的完整验收状态仍以主清单为准。

## 修复的生产行为

- `N` 保留首单元格转换；`GCD`、`LCM` 对整个参数范围聚合。此前统一数组分派误将这三个函数按元素展开，造成错误结果和相邻公式 `#SPILL!`。依据 `packages/engine-formula/src/functions/information/n/index.ts` 与 `functions/math/gcd/index.ts`、`lcm/index.ts`。
- `AVEDEV`、`DEVSQ`、`GEOMEAN`、`HARMEAN`、`MODE.SNGL` 继续使用已有的固定版转换路径；扩展统计分派不再抢先覆盖其引用文本、布尔值、错误顺序和空数据行为。依据对应 `functions/statistical/*/index.ts`。
- `MDETERM` 补数值文本转换、标量负零、一阶与二阶直接计算以及三阶以上的 `1e-11` 主元边界。TypeScript 同步参考路径和 Rust 计算内核采用同一规则；矩阵输入先按行读取错误，再判断形状。依据 `functions/math/mdeterm/index.ts` 与 `basics/math.ts` 的 `calculateMdeterm`、`performLUDecomposition`。`MINVERSE` 的主元判断保持独立。
- `ERROR.TYPE` 使用固定版公开映射；`IF`、`IFERROR`、`IFNA` 选中的空单格恢复为 null，保留后续函数的空值判断顺序。`SWITCH` 保留既有表达式错误、空结果与缺省分支行为。依据对应函数实现；完整执行器的参数检查与函数内部直接调用仍需分别核对。
- 公式字符串批次的准备预算与实际 `OfficeComputeClient` 预算统一。此前默认分别为 768 MiB 与 256 MiB，连一个简单批次也可能在提交前被拒绝。未放宽任务估算或显式预算检查。
- 表引用词法仅将实际外部工作簿前缀及路径识别为外部引用；被引号包围的本地工作表文本中的方括号不再让后续实际表引用漏掉复制映射。外部工作簿与三维引用仍保留原身份。
- 合法旧单元格缺少显式 `dataType` 时，局部格式提交使用原始值推断有效类型，不再把纯格式误判为内容变化并触发 stop 验证。被删除的非空编辑源报告内容冲突。样式重置集合清空后移除可选字段，避免在模型中增加无意义的 own undefined。
- 共享命令的格式重算、显式 undefined 参数以及显示工作表的历史导航由共享实现接入。显示后撤销再重做会重新激活显示的工作表；普通内容编辑的撤销重做保留用户后续导航。

主要模块：`features/formula`、`api/formula-public-batch.ts`、`features/sheet-workbench/sheet-cell-input-command.ts`、`sheet-cell-edit-session.ts`、`sheet-style-inheritance.ts` 和 `crates/office-compute/src/formula_numeric.rs`。新增的 `FormulaFunctionContext.number(value, formatted?)` 为内部接口，缺省转换行为保持原语义；WASM 控制协议仍为 2。

## 测试的实际运行结果

| 范围 | 结果 | 证据 |
| --- | --- | --- |
| 剪贴板 UI、独立宿主、选择性粘贴及资源合同 | 57/57 | `test-results/sheets-clipboard-timeline-current.json` 中的 clipboard 文件 |
| 时间线设置、日期条件、过期读与历史合同 | 97/97 | `test-results/sheets-timeline-final.json` |
| 公式函数与完整数组合同 | 89/89 | `test-results/sheets-formula-engine-fixed.json` |
| 工作簿异步公式、格式敏感引用、手动缓存、历史及重开 | 当时 34/34；后续新增 MDETERM Worker 场景须随最终产物另记 | `test-results/sheets-formulas-recalculation-fixed.json` 中的 calculation-mode 文件 |
| 公共公式批次、注册撤销、循环策略及表引用 | 50/50 | `test-results/sheets-formula-public-reference-fixed.json` |
| 输入会话、局部格式与输入规划 | 43/43 | `test-results/sheets-cell-input-inline-final.json` |
| 移位及范围主题宿主、过期确认与异步释放 | 35/35 | `test-results/sheets-theme-shift-host-final.json` |
| 工作表生命周期及导航历史 | 7/7 | `test-results/sheets-lifecycle-history-fixed.json` |
| 页脚隐藏、显示、撤销、重做真实浏览器场景 | 1/1 | `test-results/sheets-rename-browser-fixed.log` |
| Rust 矩阵计算与预算合同 | 6/6 | `test-results/sheets-formula-numeric-native-fixed.log` |

`fixtures/node-compute-worker.mjs` 使用 Node 独立线程执行生产 `compute.worker.ts` 的打包结果及实际 `public/compute` WASM。只适配消息、文件读取和宿主计时 API，不提供公式或数值结果；该合同不替代真实浏览器 Worker 绑定、取消和性能测试。所有创建的 Studio 在异步测试完成后释放。

HTML 剪贴板测试使用 `happy-dom` 提供 `DOMParser` 与 `Node`；生产解析仍走原路径。独立宿主的过滤样本补齐可见源值；stop 验证使用保留目标规则的值粘贴，而完整粘贴按规则复制合同替换验证。

旧标量草稿中“所有多格参数都返回 VALUE”的断言已改为明确的两格数组合同：验证形状、完整结果及各自独立标量求值，保留原来的标量黄金用例。`QUARTILE.INC` 的分位参数按固定源码向下取整；强制文本采用实际支持的 `force_string`；ISBETWEEN 的通配符上下界遵守固定 `engine/utils/compare.ts`。禁迭代循环必须同时验证零种子与 `FORMULA_CIRCULAR_CACHE_PRESERVED` 诊断。

本轮还修复异步测试帮助器在 Promise 完成前执行 finally、await 表达式被上一行意外当作函数调用，以及领域快照与派生视图之间可选 undefined 的比较问题。测试命令参数中的显式 undefined 仍单独验证，不按 JSON 快照规则丢弃。

## 续批生产修复

- 格式刷的最终导航合同保留键盘、名称框与右键导航时的采样状态，导航本身不应用格式；合法完成的指针选区或显式命令才提交，连续应用、Escape 结束与撤销复用内容命令。固定 `packages/sheets-ui/src/controllers/render-controllers/format-painter.render-controller.ts` 区分活动 canvas session 与旧 selectionMoveEnd 订阅，不能仅从键盘发出 selectionMoveEnd 推断应当应用。最终完整 105 条浏览器证据见本记录末节。
- 十个 Sheets Modal 关闭回调用 `:after-close` prop，覆盖计算选项、移位、合并、轴尺寸、图片、页签颜色和表格流程。依据实际安装的 `antdv-next/dist/modal/interface.d.ts` 与 `Modal.js` 的 afterClose 契约；此前 Vue `@after-close` 不执行该回调。计算选项关闭后 Canvas 焦点已由浏览器验证。
- 函数类别用语义键关联所有 19 个 locale，并修正旧数字索引把财务、逻辑、文本、统计错位的翻译。兼容菜单 ID 保留；分类数、无重名与缺译合同由 `office-i18n.contract.test.mjs` 验证。函数参数表单补 FormItem name/label，使真实 Select 输入具备可操作名称；搜索优先精确名称与前缀，避免单字母函数在虚拟列表中被大量子串结果挤出可见区。
- 新单元格写值标明样式已物化；继承采集不再把主题/表格计算样式写成直接作者样式。剪切粘贴保留同一继承标记。真实 set、cut、paste、undo、redo 后重新注册范围主题，目标颜色会随主题更新；`registerRangeTheme` 在可覆写的序列化前捕获 revision/history，并在提交前复核，拒绝回调重入留下的旧草稿。
- Excel view 回投识别公式缓存的来源：未改的旧视图不覆盖领域模型刚完成的新计算；真正计算更新仍可回投。数字格式同时更新作者样式和重置状态，修复第二次 view 往返恢复旧格式的问题。
- 透视 drillDownMap 接受生产生成的相对输出坐标，并继续读取旧绝对坐标；复制只平移绝对键。切片器在隐藏轴上复用图片锚点投影，去掉隐藏后残留的偏移命中区；相同 geometry 不重新捕获锚点，不产生假历史。BeforeSlicerChange 原地改变作者状态也会使旧变换失效。切片器显示命令合法 no-op 返回接受，权限和取消仍拒绝。
- 名称框成功导航会释放绘图选区，随后 F2 进入单元格输入。图表粘贴后的真实复测由共享任务完成，证据为 `test-results/unified-chart-io-pattern-final.log` 的 grid paste 场景。
- 共享颜色控件的键盘聚焦请求保留至 ColorPicker 弹层真实挂载，再聚焦首/末可用控件；关闭时清理请求。此前只等待一次 nextTick 会漏掉懒挂载。共享任务同时修复 HEX 输入捕获与同步。完整家族进一步补原生 range 输入的隐式 slider 识别，滑块提交采用最新 ColorPicker 值；部分 RGB/HSB 输入保留原始草稿并校验，不能提交上一个合法值。安装版 `ColorPickerPanel.js` 未把 onFormatChange 纳入 props，内置格式选择不回传，因此使用 Ant Select 经公开 format prop 控制格式。嵌套色板用 `open: undefined` 保留非受控状态，并挂在所属 Ant 弹层外框内，避免内容滚动区裁剪；挂载输入的标签由可释放的窄范围 MutationObserver 更新。

上述为实际行为修复；旧草稿断言的迁移另作区分：水印的“实例覆盖不改内容版本”在 save 前验证，保存后仍验证作者内容、历史与覆盖结果；工作表复制的切片器 fixture 补上权威 Table autoFilter 条件；混合绘图分组只比较选中的成员并保留绘制顺序；已断开来源的迷你图允许保留来源并编辑设置/清除，新增或更换为不存在来源仍拒绝。未为迎合草稿削弱权限或事务检查。

## 续批真实验证结果

| 范围 | 结果 | 证据 |
| --- | --- | --- |
| 批量复选框协议、单元格宿主、验证反馈、列表查询与标签布局 | 166/166 | `test-results/sheets-widget-final.json` |
| 复选框工作台/输入、条件格式与验证面板宿主 | 71/71 | `test-results/sheets-rules-panels-followup.json` |
| 自动填充模型/API/UI、文字布局与单元格值 | 59/59 | `test-results/sheets-fill-final.json` |
| 真实独立线程 + 当前 WASM 的工作簿计算模式 | 35/35 | `test-results/sheets-worker35-final.json`，覆盖新增矩阵 Worker 例子 |
| 表格扩展、转普通区域、设计、汇总来源及迷你图解析 | 90/90 | `test-results/sheets-tables-final.json` |
| 表格筛选合同定向复核 | 18/18 | `test-results/sheets-table-filter-recheck.json`；替代 `sheets-table-sort-final.json` 中同文件的旧失败 |
| 时间线 Facade/历史定向复核 | 15/15 | `test-results/sheets-timeline-contract-followup.json` |
| 水印实例覆盖、工作表复制、原生/共享切片器历史及迷你图设置/分组 | 139/139 | `test-results/sheets-final-fixture-recheck.json` |
| 快速复选框、列表、日期规则及真实保存/重开 | 11/11 | `test-results/sheets-quick-validation-final.json` |
| Data / Table 真实浏览器 | 50 条全部通过 | `test-results/sheets-data-browser-current.log` 的 46 条通过，加 `sheets-data-browser-followup.log` 的 4 条定向通过 |
| Ribbon / View 真实浏览器 | 20 条全部通过 | `test-results/sheets-ribbon-view-complete.log` 的 14 条通过，加 `sheets-ribbon-five-followup.log` 的 3 条定向通过和 `sheets-ribbon-final-three.log` 的 3 条通过 |
| 真实切片器插入、多选、空结果、清除、撤销与快照重开 | 相关场景通过 | `test-results/sheets-panels-current.log`、`sheets-panels-followup.log` |
| Timeline 的 Excel serial 1/60、实际透视值与无效 1900-02-30 拒绝 | 相关场景通过 | `test-results/sheets-timeline-browser-current.log` |
| Sheets 字体与颜色完整浏览器家族 | 20/20，通过、无跳过 | `test-results/sheets-colors-family-final.json` / `.log`；fixture 补实际 Ant CSS、完整 flex 宿主、独立 cacheDir 和 `server.watch: null`，释放时先卸载 Vue 再销毁 Studio |

Ribbon / View 的函数矩阵逐个执行九十余个带参例子和八个零参数函数入口，验证参数草稿、实际 Worker 结果、撤销与再次输入；不把一个浏览器测试中的循环条数计成独立通过数量。另覆盖连续格式刷键盘/拖拽、全屏、数字格式、STOP 验证、验证范围草稿、列表弹层替换输入草稿、保存重开、旋转/竖排/缩小填充及十字高亮。列表采用当前单元格验证弹层和 Checkbox，旧 AutoComplete option 定位已迁移；文本换行按当前菜单选择实际命令。

按文件取最新报告的可复查索引为 `test-results/sheets-validation-index.json`，生成器为 `test-results/sheets-validation-index.mjs`。首批单元/合同汇总为 **236 个文件、4044 条通过、0 条失败**；其后追加下节的 7 个普通表格/保护文件和 25 个透视文件，最新逐文件状态由索引记录。这来自分批及定向运行，不是一次最终全量复跑，不能当作完整功能覆盖率。索引按更新时间复用移交共享任务后的最新结果，包括 drawing、图表面板和基础透视报告；不继续把已复核通过的旧报告失败计为当前失败。颜色完整组件浏览器家族 20 条通过、0 条跳过，在索引中单列，不能与单元合同合并宣称全覆盖。

## 颜色完整家族逐项证据

以下 20 项均来自 `test-results/sheets-colors-family-final.json` 同一次 Edge/Chromium 真实浏览器运行，耗时 51.94 秒，全部通过。

| 项目 | 实际验证 |
| --- | --- |
| 45 个预设颜色 | 键盘首项焦点、混合选区、一次命令、Canvas 保持挂载、撤销/重做/快照重开 |
| 字体标记与快捷键 | 粗体、斜体、下划线、删除线共用命令，混合值与内容不变 |
| 自定义确认/取消 | 草稿不改模型/历史，取消恢复初值和焦点，确认只提交一次 |
| 不完整 HEX | Enter 保留弹层并报错，不提交旧合法色；补完整后能提交 |
| 两级 Escape | 退出自定义回预设，再关闭并归还触发器焦点 |
| 组合输入事件 | isComposing/keyCode 229 不抢 Enter/Escape；组合中禁确认，结束后提交 |
| 滑块与 RGB | 键盘调整滑块提交实际色；R/G/B 修改仍为草稿，Enter 提交精确值 |
| RGB/HSB 边界 | 空通道、256 拒绝；HSB 120/100/100 正确成为绿色 |
| 记忆色与当前色 | 外部作者样式变化更新当前预设，主按钮仍记住上次使用色，重置不抹记忆 |
| 无填充 | 清除存储背景并可再次应用记忆填充，字体颜色保留 |
| 继承与稀疏重置 | 清除既有格的直接/富文本颜色，保留未物化格及其继承色；历史/重开保留行为，选区混合状态准确 |
| 公共 API 与 no-op | API 同步记忆色，重复应用当前色不增加历史 |
| 跨工作簿 | 记忆色与内容历史分别隔离，切换与撤销不串文档 |
| 命令取消 | Before 钩子实际被调用；无内容/历史/完成事件变化，无虚构提示，焦点返回 Canvas |
| 权限变更 | 关闭未提交弹层，禁用字体与颜色入口，合成点击不能越权 |
| 暗色与 RTL | 已打开弹层随主题和阿拉伯语更新，保留全部预设与同一 Canvas |
| grid 溢出 | 260px 视口中两级颜色操作可用，只提交一个工作簿命令 |
| 嵌套边框色板 | 45 色、草稿 Escape、边框应用、父层关闭/重开和子层释放 |
| 筛选行 | 跳过筛选隐藏行，手动隐藏的选中行仍能格式化 |
| 活动单元格草稿 | 外部颜色命令不丢编辑文字，随后提交同时保留文字与颜色 |

组合输入是浏览器合成事件合同，不能替代 Windows 原生 IME 验收。旧 fixture 中只改物化颜色的外部写入已改为实际作者样式写入；稀疏空格保留继承色，混合选区不错误断言为“自动颜色”；取消按真实无操作与焦点验证，不要求产生提示消息。

## 普通表格、保护与透视补验

`test-results/sheets-generic-table-protection-final.json` 为 **7 文件、75/75**：条件格式数值草稿、原生数组公式边界、表格列结构、输入事务、行结构、主题目录 Office 上下文及工作表保护。条件格式增加有限数字 token 校验，拒绝裸 Infinity/NaN 和溢出的数字字面量；公式仍走既有解析器。其余为样本/运行环境修正：CSE fixture 提供真实 workbook ID，表格列的 XML 字符引用正确编码字符串“23”，HTML 用真实 DOMParser，生成公式等待生产 Node Worker/WASM 结果，错误文字与可选 undefined 比较按实际契约记录。

补验的 25 个透视文件及上述 7 文件原始分批报告为 `test-results/sheets-additional-contracts-1.json` 至 `-6.json`。首次失败继续保留，主任务接走的基础透视字段/轴/筛选/显示方式/值位置/来源生命周期由 `unified-pivot-*.json` 后续报告覆盖；不能把初次分批数量直接相加当作当前通过总数。

本任务的晚透视图复核见 `test-results/sheets-pivot-chart-late-recheck.json`。真实修复包括：setControls 的部分更新写入同一个 source-aware 作者计划，避免后续图表准备恢复旧开关；配对透视表放在另一工作表时，预览数据/统计在该目标表读取，保留原面板 owner、版本与取消检查。显式 cache ID 的样本使用对应限定源；另新增 FRange 实际读取新 cache 字段身份后配置报告的合同，结果为真实 40/20/40 且源单元格不变。分组字段筛选使用公开的分组标签；新增支持的 partial/category 操作不再留在“尚未支持”拒绝样本中。

`pivot-chart-ui-panel.contract.test.mjs` 的 42 条合同已由 `test-results/sheets-pivot-chart-ui-owner-final.json` 全部通过。发现并修复 `pivotChartPanelOwnerCurrent` 在 Studio 销毁/工作簿关闭后读取 revision 而抛错；现在先检查生命周期与目标存在，返回 false。原 SSR 草稿用 `ssrLoadModule('vue')` 把 Vue 的 CommonJS 入口当作 ESM 内联，已改为原生 `import('vue')`，42 条均实际执行，没有用跳过代替修复。

公共快照重开后的 linked 生成格归属问题曾只读定位并移交主任务：63 个 generatedCellKeys 被保存，但单元格的 pivotTableId/pivotGenerated 元数据丢失；收缩到 56 格时旧格未释放，再展开触发 28:2 内容冲突。定位证据为 `test-results/probe-pivot-linked-axis.log`；共享修复保持冲突检查，由 `test-results/unified-pivot-public-ownership-final.json` 覆盖该文件全部 16 条合同并通过，替代晚透视图报告中的同一条失败。

## 其余场景

单元/合同逐文件索引已收敛到 **268 文件、5187 条通过、0 条失败、0 条跳过**。其中普通透视表面板的相同配置比较按 area/position/id 处理，避免跨区域数组排列产生空历史，`unified-pivot-panel-noop-final.json` 的 87 条全部通过。该计数仍是分批最新结果，不是单次全量执行或功能覆盖率。

透视浏览器整族续验补齐了 `PivotChartFieldFilterPopup` 的排序、清除排序、字段管理默认显示：Vue 可选 Boolean 缺省值会成为 false，现显式设为 true；普通透视表调用方的显式隐藏保持生效。七处透视表/透视图 Ant Select 使用 `useId`、FormItem `html-for` 与真实输入 `id` 关联可访问名称。陈旧普通透视表草稿仍允许关闭，内容提交继续拒绝。代表场景已实际通过，整族结果以续验报告为准。

浏览器夹具按实际 Ribbon 路由打开面板，匹配当前中文“数据透视图”标题、Ant 中文按钮空格及图表选择对象的焦点。Select 操作按输入的 aria-controls 寻找对应弹层，区分辅助镜像节点与真实选项，并通过真实键盘滚动虚拟列表；不使用强制点击或直接篡改模型代替交互。日期场景断言真实独立 `sheet.command.set-pivot-chart-date-filter` 命令和捕获版本。

其余 Sheets 单元与合同按 6 个文件、单 Worker、独立 Node 进程分批运行，原始报告为 `test-results/sheets-unified-batch-*.json`，清单为 `test-results/sheets-unified-current.json`。该报告保留每次运行时的失败，定向修复后的通过结果另列，不直接合并成覆盖率或完整功能数量。

Worker 使用当前产物的 35 条计算合同已在续批完成；最后统一类型、构建及生产 Office 测试由共享任务维护。全部组件/浏览器变体、真实输入法、原生 Office 外部重开及未实测的大样本性能仍保持未验收。未列出的场景不以本记录的局部通过宣称完整对齐。

## 透视六个完整浏览器家族

2026-12-01 的续验已完成以下六个文件的完整运行，均无跳过。报告中的旧失败仍保留；下表逐文件给出最终完整来源，不把定向运行数量累加为完整覆盖率。

| 家族 | 实际结果 | 完整报告 |
| --- | --- | --- |
| 透视图字段按钮、成员/条件/排序/溢出及异步宿主 | 85/85 | `test-results/sheets-pivot-browser-final-A.json` 中 `pivot-chart-field-buttons.browser.test.mjs` |
| 透视图主面板 | 28/28 | 同一报告中 `pivot-chart-ui.browser.test.mjs` |
| 值显示方式 | 115/115 | `test-results/sheets-show-as-browser-final.json` |
| 普通透视表字段、分组和筛选 | 88/88 | `test-results/sheets-ordinary-browser-final.json` |
| Values 位置、主题和上下文入口 | 78/78 | `test-results/sheets-pivot-values-pair-final.json` 中 `pivot-values-position-ui.browser.test.mjs` |
| 配对透视表/图、选项、历史及导航守卫 | 31/31 | `test-results/sheets-pair-browser-final.json` |

真实 UI 修复还包括嵌套无蒙层 Modal 的焦点约束：普通字段分组对话框被父 Modal 抢走焦点，输入事件触发前原值已恢复，现用 Ant `focusable` 保持子面板输入。新增强断言验证输入 Mix、选择数值/文本同名源项后仍保留 Mix，提交模型也保存该名称。字段面板的合成输入捕获仅负责库输入值同步，未以 DOM 替代 Ant 控件。

透视图创建 Owner 捕获 `workbenchNavigationGeneration` 并在 Facade 调用前传入 `expectedNavigationGeneration`，防止在外部异步 gate 前离开又回到同一工作表的旧请求重新有效。图表设置草稿保留 controls 作者开关，配对创建后关闭字段按钮的选择通过主面板、撤销/重做及公共快照重开实际验收。上述来源均为 Edge/Chromium Canvas2D 与合成组合事件，仍不替代原生 IME、原生 Office 或大样本性能验收。

## 剩余工作表控制与输入家族的完整浏览器结果

以下均执行了所列文件的全部用例，无 `-t` 筛选或跳过。多文件报告只采纳其中该文件的完整结果，其他文件的历史失败不被混记为通过。

| 家族 | 实际结果 | 完整报告 |
| --- | --- | --- |
| 时间线设置、所有日期条件、异步清除与权限 | 59/59 | `test-results/sheets-controls-complete-final.json`：`timeline-settings-ui.browser.test.mjs` |
| 切片器设置、无数据项、共享缓存与过期宿主 | 43/43 | 同报告：`slicer-settings-ui.browser.test.mjs` |
| 切片器报表连接、快速样式与连接异步所有者 | 18/18 | 同报告：`slicer-connections-ui.browser.test.mjs` |
| 迷你图四类型、整组/单项、来源、所有者与历史 | 37/37 | `test-results/sheets-sparkline-context-complete-verified.json` |
| 右键菜单与上下文搜索能力 | 6/6 | 同报告：`sheet-context-menu.browser.test.mjs` |
| 单元格布局、换行、缩小、旋转与编辑桥 | 20/20 | `test-results/sheets-editing-complete-verified.json`：`sheet-cell-layout.browser.test.mjs` |
| 剪贴板六模式、异步读、权限、冻结缩放与独立宿主 | 27/27 | 同报告：`sheet-clipboard.browser.test.mjs` |
| 单元格移位、合并确认、引用及筛选尾行 | 8/8 | `test-results/sheets-axis-shift-complete-final.json`：`sheet-cell-shift.browser.test.mjs` |
| 复选框验证、提示、Worker 初始化及输入所有者 | 46/46 | `test-results/sheets-validation-complete-final.json`：`sheet-checkbox-feedback.browser.test.mjs` |
| 选区、富文本输入与同一指针填充 | 24/24 | `test-results/sheets-selection-input-complete-verified.json` |
| 范围主题作者编辑、局部草稿和保存应用 | 7/7 | `test-results/sheets-complete-sheet-range-theme-editor.json` |
| 范围主题应用、清除与保留内容 | 7/7 | `test-results/sheets-complete-sheet-range-theme.json` |
| Ribbon 弹层边界与预览布局 | 7/7 | `test-results/sheets-complete-sheet-ribbon-popup-layout.json` |
| 富文本输入、选区与历史 | 13/13 | `test-results/sheets-complete-sheet-rich-text-input.json` |

本批生产修复包括：验证列表的受控打开与关闭焦点回调、动态列表选项引用稳定、合并/受保护范围的可查看守卫；日期/时间及多个 Select 使用真实 Form 标签连接库内部输入；切片器和时间线加载按钮保持稳定名称。时间线条件绘制只传入日期范围 DTO，避免把 Canvas period 的额外布局字段交给严格领域规范化器。

迷你图按打开会话重建 Ant Modal，阻止旧关闭动画清除新弹层；本地锁定 `@v-c/dialog` 1.2.4 的 `DialogWrap` 在旧 `afterClose` 后无条件清除 `animatedVisible`，因此保留组件层的会话隔离。右键菜单的全局捕获滚动监听现在忽略自身与子菜单滚动，使轴菜单末尾的迷你图入口可实际操作。格式刷的键盘导航只改变选区，应用仍由完成的指针选区或显式命令提交。范围保护使用主题 token 和 Ant 表单，数字格式保存区分公开命令的取消与成功无变化。

历史失败的修正同时区分产品与样本：Office 字号为 pt、Canvas 字体为 CSS px；单选列表提交后弹层销毁应使用点击而非要求 Checkbox 保持挂载；单元格作者样式、缓存类型与冻结字段需按领域模型构造；筛选尾行样本必须带真实筛选条件；Ant 虚拟 Select 的隐藏无障碍 option 不承担指针点击。上述测试仍检查实际模型、命令、历史、权限、输入焦点和内部保存重开。

此处完整通过的仅为表格控制/输入浏览器合同。范围编辑、格式刷、验证列表及行列尺寸的最后统一结果随后追加；不得用本表替代这几组。原生 Windows IME、原生 Office 读写互操作、WebGPU 后端与大样本性能由其独立统一验证报告认定，未有对应报告的矩阵项仍为“未验收”，不是删除能力或永久禁用入口。

## 2026-12-01 续接：完整格式刷、表格选择与验证列表

续接线程 `01a22cb9-add8-71a2-a5cc-9d069636b47a`。以下报告已完成所列文件的全部用例，无筛选、跳过或待执行项；同一多文件报告中的范围编辑失败单独保留。

| 家族 | 实际结果 | 完整报告 |
| --- | --- | --- |
| 格式刷、规则复制、确认取消、输入会话与内容历史 | 105/105 | `test-results/sheets-resume-painter-2026-12-01.json`：`sheet-format-painter.browser.test.mjs`，370.54 秒 |
| 表格选择器、可用范围、属性及异步所有者 | 15/15 | `test-results/sheets-resume-range-table-validation-2026-12-01.json`：`sheet-table-selector.browser.test.mjs` |
| 验证列表、日期、输入、规则变更、权限与保存重开 | 53/53 | 同报告：`sheet-validation-cell.browser.test.mjs` |
| 范围编辑、四项查找保真、合并/清除/保护、链接及内部重开 | 25/25 | `test-results/sheets-resume-range-editor-fixed.json`，140.79 秒 |

同报告的 `sheet-range-editor.browser.test.mjs` 首次续验为 21 条通过、4 条失败。失败为 classic/grid 两种布局下从未命中单元格和工作表进行单次替换的保真断言；替换内容与顺序正确，但无关格被回投增加 `dataType: 'text'`、`cachedDataType: null` 和 `hyperlink: null`。原来的非目标内容、撤销与重开严格比较保持原样，不通过删字段或放宽断言消除失败。

`ExcelWorkbench.prepareObjectWorkbookView` 为绘图重绑构建空模型后回投，会将只用于解释值的推断类型写成作者字段。新增 [sheet-drawing-view-projection.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-drawing-view-projection.ts) 在绘图重绑后按工作表 ID 和单元格坐标对照来源；值、原始值、公式和缓存未变且两份作者来源都未设置的可选类型/链接字段不再补写。真正改值、公式计算更新和新工作表仍保留其类型；图片和绘图重绑结果保持。显式 `hyperlink: null` 在所有来源中单独恢复，避免显示视图将 null 省略后再次映射恢复旧链接。

| 合同 | 实际结果 | 完整报告 |
| --- | --- | --- |
| 绘图回投、未修改格字段、显式链接清除、公式缓存和工作表身份 | 4/4 | `test-results/sheets-resume-value-projection-contracts.json`：`sheet-drawing-view-projection.contract.test.mjs` |
| 查找模式、方向、替换、Worker 查询和取消/过期合同 | 12/12 | 同报告：`sheet-find-replace.contract.test.mjs` |
| 响应式导入与回投的富文本、元数据和独立所有权 | 2/2 | `test-results/sheets-resume-reactive-view-contracts.json` |

显式链接清除合同从真实的旧 URL 开始，检查投影视图保留 null，再经 `applyExcelWorkbookView` 恢复领域模型后仍为 null；新工作表和计算缓存分别验证，未把显示上的 undefined 当作链接清除成功。共享 `applyExcelCellView` 的缺省链接分支同步改为保留已有格的 `previous.hyperlink`，只有新格才使用 null 缺省，显式 null 清除路径保持。完整范围编辑回归 25 条全部通过，原来的四项非目标内容、撤销/重做和内部重开严格断言未修改。此修复未增加公开命令、Facade、持久 schema 或 Worker/WASM 协议；类型/构建、原生 IME、WebGPU 和大样本性能仍须使用各自真实结果。

## 当前 Sheets 浏览器文件的完整报告审阅

`test-results/sheets-complete-report-audit.mjs` 仅读取已有 Vitest JSON，按文件查找无 pending 且达到该文件已记录最大用例数的最新完整报告，不启动测试、不改全局索引。首次结果为 `test-results/sheets-complete-report-audit.json`：当时 `sheet-*`、`pivot-*`、`slicer-*`、`timeline-*` 共 41 个浏览器文件均有完整通过报告，0 个失败文件、0 个缺失完整报告文件。后续新增原生剪贴板文件的结果见下一节。图表、共享 Ribbon、完整应用壳和原生 Office 专项由主任务的独立报告认定，不混入此口径。

此审阅复用了先前已通过的 40 个完整文件，只对已修复的范围编辑重新运行。定向通过不能覆盖同文件尚未通过的其他用例；最大已记录计数也不能证明新增或改变的源代码声明已经覆盖。41 文件全通过是分批最新报告状态，不是单次全量执行，更不是全部 65 个功能组已验收。

关键闭环仍分开核验：多份 UI 文件显式关闭 `navigator.gpu`，合成 composition 事件不证明 Windows 原生 IME；原剪贴板夹具注入 Clipboard I/O，原生 C/X 事件通过也不证明默认浏览器异步读取、权限失败和跨页面粘贴闭环；文件用例耗时不构成同数据集的帧时间、长任务、传输与内存基准。相关真实路径需要独立证据，不将能力或验收范围缩减。

## 真实浏览器剪贴板与独立页面作者内容

固定版 `packages/sheets-ui/src/services/clipboard/clipboard.service.ts` 的粘贴服务在缓存 token 匹配时使用内部缓存，否则走 HTML 转换与可选公式来源。当前实现仍复用同一粘贴 planner；`sheet-clipboard-content.ts` 生成的 table HTML 额外带 `data-office-clipboard-model`，由新增 `sheet-clipboard-portable.ts` 在独立页面解析，保留作者富文本、vendor metadata、源坐标及公式位移、显式空链接和资源依赖。这是本项目独立序列化方案，不能称为复刻固定版内部协议。跨文档剪切仍须已有来源和权限验证，不允许外部内容请求破坏另一文档。

解码沿用 64 MiB、单元格和资源预算，并限定 JSON 深度 128 与节点值数 4,000,000；非有限数、非法运行范围、错配 token 和无效模型被拒绝，失败不创建内容历史或退化为不完整作者内容。JSON 解码得到独立所有者后不再次 clone。显式传入的 clipboard ID 与 portable ID 冲突时，保留原来的外部 HTML 路径；UI 未明确提供 ID 的真实 HTML 不借用旧内部 clipboard ID。异步读取被拒绝且内部回退为空时，保留实际权限错误反馈，有可用内部剪贴板时继续支持此前的回退合同。

| 范围 | 实际结果 | 完整报告 |
| --- | --- | --- |
| portable HTML、系统读写及现有 UI/权限/异步合同 | 3 文件、72/72 | `test-results/sheets-native-clipboard-contracts-fixed.json`；portable 7、system 8、UI 57 |
| 默认 Clipboard API 的 Ctrl+C/V、右键复制/Ribbon 粘贴、独立页面、权限拒绝与无效作者模型 | 5/5 | `test-results/sheets-native-clipboard-fixed.json`，12.64 秒 |
| 既有六模式、资源、异步所有者、冻结/缩放与独立宿主完整回归 | 27/27 | `test-results/sheets-clipboard-portable-regression.json`，71.30 秒 |

真实剪贴板夹具用 `?native-clipboard=1` 保留默认 Clipboard API，不注入返回内容；测试通过浏览器权限 API 设置实际访问权限。权限切换先 `clearPermissions()`，避免之前授予的权限累积。右键复制与 Ribbon 粘贴按固定入口执行，未虚构不存在的 Ribbon Copy 根。失败测试验证实际拒绝信息和 error 反馈，非法作者模型验证目标和内容历史均不变；独立页面场景检查富文本/公式来源、一次历史、撤销/重做及内部保存重开。

执行为 `pnpm.cmd exec vitest run --config vitest.config.ts` 的三个定向合同，以及 `pnpm.cmd exec vitest run --config vitest.components.config.ts` 的两个完整浏览器文件，均使用 `--maxWorkers=1` 和 JSON 报告。初次显式 ID 冲突失败报告 `sheets-native-clipboard-contracts.json` 保留，原严格断言未降低；修复后 72 条全通过。浏览器运行来自 headless Edge 的真实浏览器剪贴板，其剪贴板与 Windows OS 隔离；尚未据此验收 Windows/Excel 原生系统剪贴板互操作、原生 IME、WebGPU 或大样本性能。

本节完成后重新运行已有报告审阅器，当前 42 个 Sheets/Pivot/Slicer/Timeline 浏览器文件均有完整通过报告，0 失败、0 缺失。新增的是 1 个真实剪贴板文件，既有剪贴板 27 条也已完整复跑；其余有效报告复用，未宣称单次全量运行或 65 组全部验收。未增公开 Facade、持久文档 schema、Worker/WASM 协议或常规 Ribbon 根。
