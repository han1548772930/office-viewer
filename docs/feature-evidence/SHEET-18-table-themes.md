# Sheets 表格主题、配置及 Office 样式目录

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-18 / 29 自动扩表共享事务与原生主题依赖](#sheet-18-29-auto-expand-shared-theme-dependencies-2026-11-29)
- [SHEET-18 / 29：表格配置共享边界与原生主题](#sheet-18-29-table-config-native-style-2026-11-29)
- [SHEET-18 / 29：全书表格主题目录与原生样式绑定](#sheet-18-29-table-theme-catalog-2026-11-29)
- [SHEET-18：自定义表格主题的目录、命令与编辑入口](#sheet-18-custom-table-themes-2026-11-29)
- [SHEET-18：完整表格配置字段与设置入口](#sheet-18-table-config-settings-2026-11-29)

<a id="sheet-18-29-auto-expand-shared-theme-dependencies-2026-11-29"></a>

<a id="sheet-18-29-auto-expand-shared-theme-dependencies-2026-11-29--sheet-18--29-自动扩表共享事务与原生主题依赖"></a>

## SHEET-18 / 29 自动扩表共享事务与原生主题依赖

日期：2026-11-29。状态：**开发中、未验收**。续接[配置与原生样式](SHEET-18-table-themes.md#sheet-18-29-table-config-native-style-2026-11-29)。本批只实现、补测试草稿及只读语法/引用/diff；测试、类型、构建、WASM、dev、浏览器、Office 和性能全部后置。不以早先四 WASM 打包通过结论证明本批。

<a id="sheet-18-29-auto-expand-shared-theme-dependencies-2026-11-29--输入tab-与粘贴的唯一事务"></a>

### 输入、Tab 与粘贴的唯一事务

[输入事务规划器](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-input-transaction.ts) 先在完整 detached workbook 中应用普通输入，再调用 Sheets 的真实写入扩表 helper，协调表配置资源，最后按需合成已有物理行带插入规划。表格范围变更与物理 append 分开：普通相邻输入/粘贴只增长 metadata，不移动原单元格；末数据格 Tab 复用行带规划，移动表格列带下方内容，汇总行前追加。没有另执行输入命令或追加命令形成两份历史。

[命令入口](../../packages/office-studio/src/api/sheet-cell-input-commands.ts) 将上述候选一次交给现有 commitWorkbook，复用公式重算、所有表格筛选刷新、样式和内容历史。`navigation:'tab'|'shift-tab'`、`dismantleMerges:boolean` 是编辑命令的可选字段；结果 `selection` 只有在发布的模型/版本/历史 owner 仍有效，且最终 API 选区与当前模型归一后的预期一致时返回。BeforeCommand 前冻结原输入参数、目标、用户、模型/历史 owner、版本及导航选区；本地确认 guard 通过 WeakMap 调用，不序列化到 DTO。部分合并先抛既有确认异常，输入稿和行变化都未发布，确认后重新规划同一输入候选。

导航归一复用现有 normalizeSheetSelection/resolveVisibleSheetSelection。内容提交保存原请求点，由 commit 在真正重算/刷新筛选后的模型上解析；返回前再次按最终模型核对可见点，防止新行被隐藏后误判未导航。监听者改选或编辑其他内容后不将选区拉回。只导航、无内容变化时只执行选区 operation，不创建内容历史。多选/多格、表外与 Shift+Tab 首数据格保留原选区移动路径。

完整候选检查覆盖原生权限、生成计算列、跨表公式变化与 STOP/WARNING 数据验证。[共享验证](../../packages/office-studio/src/features/sheet-workbench/sheet-range-editor-validation.ts) 增加返回结果的 helper，已有断言调用保持原语义。纯局部文字格式不重新判定原值有效性、不自动扩表；同次新增/生成格仍校验。

[纯粘贴规划器](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard.ts) 在真实粘贴/资源进入候选后、最终权限及 DV 之前应用扩表。精确写入 geometry 包含明确空值和筛选后的实际行，不从 diff 猜触发；计算列不覆盖显式空值。cut、仅格式、仅列宽和独立图片路径不触发。最终 sheetChanges/workbookResources 包含扩表及额外生成格，新增标题和跨表公式同样进入验证。超宽下方粘贴不吞成表扩列，新增公式标题仍明确拒绝而不丢公式。

[粘贴事务](../../packages/office-studio/src/api/sheet-clipboard-commands.ts) 保存所有实际变化 sheet 和完整原 workbook resources；optional-paste 切换回仅格式时恢复原表范围、生成格和关联资源，再 amend 原一笔历史。恢复后的实际内容变更同样校验，不能只复核最初粘贴选区。程序 setValues 保留原语义，不从任意模型差异推断自动扩表。

输入/粘贴/Tab 扩表在固定 v1.6.0 中未找到对应普通编辑 hook，不能声称为固定源码原有行为；本批按目标中明确的自动扩展闭环补充。具体固定来源和 Microsoft Office 可观察行为依据见[Sheets 入口与 helper 专项](SHEET-18-table-structure.md#sheet-18-auto-expand-input-tab-2026-11-29)，不新增常规 Ribbon 根。

<a id="sheet-18-29-auto-expand-shared-theme-dependencies-2026-11-29--原生主题和索引调色板"></a>

### 原生主题和索引调色板

[NativeStyleSource](../../crates/office-io-common/src/table_theme.rs) 增加 optional `themeXml` / `indexedColors`，保留实际 DrawingML theme 与 styles palette，仍用同一 Worker/WASM envelope。style+DXF 合计 16 MiB、theme 16 MiB、palette 最多 256 项，每项 6/8 位十六进制；TS 归一化对全书所有表来源 XML 累计限制为 64 MiB，并深复制来源。稀疏数组、坏颜色、不合法 theme 根/方言、缺主题色或字体 scheme 依赖不静默接受。

[parser 原生来源](../../crates/office-parser/src/table_theme_sidecar.rs) 通过当前真实 OPC 关系读取 theme 和 palette；只有真实 theme/font 引用才附带 theme，保留主流/Strict 命名空间。外部或歧义 theme 关系明确失败。默认字体颜色也按当前 palette/theme 解析，不以独立默认色覆盖。旧主题来源指纹和当前单格 XF 归属规则继续有效。

[writer 主题协调](../../crates/office-writer/src/xlsx_table_theme.rs) 将表格真正需要的 native theme 与 CF/sparkline 已选择的全书主题协调；通过现有 [XLSX OPC 写出](../../crates/office-writer/src/xlsx.rs) 生成真实 theme part、content type 和关系。原始 DXF 仍保留 theme/indexed 链接，不把作者色关系平铺成固定 RGB。

[palette 输出](../../crates/office-writer/src/xlsx_sparkline.rs) 与表来源共用全书 palette，输出真实 styles/colors/indexedColors。比较时临时 materialize 源和目标有效颜色、保留 tint 与 64/65 自动色；实际 native 输出保留 indexed。多个表或其它资源的全书主题/有效索引色确实不兼容时返回 TABLE_THEME_CONFLICT/TABLE_PALETTE_CONFLICT，不能悄悄换色。本批未实现任意多主题/冲突 palette 的无损合并，不把明确失败标为完整复杂资源支持。

调色板协调先归一化等价的6/8位、大小写及sparkline既有允许的前导`#`，避免同色被误报冲突或把CSS前缀写入原生rgb属性；现有writer palette草稿追加对应断言，未运行。

这里的256项是本项目来源预算，不是Excel支持数量。[Microsoft的索引色差异说明](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/96467cf3-9915-45d8-b997-9183e29b29e4)记录标准的rgbColor条目可继续增长，而Excel限制为64项；大于65的indexed引用本批仍明确拒绝，不把预算长度当作已验证的Office兼容性。

<a id="sheet-18-29-auto-expand-shared-theme-dependencies-2026-11-29--草稿及未完成"></a>

### 草稿及未完成

主线新增[共享输入/导航/粘贴/API](../../packages/office-studio/tests/table-input-shared-transaction.contract.test.js) 15 个测试声明，追加[TS 来源边界](../../packages/office-studio/tests/table-config-shared-boundary.contract.test.js) 2 个、[common 主题/调色板](../../crates/office-io-common/src/table_theme.rs) 2 个、[真实 ZIP 依赖](../../crates/office-parser/src/sheet_table_theme_roundtrip_tests.rs) 3 个；均未运行。覆盖生成格 STOP、明确空值、Tab 原子确认、before/after 历史、optional-paste 恢复、hook/observer、筛选后真实导航点和保留颜色依赖。Sheets UI/helper 与 Docs 草稿另计，不能合并成运行通过数量。

剩余：全部运行与 Office 独立重开，Windows IME/焦点/Ant 明暗、其它输入宿主、大表 Worker/复制/内存实测，完整设计/转换回范围、多格数组、公式标题的 Office 语义、复杂 named style/多主题与 palette 合并、几何变化后的旧末行直接样式。保持完整目标，所有 65 组仍未验收；本批新增下级行为不改变 Sheets72 / Docs54 常规根或 215 函数/8 类基线。

---

<a id="sheet-18-29-table-config-native-style-2026-11-29"></a>

<a id="sheet-18-29-table-config-native-style-2026-11-29--sheet-18--29表格配置共享边界与原生主题"></a>

## SHEET-18 / 29：表格配置共享边界与原生主题

日期：2026-11-29。状态：开发中、**未验收**。固定 Univer v1.6.0 commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。固定八字段、五项菜单、Facade、Ant 设置及权限/历史见[配置入口专项](SHEET-18-table-themes.md#sheet-18-table-config-settings-2026-11-29)；本记录覆盖主线资源、样式与文件边界。测试、类型检查、前端/Rust/WASM 构建、dev、浏览器、Office 和性能全部后置。

<a id="sheet-18-29-table-config-native-style-2026-11-29--固定契约和资源更新"></a>

### 固定契约和资源更新

[set-sheet-table.command.ts](../../../univer/packages/sheets-table/src/commands/commands/set-sheet-table.command.ts)、[table-manager.ts](../../../univer/packages/sheets-table/src/models/table-manager.ts) 与 [update-formula.controller.ts](../../../univer/packages/sheets-formula/src/controllers/update-formula.controller.ts) 分别确认配置编排、metadata 行列操作和表名/删表/删列的公式行为。metadata resize 改表范围，不移动单元格；固定 delete-table 保留值并使真正表引用失效，不能当成 convert-to-range。

[共享配置资源](../../packages/office-studio/src/features/sheet-workbench/sheet-table-config-resources.ts) 按原表 stable ID 处理当前候选，覆盖 cell、sparkline、CF/DV 表达式、所有作用域定义名称及各表计算/汇总公式。删除列按旧 stable ID 判断，隐式引用按实际旧 owner 范围绑定。[词法表名更新](../../packages/office-studio/src/features/formula/formula-table-rename.ts) 保留字符串、列名、函数和外部工作簿；bare 名称按实际 sheet 的局部/全局名称遮蔽判断。受控重写同步有效 array/calendar 来源；导入的 INDIRECT 原字符串保留，仅更新显式 table alias。table 切片器和断开连接的共享缓存按实际列身份协调；没有把恰好同范围的静态图表或透视源改成表绑定。

[列分配](../../packages/office-studio/src/features/sheet-workbench/sheet-table-column-structure.ts) 抽出几何无关 `allocateSheetTableColumns`，保留完整 native source 中已删除列的 ID 预留；表在 XFD 旁向左扩大不再借虚拟 append 坐标判断越界。输入属性归一由配置模块完成，新增真实标题由候选模块水合，旧正文不随 metadata 操作移位。

[命令签名](../../packages/office-studio/src/api/workbook-command-guards.ts) 区分缺省、own undefined、数组空洞、日期、负零与嵌套字段；[Studio](../../packages/office-studio/src/api/office-studio.ts) 在 BeforeCommand 前冻结配置/删除目标，复核参数、模型/历史/用户及版本。修复 hook 新增 `sortInfo:undefined` 可能绕过 JSON.stringify 签名并暗中清状态的问题。八字段和删除命令仍通过同一事务，不添加第二份内容历史。

<a id="sheet-18-29-table-config-native-style-2026-11-29--实际样式继承和导出分层"></a>

### 实际样式继承和导出分层

[样式继承](../../packages/office-studio/src/features/sheet-workbench/sheet-style-inheritance.ts) 在 workbook/sheet/axis/range theme 之上、cell direct 之下应用实际 table theme。[Excel 视图适配](../../packages/office-studio/src/services/excelViewAdapter.ts) 给每个 detached sheet 深复制表样式上下文，稀疏空格使用同一 resolver，未创建逐格 DOM。常规格、空格、表头、条纹与边界复用同一规则；CF 仍在后续场景阶段生效。

六套固定主题共享[色值 JSON](../../packages/office-studio/src/features/sheet-tables/sheet-table-theme-colors.json)，TypeScript gallery/resolver 与 Rust 格式适配共用，不映射成近似 Office builtin。`styleDefinition` 是当前可编辑主题的属性定义；`nativeStyleSource` 是尚未完整投影的当前 custom style 和它真正引用的紧凑 DXF 来源。显式选新注册主题清除旧来源，保留当前未知主题时不按同名 builtin 覆写。

[导出上下文](../../packages/office-studio/src/features/sheet-tables/sheet-table-export-context.ts) 只在 detached snapshot 中解析使用的 catalog，按既有 resolver 移除 table 层缓存，保留 workbook/sheet/axis/range-theme 基底及真正 direct 样式。`includeTableStyles:false` 只关闭表样式，仍保留 table 过滤行对底层 range-theme 条纹的影响。无 totals 的稀疏末行按真实基底生成格式格，覆盖默认字体、行列和范围主题继承；同次最多新增 100,000 个此类格式格，超预算明确失败，不截断表内容。此预算不是性能阈值的实测结论，大任务路径仍待继续。

<a id="sheet-18-29-table-config-native-style-2026-11-29--真实-xlsx-与当前来源优先"></a>

### 真实 XLSX 与当前来源优先

Office 依据为 Microsoft 的 [TableStyle](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.tablestyle?view=openxml-3.0.1)、[TableStyleValues](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.tablestylevalues?view=openxml-3.0.1)、[DifferentialFormat](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.differentialformat?view=openxml-3.0.1) 和 [DiagonalBorder](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.diagonalborder?view=openxml-3.0.1)。这些说明原生结构，不代替真实 Office 的布局/重新应用验收。

[xlsx_table_theme.rs](../../crates/office-writer/src/xlsx_table_theme.rs) 实际注册 styles part 的 custom `tableStyle/tableStyleElement` 与 DXF，原生 tableStyleInfo 引用当前注册名称。whole/header/total/行列条纹/边界和角格分别投影；字体、颜色、数字格式、对齐、换行与边框写真实属性。无 totals 的末行不误用仅 totals 生效的 native totalRow，生成其真实格式格。原生 API 未经前端适配时也使用 workbook defaultStyle 兜底，不能为新增空格另造 Aptos 默认字体。

审阅补正：双对角线同笔只写一个 diagonal 并设置两个方向，异笔明确拒绝无损合并；wrapStrategy 同步 wrapText，TS/Rust 每个区段合并前同步 wrap/strategy，允许上层 wrap:false 覆盖旧策略；显式 fill/font.color null 写出清除；CSS rgb 色值通过现有共享颜色解析写出，避免灰色边框落成黑色。新建与已有但缺 style 的末行格都先使用真实默认基底。复杂样式的全部视觉语义仍未验收。

[共享主题来源](../../crates/office-io-common/src/table_theme.rs) 的指纹覆盖实际 tableStyleInfo、当前 native style 及所引用 DXF；无关 DXF 不使来源失效。[原生侧栏读取](../../crates/office-parser/src/table_theme_sidecar.rs) 通过真实 workbook styles/theme 关系读取。匹配时恢复作者主题名/定义与原 flags；外部改变样式、DXF 或开关后使用当前 native 来源，旧快照不覆盖。当前 RGB custom style 可按真实 DXF 重绑定写出；依赖尚未保留的 theme 资源或同名冲突明确失败，不用缺失的 custom style 名静默回退 builtin。

原生 XF 的已映射格式组通过 `CellPayload.directStyleProperties` 进入 normalizer，默认字体通过 `WorkbookPayload.defaultFont` 提供真实继承基底；带已归属格式的 cell 标记为派生样式，初始化不能把默认黑色或旧缓存再采样为 direct。named cell style 暂保留完整来源，不猜其继承。无 totals 末行的项目补绘另记录原 direct 样式，只有当前 cell XF 与所引用 font/fill/border/numFmt 的指纹匹配才恢复 `authoredStyle`；外部改单格格式保留当前格式。来源不缓存正文或旧值。`NativeCellStyleDto` 与现有 optional parser 字段扩展没有改变 Worker/WASM envelope 或新增函数。

公开 `columnsJson.dataType/meta/style` 通过[有限 JSON 边界](../../packages/office-studio/src/features/sheet-tables/sheet-table-column-source.ts)和[table view sidecar](../../crates/office-io-common/src/table_view.rs)按 native 列身份保存，独立于单元格实际类型。拒绝非有限值、环、稀疏数组、孤立代理项和不合法类型；每列 1 MiB、32 深度、100,000 节点，与 Rust 一致。该数据转换不称零拷贝。

<a id="sheet-18-29-table-config-native-style-2026-11-29--草稿静态与剩余"></a>

### 草稿、静态与剩余

本批主线新增 [共享边界](../../packages/office-studio/tests/table-config-shared-boundary.contract.test.js) 12 个 TS 声明、[真实 ZIP 主题/XF](../../crates/office-parser/src/sheet_table_theme_roundtrip_tests.rs) 8 个 Rust 声明、[共享来源](../../crates/office-io-common/src/table_theme.rs) 2 个与 [writer DXF](../../crates/office-writer/src/xlsx_table_theme.rs) 2 个 Rust 单元草稿。覆盖 rename/delete/shrink、作用域遮蔽、literal/external、alias/array、XFD/stable/native ID、六主题/空格/direct、导出分层/默认字体、列 JSON 与 own undefined、原生样式/当前外部修改/末行格式证明及逐层关闭换行。Sheets 子任务 28 条契约及 6 条浏览器声明另计。所有草稿未运行。

累计只读静态快照见[续接记录](WORKBENCH-CONTINUATION-2026-11-28.md)，不能作为 Rust 类型/借用、运行行为或 Office 验收。该适配新增 styles/theme 读取、原生 cell XF 扫描、末行属性证明及 detached 样式格，尚无内存/复制/耗时实测，不声称优化或达标。

仍需继续：输入/粘贴/Tab 自动扩表、完整设计/转换回范围、复杂 native named style/theme/自定义调色板、几何外移后的静态末行格式协调、全部样式清除/透明/对角线/原生重新应用组合、导出极大范围 Worker 路径、协作服务、真实 Office 独立重开和两后端/Ant 主题/焦点/IME。非等宽 Docs 节栏另见[Docs 专项](DOC-03-columns-pagination.md#doc-03-12-22-explicit-section-columns-2026-11-29)。本批未缩减最终范围，全部 65 组保持未验收。

---

<a id="sheet-18-29-table-theme-catalog-2026-11-29"></a>

<a id="sheet-18-29-table-theme-catalog-2026-11-29--sheet-18--29全书表格主题目录与原生样式绑定"></a>

## SHEET-18 / 29：全书表格主题目录与原生样式绑定

日期：2026-11-29。固定 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**生产代码已修改，未验收。测试、类型、编译、WASM、dev、浏览器、Office 和性能均未运行。**

续接[自定义主题](SHEET-18-table-themes.md#sheet-18-custom-table-themes-2026-11-29)、[原生样式](SHEET-18-table-themes.md#sheet-18-29-table-config-native-style-2026-11-29)和[主题/调色板依赖](SHEET-18-table-themes.md#sheet-18-29-auto-expand-shared-theme-dependencies-2026-11-29)。此前只为使用中的表格定义生成原生样式，未使用目录没有 Office 保存/恢复链；本批补该链路，不以内部 JSON 保存替代二进制格式适配。

<a id="sheet-18-29-table-theme-catalog-2026-11-29--来源归属与计数"></a>

### 来源、归属与计数

固定来源为 [TableManager](../../../univer/packages/sheets-table/src/models/table-manager.ts)、[Table](../../../univer/packages/sheets-table/src/models/table.ts)、[主题注册控制器](../../../univer/packages/sheets-table/src/controllers/sheet-table-theme.controller.ts)及[六主题/边框工厂](../../../univer/packages/sheets-table/src/controllers/table-theme.factory.ts)。工作簿级目录与表格应用的主题是不同所有者；固定边界样式不等同 Office 的首末列强调开关。

原生结构依据为 Microsoft [TableStyles](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.tablestyles?view=openxml-3.0.1)和[TableStyleInfo](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.tablestyleinfo?view=openxml-3.0.1)，2026-11-29读取。它们确认全书样式集合与每表样式应用信息分层；项目扩展目录、作者身份恢复及变体证明属于本项目实现，不冒称 Office 或 Univer 原有私有协议。

本批不新增 UI、常驻/插件/溢出/上下文 Ribbon 根或函数。目录条数、变体数和草稿数各自统计，不是新增功能数。完整表格设计的命令、真实汇总行几何与 Ant 配置由 Sheets 子任务接续；下述变体是共享保存边界，不能独立代表设计入口验收。

<a id="sheet-18-29-table-theme-catalog-2026-11-29--生产链路"></a>

### 生产链路

1. [WorkbookModel](../../packages/office-studio/src/domain/model.ts)新增 `nativeTableThemes`，使用抽出的 `SheetTableNativeStyleSource`。它保留无作者投影的全书原生 custom tableStyle、引用 DXF、所需 theme 和 indexed palette。原表格 `nativeStyleSource` 共用同一类型。
2. [导出上下文](../../packages/office-studio/src/features/sheet-tables/sheet-table-export-context.ts)在派生输入给真实共享消费者附加 `styleCatalogName`，并传 `rangeThemeOrder`；相等的独立 inline definition 不会因同名或内容相等被推断成共享。作者模型不写入标记或原生别名。
3. [writer](../../crates/office-writer/src/xlsx_table_theme.rs)先登记当前独立 native 来源，再为全部目录定义登记真实 `tableStyles/tableStyle/DXF`。没有表格实例的工作簿也输出目录。原生名称冲突或占用 builtin 名时分配独立别名，保留作者名称。
4. `styles.xml/extLst` 写入有限、版本化目录，使用 XML 文本序列写出 JSON 并转义，不只改 `Element.text` 的缓存。目录记录作者定义、当前 native name 及样式/DXF指纹；显式顺序跨 Rust map 传递，不因 `custom-10/custom-2` 排序改变原目录顺序和删除 fallback。
5. [parser](../../crates/office-parser/src/table_theme_sidecar.rs)通过真实 workbook styles/theme 关系读取，即使没有 table 也读取目录。每条目录只在对应当前 native 样式及其引用 DXF 指纹匹配时恢复；外部删样式或修改 DXF 不会从旧快照复活。无关 DXF、索引重排、结构空白及 SpreadsheetML Strict namespace 转换不单独导致旧来源失效。
6. [table view](../../crates/office-parser/src/table_view_sidecar.rs)与[table sidecar](../../crates/office-parser/src/table_sidecar.rs)联合检查当前每表投影证明和目录证明后恢复 live catalog consumer。外部改 tableStyleInfo、变体或控件使来源失效时保留当前 nativeStyleSource，不把本地作者样式语义强套到外部开关。
7. [归一化](../../packages/office-studio/src/parser/workbookTableThemes.ts)、[workbook normalizer](../../packages/office-studio/src/parser/workbookNormalizer.ts)和[公共模型输入](../../packages/office-studio/src/api/model-utils.ts)保留目录、顺序和独立 native 来源，使用独立副本。原有命令继续在同一 catalog 上编辑，一次历史影响全部真实消费者，独立 inline/native 来源保持独立。

未知/无效目录版本只诊断并使用当前原生样式；不假装认识新的作者扩展字段。未投影 custom native 样式保存/再写出已经接线，不代表已在 Canvas/UI 完整投影或支持任意原生扩展编辑。

<a id="sheet-18-29-table-theme-catalog-2026-11-29--表格选项与独立变体"></a>

### 表格选项与独立变体

[Canvas resolver](../../packages/office-studio/src/features/sheet-tables/sheet-table-style.ts)与 writer 使用一致合同：首末列选项缺省保留原主题；显式 false 只保留物理边框；true 恢复该区段并补缺省 bold，主题明确 bold:false 优先。作者主题定义不变。列条纹仅在对应 column 区段缺省时取同序 row 区段，显式 null 不回退。

同一主题被不同首末列选项消费时，writer生成每表 native 变体，corner及无 totals 的真实末行格式共用该有效定义。固定原始边框需要的 native first/last flag 仍用于格式投影；作者开关由每表来源证明恢复，不把 native 强制 flag 当成作者值。

[共享 ThemeState](../../crates/office-io-common/src/table_theme.rs)新增可选 `catalogName`。只有当前变体证明与目录 master 证明均有效且作者定义相符时，重开才恢复共享绑定。有效可重建变体不进入独立 native 目录，避免重开/再保存累积 ghost 样式；外部编辑后的变体则保为当前原生来源。没有新增 Worker/WASM envelope 或版本兼容分支，统一验证须重建匹配产物。

<a id="sheet-18-29-table-theme-catalog-2026-11-29--不完整来源预算与开销"></a>

### 不完整来源、预算与开销

单个未知或不完整原生样式不再因为 theme/DXF 语义校验失败而使整书表格 metadata 被丢弃。可压缩的来源只保存真正引用 DXF；不能安全压缩时保留原索引空间和原 DXF，并发出 `TABLE_THEME_SOURCE_RETAINED`。writer仍要求完整语义校验，损坏来源明确拒绝 Office 导出，内部快照保原；不静默生成缺格式文件。

目录最多4096条、目录 JSON 16MiB、单作者定义1MiB。每原生来源 style+DXF最多16MiB、DXF最多4096、theme最多16MiB、palette最多256。表格与独立来源在 TS 共用64MiB XML预算；native目录同时有累计预算。大小写重复 native 名、非法名称、未知 DTO字段、不完整/重复顺序均拒绝。最终styles XML连同转义后的目录还需满足已有16MiB读取预算，不能写出自身无法重开的部分产物。

本批增加全书目录序列化、styles读取、来源副本及变体；Rust/Worker承担二进制IO，TS准备仍含克隆。没有实测时间、复制/峰值内存或大数据阈值，不宣称优化、达标或端到端零拷贝。巨大目录/变体去重与分块仍需按同一数据集验证后继续。

<a id="sheet-18-29-table-theme-catalog-2026-11-29--未运行草稿与实际检查"></a>

### 未运行草稿与实际检查

| 草稿 | 本批新增声明 | 覆盖 |
| --- | ---: | --- |
| [catalog二进制契约](../../crates/office-parser/src/sheet_table_theme_catalog_roundtrip_tests.rs) | 15 | 无table未使用目录、两表共享、相等inline独立、derived绑定校验、外部DXF/删除/flag/Strict、native theme/palette、同名alias、不完整无关来源/未知版本、独立选项变体和外部改变体 |
| [common](../../crates/office-io-common/src/table_theme.rs) | 3 | native大小写身份、作者定义/未知字段、DXF重排/Strict/当前资源指纹、raw保留与预算拒绝 |
| [writer](../../crates/office-writer/src/xlsx_table_theme.rs) | 2 | 明确false字体/边框、作者不改、column区段缺省与null区别 |
| [TS/API契约](../../packages/office-studio/tests/table-theme-catalog-office.contract.test.js) | 8 | detached定义、显式顺序/unused、live resolver、native副本与累计预算、非法目录/API一次undo/redo及内部重开 |
| [浏览器二进制往返](../../tests/browser/sheet-table-theme-catalog-office.spec.ts)与[实际IO夹具](../../packages/office-studio/tests/fixtures/sheet-table-theme-catalog-office.js) | 2 | 真Facade→writer Worker/WASM→XLSX→parser→重开→共享编辑/undo/redo→再次二进制重开，含独立inline/native、不同首列选项、未使用目录与复制/transfer计量 |

合计30个新增声明，全部运行0。独立浏览器配置已写入，未启动Vite/浏览器。现阶段只读语法、引用、Rust模块路径、来源/文档链接与diff结果见[续接记录](WORKBENCH-CONTINUATION-2026-11-28.md)，不代替类型/借用/编译和实际Office重开。

继续缺口：完整设计命令/汇总行和来源、未知原生格式的完整Canvas/UI投影、任意冲突多theme/palette的可编辑归一、named cell style、复杂联合/隐式调用者引用、协作服务、大型Worker/内存路径、独立Office程序往返与全部真实验收。随后[表级meta批](SHEET-18-table-api.md#sheet-18-29-table-meta-2026-11-29)在同一parser草稿文件追加2声明（文件现17），并在既有浏览器声明追加meta断言；不重复计入本批30新增。全部65组保持未验收，功能范围不缩减。

同日错误边界续补：原生styles读取失败不再被旧lazy分支静默吞掉，否则无table书的目录会在保存时消失；存在但不可读/关系重复或external的styles明确使解析失败，合法缺省styles关系使用空资源集。新增2条只读待运行草稿覆盖此边界（同文件现19），目录批累积新增32声明。writer在主题解析前将table XML、每表native来源和独立native目录按同一64MiB累计准入；XML中的catalog文本复用[JSON无损转义](SHEET-18-table-api.md#sheet-18-29-table-meta-2026-11-29)。这些是校验/保真代码，不是运行通过或性能结论。

---

<a id="sheet-18-custom-table-themes-2026-11-29"></a>

<a id="sheet-18-custom-table-themes-2026-11-29--sheet-18自定义表格主题的目录命令与编辑入口"></a>

## SHEET-18：自定义表格主题的目录、命令与编辑入口

日期：2026-11-29。固定参考 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**未验收**。续接[完整配置与五项操作](SHEET-18-table-themes.md#sheet-18-table-config-settings-2026-11-29)、[自动扩表](SHEET-18-table-structure.md#sheet-18-auto-expand-input-tab-2026-11-29)及[共享主题依赖](SHEET-18-table-themes.md#sheet-18-29-auto-expand-shared-theme-dependencies-2026-11-29)。本批不代表整个 SHEET-18 或 Pro 工作台完成。

<a id="sheet-18-custom-table-themes-2026-11-29--固定入口与分类清点"></a>

### 固定入口与分类清点

| 入口及来源 | 分组、位置、条件、命令与数据 |
| --- | --- |
| [SheetTableThemePanel][sheet-18-custom-table-themes-2026-11-29--panel] 默认样式 | 表格主题侧栏第一组，6列默认主题，固定6项；已有表时可用，选中值来自 TableManager。每项执行 `sheet.command.set-table-config` 的 `theme`。 |
| [SheetTableThemePanel][sheet-18-custom-table-themes-2026-11-29--panel] 自定义样式 | 第二组，5列布局；首项新增，随后是已注册的 `table-custom-*`。最多11个；新增采用 `sheet.command.add-table-theme`，目录注册和目标表选择进入同一次undo。 |
| 自定义主题选择与删除 | 每个已保存自定义主题各有1个选择和1个删除入口；删除在选中或悬浮/焦点时可见，执行 `sheet.command.remove-table-theme`。 |
| 自定义颜色编辑 | 仅当前选中自定义主题时出现，顺序为标题、第一条纹、第二条纹、末行，共4个颜色入口；固定调用 [SetRangeThemeMutation][sheet-18-custom-table-themes-2026-11-29--set-theme]，修改选中定义，自动选择黑/白文字；标题/末行补对应外边框。 |
| [Worksheet Facade][sheet-18-custom-table-themes-2026-11-29--facade] | 固定 `addTableTheme(tableId, themeStyleJSON): Promise<boolean>` 将JSON装为RangeThemeStyle后执行add命令；不是两次独立的register/set配置调用。 |

[常量][sheet-18-custom-table-themes-2026-11-29--const]规定前缀 `table-custom-` / `table-default-`；[主题工厂][sheet-18-custom-table-themes-2026-11-29--factory]规定新自定义主题的上、左、右、下四条细线。[add命令][sheet-18-custom-table-themes-2026-11-29--add]注册 `themeStyle.toJson()` 并更新目标表；[remove命令][sheet-18-custom-table-themes-2026-11-29--remove]选其它自定义主题，否则第一个默认主题，然后删除目录定义。

固定panel分类计数：新增常驻Ribbon、扩展Ribbon、溢出和Canvas菜单根均为0。固定侧栏内部默认选项6、新增1、每个自定义主题选择/删除各1、选中自定义时颜色4，动态入口数为 `7 + 2C + 4I`，其中 `0 ≤ C ≤ 11`，I表示当前是否选中自定义。此数只描述固定panel入口，不作为功能闭环完成证明。

本地保留共享目录能力，实际是1个Select控件，其选项按 `去重(当前styleName ∪ 6个默认名 ∪ 全部rangeThemes键)` 生成；除6默认和C个前缀custom外，当前未知native名以及普通范围主题等额外共享选项数单列为 `E = |该并集 \ (6默认 ∪ C个custom)|`，总选项为 `6 + C + E`。本地额外E项不是新Ribbon/上下文根入口；同一Select不能按每项再计一次实体控件。新建1、已保存前缀custom可见时删除/保留1、选中可编辑custom时ColorPicker4，属于本地上下文内部控件口径。

固定版没有独立convert-to-range命令或菜单；`ITableOptions`的footer/totals等仍有todo，不能把本批主题编辑冒称完整表格设计。删除表格定义的引用失效语义不等于转换为普通区域；转换另批推进。

<a id="sheet-18-custom-table-themes-2026-11-29--本地实现差异与完整事务"></a>

### 本地实现、差异与完整事务

[主题模型](../../packages/office-studio/src/features/sheet-tables/sheet-table-theme.ts)严格接收固定 `themeStyle: RangeThemeStyle` 或互斥的本地 `themeStyleJson`，以及既有目标/版本/历史/用户/工作台host。验证主题名称、保留内置名称、公共短字段别名和完整扩展。新主题保留四条固定细线，前缀和11个UI上限与固定一致；命名按现有安全整数后继分配，避免导入乱序/删除后的重名。固定公共add命令本身未限制11个，本地同样把这个上限留在新建UI。

[命令注册](../../packages/office-studio/src/api/sheet-table-theme-commands.ts)在一个detached候选中完成目录注册/同名替换、目标表选择、相关规则和实际样式刷新，再做所有受影响工作表/范围的查看与编辑权限检查，最终只commit一次。目标表、原model、revision、history generation、当前用户、原始参数/构建器和WeakMap guard在准备与提交前重复检查。公共命令observer不能篡改nested JSON或builder后继续发布。变更后的事件包含受影响sheet/range，不谎报物理行列移动。

同名修改更新使用目录的其它表格和普通范围规则。原生同名但自有 `styleDefinition`/`nativeStyleSource` 的其它表属于独立来源，保留原来的定义；目标表显式选择新定义时释放旧inline/native绑定，直接单元格格式仍有最终优先级。候选持有独立目录副本，替换已有名称保留目录顺序，undo恢复旧定义和原选择，而不是简单删掉覆盖前已存在的目录项。固定add的undo配置字段为 `themeStyle`，与其setter的 `theme` 不一致；本地使用完整内容快照恢复，不复制这一问题。

删除主题首先保护所有内置名称。目标表按固定行为改选第一个其它自定义主题或 `table-default-0`，即使删除的是尚未选中的自定义主题也遵循固定目标表切换；其它实际目录依赖表同步回退。普通范围规则引用已删除目录时移除对应规则，保留其它规则，并检查所有这些范围的权限；这比固定仅删目录后留下悬空规则更明确，是本地差异。所有变更一次undo可还原目录、表选择、规则和实际样式。

[Facade](../../packages/office-studio/src/api/facade.ts)补齐固定Worksheet.addTableTheme及本地removeTableTheme；FSheetTable提供addTheme/removeTheme并复用相同命令/上下文。[原配置弹窗](../../packages/office-studio/src/components/spreadsheet/SheetTableConfigFields.vue)在“表格样式”内装配[主题字段](../../packages/office-studio/src/components/spreadsheet/SheetTableThemeFields.vue)，保留原五项操作顺序；以Select展示默认/已注册选项，用Button新建、删除/保留，用FormItem/ColorPicker编辑四种颜色。颜色修改保留其它字体、边框和扩展，释放旧theme/tint颜色来源后选黑/白对比文字。所有控件均使用antdv-next并沿统一ConfigProvider；间距/辅助文本使用主题token，没有新原生可替换控件。

本地颜色/新建/删除先在弹窗草稿中编辑，应用时一次提交，取消无目录/历史改动；固定侧栏每次操作即时执行，此为明确交互差异。四个颜色入口与默认/自定义分组语义保持一致，没有用消息替代保存。Modal原owner检查继续覆盖composition、当前选区、内容与宿主变化。

<a id="sheet-18-custom-table-themes-2026-11-29--草稿静态检查与未验收范围"></a>

### 草稿、静态检查与未验收范围

[18条契约草稿](../../packages/office-studio/tests/sheet-table-theme.contract.test.js)覆盖builder/JSON边界、别名/扩展、名称/内置保护/Unicode、11个UI上限及安全命名、四边框、颜色对比和theme/tint释放、候选无别名、共享表/范围依赖、独立原生同名来源、删除fallback、直接格式、Facade一次历史、覆盖旧定义undo、内部保存重开、跨表保护、陈旧owner、observer修改JSON/builder、提交后事件和纯格式不触旧非法值DV。

[浏览器草稿](../../tests/browser/sheet-data-toolbar.spec.ts)追加4条：新建取消/保存、实际ColorPicker修改/一次undo、删除fallback/undo、11个上限下的选择和删除入口。草稿尚未运行，不作为IME、焦点、明暗主题或Office应用往返证明。

静态检查：7段脚本、2份Vue模板、255处相对引用，语法/引用错误0、行尾空白0；18条契约和4条新增浏览器声明计数；node --check和相关diff空白检查通过。本批未运行测试、类型检查、构建、Rust/WASM、dev、浏览器、Office或性能基准。Context7配额耗尽，组件调用依据项目保存的[antdv-next文档](../llm.md) ColorPicker.valueFormat等章节与既有同库实现核对。

所有新增能力保持未验收。已确认的Office缺口：当前writer只为被table引用的定义生成native样式，parser/normalizer尚未恢复完整workbook.rangeThemes目录；未使用自定义主题经XLSX重开会丢目录，已用主题的inline定义可保留但不代表custom编辑目录恢复。此缺口由主线继续补目录sidecar及当前native指纹校验，不以同名覆盖独立原生来源。仍需验证完整Office主题目录/原生DXF与theme/indexed依赖往返、大表目录更新及候选内存/Worker传输、协作历史、全部渲染后端、真实输入法/焦点和跨表权限的浏览器行为。convert-to-range、其余设计入口及完整SHEET-18继续保留原范围。

[sheet-18-custom-table-themes-2026-11-29--panel]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/SheetTableThemePanel.tsx
[sheet-18-custom-table-themes-2026-11-29--const]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/const.ts
[sheet-18-custom-table-themes-2026-11-29--factory]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/controllers/table-theme.factory.ts
[sheet-18-custom-table-themes-2026-11-29--add]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/commands/add-table-theme.command.ts
[sheet-18-custom-table-themes-2026-11-29--remove]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/commands/remove-table-theme.command.ts
[sheet-18-custom-table-themes-2026-11-29--set-theme]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/mutations/set-range-theme.mutation.ts
[sheet-18-custom-table-themes-2026-11-29--facade]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/facade/f-worksheet.ts

---

<a id="sheet-18-table-config-settings-2026-11-29"></a>

<a id="sheet-18-table-config-settings-2026-11-29--sheet-18完整表格配置字段与设置入口"></a>

## SHEET-18：完整表格配置字段与设置入口

日期：2026-11-29。固定参考 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**未验收**。续接[行与计算列](SHEET-18-table-structure.md#sheet-18-table-rows-calculated-columns-2026-11-29)、[表格筛选排序](SHEET-11-18-table-filters.md#sheet-11-18-table-filter-sort-2026-11-29)及[列命令](SHEET-18-table-structure.md#sheet-18-table-column-commands-2026-11-29)。本批覆盖固定配置 DTO 的全部八个顶层字段，不能据此推定完整表格、Sheets 或 Pro 工作台已完成。

<a id="sheet-18-table-config-settings-2026-11-29--固定入口清点"></a>

### 固定入口清点

实现依据 [ITableSetConfig][sheet-18-table-config-settings-2026-11-29--types]、[配置命令][sheet-18-table-config-settings-2026-11-29--command]、[TableManager][sheet-18-table-config-settings-2026-11-29--manager]、[表格控件控制器][sheet-18-table-config-settings-2026-11-29--controls]及其菜单/对话框，先确认数据与命令链，再接本地 UI。固定表格菜单按从上到下顺序为以下五项；本地置于现有表格“排序与筛选”Ant 面板中，保持顺序，以 flex 流式按钮呈现。固定版为 Canvas 左上角附着弹出菜单；本地的入口位置、范围文本输入及主题 Select 与固定版范围选取器/主题侧栏不同，这些布局差异未冒称像素或完整交互对齐。

| 顺序/固定菜单键 | 本地标签与位置 | 显示/禁用条件 | 实际命令与效果 | 固定来源 |
| --- | --- | --- | --- | --- |
| 1 `rename` | 重命名表格；配置按钮行第1项 | 面板当前目标是实际表；宿主禁用、忙碌或组合输入时禁用 | `sheet.command.set-table-config` / `name`；更新各公式 owner 的表引用、保留 stable/native ID | [RenameDialog][sheet-18-table-config-settings-2026-11-29--rename]、[控件][sheet-18-table-config-settings-2026-11-29--controls] |
| 2 `update-range` | 调整表格范围；第2项 | 同上；提交再核对范围、重叠与真实权限 | 同一配置命令 / `updateRange.newRange`；改变表范围/列身份及新列标题，不移动正文 | [控件范围选择][sheet-18-table-config-settings-2026-11-29--controls]、[模型][sheet-18-table-config-settings-2026-11-29--manager] |
| 3 `set-theme` | 表格样式；第3项 | 同上；仅已注册主题及当前未知来源可选 | 同一配置命令 / `theme`；实际模型、稀疏空格与Canvas样式继承 | [ThemePanel][sheet-18-table-config-settings-2026-11-29--theme]、[主题工厂][sheet-18-table-config-settings-2026-11-29--theme-factory] |
| 4 `settings` | 表格设置；第4项 | 同上；字段按钮在全局按钮关闭时禁用 | 同一配置命令 / `filterButtons/calculatedColumn`；本地同时公开真实 `options.showHeader` | [SettingsDialog][sheet-18-table-config-settings-2026-11-29--settings]、[配置类型][sheet-18-table-config-settings-2026-11-29--types] |
| 5 `delete` | 删除表格定义；第5项 | 同上；真实Ant确认；取消无提交 | `sheet.command.delete-table`；保留cells，移除表定义/筛选/样式/切片器连接，实际表引用失效 | [DeleteSheetTableCommand][sheet-18-table-config-settings-2026-11-29--delete] |

分类计数：本批新增常驻Ribbon根0、插件扩展Ribbon根0、溢出根0；固定Canvas表格菜单动作5个全部纳入，以表格数据面板内5个上下文动作呈现。原右键“表格行与计算列设置”升级为“表格设置”，仍是1个本地上下文入口，不重计为固定第6项。主题的6个预设是选择项，不作为6项独立功能完成数。Settings内固定全局筛选按钮1个开关、每稳定列ID一个开关、计算列字段/公式/CSE编辑链；本地另提供标题行开关及“同时更新计算列”勾选。每列开关数量随列模型变化，不能当固定功能计数。

<a id="sheet-18-table-config-settings-2026-11-29--八个配置字段与真实语义"></a>

### 八个配置字段与真实语义

[配置归一及候选模型](../../packages/office-studio/src/features/sheet-tables/sheet-table-config.ts)负责类型和几何；[注册命令](../../packages/office-studio/src/api/sheet-table-config-commands.ts)负责共同权限、验证、历史与事件；[共享资源更新](../../packages/office-studio/src/features/sheet-workbench/sheet-table-config-resources.ts)负责跨sheet公式owner和表绑定资源。沿feature依赖分层，没有在组件中增加公式或写出引擎。

| 顶层字段（固定8项） | 实际实现及明确边界 |
| --- | --- |
| `calculatedColumn` | 复用[计算列模型](../../packages/office-studio/src/features/sheet-tables/sheet-table-calculated-columns.ts)，首数据行模板、隐式结构化引用绑定、每格CSE、空公式停止未来填充且保留cells。可与name/theme/filter/options/sortInfo一起单次提交；与updateRange/rowColOperation混合明确拒绝。混合rename先在最终表名下填充，再改写显式旧名。 |
| `filterButtons` | 全局showAutoFilter和稳定列ID→boolean部分更新；不清条件，不重置排序。非法或不属于最终表的ID拒绝。 |
| `name` | 长度、Unicode/XML文本和统一命名规则；大小写保留；拒A1/R1C1/R/C、sheet/table/全部全局和局部defined-name冲突。共享助手更新cell、名称、CF、DV公式、sparkline、列计算/汇总公式、导入alias及有效数组marker；字面量、外部工作簿、被局部名称遮蔽的bare引用保留。 |
| `updateRange` | 接受本地startCol/endCol及固定startColumn/endColumn；同时出现须一致。固定IRange的rangeType/startAbsoluteRefType/endAbsoluteRefType仅允许0..3，几何仍由四坐标决定。按绝对工作表列交集保留旧stable/native ID，新列独立分配ID并预留保留XML中的已删native ID；无交集则全为新字段。不移动正文/tail。新标题优先实际已有caption，重名唯一化；caption一致的富文本保留，必要写入保留作者样式。 |
| `rowColOperation` | 按固定TableManager合同修改表模型，**不物理移动cells**。insert/delete、row/column、绝对index/count、插列columnsJson均有真实分支。列JSON的displayName/formula/CSE/汇总/按钮及dataType/meta/style保留；JSON必须有限无环、有效UTF-16、稠密且符合共享预算。真正物理移动仍用前批行列专属命令，不能混为一谈。 |
| `theme` | 6个固定table-default主题、既有range主题目录及保留当前未知Office来源；派生实际header/row/column/boundary样式，直接格式仍优先。inline styleDefinition优先；存在nativeStyleSource且无可映射definition时不按同名builtin覆写。显式选择已注册主题清除旧native来源；当前未知样式同名提交保留原来源，避免误删。 |
| `sortInfo` | 固定columnIndex相对表首列，映射stableID；asc/desc/none与own undefined清除均落真实sortInfo。此字段只设置状态指示，不重排cells；实际排序继续用既有sort-table命令。省略字段保留已有状态。 |
| `options` | 固定配置仅showHeader。实际改变table.showHeaderRow、dataRows及标题筛选可见性；不删物理行，不移动内容。创建选项showFooter/hasTotalRow不属于固定setter，本批不冒称新增这些配置字段。 |

固定命令handler只转发6个普通字段加calculatedColumn，漏转发已声明的sortInfo/options；固定TableManager实际支持它们。本项目按固定公开类型和模型实现真实状态与标题边界，并明确记录这一上游差异。updateRange按绝对列交集实现，避免直接复用固定模型中依赖旧/新起始列的可疑索引逻辑。

几何检查使用Office行列上限，保留至少一个实体行并容纳标题/汇总，拒table重叠、pivot输出重叠和新范围内合并；不能容纳时原子失败。容量扩大不改变轴宽高、冻结或隐藏。filter条件和sort字段按stableID重映射，移除字段引用变#REF!，切片器/缓存按真实表绑定协调；不因静态pivot/chart的range恰好相等而将它们自动绑定到表。

<a id="sheet-18-table-config-settings-2026-11-29--历史权限删除及持久化"></a>

### 历史、权限、删除及持久化

所有入口走共同注册命令，同一变更只提交一次内容历史，模型切片、公式、生成标题及资源共同撤销重做。固定Worksheet `setTableName/setTableRange/setTableFilterButtons/removeTable` 与FSheetTable `setConfig/setName/setRange/setTheme/setHeaderVisible/remove` 均由[Facade](../../packages/office-studio/src/api/facade.ts)转发，没有直接修改权威模型。旧行命令文件去掉窄计算列注册，避免相同ID重复注册。

独立calculatedColumn保留已实现的精确单列编辑权限，仍须整表可见；混合普通配置使用完整表权限。候选实际cell、旧/新表footprint及跨sheet资源写入继续检查。STOP验证、revision/history generation/user/active host、选区和参数签名均在提交前复核；签名区分own undefined，防止BeforeCommand额外插入sortInfo:undefined绕过旧JSON签名。删除同样检查被改写的跨sheet引用和数据验证，值事件仅在对应模型/revision仍有效时发布；元数据配置不伪装成物理SheetStructureChanged。

删除是固定delete-table行为，**不是convert-to-range**：保留实际cell内容，删除表定义及table筛选/派生样式，真正的表公式变#REF!；一次撤销恢复定义与资源。删除publication额外有removed:true，面板owner须核实原范围、空columns、最终selection及实际table已消失后才接受，再关闭旧面板并更新视图。

内部save/reopen由现有模型归一及资源保存链承载；新增公开列来源通过[共享列JSON合同](../../packages/office-studio/src/features/sheet-tables/sheet-table-column-source.ts)和主线Office sidecar保存。Office实际custom tableStyle/DXF、复杂native来源、作者XF归属与重开仍由主线Rust解析/写出推进。没有运行文件样本，不能以内部JSON重开草稿替代真实Excel/LibreOffice互操作验收。

<a id="sheet-18-table-config-settings-2026-11-29--ui草稿与静态检查"></a>

### UI、草稿与静态检查

[配置组件](../../packages/office-studio/src/components/spreadsheet/SheetTableConfigFields.vue)使用antdv-next的Button、Modal、Form/FormItem、Input/Input.TextArea、Select、Checkbox、Alert，嵌入[SheetDataPanel](../../packages/office-studio/src/components/spreadsheet/SheetDataPanel.vue)；上下文入口由[菜单模型](../../packages/office-studio/src/components/spreadsheet/sheet-context-menu.ts)和[Workbench](../../packages/office-studio/src/components/ExcelWorkbench.vue)装配。弹窗有独立composition事件，避免Teleport脱离父Form后误提交；composition期间可继续文字输入，提交/取消禁用。捕获模型、revision、history、user、generation和选区，旧弹窗提交拒绝；成功后按过滤隐藏原因规范化selection再发布。取消恢复焦点使用Ant Modal及现有面板owner机制；主题、焦点和真实Windows IME尚未运行。

配置[契约草稿](../../packages/office-studio/tests/sheet-table-config.contract.test.js)新增28个声明，涵盖8分支、组合/拒绝、严格DTO、名字冲突、绝对交集/XFD/native IDs、新标题富文本、容量/重叠、metadata与物理区分、公开列JSON、filter/sort/header边界、6主题/native同名保护/direct优先、rename+shrink、一次历史、保存重开、固定Facade、混合计算/CSE、单列权限、跨sheet保护、陈旧与hook undefined篡改、STOP、delete恢复及提交后值事件。主线另有[共享边界草稿](../../packages/office-studio/tests/table-config-shared-boundary.contract.test.js)，不重复把它统计为本批新增声明。

[浏览器草稿](../../tests/browser/sheet-data-toolbar.spec.ts)本批追加6个声明：5入口顺序/rename和保存重开；resize真实标题与不移动正文；theme实际Canvas view样式；header/filter/calculated混合一次提交；delete取消/确认/undo；组合输入阻断及陈旧owner拒绝。所有草稿未运行，不构成实际交互、Office或性能证明。

本批只读静态检查13段脚本、3份Vue模板、489处本地引用、本专项及续接专项36条本地链接和19条固定来源路径，错误0；新增组件无原生可替换控件，涉及脚本/模板无行尾空白。28条契约与6条新增浏览器声明仅静态计数，mjs通过node --check，diff空白检查通过。没有执行测试、类型检查、前端构建、Rust/WASM、dev、浏览器、Office往返或基准；全部行为继续保持未验收。

<a id="sheet-18-table-config-settings-2026-11-29--继续完成的完整范围"></a>

### 继续完成的完整范围

固定配置字段和5个菜单动作的本批落盘不能替代完整SHEET-18。表格自动扩展及输入/粘贴/Tab触发、设计完整入口、复杂Office来源全部映射、数组边界、协作权限历史服务、Worker大样本路径、Canvas WebGPU/2D、主题/焦点/IME和Office真实重开仍须后续完整实现及统一验收。既有筛选/排序、行列、配置和Pro能力适用同一标准，不因本批收尾缩减目标。

[sheet-18-table-config-settings-2026-11-29--types]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/types/type.ts
[sheet-18-table-config-settings-2026-11-29--command]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/commands/set-sheet-table.command.ts
[sheet-18-table-config-settings-2026-11-29--manager]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table-manager.ts
[sheet-18-table-config-settings-2026-11-29--controls]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/controllers/sheet-table-controls-render.controller.ts
[sheet-18-table-config-settings-2026-11-29--rename]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/SheetTableRenameDialog.tsx
[sheet-18-table-config-settings-2026-11-29--settings]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/SheetTableSettingsDialog.tsx
[sheet-18-table-config-settings-2026-11-29--theme]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/SheetTableThemePanel.tsx
[sheet-18-table-config-settings-2026-11-29--theme-factory]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/controllers/table-theme.factory.ts
[sheet-18-table-config-settings-2026-11-29--delete]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/commands/delete-sheet-table.command.ts
