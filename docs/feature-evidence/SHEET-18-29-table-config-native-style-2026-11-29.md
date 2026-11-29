# SHEET-18 / 29：表格配置共享边界与原生主题

日期：2026-11-29。状态：开发中、**未验收**。固定 Univer v1.6.0 commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。固定八字段、五项菜单、Facade、Ant 设置及权限/历史见[配置入口专项](SHEET-18-table-config-settings-2026-11-29.md)；本记录覆盖主线资源、样式与文件边界。测试、类型检查、前端/Rust/WASM 构建、dev、浏览器、Office 和性能全部后置。

## 固定契约和资源更新

[set-sheet-table.command.ts](../../../univer/packages/sheets-table/src/commands/commands/set-sheet-table.command.ts)、[table-manager.ts](../../../univer/packages/sheets-table/src/models/table-manager.ts) 与 [update-formula.controller.ts](../../../univer/packages/sheets-formula/src/controllers/update-formula.controller.ts) 分别确认配置编排、metadata 行列操作和表名/删表/删列的公式行为。metadata resize 改表范围，不移动单元格；固定 delete-table 保留值并使真正表引用失效，不能当成 convert-to-range。

[共享配置资源](../../packages/office-studio/src/features/sheet-workbench/sheet-table-config-resources.ts) 按原表 stable ID 处理当前候选，覆盖 cell、sparkline、CF/DV 表达式、所有作用域定义名称及各表计算/汇总公式。删除列按旧 stable ID 判断，隐式引用按实际旧 owner 范围绑定。[词法表名更新](../../packages/office-studio/src/features/formula/formula-table-rename.ts) 保留字符串、列名、函数和外部工作簿；bare 名称按实际 sheet 的局部/全局名称遮蔽判断。受控重写同步有效 array/calendar 来源；导入的 INDIRECT 原字符串保留，仅更新显式 table alias。table 切片器和断开连接的共享缓存按实际列身份协调；没有把恰好同范围的静态图表或透视源改成表绑定。

[列分配](../../packages/office-studio/src/features/sheet-workbench/sheet-table-column-structure.ts) 抽出几何无关 `allocateSheetTableColumns`，保留完整 native source 中已删除列的 ID 预留；表在 XFD 旁向左扩大不再借虚拟 append 坐标判断越界。输入属性归一由配置模块完成，新增真实标题由候选模块水合，旧正文不随 metadata 操作移位。

[命令签名](../../packages/office-studio/src/api/workbook-command-guards.ts) 区分缺省、own undefined、数组空洞、日期、负零与嵌套字段；[Studio](../../packages/office-studio/src/api/office-studio.ts) 在 BeforeCommand 前冻结配置/删除目标，复核参数、模型/历史/用户及版本。修复 hook 新增 `sortInfo:undefined` 可能绕过 JSON.stringify 签名并暗中清状态的问题。八字段和删除命令仍通过同一事务，不添加第二份内容历史。

## 实际样式继承和导出分层

[样式继承](../../packages/office-studio/src/features/sheet-workbench/sheet-style-inheritance.ts) 在 workbook/sheet/axis/range theme 之上、cell direct 之下应用实际 table theme。[Excel 视图适配](../../packages/office-studio/src/services/excelViewAdapter.ts) 给每个 detached sheet 深复制表样式上下文，稀疏空格使用同一 resolver，未创建逐格 DOM。常规格、空格、表头、条纹与边界复用同一规则；CF 仍在后续场景阶段生效。

六套固定主题共享[色值 JSON](../../packages/office-studio/src/features/sheet-tables/sheet-table-theme-colors.json)，TypeScript gallery/resolver 与 Rust 格式适配共用，不映射成近似 Office builtin。`styleDefinition` 是当前可编辑主题的属性定义；`nativeStyleSource` 是尚未完整投影的当前 custom style 和它真正引用的紧凑 DXF 来源。显式选新注册主题清除旧来源，保留当前未知主题时不按同名 builtin 覆写。

[导出上下文](../../packages/office-studio/src/features/sheet-tables/sheet-table-export-context.ts) 只在 detached snapshot 中解析使用的 catalog，按既有 resolver 移除 table 层缓存，保留 workbook/sheet/axis/range-theme 基底及真正 direct 样式。`includeTableStyles:false` 只关闭表样式，仍保留 table 过滤行对底层 range-theme 条纹的影响。无 totals 的稀疏末行按真实基底生成格式格，覆盖默认字体、行列和范围主题继承；同次最多新增 100,000 个此类格式格，超预算明确失败，不截断表内容。此预算不是性能阈值的实测结论，大任务路径仍待继续。

## 真实 XLSX 与当前来源优先

Office 依据为 Microsoft 的 [TableStyle](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.tablestyle?view=openxml-3.0.1)、[TableStyleValues](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.tablestylevalues?view=openxml-3.0.1)、[DifferentialFormat](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.differentialformat?view=openxml-3.0.1) 和 [DiagonalBorder](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.diagonalborder?view=openxml-3.0.1)。这些说明原生结构，不代替真实 Office 的布局/重新应用验收。

[xlsx_table_theme.rs](../../crates/office-writer/src/xlsx_table_theme.rs) 实际注册 styles part 的 custom `tableStyle/tableStyleElement` 与 DXF，原生 tableStyleInfo 引用当前注册名称。whole/header/total/行列条纹/边界和角格分别投影；字体、颜色、数字格式、对齐、换行与边框写真实属性。无 totals 的末行不误用仅 totals 生效的 native totalRow，生成其真实格式格。原生 API 未经前端适配时也使用 workbook defaultStyle 兜底，不能为新增空格另造 Aptos 默认字体。

审阅补正：双对角线同笔只写一个 diagonal 并设置两个方向，异笔明确拒绝无损合并；wrapStrategy 同步 wrapText，TS/Rust 每个区段合并前同步 wrap/strategy，允许上层 wrap:false 覆盖旧策略；显式 fill/font.color null 写出清除；CSS rgb 色值通过现有共享颜色解析写出，避免灰色边框落成黑色。新建与已有但缺 style 的末行格都先使用真实默认基底。复杂样式的全部视觉语义仍未验收。

[共享主题来源](../../crates/office-io-common/src/table_theme.rs) 的指纹覆盖实际 tableStyleInfo、当前 native style 及所引用 DXF；无关 DXF 不使来源失效。[原生侧栏读取](../../crates/office-parser/src/table_theme_sidecar.rs) 通过真实 workbook styles/theme 关系读取。匹配时恢复作者主题名/定义与原 flags；外部改变样式、DXF 或开关后使用当前 native 来源，旧快照不覆盖。当前 RGB custom style 可按真实 DXF 重绑定写出；依赖尚未保留的 theme 资源或同名冲突明确失败，不用缺失的 custom style 名静默回退 builtin。

原生 XF 的已映射格式组通过 `CellPayload.directStyleProperties` 进入 normalizer，默认字体通过 `WorkbookPayload.defaultFont` 提供真实继承基底；带已归属格式的 cell 标记为派生样式，初始化不能把默认黑色或旧缓存再采样为 direct。named cell style 暂保留完整来源，不猜其继承。无 totals 末行的项目补绘另记录原 direct 样式，只有当前 cell XF 与所引用 font/fill/border/numFmt 的指纹匹配才恢复 `authoredStyle`；外部改单格格式保留当前格式。来源不缓存正文或旧值。`NativeCellStyleDto` 与现有 optional parser 字段扩展没有改变 Worker/WASM envelope 或新增函数。

公开 `columnsJson.dataType/meta/style` 通过[有限 JSON 边界](../../packages/office-studio/src/features/sheet-tables/sheet-table-column-source.ts)和[table view sidecar](../../crates/office-io-common/src/table_view.rs)按 native 列身份保存，独立于单元格实际类型。拒绝非有限值、环、稀疏数组、孤立代理项和不合法类型；每列 1 MiB、32 深度、100,000 节点，与 Rust 一致。该数据转换不称零拷贝。

## 草稿、静态与剩余

本批主线新增 [共享边界](../../packages/office-studio/tests/table-config-shared-boundary.contract.test.mjs) 12 个 TS 声明、[真实 ZIP 主题/XF](../../crates/office-parser/src/sheet_table_theme_roundtrip_tests.rs) 8 个 Rust 声明、[共享来源](../../crates/office-io-common/src/table_theme.rs) 2 个与 [writer DXF](../../crates/office-writer/src/xlsx_table_theme.rs) 2 个 Rust 单元草稿。覆盖 rename/delete/shrink、作用域遮蔽、literal/external、alias/array、XFD/stable/native ID、六主题/空格/direct、导出分层/默认字体、列 JSON 与 own undefined、原生样式/当前外部修改/末行格式证明及逐层关闭换行。Sheets 子任务 28 条契约及 6 条浏览器声明另计。所有草稿未运行。

累计只读静态快照见[续接记录](WORKBENCH-CONTINUATION-2026-11-28.md)，不能作为 Rust 类型/借用、运行行为或 Office 验收。该适配新增 styles/theme 读取、原生 cell XF 扫描、末行属性证明及 detached 样式格，尚无内存/复制/耗时实测，不声称优化或达标。

仍需继续：输入/粘贴/Tab 自动扩表、完整设计/转换回范围、复杂 native named style/theme/自定义调色板、几何外移后的静态末行格式协调、全部样式清除/透明/对角线/原生重新应用组合、导出极大范围 Worker 路径、协作服务、真实 Office 独立重开和两后端/Ant 主题/焦点/IME。非等宽 Docs 节栏另见[Docs 专项](DOC-03-12-22-explicit-section-columns-2026-11-29.md)。本批未缩减最终范围，全部 65 组保持未验收。
