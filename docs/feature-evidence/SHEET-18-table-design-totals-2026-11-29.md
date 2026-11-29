# SHEET-18：表格设计选项、实体汇总行与单格 CSE

日期：2026-11-29。固定参考 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**未验收**。续接[固定完整配置](SHEET-18-table-config-settings-2026-11-29.md)、[公开API/创建选项](SHEET-18-public-table-api-options-2026-11-29.md)、[全书主题目录与原生variant](SHEET-18-29-table-theme-catalog-2026-11-29.md)及[meta来源](SHEET-18-29-table-meta-2026-11-29.md)。本批不等于全部表格或Pro工作台完成。

## 固定入口与 Office 可观察行为

固定 [SheetTableSettingsDialog][settings] 包含全局/逐列筛选按钮、计算列设置，没有完整totals/首末列/行列条纹设计组；[ITableSetConfig][types] 的options仅showHeader。固定 [Table模型][table] 可保存footer标志，[主题工厂][factory]有物理四边框和条纹，但不能将未接入的Office设计动作冒称固定菜单。已有固定五项操作仍保持rename→range→theme→settings→delete，新增设计子控件放原settings内，不修改固定set-table-config的8类字段。

Microsoft [Format an Excel table](https://support.microsoft.com/en-us/excel/format-an-excel-table)公开7个Table Style Options：Header Row、Total Row、First/Last Column、Banded Rows/Columns、Filter Button；本地已有header/filter，本批补另外5项。[Total the data in an Excel table](https://support.microsoft.com/en-us/excel/get-started/total-the-data-in-an-excel-table)明确在表尾插入总计行，逐列选择SUBTOTAL或自定义函数，关开后记住公式；第一次未配置的汇总格为空。本地没有自动填一个未经作者选择的Total文本。

分类计数：新增常驻Ribbon、扩展Ribbon、溢出、Canvas上下文根为0。原settings中增加5个设计Checkbox；totals开启时显示字段Select1、聚合Select1，其中选项10（8个内置、none、custom）；none时文本标签Input1，custom时公式TextArea1及单格CSE Checkbox1。字段候选和聚合选项为动态/选择项，不当作根入口或10个算法。固定header/filter与既有计算列控件继续共用原Form，一次应用提交。

## 几何、计算与原生来源

[独立设计模型](../../packages/office-studio/src/features/sheet-tables/sheet-table-design.ts)定义 `sheet.command.set-table-design`，只接5设计标志、按stable column ID的totals配置、可合并的原header/filter/calculated settings，以及既有目标/owner/merge确认参数。严格检查boolean、稠密数组、重复字段、custom公式/label/array互斥；未知字段不进入内容。固定公开配置不偷偷扩成一套不同DTO。

显示汇总行调用既有[表格行planner](../../packages/office-studio/src/features/sheet-tables/sheet-table-rows.ts)：在表列带末尾真实插入一行，尾部cells、公式、验证、条件格式、名称、其它表/对象与完整资源使用同一共享移位算法，最后把新行标为footer、清除临时计算列填充并写入最终汇总。隐藏时先在独立候选采样当前footer的真实formula/label和单格CSE，暂unmark后真实删除该列带末行；不会把最后一个数据行改标成totals。普通sheet列带外内容不移动。无header且只有totals的表先插入一条有效数据行再删原footer，仍至少保留一个物理行；两次结构edit属于一次历史提交。

共享planner本批增加内部 `finalizeCandidate` 回调（不入任何DTO），在原shared结构/引用改写后、capacity/样式/DV/权限前把已拥有候选完成为最终表格状态。设计把所有footer、header、filter、计算列组合内容都在此阶段定稿，避免新行中间态自动填充的公式先触STOP、最终合法totals却被提前拒绝。采用克隆服务计划时保留planner持有的sheet对象identity；最终候选仍需完整验证，不靠回调绕过权限或DV。纯样式/聚合没有行移动时使用同一finish逻辑。

[唯一汇总写入器](../../packages/office-studio/src/features/sheet-tables/sheet-table-totals.ts)从创建选项的旧inline代码提取，创建与设计共用。8个内置分别为SUBTOTAL 101/102/103/104/105/107/109/110，结构化列名按原语法转义；none支持文本标签，自定义支持其它完整公式。只修改dirty字段，保留未选中footer原cell和来源；隐藏后恢复字段配置，手工修改的当前scalar formula优先于过时column配置。

主线增加 `totalsRowFormulaIsArray` optional布尔，贯穿domain、公开列DTO/创建/config、parser和Rust `<totalsRowFormula array="1">`；实际footer worksheet `<f t="array">` 同时写出/读回。设计隐藏前从有效单格nativeFormula采样该标志，显示后创建真实marker；custom公式编辑可显式开启/关闭单格CSE。同formula不清cache；显式false不因旧marker而复活array，undo可以恢复。当前cell native attributes在原格不删除的同formula/修改路径保留；要移除footer时，未映射额外attributes、multi-cell reference、unresolved来源仍原子拒绝保原，不假冒完整多格数组支持。

其它目前不能由column formula/label无损表示的footer（非formula数字/布尔、richText、独立直接格式/样式引用、hyperlink/image/sparkline、未知作者metadata等），显隐前也明确拒绝保留原表；不使用String把数字降成文本，不删除这些作者资源后声称完整恢复。完整独立footer来源模型仍属于后续目标。普通纯text/null标签、8聚合、scalar custom以及无额外attrs的单格CSE按真实显隐链路工作。

## 样式与 Office 保存

[Canvas样式resolver](../../packages/office-studio/src/features/sheet-tables/sheet-table-style.ts)保留主题作者定义：showFirst/Last缺省沿原section；显式false只保边框，显式true使用原主题并补默认bold，主题明确bold=false继续优先。行列条纹按表格物理行列，列stripe section只有undefined时回退对应row stripe，显式null阻止回退。直接cell格式仍有最终优先级；不把主题写死到全部cells。

主线Rust使用同一effective定义生成每table的native variant，处理corner、物理末行和首末列flag；catalog master保持原author definition。当前variant proof与catalog master proof共同决定是否恢复共享catalog语义，外部修改或无法投影的native来源保留raw source。完整细节及30条目录/variant草稿见[主线主题专项](SHEET-18-29-table-theme-catalog-2026-11-29.md)。本批设计在未完整投影native/未知named样式前拒绝新样式或footer几何修改，原header/filter固定配置仍可保原来源执行；这是暂缺适配而非永久范围缩减。

[命令注册](../../packages/office-studio/src/api/sheet-table-design-commands.ts)、Studio/index和[Facade](../../packages/office-studio/src/api/facade.ts)接同一候选及guard。FSheetTable提供setDesign、setTotalsRowVisible/setTotalsRowColumn、首末列强调与行列条纹方法。原model、revision/history/user、raw参数/选区和WeakMap guard在BeforeCommand、准备与commit重复检查，最终实际值进入STOP和所有范围/资源权限，一次内容提交和一次undo/redo/internal save/reopen。只在真实插删时发布SheetStructureChanged，样式/聚合变更发布实际SheetValueChanged范围；observer新选区不被旧UI覆盖。若隐藏了当前单选totals，主选格clamp到保留表内，before/after选区与历史一起保存。

## Ant 交互与草稿

[设计字段](../../packages/office-studio/src/components/spreadsheet/SheetTableDesignFields.vue)由[原配置Modal](../../packages/office-studio/src/components/spreadsheet/SheetTableConfigFields.vue)装配，继续使用同一个Form；Checkbox/Select/Input/Input.TextArea全部antdv-next。首末列缺省用indeterminate展示继承状态，不预先改写未设置flag。原五项actions次序不变；后续table convert是另一个Office扩展。

遇到跨列带merge，[确认owner](../../packages/office-studio/src/components/spreadsheet/use-sheet-table-design-confirmation.ts)保留同一设计input、owner与草稿签名，Ant既有确认Modal要求真实拆分；取消只关确认保留设置草稿，确认同一命令重试dismantlePartialMerges=true。确认期间设置控件禁用，结束组合输入前不提交；hostOpen/内容/选区/用户/历史或草稿变化使旧请求拒绝。Modal关闭沿antdv-next默认焦点恢复，实际IME/焦点/主题交互尚未跑浏览器。

[23条设计契约草稿](../../packages/office-studio/tests/sheet-table-design.contract.test.mjs)覆盖严格组合DTO、首次空totals、真实列带插删/tail/外列、关开记住聚合、headerless最小物理行、最终header/filter/calculated边界、8种SUBTOTAL/custom/标签、column缺省/null与首末列主题语义、单格CSE cache/隐藏恢复/显式false/undo、数组扩展与typed/rich/direct作者源拒绝保原、中间计算列改最终totals后才验证、native样式保护、partial merge确认、dirty列/转义、选区clamp、Facade一次history/保存重开、尾部权限/STOP、BeforeCommand冻结及真实structure事件。

[浏览器草稿](../../tests/browser/sheet-data-toolbar.spec.ts)新增3条：totals+聚合+样式开关真实尾部移动与一次undo，merge取消保草稿/确认一次提交，实际单格CSE及hide/show恢复。另主线[共享行契约](../../packages/office-studio/tests/table-row-shared-structure.contract.test.mjs)的2条owned-finalizer草稿及[3条Rust真实ZIP声明](../../crates/office-parser/src/sheet_calculated_array_roundtrip_tests.rs)分别核对最终DV/引用顺序/throw保原和双原生CSE来源，不能与本地23条混为已运行证据。

静态检查14段脚本、3份Vue模板、815处相对引用，语法/路径错误0、行尾空白0；23设计契约/3浏览器声明计数，node --check及相关diff空白检查通过。测试、类型、前端构建、Rust/WASM、dev、浏览器、Office与基准均未运行，全部能力仍未验收。

本批仍按固定同步设计契约准备并克隆/移动完整候选，没有新增Worker/WASM计算或跨边界transfer；未声称宏任务、内存或大表性能达标。大表移位/完整公式与filter刷新、复杂footer持久来源、multi-cell数组、全部native格式和XLSX样本/协作权限/主题IME真实验收仍须继续。该批不能替代完整SHEET-18清单和全部Pro目标。

[settings]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/SheetTableSettingsDialog.tsx
[types]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/types/type.ts
[table]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table.ts
[factory]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/controllers/table-theme.factory.ts
