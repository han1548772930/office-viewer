# Sheets 表格设计、汇总行与隐藏作者内容

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-18 / 29：隐藏汇总行的共享来源、引用与 Office 保存](#sheet-18-29-hidden-totals-source-2026-11-29)
- [SHEET-18：隐藏汇总行的完整作者内容](#sheet-18-hidden-totals-author-content-2026-11-29)
- [SHEET-18：表格设计选项、实体汇总行与单格 CSE](#sheet-18-table-design-totals-2026-11-29)

<a id="sheet-18-29-hidden-totals-source-2026-11-29"></a>

<a id="sheet-18-29-hidden-totals-source-2026-11-29--sheet-18--29隐藏汇总行的共享来源引用与-office-保存"></a>

## SHEET-18 / 29：隐藏汇总行的共享来源、引用与 Office 保存

日期：2026-11-29。固定 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**本批共享接线已落盘，未验收；测试、类型、编译、WASM、dev、浏览器、Office和性能均未运行。** UI/设计与内容恢复见[Sheets作者内容专项](SHEET-18-table-totals.md#sheet-18-hidden-totals-author-content-2026-11-29)，上一冻结批见[设计/实体汇总行](SHEET-18-table-totals.md#sheet-18-table-design-totals-2026-11-29)。复制、图表、名称/主题依赖与本批最终边界见[复制专项](SHEET-08-18-29-hidden-totals-copy-2026-11-29.md)。

<a id="sheet-18-29-hidden-totals-source-2026-11-29--数据权威与生命周期"></a>

### 数据权威与生命周期

[领域DTO](../../packages/office-studio/src/domain/model.ts)新增 `totalsRowSource: {version:1,columns:{stableColumnId:{cell,columnFormula?,formulaIsArray?,styles?}}}`。这里是当前隐藏的作者内容，不是用来覆盖真实正文的旧快照；显示时恢复到真正新增的物理footer，成功后消耗来源，同一内容只有一份当前作者记录。真正公式仍由column.totalsRowFormula/函数/array意图决定，source中的formula和columnFormula只用于来源证明。

[共享边界](../../packages/office-studio/src/features/sheet-tables/sheet-table-totals-source.ts)提供严格有限JSON归一、当前公式/稳定列/虚拟坐标证明、受控重写后的来源协调，以及Named样式的必要定义与冲突alias。每source沿已有列JSON的32深度/100000节点/1MiB预算，整个隐藏footer16MiB；真正multi-cell/unresolved数组仍不能伪装成单格，保原拒绝。

原生解析和公开/内部输入在发布前归一，公开输入在JSON克隆前拒绝会变值的非法scalar。source.cell不进入worksheet.cells、数据验证扫描或渲染，也不因物理footer删除而被丢弃。Office最后一行的owned中间态可暂推迟目标source归一；finalizer后及外部边界仍严格校验，不放宽真实单元格坐标。

<a id="sheet-18-29-hidden-totals-source-2026-11-29--引用样式和资源"></a>

### 引用、样式和资源

受控结构/引用操作需要同时更新隐藏cell中的有效native/date/import marker、sparkline和链接，再按最终表范围重定位虚拟footer，证明仍基于原列公式。作者显式编辑走正常applyCellValue，释放过时公式来源，不把新formula直接贴到旧import证明上。

主线已接表格rename/delete/shrink、列带移位与完整轴结构、worksheet rename/delete/copy及剪贴板资源中的隐藏owner；复制重新映射稳定列ID。只有可信结构事务可调用reconcile；虚拟位置在表范围外时仍按实际table owner判断隐式引用。各变体的真实行为与草稿仍需继续核对，不能以循环增加owner就宣称全部互操作验收。

entry.styles仅保存authoredStyleReference/themeStyle两个字符串实际引用的定义。[导出上下文](../../packages/office-studio/src/features/sheet-tables/sheet-table-export-context.ts)在副本中取当前全书样式定义，内部live编辑优先；[parser归一](../../packages/office-studio/src/parser/workbookNormalizer.ts)在独立样式空间中恢复缺项，冲突分配alias，不把恰好同名的外部样式当成同一个来源。不抹引用或改成默认色。

<a id="sheet-18-29-hidden-totals-source-2026-11-29--二进制保存"></a>

### 二进制保存

[common来源合同](../../crates/office-io-common/src/table_totals_source.rs)和[table view](../../crates/office-io-common/src/table_view.rs)按native column ID保存每个hidden cell及有限JSON/样式依赖；[writer](../../crates/office-writer/src/xlsx_table_view.rs)检查当前版本/稳定列并写入已有项目扩展，[parser](../../crates/office-parser/src/table_view_sidecar.rs)在当前表身份/几何/列证明有效时恢复新的领域稳定ID。不是把来源塞入用户table.meta，也没有新Worker/WASM envelope。

hidden内容没有真实可见native cells可作为备用：扩展/当前归属失效时解析必须明确失败并保原文件，不能沿旧table view降级分支静默丢作者内容。任意非本项目Office程序是否保留项目扩展，仍需真实样本验证。

<a id="sheet-18-29-hidden-totals-source-2026-11-29--当前检查与继续项"></a>

### 当前检查与继续项

Sheets的source作者草稿、浏览器声明和root共享/原生草稿分别计数；root来源专项累计36声明，所有草稿未运行。复制变体、原生ZIP/归一契约和新增来源边界已落盘，最终计数及只读检查写入[续接记录](WORKBENCH-CONTINUATION-2026-11-28.md)。

完整数组/未知native扩展、浮动对象专门的隐藏缓存、全部复制/跨日期系统/Office实际样本、协作、Named样式全部消费者与Worker/性能仍保持真实缺口或未验收；不把当前适配、预算准入或来源保存替代最终全功能目标。

---

<a id="sheet-18-hidden-totals-author-content-2026-11-29"></a>

<a id="sheet-18-hidden-totals-author-content-2026-11-29--sheet-18隐藏汇总行的完整作者内容"></a>

## SHEET-18：隐藏汇总行的完整作者内容

日期：2026-11-29。固定参考 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**未验收**。续接[设计选项与真实汇总行](SHEET-18-table-totals.md#sheet-18-table-design-totals-2026-11-29)，共享协议、Office sidecar和所有公式owner见[主线隐藏来源专项](SHEET-18-table-totals.md#sheet-18-29-hidden-totals-source-2026-11-29)。本批替代上一批对typed/rich/direct/单格native attributes/导入日历来源显隐的临时拒绝，不改变真正多格数组仍缺映射的事实。

<a id="sheet-18-hidden-totals-author-content-2026-11-29--来源与模型边界"></a>

### 来源与模型边界

固定 [Table模型][sheet-18-hidden-totals-author-content-2026-11-29--table] / [公开类型][sheet-18-hidden-totals-author-content-2026-11-29--types]能保存footer标志和列formula/label，未提供本地完整SpreadsheetCell作者来源；固定 [设置弹窗][sheet-18-hidden-totals-author-content-2026-11-29--settings]也没有完整Office totals显隐组。不能仅因这些字段存在就声称关开能够保留富文本或原生来源。Microsoft [Total the data in an Excel table](https://support.microsoft.com/en-us/excel/get-started/total-the-data-in-an-excel-table)明确关开总计行会记住公式，本项目在此基础上保留已支持的完整cell作者内容；富文本/媒体等复杂组合的Office最终效果仍待实际样本验收。

本批新增常驻Ribbon、扩展Ribbon、溢出、Canvas上下文根和可替换UI控件均为0，继续使用原设计Form、totals Checkbox和命令。没有将hidden来源变成第二个编辑器或并行公式引擎。

领域 `table.totalsRowSource` 为当前隐藏footer的作者内容：version1；columns按stable column ID映射到完整cell、columnFormula/array proof及必要的styles依赖。该cell不加入worksheet.cells、Canvas、普通数据/DV扫描或物理删除；其row为表尾后一行的virtual owner。真正公式权威继续是列totalsRowFormula/array，cell.formula和columnFormula只证明保留的native/import来源仍属于该表达式。

主线[严格来源helper](../../packages/office-studio/src/features/sheet-tables/sheet-table-totals-source.ts)约束有限无环JSON、当前列身份、虚拟坐标/ID、公式/array proof、每格1MiB和全footer16MiB。两个实际字符串样式引用（authoredStyleReference/themeStyle）携带各自style patch的小型依赖map；不是拷贝整个styles目录或递归建立新的style authority。内部已有live定义优先，独立Office样式空间发生名称冲突时分配alias；导出候选从当前live目录刷新保留依赖，避免隐藏期间作者修改目录后写回旧副本。

<a id="sheet-18-hidden-totals-author-content-2026-11-29--捕获移位与恢复"></a>

### 捕获、移位与恢复

[唯一totals服务](../../packages/office-studio/src/features/sheet-tables/sheet-table-totals.ts)新增capture/restore/hidden edit，原创建和设计仍共用同一公式写入器。隐藏前以当前footer cell为作者真值采样，typed value保持原类型，richText、链接、cell内媒体、sparkline、直接样式/引用/clear、metadata和有效native/import来源完整复制；不会把数字/布尔写进string label。纯文本可继续更新列label，formula更新唯一列authority。原有效CSE保存array intent及原attributes。

若作者手工把一个builtin SUBTOTAL写成单格CSE，单独的builtin function没有实际totalsRowFormula节点可承载native array属性；捕获时将该列规范为custom，保存完全相同的实际SUBTOTAL表达式及array=true。UI因此显示自定义公式，计算文本和CSE不变，此为明确保存差异；普通非array builtin继续保留sum/average等分类。

capture在独立候选中unmark并挂virtual来源，再调用原表格列带删除。源cell不参与真实cell删除，但参与受控formula/link/sparkline改写；之后reconcile按stable ID修正virtual点和proof。新增或删除列后，来源随原stable ID保留/移除，新列不猜一个旧footer；sheet复制及clipboard资源复制按新的table/column身份重映射。具体共享owner处理由主线实现，不以virtual点在table.range外就误判为无implicit owner。

显示时复用原行planner插入新footer，shared先更新受控源引用，再恢复匹配来源到实际新行、标记showTotals=true，并成功消费totalsRowSource。恢复后的非dirty字段不再调用label/公式重新写入，防止typed/rich/source被普通文本覆盖；本次明确改动的字段才走同一个totalsCell/applyCellValue。所有最终恢复仍在owned-finalizer内、完整DV/权限前完成，并与真实几何/资源一次commit/undo。

Office最后一行需要有界中间态：capture先在“最终隐藏几何”的副本中严格验证身份/JSON预算，再给独立owned中间来源暂用virtual点；shared只对已声明row target+finalizer暂缓该table的最终normalize。show恢复先核对virtual点，再投影到实际footer和合法几何副本验证，最后source被消费。callback后共享严格归一全部最终来源；公开DTO和持久边界没有接收越界cell，virtual点也不进入worksheet内容。

隐藏期间显式setTotalsRowColumn修改通过同一个applyCellValue作者输入路径替换source，释放旧formula对应的import/native标记，不借reconcile给新表达式冒贴旧provenance。受控rename/轴/单元格移位/转换/copy则通过统一来源owner和有效marker重写保留来历；不把普通作者编辑当作受控变换。显式array=false仍清真实marker；样式目录的live变化继续影响保留引用。

真正多格/未解析数组以及不能作为单格CSE证明的raw ref仍原子拒绝保留原表，不能用保存一格JSON冒称完整数组范围已实现。普通floating sheet.images/shapes等独立对象仍遵循已有结构对象算法；本批只新增内联cell资源的hidden保存，不声称添加了浮动对象专门隐藏缓存。

<a id="sheet-18-hidden-totals-author-content-2026-11-29--权限保存与草稿"></a>

### 权限、保存与草稿

原[设计命令](../../packages/office-studio/src/features/sheet-tables/sheet-table-design.ts)、[单事务注册](../../packages/office-studio/src/api/sheet-table-design-commands.ts)和[Facade](../../packages/office-studio/src/api/facade.ts)继续负责owner、参数、history/user/selection、最终STOP和全部实际变化权限。hide/show各一次历史，没有额外来源注册事务。部分merge仍沿Ant确认取消保草稿/确认重试，新增来源不绕过该guard。来源预算或任一后续错误只丢独立候选，不提交部分删除。

主线已将来源接入内部/public归一、当前表/列identity映射、真实Office TableView sidecar、当前来源证明和依赖style hydration；主线草稿计数单列于[共享专项](SHEET-18-table-totals.md#sheet-18-29-hidden-totals-source-2026-11-29)，本批没有运行Office文件。来源snapshot中的rich metadata/media/typed value经本项目原生文件链保存，不用Univer Server或商业SDK。

[17条新契约草稿](../../packages/office-studio/tests/sheet-table-totals-source.contract.test.js)覆盖数字/布尔/null/等号文本类型，富文本/链接/直接样式引用/clear/作者meta，单格CSE attrs+日历来源，builtin CSE显式custom保存，hidden table/sheet rename、link/sparkline与implicit owner，hidden明确新formula释放旧来源，列删除/新增稳定身份，内部重开与一次history，worksheet复制身份，Office末行中间态、预算保原、live Named定义及缺目录水合、内联cell image完整恢复，以及外部hidden来源不能绕过show侧multi-cell guard。

原[23条设计草稿](../../packages/office-studio/tests/sheet-table-design.contract.test.js)保留声明数，其中2条来源限制断言随新生产能力更新：typed/rich/direct等改为关开恢复，继续保留multi/ref数组原子拒绝，不把旧冻结点描述当成永久缺口。[浏览器](../../tests/browser/sheet-data-toolbar.spec.ts)本批追加2条，使用原settings界面验证手工number来源和rich/direct/link/metadata的hide/show。未新增原生或自绘交互控件。

本批只读静态6段脚本、375处相对引用、11条本地文档链接和3个固定来源，语法/路径错误0、行尾空白0；17条新契约、原设计23条声明及2条本批浏览器声明计数，node --check与相关diff空白检查通过。全部测试草稿未运行，类型/构建/Rust/WASM/dev/浏览器/Office/基准后置。没有声称主线程clone、16MiB准入估算或来源遍历已经优化或达到性能目标；大表/all-owner、媒体和Office来源的实际时延/峰值/拷贝仍需统一测量。

[sheet-18-hidden-totals-author-content-2026-11-29--table]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table.ts
[sheet-18-hidden-totals-author-content-2026-11-29--types]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/types/type.ts
[sheet-18-hidden-totals-author-content-2026-11-29--settings]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/SheetTableSettingsDialog.tsx

---

<a id="sheet-18-table-design-totals-2026-11-29"></a>

<a id="sheet-18-table-design-totals-2026-11-29--sheet-18表格设计选项实体汇总行与单格-cse"></a>

## SHEET-18：表格设计选项、实体汇总行与单格 CSE

日期：2026-11-29。固定参考 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**未验收**。续接[固定完整配置](SHEET-18-table-themes.md#sheet-18-table-config-settings-2026-11-29)、[公开API/创建选项](SHEET-18-table-api.md#sheet-18-public-table-api-options-2026-11-29)、[全书主题目录与原生variant](SHEET-18-table-themes.md#sheet-18-29-table-theme-catalog-2026-11-29)及[meta来源](SHEET-18-table-api.md#sheet-18-29-table-meta-2026-11-29)。本批不等于全部表格或Pro工作台完成。

<a id="sheet-18-table-design-totals-2026-11-29--固定入口与-office-可观察行为"></a>

### 固定入口与 Office 可观察行为

固定 [SheetTableSettingsDialog][sheet-18-table-design-totals-2026-11-29--settings] 包含全局/逐列筛选按钮、计算列设置，没有完整totals/首末列/行列条纹设计组；[ITableSetConfig][sheet-18-table-design-totals-2026-11-29--types] 的options仅showHeader。固定 [Table模型][sheet-18-table-design-totals-2026-11-29--table] 可保存footer标志，[主题工厂][sheet-18-table-design-totals-2026-11-29--factory]有物理四边框和条纹，但不能将未接入的Office设计动作冒称固定菜单。已有固定五项操作仍保持rename→range→theme→settings→delete，新增设计子控件放原settings内，不修改固定set-table-config的8类字段。

Microsoft [Format an Excel table](https://support.microsoft.com/en-us/excel/format-an-excel-table)公开7个Table Style Options：Header Row、Total Row、First/Last Column、Banded Rows/Columns、Filter Button；本地已有header/filter，本批补另外5项。[Total the data in an Excel table](https://support.microsoft.com/en-us/excel/get-started/total-the-data-in-an-excel-table)明确在表尾插入总计行，逐列选择SUBTOTAL或自定义函数，关开后记住公式；第一次未配置的汇总格为空。本地没有自动填一个未经作者选择的Total文本。

分类计数：新增常驻Ribbon、扩展Ribbon、溢出、Canvas上下文根为0。原settings中增加5个设计Checkbox；totals开启时显示字段Select1、聚合Select1，其中选项10（8个内置、none、custom）；none时文本标签Input1，custom时公式TextArea1及单格CSE Checkbox1。字段候选和聚合选项为动态/选择项，不当作根入口或10个算法。固定header/filter与既有计算列控件继续共用原Form，一次应用提交。

<a id="sheet-18-table-design-totals-2026-11-29--几何计算与原生来源"></a>

### 几何、计算与原生来源

[独立设计模型](../../packages/office-studio/src/features/sheet-tables/sheet-table-design.ts)定义 `sheet.command.set-table-design`，只接5设计标志、按stable column ID的totals配置、可合并的原header/filter/calculated settings，以及既有目标/owner/merge确认参数。严格检查boolean、稠密数组、重复字段、custom公式/label/array互斥；未知字段不进入内容。固定公开配置不偷偷扩成一套不同DTO。

显示汇总行调用既有[表格行planner](../../packages/office-studio/src/features/sheet-tables/sheet-table-rows.ts)：在表列带末尾真实插入一行，尾部cells、公式、验证、条件格式、名称、其它表/对象与完整资源使用同一共享移位算法，最后把新行标为footer、清除临时计算列填充并写入最终汇总。隐藏时先在独立候选采样当前footer的真实formula/label和单格CSE，暂unmark后真实删除该列带末行；不会把最后一个数据行改标成totals。普通sheet列带外内容不移动。无header且只有totals的表先插入一条有效数据行再删原footer，仍至少保留一个物理行；两次结构edit属于一次历史提交。

共享planner本批增加内部 `finalizeCandidate` 回调（不入任何DTO），在原shared结构/引用改写后、capacity/样式/DV/权限前把已拥有候选完成为最终表格状态。设计把所有footer、header、filter、计算列组合内容都在此阶段定稿，避免新行中间态自动填充的公式先触STOP、最终合法totals却被提前拒绝。采用克隆服务计划时保留planner持有的sheet对象identity；最终候选仍需完整验证，不靠回调绕过权限或DV。纯样式/聚合没有行移动时使用同一finish逻辑。

[唯一汇总写入器](../../packages/office-studio/src/features/sheet-tables/sheet-table-totals.ts)从创建选项的旧inline代码提取，创建与设计共用。8个内置分别为SUBTOTAL 101/102/103/104/105/107/109/110，结构化列名按原语法转义；none支持文本标签，自定义支持其它完整公式。只修改dirty字段，保留未选中footer原cell和来源；隐藏后恢复字段配置，手工修改的当前scalar formula优先于过时column配置。

主线增加 `totalsRowFormulaIsArray` optional布尔，贯穿domain、公开列DTO/创建/config、parser和Rust `<totalsRowFormula array="1">`；实际footer worksheet `<f t="array">` 同时写出/读回。设计隐藏前从有效单格nativeFormula采样该标志，显示后创建真实marker；custom公式编辑可显式开启/关闭单格CSE。同formula不清cache；显式false不因旧marker而复活array，undo可以恢复。当前cell native attributes在原格不删除的同formula/修改路径保留；要移除footer时，未映射额外attributes、multi-cell reference、unresolved来源仍原子拒绝保原，不假冒完整多格数组支持。

其它目前不能由column formula/label无损表示的footer（非formula数字/布尔、richText、独立直接格式/样式引用、hyperlink/image/sparkline、未知作者metadata等），显隐前也明确拒绝保留原表；不使用String把数字降成文本，不删除这些作者资源后声称完整恢复。完整独立footer来源模型仍属于后续目标。普通纯text/null标签、8聚合、scalar custom以及无额外attrs的单格CSE按真实显隐链路工作。

<a id="sheet-18-table-design-totals-2026-11-29--样式与-office-保存"></a>

### 样式与 Office 保存

[Canvas样式resolver](../../packages/office-studio/src/features/sheet-tables/sheet-table-style.ts)保留主题作者定义：showFirst/Last缺省沿原section；显式false只保边框，显式true使用原主题并补默认bold，主题明确bold=false继续优先。行列条纹按表格物理行列，列stripe section只有undefined时回退对应row stripe，显式null阻止回退。直接cell格式仍有最终优先级；不把主题写死到全部cells。

主线Rust使用同一effective定义生成每table的native variant，处理corner、物理末行和首末列flag；catalog master保持原author definition。当前variant proof与catalog master proof共同决定是否恢复共享catalog语义，外部修改或无法投影的native来源保留raw source。完整细节及30条目录/variant草稿见[主线主题专项](SHEET-18-table-themes.md#sheet-18-29-table-theme-catalog-2026-11-29)。本批设计在未完整投影native/未知named样式前拒绝新样式或footer几何修改，原header/filter固定配置仍可保原来源执行；这是暂缺适配而非永久范围缩减。

[命令注册](../../packages/office-studio/src/api/sheet-table-design-commands.ts)、Studio/index和[Facade](../../packages/office-studio/src/api/facade.ts)接同一候选及guard。FSheetTable提供setDesign、setTotalsRowVisible/setTotalsRowColumn、首末列强调与行列条纹方法。原model、revision/history/user、raw参数/选区和WeakMap guard在BeforeCommand、准备与commit重复检查，最终实际值进入STOP和所有范围/资源权限，一次内容提交和一次undo/redo/internal save/reopen。只在真实插删时发布SheetStructureChanged，样式/聚合变更发布实际SheetValueChanged范围；observer新选区不被旧UI覆盖。若隐藏了当前单选totals，主选格clamp到保留表内，before/after选区与历史一起保存。

<a id="sheet-18-table-design-totals-2026-11-29--ant-交互与草稿"></a>

### Ant 交互与草稿

[设计字段](../../packages/office-studio/src/components/spreadsheet/SheetTableDesignFields.vue)由[原配置Modal](../../packages/office-studio/src/components/spreadsheet/SheetTableConfigFields.vue)装配，继续使用同一个Form；Checkbox/Select/Input/Input.TextArea全部antdv-next。首末列缺省用indeterminate展示继承状态，不预先改写未设置flag。原五项actions次序不变；后续table convert是另一个Office扩展。

遇到跨列带merge，[确认owner](../../packages/office-studio/src/components/spreadsheet/use-sheet-table-design-confirmation.ts)保留同一设计input、owner与草稿签名，Ant既有确认Modal要求真实拆分；取消只关确认保留设置草稿，确认同一命令重试dismantlePartialMerges=true。确认期间设置控件禁用，结束组合输入前不提交；hostOpen/内容/选区/用户/历史或草稿变化使旧请求拒绝。Modal关闭沿antdv-next默认焦点恢复，实际IME/焦点/主题交互尚未跑浏览器。

[23条设计契约草稿](../../packages/office-studio/tests/sheet-table-design.contract.test.js)覆盖严格组合DTO、首次空totals、真实列带插删/tail/外列、关开记住聚合、headerless最小物理行、最终header/filter/calculated边界、8种SUBTOTAL/custom/标签、column缺省/null与首末列主题语义、单格CSE cache/隐藏恢复/显式false/undo、数组扩展与typed/rich/direct作者源拒绝保原、中间计算列改最终totals后才验证、native样式保护、partial merge确认、dirty列/转义、选区clamp、Facade一次history/保存重开、尾部权限/STOP、BeforeCommand冻结及真实structure事件。

[浏览器草稿](../../tests/browser/sheet-data-toolbar.spec.ts)新增3条：totals+聚合+样式开关真实尾部移动与一次undo，merge取消保草稿/确认一次提交，实际单格CSE及hide/show恢复。另主线[共享行契约](../../packages/office-studio/tests/table-row-shared-structure.contract.test.js)的2条owned-finalizer草稿及[3条Rust真实ZIP声明](../../crates/office-parser/src/sheet_calculated_array_roundtrip_tests.rs)分别核对最终DV/引用顺序/throw保原和双原生CSE来源，不能与本地23条混为已运行证据。

静态检查14段脚本、3份Vue模板、815处相对引用，语法/路径错误0、行尾空白0；23设计契约/3浏览器声明计数，node --check及相关diff空白检查通过。测试、类型、前端构建、Rust/WASM、dev、浏览器、Office与基准均未运行，全部能力仍未验收。

本批仍按固定同步设计契约准备并克隆/移动完整候选，没有新增Worker/WASM计算或跨边界transfer；未声称宏任务、内存或大表性能达标。大表移位/完整公式与filter刷新、复杂footer持久来源、multi-cell数组、全部native格式和XLSX样本/协作权限/主题IME真实验收仍须继续。该批不能替代完整SHEET-18清单和全部Pro目标。

[sheet-18-table-design-totals-2026-11-29--settings]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/SheetTableSettingsDialog.tsx
[sheet-18-table-design-totals-2026-11-29--types]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/types/type.ts
[sheet-18-table-design-totals-2026-11-29--table]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table.ts
[sheet-18-table-design-totals-2026-11-29--factory]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/controllers/table-theme.factory.ts
