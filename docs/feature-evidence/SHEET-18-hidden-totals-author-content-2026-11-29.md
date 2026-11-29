# SHEET-18：隐藏汇总行的完整作者内容

日期：2026-11-29。固定参考 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**未验收**。续接[设计选项与真实汇总行](SHEET-18-table-design-totals-2026-11-29.md)，共享协议、Office sidecar和所有公式owner见[主线隐藏来源专项](SHEET-18-29-hidden-totals-source-2026-11-29.md)。本批替代上一批对typed/rich/direct/单格native attributes/导入日历来源显隐的临时拒绝，不改变真正多格数组仍缺映射的事实。

## 来源与模型边界

固定 [Table模型][table] / [公开类型][types]能保存footer标志和列formula/label，未提供本地完整SpreadsheetCell作者来源；固定 [设置弹窗][settings]也没有完整Office totals显隐组。不能仅因这些字段存在就声称关开能够保留富文本或原生来源。Microsoft [Total the data in an Excel table](https://support.microsoft.com/en-us/excel/get-started/total-the-data-in-an-excel-table)明确关开总计行会记住公式，本项目在此基础上保留已支持的完整cell作者内容；富文本/媒体等复杂组合的Office最终效果仍待实际样本验收。

本批新增常驻Ribbon、扩展Ribbon、溢出、Canvas上下文根和可替换UI控件均为0，继续使用原设计Form、totals Checkbox和命令。没有将hidden来源变成第二个编辑器或并行公式引擎。

领域 `table.totalsRowSource` 为当前隐藏footer的作者内容：version1；columns按stable column ID映射到完整cell、columnFormula/array proof及必要的styles依赖。该cell不加入worksheet.cells、Canvas、普通数据/DV扫描或物理删除；其row为表尾后一行的virtual owner。真正公式权威继续是列totalsRowFormula/array，cell.formula和columnFormula只证明保留的native/import来源仍属于该表达式。

主线[严格来源helper](../../packages/office-studio/src/features/sheet-tables/sheet-table-totals-source.ts)约束有限无环JSON、当前列身份、虚拟坐标/ID、公式/array proof、每格1MiB和全footer16MiB。两个实际字符串样式引用（authoredStyleReference/themeStyle）携带各自style patch的小型依赖map；不是拷贝整个styles目录或递归建立新的style authority。内部已有live定义优先，独立Office样式空间发生名称冲突时分配alias；导出候选从当前live目录刷新保留依赖，避免隐藏期间作者修改目录后写回旧副本。

## 捕获、移位与恢复

[唯一totals服务](../../packages/office-studio/src/features/sheet-tables/sheet-table-totals.ts)新增capture/restore/hidden edit，原创建和设计仍共用同一公式写入器。隐藏前以当前footer cell为作者真值采样，typed value保持原类型，richText、链接、cell内媒体、sparkline、直接样式/引用/clear、metadata和有效native/import来源完整复制；不会把数字/布尔写进string label。纯文本可继续更新列label，formula更新唯一列authority。原有效CSE保存array intent及原attributes。

若作者手工把一个builtin SUBTOTAL写成单格CSE，单独的builtin function没有实际totalsRowFormula节点可承载native array属性；捕获时将该列规范为custom，保存完全相同的实际SUBTOTAL表达式及array=true。UI因此显示自定义公式，计算文本和CSE不变，此为明确保存差异；普通非array builtin继续保留sum/average等分类。

capture在独立候选中unmark并挂virtual来源，再调用原表格列带删除。源cell不参与真实cell删除，但参与受控formula/link/sparkline改写；之后reconcile按stable ID修正virtual点和proof。新增或删除列后，来源随原stable ID保留/移除，新列不猜一个旧footer；sheet复制及clipboard资源复制按新的table/column身份重映射。具体共享owner处理由主线实现，不以virtual点在table.range外就误判为无implicit owner。

显示时复用原行planner插入新footer，shared先更新受控源引用，再恢复匹配来源到实际新行、标记showTotals=true，并成功消费totalsRowSource。恢复后的非dirty字段不再调用label/公式重新写入，防止typed/rich/source被普通文本覆盖；本次明确改动的字段才走同一个totalsCell/applyCellValue。所有最终恢复仍在owned-finalizer内、完整DV/权限前完成，并与真实几何/资源一次commit/undo。

Office最后一行需要有界中间态：capture先在“最终隐藏几何”的副本中严格验证身份/JSON预算，再给独立owned中间来源暂用virtual点；shared只对已声明row target+finalizer暂缓该table的最终normalize。show恢复先核对virtual点，再投影到实际footer和合法几何副本验证，最后source被消费。callback后共享严格归一全部最终来源；公开DTO和持久边界没有接收越界cell，virtual点也不进入worksheet内容。

隐藏期间显式setTotalsRowColumn修改通过同一个applyCellValue作者输入路径替换source，释放旧formula对应的import/native标记，不借reconcile给新表达式冒贴旧provenance。受控rename/轴/单元格移位/转换/copy则通过统一来源owner和有效marker重写保留来历；不把普通作者编辑当作受控变换。显式array=false仍清真实marker；样式目录的live变化继续影响保留引用。

真正多格/未解析数组以及不能作为单格CSE证明的raw ref仍原子拒绝保留原表，不能用保存一格JSON冒称完整数组范围已实现。普通floating sheet.images/shapes等独立对象仍遵循已有结构对象算法；本批只新增内联cell资源的hidden保存，不声称添加了浮动对象专门隐藏缓存。

## 权限、保存与草稿

原[设计命令](../../packages/office-studio/src/features/sheet-tables/sheet-table-design.ts)、[单事务注册](../../packages/office-studio/src/api/sheet-table-design-commands.ts)和[Facade](../../packages/office-studio/src/api/facade.ts)继续负责owner、参数、history/user/selection、最终STOP和全部实际变化权限。hide/show各一次历史，没有额外来源注册事务。部分merge仍沿Ant确认取消保草稿/确认重试，新增来源不绕过该guard。来源预算或任一后续错误只丢独立候选，不提交部分删除。

主线已将来源接入内部/public归一、当前表/列identity映射、真实Office TableView sidecar、当前来源证明和依赖style hydration；主线草稿计数单列于[共享专项](SHEET-18-29-hidden-totals-source-2026-11-29.md)，本批没有运行Office文件。来源snapshot中的rich metadata/media/typed value经本项目原生文件链保存，不用Univer Server或商业SDK。

[17条新契约草稿](../../packages/office-studio/tests/sheet-table-totals-source.contract.test.mjs)覆盖数字/布尔/null/等号文本类型，富文本/链接/直接样式引用/clear/作者meta，单格CSE attrs+日历来源，builtin CSE显式custom保存，hidden table/sheet rename、link/sparkline与implicit owner，hidden明确新formula释放旧来源，列删除/新增稳定身份，内部重开与一次history，worksheet复制身份，Office末行中间态、预算保原、live Named定义及缺目录水合、内联cell image完整恢复，以及外部hidden来源不能绕过show侧multi-cell guard。

原[23条设计草稿](../../packages/office-studio/tests/sheet-table-design.contract.test.mjs)保留声明数，其中2条来源限制断言随新生产能力更新：typed/rich/direct等改为关开恢复，继续保留multi/ref数组原子拒绝，不把旧冻结点描述当成永久缺口。[浏览器](../../tests/browser/sheet-data-toolbar.spec.ts)本批追加2条，使用原settings界面验证手工number来源和rich/direct/link/metadata的hide/show。未新增原生或自绘交互控件。

本批只读静态6段脚本、375处相对引用、11条本地文档链接和3个固定来源，语法/路径错误0、行尾空白0；17条新契约、原设计23条声明及2条本批浏览器声明计数，node --check与相关diff空白检查通过。全部测试草稿未运行，类型/构建/Rust/WASM/dev/浏览器/Office/基准后置。没有声称主线程clone、16MiB准入估算或来源遍历已经优化或达到性能目标；大表/all-owner、媒体和Office来源的实际时延/峰值/拷贝仍需统一测量。

[table]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table.ts
[types]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/types/type.ts
[settings]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/SheetTableSettingsDialog.tsx
