# SHEET-11/18/29：表格筛选、排序状态与成员快照

日期：2026-11-29。承接[日期树/双条件](SHEET-11-date-tree-compound-2026-11-29.md)、[复合条件Office边界](SHEET-11-29-compound-filter-office-2026-11-29.md)及[原生表格身份](SHEET-18-29-native-table-identity-sort-2026-11-28.md)。固定参考为 `E:\rust_test\univer` v1.6.0、`eaf4cfa04fabdbcfc922c692f3450459f8a29546`。本批仅实现、补草稿和只读静态检查，全部运行验收仍后置。

## 来源与共享合同

Sheets子任务按固定sheets-table的TableManager/ITableFilterButtonConfig核实：全局 `showAutoFilter` 与列级 `showFilterButton` 控制按钮显隐，隐藏按钮保留规则；表内列索引与工作表绝对列坐标不同；数据排序排除表头/汇总行且排序状态跟随表格。UI、实际命令映射及逐文件来源见[表格筛选/排序前端专项](SHEET-11-18-table-filter-sort-2026-11-29.md)，主线负责下面的共享模型/渲染和Office保存边界。

[model.ts](../../packages/office-studio/src/domain/model.ts) 增加可选 `SheetTableModel.showAutoFilter`（缺省true）与 `sortInfo {criteria:[{columnId,direction}],locale?}`。columnId指稳定本地列身份；排序位置不代替列身份。显式空 `criteria` 表示清除已投影排序；缺省sortInfo保留未投影原生来源。表格autoFilter仍按绝对工作表列保存。

## 共享生产修改

- [office-studio.ts](../../packages/office-studio/src/api/office-studio.ts) 注册/销毁新表格筛选命令，BeforeCommand前捕获原工作簿、用户、历史代数和表格命令参数签名，防止钩子将相同工作簿内的tableId/条件重新定向。[index.ts](../../packages/office-studio/src/index.ts) 导出真实注册、常量和FSheetTable。
- [excelViewAdapter.ts](../../packages/office-studio/src/services/excelViewAdapter.ts) 在表格副本上调用专属refresh，保留原worksheet条件和作者对象；派生 `tableFilterHeaders` 反映表头/全局/列级显隐。[scene.ts](../../packages/office-studio/src/rendering/spreadsheet/scene.ts) 对这些表头预留19px×zoom文字空间，原worksheet按钮仍用16px；Canvas内容、命中与Ant按钮职责分开。
- [workbookAutoFilter.ts](../../packages/office-studio/src/parser/workbookAutoFilter.ts) 为table提供hasHeader/allowEmpty参数，worksheet缺省约束保持。无表头首行可为数据，空表保留合法物理范围及条件；汇总行不作为筛选数据。
- [workbookNormalizer.ts](../../packages/office-studio/src/parser/workbookNormalizer.ts) 读取按钮/排序状态，拒绝外来或重复列ID、非法方向/locale；[workbookTableIdentity.ts](../../packages/office-studio/src/parser/workbookTableIdentity.ts) 恢复原生列身份时同时重绑定sortInfo。
- [工作表复制](../../packages/office-studio/src/features/sheet-workbench/sheet-worksheet-copy.ts)、[范围资源复制](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard-workbook-resources.ts)、[图表依赖导入](../../packages/office-studio/src/features/charts/chart-source-import.ts) 给表列生成新ID时同步改排序键；[行列结构变换](../../packages/office-studio/src/features/sheet-workbench/sheet-axis-structure-resources.ts) 删除被删排序列、复制时改用副本列ID；[剪贴板资源校验](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard-resource-validation.ts) 检查按钮、排序、typed成员与表头边界。

## Rust与Office合同

[filter_values.rs](../../crates/office-io-common/src/filter_values.rs) 成为parser/writer共用的值筛选DTO：保留 `selectedItems`、include/exclude模式、recordDate1904及recordSelection。成员同时保留原始null/string/number/boolean与显式blank/string/number/date/boolean/error身份；`all`不允许带values，错误结构或非标量不能伪装成已解析规则。该层只负责合同与保存，没有复制第二套应用过滤引擎。

[sheet_filter_import.rs](../../crates/office-parser/src/sheet_filter_import.rs)、[xlsx_filter.rs](../../crates/office-writer/src/xlsx_filter.rs) 共用完整DTO，不再忽略排除或typed字段。新增[xlsx_filter_values.rs](../../crates/office-writer/src/xlsx_filter_values.rs) 写出普通include值列表及最多两个exclude原生notEqual条件；更多排除项与无法用Office字符串成员表达的typed选择，保留项目快照并写当前可见成员，分别给出 `AUTOFILTER_EXCLUDE_MEMBERS_SNAPSHOT` / `AUTOFILTER_TYPED_MEMBERS_SNAPSHOT`。all/exclude-empty不添加限制，include-empty继续写真正无匹配条件。多列过滤缓存的可见成员快照不等于每列独立动态谓词，Office随后重新应用可能不同，诊断不把快照说成原生等价。

固定[table-filter.ts](../../../univer/packages/sheets-table/src/models/table-filter.ts) 的manual条件不是本地typed等值集合；其输入键经过[condition.ts::getStringCellValue](../../../univer/packages/sheets-table/src/models/filter-util/condition.ts)，数字按String、布尔按TRUE/FALSE、缺值按固定空白哨兵、空字符串仍为''、错误按底层文本、富正文优先。本批增加可选 `comparison:'tableText'`，只有公开manual别名使用该规则；普通本地typed选择保持独立。parser/engine/剪贴板/Rust均拒绝comparison与recordSelection混用，避免同一规则出现两个优先级不同的权威解释。Rust快照保留comparison，Office投影给出 `AUTOFILTER_TABLE_TEXT_SNAPSHOT`。

[model-utils.ts](../../packages/office-studio/src/api/model-utils.ts) 仅在公开cell对象明确含 `v:null` 时保留 `metadata.publicTableValueNull`，后续公共值写入先清理旧标志，fixed manual可区分字符串'null'与缺v空白；该标志只对当前null值生效。项目JSON/内存保留此来源身份，标准Office缺v与显式public v:null没有相同存储区分，当前不能据此宣称独立Office重开等价；实际隐藏行与成员快照仍保留并给出诊断。

[table_view.rs](../../crates/office-io-common/src/table_view.rs)、[xlsx_table_view.rs](../../crates/office-writer/src/xlsx_table_view.rs)、[table_view_sidecar.rs](../../crates/office-parser/src/table_view_sidecar.rs) 用实际原生列ID保存全局/列按钮与排序locale，指纹核对native table几何、列顺序、filter按钮和sortState。外部编辑使旧项目view失效后，读取当前Office状态并保留完整原生source。项目view不覆盖未知来源节点，不丢弃整个表格来处理不可投影的排序。

真实排序写 `sortState` / `sortCondition`，方向与key范围排除表头和汇总行；locale保留在扩展并给出Office排序依赖应用地区的诊断。显式空键删除旧native排序；未投影原生颜色/图标/跨列排序仍保留source，不伪造为普通值排序。

[xlsx_table.rs](../../crates/office-writer/src/xlsx_table.rs) 隐藏全局按钮时原生各列hiddenButton/showButton同步，项目view保存原列级开关，重新显示不会误把原来隐藏的列按钮打开。无表头不伪造原生标题行：完整规则与实际过滤行保留在版本2项目filterState，给出 `TABLE_HEADERLESS_FILTER_SNAPSHOT`；[table_sidecar.rs](../../crates/office-parser/src/table_sidecar.rs) 即使没有native autoFilter也可核对项目快照，并校验表头模式/几何。空表/仅汇总行保留条件，当前过滤行为空。

## 草稿、检查与剩余

新增4份TS共享边界声明见[table-filter-shared-boundary.contract.test.mjs](../../packages/office-studio/tests/table-filter-shared-boundary.contract.test.mjs)，以及原[身份恢复草稿](../../packages/office-studio/tests/workbook-table-identity.contract.test.mjs)追加排序身份断言。Rust新增filter_values两个、table_view两个、[二进制filter读写](../../crates/office-parser/src/sheet_filter_roundtrip_tests.rs)四个声明，覆盖member身份/日期系统、非法结构、全局与列按钮互不覆盖、headerless首行、真实排序方向和外部编辑使旧快照失效。全部未运行；子任务的模型/API/浏览器草稿另计，避免重复累计。

本批没有执行测试、类型、前端构建、Rust编译/WASM打包、dev、浏览器、Office或性能。只读rustfmt语法解析与TS/Vue/引用检查不是功能验收；上一批0Rust警告的构建结果不外推到本批新代码。

主线交接后的全局静态范围（含Docs与Sheets）：以`46ca340`为基线60文件，33脚本/3模板/3样式/1204本地引用/697本地链接均0错误，19份Rust纯语法解析0错误，限定diff检查通过。此范围与本记录的新功能文件数/声明数分别统计，后续运行结果仍需统一验证。

完整公开表格动态日期/聚合/逻辑条件已在同日[前端条件续批](SHEET-11-18-table-condition-2026-11-29.md)及[共享Office续批](SHEET-11-18-29-table-condition-office-2026-11-29.md)继续实现，全部草稿未运行。仍需继续：完整表列结构/资源、原生dateGroupItem/复杂literal wildcard、颜色/图标排序、headerless原生Office重新应用差异、大型Worker/内存/取消，以及独立Office文件和真实UI/权限/IME/历史闭环。按钮隐藏、排序标志或快照可读都不代表SHEET-11/18/29已完整验收。
