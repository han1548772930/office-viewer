# SHEET-08/18/29：隐藏汇总行的复制、源名称作用域与主题依赖

日期：2026-11-29。固定 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**生产接线已落盘，未验收；所有测试草稿运行0。** 续接[隐藏作者内容](SHEET-18-table-totals.md#sheet-18-hidden-totals-author-content-2026-11-29)和[共享来源与Office保存](SHEET-18-table-totals.md#sheet-18-29-hidden-totals-source-2026-11-29)。

## 固定契约与差异

固定 [table.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table.ts) 的 `getTableInfo/toJSON/fromJSON` 分别保留稳定列顺序、meta、showFooter和tableStyleId；[table-theme.factory.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/controllers/table-theme.factory.ts) 明确样式分区和六套内置主题；[sheet-table-formula.controller.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/controllers/sheet-table-formula.controller.ts) 在新增/范围/名称/删除事件更新结构化引用和依赖。完整入口数量沿既有清点，不由本批DTO和helper增加。

本地隐藏完整SpreadsheetCell及Office sidecar是项目内的保真扩展；固定字段存在不能证明上游具有相同隐藏内容实现。轴复制的固定引用顺序、组合行为和差异另见[轴复制专项](SHEET-03-axis-structure.md#sheet-03-18-axis-copy-table-formulas-2026-11-29)。

## 复制名称与候选资源

- [源作用域](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard-table-bindings.ts) 在真正源工作簿捕获所复制表的名称、源sheet名称及global/local定义名称遮蔽决定，只保留绑定决定，不复制无关定义表达式。源关闭后、目标存在同名定义时仍按源决定解释bare token。限定表token通过snapshot.source.sheetName重绑，不从目标book反查外国sheet ID。
- [统一复制词法](../../packages/office-studio/src/features/formula/formula-table-copy.ts) 供worksheet、clipboard和axis复用，保字符串/转义列名/外部及3D限定语义，以不相交占位符同时重命名，避免A→B、B→C连锁。bare遮蔽与显式结构化引用分别处理。旧外国快照缺失bare决定时明确要求重新复制，不能猜目标同名绑定；完整新快照携带该信息。
- [剪贴板资源](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard-workbook-resources.ts) 对新表稳定列ID、hidden source字典、列formula/totals和ghost公式同步映射。命名空间避让目标sheet/local/global定义名称。CSE/native/date/import marker仅在仍匹配旧formula时受控推进；typed/rich、inline媒体、Named样式与扩展数据保持。隐藏点不写进真实cells或DV扫描。
- [主题依赖](../../packages/office-studio/src/features/sheet-tables/sheet-table-copy-themes.ts) 仅捕获实际catalog consumer，独立inline/native样式不猜共享。外国同名主题即便内容相等也保独立身份；同源未变化的共享目录保持原绑定。每批所有复制表共用一次映射，目标已有定义不被覆盖。格式/列宽模式不导入表主题。
- `SheetClipboardWorkbookResources` 增加可选rangeThemes；[发布](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard.ts) 与[最近粘贴恢复](../../packages/office-studio/src/api/sheet-clipboard-commands.ts) 同步目录。recent记录最初styles及变更标志，切到formats恢复原目录/Named绑定，切回all重建同一候选；commit删除已不存在的目录属性。仍为一次内容历史，无第二份权威引擎。

## 图表依赖闭环

[唯一图表来源planner](../../packages/office-studio/src/features/charts/chart-source-import.ts) 的table selection收集列模板、hidden公式/alias、sparkline和内部链接所需范围，计入已有字节/cell预算与分块取消。table catalog的精确快照包含隐藏作者内容，准备后修改会拒绝发布。

复制后重分配table/column ID并同步source字典；hidden与visible共用日期/公式来源改写路径，Named目录冲突重映射，自定义表主题进入neededThemes并重绑styleName。hidden的日期值不能把同列真实数值筛选误判为日期；原日期证明先验证再改formula。hidden内容保媒体/链接，内部目标进入同一依赖图，媒体副本使用新ID；ghost仍不进入sheet.cells。[发布验证](../../packages/office-studio/src/features/charts/chart-source-import-apply.ts) 检查隐藏样式/alias和当前归属，再原子安装候选。

## 来源准入与Office

[source helper](../../packages/office-studio/src/features/sheet-tables/sheet-table-totals-source.ts) 逐格验证后累计16MiB，入口在clone之前拒绝非有限值、getter、JSON转换和非普通原型。多个隐藏cell引用同一Named定义时，共用一个导入alias；内部live作者修改继续优先。[公开列有限JSON边界](../../packages/office-studio/src/features/sheet-tables/sheet-table-column-source.ts) 同步拒绝会改变来源内容的属性。

[日历归一](../../packages/office-studio/src/parser/workbookFormulaCalendar.ts) 只为匹配当前formula的hidden import marker恢复新sheet ID，保其helper family和sheet import环境，不从旧快照覆盖hidden公式。缺alias时明确失败，陈旧marker不获得新身份。[writer镜像](../../crates/office-writer/src/xlsx_table.rs) 清除派生table的totalsRowSource，原作者表保留；不能将完整作者记录复制到已清空公式/重置身份的计算镜像。

[Rust共享来源](../../crates/office-io-common/src/table_totals_source.rs) 用有界serializer计量全footer16MiB，不分配整个footer输出缓冲；[table view](../../crates/office-io-common/src/table_view.rs) 与[writer](../../crates/office-writer/src/xlsx_table_view.rs) 都执行累计边界。逐格1MiB、深度32、节点100000和真实native列/formula/array证明保持。旧sidecar损坏时不能回退丢弃唯一隐藏作者记录。

## 草稿与检查

本批在原source草稿上新增23声明：复制12、共享calendar/样式4、图表4、common总预算1、parser镜像ZIP1和实际IO浏览器1；原source批13声明单列，累计root来源专项36声明，运行0。具体文件：

- [复制与主题12条](../../packages/office-studio/tests/table-hidden-totals-copy.contract.test.js)。
- [共享来源现10条](../../packages/office-studio/tests/table-hidden-totals-shared.contract.test.js)，原6条加本批4条。
- [图表来源](../../packages/office-studio/tests/chart-source-import.contract.test.js)追加4条。
- common来源模块现3条；[原生ZIP现5条](../../crates/office-parser/src/sheet_table_totals_source_roundtrip_tests.rs)。
- [真实Office浏览器](../../tests/browser/sheet-table-theme-catalog-office.spec.ts)追加1条，文件现5条。实际命令copy/paste/optional-paste、单历史/撤销、真实Worker XLSX、重开和footer恢复均为待运行场景，不以fixture存在冒称通过。

Sheets作者内容17契约/2浏览器、设计23/3、轴复制26及复制词法16各自保独立口径，不能重复相加为功能完成数。当前仅做只读语法、引用、文档路径和diff；最终静态范围写入[续接记录](WORKBENCH-CONTINUATION-2026-11-28.md)。类型、前端构建、Cargo/WASM、OXC、dev、浏览器、Office和性能全部后置。

真正多格/未解析数组、未知native扩展和所有最终UI/保护/Office/大样本验收继续推进；无新增常规Ribbon根，仍Sheets72/Docs54、唯一函数215/8类，65组未验收。
