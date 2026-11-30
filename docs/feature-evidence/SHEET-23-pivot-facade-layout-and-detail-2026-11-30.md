# SHEET-23 透视表配置、布局与明细工作表

固定上游为 Univer v1.6.0，OSS 基线提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。核对 `@univerjs-pro/sheets-pivot` 发布构件的 `FPivotTable`、`FGenericPivotTable`、`FWorkbookSheetsPivotMixin` 及运行命令。声明锚点为缓存中的 `lib/types/facade/f-pivot-table.d.ts`、`f-generic-pivot-table.d.ts`、`f-univer.d.ts` 与 `engine-pivot/lib/types/types/json-types.d.ts`。固定制品用于核对可观察行为。[Facade 发布文件](https://cdn.jsdelivr.net/npm/@univerjs-pro/sheets-pivot@1.6.0/lib/es/facade.js)

- `FPivotTable` 读取独立配置 DTO、来源、目的位置、字段、值筛选及生成的单元格矩阵。更换来源按标题及同名列出现顺序重绑定报告实例。移动报告、设置字段配置、移动准确实例、重置及按工作表坐标折叠都执行透视内容命令、校验权限并记录工作簿历史。命令名称及上下文见 [透视命令](../../packages/office-studio/src/api/pivot-table-commands.ts)。
- `drillDownToSheet` 用工作表绝对坐标命中聚合单元格，按当前报告的源记录谓词生成普通明细工作表，保留日期及数字格式。创建与数据写入共用工作表插入计划和一次工作簿历史。现有同步 `drillDown` 查询继续提供报告相对坐标的行记录。[引擎](../../packages/office-studio/src/features/pivot/services/pivot-engine.ts)
- 紧凑形式使用单一行标签列和层级缩进，大纲形式在明细前排小计，表格形式用分开的标签列并将小计排在明细后。工作台选项接入现有 Ant Select 和字段配置按钮。本批顶部常驻、扩展、溢出及上下文根项增量均为 0，现有面板新增一个布局选项。XLSX 通过 `compact`／`outline` 与字段级 `x14:pivotField fillDownLabels` 保留布局和重复标签。[Ant 面板](../../packages/office-studio/src/components/spreadsheet/PivotTablePanel.vue) [发布规范](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.office2010.excel.pivotfield)
- `FOffice.generatePivotTable` 使用同一透视引擎创建独立报告。支持数组来源、重复值字段、数值或手工筛选、分组结果数组、字段类型、布局和清理。数据管理器扩展点接收项目的 `GenericPivotDataManager`，支持表头和数据投影及带类型的原始记录谓词。[通用透视表](../../packages/office-studio/src/features/pivot/services/generic-pivot-table.ts)
- `PositionType.New` 在新增工作表的事务内登记透视表及锚点。上一版矩阵保留最近实际输出，并按当前来源和目标权限读取。第五个 `Hidden` 区保有独立实例，可筛选实际记录且不占用可见轴。普通原生 XLSX 由透视扩展保留隐藏字段及其筛选项目，Native Excel 对该扩展的应用待查。[配置模型](../../packages/office-studio/src/features/pivot/services/pivot-table-configuration.ts)
- 独立透视图导出由现有 WASM 写出 Worker 生成专用 `veryHidden` 工作表。它承载透视表、原生缓存及图表使用的聚合投影，`c:pivotSource` 指向实际 PivotTable。导入验证图表作者记录、原生关系、工作表类型及锚点标记后恢复独立报表，回收无外部依赖的专用工作表。导出复用 Worker 已有 JSON 解包，新增投影时多一次实际 JSON 编码，沿既有指标上报。[导出投影](../../packages/office-studio/src/features/pivot/services/pivot-chart-native-export.ts) [原生图表写出](../../crates/office-writer/src/xlsx_chart.rs)

固定版的工作表下钻方法名和返回值为 `drillDown(row, col): Promise<boolean>`。项目保留同步调用者并另外提供上面的建表方法。通用多层结果的逐单元格格式、合计与分段规则仍待对照。直接调用 Rust XLSX 写出入口的用户若提供未准备的独立透视模型，目前收到 `CHART_NATIVE_OWNED_PIVOT_PROJECTION` 诊断。独立 Excel 打开、重存和刷新图表投影联动、全套原生透视字段状态和大数据性能均待验收。

测试草稿覆盖 9 条 Facade／通用引擎契约、1 条独立透视图的导出投影和导入证明、1 条浏览器布局／历史及 2 条 Rust 原生读写契约。运行测试数为 0，统一验收后更新功能状态。[Facade 草稿](../../packages/office-studio/tests/pivot-facade.contract.test.mjs) [透视图草稿](../../packages/office-studio/tests/pivot-chart-facade.contract.test.mjs) [浏览器草稿](../../packages/office-studio/tests/pivot-show-data-as-ui.browser.test.mjs) [原生草稿](../../crates/office-parser/src/pivot_sidecar.rs)
