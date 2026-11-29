# SHEET-18 / 29：表级 meta 创建、信息与保存来源

日期：2026-11-29。固定 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**已修改生产链路，未验收。新增11个草稿声明，运行0。**

续接[固定Facade和创建选项](SHEET-18-public-table-api-options-2026-11-29.md)，补当时 `info.meta={}` 的明确模型缺口。本批没有新增 Ribbon/UI、依赖、商业SDK、WASM接口或单独内容历史；7项 `ITableOptions` 不增加新字段。

## 固定源码与实现差异

- [TableMetaType](../../../univer/packages/sheets-table/src/types/type.ts)为record；[Table](../../../univer/packages/sheets-table/src/models/table.ts)的setTableMeta/getTableMeta、getTableInfo、toJSON/fromJSON保留同一表级来源。
- [TableManager.addTable](../../../univer/packages/sheets-table/src/models/table-manager.ts)与[AddSheetTableMutation](../../../univer/packages/sheets-table/src/commands/mutations/add-sheet-table.mutation.ts)接收独立 `meta`，不是column.meta或options字段。
- 固定[AddSheetTableCommand接口](../../../univer/packages/sheets-table/src/commands/commands/add-sheet-table.command.ts)没有声明meta，执行时将params整体传mutation。本项目在已有add-table命令明确声明顶层meta以访问固定mutation/model能力，属于本地命令输入扩展，不伪称固定Facade或ITableOptions已经声明该参数。
- 固定[table-dxf](../../../univer/packages/sheets-table/src/models/table-dxf.ts)会解释meta._xlsx中的导入DXF。本批保证这类作者JSON被保留，不把其字段自动当作本项目原生style来源，也未宣称完整解释该私有形状；本项目真实Office样式仍走已有tableStyle/DXF/officeSource链。特定DXF语义继续列为未完成投影。

## 实际数据与事务

[SheetTableModel](../../packages/office-studio/src/domain/model.ts)新增可选meta。[sheet-table-meta.ts](../../packages/office-studio/src/features/sheet-tables/sheet-table-meta.ts)复用已有列JSON校验器的有限数值、无环、普通对象、有效UTF-16、稠密数组、32深度/100000节点/1MiB包装预算；没有第二套互相分叉的JSON引擎。null、undefined属性、函数、BigInt、Date、非有限数、孤立代理项、额外数组属性等拒绝，不能先JSON克隆抹掉错误值。

[创建候选](../../packages/office-studio/src/features/sheet-tables/sheet-table-create.ts)先校验并复制meta，再与真实标题/计算/汇总/筛选一起放入原完整候选；[add注册](../../packages/office-studio/src/api/sheet-table-commands.ts)接受顶层meta，其余未知键仍拒绝。现有BeforeCommand参数冻结、权限、验证、owner和单一commit完整覆盖meta，不另加直写API。删除、复制或undo/redo沿完整table资源保存该记录。

[公共信息](../../packages/office-studio/src/features/sheet-tables/sheet-table-public-api.ts)返回真实meta的独立副本；缺省仍给新空对象，列级publicSource.meta与表级meta不混合。没有新增伪造的“固定setMeta”Facade方法。

[内部/公共快照输入](../../packages/office-studio/src/api/model-utils.ts)在JSON复制之前校验meta，避免非法数据先被复制步骤抹去；[parser归一化](../../packages/office-studio/src/parser/workbookNormalizer.ts)使用同一边界。读取信息本身不增加内容历史，保存/重开沿原workbook链。

## Office边界

[TableInput](../../crates/office-writer/src/xlsx_table.rs)接可选meta；[table view contract](../../crates/office-io-common/src/table_view.rs)与TS共用列JSON包装预算。[writer](../../crates/office-writer/src/xlsx_table_view.rs)在已有版本1扩展存入表级meta，[reader](../../crates/office-parser/src/table_view_sidecar.rs)只有在当前native table ID/范围/列身份/控件证明有效时恢复。外部改显示名称不更换表身份，来源可继续保持；当前身份失效不把旧metadata绑定给另一张表。

这是项目元数据扩展，不声称Office原生认识任意JSON。Word/Excel/LibreOffice对未知扩展的保留与用户真正Office重开仍未验收；未知扩展版本、损坏metadata的完整保真编辑也仍需继续。无新增Worker/envelope，匹配WASM产物待统一验证重建。

[xml_json.rs](../../crates/office-io-common/src/xml_json.rs)将JSON允许、XML 1.0不允许直接出现的U+FFFE/U+FFFF编码为JSON转义，随后仍由既有XML写出器转义 `<&>`。table view与全书catalog共用；不能只把有效JSON文本原样塞入XML，也不能把作者的字面 `\\ufffe`错误解码。原值和字面转义在解析后分别保持。

## 草稿与检查

- [7条TS/API契约](../../packages/office-studio/tests/sheet-table-meta.contract.test.mjs)：独立副本、非法值/预算、parser归一化、真实创建单历史、undo/redo、internal/public重开、输入克隆前拒绝及BeforeCommand篡改原子失败。
- [common新增1条](../../crates/office-io-common/src/table_view.rs)：表级JSON与列元数据的相同预算、序列化/恢复及超限拒绝。
- [XML JSON新增1条](../../crates/office-io-common/src/xml_json.rs)：noncharacter、控制字符、字面转义和Unicode经过真实XML解析后恢复原JSON；不是只比较序列化字符串。
- [真实ZIP文件新增2条](../../crates/office-parser/src/sheet_table_theme_catalog_roundtrip_tests.rs)：嵌套/零/false/Unicode/noncharacter与列meta分离、外部rename保身份、再次写出重开、超预算无二进制结果。该文件此前catalog15条，本次后17条；另2条styles错误边界续补属于目录批（文件现19），不重复计新增。
- [既有实际IO浏览器草稿](../../tests/browser/sheet-table-theme-catalog-office.spec.ts)追加metadata双重二进制重开断言，声明数保持2；不把追加断言计新浏览器用例。

以上全部未运行。主线累计只读检查见[续接记录](WORKBENCH-CONTINUATION-2026-11-28.md)；尚未执行类型、编译、WASM、dev、浏览器、Office或性能。1MiB是准入预算，不是实测heap；候选/历史/JSON转换开销仍需计量。完整表格设计、DXF特定meta语义、复杂公式/原生来源、协作和全部运行验收继续，65组未验收不变。
