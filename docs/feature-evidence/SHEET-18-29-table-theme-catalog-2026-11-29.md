# SHEET-18 / 29：全书表格主题目录与原生样式绑定

日期：2026-11-29。固定 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**生产代码已修改，未验收。测试、类型、编译、WASM、dev、浏览器、Office 和性能均未运行。**

续接[自定义主题](SHEET-18-custom-table-themes-2026-11-29.md)、[原生样式](SHEET-18-29-table-config-native-style-2026-11-29.md)和[主题/调色板依赖](SHEET-18-29-auto-expand-shared-theme-dependencies-2026-11-29.md)。此前只为使用中的表格定义生成原生样式，未使用目录没有 Office 保存/恢复链；本批补该链路，不以内部 JSON 保存替代二进制格式适配。

## 来源、归属与计数

固定来源为 [TableManager](../../../univer/packages/sheets-table/src/models/table-manager.ts)、[Table](../../../univer/packages/sheets-table/src/models/table.ts)、[主题注册控制器](../../../univer/packages/sheets-table/src/controllers/sheet-table-theme.controller.ts)及[六主题/边框工厂](../../../univer/packages/sheets-table/src/controllers/table-theme.factory.ts)。工作簿级目录与表格应用的主题是不同所有者；固定边界样式不等同 Office 的首末列强调开关。

原生结构依据为 Microsoft [TableStyles](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.tablestyles?view=openxml-3.0.1)和[TableStyleInfo](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.tablestyleinfo?view=openxml-3.0.1)，2026-11-29读取。它们确认全书样式集合与每表样式应用信息分层；项目扩展目录、作者身份恢复及变体证明属于本项目实现，不冒称 Office 或 Univer 原有私有协议。

本批不新增 UI、常驻/插件/溢出/上下文 Ribbon 根或函数。目录条数、变体数和草稿数各自统计，不是新增功能数。完整表格设计的命令、真实汇总行几何与 Ant 配置由 Sheets 子任务接续；下述变体是共享保存边界，不能独立代表设计入口验收。

## 生产链路

1. [WorkbookModel](../../packages/office-studio/src/domain/model.ts)新增 `nativeTableThemes`，使用抽出的 `SheetTableNativeStyleSource`。它保留无作者投影的全书原生 custom tableStyle、引用 DXF、所需 theme 和 indexed palette。原表格 `nativeStyleSource` 共用同一类型。
2. [导出上下文](../../packages/office-studio/src/features/sheet-tables/sheet-table-export-context.ts)在派生输入给真实共享消费者附加 `styleCatalogName`，并传 `rangeThemeOrder`；相等的独立 inline definition 不会因同名或内容相等被推断成共享。作者模型不写入标记或原生别名。
3. [writer](../../crates/office-writer/src/xlsx_table_theme.rs)先登记当前独立 native 来源，再为全部目录定义登记真实 `tableStyles/tableStyle/DXF`。没有表格实例的工作簿也输出目录。原生名称冲突或占用 builtin 名时分配独立别名，保留作者名称。
4. `styles.xml/extLst` 写入有限、版本化目录，使用 XML 文本序列写出 JSON 并转义，不只改 `Element.text` 的缓存。目录记录作者定义、当前 native name 及样式/DXF指纹；显式顺序跨 Rust map 传递，不因 `custom-10/custom-2` 排序改变原目录顺序和删除 fallback。
5. [parser](../../crates/office-parser/src/table_theme_sidecar.rs)通过真实 workbook styles/theme 关系读取，即使没有 table 也读取目录。每条目录只在对应当前 native 样式及其引用 DXF 指纹匹配时恢复；外部删样式或修改 DXF 不会从旧快照复活。无关 DXF、索引重排、结构空白及 SpreadsheetML Strict namespace 转换不单独导致旧来源失效。
6. [table view](../../crates/office-parser/src/table_view_sidecar.rs)与[table sidecar](../../crates/office-parser/src/table_sidecar.rs)联合检查当前每表投影证明和目录证明后恢复 live catalog consumer。外部改 tableStyleInfo、变体或控件使来源失效时保留当前 nativeStyleSource，不把本地作者样式语义强套到外部开关。
7. [归一化](../../packages/office-studio/src/parser/workbookTableThemes.ts)、[workbook normalizer](../../packages/office-studio/src/parser/workbookNormalizer.ts)和[公共模型输入](../../packages/office-studio/src/api/model-utils.ts)保留目录、顺序和独立 native 来源，使用独立副本。原有命令继续在同一 catalog 上编辑，一次历史影响全部真实消费者，独立 inline/native 来源保持独立。

未知/无效目录版本只诊断并使用当前原生样式；不假装认识新的作者扩展字段。未投影 custom native 样式保存/再写出已经接线，不代表已在 Canvas/UI 完整投影或支持任意原生扩展编辑。

## 表格选项与独立变体

[Canvas resolver](../../packages/office-studio/src/features/sheet-tables/sheet-table-style.ts)与 writer 使用一致合同：首末列选项缺省保留原主题；显式 false 只保留物理边框；true 恢复该区段并补缺省 bold，主题明确 bold:false 优先。作者主题定义不变。列条纹仅在对应 column 区段缺省时取同序 row 区段，显式 null 不回退。

同一主题被不同首末列选项消费时，writer生成每表 native 变体，corner及无 totals 的真实末行格式共用该有效定义。固定原始边框需要的 native first/last flag 仍用于格式投影；作者开关由每表来源证明恢复，不把 native 强制 flag 当成作者值。

[共享 ThemeState](../../crates/office-io-common/src/table_theme.rs)新增可选 `catalogName`。只有当前变体证明与目录 master 证明均有效且作者定义相符时，重开才恢复共享绑定。有效可重建变体不进入独立 native 目录，避免重开/再保存累积 ghost 样式；外部编辑后的变体则保为当前原生来源。没有新增 Worker/WASM envelope 或版本兼容分支，统一验证须重建匹配产物。

## 不完整来源、预算与开销

单个未知或不完整原生样式不再因为 theme/DXF 语义校验失败而使整书表格 metadata 被丢弃。可压缩的来源只保存真正引用 DXF；不能安全压缩时保留原索引空间和原 DXF，并发出 `TABLE_THEME_SOURCE_RETAINED`。writer仍要求完整语义校验，损坏来源明确拒绝 Office 导出，内部快照保原；不静默生成缺格式文件。

目录最多4096条、目录 JSON 16MiB、单作者定义1MiB。每原生来源 style+DXF最多16MiB、DXF最多4096、theme最多16MiB、palette最多256。表格与独立来源在 TS 共用64MiB XML预算；native目录同时有累计预算。大小写重复 native 名、非法名称、未知 DTO字段、不完整/重复顺序均拒绝。最终styles XML连同转义后的目录还需满足已有16MiB读取预算，不能写出自身无法重开的部分产物。

本批增加全书目录序列化、styles读取、来源副本及变体；Rust/Worker承担二进制IO，TS准备仍含克隆。没有实测时间、复制/峰值内存或大数据阈值，不宣称优化、达标或端到端零拷贝。巨大目录/变体去重与分块仍需按同一数据集验证后继续。

## 未运行草稿与实际检查

| 草稿 | 本批新增声明 | 覆盖 |
| --- | ---: | --- |
| [catalog二进制契约](../../crates/office-parser/src/sheet_table_theme_catalog_roundtrip_tests.rs) | 15 | 无table未使用目录、两表共享、相等inline独立、derived绑定校验、外部DXF/删除/flag/Strict、native theme/palette、同名alias、不完整无关来源/未知版本、独立选项变体和外部改变体 |
| [common](../../crates/office-io-common/src/table_theme.rs) | 3 | native大小写身份、作者定义/未知字段、DXF重排/Strict/当前资源指纹、raw保留与预算拒绝 |
| [writer](../../crates/office-writer/src/xlsx_table_theme.rs) | 2 | 明确false字体/边框、作者不改、column区段缺省与null区别 |
| [TS/API契约](../../packages/office-studio/tests/table-theme-catalog-office.contract.test.mjs) | 8 | detached定义、显式顺序/unused、live resolver、native副本与累计预算、非法目录/API一次undo/redo及内部重开 |
| [浏览器二进制往返](../../tests/browser/sheet-table-theme-catalog-office.spec.ts)与[实际IO夹具](../../packages/office-studio/tests/fixtures/sheet-table-theme-catalog-office.mjs) | 2 | 真Facade→writer Worker/WASM→XLSX→parser→重开→共享编辑/undo/redo→再次二进制重开，含独立inline/native、不同首列选项、未使用目录与复制/transfer计量 |

合计30个新增声明，全部运行0。独立浏览器配置已写入，未启动Vite/浏览器。现阶段只读语法、引用、Rust模块路径、来源/文档链接与diff结果见[续接记录](WORKBENCH-CONTINUATION-2026-11-28.md)，不代替类型/借用/编译和实际Office重开。

继续缺口：完整设计命令/汇总行和来源、未知原生格式的完整Canvas/UI投影、任意冲突多theme/palette的可编辑归一、named cell style、复杂联合/隐式调用者引用、协作服务、大型Worker/内存路径、独立Office程序往返与全部真实验收。随后[表级meta批](SHEET-18-29-table-meta-2026-11-29.md)在同一parser草稿文件追加2声明（文件现17），并在既有浏览器声明追加meta断言；不重复计入本批30新增。全部65组保持未验收，功能范围不缩减。

同日错误边界续补：原生styles读取失败不再被旧lazy分支静默吞掉，否则无table书的目录会在保存时消失；存在但不可读/关系重复或external的styles明确使解析失败，合法缺省styles关系使用空资源集。新增2条只读待运行草稿覆盖此边界（同文件现19），目录批累积新增32声明。writer在主题解析前将table XML、每表native来源和独立native目录按同一64MiB累计准入；XML中的catalog文本复用[JSON无损转义](SHEET-18-29-table-meta-2026-11-29.md)。这些是校验/保真代码，不是运行通过或性能结论。
