# SHEET-18：自定义表格主题的目录、命令与编辑入口

日期：2026-11-29。固定参考 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**未验收**。续接[完整配置与五项操作](SHEET-18-table-config-settings-2026-11-29.md)、[自动扩表](SHEET-18-auto-expand-input-tab-2026-11-29.md)及[共享主题依赖](SHEET-18-29-auto-expand-shared-theme-dependencies-2026-11-29.md)。本批不代表整个 SHEET-18 或 Pro 工作台完成。

## 固定入口与分类清点

| 入口及来源 | 分组、位置、条件、命令与数据 |
| --- | --- |
| [SheetTableThemePanel][panel] 默认样式 | 表格主题侧栏第一组，6列默认主题，固定6项；已有表时可用，选中值来自 TableManager。每项执行 `sheet.command.set-table-config` 的 `theme`。 |
| [SheetTableThemePanel][panel] 自定义样式 | 第二组，5列布局；首项新增，随后是已注册的 `table-custom-*`。最多11个；新增采用 `sheet.command.add-table-theme`，目录注册和目标表选择进入同一次undo。 |
| 自定义主题选择与删除 | 每个已保存自定义主题各有1个选择和1个删除入口；删除在选中或悬浮/焦点时可见，执行 `sheet.command.remove-table-theme`。 |
| 自定义颜色编辑 | 仅当前选中自定义主题时出现，顺序为标题、第一条纹、第二条纹、末行，共4个颜色入口；固定调用 [SetRangeThemeMutation][set-theme]，修改选中定义，自动选择黑/白文字；标题/末行补对应外边框。 |
| [Worksheet Facade][facade] | 固定 `addTableTheme(tableId, themeStyleJSON): Promise<boolean>` 将JSON装为RangeThemeStyle后执行add命令；不是两次独立的register/set配置调用。 |

[常量][const]规定前缀 `table-custom-` / `table-default-`；[主题工厂][factory]规定新自定义主题的上、左、右、下四条细线。[add命令][add]注册 `themeStyle.toJson()` 并更新目标表；[remove命令][remove]选其它自定义主题，否则第一个默认主题，然后删除目录定义。

固定panel分类计数：新增常驻Ribbon、扩展Ribbon、溢出和Canvas菜单根均为0。固定侧栏内部默认选项6、新增1、每个自定义主题选择/删除各1、选中自定义时颜色4，动态入口数为 `7 + 2C + 4I`，其中 `0 ≤ C ≤ 11`，I表示当前是否选中自定义。此数只描述固定panel入口，不作为功能闭环完成证明。

本地保留共享目录能力，实际是1个Select控件，其选项按 `去重(当前styleName ∪ 6个默认名 ∪ 全部rangeThemes键)` 生成；除6默认和C个前缀custom外，当前未知native名以及普通范围主题等额外共享选项数单列为 `E = |该并集 \ (6默认 ∪ C个custom)|`，总选项为 `6 + C + E`。本地额外E项不是新Ribbon/上下文根入口；同一Select不能按每项再计一次实体控件。新建1、已保存前缀custom可见时删除/保留1、选中可编辑custom时ColorPicker4，属于本地上下文内部控件口径。

固定版没有独立convert-to-range命令或菜单；`ITableOptions`的footer/totals等仍有todo，不能把本批主题编辑冒称完整表格设计。删除表格定义的引用失效语义不等于转换为普通区域；转换另批推进。

## 本地实现、差异与完整事务

[主题模型](../../packages/office-studio/src/features/sheet-tables/sheet-table-theme.ts)严格接收固定 `themeStyle: RangeThemeStyle` 或互斥的本地 `themeStyleJson`，以及既有目标/版本/历史/用户/工作台host。验证主题名称、保留内置名称、公共短字段别名和完整扩展。新主题保留四条固定细线，前缀和11个UI上限与固定一致；命名按现有安全整数后继分配，避免导入乱序/删除后的重名。固定公共add命令本身未限制11个，本地同样把这个上限留在新建UI。

[命令注册](../../packages/office-studio/src/api/sheet-table-theme-commands.ts)在一个detached候选中完成目录注册/同名替换、目标表选择、相关规则和实际样式刷新，再做所有受影响工作表/范围的查看与编辑权限检查，最终只commit一次。目标表、原model、revision、history generation、当前用户、原始参数/构建器和WeakMap guard在准备与提交前重复检查。公共命令observer不能篡改nested JSON或builder后继续发布。变更后的事件包含受影响sheet/range，不谎报物理行列移动。

同名修改更新使用目录的其它表格和普通范围规则。原生同名但自有 `styleDefinition`/`nativeStyleSource` 的其它表属于独立来源，保留原来的定义；目标表显式选择新定义时释放旧inline/native绑定，直接单元格格式仍有最终优先级。候选持有独立目录副本，替换已有名称保留目录顺序，undo恢复旧定义和原选择，而不是简单删掉覆盖前已存在的目录项。固定add的undo配置字段为 `themeStyle`，与其setter的 `theme` 不一致；本地使用完整内容快照恢复，不复制这一问题。

删除主题首先保护所有内置名称。目标表按固定行为改选第一个其它自定义主题或 `table-default-0`，即使删除的是尚未选中的自定义主题也遵循固定目标表切换；其它实际目录依赖表同步回退。普通范围规则引用已删除目录时移除对应规则，保留其它规则，并检查所有这些范围的权限；这比固定仅删目录后留下悬空规则更明确，是本地差异。所有变更一次undo可还原目录、表选择、规则和实际样式。

[Facade](../../packages/office-studio/src/api/facade.ts)补齐固定Worksheet.addTableTheme及本地removeTableTheme；FSheetTable提供addTheme/removeTheme并复用相同命令/上下文。[原配置弹窗](../../packages/office-studio/src/components/spreadsheet/SheetTableConfigFields.vue)在“表格样式”内装配[主题字段](../../packages/office-studio/src/components/spreadsheet/SheetTableThemeFields.vue)，保留原五项操作顺序；以Select展示默认/已注册选项，用Button新建、删除/保留，用FormItem/ColorPicker编辑四种颜色。颜色修改保留其它字体、边框和扩展，释放旧theme/tint颜色来源后选黑/白对比文字。所有控件均使用antdv-next并沿统一ConfigProvider；间距/辅助文本使用主题token，没有新原生可替换控件。

本地颜色/新建/删除先在弹窗草稿中编辑，应用时一次提交，取消无目录/历史改动；固定侧栏每次操作即时执行，此为明确交互差异。四个颜色入口与默认/自定义分组语义保持一致，没有用消息替代保存。Modal原owner检查继续覆盖composition、当前选区、内容与宿主变化。

## 草稿、静态检查与未验收范围

[18条契约草稿](../../packages/office-studio/tests/sheet-table-theme.contract.test.mjs)覆盖builder/JSON边界、别名/扩展、名称/内置保护/Unicode、11个UI上限及安全命名、四边框、颜色对比和theme/tint释放、候选无别名、共享表/范围依赖、独立原生同名来源、删除fallback、直接格式、Facade一次历史、覆盖旧定义undo、内部保存重开、跨表保护、陈旧owner、observer修改JSON/builder、提交后事件和纯格式不触旧非法值DV。

[浏览器草稿](../../tests/browser/sheet-data-toolbar.spec.ts)追加4条：新建取消/保存、实际ColorPicker修改/一次undo、删除fallback/undo、11个上限下的选择和删除入口。草稿尚未运行，不作为IME、焦点、明暗主题或Office应用往返证明。

静态检查：7段脚本、2份Vue模板、255处相对引用，语法/引用错误0、行尾空白0；18条契约和4条新增浏览器声明计数；node --check和相关diff空白检查通过。本批未运行测试、类型检查、构建、Rust/WASM、dev、浏览器、Office或性能基准。Context7配额耗尽，组件调用依据项目保存的[antdv-next文档](../llm.md) ColorPicker.valueFormat等章节与既有同库实现核对。

所有新增能力保持未验收。已确认的Office缺口：当前writer只为被table引用的定义生成native样式，parser/normalizer尚未恢复完整workbook.rangeThemes目录；未使用自定义主题经XLSX重开会丢目录，已用主题的inline定义可保留但不代表custom编辑目录恢复。此缺口由主线继续补目录sidecar及当前native指纹校验，不以同名覆盖独立原生来源。仍需验证完整Office主题目录/原生DXF与theme/indexed依赖往返、大表目录更新及候选内存/Worker传输、协作历史、全部渲染后端、真实输入法/焦点和跨表权限的浏览器行为。convert-to-range、其余设计入口及完整SHEET-18继续保留原范围。

[panel]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/SheetTableThemePanel.tsx
[const]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/const.ts
[factory]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/controllers/table-theme.factory.ts
[add]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/commands/add-table-theme.command.ts
[remove]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/commands/remove-table-theme.command.ts
[set-theme]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/mutations/set-range-theme.mutation.ts
[facade]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/facade/f-worksheet.ts
