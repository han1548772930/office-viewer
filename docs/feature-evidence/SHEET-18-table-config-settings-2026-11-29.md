# SHEET-18：完整表格配置字段与设置入口

日期：2026-11-29。固定参考 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**未验收**。续接[行与计算列](SHEET-18-table-rows-calculated-columns-2026-11-29.md)、[表格筛选排序](SHEET-11-18-table-filter-sort-2026-11-29.md)及[列命令](SHEET-18-table-column-commands-2026-11-29.md)。本批覆盖固定配置 DTO 的全部八个顶层字段，不能据此推定完整表格、Sheets 或 Pro 工作台已完成。

## 固定入口清点

实现依据 [ITableSetConfig][types]、[配置命令][command]、[TableManager][manager]、[表格控件控制器][controls]及其菜单/对话框，先确认数据与命令链，再接本地 UI。固定表格菜单按从上到下顺序为以下五项；本地置于现有表格“排序与筛选”Ant 面板中，保持顺序，以 flex 流式按钮呈现。固定版为 Canvas 左上角附着弹出菜单；本地的入口位置、范围文本输入及主题 Select 与固定版范围选取器/主题侧栏不同，这些布局差异未冒称像素或完整交互对齐。

| 顺序/固定菜单键 | 本地标签与位置 | 显示/禁用条件 | 实际命令与效果 | 固定来源 |
| --- | --- | --- | --- | --- |
| 1 `rename` | 重命名表格；配置按钮行第1项 | 面板当前目标是实际表；宿主禁用、忙碌或组合输入时禁用 | `sheet.command.set-table-config` / `name`；更新各公式 owner 的表引用、保留 stable/native ID | [RenameDialog][rename]、[控件][controls] |
| 2 `update-range` | 调整表格范围；第2项 | 同上；提交再核对范围、重叠与真实权限 | 同一配置命令 / `updateRange.newRange`；改变表范围/列身份及新列标题，不移动正文 | [控件范围选择][controls]、[模型][manager] |
| 3 `set-theme` | 表格样式；第3项 | 同上；仅已注册主题及当前未知来源可选 | 同一配置命令 / `theme`；实际模型、稀疏空格与Canvas样式继承 | [ThemePanel][theme]、[主题工厂][theme-factory] |
| 4 `settings` | 表格设置；第4项 | 同上；字段按钮在全局按钮关闭时禁用 | 同一配置命令 / `filterButtons/calculatedColumn`；本地同时公开真实 `options.showHeader` | [SettingsDialog][settings]、[配置类型][types] |
| 5 `delete` | 删除表格定义；第5项 | 同上；真实Ant确认；取消无提交 | `sheet.command.delete-table`；保留cells，移除表定义/筛选/样式/切片器连接，实际表引用失效 | [DeleteSheetTableCommand][delete] |

分类计数：本批新增常驻Ribbon根0、插件扩展Ribbon根0、溢出根0；固定Canvas表格菜单动作5个全部纳入，以表格数据面板内5个上下文动作呈现。原右键“表格行与计算列设置”升级为“表格设置”，仍是1个本地上下文入口，不重计为固定第6项。主题的6个预设是选择项，不作为6项独立功能完成数。Settings内固定全局筛选按钮1个开关、每稳定列ID一个开关、计算列字段/公式/CSE编辑链；本地另提供标题行开关及“同时更新计算列”勾选。每列开关数量随列模型变化，不能当固定功能计数。

## 八个配置字段与真实语义

[配置归一及候选模型](../../packages/office-studio/src/features/sheet-tables/sheet-table-config.ts)负责类型和几何；[注册命令](../../packages/office-studio/src/api/sheet-table-config-commands.ts)负责共同权限、验证、历史与事件；[共享资源更新](../../packages/office-studio/src/features/sheet-workbench/sheet-table-config-resources.ts)负责跨sheet公式owner和表绑定资源。沿feature依赖分层，没有在组件中增加公式或写出引擎。

| 顶层字段（固定8项） | 实际实现及明确边界 |
| --- | --- |
| `calculatedColumn` | 复用[计算列模型](../../packages/office-studio/src/features/sheet-tables/sheet-table-calculated-columns.ts)，首数据行模板、隐式结构化引用绑定、每格CSE、空公式停止未来填充且保留cells。可与name/theme/filter/options/sortInfo一起单次提交；与updateRange/rowColOperation混合明确拒绝。混合rename先在最终表名下填充，再改写显式旧名。 |
| `filterButtons` | 全局showAutoFilter和稳定列ID→boolean部分更新；不清条件，不重置排序。非法或不属于最终表的ID拒绝。 |
| `name` | 长度、Unicode/XML文本和统一命名规则；大小写保留；拒A1/R1C1/R/C、sheet/table/全部全局和局部defined-name冲突。共享助手更新cell、名称、CF、DV公式、sparkline、列计算/汇总公式、导入alias及有效数组marker；字面量、外部工作簿、被局部名称遮蔽的bare引用保留。 |
| `updateRange` | 接受本地startCol/endCol及固定startColumn/endColumn；同时出现须一致。固定IRange的rangeType/startAbsoluteRefType/endAbsoluteRefType仅允许0..3，几何仍由四坐标决定。按绝对工作表列交集保留旧stable/native ID，新列独立分配ID并预留保留XML中的已删native ID；无交集则全为新字段。不移动正文/tail。新标题优先实际已有caption，重名唯一化；caption一致的富文本保留，必要写入保留作者样式。 |
| `rowColOperation` | 按固定TableManager合同修改表模型，**不物理移动cells**。insert/delete、row/column、绝对index/count、插列columnsJson均有真实分支。列JSON的displayName/formula/CSE/汇总/按钮及dataType/meta/style保留；JSON必须有限无环、有效UTF-16、稠密且符合共享预算。真正物理移动仍用前批行列专属命令，不能混为一谈。 |
| `theme` | 6个固定table-default主题、既有range主题目录及保留当前未知Office来源；派生实际header/row/column/boundary样式，直接格式仍优先。inline styleDefinition优先；存在nativeStyleSource且无可映射definition时不按同名builtin覆写。显式选择已注册主题清除旧native来源；当前未知样式同名提交保留原来源，避免误删。 |
| `sortInfo` | 固定columnIndex相对表首列，映射stableID；asc/desc/none与own undefined清除均落真实sortInfo。此字段只设置状态指示，不重排cells；实际排序继续用既有sort-table命令。省略字段保留已有状态。 |
| `options` | 固定配置仅showHeader。实际改变table.showHeaderRow、dataRows及标题筛选可见性；不删物理行，不移动内容。创建选项showFooter/hasTotalRow不属于固定setter，本批不冒称新增这些配置字段。 |

固定命令handler只转发6个普通字段加calculatedColumn，漏转发已声明的sortInfo/options；固定TableManager实际支持它们。本项目按固定公开类型和模型实现真实状态与标题边界，并明确记录这一上游差异。updateRange按绝对列交集实现，避免直接复用固定模型中依赖旧/新起始列的可疑索引逻辑。

几何检查使用Office行列上限，保留至少一个实体行并容纳标题/汇总，拒table重叠、pivot输出重叠和新范围内合并；不能容纳时原子失败。容量扩大不改变轴宽高、冻结或隐藏。filter条件和sort字段按stableID重映射，移除字段引用变#REF!，切片器/缓存按真实表绑定协调；不因静态pivot/chart的range恰好相等而将它们自动绑定到表。

## 历史、权限、删除及持久化

所有入口走共同注册命令，同一变更只提交一次内容历史，模型切片、公式、生成标题及资源共同撤销重做。固定Worksheet `setTableName/setTableRange/setTableFilterButtons/removeTable` 与FSheetTable `setConfig/setName/setRange/setTheme/setHeaderVisible/remove` 均由[Facade](../../packages/office-studio/src/api/facade.ts)转发，没有直接修改权威模型。旧行命令文件去掉窄计算列注册，避免相同ID重复注册。

独立calculatedColumn保留已实现的精确单列编辑权限，仍须整表可见；混合普通配置使用完整表权限。候选实际cell、旧/新表footprint及跨sheet资源写入继续检查。STOP验证、revision/history generation/user/active host、选区和参数签名均在提交前复核；签名区分own undefined，防止BeforeCommand额外插入sortInfo:undefined绕过旧JSON签名。删除同样检查被改写的跨sheet引用和数据验证，值事件仅在对应模型/revision仍有效时发布；元数据配置不伪装成物理SheetStructureChanged。

删除是固定delete-table行为，**不是convert-to-range**：保留实际cell内容，删除表定义及table筛选/派生样式，真正的表公式变#REF!；一次撤销恢复定义与资源。删除publication额外有removed:true，面板owner须核实原范围、空columns、最终selection及实际table已消失后才接受，再关闭旧面板并更新视图。

内部save/reopen由现有模型归一及资源保存链承载；新增公开列来源通过[共享列JSON合同](../../packages/office-studio/src/features/sheet-tables/sheet-table-column-source.ts)和主线Office sidecar保存。Office实际custom tableStyle/DXF、复杂native来源、作者XF归属与重开仍由主线Rust解析/写出推进。没有运行文件样本，不能以内部JSON重开草稿替代真实Excel/LibreOffice互操作验收。

## UI、草稿与静态检查

[配置组件](../../packages/office-studio/src/components/spreadsheet/SheetTableConfigFields.vue)使用antdv-next的Button、Modal、Form/FormItem、Input/Input.TextArea、Select、Checkbox、Alert，嵌入[SheetDataPanel](../../packages/office-studio/src/components/spreadsheet/SheetDataPanel.vue)；上下文入口由[菜单模型](../../packages/office-studio/src/components/spreadsheet/sheet-context-menu.ts)和[Workbench](../../packages/office-studio/src/components/ExcelWorkbench.vue)装配。弹窗有独立composition事件，避免Teleport脱离父Form后误提交；composition期间可继续文字输入，提交/取消禁用。捕获模型、revision、history、user、generation和选区，旧弹窗提交拒绝；成功后按过滤隐藏原因规范化selection再发布。取消恢复焦点使用Ant Modal及现有面板owner机制；主题、焦点和真实Windows IME尚未运行。

配置[契约草稿](../../packages/office-studio/tests/sheet-table-config.contract.test.mjs)新增28个声明，涵盖8分支、组合/拒绝、严格DTO、名字冲突、绝对交集/XFD/native IDs、新标题富文本、容量/重叠、metadata与物理区分、公开列JSON、filter/sort/header边界、6主题/native同名保护/direct优先、rename+shrink、一次历史、保存重开、固定Facade、混合计算/CSE、单列权限、跨sheet保护、陈旧与hook undefined篡改、STOP、delete恢复及提交后值事件。主线另有[共享边界草稿](../../packages/office-studio/tests/table-config-shared-boundary.contract.test.mjs)，不重复把它统计为本批新增声明。

[浏览器草稿](../../tests/browser/sheet-data-toolbar.spec.ts)本批追加6个声明：5入口顺序/rename和保存重开；resize真实标题与不移动正文；theme实际Canvas view样式；header/filter/calculated混合一次提交；delete取消/确认/undo；组合输入阻断及陈旧owner拒绝。所有草稿未运行，不构成实际交互、Office或性能证明。

本批只读静态检查13段脚本、3份Vue模板、489处本地引用、本专项及续接专项36条本地链接和19条固定来源路径，错误0；新增组件无原生可替换控件，涉及脚本/模板无行尾空白。28条契约与6条新增浏览器声明仅静态计数，mjs通过node --check，diff空白检查通过。没有执行测试、类型检查、前端构建、Rust/WASM、dev、浏览器、Office往返或基准；全部行为继续保持未验收。

## 继续完成的完整范围

固定配置字段和5个菜单动作的本批落盘不能替代完整SHEET-18。表格自动扩展及输入/粘贴/Tab触发、设计完整入口、复杂Office来源全部映射、数组边界、协作权限历史服务、Worker大样本路径、Canvas WebGPU/2D、主题/焦点/IME和Office真实重开仍须后续完整实现及统一验收。既有筛选/排序、行列、配置和Pro能力适用同一标准，不因本批收尾缩减目标。

[types]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/types/type.ts
[command]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/commands/set-sheet-table.command.ts
[manager]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table-manager.ts
[controls]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/controllers/sheet-table-controls-render.controller.ts
[rename]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/SheetTableRenameDialog.tsx
[settings]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/SheetTableSettingsDialog.tsx
[theme]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/SheetTableThemePanel.tsx
[theme-factory]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/controllers/table-theme.factory.ts
[delete]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands/commands/delete-sheet-table.command.ts
