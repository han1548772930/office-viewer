# SHEET-18：表格列结构的共享移位与引用

日期：2026-11-29。固定参考为 `E:/rust_test/univer` v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。承接[表格创建入口](SHEET-18-table-selector-entry-review.md)、[筛选和稳定列身份](SHEET-11-18-29-table-filter-persistence-2026-11-29.md)。本批实现及草稿已落盘，测试、类型、构建、浏览器、Office和性能均未运行，SHEET-18保持未验收。

## 固定契约

[sheet-table-row-col.command.ts](../../../univer/packages/sheets-table/src/commands/commands/sheet-table-row-col.command.ts) 的 `sheet.command.table-insert-column-at` / `sheet.command.table-remove-column-at` 接收 `{unitId,subUnitId,tableId,index,count?}`；index为工作表绝对列，count缺省1。插入允许表首至表尾后一列，删除必须在表内且至少保留一列。表格起始列保持，尾列随count改变。

该路径只移动表格起止行带内、目标列右侧的完整内容尾部；同一行带内表外内容也跟随移动，行带外内容和工作表列宽、隐藏列、冻结状态保持。[table-manager.ts](../../../univer/packages/sheets-table/src/models/table-manager.ts) 管列模型和范围；删除列将列名交给[引用控制器](../../../univer/packages/sheets-table/src/controllers/sheet-table-ref-range.controller.ts)及[公式ref-range参数](../../../univer/packages/sheets-formula/src/controllers/utils/ref-range-param.ts)，不能只删除画布列或columns元数据。

前插、后插和删除是三项UI动作，复用两个真实命令；不将动作、命令和动态列数混加为常驻Ribbon数量。普通单元格移位保持原语义，只有明确目标tableId的表列操作启用表格边界扩展。

## 生产修改

| 文件 | 实际职责 |
| --- | --- |
| [sheet-cell-shift-command.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-shift-command.ts) | planner末尾新增可选 `tableColumnTarget?:string`；复用稀疏移动、合并拆分候选、全范围权限、验证、关联资源及受影响范围。允许表尾插入超过当前画布列容量，再按真实内容扩容；Office上限仍拒绝 |
| [sheet-cell-shift-resources.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-shift-resources.ts) | 将明确目标表交给表列专属变换；其他表/图表、透视源和字段、切片器及缓存继续使用同一坐标映射与依赖清理，冲突或不能表示的非矩形资源在提交前拒绝 |
| [sheet-table-column-structure.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-table-column-structure.ts) | 前插/中插/后插固定startCol、改变endCol；保留旧域ID/native ID和列属性，新列产生唯一ID/名称。只从main/strict命名空间的直属tableColumns/tableColumn保留已删除列ID，同名扩展不影响分配；避免新列继承旧列未知属性。显示表头时写真实命名单元格并保留可继承样式 |
| 同一结构模块与共享筛选 | 删除列移除对应条件，其他条件按绝对工作表列重映射；sortInfo按稳定columnId移除失效键，保留locale。结构变化后从实际数据刷新表格filteredRows，最后条件删除后不遗留旧隐藏缓存 |
| [formula-structured-references.ts](../../packages/office-studio/src/features/formula/formula-structured-references.ts) | 提取共用specifier解析，求值与结构修改使用相同的selectors、转义列名、thisRow和列区间规则 |
| [formula-structured-column-edit.ts](../../packages/office-studio/src/features/formula/formula-structured-column-edit.ts) | 被删列的显式或正确归属的隐式结构化引用变为 `#REF!`；保留字符串、其他表、外部workbook、合法转义列名和未删除区间端点 |
| [sheet-table-column-references.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-table-column-references.ts) | 重写单元格、sparkline、条件格式、公式验证、定义名称、计算列和汇总公式。隐式单元格引用按移位前实际位置绑定表格；字面列表和checkbox标签保持。表列元数据的A1引用也按相同移位更新 |
| [office-studio.ts](../../packages/office-studio/src/api/office-studio.ts)、[index.ts](../../packages/office-studio/src/index.ts) | 注册/销毁两个新列命令，进入BeforeCommand前的owner/revision/history/user/参数签名守卫，公开命令、输入和成功发布DTO。最终公式重算后、选区/历史发布前统一刷新全部table筛选缓存，共用单一当前时刻，保存/导出读取同一权威结果 |

Vue/Ant面板、Facade、命令候选、一次内容历史、成功发布和合并确认由原Sheets子任务实现，见[列结构命令专项](SHEET-18-table-column-commands-2026-11-29.md)；未新增WASM协议或依赖商业SDK。结构和公式处理仍为现有同步模型路径，未声称性能达标。

隐式条件格式/验证只在其全部范围属于当前表格时改写文本；跨多个表格的规则保留隐式表达，由实际求值位置与当前列模型判断失效，避免错误修改其他表的同名列。透视/图表当前按真实range绑定变换，不能据此宣称未建模的完整原生table-name自动扩展语义已经闭环。

## 草稿和剩余

新增[共享结构契约](../../packages/office-studio/tests/table-column-shared-structure.contract.test.mjs)7个声明，覆盖三处插入、普通移位边界保持、main/strict原生已删除ID保留与同名扩展排除、实际表头、带外内容/轴属性不变、条件与排序/隐藏缓存、全部公式所有者、转义/外部源（含[B]!Table前缀）、画布容量/Office边界与原子拒绝。均未运行；前端子任务的12个命令/权限/历史契约及3个浏览器声明单列，不重复计数。

本批只读语法、引用、来源、链接和diff检查的累计范围见[续接记录](WORKBENCH-CONTINUATION-2026-11-28.md)。仍需完整表格行操作、自动扩展/计算列、公开资源、原生按表名绑定和复杂引用/Office样本、大型Worker及真实权限/历史/IME/主题/文件往返验收。没有以静态检查代替功能验收。
