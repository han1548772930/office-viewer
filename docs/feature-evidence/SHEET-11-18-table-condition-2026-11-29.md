# SHEET-11 / SHEET-18：完整表格条件、动态求值与逻辑表单

日期：2026-11-29。固定参考：Univer v1.6.0，`eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**未验收**。本批继续[独立表格筛选/排序](SHEET-11-18-table-filter-sort-2026-11-29.md)，补其公开condition DTO和比较类型边界，不重做原命令/模型/历史/Canvas链路。共享Office实现由主线记录于[条件持久化与原生Office](SHEET-11-18-29-table-condition-office-2026-11-29.md)。

## 固定入口、公开规格与差异

| 固定来源 | 已核实事实 |
| --- | --- |
| [enum][enum]、[类型][types] | string比较6项，number比较11项，date比较42项（含quarter/month两个UI别名），4种conditionType含Logic；Date公共输入支持Date/Date[]/string/string[]，anchorTime为可选epoch毫秒。Logic的compareType被声明为数字比较枚举，源码没有说明AND/OR意义。 |
| [条件菜单及回显工具][util] | AST静态读取3类：string声明6、number声明10、date声明22。TopN在菜单中被注释；month/quarter子选项分别12/4；UI未列this/last/nextQuarter和yearToDate。此为声明计数，不是功能验收。 |
| [固定条件面板][panel] | 文本/数值输入、单/双日期、月季选择按类型变化，保存预期类型；[父面板][parent-panel]把month/quarter实际选项转换成mN/qN写入compareType。Logic没有这个面板入口。 |
| [条件服务][condition]、[表格过滤模型][model] | 每列读取自身条件类型；Number使用Number(v)，缺cell和富正文返回null，缺v返回NaN；String优先正文，数字用原数值再在regexp中转文本，布尔TRUE/FALSE，缺cell为null、缺v为undefined。统计来源为完整数据区，不先应用其他列条件。 |
| [数值谓词][number]、[TopN工具][topn] | 普通等于/不等于严格比较，关系运算按JS Number语义；between/notBetween交换反序数值边界。Above/Below围绕平均值，TopN按最大K值成员包含并列。 |
| [日期谓词][date] | 8项精确日期时间比较、16项相对日期、m1..m12/q1..q4；Monday周始，期间左闭右开，yearToDate终点为参考时刻且不含终点。日期between不交换边界。明确anchorTime与缺省当前时钟分开。 |

固定condition.ts目前对动态数字和Logic返回恒true，因此未形成真实过滤。这是上游当前代码事实，不作为本项目实现或验收结果。本批独立实现Above/Below/TopN与显式AND/OR。Logic使用 `compareType:'and'|'or'` 扩展；拒绝用equal/greaterThan等没有公开逻辑语义的名称猜测连接方式。quarter/month接受为公共输入别名并归一化到qN/mN，不持久化别名。

本地表单提供4类，string6、number11、date40（去除2个UI别名后）以及逻辑连接2项，合计59个比较选项声明。没有新增常规Ribbon根；所有选项继续在原表格筛选面板内。数字、日期、逻辑分支不是独立功能完成数量，也不能与Ribbon计数相加。

## 持久化协议与真实求值

新领域规则是 `{kind:'tableCondition',filterInfo:SheetTableConditionInfo}`，filterInfo保留conditionType/compareType/expectedValue/anchorTime这些公共名称。`expectedValue`按类型为文本、有限数字、二元边界或子条件数组；日期统一严格ISO日期/时间文本，公共Date输入在克隆前转换为本地日历文本，模型不保存Date对象。Above/Below不保存无意义的operand，TopN为1..1048576整数。

[条件服务](../../packages/office-studio/src/features/sheet-tables/sheet-table-condition.ts)提供唯一TS normalizer与compile函数。normalizer限制未知字段、稀疏数组、非有限值、无效日期/时区、2..16子条件、根深度0时最大深度8、总节点128和每个文本operand的1MiB UTF8预算。动态组合不会保存一份静态成员列表。主线parser/剪贴板校验调用同一normalizer；Rust按同一canonical类型读写。

普通数字比较保留公开Number(v)与严格等于差异。缺cell/正文产生null，关系比较按0、严格等于0不匹配；现有null单元格产生0，缺v单元格用来源marker产生NaN，空文本为0，逻辑值为0/1，数字文本可比较。非null的新编辑/计算值忽略旧来源marker。文本比较使用公开文本/正文/错误值及固定*、?通配符，缺cell键为`'null'`、缺v键为`'undefined'`，与manual模式的空值哨兵明确不同。共享wildcard服务新增一次编译函数，条件编译时生成谓词。

Above/Below/TopN取整张表的数据行，排除标题和汇总，不受其他列筛选、手动隐藏或大纲隐藏缩小。无效数字和非有限值排除，空数值集合匹配空集；平均值和TopN阈值在一次编译内复用，TopN保留阈值并列。这里修正了上游恒true和NaN污染统计的分支。现有cell Number转换可以包含有效数字文本、逻辑值、空文本及显式null；这项与“仅数值单元格参与统计”的其他Office操作不同，按表格公开读取合同执行。

日期读取同一公开Number值，再按工作簿1900/1904日历解码。精确日期/时间比较保留serial0、1900伪闰日60、时间小数；绝对阈值允许year1..9999及负序号，所以“晚于1899年”不会因阈值早于Office存储起点失效。无时区ISO按日历解释；显式时区先按UTC civil日期决定1900伪日偏移，再加完整1–9位秒小数，避免Date.parse截为毫秒。1904轴不把1900伪日当真实日期。

相对规则未给anchorTime时保持字段缺省，每次应用/重新应用捕获同一个Date.now用于完整刷新；下次重新应用随当前日期变化。明确anchorTime固定参考时刻，0有效且不会被当作缺省。周从周一开始；月/季/年使用日历边界而非固定天数；yearToDate不含参考时刻。没有添加午夜后台定时器；时钟变化在应用、重新应用和重新读取时生效。

`sheet.command.set-table-filter/configure-table-filter/reapply-table-filter`继续写目标 `table.autoFilter`，权限/宿主/版本/参数捕获、单次内容事务和只读派生刷新沿用上一批。共享[筛选引擎](../../packages/office-studio/src/features/sheet-sort-filter/sort-filter-engine.ts)向条件传真实列、范围、数据行、工作簿和时钟；[表格服务](../../packages/office-studio/src/features/sheet-tables/sheet-table-filter.ts)传排除标题/汇总的数据边界；候选过滤走同一谓词，不建立另一个权威引擎。[Facade](../../packages/office-studio/src/api/facade.ts)新增 `FSheetTable.setCondition(column,filterInfo,context)`，公共Date也经过真实命令边界。

## Ant表单与候选

新[递归条件表单](../../packages/office-studio/src/components/spreadsheet/SheetTableConditionFields.vue)及[草稿服务](../../packages/office-studio/src/features/sheet-tables/sheet-table-condition-draft.ts)接入原[共用面板](../../packages/office-studio/src/components/spreadsheet/SheetDataPanel.vue)：

- 文本、数值、日期、逻辑组合均有真实类型/比较选择；数值区间、TopN项数、日期/时间、固定参考时间和增删嵌套条件直接生成typed规则。
- DatePicker使用 `value-format` 绑定日历文本；ISO输入覆盖1900兼容日、完整时间和时区，默认日历不能表达的既有值自动回到ISO草稿。依据本地[组件说明](../llm.md)的DatePicker Value Format与showTime接口。
- 所有可替换控件为 `antdv-next FormItem/Select/Input/InputNumber/DatePicker/Button`，使用既有Form和主题token。没有原生表单控件或独立输入桥。
- 候选仍只由其他列缩小，当前条件可切回值选择；加载列、重开面板和撤销重做按模型恢复嵌套条件、比较值、固定/当前参考时间。
- 无效ISO和未完成数字只留草稿，应用失败不覆盖模型/历史；组合输入期间允许字段继续接收文本，禁止类型/逻辑结构动作与提交。关闭或更换owner沿用上一批取消保护。

## 草稿与静态检查

新[条件契约](../../packages/office-studio/tests/sheet-table-condition.contract.test.mjs)14个声明：完整enum/别名、Date归一化、稀疏/循环/深度/UTF8预算、公开数字/文本转换、平均值/TopN/并列/源变化、1900/1904/负阈值/时区与高精度小数、全部16相对规则与Monday/YTD、全年月季条件、混合逻辑、无效草稿保留、单历史与撤销重开、公共Date输入、动态/固定时钟重应用和非法/过期参数拒绝。

既有[浏览器草稿](../../tests/browser/sheet-data-toolbar.spec.ts)本批新增3个声明：平均值/TopN表单和回显，嵌套AND/OR及撤销重做，ISO兼容日/无效草稿/IME提交保护。上一批18契约+4浏览器不重计本批。

本批最终只读检查10生产+2草稿共12段脚本、2模板、291处本地引用，以及本专项和上一批修订专项的25处本地链接/22条固定源码路径，语法、模板、引用、来源与空白检查无错误。固定菜单计数来自读取TS AST，没有启动上游。未执行任何业务测试、类型检查、前端构建、Rust/WASM检查、dev、浏览器、Office往返或性能基准。所有14+3个新增声明均未运行。

## 未完成或未验收

1. 本批提供真实条件求值/编辑链路，不能据此验收整个SHEET-11/18。表列结构的左插、右插、删除3动作已由后续[列命令批](SHEET-18-table-column-commands-2026-11-29.md)落盘；其他完整表设计/协作/权限、全部引用组合和运行验收目标保持。
2. 跨Worker/Rust的数值筛选、动态统计和大型文本/日期/逻辑筛选尚需完整批量协议与同数据集基准。当前TopN阈值算法和共享predicate不构成大数据性能达标或零拷贝证明。
3. 标准Office中动态条件、明确固定anchor、复杂逻辑、1904、伪日、显式null/缺v和高精度时间不一定有完全等价原生表达。主线保留typed规则并提供对应原生/当前成员映射和诊断；真实独立Office重开未验收。
4. 普通文本/数字读取忠实于本项目规范化领域值与来源marker；特殊公共布尔存储别名可能在输入归一化时已变为逻辑值，不能从本批合成草稿推断保留所有原始编码。全部Ant主题、焦点、Windows IME、两绘制后端和实际文件行为仍需统一运行验证。

[enum]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/types/enum.ts
[types]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/types/type.ts
[util]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/util.ts
[panel]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/SheetTableConditionPanel.tsx
[parent-panel]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/SheetTableFilterPanel.tsx
[condition]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/filter-util/condition.ts
[model]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/table-filter.ts
[number]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/filter-util/number-filter-util.ts
[topn]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/filter-util/top-n.ts
[date]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/models/filter-util/date-filter-util.ts
