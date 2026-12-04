# SHEET-02 文本分列

状态：真实模型/命令及 Facade 接线在实现中，契约草稿未运行，**未验收**。不以本专题、公开方法数量或同步路径代替完整 Sheets/Pro 目标。固定参考版本为 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。

固定来源：

- [FRange.splitTextToColumns](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/facade/f-range.ts#L2462)：三个可选参数依次为 `treatMultipleDelimitersAsOne`、`delimiter`、`customDelimiter`，返回 void；同步执行 `sheet.command.split-text-to-columns`。
- [split-range-text.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/basics/split-range-text.ts)：`Tab=1/Comma=2/Semicolon=4/Space=8/Custom=16` 位掩码；自动识别统计含某分隔符的行数，平局按 Tab、Comma、Semicolon、Space，空间计数使用 trim 后文本，无命中默认 Tab。public rich body 优先并仅去掉最后的 CRLF。Custom 要求一个 UTF-16 code unit。
- [split-text-to-columns.command.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/commands/split-text-to-columns.command.ts)：单列源，输出相邻列，清除拆出单元格的正文/公式/共享公式/custom，保留目标样式，统一 undo/redo；容量不足时有插列 mutation。
- [simple-command-handlers.spec.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/commands/commands/__tests__/simple-command-handlers.spec.ts#L656)：含 B 列源、越界扩列、值 mutation 和历史顺序的固定样例。

本地实现位于 [sheet-text-to-columns.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-text-to-columns.ts) 与 [sheet-text-to-columns-commands.ts](../../packages/office-studio/src/api/sheet-text-to-columns-commands.ts)。该组新增 Ribbon 常驻、插件、溢出和上下文根入口均为 0；本次跟踪的是固定 Facade API 和命令，不将 Microsoft 365 专有 Data 向导加入 fixed OSS 根节点计数。完整 UI 入口仍以顶部清单和后续真实工作台链路为准。

`planSheetTextToColumns` 独立于 Vue/Pinia/DOM，按 canonical 稀疏存储收集源文本，不为整列的空白行分配稠密矩阵。组合分隔符先转 UTF-16 字符类转义，正确处理 `]`、反斜线、换行等自定义字符；连续分隔符合并仅在显式开启时执行，不额外引入 CSV 引号解析或分隔字段类型猜测。结果保留字符串及中间空字段，未知分隔符位、非法布尔参数、多列源和超出 Excel 列上限在写入前拒绝。

规划先授权完整源范围，再授权实际输出矩形及将被覆盖的 spill anchor 相关 footprint。输出矩形包含选定起始行到最后实际文本行，不把最后行的相对索引当作绝对行号。任何目标 merge 均拒绝；部分 spill 子格通过统一内容编辑检查拒绝。`applySheetTextToColumns` 在单一候选中准备全部输出与 padding 清空后写入，保留各目标格样式、无关来源以及未拆分源单元格的完整 author model。真正拆分的格清除 rich body、richText、公式、共享公式 ID、custom、公式/原生缓存和过期 table value 来源；同范围其他输出只清对应内容，最后实际文本行之后保持不变。

命令的 DTO parser 在任何观察者签名遍历前使用 own descriptor 验证已知参数和范围，不调用 getter，拒绝对象/函数冒充数值或嵌套范围类型。命令共用 owner/history/revision/current-user 查询守卫，提交前复查完整目标读写权限与输入签名，统一 `commitWorkbook` 完成撤销重做、dirty 与持久状态；STOP 数据验证使整个候选失败。内容事件使用发布后的 workbook/revision/history 身份检查，观察者切换目标后不继续投递陈旧事件。No-op 和无文本源没有额外内容历史。

已知固定源码边界及本地实现差异：

| 固定代码可观察问题 | 本地选择 | 验收边界 |
| --- | --- | --- |
| `maxLength` 是数组长度，但目标 `endColumn = startColumn + maxLength` 多写一列 | 精确写到 `startColumn+width-1`，不改多余相邻格 | 模型草稿覆盖，尚无浏览器/Office 样本证据 |
| `lastRow` 是相对源起点索引，命令直接用作绝对目标行 | 使用实际最大文本行号，非零起始行正常输出 | 同上 |
| 未拆分源格的保留条件使用 `j===0` | 对任意源列的第一段，只有一段时保留完整源 cell | 同上；这是本地数据保留契约，未宣称已验证 Office 全部输入类型 |
| capacity 插入从旧 `maxColumn-1` 开始，可能搬动已有末列 | 只增大容量至实际输出末列，保持原列索引、宽度、引用和资源位置 | 输出区域会覆盖邻格，这是固定 API 的真实写入行为；没有借容量增长做无关轴移动 |
| 非文本源得到 undefined，固定矩形赋值可能清掉数值/布尔源格 | 未拆分/非文本源格保留，右侧既有输出 padding 按实际目标清空 | 明确差异，需 Office 样本统一核实 |

当前同步实现有 250,000 个输出/实际写入格和 64 MiB 文本输入预算；split 使用 `limit` 在超列数或超预算前停止收集结果，不先分配百万字段数组。整列但稀疏小结果可沿同一路径执行。**更大真实结果的 Worker/Rust/WASM 分派尚未接入，是开发缺口，预算拒绝不能作为完整大表交付。** 该批没有性能测量，不能声称已优化、已零拷贝或已达标；读取/候选克隆仍使用现有 JavaScript 模型。

[契约草稿](../../packages/office-studio/tests/sheet-text-to-columns.contract.test.js) 新增 11 个声明：固定 mask/按行计数和平局顺序、多个/自定义分隔符与连续合并、富文本正文来源、非零坐标和精确宽度、来源失效与目标样式、保留单段/数值源、稀疏整列读写范围、merge/ACL/spill 原子失败、取消/超列数/巨大字段数限制、getter 零调用、Facade/命令/撤销重做/重开/no-op/BeforeCommandExecute 取消/STOP 验证。它们是待执行草稿，没有以声明数推导覆盖率。

静态收尾：3 个新脚本解析及 17 个相对引用检查通过，11 个测试声明可解析；测试、类型检查、构建、dev、浏览器、Rust/WASM、Office 往返与基准均未执行。主任务持有 Facade/Enum/index 和 OfficeStudio 命令注册及 observer preflight；完整 UI、超同步预算计算链路、全部样本与运行验收仍需继续推进。
