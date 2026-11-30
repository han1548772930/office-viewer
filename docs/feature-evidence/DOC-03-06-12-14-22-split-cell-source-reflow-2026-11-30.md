# Docs 跨栏已拆行、合并格和最终页源后缀重排

日期：2026-11-30。状态：实现及草稿已落盘，未验收。

沿用固定 `univer@eaf4cfa04fabdbcfc922c692f3450459f8a29546` 的 `packages/engine-render/src/components/docs/layout/block/table.ts`、`layout/model/page.ts` 和 `layout/block/column.ts`，核对其行、格页构建状态、完整行分页及列切换职责。本项目继续以真实模型段落和原始 UTF-16 地址重测，未复制上游内部 skeleton。此项不增加 Ribbon、菜单、Facade 或持久字段。

原先已开始的行及跨行合并 owner 必须继续使用旧栏宽，直到完整行边界。现在 `documentTableSourceContinuation` 保存每个单元格已完成的块、段落原始偏移及物理行序号、已开始的装饰容器和嵌套表游标。宽度或可用对象高度改变时，同一个测量器只排未放置的源后缀。跨格各自保留位置，续段不重复列表标记、首行缩进和段前间距，quote/code/callout 续片不重复顶部装饰间距。完成的对象和段落被略过，尚未开始的后续段落保留原间距。行、列、表、段落 ID 和紧凑合并 owner 保持原模型身份；不会创建第二套可编辑模型。

`document-table-measurement.ts` 按实际已消耗高度计算 exact/atLeast 行的剩余几何，并按尚未完成的行承担合并格约束。页片携带瞬时 source cursor，连续节最终页均衡可重新执行已经拆开的行，而不修改较早物理页。重复表头仍使用当前栏宽的完整头行测量，原脚注页面下限继续作用于剩余引用。编辑、命中、输入桥、打印均消费相同 `LayoutLine` 和单元格地址。

长段落和多层容器的实际测量改为 generator，表格调用 `measureDocumentBlockCollectionSteps`，并传播段落、绕图行与嵌套表的真实进度。同步调用者通过 `completeDocumentLayout` 消耗同一迭代器；浏览器协作调度可在格内源文字批次间让出并检查取消，不再必须等完整大格结束。未以此声明性能达标或 Rust/WASM 布局迁移完成。

实现文件：

- [源游标](../../packages/office-studio/src/features/document/layout/document-block-continuation.ts)
- [格内测量](../../packages/office-studio/src/features/document/layout/document-block-measurement.ts)
- [原始段落与绕图行](../../packages/office-studio/src/features/document/layout/document-paragraph-layout.ts)
- [表格测量](../../packages/office-studio/src/features/document/layout/document-table-measurement.ts)
- [游标采集](../../packages/office-studio/src/features/document/layout/document-table-reflow.ts)
- [分页](../../packages/office-studio/src/features/document/layout/document-table-layout.ts)
- [最终页均衡](../../packages/office-studio/src/features/document/layout/document-column-balance-coverage.ts)

已追加/修订[异宽表格契约草稿](../../packages/office-studio/tests/document-table-column-reflow.contract.test.mjs)，覆盖窄到宽、宽到窄、Unicode 续排、独立段落、合并格、最终页 source cursor 及模型不变；[进度草稿](../../packages/office-studio/tests/document-statistics.contract.test.mjs)覆盖一个固定宽度单元格内长引用容器的真实取消点。尚未执行运行测试、类型检查、构建、浏览器、Office 独立重开或性能基准。复杂浮动对象、exact 行裁剪、混合跨页嵌套容器、双向/shaping、脚注迭代和重复表头的组合仍须在统一阶段实际核对，全部组保持未验收。
