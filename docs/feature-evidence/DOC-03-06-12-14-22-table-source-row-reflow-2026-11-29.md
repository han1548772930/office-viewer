# DOC-03 / 06 / 12 / 14 / 22 表格完整源行的异宽续排

日期：2026-11-29。状态：**开发中、未验收**。续接[完整对象均衡批](DOC-03-07-12-14-22-continuous-object-balance-2026-11-29.md)，补后续栏完整源行重新测量，以及更早物理页已开始的表格在安全行边界恢复来源后的末片段均衡。没有新增 UI、顶部入口、领域字段、公共 Facade 或 Worker/WASM envelope。全部 65 组未验收，测试 / 类型 / 构建 / Rust/WASM / dev / 浏览器 / Office / 性能继续后置。

## 固定来源与选中差异

固定 Univer v1.6.0 提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`，只读 `E:\rust_test\univer`。本批实际读取 `packages/engine-render/src/components/docs/layout/block/table.ts`：

- `stepTableSkeletonsBuild`（约 592 行后）以 row index、column index、prepared cell pages 和 cell page heights 保存来源进度；不需要重分的行可复用当前测量，需拆分的单元格走原 cell 排版器。
- `getTableRowPageHeights`（约 895 行）、`canReusePrecomputedTableRow`（约 926 行）将 row cantSplit / exact 与真实剩余高度纳入分页，不用按钮或固定文字数代替表格布局。
- `getTableAvailableWidth`（约 1558 行）使用页面内容宽；`resolveTableForLayout`、`resolveTableLayoutColumns`（约 1562 / 1585 行）区分指定 / 百分比 / 缺省宽度，并可能复用 precomputed columns。这些事实不证明固定版在同一 table 的不同宽度后续节栏内已经重新测量。
- 上一批已核实的 `balanceFinalContinuousColumnSection` 仍以 line-only 为边界；本项目对象 / 源行重放属于独立扩展。

沿用既有表格与独立栏入口清点和命令注册，常驻 / 插件扩展 / 溢出 / 上下文入口增量均为 0。旧项目只在发布首 table fragment 前检查栏宽；发布后沿同一 `measurement` 的 y strip 继续平移，导致完整后续行仍采用首栏宽度和换行。当前均衡也会整体跳过更早页已有足迹的表格。本批按源行恢复进度，不把旧 CSS 高度当作新栏的来源游标。

## 生产实现与来源约束

| 文件 | 本批行为 |
| --- | --- |
| [document-table-reflow.ts](../../packages/office-studio/src/features/document/layout/document-table-reflow.ts)（新） | 内部 `DocumentTableContinuation { row, rowId }`；从真实 compact grid 计算无 rowSpan 穿越的安全源行边界；按测量 rowStarts 定位当前 / 下一边界并验证来源 ID |
| [document-table-layout.ts](../../packages/office-studio/src/features/document/layout/document-table-layout.ts) | 当前可用宽度或最大对象高度改变时，在安全源边界调用同一 `measureDocumentTable`；以相同行序重新取得 start；后续行 / 嵌套对象 / 重复表头使用当前测量；未完成的源行 / span 先完成原网格，再在同一物理栏剩余位置切换 |
| [document-column-balance-coverage.ts](../../packages/office-studio/src/features/document/layout/document-column-balance-coverage.ts) | 更早物理片段已有 table 足迹时，从当前首个非 repeat 的 root fragment 找稳定源行，要求 fragment 顶部与完整行顶部一致且无跨行 owner；然后请求该 source suffix 重放 |
| [document-block-layout.ts](../../packages/office-studio/src/features/document/layout/document-block-layout.ts) | continuation 仅作用于首个真实 table；已开始的表格不重复 spaceBefore / offsetY / 首块 keep 预检，进入后续完整结构子树时清除游标 |

行边界由原 grid 的 rowSpan 覆盖区间决定，不删除 compact cells，也不裁剪 / 克隆作者文本。差分计数与有序边界查找只处理派生数据；测量仍使用原表格、段落、字体、inline atom、note、字段与结构算法。指定 table columnWidths 的尺寸保持原作者值；流栏变化不会把固定表格自动缩成栏宽。exact / atLeast、allowSplit、cell margin、垂直对齐与嵌套目标仍来自同一模型。

跨宽度时若 source start 正处于已拆分行或未闭合 rowSpan，本批继续原 strip 的完整行 / 对象保护，直到下一安全边界；同一物理栏可能先完成旧网格片段，再以新网格布局后续完整行。该行为保留来源但不代表已拆开的同一行能够以新宽度重新换行。每个物理 frame 至多追加一次派生表头，并在确认正文 cut 能推进后才发布，避免失败试排留下只有表头的派生片段。

连续节尾片段复用上一批的完整覆盖核对与原子几何 / flow 提交。已完成的更早物理页不替换，当前页的 source row / cell / target 地址不重编号，重放仍保留 UTF-16 范围；重复表头属于派生显示。内部游标不保存到 JSON / DOCX，不产生内容 mutation 或历史。内部 `LayoutTableFragment.sourceStart/sourceEnd` 仍描述该次测量的几何 strip，不是跨不同宽度测量的稳定源游标。

## 草稿、样本与计数

| 文件 | 本批新增声明 / 展开 | 真实关注点 |
| --- | ---: | --- |
| [document-table-column-reflow.contract.test.mjs](../../packages/office-studio/tests/document-table-column-reflow.contract.test.mjs)（新） | 13 / 17 | 宽窄双向、固定网格、exact / atLeast、重复表头与正文原子、嵌套表目标、已拆行完成后同栏切换、跨行合并闭合、源游标与 spacing、三类非法游标、跨更早页源后缀均衡、暂不支持的已拆末行保原、note floor、中文 / emoji caret |
| [document-section-layout.browser.test.mjs](../../packages/office-studio/tests/document-section-layout.browser.test.mjs) | 2 / 3（文件 35 / 41） | classic / grid 中实际挂载 Canvas、末页 cell 点击、Ant 文字输入、单条历史、撤销重做、内部保存重开；真实 WASM DOCX export → parser 重开 |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 2 / 2（文件 29） | 共用快照写出 10 个真实 native table row 与异宽节几何；外部修改真实 XML 的 cell 文字后读取当前来源 |
| [unequal-table-row-continuation.office.json](../../tests/fixtures/docs/unequal-table-row-continuation.office.json)（新） | 领域样本 | 80 / 200 两栏、20 间距、10 行真实可编辑表格、下一 continuous 单栏；浏览器与 Rust include_str 共用 |

本批新增 **17 声明 / 22 展开，运行 0**；续接前九批 151 / 182，累计 **168 声明 / 204 展开，运行 0**。浏览器输入 / 历史 / 保存及真实 writer / parser 草稿均未运行，不把同源文件重开草稿冒称为 Word 等独立应用验收。

只读静态覆盖本批 10 文件：4 个生产 TS、2 份 JS 草稿、1 个 Rust 草稿、1 份 JSON、2 份专项文档。6 个 TS / mjs、1 段解码后的浏览器内嵌模块语法通过，64 处本地 import / export 存在；Rust 只通过 `rustfmt --edition 2024 --emit stdout --config skip_children=true` 解析到空输出端。JSON 语法通过，45 个 ID 唯一、10 个源行，80 + 20 + 200 = 300 与正文宽 300 一致。24 个文档本地链接、1 个 Rust include_str 样本路径及既有测试模块注册存在；新读的上游 table.ts 与固定提交无差异。文本和 `git diff --check` 通过，仅既有 LF / CRLF 提示。上述为静态核对，不执行产品代码、类型检查或测试。

## 真实剩余缺口

- 已拆开的单行 / cell 或跨行合并 owner 在新栏宽内按各 cell 的精确源后缀重排尚未实现；它们继续原网格直到安全边界，不能当作全量异宽 table 续排完成。
- 当前物理片段首行本身已拆分、合并穿过首边界时，仍不进入 source replay 均衡。跨更早页容器 / Columns 的独立子流续排协议仍待开发；本批只补安全 table 源行。
- 复杂垂直对齐、exact 裁剪、浮动对象 / nested group、跨页 note fixed-point、字段 / RTL / shaping、真实 IME / 主题 / 焦点、双后端仍需统一验收。
- Office writer 的真实物理分页后逐栏投影、独立应用外部编辑 / 重开及复杂原生表格源保真继续有缺口；复用现有 Office 链不证明这些能力完整。
- 当前宽度变化会重新测量整个来源表后定位源行；大表成本、Worker / Rust/WASM 迁移、耗时 / 长任务 / 传输 / 复制 / 内存和全局最优均衡均无本批实测，不声称优化达标。

完整 Sheets / Docs / Pro 范围保持，未覆盖场景和后置运行验证继续推进。
