# Docs 非等宽栏、连续节均衡与跨栏表格重排

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [Docs 跨栏已拆行、合并格和最终页源后缀重排](#doc-03-06-12-14-22-split-cell-source-reflow-2026-11-30)
- [DOC-03 / 06 / 12 / 14 / 22 表格完整源行的异宽续排](#doc-03-06-12-14-22-table-source-row-reflow-2026-11-29)
- [DOC-03 / 07 / 12 / 14 / 22 连续节完整对象均衡](#doc-03-07-12-14-22-continuous-object-balance-2026-11-29)
- [DOC-03 / 12 / 14 / 22 非等宽连续节均衡与旧来源迁移](#doc-03-12-14-22-column-balance-source-migration-2026-11-29)
- [DOC-03 / 12 / 22 非等宽节栏与原生缺省间距](#doc-03-12-22-explicit-section-columns-2026-11-29)

<a id="doc-03-06-12-14-22-split-cell-source-reflow-2026-11-30"></a>

<a id="doc-03-06-12-14-22-split-cell-source-reflow-2026-11-30--docs-跨栏已拆行合并格和最终页源后缀重排"></a>

## Docs 跨栏已拆行、合并格和最终页源后缀重排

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

已追加/修订[异宽表格契约草稿](../../packages/office-studio/tests/document-table-column-reflow.contract.test.js)，覆盖窄到宽、宽到窄、Unicode 续排、独立段落、合并格、最终页 source cursor 及模型不变；[进度草稿](../../packages/office-studio/tests/document-statistics.contract.test.js)覆盖一个固定宽度单元格内长引用容器的真实取消点。尚未执行运行测试、类型检查、构建、浏览器、Office 独立重开或性能基准。复杂浮动对象、exact 行裁剪、混合跨页嵌套容器、双向/shaping、脚注迭代和重复表头的组合仍须在统一阶段实际核对，全部组保持未验收。

---

<a id="doc-03-06-12-14-22-table-source-row-reflow-2026-11-29"></a>

<a id="doc-03-06-12-14-22-table-source-row-reflow-2026-11-29--doc-03--06--12--14--22-表格完整源行的异宽续排"></a>

## DOC-03 / 06 / 12 / 14 / 22 表格完整源行的异宽续排

日期：2026-11-29。状态：**开发中、未验收**。续接[完整对象均衡批](DOC-03-columns-pagination.md#doc-03-07-12-14-22-continuous-object-balance-2026-11-29)，补后续栏完整源行重新测量，以及更早物理页已开始的表格在安全行边界恢复来源后的末片段均衡。没有新增 UI、顶部入口、领域字段、公共 Facade 或 Worker/WASM envelope。全部 65 组未验收，测试 / 类型 / 构建 / Rust/WASM / dev / 浏览器 / Office / 性能继续后置。

<a id="doc-03-06-12-14-22-table-source-row-reflow-2026-11-29--固定来源与选中差异"></a>

### 固定来源与选中差异

固定 Univer v1.6.0 提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`，只读 `E:\rust_test\univer`。本批实际读取 `packages/engine-render/src/components/docs/layout/block/table.ts`：

- `stepTableSkeletonsBuild`（约 592 行后）以 row index、column index、prepared cell pages 和 cell page heights 保存来源进度；不需要重分的行可复用当前测量，需拆分的单元格走原 cell 排版器。
- `getTableRowPageHeights`（约 895 行）、`canReusePrecomputedTableRow`（约 926 行）将 row cantSplit / exact 与真实剩余高度纳入分页，不用按钮或固定文字数代替表格布局。
- `getTableAvailableWidth`（约 1558 行）使用页面内容宽；`resolveTableForLayout`、`resolveTableLayoutColumns`（约 1562 / 1585 行）区分指定 / 百分比 / 缺省宽度，并可能复用 precomputed columns。这些事实不证明固定版在同一 table 的不同宽度后续节栏内已经重新测量。
- 上一批已核实的 `balanceFinalContinuousColumnSection` 仍以 line-only 为边界；本项目对象 / 源行重放属于独立扩展。

沿用既有表格与独立栏入口清点和命令注册，常驻 / 插件扩展 / 溢出 / 上下文入口增量均为 0。旧项目只在发布首 table fragment 前检查栏宽；发布后沿同一 `measurement` 的 y strip 继续平移，导致完整后续行仍采用首栏宽度和换行。当前均衡也会整体跳过更早页已有足迹的表格。本批按源行恢复进度，不把旧 CSS 高度当作新栏的来源游标。

<a id="doc-03-06-12-14-22-table-source-row-reflow-2026-11-29--生产实现与来源约束"></a>

### 生产实现与来源约束

| 文件 | 本批行为 |
| --- | --- |
| [document-table-reflow.ts](../../packages/office-studio/src/features/document/layout/document-table-reflow.ts)（新） | 内部 `DocumentTableContinuation { row, rowId }`；从真实 compact grid 计算无 rowSpan 穿越的安全源行边界；按测量 rowStarts 定位当前 / 下一边界并验证来源 ID |
| [document-table-layout.ts](../../packages/office-studio/src/features/document/layout/document-table-layout.ts) | 当前可用宽度或最大对象高度改变时，在安全源边界调用同一 `measureDocumentTable`；以相同行序重新取得 start；后续行 / 嵌套对象 / 重复表头使用当前测量；未完成的源行 / span 先完成原网格，再在同一物理栏剩余位置切换 |
| [document-column-balance-coverage.ts](../../packages/office-studio/src/features/document/layout/document-column-balance-coverage.ts) | 更早物理片段已有 table 足迹时，从当前首个非 repeat 的 root fragment 找稳定源行，要求 fragment 顶部与完整行顶部一致且无跨行 owner；然后请求该 source suffix 重放 |
| [document-block-layout.ts](../../packages/office-studio/src/features/document/layout/document-block-layout.ts) | continuation 仅作用于首个真实 table；已开始的表格不重复 spaceBefore / offsetY / 首块 keep 预检，进入后续完整结构子树时清除游标 |

行边界由原 grid 的 rowSpan 覆盖区间决定，不删除 compact cells，也不裁剪 / 克隆作者文本。差分计数与有序边界查找只处理派生数据；测量仍使用原表格、段落、字体、inline atom、note、字段与结构算法。指定 table columnWidths 的尺寸保持原作者值；流栏变化不会把固定表格自动缩成栏宽。exact / atLeast、allowSplit、cell margin、垂直对齐与嵌套目标仍来自同一模型。

跨宽度时若 source start 正处于已拆分行或未闭合 rowSpan，本批继续原 strip 的完整行 / 对象保护，直到下一安全边界；同一物理栏可能先完成旧网格片段，再以新网格布局后续完整行。该行为保留来源但不代表已拆开的同一行能够以新宽度重新换行。每个物理 frame 至多追加一次派生表头，并在确认正文 cut 能推进后才发布，避免失败试排留下只有表头的派生片段。

连续节尾片段复用上一批的完整覆盖核对与原子几何 / flow 提交。已完成的更早物理页不替换，当前页的 source row / cell / target 地址不重编号，重放仍保留 UTF-16 范围；重复表头属于派生显示。内部游标不保存到 JSON / DOCX，不产生内容 mutation 或历史。内部 `LayoutTableFragment.sourceStart/sourceEnd` 仍描述该次测量的几何 strip，不是跨不同宽度测量的稳定源游标。

<a id="doc-03-06-12-14-22-table-source-row-reflow-2026-11-29--草稿样本与计数"></a>

### 草稿、样本与计数

| 文件 | 本批新增声明 / 展开 | 真实关注点 |
| --- | ---: | --- |
| [document-table-column-reflow.contract.test.js](../../packages/office-studio/tests/document-table-column-reflow.contract.test.js)（新） | 13 / 17 | 宽窄双向、固定网格、exact / atLeast、重复表头与正文原子、嵌套表目标、已拆行完成后同栏切换、跨行合并闭合、源游标与 spacing、三类非法游标、跨更早页源后缀均衡、暂不支持的已拆末行保原、note floor、中文 / emoji caret |
| [document-section-layout.browser.test.js](../../packages/office-studio/tests/document-section-layout.browser.test.js) | 2 / 3（文件 35 / 41） | classic / grid 中实际挂载 Canvas、末页 cell 点击、Ant 文字输入、单条历史、撤销重做、内部保存重开；真实 WASM DOCX export → parser 重开 |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 2 / 2（文件 29） | 共用快照写出 10 个真实 native table row 与异宽节几何；外部修改真实 XML 的 cell 文字后读取当前来源 |
| [unequal-table-row-continuation.office.json](../../tests/fixtures/docs/unequal-table-row-continuation.office.json)（新） | 领域样本 | 80 / 200 两栏、20 间距、10 行真实可编辑表格、下一 continuous 单栏；浏览器与 Rust include_str 共用 |

本批新增 **17 声明 / 22 展开，运行 0**；续接前九批 151 / 182，累计 **168 声明 / 204 展开，运行 0**。浏览器输入 / 历史 / 保存及真实 writer / parser 草稿均未运行，不把同源文件重开草稿冒称为 Word 等独立应用验收。

只读静态覆盖本批 10 文件：4 个生产 TS、2 份 JS 草稿、1 个 Rust 草稿、1 份 JSON、2 份专项文档。6 个 TS / mjs、1 段解码后的浏览器内嵌模块语法通过，64 处本地 import / export 存在；Rust 只通过 `rustfmt --edition 2024 --emit stdout --config skip_children=true` 解析到空输出端。JSON 语法通过，45 个 ID 唯一、10 个源行，80 + 20 + 200 = 300 与正文宽 300 一致。24 个文档本地链接、1 个 Rust include_str 样本路径及既有测试模块注册存在；新读的上游 table.ts 与固定提交无差异。文本和 `git diff --check` 通过，仅既有 LF / CRLF 提示。上述为静态核对，不执行产品代码、类型检查或测试。

<a id="doc-03-06-12-14-22-table-source-row-reflow-2026-11-29--真实剩余缺口"></a>

### 真实剩余缺口

- 已拆开的单行 / cell 或跨行合并 owner 在新栏宽内按各 cell 的精确源后缀重排尚未实现；它们继续原网格直到安全边界，不能当作全量异宽 table 续排完成。
- 当前物理片段首行本身已拆分、合并穿过首边界时，仍不进入 source replay 均衡。跨更早页容器 / Columns 的独立子流续排协议仍待开发；本批只补安全 table 源行。
- 复杂垂直对齐、exact 裁剪、浮动对象 / nested group、跨页 note fixed-point、字段 / RTL / shaping、真实 IME / 主题 / 焦点、双后端仍需统一验收。
- Office writer 的真实物理分页后逐栏投影、独立应用外部编辑 / 重开及复杂原生表格源保真继续有缺口；复用现有 Office 链不证明这些能力完整。
- 当前宽度变化会重新测量整个来源表后定位源行；大表成本、Worker / Rust/WASM 迁移、耗时 / 长任务 / 传输 / 复制 / 内存和全局最优均衡均无本批实测，不声称优化达标。

完整 Sheets / Docs / Pro 范围保持，未覆盖场景和后置运行验证继续推进。

---

<a id="doc-03-07-12-14-22-continuous-object-balance-2026-11-29"></a>

<a id="doc-03-07-12-14-22-continuous-object-balance-2026-11-29--doc-03--07--12--14--22-连续节完整对象均衡"></a>

## DOC-03 / 07 / 12 / 14 / 22 连续节完整对象均衡

日期：2026-11-29。状态：**开发中、未验收**。续接[源后缀均衡批](DOC-03-columns-pagination.md#doc-03-12-14-22-column-balance-source-migration-2026-11-29)，将当前物理片段内的完整图片、表格、Quote / Code / Columns 与分隔对象接入同源排版重放。没有新增顶部入口、持久领域字段、公共 Facade、Worker/WASM envelope 或依赖；所有 65 个功能组继续未验收。测试、类型、前端/Rust/WASM 构建、dev、浏览器、Office 与性能全部后置。

后续[表格完整源行异宽续排批](DOC-03-columns-pagination.md#doc-03-06-12-14-22-table-source-row-reflow-2026-11-29)已补当前安全源行的后续栏重测，并允许更早物理页开始的表格在完整非跨 span 行边界恢复来源后参与末片段均衡。下文“无源续排协议 / 后续栏沿首次测量”保留为本批历史；已拆单行、跨首边界合并与跨页容器续排仍未完成，详见续批。

<a id="doc-03-07-12-14-22-continuous-object-balance-2026-11-29--固定来源与真实差异"></a>

### 固定来源与真实差异

固定 Univer v1.6.0 提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`，只读仓库 `E:\rust_test\univer`。本批沿用既有入口清点；[结构入口证据](DOC-13-14-16-17-blocks.md#doc-13-14-16-17-structured-blocks)已记录 `docs-column-ui.menu.column` 的 paragraph context 入口及 `doc.command.menu-insert-column-group` → `doc.command.insert-column-group`。本批是布局闭环扩展，常驻、扩展、溢出和上下文根入口增量均为 0，不用对象数量或草稿计数证明完整功能完成。

| 上游路径 / 符号 | 已核实事实和本项目选择 |
| --- | --- |
| `packages/engine-render/src/components/docs/layout/doc-skeleton.ts:274` / `balanceFinalContinuousColumnSection` | 固定版以等宽、纯 line 搬移为边界，明确跳过表、column group 和 drawing，因为需要完整重排。本项目扩展为源对象重放，不宣称上游已经支持对象均衡 |
| 同文件 `:4888`、`:5722` 附近触发分支 | 沿用下一节 continuous 且栏几何变化的触发语义，末栏已满或显式 columnBreak 继续保留原作者布局 |
| `packages/core/src/types/interfaces/i-document-data.ts` / `ICustomColumnGroup`、`IColumnGroup` | 栏组拥有稳定 ID、独立子内容、比例 / 最小宽度、间距及 fixed / auto、stack / shrink 等作者配置；不把节级栏替代为块级栏组 |
| `packages/engine-render/src/components/docs/layout/block/column.ts` / `createColumnGroupSkeleton` | 栏组使用当前宿主宽度，默认 minHeight 72、horizontalPadding 8；子栏具有独立流并以整体块高度参与父流。本项目继续调用已有结构布局 |

Microsoft Word 的[连续分节说明](https://support.microsoft.com/en-us/word/insert-a-section-break)及[按节更改布局说明](https://support.microsoft.com/en-us/word/use-section-breaks-to-change-the-layout-or-formatting-in-one-section-of-your-word-document)支持同页更改列数的产品语义；[段落分页规则](https://support.microsoft.com/en-us/word/line-and-page-breaks)对应保留段落、行的约束。这些公开行为不构成本项目对象均衡、Office 重开或像素布局的验收证据，也不推断 Word 的内部均衡算法。

旧项目实现对当前页任何图片 / 容器、当前片段任何 cell / divider / tableFragment、含 inline image 的段落及非文本源块直接退出；只提交 lines / headings。本批移除这些对象类别的整体排除，但仍要求能从当前物理片段恢复完整源对象或准确段落后缀。缺少续排协议时保留普通布局，完整目标继续登记。

<a id="doc-03-07-12-14-22-continuous-object-balance-2026-11-29--生产链路与内部边界"></a>

### 生产链路与内部边界

| 文件 | 本批职责 |
| --- | --- |
| [document-column-balance-coverage.ts](../../packages/office-studio/src/features/document/layout/document-column-balance-coverage.ts)（新） | 收集当前片段；将子块、表格行 / 格与内联图锚点回溯到 top-level 源 owner；选择最早完整对象或段落 UTF-16 后缀；核对 source / object 覆盖 |
| [document-column-balance.ts](../../packages/office-studio/src/features/document/layout/document-column-balance.ts) | 调用同一 append 回调试排，保存最佳实际 layout 和 flow；一次替换 lines、cells、images、dividers、tableFragments、containers、headings，并恢复当前 section / fragment 归属 |
| [document-section-flow.ts](../../packages/office-studio/src/features/document/layout/document-section-flow.ts) | 派生 `sectionFrame` 与物理 `page.content` 分开；按对象 owner 替换环绕障碍并保留其它对象；提交最佳障碍供下一 continuous 节使用；独立栏 fork 继承真实节与 note reference floors |
| [document-block-layout.ts](../../packages/office-studio/src/features/document/layout/document-block-layout.ts) | 仍走既有图片、表格和结构布局；图片障碍登记 owner；进入后续完整结构子树时清除首段 continuation；顶层 divider 携带源 owner |
| [document-paragraph-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-layout.ts) | 浮动 inline atom 的真实障碍关联图片 owner；原生 / 自定义 note 分隔线携带源段落 ID |
| [document-block-measurement.ts](../../packages/office-studio/src/features/document/layout/document-block-measurement.ts) | 相对表格 / 容器内容中的 divider 保留源 owner，便于覆盖核对与原子替换 |
| [document-layout-types.ts](../../packages/office-studio/src/features/document/layout/document-layout-types.ts) | `LayoutDivider.blockId?` 仅为派生来源地址；不进入领域快照和公共协议 |

回放请求 `DocumentColumnBalanceReplay { blocks, continuation? }` 仍是内部布局协议。`continuation` 保留源 offset / lineIndex，后续完整 Quote / Code / Columns 的首段不继承它。独立栏流继承 note reference page floor，父 frame 已含底部预留，不向 child 再扣一遍 reservation。

每次候选继续调用 `appendDocumentBlocks` → 既有段落 / 图片 / 表格 / 结构布局。对象若在新起始栏布局，会使用该栏真实宽度重新测量；没有搬移旧几何充当重排，也没有创建另一套权威对象布局。物理页与边距保持原坐标，试排只缩当前 section 可用高度，浮动图的 margin / percent 锚点不会随试排高度改变。当前待重排图片的旧障碍排除后由正常排版重新登记，更早节或其它图片的障碍继续带入候选。

完整性核对按完整 `targetKey` 保留 source start / end、glyph UTF-16 范围、文字、字体、note 地址、inline image ID、LaTeX 存在和错误；重复表头与派生换行数量可以变化。图片保 ID / source / anchor / 样式和数量，cell / row / table 保来源和目标，divider / container 保 owner 与作者配置。尺寸、换行和片段数允许随实际栏宽改变；覆盖核对不能证明全部像素、裁剪或复杂表格没有溢出。丢失对象或 source 的候选不提交。

搜索沿用 16 次全区间采样和最多 20 次精化，只保留真实完成且当前最大使用高度下降的候选。试排越页抛专用内部异常；失败候选不发布几何或障碍。下一 continuous 节依据新高度和真实浮动障碍排版；更早物理页和其它节的对象不替换。均衡属于派生布局，不产生内容 mutation 或第二条历史。

<a id="doc-03-07-12-14-22-continuous-object-balance-2026-11-29--编辑持久化与未运行草稿"></a>

### 编辑、持久化与未运行草稿

复用既有图片 Facade / 命令 / 文档历史与内置保存链；浏览器草稿通过真实 Canvas 选择图像，再由 `FDocumentImage.setSize` 修改实际模型，检查一条历史、撤销 / 重做、保存 / 重开与重新排版。第二条链通过现有 Ant 文档输入桥在第二栏输入中文 / emoji，调整图片后调用真实 WASM writer → parser → 工作台重开，核对图片、表格内容、可编辑 Columns 与下一节位置。导出候选不得改 live model。所有草稿均未执行。

| 草稿 / 样本 | 本批新增声明 / 展开 | 场景 |
| --- | ---: | --- |
| [document-column-balance-objects.contract.test.js](../../packages/office-studio/tests/document-column-balance-objects.contract.test.js)（新） | 13 / 18 | 首对象是图片、inline atom、浮动 wrap 片段及下一节障碍、表格 / cell 目标、三类完整容器与嵌套图、divider、末页段落后缀不泄漏到子树、更早节障碍、四类缺对象拒绝、物理锚点、note floor、真实脚注 / 光标 |
| [document-column-balance.contract.test.js](../../packages/office-studio/tests/document-column-balance.contract.test.js) | 0 / 0（文件 13 / 13） | 原表 / 结构整体跳过断言改为真实重排与来源完整；不重复计算历史声明 |
| [document-section-layout.browser.test.js](../../packages/office-studio/tests/document-section-layout.browser.test.js) | 2 / 3（文件 33 / 38） | classic / grid 的真实 Canvas 图片选择 / 尺寸 / 单历史 / 内部重开；Ant 输入与真实 Office 写出重读 |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 2 / 2（文件 27） | 真实 DOCX 节栏、图片、table、editable column source；外部改真实 XML 后读取当前图替代文本 / 栏内容 |
| [continuous-object-columns.office.json](../../tests/fixtures/docs/continuous-object-columns.office.json)（新） | 样本，非测试 | 浏览器共用可编辑领域快照：100 / 240 两栏、20 间距、两图、一张表、一组独立栏、continuous 单栏后继节 |

本批合计 **17 声明 / 23 展开，运行 0**；续接前八批 134 / 159 后，累计 **151 声明 / 182 展开，运行 0**。声明、参数展开、样本和功能完成数分别统计。新增图片 / 对象草稿不会增加常规 Ribbon 根数量或任何验收完成数。

最终只读静态覆盖本批 14 文件：7 个生产 TS、3 份 JS 草稿、1 个 Rust 草稿、1 个 JSON 样本、2 份专项文档。10 个 TS / mjs 与 1 段解码后的浏览器内嵌模块语法解析通过；107 处本地 import / export 存在。Rust 仅执行 `rustfmt --edition 2024 --emit stdout --config skip_children=true` 解析到空输出接收端，未改文件、未编译或运行；既有 `document_content_controls.rs` 的 `cfg(test)` / path 注册存在。JSON 语法通过，20 个 ID 唯一，10 块 / 5 个 run，逐栏宽度及 padding 总计 360，与物理正文宽度 360 一致。两份文档的 28 个本地链接、3 个固定上游路径存在；这 3 个来源文件与固定提交无差异。文本及 `git diff --check` 通过，仅既有 LF / CRLF 提示；静态检查不能替代运行验收。

<a id="doc-03-07-12-14-22-continuous-object-balance-2026-11-29--真实剩余缺口"></a>

### 真实剩余缺口

- 已在更早物理页 / 片段开始的 table / container 缺少源续排协议；本批不能重放完整对象后丢掉旧片段，因此保留普通布局。这仍是待开发能力。
- 同一张表跨不同宽度后续栏时，现有 table measurement 继续沿用首次测量。本批保证新起始栏重测，未完成所有后续片段的异宽重新测量。
- 跨独立栏组 / 多片段的复杂浮动避让、跨页 cell、note fixed-point、字段 / RTL 与 shaping、裁剪 / 层级、复杂 keep 链、主题 / 焦点 / 真实 IME、WebGPU / Canvas2D 均待真实验收。完整源图之前已锚定的跨页段落浮动图也需继续核对续排。
- Word 等独立应用重开、本项目实际 Office / 内部保存闭环和所有草稿均未执行；writer 的物理分页后逐栏投影和复杂 Office 行为继续推进。
- 16 + 20 有界试排不保证离散约束下全局最优。大任务 Worker / Rust/WASM 路径、端到端耗时、帧时间、主线程长任务、传输 / 复制和内存无本批实测，不声称已优化或达标。

这些缺口不改变完整 Sheets / Docs / Pro 目标，本批生产改动与测试草稿均保持未验收。

---

<a id="doc-03-12-14-22-column-balance-source-migration-2026-11-29"></a>

<a id="doc-03-12-14-22-column-balance-source-migration-2026-11-29--doc-03--12--14--22-非等宽连续节均衡与旧来源迁移"></a>

## DOC-03 / 12 / 14 / 22 非等宽连续节均衡与旧来源迁移

日期：2026-11-29。状态：**开发中、未验收**。续接[非等宽节栏批](DOC-03-columns-pagination.md#doc-03-12-22-explicit-section-columns-2026-11-29)，本批实现派生布局重排和导出候选的受限迁移。没有新增顶部入口、领域字段、Worker/WASM envelope 或商业依赖；65 个功能组保持未验收。测试、类型、前端/Rust/WASM 构建、dev、浏览器、Office 和性能仍后置。

后续[完整对象均衡批](DOC-03-columns-pagination.md#doc-03-07-12-14-22-continuous-object-balance-2026-11-29)已将当前物理片段内的完整图片、表格、Quote / Code / Columns 和 divider 接入同源重排及原子几何 / 障碍提交。下文对象整体跳过描述保留为本批历史；跨更早页的对象续排、表后续异宽片段、复杂避让与全部真实验收仍有缺口，见续批，不由该链接推断完成。

<a id="doc-03-12-14-22-column-balance-source-migration-2026-11-29--固定源码与行为选择"></a>

### 固定源码与行为选择

固定 Univer v1.6.0 提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`，只读仓库 `E:\rust_test\univer`：

| 路径/符号 | 核实事实 |
| --- | --- |
| `packages/engine-render/src/components/docs/layout/doc-skeleton.ts:274` / `balanceFinalContinuousColumnSection` | 最后一个多栏片段且末栏未满时可均衡；注释明确跳过非等宽、表、column group 和绘图，因为它们需要重新布局 |
| 同文件 `:4888` 附近的增量完成分支 | 下一节为 continuous、当前栏定义存在且几何不同，才调用均衡 |
| 同文件 `:5722` 附近的全量分支 | 同一 continuous 与几何变化条件，不把文档结束或 nextPage 自动当均衡触发 |
| `packages/engine-render/src/components/docs/layout/__tests__/doc-skeleton.spec.ts:7121` 及后续 unchanged-geometry 用例 | 多栏尾页均衡后下一连续节跟在最大使用高度下；几何不变保持阅读顺序填栏 |
| `packages/engine-render/src/components/docs/layout/model/section.ts::_fitColumnProperties` | 实际逐栏拟合数学沿用前批，未创建第二栏宽算法 |

本项目保留触发语义，将异宽文本片段从“安全跳过”扩展为真正源文本重排；未把上游内部 line 搬移算法当成支持不同宽度的证据。表、现代结构块、图片与明确分页/栏分隔继续拥有真实布局边界，本批不宣称已实现它们的异宽均衡。

<a id="doc-03-12-14-22-column-balance-source-migration-2026-11-29--唯一布局引擎中的重排"></a>

### 唯一布局引擎中的重排

[document-column-balance.ts](../../packages/office-studio/src/features/document/layout/document-column-balance.ts) 只负责选择当前最后物理片段的源后缀、有界搜索候选高度和原子替换派生结果。每次试排回调仍走 [appendDocumentBlocks](../../packages/office-studio/src/features/document/layout/document-block-layout.ts) → [layoutDocumentParagraph](../../packages/office-studio/src/features/document/layout/document-paragraph-layout.ts) → 现有测量/换行/paragraph pagination；没有新建权威文本引擎，也不把按旧栏宽测量的 line 移到另一栏。

[DocumentSectionFlow](../../packages/office-studio/src/features/document/layout/document-section-flow.ts) 增加内部 `columnBalanceTrial(height)` / `commitColumnBalance(section)`、可选 `initialSectionId` 和专用越页异常。试排使用真实 owner、页号、section/page index、当前 x/width 和 note reference floors。列高缩成候选高度，但 keep/widow 的“真实整页是否能容纳”判断仍使用原物理内容高度。试排不能分配下一物理页，不能调用正文 endnote/注释副作用回调。

段落增加内部 continuation `{ offset, lineIndex }`；它保存当前页片段的原 UTF-16 起点和原段落行序。跨页后缀不重复 spaceBefore、首行缩进、列表 marker 或 heading；后续各栏仍按当前宽度重新度量。keepNext、keepLines、widowControl、note label/display、引用物理页下界、尾段 spaceAfter 继续走普通引擎。所有参数只属于派生布局，不写入内容快照或增加撤销记录。

搜索先作 16 个全区间高度试排，再作最多 20 次精化。不同宽度加 keep 约束的可行性可能不单调，因此先采样整个区间，并只保留真实完成、source offset/显示 glyph 序列完整且最大使用高度改善的候选；精化失败不提交猜测。若没有改善或约束不满足，保留原阅读顺序布局。该有界搜索不承诺找到所有离散约束下的全局最优均衡。

提交前核对当前真实栏 x/width。一次提交替换当前片段 lines/headings 并同步 flow 的 cursor、各栏 usedHeight、当前最大高度；更早物理页和其它 section 不改。后续 continuous 节依据新最大高度开始；表、浮动对象、重绘和页眉页脚没有被旧缓存代替。普通 notes fixed-point 外层继续重新检查引用页、标签和 bottom reservations；试排本身不写任何 note 正文。

明确跳过条件：非传统分页、少于两栏、明确 columnBreak、末栏已满、当前片段有表/分隔对象、当前物理页有绘图或现代结构、源后缀含非文本对象或明确 break。含 inline image 的段落仍走原对象布局。空段、硬换行、列表、heading 和普通文本并非仅按按钮名称算完成，均有对应草稿。

<a id="doc-03-12-14-22-column-balance-source-migration-2026-11-29--两个已知旧标志的受限迁移"></a>

### 两个已知旧标志的受限迁移

从原 Docs 子线程的本地日志实际找到旧 Rust 补丁语句，精确名字是 `explicitSectionColumnWidths`、`implicitSectionColumnGap`，并非根据相似名字推断。原始线程 `01a220e6-a94e-7592-8d58-0e8f78d77dea` 的补丁片段、日志 SHA256 和字面量保存在 [legacy-flags-2026-11-29.json](../../.research.local/docs-section-geometry/legacy-flags-2026-11-29.json)。其它标志一律继续拒绝。

[docx_section_legacy_geometry.rs](../../crates/office-writer/src/docx_section_legacy_geometry.rs) 在 `docx.rs::write` 的 owned JSON 候选上执行，先于统一 geometry Plan/结构投影。它逐节验证 source 版本和 marker 唯一映射，重新按 namespace 解析当前 `columnSource` 或保留 sectPr。继承在 sectPr 上的外来 namespace 复制到独立 cols capsule，保留未知属性；旧 Duke 的标准 `w` 继承作用域可恢复，未声明的外来 prefix 不猜命名空间。重复 cols、缺 explicit width、非法量值、Word 正文子节点与未知 flag 均拒绝。

当前领域有完整逐栏定义或当前 `columnSource` 时，它们代表当前作者意图，不由旧 metadata 覆盖。否则只有 absent 值、与当前原生值相同的值，或仍与旧 typed geometry baseline 相同的值可迁移；有歧义的后来等宽 count/gap 编辑继续拒绝。equal 模式保持 equal，explicit 模式恢复当前逐栏 native width/space，全局缺省 720 twips、单栏缺省 0；原始 source 仍保留。

所有节先准备成功后才把新 setup 和被证明已解决的旧 flag 变更写入候选。后续 Plan 继续验证；任何异常都不会改调用者快照或输出部分 ZIP。真实 DOCX 重开通过当前 parser 读取实际列值，不恢复旧历史标志。本均衡批落盘时迁移只在导出候选；后续[旧快照真实打开批](DOC-22-office-preservation.md#doc-03-22-legacy-snapshot-open-2026-11-29) 已将策略集中到 shared Rust，并接入异步创建与 `.office.json` 导入后再发布 Canvas，仍未验收。同步完整快照保持原 API，确需迁移的旧快照明确引导异步打开。

<a id="doc-03-12-14-22-column-balance-source-migration-2026-11-29--草稿和验证状态"></a>

### 草稿和验证状态

本批新增 **24 个测试声明，运行 0**；浏览器的 1 个参数化声明按 classic/grid 展开两例，共 25 例。

| 文件 | 本批新增 | 关注点 |
| --- | ---: | --- |
| [document-column-balance.contract.test.js](../../packages/office-studio/tests/document-column-balance.contract.test.js) | 13 | 不等宽重新度量、尾页后缀、keep/widow、触发边界、表/结构、试排原子性、note floor/reservations、真实脚注 fixed point、sectEnd 尾注边界、emoji caret、硬换行/空段/列表、source coverage |
| [docx_section_legacy_geometry_tests.rs](../../crates/office-writer/src/docx_section_legacy_geometry_tests.rs) | 7 | 已知 flag、gap 缺省、当前意图优先、冲突拒绝、多节原子、native baseline、标准/未知 prefix |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 2（文件共 12） | 旧快照导出→真实 ZIP→Duke parser、冲突写出失败 |
| [document-section-layout-api.contract.test.js](../../packages/office-studio/tests/document-section-layout-api.contract.test.js) | 1（文件共 17） | 统一命令、派生布局、撤销重做和公开重开 |
| [document-section-layout.browser.test.js](../../packages/office-studio/tests/document-section-layout.browser.test.js) | 1（文件共 30） | classic/grid 明暗、真实 Canvas 命中/输入、同一历史、公开重开 |

已有 equal-width 尾段 spaceAfter 用例保留，未更改其预期以迎合实现。最终只读静态覆盖本批 18 文件：6 个 Rust 文件由只读 rustfmt 解析，8 个 TS/mjs 文件和 1 段浏览器内嵌脚本语法解析；68 个本地 import、26 个显式 Rust 模块路径、46 个文档相对链接和 3 个固定源码路径存在。来源摘录 JSON、文本和 `git diff --check` 均通过，只有既有 LF/CRLF 提示，错误 0。测试草稿、源码语法和引用检查与真实行为验收分开；不执行产品算法、测试、类型检查或构建。

<a id="doc-03-12-14-22-column-balance-source-migration-2026-11-29--剩余差异"></a>

### 剩余差异

需要统一运行验证：异宽宽窄顺序、复杂 keep 链和超大单段、外来 Office 样本、note 多次 fixed-point 收敛、Canvas 主题/焦点/真实 Windows IME、两渲染后端、Office 导出重导入与所有新旧草稿。大样本重排耗时/帧时间、Worker/WASM 调度、传输与内存无实测，不能声称性能已优化。

仍需开发或扩展：全局最优均衡、对象/现代 column group/复杂表参与的异宽均衡、writer 真正物理分页后按具体栏宽投影、共享 story 动态几何和缺 explicit width 等未知原生行为。旧内部快照打开时的 Rust 来源水合已由上述续批补生产链路和草稿，仍未验收。本批解决 source text 异宽试排和可确定旧 flag 的导出拒绝断点，不改变这些完整交付目标。

---

<a id="doc-03-12-22-explicit-section-columns-2026-11-29"></a>

<a id="doc-03-12-22-explicit-section-columns-2026-11-29--doc-03--12--22-非等宽节栏与原生缺省间距"></a>

## DOC-03 / 12 / 22 非等宽节栏与原生缺省间距

日期：2026-11-29。状态：**开发中、未验收**。续接[实际宿主几何批](DOC-13-14-16-17-office-layout.md#doc-14-22-native-structure-widths-2026-11-29)，覆盖节栏而非现代块级 column group。测试、类型检查、构建、Cargo/WASM、dev、浏览器、Office 和性能仍按用户要求后置；全部 65 组保持未验收。

<a id="doc-03-12-22-explicit-section-columns-2026-11-29--固定依据"></a>

### 固定依据

Univer v1.6.0 固定提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`，只读检出 `E:\rust_test\univer`：

- `packages/core/src/types/interfaces/i-document-data.ts` 的 `ISectionColumnProperties` / `ISectionBreakBase.columnProperties` 原本就定义逐栏 `width`、`paddingEnd`（CSS px）。本批补本项目丢失的逐栏定义，不将其描述为上游缺少功能。
- `packages/engine-render/src/components/docs/layout/model/section.ts::_fitColumnProperties`：宽度总和超宿主时按比例缩宽并清空间距；宽度能放下但间距超预算时只按比例缩间距；余宽不自动填满，最后一栏间距不参与布局。与现代块级 2–5 栏的 ratio/minWidth/stack/shrink 算法分开。
- 入口沿用既有 Docs 清点的“分节设置”上下文项、`sidebar.operation.doc-section-setting-panel` 和 `doc.command.set-section-setup`。未增加 Ribbon 根入口或复制命令/历史。侧栏增加 Ant 等宽开关与逐栏宽度/间距字段，保持原来的节选择、页设置和权限入口。

Office 依据为 ECMA [标准页](https://ecma-international.org/publications-and-standards/standards/ecma-376/)、[2016 第五版 Part 1 原始包](https://ecma-international.org/wp-content/uploads/ECMA-376-1_5th_edition_december_2016.zip) 中实际读取的 `wml.xsd`，以及 Microsoft [Columns](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.columns?view=openxml-3.0.1) / [Word 列定义说明](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/ef7027d4-e05d-473b-8777-dcc2aee91935)。原始摘录与下载地址缓存于 [section-columns.json](../../.research.local/ecma-376-2016/section-columns.json)。

| 原生字段 | 本批核实的语义 |
| --- | --- |
| `CT_Columns@space` | XSD 缺省 720 twips，即 48 CSS px；不再按未知值拒绝 |
| `CT_Column@space` | XSD 缺省 0；与全局 space 分开读取 |
| `CT_Column@w` | 可选，但无缺省宽度；缺失不能制造尺寸 |
| `CT_Columns@num` | XSD 缺省 1；非等宽时以真正 col 元素数确定栏数 |
| `CT_Columns/col` | XSD 上限 45；本地节栏 count 从旧 12 扩展为 45 |
| `equalWidth` | Word 缺省 true；等宽时子 col 的宽度不活动但保留来源 |

原始 ZIP SHA256：`9d0bcad9cf06054785b03762fcfadbf6bab7e54a5f9d69434e34b7fd464d4129`；XSD SHA256：`44fc2233c5df2cfbe0b3b50e7024bd8412ec99dfe7176313ef58845fdec5498d`。这是静态格式依据，不是运行 Office 的验收。

<a id="doc-03-12-22-explicit-section-columns-2026-11-29--模型命令与-canvas"></a>

### 模型、命令与 Canvas

领域 `DocumentSectionSetup` 和可选 native geometry DTO 增加 `columnProperties?: Array<{ width; paddingEnd }>`、`columnSource?: { version: 1; xml: string }`。Rust DTO 为 `DocumentSectionColumnPayload`。沿用 geometry version 1 的可选扩展，没有新 Worker/WASM envelope、导出函数或 bulk-buffer 协议。

唯一前端几何 helper [document-section-columns.ts](../../packages/office-studio/src/features/document/model/document-section-columns.ts) 校验 1–45 个定义、正栏宽、非负间距和有限预算，并按固定源码拟合。[document-settings.ts](../../packages/office-studio/src/features/document/services/document-settings.ts) 的 effective setup 提供实际 `columns`；模型保留作者请求尺寸，派生布局不反写源数组。普通本地新建等宽 gap 仍为 18 px；Office 缺省值由 reader 显式填入 48 px。

`applyDocumentSectionSetupPatch` 复制调用者数组。传逐栏数组时同步 count；明确只传 count/gap 表达切回等宽，清除旧数组。仅修改页边距或尺寸继续保留逐栏作者设置；其他节的定义不被清除。命令、权限、文档隔离的历史、内部保存、公开保存和重开复用既有事务。

[document-section-flow.ts](../../packages/office-studio/src/features/document/layout/document-section-flow.ts) 使用每一栏真实的 x/width 换行和换栏；页 frame 可以覆盖独立等宽或逐栏几何，现代 column-group 的一栏 fork 不继承正文节栏。尾注/分隔辅助段使用整段宽度。脚注 columnCount=0 的普通及跨页分隔故事两条流继承实际逐栏数组，初始化 scoped flow 也保留该数组，避免用不活动的全局 gap 错误构造等宽栏。明确脚注列数仍沿用现有独立等宽覆盖行为。

公开 body [document-body-section.ts](../../packages/office-studio/src/api/document-body-section.ts) 保留真正逐栏宽度、全部间距和每项未知属性。`officeStudio.sectionColumnsMode` 区分本地生成的 equal / explicit，避免等宽公开重开被固定成绝对尺寸；`sectionColumnSource` 只保存属性 XML。切等宽会重算公开逐栏描述，不能因旧 count/gap 相同而继续暴露旧非等宽宽度。

[DocumentSectionSettingsPanel.vue](../../packages/office-studio/src/components/document/DocumentSectionSettingsPanel.vue) 使用 Ant Form/FormItem、Switch、InputNumber 和 Alert。draft/props 深复制，逐栏输入过滤 null/string/非有限数值；反馈由 Ant token 驱动，未增加原生表单桥。现有 Canvas/IME 输入桥和统一 ConfigProvider 继续复用，主题、真实 Windows IME 和焦点结果仍未运行验证。

<a id="doc-03-12-22-explicit-section-columns-2026-11-29--原生读写与作者尺寸保留"></a>

### 原生读写与作者尺寸保留

[document_section_geometry.rs](../../crates/office-parser/src/document_section_geometry.rs) 根据当前实际 namespace/属性读取 non-equal col，支持 Strict 和前缀别名，排除同名 foreign 元素/属性；保留 namespace 完整的当前 `<w:cols>` 属性 capsule。缺失或非正 col 宽度保留原 XML 并登记 `missingExplicitSectionColumnWidth`；无当前可用宽度则不猜测。来源出现未映射的 Word 正文子节点时登记 `unmappedNativeSectionColumnContent`。writer 对这些来源继续拒绝，不能用近似等宽结果覆盖。

[docx_section_geometry.rs](../../crates/office-writer/src/docx_section_geometry.rs) 的 Plan 使用同一拟合数学，输出真正的 `<w:cols w:equalWidth="0"><w:col w:w="…" w:space="…"/>…</w:cols>`。保留未知 root/col 属性、外来扩展子节点和 dormant 等宽子定义，仅改受管理的当前值；验证完整来源 XML 后再进入导出，不把缺 width 的定义写为零或一 twip。最后 gap 在 Canvas 中不占空间，但原请求保留于模型和 native 属性。

只有请求尺寸确实需要拟合时，写出属性 namespace `urn:office-studio:section-columns:1` 的 `author` JSON：`{ version:1, hostTwips, native:[[widthTwips,spaceTwips],…], columns:[原请求] }`。局部 namespace 与 MC Ignorable 避让已有 prefix，重复写出不重复声明。该对象不含正文、旧 XML 或递归来源。

重开仅在当前 equalWidth=false、页宽/左右边距全部能确认、hostTwips 及每项当前 native width/space 与基线一致时恢复请求尺寸。外部修改栏宽、间距、页宽、边距或切等宽后，当前原生值优先，旧作者 JSON 不覆盖后来的编辑。没有完整 host 上下文时同样使用当前 native 值。内部快照/公开 body 保留原请求；真实 Office 文件保存的是拟合后的原生尺寸以及可失效的属性来源。

原生结构投影、普通表格和继承脚注中，writer 尚未物理分页确定内容最终落在哪一非等宽栏，因此使用所在节最窄的 fitted 栏宽作为静态保证。Canvas 按当前实际栏动态布置。header/footer 仍使用整段内容宽度，链接共享 story/note 取最窄实际消费者；这项策略不能被称为与 Word 各物理页完全相同。

<a id="doc-03-12-22-explicit-section-columns-2026-11-29--草稿与静态检查"></a>

### 草稿与静态检查

本批新增 **33 个测试声明，运行 0**；其中浏览器的 1 个参数化声明有 classic/grid 两例，展开共 34 个用例。共享数据的 8 行不是额外 8 个测试声明。

| 文件 | 新增声明 | 范围 |
| --- | ---: | --- |
| [docx_section_columns_tests.rs](../../crates/office-writer/src/docx_section_columns_tests.rs) | 6 | 同源 8 案例、原生属性、equal 覆盖、作者基线/namespace、body/note/story 宽度、非法输入 |
| [document_section_geometry.rs](../../crates/office-parser/src/document_section_geometry.rs) | 7（文件共 10） | XSD 缺省、缺 width、Strict/foreign、作者新鲜度、损坏来源、未映射 Word 内容、count/switch；另更新 1 个旧预期 |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 3（文件共 10） | 真实 writer→ZIP→Duke reader 的当前逐栏、拟合元数据及外部编辑、缺省 gap |
| [document-section-columns.contract.test.js](../../packages/office-studio/tests/document-section-columns.contract.test.js) | 11 | 同源几何/Canvas 换行、frame、数组所有权、公开 body、normalizer、page resize、两种脚注流 |
| [document-section-layout-api.contract.test.js](../../packages/office-studio/tests/document-section-layout-api.contract.test.js) | 4（文件共 16） | 命令/历史、内部与公开重开、equal 不复活旧源、多节隔离及原子拒绝 |
| [document-section-layout.browser.test.js](../../packages/office-studio/tests/document-section-layout.browser.test.js) | 2（文件共 29） | Ant 真实侧栏、classic/grid 与明暗、Canvas 输入/焦点、历史和公开重开、equal 后缩放页宽 |

[共享固定预期](../../tests/fixtures/docs/section-column-cases.json) 覆盖不等宽保留余宽、比例压 gap、宽度溢出比例拟合、精确满宽、最后 gap 忽略、单个显式栏、三栏位置与无 gap。旧 [document-settings.contract.test.js](../../packages/office-studio/tests/document-settings.contract.test.js) 的两项草稿按 45 栏及 geometry budget 更新。

最终只读静态覆盖本批 22 文件，错误 0：5 个 Rust 文件以 `rustfmt --emit stdout --config skip_children=true` 解析；13 个 TS/mjs 文件、1 个 SFC 脚本/模板及 1 段浏览器内嵌脚本解析；82 处普通本地 import、1 个显式 Rust 模块路径、3 个固定源码路径和本专项/上批文档的 32 个相对链接均存在，JSON 为 8 案例。SFC 未发现原生可替换控件。文本与 `git diff --check` 通过，只有既有 LF/CRLF 提示。未执行产品算法，不将这些检查称为类型、Cargo 或行为通过。

<a id="doc-03-12-22-explicit-section-columns-2026-11-29--仍未完成或未验收"></a>

### 仍未完成或未验收

- 后续[连续节均衡与来源迁移批](DOC-03-columns-pagination.md#doc-03-12-14-22-column-balance-source-migration-2026-11-29) 已补最后文本片段按源后缀重新度量的异宽均衡；对象边界、全局最优与全部实际结果仍未验收。
- writer 的自动分页所在栏未知，按最窄静态栏宽投影；单个共享 story/note 的动态宽度和普通 auto table 的固有内容宽度仍有已记录差异。
- 缺失 explicit width、未知 Word 内容仍保留来源并拒绝覆盖；上述续批已按精确旧名和当前 native/typed baseline 补导出候选迁移，再续的[旧快照打开批](DOC-22-office-preservation.md#doc-03-22-legacy-snapshot-open-2026-11-29) 接入 shared Rust 来源水合和真实异步创建/文件导入。未知旧名、冲突作者设置仍拒绝，不在前端静默清 flag；实际行为仍未验收。
- 亚 twip 粒度与极窄栏的原生布局、真实 Word/LibreOffice、Office 导出重导入、Ant 主题/焦点/Windows IME、两渲染后端和全部新增草稿均未验收。性能、内存、传输和大样本没有实测，不声称已优化或达标。

前批 Callout 原生圆角/透明度、Code 语法/行号和其它完整工作台缺口继续保留，本批不改变最终范围。
