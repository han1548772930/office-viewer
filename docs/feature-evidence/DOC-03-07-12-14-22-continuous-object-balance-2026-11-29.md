# DOC-03 / 07 / 12 / 14 / 22 连续节完整对象均衡

日期：2026-11-29。状态：**开发中、未验收**。续接[源后缀均衡批](DOC-03-12-14-22-column-balance-source-migration-2026-11-29.md)，将当前物理片段内的完整图片、表格、Quote / Code / Columns 与分隔对象接入同源排版重放。没有新增顶部入口、持久领域字段、公共 Facade、Worker/WASM envelope 或依赖；所有 65 个功能组继续未验收。测试、类型、前端/Rust/WASM 构建、dev、浏览器、Office 与性能全部后置。

后续[表格完整源行异宽续排批](DOC-03-06-12-14-22-table-source-row-reflow-2026-11-29.md)已补当前安全源行的后续栏重测，并允许更早物理页开始的表格在完整非跨 span 行边界恢复来源后参与末片段均衡。下文“无源续排协议 / 后续栏沿首次测量”保留为本批历史；已拆单行、跨首边界合并与跨页容器续排仍未完成，详见续批。

## 固定来源与真实差异

固定 Univer v1.6.0 提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`，只读仓库 `E:\rust_test\univer`。本批沿用既有入口清点；[结构入口证据](DOC-13-14-16-17-structured-blocks.md)已记录 `docs-column-ui.menu.column` 的 paragraph context 入口及 `doc.command.menu-insert-column-group` → `doc.command.insert-column-group`。本批是布局闭环扩展，常驻、扩展、溢出和上下文根入口增量均为 0，不用对象数量或草稿计数证明完整功能完成。

| 上游路径 / 符号 | 已核实事实和本项目选择 |
| --- | --- |
| `packages/engine-render/src/components/docs/layout/doc-skeleton.ts:274` / `balanceFinalContinuousColumnSection` | 固定版以等宽、纯 line 搬移为边界，明确跳过表、column group 和 drawing，因为需要完整重排。本项目扩展为源对象重放，不宣称上游已经支持对象均衡 |
| 同文件 `:4888`、`:5722` 附近触发分支 | 沿用下一节 continuous 且栏几何变化的触发语义，末栏已满或显式 columnBreak 继续保留原作者布局 |
| `packages/core/src/types/interfaces/i-document-data.ts` / `ICustomColumnGroup`、`IColumnGroup` | 栏组拥有稳定 ID、独立子内容、比例 / 最小宽度、间距及 fixed / auto、stack / shrink 等作者配置；不把节级栏替代为块级栏组 |
| `packages/engine-render/src/components/docs/layout/block/column.ts` / `createColumnGroupSkeleton` | 栏组使用当前宿主宽度，默认 minHeight 72、horizontalPadding 8；子栏具有独立流并以整体块高度参与父流。本项目继续调用已有结构布局 |

Microsoft Word 的[连续分节说明](https://support.microsoft.com/en-us/word/insert-a-section-break)及[按节更改布局说明](https://support.microsoft.com/en-us/word/use-section-breaks-to-change-the-layout-or-formatting-in-one-section-of-your-word-document)支持同页更改列数的产品语义；[段落分页规则](https://support.microsoft.com/en-us/word/line-and-page-breaks)对应保留段落、行的约束。这些公开行为不构成本项目对象均衡、Office 重开或像素布局的验收证据，也不推断 Word 的内部均衡算法。

旧项目实现对当前页任何图片 / 容器、当前片段任何 cell / divider / tableFragment、含 inline image 的段落及非文本源块直接退出；只提交 lines / headings。本批移除这些对象类别的整体排除，但仍要求能从当前物理片段恢复完整源对象或准确段落后缀。缺少续排协议时保留普通布局，完整目标继续登记。

## 生产链路与内部边界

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

## 编辑、持久化与未运行草稿

复用既有图片 Facade / 命令 / 文档历史与内置保存链；浏览器草稿通过真实 Canvas 选择图像，再由 `FDocumentImage.setSize` 修改实际模型，检查一条历史、撤销 / 重做、保存 / 重开与重新排版。第二条链通过现有 Ant 文档输入桥在第二栏输入中文 / emoji，调整图片后调用真实 WASM writer → parser → 工作台重开，核对图片、表格内容、可编辑 Columns 与下一节位置。导出候选不得改 live model。所有草稿均未执行。

| 草稿 / 样本 | 本批新增声明 / 展开 | 场景 |
| --- | ---: | --- |
| [document-column-balance-objects.contract.test.mjs](../../packages/office-studio/tests/document-column-balance-objects.contract.test.mjs)（新） | 13 / 18 | 首对象是图片、inline atom、浮动 wrap 片段及下一节障碍、表格 / cell 目标、三类完整容器与嵌套图、divider、末页段落后缀不泄漏到子树、更早节障碍、四类缺对象拒绝、物理锚点、note floor、真实脚注 / 光标 |
| [document-column-balance.contract.test.mjs](../../packages/office-studio/tests/document-column-balance.contract.test.mjs) | 0 / 0（文件 13 / 13） | 原表 / 结构整体跳过断言改为真实重排与来源完整；不重复计算历史声明 |
| [document-section-layout.browser.test.mjs](../../packages/office-studio/tests/document-section-layout.browser.test.mjs) | 2 / 3（文件 33 / 38） | classic / grid 的真实 Canvas 图片选择 / 尺寸 / 单历史 / 内部重开；Ant 输入与真实 Office 写出重读 |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 2 / 2（文件 27） | 真实 DOCX 节栏、图片、table、editable column source；外部改真实 XML 后读取当前图替代文本 / 栏内容 |
| [continuous-object-columns.office.json](../../tests/fixtures/docs/continuous-object-columns.office.json)（新） | 样本，非测试 | 浏览器共用可编辑领域快照：100 / 240 两栏、20 间距、两图、一张表、一组独立栏、continuous 单栏后继节 |

本批合计 **17 声明 / 23 展开，运行 0**；续接前八批 134 / 159 后，累计 **151 声明 / 182 展开，运行 0**。声明、参数展开、样本和功能完成数分别统计。新增图片 / 对象草稿不会增加常规 Ribbon 根数量或任何验收完成数。

最终只读静态覆盖本批 14 文件：7 个生产 TS、3 份 JS 草稿、1 个 Rust 草稿、1 个 JSON 样本、2 份专项文档。10 个 TS / mjs 与 1 段解码后的浏览器内嵌模块语法解析通过；107 处本地 import / export 存在。Rust 仅执行 `rustfmt --edition 2024 --emit stdout --config skip_children=true` 解析到空输出接收端，未改文件、未编译或运行；既有 `document_content_controls.rs` 的 `cfg(test)` / path 注册存在。JSON 语法通过，20 个 ID 唯一，10 块 / 5 个 run，逐栏宽度及 padding 总计 360，与物理正文宽度 360 一致。两份文档的 28 个本地链接、3 个固定上游路径存在；这 3 个来源文件与固定提交无差异。文本及 `git diff --check` 通过，仅既有 LF / CRLF 提示；静态检查不能替代运行验收。

## 真实剩余缺口

- 已在更早物理页 / 片段开始的 table / container 缺少源续排协议；本批不能重放完整对象后丢掉旧片段，因此保留普通布局。这仍是待开发能力。
- 同一张表跨不同宽度后续栏时，现有 table measurement 继续沿用首次测量。本批保证新起始栏重测，未完成所有后续片段的异宽重新测量。
- 跨独立栏组 / 多片段的复杂浮动避让、跨页 cell、note fixed-point、字段 / RTL 与 shaping、裁剪 / 层级、复杂 keep 链、主题 / 焦点 / 真实 IME、WebGPU / Canvas2D 均待真实验收。完整源图之前已锚定的跨页段落浮动图也需继续核对续排。
- Word 等独立应用重开、本项目实际 Office / 内部保存闭环和所有草稿均未执行；writer 的物理分页后逐栏投影和复杂 Office 行为继续推进。
- 16 + 20 有界试排不保证离散约束下全局最优。大任务 Worker / Rust/WASM 路径、端到端耗时、帧时间、主线程长任务、传输 / 复制和内存无本批实测，不声称已优化或达标。

这些缺口不改变完整 Sheets / Docs / Pro 目标，本批生产改动与测试草稿均保持未验收。
