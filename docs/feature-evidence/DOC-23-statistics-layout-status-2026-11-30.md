# DOC-23 字词统计与排版状态

2026-11-30 对照固定 Univer v1.6.0 的 `packages/core/src/docs/data-model/document-statistics.ts`、`packages/docs-ui/src/views/doc-statistics` 中的 `DocStatistics.tsx`、`use-doc-statistics.ts`、`DocPageStatus.tsx` 及 `doc-layout-progress.render-controller.ts`。固定先显示字词摘要与传统文档页状态，打开详情后展示八项统计，普通输入期间延迟 200 ms，超过 2 秒的真实排版才显示状态。当前页按既有视口报告。顶部 Ribbon、上下文及固定菜单根没有变化。[源码](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/core/src/docs/data-model/document-statistics.ts)

- 底栏展示正文或活动正文选区的字词数。Ant Button / Popover 显示字词、含空格和不含空格的字符、逻辑段落、物理行与页、非亚洲语言词、亚洲字符及韩文词。选区以逻辑 UTF-16 位置裁剪，段落与续格遵循现有正文范围，两种计数使用 `Intl.Segmenter`，公式按公开的源范围计数，绘图与注释引用保持分隔。选中的非空段落计入段落数。
- 当前 Canvas 只有整个文档布局的发布点。底栏订阅同一模型的字体和排版任务状态，超过 2 秒展示真实正在处理的阶段，完成、失活或失败撤下提示。物理页数和行数来自已发布布局。传统模式显示页状态，现代模式显示行数。
- 字词详情及两个阶段状态均为视图派生。内容、撤销和保存不从该状态回写，旧快照的 `wordCount` 字段继续作为既有兼容字段。统计扫描每 20,000 UTF-16 单位让出事件循环，文档或选区改变时取消旧查询。

新增 3 条统计契约与 1 条真实工作台浏览器草稿。当前按阶段安排只做静态检查。布局任务比例、滚动条拖拽页码提示、极大文档的 Worker 内存和基准以及实际浏览器测试仍未验收。
## 真实排版准备量

固定 `doc-layout-progress.render-controller.ts` 在持续 2 秒后展示真实处理块和发布页的计算。本项目的字体加载、公式 Worker、Rust/WASM 双向段落分析与字体塑形均从已核对并保留的实际结果发布完成量及该批总量。当前视图每帧最多收到一次更新，替换、取消、异常或切换布局宿主时清理该批。进度专用变动保留篇目布局版本和既有发布边界。底栏用统一主题下的 Ant Progress 显示当前工作量，页数继续等待当前真实分页结果。[固定进度计算](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/controllers/render-controllers/doc-layout-progress.render-controller.ts) · [排版准备](../../packages/office-studio/src/features/document/layout/document-text-preparation.ts) · [画布发布](../../packages/office-studio/src/components/document/DocumentCanvasViewport.vue) · [底栏](../../packages/office-studio/src/components/document/DocumentFooter.vue)

新增真实双向段落批次与取消契约草稿，原字体和公式 Worker 契约增加精确完成量。浏览器草稿暂停实际公式 Worker 请求，检查 2 秒阈值、准备量和真实分页完成后的消隐。SFC、TS 与四份草稿语法及定向 diff 检查通过。浏览器、两种渲染后端、真实长文档分页和量化性能未验收。[排版进度契约](../../packages/office-studio/tests/document-statistics.contract.test.mjs) · [浏览器草稿](../../packages/office-studio/tests/document-content-search.browser.test.mjs)

### 正文分页工作量

Canvas 与异步输出准备使用原分页引擎按真实正文块边界处理，超过 8 ms 时让出浏览器事件循环。报告当前排版轮次已处理的正文块，各轮仍以实际脚注、尾注和页眉页脚收敛后的页结果作最终发布。旧会话、取消或超时于让出后阻止后续工作。同步消费者使用同一布局函数和结果。新增两条契约草稿，覆盖分页结果与同步调用一致、进度来自真实块以及替换会话后停止。单张超大表格或长段落内部的任务切分、物理页流式发布和总百分比仍待继续，8 ms 策略和真实长文档需要端到端测量。[分页引擎](../../packages/office-studio/src/features/document/layout/document-layout.ts) · [正文块分页](../../packages/office-studio/src/features/document/layout/document-block-layout.ts) · [契约草稿](../../packages/office-studio/tests/document-statistics.contract.test.mjs)

### 表格和长段落内部的让出

大表的自动列宽测量和单元格正文/矩形排版按完成的物理格报告，长段按已经完成字素测量的 UTF-16 单位及已放置的物理行报告。正文候选与页源重排行使用同一处理路径。默认从 32 个格或行、4096 个 UTF-16 单位启用子阶段统计，段落测量每处理至少 512 单位提供一个让出位置。两条契约草稿分别覆盖单表测宽/测格及同源分页、长段中途取消。嵌套表和单个超大格内的同步测量、后续双向布局与复杂塑形循环、最终物理页流式发布和整文档总百分比仍待推进。现有阈值和用户输入时延待实际基准验证。[大表测量](../../packages/office-studio/src/features/document/layout/document-table-measurement.ts) · [字素度量](../../packages/office-studio/src/features/document/layout/document-text-layout.ts) · [草稿](../../packages/office-studio/tests/document-statistics.contract.test.mjs)
