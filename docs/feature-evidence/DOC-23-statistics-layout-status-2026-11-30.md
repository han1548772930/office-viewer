# DOC-23 字词统计与排版状态

2026-11-30 对照固定 Univer v1.6.0 的 `packages/core/src/docs/data-model/document-statistics.ts`、`packages/docs-ui/src/views/doc-statistics` 中的 `DocStatistics.tsx`、`use-doc-statistics.ts`、`DocPageStatus.tsx` 及 `doc-layout-progress.render-controller.ts`。固定先显示字词摘要与传统文档页状态，打开详情后展示八项统计，普通输入期间延迟 200 ms，超过 2 秒的真实排版才显示状态。当前页按既有视口报告。顶部 Ribbon、上下文及固定菜单根没有变化。[源码](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/core/src/docs/data-model/document-statistics.ts)

- 底栏展示正文或活动正文选区的字词数。Ant Button / Popover 显示字词、含空格和不含空格的字符、逻辑段落、物理行与页、非亚洲语言词、亚洲字符及韩文词。选区以逻辑 UTF-16 位置裁剪，段落与续格遵循现有正文范围，两种计数使用 `Intl.Segmenter`，公式按公开的源范围计数，绘图与注释引用保持分隔。选中的非空段落计入段落数。
- 当前 Canvas 只有整个文档布局的发布点。底栏订阅同一模型的字体和排版任务状态，超过 2 秒展示真实正在处理的阶段，完成、失活或失败撤下提示。物理页数和行数来自已发布布局。传统模式显示页状态，现代模式显示行数。
- 字词详情及两个阶段状态均为视图派生。内容、撤销和保存不从该状态回写，旧快照的 `wordCount` 字段继续作为既有兼容字段。统计扫描每 20,000 UTF-16 单位让出事件循环，文档或选区改变时取消旧查询。

新增 3 条统计契约与 1 条真实工作台浏览器草稿。当前按阶段安排只做静态检查。布局任务比例、滚动条拖拽页码提示、极大文档的 Worker 内存和基准以及实际浏览器测试仍未验收。
