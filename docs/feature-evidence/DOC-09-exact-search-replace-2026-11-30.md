# DOC-09 Unicode 全词命中和原子替换

2026-11-30 对照固定 Univer v1.6.0 的 `packages/docs-find-replace/src/controllers/utils.ts`、`src/services/docs-find-replace.provider.ts`、`src/commands/commands/docs-replace.command.ts` 和 `src/menu/schema.ts`。固定常规入口位于 START / OTHERS 的第 3 位，执行共享查找 operation。Docs provider 支持字面查询、区分大小写和完整单词分段。固定命令 `docs.command.replace` 使用逻辑范围重新匹配并提交一次正文变更。本地沿用正文、表格、辅助故事区、选区查询和结果侧栏。常驻、上下文及菜单根增量均为 0。[固定源码](https://github.com/dream-num/univer/tree/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-find-replace)

- 同步、可取消扫描和 Worker 使用同一个匹配器。全词模式现在要求命中一个 Unicode 分段的完整开始和结尾。此前分别查开始集合和结尾集合，多词短语也可能通过这个条件。普通模式仍能查找字面短语。
- 替换计划每个内容区和文字目标查询一次源文字，排序检查命中是否相交，并在编辑前核对 UTF-16（含代理对）、权限、字段以及绑定约束。未改变已捕获结果的内容区顺序，沿原候选事务一次性发布或拒绝。
- 新增实际 Worker 匹配与错误候选闭环两条契约草稿。未执行运行或性能测量。真实浏览器、阶段进度、编辑/撤销/保存、跨内容区与大文档性能仍未验收。
