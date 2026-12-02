# 项目文档

开发前依次阅读 [项目执行标准](../PROJECT_EXECUTION_STANDARD.md)、[Univer 参考规则](UNIVER_REFERENCE_RULES.md)、[完整功能与 Pro 对齐清单](UNIVER_FEATURE_PARITY.md)、[渲染与计算标准](RENDERING_AND_COMPUTE_STANDARD.md)。这四份入口规范分别维护执行、来源、功能范围及技术边界。

`pnpm run build:wasm:all` 通过 [聚合脚本](../scripts/build-wasm-all.js) 同时启动 parser、compute、writer、bridge 四个既有 pnpm 构建项，等待全部结束，任一失败使总命令失败；`pnpm dev` 继续在聚合成功后启动工作台。该实现不使用 pnpm 的递归正则选择器，避免遗漏工作区根包。`test-results/` 已由根 `.gitignore` 忽略，原先被跟踪的两个生成文件已取消跟踪并保留本地。2026-12-02 按用户明确构建报错完成一次[定向 WASM 修复验证](feature-evidence/COMMON-11-wasm-performance.md#wasm-build-repair-2026-12-02)；后续功能实现仍按统一后置验证执行。Netlify 示例构建与发布目录见根 [部署配置](../netlify.toml) 和 [使用说明](../README.md#netlify-示例站点)，本轮未部署。

| 查阅内容 | 文档 |
| --- | --- |
| 完整功能范围、状态和剩余缺口 | [功能对齐清单](UNIVER_FEATURE_PARITY.md) |
| 各功能的实现来源、接口变化、测试与验收记录 | [功能证据索引](feature-evidence/README.md) |
| 工具栏、上下文入口及布局对照 | [工具栏对齐](UNIVER_TOOLBAR_PARITY.md) |
| 公开 Facade、命令和插件 API | [API 清单](UNIVER_API_INVENTORY.md) |
| 本项目协作、权限、历史及转换服务 | [后端需求](BACKEND_REQUIREMENTS.md) |
| antdv-next 组件说明及公开 API 摘录 | [组件参考资料](llm.md) |
| Vitest 文件命名、分组与执行入口 | [测试说明](../packages/office-studio/tests/README.md) |

## 文档维护

同一功能的进展更新已有专题，不按日期、单次修复或每个测试另建 Markdown。专题内保留日期、固定源码依据、真实变更、未完成项和验证状态；跨功能进展在功能清单中链接到对应专题。独立功能域、规范和总清单分别维护，避免在多处复制同一结论。

2026-12-01 整理将 181 份批次证据合并为 49 份专题，功能证据共保留 89 份记录及一份索引。原有正文与来源保留为专题章节，旧文档引用改为专题及章节锚点。历史通过结果只适用于记录当时的代码与范围，本轮整理和后续实现仍需按统一验证安排验收。

本轮只读核对全部 98 份 Markdown：181 份原记录的正文均保留，项目文档的相对路径、章节锚点、引用式链接与显式 ID 未发现错误。`llm.md` 是保留原文的外部组件资料，其中 367 次站点根路径和 9 次演示锚点引用需结合该段 `URL` 元数据在上游站点查阅，不能作为本地文件链接使用；这些引用在本轮整理前已存在。
