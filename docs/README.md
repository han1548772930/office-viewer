# 项目文档

当前目标：保持 Univer v1.6.0 的灵活性、可配置性、插件/Facade/命令契约，实现 ONLYOFFICE 对应办公功能，原 Sheets / Docs 全部 Pro 继续保留。已有功能同样与 ONLYOFFICE 对比纠错；未完成功能有可用源码时可以直接采用并适配，前端可替换控件统一 `antdv-next`。

## 开发入口

按 [AGENTS.md](../AGENTS.md) 先读原四份标准，再读两份 ONLYOFFICE 文档。当前先完成实现，测试、类型检查、前端/Rust/WASM 构建、dev、浏览器、Office 往返和性能基准后置；文档整理不代表功能完成或启动验证。

Univer 的功能与入口/API 记录继续使用，保留可配置和可定制化约定；不再反复通读源码或重新全量清点。后续核对重点是 ONLYOFFICE 和本项目当前行为，记录不足时仅针对具体契约补证。

| 用途 | 权威文档 |
| --- | --- |
| 项目目标、分层、统一事务及开放配置契约 | [执行标准](../PROJECT_EXECUTION_STANDARD.md#office-extension-contract) |
| ONLYOFFICE 功能目标、已有实现差异及纠错要求 | [当前功能对照](ONLYOFFICE_FEATURE_PARITY.md) |
| 三仓库固定版本、可直接复用的实现与性能方案 | [源码及性能研究](ONLYOFFICE_REFERENCE_AND_PERFORMANCE.md) |
| Univer v1.6.0 来源、公开兼容和参考方法 | [源码参考规则](UNIVER_REFERENCE_RULES.md) |
| 原 Sheets / Docs / Pro 65 组范围与状态 | [Univer 基线功能清单](UNIVER_FEATURE_PARITY.md) |
| Canvas/WebGPU、Worker/Rust/WASM、内存与复制计量 | [渲染与计算标准](RENDERING_AND_COMPUTE_STANDARD.md) |
| 各功能真实实现、来源、接口、测试草稿和历史结果 | [功能证据索引](feature-evidence/README.md) |
| 原共享/Sheets/Docs 三份交接的合并记录 | [交接与历史验证汇总](feature-evidence/IMPLEMENTATION_READINESS.md) |
| Univer 顶部、溢出、上下文及布局来源 | [工具栏基线](UNIVER_TOOLBAR_PARITY.md) |
| Facade/插件/命令兼容与历史审阅 | [API 基线](UNIVER_API_INVENTORY.md)、[Docs 公开 API](feature-evidence/DOC-public-api.md) |
| 协作、权限、持久版本与本项目服务协议 | [后端需求](BACKEND_REQUIREMENTS.md) |
| UI 接入规则与保留的外部组件资料 | [antdv-next 参考](llm.md) |
| 测试分组、命名和统一验证入口 | [测试说明](../packages/office-studio/tests/README.md) |

## 文档维护与本次清理

同一功能维护一份专题，源码/版本/状态在正文中标明。功能清单描述目标和完成证据，研究文档记录实际来源与采用方案，功能专题保存实现及验证过程；三类内容互相链接，不重复宣称功能已完成。

2026-12-04 已将 10 份分散交接/API/选区/菜单批次记录归并到 4 个专题：统一交接、Docs 公开 API、共享工作台和 Sheets 选区编辑。原正文、来源、接口和真实测试结果保留，旧文件删除，仓库内 Markdown 路径和锚点同步迁移；具体映射见 [归并索引](feature-evidence/README.md#2026-12-04-文档归并)。新的 ONLYOFFICE 研究及目标两份文档各自维护，不作为产品能力证据。

历史记录中“已进入统一验证”或“已通过”只适用于所记提交与场景，当前工作安排以本入口和 AGENTS.md 为准。原 65 组计数、Ribbon 根数、函数名称数和测试数有各自口径，不能作为 ONLYOFFICE 全量功能数或完整验收证明。

`llm.md` 保留外部组件资料和各段 URL；其中站点根链接、示例锚点须结合上游 URL 阅读。后续新增或修改的可替换 UI 都执行本地前言中的 `antdv-next`、Form、ConfigProvider/上下文及输入桥约定。

工程命令、四 WASM 聚合构建与 Netlify 示例配置统一见根 [README](../README.md)，本轮文档任务未执行这些命令。

本次只读静态核对：120 份仓库 Markdown（`llm.md` 外部资料正文按上游 URL 读取，仅检查本地前言），6,411 处本地文件/章节引用未发现缺失；ONLYOFFICE 两份文档的 22 个固定源码链接均有对应本地文件，diff 空白检查通过。归并脚本在删除旧文件前逐段确认 10 份迁移正文已完整写入目标，未执行产品测试、类型检查、构建或基准。
