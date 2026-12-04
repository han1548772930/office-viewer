# 项目文档

- [项目功能清单](PROJECT_FEATURES.md)：唯一功能、完成状态和待办记录，每项简短描述。
- [项目开发约束](PROJECT_CONSTRAINTS.md)：架构、ONLYOFFICE 来源、复用规则及保留的 Univer 对外可定制约定。
- [渲染与计算标准](RENDERING_AND_COMPUTE_STANDARD.md)：Canvas、WebGPU、Worker、Rust/WASM 与内存契约。
- [antdv-next 组件参考](llm.md)：控件和主题资料。

执行入口见 [AGENTS.md](../AGENTS.md)，Rust 规范见 [.agent/AGENTS.md](../.agent/AGENTS.md)。工程命令见 [根 README](../README.md)，服务协议见 [服务说明](../services/office-server/README.md)，测试分组见 [测试说明](../packages/office-studio/tests/README.md)。

功能实现只对照 ONLYOFFICE，不再查看 Univer 源码；其对外配置、插件、命令、Facade、主题和多实例约定继续保留。先完成实现，再统一验证。后续直接更新功能清单，不再创建分散的功能对照、证据专题或进度 Markdown。

原执行标准和分散记录已移除；有效约束与功能范围已归入上述文件。许可证、源码、测试、样本和非 Markdown 验证产物继续保留。
