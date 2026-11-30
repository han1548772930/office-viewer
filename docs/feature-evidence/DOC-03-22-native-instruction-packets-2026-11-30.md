# Docs 原生跨段域指令与嵌套代码

日期：2026-11-30。状态：实现及测试草稿落盘，未验收。

固定版来源继续使用 `univer@eaf4cfa04fabdbcfc922c692f3450459f8a29546` 的 `packages/engine-render/src/components/docs/layout/header-footer-field.ts`、`packages/core/src/docs/data-model/document-data-model.ts` 以及既有 DOC-03/DOC-22 域范围证据。OOXML 指令、缓存和分隔符是本项目解析/写出链路中的文件保真契约，不能由普通文本或静态页码替代；本项没有新增 Ribbon 根。

当前 reader 已把真实 `fldChar`、`instrText`、嵌套 `fldSimple` 和隐藏缓存归档到 instructionPacket。此次补齐下游：packet 锚点跟随导入归一化、原生编号/注释引用投影、文本编辑、整块复制及只复制结果范围的剪贴板裁剪；代码段被普通可见文本打断时，将完整代码迁移到结果起点，保留新输入文字。无效来源、逆序、代理对拆分和跨段可见内容均显式拒绝。

真实 DOCX writer 使用相同段落与累计注释引用坐标重建 begin、多个代码片段、可选 separate 及 end。代码可以跨空段，隐藏嵌套缓存不进入可编辑正文。嵌套与普通代码共用原始样式及命名空间恢复；父与嵌套指令中的书签目标都由包级名称映射更新。拓扑检查使用真实 begin 位置，防止合法结果范围掩盖物理代码交叉。无分隔符的域允许空结果，不能接受伪造的非空缓存。

实现：[packet 模型](../../packages/office-studio/src/features/document/model/document-field-instruction-packet.ts)、[范围与编辑](../../packages/office-studio/src/features/document/model/document-text-fields.ts)、[剪贴板裁剪](../../packages/office-studio/src/features/document/services/document-clipboard-ranges.ts)、[导入投影](../../packages/office-studio/src/parser/documentTextProjection.ts)、[代码写出](../../crates/office-writer/src/docx_native_field_code.rs)、[域计划](../../crates/office-writer/src/docx_text_fields.rs)、[物理拓扑](../../crates/office-writer/src/docx_field_topology.rs)。内部快照保留原代码和来源，原生写出不依赖侧载应用 JSON 来代替 Word 域。

新增 6 条 [TS 草稿](../../packages/office-studio/tests/document-field-instruction-packet.contract.test.mjs)及 3 条 [Rust 往返草稿](../../crates/office-parser/src/document_text_fields_roundtrip_tests.rs)，覆盖跨段、隐藏嵌套缓存、锁、稳定身份、Unicode 编辑、复制/裁剪及拒绝错误坐标。仅做只读 TS/SFC 语法和 diff 检查，并按项目规范格式化所改 Rust 文件；未执行测试、类型、构建、浏览器、实际 Office 或性能基准。真实 DOC/DOCX 上传、复杂对象关系的代码片段和独立 Office 重分页仍须统一验证。
