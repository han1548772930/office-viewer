# SHEET-13 原生列表来源与公式计算时间

2026-11-30 续接固定 Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。既有快捷下拉、规则面板、Canvas 单选与多选、Facade 和批量验证继续共用 SHEET-13 的规则与历史事务。新增 Ribbon 根和上下文根均为 0。

## XLSX 列表

- 普通内联列表写入 Excel 引号字符串。复杂内联列表和含内联候选的多选列表使用隐藏的原生定义名称和 `veryHidden` 来源工作表。来源单元格保留逗号、换行和候选次序。颜色和编辑字段由已有验证扩展保留。[写入来源](../../crates/office-writer/src/xlsx_validation_sources.rs)
- 导入普通 XLSX 时，定义名称和区域公式恢复为引用，合法 Excel 引号字符串还原双引号。对项目生成的来源，名称携带多选类型和候选指纹。来源与命名匹配且无其他引用时恢复内联规则并回收来源表。若 Excel 修改来源内容，或其他公式继续引用来源，保留实际名称和工作表供原规则继续读取。[XLSX 规则](../../crates/office-parser/src/validation_sidecar.rs) · [来源回收](../../crates/office-parser/src/validation_list_sources.rs)
- 工作簿内已存储的 JSON 多选值仍以文本写入。Excel 原生下拉可以从来源区域选中一项，重新导入后项目按已知候选还原单项原文。兼容旧 CSV 的歧义值仍按可验证的旧选择解释。没有验证扩展时，项目生成的内联多选还可从定义名称恢复类型和选项。Excel 的标准列表控件按单项交互，动态引用规则的多选类型保真仍依赖验证扩展。

## 动态候选

- 公式读取由现有求值会话接收当前工作簿的临时时间和随机种子。Canvas 候选、规则检查、单格命令、粘贴、填充、Facade 批量写入及其候选副本共用该上下文。计算输入变化仍用当前模型求值，工作簿快照中没有持久化时钟字段。[工作簿公式时钟](../../packages/office-studio/src/features/formula/workbook-formula-clock.ts) · [验证读取](../../packages/office-studio/src/features/sheet-validation/validation-value-read.ts)
- Worker 发布缓存时传递实际计算时间和种子，手工模式的内容变更和历史替换继承当前时钟。直接使用 NOW、TODAY、RAND、RANDARRAY、RANDBETWEEN 的验证规则可以使自动计算调度更新其候选。动态名称、间接自定义公式的完整失效策略和超大来源 Worker 求值仍待补齐。

## 测试草稿与剩余验收

- [二进制往返草稿](../../crates/office-parser/src/sheet_validation_roundtrip_tests.rs)覆盖普通 XLSX 字面量、复杂原生区域、颜色、多选值、移除项目扩展、改写来源及外部引用保留。
- [提交与历史草稿](../../packages/office-studio/tests/sheet-validation-input.contract.test.mjs)覆盖 Excel 单项含逗号、旧 CSV 歧义、RANDARRAY 命令间稳定、源修改、Facade 写入和手动历史。

本批静态核对 29 个文件、16 段 TypeScript 语法、2 份 Node 脚本、1 个 Vue 模板、8 个 Rust 文件、871 个本地模块引用和 36 个本地或固定源链接。限定 `git diff --check` 通过，行为用例执行数为 0。

实际 Excel 或 LibreOffice 保存后独立重开、命令间 Worker 发布、输入法、主题、超限错误和性能仍待统一运行验证。
