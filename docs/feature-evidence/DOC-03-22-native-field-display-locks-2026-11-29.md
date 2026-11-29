# DOC-03/22：原生字段锁与平坦故事区自动显示

日期：2026-11-29。状态：**生产链路已接通，未验收；新增 8 条草稿声明 / 13 个展开用例，运行 0。**

接续[结构化故事区字段显示](DOC-03-13-22-code-field-display-2026-11-29.md)。已有页眉页脚入口、命令和 FIELD 模型沿该专项的固定 v1.6.0 来源，不新增 Ribbon/上下文入口或 UI 控件；全部 65 组未验收及完整 Pro 范围保留。本批冻结后不开始下一批。

## 行为来源与选择

Microsoft [Field.Locked](https://learn.microsoft.com/en-us/office/vba/api/word.field.locked) 明确锁定字段不能更新其结果；[FieldChar.FieldLock](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.fieldchar.fieldlock?view=openxml-3.0.1) 将 `w:fldLock` 定义为字段不应重新计算。原生字段锁与 SDT contentLocked 是不同属性，不能用内容控件锁冻结实时页码，也不能忽略实际原生字段锁。

固定 Univer [header-footer-field.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/engine-render/src/components/docs/layout/header-footer-field.ts) 已核实按页面派生数值及格式，但其该函数没有读取 native locked/nested 属性。本项目本批依据 Word 的公开语义补原生缓存保护，明确记录这一行为差异；没有将静态源码阅读当成真实 Word 打开/保存验收。

此前本项目结构化 header/footer 已使用 `documentFieldAutomaticRefreshBlocked`，而平坦 story 的字符串和 Canvas 均直接调用不检查该状态的数值解析器，导致相同 native locked PAGE 在不同宿主显示不同结果。

## 生产改动

- 新 [document-field-refresh.ts](../../packages/office-studio/src/features/document/model/document-field-refresh.ts) 承载原有 native flag、锁、嵌套来源和自动刷新判定。它只接收可序列化属性，不依赖 DOM、故事区或整篇字段拓扑。
- [document-text-fields.ts](../../packages/office-studio/src/features/document/model/document-text-fields.ts) 复用同一实现并保留原名称重导出；已有命令、字段刷新、结构化布局和锁能力判断的调用合同保持。显式布尔 false 仍覆盖 immutable source 的标志；实际 retained nestedFields 不能仅靠清除一个可选标志变为安全。
- [document-page-field-result.ts](../../packages/office-studio/src/features/document/model/document-page-field-result.ts) 对数值自动显示先应用同一判定。原生锁/嵌套阻止时返回原缓存；未阻止时继续使用真实 page/count 与有序格式 switch。输入允许已有锁/嵌套/source 字段，不改领域模型。
- 因 [story-rendering.ts](../../packages/office-studio/src/features/document/services/story-rendering.ts) 与 [section-header-footer.ts](../../packages/office-studio/src/features/document/services/section-header-footer.ts) 共用此解析器，平坦字符串、实际多运行 Canvas、输入对象范围与结构化故事区保持相同保护。缓存的字体、颜色、链接、UTF-16 范围、源数据和内容历史不因派生显示变化而改写。

SDT 内容锁仍按既有独立权限/锁服务处理：未锁定的数值字段继续实时显示；原生 locked 或 retained nested 来源才阻止这里的自动结果替换。没有 UI 控件、命令 ID、domain/model.ts、公共 index/DTO、Worker/WASM 或依赖修改。

## 草稿与静态检查

| 文件 | 新增声明 / 展开 | 覆盖 |
| --- | ---: | --- |
| [document-story-field-results.contract.test.mjs](../../packages/office-studio/tests/document-story-field-results.contract.test.mjs) | 4 / 9 | 六种 native lock/nested 来源在字符串、运行与 Canvas 中保缓存；锁定结果的混合格式/输入对象；显式 false 的来源覆盖；SDT 内容锁与原生字段锁分离 |
| [document-structured-workbench.browser.test.mjs](../../packages/office-studio/tests/document-structured-workbench.browser.test.mjs) | 2 / 2（文件现 54 / 56） | 实际注册 set-section-header-footer 命令解锁、单历史/撤销重做、内部保存及 Office 重开恢复 live 页码；保持锁定的真实 Office 重开场景 |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 2 / 2（文件现 25） | 真正 `w:fldLock`、缓存与指令写出/重开；外部修改真实 header XML 解锁后使用当前原生标志 |

新增草稿均未运行。只读静态收尾覆盖本批 8 个修改文件：5 份 TS/mjs、1 份 Rust、2 份证据；5 段脚本与 1 段浏览器内嵌模块语法、47 处本地 import/export、Rust 解析、1 处测试模块注册、17 个相对文档链接及空白/diff 均无错误，仅既有 LF/CRLF 提示。没有执行测试、类型、构建、dev、浏览器、Office 或性能。

## 仍需继续

多级嵌套和跨段字段、所有数字/语言格式、num/list 停站、隐含 leader、复杂内联对象与分页/避让、RTL/shaping 的缺口沿前批继续。本批只补自动显示一致性，没有声称已提供全部字段锁 UI 或完整字段编辑器。

实际 Office/LibreOffice、两渲染后端、跨页/栏编辑、打印、Windows IME/焦点/主题和大样本性能/内存未运行。八批累计新增 **134 条草稿声明 / 159 个展开用例，运行 0**；累计计数不替代任何功能组验收。
