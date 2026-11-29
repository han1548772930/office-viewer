# DOC-03/13/22：结构化故事区中的真实页码字段与代码停站

日期：2026-11-29。状态：**生产链路已修正，未验收；新增 14 条草稿声明 / 22 个展开用例，运行 0。**

后续平坦 story 的原生字段锁/嵌套自动显示一致性见[原生字段锁续批](DOC-03-22-native-field-display-locks-2026-11-29.md)；本页保留第七批的实现与计数。

续接[每物理行隐含 decimal](DOC-13-22-code-implicit-lines-2026-11-29.md)。本批处理字段显示与代码排版的实际差异，无新增常规 Ribbon/上下文根、按钮、命令或可替换控件；65 组均未验收，完整 Pro 范围保留。

## 固定来源与具体差异

按 `eaf4cfa04fabdbcfc922c692f3450459f8a29546` 核对以下文件，目标路径与固定提交无差异：

- [header-footer-ribbon.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/menu/header-footer-ribbon.ts) 将已有页眉页脚上下文入口分为 insertion/navigation/options/position 与关闭，另按 FIELD 选择及 Edit 权限显示更新字段。入口计数沿已有完整清点。
- [insert-header-footer-field.command.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/commands/commands/insert-header-footer-field.command.ts) 的 `doc.command.insert-header-footer-field` 验证实际 segment、选区/版本与编辑权限，使用 PAGE/NUMPAGES/DATE/TIME 字段模型。
- [header-footer-field.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/engine-render/src/components/docs/layout/header-footer-field.ts) 在实际页面上下文派生 PAGE/NUMPAGES，按有序格式 switch 处理 Roman/Alphabetic/大小写；未知格式保留源 glyph。FIELD 边界保持模型身份，显示值与原缓存分开。
- [i-document-data.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/core/src/types/interfaces/i-document-data.ts) 的 `ITabStop`/`TabStopAlignment` 沿用已有入口模型，未定义 OOXML `num`。Microsoft [TabStopValues](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tabstopvalues?view=openxml-3.0.1) 与 [MS-DOC TabJC](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/362400c8-aeca-4ede-a0ec-3a9b976f0624) 仅证明 num/jcList 属于列表停站，不能由名称推导为普通 left 本文停站，仍不臆造定位。

Microsoft [Format field results](https://support.microsoft.com/en-us/word/format-field-results) 说明数字与大小写 switch、顺序及保留格式，并明确 PAGE 的 ArabicDash 结果，例如 `- 31 -`。本批在既有解析器中补该 PAGE switch；完整未实现数字格式继续保留为目标。

实际差异：普通 story 的已有解析器支持有序格式，而结构化 header/footer 的 `storyPageDisplay` 直接将 PAGE/NUMPAGES 转为阿拉伯数字。因此同一字段放进 Code、Quote、表格或分栏后可显示不同结果，并用错误的文本宽度计算 decimal/center/right 停站。

## 实现与数据边界

- [document-auxiliary-layout.ts](../../packages/office-studio/src/features/document/layout/document-auxiliary-layout.ts) 改为调用现有 `resolveDocumentPageFieldResult`，在布局副本中为当前物理页面解析字段。当前运行文本是未知指令的 fallback，不用可能陈旧的 metadata.cachedResult 替换真实结果。
- 结果与原文一致时不生成替换或 offset map，保留逐字符 UTF-16 索引；实际替换继续沿已有 `FieldDisplayMap` 将每个显示 glyph 映射回原缓存范围，页面/字母/罗马数字增加长度时也不写入作者内容。
- 归一化显式指向本段的 endBlockId 后处理，跨段字段仍保源。除了已存在的 native lock/nested 标志检查，再使用真实字段范围拓扑检查嵌套；未标 containsNestedFields 的外层 PAGE 同样不能覆盖内层字段。
- [document-page-field-result.ts](../../packages/office-studio/src/features/document/model/document-page-field-result.ts) 输入收窄到解析实际需要的字段/指令/缓存，调用者不必伪造 story 身份。新增 PAGE ArabicDash；NUMPAGES 对该未核实 switch 仍保原缓存。有序后续 switch 与未知内容拒绝语义保持。
- 格式化结果先进入同一运行/字形度量及分行，再由[代码 Tab 内核](../../packages/office-studio/src/features/document/layout/document-text-layout.ts) 计算实际 decimal/center/right 锚点；没有第二套排版或格式求值引擎。

原生 writer/parser 已有字段指令、结果、锁与真实 pPr 保存路径，本批补真实 Office 草稿核对其与布局的衔接。导出继续保存实际缓存文字和原指令，既有布局派生结果不冒充源缓存。公开字体命令、历史、内部保存及 Office 重开沿原路径，无领域模型、公共 DTO、Worker/WASM、依赖或 UI 增量；Ant 输入与 ConfigProvider 沿用。

## 草稿与检查

| 文件 | 新增声明 / 展开 | 具体覆盖 |
| --- | ---: | --- |
| [document-code-field-layout.contract.test.mjs](../../packages/office-studio/tests/document-code-field-layout.contract.test.mjs) | 10 / 18 | 六种格式/页面结果和实际 decimal 宽度、center/right 的字段宽度、无变化和未知指令的原始偏移、三种 native 阻止来源、实际嵌套拓扑/同段 endBlockId、混合字体、跨物理行字段/首尾光标、PAGE ArabicDash 的有序与回退 |
| [document-structured-workbench.browser.test.mjs](../../packages/office-studio/tests/document-structured-workbench.browser.test.mjs) | 2 / 2（文件现 52 / 54） | 实际 header Code 的 Roman PAGE、公共字体命令/单历史/撤销重做、内部保存与 WASM Office 重开；未知格式保当前结果与偏移，实际 writer 修正陈旧缓存来源 |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 2 / 2（文件现 23） | header Code 的 Roman/ArabicDash/未知指令与真实 cached runs/decimal pPr；外部编辑真实 header XML 的指令/缓存/停站后，重开使用当前来源 |

上述声明/展开与实际运行分开统计，均未运行。只读静态收尾覆盖本批 7 个修改文件：4 份 TS/mjs、1 份 Rust、2 份证据；4 段脚本与 1 段浏览器内嵌模块语法、49 处本地 import/export、Rust 解析、1 处测试模块注册、21 个相对文档链接及空白/diff 均无错误，仅既有 LF/CRLF 提示。字段 fixture 两处指令解码后各保留一个真实反斜杠，4 个固定 Univer 源路径与目标提交无差异。没有执行测试、类型、构建、dev、浏览器、Office 或性能。

## 仍需推进

完整 num/list 停站、隐含 leader、原始 CR、复杂内联图像/LaTeX/note 标签、多片段避让、跨页 cell 与完整 RTL/shaping 沿前批缺口继续。本批未扩大到跨段数值字段更新或全部 Office 数字 switch。平坦 story 的 native 字段锁与嵌套自动显示已由上述第八批续接，SDT 内容锁与原生字段锁继续区分。

实际 Office/LibreOffice、双 Canvas 后端、字体/locale、跨页/栏、打印、Windows IME/主题/焦点和大样本性能/内存均未运行，保持未验收。
