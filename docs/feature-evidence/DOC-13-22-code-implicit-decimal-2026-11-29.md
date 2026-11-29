# DOC-13/22：代码单元格的隐含十进制对齐

日期：2026-11-29。状态：**当前单行场景已接通，未验收；新增 14 条草稿声明 / 14 个展开用例，运行 0。**

本页保留本批单行实现与计数；其后的手动/软换行与源后缀定位见[每物理行隐含 decimal 续批](DOC-13-22-code-implicit-lines-2026-11-29.md)，其中也记录隐含前导符绘制的新增反证和剩余边界。

继续[decimal/bar](DOC-13-22-code-decimal-bars-2026-11-29.md)与[逻辑停站/方向来源](DOC-13-22-code-logical-tab-source-2026-11-29.md)中的隐含 Tab 断点。固定 v1.6.0 Code 配置、字体命令及入口清点依据复用前述专项，本批无新增 Ribbon/上下文入口、公开命令或 UI 控件；全部 Pro 范围和 65 组未验收保持。

## 可观察来源与实现

Microsoft [MS-OI29500 ST_TabJc](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/5c5c4a0a-02ba-44d7-a0f2-c101221ce4a8) 说明：表格单元格只有一个 decimal 停站时，Word 可自动产生隐含 Tab，将内容对齐到该停站；它不要求正文原来存在 Tab。本项目现代 Code 原生投影使用真实布局表格，因此这条行为直接影响其保存/重开。

- [document-code-tabs.ts](../../packages/office-studio/src/features/document/code-blocks/document-code-tabs.ts) 在**实际映射到表格的代码上下文、LTR、当前原生停站来源可证明未改变、只有一个无 leader 的 decimal 定位停站、非空且无实际 Tab/手动换行**时，产生派生 `implicitDecimal`。bar 不算定位停站，仍独立绘制。隐含锚点依赖当前原生 decimal 位置，所以字体、字号或代码 tabSize 改变后也能重新测量当前数字而保留相同原生位置。
- [document-paragraph-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-layout.ts) 只从已有现代代码/真实表格单元格上下文启用此行为；[document-block-measurement.ts](../../packages/office-studio/src/features/document/layout/document-block-measurement.ts) 同样将实际 cell 上下文传到 legacy code 段落。普通段落、正文 legacy code、没有原生证明、多个定位停站、空段落和多行不会凭名称自动获得隐含字符。源后缀和物理续行不重复引入首段偏移。
- [document-text-layout.ts](../../packages/office-studio/src/features/document/layout/document-text-layout.ts) 复用同一平台小数规则与混合字体度量，在内部 `RawLine.leadingAdvance` 记录起始空白。positionLine 将真实 glyph 放到该位置，并抑制额外段落居中/右对齐位移。正文、UTF-16 offset、选区、内容历史和文件文本始终不新增 Tab 或占位字符；第一逻辑光标仍落在第一个真实 glyph。起始留白过大时也不先制造一个空白物理行。
- [docx_code_tab_metrics.rs](../../crates/office-writer/src/docx_code_tab_metrics.rs) 将“原生属性当前归属”与“显式 Tab 的字体/tabSize 基线”分开：前者证明 decimal 原生位置仍有效，后者只服务显式重复网格。没有新增度量引擎或另一份权威内容。
- [docx_structure_code.rs](../../crates/office-writer/src/docx_structure_code.rs) 使用同样条件识别已映射的单行隐含场景，完整写回原生 decimal 停站与真实正文，不写 `<w:tab/>`，也不再为已映射路径报 `DOCX_CODE_DECIMAL_IMPLICIT_TAB_UNMAPPED`。多行、空段落、缺少原生归属证明或 RTL 的剩余路径仍保源并诊断。

这些标记仅存在派生布局/原生写出候选。无领域模型、parser 公共 DTO、Worker/WASM envelope、作者快照版本、依赖、可替换 UI 或命令增量。Canvas 输入继续复用 `antdv-next` 和统一 ConfigProvider。

## 草稿与检查

| 文件 | 新增声明 / 展开 | 范围 |
| --- | ---: | --- |
| [document-code-implicit-decimal.contract.test.mjs](../../packages/office-studio/tests/document-code-implicit-decimal.contract.test.mjs) | 9 / 9 | 无逻辑字符的实际锚点、字体/字号/tabSize、普通/未证明/多停站隔离、实际 Tab/多行、源后缀、混合字体/bar、嵌套表/relative、首光标和源导出、实际 cell 中 legacy code |
| [docx_code_implicit_decimal_tests.rs](../../crates/office-writer/src/docx_code_implicit_decimal_tests.rs) | 3 / 3 | 实际单行原生 XML、不制造 Tab、字体/配置变更后保停站、未证明/多行/空段落的准确诊断 |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 1 / 1（文件现 19） | 当前单一 decimal 原生 cell 经真实 parser 重开仍没有逻辑 Tab，停站和当前正文保持 |
| [document-structured-workbench.browser.test.mjs](../../packages/office-studio/tests/document-structured-workbench.browser.test.mjs) | 1 / 1（文件现 48 / 49） | 实际 Canvas 数字锚点、Ant 输入/首光标、单历史/撤销重做、真实 WASM writer/parser DOCX 重开和无 Tab 保持 |

另修改旧 [docx_code_decimal_bars_tests.rs](../../crates/office-writer/src/docx_code_decimal_bars_tests.rs) 的既有诊断场景为尚未映射的多行，文件仍为 5 声明；前批历史记录由本专项中的新生产路径续接，不把该旧草稿再算新增。全部运行次数为 0。

本批只读静态收尾覆盖 13 文件：6 Rust、6 TS/mjs、1 份专项。Rust 解析、6 段脚本及 1 段浏览器内嵌模块、71 处本地 import/export、10 处 Rust 模块路径、13 个相对文档链接、空白/diff 检查均无错误，仅既有 LF/CRLF 提示。未执行测试、类型检查、前端/Rust/WASM 构建、dev、浏览器、Office 或性能基准。

## 仍需继续

- 多行、空段落、隐含 Tab 的非 none 前导符、RTL、复杂内联对象/字段/note 标签及单元格跨物理续页的完整隐含 decimal 行为仍需源样本和布局实现；没有用永久禁用入口或本批单行条件缩减完整目标。
- 字体/区域设置、自动换行长域与 Office 的具体重排、独立 Word/LibreOffice 打开/再保存尚未运行；Mock 字体和 XML 编辑不是验收。
- 继承来源、两渲染后端、主题、Windows IME/焦点、打印、大样本耗时/主线程长任务/复制/内存均未实测，继续未验收。完整 UAX#9/shaping、num 和 bar/grid 同位原生表达沿前批缺口继续推进。
