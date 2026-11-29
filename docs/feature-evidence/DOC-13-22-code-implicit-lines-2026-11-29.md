# DOC-13/22：每条物理行的隐含十进制定位

日期：2026-11-29。状态：**已接生产链路，未验收；新增 19 条草稿声明 / 21 个展开用例，运行 0。**

后续结构化故事区的 PAGE/NUMPAGES 真实格式、字段范围与代码停站衔接见[字段显示续批](DOC-03-13-22-code-field-display-2026-11-29.md)，各批计数与验收状态分别保留。

接续[单行隐含 decimal](DOC-13-22-code-implicit-decimal-2026-11-29.md)。固定 Univer v1.6.0 的 Code 入口、配置/字体命令和表格投影合同沿用[字体 Tab 度量](DOC-13-22-code-tab-metrics-2026-11-29.md)与[原生停站](DOC-13-22-native-code-tab-alignment-2026-11-29.md)的清点。没有新增常规 Ribbon、上下文入口、公开命令或可替换控件；65 组均未验收，全部 Pro 范围保留。

## 行为证据与边界

Microsoft [MS-OI29500 ST_TabJc](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/5c5c4a0a-02ba-44d7-a0f2-c101221ce4a8) 规定 Word 对单一 decimal 停站的表格单元格进行隐含 Tab 定位；没有小数分隔符时，取首个数值末位后的隐含小数位置。该文没有说明每物理行的重建或隐含前导符的绘制效果。

补充核对官方 LibreOffice 固定提交 `ea13a92b008ac0ae7806f4eccc605659261fed3b`（提交时间 2026-11-28T18:07:47Z），作为 Office 兼容行为的实现证据，未将它替代固定 Univer 入口合同或真实 Word 验收：

- [itrform2.cxx：WhichFirstPortion](https://github.com/LibreOffice/core/blob/ea13a92b008ac0ae7806f4eccc605659261fed3b/sw/source/core/text/itrform2.cxx#L1588) 在表格与 TAB_COMPAT 条件下于每行开头请求自动 decimal portion。
- [txttab.cxx：NewTabPortion / PostFormat](https://github.com/LibreOffice/core/blob/ea13a92b008ac0ae7806f4eccc605659261fed3b/sw/source/core/text/txttab.cxx#L275) 核对唯一 decimal 停站并在行尾按当前行内容调整；同文件行 495 起允许长后缀消耗定位留白，满行不强制溢出。
- [portab.hxx：SwAutoTabDecimalPortion](https://github.com/LibreOffice/core/blob/ea13a92b008ac0ae7806f4eccc605659261fed3b/sw/source/core/text/portab.hxx#L90) 的逻辑长度为零。虽然构造会传入 fill，[txttab.cxx 的 Paint](https://github.com/LibreOffice/core/blob/ea13a92b008ac0ae7806f4eccc605659261fed3b/sw/source/core/text/txttab.cxx#L619) 实际为空。因此 **fill 参数不是隐含前导符可见的证据**；没有据此生成装饰文字或假 Tab。Word 对该 fill 的可观察效果仍待核实。

本项目按现有 TypeScript/Canvas 布局重写行为，未复制 C++ 实现。具体换行、twip 舍入、兼容选项和边距外 Tab 是否与 Word/LibreOffice 一致仍需真实样本。

## 生产改动

- [document-code-tabs.ts](../../packages/office-studio/src/features/document/code-blocks/document-code-tabs.ts) 对已证明来源的 LTR、实际 Code 表格上下文、单一无 leader decimal 停站允许 LF 与 U+2028；实际 Tab、原始 CR、空源、未证明或失效来源仍按原有路径处理。bar 仍独立于定位停站。
- [document-text-layout.ts](../../packages/office-studio/src/features/document/layout/document-text-layout.ts) 先用实际可用宽度形成物理行，在 commit 时仅扫描该行的真实 glyph 计算 decimal/数值锚点，使用各运行实际字体。隐含留白只在内部 `RawLine.leadingAdvance` 中保存。软换行时留白限制在该行剩余宽度，满行可取零；nowrap 保留原生位置及可滚动内容宽度。零留白仍抑制额外段落居中/右对齐。空行不生成假 glyph，不重新扫描整个剩余段落或用空前缀行容纳偏移。
- 同一 `decimalAnchorWidth` 被显式 decimal Tab 和隐含行复用，继续使用已有平台 locale 规则，没有新增排版权威。UTF-16 start/end 与运行文本未变；LF/U+2028 只消耗原始换行字符，自动软换行不添加字符。
- [document-paragraph-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-layout.ts) 取消对 `lineIndex/baseOffset` 后续测量删除 implicit 标记的旧限制；实际首行/续行缩进和源后缀继续通过原有参数进入同一布局内核。相对块、表格、正文、辅助故事区与代码滚动沿原有 glyph 变换使用布局结果，无需另一套装饰变换。
- [docx_structure_code.rs](../../crates/office-writer/src/docx_structure_code.rs) 使用对应条件识别已映射的 LF/U+2028 多行，不再对该场景发 `DOCX_CODE_DECIMAL_IMPLICIT_TAB_UNMAPPED`；写回当前原生停站和真实 `<w:br/>`，不写隐含 `<w:tab/>`。现有 writer 将 U+2028 写成与 LF 相同的手动换行，Office 重开按 LF 核对，内部快照仍保持 U+2028。

没有领域模型、parser 公共 DTO、Worker/WASM、作者快照、依赖或 UI 增量。内容历史仍来自已有命令，现有 Canvas/Ant 输入与 ConfigProvider 不变。

## 草稿与静态检查

| 文件 | 新增声明 / 展开 | 范围 |
| --- | ---: | --- |
| [document-code-implicit-lines.contract.test.mjs](../../packages/office-studio/tests/document-code-implicit-lines.contract.test.mjs) | 12 / 13 | 两种手动换行、软换行/满行、长后缀、nowrap、首行/续行缩进、源后缀、空行、混合字体/bar、原始光标、相对平移/代码滚动、header/note、失效来源与隐含 leader 隔离 |
| [docx_code_implicit_decimal_tests.rs](../../crates/office-writer/src/docx_code_implicit_decimal_tests.rs) | 3 / 3（文件现 6） | 两种真实手动换行、wrap/字号/tabSize 后的原生停站、保留隐含 fill 及其未映射诊断 |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 2 / 2（文件现 21） | 原生多行与单一 decimal 的真实 writer/parser 重开、实际 ZIP 外部文本/停站修改后当前来源 |
| [document-structured-workbench.browser.test.mjs](../../packages/office-studio/tests/document-structured-workbench.browser.test.mjs) | 2 / 3（文件现 50 / 52） | 实际 Ant 输入、两种换行的第二行编辑、撤销/重做、内部保存与 Office 重开；软换行与真实字体命令/单历史/源字符无重复 |

另修正既有[单行合同](../../packages/office-studio/tests/document-code-implicit-decimal.contract.test.mjs)和[decimal/bar 写出](../../crates/office-writer/src/docx_code_decimal_bars_tests.rs)中“多行仍未映射/续排无定位”的旧预期；剩余失败用例改为真实未证明来源、原始 CR、空源和隐含 leader，未重复计算为新增。

只读静态收尾覆盖本批 12 个修改文件：6 份 TS/mjs、4 份 Rust、2 份证据；6 段脚本与 1 段浏览器内嵌模块语法、65 处本地 import/export、Rust 解析、4 处相关 Rust 模块路径、27 个相对文档链接、空白/diff 核对均无错误，仅既有 LF/CRLF 提示。固定 Univer HEAD 仍为 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。以上仅为语法/路径核对，不是类型检查或测试通过。未执行测试、类型、前端/Rust/WASM 构建、dev、浏览器、Office 或性能；新增及修正草稿运行 0。

## 继续推进的缺口

- 隐含 Tab 的非 none leader 在 Word 中的实际绘制、空段落定位、原始 CR、复杂内联对象/字段/note 标签、图像避让的同一物理行多片段与跨页单元格完整行为仍需实现/样本核对；本批未把条件限制改写为最终范围。
- 完整 RTL/UAX#9/shaping、num 与 bar/grid 同位原生表达沿前批继续；不猜编号语义或构造无法证明的 OOXML。
- 实际 Word/LibreOffice 打开/再保存、跨页/跨栏具体排版、两渲染后端、主题/Windows IME/焦点/打印、字体/locale、性能和内存均未实测，全部保持未验收。
