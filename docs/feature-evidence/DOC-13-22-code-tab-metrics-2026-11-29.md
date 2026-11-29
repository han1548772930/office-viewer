# DOC-13/22：代码 Tab 的字体度量、原生停站与保存重开

日期：2026-11-29。状态：**生产链路已修改，全部未验收；新增 34 条草稿声明 / 35 个参数展开用例，运行 0。**

本批继续[原生结构容器映射](DOC-13-14-16-17-22-native-structures-2026-11-29.md)，处理其中已记录的固定字符宽 Tab 断点。不改变全部 Sheets / Docs / Pro 范围、65 组未验收状态或后置统一验证安排。

后续[原生右/中停站与前导符批](DOC-13-22-native-code-tab-alignment-2026-11-29.md)继续补齐下述部分非 left/leader 差异；以下 34/35 是本批历史增量，不包含该续批。

## 来源与选择

- 固定 Univer OSS：`E:/rust_test/univer`，v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。Code 属于独立发行的 Pro 包，没有据此推断闭源排版算法。
- 固定 Pro 类型：`.research.local/univer-1.6.0/packages/docs-code/lib/types/common/type.d.ts` 的 `IDocsCodeConfig` 明确 `language/showLineNumbers/tabSize/wrap`；`docs-code/lib/types/facade/f-document-code.d.ts` 提供配置读写；`docs-code-ui/lib/types/commands/set-font-family.command.d.ts` 的命令参数包含 unitId、blockId、fontFamily。入口仍沿用[已有完整清点](DOC-13-14-16-17-code-popmenus.md)，本批新增 Ribbon 根、上下文根、按钮和公开命令均为 0。
- Microsoft [Paragraph.TabStops](https://learn.microsoft.com/en-us/office/vba/api/word.paragraph.tabstops) 与 [Wordprocessing Tabs](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tabs?view=openxml-3.0.1)：自定义停站属于段落，且不同样式层级的停站会合成。
- Microsoft [TabChar](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tabchar?view=openxml-3.0.1) 与 [DefaultTabStop](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.defaulttabstop?view=openxml-3.0.1)：先使用当前位置之后的自定义停站；超过全部自定义停站后使用文档默认间隔的下一整数倍。文档缺省间隔是 720 twips，不能用最后两个自定义停站的差推算其后的间隔。
- 浏览器来源：[FontFaceSet.load](https://developer.mozilla.org/en-US/docs/Web/API/FontFaceSet/load)、[Document.fonts](https://developer.mozilla.org/en-US/docs/Web/API/Document/fonts)、[FontFaceSet.check](https://developer.mozilla.org/en-US/docs/Web/API/FontFaceSet/check)。字体加载和 ready 不证明指定的系统字体存在，也不证明实际 glyph 没有回退。本批使用浏览器为声明 CSS 选择的字体度量，不声称识别了真实回退字体文件。
- 已读取的本地 Duke 0.6.5：`src/model.rs` 的 `ParagraphStyle.tab_stops`、`ParagraphTabStop`、`DocumentMetadata.default_tab_stop_twips`；`src/parse/metadata.rs`、`src/parse/style.rs` 的原生读取/样式合成。前端复用解析 DTO，不添加 XML 解析器。

Microsoft 的段落停站语义是本批选择的可观察目标。代码段首文本运行决定该段落的字体、字号、粗斜体和上下标缩放基准；其他文本运行继续保留各自格式。此前 Canvas 按每个 Tab 所在运行分别建网格，混合字号会产生不同网格；单一原生段落无法同时表达这种逐运行的重复停站。本批统一代码段落网格，普通段落与 TOC 停站语义保持各自路径。是否符合全部闭源 Univer 混合格式交互仍待核实。

## 已落盘的链路

1. [document-code-tabs.ts](../../packages/office-studio/src/features/document/code-blocks/document-code-tabs.ts) 提供无 DOM 的段首字体描述、原生停站基线、停站推进和正文指纹。Canvas 的代码段落使用同一描述和空格样本。整个样本宽度一次量化到 twip，再用于 Canvas 和 DOCX，避免每个停站重复舍入积累误差；原始 Tab 始终是一个 UTF-16 字符。
2. [document-paragraph-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-layout.ts) 将代码基准传给 [document-text-layout.ts](../../packages/office-studio/src/features/document/layout/document-text-layout.ts)。停站位置考虑段落首行/续行缩进；软换行后重新使用同一网格，不使用剩余后缀的首运行改变基准。
3. [document-block-measurement.ts](../../packages/office-studio/src/features/document/layout/document-block-measurement.ts)、[document-table-measurement.ts](../../packages/office-studio/src/features/document/layout/document-table-measurement.ts)、[document-table-layout.ts](../../packages/office-studio/src/features/document/layout/document-table-layout.ts) 与 [document-block-layout.ts](../../packages/office-studio/src/features/document/layout/document-block-layout.ts) 传递相同代码配置到子表格。原先代码上下文在表格测量调用时丢失；现在正文、相对宿主、嵌套表、Quote/Callout/独立栏内的代码段落共用同一测量。 [document-table-intrinsic-widths.ts](../../packages/office-studio/src/features/document/layout/document-table-intrinsic-widths.ts) 也复用段落测量，计入结构容器内内容及既有 inset，保持未换行代码的最小宽度约束。
4. [document-code-tab-export.ts](../../packages/office-studio/src/features/document/services/document-code-tab-export.ts) 遍历正文、实际输出的 story、note、活动及暂存 note decoration 和全部嵌套内容。它按当前字体用到的 Unicode 字符集合调用字体加载，再等待 ready，使用严格 Canvas2D；没有真实上下文时明确失败。原有显示用的缺失 Canvas 近似回退不进入导出度量。
5. 导出准备只返回派生候选，在 `metadata.officeCodeTabMetrics` 附加 DTO；原模型、内容历史、dirty/savepoint 和原生 SDT 作者属性都不写入此 DTO。 [exportService.ts](../../packages/office-studio/src/services/exportService.ts) 的 Docs 分支等待准备后走既有写出 Worker。字体准备具有 signal、超时、owner/版本检查和任务代次；新导出/重置取消旧准备。WASM 写出继续使用现有 terminate/recreate 策略。
6. [docx_code_tab_metrics.rs](../../crates/office-writer/src/docx_code_tab_metrics.rs) 校验来源、版本、段落身份、当前 tabSize、段首字体、正文 UTF-16 长度/指纹以及全部运行的字体/文本分区绑定。混合运行的字号/字体或分区改变也会拒绝旧 extent。多余、重复、未消费或陈旧的度量明确失败。
7. [docx_structures.rs](../../crates/office-writer/src/docx_structures.rs) 将代码上下文传到真实后代段落，嵌套代码容器使用自己的配置，生成的行号/图标不成为作者度量目标。同一个段落只消费一次度量。 [docx_structure_code.rs](../../crates/office-writer/src/docx_structure_code.rs) 保留当前显式运行字体，按真实度量生成 `w:tabs`，删除固定 `tabSize * 8px` 路径；合并时保留外来属性和 children，并用 clear 停站抵消会打断新网格的继承来源。不能无损保留的额外扩展停站明确拒绝丢弃。
8. [documentStructures.ts](../../packages/office-studio/src/parser/documentStructures.ts) 从刚读取的当前原生段落捕获字体、tabSize、Duke 已解析的停站及默认间隔。覆盖嵌套结构和表格，全部来自实际当前内容，不把旧正文放入来源。 [model.rs](../../crates/office-parser/src/model.rs) / [parser.rs](../../crates/office-parser/src/parser.rs) 的 Docs DTO 新增可选 `defaultTabStopTwips`，[contracts.ts](../../packages/office-studio/src/parser/contracts.ts) 对齐此字段；normalizer 已有 source 保留路径接住它。 [docx.rs](../../crates/office-writer/src/docx.rs) 将当前原生默认值写回 settings，并汇总代码投影诊断。

## DTO、预算和来源边界

`officeCodeTabMetrics` 是版本 1 的派生导出输入：

| 字段 | 约束/用途 |
| --- | --- |
| `source.kind/id` | `canvas2d` 或 `native` 测量适配来源及非空来源 ID；native 表示调用方提供度量，不表示已识别系统字体 |
| `entries[].paragraphId/tabSize/font` | 当前唯一段落、1–16 整数 Tab 配置和段首实际字体描述 |
| `advancePx/extentPx` | 有限正值；advance 对齐 1/15px，extent 覆盖当前不换行逻辑行及缩进/一格余量 |
| `textHash/textLength` | FNV-1a UTF-16 指纹和长度，用于拒绝 extent 的陈旧正文来源；不是安全摘要 |
| `runFonts` | 所有运行的字体、东亚字体、字号、粗斜体、上下标及 UTF-16 分区长度；防止后续混合运行变更误用旧宽度 |

每段最多 16,384 个停站，Rust 汇总最多 1,000,000 个；超过预算明确失败，不能只写前 64 个后让尾部悄悄回落到默认间隔。浏览器按任务工作内存预算约束源文本和停站预计开销，支持段间让出、取消和超时。DTO 随既有快照 JSON 输入写出 Worker，没有新 Worker/WASM envelope，没有新增依赖或安装商业 SDK。

原生 `officeCodeTabSource` 仅是持久来源基线，包含当前配置、段首字体、已解析停站和默认间隔，不含正文。字体/字号/tabSize 或停站来源改变会自动使它失效；公开字号命令、撤销重做和内部保存沿用既有内容事务。

本批首先接通已证实当前的 left/无 leader 原生停站，并在最后一个停站之后按文档默认间隔推进；后续续批已加入 right/center 与五种既有 leader 类型，见上方链接。十进制、bar、未知对齐或 leader 仍完整保留来源并返回 `DOCX_CODE_NATIVE_TABS_CANVAS_DIFFERENCE`；完整 Canvas 对应行为仍未完成。

直接原生 Rust 调用可以显式提供相同度量 DTO。无当前度量且无法证明原生来源仍适用时，保留真实 Tab 正文和当前原生/默认停站，返回 `DOCX_CODE_TAB_METRICS_MISSING`；不生成替代的固定近似网格。这种有诊断的内容保留不是 tabSize 对齐验收。

## 草稿与静态结果

| 文件 | 本批新增声明 / 展开用例 | 覆盖 |
| --- | ---: | --- |
| [document-code-tabs.contract.test.mjs](../../packages/office-studio/tests/document-code-tabs.contract.test.mjs) | 18 / 18 | 混合格式/UTF-16、原生默认尾部、基线失效、普通段落隔离、字体等待/字符覆盖、取消/owner/失败、长行预算、宿主过滤、嵌套表/结构、真实公共字号命令/历史/内部重开 |
| [docx_code_tabs_tests.rs](../../crates/office-writer/src/docx_code_tabs_tests.rs) | 11 / 11 | 真实 ZIP/测量 DTO、字体/运行分区/正文失效、来源/预算/重复身份、超过旧 64 停站、原生默认、扩展属性/继承清除、未知原生停站诊断、嵌套唯一消费 |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 3 / 3（文件共 15） | writer→真实 ZIP→Duke parser 的停站/字体/默认设置；模拟外部原生 XML 编辑 |
| [document-structured-workbench.browser.test.mjs](../../packages/office-studio/tests/document-structured-workbench.browser.test.mjs) | 2 / 3（文件共 44 / 45） | 两种声明字体的真实 Canvas/Ant 输入、撤销重做、真实 WASM Worker DOCX 导出/解析重开；字号变更的单历史和再次导出 |

另修改 [docx_structures_tests.rs](../../crates/office-writer/src/docx_structures_tests.rs) 两条既有草稿，移除以固定 8px 换算结果为成功依据的断言；该文件仍为 16 条，不计新增声明。运行均为 0；Mock 字体不是浏览器结果，ZIP XML 编辑也不是独立 Word/LibreOffice 验收。

本批静态收尾覆盖 26 个文件：9 个 Rust、14 个 TS/mjs、3 份证据。Rust 用只读 `rustfmt --emit stdout --config skip_children=true` 解析；14 段脚本及 1 段浏览器内嵌模块语法、142 处本地 import/export、26 处 Rust 模块路径、100 个相对文档链接均无错误；新增代码空白检查与 `git diff --check` 无错误，只有既有 LF/CRLF 提示。未执行测试、类型检查、构建、Cargo/WASM、dev、浏览器、Office 或性能基准。

## 保留的未完成和未验收项

- 后续续批已推进 right/center 与既有 leader；十进制/bar/未知原生停站的完整 Canvas 效果仍未完成，已保来源并给出具体诊断。
- 浏览器与 Word 的字体可用性、shaping、上下标缩放和换行可能不同。保持真实 Tab/字体与测得停站不等于 Office 像素一致；尤其超过 64 个自定义停站的消费程序行为尚未核实，不从本项目预算推导 Office 容量。
- 字体测量必须调用浏览器平台；Rust DTO 校验不充当独立字体引擎。非常长单段的主线程测量、段间让出粒度、缓存/停站峰值以及 Worker/WASM 复制仍需同一数据集实测，不能宣称已优化或全程零拷贝。
- JSON/UTF-8 输入、结构化字体度量和现有 Worker/WASM 边界均仍有实际复制；本批没有变更出站 buffer lease 协议。
- 传统/现代、复杂 Code 对象/表格/分页/语法着色、字体替换、主题、真实 Windows IME、独立 Office 往返和大样本性能统一验收。新 parser/writer 产物需在统一验证阶段重新生成，本批没有生成它们。
- 无新增可替换 UI 控件；Canvas 输入继续使用现有 `antdv-next` 输入桥、统一 ConfigProvider 和主题。草稿中的真实输入/焦点场景尚未运行，不能用复用组件或静态结果代替行为验收。
