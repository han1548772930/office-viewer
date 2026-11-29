# DOC-13/22：原生逻辑停站与段落方向来源

日期：2026-11-29。**已接通真实来源和 LTR start/end；未验收。新增 19 条草稿声明 / 19 个展开用例，运行 0。**

继续[decimal/bar 批](DOC-13-22-code-decimal-bars-2026-11-29.md)后的来源断点。固定 Univer v1.6.0 Code 公共配置/字体命令及完整入口清点复用[字体度量专项](DOC-13-22-code-tab-metrics-2026-11-29.md)与[Code 入口记录](DOC-13-14-16-17-code-popmenus.md)；本批无 Ribbon/上下文根、UI 控件或公开命令增量，全部 65 组继续未验收。

## 已核实依据

- 本地 Duke 0.6.5 的 `src/model.rs::ParagraphTabStopAlignment` 只建模 clear/left/center/right/decimal/bar，`src/parse/styles.rs` 和 `src/parse/util.rs` 无法保留原始 start/end/num，未知值会归到 left。当前 `ParagraphStyle` 没有段落 `w:bidi` 字段，不能从运行字体或语言推断方向。
- Microsoft [MS-OI29500 ST_TabJc](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/5c5c4a0a-02ba-44d7-a0f2-c101221ce4a8) 说明 Word 将 left/right 按 start/end 解释；[TabStop](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tabstop?view=openxml-3.0.1) 的位置从当前段落 leading edge 测量，LTR 和 RTL 的 leading edge 不同；[TabStopValues](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tabstopvalues?view=openxml-3.0.1) 单列 start/end/num。
- 方向来自当前原生段落属性及实际段落样式链。LTR start/end 可以明确落到现有左/右锚点；RTL 还需要真实 Unicode 双向排序、shaping、混合运行和光标几何，单纯反转字符不满足这些契约。本批没有声称完成 RTL 排版。

## 生产链路

1. [document_tab_source.rs](../../crates/office-parser/src/document_tab_source.rs) 复用既有 bounded 原生 XML 与 expanded-name 工具，只读取段落 pPr 和 styles part 的段落属性，不解析复制正文。读取真实 docDefaults、缺省段落样式、basedOn 链、直接属性和 clear 停站，检查重复身份、循环/深度、非法 CT_OnOff 和停站预算。原始 val/leader 字符串保留，未知类型不再伪装为 left。
2. Duke 已解析的 numbering/table-style 停站作为既有来源输入；原生段落 defaults/style/direct 值按相同位置覆盖/清除，补回其枚举无法表达的值。完整 pPr 和样式资源仍是来源权威，新 DTO 不含正文或第二份编辑树。
3. [document_paragraph_source.rs](../../crates/office-parser/src/document_paragraph_source.rs) 在原有每个真实 block host 的来源恢复中加入 `details.officeParagraphTabs: { version:1, direction:'ltr'|'rtl', stops }`。来源未解析成功时保留完整原生属性并给出 parser 诊断，不把未核实值报告为完成。此字段属于已有 raw details/source 保留路径，未修改共享领域模型或 parser 公共 contracts 文件。
4. [document-code-tabs.ts](../../packages/office-studio/src/features/document/code-blocks/document-code-tabs.ts) 优先读取当前 `officeParagraphTabs`，不在前端解析 XML。水合基线捕获实际 direction 和逻辑 stops；方向或停站变更会失效旧基线。LTR 的 start/end 分别投影到已有 left/right 布局，正文与来源仍保留原字符串。
5. [document-code-tab-export.ts](../../packages/office-studio/src/features/document/services/document-code-tab-export.ts) 不为实际 RTL 段落生成 LTR 字体网格。 [docx_code_tab_metrics.rs](../../crates/office-writer/src/docx_code_tab_metrics.rs) 将当前原生 stops/direction 纳入来源新鲜度判断。
6. [docx_structure_code.rs](../../crates/office-writer/src/docx_structure_code.rs) 继续写出原始 start/end；已证实 LTR 路径不再报未映射 Canvas。RTL 的原生字体、文本、方向和停站保留，并报告 `DOCX_CODE_RTL_TABS_UNMAPPED`。如果旧快照缺少方向 DTO、却携带实际 `pPr/bidi` 和 LTR 度量，writer 在实际合并属性阶段拒绝用它覆盖原生停站，返回 `DOCX_CODE_RTL_TAB_METRICS_INCOMPATIBLE`，输入原模型保持。

`officeParagraphTabs` 和 `officeCodeTabSource.direction` 是原生来源/基线，不是新的编辑方向命令；没有新 Worker/WASM envelope、持久化版本、商业依赖或 UI 控件。外部 Office 编辑后的当前来源在下一次真实解析时重新建立。

## 草稿与静态结果

| 文件 | 新增声明 / 展开 | 内容 |
| --- | ---: | --- |
| [document_tab_source_tests.rs](../../crates/office-parser/src/document_tab_source_tests.rs) | 6 / 6 | 实际 start/end/未知 leader、defaults/basedOn/direct/clear、缺省段落样式 bidi、循环/非法值、foreign namespace、Duke table/numbering 来源保持 |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 2 / 2（文件现 18） | 真实 writer ZIP→原生 start/end/bidi 编辑→Duke parser；实际包 styles part 的默认方向/逻辑停站继承 |
| [document-code-native-direction.contract.test.mjs](../../packages/office-studio/tests/document-code-native-direction.contract.test.mjs) | 6 / 6 | 原始类型优先、LTR 锚点、来源方向/失效、RTL 不生成 LTR 度量、水合不恢复正文、未知类型保持 |
| [docx_code_direction_tests.rs](../../crates/office-writer/src/docx_code_direction_tests.rs) | 4 / 4 | LTR 实际 XML、RTL 保源/诊断、旧 raw RTL 拒绝 LTR 覆盖、未知 enum 不被掩盖 |
| [document-structured-workbench.browser.test.mjs](../../packages/office-studio/tests/document-structured-workbench.browser.test.mjs) | 1 / 1（文件现 47 / 48） | 实际 LTR start/end 的 Canvas 输入/历史、真实 WASM writer/parser 导出重开、原始逻辑类型和锚点保持 |

以上均未执行。Rust roundtrip 对 XML 的编辑模拟外部程序修改，不等于独立 Word/LibreOffice 验收；RTL 合同只验证来源/诊断和拒绝错误覆盖，不是 RTL 渲染成功。

本批只读静态收尾覆盖 13 文件：8 Rust、4 TS/mjs、1 份专项。Rust 解析、4 段脚本和 1 段浏览器内嵌模块语法、38 处本地 import/export、12 处 Rust 模块路径、14 个相对文档链接、空白/diff 检查均无错误，仅既有 LF/CRLF 提示。测试、类型、前端/Rust/WASM 构建、dev、浏览器、Office 和性能基准均未运行。

## 未完成项与边界

- 完整 RTL/bidi/shaping、混合脚本编辑光标/选区、RTL 原生停站、num/list 停站仍是实际计算内核与布局工作，不能用本批来源或 warning 取代最终能力。当前 RTL 仍按已有 Canvas 路径展示并明确诊断差异。
- 表格条件样式、复杂 numbering 与段落样式优先级、linked/dormant story 旧快照、缺少新方向 DTO 的历史样本继续需要源样本核实；本文不把 raw source 恢复等同于所有继承场景验收。
- 原生解析新增控制 DTO 有正常对象/序列化成本；无本批大样本时间、主线程长任务、Worker/WASM 复制或内存证据，不声称性能优化或零拷贝。
- decimal 隐含 Tab、bar/grid 同位冲突和全部前批 Office/主题/IME/两后端/打印/性能验证继续按各专项推进，目标没有缩减。
