# DOC-13/22：原生代码停站对齐和前导符续接

日期：2026-11-29。**已修改生产链路；未验收。新增 10 条草稿声明 / 13 个参数展开用例，运行 0。**

本批继续[字体 Tab 度量批](DOC-13-22-code-tab-metrics-2026-11-29.md) 已明确的非 left/leader Canvas 差异，不重新清点或新增 Ribbon/上下文入口。固定 Univer v1.6.0 的 Code 配置/字体命令来源及入口契约复用该批和[既有完整入口记录](DOC-13-14-16-17-code-popmenus.md)；闭源原生停站行为不从按钮名推断。

## 可观察依据

- Microsoft [Using the ruler in Word](https://support.microsoft.com/en-us/word/using-the-ruler-in-word)：居中停站按后续文本中点定位，右停站按文本右端定位。
- Microsoft [Show dots or leaders between tabs](https://support.microsoft.com/en-us/word/show-dots-or-leaders-between-tabs)：Tab 的填充前导符独立于正文字符，并可逐停站设置。
- Microsoft [TabStop](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tabstop?view=openxml-3.0.1) / [TabStopValues](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tabstopvalues?view=openxml-3.0.1)：段落停站的类型、位置和 leader。 [Office 标准差异说明](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/5c5c4a0a-02ba-44d7-a0f2-c101221ce4a8) 另有 RTL 与十进制语义，不能由本批 LTR 左/中/右实现推断全部双向或十进制能力。
- 本地 Duke 0.6.5 的 `src/parse/styles.rs::parse_paragraph_tab_stops_from_xml` 会将无法识别的 leader 归到缺省 none，原始 pPr 仍由项目保留。writer 因此同时核对完整当前原生属性，不能只凭归一化枚举判定未知值已经支持。

## 当前真实改动

1. [document-code-tabs.ts](../../packages/office-studio/src/features/document/code-blocks/document-code-tabs.ts) 将已证明属于当前配置/字体的 left、center、right 原生停站投影为类型化布局值；支持 none、dot、hyphen、underscore、middleDot 的现有前导符类型。停站排序及重复位置归一化不修改来源。
2. [document-text-layout.ts](../../packages/office-studio/src/features/document/layout/document-text-layout.ts) 以当前 Tab 后、下一 Tab 或换行前的整个文本域宽度计算右端/中点锚点；混合运行继续使用自身字体和对象度量。段落首行/续行缩进沿用同一 origin。可换行且当前域与已有文本冲突时，先换行，再从该行重算同一原生停站；过宽域及跨页结果仍需真实 Office 样本核对。
3. 前导符直接复用 `tabLeaderGlyph` 和既有 [document-scene.ts](../../packages/office-studio/src/features/document/rendering/document-scene.ts) 的正文/辅助故事绘制与裁剪。正文仍只有一个 UTF-16 Tab；点/横线等是测量后的布局装饰，不写回源文本、模型历史、公开快照或 DOCX 字符串。超过最后一个原生自定义停站后仍使用原生文档默认间隔。
4. [docx_structure_code.rs](../../crates/office-writer/src/docx_structure_code.rs) 保持完整来源写出，已支持的左/中/右与上述 leader 不再触发“未映射 Canvas”诊断。十进制、bar、未知对齐/leader 继续保源并诊断。额外核对合并后的真实 pPr，所以即使上游将 `heavy` 等未识别 leader 归一化为 none，原始 XML 仍会触发明确诊断并完整保留。
5. [docx_structures.rs](../../crates/office-writer/src/docx_structures.rs) / [docx.rs](../../crates/office-writer/src/docx.rs) 仅调整内部属性适配器的 warning 收集参数。`officeCodeTabMetrics`、parser DTO、Worker 协议、公共命令、内容事务和保存格式没有新版本；所有编辑/撤销/重开继续复用上一批真实链路。

## 草稿与静态检查

| 文件 | 新增声明 / 展开 | 真实预期 |
| --- | ---: | --- |
| [document-code-native-tabs.contract.test.mjs](../../packages/office-studio/tests/document-code-native-tabs.contract.test.mjs) | 7 / 10 | 右端/中点/左端、四类 leader、混合字体、默认尾部、缩进 origin、冲突换行、十进制/bar/未知来源保持 |
| [docx_code_tabs_tests.rs](../../crates/office-writer/src/docx_code_tabs_tests.rs) | 2 / 2（文件现 13） | 三种对齐及五种 leader 的实际原生 XML 保留和诊断；Duke 枚举回退掩盖的原始 heavy leader 仍保留并诊断 |
| [document-structured-workbench.browser.test.mjs](../../packages/office-studio/tests/document-structured-workbench.browser.test.mjs) | 1 / 1（文件现 45 / 46） | 当前原生停站的真实 Canvas 锚点、Ant 输入、单历史/撤销重做，以及真实 WASM writer/parser Office 重开和来源保持 |

另更新上一批 [document-code-tabs.contract.test.mjs](../../packages/office-studio/tests/document-code-tabs.contract.test.mjs) 与 Rust 两条既有断言，把“右停站未支持”的预期替换为仍未支持的十进制来源；声明数量不变。全部草稿未运行，合成停站和 Mock 字体不是 Office 验收。

静态收尾覆盖 13 文件：5 Rust、5 TS/mjs、3 份证据。只读 Rust 解析、5 段脚本和 1 段浏览器内嵌模块语法、44 处本地 import/export、25 处 Rust 模块路径、88 个相对文档链接和空白/diff 检查均无错误，只有既有 LF/CRLF 提示。未运行测试、类型检查、前端/Rust/WASM 构建、dev、浏览器、Office 或性能基准。

## 保留差异

- 十进制分隔符和地区规则、bar 竖线停站、start/end/num 以及未知 leader 的完整 Canvas 表达仍需继续实现；来源已保留，不能用当前 fallback 宣称等价。
- 本批验证预期针对 LTR。完整 RTL/bidi、跨换行长域/内联对象、段落/节边界、source 样式链中的未知值、字体加载/替换、Word/LibreOffice 独立重开仍未验收。
- 前导符沿用测量字符重复绘制；其精确字形间距、连续线表现、上下标与 Office 像素效果仍需样本，不把语义接线记为像素一致。
- 无新增 UI 控件，继续使用既有 `antdv-next` 输入桥和 ConfigProvider。两渲染后端、输入法/焦点/主题、长域主线程耗时及内存/复制没有本批实测，65 组状态继续未验收。
