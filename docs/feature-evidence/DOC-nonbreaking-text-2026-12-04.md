# Docs 非断行文本纠错（2026-12-04，未验收）

本项复用已有特殊字符命令和正文/辅助故事模型，不新增 Ribbon 根入口。新增键盘入口两类：`Ctrl/Meta+Shift+Space` 插入 U+00A0 不换行空格，`Ctrl/Meta+Shift+Minus` 插入 U+2011 非断行连字符。正文、富内容故事/注释等统一 host 走正文输入桥，legacy 页眉页脚走故事输入桥；实际键盘验收仍未执行。

## ONLYOFFICE 证据

- 固定封装仓库 `E:\rust_test\onlyoffice-web-comp`，提交 `99dbe255893b82fba46b82b337c571eb7d41f668`，`public/packages/onlyoffice/9.4.0-develop/sdkjs/word/sdk-all.js`（9.4.0 build 129）。同一文件 SHA256 `4194573B1A9F673E4C543A3B61D2CD6A908022F19212251557FDC8FF0DB82FAC`；此次定点读取快捷键、字符创建和断行标记，未重新全量扫描 Univer。
- Word 快捷键表 `f[Asc.kb.gwb]` / `f[Asc.kb.fwb]` 对应 `NonBreakingSpace` / `NonBreakingHyphen`，分别使用 Space / Minus，带 Ctrl+Shift。SDK `case Asc.kb.fwb` 调用带历史事务的字符插入；`AscWord.cpc` 创建字码 45 后调用 `o2c(false)` 清除可断行标记。空格处理生成字码 160。SDK 使用字符标记表示不可断行，本项目以标准 U+2011 表示该语义，不能把存储形式差异本身算作错误。
- 固定转换仓库 `E:\rust_test\onlyoffice-x2t-wasm`，提交 `17bd0351dd86be42e98382086938e18969a4e7ab`，`core/OOXML/DocxFormat/Logic/Run.cpp:146,174,337,368` 分别识别 `noBreakHyphen` / `softHyphen`。软连字符与非断行连字符是不同能力，不能以其中一项代替另一项。
- 此处依据可观察快捷键和字符规则独立表达实现，未复制 SDK 代码、字体或资源。封装仓库根许可证不代表 embedded SDK 可直接重新分发；`web-apps` 的 AGPLv3 也不用于替代该判断。本次没有引入 SDK 运行时或第二权威引擎。

## 原行为及修正

原 `wrapRunSteps` 把 U+00A0 / U+2011 当作普通非字母 token，既可在收集词组时拆开，也可在逐 glyph 溢出或最终物理行塑形宽度纠正时重新拆开。只有插入按钮并不能得到实际非断行行为。

[document-line-breaking.ts](../../packages/office-studio/src/features/document/layout/document-line-breaking.ts) 集中判断不可断行边界；[document-text-layout.ts](../../packages/office-studio/src/features/document/layout/document-text-layout.ts) 的词组收集、溢出提交和最终塑形宽度修正全部复用该规则。U+00A0、U+202F、U+2011 保护相邻边界；前一个字符是普通空格/可断连字符时保留显式断行机会。U+2060 / U+FEFF 连接相邻文本且沿用不可见字形规则；硬换行、制表符仍保留边界。最小不可断行片段超过列宽时允许该片段溢出，不在受保护边界偷偷拆行。源字符串、UTF-16 坐标、样式 run 和选区语义保留。U+202F/word joiner 的扩展边界仍需真实 Office 样本验收，未宣称逐字符完整重现 SDK。

[document-character-shortcuts.ts](../../packages/office-studio/src/features/document/controllers/document-character-shortcuts.ts) 只解释键盘修饰键；[DocumentCanvasViewport.vue](../../packages/office-studio/src/components/document/DocumentCanvasViewport.vue) 检查当前输入 owner、焦点、IME、只读和对象选择。legacy story 在发送前同步真实原生选区并重新检查模型。两种输入桥发出已有 `doc.command.insert-special-character`，Workbench 复用现有命令转换、能力/权限、pending marks、编辑事务、撤销重做与焦点恢复；没有添加空操作或单独内容历史。

## 草稿与验收状态

[document-nonbreaking-text.contract.test.js](../../packages/office-studio/tests/document-nonbreaking-text.contract.test.js) 有 14 个计划用例：五种不可断字符在两种 wordWrap 模式、超宽最小片段、CJK/astral UTF-16 坐标和跨样式 run、最终物理行再塑形、普通空格/连字符、硬换行、关闭自动折行及快捷键修饰键/AltGr 边界。合成度量只断言布局规则，不代表真实字体质量。

[document-story-input.browser.test.js](../../packages/office-studio/tests/document-story-input.browser.test.js) 新增 3 组声明、6 个计划用例：正文/flat/rich 页眉真实输入桥、两种字符插入与历史、pending marks、同模型 `saveModel` 重开、合成 composition、失活 owner 和拒绝编辑的页眉。`saveModel` 不是 DOCX 导出；合成事件不代表真实 Windows IME 验证。

测试、类型检查、构建、Rust/WASM、浏览器、Office 文件往返和性能均未执行。此次变更不声称性能优化；仍需统一验证真实字体/Worker 分页/WebGPU 与 Canvas2D、一段跨页/列、双向文本、超宽 span、Office 文件保真、焦点/真实 IME 和权限覆盖。

## 后续纠错：U+00AD 软连字符

同日继续处理之前确认的“永远隐藏”缺口。ONLYOFFICE 转换源码 `RunContent.cpp:498–517` 标明 `CSoftHyphen 17.3.3.29 (Part 1)` 并保留 `<w:softHyphen/>`；`BinaryWriterD.cpp:5215–5217,6676–6678` 保留独立 `c_oSerRunType::softHyphen` 标签；`RtfFile/OOXml/Reader/OOXParagraphElementReaders.cpp:879` 转为 `rsc_OptHyphen`。这些证据确认其是可选择的连字符机会。此次未定位混淆 Word SDK 的实际软连字符断行函数，条件显示语义按该 OOXML 条款与 Word 行为解释，不声称已完成 SDK 逐函数等价验证。

现在 [document-text-layout.ts](../../packages/office-studio/src/features/document/layout/document-text-layout.ts) 保留源 U+00AD，在软折行选中其后边界时才将该物理行的显示串替换为 `-`。普通段尾、硬换行和关闭自动折行均保持隐藏；附加连字符宽度参与最终物理行塑形与列宽检查，过宽时优先尝试更早的软连字符机会。不可在 U+00AD 之前建立新行。

[LayoutGlyph](../../packages/office-studio/src/features/document/layout/document-layout-types.ts) 新增可选 `displayText`，仅属于临时布局；`text`、`offset`、`end`、run 与作者模型仍为原始 UTF-16 字符。shaping 输入使用显示串，产生的 cluster 按同长源串重建 text/offset；隐藏 SHY 继续参与整段字体上下文。该可选字段通过现有布局图传递，没有新增 compute/WASM ABI。

[document-text-scene.ts](../../packages/office-studio/src/features/document/rendering/document-text-scene.ts) 将显示串用于原生方向文本与 Rust outline 的可见判断；[document-bidi-line.ts](../../packages/office-studio/src/features/document/layout/document-bidi-line.ts) 的物理行 L1/L2 使用显示字符类别，使已显示的连字符保留前方文本的嵌入层级。原生组中的隐藏 SHY 不再无条件截断同 run 的字体上下文。原始文本仍用于源覆盖检查、命中、选区、保存和重新分页。

主任务同步修正共享的 [sheet-shape-text-layout.ts](../../packages/office-studio/src/features/sheet-shapes/sheet-shape-text-layout.ts) 与 [sheet-shape-text-writing.ts](../../packages/office-studio/src/features/sheet-shapes/sheet-shape-text-writing.ts)：形状文本绘制/测量使用 `displayText`；竖排纯不可见字符为零宽，保留源区间/零宽 carets，不调用字体塑形或分配直立字宽。普通 Sheets 单元格 grapheme 类型不属于本契约。

新增 [document-soft-hyphen.contract.test.js](../../packages/office-studio/tests/document-soft-hyphen.contract.test.js) 八个未运行草稿，覆盖条件显形、硬/段尾、关闭软折行、宽度与较早断点、完整 cluster 到源坐标映射、跨 run 样式、原生场景、RTL 层级、Sheets stacked 共享链路与 Rust outline 纹理分支。outline 草稿只检查渲染边界，不表示运行过 Rust 字体算法。浏览器草稿再增加一个真实 Canvas/分页场景：窄列显示、加宽重新隐藏、源 offset 完整、`saveModel` 保留 U+00AD。原有非断行浏览器 6 例与此例共 7 例，均未执行。

软连字符本批状态为“实现与草稿已落盘，未验收”。真实字体 ligature、阿拉伯/混合双向、跨页/列继续排版、超窄列、Office DOCX 输入/写出和性能仍须统一验收；没有把这些能力记为已通过。

本批实际静态检查：非断行/准备边界 7 个 TS/JS 文件语法、34 个相对引用，Canvas script、解码浏览器 fixture 与首版 15 个证据链接均无失败；追加软连字符后另查 7 个 TS/JS 文件语法、41 个相对引用、更新的解码 fixture 与 22 个证据链接均无失败，Docs 范围 `git diff --check` 通过。上述均是只读语法/路径/diff 检查，未执行测试或类型检查。
