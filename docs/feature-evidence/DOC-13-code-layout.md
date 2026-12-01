# Docs 代码字体、原生停站与字段布局

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [DOC-03/13/22：结构化故事区中的真实页码字段与代码停站](#doc-03-13-22-code-field-display-2026-11-29)
- [DOC-13/22：十进制停站与原生竖线停站](#doc-13-22-code-decimal-bars-2026-11-29)
- [DOC-13/22：代码单元格的隐含十进制对齐](#doc-13-22-code-implicit-decimal-2026-11-29)
- [DOC-13/22：每条物理行的隐含十进制定位](#doc-13-22-code-implicit-lines-2026-11-29)
- [DOC-13/22：原生逻辑停站与段落方向来源](#doc-13-22-code-logical-tab-source-2026-11-29)
- [DOC-13/22：代码 Tab 的字体度量、原生停站与保存重开](#doc-13-22-code-tab-metrics-2026-11-29)
- [DOC-13/22：原生代码停站对齐和前导符续接](#doc-13-22-native-code-tab-alignment-2026-11-29)

<a id="doc-03-13-22-code-field-display-2026-11-29"></a>

<a id="doc-03-13-22-code-field-display-2026-11-29--doc-031322结构化故事区中的真实页码字段与代码停站"></a>

## DOC-03/13/22：结构化故事区中的真实页码字段与代码停站

日期：2026-11-29。状态：**生产链路已修正，未验收；新增 14 条草稿声明 / 22 个展开用例，运行 0。**

后续平坦 story 的原生字段锁/嵌套自动显示一致性见[原生字段锁续批](DOC-03-fields.md#doc-03-22-native-field-display-locks-2026-11-29)；本页保留第七批的实现与计数。

续接[每物理行隐含 decimal](DOC-13-code-layout.md#doc-13-22-code-implicit-lines-2026-11-29)。本批处理字段显示与代码排版的实际差异，无新增常规 Ribbon/上下文根、按钮、命令或可替换控件；65 组均未验收，完整 Pro 范围保留。

<a id="doc-03-13-22-code-field-display-2026-11-29--固定来源与具体差异"></a>

### 固定来源与具体差异

按 `eaf4cfa04fabdbcfc922c692f3450459f8a29546` 核对以下文件，目标路径与固定提交无差异：

- [header-footer-ribbon.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/menu/header-footer-ribbon.ts) 将已有页眉页脚上下文入口分为 insertion/navigation/options/position 与关闭，另按 FIELD 选择及 Edit 权限显示更新字段。入口计数沿已有完整清点。
- [insert-header-footer-field.command.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/docs-ui/src/commands/commands/insert-header-footer-field.command.ts) 的 `doc.command.insert-header-footer-field` 验证实际 segment、选区/版本与编辑权限，使用 PAGE/NUMPAGES/DATE/TIME 字段模型。
- [header-footer-field.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/engine-render/src/components/docs/layout/header-footer-field.ts) 在实际页面上下文派生 PAGE/NUMPAGES，按有序格式 switch 处理 Roman/Alphabetic/大小写；未知格式保留源 glyph。FIELD 边界保持模型身份，显示值与原缓存分开。
- [i-document-data.ts](https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/core/src/types/interfaces/i-document-data.ts) 的 `ITabStop`/`TabStopAlignment` 沿用已有入口模型，未定义 OOXML `num`。Microsoft [TabStopValues](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tabstopvalues?view=openxml-3.0.1) 与 [MS-DOC TabJC](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/362400c8-aeca-4ede-a0ec-3a9b976f0624) 仅证明 num/jcList 属于列表停站，不能由名称推导为普通 left 本文停站，仍不臆造定位。

Microsoft [Format field results](https://support.microsoft.com/en-us/word/format-field-results) 说明数字与大小写 switch、顺序及保留格式，并明确 PAGE 的 ArabicDash 结果，例如 `- 31 -`。本批在既有解析器中补该 PAGE switch；完整未实现数字格式继续保留为目标。

实际差异：普通 story 的已有解析器支持有序格式，而结构化 header/footer 的 `storyPageDisplay` 直接将 PAGE/NUMPAGES 转为阿拉伯数字。因此同一字段放进 Code、Quote、表格或分栏后可显示不同结果，并用错误的文本宽度计算 decimal/center/right 停站。

<a id="doc-03-13-22-code-field-display-2026-11-29--实现与数据边界"></a>

### 实现与数据边界

- [document-auxiliary-layout.ts](../../packages/office-studio/src/features/document/layout/document-auxiliary-layout.ts) 改为调用现有 `resolveDocumentPageFieldResult`，在布局副本中为当前物理页面解析字段。当前运行文本是未知指令的 fallback，不用可能陈旧的 metadata.cachedResult 替换真实结果。
- 结果与原文一致时不生成替换或 offset map，保留逐字符 UTF-16 索引；实际替换继续沿已有 `FieldDisplayMap` 将每个显示 glyph 映射回原缓存范围，页面/字母/罗马数字增加长度时也不写入作者内容。
- 归一化显式指向本段的 endBlockId 后处理，跨段字段仍保源。除了已存在的 native lock/nested 标志检查，再使用真实字段范围拓扑检查嵌套；未标 containsNestedFields 的外层 PAGE 同样不能覆盖内层字段。
- [document-page-field-result.ts](../../packages/office-studio/src/features/document/model/document-page-field-result.ts) 输入收窄到解析实际需要的字段/指令/缓存，调用者不必伪造 story 身份。新增 PAGE ArabicDash；NUMPAGES 对该未核实 switch 仍保原缓存。有序后续 switch 与未知内容拒绝语义保持。
- 格式化结果先进入同一运行/字形度量及分行，再由[代码 Tab 内核](../../packages/office-studio/src/features/document/layout/document-text-layout.ts) 计算实际 decimal/center/right 锚点；没有第二套排版或格式求值引擎。

原生 writer/parser 已有字段指令、结果、锁与真实 pPr 保存路径，本批补真实 Office 草稿核对其与布局的衔接。导出继续保存实际缓存文字和原指令，既有布局派生结果不冒充源缓存。公开字体命令、历史、内部保存及 Office 重开沿原路径，无领域模型、公共 DTO、Worker/WASM、依赖或 UI 增量；Ant 输入与 ConfigProvider 沿用。

<a id="doc-03-13-22-code-field-display-2026-11-29--草稿与检查"></a>

### 草稿与检查

| 文件 | 新增声明 / 展开 | 具体覆盖 |
| --- | ---: | --- |
| [document-code-field-layout.contract.test.js](../../packages/office-studio/tests/document-code-field-layout.contract.test.js) | 10 / 18 | 六种格式/页面结果和实际 decimal 宽度、center/right 的字段宽度、无变化和未知指令的原始偏移、三种 native 阻止来源、实际嵌套拓扑/同段 endBlockId、混合字体、跨物理行字段/首尾光标、PAGE ArabicDash 的有序与回退 |
| [document-structured-workbench.browser.test.js](../../packages/office-studio/tests/document-structured-workbench.browser.test.js) | 2 / 2（文件现 52 / 54） | 实际 header Code 的 Roman PAGE、公共字体命令/单历史/撤销重做、内部保存与 WASM Office 重开；未知格式保当前结果与偏移，实际 writer 修正陈旧缓存来源 |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 2 / 2（文件现 23） | header Code 的 Roman/ArabicDash/未知指令与真实 cached runs/decimal pPr；外部编辑真实 header XML 的指令/缓存/停站后，重开使用当前来源 |

上述声明/展开与实际运行分开统计，均未运行。只读静态收尾覆盖本批 7 个修改文件：4 份 TS/mjs、1 份 Rust、2 份证据；4 段脚本与 1 段浏览器内嵌模块语法、49 处本地 import/export、Rust 解析、1 处测试模块注册、21 个相对文档链接及空白/diff 均无错误，仅既有 LF/CRLF 提示。字段 fixture 两处指令解码后各保留一个真实反斜杠，4 个固定 Univer 源路径与目标提交无差异。没有执行测试、类型、构建、dev、浏览器、Office 或性能。

<a id="doc-03-13-22-code-field-display-2026-11-29--仍需推进"></a>

### 仍需推进

完整 num/list 停站、隐含 leader、原始 CR、复杂内联图像/LaTeX/note 标签、多片段避让、跨页 cell 与完整 RTL/shaping 沿前批缺口继续。本批未扩大到跨段数值字段更新或全部 Office 数字 switch。平坦 story 的 native 字段锁与嵌套自动显示已由上述第八批续接，SDT 内容锁与原生字段锁继续区分。

实际 Office/LibreOffice、双 Canvas 后端、字体/locale、跨页/栏、打印、Windows IME/主题/焦点和大样本性能/内存均未运行，保持未验收。

---

<a id="doc-13-22-code-decimal-bars-2026-11-29"></a>

<a id="doc-13-22-code-decimal-bars-2026-11-29--doc-1322十进制停站与原生竖线停站"></a>

## DOC-13/22：十进制停站与原生竖线停站

日期：2026-11-29。状态：**已实现本批具体链路，未验收；新增 16 条草稿声明 / 22 个展开用例，运行 0。**

继续[真实字体 Tab 度量](DOC-13-code-layout.md#doc-13-22-code-tab-metrics-2026-11-29)及[右/中停站与前导符](DOC-13-code-layout.md#doc-13-22-native-code-tab-alignment-2026-11-29)后的两个具体差异。本批不新增 Ribbon 根、上下文根、UI 控件或公共命令，固定 v1.6.0 的 Code 配置、字体命令及完整入口依据复用前两记录；全部 Pro 范围、65 组未验收和运行验证后置保持。

<a id="doc-13-22-code-decimal-bars-2026-11-29--来源与当前行为"></a>

### 来源与当前行为

Microsoft [MS-OI29500 ST_TabJc](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/5c5c4a0a-02ba-44d7-a0f2-c101221ce4a8) 说明：decimal 按后续文本中的第一个小数分隔符定位；不存在小数分隔符时，Word 按后续首个数值的末位之后的隐含分隔符定位。还说明了单一 decimal 停站在表格单元格中可能隐含产生 Tab 的行为。本批显式 Tab 实现和仍未映射的隐含 Tab 分开记录。

Microsoft [Using the ruler in Word](https://support.microsoft.com/en-us/word/using-the-ruler-in-word) 说明 bar 停站只产生相应位置的竖线，不参与文本推进；即使没有输入 Tab 字符也绘制并打印。前导符与段落停站的官方依据仍见上一批，不从 bar 名称推断它占用字符或空白。

<a id="doc-13-22-code-decimal-bars-2026-11-29--已落盘"></a>

#### 已落盘

1. [document-code-decimal.ts](../../packages/office-studio/src/features/document/code-blocks/document-code-decimal.ts) 从平台 `Intl.NumberFormat` 取得小数和分组符号，作为布局派生数据。显式小数符优先；缺省时识别首个 Unicode 数值数字及合法相邻分组符号，UTF-16 锚点落在其末位之后；无数字时按当前域末端。不是另一个公式或数值解析引擎。
2. [document-code-tabs.ts](../../packages/office-studio/src/features/document/code-blocks/document-code-tabs.ts) 接 decimal 与 bar 类型。bar 独立于代码字体和重复网格：字体或 tabSize 改变时，只要当前原生停站来源仍匹配，它仍是当前段落装饰。bar 不进入定位停站数组，不截断 native default 间隔；所有原始来源保持。
3. [document-text-layout.ts](../../packages/office-studio/src/features/document/layout/document-text-layout.ts) 按当前 Tab 后文本域中锚点之前的真实混合运行宽度对齐。字形/UTF-16 索引、正文 Tab、前导符和普通段落路径保留。没有将数字格式写进正文或快照。
4. 竖线进入 [document-layout-types.ts](../../packages/office-studio/src/features/document/layout/document-layout-types.ts) 的 `RawLine/LayoutLine.tabBars`（内部布局，绝对 Canvas x 坐标），每行即使没有 Tab 也能生成。 [document-paragraph-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-layout.ts)、[document-block-measurement.ts](../../packages/office-studio/src/features/document/layout/document-block-measurement.ts) 保持段落/legacy code inset；[document-page-arrangement.ts](../../packages/office-studio/src/features/document/layout/document-page-arrangement.ts) 保持混合页宽居中只移动一次；[document-code-scroll.ts](../../packages/office-studio/src/features/document/layout/document-code-scroll.ts) 将远处 bar 纳入真实横向滚动范围并与文本共用投影、裁剪。bar 不增加正文宽度、光标索引或历史。
5. [document-scene.ts](../../packages/office-studio/src/features/document/rendering/document-scene.ts) 在正文和辅助内容共用路径生成真实竖线绘制命令，包含当前文字颜色、缩放和页/单元格/代码滚动裁剪。仅 bar 可见时也不会被文本宽度判断漏画。两个渲染后端复用这些 scene 命令，未另建 DOM 控件。
6. [docx_structure_code.rs](../../crates/office-writer/src/docx_structure_code.rs) 保留当前 decimal/bar 原生来源。重建代码重复网格时单独保留 bar 和扩展属性，继承来源的 bar 不被写成 clear。若新重复停站与 bar 精确同位，当前明确拒绝并保留原模型，报 `DOCX_CODE_TAB_BAR_COLLISION`，不能静默覆盖其中之一。该冲突的等价 Office 表达仍需继续实现。
7. [docx_structures.rs](../../crates/office-writer/src/docx_structures.rs) 为内部代码属性适配传实际表格宿主标记；表格内仅一个 decimal 定位停站但正文没有 Tab 时，writer 保当前原生内容并报告 `DOCX_CODE_DECIMAL_IMPLICIT_TAB_UNMAPPED`，不伪造已对齐。显式 Tab/仅 bar 的已映射路径不报该诊断。

没有新增作者领域字段、parser 公共 DTO、Worker/WASM 协议或持久化版本。`tabBars` 和平台数值符号仅存在派生布局，不进入内容模型、历史、SDT 作者属性或内部保存。

<a id="doc-13-22-code-decimal-bars-2026-11-29--草稿与检查"></a>

### 草稿与检查

| 文件 | 新增声明 / 展开 | 覆盖 |
| --- | ---: | --- |
| [document-code-native-tabs.contract.test.js](../../packages/office-studio/tests/document-code-native-tabs.contract.test.js) | 9 / 15 | 点/逗号/窄空格/阿拉伯数字、隐含锚点、混合字体、无 Tab bar、字体变更、默认间隔、翻译/缩进、横向滚动/clip/scene、header/note、混合物理页宽 |
| [docx_code_decimal_bars_tests.rs](../../crates/office-writer/src/docx_code_decimal_bars_tests.rs) | 5 / 5 | 当前 decimal/bar 真实 ZIP、bar 不造字符、重建时保属性、同位冲突明确拒绝、实际表格隐含 Tab 的诊断 |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 1 / 1（文件现 16） | 模拟当前原生 decimal/bar 变更后，经真实 Duke parser 同时核对 typed 停站及完整 pPr 来源 |
| [document-structured-workbench.browser.test.js](../../packages/office-studio/tests/document-structured-workbench.browser.test.js) | 1 / 1（文件现 46 / 47） | 平台小数符的真实 Canvas 锚点和 scene 竖线、Ant 输入、单历史/撤销重做、真实 WASM writer/parser DOCX 重开 |

两条旧“decimal/bar 未支持”合同改成仍未支持的 list tab / unknown leader，既有声明数量不变。 [docx_code_tabs_tests.rs](../../crates/office-writer/src/docx_code_tabs_tests.rs) 只向同级测试模块共享夹具函数，仍为 13 条；新的五条在独立文件中。测试和运行验收次数均为 0。

本批只读静态核对覆盖 19 文件：5 Rust、13 TS/mjs、1 份专项；Rust 解析、13 段脚本及 1 段浏览器内嵌模块、117 处本地 import/export、8 处 Rust 模块路径、18 个相对文档链接、空白和 diff 检查均无错误，只有既有 LF/CRLF 提示。未执行测试、类型检查、前端/Rust/WASM 构建、dev、浏览器、Office 或性能基准。

<a id="doc-13-22-code-decimal-bars-2026-11-29--继续保留的缺口"></a>

### 继续保留的缺口

- start/end/num 和 RTL/bidi 不能凭运行语言或字体猜段落方向；固定原生 `pPr`、继承样式及布局方向仍需完整接线。本批没有把这部分宣称实现。
- 表格单一 decimal 停站的隐含 Tab 仍未映射，明确诊断；grid 与 bar 同位冲突当前拒绝，需要等价原生表达。两者都不缩减最终范围。
- 默认小数/分组符号采用当前浏览器平台，与另一台 Office 的区域设置可能不同；不修改原生停站来伪装跨地区等价。科学记数法、货币/复合数值、复杂脚本、RTL、跨行长域和内联对象的最终 Office 行为继续需要样本核实。
- bar 的行高范围、连续跨行拼接、打印、主题、两渲染后端、Windows IME/焦点、Office 独立重开及字体替换均未运行验收。无本批性能、主线程长任务、JS/WASM 内存或复制实测，不声称达标/优化/全程零拷贝。

---

<a id="doc-13-22-code-implicit-decimal-2026-11-29"></a>

<a id="doc-13-22-code-implicit-decimal-2026-11-29--doc-1322代码单元格的隐含十进制对齐"></a>

## DOC-13/22：代码单元格的隐含十进制对齐

日期：2026-11-29。状态：**当前单行场景已接通，未验收；新增 14 条草稿声明 / 14 个展开用例，运行 0。**

本页保留本批单行实现与计数；其后的手动/软换行与源后缀定位见[每物理行隐含 decimal 续批](DOC-13-code-layout.md#doc-13-22-code-implicit-lines-2026-11-29)，其中也记录隐含前导符绘制的新增反证和剩余边界。

继续[decimal/bar](DOC-13-code-layout.md#doc-13-22-code-decimal-bars-2026-11-29)与[逻辑停站/方向来源](DOC-13-code-layout.md#doc-13-22-code-logical-tab-source-2026-11-29)中的隐含 Tab 断点。固定 v1.6.0 Code 配置、字体命令及入口清点依据复用前述专项，本批无新增 Ribbon/上下文入口、公开命令或 UI 控件；全部 Pro 范围和 65 组未验收保持。

<a id="doc-13-22-code-implicit-decimal-2026-11-29--可观察来源与实现"></a>

### 可观察来源与实现

Microsoft [MS-OI29500 ST_TabJc](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/5c5c4a0a-02ba-44d7-a0f2-c101221ce4a8) 说明：表格单元格只有一个 decimal 停站时，Word 可自动产生隐含 Tab，将内容对齐到该停站；它不要求正文原来存在 Tab。本项目现代 Code 原生投影使用真实布局表格，因此这条行为直接影响其保存/重开。

- [document-code-tabs.ts](../../packages/office-studio/src/features/document/code-blocks/document-code-tabs.ts) 在**实际映射到表格的代码上下文、LTR、当前原生停站来源可证明未改变、只有一个无 leader 的 decimal 定位停站、非空且无实际 Tab/手动换行**时，产生派生 `implicitDecimal`。bar 不算定位停站，仍独立绘制。隐含锚点依赖当前原生 decimal 位置，所以字体、字号或代码 tabSize 改变后也能重新测量当前数字而保留相同原生位置。
- [document-paragraph-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-layout.ts) 只从已有现代代码/真实表格单元格上下文启用此行为；[document-block-measurement.ts](../../packages/office-studio/src/features/document/layout/document-block-measurement.ts) 同样将实际 cell 上下文传到 legacy code 段落。普通段落、正文 legacy code、没有原生证明、多个定位停站、空段落和多行不会凭名称自动获得隐含字符。源后缀和物理续行不重复引入首段偏移。
- [document-text-layout.ts](../../packages/office-studio/src/features/document/layout/document-text-layout.ts) 复用同一平台小数规则与混合字体度量，在内部 `RawLine.leadingAdvance` 记录起始空白。positionLine 将真实 glyph 放到该位置，并抑制额外段落居中/右对齐位移。正文、UTF-16 offset、选区、内容历史和文件文本始终不新增 Tab 或占位字符；第一逻辑光标仍落在第一个真实 glyph。起始留白过大时也不先制造一个空白物理行。
- [docx_code_tab_metrics.rs](../../crates/office-writer/src/docx_code_tab_metrics.rs) 将“原生属性当前归属”与“显式 Tab 的字体/tabSize 基线”分开：前者证明 decimal 原生位置仍有效，后者只服务显式重复网格。没有新增度量引擎或另一份权威内容。
- [docx_structure_code.rs](../../crates/office-writer/src/docx_structure_code.rs) 使用同样条件识别已映射的单行隐含场景，完整写回原生 decimal 停站与真实正文，不写 `<w:tab/>`，也不再为已映射路径报 `DOCX_CODE_DECIMAL_IMPLICIT_TAB_UNMAPPED`。多行、空段落、缺少原生归属证明或 RTL 的剩余路径仍保源并诊断。

这些标记仅存在派生布局/原生写出候选。无领域模型、parser 公共 DTO、Worker/WASM envelope、作者快照版本、依赖、可替换 UI 或命令增量。Canvas 输入继续复用 `antdv-next` 和统一 ConfigProvider。

<a id="doc-13-22-code-implicit-decimal-2026-11-29--草稿与检查"></a>

### 草稿与检查

| 文件 | 新增声明 / 展开 | 范围 |
| --- | ---: | --- |
| [document-code-implicit-lines.contract.test.js](../../packages/office-studio/tests/document-code-implicit-lines.contract.test.js) | 9 / 9 | 无逻辑字符的实际锚点、字体/字号/tabSize、普通/未证明/多停站隔离、实际 Tab/多行、源后缀、混合字体/bar、嵌套表/relative、首光标和源导出、实际 cell 中 legacy code |
| [docx_code_implicit_decimal_tests.rs](../../crates/office-writer/src/docx_code_implicit_decimal_tests.rs) | 3 / 3 | 实际单行原生 XML、不制造 Tab、字体/配置变更后保停站、未证明/多行/空段落的准确诊断 |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 1 / 1（文件现 19） | 当前单一 decimal 原生 cell 经真实 parser 重开仍没有逻辑 Tab，停站和当前正文保持 |
| [document-structured-workbench.browser.test.js](../../packages/office-studio/tests/document-structured-workbench.browser.test.js) | 1 / 1（文件现 48 / 49） | 实际 Canvas 数字锚点、Ant 输入/首光标、单历史/撤销重做、真实 WASM writer/parser DOCX 重开和无 Tab 保持 |

另修改旧 [docx_code_decimal_bars_tests.rs](../../crates/office-writer/src/docx_code_decimal_bars_tests.rs) 的既有诊断场景为尚未映射的多行，文件仍为 5 声明；前批历史记录由本专项中的新生产路径续接，不把该旧草稿再算新增。全部运行次数为 0。

本批只读静态收尾覆盖 13 文件：6 Rust、6 TS/mjs、1 份专项。Rust 解析、6 段脚本及 1 段浏览器内嵌模块、71 处本地 import/export、10 处 Rust 模块路径、13 个相对文档链接、空白/diff 检查均无错误，仅既有 LF/CRLF 提示。未执行测试、类型检查、前端/Rust/WASM 构建、dev、浏览器、Office 或性能基准。

<a id="doc-13-22-code-implicit-decimal-2026-11-29--仍需继续"></a>

### 仍需继续

- 多行、空段落、隐含 Tab 的非 none 前导符、RTL、复杂内联对象/字段/note 标签及单元格跨物理续页的完整隐含 decimal 行为仍需源样本和布局实现；没有用永久禁用入口或本批单行条件缩减完整目标。
- 字体/区域设置、自动换行长域与 Office 的具体重排、独立 Word/LibreOffice 打开/再保存尚未运行；Mock 字体和 XML 编辑不是验收。
- 继承来源、两渲染后端、主题、Windows IME/焦点、打印、大样本耗时/主线程长任务/复制/内存均未实测，继续未验收。完整 UAX#9/shaping、num 和 bar/grid 同位原生表达沿前批缺口继续推进。

---

<a id="doc-13-22-code-implicit-lines-2026-11-29"></a>

<a id="doc-13-22-code-implicit-lines-2026-11-29--doc-1322每条物理行的隐含十进制定位"></a>

## DOC-13/22：每条物理行的隐含十进制定位

日期：2026-11-29。状态：**已接生产链路，未验收；新增 19 条草稿声明 / 21 个展开用例，运行 0。**

后续结构化故事区的 PAGE/NUMPAGES 真实格式、字段范围与代码停站衔接见[字段显示续批](DOC-13-code-layout.md#doc-03-13-22-code-field-display-2026-11-29)，各批计数与验收状态分别保留。

接续[单行隐含 decimal](DOC-13-code-layout.md#doc-13-22-code-implicit-decimal-2026-11-29)。固定 Univer v1.6.0 的 Code 入口、配置/字体命令和表格投影合同沿用[字体 Tab 度量](DOC-13-code-layout.md#doc-13-22-code-tab-metrics-2026-11-29)与[原生停站](DOC-13-code-layout.md#doc-13-22-native-code-tab-alignment-2026-11-29)的清点。没有新增常规 Ribbon、上下文入口、公开命令或可替换控件；65 组均未验收，全部 Pro 范围保留。

<a id="doc-13-22-code-implicit-lines-2026-11-29--行为证据与边界"></a>

### 行为证据与边界

Microsoft [MS-OI29500 ST_TabJc](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/5c5c4a0a-02ba-44d7-a0f2-c101221ce4a8) 规定 Word 对单一 decimal 停站的表格单元格进行隐含 Tab 定位；没有小数分隔符时，取首个数值末位后的隐含小数位置。该文没有说明每物理行的重建或隐含前导符的绘制效果。

补充核对官方 LibreOffice 固定提交 `ea13a92b008ac0ae7806f4eccc605659261fed3b`（提交时间 2026-11-28T18:07:47Z），作为 Office 兼容行为的实现证据，未将它替代固定 Univer 入口合同或真实 Word 验收：

- [itrform2.cxx：WhichFirstPortion](https://github.com/LibreOffice/core/blob/ea13a92b008ac0ae7806f4eccc605659261fed3b/sw/source/core/text/itrform2.cxx#L1588) 在表格与 TAB_COMPAT 条件下于每行开头请求自动 decimal portion。
- [txttab.cxx：NewTabPortion / PostFormat](https://github.com/LibreOffice/core/blob/ea13a92b008ac0ae7806f4eccc605659261fed3b/sw/source/core/text/txttab.cxx#L275) 核对唯一 decimal 停站并在行尾按当前行内容调整；同文件行 495 起允许长后缀消耗定位留白，满行不强制溢出。
- [portab.hxx：SwAutoTabDecimalPortion](https://github.com/LibreOffice/core/blob/ea13a92b008ac0ae7806f4eccc605659261fed3b/sw/source/core/text/portab.hxx#L90) 的逻辑长度为零。虽然构造会传入 fill，[txttab.cxx 的 Paint](https://github.com/LibreOffice/core/blob/ea13a92b008ac0ae7806f4eccc605659261fed3b/sw/source/core/text/txttab.cxx#L619) 实际为空。因此 **fill 参数不是隐含前导符可见的证据**；没有据此生成装饰文字或假 Tab。Word 对该 fill 的可观察效果仍待核实。

本项目按现有 TypeScript/Canvas 布局重写行为，未复制 C++ 实现。具体换行、twip 舍入、兼容选项和边距外 Tab 是否与 Word/LibreOffice 一致仍需真实样本。

<a id="doc-13-22-code-implicit-lines-2026-11-29--生产改动"></a>

### 生产改动

- [document-code-tabs.ts](../../packages/office-studio/src/features/document/code-blocks/document-code-tabs.ts) 对已证明来源的 LTR、实际 Code 表格上下文、单一无 leader decimal 停站允许 LF 与 U+2028；实际 Tab、原始 CR、空源、未证明或失效来源仍按原有路径处理。bar 仍独立于定位停站。
- [document-text-layout.ts](../../packages/office-studio/src/features/document/layout/document-text-layout.ts) 先用实际可用宽度形成物理行，在 commit 时仅扫描该行的真实 glyph 计算 decimal/数值锚点，使用各运行实际字体。隐含留白只在内部 `RawLine.leadingAdvance` 中保存。软换行时留白限制在该行剩余宽度，满行可取零；nowrap 保留原生位置及可滚动内容宽度。零留白仍抑制额外段落居中/右对齐。空行不生成假 glyph，不重新扫描整个剩余段落或用空前缀行容纳偏移。
- 同一 `decimalAnchorWidth` 被显式 decimal Tab 和隐含行复用，继续使用已有平台 locale 规则，没有新增排版权威。UTF-16 start/end 与运行文本未变；LF/U+2028 只消耗原始换行字符，自动软换行不添加字符。
- [document-paragraph-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-layout.ts) 取消对 `lineIndex/baseOffset` 后续测量删除 implicit 标记的旧限制；实际首行/续行缩进和源后缀继续通过原有参数进入同一布局内核。相对块、表格、正文、辅助故事区与代码滚动沿原有 glyph 变换使用布局结果，无需另一套装饰变换。
- [docx_structure_code.rs](../../crates/office-writer/src/docx_structure_code.rs) 使用对应条件识别已映射的 LF/U+2028 多行，不再对该场景发 `DOCX_CODE_DECIMAL_IMPLICIT_TAB_UNMAPPED`；写回当前原生停站和真实 `<w:br/>`，不写隐含 `<w:tab/>`。现有 writer 将 U+2028 写成与 LF 相同的手动换行，Office 重开按 LF 核对，内部快照仍保持 U+2028。

没有领域模型、parser 公共 DTO、Worker/WASM、作者快照、依赖或 UI 增量。内容历史仍来自已有命令，现有 Canvas/Ant 输入与 ConfigProvider 不变。

<a id="doc-13-22-code-implicit-lines-2026-11-29--草稿与静态检查"></a>

### 草稿与静态检查

| 文件 | 新增声明 / 展开 | 范围 |
| --- | ---: | --- |
| [document-code-implicit-lines.contract.test.js](../../packages/office-studio/tests/document-code-implicit-lines.contract.test.js) | 12 / 13 | 两种手动换行、软换行/满行、长后缀、nowrap、首行/续行缩进、源后缀、空行、混合字体/bar、原始光标、相对平移/代码滚动、header/note、失效来源与隐含 leader 隔离 |
| [docx_code_implicit_decimal_tests.rs](../../crates/office-writer/src/docx_code_implicit_decimal_tests.rs) | 3 / 3（文件现 6） | 两种真实手动换行、wrap/字号/tabSize 后的原生停站、保留隐含 fill 及其未映射诊断 |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 2 / 2（文件现 21） | 原生多行与单一 decimal 的真实 writer/parser 重开、实际 ZIP 外部文本/停站修改后当前来源 |
| [document-structured-workbench.browser.test.js](../../packages/office-studio/tests/document-structured-workbench.browser.test.js) | 2 / 3（文件现 50 / 52） | 实际 Ant 输入、两种换行的第二行编辑、撤销/重做、内部保存与 Office 重开；软换行与真实字体命令/单历史/源字符无重复 |

另修正既有[单行合同](../../packages/office-studio/tests/document-code-implicit-lines.contract.test.js)和[decimal/bar 写出](../../crates/office-writer/src/docx_code_decimal_bars_tests.rs)中“多行仍未映射/续排无定位”的旧预期；剩余失败用例改为真实未证明来源、原始 CR、空源和隐含 leader，未重复计算为新增。

只读静态收尾覆盖本批 12 个修改文件：6 份 TS/mjs、4 份 Rust、2 份证据；6 段脚本与 1 段浏览器内嵌模块语法、65 处本地 import/export、Rust 解析、4 处相关 Rust 模块路径、27 个相对文档链接、空白/diff 核对均无错误，仅既有 LF/CRLF 提示。固定 Univer HEAD 仍为 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。以上仅为语法/路径核对，不是类型检查或测试通过。未执行测试、类型、前端/Rust/WASM 构建、dev、浏览器、Office 或性能；新增及修正草稿运行 0。

<a id="doc-13-22-code-implicit-lines-2026-11-29--继续推进的缺口"></a>

### 继续推进的缺口

- 隐含 Tab 的非 none leader 在 Word 中的实际绘制、空段落定位、原始 CR、复杂内联对象/字段/note 标签、图像避让的同一物理行多片段与跨页单元格完整行为仍需实现/样本核对；本批未把条件限制改写为最终范围。
- 完整 RTL/UAX#9/shaping、num 与 bar/grid 同位原生表达沿前批继续；不猜编号语义或构造无法证明的 OOXML。
- 实际 Word/LibreOffice 打开/再保存、跨页/跨栏具体排版、两渲染后端、主题/Windows IME/焦点/打印、字体/locale、性能和内存均未实测，全部保持未验收。

---

<a id="doc-13-22-code-logical-tab-source-2026-11-29"></a>

<a id="doc-13-22-code-logical-tab-source-2026-11-29--doc-1322原生逻辑停站与段落方向来源"></a>

## DOC-13/22：原生逻辑停站与段落方向来源

日期：2026-11-29。**已接通真实来源和 LTR start/end；未验收。新增 19 条草稿声明 / 19 个展开用例，运行 0。**

继续[decimal/bar 批](DOC-13-code-layout.md#doc-13-22-code-decimal-bars-2026-11-29)后的来源断点。固定 Univer v1.6.0 Code 公共配置/字体命令及完整入口清点复用[字体度量专项](DOC-13-code-layout.md#doc-13-22-code-tab-metrics-2026-11-29)与[Code 入口记录](DOC-13-14-16-17-blocks.md#doc-13-14-16-17-code-popmenus)；本批无 Ribbon/上下文根、UI 控件或公开命令增量，全部 65 组继续未验收。

<a id="doc-13-22-code-logical-tab-source-2026-11-29--已核实依据"></a>

### 已核实依据

- 本地 Duke 0.6.5 的 `src/model.rs::ParagraphTabStopAlignment` 只建模 clear/left/center/right/decimal/bar，`src/parse/styles.rs` 和 `src/parse/util.rs` 无法保留原始 start/end/num，未知值会归到 left。当前 `ParagraphStyle` 没有段落 `w:bidi` 字段，不能从运行字体或语言推断方向。
- Microsoft [MS-OI29500 ST_TabJc](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/5c5c4a0a-02ba-44d7-a0f2-c101221ce4a8) 说明 Word 将 left/right 按 start/end 解释；[TabStop](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tabstop?view=openxml-3.0.1) 的位置从当前段落 leading edge 测量，LTR 和 RTL 的 leading edge 不同；[TabStopValues](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tabstopvalues?view=openxml-3.0.1) 单列 start/end/num。
- 方向来自当前原生段落属性及实际段落样式链。LTR start/end 可以明确落到现有左/右锚点；RTL 还需要真实 Unicode 双向排序、shaping、混合运行和光标几何，单纯反转字符不满足这些契约。本批没有声称完成 RTL 排版。

<a id="doc-13-22-code-logical-tab-source-2026-11-29--生产链路"></a>

### 生产链路

1. [document_tab_source.rs](../../crates/office-parser/src/document_tab_source.rs) 复用既有 bounded 原生 XML 与 expanded-name 工具，只读取段落 pPr 和 styles part 的段落属性，不解析复制正文。读取真实 docDefaults、缺省段落样式、basedOn 链、直接属性和 clear 停站，检查重复身份、循环/深度、非法 CT_OnOff 和停站预算。原始 val/leader 字符串保留，未知类型不再伪装为 left。
2. Duke 已解析的 numbering/table-style 停站作为既有来源输入；原生段落 defaults/style/direct 值按相同位置覆盖/清除，补回其枚举无法表达的值。完整 pPr 和样式资源仍是来源权威，新 DTO 不含正文或第二份编辑树。
3. [document_paragraph_source.rs](../../crates/office-parser/src/document_paragraph_source.rs) 在原有每个真实 block host 的来源恢复中加入 `details.officeParagraphTabs: { version:1, direction:'ltr'|'rtl', stops }`。来源未解析成功时保留完整原生属性并给出 parser 诊断，不把未核实值报告为完成。此字段属于已有 raw details/source 保留路径，未修改共享领域模型或 parser 公共 contracts 文件。
4. [document-code-tabs.ts](../../packages/office-studio/src/features/document/code-blocks/document-code-tabs.ts) 优先读取当前 `officeParagraphTabs`，不在前端解析 XML。水合基线捕获实际 direction 和逻辑 stops；方向或停站变更会失效旧基线。LTR 的 start/end 分别投影到已有 left/right 布局，正文与来源仍保留原字符串。
5. [document-code-tab-export.ts](../../packages/office-studio/src/features/document/services/document-code-tab-export.ts) 不为实际 RTL 段落生成 LTR 字体网格。 [docx_code_tab_metrics.rs](../../crates/office-writer/src/docx_code_tab_metrics.rs) 将当前原生 stops/direction 纳入来源新鲜度判断。
6. [docx_structure_code.rs](../../crates/office-writer/src/docx_structure_code.rs) 继续写出原始 start/end；已证实 LTR 路径不再报未映射 Canvas。RTL 的原生字体、文本、方向和停站保留，并报告 `DOCX_CODE_RTL_TABS_UNMAPPED`。如果旧快照缺少方向 DTO、却携带实际 `pPr/bidi` 和 LTR 度量，writer 在实际合并属性阶段拒绝用它覆盖原生停站，返回 `DOCX_CODE_RTL_TAB_METRICS_INCOMPATIBLE`，输入原模型保持。

`officeParagraphTabs` 和 `officeCodeTabSource.direction` 是原生来源/基线，不是新的编辑方向命令；没有新 Worker/WASM envelope、持久化版本、商业依赖或 UI 控件。外部 Office 编辑后的当前来源在下一次真实解析时重新建立。

<a id="doc-13-22-code-logical-tab-source-2026-11-29--草稿与静态结果"></a>

### 草稿与静态结果

| 文件 | 新增声明 / 展开 | 内容 |
| --- | ---: | --- |
| [document_tab_source_tests.rs](../../crates/office-parser/src/document_tab_source_tests.rs) | 6 / 6 | 实际 start/end/未知 leader、defaults/basedOn/direct/clear、缺省段落样式 bidi、循环/非法值、foreign namespace、Duke table/numbering 来源保持 |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 2 / 2（文件现 18） | 真实 writer ZIP→原生 start/end/bidi 编辑→Duke parser；实际包 styles part 的默认方向/逻辑停站继承 |
| [document-code-native-tabs.contract.test.js](../../packages/office-studio/tests/document-code-native-tabs.contract.test.js) | 6 / 6 | 原始类型优先、LTR 锚点、来源方向/失效、RTL 不生成 LTR 度量、水合不恢复正文、未知类型保持 |
| [docx_code_direction_tests.rs](../../crates/office-writer/src/docx_code_direction_tests.rs) | 4 / 4 | LTR 实际 XML、RTL 保源/诊断、旧 raw RTL 拒绝 LTR 覆盖、未知 enum 不被掩盖 |
| [document-structured-workbench.browser.test.js](../../packages/office-studio/tests/document-structured-workbench.browser.test.js) | 1 / 1（文件现 47 / 48） | 实际 LTR start/end 的 Canvas 输入/历史、真实 WASM writer/parser 导出重开、原始逻辑类型和锚点保持 |

以上均未执行。Rust roundtrip 对 XML 的编辑模拟外部程序修改，不等于独立 Word/LibreOffice 验收；RTL 合同只验证来源/诊断和拒绝错误覆盖，不是 RTL 渲染成功。

本批只读静态收尾覆盖 13 文件：8 Rust、4 TS/mjs、1 份专项。Rust 解析、4 段脚本和 1 段浏览器内嵌模块语法、38 处本地 import/export、12 处 Rust 模块路径、14 个相对文档链接、空白/diff 检查均无错误，仅既有 LF/CRLF 提示。测试、类型、前端/Rust/WASM 构建、dev、浏览器、Office 和性能基准均未运行。

<a id="doc-13-22-code-logical-tab-source-2026-11-29--未完成项与边界"></a>

### 未完成项与边界

- 完整 RTL/bidi/shaping、混合脚本编辑光标/选区、RTL 原生停站、num/list 停站仍是实际计算内核与布局工作，不能用本批来源或 warning 取代最终能力。当前 RTL 仍按已有 Canvas 路径展示并明确诊断差异。
- 表格条件样式、复杂 numbering 与段落样式优先级、linked/dormant story 旧快照、缺少新方向 DTO 的历史样本继续需要源样本核实；本文不把 raw source 恢复等同于所有继承场景验收。
- 原生解析新增控制 DTO 有正常对象/序列化成本；无本批大样本时间、主线程长任务、Worker/WASM 复制或内存证据，不声称性能优化或零拷贝。
- decimal 隐含 Tab、bar/grid 同位冲突和全部前批 Office/主题/IME/两后端/打印/性能验证继续按各专项推进，目标没有缩减。

---

<a id="doc-13-22-code-tab-metrics-2026-11-29"></a>

<a id="doc-13-22-code-tab-metrics-2026-11-29--doc-1322代码-tab-的字体度量原生停站与保存重开"></a>

## DOC-13/22：代码 Tab 的字体度量、原生停站与保存重开

日期：2026-11-29。状态：**生产链路已修改，全部未验收；新增 34 条草稿声明 / 35 个参数展开用例，运行 0。**

本批继续[原生结构容器映射](DOC-13-14-16-17-office-layout.md#doc-13-14-16-17-22-native-structures-2026-11-29)，处理其中已记录的固定字符宽 Tab 断点。不改变全部 Sheets / Docs / Pro 范围、65 组未验收状态或后置统一验证安排。

后续[原生右/中停站与前导符批](DOC-13-code-layout.md#doc-13-22-native-code-tab-alignment-2026-11-29)继续补齐下述部分非 left/leader 差异；以下 34/35 是本批历史增量，不包含该续批。

<a id="doc-13-22-code-tab-metrics-2026-11-29--来源与选择"></a>

### 来源与选择

- 固定 Univer OSS：`E:/rust_test/univer`，v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。Code 属于独立发行的 Pro 包，没有据此推断闭源排版算法。
- 固定 Pro 类型：`.research.local/univer-1.6.0/packages/docs-code/lib/types/common/type.d.ts` 的 `IDocsCodeConfig` 明确 `language/showLineNumbers/tabSize/wrap`；`docs-code/lib/types/facade/f-document-code.d.ts` 提供配置读写；`docs-code-ui/lib/types/commands/set-font-family.command.d.ts` 的命令参数包含 unitId、blockId、fontFamily。入口仍沿用[已有完整清点](DOC-13-14-16-17-blocks.md#doc-13-14-16-17-code-popmenus)，本批新增 Ribbon 根、上下文根、按钮和公开命令均为 0。
- Microsoft [Paragraph.TabStops](https://learn.microsoft.com/en-us/office/vba/api/word.paragraph.tabstops) 与 [Wordprocessing Tabs](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tabs?view=openxml-3.0.1)：自定义停站属于段落，且不同样式层级的停站会合成。
- Microsoft [TabChar](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tabchar?view=openxml-3.0.1) 与 [DefaultTabStop](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.defaulttabstop?view=openxml-3.0.1)：先使用当前位置之后的自定义停站；超过全部自定义停站后使用文档默认间隔的下一整数倍。文档缺省间隔是 720 twips，不能用最后两个自定义停站的差推算其后的间隔。
- 浏览器来源：[FontFaceSet.load](https://developer.mozilla.org/en-US/docs/Web/API/FontFaceSet/load)、[Document.fonts](https://developer.mozilla.org/en-US/docs/Web/API/Document/fonts)、[FontFaceSet.check](https://developer.mozilla.org/en-US/docs/Web/API/FontFaceSet/check)。字体加载和 ready 不证明指定的系统字体存在，也不证明实际 glyph 没有回退。本批使用浏览器为声明 CSS 选择的字体度量，不声称识别了真实回退字体文件。
- 已读取的本地 Duke 0.6.5：`src/model.rs` 的 `ParagraphStyle.tab_stops`、`ParagraphTabStop`、`DocumentMetadata.default_tab_stop_twips`；`src/parse/metadata.rs`、`src/parse/style.rs` 的原生读取/样式合成。前端复用解析 DTO，不添加 XML 解析器。

Microsoft 的段落停站语义是本批选择的可观察目标。代码段首文本运行决定该段落的字体、字号、粗斜体和上下标缩放基准；其他文本运行继续保留各自格式。此前 Canvas 按每个 Tab 所在运行分别建网格，混合字号会产生不同网格；单一原生段落无法同时表达这种逐运行的重复停站。本批统一代码段落网格，普通段落与 TOC 停站语义保持各自路径。是否符合全部闭源 Univer 混合格式交互仍待核实。

<a id="doc-13-22-code-tab-metrics-2026-11-29--已落盘的链路"></a>

### 已落盘的链路

1. [document-code-tabs.ts](../../packages/office-studio/src/features/document/code-blocks/document-code-tabs.ts) 提供无 DOM 的段首字体描述、原生停站基线、停站推进和正文指纹。Canvas 的代码段落使用同一描述和空格样本。整个样本宽度一次量化到 twip，再用于 Canvas 和 DOCX，避免每个停站重复舍入积累误差；原始 Tab 始终是一个 UTF-16 字符。
2. [document-paragraph-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-layout.ts) 将代码基准传给 [document-text-layout.ts](../../packages/office-studio/src/features/document/layout/document-text-layout.ts)。停站位置考虑段落首行/续行缩进；软换行后重新使用同一网格，不使用剩余后缀的首运行改变基准。
3. [document-block-measurement.ts](../../packages/office-studio/src/features/document/layout/document-block-measurement.ts)、[document-table-measurement.ts](../../packages/office-studio/src/features/document/layout/document-table-measurement.ts)、[document-table-layout.ts](../../packages/office-studio/src/features/document/layout/document-table-layout.ts) 与 [document-block-layout.ts](../../packages/office-studio/src/features/document/layout/document-block-layout.ts) 传递相同代码配置到子表格。原先代码上下文在表格测量调用时丢失；现在正文、相对宿主、嵌套表、Quote/Callout/独立栏内的代码段落共用同一测量。 [document-table-intrinsic-widths.ts](../../packages/office-studio/src/features/document/layout/document-table-intrinsic-widths.ts) 也复用段落测量，计入结构容器内内容及既有 inset，保持未换行代码的最小宽度约束。
4. [document-code-tab-export.ts](../../packages/office-studio/src/features/document/services/document-code-tab-export.ts) 遍历正文、实际输出的 story、note、活动及暂存 note decoration 和全部嵌套内容。它按当前字体用到的 Unicode 字符集合调用字体加载，再等待 ready，使用严格 Canvas2D；没有真实上下文时明确失败。原有显示用的缺失 Canvas 近似回退不进入导出度量。
5. 导出准备只返回派生候选，在 `metadata.officeCodeTabMetrics` 附加 DTO；原模型、内容历史、dirty/savepoint 和原生 SDT 作者属性都不写入此 DTO。 [exportService.ts](../../packages/office-studio/src/services/exportService.ts) 的 Docs 分支等待准备后走既有写出 Worker。字体准备具有 signal、超时、owner/版本检查和任务代次；新导出/重置取消旧准备。WASM 写出继续使用现有 terminate/recreate 策略。
6. [docx_code_tab_metrics.rs](../../crates/office-writer/src/docx_code_tab_metrics.rs) 校验来源、版本、段落身份、当前 tabSize、段首字体、正文 UTF-16 长度/指纹以及全部运行的字体/文本分区绑定。混合运行的字号/字体或分区改变也会拒绝旧 extent。多余、重复、未消费或陈旧的度量明确失败。
7. [docx_structures.rs](../../crates/office-writer/src/docx_structures.rs) 将代码上下文传到真实后代段落，嵌套代码容器使用自己的配置，生成的行号/图标不成为作者度量目标。同一个段落只消费一次度量。 [docx_structure_code.rs](../../crates/office-writer/src/docx_structure_code.rs) 保留当前显式运行字体，按真实度量生成 `w:tabs`，删除固定 `tabSize * 8px` 路径；合并时保留外来属性和 children，并用 clear 停站抵消会打断新网格的继承来源。不能无损保留的额外扩展停站明确拒绝丢弃。
8. [documentStructures.ts](../../packages/office-studio/src/parser/documentStructures.ts) 从刚读取的当前原生段落捕获字体、tabSize、Duke 已解析的停站及默认间隔。覆盖嵌套结构和表格，全部来自实际当前内容，不把旧正文放入来源。 [model.rs](../../crates/office-parser/src/model.rs) / [parser.rs](../../crates/office-parser/src/parser.rs) 的 Docs DTO 新增可选 `defaultTabStopTwips`，[contracts.ts](../../packages/office-studio/src/parser/contracts.ts) 对齐此字段；normalizer 已有 source 保留路径接住它。 [docx.rs](../../crates/office-writer/src/docx.rs) 将当前原生默认值写回 settings，并汇总代码投影诊断。

<a id="doc-13-22-code-tab-metrics-2026-11-29--dto预算和来源边界"></a>

### DTO、预算和来源边界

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

<a id="doc-13-22-code-tab-metrics-2026-11-29--草稿与静态结果"></a>

### 草稿与静态结果

| 文件 | 本批新增声明 / 展开用例 | 覆盖 |
| --- | ---: | --- |
| [document-code-tabs.contract.test.js](../../packages/office-studio/tests/document-code-tabs.contract.test.js) | 18 / 18 | 混合格式/UTF-16、原生默认尾部、基线失效、普通段落隔离、字体等待/字符覆盖、取消/owner/失败、长行预算、宿主过滤、嵌套表/结构、真实公共字号命令/历史/内部重开 |
| [docx_code_tabs_tests.rs](../../crates/office-writer/src/docx_code_tabs_tests.rs) | 11 / 11 | 真实 ZIP/测量 DTO、字体/运行分区/正文失效、来源/预算/重复身份、超过旧 64 停站、原生默认、扩展属性/继承清除、未知原生停站诊断、嵌套唯一消费 |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 3 / 3（文件共 15） | writer→真实 ZIP→Duke parser 的停站/字体/默认设置；模拟外部原生 XML 编辑 |
| [document-structured-workbench.browser.test.js](../../packages/office-studio/tests/document-structured-workbench.browser.test.js) | 2 / 3（文件共 44 / 45） | 两种声明字体的真实 Canvas/Ant 输入、撤销重做、真实 WASM Worker DOCX 导出/解析重开；字号变更的单历史和再次导出 |

另修改 [docx_structures_tests.rs](../../crates/office-writer/src/docx_structures_tests.rs) 两条既有草稿，移除以固定 8px 换算结果为成功依据的断言；该文件仍为 16 条，不计新增声明。运行均为 0；Mock 字体不是浏览器结果，ZIP XML 编辑也不是独立 Word/LibreOffice 验收。

本批静态收尾覆盖 26 个文件：9 个 Rust、14 个 TS/mjs、3 份证据。Rust 用只读 `rustfmt --emit stdout --config skip_children=true` 解析；14 段脚本及 1 段浏览器内嵌模块语法、142 处本地 import/export、26 处 Rust 模块路径、100 个相对文档链接均无错误；新增代码空白检查与 `git diff --check` 无错误，只有既有 LF/CRLF 提示。未执行测试、类型检查、构建、Cargo/WASM、dev、浏览器、Office 或性能基准。

<a id="doc-13-22-code-tab-metrics-2026-11-29--保留的未完成和未验收项"></a>

### 保留的未完成和未验收项

- 后续续批已推进 right/center 与既有 leader；十进制/bar/未知原生停站的完整 Canvas 效果仍未完成，已保来源并给出具体诊断。
- 浏览器与 Word 的字体可用性、shaping、上下标缩放和换行可能不同。保持真实 Tab/字体与测得停站不等于 Office 像素一致；尤其超过 64 个自定义停站的消费程序行为尚未核实，不从本项目预算推导 Office 容量。
- 字体测量必须调用浏览器平台；Rust DTO 校验不充当独立字体引擎。非常长单段的主线程测量、段间让出粒度、缓存/停站峰值以及 Worker/WASM 复制仍需同一数据集实测，不能宣称已优化或全程零拷贝。
- JSON/UTF-8 输入、结构化字体度量和现有 Worker/WASM 边界均仍有实际复制；本批没有变更出站 buffer lease 协议。
- 传统/现代、复杂 Code 对象/表格/分页/语法着色、字体替换、主题、真实 Windows IME、独立 Office 往返和大样本性能统一验收。新 parser/writer 产物需在统一验证阶段重新生成，本批没有生成它们。
- 无新增可替换 UI 控件；Canvas 输入继续使用现有 `antdv-next` 输入桥、统一 ConfigProvider 和主题。草稿中的真实输入/焦点场景尚未运行，不能用复用组件或静态结果代替行为验收。

---

<a id="doc-13-22-native-code-tab-alignment-2026-11-29"></a>

<a id="doc-13-22-native-code-tab-alignment-2026-11-29--doc-1322原生代码停站对齐和前导符续接"></a>

## DOC-13/22：原生代码停站对齐和前导符续接

日期：2026-11-29。**已修改生产链路；未验收。新增 10 条草稿声明 / 13 个参数展开用例，运行 0。**

本批继续[字体 Tab 度量批](DOC-13-code-layout.md#doc-13-22-code-tab-metrics-2026-11-29) 已明确的非 left/leader Canvas 差异，不重新清点或新增 Ribbon/上下文入口。固定 Univer v1.6.0 的 Code 配置/字体命令来源及入口契约复用该批和[既有完整入口记录](DOC-13-14-16-17-blocks.md#doc-13-14-16-17-code-popmenus)；闭源原生停站行为不从按钮名推断。

<a id="doc-13-22-native-code-tab-alignment-2026-11-29--可观察依据"></a>

### 可观察依据

- Microsoft [Using the ruler in Word](https://support.microsoft.com/en-us/word/using-the-ruler-in-word)：居中停站按后续文本中点定位，右停站按文本右端定位。
- Microsoft [Show dots or leaders between tabs](https://support.microsoft.com/en-us/word/show-dots-or-leaders-between-tabs)：Tab 的填充前导符独立于正文字符，并可逐停站设置。
- Microsoft [TabStop](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tabstop?view=openxml-3.0.1) / [TabStopValues](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tabstopvalues?view=openxml-3.0.1)：段落停站的类型、位置和 leader。 [Office 标准差异说明](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/5c5c4a0a-02ba-44d7-a0f2-c101221ce4a8) 另有 RTL 与十进制语义，不能由本批 LTR 左/中/右实现推断全部双向或十进制能力。
- 本地 Duke 0.6.5 的 `src/parse/styles.rs::parse_paragraph_tab_stops_from_xml` 会将无法识别的 leader 归到缺省 none，原始 pPr 仍由项目保留。writer 因此同时核对完整当前原生属性，不能只凭归一化枚举判定未知值已经支持。

<a id="doc-13-22-native-code-tab-alignment-2026-11-29--当前真实改动"></a>

### 当前真实改动

1. [document-code-tabs.ts](../../packages/office-studio/src/features/document/code-blocks/document-code-tabs.ts) 将已证明属于当前配置/字体的 left、center、right 原生停站投影为类型化布局值；支持 none、dot、hyphen、underscore、middleDot 的现有前导符类型。停站排序及重复位置归一化不修改来源。
2. [document-text-layout.ts](../../packages/office-studio/src/features/document/layout/document-text-layout.ts) 以当前 Tab 后、下一 Tab 或换行前的整个文本域宽度计算右端/中点锚点；混合运行继续使用自身字体和对象度量。段落首行/续行缩进沿用同一 origin。可换行且当前域与已有文本冲突时，先换行，再从该行重算同一原生停站；过宽域及跨页结果仍需真实 Office 样本核对。
3. 前导符直接复用 `tabLeaderGlyph` 和既有 [document-scene.ts](../../packages/office-studio/src/features/document/rendering/document-scene.ts) 的正文/辅助故事绘制与裁剪。正文仍只有一个 UTF-16 Tab；点/横线等是测量后的布局装饰，不写回源文本、模型历史、公开快照或 DOCX 字符串。超过最后一个原生自定义停站后仍使用原生文档默认间隔。
4. [docx_structure_code.rs](../../crates/office-writer/src/docx_structure_code.rs) 保持完整来源写出，已支持的左/中/右与上述 leader 不再触发“未映射 Canvas”诊断。十进制、bar、未知对齐/leader 继续保源并诊断。额外核对合并后的真实 pPr，所以即使上游将 `heavy` 等未识别 leader 归一化为 none，原始 XML 仍会触发明确诊断并完整保留。
5. [docx_structures.rs](../../crates/office-writer/src/docx_structures.rs) / [docx.rs](../../crates/office-writer/src/docx.rs) 仅调整内部属性适配器的 warning 收集参数。`officeCodeTabMetrics`、parser DTO、Worker 协议、公共命令、内容事务和保存格式没有新版本；所有编辑/撤销/重开继续复用上一批真实链路。

<a id="doc-13-22-native-code-tab-alignment-2026-11-29--草稿与静态检查"></a>

### 草稿与静态检查

| 文件 | 新增声明 / 展开 | 真实预期 |
| --- | ---: | --- |
| [document-code-native-tabs.contract.test.js](../../packages/office-studio/tests/document-code-native-tabs.contract.test.js) | 7 / 10 | 右端/中点/左端、四类 leader、混合字体、默认尾部、缩进 origin、冲突换行、十进制/bar/未知来源保持 |
| [docx_code_tabs_tests.rs](../../crates/office-writer/src/docx_code_tabs_tests.rs) | 2 / 2（文件现 13） | 三种对齐及五种 leader 的实际原生 XML 保留和诊断；Duke 枚举回退掩盖的原始 heavy leader 仍保留并诊断 |
| [document-structured-workbench.browser.test.js](../../packages/office-studio/tests/document-structured-workbench.browser.test.js) | 1 / 1（文件现 45 / 46） | 当前原生停站的真实 Canvas 锚点、Ant 输入、单历史/撤销重做，以及真实 WASM writer/parser Office 重开和来源保持 |

另更新上一批 [document-code-tabs.contract.test.js](../../packages/office-studio/tests/document-code-tabs.contract.test.js) 与 Rust 两条既有断言，把“右停站未支持”的预期替换为仍未支持的十进制来源；声明数量不变。全部草稿未运行，合成停站和 Mock 字体不是 Office 验收。

静态收尾覆盖 13 文件：5 Rust、5 TS/mjs、3 份证据。只读 Rust 解析、5 段脚本和 1 段浏览器内嵌模块语法、44 处本地 import/export、25 处 Rust 模块路径、88 个相对文档链接和空白/diff 检查均无错误，只有既有 LF/CRLF 提示。未运行测试、类型检查、前端/Rust/WASM 构建、dev、浏览器、Office 或性能基准。

<a id="doc-13-22-native-code-tab-alignment-2026-11-29--保留差异"></a>

### 保留差异

- 十进制分隔符和地区规则、bar 竖线停站、start/end/num 以及未知 leader 的完整 Canvas 表达仍需继续实现；来源已保留，不能用当前 fallback 宣称等价。
- 本批验证预期针对 LTR。完整 RTL/bidi、跨换行长域/内联对象、段落/节边界、source 样式链中的未知值、字体加载/替换、Word/LibreOffice 独立重开仍未验收。
- 前导符沿用测量字符重复绘制；其精确字形间距、连续线表现、上下标与 Office 像素效果仍需样本，不把语义接线记为像素一致。
- 无新增 UI 控件，继续使用既有 `antdv-next` 输入桥和 ConfigProvider。两渲染后端、输入法/焦点/主题、长域主线程耗时及内存/复制没有本批实测，65 组状态继续未验收。
