# DOC-13/22：十进制停站与原生竖线停站

日期：2026-11-29。状态：**已实现本批具体链路，未验收；新增 16 条草稿声明 / 22 个展开用例，运行 0。**

继续[真实字体 Tab 度量](DOC-13-22-code-tab-metrics-2026-11-29.md)及[右/中停站与前导符](DOC-13-22-native-code-tab-alignment-2026-11-29.md)后的两个具体差异。本批不新增 Ribbon 根、上下文根、UI 控件或公共命令，固定 v1.6.0 的 Code 配置、字体命令及完整入口依据复用前两记录；全部 Pro 范围、65 组未验收和运行验证后置保持。

## 来源与当前行为

Microsoft [MS-OI29500 ST_TabJc](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/5c5c4a0a-02ba-44d7-a0f2-c101221ce4a8) 说明：decimal 按后续文本中的第一个小数分隔符定位；不存在小数分隔符时，Word 按后续首个数值的末位之后的隐含分隔符定位。还说明了单一 decimal 停站在表格单元格中可能隐含产生 Tab 的行为。本批显式 Tab 实现和仍未映射的隐含 Tab 分开记录。

Microsoft [Using the ruler in Word](https://support.microsoft.com/en-us/word/using-the-ruler-in-word) 说明 bar 停站只产生相应位置的竖线，不参与文本推进；即使没有输入 Tab 字符也绘制并打印。前导符与段落停站的官方依据仍见上一批，不从 bar 名称推断它占用字符或空白。

### 已落盘

1. [document-code-decimal.ts](../../packages/office-studio/src/features/document/code-blocks/document-code-decimal.ts) 从平台 `Intl.NumberFormat` 取得小数和分组符号，作为布局派生数据。显式小数符优先；缺省时识别首个 Unicode 数值数字及合法相邻分组符号，UTF-16 锚点落在其末位之后；无数字时按当前域末端。不是另一个公式或数值解析引擎。
2. [document-code-tabs.ts](../../packages/office-studio/src/features/document/code-blocks/document-code-tabs.ts) 接 decimal 与 bar 类型。bar 独立于代码字体和重复网格：字体或 tabSize 改变时，只要当前原生停站来源仍匹配，它仍是当前段落装饰。bar 不进入定位停站数组，不截断 native default 间隔；所有原始来源保持。
3. [document-text-layout.ts](../../packages/office-studio/src/features/document/layout/document-text-layout.ts) 按当前 Tab 后文本域中锚点之前的真实混合运行宽度对齐。字形/UTF-16 索引、正文 Tab、前导符和普通段落路径保留。没有将数字格式写进正文或快照。
4. 竖线进入 [document-layout-types.ts](../../packages/office-studio/src/features/document/layout/document-layout-types.ts) 的 `RawLine/LayoutLine.tabBars`（内部布局，绝对 Canvas x 坐标），每行即使没有 Tab 也能生成。 [document-paragraph-layout.ts](../../packages/office-studio/src/features/document/layout/document-paragraph-layout.ts)、[document-block-measurement.ts](../../packages/office-studio/src/features/document/layout/document-block-measurement.ts) 保持段落/legacy code inset；[document-page-arrangement.ts](../../packages/office-studio/src/features/document/layout/document-page-arrangement.ts) 保持混合页宽居中只移动一次；[document-code-scroll.ts](../../packages/office-studio/src/features/document/layout/document-code-scroll.ts) 将远处 bar 纳入真实横向滚动范围并与文本共用投影、裁剪。bar 不增加正文宽度、光标索引或历史。
5. [document-scene.ts](../../packages/office-studio/src/features/document/rendering/document-scene.ts) 在正文和辅助内容共用路径生成真实竖线绘制命令，包含当前文字颜色、缩放和页/单元格/代码滚动裁剪。仅 bar 可见时也不会被文本宽度判断漏画。两个渲染后端复用这些 scene 命令，未另建 DOM 控件。
6. [docx_structure_code.rs](../../crates/office-writer/src/docx_structure_code.rs) 保留当前 decimal/bar 原生来源。重建代码重复网格时单独保留 bar 和扩展属性，继承来源的 bar 不被写成 clear。若新重复停站与 bar 精确同位，当前明确拒绝并保留原模型，报 `DOCX_CODE_TAB_BAR_COLLISION`，不能静默覆盖其中之一。该冲突的等价 Office 表达仍需继续实现。
7. [docx_structures.rs](../../crates/office-writer/src/docx_structures.rs) 为内部代码属性适配传实际表格宿主标记；表格内仅一个 decimal 定位停站但正文没有 Tab 时，writer 保当前原生内容并报告 `DOCX_CODE_DECIMAL_IMPLICIT_TAB_UNMAPPED`，不伪造已对齐。显式 Tab/仅 bar 的已映射路径不报该诊断。

没有新增作者领域字段、parser 公共 DTO、Worker/WASM 协议或持久化版本。`tabBars` 和平台数值符号仅存在派生布局，不进入内容模型、历史、SDT 作者属性或内部保存。

## 草稿与检查

| 文件 | 新增声明 / 展开 | 覆盖 |
| --- | ---: | --- |
| [document-code-decimal-bars.contract.test.mjs](../../packages/office-studio/tests/document-code-decimal-bars.contract.test.mjs) | 9 / 15 | 点/逗号/窄空格/阿拉伯数字、隐含锚点、混合字体、无 Tab bar、字体变更、默认间隔、翻译/缩进、横向滚动/clip/scene、header/note、混合物理页宽 |
| [docx_code_decimal_bars_tests.rs](../../crates/office-writer/src/docx_code_decimal_bars_tests.rs) | 5 / 5 | 当前 decimal/bar 真实 ZIP、bar 不造字符、重建时保属性、同位冲突明确拒绝、实际表格隐含 Tab 的诊断 |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 1 / 1（文件现 16） | 模拟当前原生 decimal/bar 变更后，经真实 Duke parser 同时核对 typed 停站及完整 pPr 来源 |
| [document-structured-workbench.browser.test.mjs](../../packages/office-studio/tests/document-structured-workbench.browser.test.mjs) | 1 / 1（文件现 46 / 47） | 平台小数符的真实 Canvas 锚点和 scene 竖线、Ant 输入、单历史/撤销重做、真实 WASM writer/parser DOCX 重开 |

两条旧“decimal/bar 未支持”合同改成仍未支持的 list tab / unknown leader，既有声明数量不变。 [docx_code_tabs_tests.rs](../../crates/office-writer/src/docx_code_tabs_tests.rs) 只向同级测试模块共享夹具函数，仍为 13 条；新的五条在独立文件中。测试和运行验收次数均为 0。

本批只读静态核对覆盖 19 文件：5 Rust、13 TS/mjs、1 份专项；Rust 解析、13 段脚本及 1 段浏览器内嵌模块、117 处本地 import/export、8 处 Rust 模块路径、18 个相对文档链接、空白和 diff 检查均无错误，只有既有 LF/CRLF 提示。未执行测试、类型检查、前端/Rust/WASM 构建、dev、浏览器、Office 或性能基准。

## 继续保留的缺口

- start/end/num 和 RTL/bidi 不能凭运行语言或字体猜段落方向；固定原生 `pPr`、继承样式及布局方向仍需完整接线。本批没有把这部分宣称实现。
- 表格单一 decimal 停站的隐含 Tab 仍未映射，明确诊断；grid 与 bar 同位冲突当前拒绝，需要等价原生表达。两者都不缩减最终范围。
- 默认小数/分组符号采用当前浏览器平台，与另一台 Office 的区域设置可能不同；不修改原生停站来伪装跨地区等价。科学记数法、货币/复合数值、复杂脚本、RTL、跨行长域和内联对象的最终 Office 行为继续需要样本核实。
- bar 的行高范围、连续跨行拼接、打印、主题、两渲染后端、Windows IME/焦点、Office 独立重开及字体替换均未运行验收。无本批性能、主线程长任务、JS/WASM 内存或复制实测，不声称达标/优化/全程零拷贝。
