# DOC-03 / 12 / 14 / 22 非等宽连续节均衡与旧来源迁移

日期：2026-11-29。状态：**开发中、未验收**。续接[非等宽节栏批](DOC-03-12-22-explicit-section-columns-2026-11-29.md)，本批实现派生布局重排和导出候选的受限迁移。没有新增顶部入口、领域字段、Worker/WASM envelope 或商业依赖；65 个功能组保持未验收。测试、类型、前端/Rust/WASM 构建、dev、浏览器、Office 和性能仍后置。

后续[完整对象均衡批](DOC-03-07-12-14-22-continuous-object-balance-2026-11-29.md)已将当前物理片段内的完整图片、表格、Quote / Code / Columns 和 divider 接入同源重排及原子几何 / 障碍提交。下文对象整体跳过描述保留为本批历史；跨更早页的对象续排、表后续异宽片段、复杂避让与全部真实验收仍有缺口，见续批，不由该链接推断完成。

## 固定源码与行为选择

固定 Univer v1.6.0 提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`，只读仓库 `E:\rust_test\univer`：

| 路径/符号 | 核实事实 |
| --- | --- |
| `packages/engine-render/src/components/docs/layout/doc-skeleton.ts:274` / `balanceFinalContinuousColumnSection` | 最后一个多栏片段且末栏未满时可均衡；注释明确跳过非等宽、表、column group 和绘图，因为它们需要重新布局 |
| 同文件 `:4888` 附近的增量完成分支 | 下一节为 continuous、当前栏定义存在且几何不同，才调用均衡 |
| 同文件 `:5722` 附近的全量分支 | 同一 continuous 与几何变化条件，不把文档结束或 nextPage 自动当均衡触发 |
| `packages/engine-render/src/components/docs/layout/__tests__/doc-skeleton.spec.ts:7121` 及后续 unchanged-geometry 用例 | 多栏尾页均衡后下一连续节跟在最大使用高度下；几何不变保持阅读顺序填栏 |
| `packages/engine-render/src/components/docs/layout/model/section.ts::_fitColumnProperties` | 实际逐栏拟合数学沿用前批，未创建第二栏宽算法 |

本项目保留触发语义，将异宽文本片段从“安全跳过”扩展为真正源文本重排；未把上游内部 line 搬移算法当成支持不同宽度的证据。表、现代结构块、图片与明确分页/栏分隔继续拥有真实布局边界，本批不宣称已实现它们的异宽均衡。

## 唯一布局引擎中的重排

[document-column-balance.ts](../../packages/office-studio/src/features/document/layout/document-column-balance.ts) 只负责选择当前最后物理片段的源后缀、有界搜索候选高度和原子替换派生结果。每次试排回调仍走 [appendDocumentBlocks](../../packages/office-studio/src/features/document/layout/document-block-layout.ts) → [layoutDocumentParagraph](../../packages/office-studio/src/features/document/layout/document-paragraph-layout.ts) → 现有测量/换行/paragraph pagination；没有新建权威文本引擎，也不把按旧栏宽测量的 line 移到另一栏。

[DocumentSectionFlow](../../packages/office-studio/src/features/document/layout/document-section-flow.ts) 增加内部 `columnBalanceTrial(height)` / `commitColumnBalance(section)`、可选 `initialSectionId` 和专用越页异常。试排使用真实 owner、页号、section/page index、当前 x/width 和 note reference floors。列高缩成候选高度，但 keep/widow 的“真实整页是否能容纳”判断仍使用原物理内容高度。试排不能分配下一物理页，不能调用正文 endnote/注释副作用回调。

段落增加内部 continuation `{ offset, lineIndex }`；它保存当前页片段的原 UTF-16 起点和原段落行序。跨页后缀不重复 spaceBefore、首行缩进、列表 marker 或 heading；后续各栏仍按当前宽度重新度量。keepNext、keepLines、widowControl、note label/display、引用物理页下界、尾段 spaceAfter 继续走普通引擎。所有参数只属于派生布局，不写入内容快照或增加撤销记录。

搜索先作 16 个全区间高度试排，再作最多 20 次精化。不同宽度加 keep 约束的可行性可能不单调，因此先采样整个区间，并只保留真实完成、source offset/显示 glyph 序列完整且最大使用高度改善的候选；精化失败不提交猜测。若没有改善或约束不满足，保留原阅读顺序布局。该有界搜索不承诺找到所有离散约束下的全局最优均衡。

提交前核对当前真实栏 x/width。一次提交替换当前片段 lines/headings 并同步 flow 的 cursor、各栏 usedHeight、当前最大高度；更早物理页和其它 section 不改。后续 continuous 节依据新最大高度开始；表、浮动对象、重绘和页眉页脚没有被旧缓存代替。普通 notes fixed-point 外层继续重新检查引用页、标签和 bottom reservations；试排本身不写任何 note 正文。

明确跳过条件：非传统分页、少于两栏、明确 columnBreak、末栏已满、当前片段有表/分隔对象、当前物理页有绘图或现代结构、源后缀含非文本对象或明确 break。含 inline image 的段落仍走原对象布局。空段、硬换行、列表、heading 和普通文本并非仅按按钮名称算完成，均有对应草稿。

## 两个已知旧标志的受限迁移

从原 Docs 子线程的本地日志实际找到旧 Rust 补丁语句，精确名字是 `explicitSectionColumnWidths`、`implicitSectionColumnGap`，并非根据相似名字推断。原始线程 `01a220e6-a94e-7592-8d58-0e8f78d77dea` 的补丁片段、日志 SHA256 和字面量保存在 [legacy-flags-2026-11-29.json](../../.research.local/docs-section-geometry/legacy-flags-2026-11-29.json)。其它标志一律继续拒绝。

[docx_section_legacy_geometry.rs](../../crates/office-writer/src/docx_section_legacy_geometry.rs) 在 `docx.rs::write` 的 owned JSON 候选上执行，先于统一 geometry Plan/结构投影。它逐节验证 source 版本和 marker 唯一映射，重新按 namespace 解析当前 `columnSource` 或保留 sectPr。继承在 sectPr 上的外来 namespace 复制到独立 cols capsule，保留未知属性；旧 Duke 的标准 `w` 继承作用域可恢复，未声明的外来 prefix 不猜命名空间。重复 cols、缺 explicit width、非法量值、Word 正文子节点与未知 flag 均拒绝。

当前领域有完整逐栏定义或当前 `columnSource` 时，它们代表当前作者意图，不由旧 metadata 覆盖。否则只有 absent 值、与当前原生值相同的值，或仍与旧 typed geometry baseline 相同的值可迁移；有歧义的后来等宽 count/gap 编辑继续拒绝。equal 模式保持 equal，explicit 模式恢复当前逐栏 native width/space，全局缺省 720 twips、单栏缺省 0；原始 source 仍保留。

所有节先准备成功后才把新 setup 和被证明已解决的旧 flag 变更写入候选。后续 Plan 继续验证；任何异常都不会改调用者快照或输出部分 ZIP。真实 DOCX 重开通过当前 parser 读取实际列值，不恢复旧历史标志。本均衡批落盘时迁移只在导出候选；后续[旧快照真实打开批](DOC-03-22-legacy-snapshot-open-2026-11-29.md) 已将策略集中到 shared Rust，并接入异步创建与 `.office.json` 导入后再发布 Canvas，仍未验收。同步完整快照保持原 API，确需迁移的旧快照明确引导异步打开。

## 草稿和验证状态

本批新增 **24 个测试声明，运行 0**；浏览器的 1 个参数化声明按 classic/grid 展开两例，共 25 例。

| 文件 | 本批新增 | 关注点 |
| --- | ---: | --- |
| [document-column-balance.contract.test.mjs](../../packages/office-studio/tests/document-column-balance.contract.test.mjs) | 13 | 不等宽重新度量、尾页后缀、keep/widow、触发边界、表/结构、试排原子性、note floor/reservations、真实脚注 fixed point、sectEnd 尾注边界、emoji caret、硬换行/空段/列表、source coverage |
| [docx_section_legacy_geometry_tests.rs](../../crates/office-writer/src/docx_section_legacy_geometry_tests.rs) | 7 | 已知 flag、gap 缺省、当前意图优先、冲突拒绝、多节原子、native baseline、标准/未知 prefix |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 2（文件共 12） | 旧快照导出→真实 ZIP→Duke parser、冲突写出失败 |
| [document-section-layout-api.contract.test.mjs](../../packages/office-studio/tests/document-section-layout-api.contract.test.mjs) | 1（文件共 17） | 统一命令、派生布局、撤销重做和公开重开 |
| [document-section-layout.browser.test.mjs](../../packages/office-studio/tests/document-section-layout.browser.test.mjs) | 1（文件共 30） | classic/grid 明暗、真实 Canvas 命中/输入、同一历史、公开重开 |

已有 equal-width 尾段 spaceAfter 用例保留，未更改其预期以迎合实现。最终只读静态覆盖本批 18 文件：6 个 Rust 文件由只读 rustfmt 解析，8 个 TS/mjs 文件和 1 段浏览器内嵌脚本语法解析；68 个本地 import、26 个显式 Rust 模块路径、46 个文档相对链接和 3 个固定源码路径存在。来源摘录 JSON、文本和 `git diff --check` 均通过，只有既有 LF/CRLF 提示，错误 0。测试草稿、源码语法和引用检查与真实行为验收分开；不执行产品算法、测试、类型检查或构建。

## 剩余差异

需要统一运行验证：异宽宽窄顺序、复杂 keep 链和超大单段、外来 Office 样本、note 多次 fixed-point 收敛、Canvas 主题/焦点/真实 Windows IME、两渲染后端、Office 导出重导入与所有新旧草稿。大样本重排耗时/帧时间、Worker/WASM 调度、传输与内存无实测，不能声称性能已优化。

仍需开发或扩展：全局最优均衡、对象/现代 column group/复杂表参与的异宽均衡、writer 真正物理分页后按具体栏宽投影、共享 story 动态几何和缺 explicit width 等未知原生行为。旧内部快照打开时的 Rust 来源水合已由上述续批补生产链路和草稿，仍未验收。本批解决 source text 异宽试排和可确定旧 flag 的导出拒绝断点，不改变这些完整交付目标。
