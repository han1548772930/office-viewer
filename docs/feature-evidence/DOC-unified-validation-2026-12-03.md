# Docs 统一验证：2026-12-03

固定来源为 Univer v1.6.0；完整 23 组 Docs 与 Pro 范围保持。本文续接 [Docs 收口清单](DOC-implementation-readiness.md) 和 [2026-12-01 报告](DOC-unified-validation-2026-12-01.md)，复用仍有效的结果，分开记录实现、合同、浏览器和独立 Office 验收。下列定向结果不能替代全部参数、主题、权限、IME、双渲染后端与性能组合。

| 本轮范围 | 真实结果 | 证据与边界 |
| --- | --- | --- |
| 图片连续键移 | fresh 浏览器 1 / 1 | [日志](../../test-results/docs-unified-2026-12-03/docs-image-keyboard-fresh-third.log)；生产图片布局、连续三次移位和撤销/重做。此前图片合同 30 / 30 仍有效 |
| Ant 清单作者状态 | 浏览器 1 / 1 | [日志](../../test-results/docs-unified-2026-12-03/docs-checklist-author-state-fixed.log)；修正旧布局快照的 checked 值，覆盖当前模型、复选框 DOM、撤销和重做；此前完整 toolbar 30 / 31，本次剩余项通过，不写成重跑全部 31 |
| 本地只读 Docs 嵌入 | 完整浏览器 6 / 6 | [日志](../../test-results/docs-unified-2026-12-03/docs-local-embed-publication-fixed.log)；self source 使用共享权威模型，读写/权限、复制/搜索、历史、KeepAlive/删除释放；等待实际布局 publication 后输入 |
| 注释工作台 | 完整浏览器 15 / 15 | [日志](../../test-results/docs-unified-2026-12-03/docs-note-workbench-publication-fixed.log)；注释/孤儿正文返回、滚动和焦点等待正式布局发布；本次未修改生产滚动恢复逻辑 |
| Docs 主题定向 | 12 / 12，11 文件选中 | [结构报告](../../test-results/docs-unified-2026-12-03/docs-theme-regression.json)；表格、嵌入、图片、LaTeX、链接、注释、内容搜索和缩放。另三文件没有匹配主题用例，跳过不算通过 |
| 无效 LaTeX 作者修复 | fresh 浏览器 1 / 1 | [日志](../../test-results/docs-unified-2026-12-03/docs-latex-invalid-fresh.log) |
| 嵌入 Canvas completion | 浏览器 1 / 1 | [日志](../../test-results/docs-unified-2026-12-03/docs-embedding-canvas-completion-fixed.log)；completion 当刻的真实像素与继承的主题背景 token 相等 |
| 默认 Docs spec | 日志报告 6 / 6 | [日志](../../test-results/docs-unified-2026-12-03/docs-default-fresh-first.log)；隔离 fresh 4221。旧 PowerShell 包装 exit 1、未显式传回原生命令退出码，保留此限制 |
| 物理页尾与正文注释引用 | 前端合同 37 / 37 | [结构报告](../../test-results/docs-unified-2026-12-03/docs-page-flow-tail-reference-contract.json)；真实布局的全部表格/结构续页、末尾空页、正文引用 glyph 页、拒绝陈旧来源，不增加作者内容或水印覆盖范围 |
| 原生水印家族 | Rust 48 / 48，exit 0 | [日志](../../test-results/docs-unified-2026-12-03/docs-page-flow-tail-reference-rust-second.log)；完整 ZIP / guarded inverse、原表格/控件/注释、无画图续页、真实 PAGEREF 算术、非法来源与 stale-source；不代替 Word 分页 |
| 脚注列数 | Writer 3 / 3；Parser 2 / 2 | [Writer](../../test-results/docs-unified-2026-12-03/docs-footnote-columns-writer-final.log)、[Parser](../../test-results/docs-unified-2026-12-03/docs-footnote-columns-parser-second.log)；w15:footnoteColumns 的十进制属性使用 w:val，兼容读取旧 w15:val，保留继承归属和未知扩展 |
| 首轮生产 WASM（note 投影修复前） | Writer / Parser 均重建，exit 0 | [Writer](../../test-results/docs-unified-2026-12-03/docs-watermark-writer-rebuild.log)、[Parser](../../test-results/docs-unified-2026-12-03/docs-watermark-parser-rebuild.log)。产物含当时共享主线、Sheets 和本轮 Docs 修改；后续生产修复以本表新产物为准 |
| note 投影与旧合同残留 | 前端 4 文件 73 / 73，exit 0 | [结构报告](../../test-results/docs-unified-2026-12-03/docs-page-flow-final-contracts-third.json)；包括完整 snapshot-open、table-content-geometry 与两份水印合同。其后补 separator break-only 来源，empty-pages 单文件再运行 25 / 25，见[报告](../../test-results/docs-unified-2026-12-03/docs-note-decoration-source-final.json)，不与 73 项累加 |
| note 投影原生合同（本次 break / package proof 修复前） | Parser 52 / 52；Writer 4 / 4；common 1 / 1，均 exit 0 | [Parser](../../test-results/docs-unified-2026-12-03/docs-note-projection-rust-third.log)、[Writer](../../test-results/docs-unified-2026-12-03/docs-note-projection-writer-contracts-second.log)、[common](../../test-results/docs-unified-2026-12-03/docs-whole-note-common-contract.log)。whole-note inverse、精确 part/type/id、UTF-16/几何/source freshness、重复图片/SDT/REF、VML/OLE 引用和空续行补偿 |
| note 投影 15:12 正式生产 WASM | Writer / Parser 重建，均 exit 0 | [产物 SHA-256](../../test-results/docs-unified-2026-12-03/docs-watermark-note-projection-wasm.json)、[Writer](../../test-results/docs-unified-2026-12-03/docs-watermark-note-projection-writer-rebuild.log)、[Parser](../../test-results/docs-unified-2026-12-03/docs-watermark-note-projection-parser-rebuild.log)。2026-12-03 15:12（Asia/Shanghai）完成；不包含其后的 note-break、atLeast 分支与 package proof 修复 |
| note 投影正式生产浏览器 | 15 / 15，exit 0 | [结构报告](../../test-results/docs-unified-2026-12-03/docs-watermark-note-projection-browser.json)、[日志](../../test-results/docs-unified-2026-12-03/docs-watermark-note-projection-browser.log)；新 SHA 的真实 Writer→Parser 两次往返、source inverse、字体、note/SDT/原表格和物理页水印范围 |
| 15:12 SHA 的正式 Word / PDF | Word 12 / 15；PDF 12 / 15，均 exit 1 | [冻结 Word 报告](../../test-results/docs-unified-2026-12-03/docs-watermark-note-projection-word-immutable.json)、[冻结 PDF 报告](../../test-results/docs-unified-2026-12-03/docs-watermark-note-projection-word-pdf-immutable.json)；Word 16.0 / build 16.0.20625，实际 Fields.Update / Repaginate / SaveAs2 |
| Word 保存后的生产 Parser 重开首轮 | 0 / 15，exit 1 | [结构报告](../../test-results/docs-unified-2026-12-03/docs-watermark-note-projection-word-reopen.json)、[日志](../../test-results/docs-unified-2026-12-03/docs-watermark-note-projection-word-reopen.log)；全部可解析，Word 的完整原生图重写使严格来源守卫回退，作者 SDT ID、结构及注释 decoration 图未通过，不能用解析成功代替验收 |
| atLeast 空续片与无作者 stories | Writer 5 / 5，exit 0 | [日志](../../test-results/docs-unified-2026-12-03/docs-native-story-table-extents-seventh.log)；exact 空续片扣半上下边框，atLeast 空续片扣完整上下边框，两者均扣 1 twip carrier；原作者首片与真实内容保持。无作者 header/footer 均为最小合法原生段落 |
| note-break 真实布局及受影响合同 | 前端五文件 93 / 93，exit 0 | [结构报告](../../test-results/docs-unified-2026-12-03/docs-note-break-affected-contracts.json)；其中新增 [note-break 合同](../../test-results/docs-unified-2026-12-03/docs-note-break-layout-contract-second.json) 19 / 19。与旧 73 / 25 项重叠，不能累加 |
| 无 / 有水印的 note-break 原生闭环 | Writer 4 / 4；Parser 3 / 3，均 exit 0 | [Writer 最终定向回归](../../test-results/docs-unified-2026-12-03/docs-note-break-native-contract-final.log)、[Parser 最终定向回归](../../test-results/docs-unified-2026-12-03/docs-note-break-parser-contract-final.log)；真实列剩余高度、完整 note inverse、普通导出不发布空水印、原生作者/行高/native ID 改写拒绝、嵌套 SDT 与自定义 marker |
| 第八 / 九组 note-break 诊断 | 两组各 Word 16 / 16、PDF 作者落页 16 / 16，均 exit 0 | 第八组 [Word](../../test-results/docs-unified-2026-12-03/word-page-flow-eighth/report.json) / [PDF](../../test-results/docs-unified-2026-12-03/word-page-flow-eighth/pdf-text-pages.json) 消费真实前端几何；第九组 [Word](../../test-results/docs-unified-2026-12-03/word-page-flow-ninth/report.json) / [PDF](../../test-results/docs-unified-2026-12-03/word-page-flow-ninth/pdf-text-pages.json) 使用新 Rust Writer 无水印路径。均为 diagnosticOnly，不能替代正式 WASM 和 15 样本验收 |

本轮实际修复：清单覆盖层读取当前 checklist 作者值；本地 self source 的只读嵌入仍使用共享来源；输出的 flowCuts 补齐已投影表格/结构的未覆盖物理尾页；最后 pageBreak 的 after side 生成无文本可逆载体；noteReferenceSource 明确 Word note-story PAGEREF 返回正文引用页，并保存实际 reference block/run 和物理/逻辑目标页差。布局游标与 Office 投影分开，未建立第二分页算法。所有可替换交互仍使用 antdv-next。

Rust 第一轮 47 / 48 的唯一新增失败来自完全空结构段落的无样式空 w:r / w:t 归一化，元素级诊断确认没有文字、属性或几何差异。新增结构尾页合同改用有作者文字的结构，继续逐 XML 检查 guarded inverse，并断言原文字只出现一次；完全空结构另由真实生产 Office 样本检查。第一轮失败 [日志](../../test-results/docs-unified-2026-12-03/docs-page-flow-tail-reference-rust.log)保留，不计作通过。

## 独立 Office 矩阵

首次正式 Word 16.0 / build 16.0.20625 和 PDF 为 8 / 15；补齐物理尾页与正文引用来源后为 **11 / 15**，见 [Word](../../test-results/docs-unified-2026-12-03/docs-watermark-word-tail-reference.json) 与 [PDF](../../test-results/docs-unified-2026-12-03/docs-watermark-word-tail-reference-pdf.json)。当时 Writer→Parser 两次重开仍为 15 / 15，不能代替独立 Word 验收。8 / 15 的[旧源样本](../../test-results/docs-unified-2026-12-03/watermark-artifacts-before-tail-reference/)与 11 / 15 的[修复前样本](../../test-results/docs-unified-2026-12-03/watermark-artifacts-before-note-projection/)均保留；诊断 ZIP / COM 实验带 diagnosticOnly，不能算正式验收。

| 11 / 15 的残留样本 | 编辑器物理页 | Word 物理页 | 本轮生产修复 |
| --- | --- | --- | --- |
| exact-tall-table / atleast-tall-table | 3 | 4 | 仅空续行的原生 trHeight 按 hRule 扣除实际边框：exact 扣半上下边框，atLeast 扣完整上下边框；均扣 1 twip carrier。作者文字、图片、字段行与首片不改变 |
| empty-column-minimum | 3 | 4 | 同一边框补偿路径，原无来源空 header/footer 使用 1 twip exact 最小合法段落；显式作者空段落仍保留原样式 |
| footnote-separator | 3 | 1 | 真实跨页 separator 的每次实际 invocation 进入对应普通 note 原生流；完整源 special story 和 normal note 使用同 part 的 whole-note inverse。真正空 special stories 使用隐藏最小段落标记，不隐藏作者字形或对象 |

本次生产修改还重配复制 drawing 的 docPr、完整书签和对应分段 REF/PAGEREF/HYPERLINK，保留 cached result、资源关系和 SDT；VML shape/type/spid/OLE 引用同步重配。原始 inverse signature 和当前 native/来源守卫保持，独立 export 的不同 rId 用已解析到真实目标字节的资源图比较，不能以 ID 差异放宽生产 freshness。匹配新 WASM 的生产 15 样本、Word Fields.Update / Repaginate / SaveAs2、PDF 全物理页水印与 Word 保存文件的 Parser 重开继续执行。

匹配新 SHA 的正式浏览器已为 15 / 15，随后正式 Word / PDF 为 **12 / 15**：exact-tall-table、empty-column-minimum 和 footnote-separator 通过；atleast-tall-table 仍为编辑器 3 页 / Word 4 页，footnote-break 与 endnote-break 的编辑器 2 页 / Word 1 页。本轮样本和报告均为正式生产产物；不得与此前 11 / 15 合并为全部 15 项通过。

Word 保存文件首轮生产 Parser 重开为 **0 / 15**。customXml 来源被 Word 改名为 itemN.xml，但现有 OPC 关系与根 namespace 查找已正确定位，问题不属于来源部件丢失。Word 同时重写主文档、页眉、注释、rId、native note ID 和默认属性，完整 projected signature 不匹配时现有 strict guard 保留当前原生图。默认空 decoration、SDT 作者 ID 和结构回退的实际差异仍待独立适配，不直接放宽原始/current signature、native/media 或布局 freshness。

上述三项页流的后续生产修复已接线，尚待匹配新 SHA 的正式验收。Word 保存后的作者状态恢复、真实 Windows IME、全部主题/权限/后端组合与端到端大样本性能仍未验收。超页脚注 separator 在 15:12 SHA 的正式 Word 与 PDF 样本中已通过，其保存重开及其他组合仍未验收。

恢复 standard footer 的诊断方案已撤回：它会破坏已通过的表格与 separator 样本。当前 [空 story 导出合同](../../crates/office-writer/src/docx_story_empty_extent_tests.rs) 已包含于上述 5 / 5：无作者 header 与 footer 均保持 1 twip exact 最小原生段落，显式作者空段保留原格式。note-break 改为消费 [真实 note 列剩余容量](../../packages/office-studio/src/features/document/watermark/document-watermark-note-break-projection.ts)，由 [Rust 投影](../../crates/office-writer/src/docx_watermark_note_break_projection.rs) 为作者空 break 段生成 `round(availableHeight * 15 / 2)` twip exact line。Word 保留 break 前和段尾两条原生行，因此各用真实剩余容量的一半；保留作者 page break，不引入固定纸高常数或第二分页器。

有水印导出随 PageAnchorPlan 发布 noteBreakProjections；无水印导出通过 transient officeDocumentNoteBreakProjections 使用同一字体、Worker 布局和完整来源 inverse。原生临时 marker 在最终 OPC 前移除，整 note inverse 合并本 note 的 table/bookmark/decoration 补丁。普通无水印 Source 使用零规则 Author；生产 Parser 保留完整 guarded inverse，同时不发布空 documentWatermark。前端 93、Writer 4 和 Parser 3 已运行；Parser native 构建既有 991 warnings 保留，不能报告零警告。首次 Writer 命令漏 manifest-path 的 exit 101 日志也保留，未编译，不计通过。

第八、九组覆盖脚注 / 尾注 × 200 / 400 / 800 / 1123px 纸高 × 一 / 两个连续 break。两组的实际作者文字均位于第 2 / 3 物理页，全部 Word COM 已取得退出码并释放；这些诊断不更改正式验收状态。正式旧 45 文件已按 [逐 SHA 清单](../../test-results/docs-unified-2026-12-03/watermark-artifacts-before-final-page-flow-manifest.json) 冻结。新 Rust 源码尚未重建正式 WASM；后续必须同一 Writer / Parser SHA 重生成正式 15 样本，再执行生产浏览器、Word 更新 / 重排 / SaveAs2、PDF 全物理页与作者文字定位、保存文件的生产 Parser 重开。旧 PDF 12 / 15 不包含新增 expectedNoteTextPages 验收字段。
