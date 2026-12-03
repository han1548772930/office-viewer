# Docs 实现收口与统一验证交接

日期：2026-12-03，续接 2026-12-02 实现清单。固定参考：Univer v1.6.0 / `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。

本清单续接现有实现与 [2026-12-01 真实验证报告](DOC-unified-validation-2026-12-01.md#当前缺口分类docs-合同与嵌入续接后)，不重新统计入口，不用历史通过数覆盖本轮改动。已进入统一验证；最新图片、清单、本地只读嵌入、注释、主题、物理页尾与正文注释引用的真实结果见 [2026-12-03 报告](DOC-unified-validation-2026-12-03.md)。独立 Word 矩阵继续修复和验收；23 组完整范围不变，各组仍缺完整组合验收。这不代表全部公开参数、Pro 和 Office 组合已经验收。

本轮静态检查、定向 Vitest、真实浏览器和原生 Rust 水印合同已执行，具体日志见下表。最终匹配 WASM 重建、全局类型/构建由主任务统一收口；Docs 真实 Word 水印矩阵及保存重开继续执行，性能尚未验收。真实 Windows IME、明暗主题/焦点、RTL、WebGPU/Canvas2D、权限、撤销重做、内部保存重开和独立 Office 重开仍按全局标准执行；浏览器模拟组合事件不代替操作系统输入法验收。

<a id="docs-unified-regression-2026-12-03"></a>

## 2026-12-03 本轮真实回归结果

| 执行范围 | 实际结果与日志 | 证据边界 |
| --- | --- | --- |
| 本轮已知 Docs 合同失败回归 | 12 文件，273 / 273 通过；[日志](../../test-results/docs-unified-2026-12-03/docs-final-failures-regression.log) | 本轮失败文件定向回归，不能作为 23 组完整验收 |
| TOC、嵌入、打印定向 | 10 文件，250 / 250 通过；[日志](../../test-results/docs-unified-2026-12-03/docs-toc-embedded-print.log) | 与上一行有重叠，新增祖先 ACL、重复 hydration、样式映射也通过，不累加通过数 |
| Docs 工作台浏览器 | 6 / 6 通过；[日志](../../test-results/docs-unified-2026-12-03/docs-browser-final.log) | 真实 Canvas / Ant 控件、选择、组合事件单历史、粘贴、图片、表格和右键；不代替真实 Windows IME、所有主题/后端组合 |
| 原生水印家族 | 43 / 43 通过，exit 0；[日志](../../test-results/docs-unified-2026-12-03/watermark-family-verified.log) | 完整 native inverse、来源 freshness、空页、结构、两类 note、无文本表格及单一控件合同；不代替 Word 重排和字段更新 |
| 原生链接/书签事件顺序 | 1 / 1 通过；[日志](../../test-results/docs-unified-2026-12-03/page-flow-hyperlinks.log) | 已包含于原生家族，不额外计数 |

本轮生产修复包括 TOC 来源/祖先缓存事务与删除来源证据、story 格式/空字段缓存、note 纯结构的真实编辑入口、特殊字符后续输入状态和 page-flow 完整来源 proof。空 TOC 二次更新同时断言 `plan.changed === false` 和完整模型不变；执行 helper 的成功布尔值不用于替代 no-op 内容断言。原生 sanitized 结果与无水印 writer baseline 的完整 main-part signature 比较，第二节继承时物化的三份 story 引用随逆变换移除；不要求生成引用留下。

`docx_watermark_page_flow.rs` 将 `word/settings.xml` 纳入既有完整 native signature freshness 依赖，mixed content/comments/PI 外部改写合同仍严格拒绝。无文本表格投影从真实 original 子树计算派生 drawing ID，完整 inverse 一并消费派生 proof；草稿继续断言每份当前 drawing、恢复后的物理布局和原始行高/分页符，不放宽 parser 的 stale-source 守卫。四份最终 WASM 重建后再执行生产浏览器导出，旧 WASM 不作为本次 Rust 修改验收证据。

| ID | 现有真实链路与本轮变化 | 仍需实现 / 当前归属 | 本轮与剩余组合验证（分项结果见上） | 接口变化 |
| --- | --- | --- | --- | --- |
| DOC-01 | 文本/段落/节与原布局引擎；`document-text-preparation.ts::layoutModel` 已在有 Worker 时调用 `DocumentPaginationClient`，`document-pagination.worker.ts` 实际执行完整 `layoutDocumentCooperatively`；无 Worker 才使用同引擎回退 | 未发现需要另建分页 Worker 的开发项；原生源段落身份仍是权威 | 完整布局/字体/bidi/shaping、长文档取消/过期、UTF-16/RTL 命中、首屏、传输与峰值内存 | 沿用唯一完整布局任务协议，不再新建简化引擎 |
| DOC-02 | 局部字符/段落格式、typing marks、清除/继承已接命令与历史 | 本轮未发现新开发项 | 输入会话与混合选择、清除/继承、主题/IME、Office 格式重开 | 无新增 |
| DOC-03 | 分节/非等宽栏、有效 story、字段更新；奇偶空白页新增完整原生投影与逆恢复 | 原生 story 的媒体/图表/组合来源 proof 由主任务收口 | odd/even/nextPage、逻辑页号重置、三类 header/footer 关联与外部改写拒绝 | watermark blankPages 与 page-flow 来源扩展；story 变更由主任务协调 |
| DOC-04 | 大纲/折叠；完整 TOC 的样式/TC/SEQ 来源与真实书签，页码格式和 page-only 更新已接；`documentTocPageResultField` 已检查 `metadata.source.nestedInInstruction`，所有页结果消费共用该过滤 | 原 visible-result 开发项已在当前生产链落盘；未发现需重复实现的入口 | `\\t/\\f/\\l`、Roman/alpha/ordinal/relative/picture、嵌套 instruction 与结果、删除源/ACL/单历史/重开 | 内部 `documentTocPageResultField`，公开签名不变 |
| DOC-05 | 列表/复选、嵌套、继续/重启及原生编号来源链已存在 | 本轮未发现新开发项 | 段落分页首段保编号、续段不重复编号；Word 重开 | 无新增 |
| DOC-06 | 真实格模型、合并/嵌套/跨页；source cursor 写完整 native table fragments；current-row cell SDT 唯一 ID、cursor 所属和跨 vMerge 完整标题范围已接；真实无文本 cursor 和 single-owner 标题 bookmark/REF 已接；本轮结构留白追加完整 sourceHeight 与连续 consumedHeight 切片 | 已确认的 table/结构留白映射尾项已落盘，进入统一验证；不能由原 remap 重配 ID 推断绑定也安全 | 多格/纵向合并/嵌套/同行多次分页/重复标题、行高/结构留白续页、唯一 ID/绑定、实际 REF 更新和完整 native inverse/stale-source | PageAnchor.blockKind 扩展 table/structure；tableContinuation 的 sourceHeight 保留同一布局测量来源 |
| DOC-07 | 图片/裁剪/旋转/环绕/替换、来源与关系链已存在 | 本轮未发现新开发项；原生 story proof 归主任务 | 正文/格内/notes/stories、编辑后原生关系、独立 Word 改写 | 无新增 |
| DOC-08 | 真实链接与独立书签、范围变换、跳转/历史/写出已存在；TOC 使用同一 officeBookmarks | 本轮未发现新开发项 | TOC 来源书签改名/删除、同范围书签、跨表格源与原生目标跳转 | 无第二书签权威 |
| DOC-09 | 全文/story/table 搜索与替换、索引/定位/权限已存在 | 本轮未发现新开发项 | 跨 story/表格、过期结果、replace-all 单历史与受保护源 | 无新增 |
| DOC-10 | 文本锚点、回复/解决与持久评论服务已接；TOC 编辑复用锚点变换 | 本轮未发现新开发项；服务统一验证归主任务 | nested PAGEREF 下标题/页码独立锚点、并发/离线/重连/重启 | 无新增 |
| DOC-11 | 十类控件、属性/锁/父导航、整表/格内 SDT、原生部件库已存在；unbound inline 文本 SDT 可分片；conditional header 已用源书签与 IF/PAGE/PAGEREF 将水印留在完整 bound/atomic/repeating 控件之外；整表归属包含 binding 字段存在和 docPartObj；空片卸壳及单一原值 bookmark/REF 标题显示已接 | 已核实的 single-owner carrier 与 REF 投影已落盘；剩余拒绝场景列入统一组合验证，本轮没有新增确认的未接合法场景，不能将拒绝或 offset0 算完成 | inline/cell/row/repeated-header 唯一 ID、锁/绑定不丢失、REF 源范围/缓存与更新、条件页域、部件/主题/媒体组合独立 Word 重开 | 原值 REF 书签与 PAGEREF 物理 carrier 分开；派生 unbound fragment ID 共用 native allocator，不新建控件权威 |
| DOC-12 | 原生 footnote/endnote 引用、story、编号、分隔与布局已存在；真实 table/break/structure 来源均按 note host 保留；separator/continuationSeparator/continuationNotice 的真实 invocation 追加 sourceNoteId，分隔独占页引用普通 note 的实际 source 和实测页差 | 已确认的两类 note 无文本与分隔页来源尾项已落盘，进入统一验证；inspection 页继续明确拒绝 | PAGE/PAGEREF 更新与 Repaginate 后真实 note/超长 special story 物理页矩阵、重复标题与留白，原生引用/字段/bookmark 保真；实测页差和缓存页码不能代替 Word 验证 | noteDecorationSource 携带 sourcePageIndex/sourcePageNumber 与物理/逻辑页差；条件页眉分开保存源缓存和目标缓存 |
| DOC-13 | Code 语法/编辑/源文本、真实 tab 度量及原生 Code 链已存在 | 本轮未发现新开发项 | 原生 Code 跨页、bar/decimal/RTL/软硬换行、字段事件和重复页眉 | 无新增 |
| DOC-14 | 原块级 2–5 栏与节栏分离，非等宽与原引擎 source suffix 均衡已存在；已消费完整分页 Worker | 本轮未发现新开发项 | 同物理页跨栏不产生多余 watermark cut、容器/对象参与均衡、Office 重开 | 不增加第二分页引擎 |
| DOC-15 | LaTeX 编辑/测量/Canvas 及原生 OfficeMath 读写已存在 | 本轮未发现新开发项 | 行内/块级/嵌套容器与 notes/stories、字体/错误/原生重开 | 无新增 |
| DOC-16 | Quote 原生结构容器、进入退出/删除/粘贴/保存已存在 | 本轮未发现新开发项 | 容器内 TOC 源、字段/书签/SDT 跨页 inverse、Office 重开 | 无新增 |
| DOC-17 | Callout 图标/色彩/内容与 Canvas/Ant 属性/持久化链已存在 | 本轮未发现新开发项 | 嵌套表格、页流/TOC 源、主题与独立 Office 重开 | 无新增 |
| DOC-18 | 形状/连接器/组/SmartArt、原生 WPG/原生 chart merge 已存在；HEAD 已接 DrawingML graph 的 Rust 像素计算、Worker、异步 raster 和 Canvas 呈现 | 原生 story image/chart/group proof 由主任务收口；本轮没有确证需重做的效果 DAG 接线缺口 | 根/嵌套组、跨 story、混合图表/SmartArt/嵌入、效果组合/取消/预算/独立 Office 和第三方改写 | 共享 proof 接口归主任务；效果像素算法仅 Rust，传输/呈现成本分别计量 |
| DOC-19 | Docs 图表 theme 作者值、patch/历史、资源共享、Canvas/print/export 已接；[主题专题证据](DOC-19-charts.md)已补，本轮图表主题合同已通过定向回归 | 本轮未发现需重复开发的 Docs 主题链；共享图表引擎仍由 Sheets/主任务协调 | 已通过合同见本轮日志；完整主题/同图多drawing/独立 Office 与复杂 native chart 组合继续验收 | author.theme 与 public style.theme，运行注册不进入内容历史 |
| DOC-20 | 文本/图片水印、透明度/范围；native DML、普通段落/table/奇偶空白页、conditional header 和 guarded inverse 已落盘；本轮显式 break/冗余 page-section 复用、结构 minimum 留白、noteDecoration-only 来源已接；共享效果 DAG 的真实 Rust/Worker/raster 链已在 HEAD | 已确认的水印开发尾项已落盘，进入统一验证；复杂 retained/native-source 与来源组合仍须证据，不能将 retained source 或 unprojectedPages 为空算完成 | 条件域/锁定 INCLUDEPICTURE/Word 更新重排、逻辑页号重置、源映射生成顺序、Strict 真实文件、empty/break/structure/note 组合；完整 native inverse/stale-source、效果 DAG 与大样本 | breakSource/structureSource/noteDecorationSource、Continuation.sourceHeight 与源/目标条件缓存扩展；预算独立 |
| DOC-21 | 同一布局场景、字体/媒体准备及真实打印输出已存在 | Rust PDF 与公共命令入口由主任务收口 | 页范围/纸张/边距、全 story/note/图形、WebGPU/2D 几何及真实 PDF | PDF/Worker 协议归主任务 |
| DOC-22 | DOC/DOCX/已有 ODT 读取、真实 DOCX 写出和源保留已存在；新增 watermarks/table/empty-source/flow guarded reopen | 本轮已确认的原生来源映射按 DOC-06/11/12/20 落盘，统一验证修复归 Docs；共享 story/嵌入由主任务负责 | fresh 和 external-stale ZIP、完整 Writer→Parser→Word→Parser、public/internal snapshot | page-flow sidecar 版本1扩展，未知或不匹配的 source 不逆恢复 |
| DOC-23 | 八项真实文档/选区统计、完整分页 Worker 的阶段进度/取消/过期守卫已接生产 | 本轮未发现需要另建 Worker 的开发项 | 真页数/选择统计、长任务实测、关闭/替换文档与取消、传输与峰值内存 | 跟随唯一完整布局任务协议 |

## 本轮明确开发项

当前 Docs 独占 `features/document/**` 中本轮布局/水印、Docs 测试和专题证据。主任务已授权交接本轮 empty-source 的 `docx_watermark_page_flow.rs`、`docx_watermark_table_flow.rs`、`docx_watermark.rs`、`docx_watermark_conditional_header.rs`、`docx_structures.rs`、两个新增 flow 模块与 `docx.rs` 的 break/prepare_physical 接线区域；现有在途内容保持。native DML、效果内核、公共 page-flow、story/native-source、normalize baseline、PDF、共享布局协议及 DocumentCanvasViewport.vue 仍由主任务协调，Docs 不覆盖。

1. `docx_watermark_table_flow.rs::split_current_row` / `repeated_header` 与 `docx_watermark.rs::validate_table_cursor` 已实现 current-row cell SDT 唯一 ID、cursor 所属和跨 vMerge 完整标题范围，旧在途项改为组合验收。2026-12-03 复核确认原 `remap_repeated_identities` 重配所有 SDT id、复制 `dataBinding`，不能沿用“原 remap 已拒绝”的摘要假定；主任务随后已接 [docx_watermark_repeated_controls.rs](../../crates/office-writer/src/docx_watermark_repeated_controls.rs)，以原 owner 内成对 bookmark 和 dirty REF 字段派生完整重复显示，原 SDT/绑定/重复 owner 留在首片，源 markers 随真实 table replacement 逆恢复。当前进入组合验收。DOC-04 visible-result 过滤也已由 `documentTocPageResultField` 接到完整更新、page-only 与来源书签，不能重复列为未实现。
2. `docx_watermark_conditional_header.rs` 已实现真实源边界书签、IF/PAGE/PAGEREF 及锁定 INCLUDEPICTURE，不拆分完整 bound/atomic/repeating SDT 或 note。已核实的 single-owner carrier 选择与 REF 投影已接；`duplicate_wrapper` 的拒绝分支和 conditional carrier 是不同路径，剩余调用场景列入统一组合验证，本轮没有新增确认的未接合法场景。
3. 无新文本的正文/footnote/endnote 表格续页已通过真实 cursor 接到原生分片与条件书签；其后的实际 break、contentComplete 结构留白和 noteDecoration-only 页已在 [空页来源专题](DOC-20-21-watermark-print.md#doc-20-empty-source-pages-2026-12-03) 接齐本轮确认的尾项。不得沿用旧 `continuationOnly` / `noNativeTextAnchor` 标签笼统推定 note 缺失或把 offset0 当 PAGEREF 证据；源组合、完整 native ID 生成顺序及真实 Word Fields.Update / Repaginate / PAGEREF 仍未验证。
4. Strict DML、富文本/继承、warp、tile/path gradient 和效果图 schema/Rust IO 已有新生产代码，旧“全部未映射”记录不再适用。HEAD 已有 `DocumentShapeRasterOwner → renderSheetShapeRasterAsync → applyDrawingMLEffectRaster → OfficeComputeClient → compute.worker → create_drawingml_effects` 的真实链；Rust 编译命名引用/依赖顺序、拒绝循环并执行像素算法，Worker 分步让出、取消、上下文校验、独立输出和 finally 释放已接。本轮只读检查未发现需重复开发的接线；复杂 retained 分支、组合/Office 效果及端到端大样本仍待验收。
5. 真实 ZIP、nested PAGEREF/ACL/删除源草稿及 DOC-04/19/20 证据已补；草稿未运行。无文本 table Rust ZIP 草稿八条，本轮新增 empty-source Rust ZIP 九条及 JS 十二声明/十八展开；包含完整 source/inverse、单一控件、物理页差与外部改写断言。4096 page objects/patches 等有界拒绝和大样本性能必须单独验收。

本清单随已核实的开发项及时更新；最终统一验证失败需要修改生产代码时，状态仍区分“开发未完成”和“实现已接、待验收”。

## 2026-12-03 Docs 水印续页收口

[水印专题](DOC-20-21-watermark-print.md#doc-20-table-continuation-2026-12-03)记录本轮三个生产文件、无文本续页 table DTO 与 native 交接边界。`document-watermark-page-anchors.contract.test.js` 为十个声明、十四个展开草稿，覆盖普通 sibling 与绑定/原子/重复控件、空 binding/部件库、嵌套/行控件、行高留白真实计划、两类 note/重复标题、同页跨栏及陈旧来源。没有执行草稿或任何运行验收；原生分片、Word 页定位及效果 DAG 收口后统一验证。

本轮前端只读检查为五个 TS/JS 脚本、44 处相对引用、三份专题/清单的 73 个本地链接、一个新增显式锚点、三个固定上游来源路径，失败零；diff 检查通过。五脚本包含既有图表主题草稿的静态复核，未执行任何测试、类型检查或产物生成。

追加 [document_watermark_textless_table_tests.rs](../../crates/office-parser/src/document_watermark_textless_table_tests.rs) 的八条 Rust ZIP 草稿，并仅在父 page-flow 草稿末尾挂模块。覆盖真实 table blockKind/cursor、300px 行按累计 100/220px 切成 100/120/80px、exact/atLeast、条件书签位于 pageBreakBefore carrier、整表/物理 cell/row 的绑定 SDT 在首片或末片保留单一原身份、绑定/原子/重复标题的单一身份与绑定、dirty REF 的实际名称/成对源范围/完整 cache、footnote/endnote 与完整 vMerge 标题、外来地址/未测量边界及 source/header 外部改写拒绝整份 inverse。REF 读取兼顾 fldSimple 的 w:instr 与原生 instrText，不将原值范围书签当作 PAGEREF 物理页书签。完整原始表格/控件注册、样式和必要 customXml 与 baseline 进行真实逆投影比较；Rust 函数内循环不另计为额外测试。新增文件已使用 rustfmt 格式化和只读语法读取，草稿执行为零。

效果接线的十一处已跟踪文件经 `git diff --quiet HEAD -- <paths>` 确认与 HEAD 相同，既有两个合同文件不算本轮新增实现。证据路径为 [Docs raster owner](../../packages/office-studio/src/features/document/shapes/document-shape-raster.ts)、[共享效果 raster](../../packages/office-studio/src/features/sheet-shapes/drawingml-effect-raster.ts)、[Worker](../../packages/office-studio/src/compute/drawingml-effect.worker.ts) 和 [Rust graph planner](../../crates/office-compute/src/drawingml_effects_plan.rs) / [像素执行](../../crates/office-compute/src/drawingml_effects.rs)。命名引用、循环拒绝、预算、取消及释放的存在只证明生产链已接，不能代替组合效果、独立 Office 或性能验证。

追加静态结果：两个 Rust 文件只读语法通过，新草稿 100 列与空白检查通过；十九个父 helper 引用、一处模块挂载、八条 `#[test]` 声明和三份 Docs 文档的八十八个本地链接/锚点通过，diff 通过。未运行测试、类型、Cargo/WASM、构建、dev、浏览器、Office 或基准，全部新增功能保持未验收。

<a id="docs-empty-source-static-2026-12-03"></a>

## 2026-12-03 空页来源最终静态交接

[最新水印专题](DOC-20-21-watermark-print.md#doc-20-empty-source-pages-2026-12-03)记录 11 个生产 TS 与 8 个生产 Rust 文件的本轮接线：真实 break 前后页/栏、冗余 page-section 复用、结构 minimum 的 native row/column/测量进度以及两类 note 分隔 invocation。blockKind 扩展 break/structure；新增 breakSource/structureSource/noteDecorationSource，table cursor 增加 sourceHeight；源页和目标页的 conditional cache 分离，非零逻辑页差通过 dirty PAGEREF 算术投影。上述记录属于实现，尚无浏览器或 Office 验收结果。

新增 JS 草稿 [document-watermark-empty-pages.contract.test.js](../../packages/office-studio/tests/document-watermark-empty-pages.contract.test.js) 为 12 声明 / 18 展开，新增 Rust 草稿 [document_watermark_empty_page_tests.rs](../../crates/office-parser/src/document_watermark_empty_page_tests.rs) 为九条。既有 JS page-anchor 草稿十声明/十四展开只做静态复核，父 Rust page-flow 合同只追加新模块挂载。全部新增草稿未运行，不叠加历史通过数。

最终静态检查：13 个 TS/JS 文件、141 处相对引用零失败；10 个 Rust 文件仅使用 rustfmt --emit stdout / skip_children 读取语法，全部通过且不写出。新增 Rust 格式化和 100 列/空白检查通过；AST 核实 JS 十二声明/十八展开，Rust 九条声明。两份专题 104 个本地链接及其中 11 个锚点、实际源码路径、唯一 prepare_physical 调用、两个新生产模块与草稿挂载、diff 检查通过。未执行产品函数、测试、类型、前端/Cargo/WASM 构建、dev、浏览器、Office 或性能；本记录仅对应统一验证开始前的静态交接。

本轮已确认的 Docs 开发尾项已落盘，没有新增确认的未接生产模块；主任务可收口全局清单后进入统一验证。来源组合、nested break/空结构相邻、源映射生成顺序、Word 分页与字段更新、超长 special story/普通 note 页差、真实 Office 往返以及两渲染后端和大样本性能仍未验收，验证失败时继续补实现，不缩减完整范围。

## 2026-12-02 Docs 主题静态复核

依据 `docs/llm.md` 的 ConfigProvider / Consume Design Token 说明，复核 51 个 Docs Vue 文件。权限列表/错误、页眉页脚说明、表格属性说明与列表选择器由本地 `theme.useToken()` 或 `useRibbonTheme()` 向弹层内容提供变量，避免 Teleport 依赖外层 DOM。工作台字体、Canvas 背景、页阴影/边界、正文/story 选区、光标、搜索、IME、图形手柄和失败引导经 `DocumentSceneInteractionTheme` 消费宿主 token；选区在白纸上使用主题色半透明覆盖，作者文字和纸张业务颜色保持。

Vue 样式剩余颜色字面量为打印纸张白色；表格/文字/绘图作者值与语法着色另属文档内容。只读 SFC/TS/CSS 与相对引用检查为 51 Vue、52 脚本、51 模板、48 样式、519 引用，0 失败；另 3 个 TS/JS 文件 51 引用静态通过，diff 检查通过。新增 2 条场景 token/作者颜色保留草稿未运行，类型、测试、构建、浏览器、真实明暗主题/IME/打印/Office 与性能均仍后置，不能据此提升 23 组验收状态。

## 2026-12-03 Docs 正式生产验证续接

已进入统一验证，以上草稿运行零与统一后置是各次静态交接时的状态；当前真实证据以 [2026-12-03 验证报告](DOC-unified-validation-2026-12-03.md) 为准。最新前端四文件 73 / 73、其后 empty-pages 受影响补验 25 / 25、Parser 原生水印家族 52 / 52、Writer note 投影 4 / 4 和 common whole-note 1 / 1 均 exit 0，重叠合同不累加。2026-12-03 15:12（Asia/Shanghai）对应的 [Writer / Parser WASM SHA-256](../../test-results/docs-unified-2026-12-03/docs-watermark-note-projection-wasm.json) 已生成；正式生产浏览器 15 / 15，exit 0，覆盖 Writer→Parser 两次往返。

随后该 15:12 SHA 的真实 Word 16.0 / build 16.0.20625 的 Fields.Update / Repaginate / SaveAs2 与 PDF 均为 12 / 15，exit 1；exact-tall-table、empty-column-minimum 与 footnote-separator 通过。当时 atleast-tall-table 是编辑器 3 页 / Word 4 页，两种 note 手动分页是编辑器 2 页 / Word 1 页；此后的 DOC-06/12/20/21 三项生产修复已接线，等待匹配新 SHA 的正式验收。Word 保存文件的生产 Parser 重开首轮为 0 / 15：均成功解析，但 Word 原生图重写后 strict source 回退，作者 SDT ID、结构和注释 decoration 未通过完整图断言，DOC-22 保存重开仍未验收。

Docs 已接三项 Writer 页流修复，继续负责正式样本和 COM/PDF 复验；主任务收口 Word 原生图重写后的独立来源/资源等价适配，保持原始/current signature 与 native/media/layout stale guard。不能将解析成功、诊断变体页数或与旧 11 / 15 合并的结果写成完整 Office 验收。完整 23 组 Docs/Pro 范围、真实 Windows IME、全部主题/权限/双后端和端到端大样本组合仍须各自证据。

当前新增 [note-break 投影](../../packages/office-studio/src/features/document/watermark/document-watermark-note-break-projection.ts)统一有 / 无水印导出，消费真实 note 列剩余容量；[Writer](../../crates/office-writer/src/docx_watermark_note_break_projection.rs)保留作者 break 并投影两条原生 exact line，完整 note inverse 合并同 owner 子补丁，Parser 不发布普通零规则水印。新前端 19 / 19、受影响五文件 93 / 93、[Writer 最终回归](../../test-results/docs-unified-2026-12-03/docs-note-break-native-contract-final.log) 4 / 4 与 [Parser 最终回归](../../test-results/docs-unified-2026-12-03/docs-note-break-parser-contract-final.log) 3 / 3 均 exit 0，不能与旧 73 / 25 项累加。

atLeast 空续片使用完整上下边框补偿，exact 继续半边框；作者首片与真实内容保持。无作者 header/footer 继续最小合法原生行，恢复 standard footer 的诊断方案已撤回。对应 [table/story 合同](../../test-results/docs-unified-2026-12-03/docs-native-story-table-extents-seventh.log) 5 / 5 已通过。第八 / 九组两类 note × 四纸高 × 一 / 两个 break，各组 Word 与 PDF 作者落页 16 / 16、exit 0；仍为 diagnosticOnly，不更新正式 15 样本状态。新正式 Writer / Parser WASM 尚未重建，需同 SHA 重生成、生产浏览器、Word / PDF 全页及 expectedNoteTextPages、Word 保存文件 Parser 重开后再提升对应验收状态。

多栏正文尾注已按固定上游单栏全宽契约补 [native continuous section 投影](../../crates/office-writer/src/docx_watermark_endnote_sections.rs)，依据同一 section geometry 的真实引用 / suppressed destination，不改正确的 Canvas 尾注布局。全宽 native section 与已有 table / bookmark / blank 投影使用完整 body inverse；普通无水印 Source 不发布空 documentWatermark。TS / Rust 名义尾注表格宽度和共享十一案例已同步，前端两文件最新 [52 / 52](../../test-results/docs-unified-2026-12-03/docs-note-break-columns-contract-third.json)，此前红报告保留。标准 noEndnote late suffix 和完整 settings inverse 的 Writer / Parser 最新合同为 7 / 7、7 / 7，Parser suppression / columns 4 / 4，geometry 8 / 8；旧 Parser 缺诊断失败已回归。Writer 第四轮已实际刷新三栏首段两行和原作者 suppression true / false inverse，7 / 7、exit 0。第十四组旧诊断未保留正文多栏，撤销分栏保真解释；第十八至二十一组失败保留。第二十二组新 18 样本 COM 全通过，PDF 17 / 18，两 / 三栏正文后的尾注整句单行全宽检查通过；唯一剩余是 200px / 两栏 / 双 break 作者裁切。第二十三组 mode14 对照也 17 / 18，且会损失现代 / Pro 能力，明确不用于生产。第二十四组八个 mode15 结构性诊断已生成，COM / PDF 未运行。正式新 WASM、Office / 保存重开、IME、全主题 / 权限 / 双后端与大样本继续推进，不能以诊断代替全部 23 组。

## 2026-12-03 续批：Canvas 线条与短页尾注（未重验）

- [Canvas 线条](SHEET-02-selection-editing.md#canvas-strokes-2026-12-03)：共享像素裁切与 Docs 屏幕光标、对象、拖动导线、IME、传统表格线一起接入；旋转轮廓、现代/打印的作者线仍保留矢量形状。两个后端和实际显示缩放尚未重验。
- [短页尾注](DOC-12-footnotes-endnotes.md)：只对有原生/布局凭据的空分页投影改变 Writer，原 Word 版式/PDF 结果不能代替修复后 18 例重跑；Word 保存后生产 Parser 恢复仍待独立验证。


## 2026-12-03 专项续接（仅静态，待统一验证）

- [DOC-02 / DOC-05](DOC-05-checklist.md#doc-input-quick-list-and-heading-2026-12-03)：补开始标签对应的 5 个直输标题和 8 个列表转换、空列表 Enter 退级/退出；沿用现有文本和段落事务，入口根数不变。
- [DOC-11](DOC-11-controls.md#doc-11-selected-over-hovered-highlight)：补画布选中优先与悬停兜底，保留隐藏控件、命中、ACL、历史与打印分界。提示形状仍按物理片段；[悬停值触发器](DOC-11-controls.md#doc-11-hover-value-trigger-2026-12-03) 已在 `28d1ef9` 生产代码接入，继续待统一验证。
- 上述新变更只检查静态语法、引用和 diff。新增契约及浏览器草稿尚未执行；上文真实回归日志仍只属于当时的代码版本，不能充当本批验收。没有调整已暂存的 Word 独立重开/水印与尾注矩阵，也没有改动共享后端或 Rust。

## 2026-12-03 续接补齐：分隔线上下文与公开段落边框

[DOC-02 专题](DOC-02-paragraph-formatting.md#doc-02-horizontal-line-gap-border-2026-12-03) 已补 6 处原有上下文挂载、明确块身份的实际 gap 插入及非空公开段落下边框的正文/表格/story 布局和 Canvas/打印。常规 Ribbon 根增量 0；gap 不拆原块，复用现有单文档历史、内容控件 reconcile、host 与 source/session 守卫。新增 6 条合同声明和 2 条工作台浏览器草稿均未运行。

后续[原生边框续接](DOC-02-paragraph-formatting.md#doc-02-native-paragraph-border-2026-12-03)已补 `w:pBdr` 五边公开字段、作者单位/颜色/线型、compound 原生写出及 Parser→normalize→公开保存恢复。原生续批新增 Writer 4 / Parser 5 / JS 1 条草稿声明，全部未运行，六 Rust 仅语法读取及七 TS/JS 静态通过。

[五边布局续接](DOC-02-paragraph-formatting.md#doc-02-paragraph-border-groups-2026-12-03)继续补 top/left/right/between、完整五边相邻分组、原始细线与 compound、正文/表格/story 的同一 frame/spacing/painter、跨页竖线切片/续排、空段落与打印场景；补固定 th 色表和 native 重复源覆盖拒绝。入口增量 0；新增 17 条契约、2 条真实工作台和 2 条 Writer 草稿均未运行。未把派生绘制当作完整边框设置 UI 或 OOXML 全线型证明；完整上下文清点中其他子行为、独立 Word 页流/保存重开矩阵及真实 IME/主题/双后端/性能继续未验收。Docs 23 组和全局 65 组状态不提升，继续按用户要求先批量实现、后统一运行验证。

[固定入口与公共 API 核对](DOC-02-paragraph-formatting.md#doc-02-paragraph-border-public-api-2026-12-03)明确：限定 OSS/Pro 缓存未发现段落四边专用设置 UI，Word 式弹窗不作为首轮入口或进入验证的阻断；通用 `FDocumentParagraph.setStyle(IParagraphStyle)` / `doc.command.update-paragraph-style` 则是真实首轮契约。本地已补命令、边界/来源守卫、五边与文字同事务及既有本地 patch 的五边 source 写入，新增 8 条合同和 1 条工作台真实 Office 读写场景。四 WASM 统一生成后主任务已发出运行信号，验证记录见该专题与新日志目录；完整 Word 独立行为、IME、双后端与性能保持未验收。
