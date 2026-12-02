# Docs 实现收口与统一验证交接

日期：2026-12-02。固定参考：Univer v1.6.0 / `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。

本清单续接现有实现与 [2026-12-01 真实验证报告](DOC-unified-validation-2026-12-01.md#当前缺口分类docs-合同与嵌入续接后)，不重新统计入口，不用历史通过数覆盖本轮改动。23 组完整范围不变，全部仍未验收。没有列出新开发项的组可以进入统一回归；这不代表全部公开参数、Pro 和 Office 组合已经验收。

当前只读语法/引用审计通过；本轮测试、类型、构建、Rust/WASM、dev、浏览器、Office 往返与性能均未执行。各组的“统一测试”包含既有测试重跑和本轮未运行草稿；真实 Windows IME、明暗主题/焦点、RTL、WebGPU/Canvas2D、权限、撤销重做、内部保存重开和独立 Office 重开仍按全局标准执行。

| ID | 现有真实链路与本轮变化 | 仍需实现 / 当前归属 | 尚未执行的本轮与组合验证 | 接口变化 |
| --- | --- | --- | --- | --- |
| DOC-01 | 文本/段落/节与原布局引擎；`document-text-preparation.ts::layoutModel` 已在有 Worker 时调用 `DocumentPaginationClient`，`document-pagination.worker.ts` 实际执行完整 `layoutDocumentCooperatively`；无 Worker 才使用同引擎回退 | 未发现需要另建分页 Worker 的开发项；原生源段落身份仍是权威 | 完整布局/字体/bidi/shaping、长文档取消/过期、UTF-16/RTL 命中、首屏、传输与峰值内存 | 沿用唯一完整布局任务协议，不再新建简化引擎 |
| DOC-02 | 局部字符/段落格式、typing marks、清除/继承已接命令与历史 | 本轮未发现新开发项 | 输入会话与混合选择、清除/继承、主题/IME、Office 格式重开 | 无新增 |
| DOC-03 | 分节/非等宽栏、有效 story、字段更新；奇偶空白页新增完整原生投影与逆恢复 | 原生 story 的媒体/图表/组合来源 proof 由主任务收口 | odd/even/nextPage、逻辑页号重置、三类 header/footer 关联与外部改写拒绝 | watermark blankPages 与 page-flow 来源扩展；story 变更由主任务协调 |
| DOC-04 | 大纲/折叠；完整 TOC 的样式/TC/SEQ 来源与真实书签，页码格式和 page-only 更新已接；`documentTocPageResultField` 已检查 `metadata.source.nestedInInstruction`，所有页结果消费共用该过滤 | 原 visible-result 开发项已在当前生产链落盘；未发现需重复实现的入口 | `\\t/\\f/\\l`、Roman/alpha/ordinal/relative/picture、嵌套 instruction 与结果、删除源/ACL/单历史/重开 | 内部 `documentTocPageResultField`，公开签名不变 |
| DOC-05 | 列表/复选、嵌套、继续/重启及原生编号来源链已存在 | 本轮未发现新开发项 | 段落分页首段保编号、续段不重复编号；Word 重开 | 无新增 |
| DOC-06 | 真实格模型、合并/嵌套/跨页；source cursor 写完整 native table fragments；`split_current_row` 已为物理 cell wrapper 重分配 SDT 身份，`validate_table_cursor` 校验 table/current row/active merge 所属，`repeated_header` 扩展跨 vMerge 的完整标题范围 | 上述旧在途项已在当前生产链落盘；仍拒绝的完整 bound/atomic/repeating wrapper 场景按 DOC-11 继续分类 | 多格/纵向合并/嵌套/同行多次分页/重复标题、唯一 ID、完整 native inverse/stale-source | PageAnchor.tableContinuation DTO，原布局 cursor 是唯一分页来源 |
| DOC-07 | 图片/裁剪/旋转/环绕/替换、来源与关系链已存在 | 本轮未发现新开发项；原生 story proof 归主任务 | 正文/格内/notes/stories、编辑后原生关系、独立 Word 改写 | 无新增 |
| DOC-08 | 真实链接与独立书签、范围变换、跳转/历史/写出已存在；TOC 使用同一 officeBookmarks | 本轮未发现新开发项 | TOC 来源书签改名/删除、同范围书签、跨表格源与原生目标跳转 | 无第二书签权威 |
| DOC-09 | 全文/story/table 搜索与替换、索引/定位/权限已存在 | 本轮未发现新开发项 | 跨 story/表格、过期结果、replace-all 单历史与受保护源 | 无新增 |
| DOC-10 | 文本锚点、回复/解决与持久评论服务已接；TOC 编辑复用锚点变换 | 本轮未发现新开发项；服务统一验证归主任务 | nested PAGEREF 下标题/页码独立锚点、并发/离线/重连/重启 | 无新增 |
| DOC-11 | 十类控件、属性/锁/父导航、整表/格内 SDT、原生部件库已存在；unbound inline 文本 SDT 可分片；conditional header 已用源书签与 IF/PAGE/PAGEREF 将水印留在完整 bound/atomic/repeating 控件之外 | 仍进入 `duplicate_wrapper` 的 bound/atomic/repeating 物理分片分支明确拒绝；需逐场景确认能否使用现有 conditional carrier 或补齐映射，不能将该拒绝算完成 | inline/cell/row/repeated-header 唯一 ID、锁/绑定不丢失、条件域更新、部件/主题/媒体组合独立 Word 重开 | 派生 unbound fragment ID 与 conditional source bookmark 共用 native allocator；不新建控件权威 |
| DOC-12 | 原生 footnote/endnote 引用、story、编号、分隔与布局已存在；conditional header 已可引用 note 的真实源边界并缓存页码，保留同一原生 note | 仍列为 `continuationOnly` / `noNativeTextAnchor` 的物理页没有完整原生投影；需补剩余 carrier/源映射，不能把所有 note-only 页面笼统标为未实现 | PAGE/PAGEREF 更新与 Repaginate 后真实 note 物理页矩阵，原生引用/字段/bookmark 保真；缓存页码不能代替此验证 | conditional carrier 与 unprojected continuation 分开记录，未覆盖分支仍为开发项 |
| DOC-13 | Code 语法/编辑/源文本、真实 tab 度量及原生 Code 链已存在 | 本轮未发现新开发项 | 原生 Code 跨页、bar/decimal/RTL/软硬换行、字段事件和重复页眉 | 无新增 |
| DOC-14 | 原块级 2–5 栏与节栏分离，非等宽与原引擎 source suffix 均衡已存在；已消费完整分页 Worker | 本轮未发现新开发项 | 同物理页跨栏不产生多余 watermark cut、容器/对象参与均衡、Office 重开 | 不增加第二分页引擎 |
| DOC-15 | LaTeX 编辑/测量/Canvas 及原生 OfficeMath 读写已存在 | 本轮未发现新开发项 | 行内/块级/嵌套容器与 notes/stories、字体/错误/原生重开 | 无新增 |
| DOC-16 | Quote 原生结构容器、进入退出/删除/粘贴/保存已存在 | 本轮未发现新开发项 | 容器内 TOC 源、字段/书签/SDT 跨页 inverse、Office 重开 | 无新增 |
| DOC-17 | Callout 图标/色彩/内容与 Canvas/Ant 属性/持久化链已存在 | 本轮未发现新开发项 | 嵌套表格、页流/TOC 源、主题与独立 Office 重开 | 无新增 |
| DOC-18 | 形状/连接器/组/SmartArt、原生 WPG/原生 chart merge 已存在 | 原生 story image/chart/group proof 由主任务收口 | 根/嵌套组、跨 story、混合图表/SmartArt/嵌入和第三方改写 | 共享 proof 接口归主任务 |
| DOC-19 | Docs 图表 theme 作者值、patch/历史、资源共享、Canvas/print/export 已接 | Docs 补本轮专题证据；共享图表引擎仍由 Sheets/主任务协调 | theme 作者/清除/注册版本/取消/同图多drawing/保存重开，复杂原生 chart 组合 | author.theme 与 public style.theme，运行注册不进入内容历史 |
| DOC-20 | 文本/图片水印、透明度/范围；native DML、普通段落/表格/空白页 page-flow、conditional header 源书签和 guarded inverse 已落盘；Strict DML 已有 parser 草稿 | 残余 unprojected 页、拒绝的 bound/atomic/repeating 分片及效果 DAG 像素执行仍需收口；不能把 retained source 当作可编辑效果实现 | 条件域/锁定 INCLUDEPICTURE/Word 更新重排、Strict 真实文件；ZIP 原段落/table/styles 精确 inverse，stale 来源不回放旧 XML | PageFlow/Replacement/DerivedLink、dependencies、tableContinuation、blankPages 与 conditional carrier；预算独立 |
| DOC-21 | 同一布局场景、字体/媒体准备及真实打印输出已存在 | Rust PDF 与公共命令入口由主任务收口 | 页范围/纸张/边距、全 story/note/图形、WebGPU/2D 几何及真实 PDF | PDF/Worker 协议归主任务 |
| DOC-22 | DOC/DOCX/已有 ODT 读取、真实 DOCX 写出和源保留已存在；新增 watermarks/table/flow guarded reopen | 本轮各新增 DOCX 原生映射按 DOC-06/11/12/20 开发项收口；共享 story/嵌入由主任务负责 | fresh 和 external-stale ZIP、完整 Writer→Parser→Word→Parser、public/internal snapshot | page-flow sidecar 版本1扩展，未知或不匹配的 source 不逆恢复 |
| DOC-23 | 八项真实文档/选区统计、完整分页 Worker 的阶段进度/取消/过期守卫已接生产 | 本轮未发现需要另建 Worker 的开发项 | 真页数/选择统计、长任务实测、关闭/替换文档与取消、传输与峰值内存 | 跟随唯一完整布局任务协议 |

## 本轮明确开发项

Docs 在途文件：`docx_watermark_page_flow.rs`、`docx_watermark_table_flow.rs`、`docx_watermark.rs`、`document_watermark_page_flow.rs`（公共与 parser）、native DML parser、TOC 与 watermark frontend。共享 `docx.rs`、story/native-source、normalize baseline、PDF 和布局 Worker 由主任务持有，Docs 不覆盖。

1. `docx_watermark_table_flow.rs::split_current_row` / `repeated_header` 与 `docx_watermark.rs::validate_table_cursor` 已实现 current-row cell SDT 唯一 ID、cursor 所属和跨 vMerge 完整标题范围，旧在途项改为组合验收。DOC-04 visible-result 过滤也已由 `documentTocPageResultField` 接到完整更新、page-only 与来源书签，不能重复列为未实现。
2. `docx_watermark_conditional_header.rs` 已实现真实源边界书签、IF/PAGE/PAGEREF 及锁定 INCLUDEPICTURE，不拆分完整 bound/atomic/repeating SDT 或 note。`docx_watermark_page_flow.rs::duplicate_wrapper` 的剩余拒绝分支仍需逐场景完成 carrier 选择或原生映射；两条路径分别记录。
3. 仍输出 `continuationOnly` / `noNativeTextAnchor` 的页保留为开发缺口；conditional note carrier 已落盘但未由真实 Word 的 Fields.Update / Repaginate / PAGEREF 验证物理页。缓存页码、`lastRenderedPageBreak` 和成功保存均不能证明最终页定位。
4. Strict DML、富文本/继承、warp、tile/path gradient 和效果图 schema/Rust IO 已有新生产代码，旧“全部未映射”记录不再适用。效果 DAG 的权威 Rust 像素计算与 Worker/渲染接线当前在途；尚 retained 的复杂分支仍需独立映射和逐项证据，不能将来源保留算效果完成。
5. 新真实 ZIP 草稿、nested PAGEREF/ACL/删除源草稿及 DOC-04/19/20 证据收口；草稿不运行。4096 page objects/patches 等有界拒绝与大样本性能必须单独验收。

本清单随已核实的开发项及时更新；最终统一验证失败需要修改生产代码时，状态仍区分“开发未完成”和“实现已接、待验收”。

## 2026-12-02 Docs 主题静态复核

依据 `docs/llm.md` 的 ConfigProvider / Consume Design Token 说明，复核 51 个 Docs Vue 文件。权限列表/错误、页眉页脚说明、表格属性说明与列表选择器由本地 `theme.useToken()` 或 `useRibbonTheme()` 向弹层内容提供变量，避免 Teleport 依赖外层 DOM。工作台字体、Canvas 背景、页阴影/边界、正文/story 选区、光标、搜索、IME、图形手柄和失败引导经 `DocumentSceneInteractionTheme` 消费宿主 token；选区在白纸上使用主题色半透明覆盖，作者文字和纸张业务颜色保持。

Vue 样式剩余颜色字面量为打印纸张白色；表格/文字/绘图作者值与语法着色另属文档内容。只读 SFC/TS/CSS 与相对引用检查为 51 Vue、52 脚本、51 模板、48 样式、519 引用，0 失败；另 3 个 TS/JS 文件 51 引用静态通过，diff 检查通过。新增 2 条场景 token/作者颜色保留草稿未运行，类型、测试、构建、浏览器、真实明暗主题/IME/打印/Office 与性能均仍后置，不能据此提升 23 组验收状态。
