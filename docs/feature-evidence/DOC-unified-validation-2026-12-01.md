# Docs 统一验证与真实编辑链修复

日期：2026-12-01。涉及 DOC-01～17、DOC-20～23 及共享输入、权限、快照边界；完整功能组仍为未验收。此次记录的是下列实际通过场景，不能由局部测试推导全部 Pro、Office 或性能完成。

固定参考仍为 `univer@eaf4cfa04fabdbcfc922c692f3450459f8a29546`。输入和命令依据 `packages/core/src/services/command/command.service.ts`、`packages/docs-ui/src/services/selection/doc-selection-render.service.ts`；分页依据 `packages/engine-render/src/components/docs/layout/block/table.ts`、`layout/block/column.ts`、`layout/model/page.ts`；页眉页脚与菜单依据 `packages/docs-ui/src/menu/header-footer-ribbon.ts`、`packages/docs-ui/src/menu/schema.ts`。本项目保留公开行为，使用自身 Vue/Ant 控件、领域命令、Canvas 排版和 Rust Office 读写。

统一测试发现并修复了以下生产链路：

- 页眉 Escape 关闭原先会清除并使自己的输入会话失效，随后又拒绝恢复正文。工作台现在先核对上下文，再接受本次清除产生的代数；观察者引起的其他上下文变化仍被拒绝。共享 Facade 缓存和原子输入状态发布同时消除正常编辑后宿主反复更换和中间无效会话。
- 表格结构更新后，旧排版覆盖层可能仍含已删除格和超出新网格的行列。覆盖层按当前 owner 身份及轴范围判断，避免 Vue 渲染和后续交互异常。连续节首片现在按完整页高度判定禁止拆行；能放进下一页的整行不再被当前短片误判为超高行。
- 公共快照原先把第一节分栏写为全局设置，却没有明确保存后节的有效单栏设置；重开会错误继承第一节的异宽栏。输出逐节写有效布局，输入的明确等宽栏同时清除继承的异宽栏来源，保留未知字段和明确页码重启语义。
- 旧代码块的真实文本编辑现在同步保留包中的源文本。结构包装命令把明确受影响段落也纳入权限检查，避免未改变段落 JSON 的 callout 包装绕过段落 ACL。
- 空 note/entity 运行不再污染选中文本的字体混合态或阻止移除缓存编号前缀。清除格式对只有派生默认样式来源的正文保持幂等，避免重开后制造无实际效果的内容历史。
- 缺省脚注装饰按虚拟宿主读取并在首次编辑后真实持久化；尾注片段标记实际消费节。Custom XML 的 MIME 判断统一大小写，合法属性资源不再被拒绝。
- Chromium 的 XML 错误节点可以位于根元素内部；平台适配现在同时检测该 XHTML 解析错误节点，构造文档和替换 XML 来源均能原子拒绝无效 XML。
- 内容控件属性和 Canvas 值浮层在 Ant Form 校验完成事件后提交，避免自动与手动校验竞争。键盘导航到控件边界不再自动增加“控件内部”身份，Enter 可在控件前拆段并把原控件移到后段；显式控件操作保留原语义。
- 工作台统一通过 `liveDocumentApi` 读取仍存活的 Facade，配合共享 `hasDocument/isDisposed` 防止销毁/重开时同步 watcher 读取已删除的 revision。标题的段落操作入口为折叠按钮保留单独位置；非预设缩放值在 Footer 和 Ribbon 中保留百分号。
- 工作台在相同文档内容下复用 Facade 的权威模型身份，避免本地归一化副本使图片编辑的 owner 检查失效。公共正文解码识别写出方的 `officeStudio.blockType='image'`，块图片及其后的空段落不再被误解为段内原子并触发空运行来源错误。
- 通用绘图选择器对图片专属的 Ctrl/Shift 多选让出事件，由图片控制器保留批量变换与剪贴板；混合对象继续走共享绘图路径。内容控件保留当前 Ant 输入焦点；浮层已被观察者导航关闭且焦点回到 body 时，恢复到新输入位置，不还原旧光标。这两项正在执行完整组件回归，按实际结果继续登记。
- 混合形状、图表和图片及其组合使用同一富剪贴板载荷，带完整作者数据、组关系和图片格式；复制/剪切/粘贴重建独立身份并维护实际段落锚点，首次粘贴到没有图形的文档也能保存重开。普通文本粘贴继续更新原有领域对象。
- 取消编辑命令明确返回 `accepted:false`，真实无操作保持接受；公式、目录和图片草稿据此保留取消前内容。目录删除按钮现在连接真实命令、内容历史及公开快照。
- 编号缓存检查在跳过空运行前拒绝注释/公式原子。相同图片字节替换内容控件时复用资源身份，避免相同上传制造历史。公式菜单把指向已有公式的光标扩到原子范围，再核对内容锁和权限。

原生读写修复还覆盖嵌套部件库图像的绝对媒体关系、外部表格网格覆盖、整行内容控件 anchor 更新、重复节删除后的评论清理及同边界 SDT 顺序。解析 DTO、领域快照和公共 Univer 快照分别验收，没有用内部 JSON 保存替代 DOCX 输出。

| 已执行范围 | 真实结果与证据 |
| --- | --- |
| Docs 模型、命令、布局、权限和快照契约 | 最终源码冻结后刷新 143 文件（140 个根目录 `document-*`、2 个 rendering/document 文件和 `docs-table-toolbar`），按文件最新完整结果 1959/1959，失败及跳过均 0。18 批单 worker、每进程 2 GiB，逐用例 verbose 与独立 JSON；批1旧编号夹具由整文件 15/15 复验覆盖。`test-results/docs-final-unit-batch-01.json` 至 `docs-final-unit-batch-18.json`、`docs-final-clear-formatting.json`；去重明细 `test-results/docs-final-unit-current.json`。旧 137 文件/1881 项基线已被本轮覆盖，不相加，不等于全仓一次运行或全部功能组验收。 |
| 最后表格与分节回归 | 6 文件、97/97，包含分节 API、异宽表格源后缀重排、真实内容几何和排版统计。`test-results/docs-table-section-final.json`。 |
| Notes 与默认装饰 | 57/57，包含缺省装饰宿主、清除格式和布局。`test-results/docs-notes-core-final.json`。与上方集合有重叠，不累加。 |
| Docs 实际工具栏与剪贴板浏览器 | Edge 12/12，页眉字段/Escape/正文光标、页边距、未先聚焦 Canvas 的插表、行列删除及撤销重做、锁定控件、符号/emoji、SDT、实际剪贴板 HTML/纯文本/匹配格式和过期读取。`tests/browser/docs-toolbar-table.spec.ts`；`test-results/docs-toolbar-table-final.log`。最新运行没有 Vue/Worker 错误。 |
| Docs 属性、锁定和拆段集成 | Edge 2/2，Canvas 替换真实控件值、属性锁定拒绝编辑、撤销重做、内部快照重开，以及键盘 Enter 拆段后保留控件身份并撤销还原。`test-results/docs-feature-panels-accepted.log`。 |
| 查找、标题与缩放浏览器 | Edge 18/18：查找与全文替换/取消/过期/只读预览 6、标题折叠/嵌套大纲/重开/输入锁 5、两模式两布局缩放/历史隔离/切换/主题 7。`test-results/docs-browser-guard-navigation.json`。 |
| Custom XML 浏览器 | 真正浏览器 XPath 17/17，来源候选 6/6。命名空间、别名、跨故事区、日期和列表的词法值、缺失源/坏 XML/坏 XPath、权限/锁及事务回滚。`test-results/docs-browser-xml-search-final.json` 中 bindings 文件；`test-results/docs-browser-first.json` 中 candidate 文件。其余文件的较早失败由后续定向结果替代。 |
| 输入与属性最终合同 | 126/126，含控件边界、属性、输入会话、缩放、设置和 Ribbon。`test-results/docs-final-input-form-guards.json`。与上方契约集合部分重叠，不累加。 |
| 图片公共正文与发布合同 | 53/53，含块图片后空段落、稳定 ID、资源和空运行来源，以及模型发布与销毁读取守卫。`test-results/docs-image-body-final.json`。与上方契约集合重叠，不累加。 |
| 图片定向真实浏览器 | 3/3，实际上传解码→撤销重做→公共快照重开、段内翻转及历史、段内键盘与相邻文本保留。`test-results/docs-browser-images-final.json`。这是 3 个定向场景，不是全部图片家族完成。 |
| 作者水印完整浏览器家族 | 10/10，文字、上传图片、页范围和层级、历史及公开重开、合成 IME 守卫、URL 回车校验，真实 Canvas2D/WebGPU 打印及隔离打印输出，实际 Worker DOCX 解析/写出。`test-results/docs-browser-round3-author-watermark.json`。 |
| 混合绘图剪贴板 | 模型 7/7、浏览器 2/2；Canvas 真实选择形状+图表+图片及 Ctrl+G 组合，原生 ClipboardEvent 复制/剪切、撤销重做、粘贴新身份和公开重开完整几何/组数据。`test-results/docs-clipboard-toc-final-contract.json` 中 drawing 文件；`test-results/docs-drawing-clipboard-browser-next.json`。 |
| 图片批量与段内完整家族 | 批量 18/18、段内 5/5。真实选区、变换、复制/剪切/粘贴、段内键盘及相邻文本、撤销重做、资源/格式保留和保存重开。`test-results/docs-browser-round3-image-batch.json`、`docs-browser-recheck-image-inline.json`。 |
| 大纲和目录完整浏览器家族 | 大纲 5/5、目录 6/6；Canvas 选区与导航、分页、更新及实际删除、取消与重开。`test-results/docs-browser-recheck-outline.json`、`docs-browser-round4-toc-pagination.json`。 |
| 公式工作台完整浏览器家族 | 9/9，源码原样保存、真实 Canvas 公式命中、表格/页眉/脚注宿主、取消/过期/观察者选区、公开重开、主题与组合输入守卫。`test-results/docs-browser-round10-latex-workbench.json`。 |
| 页眉页脚 Ribbon 完整家族 | 9/9，classic/grid 布局、真实导航/只读命令、compact/溢出表单、主题、焦点、显隐及请求范围变更。`test-results/docs-browser-round10-header-footer-ribbon.json`。 |
| Rust Office parser 全库 | 最新 513/513，含六种故事区内物理 Table/PAGE 来源索引回归；`test-results/unified-parser-story-address-final.log`。旧 510/510 已被该完整结果覆盖。 |
| Rust Office writer 全库 | 329/329；`test-results/unified-writer-native-compat.log`，以及主任务维护的生产 Office/Worker 重建与往返记录。 |

旧草稿同时修正了可复核的契约错误：取消命令返回 false；结构编辑建立真实输入会话；内容控件创建后重新获取 live block；note 插入后查询重映射身份；公共 `save()` 与内部 `saveModel()` 区分；页眉局部内容和逐故事区继承分开判断；导航断言允许布局派生 affinity；TOC 使用真实 heading-target 解析。真实权限、历史和保存重开断言保留。无效 SDT 块身份明确拒绝，不能以“保原”绕过模型验证。

浏览器组件服务器关闭 HMR，防止并行验证时重复端口或模块热更干扰会话；该设置仅用于验证环境。更多 Docs 浏览器组件场景、真实 Windows IME、完整明暗/RTL 交互、Office 兼容程序独立重开、复杂浮动对象与 note/table/section 组合及大文档性能继续按实际结果记录。上述测试没有提供全量 Office 视觉或大样本性能达标证据。

共享类型、正式前端/WASM 重建、生产 Office 8 项和协作验证见[共享统一验证记录](COMMON-05-07-09-unified-validation-2026-12-01.md)。跨工作台汇总由主任务维护，避免把重叠定向案例重复计数。

## 续接修复与完整回归（2026-12-01）

以下为统一验证发现的真实实现差异，均已落盘；完整浏览器报告按文件覆盖，定向诊断与跳过项不当作整组验收。

- 旧页眉组合输入提交后，工作台用尚未同步的界面范围核验自身成功的输入 advance，继而错误取消并把光标移到缓冲区末尾。现在直接核对权威 API 结果，再同步界面；连续格式快捷键允许自身合法的会话续期，KeepAlive 重新激活时重绑输入宿主，跨故事区导航先取消旧组合输入。完整故事输入 59/59 已通过，包含精确 UTF-16 光标、单次 generation、输入格式、陈旧节点拒绝与撤销历史。
- 富字段插入的继承样式增加基线，避免覆盖缓存中逐字符颜色、粗斜体和链接。模型/格式相关 48/48 通过，含新插入保真回归。
- 故事区多段投影不再把来源 run 的 id/text 复制到换行 run，避免重复段落。旧内部表格的缺省 style、rowSpan 和 colSpan 在领域归一化补齐；显式无效跨度仍拒绝，输入原对象保持不变。
- 全量更新原生目录时，内容控件锚点按每次替换前的真实文本依次映射，修复标题增长和页码缩短组合被错误判成不可更新；相关原生目录/父字段 23/23 通过，新回归同时检查两个控件范围及源模型不变。
- 混合段落状态实际传入 Ribbon 和 Ant 段落表单，首段样式不再覆盖混合状态。清单保留独立 gutter，避免段落 T 操作按钮拦截勾选。
- Notes/目录布局发布检查 Facade 是否仍存活，避免替换文档时同步读取已销毁模型。内容控件的显式输入身份随公共选区切换同步，防止旧控件亲和性阻止普通文本输入。
- 首页不同/奇偶页选项等待当前内容版本的完整布局发布后再重定向故事区；nextTick 不再代替字体与异步布局完成。目录 Canvas 颜色验证读取浏览器合成截图像素，避免对已呈现 WebGPU buffer 的无效 Canvas2D 拷贝。
- 表格类型选择保留真实标签/ID 关联并提供可用弹层宽度，虚拟选项中的重复标签仍按各自身份写入；完整表格工作台 46/46 已通过。
- 数字目录字段起点紧随制表符时，输入格式取首个数字结果的真实样式；标题侧仍保留标题格式。新增只读格式契约与既有工具栏状态合计 50/50 通过。

本轮静态核对：Docs 工作台及 `components/document` 下的 Vue 模板没有原生 `input/select/textarea/button/details/summary` 标签；输入和可替换交互继续由 `antdv-next` 承载。生产故事输入/Canvas 文件无临时调试日志，相关 diff 与浏览器测试语法检查通过。静态标签核对不替代真实 Windows 输入法或所有主题/RTL 场景验收。

实际新增/重跑证据：`docs-story-projection-fixes.json`（33/33）、`docs-table-projection-fixes-final.json`（25/25）、`docs-rich-field-insertion-contracts.json`（48/48）、`docs-toc-sequential-anchors.json`（23/23）、`docs-final-source-contracts.json`（77/77）、`docs-toc-numeric-caret-format.json`（50/50），以上存在重叠，不相加到旧基线。完整超链接 24/24（`docs-browser-round19-hyperlinks.json`）；内容控件工作台完整 73/73（`docs-browser-round21-story-sdt-structured.json` 的对应文件）。完整 Home 43/43、Toolbar 31/31、Notes 15/15 已通过（`docs-browser-round23-home-notes-toolbar-tables.json`）。更新后的完整故事输入 59/59、表格 46/46 均通过（`docs-browser-round26-story-tables.json`），覆盖旧表格 45/46 的结果。完整结构化内容 59/59 通过（`docs-browser-round27-structured.json`），包含原生 Code、制表位、字段缓存/锁、Canvas 输入、历史与实际 Office 重开。

完整分节布局 42/42 通过（`docs-browser-round29-section-layout.json`，186 秒），包含 classic/grid 的实际对象几何、跨页源表格、Rust 快照、原生 DOCX 图片尺寸、数字目录格式与导航、明暗 Canvas 颜色、独立页眉页脚、字段插入/缓存及过期操作拒绝。最后一轮测试同时严格检查 150% 缩放的视图元数据与全部内容不变、undo/redo 均为 0、dirty=false；没有把可持久化视图设置误当内容编辑。

最后四个待收敛家族共 206/206 通过，均为整文件运行且无跳过；上述九个家族按各文件最新完整结果共 392/392。聚合脚本由主任务维护，避免与更早完整家族或重叠契约重复累加。本轮已记录的失败全部有对应修复及完整文件复验。真实 Windows IME、大文档性能及全部 Pro/Office 组合仍不能据这些报告宣称全量验收。

最终非浏览器刷新又纠正一份旧编号夹具：零文本脚注处在缓存前缀内部时，来源基线明确拒绝把该前缀当可消耗编号。正向映射场景把独立脚注放在合法前缀末端，保留注释/控件偏移和空实体 ID 的严格断言；新增负向场景确认前缀内脚注保留原文、实体及正确正文格式。完整 `document-clear-formatting` 15/15 通过，没有修改生产实现或放松实体保护。

## 当前缺口分类（最终 Docs 合同刷新后）

本节依据当前代码和上述实际报告，替代早期文档的“全部草稿未运行”“仍没有部件库/对象均衡/原生 Code 等”状态描述；不重新清点入口，也不把本节当所有功能组通过证明。

| 类别 | 当前结论与具体边界 | 来源 |
| --- | --- | --- |
| 仍有实现缺口：跨基准原生组合 | 普通 shape/image/chart 混合组与资源闭包已实现。成员的 host、positionH/V、环绕等基准不一致时，writer 跳过整体 WPG 计划，保留各成员写出；尚未等价为同一真实原生组。 | [组计划](../../crates/office-writer/src/docx_shape_groups.rs)、[后续原生实现与保真边界](DOC-18-22-COMMON-05-native-shapes-2026-11-29.md) |
| 仍有实现缺口：原生图表编辑后的未知属性 | 未改图表内容可回放完整 OPC 关系闭包；修改数据或设置后使用当前作者生成新 chart/嵌入 XLSX，尚无原未知 chart XML 的完整局部合并。普通可编辑图表和混合组图表不能再描述为未实现。 | [图表原生出口](../../crates/office-writer/src/docx_document_charts.rs) |
| 仍有实现缺口：嵌入公开接口与就地显示 | 实时/固定快照子工作台和离线快照 Canvas 已实现，DOCX/XLSX 已写实际嵌入包及 OLE 关系。Docs 锚点通过 Ant Drawer 打开；内容块内就地 viewer、固定版完整 FEmbed facade 尚无对应入口；嵌套嵌入快照的 Office package 仍明确拒绝。 | [锚点视图](../../packages/office-studio/src/features/collaboration/views/OfficeAnchoredEmbedding.vue)、[离线快照](../../packages/office-studio/src/features/collaboration/office-embedded-snapshot.ts)、[实际 OLE](../../crates/office-writer/src/docx_embeds.rs)、[嵌套包限制](../../crates/office-writer/src/embedded_office_package.rs) |
| 已实现、覆盖矩阵未完成：公开 Pro | 列表/表格、十类内容控件、note、Code、多栏、LaTeX、Quote/Callout、水印和共享形状/SmartArt/图表已有模型、命令、历史与持久链路。上述完整浏览器及合同只验收各自报告中的真实场景；全部公开 Pro 参数组合、演示对照和所有宿主交叉组合仍需逐项验收，不能从按钮数量或文件数推导。 | 本文各完整报告；共享绘图/图表由主任务合并 |
| 已实现、覆盖矩阵未完成：复杂部件 | 真实库选择、捕获/复用/重命名/删除、原生 glossary、独立样式编号/媒体、字段/公式已实现。模板级库、独立复杂主题、结构字段/浮动对象及 Word 二次编辑的组合覆盖仍无完整证明；其中历史文档标“待补”的细分项应对当前源码再确认，不能整体退回“docPartObj 未实现”。 | [部件服务](../../packages/office-studio/src/features/document/services/document-glossary.ts)、[当前部件实现证据](DOC-11-22-native-glossary-2026-11-30.md) |
| 已实现、覆盖矩阵未完成：Office 混合对象 | 本轮整文件已通过 balanced image/table/columns、源行跨页、native header Code/PAGE 与实际 DOCX 再导入。真实 Word/Excel 独立打开另存有四份样本证据；复杂 shape/chart/SmartArt/OLE/部件混合及第三方改写后的全部外观、关系和编辑矩阵仍未覆盖。 | 本文 Section42/Structured59；[原生 Office 样本](COMMON-09-native-office-roundtrip-2026-12-01.md) |
| 验收尚缺：真实 IME/完整外观/大样本 | Windows 实际输入法、完整 RTL/shaping/字体、全部主题焦点组合、Docs 大文档首屏/滚动/编辑/取消、Worker/WASM 复制与峰值内存仍需真实测量。合成 composition、局部 Canvas 像素和小样本合同不替代这些证据。 | [渲染计算标准](../RENDERING_AND_COMPUTE_STANDARD.md)、本文报告的场景边界 |
| 仅旧证据过期 | “运行数为0”、完整 Picker 未实施、旧故事输入/公开对象几何/原生 Code 失败、无图库功能、无自包含嵌入包、所有对象均衡未实现等早期表述已不代表当前代码；以本轮按文件最新完整报告及当前来源替换。保留历史记录时应标明时间，不能作为当前实现缺口重复阻塞。 | 本文 143 文件/1959 合同、最后四组206/206、现有后续来源 |
