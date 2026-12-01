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
| Docs 模型、命令、布局、权限和快照契约 | 嵌入续接前刷新 143 文件（140 个根目录 `document-*`、2 个 rendering/document 文件和 `docs-table-toolbar`），按文件最新完整结果 1959/1959，失败及跳过均 0。18 批单 worker、每进程 2 GiB，逐用例 verbose 与独立 JSON；批1旧编号夹具由整文件 15/15 复验覆盖。`test-results/docs-final-unit-batch-01.json` 至 `docs-final-unit-batch-18.json`、`docs-final-clear-formatting.json`；去重明细 `test-results/docs-final-unit-current.json`。旧 137 文件/1881 项基线已被本轮覆盖，不相加，不等于全仓一次运行或全部功能组验收。嵌入续接的最新结果另见下节。 |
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

## Docs 就地嵌入与子工作台边界（2026-12-01）

涉及 COMMON-03/05/06/10/11、DOC-01/06/08/09/12/21。固定 Pro 公开类型依据沿用[嵌入关系记录](COMMON-10-embedded-unit-workbench-2026-11-30.md)，布局与输入仍使用本项目的领域模型、命令、Canvas 和独立协作服务。本批没有新增常规 Ribbon 根。

- 嵌入段落预留完整作者高度，普通标签的字体和硬换行不会把子工作台拆成文本行。正文、嵌套表格、脚注与重复页眉分别发布真实宿主地址、物理页和裁剪区；覆盖层保持完整子编辑尺寸，只裁剪可见区域。frame 身份不包含可变化的 x/y，重复页/栏仍有独立身份。[布局](../../packages/office-studio/src/features/document/layout/document-embedded-layout.ts) · [段落流](../../packages/office-studio/src/features/document/layout/document-paragraph-layout.ts)
- 父内容变化准备新布局时保留现有子会话，避免短暂的模型/布局身份不一致清空子历史。宿主删除、查看权失效、离开视口、KeepAlive 失活仍释放。完整浏览器已验证前方段落增高后 frame 位置变化、key 不变、子 undo 保留；子 Ctrl+Z 不回退父内容。[Canvas 宿主](../../packages/office-studio/src/components/document/DocumentCanvasViewport.vue) · [覆盖层](../../packages/office-studio/src/components/document/DocumentEmbeddingOverlay.vue)
- Docs 文字命中、图片本地右键位置、表格与栏宽拖动接入同一二维 client 坐标适配；拖动自动滚动按本地视口边缘计算。实际点击的独立测试 oracle 使用零尺寸 DOM 测量点的真实 BCR，不调用生产转换 helper。父 125% 缩放与祖先旋转/偏斜下均命中 `child-body` 的 UTF-16 offset 5，随后输入和撤销重做只改变子文档。表格/栏宽拖动的全部变换组合仍待专项覆盖。[共享坐标适配](../../packages/office-studio/src/features/embedding/office-embed-client-point.ts)
- 子 Docs 自身处理 Ctrl/Cmd+F/H/P，分别复用查找 operation 和打印 command；包含它的父工作台跳过内部子边界。Ctrl+K 使用真实 Canvas 点击建立的子输入会话打开链接弹窗。查找/替换和打印取消后均恢复子 Ant 输入焦点，父查找面板与打印请求保持关闭。Ctrl+S 从 Canvas、工作台保存事件到共享 Reference 的真实 flush，独立 ntex 客户端重开读到子内容，且只调用一次 flush、父历史保持 0。[工作台](../../packages/office-studio/src/components/DocumentWorkbench.vue) · [查找表单](../../packages/office-studio/src/components/document/DocumentFindReplacePanel.vue) · [引用保存连接](../../packages/office-studio/src/features/collaboration/views/OfficeEmbeddedReference.vue)
- Canvas 在实际 render 返回后向视口根派发冒泡的 `office-canvas-rendered`。浏览器夹具在通知回调中立即复制真实父/子 Canvas 有效像素，证明冻结镜像消费者可取得本次绘制结果；该测试是绘制完成通知契约，不是完整视觉或性能基准。
- `OfficeStudio.isReadOnly` 已传入 Docs permissionContext，字符/段落/对象与内容控件状态随同一能力判断变化；本地评论提交、权限管理、内容历史按钮与文档名输入同步拒绝只读作者操作。只读为 true 的本地引用 UI 闭环继续随共享 source/runtime 验证，不由本次普通引用结果推导完成。

| 本批已执行范围 | 真实结果与证据 |
| --- | --- |
| 嵌入布局及关联合同 | 7 文件 69/69，无失败/跳过，含新增嵌入布局 14、段落 5、Office embedding 9 及既有表格/栏宽/note/story 回归。`test-results/docs-embedded-layout-regressions-2026-12-01.json`。与前述 143 文件基线有重叠，不直接相加。 |
| Docs 嵌入完整浏览器家族 | 22/22，无跳过，Edge、1440×1200、deviceScaleFactor 1.25、真实 Ant/Canvas 与独立 ntex 服务；52.43 秒。覆盖表格、重复页眉、脚注、来源切换、快照离线重开、缩放裁剪、变换命中、子快捷键/历史/保存、权限恢复、重排和会话释放、主题回焦及父组合输入防穿透。`test-results/docs-embedding-browser-complete-new-2026-12-01.json`。早期 17/18 的布局等待失败由当前完整结果覆盖；前置定向报告有跳过，不计为整组结果。 |

完整命令使用 `pnpm.cmd exec vitest run --config vitest.components.config.ts packages/office-studio/tests/document-embedding.browser.test.js --maxWorkers 1 --reporter verbose --reporter json --outputFile.json test-results/docs-embedding-browser-complete-new-2026-12-01.json`，`NODE_OPTIONS=--max-old-space-size=2048`。夹具与测试见[实际浏览器用例](../../packages/office-studio/tests/document-embedding.browser.test.js)和[嵌入夹具](../../packages/office-studio/tests/fixtures/document-embedding.html)。本次子 workbench 坐标、快捷键与只读 UI 修改之后尚未由主任务刷新最终类型/正式构建；真实 Windows IME、嵌套 Office 包、完整 Pro 宿主交叉组合与大样本仍未验收。

## 当前缺口分类（Docs 合同与嵌入续接后）

本节依据当前代码和上述实际报告，替代早期文档的“全部草稿未运行”“仍没有部件库/对象均衡/原生 Code 等”状态描述；不重新清点入口，也不把本节当所有功能组通过证明。

| 类别 | 当前结论与具体边界 | 来源 |
| --- | --- | --- |
| 已实现、组合验收未完成：跨基准原生组合 | 当前 writer 以组合显式 placement 为原生 WPG 定位权威，检查真实唯一锚点并保留成员原放置供解组恢复；不再因成员基准不一致而统一跳过组。根/嵌套名称、可见性及选择锁保真已接入；完整跨 story、混合图表及第三方重排仍待组合验收。 | [组计划](../../crates/office-writer/src/docx_shape_groups.rs)、[最新组合续修](DOC-18-drawings.md#continuation-2026-12-01) |
| 已实现、组合验收未完成：原生图表编辑后的未知属性 | 当前 `graphic` 已调用三方 native merge，作者生成结果与保留的来源 chart XML / OPC 关系经共享合并策略处理。原“尚无局部合并”仅描述旧冻结点；复杂未知扩展、混合组和真实 Office 改写后矩阵仍需验收。 | [图表原生出口](../../crates/office-writer/src/docx_document_charts.rs)、[原生合并](../../crates/office-writer/src/docx_chart_native_merge.rs) |
| 已实现、覆盖矩阵未完成：Docs 就地嵌入 | 正文、表格、重复页眉与脚注已用完整子 Canvas 工作台就地显示；引用、固定快照、离线快照、父子历史/快捷键、裁剪与生命周期已有本节历史浏览器证据。当前 Office package 已递归调用本项目 writer，并按 8 层、4 MiB 及节点预算控制来源；不再全面拒绝嵌套。最新 FEmbed/快照捕获、完整嵌套包及第三方 Office 改写后交互需重新组合验收，旧浏览器结果不覆盖这些新改动。 | [就地覆盖层](../../packages/office-studio/src/components/document/DocumentEmbeddingOverlay.vue)、[引用工作台](../../packages/office-studio/src/features/collaboration/views/OfficeEmbeddedReference.vue)、[离线快照](../../packages/office-studio/src/features/collaboration/office-embedded-snapshot.ts)、[实际 OLE](../../crates/office-writer/src/docx_embeds.rs)、[嵌套包预算](../../crates/office-writer/src/embedded_office_package.rs) |
| 已实现、覆盖矩阵未完成：公开 Pro | 列表/表格、十类内容控件、note、Code、多栏、LaTeX、Quote/Callout、水印和共享形状/SmartArt/图表已有模型、命令、历史与持久链路。上述完整浏览器及合同只验收各自报告中的真实场景；全部公开 Pro 参数组合、演示对照和所有宿主交叉组合仍需逐项验收，不能从按钮数量或文件数推导。 | 本文各完整报告；共享绘图/图表由主任务合并 |
| 已实现、覆盖矩阵未完成：复杂部件 | 真实库选择、捕获/复用/重命名/删除、原生 glossary、独立样式编号/媒体、字段/公式已实现。模板级库、独立复杂主题、结构字段/浮动对象及 Word 二次编辑的组合覆盖仍无完整证明；其中历史文档标“待补”的细分项应对当前源码再确认，不能整体退回“docPartObj 未实现”。 | [部件服务](../../packages/office-studio/src/features/document/services/document-glossary.ts)、[当前部件实现证据](DOC-11-controls.md#doc-11-22-native-glossary-2026-11-30) |
| 已实现、覆盖矩阵未完成：Office 混合对象 | 本轮整文件已通过 balanced image/table/columns、源行跨页、native header Code/PAGE 与实际 DOCX 再导入。真实 Word/Excel 独立打开另存有四份样本证据；复杂 shape/chart/SmartArt/OLE/部件混合及第三方改写后的全部外观、关系和编辑矩阵仍未覆盖。 | 本文 Section42/Structured59；[原生 Office 样本](COMMON-09-native-office-roundtrip-2026-12-01.md) |
| 验收尚缺：真实 IME/完整外观/大样本 | Windows 实际输入法、完整 RTL/shaping/字体、全部主题焦点组合、Docs 大文档首屏/滚动/编辑/取消、Worker/WASM 复制与峰值内存仍需真实测量。合成 composition、局部 Canvas 像素和小样本合同不替代这些证据。 | [渲染计算标准](../RENDERING_AND_COMPUTE_STANDARD.md)、本文报告的场景边界 |
| 仅旧证据过期 | “运行数为0”、完整 Picker 未实施、旧故事输入/公开对象几何/原生 Code 失败、无图库功能、无自包含嵌入包、所有对象均衡未实现等早期表述已不代表当前代码；以本轮按文件最新完整报告及当前来源替换。保留历史记录时应标明时间，不能作为当前实现缺口重复阻塞。 | 本文 143 文件/1959 合同、最后四组206/206、现有后续来源 |
