# ONLYOFFICE 功能对照与已有实现纠错

最新批量：[XML数据导入](feature-evidence/SHEET-text-import-2026-12-04.md#xml-data-import-2026-12-04)已接Rust解析、现有区域/新工作表、Ant预览/覆盖、Facade、单次历史及六工具互斥；[Docs整块回退与联合容量](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-block-group-capacity-2026-12-04)已补相邻keep链/整表/结构行及重复容量状态处理。全部未验收，完整差项继续保留。

本轮继续批量补[导入识别/参数及五数据工具互斥](feature-evidence/SHEET-text-import-2026-12-04.md#text-import-batch-boundaries-2026-12-04)、[迷你图与去重WASM边界](feature-evidence/COMMON-11-wasm-performance.md#data-tools-wasm-owner-2026-12-04)及[Docs注释模式回退/空尾页收尾](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-note-mode-replay-2026-12-04)。当前段落和有界→故事切换的受控回放已补；跨段落/表格整体回退及正文/脚注容量联合回溯仍待完成。全部未验收。

本次批量续接：[从文本/CSV导入](feature-evidence/SHEET-text-import-2026-12-04.md)已接文件/URL/文本、编码、目标、预览、覆盖、权限/历史/Facade及Rust记录解析；XML及完整组合仍有差项。Docs补[后继note/keep链与多目的片段](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-note-chain-fragments-2026-12-04)和[子栏父位置/已分配帧回放](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-column-parent-replay-2026-12-04)。全部未验收；下方旧“子栏父cursor、未知帧当前段落回退未完成”按这两条具体进展更新，仍有整体回退与联合容量差项。

更新：2026-12-04。当前状态：已进入生产实现和已有行为纠错，产品功能未验收，测试后置。适用 Sheets / Docs 及共享能力；其余 ONLYOFFICE 产品入口须单独清点，不能用本表宣称整个办公套件已覆盖。

本批续接[Solver结构证明与原始精度](feature-evidence/SHEET-solver-2026-12-04.md#solver-affinity-2026-12-04)：有限试点不再单独授予最优状态，暂不能证明的依赖返回linearityUnproven，严格约束精度与WASM输出重试草稿已补；任意公式支持仍有差项。Docs补[目的帧联合分页要求](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-note-joint-requirement-2026-12-04)，未知帧后的已提交内容回退及全keep链联合回溯仍未完成。两项均未验收。

## 1. 目标与证据规则

产品同时满足：Univer v1.6.0 的灵活配置/插件/Facade/命令契约、原 Sheets / Docs 全部 Pro 范围、ONLYOFFICE 对应办公功能及正确行为。功能目录取两者并集，相同能力映射同一模型与命令，差异写明产品语义和兼容方式。功能正确性、性能、保真与可配置性均为交付要求。

用户明确要求：**已有功能也必须与 ONLYOFFICE 对比，查到不正确的行为后修正；未完成功能在 ONLYOFFICE 有可用实现时可直接采用。** 不只补缺失按钮，不把“已有实现”当成免检理由，也不因为本轮源码暂未展开而缩小目标。

固定来源、三仓库职责、版本差异、复用方法和性能方案统一见 [源码参考](ONLYOFFICE_REFERENCE_AND_PERFORMANCE.md)。Univer 基线保留 [65 组清单](UNIVER_FEATURE_PARITY.md)，它不是 ONLYOFFICE 的全量功能数。

Univer 范围、入口和 API 以现有记录续接，后续不再默认重读其源码或反复全量清点；可配置/可定制化约定持续有效。主要比较 ONLYOFFICE 与本项目当前行为，只有记录缺少具体关键契约时才定点补证；未核实细项不会因停止重复清点而自动变成已完成。

逐行为台账至少保存以下字段：

| 字段 | 必填内容 |
| --- | --- |
| 身份和来源 | `featureId/behaviorId`、产品、来源仓库/提交/路径/符号；区分 Univer、ONLYOFFICE 与本地扩展 |
| 上游行为 | 触发、输入、输出、选区/story/对象、模式、边界、错误、显隐/禁用和默认值 |
| 当前实现 | 当前生产入口、命令/模型/算法/Worker/写出位置；已有不等于已正确 |
| 差异分类 | 已确认错误、功能缺失、交互不同但语义兼容、符合契约的架构差异、待核实 |
| 修正与复用 | 具体改法、可直接采用的文件/依赖/许可证、适配点、单一权威数据与迁移 |
| 开放能力 | 插件注册/卸载、schema 配置、Facade/事件、权限和多实例隔离 |
| 闭环与状态 | 历史、内部/公开保存重开、Office 样本、错误与取消、性能；研究/待实现/已实现未验收/已验收分别记录 |

冲突时保留可调用的 Univer 公开兼容契约，ONLYOFFICE 行为通过同一领域服务补齐。需要交互策略配置时明确默认值与模式；不能通过配置开启已经被权限或模型不变量禁止的写入。

<a id="existing-feature-review"></a>

## 2. 本次已核对的已有功能与真实差异

下表结论来自 2026-12-04 本地源码静态对照及后续生产修改；逐项区分待实现和已实现未验收。上游源路径相对 `E:\rust_test\web-apps`，本地 `src/…` 相对 `packages/office-studio/src`。

| ID / 能力 | ONLYOFFICE 实际依据 | 本项目核对结果 | 后续处理及状态 |
| --- | --- | --- | --- |
| OO-SORT-01 普通排序选区扩展 | `apps/spreadsheeteditor/main/app/controller/Toolbar.js:1334`，`asc_sortCellsRangeExpand` 提供扩展、保持当前选区、取消 | 单格自动扩展及局部选区确认已接 `sheet-sort-selection.ts` 与工具栏 | **已实现未验收**：API、ACL、撤销及文件重开见 [排序证据](feature-evidence/SHEET-11-12-filter-sort.md) |
| OO-SPLIT-01 文本分列 | `DataTab.js:203` 调用 `Common.Views.OpenDialog` 的 Columns 模式，再提交 `asc_TextToColumns` | OfficeStudio 注册、Facade、index、Data Ribbon、Ant 对话框已接；公开 API 保留 literal 语义 | **已实现未验收**：[分列证据](feature-evidence/SHEET-02-selection-editing.md#sheet-text-to-columns-onlyoffice-2026-12-04)，取消及覆盖确认草稿后置 |
| OO-SPLIT-02 大范围分列 | 上游提交 SDK `asc_TextToColumns`，控制器未暴露计算内核 | 本地 Rust stepper / Worker、owner 隔离、取消、过期和预算已接；结果原子提交 | **已实现未验收**：上限 64M UTF-16 单元、16M 字段；数字识别仍在 TS 分块处理，不声称全部计算进入 WASM |
| OO-SPLIT-03 高级数字选项 | `common/main/lib/view/OpenDialog.js` 及 `AdvancedSeparatorDialog.js` 的小数、分组与分隔符选项 | 增加数字识别、小数与分组符、冒号；保留作者格式及长数字，固定公开 enum 不变 | **已实现未验收**：[数字与边界](feature-evidence/SHEET-02-selection-editing.md#sheet-text-to-columns-onlyoffice-2026-12-04) |
| OO-DATA-IMPORT-01 文本/CSV外部数据 | `DataTab.js:226–278` 文件/URL→OpenDialog Data模式→asc_TextToColumns，x2t CSVReader.cpp的记录/引号/sep语义 | 文件/URL/文本、编码、目标范围、预览/覆盖、数字设置、统一命令/Facade/历史及Rust记录解析已接，批量纠正窗口互斥与参数边界 | **已实现未验收且有差项**：[导入证据](feature-evidence/SHEET-text-import-2026-12-04.md)；猜测歧义/编码全集/结构表组合与Office往返待核实；XML见下一行 |
| OO-DATA-XML-01 XML外部数据 | DataTab/ImportFromXmlDialog、Cell SDK Pmj/X9i/Omj、x2t XMLReader2/XMLMap/XMLConverter2 | Rust节点展开、类型化值、现有区域/原子新表、预览/覆盖/权限/历史/Facade及Ant已接；WASM服从任务输入/展开预算 | **已实现未验收且有差项**：[XML证据](feature-evidence/SHEET-text-import-2026-12-04.md#xml-data-import-2026-12-04)；地区日期、同名字段/空节点精确行为、SpreadsheetML及来源XML原生part未补，浏览器/Office/性能后置 |
| OO-DATA-DEDUP-01 删除重复项 | `DataTab.js:405–443`、`RemoveDuplicatesDialog.js` 和 SDK `Dbk/vSk/AXe`；扩展、表头、键列、保留首次并稳定压缩 | 已接 Rust/Worker、格式化文本键、统一命令/Facade、Ant 对话框、单次历史、结构表缩小及常见规则资源移动 | **已实现未验收**：[去重证据](feature-evidence/SHEET-11-12-filter-sort.md#onlyoffice-remove-duplicates-2026-12-04)；复杂合并、评论/外部对象、公式缓存与原生 Office 组合仍待核对 |
| OO-DATA-GOAL-01 单变量求解 | `DataTab.js:489,576`、`GoalSeekDlg/GoalSeekStatusDlg`、Cell SDK `f.tj/msk` | 已接 Rust 试值内核、既有公式求值/自定义函数、Worker 控制、Ant 选区与结果窗口、统一命令/Facade、接受后完整重算及一次历史；同时修正分列/去重 Worker 入口和结果消息计数 | **已实现未验收**：[完整证据与差异](feature-evidence/SHEET-goal-seek-2026-12-04.md)；新 WASM 尚未生成，复杂非单调/易变公式、浏览器/Office 往返及性能待验收；多变量能力见独立 Solver 条目 |
| OO-DATA-SOLVER-01 规划求解 | `DataTab.js:502–573`、Solver/Constraint/Method/Results 窗口，Cell SDK `u.$e/Mmd/sDk/tDk/ld` 与 `e.YUj/g7j` | 已接 Rust 两阶段 simplex、原公式 Worker 试算、Ant 变量/约束选取、统一命令/Facade、限额控制、接受后完整重算及一次历史；参数使用局部原生 `solver_*` 名称；关闭保存/恢复原值/返回参数及部分枢轴保留完整基已接 | **已实现未验收且仍有行为差项**：[规划求解证据](feature-evidence/SHEET-solver-2026-12-04.md)。原生往返/数值/大样本均未执行；任意公式严格线性判定、极端条件数、完整 UI/权限组合仍待完成或验证 |
| OO-MERGE-01 合并丢失数据确认 | `Toolbar.js:947` 合并前查询 dataLost，取消后恢复状态 | `src/features/sheet-workbench/sheet-merge-command.ts` 已有 `requiresConfirmation/discardedContentCount` 及确认请求/候选 | **关键设计已存在，组合行为待验收**：不新增第二确认机制；比较富文本、被覆盖公式、取消/重入、权限与单次历史 |
| OO-DATA-VALIDATION-01 选区与相同设置编辑 | `DataTab.js:447–487`、`DataValidationDialog.js`，Cell SDK `adf/yva/Tbk/isEqual/TOk/HLf` | 已接混合/部分覆盖草稿、相同设置批量命令与Facade、完整权限、复选框同步迁移、一次历史及32/255文本限制 | **已实现未验收**：[数据验证批量证据](feature-evidence/SHEET-13-validation-rules.md#sheet-13-onlyoffice-selection-batch-2026-12-04)。相对公式匹配及保留扩展与上游有明确适配差异；Office/浏览器/大集合待验收 |
| OO-SELECT-01 导入合并格选区 | ONLYOFFICE 选区由 SDK 控制；web-apps toolbar 只消费 selection info，没有该绘制内核 | 本地完整 merge 扩展、pane 裁剪和选区修正已有代码，见既有 SHEET-02 专题 | **已有修正，视觉与行为待验证**：合并格跨冻结/隐藏/屏幕边界、键盘/拖动/缩放逐项检查；不把控制器读选区当作上游完整绘制证据 |
| OO-AXIS-01 冻结和行列 resize 反馈 | 上游 `ViewTab.js` → SDK；SDK `rdj/nYj/elj/qHb` 提供标题区命中、预览、保留另一轴和历史提交证据 | Canvas 已接主题化 hover/drag、尺寸预览、冻结边界、释放/取消；尺寸和冻结共用版本/用户/历史 guards，冻结从滚动位置取绝对边界 | **已实现未验收**：[轴交互证据](feature-evidence/SHEET-02-selection-editing.md#sheet-axis-onlyoffice-2026-12-04)；活动格相关吸附、超大冻结视区、真实像素和 Office 往返仍待核对 |
| OO-STATE-01 多原因禁用/输入状态 | `Common.Utils.lockControls`、Sheets `onEditCell` 和 Docs `onApiFocusObject` | 本地有统一命令、ACL 和多 feature 输入守卫，RibbonItem 有 disabledReason；本轮没有穷举全部入口 | **已有基础，覆盖待核实**：复用共同状态服务，核对输入/保护/权限/异步/插件覆写叠加；不能推定现有布尔值全部错误 |
| OO-CONFIG-01 菜单和扩展能力 | ONLYOFFICE 功能控制器和 SDK 接口可作行为来源；灵活性依据仍是 Univer 固定 Facade/plugin 契约 | 本地 `FOffice` 已暴露 createMenu/createSubmenu/updateMenuConfig/setRibbonType/setUIVisible/registerComponent；UIPart 全位置、FShortcut、Sidebar/Dialog 等仍需补全 | **部分已接，完整扩展未验收**：按插件所有者/Disposable 补齐；新增 ONLYOFFICE 能力全部通过同一注册边界开放 |
| OO-FONT-01 字体准备 | web-comp `loadX2tPdfFonts` 按 PDF 需要加载并缓存 | 本地 DocumentFontRegistry 已含 SHA-256/TTC、字面样式、预算、取消/过期和 owner 清理 | **不是缺少字体系统**：比较实际字族/字体回退、导入字体、双向/复杂脚本、编辑与 PDF 一致性；按需/跨 owner 缓存收益未测 |
| OO-CSV-01 CSV 分隔符声明 | x2t `CSVReader.cpp::Impl::Read` 的首行 `sep=` 分支 | 已移植为 Rust 并接 parser；保留 UTF-8/UTF-16、Unicode 分隔符；writer 保护首格同形文本 | **已实现未验收**：[来源、许可和适配](ONLYOFFICE_REFERENCE_AND_PERFORMANCE.md#onlyoffice-csv-separator-rust-2026-12-04) |
| OO-DOC-SIZE-01 Docs 增大和缩小字号 | web-apps 字号控制器、Word SDK 9.4.0 `Hp` / `KB`，Ctrl/Meta+[ ] | 统一字号阶梯、混合选区、词内光标、typing marks、story、表格及 Facade 已接；权限与单次历史共用 | **已实现未验收**：[字号与大小写](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-onlyoffice-font-step-and-case-2026-12-04) |
| OO-DOC-SPACING-01 Docs 段落间距与继承 | `ParagraphSettings.js`、Word SDK `SRc/aoc/Xh/Su` 与增删菜单 `L2i/K2i/HMd/gK`；自动14pt、相邻最大值、同样式抑制 | 增删/物理设置语义分开，Ant三开关、领域/公开快照/布局、Duke归一化和DOCX writer已接；自定义样式复用既有stylesheet继承索引 | **已实现未验收**：[段落间距](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-contextual-auto-spacing-2026-12-04)；复杂跨页/栏、条件表格样式及DOC自定义baseline继续待补 |
| OO-DOC-PAGINATION-01 四项段落分页规则 | Word SDK `RG/XG/vs`，正文前驱回溯及Document/Cell宿主区别 | keepNext按实际容量扫描、环绕/栏宽重测及后接表格已接；模式≥15单元格keepLines、实际多带孤行、后继障碍、异宽目的帧重包已补；注释/分栏纯预览、动态装饰故事分页、超页私有试排及首行不足继续推进已接 | **已实现未验收**：[障碍分页](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-obstacle-pagination-2026-12-04)、[异宽尾孤行](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-destination-widow-2026-12-04)、[宿主预览](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-host-frame-preview-2026-12-04)、[动态尾注](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-dynamic-note-decoration-2026-12-04)、[自定义脚注](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-custom-footnote-story-2026-12-04)、[超页故事试排](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-note-story-preview-2026-12-04)、[首行占高](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-note-opening-preview-2026-12-04)；未知帧已提交前段回退、子栏父cursor及正文容量联合回溯仍待完成 |
| OO-DOC-COMPAT-01 文档兼容模式 | Word SDK `SSc/iS/ZD`，缺省12、≤14段前分页例外；x2t `Settings.cpp`的compatibilityMode属性 | 原生兼容子树从已打开包进入typed DTO和统一metadata；布局、公开保存及writer叠加同一mode，保留其他compat属性 | **已实现未验收**：[契约与布局](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-compatibility-cell-pagination-2026-12-04)；原生/公开草稿已补，DOC转换来源及全部兼容flag行为仍需核对 |
| OO-IO-01 转换和保存 | web-comp x2t Worker、保存串行、格式/字体/媒体适配 | 本地已有真实 parser/writer/export Workers、协议 2、预算、取消和来源保留 | **已有完整模块，格式细项待对照**：逐格式和对象检查实际读写；不整体替换为 iframe/Editor.bin，不接受透明图片代替原媒体 |
| OO-IO-02 解析完整性与计算结果所有权 | 本项目全部 WASM 核查：rxls 文本限额、Worker/绑定的结果 buffer 生命周期 | 部分文本不再成功发布；补typed view边界与分配异常；parser让出后重验预算，writer与PDF标题改受控UTF-8输入；范围游标copy失败保留位置，透视输入分配前验形状；Bidi/塑形UTF-16输入接统一视图验证及受控owner | **已纠错未验收**：[WASM 证据](feature-evidence/COMMON-11-wasm-performance.md#wasm-onlyoffice-review-2026-12-04)、[PDF](feature-evidence/COMMON-11-wasm-performance.md#pdf-wasm-input-budget-2026-12-04)、[范围与透视](feature-evidence/COMMON-11-wasm-performance.md#range-pivot-wasm-preflight-2026-12-04)、[UTF-16](feature-evidence/COMMON-11-wasm-performance.md#utf16-wasm-owner-2026-12-04)；大文本完整恢复、总峰值和全库审查仍待完成 |
| OO-DOC-BREAK-01 不换行文字与软连字符 | Word SDK 非断行空格和连字符快捷键、字符可断行标记；x2t `CSoftHyphen` 和 OOXML 条件显形规则 | 正文与 story 快捷键、跨 run 词组、溢出与再塑形规则已接；SHY 只在选定断点显示，保留源坐标，Sheets shape 同步适配 | **已实现未验收**：[文字断行](feature-evidence/DOC-nonbreaking-text-2026-12-04.md)，真实字体、Office 往返与性能仍后置 |
| OO-DOC-RANGE-01 表格公开坐标转换 | ONLYOFFICE SDK 行为与既有 Univer Facade 公开位置契约；两种内部索引不能直接混用 | `document-tables.ts` 已补公开 CR 坐标与本地段落、表格位置的转换及移动处理 | **已实现未验收**：[表格证据](feature-evidence/DOC-06-tables.md)，完整 story、嵌套及重开待统一验收 |
| OO-DOC-PROTECT-01 文档/范围/对象保护 | `DocProtection.js` 分只读/修订/评论/表单及密码；Toolbar 合并对象/段落/header/control 锁 | 本地已有 permission-rule、story/control/object 权限和输出权限；原生 Office 密码解锁等边界仍在专题中 | **基础已接，密码及组合差异待完成/验收**：编辑限制、文件加密、服务授权分开核实，不能仅改变 UI disabled |

本次尚未在浏览器、真实 Office 或性能基准复现这些条目；未穷举已有全部功能。后续必须把当前已有的其他功能也继续纳入同一对照，不得只实现上表后停止。用户补充的全部 WASM 相关代码审查范围及已确认问题见 [WASM 台账](feature-evidence/COMMON-11-wasm-performance.md#wasm-onlyoffice-review-2026-12-04)，文件数量不表示完成数量。

## 3. 全量清点入口与下一轮功能目录

下面是逐入口研究目录，**不是已完成的 ONLYOFFICE 功能总数**。所有子菜单、上下文、运行态状态、快捷键、API、文件格式与无界面能力均须展开。上游文件只确认研究入口，未逐符号核实的子项保持待核实。

| 功能域 | 需要展开的行为 | 上游入口 / 本项目责任 |
| --- | --- | --- |
| 共享工作台与扩展 | 菜单/标签/分组、主题/语言/地区、快捷键、焦点、搜索、面板、插件/API、多实例、生命周期 | web-apps 各 Toolbar/ViewTab/Main；本地 platform/ribbon、api、app |
| 共享内容事务 | 输入/IME、复制剪切/富粘贴、撤销重做、只读、取消、保存和错误 | SDK/各 DocumentHolder/CellEditor；本地统一会话/命令/内容历史 |
| 转换与资源 | 逐格式导入导出、CSV 选项、字体/媒体/主题/嵌入、原生 OOXML 未知字段、PDF/打印 | x2t core 与 web-comp worker；本地 parser/writer/office-io-common、资源服务 |
| 协作与持久能力 | 多人编辑、评论、presence、权限、离线/重连、历史/比较/恢复、保存确认 | Main、Comments、ReviewChanges 和公开规格；本地 services/office-server 与 collaboration/history |
| Sheets 单元格与选择 | 普通/合并/多选、键盘导航、输入/公式栏、填充、移动、隐藏行列、拖拽和状态栏 | Toolbar/CellEditor/DocumentHolder/Statusbar；本地 sheet-workbench/rendering |
| Sheets 格式和布局 | 富文本、数字/日期/会计、字体、边框/底色/对齐、行列尺寸、样式目录、主题和默认继承 | Toolbar 与 SDK；本地 formatting/number-format/axis/scene |
| Sheets 工作簿与视图 | 增删/复制/移动/重命名工作表、颜色/隐藏/保护、冻结/拆分、缩放/网格/视图 | Statusbar/ViewTab/WBProtection；本地 sheet lifecycle/view/protection |
| Sheets 公式 | 函数逐名称/参数/数组/错误、名称/结构化引用、依赖/重算、追踪、跨表/外部引用 | FormulaDialog、SDK 目录；本地唯一 formula registry/compute |
| Sheets 数据整理 | 排序/筛选、分列、导入文本/XML、去重、验证、条件格式、分组/大纲、求解/目标搜索等数据入口 | DataTab、Toolbar 及 SDK；本地 sort-filter/validation/conditional/compute，未映射能力需新增真实模块 |
| Sheets 表格和分析 | 结构化表、计算列/汇总、透视字段/分组/值显示/下钻、透视图、切片器/时间线、迷你图 | TableDesignTab/PivotTable/SparklineTab；本地 tables/pivot/slicer/sparklines |
| Sheets 绘图 | 图片、形状/组合/SmartArt、图表全目录/混合属性、锚点/旋转/布局、OLE/附件 | ChartTab/RightMenu/SDK；本地 drawings/charts/embedded |
| Sheets 页面输出 | 打印区域/重复标题、分页、页眉页脚、缩放、预览/PDF、保护和作者设置 | Print/ViewTab；本地 sheet-print/office writer |
| Docs 文字与段落 | 字符/段落样式、混合状态、列表/多级编号、制表位、边框、语言/方向、检查与查找替换 | Toolbar/Search、SDK；本地 text/model/layout/commands |
| Docs 页面与结构 | 节/分栏/页设置、分页、页眉页脚、脚注/尾注、页码/字段、目录/书签/交叉引用 | HeaderFooterTab/Navigation/PageLayout/Toolbar；本地 section/story/notes/toc/fields |
| Docs 表格 | 插入/删除/选择、合并/拆分、行列尺寸、跨页/重复标题、嵌套、边框/底色/对齐/排序 | DocumentHolder/RightMenu、SDK；本地 document tables/model/layout/IO |
| Docs 对象和数学 | 图片/形状/组合/环绕/定位、SmartArt、图表/文本框、公式、附件/嵌入 | PageLayout/RightMenu/Toolbar、SDK；本地 shapes/charts/latex/embedded |
| Docs 表单与内容控件 | 所有控件类型、属性/值、导航、锁、绑定/重复、必填/验证、表单模式及保存 | FormsTab/ControlSettingsDialog；本地 content-controls/permissions/IO |
| Docs 审阅与输出 | 批注/修订/接受拒绝、比较/合并、保护、统计/可访问性、打印/PDF和真实 DOCX | Comments/ReviewChanges/DocProtection/Print；本地 comments/history/comparison/printing/IO |

ONLYOFFICE 中的宏、插件、外部数据或其他专属入口在清点时登记其真实契约、运行环境与支持状态，不能忽略，也不能只挂一个空入口。独立的 Slides/PDF Editor/Diagram 产品应登记独立产品范围与证据，不把 Sheets/Docs 中的 PDF 导出、嵌入或表单能力遗漏。

## 4. 纠错与复用实施方法

1. 恢复实施前先读取当前代码及在途变更，以功能 ID 绑定本地实现；从主界面上到下、左到右展开全部入口，包括本地已有功能。
2. 从 ONLYOFFICE 的 view/controller 跟到 SDK/model/格式路径；Univer 的可配置项、Facade、事件、插件生命周期和兼容契约优先按现有记录核对，不重新开展全量源码扫描。
3. 为差异建立最小可复现样本或测试草稿，说明“哪里不一样、哪个结果正确、什么情况下触发”。外观差异、架构差异与功能错误分别判断。
4. 已确认功能错误修正现有权威服务；未完成功能优先采用可用源码/算法并适配接口。UI 全部使用 `antdv-next`，不引入另一套控件或历史/模型。
   适合直接移植的 C++ 功能可转为 Rust，依职责进入现有 parser/writer/compute/IO crate，遵循 `.agent/AGENTS.md`，保留原语义、边界和文件样本；具体落点及等价要求见 [移植路径](ONLYOFFICE_REFERENCE_AND_PERFORMANCE.md#c-转-rust-的直接移植路径)。
5. 同步补入口 schema、命令/逆 mutation、权限、Facade/事件/配置、资源引用、内部/公开/Office 持久化及测试草稿。
6. 先完成全部实现再统一测试；未运行场景保持未验收，后续修正记录链接回既有功能专题，避免继续生成按批次分散的 MD。

## 5. 双重验收与未完成范围

每项同时检查功能正确和可扩展契约：用户实际操作、API/快捷键/菜单一致性、权限、撤销重做、保存重开、Office 往返、插件注册卸载、配置变更、多实例隔离、主题/焦点/IME及可取消大任务。性能相关变更执行参考文档中的同数据集前后对照。

目前尚未完成 ONLYOFFICE 的全量入口计数、SDK 算法展开、全部已有功能对照或产品修正；本文已确认的差异和研究入口继续推进，不将文档当成实现交付。原 Univer 65 组和新增 ONLYOFFICE 行为保持未验收，历史测试结果不自动覆盖新目标或后续修改。
