# ONLYOFFICE 功能对照与已有实现纠错

更新：2026-12-04。当前状态：源码研究和需求落盘，产品功能未验收，测试后置。适用 Sheets / Docs 及共享能力；其余 ONLYOFFICE 产品入口须单独清点，不能用本表宣称整个办公套件已覆盖。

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

下表结论仅来自 2026-12-04 本地源码静态对照；“待修正/待接线”没有执行或修改产品代码。上游源路径相对 `E:\rust_test\web-apps`，本地 `src/…` 相对 `packages/office-studio/src`。

| ID / 能力 | ONLYOFFICE 实际依据 | 本项目核对结果 | 后续处理及状态 |
| --- | --- | --- | --- |
| OO-SORT-01 普通排序的范围决策 | `apps/spreadsheeteditor/main/app/controller/Toolbar.js:1334`，`asc_sortCellsRangeExpand` 分支允许扩展/仅当前区域/取消 | `src/components/spreadsheet/sheet-ribbon.ts:457` 普通排序要求至少两行；扩展排序是另一个入口。`use-sheet-sort-filter.ts:228` 默认不扩展，单格抛错 | **确认交互差异，待修正**：普通入口计算连续区域和扩展候选，按真实数据决定是否选择/确认；保留高级显式范围 API，含 ACL、表头、取消和一次历史 |
| OO-SPLIT-01 分列链路 | `DataTab.js:203` 有读取预览、分隔设置和确认写入；`:123` 排除多列/多选 | `src/features/sheet-workbench/sheet-text-to-columns.ts` 和 `src/api/sheet-text-to-columns-commands.ts` 已有叶子；Facade、OfficeStudio 注册、index 和工作台未发现接线 | **确认功能未接全，待接线**：复用现有叶子，补 Ant 向导/预览、Facade/enum/注册、目标覆盖策略和跨入口一致性；大任务不可停留在同步预算错误 |
| OO-SPLIT-02 大型分列 | 上述向导对应 SDK `asc_TextToColumns`，本轮未展开其大样本算法 | 本地同步输出 250,000 格 / 文本 64 MiB 预算，尚无分列专用 Worker 执行计划 | **本地边界已确认，上游极限待核实**：补可取消、版本化的大任务路径，禁止静默截断；不能宣称上游无限容量 |
| OO-MERGE-01 合并丢失数据确认 | `Toolbar.js:947` 合并前查询 dataLost，取消后恢复状态 | `src/features/sheet-workbench/sheet-merge-command.ts` 已有 `requiresConfirmation/discardedContentCount` 及确认请求/候选 | **关键设计已存在，组合行为待验收**：不新增第二确认机制；比较富文本、被覆盖公式、取消/重入、权限与单次历史 |
| OO-SELECT-01 导入合并格选区 | ONLYOFFICE 选区由 SDK 控制；web-apps toolbar 只消费 selection info，没有该绘制内核 | 本地完整 merge 扩展、pane 裁剪和选区修正已有代码，见既有 SHEET-02 专题 | **已有修正，视觉与行为待验证**：合并格跨冻结/隐藏/屏幕边界、键盘/拖动/缩放逐项检查；不把控制器读选区当作上游完整绘制证据 |
| OO-AXIS-01 冻结和行列 resize 反馈 | 上游 `ViewTab.js` 和 `DocumentHolder.js` 是行为入口，指针绘制仍由 SDK；固定 Univer 有 freeze/header-resize render controller | 本地 `axis-interaction.ts` 已有 preview/guide/target，Canvas 未引用，`scene.ts` 的 suppressFreezeGuides 未由宿主启用；旧 resize 仅 pointerup 发布 | **确认本地在途未接完**：接 hover/drag 覆盖层、释放/取消及一次命令提交；上游具体视觉常量继续核实，不能冒称已对齐 ONLYOFFICE |
| OO-STATE-01 多原因禁用/输入状态 | `Common.Utils.lockControls`、Sheets `onEditCell` 和 Docs `onApiFocusObject` | 本地有统一命令、ACL 和多 feature 输入守卫，RibbonItem 有 disabledReason；本轮没有穷举全部入口 | **已有基础，覆盖待核实**：复用共同状态服务，核对输入/保护/权限/异步/插件覆写叠加；不能推定现有布尔值全部错误 |
| OO-CONFIG-01 菜单和扩展能力 | ONLYOFFICE 功能控制器和 SDK 接口可作行为来源；灵活性依据仍是 Univer 固定 Facade/plugin 契约 | 本地 `FOffice` 已暴露 createMenu/createSubmenu/updateMenuConfig/setRibbonType/setUIVisible/registerComponent；UIPart 全位置、FShortcut、Sidebar/Dialog 等仍需补全 | **部分已接，完整扩展未验收**：按插件所有者/Disposable 补齐；新增 ONLYOFFICE 能力全部通过同一注册边界开放 |
| OO-FONT-01 字体准备 | web-comp `loadX2tPdfFonts` 按 PDF 需要加载并缓存 | 本地 DocumentFontRegistry 已含 SHA-256/TTC、字面样式、预算、取消/过期和 owner 清理 | **不是缺少字体系统**：比较实际字族/字体回退、导入字体、双向/复杂脚本、编辑与 PDF 一致性；按需/跨 owner 缓存收益未测 |
| OO-IO-01 转换和保存 | web-comp x2t Worker、保存串行、格式/字体/媒体适配 | 本地已有真实 parser/writer/export Workers、协议 2、预算、取消和来源保留 | **已有完整模块，格式细项待对照**：逐格式和对象检查实际读写；不整体替换为 iframe/Editor.bin，不接受透明图片代替原媒体 |
| OO-DOC-RANGE-01 表格/单元格公开坐标 | ONLYOFFICE SDK 表格内部坐标不是 Univer Facade 契约；Univer `FDocumentTable/FDocumentTableCell` 为本地公开兼容依据 | `src/api/document-tables.ts` 仍用 `body-synthetic-newline`；`getCellInsertOffset/getInsertOffset` 返回内容起点，与固定 Univer 的格末 CR 前插入有差异 | **确认兼容缺口，待修正**：用公开 body 结构标记映射 table/row/cell/末 CRLF，区分边界包含关系；不能直接拿 ONLYOFFICE 私有 offset 顶替 |
| OO-DOC-PROTECT-01 文档/范围/对象保护 | `DocProtection.js` 分只读/修订/评论/表单及密码；Toolbar 合并对象/段落/header/control 锁 | 本地已有 permission-rule、story/control/object 权限和输出权限；原生 Office 密码解锁等边界仍在专题中 | **基础已接，密码及组合差异待完成/验收**：编辑限制、文件加密、服务授权分开核实，不能仅改变 UI disabled |

本次尚未在浏览器、真实 Office 或性能基准复现这些条目；未穷举已有全部功能。后续必须把当前已有的其他功能也继续纳入同一对照，不得只实现上表后停止。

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
