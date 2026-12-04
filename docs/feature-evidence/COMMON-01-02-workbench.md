# 共享工作台、上下文菜单与功能搜索

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [COMMON-01 Sheets 宿主初始化顺序](#common-01-sheet-host-initialization-2026-11-28)
- [Sheets 右键菜单接入功能搜索](#common-02-sheet-context-feature-search)
- [2026-12-02：统一 Ant 主题与公式栏边框](#workbench-ant-theme-2026-12-02)
- [2026-12-03：完整主题和独立宿主](#workbench-full-theme-2026-12-03)

<a id="workbench-full-theme-2026-12-03"></a>

## 2026-12-03：完整主题和独立宿主

复用固定版 `packages/themes/src/default.ts`、`packages/core/src/services/theme/theme.service.ts` 与 `packages/core/src/facade/f-univer.ts:389–431` 的公开契约，补齐 `getCurrentTheme/setTheme/isDarkMode/toggleDarkMode`、全部 palette、gray 角色、loop-color 和 highlight。主题由 Studio 的 Pinia/service 持有，返回值复制、内部 palette 冻结；应用设置持久化完整主题。Sheets 与 Docs 内部 ConfigProvider 接实际服务配置，工作台自身在 provider 外读取服务的 `theme.getDesignToken`；documentApi-only Docs 宿主也读取同一服务。

图表、Docs chart owner 和纯 Canvas 交互色消费真实主题 token；作者的图表 token、单元格颜色与文档样式不被改写。主题切换取消旧 chart render owner，默认主题引用稳定。完整自定义 palette 的弹层、焦点、两产品和重载场景已写入浏览器草稿；主题/Canvas/Facade 契约草稿未运行。复杂 CSS 颜色表达式、独立挂载、真实 Windows IME 和双渲染后端均待统一验收。

<a id="workbench-ant-theme-2026-12-02"></a>

## 2026-12-02：统一 Ant 主题与公式栏边框

用户报告 Excel 列头上方输入框边框异常，并要求重新审核 `style.css` 与 Vue 中固定界面样式。依据项目 [组件资料](../llm.md) 的 ConfigProvider / Design Token / useToken、实际 `antdv-next 1.8.3` 的 Layout、Input/TextArea 与 theme 作用域源码执行；Context7 提供的最近索引版本为 1.8.0，未用其替代本地 1.8.3 签名核对。固定 Univer 公式栏结构和尺寸来源沿用 [Sheets 输入证据](SHEET-02-selection-editing.md#formula-bar-theme-border-2026-12-02)。

根 `style.css` 的界面固定颜色、全局按钮 focus 覆盖和品牌色迁移到 Ant 语义 token；应用根改为 Ant `Layout`，由库把当前 ConfigProvider 的 CSS 变量作用域放到实际容器上，不从 provider 之外读取默认主题。Header 选中背景使用 `colorPrimaryBg`；Ribbon 消费统一 `useToken` 桥，去掉浅色 hex fallback、固定上下文紫色和固定阴影，选中、禁用、hover、focus、弹出菜单和 overflow 使用同一主题。ChartOverlay 的键盘焦点补与选中相同的主题边界。

Sheets 公式栏对 Input root/input 与 TextArea root/textarea 显式清除内部 border/outline/shadow，由单一外框提供 Ant 线宽、hover、focus 和错误反馈；展开与名称框尺寸保留。Excel 壳、打印/水印预览、切片器及格式刷光标的 UI 色已迁移。Docs 权限弹窗、页眉页脚/列表/表格属性的 Teleport 内容改为在实际内容根提供当前 token；Canvas 交互色通过纯 DTO 从宿主传入，领域与渲染内核不依赖 Ant。字体、对象作者色、单元格色、图表调色板和打印纸张属于内容，未改写成应用主题。

只读扫描范围为 `packages/office-studio/src` 与 `examples/workbench/src` 的 191 个 Vue/CSS 文件。该冻结点 style 块的颜色字面量只剩两个有注释的打印纸张白底；完整 Canvas/TS 作者与交互色按各领域再分辨，不能仅凭无 hex 宣称主题完整。新增 Ribbon 自定义 token / 开放弹层、应用壳两编辑器切换、公式栏边框与 Docs scene 草稿均未运行。统一静态检查结果在收尾补记；真实明暗/强调色/焦点/输入法/两渲染后端仍保持未验收。

同批修复 `workbook-snapshot.ts` 从真实 `sheet-outline-types.ts` 导入 `SHEET_OUTLINE_PLUGIN`；静态命名导出核对另找到并修复文档水印 `DocumentBlock` 的 type 来源。没有通过给错误模块添加无关 re-export 隐藏依赖问题。

<a id="common-01-sheet-host-initialization-2026-11-28"></a>

<a id="common-01-sheet-host-initialization-2026-11-28--common-01-sheets-宿主初始化顺序"></a>

## COMMON-01 Sheets 宿主初始化顺序

日期：2026-11-28。状态：已修复代码，未验收。

用户报告 `Cannot access 'painterRequest' before initialization`。实际调用链为 [ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue) 调用 [use-sheet-table-workbench.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-table-workbench.ts)，后者注册 immediate / sync watcher 时同步调用完整 `state()`，读取 `tableHostBlocked`，间接访问当时尚未初始化的 `painterRequest`。

本批把完整 `useSheetFormatPainter` 初始化前移到 `tableHostBlocked` 和 `useSheetTableWorkbench` 之前，按真实依赖顺序创建状态；不延迟同步 watcher，也不以空值或延迟定时器规避权限状态。相邻条件格式、验证和排序宿主继续在其依赖之后初始化。格式刷中的表格状态引用只用于后续焦点回调，初始同步 watcher 不读取它。

[sheet-table-selector.browser.test.js](../../packages/office-studio/tests/sheet-table-selector.browser.test.js) 新增初次挂载、独立工作台挂载、接入 Studio 后创建表格和取消的草稿，检查未抛异常、入口状态、内容和历史不变；夹具增加受控 Studio 开关。只读 SFC/模板/TypeScript 语法、mjs 语法和限定 diff 空白检查已执行，未运行测试、类型检查、构建、dev、浏览器或其他验收。新增入口数量为 0，公开模型、命令和 Worker/WASM 协议保持。

---

<a id="common-02-sheet-context-feature-search"></a>

<a id="common-02-sheet-context-feature-search--sheets-右键菜单接入功能搜索"></a>

## Sheets 右键菜单接入功能搜索

更新日期：2026-11-26。涉及 COMMON-02/03、SHEET-02/03/08/16/19/26/27/30；状态：未验收，开发进度：待验证。

本批让功能搜索直接读取当前 Sheets 选区的右键命令树。普通单元格、整行、整列、全表使用已有菜单工厂、翻译、权限和目标参数；读取搜索上下文不打开右键菜单、不改变选区或内容、不派发命令。

<a id="common-02-sheet-context-feature-search--来源与入口口径"></a>

### 来源与入口口径

固定上游：Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`，本地 `E:\rust_test\univer`。

| 来源 | 本批复用的可观察契约 |
| --- | --- |
| `packages/sheets-ui/src/controllers/render-controllers/contextmenu.render-controller.ts`，`_init` | 根据 `RANGE_TYPE.ROW/COLUMN` 路由主区域、行头、列头菜单；选区内保留目标 |
| `packages/sheets-ui/src/menu/schema.ts`，`ContextMenuPosition.MAIN_AREA/ROW_HEADER/COL_HEADER` | 快捷复制/剪切/粘贴、分类清除、行列结构、尺寸和冻结分组 |
| `packages/sheets-ui/src/menu/menu.ts` | 范围和权限分别控制显隐、禁用；命令保持统一 |
| 本项目 `components/spreadsheet/sheet-context-menu.ts` | 边框、图片、超链接、迷你图、大纲及现有结构/剪贴板命令的真实 schema 和参数 |
| 本项目 `platform/ribbon/feature-search.ts` | 搜索过滤不可执行父子项，按命令与参数去重，通过 `contextId` 使用上下文命令执行路径 |

完整顶部入口清点沿用 [Sheets 固定源码入口清点](SHEET-RIBBON-SOURCE-INVENTORY-2026-11-21.md)和 [顶部功能区清单](TOP-RIBBON-PARITY-CHECKLIST-2026-11-21.md)。本批新增常驻、插件扩展、溢出 Ribbon 根均为 0，索引 4 种既有 Sheets 上下文：单元格、整行、整列、全表。没有新增右键业务命令；动态图树和叶子数量取决于实际选区、权限、剪贴板及对象，不把搜索数量作为功能完成证明。

<a id="common-02-sheet-context-feature-search--实现与接口"></a>

### 实现与接口

| 文件 | 实际变化 |
| --- | --- |
| `packages/office-studio/src/components/spreadsheet/sheet-context-menu.ts` | 新增 `sheetContextMenuSelectionHit`、`translateSheetContextMenuItems`、`sheetContextMenuFeatureSearchContext`；保留显式 `rangeType`，缺省类型按当前表尺寸推导；递归保留命令、参数、禁用原因并去除搜索中的分隔线 |
| `packages/office-studio/src/components/spreadsheet/SheetContextMenu.vue` | 使用共享翻译函数；数量占位符、无占位符数量后缀、分隔线和原菜单顺序保持原有行为；组件公开 props 不变 |
| `packages/office-studio/src/components/spreadsheet/SpreadsheetCanvas.vue` | 右键和搜索共用 `createSheetContextMenuContext`；复用完整结构/移位/可见性范围权限、合并首格图片、迷你图来源权限和大纲 owner；公开 `featureSearchContext(): RibbonGroup[]` |

Canvas 增加可选 `activeRangeIndex`，由工作台传入活动选区索引；未提供时沿用末范围。多选时可让较早的整行或整列范围成为活动上下文，getter 不重排范围。读取返回值不修改菜单 open/hit/位置、工作簿版本、内容历史、活动表或焦点。大纲参数继续携带 `unitId/subUnitId/expectedRevision/expectedHistoryGeneration/expectedUserId/host`，迷你图参数保留来源范围和版本。

主工作台负责把 getter 交给 `WorkbenchRibbon.featureSearchContext`，并通过既有 `executeSheetContextCommand(commandId, params)` 执行命令。本批没有改 `ExcelWorkbench.vue`、共享 Ribbon 或其他代理负责的文件；主线接线状态以主线差异为准。

<a id="common-02-sheet-context-feature-search--验证与剩余项"></a>

### 验证与剩余项

新增 5 个契约测试声明及 3 个浏览器测试声明，均未运行：

- `sheet-context-menu.contract.test.js`：显式/推导选区类型、数量翻译、完整轴参数、真实剪贴板 capability 隐藏/禁用、搜索过滤、图片/链接/迷你图参数和大纲 owner。
- `sheet-context-menu.browser.test.js`：实际 Canvas getter 的选区/内容/焦点不变、未打开右键菜单时的文本转数字和迷你图、行列/隐藏/保护状态变化、大纲 owner 更新、较早活动多选范围。既有行菜单断言改为检查当前完整轴 `ranges` 参数。

本批只做静态阅读和 `git diff --check`。按用户要求，测试、类型、前端构建、Rust/WASM、浏览器和基准全部后置，未启动 dev。

本批没有新增控件。涉及的生产菜单、快捷按钮和提示继续使用 `antdv-next` 的 Menu/Button/Tooltip；Canvas 输入、主题和最小原生事件桥沿用既有实现。明暗主题、真实 Windows 输入法、菜单关闭后的焦点恢复、两种渲染后端和文件保存/重开尚未运行验收。

搜索上下文在主线程读取已有模型及菜单 capability，没有改变 Rust/WASM 协议或计算权威来源。大样本读取耗时、主线程长任务、内存及搜索执行后的完整编辑/撤销/保存/重开仍未验收；本批不声称性能改善或全部功能已完成。

<a id="common-style-menu-api-2026-12-04"></a>

<a id="common-style-menu-api-2026-12-04--2026-12-04-共享样式目录与菜单扩展"></a>
## 2026-12-04 共享样式目录与菜单扩展

固定参考为 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。本批先实现，测试/类型/构建/浏览器后置。

| 对照入口 | 固定来源与语义 | 本地链路 |
| --- | --- | --- |
| `FWorkbook.addStyles/removeStyles`（2） | `packages/sheets/src/facade/f-workbook.ts:1118/1161`、`core/src/sheets/styles.ts`：整体覆盖样式对象，忽略 nullish 条目；删除目录项但保留引用，重加同 ID 恢复 | [sheet-style-catalog-commands.ts](../../packages/office-studio/src/api/sheet-style-catalog-commands.ts) 两命令，经 Facade / 命令观察者身份守卫 / 所有 default、axis、cell、merge consumer 权限 / 一次历史提交；保作者引用，重算派生格式 |
| 菜单 builder（`createMenu/createSubmenu`，`appendTo/addSubmenu/addSeparator`） | `packages/ui/src/facade/f-univer.ts:522`、`f-menu-builder.ts`：路径 string 以 `|` 切分，嵌套菜单分组、order/gridLayout、字符串命令或回调 | [menu-facade.ts](../../packages/office-studio/src/api/menu-facade.ts) 与 [workbench-menu-registry.ts](../../packages/office-studio/src/platform/ribbon/workbench-menu-registry.ts)，挂到两工作台已有 Ribbon classic/grid/simple/collapsed、溢出和搜索、Sheets/Docs 画布右键菜单 |
| `updateMenuConfig/setRibbonType/setUIVisible/isUIVisible/registerComponent/getURL/setCurrent`（7） | `f-univer.ts:530/561/567/578/583/591`、`ui/src/services/menu/menu.ts:146`、`parts/parts.service.ts:26` | 每个 Studio 一个响应式 registry；替换控件仍为 Antdv Next；配置可变更当前菜单、标签和组的标题/顺序/显隐/禁用；组件有注册 owner，旧 dispose 不删除新注册 |

样式目录缺失 ID 按固定 `Styles.get` 派生无样式属性，不抹掉作者绑定；已有“设置默认样式”入口仍显式拒绝首次赋值未知 ID。跨簿图表导入将已删除来源样式投影为空对象并重映射碰撞 ID，避免误用目标簿同名样式。原生 Office 样式目录保真与真实重开未验收。

菜单 action 经 `ui.operation.invoke-facade-menu` 和现有命令总线执行，BeforeCommand 可取消；修改单位、参数、内容版本、用户或 registry 时拒绝旧调用。对任意子级重新核对父项 disabled/hidden；菜单是 UI 配置，不写文档内容历史。公开组件适配为 Vue Component，不引入 React 或商业 SDK。来源 JSX 内部实现不直接复制。

当前显隐接到了工作台 global/unit、header/header-menu、toolbar、content、footer 与 Docs left-sidebar。自定义 UIPart 挂载、`getShortcut/FShortcut`、`openSidebar/openDialog/getComponentManager/showMessage/addFonts` 尚未闭环；其余 part 的真实挂载与所有插件位置、嵌套配置覆盖仍需继续。不能把 API 签名或局部 menu 路径当作整组完成。

常驻 Ribbon 根增量 0。新增动态入口由插件注册数量决定，不能作为固定产品根计数；builder 方法、菜单叶子、挂载位置和回调分别统计。Sheets 数据查询/合并查询 10 个方法、自定义元数据 12 个方法及 4 个命令在 [SHEET-02](SHEET-02-selection-editing.md#sheet-custom-metadata-2026-12-04) 单列，不重复计数。

草稿：[样式目录](../../packages/office-studio/tests/sheet-default-style.contract.test.js) 新增 5 条，[菜单](../../packages/office-studio/tests/workbench-menu-facade.contract.test.js) 新增 6 条，均未运行。只读 TypeScript parser、Vue 模板语法和相对引用检查可执行，结果不等于类型/行为验收。真实主题、输入法/焦点、权限重入、内容撤销重做/保存重开、完整插件/UI 与性能均未验收。

同批继续接入 [Docs 文档属性与水平线](DOC-public-api.md#doc-document-properties-rule-api-2026-12-04)及[公开结构文本替换](DOC-public-api.md#doc-public-text-api-2026-12-04)，复用正文范围 / 结构坐标 / 权限和内容历史；公开 API 目标不抢交互光标。后续源码修正和合同草稿不被 2026-12-03 的历史测试结果覆盖。Canvas 视觉与动画另见[用户反馈专题](SHEET-02-selection-editing.md#sheet-canvas-visual-animation-2026-12-04)。
