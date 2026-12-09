# 项目开发约束

本文件保存架构、源码采用和对外定制约束；功能范围及进度只维护在 [PROJECT_FEATURES.md](PROJECT_FEATURES.md)。执行入口为 [AGENTS.md](../AGENTS.md)，Rust 规范为 [.agent/AGENTS.md](../.agent/AGENTS.md)，渲染及内存约束为 [RENDERING_AND_COMPUTE_STANDARD.md](RENDERING_AND_COMPUTE_STANDARD.md)。

## 目标与执行

- 实现 ONLYOFFICE 对应的 Sheets、Docs 和 PDF 功能，保留本项目原有功能及 Pro 范围。独立 PDF 工作台与 Sheets、Docs 转 PDF 都按原生文件和真实交互验收。 [PDF 范围](PROJECT_FEATURES.md#pdf)
- 布局、功能导出和可定制化参考固定 Univer 源码，功能范围结合公开规格、API 和演示核对；具体实现及已有行为纠错可以参考 ONLYOFFICE。包括 ONLYOFFICE 补充功能在内，所有能力都必须遵循统一功能导出和可定制化约定，保留本项目公共类型、现有实现和兼容契约。
- 按完整目标批量推进。只开启一个 Docs 子任务，主任务负责 Sheets、PDF、共享边界、接口协调与唯一功能清单，共享文件提前协调归属。
- 功能清单记录当前实现、具体待完成项和验收状态，不重复堆叠日期流水账，不另建功能专题或第二份进度表。
- 当前先完成 PDF 功能清点和实现。类型、单元、组件、Canvas、Rust/WASM、浏览器、原生文件往返及性能统一后置，冒烟放在队尾。保留实际证据与未覆盖场景，Rust 格式化遵守 Rust 规范。
- 包管理只用 pnpm；代码、Rust crate、Worker/WASM 协议和服务均在本项目。未经请求不发布、不安装商业 SDK。

## ONLYOFFICE 源码采用

Univer 布局、导出与扩展参考仓库为 `../univer-reference`，固定提交 `6a0969cc3f1c4ad078a0f80eda0c5e61ec7b2c68`。共享布局与扩展依据 `packages/ui/src/views/components/ribbon`、`services/ribbon`、`services/menu`、`facade/f-univer.ts` 和各功能公开入口；本地未提供的 PDF/Pro 实现按公开契约核对，不宣称已读私有源码。下表是具体功能实现的 ONLYOFFICE 参考。

| 本地参考仓库 | 固定提交 | 职责 |
| --- | --- | --- |
| `../web-apps` | `f79972a400c3a696490094961772d1f86fac1b82` | 工作台、菜单、控制器、状态和 SDK 调用，PDF 桌面与在线入口见 `apps/pdfeditor` |
| `../onlyoffice-x2t-wasm` | `17bd0351dd86be42e98382086938e18969a4e7ab` | C++ core、x2t/WASM、格式转换及 `core/PdfFile` 原生 PDF 读写和编辑 |
| `../onlyoffice-web-comp` | `99dbe255893b82fba46b82b337c571eb7d41f668` | SDK 集成、Worker、字体资源、保存与实例管理；所带 SDK 为 9.4.0 build 129 |
| `../sdkjs`（若已检出） | `9d2138866d929be32f1d107e8b5bfae36156e097` | Sheets / Docs 模型、命令、布局与绘制；10.0 源码 |

- 参考仓库路径相对 `office-viewer` 仓库根目录。续接时复用已核实的固定提交和来源路径。
- 参考仓库版本不同，私有 API、枚举、格式不能假定兼容；控制器调用不等于已经核实 SDK 算法。
- 用户已授权直接采用有用代码。保留来源路径/提交、原始版权、许可证及要求的声明；在相关源码和 `third_party` 记录依赖、修改和适配。现有许可文件及法律声明保留。
- C++ 算法可以直接转为 Rust。保持整数/浮点、编码/字节序、数值边界、错误与文件语义，移除全局状态和平台耦合，分别进入 parser/writer/compute/IO 模块。不要只包一层调用就记为 Rust 移植。
- 复用项目模型、命令、历史、Worker 和 IO，不引入第二套权威引擎或强制 SDK 工作台，不以 iframe、Editor.bin 或私有服务协议替代本项目能力。
- 逐入口追踪模型、服务、撤销和保存重开。菜单/上下文/快捷键/无界面能力同属范围；按钮数、文件数、测试数不能当功能完成数。
- 没有对应公开源码时依据公开规格与 Office 样本实现，保留待核实状态，不删除需求。不要求复制像素细节，但需记录行为差异。
- PDF 确认格式与行为后可复用适用的 Rust 库。按实际使用范围登记版本、来源、许可证、依赖和适配，验证浏览器 WASM、原生文件保真与内存。库负责 PDF 结构或计算操作，公共模型、命令、权限和历史由项目管理。

<a id="workbench-architecture"></a>

## 分层与模块归属

依赖方向：UI / Facade / 快捷键 → 控制器 → 命令与能力服务 → 候选事务 → 模型及资源；计算结果经过版本校验成为派生布局/索引/场景，再由 Canvas 绘制。

| 位置 | 责任 |
| --- | --- |
| `examples/workbench/src/App.vue` | 仅应用装配、文件/类型切换和统一 ConfigProvider |
| `packages/office-studio/src/api` | 稳定公开类型、Facade、事件、命令及兼容别名 |
| `src/domain`、各产品 feature 的 model | 版本化领域模型和资源身份，包括 Docs 运行/段落/表格/节/story，以及 PDF 页、内容对象、批注与表单 |
| `src/platform`、`src/stores` | Ribbon schema、主题、能力、历史；Pinia 的 model/session/selection/view/task 状态 |
| `src/features` | 各功能模型、服务、命令、控制器和界面，按职责拆分 |
| `src/rendering`、`src/features/document/layout` | 度量、几何、布局、场景、命中、WebGPU/Canvas2D |
| `src/compute`、`src/parser` | Worker 调度、版本化协议、预算、取消、错误与过期结果校验 |
| `crates/office-parser` | Office 格式路由、duke-pages/rxls 适配、类型化 DTO、诊断及来源保留 |
| `crates/office-writer` | 真正的 XLSX/DOCX/PDF 写出、关系与资源 |
| `crates/office-pdf` | 原生 PDF 文档与页面、内容、批注、表单、导航、安全、导出和渲染，WASM 入口独立于领域模块 |
| `crates/office-io-common` | 读写共享的格式、来源、范围与编码语义 |
| `crates/office-compute` | 唯一权威计算域、可测试的纯算法和有界 WASM 入口 |
| `crates/office-wasm-bridge` | Future/Promise、控制 DTO、TypedArray、平台/DOM 适配和内存生命周期 |
| `services/office-server` | 本项目 Rust/ntex 服务、身份权限、确认日志、持久历史/评论/媒体及同步作业 |

表中 `src/…` 相对 `packages/office-studio`。模型、mutation 和计算内核不依赖 Vue、Pinia、DOM 或组件实例。组件不解析 Office、不写文件、不实现公式引擎；store 不集中全部业务。超过 400 行的 SFC 或混合多项职责的模块要评估按 feature 拆分，不创建空转导出层。

Rust crate 的 `src/lib.rs` 维护公开入口。解析器按 `pipeline`、`document`、`spreadsheet` 和共享格式能力组织，写出器分 `docx`、`xlsx`、`pdf` 与共用封装。计算按文档、表格、图表和绘制职责放置，WASM bridge 分浏览器、内存和协议。第三方声明及 Unicode 数据许可证统一在 [third_party](../third_party) 随来源归档。

原生 PDF 的 `office-pdf/src` 按 `document`、`content`、`annotations`、`forms`、`navigation`、`security`、`export`、`rendering` 和 `platform` 分目录；各目录的 `mod.rs` 仅声明模块，公共类型和函数由 `lib.rs` 统一重导出。

- 解析 DTO、领域模型、布局数据和渲染结果分开。持久模型保存内容、结构、作者样式、公式、来源和资源身份；DOM/GPU/Worker/WASM 句柄、指针、lease、未提交输入和面板状态不进入快照。
- Sheets 采用稀疏格与尺寸/隐藏原因索引；原始值、公式、计算缓存、显示文本分开。Docs 保留独立 story 和真实块结构，不以页面像素或 HTML 代替模型。
- PDF 单元保存源文件或稳定资源引用、页与对象身份、顺序、页框和旋转，以及可持久化编辑。位图、字符坐标索引和 GPU 纹理是派生数据。写出保留未修改的可识别结构及未知内容，按变更更新页目标、批注、字段和资源引用，并报告无法保留的内容。
- 配置、视图操作与作者内容分开；视图是否持久化逐字段声明。避免每帧全量克隆和 Proxy 直接 structuredClone。
- 同一计算域只保留一个权威引擎；缓存和 Rust retained mirror 带版本，不独立提交另一份内容。
- 原生 OOXML part、关系、未知扩展和媒体有保留/诊断策略，修改后显式更新依赖；模型保真不足时扩展解析/写出，不静默丢弃。

## 事务、历史和生命周期

1. 捕获 unit、revision、会话 generation、选择范围和用户身份。
2. 检查文档、实际源/目标范围、story、对象及内容控件权限。
3. 准备候选及全部引用/资源变换；重计算使用版本化 Worker 任务。
4. 检查输入法提交、验证规则、合并/结构冲突、模式、资源及预算。
5. 提交前重验身份、参数、版本、历史和权限；事件重入后拒绝陈旧候选。
6. 原子发布正向/逆 mutation 和一次内容历史；失败不发布部分修改。
7. 发布真实事件、dirty/savepoint 和缓存失效，按交互恢复合法焦点。

command 组织业务事务，mutation 可序列化/可重放，operation 管理选择/视图/会话。菜单、快捷键、工具栏和 API 使用同一命令与能力服务。撤销按文档隔离；协作撤销生成新的反向事务，不能回退服务端历史。保存成功才更新 savepoint。

结构变换同时处理公式/名称、表、筛选/验证/条件规则、评论/书签、图表/透视、切片器、迷你图、锚点/媒体及嵌入关系。跨文档粘贴先收集资源依赖、去重/重映射 ID 和校验 ACL，再一次提交。

所有注册返回可释放句柄；关闭/卸载释放事件、命令、菜单、快捷键、计时器、Worker、字体和渲染资源。创建、可绘制、首屏完成、后台稳定是不同状态。异步结果不可覆盖另一文档或更新版本。

<a id="office-extension-contract"></a>

## 保留 Univer 对外可定制约定

布局、功能导出与可定制化按固定 Univer 源码核对，同时保留本项目已接受的兼容契约。不得因功能参考切换而删除、收窄或用空方法替代既有 API。ONLYOFFICE 补充功能同样提供公开 Facade/API、稳定命令与类型，支持菜单配置、插件注册与卸载、权限、历史、保存重开和实例隔离，不能只增加私有 UI 入口。

| 扩展面 | 必须保留的约定 |
| --- | --- |
| 插件与依赖注入 | 稳定 plugin ID、依赖、配置、生命周期和服务替换；按产品/实例安装，可卸载/重装；失败可诊断，所有注册由 owner 释放 |
| 配置层级 | 全局默认 → 插件配置 → 实例覆盖 → 明确允许的运行态更新；校验默认值/非法值；外观、持久设置和权限分开 |
| 菜单与 Ribbon | Tab/Group/Item schema，顺序、classic/grid/折叠、溢出/上下文、图标/文案/提示可配置；hidden/disabled/activated/value/混合态分开 |
| 菜单 Facade | 保留 createMenu/createSubmenu/updateMenuConfig/setRibbonType；不同入口可有不同菜单 ID，但通过统一命令执行 |
| 命令与事件 | command/mutation/operation 注册、稳定 ID/兼容别名、参数与能力校验、可取消前后事件及一致错误；异步提交重验上下文 |
| Facade 与模型 | 保留 FOffice/FUniver、Workbook/Worksheet/Range/Selection、Document/Paragraph/TextRange/Section 及现有扩展公开签名。PDF 提供可无界面创建、编辑、查询、快照保存和恢复的单元、页和对象接口，沿用稳定身份和所有权约定 |
| UI Parts 与组件 | setUIVisible/isUIVisible/registerUIPart/registerComponent/getComponentManager；global/header/header-menu/content/footer/left-sidebar/floating/unit/custom-header/custom-left/custom-right/custom-footer/toolbar 各位置可定制 |
| 侧栏、弹窗与反馈 | openSidebar/openDialog/showMessage 走统一主题宿主；组件标签/props、ID、尺寸、显隐及开关回调按 owner 管理，关闭恢复焦点 |
| 快捷键 | getShortcut/FShortcut 的 enableShortcut/disableShortcut/triggerShortcut/dispatchShortcutEvent；按 owner 租约与实例隔离，编辑/IME/模态上下文和权限仍生效 |
| 主题、国际化与字体 | 保留主题/语言/地区/方向配置及字体目录扩展 addFonts；新增目录项不等于下载字体；作者颜色/字体不被 UI 主题覆盖 |
| 权限 provider | 文档/表/范围/story/对象/控件及查看/编辑/复制/评论/导出/打印共用能力；插件和配置不能绕过拒绝 |
| 计算与 IO 适配 | 可替换平台服务/Worker 适配，类型化 DTO、格式/来源、预算/取消、lease 和复制计量不变；可选功能不强绑 SDK |
| 多实例与多文档 | instance/unit/owner 隔离配置、历史、命令上下文、字体、缓存和服务连接；关闭一实例不破坏另一实例 |

这些是交付要求，当前哪些已实现、哪些仍需补齐只见 [功能清单](PROJECT_FEATURES.md#customization)，不由本约束表推定完成。

## UI 与交互

- Vue / `antdv-next` 统一全部可替换控件，覆盖应用壳、Ribbon、菜单、弹层、表单、侧栏、Footer 及 Canvas 输入/覆盖层。Form/Form.Item 配对应 Input、Input.TextArea、数字/日期/颜色/选择等控件。
- 统一 ConfigProvider、主题 token、locale、尺寸和方向。Modal/message/notification 使用继承上下文的 App/hook/holder 或统一适配器；弹层跟随所属实例。
- Canvas 承担编辑内容、命中、选择与拖拽；不得用 Table 或整页 contenteditable 替代编辑器。输入桥优先 Ant Input/TextArea，只有组件无法承载必要原生/IME 能力时保留最小桥接并记录原因。
- Header、Ribbon、Footer、左右面板和上下文工具栏可配置；每产品一个组合 Footer。编辑区独立滚动并设置 min-width/min-height: 0；浮层不被 overflow 裁断，处理 Escape、边缘定位、焦点归还和 IME。
- Toolbar 操作保留逻辑选择；菜单状态由当前文档、选择、权限和输入会话反推。多原因锁互不误解锁；显隐不能删除文档或清空历史。
- Sheets 公式栏和格编辑共用会话；原文/公式/显示分离，跨表拾取不丢引用。网格、冻结、对象、选区和输入坐标使用同一变换。Docs 传统分页/现代连续模式分开，页边距与画布留白分开。
- 布局尺寸使用主题/布局 token，保留 classic/grid、RTL、溢出与窄屏能力；不因换参考源破坏现有配置。组件资料见 [llm.md](llm.md)。
- PDF 与 Sheets、Docs 共用 classic/grid/collapsed/simple 布局设置和应用壳。首次进入 PDF 自动新建可编辑文档；返回时复用现有会话，导入仍是文件操作，查看/编辑权限不被默认行为绕过。

## 服务与持久协议

- 独立 Rust/ntex 服务位于项目内；Office 解析、转换、写出复用前端 Worker/Rust/WASM，服务不重复建设转换引擎。连接服务为可选，本地编辑可离线。
- 原生 PDF 导入、合并及导出沿用本项目 Worker/Rust/WASM。协作、权限、确认为准的版本、持久历史和作业沿用本项目 Rust/ntex。系统打印和文件下载分别检查对应权限，两者都检查目标页可见性。
- 内容事务含 protocolVersion/unitId/clientId/transactionId/baseServerRevision；服务每次写入重验身份和权限，原子持久化后确认，重复同内容请求幂等、同 ID 不同内容拒绝。
- 同文档确定性排序/重基，离线队列、补取与日志裁剪后快照可恢复；presence 不混入内容日志。文本、行列、锚点、对象、资源各有变换规则。
- 快照、变更、权限、评论、资源、历史版本和去重索引持久化。恢复生成新版本并广播，重启不丢已确认结果；媒体删除检查当前、历史和作业引用。
- 作业记录 jobId/unitId/sourceRevision/kind/status、实际阶段/处理量、取消、错误及结果引用，区分排队/运行/成功/失败/取消。已确认版本、权限与发布上下文重验；失败不发布部分文档。
- CPU 任务使用有界执行器、并发/内存/文件预算与超时，不阻塞 ntex；网络、数据库和纯计算分离。监听、存储、认证、资源预算和并发可配置。
- 具体服务使用和协议见 [office-server/README.md](../services/office-server/README.md)，功能进度只记入唯一功能清单。

## 验收与记录

可独立测试的模型、归一化、命令、服务、算法和 Worker 协议补有意义的单元/契约草稿；跨模块补浏览器/集成场景。测试按用户指定的统一阶段执行。

完成状态必须区分“已实现、未验收”“部分实现”“待实现/待核实”和“已验收”。历史通过只覆盖对应版本和场景；新改动不能继承旧结论。文件重开既包括内部/公开快照，也包括真实 Office 二进制及独立 Office 行为；不能只保存 JSON 就宣称原生支持。

性能按同数据集记录设备、浏览器/后端、规模、首屏/编辑/滚动/缩放、帧时间、主线程长任务、传输/复制字节和 JS/Worker/WASM/GPU 内存，提供可复现前后结果。没有实测不声称优化或达标，完整内存/lease 契约遵守渲染与计算标准。
