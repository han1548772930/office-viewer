# 工作台源码续接：2026-11-28

固定源码：`E:\rust_test\univer`，Univer v1.6.0，`eaf4cfa04fabdbcfc922c692f3450459f8a29546`。恢复线程 `01a22041-ba0f-7a42-865b-ce9e64183005` 及现有提交 `7bdfc93`，复用已有清点和实现。本次按 AGENTS.md 分别使用 Sheets / Docs 两个子任务，主任务维护共享模型、API、IO 和全局记录。全部 65 功能组保持未验收；后端暂缓与完整目标不变。

## 用户报告与本次修改

| 问题或入口 | 已落盘修改 | 证据与剩余验证 |
| --- | --- | --- |
| Sheets 初载 `painterRequest` 尚未初始化 | 格式刷 composable 初始化前移到同步读取它的表格 host watcher 之前，保留即时状态订阅 | `ExcelWorkbench.vue`、表格 selector 真实挂载草稿；尚未浏览器验收 |
| Docs 初载读取缺省 `metadata.documentPageOrientation` 崩溃 | 先归一化文档，按显式方向或真实页几何统一读取；页面设置/节布局使用同一缺省模式 | [DOC-03 初载与方向](DOC-03-sections.md#doc-03-page-orientation-initialization-2026-11-28) |
| 填充后右侧/下方的空白网格整体消失 | 初始模型未设行列数、视图使用默认值，而填充按 `?? 1` 物化为目标范围。按固定源码统一缺省 1000 行/20 列及 API/parser/view/planner，明确尺寸保持 | [SHEET-02 输入与填充](SHEET-02-selection-editing.md#sheet-02-edit-fill-guard-2026-11-28)、[维度/网格草稿](../../packages/office-studio/tests/sheet-grid-extents.contract.test.js)；截图指向绘制边界缩减，不是其他单元格内容被清空 |
| 输入时填充柄无法抓取 | 用户明确要求保留输入中的同指针拖动；撤回曾临时加入的隐藏限制，继续修复可视柄自身的命中及提交后的拖动续接 | 同上；组字、验证拒绝和选区失效继续保留草稿/取消语义，实际 Windows 鼠标/IME 未验收 |
| 自定义排序/筛选的连续区域、取消与上下文 | 接通原工作台传给面板的 owner/主格/权限，复用统一排序和筛选命令；筛选命令增加候选和发布边界检查 | [排序/筛选来源](SHEET-11-12-filter-sort.md#sheet-11-12-sort-filter-entry-review)；真实面板、取消、事件重入和历史草稿后置 |
| 原生表格移动/换列后的导出范围 | 按列原生 ID 追踪筛选和排序，保留公式/样式/扩展，区别当前汇总行与历史显示标志 | [SHEET-18/29 原生表格](SHEET-18-table-api.md#sheet-18-29-native-table-identity-sort-2026-11-28)；XLSX 独立重开与复杂扩展仍未验收 |
| 页眉页脚首个编辑器 owner | 无预建输入会话时也绑定实际工作台，执行阶段保持会话、历史、版本与权限检查 | [DOC-03 初载与方向](DOC-03-sections.md#doc-03-page-orientation-initialization-2026-11-28)；desktop 固定 operation 控制上下文 Ribbon，移动端 Sidebar 分别记录 |
| 自动/自定义目录插入 | 将组件的构建后粘贴改接统一 `doc.command.insert-table-of-contents`，typed/公开 flat 参数共用正文/模式/选区/锁/历史；自定义不强加标题，失败保留对话框草稿 | [DOC-04 本次插入与对话框](DOC-04-outline-toc.md#doc-04-toc-insertion-command-dialog-2026-11-28)；完整排版迭代、统一历史分组、真实页码和 Office 验收继续保留 |

所有可替换 UI 继续使用 `antdv-next`，Canvas 填充柄及指针命中属于编辑器内核。没有安装或依赖 Univer 商业 SDK。填充、目录和筛选保持原有内容历史；临时弹窗状态、拖动预览和取消不成为内容编辑。

## 数量与状态

静态读取当前目录：唯一公式函数 **215 项、8 类**，数学 75、统计 26、逻辑 12、查找与引用 11、财务 17、文本 25、日期与时间 27、信息 22；常用七项是已有对象的重复投影，不另计函数。该目录数量来自现有提交，本次未增加公式算法。

本次展开 `outlineItems` 与函数分类投影后，AST 重新清点常规 Ribbon 根声明为 Sheets **72**（开始 32、插入 9、公式 12、数据 13、视图 6）及 Docs **54**（开始 35、插入 16、视图 3）。相同方法读取 `HEAD` 和当前工作树得到同一结果，本次根增量 **0**。此前 Sheets 71 / 数据 12 是历史漏计，不能当作本次新增功能。函数分类投影九根与插入函数子项分别统计；上下文标签、插件扩展、溢出呈现和子菜单不混入常规根。新目录命令复用已有目录入口，不因为新增命令 ID 就新增入口计数。固定版 OSS 的 Sheets 63 / Docs 38 与 Pro 清点口径保持原表，不把本地扩展总数当作功能等价证明。

## 恢复线程后的续批

继续读取 `01a220b5-b017-7723-b522-04979a516e34` 的本地记录及摘要，原子任务句柄不在当前线程，因此依照 AGENTS.md 新建 Sheets / Docs 两个子任务并明确文件归属。复用此前57文件的改动及清点，没有重置工作区或缩减完整目标。

| 功能 ID | 本批真实生产变更 | 未完成与证据 |
| --- | --- | --- |
| SHEET-09 / COMMON-02/03/05 | 固定函数operation与batch command、上方/左方引用、行/列结果位置、相对共享公式展开、完整候选验证/权限/单历史；真实编辑器owner、分类菜单和快速求和；参数Form作为独立picker保留 | [函数插入证据](SHEET-09-calculation-controls.md#sheet-09-function-insertion-2026-11-28)。20个主线模型/API声明及浏览器草稿未运行；大任务Worker、完整数组/函数与Office仍缺或未验收 |
| SHEET-11/12 / COMMON-06 | 实际筛选首行各列Ant按钮、冻结/缩放/裁剪及16px文字避让；颜色条件、其他列后的候选、整组合并派生；6个API入口的旧/新范围与merge尾部权限及版本/用户/参数守卫 | [前端筛选证据](SHEET-11-12-filter-sort.md#sheet-11-filter-header-color-2026-11-28)。子任务新增20个声明，主线另有5个API权限草稿，均未运行；日期树、复合条件、表格专属控件及大计算仍缺 |
| SHEET-11/18/29 | 真实colorFilter/dxf读写、工作表/结构化表完整项目快照、当前表格过滤行写出、主题/调色板依赖指纹、外部颜色修改使旧快照失效、缺资源时保留来源及实际隐藏行；跨ref合并缓存边界同步 | [Office颜色边界](SHEET-11-filter-office.md#sheet-11-29-color-filter-office-2026-11-28)。Rust草稿未运行；多颜色的标准Office reapply、图案/渐变与未知资源重导出不宣称已验收 |
| DOC-04 / COMMON-03/05/11 | Canvas真实布局/字体版本发布、owner/provider及取消；插入后最多三次更新并amend同一历史；手动全文/仅页码、删除及固定公开对话框operation，独立story输入与typing marks保留 | [Docs目录证据](DOC-04-outline-toc.md#doc-04-toc-layout-history-2026-11-28)。typed/flat/API/UI与模型历史草稿均未运行；复杂原生目录/页码、标题折叠和Worker排版仍按后续实现推进 |
| COMMON-11 构建入口 | 新增 `build:wasm:all` 串行构建四个cdylib模块，根 `dev` 等全部成功再启动workbench，README同步四个产物目录 | [package.json](../../package.json)、[README](../../README.md)。入口修改批只做静态检查；用户报告错误后已实际完成四模块打包，见下方2026-11-29例外 |

当前只读静态快照（在后续标题折叠改动之前）：累计工作树114文件、77段脚本（包含HTML夹具）、6份Vue模板、6份样式、1589处本地静态/类型/动态import与export引用，以及15份Markdown的723个本地链接，错误0。catalog AST重新读取为唯一215项/8类，各分类与上表原基线相同；主线函数模型/API和筛选权限草稿分别10/10/5个test声明。先前compiler-sfc从根直接require不可用，改用已安装Vue的 `vue/compiler-sfc` 完成检查，没有新增依赖。

上述是累计静态范围，包含前轮改动，不能当作本轮新增文件数；不覆盖快照之后的改动。该快照形成时尚未运行测试、类型、前端构建、Rust/WASM、dev、浏览器、Office或基准；后续用户构建报错的定向验证另见下文。所有65组均未验收，继续推进后续入口；当前原生多颜色映射诊断及Docs主线程布局等差异均保持明确记录。

用户随后实际执行dev时报告 `wasm-pack` 不可识别。环境只读检查确认Rust和`wasm32-unknown-unknown`目标已存在，而PATH及Cargo bin没有wasm-pack。已在根package.json固定开发依赖`wasm-pack: 0.15.1`，在pnpm-workspace.yaml为该依赖启用必要的安装脚本，并执行`pnpm.cmd install --no-frozen-lockfile`，由pnpm生成锁文件，安装成功。`pnpm.cmd exec wasm-pack --version`实际输出`wasm-pack 0.15.1`，四份构建配置文件的限定diff检查通过。该工具安装批没有全局安装、打包WASM或启动dev；后续真实打包验证见下文。README同步项目内工具的安装方式。

### 2026-11-29 续批与用户报错例外

本次恢复原 Sheets/Docs 两个子任务，主线继续共享模型与Office边界，没有重置工作区。日期树和一至两个条件的AND/OR已接原面板、谓词及统一命令，见[日期树/复合条件前端证据](SHEET-11-12-filter-sort.md#sheet-11-date-tree-compound-2026-11-29)；共享解析、结构化表格剪贴板、跨日期系统导入、worksheet/table快照与原生customFilters已同步，文本`*`/`?`与字面`~`按固定语义接通。来源、6个Rust和4个共享TS未运行草稿、原生表达限制及剩余适配见[复合条件Office证据](SHEET-11-filter-office.md#sheet-11-29-compound-filter-office-2026-11-29)。

Docs现代标题折叠接实际Canvas/Ant覆盖层、独立流可见投影、公开命令、历史和选区归一，并续补真实Title、全树target/sourceOrder、cell段落视口、大纲导航权限/输入法及主题生命周期，见[标题折叠/大纲证据](DOC-04-outline-toc.md#doc-04-heading-collapse-2026-11-29)。项目JSON/快照保留标志与DOCX原生保存分别记录，未宣称新flag已有原生写出。

用户明确要求修复实际WASM错误/警告后，提前执行对应release打包，修复ZIP9名称迭代、坐标类型、借用生命周期并清理实际Rust警告；四模块聚合已完整通过，退出码0、Rust错误0/警告0。用户后贴Vite日志后移除HistorySavepoint重复导入，真实OXC转换warnings为空，1142份前端源文件import绑定扫描重复0，现有dev的该模块HTTP200。没有新启dev，也没有运行测试、类型、前端完整构建、浏览器、Office或性能；详见[构建与Vite修复证据](COMMON-11-wasm-performance.md#common-11-wasm-build-and-vite-import-2026-11-29)。全部65组仍未验收。

2026-11-29收尾静态快照：以`d1179d6`为基线跨自动保存提交`46ca340`复核累计64文件，33段脚本、6份Vue模板、6份样式、527处本地import/export/type/dynamic引用、674个本地文档链接，错误0；其中16段生产TS另经实际Vite/OXC转换，错误和warning均0，diff空白检查通过。这是累计变更范围，包含前批遗留改动及新大纲草稿，不是本批新增功能或新增文件总数；不能用自动保存后仅剩的未提交文档数量替代该范围，也不覆盖快照后的修改。样式解析经Vue编译器自身的PostCSS依赖完成，没有添加依赖。

同日后续继续原两子任务：Sheets补[结构化表格专属列按钮、统一筛选/排序命令及FSheetTable](SHEET-11-18-table-filters.md#sheet-11-18-table-filter-sort-2026-11-29)，主线协调按钮/排序状态、typed成员与排除/日期系统、复制/重绑定/剪贴板和Office快照，见[共享表格/成员保存证据](SHEET-11-18-table-filters.md#sheet-11-18-29-table-filter-persistence-2026-11-29)。公开manual文本比较另按固定源码保留数字/布尔/error/body/空白键与显式v:null来源，不用本地typed集合冒充。Docs补[w15:collapsed原生读写及样式继承](DOC-04-outline-toc.md#doc-04-22-native-heading-collapse-2026-11-29)，保留未知来源。新批生产Rust只做只读语法解析，不借用上一批构建通过结论；运行/类型/编译/Office/浏览器/性能继续后置。常规Ribbon根及函数目录本批增量0，65组全部未验收。

该后续批以`46ca340`为基线的收尾静态范围为60文件：33段脚本、3份Vue模板、3份样式、1204处本地静态/类型/动态引用、697个本地文档链接，错误0；19份Rust通过只读rustfmt语法解析，diff空白检查通过，没有执行OXC转换、类型、Rust借用/编译或业务测试。Docs新增14、Sheets新增18+4、主线新增8条Rust/4条TS测试声明及旧身份草稿追加断言均未运行；声明数与循环/浏览器each计划不同，不能当执行通过数。

同日完整条件续批复用原两个子任务，Sheets补[string/number/date/logic完整条件、真实平均值/Top N与动态时钟、递归Ant Form和Facade](SHEET-11-18-table-filters.md#sheet-11-18-table-condition-2026-11-29)，主线补[共享DTO、parser/clipboard、跨日期系统、native dynamicFilter/Top N/条件快照](SHEET-11-18-table-filters.md#sheet-11-18-29-table-condition-office-2026-11-29)。未设anchor的规则继续动态，显式0可固定；数字区间与日期区间各按明确合同处理，不猜原公开Logic数字比较器的含义。59个canonical比较选项是已有筛选入口的子行为，不新增常驻根；原生34种动态类型与分类别名分开计数。TS/Rust共用25项日期样本，覆盖两个日历、负阈值、时区跨1900虚构闰日及秒小数舍入边界。新增主线4条common/8条二进制Rust、4条共享TS以及Sheets14条契约/3条浏览器声明均未运行。

随后继续表格列结构，Sheets接[前插/后插/删除三Ant动作、两个真实公共命令和Facade](SHEET-18-table-structure.md#sheet-18-table-column-commands-2026-11-29)；主线补[共享行带移位、稳定/native列身份、实际表头、筛选/排序/隐藏缓存、全部模型公式所有者与依赖变换](SHEET-18-table-structure.md#sheet-18-table-column-shared-2026-11-29)。目标tableId使前插/后插扩表时保留左边界，普通单元格插入保持旧边界；同带右侧表外内容移动，带外内容和轴属性保持。已删除但仍在Office source中的native列ID不分配给新列，避免旧未知属性复活；实际源内容、权限、验证、拆分合并确认和一次历史共用现有候选。定向静态审阅补外部[B]!Table前缀保护、native主/strict直属列ID扫描，以及最终重算后/历史发布前统一刷新table筛选缓存，防Canvas副本与权威保存结果不同。新增主线7条共享结构契约草稿；Sheets12条契约/3条浏览器声明单列，全部未运行。完整表格行操作/自动扩展、复杂原生引用和Office、大型Worker/性能及全部真实验收继续推进。

Docs同批补[四类结构容器的真实DOCX表格/段落/SDT投影与当前内容水合](DOC-13-14-16-17-office-layout.md#doc-13-14-16-17-22-native-structures-2026-11-29)，body、实际页眉页脚、脚注尾注及active/dormant注释装饰共用投影；容器属性描述和原生外观骨架不存旧正文。flat锁按段落ID、UTF-16与字段input object双向重映射，同宿主来源guard核对完整SDT属性；锁定边界、变拓扑或装饰承载额外语义时保留真实表格/控件。新增43条草稿（16writer、4guard、5parser ZIP、16TS、2browser）全部未运行；无共享DTO/Worker/WASM接口变化。Office响应式stack/shrink、节几何、Callout圆角/透明度和Code Tab/gutter，以及休眠linked页眉来源和所有真实运行验收仍缺，65组保持未验收。

本次两子任务冻结、定向审阅修正后的累计静态快照：当前工作树105份修改/新增文件，55段TS/JS脚本、4份Vue模板、4份样式、1339处本地静态/类型/动态引用、867个Markdown相对链接均0错误；35份Rust只做只读rustfmt语法解析通过，新增JSON样本25项语法有效，无冲突标记，git diff空白检查通过。此范围包括前批未提交改动，不是本批新增文件或新增功能数量。没有加载产品模块或执行测试、类型、前端构建、Rust借用/编译、WASM、OXC、dev、浏览器、Office及性能；当前结果不覆盖随后新增生产改动，也不提升任何功能组的验收状态。

旧记录中的字符选择器、页面设置、表格 selector 和页眉页脚 editor 方案已经有生产实现；仍须按入口追踪权限、命令、模型、历史与重开，不将“已有代码”改成“已验收”。完整函数/数组、复杂 Docs 排版、Pro 深层行为、协作/服务、Office 和性能目标继续推进。

### 2026-11-29 行结构、原生公式与容器几何续批

沿用原 Sheets/Docs 两子任务，Sheets接[表格行/计算列命令、Facade、Ant字段与固定context](SHEET-18-table-structure.md#sheet-18-table-rows-calculated-columns-2026-11-29)，主线接[同列带尾部、首数据模板、全部公式来源、最终过滤缓存和真实单格CSE读写](SHEET-18-table-structure.md#sheet-18-29-row-structure-calculated-office-2026-11-29)。三个固定行命令及本地remove-at/append共用同一候选与历史；两个selection命令在BeforeCommand之前冻结原表所在sheet选区。停止未来填充保留已有CSE，普通API/Canvas内容提交清旧类型，结构/日历重写同步匹配旧formula的全部来源；真实多格array保留范围并拒绝丢范围导出，不宣称已实现完整数组引擎。

主线补[六粒度dateGroupItem原生读写](SHEET-11-filter-office.md#sheet-11-29-native-date-groups-2026-11-29)：纯Gregorian组使用有界OR和精确半开日期区间，反向写出当前真实日期组；1900虚构闰日、1904及9999上界按合同处理。混合scalar/blank、非Gregorian、未知扩展或超预算保留完整来源/隐藏行，仍需后续真实投影，不能把部分OR当完整结果。新增common5与真实ZIP4条Rust草稿，全部未运行。

Docs补[节、各story/note、合并表格及嵌套容器实际宽度、stack/shrink和原生节几何读回](DOC-13-14-16-17-office-layout.md#doc-14-22-native-structure-widths-2026-11-29)。stack使用N行1列表格，shrink保留固定minima并允许真实溢出；gap计入物理cell再扣回语义宽。统一section plan驱动body、sectPr、辅助宿主，真实0margin不丢失；DocumentSectionLayout DTO仅新增optional geometry。linked story/重复note/全局装饰当前用最窄实际consumer静态宽，Canvas逐frame布局；动态跨页等价、非等宽节栏、auto表固有度量和原生外观继续有缺口。

本批Sheets新增21条契约及4条浏览器声明；主线共享行6/CSE6条TS、CSE真实ZIP6/Rust单元1条，日期组common5/ZIP4条；Docs新增24条（writer12、parser3/ZIP2、TS6、browser1）及8项共享JSON样本。上述全部为未运行草稿，不把声明或样本数当执行通过数。常规Ribbon仍Sheets72/Docs54，唯一函数215/8类；新增context根2及叶项8按专项独立口径记录，所有65组保持未验收。

### 2026-11-29 表格配置/原生样式与非等宽节栏续批

复用同两个子任务。Sheets接[固定8字段配置及5项设置动作](SHEET-18-table-themes.md#sheet-18-table-config-settings-2026-11-29)，主线接[跨owner的rename/delete/shrink、own undefined签名、实际主题继承、custom tableStyle/DXF与当前XF来源](SHEET-18-table-themes.md#sheet-18-29-table-config-native-style-2026-11-29)。metadata范围/行列配置不物理移位；真实行列命令与固定delete-table语义分别保留。table绑定切片器按stableID协调，静态图表/透视不因range相同被重绑定。公开列dataType/meta/style通过同一有限JSON和native身份sidecar保存。

六个主题使用TS/Rust共享色值；已有格、稀疏空格和native文件共用真实定义。导出snapshot去除table层派生样式，保留基底/direct；无totals末行格式格的原direct仅在当前XF和字体/填充/边框/数字格式资源指纹匹配时恢复。原生默认字体和格式组进入normalizer，避免默认null/false或旧主题缓存遮蔽新主题。定向审阅修复同笔双diagonal、wrapStrategy/null清除、逐区段关闭wrap、CSS rgb、稀疏及已有但缺style末行的默认字体；附加扫描/克隆/100,000稀疏格式格预算均未测性能，不宣称优化。复杂named style/theme资源和物理末行外移仍需继续。

Docs接[非等宽节栏](DOC-03-columns-pagination.md#doc-03-12-22-explicit-section-columns-2026-11-29)：固定逐栏width/paddingEnd、真实拟合/换栏、普通和跨页脚注继承、Ant分节设置、公开body/internal重开及真实cols/col写出。ECMA实际XSD确认全局缺省gap=48 CSS px、单col gap=0、最多45栏；作者请求仅在当前native几何/host基线匹配时恢复。无width/未知Word正文保source并拒绝损失；节尾均衡、writer物理页所在栏、共享story动态宽与旧来源标志迁移仍缺。

新增Sheets28契约/6浏览器，主线12 TS/8 ZIP/2 common/2 writer，Docs33声明（参数化展开34例）及8项共享案例，全部运行0。常规Ribbon72/54和215函数/8类保持；5项设置、8字段、6主题、45节栏上限与测试声明各属不同口径，不能相加当作完成的功能数。全部65组保持未验收。

本批收尾累计只读静态覆盖当前179文件：100段脚本、9份Vue模板、9份样式、1656处本地引用、1035个Markdown相对链接均0错误；54份Rust仅用rustfmt读取语法通过，git diff空白检查通过。六主题及八个Docs新案例JSON语法和声明计数已核；固定参考HEAD未变且工作树干净。该累计范围包含前批未提交改动，不是本批新增文件数；未运行OXC、业务算法、类型、前端构建、Rust借用/编译、WASM、dev、浏览器、Office或基准，不能据此声称错误/警告清零或功能验收。

### 2026-11-29 自动扩表与非等宽均衡续批

继续复用原 Sheets / Docs 两个子任务。本批 Sheets 补[真实输入/粘贴/Tab 自动扩表、Ant确认、Studio与standalone同一candidate](SHEET-18-table-structure.md#sheet-18-auto-expand-input-tab-2026-11-29)；主线补[完整候选权限/DV、单历史、optional-paste恢复、发布后选区守卫，以及native theme/indexed palette原生依赖](SHEET-18-table-themes.md#sheet-18-29-auto-expand-shared-theme-dependencies-2026-11-29)。确认拆合并前不提交输入，明确粘贴空格不被计算列覆盖，筛选后的可见点按最终模型归一，observer新选区不被Tab拉回。原生DXF保留theme/indexed链接，真正不兼容的全书资源明确报冲突，未冒称任意多主题支持。

Docs补[continuous+几何变化的最后文本片段同引擎源后缀均衡，以及两旧flag的owned导出候选迁移](DOC-03-columns-pagination.md#doc-03-12-14-22-column-balance-source-migration-2026-11-29)。真实宽度重新度量，不搬旧栏宽行；UTF-16 continuation、keep/widow、note floor与原子coverage检查进入实际布局。只有已确定的旧`explicitSectionColumnWidths`/`implicitSectionColumnGap`被受控处理，未知/冲突保留失败。旧内部快照打开时Rust水合、对象/多栏组均衡、writer物理分页和全部真实运行仍缺；原两子任务继续下一实现，不把此批替代完整目标。

新增草稿均未运行：Sheets 27契约+6浏览器声明；主线15共享输入/粘贴/API、2 TS来源、2 common和3 ZIP依赖；Docs24声明/25参数展开例。所有数字属于源码声明口径，不能作执行通过数。常规Ribbon仍Sheets72 / Docs54、唯一函数215/8类，全部65组未验收。

本批冻结点的累计只读静态快照为209文件、121段脚本、11份Vue模板、10份样式、1957处本地引用和1089个Markdown相对链接，错误0；60份Rust仅rustfmt只读语法通过，diff空白检查通过。该范围含前批改动及后续在途文件，既不是本批新增文件数，也不覆盖快照后的新修改。参考仓库HEAD仍为固定eaf4cfa04fabdbcfc922c692f3450459f8a29546，工作树干净。没有运行OXC、业务测试、类型、前端构建、Rust借用/编译、WASM、dev、浏览器、Office或基准；本批不能据此称错误/警告清零或产品验收。

### 2026-11-29 自定义主题、转换共享与旧快照打开续批

Sheets固定新增/编辑/删除主题已落到同一目录与内容历史，见[自定义主题专项](SHEET-18-table-themes.md#sheet-18-custom-table-themes-2026-11-29)。Studio注册和BeforeCommand冻结同时覆盖真实JSON与RangeThemeStyle构建器。该冻结点尚无未使用主题的XLSX目录保存/恢复；后续已补[全书目录生产链路](SHEET-18-table-themes.md#sheet-18-29-table-theme-catalog-2026-11-29)，仍未运行Office验收，不能把内部JSON保存等同Office目录验收。

主线补[转换回区域共享引用准备](SHEET-18-table-api.md#sheet-18-29-convert-shared-preparation-2026-11-29)：同一词法边界供rename/delete/convert复用；结构化和bare引用按当前表范围转绝对A1，CF/DV/显式name及其它表计算模板的this-row保持调用行；全部公式owner和有效array/import/calendar来源同步，移除真实table-bound控制而不猜静态pivot/chart。helper内部候选原子发布；联合引用和不可确定implicit caller上下文明确拒绝，不丢半个表达式。新增8个共享草稿未运行。Sheets随后已冻结[独立异步命令、格式固化和Ant入口](SHEET-18-table-api.md#sheet-18-convert-to-range-2026-11-29)，注册/参数/选区/私有任务context冻结已接；20契约及3浏览器声明仍未运行，不能把shared helper或生产接线替代完整验收。

Docs已接[旧快照Rust来源恢复的真实打开链路](DOC-22-office-preservation.md#doc-03-22-legacy-snapshot-open-2026-11-29)：纯Rust策略与writer共用，parser复用原生节读取；新Promise端点、协议2 Worker、OfficeStudio/FOffice异步创建和factory、.office.json及两处Ant Upload，恢复后才发布模型/干净历史。普通完整快照保留同步API，不让缺字段旧快照先按等宽显示。新增21声明/22参数展开例，运行0；子任务31文件的语法/引用/JSON/TOML/链接/diff检查0错误。新parser端点必需、wasm-bindgen-test dev依赖和匹配锁/产物尚未解析或构建，统一验证时补齐。

主题新增18契约/4浏览器草稿和转换共享8草稿均未运行。常驻Ribbon72/54、215函数/8类保持，全部65组仍未验收；继续两原子任务推进剩余范围。Docs下一项已明确定位并开始接口准备：代码块Canvas真实字体tab度量与DOCX原8px近似的差异，尚不计作完成。当前读写/布局/异步改动没有运行类型、前端构建、Rust编译、WASM、dev、浏览器、Office或性能，不外推旧构建0错误/警告结论。

同轮后续只读静态快照：230文件、134段脚本、13份Vue模板、10份样式、2059处本地引用、1137个Markdown相对链接，错误0；63份Rust仅rustfmt语法读取通过，diff空白检查通过，OXC转换0。包含转换/Docs下一批在途文件，不是新增数量，不覆盖快照后继续修改；没有执行类型或任何业务/构建验收。原生palette协调补等价6/8位、大小写和sparkline既有前导#归一，避免同色误报冲突及非法rgb输出；现有writer草稿仅追加断言，未运行。

### 2026-11-29 全书主题目录、固定表格API与代码停站续批

继续复用原两个子任务，没有重建分支或覆盖在途文件。Sheets已冻结[转换回区域](SHEET-18-table-api.md#sheet-18-convert-to-range-2026-11-29)与[固定Facade/公开列/7项创建选项](SHEET-18-table-api.md#sheet-18-public-table-api-options-2026-11-29)；主线补add-table的BeforeCommand冻结及公开创建预算导出。Workbook6/Worksheet11方法、5枚举67成员、7创建字段是固定API清点口径；创建真实标题、计算列/汇总、筛选及完整候选一次提交，不把声明数当作功能完成。该冻结点meta为空对象，其后主线补[真实表级meta/有限JSON及Office sidecar](SHEET-18-table-api.md#sheet-18-29-table-meta-2026-11-29)，不把当时缺口继续当作当前空实现。

主线已补[全书主题Office目录及独立native来源](SHEET-18-table-themes.md#sheet-18-29-table-theme-catalog-2026-11-29)：全部未使用主题/无table也写真实tableStyles/DXF和有限目录，保显式顺序。双重当前证明恢复live catalog consumer，相等inline或同名native不猜共享；外部编辑保当前来源。首末列选项独立变体与corner/末行同一有效定义，列条纹missing才回退row；不完整无关native保原DXF索引和诊断，不能连带丢其他表格。该共享边界没有新增UI，完整设计命令/真实totals/Ant仍由Sheets下一批在途推进，不提前标为闭环。

Docs已冻结[字体度量与派生Tab导出候选](DOC-13-code-layout.md#doc-13-22-code-tab-metrics-2026-11-29)和[原生left/center/right及leader Canvas链](DOC-13-code-layout.md#doc-13-22-native-code-tab-alignment-2026-11-29)。真实Canvas字体/正文extent替换8px近似，metadata度量只在导出候选；源字体/正文/运行分区变化拒绝陈旧来源，writer无度量保真实Tab并诊断。DTO只增加parser optional defaultTabStopTwips，无新Worker envelope；十进制/bar/start/end/RTL、长域跨行和真实Office继续下一批，不借这些改动声称已经完整对齐。

新增草稿运行均0：Sheets公开API20契约/2浏览器、转换20/3（共享引用8另见前批）；主线catalog15 parser ZIP/3 common/2 writer/8 TS/2实际IO浏览器共30声明；Docs字体批34声明/35展开，原生对齐批10/13。常规Ribbon72/54、215函数/8类、65组未验收不变。测试、类型、前端构建、Rust借用/编译、WASM、OXC、dev、浏览器、Office和基准仍全部后置。之前四WASM0警告和HistorySavepoint修复只属于旧定向例外，不证明当前新增代码。

中途只读静态快照为260个累计文件、156脚本、13模板、10样式、2222本地引用和1203相对链接，0错误；66份Rust仅只读语法解析通过，新增两份mjs的node --check与diff空白检查通过。此快照在本节文档落盘前，且包含Sheets/Docs下一批在途文件；不作为最终新增数量或后续修改的验证结果。

主线随后按固定Table/Manager/mutation源码补[表级meta](SHEET-18-table-api.md#sheet-18-29-table-meta-2026-11-29)：独立顶层创建输入、真实info副本、内部/公共输入在克隆前校验、同一table view Office来源及当前身份恢复，不增加第8个ITableOptions字段。7 TS/1 common/1 XML JSON/2真实ZIP新增声明及既有浏览器追加断言均未运行；_xlsx DXF特定语义、损坏/未知扩展编辑和Office程序保留仍未完成或未验收。该次文档前静态快照为273累计文件、167脚本、14模板、10样式、2306引用、1249链接及67 Rust语法，0错误；只读mjs/diff通过，不含后续修改。

主线又补目录读取错误边界2条ZIP草稿：合法无styles关系用空资源，存在但不可读styles失败保原，不静默忽略未使用目录；writer原生table XML/style/theme依赖共用64MiB准入。设计在途批已接internal owned finalizer：几何/共享refs后完成footer和最终组合配置，再进行容量/样式/DV/完整权限校验，防中间计算行误拒合法footer；新增2条共享草稿。`totalsRowFormulaIsArray`独立贯通模型、公共列、创建/配置、parser和原生totalsRowFormula，新增3条真实ZIP草稿，Cells本身的CSE保持唯一来源；Sheets正补show/hide采样及Ant字段，带未知attrs/多格来源仍保原。该5条共享草稿与子任务设计草稿分开，全部未运行。

Docs再冻结[小数停站与无Tab的bar竖线](DOC-13-code-layout.md#doc-13-22-code-decimal-bars-2026-11-29)：当前平台小数/分组符、无分隔符首数值锚点、body/story/note及表格裁剪/横滚/混合页宽scene均已接线；16声明/22展开，运行0。start/end/num、真实pPr继承方向及RTL内核仍由原子任务继续；未知方向不凭字体/语言猜测，不能反转字符冒充完整双向排版。

紧接着Docs冻结[逻辑停站与真实原生方向来源](DOC-13-code-layout.md#doc-13-22-code-logical-tab-source-2026-11-29)：parser解析docDefaults/defaultStyle/basedOn/direct/clear并保原始类型/leader；Duke未知枚举不再伪装left。LTR start/end接实际布局，RTL不生成LTR度量并保源/明确差异。新增19声明/19例，运行0，未增共享领域/公共contracts或Worker版本。完整Unicode双向/shaping/RTL、num、隐含cell Tab与同位bar继续下一批。

### 2026-11-29 隐藏汇总来源、完整复制与故事区字段续批

继续使用原Sheets/Docs两个子任务，没有重置现有工作树。用户粘贴文本仍为旧HistorySavepoint重复导入；当前仅一个导入，构建入口仍是四WASM全部成功再启动workbench，pnpm内固定wasm-pack依赖保持。此轮没有重新执行定向构建或Vite例外。

Sheets先冻结[设计23契约/3浏览器](SHEET-18-table-totals.md#sheet-18-table-design-totals-2026-11-29)，再补[隐藏作者内容17/2](SHEET-18-table-totals.md#sheet-18-hidden-totals-author-content-2026-11-29)。这些替代旧冻结点“设计在途/typed-rich-direct-footer临时拒绝”的描述：首次开启为空，真正列带插删、8种SUBTOTAL/custom/label、dirty字段、单格CSE attrs、完整cell内容和Named资源显隐同一finalizer/历史。真正多格或未解析数组继续保原拒绝并保留后续映射目标，不把临时限制改成最终缩减。

主线落盘[严格source/当前归属/全部引用owner与Office sidecar](SHEET-18-table-totals.md#sheet-18-29-hidden-totals-source-2026-11-29)。按稳定列ID保隐藏作者内容，原生按当前native列证明恢复；损坏/陈旧source明确失败，不能降级丢唯一内容。有限JSON克隆前拒绝getter/JSON转换/非有限scalar，逐格1MiB和全footer16MiB由TS/Rust共守；Named live编辑和独立导入alias保持。日历恢复重绑hidden alias并保helper family，计算镜像不复制作者source。

随后补[clipboard/worksheet/axis词法、跨簿scope、主题目录、图表来源](SHEET-08-18-29-hidden-totals-copy-2026-11-29.md)：新table/column identity同步source；bare按真正源global/local遮蔽，限定表token不从目标反查外部sheet；同时重命名保护字符串/外部/3D。foreign同名主题独立导入，inline/native不猜共享。rangeThemes进入完整pastePlan/recent恢复，Named styles恢复最初内容，all→formats→all共用原历史。图表依赖选择追踪hidden公式/alias/链接/sparkline并按新ID、样式、主题和日历重绑；hidden日期不污染真实数据列的筛选日期判断，ghost不进cells。

Sheets另冻结[轴复制专项](SHEET-03-axis-structure.md#sheet-03-18-axis-copy-table-formulas-2026-11-29)，26声明，运行0。copy delta从插入后原表几何计算，列formula/totals、hidden、真实复制cell、新CF/DV规则使用同一表名映射，非复制规则和checkbox/literal沿原行为。源定义名称命名空间和UTF-16安全后缀、CSE/日期来源、媒体/过滤排序身份保留；稀疏表靠Office边界被裁剪的旧问题另按后续边界批记录。

root来源专项累计36声明，运行0：共享TS10、copy/主题12、chart追加4、common来源3、parser真实ZIP5、hidden实际IO浏览器2。原root13和本轮新增23分开；Sheets设计/作者、26轴和16词法不重复并入root计数。实际浏览器文件现5声明（catalog2、设计1、hidden1、copy-hidden1）；真实命令与二次XLSX草稿存在不等于已经运行。

Docs依次补[隐含decimal单行](DOC-13-code-layout.md#doc-13-22-code-implicit-decimal-2026-11-29)、[每实际行/软换行/续排](DOC-13-code-layout.md#doc-13-22-code-implicit-lines-2026-11-29)、[格式化字段与代码停站](DOC-13-code-layout.md#doc-03-13-22-code-field-display-2026-11-29)和[原生字段锁/嵌套一致性](DOC-03-fields.md#doc-03-22-native-field-display-locks-2026-11-29)。第7批14声明/22例，第8批8/13，八批累计134/159，运行0；Docs结构浏览器54/56、原生structures roundtrip25。解析与writer继续保当前原生pPr、指令、缓存和锁，布局派生结果不冒充作者修改；SDT内容锁与native字段锁分开。

所有草稿、类型、前端构建、Cargo/WASM、OXC、dev、浏览器、Office和基准均未运行。完整num/list、隐含leader、Unicode双向/shaping、复杂对象/多片段避让/跨页cell、跨段字段、全部格式与原生来源、完整数组、协作和真实大样本继续推进。常规Ribbon72/54、唯一函数215/8类及65组未验收保持。

Sheets最后冻结同文件的[稀疏Office边界修复](SHEET-03-axis-structure.md#sheet-03-18-axis-copy-table-formulas-2026-11-29)：tableForEdit在insert/copy实际影响原table且end+count超过Office上限时提前抛TABLE_AXIS_LIMIT，直接shared copy也校验新表目标。没有修改axis-command或cellshift/finalizer。新增14条契约，原26条copy预期保持，文件现40声明/运行0；保留原表格的范围、来源、meta/public/style及API历史/选区/事件，合法末行owned显隐继续通过其原独立候选路径。实际运行仍待统一验证。

两子任务冻结后的只读静态快照：累计工作树316文件、191段脚本、14份Vue模板、10份样式、2515处本地引用和1457个Markdown相对链接，错误0，transforms=0；74份Rust仅rustfmt只读语法读取通过。root本批四份mjs的node --check、声明计数和git diff空白检查通过，参考仓库仍干净，HistorySavepoint仅一处import。该快照在本段文档落盘前，不是本轮新增文件数，不外推到后续修改；没有加载业务模块，没有运行类型、OXC、Cargo、WASM、dev、浏览器、Office或性能。

该冻结点累计只读静态为282文件、169脚本、14模板、10样式、2319本地引用、1313相对链接和71份Rust语法，0错误；Rust模块路径另读151处无缺失，功能表65唯一ID。node --check及diff空白检查通过，OXC0。该快照包含在途设计和方向来源文件，但不覆盖本段之后继续改动，不是新增文件数或运行验收。

### 2026-11-29 水印、对象来源与下一打印批的共享续接

冻结结果：Sheets[水印模型/Ant/Canvas](SHEET-19-watermarks.md#sheet-19-watermark-2026-11-29)68声明，root[实例/Facade/保存/XLSX](SHEET-19-watermarks.md#sheet-19-29-common-05-instance-watermark-office-2026-11-29)49声明/53展开，运行均0。root配置有 startup user→text→image 优先级、storage三态与错误、BeforeCommand descriptor/参数/generation冻结、scope正确事件、公开/内部snapshot与示例host副本投影；不会把实例水印回写作者。导出复用实际Canvas tile，配置/PNG指纹及native OPC关系证明当前来源；异常拒绝旧配置。writer移动作者和decoded PNG所有权，一次写media、复用media hash；parser对同一不可变package路径只验一次PNG/指纹，并限制不同媒体累计64MiB。不声称零拷贝或已测性能。

Docs冻结第九至十一批：[完整对象尾片段均衡](DOC-03-columns-pagination.md#doc-03-07-12-14-22-continuous-object-balance-2026-11-29)、[完整来源行按后续异宽栏重测](DOC-03-columns-pagination.md#doc-03-06-12-14-22-table-source-row-reflow-2026-11-29)、[同实例水印Canvas层](DOC-20-21-watermark-print.md#doc-20-instance-watermark-canvas-2026-11-29)。十一批累计184声明/224展开、运行0。更早页表格在当前完整非跨span来源行边界可重放；已拆单行/跨span起点/跨页container、完整RTL/note/原生物理投影及运行仍继续。第十一批没有DocumentModel作者字段，其后第十二批正在追加，不能将旧冻结点解释为当前最终范围。

该水印冻结点常规Ribbon为Sheets73/Docs54（本地水印+1根/3子项；固定OSS无水印根），函数215/8类，65组未验收。测试、类型、前端构建、Cargo/WASM、OXC、dev、浏览器、Office、性能仍全部后置。中途393累计文件/250脚本/17模板/13样式/3035引用/1535相对链接与82 Rust只读语法通过，transforms=0；不是后续在途文件的最终检查。

后续继续原两子任务，当前边界与文件归属：

- Sheets转SHEET-28真实打印。它独占`domain/sheet-print.ts`、`features/sheet-print/*`、打印UI/Canvas/controller、`api/sheet-print-{commands,editors}.ts`及专项草稿。已落单一`WorkbookModel.printSettings`精确合同，公共Infinity只在maxRows/maxColumns转null，持久化32MiB/32层/100k节点，物理量CSSpx。root已接domain/model、model-utils（clone前normalize）、view省略/显式null、Workbook公共输入/快照、parser normalizer、候选更新；Rust WorkbookPayload.print_settings暂仅None占位，**原生XLSX页设置/打印区域/标题/页眉页脚及sheet身份重绑还未接，不能以字段存在声称Office保真**。
- root新增`features/sheet-protection/workbook-output-permissions.ts`及`tests/workbook-output-permissions.contract.test.js`9条未运行草稿。Studio提供独立当前用户print/export能力、host初始化、管理员operation、逐目标view检查与generation；与内容/编辑锁/历史分离。Facade扩展getOutputPermissions/setOutputPermissions，示例export capture及download执行export判断并冻结generation。这是前端授权缓存，不冒称持久身份/服务端ACL；后端仍遵从已有暂缓要求。root负责共享模型/API/native/总清单。
- 固定打印6 Workbook方法：`updatePrintConfig`、`updatePrintRenderConfig`、`print`、`openPrintDialog`、`closePrintDialog`、`saveScreenshotToClipboard`；另FRange.getScreenshot。`SHEET_PRINT_COMMANDS`与bind/clear editor、register函数由Sheets落盘，root待接内建注册、BeforeCommand/权限版本冻结与Facade。固定六事件为BeforeSheetPrintOpen/SheetPrintOpen（workbook/worksheet），BeforeSheetPrintConfirm/SheetPrintConfirmed、BeforeSheetPrintCanceled/SheetPrintCanceled（layoutConfig/renderConfig，Before可cancel）。新SheetPrintSettingsChanged另计。
- Docs第十二批继续作者水印：`domain/document-watermark.ts`的version1/rules（id、document/section/pages scope、behindText/inFrontOfText、复用SheetWatermarkModel），最多256规则、总16MiB。Docs独占新feature/命令核心/labels、UI/页面Canvas、原生Docx writer与新reader、专项草稿；root持有共享model、facade、OfficeStudio、parser Rust model/lib/parser和公共snapshot文件。root已接DocumentModel.watermark、OfficeDocumentSnapshotSource.watermark、公共snapshot读写与FDocument.getWatermark/setWatermark。新wrapper`api/document-watermark-commands.ts`已由Docs提供，root已排除generic枚举并调用registerDocumentWatermarkCommand，纳入globalCommand、严格Before/after参数/owner/revision/history/input generation/user冻结；aux/story光标走原事务保留。
- Docs将提供`api/document-watermark-editors.ts`的bind/request/clear及open operation；root待接FDocument.bindWatermarkEditor/openWatermarkEditor和dispose清理。Rust DocumentPayload.document_watermark目前None占位；待它提供`document_watermark.rs::restore`结果和`parser/documentWatermarks.ts`import helper后，由root接RawParserPayloadData.documentWatermark、native restore/warnings与TS归一化。reader须凭已证明projection身份去掉派生story对象，避免双画；editor customXML不得当用户数据重复保存。页范围native必须真实物理投影，不能只存sidecar。

本段只保存继续工作的真实状态，不是收缩打印或作者水印范围，不把在途字段/提示/prop计为完整能力。`HistorySavepoint`仍唯一import，`pnpm dev`仍依次build四WASM后启动；旧release零警告不能代表当前新增Rust。

## 2026-11-29 后续冻结与当前接线

前一段打印/作者水印的“None 占位、待接 register/Facade/reader”仅描述当时在途状态，已由后续真实链路替代：Sheets 打印已冻结，XLSX 原生 pageSetup/Print_Area/Titles/manual breaks/printerSettings/header VML 与 DrawingML 及资源、ID 重绑/结构依赖均已接；根 API/Before/权限和释放已接。主线打印草稿52条运行0，详见[原生打印](SHEET-28-printing.md#sheet-28-29-common-05-native-print-2026-11-29)。Canvas 对未知原生富页眉、variant及图片语义等仍未齐，保来源与诊断，不冒称打印外观等价。

Docs 第十二批作者水印、native投影、唯一 Duke parse 前核验和 detached 导出准备，以及专门打印命令/Facade/owner/权限检查已接，42声明/63展开运行0；具体物理页投影限制见[作者水印与打印](DOC-20-21-watermark-print.md#doc-20-21-22-author-watermark-print-2026-11-29)。第十三批[表格跨内容区与结构后代](DOC-06-tables.md#doc-06-13-22-table-host-facade-2026-11-29)已冻结，自有24/70，累计250/357运行0；主线另接7条shared host草稿，全部table mutation共用Before/DTO/input守卫。第十四批继续脚注/尾注/decoration和结构祖先真实几何，未提前记完成。

两子任务保持原身份：Sheets 推进形状188目录行/9组、Canvas/Ant、完整固定 Facade/public资源/SmartArt；Docs 继续真实内容区几何与原生对应。root持有共享中心、公共快照和native IO，已接[真实形状原生链路](SHEET-21-shapes-smartart.md#sheet-21-29-common-05-native-shapes-2026-11-29)。形状作者单一owner，clone前descriptor校验、root Worksheet3方法/独立对象API、固定shape+frame双资源、同worker几何投影、实际DrawingML/媒体/指纹恢复已落；完整group/SmartArt及未知原生解释等继续实现，不以JSON或sp冒充全能力。

冻结常规Ribbon仍Sheets74/Docs55（形状新增入口还在途），唯一函数215/8类，所有65组未验收。此前大批在途文件已进入新基线，当前diff较小不表示丢失；本续接未重置用户/子任务文件、未自行提交。测试、类型、前端构建、Rust/WASM、OXC、dev、浏览器、Office、性能仍后置，不外推旧四WASM零警告。

## 2026-11-29 形状首批冻结与原生组合续接

Sheets [作者形状首批](SHEET-21-shapes-smartart.md#sheet-21-shapes-2026-11-29)已冻结，自有40声明运行0；常驻根+2、context13，常规根现Sheets76/Docs55，picker188/9、preset187和唯一函数215/8类分别计数。原子任务已继续Canvas adjustment/endpoint/route handles、键盘/取消/单历史，并查SmartArt有序parameters/scope与supportsAddAfter；后续草稿尚未冻结，不算完成。主线共享Native47条包含新group数学/身份/资源5条，不与子任务重复计数。

Docs第十四批[宿主/祖先宽度](DOC-06-tables.md#doc-06-13-22-content-width-2026-11-29)已冻结13声明/32展开，累计263/389运行0。第十五批[形状](DOC-18-drawings.md#doc-18-shapes-2026-11-29)继续Canvas/Ant/DTO/公共资源和真实复制；其清点2常驻/context12仍在途，不能先增加Docs冻结根数。root已接FDocument3方法、bindShapeEditor、7领域/10UI command、Before参数/owner/history/input/editor身份及单文档/实例释放。复制helper缺少shape author/runId/connector/group已交Docs补业务上下文；原生import身份独立由root接。

主线[真实DOCX形状/原生组合](DOC-18-drawings.md#doc-18-22-common-05-native-shapes-2026-11-29)已接WPS/WPG、nested grpSp与正确nonvisual/connector标签、wp14百分比、媒体/Word文字链接、customXml当前证明和唯一Dukeparse前投影；同段同placement纯shape组写真实wpg，每成员原位置用空bookmark保留。外部改组按当前纯形状children/graph重建；unknown mixed容器保原继续适配。TS按真实body/story/note/decoration重绑；显式共用part产生独立owners/connectors/group，linkToPrevious继续共享原owner。原生source身份helper仅改身份，保geometry/paint/frame的变更差异，供复制复用。新增主线Docs27声明运行0，不冒称Office/Canvas等价或完整SmartArt已完成。

两子任务仍原身份，root继续共享/native边界。完整DiagramML、混合/跨段组、未知原生编辑、复杂文字/RTL、全部性能和65组验收仍未完成。没有运行测试、类型、前端构建、Cargo/WASM、OXC、dev或浏览器，没有外推旧四WASM零警告。中途新基线进入5b94bb4，root未自行提交或重置，静态审阅改用`--since d01253c`覆盖本轮已入基线的实际改动。

## 检查记录

默认运行验证继续后置。新增模型/命令/IO契约和浏览器测试均为未运行草稿；用户实际构建报错的WASM/OXC定向例外已在2026-11-29续批单列。以下旧快照仅记录只读语法、引用、源码路径、计数、文档链接与diff的实际范围，不以静态检查或构建成功提升功能验收状态。

本次已读取固定版 [Rectangle.equals](../../../univer/packages/core/src/shared/rectangle.ts) 对省略 `rangeType` 与 `RANGE_TYPE.NORMAL` 的等价处理；本地 [sheet-fill-gesture.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-fill-gesture.ts) 按同一语义修复提交后误取消。捕获生命周期同时区分子元素冒泡的释放与画布宿主实际失效；仅指针结束/宿主失活对应的 DOM 异常视为正常取消，其他异常继续传播。

两子任务交接后的最终静态快照共 57 份修改/新增文件（27 份生产、21 份草稿/夹具、9 份文档）。41 份代码/夹具的 41 段脚本、5 份 Vue 模板、1047 处本地 import/export 引用与 16 份 mjs 语法检查通过；仅读取语法和路径，没有导入或执行业务模块。9 份 Markdown 的 413 处本地链接、文本编码、冲突标记和新增文件空白检查通过，git diff 空白检查通过。该快照覆盖本批 DOC-04 扁平参数、末轮续拖与共享历史捕获修正；不替代后续改动的检查。参考仓库 HEAD 与固定提交相符，参考工作树干净。

生产改动文件按职责分组如下，详细行为和草稿见上表的专项记录：

- 共享初始化、默认尺寸与命令边界：[model.ts](../../packages/office-studio/src/domain/model.ts)、[model-utils.ts](../../packages/office-studio/src/api/model-utils.ts)、[office-studio.ts](../../packages/office-studio/src/api/office-studio.ts)、[document-editor-commands.ts](../../packages/office-studio/src/api/document-editor-commands.ts)、[document-toc-commands.ts](../../packages/office-studio/src/api/document-toc-commands.ts)、[index.ts](../../packages/office-studio/src/index.ts)、[workbookNormalizer.ts](../../packages/office-studio/src/parser/workbookNormalizer.ts)、[excelViewAdapter.ts](../../packages/office-studio/src/services/excelViewAdapter.ts)。
- Sheets：[ExcelWorkbench.vue](../../packages/office-studio/src/components/ExcelWorkbench.vue)、[SpreadsheetCanvas.vue](../../packages/office-studio/src/components/spreadsheet/SpreadsheetCanvas.vue)、[SheetDataPanel.vue](../../packages/office-studio/src/components/spreadsheet/SheetDataPanel.vue)、[sheet-ribbon.ts](../../packages/office-studio/src/components/spreadsheet/sheet-ribbon.ts)、[use-sheet-sort-filter.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-sort-filter.ts)、[sheet-auto-fill.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-auto-fill.ts)、[sheet-fill.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-fill.ts)、[sheet-fill-gesture.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-fill-gesture.ts)。
- Docs：[DocumentWorkbench.vue](../../packages/office-studio/src/components/DocumentWorkbench.vue)、[DocumentTableOfContentsDialog.vue](../../packages/office-studio/src/components/document/DocumentTableOfContentsDialog.vue)、[document-settings.ts](../../packages/office-studio/src/features/document/services/document-settings.ts)、[document-commands.ts](../../packages/office-studio/src/features/document/commands/document-commands.ts)、[content-control-editing.ts](../../packages/office-studio/src/features/document/services/content-control-editing.ts)、[document-toc-command.ts](../../packages/office-studio/src/features/document/toc/document-toc-command.ts)。
- Rust IO：[sheet_table_source.rs](../../crates/office-io-common/src/sheet_table_source.rs)、[table_sidecar.rs](../../crates/office-parser/src/table_sidecar.rs)、[xlsx.rs](../../crates/office-writer/src/xlsx.rs)、[xlsx_table.rs](../../crates/office-writer/src/xlsx_table.rs)、[xlsx_table_sort.rs](../../crates/office-writer/src/xlsx_table_sort.rs)。
