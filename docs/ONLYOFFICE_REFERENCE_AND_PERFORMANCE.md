# ONLYOFFICE 源码参考、复用与性能方案

2026-12-04 新增[XML导入批量链路](feature-evidence/SHEET-text-import-2026-12-04.md#xml-data-import-2026-12-04)：固定web-apps的DataTab/ImportFromXmlDialog、固定Cell SDK的Pmj/X9i/Omj，以及固定x2t的XMLReader2/XMLMap/XMLConverter2/ColumnNameController/XLSXTableController提供实际来源。C++结构与记录展开适配到项目内[xml_data.rs](../crates/office-parser/src/xml_data.rs)，使用现有namespace XML树、typed workbook DTO、Parser Worker及协议2，UI统一Ant。来源、修改、AGPL与附加归属已落盘到[NOTICE](../third_party/onlyoffice-xml-data/NOTICE)、[LICENSE](../third_party/onlyoffice-xml-data/LICENSE)、[ATTRIBUTION](../third_party/onlyoffice-xml-data/ATTRIBUTION)，工作台现有开源声明增加XML来源；未引入SDK/C++/Emscripten运行时或GUI资产。

XML新表和现有范围共用一次内容事务；复制为Worker一入transferable、JS→WASM非空字节一次，结果走serde控制DTO和Worker结构化消息；UI读取/字符串编码/模型复制另计，未称全链路零拷贝。结构/展开估算服从任务预算，取消通过终止解析owner，实测内存/长任务/Office差异与完整WASM审阅均后置。独立重复集合、namespace、混合文字、数字及上游同名列/日期识别的适配与缺口已记录，均未验收。

2026-12-04 前批[外部文本/CSV导入](feature-evidence/SHEET-text-import-2026-12-04.md)：固定web-apps的DataTab.js文件/URL回调和OpenDialog.js编码、范围、分隔与预览为入口依据，固定x2t的`core/OOXML/Binary/Sheets/Reader/CSVReader.cpp`为sep声明、引号、CR/LF及记录语义依据。该CSV批没有复制C++文件、SDK或Backbone资产，使用现有Rust分列状态机、Vue/Ant和工作簿事务适配，没有新增依赖。自动识别采用本地有界猜测，与SDK细节一致性仍未核实；XML新表续接状态以上段为准。

同轮[Docs注释模式回退与尾页收尾](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-note-mode-replay-2026-12-04)继续使用已记录Word SDK行为；[数据工具WASM边界](feature-evidence/COMMON-11-wasm-performance.md#data-tools-wasm-owner-2026-12-04)是本项目平台纠错，不称为移植x2t迷你图内核。所有草稿、真实Office互操作与性能验证后置，未宣称性能提高。

2026-12-04 续接[规划求解](feature-evidence/SHEET-solver-2026-12-04.md)：固定 web-apps 的四个 Solver 窗口及 Cell SDK `u.$e/Mmd/sDk/tDk/ld`、`e.YUj/g7j` 为行为证据；本地独立实现 Rust 两阶段 simplex 和已有公式引擎试算，没有复制 SDK 或新增第三方运行依赖。原生参数复用 `solver_*` 隐藏局部名称和现有 writer/parser。SDK 枢轴与本地 Bland 规则、作者暂写与候选提交、限额/关闭参数等差异如实登记；无性能结论。

同批补[Solver结构证明](feature-evidence/SHEET-solver-2026-12-04.md#solver-affinity-2026-12-04)及[数据验证选区/相同设置批量编辑](feature-evidence/SHEET-13-validation-rules.md#sheet-13-onlyoffice-selection-batch-2026-12-04)。后者核对Cell SDK `adf/yva/Tbk/isEqual/TOk/HLf` 和窗口32/255输入长度；复用本地模型/命令/Worker，不复制SDK，实现差异与未验收项落在专题。

Docs [超页故事纯试排](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-note-story-preview-2026-12-04)接入候选行底与相同分隔装饰状态机；此前“纯预览待实现”是历史状态，未知目的帧/已提交片段/动态容量联合回溯仍待完成。

更新：2026-12-04。本文记录实际读取的源码、可采用的实现及性能验证方案。功能目标与现有功能纠错台账见 [ONLYOFFICE 功能对照](ONLYOFFICE_FEATURE_PARITY.md)；执行和扩展契约见 [项目标准](../PROJECT_EXECUTION_STANDARD.md#office-extension-contract)。

## 1. 最新目标与本次研究边界

在保持 Univer v1.6.0 的灵活性、可配置性、插件/Facade/命令扩展能力的前提下，实现 ONLYOFFICE 的办公功能。Univer Sheets / Docs 及全部 Pro 的原有目标继续保留；ONLYOFFICE 中对应能力用于补全缺失功能、纠正已有功能和改善性能。界面可替换控件全部使用 Vue / `antdv-next`，内容继续使用本项目 Canvas / WebGPU / Canvas2D 与 Rust/WASM 架构。

用户已授权采用参考仓库中的实际实现，包括本项目未完成的对应功能；合适的纯算法、数据结构、格式适配和测试设计可以直接复用，不要求全部重写。复用时记录精确提交、文件、修改和许可证；涉及上游 UI、全局引擎或版本耦合的代码按本项目边界适配。`antdv-next` 替换覆盖菜单、表单、弹层、批注、内容控件、输入及 Canvas 覆盖层。

初次研究阶段完成了克隆和静态源码对照。2026-12-04 续接后，主任务推进 Sheets、共享边界和全部 WASM 核查，沿用一个 Docs 子任务；已开始生产修改。未安装参考项目依赖、运行其构建、启动演示或执行性能测试，源码机制与真实运行性能分别记录，所有新实现仍未验收。

Univer 后续复用已落盘的功能/入口/API/实现记录，保留灵活配置、定制化和插件契约，不再重复通读或全量清点其源码；只有明确的记录缺口或兼容冲突才定点补证。接下来对照重点为这三个参考仓库与本项目现有代码。

## 2. 仓库、版本与实际职责

三个仓库已拉取到 `E:\rust_test`，使用 `git clone --filter=blob:none --single-branch`，未初始化额外子模块。本次 `git ls-files '*AGENTS.md'` 未发现仓库内的 AGENTS 文件。

| 本地目录 | 分支及固定提交 | 已核实职责 |
| --- | --- | --- |
| `E:\rust_test\web-apps` | master，`f79972a400c3a696490094961772d1f86fac1b82`，2026-10-15 | ONLYOFFICE 工作台、控制器、菜单、状态和 SDK 调用；提交说明合入 release/v10.0.0 |
| `E:\rust_test\onlyoffice-x2t-wasm` | main，`17bd0351dd86be42e98382086938e18969a4e7ab`，2026-11-03 | 带修改的 C++ core、x2t 转换及 Emscripten 构建；不是 Vue 工作台或交互编辑内核 |
| `E:\rust_test\onlyoffice-web-comp` | main，`99dbe255893b82fba46b82b337c571eb7d41f668`，2026-07-31 | 静态 SDK 集成、iframe/本地协议桥、x2t Worker、字体和资源加载、保存导出及多实例管理 |

三者不是同一套版本：`web-apps` 固定提交对应 10.0 开发来源；web-comp 默认资源目录为 `9.4.0-develop`，实际 `sdkjs/cell/sdk-all.js` 文件头是 **9.4.0 build 129**；CryptPad Dockerfile 固定 Emscripten **4.0.11**、build_tools **v9.3.0.140**，还使用 Euro-Office **v9.3.2** 镜像。不能把三个版本的私有 API、枚举或 Editor.bin 当成已证明兼容。

`web-apps/Readme.md` 明确它是前端。真正的排版、公式、选区绘制等很多实现位于 SDK 引擎；web-comp 包含生成后的 `sdkjs/{word,cell}/sdk-all.js`，但这不等于 `web-apps` 含有全部引擎源码。本轮从可读控制器追踪到 SDK 调用；未展开的压缩引擎算法、商业专属实现及真实效果保留待核实。

## 3. 已读取的功能实现与落点

以下 `src/…` 均指本项目 `packages/office-studio/src/…`，来源编号链接固定到本次提交。

| 采用点 | 实际源码证据 | 本项目采用方式 |
| --- | --- | --- |
| 多原因禁用 | [W-lock] 的 `Common.Utils.lockControls` 用 `keepState` 保存多个原因，清除一个原因不误解锁其他原因 | 统一命令能力返回原因集合；Ribbon、菜单、快捷键和 Facade 共用，配置不能绕过权限 |
| 选区驱动格式状态 | [W-sheet-toolbar] `onApiSelectionChanged` 对比 `_state.fontsize` 后更新控件；还区分对象、表、透视及受保护选区 | 对现有 `sheet-ribbon.ts` 与 menu registry 逐入口核对混合值和失效条件；派生状态不单独写内容历史 |
| 编辑会话状态 | [W-cell] `onApiEditCell`、`onApiSelectionChanged`；工具栏区分文本/公式/编辑结束并暂停相关快捷键 | 复用现有逻辑输入会话与 IME 守卫，补组合状态矩阵，不能只复制布尔 `disabled` |
| 合并的数据丢失确认 | [W-sheet-toolbar] `onMergeCellsMenu` 先查 `asc_mergeCellsDataLost`，取消时恢复按钮状态 | 本项目已有确认计划和单次提交，继续比较覆盖单元格、富文本及取消/重入，不重复实现 |
| 排序的连续区域决策 | 同文件 `onSortTypeCallback` 调用 `asc_sortCellsRangeExpand`，处理扩展、仅当前区域、取消和锁定分支 | 复用现有数据区域算法，补普通排序入口的决策流程；明确表格和切片器排序不是同一目标 |
| 文本分列向导 | [W-data] `onTextToColumn` / `onTextToColumnCallback`：选区能力、真实预览、参数确认后 `asc_TextToColumns` | 接入现有分列叶子算法及命令，Ant Form/Modal 预览；大型输出走版本化 Worker 计划 |
| 表格/图表上下文 | [W-chart] 对组合图、多个图表混合值及 style/type 变化分别更新预览；[W-pivot] 区分创建、刷新、字段计算、展开/折叠 | 完善现有 charts/pivot 的上下文状态、批量属性及懒预览；不能按控件数量判断语义相同 |
| Docs 对象及 story 能力 | [W-doc-toolbar] `onApiFocusObject` 区分段落、页眉、图片、公式、表格、脚注和解锁范围 | 映射本项目 story/对象/控件/范围能力；不复制 SDK 私有对象类型作为领域模型 |
| 页眉页脚及字段 | [W-header] 包括页码属性、总页数、日期时间、复杂域和退出编辑；有独立焦点/锁事件 | 对照现有 section/story/field 服务、分页和保存链路，逐项验证所有者与逻辑页码 |
| 文档保护及表单 | [W-protect] 区分编辑限制和密码保护；[W-forms] 有表单导航、必填状态及长操作事件 | 本地与服务端权限交集共用；表单属性/值/导航/锁分别核对，密码问题不能靠禁用入口结束 |
| 修订与评论 | [W-review] 有修订显示模式、当前/全部接受拒绝、定位及权限事件；web-comp 将 SDK 状态封装为 API | 对照本项目评论、比较、历史和修订语义，不能把评论或版本比较当成完整 Track Changes |
| 保存与导出排队 | [C-server] `captureCurrentDocument` 等待 `savingDone`，超时/替代后拒绝旧请求；[C-manager] 仅 dirty 时捕获 | 参考生命周期和保存串行决策，继续使用本项目明确 unit/revision 的快照、资源和写出协议 |

这些是已查到的具体设计和调用链，不代表上游全部功能已经清点，也不代表本项目对应能力已验收。

## 4. 转换、WASM 与加载性能

### 4.1 可参考的实际机制

| 机制 | 实际来源 | 本项目当前情况与采用要求 |
| --- | --- | --- |
| 重转换放在 Worker | [C-proxy] 的 `X2tConverter`，与 [C-worker] 的 `ensureInit/convert` | 已有 parser/export/compute/pagination Worker，保留并扩展；不能写成“尚无 Worker” |
| 初始化 Promise 复用 | x2t 主代理和 Worker 均保存初始化 Promise；[C-bootstrap] 按 API URL 复用初始化 | 本项目 `parser.worker.ts` 已缓存 loading、失败后可重试；研究缓存键、重建频率和跨域资源，不重做现有路径 |
| JS 与 WASM 并行加载 | [C-worker] `initX2t` 使用 `Promise.all` | 仅在独立依赖成立时采用；本项目 wasm-bindgen 加载不能改成执行任意脚本文本 |
| Brotli 资源兼容 | [C-assets] 检查 WASM/JS 内容，探测 `DecompressionStream('br')`，必要时动态加载 JS 解码 | 先规范服务器 Content-Encoding / MIME / 缓存；确有裸 `.br` 部署需求时按版本清单增加适配，禁止所有异常都尝试解压 |
| 字体按需求准备 | PDF 目标才调用 `loadX2tPdfFonts`；字体结果及进行中的 Promise 按目录缓存 | 本项目已有带 SHA-256、TTC 字面、预算和 owner 的 DocumentFontRegistry；评估按实际字族/字形准备，保持编辑/打印/写出一致 |
| 实例和监听释放 | [C-manager] `destroy` 清理定时器、桥、Connector、编辑器、评论/修订和本地 server | 对照本项目 unit/plugin/Worker/GPU/font lease 的释放；局部 UI 卸载不应意外销毁其他文档共享资源 |
| 构建与传输体积 | [X-build] 使用 `-Os`、Closure、Brotli；导出 `ccall,FS` 与 `_main1` | 这是体积策略，不能据此断言计算更快；Rust release/LTO/优化级别用同数据集比较 |
| WASM 可增长内存 | [X-build] `ALLOW_MEMORY_GROWTH`、128 KB stack；DEV_MODE 才设 400 MB 初始内存 | grow 不是内存预算；本项目继续执行所有权/lease/epoch/复制计量，不套用 Emscripten 参数 |
| 分块主线程预览 | web-comp 自带的 9.4 `sdkjs/cell/sdk-all.js:9–12` 可见 `AscCommon.gcb` 按约 20 ms 工作片与 timer 推进表格样式预览 | 仅证明该预览路径有分块；本项目预览优先可取消 Worker/惰性请求，不把 20 ms 机械作为所有交互预算 |

### 4.2 必须保留的复制账本

web-comp 实际路径如下，不能称为端到端零拷贝：

```mermaid
flowchart LR
  A[调用者 ArrayBuffer] -->|slice：输入复制| B[独立输入]
  B -->|transfer：所有权移交| C[Worker]
  C -->|FS.writeFile| D[Emscripten 文件系统和转换内存]
  D -->|FS.readFile：独立结果| E[输出 TypedArray]
  E -->|transfer| F[主线程结果]
```

[C-proxy] 还对 media/fonts/themes 做 `slice`，这些对象没有全部加入入站 transfer list；[C-worker] 返回 transfer list 包含 output/media，但不包含 themes。文件系统、WASM 和 JS 内部复制应单列，不能从 `postMessage(..., transfer)` 推断其他边界也无复制。

本项目 `parser.worker.ts` 已记录入站一次 transfer、WASM inputCopies 和结构化结果消息；结构化模型返回仍有结构化克隆成本。`export.worker.ts` 和 `office-wasm-bridge` 的结果 owner/独立 copy/transfer 继续按 [内存契约](RENDERING_AND_COMPUTE_STANDARD.md#wasm-platform-contract)审阅，不为了对齐参考项目改回全量 JSON 或逐格调用。

### 4.3 参考实现中不应原样继承的行为

| 已核实源码情况 | 对采用方案的约束 |
| --- | --- |
| [C-worker] 所有任务共用 `/working/params.xml`、fonts/media/themes；`onmessage` 是 async，转换前后存在 await，清理用 `setTimeout` | 单个 Worker 的任务须串行，或每任务独立目录及同步 finally 清理；不能因 JS 单线程就断言无交错风险 |
| 同文件 `ccall` 捕获异常后继续尝试读输出，没有以返回码完成全部失败判断；失败路径没有统一 finally 清理 | 本项目以稳定错误码和原子发布为准，失败/取消释放所有资源；不以“读到文件”代替转换成功 |
| 同文件将输入媒体名匹配 `.emf/.svg/.webp` 的内容换为透明 PNG | 不用于完整保真路径；保留原资源并补真实解码/转换，不能静默替换图片 |
| 主代理没有任务级 AbortSignal、超时和 unit/baseRevision；`init` resolve 只表示 Worker 创建 | 本项目保留现有取消、预算、版本匹配及真实 WASM ready 状态，不能降低协议 |
| [X-main] 为 WASM 注释掉原生 `limit_memory` 调用；[X-build] 允许内存增长 | 需要外层输入/展开/峰值预算和 terminate/recreate，不能假设 C++ 原有进程限制仍生效 |
| [C-manager] 为某些只读导出临时恢复 SDK 编辑权限 | 本项目导出从权限允许的稳定快照读取，不临时授予写权限 |
| [C-server] 明确为 Mock 协作服务，配合 iframe 的本地 HTTP/socket 桥 | 可研究离线适配；多人协作继续使用本项目真实确认日志/持久化服务，Mock 不能算完成协作 |
| [C-assets] PDF 字体缓存比较 root，未完整编码 origin/内容版本；全局 converter 由多实例共享 | 新缓存键包括来源、内容版本、协议和 owner；共享取消/失败不能污染其他文档 |

上表是静态可见的行为或风险；没有执行并发/故障复现，不将风险表述为已经观测到的线上故障。

## 5. 复用分级与工程边界

| 类型 | 本轮结论 | 接入要求 |
| --- | --- | --- |
| 可直接复用的实现 | 独立算法/数据结构、格式读写子模块、输入校验、测试样本与用例设计，逐文件确认依赖后可采用 | 保留通知和来源；补本项目模型/命令/预算/取消契约；不能把“可复用”记为“已接入” |
| 需适配的控制器和服务 | 工具栏状态、数据向导、字段/表单、保存调度、资源缓存、多实例管理 | 上游 Backbone/jQuery/Common.UI/React 视图改为 Vue/antdv-next；独立服务通过现有注入/注册边界暴露 |
| C++/x2t 引擎部分 | 可研究并移植有用算法、格式适配；确需原实现时封装清晰可选计算域 | Office 默认读写继续复用项目内链路；不引入第二份权威编辑模型、Editor.bin 历史或强制 SDK 工作台 |
| 可观察契约 | 未公开的专属功能、压缩引擎未展开的具体行为、SDK 私有 API | 继续查公开规格、类型/样本和可访问演示，独立实现；不因源码不可得删除目标 |

### C++ 转 Rust 的直接移植路径

用户明确授权适合的 C++ 功能直接转为 Rust，不要求先重新设计另一套算法，也不要求以 C++/Emscripten 整体运行时接入。`core/X2tConverter/src/ASCConverters.cpp` 的路由以及 `src/lib/{docx,xlsx,csv,common}.h` 可作为格式行为/调用关系的入口，再定位到实际实现；不能仅翻译路由函数就算完整格式能力。

| 原实现职责 | 本项目 Rust 落点 | 等价性要求 |
| --- | --- | --- |
| 格式识别、二进制/XML 读取、导入字段映射 | `crates/office-parser`，按现有 duke-pages/rxls 适配扩展 | 字节序/字符编码、整数边界、缺省/错误、未知字段与原始来源不丢失 |
| OOXML/二进制写出、关系/媒体/主题与格式转换 | `crates/office-writer`、`crates/office-io-common` | 原生 part/relationship/身份、格式默认和往返保真；复用已有资源 authority |
| 排序筛选、公式/统计、数据变换、布局热点 | `crates/office-compute` 或现有职责匹配的纯 Rust 模块 | 相同输入/输出、稳定性、数值/错误/locale 语义；不另建冲突引擎 |
| 文件系统/平台调用、异步与内存桥 | `crates/office-wasm-bridge` 及既有 Worker 适配 | 领域不依赖 DOM，buffer 所有权/lease/取消/预算明确；不机械复刻 `/working` 全局文件系统 |

每项记录原提交/文件/符号、依赖闭包、移植文件、行为差异和原样本；遵循 [.agent/AGENTS.md](../.agent/AGENTS.md) 的 Rust 规范。C++ 指针/全局变量不能逐字转成无界 unsafe 或全局可变状态；保留算法语义，用 Rust 所有权和显式上下文承载。可测试逻辑补有意义的等价草稿，统一阶段再执行 Rust、真实 WASM、Office 往返与同数据集性能对照。语言迁移本身不是性能达标证据。

初次研究阶段没有复制 ONLYOFFICE 源码、SDK 资源或字体。2026-12-04 实现续接已移植下文 CSV 分隔符声明分支；未新增 SDK、字体或运行时依赖。后续采用在已有授权内按实际许可证和可复查来源完成。

许可证来源已实读：web-apps [LICENSE][W-license] 为 AGPLv3 并含通知、修改说明、界面 Legal Notices、商标及非代码 CC BY-SA 条款；CryptPad `core/LICENSE.txt`、源码头和 [ATTRIBUTION][X-attribution] 需一并保留；web-comp 根 [LICENSE][C-license] 为 AGPLv3。web-comp 提取脚本默认镜像为 `onlyoffice/documentserver-de:9.4.0`，Developer Edition Connector 和随包 SDK/字体的具体使用权不能仅由封装仓库根 LICENSE 推定。直接采用的文件单独记录许可证和来源，现有图标及 UI 仍按本项目约定实现。

## 6. 后续实施顺序与性能验收

先依据 [现有功能差异台账](ONLYOFFICE_FEATURE_PARITY.md#existing-feature-review)修正确认的入口/语义缺口，再按功能目录从上到下、从左到右补齐 ONLYOFFICE 行为，同时完成插件化和配置暴露。已有有效能力复用，性能改动先保留原语义与保真，再在统一验证时评估收益。

| 场景和数据集建议 | 需要比较的路径 | 必须记录的指标 |
| --- | --- | --- |
| 同一 XLSX：1 万 / 10 万 / 100 万存储格，分别稀疏/密集/合并/公式/复杂样式 | 冷/热导入、归一化、首次可编辑、导出重开 | 总耗时、分阶段、长任务、JS/WASM 峰值、transfer/clone/serde/解压字节 |
| 同一 100 / 500 / 1000 页 DOCX，含跨页表、notes、fields、图片和中英混排 | 字体准备、首屏、单字编辑的增量排版、打印/PDF | P50/P95 输入与帧耗时、页重排数、字体/GPU 内存、保真差异 |
| 同一选区/滚动/冻结/缩放脚本，DPR 1 / 1.25 / 2 | WebGPU 与 Canvas2D、静态内容与动态覆盖层 | 帧时间、掉帧、无操作时 RAF、绘制命令重建和 GPU 上传次数/字节 |
| 同一分列/排序/筛选/公式/透视数据 | TypeScript 小任务与 Worker/Rust/WASM，计入启动和传输 | 端到端耗时、取消延迟、过期结果拒绝、峰值与复制账本 |
| 同一字体资源、WASM 版本、网络限速与重复开关文档脚本 | 缓存关闭/启用、按需字体/预热、资源加载失败后重试 | 下载/解压/编译时间、命中率、驻留内存、释放后残留、版本隔离 |
| 同一双客户端断网/重连/重启脚本 | 服务确认、冲突重基、评论与版本恢复 | 确认延迟、重复提交、数据一致性、重放耗时和内存 |

数据规模是待建立的基准矩阵，不是现有达标承诺。每次对比记录 CPU/RAM、系统、浏览器、backend、提交、release 参数、样本 hash、冷热运行和重复次数；不能通过漏画、替换媒体、降低公式精度或减少功能换取“加速”。测试、构建、浏览器与基准按用户要求后置，当前性能均未验收。

## 7. 固定来源索引

[W-sheet-toolbar]: https://github.com/ONLYOFFICE/web-apps/blob/f79972a400c3a696490094961772d1f86fac1b82/apps/spreadsheeteditor/main/app/controller/Toolbar.js
[W-lock]: https://github.com/ONLYOFFICE/web-apps/blob/f79972a400c3a696490094961772d1f86fac1b82/apps/common/main/lib/util/utils.js#L1160
[W-cell]: https://github.com/ONLYOFFICE/web-apps/blob/f79972a400c3a696490094961772d1f86fac1b82/apps/spreadsheeteditor/main/app/controller/CellEditor.js#L145
[W-data]: https://github.com/ONLYOFFICE/web-apps/blob/f79972a400c3a696490094961772d1f86fac1b82/apps/spreadsheeteditor/main/app/controller/DataTab.js#L203
[W-chart]: https://github.com/ONLYOFFICE/web-apps/blob/f79972a400c3a696490094961772d1f86fac1b82/apps/spreadsheeteditor/main/app/controller/ChartTab.js#L173
[W-pivot]: https://github.com/ONLYOFFICE/web-apps/blob/f79972a400c3a696490094961772d1f86fac1b82/apps/spreadsheeteditor/main/app/controller/PivotTable.js
[W-doc-toolbar]: https://github.com/ONLYOFFICE/web-apps/blob/f79972a400c3a696490094961772d1f86fac1b82/apps/documenteditor/main/app/controller/Toolbar.js#L809
[W-header]: https://github.com/ONLYOFFICE/web-apps/blob/f79972a400c3a696490094961772d1f86fac1b82/apps/documenteditor/main/app/controller/HeaderFooterTab.js
[W-protect]: https://github.com/ONLYOFFICE/web-apps/blob/f79972a400c3a696490094961772d1f86fac1b82/apps/documenteditor/main/app/controller/DocProtection.js
[W-forms]: https://github.com/ONLYOFFICE/web-apps/blob/f79972a400c3a696490094961772d1f86fac1b82/apps/documenteditor/main/app/controller/FormsTab.js
[W-review]: https://github.com/ONLYOFFICE/web-apps/blob/f79972a400c3a696490094961772d1f86fac1b82/apps/common/main/lib/controller/ReviewChanges.js
[W-license]: https://github.com/ONLYOFFICE/web-apps/blob/f79972a400c3a696490094961772d1f86fac1b82/LICENSE
[X-build]: https://github.com/cryptpad/onlyoffice-x2t-wasm/blob/17bd0351dd86be42e98382086938e18969a4e7ab/Dockerfile#L663
[X-main]: https://github.com/cryptpad/onlyoffice-x2t-wasm/blob/17bd0351dd86be42e98382086938e18969a4e7ab/core/X2tConverter/src/main.cpp#L92
[X-attribution]: https://github.com/cryptpad/onlyoffice-x2t-wasm/blob/17bd0351dd86be42e98382086938e18969a4e7ab/ATTRIBUTION
[C-proxy]: https://github.com/electroluxcode/onlyoffice-web-comp/blob/99dbe255893b82fba46b82b337c571eb7d41f668/src/components/onlyoffice-web-comp/internal/editor/x2t.ts
[C-worker]: https://github.com/electroluxcode/onlyoffice-web-comp/blob/99dbe255893b82fba46b82b337c571eb7d41f668/src/components/onlyoffice-web-comp/internal/editor/x2t.worker.ts#L454
[C-assets]: https://github.com/electroluxcode/onlyoffice-web-comp/blob/99dbe255893b82fba46b82b337c571eb7d41f668/src/components/onlyoffice-web-comp/internal/editor/x2t-assets.ts
[C-bootstrap]: https://github.com/electroluxcode/onlyoffice-web-comp/blob/99dbe255893b82fba46b82b337c571eb7d41f668/src/components/onlyoffice-web-comp/util/initialize.ts
[C-manager]: https://github.com/electroluxcode/onlyoffice-web-comp/blob/99dbe255893b82fba46b82b337c571eb7d41f668/src/components/onlyoffice-web-comp/core/editor-manager.ts
[C-server]: https://github.com/electroluxcode/onlyoffice-web-comp/blob/99dbe255893b82fba46b82b337c571eb7d41f668/src/components/onlyoffice-web-comp/internal/editor/server.ts#L1289
[C-license]: https://github.com/electroluxcode/onlyoffice-web-comp/blob/99dbe255893b82fba46b82b337c571eb7d41f668/LICENSE


<a id="onlyoffice-csv-separator-rust-2026-12-04"></a>
## 已采用：CSV 分隔符声明的 C++ 到 Rust 移植

2026-12-04，**已实现未验收**。来源 `onlyoffice-x2t-wasm@17bd0351dd86be42e98382086938e18969a4e7ab` 的 `core/OOXML/Binary/Sheets/Reader/CSVReader.cpp:284–305`，符号 `CSVReader::Impl::Read`。移植 CSV 首行 `sep=<separator>` 识别与跳过声明的分支；移除文件读取、wchar_t 平台表示、OOXML workbook 和 locale 依赖，保留分隔符声明语义。

Rust 实现 [separator_directive.rs](../crates/office-io-common/src/delimited/separator_directive.rs)借用输入后缀，使用 Unicode scalar，避免依赖 UTF-16 代理项表示。`office-io-common::delimited::read` 在 UTF-8/BOM/UTF-16 解码后调用；`office-parser::delimited`、通用 Office/Excel 解析 API 和 parser WASM/Worker 自动获得该能力。显式 TSV 继续使用 Tab。writer 将首格以 `sep=` 开头的作者文本加引号，避免重开误判声明。

明确适配差异：声明必须占满首行，普通 `sep=;notes` 不吞内容；支持仅含声明的短文件；只消耗一组 CRLF 或一个 LF/CR，不吞下一空行；拒绝双引号、NUL、CR、LF 作为声明分隔符。字段引用、错误与数量预算继续由既有 CSV 语法处理。这是指定分支的移植，不能据此宣称完整 x2t 格式能力已覆盖。

来源与许可：[NOTICE](../third_party/onlyoffice-csv-separator/NOTICE)、原文 [LICENSE](../third_party/onlyoffice-csv-separator/LICENSE)、原文 [ATTRIBUTION](../third_party/onlyoffice-csv-separator/ATTRIBUTION)。Rust 文件保留上游完整头部并标明修改。工作台设置增加开源声明入口，使用继承 ConfigProvider 的 Ant Modal/Collapse 展示来源、修改、归属及许可证。未复制 GUI 资产，未引入 SDK 或 Emscripten 运行时。

测试草稿覆盖 reader 的借用后缀、分号/Tab/emoji、CRLF/LF/CR、UTF-8 BOM、UTF-16，parser 的数字、引用和空字段，writer 的同形文本往返，以及显式 TSV 不受声明影响。[生产浏览器草稿](../tests/browser/production-office-io.spec.ts)覆盖 CSV 经真实 parser WASM 导入、编辑、保存 XLSX 和重开，以及开源声明可见性。仅补草稿，尚未执行测试、构建、Office 往返或性能基准。

## 删除重复项的行为适配

2026-12-04 按固定 web-apps 的 `DataTab.js` / `RemoveDuplicatesDialog.js` 和 web-comp 缓存 9.4.0 build129 Cell SDK `Dbk/vSk/AXe/hyf` 核对扩展选区、格式化文本比较、保留首次、稳定压缩、表格收缩和标题建议。生产实现见[去重证据](feature-evidence/SHEET-11-12-filter-sort.md#onlyoffice-remove-duplicates-2026-12-04)。这些 SDK 符号用于行为证据，未直接复制 embedded SDK 代码；采用本项目现有格式化/引用/历史/权限服务以及独立 Rust 去重内核，无新增 SDK、字体、C++ 或 Emscripten 运行依赖。

依赖为既有 Rust std/serde/office-wasm-bridge 和 Worker 控制协议；UI 用 Vue/antdv-next。与上游普通对象分桶不同，本地用 Map 文本字典和 Rust 碰撞复核，避免作者文本成为对象属性。所有必要 JS→WASM 与 WASM→独立结果复制计量，未称全链路零拷贝；性能及复杂资源互操作仍未验收。

## 冻结拖拽和段落分页的行为适配

2026-12-04 从固定 Cell SDK 追踪 `rdj/nYj/elj/qHb` 冻结链，本地接入 Canvas 标题区命中、主题化预览、绝对冻结边界及统一命令/历史。没有直接复制 embedded SDK 或 GUI 资产；完整来源、接口和未核实差异见[轴交互证据](feature-evidence/SHEET-02-selection-editing.md#sheet-axis-onlyoffice-2026-12-04)。Univer 非零冻结起点 API 继续保留；SDK活动格相关吸附与本地最近边界规则的差异仍待核实。

Docs 从 Word SDK 段落间距/分页分支核对 auto/contextual 和物理帧起因，改动本地同一布局链；详见[间距证据](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-contextual-auto-spacing-2026-12-04)及[页首栏首证据](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-physical-frame-spacing-2026-12-04)。同样以行为独立适配，保留源物理间距与样式身份，Rust解析/写出复用现有 duke-pages 和 OOXML overlay。尚无真实Office/浏览器验收或性能结论。

兼容模式续接：Word SDK settings构造和 `SSc/iS/ZD`确认缺省12及≤14的段前分页间距例外，`RG/XG/vs`确认正文/单元格的分页规则不同；详见[兼容与cell证据](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-compatibility-cell-pagination-2026-12-04)。x2t固定提交的 `core/OOXML/DocxFormat/Settings/Settings.cpp:550`提供原生compatibilityMode属性识别依据；未复制该C++或SDK代码。本地新增共享 [document_compatibility.rs](../crates/office-io-common/src/document_compatibility.rs)，依赖既有serde、受限namespace XML树及Duke的 `package::related_document_part`，不重复打开整个Office包。

读取发生在原生水印/页流作者来源恢复后，保存完整 `w:compat` 子树和mode；Strict命名空间转换为本项目输出使用的Transitional，未知兼容选项和扩展内容继续保留。前端唯一拥有者为 `metadata.documentCompatibility`，不在metadata.source再存一份；公开officeStudio.metadata保存、版本/值校验与布局共用该对象，index导出查询/归一化和类型。writer按mode覆盖原节点并保留其他属性，显式无mode不升级；已有多栏尾注物理投影仍可按证明临时使用15并保存逆变换，未机械覆盖该机制。全部兼容开关效果、DOC二进制转换来源及真实Office行为仍待核实；共享IO3个、parser2个、前端3个契约草稿，以及已有尾注页流专题新增1个“物理15→作者14恢复后解析”草稿均未运行。

后续Word SDK尾孤行条件及前行多range例外用于核对本地[障碍分页](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-obstacle-pagination-2026-12-04)；布局复用原有物理行和浮动对象几何，目的栏/页按[异宽尾孤行](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-destination-widow-2026-12-04)重新测量原文后缀。没有复制SDK实现；后续接入[普通注释/分栏目的帧纯预览](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-host-frame-preview-2026-12-04)、[动态尾注超页装饰切换](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-dynamic-note-decoration-2026-12-04)和[未知自定义脚注实际帧切换](feature-evidence/DOC-02-paragraph-formatting.md#doc-02-custom-footnote-story-2026-12-04)，不重放外部页提交；超页状态机纯预览和已提交前文/动态容量联合回溯仍为具体缺口。对应布局草稿均未运行。

同轮WASM全域核查新增[PDF UTF-8标题与双输入预算](feature-evidence/COMMON-11-wasm-performance.md#pdf-wasm-input-budget-2026-12-04)和[范围游标/透视边界纠错](feature-evidence/COMMON-11-wasm-performance.md#range-pivot-wasm-preflight-2026-12-04)。这些改动修复本项目平台实现，不是移植x2t的PDF渲染器或SDK聚合引擎；沿用既有Rust/Worker内核、原生页流和受控buffer，没有新增第三方运行依赖。复制计量与草稿同步更新，未声明性能改善或全库审阅完成。

## 单变量求解的行为适配与 Worker 入口纠错

2026-12-04 核对 `web-apps` 固定提交的 `DataTab.js`、`GoalSeekDlg.js`、`GoalSeekStatusDlg.js`，以及上述固定 embedded Cell SDK 的 `f.tj/msk/pause/resume/step`，补[单变量求解](feature-evidence/SHEET-goal-seek-2026-12-04.md)。默认容差 1e-4、100 次，探针/扩大/转向/细化、暂停和接受语义由上述实际行为解释；嵌入 SDK 按其原许可证作为对照证据，未复制实现或资产，无新的第三方分发文件。依赖为现有 Rust std/serde/office-wasm-bridge、公式引擎及 Vue/antdv-next；新 Rust owner 只负责数值试值，主模型/公式/权限/历史保持单一。

适配保留本项目有界状态、显式取消、原子候选提交和非有限值错误；与 SDK 临时改工作表、70 ms 定时器、逐次计数不同，完整差异见证据。并修正本地分列/去重生产 Worker 白名单漏项和结果 DTO 消息计数。这些均未运行验收，尚未生成新的 WASM 或执行性能对照。

继续审阅本地 WASM 时发现 Bidi/塑形的 UTF-16 私有复制入口绕过共享 buffer、缩容越界视图及受控 allocator，已[统一到平台适配](feature-evidence/COMMON-11-wasm-performance.md#utf16-wasm-owner-2026-12-04)。原码元、算法和公式外部协议不变，只有实际输入 owner 改为 RetainedBuffer；尚无性能或浏览器实测结论。
