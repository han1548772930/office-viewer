# 2026-12-03 完整工作台统一验证

固定参考：Univer v1.6.0 / `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。

范围继续为 COMMON 12、Sheets 30、Docs 23 共 65 组，包含全部 Pro。
本记录续接已有实现、入口清点、修改和测试草稿；局部通过不提升整组验收状态。

## 2026-12-04 恢复批量实现，统一验证后置

按用户最新指令，当前继续完整功能对齐并保留 Sheets / Docs 两个子任务；不运行测试、类型检查、前端构建、Rust/WASM、dev、浏览器、Office 往返或性能基准。下方 2026-12-03 日志只证明当时冻结代码，不能覆盖本日新增的样式目录、查询、元数据、段落、权限、节及 UI 扩展实现。

本日新增实现、来源与未运行草稿分别记录于 [Sheets 查询/元数据](SHEET-02-selection-editing.md#sheet-data-region-current-cell-2026-12-04)、[Docs 段落](DOC-public-api.md#doc-paragraph-api-2026-12-04)、[Docs 权限/节](DOC-public-api.md#doc-permission-section-api-2026-12-04)、[共享目录与菜单](COMMON-01-02-workbench.md#common-style-menu-api-2026-12-04)。用户追加的 Canvas 线宽、颜色、文字和动画对齐正在同批落实，统一验证时必须检查合并/冻结/主题/DPR/缩放及动画释放。本批没有执行行为验证，全部 65 组继续未验收。

<a id="final-batch-2026-12-03"></a>

## 22:19 续接批次：图表工作表、合并格与 Docs 边框

本批 Sheets / Docs 两个子任务交接后恢复统一运行验证。四份 WASM 已生成并以 [确认轮](../../test-results/final-batch-2026-12-03/wasm-confirmed.log) exit 0 核对；随后 Writer 修复 chartsheet 扫描和背景片段的命名空间，再以 [第三轮构建](../../test-results/final-batch-2026-12-03/writer-wasm-third.log) exit 0 刷新。首轮 PowerShell 将 pnpm 的 stderr 文字记作 NativeCommandError，原始日志保留，不把该退出码写作通过；确认轮显式传递进程退出码。

实现阶段最新只读检查：109 个变更文件中的 75 段脚本、8 个模板及 1878 处相对引用无语法/路径失败；11 份修改 Markdown 的 1465 个本地链接均存在；`git diff --check 28d1ef9` 通过。这些数字为运行前快照，不能作为类型、功能或性能验收。

新场景覆盖合并格完整选择/跨冻结窗格/稀疏尺寸/公开重开，图表页创建/移动/复制/自适应及原生 chartsheet 读写，以及 Docs 四边/between/相邻分组/跨页布局。完整 65 组保持未验收，原生密码解锁、细粒度保护、未映射扩展交互及既有 Office/真实性能差项继续保留；不以切换验证阶段缩减范围。此节之后的旧报告只属于其原代码版本。

| 当前验证 | 实际结果与证据 | 限制 |
| --- | --- | --- |
| 类型 / 前端两包构建 | [类型第三轮](../../test-results/final-batch-2026-12-03/types-third.log)、[构建](../../test-results/final-batch-2026-12-03/build-first.log) 均 exit 0 | Docs 随后补公开 API 参数拒绝，最终需刷新；构建仍有大 chunk 和无效动态 import 提示，不作为性能通过 |
| Rust Parser | [最终库与入口](../../test-results/final-batch-2026-12-03/parser-final.log)：670 库测试、1 原生入口、1 doctest，exit 0 | 0 用例的 Worker target 不计通过；其中包含 native chartsheet 8 项，不重复累加 |
| Rust Writer / 共享 IO | [Writer](../../test-results/final-batch-2026-12-03/writer-final-fixed.log) 401 / 401；[IO Common](../../test-results/final-batch-2026-12-03/common-first.log) 252 / 252，exit 0 | 旧夹具的重复 theme、XML 属性顺序、尾注全宽和已改名 API 已修；未放宽生产来源和资源校验 |
| TS/JS 首轮全量 | [首轮 JSON](../../test-results/final-batch-2026-12-03/unit-first.json)：603 文件，9711 通过、26 失败、18 未执行，另 3 个 hook 错误 | 失败按来源修复并定向复核；单独的重跑不累加为新场景，尚无修复后一次全量通过结论 |
| 主任务定向合同 | [12 文件定向](../../test-results/final-batch-2026-12-03/root-contract-second.json) 90 项通过；其中 3 文件的 18 项因 hook 超时未执行，之后[独立复跑](../../test-results/final-batch-2026-12-03/three-hooks-final.json) 18 / 18、exit 0 | 三夹具改用工作区 Vite 配置并停用无必要 watcher，未提高超时来掩盖初始化问题 |
| 图表页与合并格浏览器 | [图表页第四轮](../../test-results/final-batch-2026-12-03/chart-sheet-fourth.json) 7 / 7；[选择首轮](../../test-results/final-batch-2026-12-03/merge-selection-browser.json) 28 / 29，旧主题夹具修复后[主题和四合并场景](../../test-results/final-batch-2026-12-03/sheet-selection-theme-merge-final.json) 5 / 5 | 后一轮含重复的四合并场景，不相加成 33；Canvas 内容与图表 DOM 层原 1px 偏移已由 Splitter panel 的同源零 padding 修复 |
| Sheets 引用和受影响合同 | [新增引用浏览器](../../test-results/final-batch-2026-12-03/sheets-formula-reference-browser-final.log) 3 / 3、[原专项引用](../../test-results/final-batch-2026-12-03/sheet-view-reference-playwright-final.log) 4 / 4；[六文件合同](../../test-results/final-batch-2026-12-03/sheets-six-contracts-fixed.log) 128 / 128 | 修复函数参数窗口退场层吞手势、picker 双击误开编辑和异步夹具；表转换取消/重绑 20 项在原生产及原拒绝断言下通过，不能把初轮并行失败记作已证实的生产缺陷 |
| Docs 合同和浏览器 | 9 文件按首次及修复后去重 131 项；其中[最终三合同](../../test-results/final-batch-2026-12-03/docs-contract-last.log) 41 / 41；[边框/gap/公开 API](../../test-results/final-batch-2026-12-03/docs-border-browser-final.log) 5 / 5、[内容控件](../../test-results/final-batch-2026-12-03/docs-control-browser-final.log) 6 / 6 | 五边公开 `setStyle` 和 `doc.command.update-paragraph-style` 复用候选、权限及单历史；41 属于 131，不重复累加；浏览器过滤未选项不算实际运行 |
| 实际 Excel 独立重开 | [Excel 16.0 / build 20625](../../test-results/final-batch-2026-12-03/chart-sheet-excel.json) 打开真实浏览器输出，核对 1 chartsheet + 1 Grid、图题、原生系列公式和 7/3 值、D5:F7 合并与主格文字，SaveAs 后[生产 Parser 浏览器重开](../../test-results/final-batch-2026-12-03/chart-sheet-excel-reimport-final.json) 1 / 1，exit 0 | 仅此无敏感合成样本，不代替全部图型、保护或 Word 矩阵 |

并行最终全量重跑遇到宿主 virtual commit 不足，Node/Vite 出现 native allocation failure；[原日志](../../test-results/final-batch-2026-12-03/unit-final.log) 保留，该次无完整 JSON，不计为运行通过。之后降低并发、按批顺序复核，不结束或修改用户应用。真实性能、Windows IME、双后端完整矩阵及全部功能组合继续未验收。

## 实现收口

- 迷你图采用现有 Studio 模型与唯一公式引擎解析动态、命名、日期、3D 和显式加载的外部来源，Rust/Worker 分块采样。Canvas、截图、打印消费同一派生结果；当前帧按共享真实读取足迹核权，源、用户、历史与权限变化使旧结果失效。独立工作簿的投影缓存同时绑定视图与内容版本。
- `sheet.command.set-sparklines-async` 和 `applySparklineMutationAsync` / `setSparklinesAsync` 复用普通候选、公式准备、异步来源校验与一次历史发布。新来源必须完成计算；旧损坏来源只允许保持原来源的样式修改、修复或删除。
- Docs 水印覆盖真实表格分片、重复标题单一控件身份、断页、结构、空页与 note decoration 页的原生来源。条件页域、页差和 guarded inverse 均需要真实 Word 更新与重排验证。
- 主题、图表原生公式足迹与剪贴板激活沿本轮既有改动收口。证据见 [共享](IMPLEMENTATION_READINESS.md#common-readiness)、[Sheets](IMPLEMENTATION_READINESS.md#sheet-readiness)、[Docs](IMPLEMENTATION_READINESS.md#doc-readiness)。

## 执行记录

已进入统一验证。第一条命令 `pnpm run build:wasm:all` 被本机 PowerShell 的脚本执行策略拒绝，随后通过同一 pnpm 的 `pnpm.cmd run build:wasm:all` 启动四份并行构建。完成匹配的 parser / compute / writer / bridge WASM 后运行类型、合同、Rust、浏览器绑定与前端构建，再执行实际 UI、Office、双客户端与同数据集性能验证，失败项修复后按影响范围重跑。

已执行的实现阶段静态检查：主任务十个 TS/JS 脚本、140 个相对模块引用，语法/引用失败 0；`git diff --check` 无差异错误。子任务的独立静态结果见对应交接表。这些检查不属于类型或行为验收。

| 验证域 | 本轮实际状态 | 证据 / 限制 |
| --- | --- | --- |
| 四份 WASM | 通过 | `pnpm.cmd run build:wasm:all` exit 0；parser / compute / writer / bridge 均生成 |
| 类型与前端构建 | 上一构建通过；后续修复待最终刷新 | `types-final-second.log`、`build-final-first.log` 均 exit 0，不能据此验收之后修改的产物 |
| TS/JS 单元与合同 | 首轮完成，修复后定向复核与汇总中 | 首轮 583 文件：9318 通过、15 失败、18 跳过、3 hook errors；后续按文件及用例替换结果，不累加重跑数量 |
| Rust 模型/算法/IO/服务 | 初次全量通过，受影响项复核中 | Parser 630、Compute 125、IO Common 232、Writer 368、Server 39；后续 Parser/Writer 修改另有定向结果，最终全量尚待刷新 |
| wasm-bindgen 浏览器绑定 | 实际浏览器通过 | Bridge 16、Compute 29、Parser Worker 4、Writer PDF 2；DTO、TypedArray、Promise、growth 与 DOM 生命周期实际执行 |
| Canvas / 组件 / Playwright | 领域批次执行与失败修复中 | Worker/Chord 15/15；Ribbon 38/38；工具栏首轮 81/84，3 失败后各有 fresh 定向通过；其他组件及工作台最终全量仍在收口 |
| 原生 Office 往返 | Docs 专项进行中，最终四格式尚待运行 | Notes 新 Parser WASM 两轮 DOCX 4/4；Word 水印页流生产修复及 15 场景矩阵继续；最终 build 后执行 XLSX/DOCX/XLS/DOC 独立重开 |
| 服务双客户端/重启 | 实际浏览器通过 | `root-workbench-second.log` 的双客户端场景覆盖 presence、离线重基、权限撤销、服务重启、历史恢复；canonical 重开合同另通过 |
| 同数据集性能 | 大范围失败已定位，修复后测量中 | 100001 格初次 action 97.587s、heap 3.526GB；drawing 模型复用后 87.354s、3.077GB，仍不合格；CPU 采样证明全模型深遍历和回传复制占主要时间，正式最终基准未运行 |

本轮新增闭环修复：协作 canonical workbook 重开保留模型结构和当前 sheet；Worker 出站进度/结果仅发布协议身份，避免夹带内部 Job、函数与缓冲区所有者；Pinia 模型沿既有 shallowRef 替换边界保持原始模型，防止 reactive session facade 再包装；新共享模型/公式/协作合同 24/24 通过。格式刷热路径、Word 页流和剩余组件失败仍按真实测量处理。

## 本轮共享提交与 Office 包恢复补充

- 异步工作簿提交默认在发布前按 host slice 准备独立 Canvas view；`prepareAsyncView: false` 显式退出，同步 API 仍沿原同步发布路径。新增 `WorkbookCommitOptions.assertPublicationCurrent` 只在原有发布边界调用，准备期间沿 owner/revision/history/user/cancellation 检查；原完整 `equivalentModelData` 内容检查保留。取消、stale、一次历史、undo/redo、hook 无法豁免原地内容修改与默认/退出视图合同已实际 11 / 11 通过；大数据浏览器和性能仍在复测。
- 工作簿 slice 与公式 TypedArray codec 共用 `platform/host-task-yield.ts`：优先 feature-detected `scheduler.yield()`，保留原 owner 调用上下文；无该 API 时使用真正异步 MessageChannel 任务，并在完成、posting failure、message failure 后关闭双 port；无两者时保留 timer 路径。原 512 项 / 8ms 切片与让出前后 guard 保持。真实 Node MessageChannel 任务边界/独立所有者/释放、调度拒绝、timer fallback 和取消合同已通过；浏览器同数据集耗时、帧和内存仍待实测，不宣称性能达标。
- DOCX 辅助原生包证明使用受限流式 JSON 写入，区分 `DOCX_WATERMARK_PACKAGE_PROOF_LIMIT` 和非法作者/协议。只有超证明预算时安全移除本次预留的 proof leaf 与固定 main edge，并刷新 Source 原已记录的两项 OPC dependency；不重新执行 page-flow 投影。完整原生作者部件和 Source 仍写出。无辅助 proof 的超预算文件仍可按原 strict guard 重开；Word 后续改名等价恢复在这一边界尚未验收。
- 有效 proof 先运行原 strict 恢复；仅其拒绝后才核对完整原生内容/样式/资源图，生成临时 OPC 原名包后再次运行原 guards。未知关系属性、comment/PI（含根外 envelope）、新增关系 multiplicity、未知 properties/cache 扩展、歧义 relocation 和媒体变化均拒绝辅助恢复。Word 为已匹配内部 Source 附加的唯一 plain customXmlProps 及完整新 `.rels` 才可视为已验证元数据；同一个唯一且完整相同的当前 XML/media 资源可恢复全部原始 owner，不丢弃原资源。

| 定向合同 | 实际结果 | 本轮证据 / 限制 |
| --- | --- | --- |
| 共享异步视图与发布检查 | 11 / 11，exit 0 | [结构报告](../../test-results/unified-validation-2026-12-03/root-publication-final.json)、[日志](../../test-results/unified-validation-2026-12-03/root-publication-final.log)；默认/退出/同步、取消/stale、独立 view owner、一次历史、完整内容和 undo/redo；不代表 100001 格性能通过 |
| Host task 调度及共享发布回归 | 20 / 20，exit 0 | [结构报告](../../test-results/unified-validation-2026-12-03/root-host-yield-publication-first.json)、[日志](../../test-results/unified-validation-2026-12-03/root-host-yield-publication-first.log)；含上述同一 11 项发布合同和新增 9 项 host 边界合同，不能相加写成 31 项 |
| Common 包证明/等价关系 | 19 / 19，exit 0 | [日志](../../test-results/docs-unified-2026-12-03/root-package-proof-common-relationships.log)；前一版 16 / 17 的属性关系失败保留于 `root-package-proof-common-final.log`，已补完整关系文件证明后重跑；不累加重跑数量 |
| Writer 证明预算与安全移除 | 4 / 4，exit 0 | [日志](../../test-results/docs-unified-2026-12-03/root-package-proof-writer-bounded-second.log)；第一次 `watermark_package_proof` filter 选中 0 项不计作通过，随后 `package_proof` 选中 4 项 |
| Writer → OPC 改名/default rewrite → 生产 Parser | 3 / 3，exit 0，最新 Common 变更后待刷新 | [日志](../../test-results/docs-unified-2026-12-03/root-package-proof-parser-integration-first.log)；无/有 bound SDT、真实 text/bold/page/media 修改拒绝、两个各 7MiB 作者 store 超辅助 proof 预算后的完整 strict 重开；集成通过不替代实际 Word SaveAs2 |
| 原 Parser 水印合同 | 55 / 55，exit 0，最新 Common 与尾注变更后待刷新 | [日志](../../test-results/docs-unified-2026-12-03/root-package-proof-parser-third.log)；正式新 Writer/Parser WASM、15 样本 Word/PDF 与 Word 保存后的生产 Parser 重开尚待重跑 |
| Rust 1.100 allocator native | 9 / 9，exit 0 | [日志](../../test-results/unified-validation-2026-12-03/root-allocator-native-first.log)；真实预算/复用/增长/缩小/失败/无复制移交，实际 1.100.1 工具链 |
| allocator 及原 Bridge 浏览器绑定 | 23 / 23，exit 0 | [日志](../../test-results/unified-validation-2026-12-03/root-allocator-bridge-browser-second.log)；新 7、原 16，含完整入站初始化、真实 memory.grow 和 lease 消费拒绝后 owner 保留 |
| allocator 接线后 Compute native | 125 / 125，exit 0 | [日志](../../test-results/unified-validation-2026-12-03/root-allocator-compute-native-second.log)；四项新增 managed 跨 kernel 集成合同、Compute 绑定及生产 WASM 尚待运行/刷新 |

本补充仍不提升 65 个功能组的整组验收状态。正式生产产物、独立 Office 和大数据性能以本轮最终重建及实测为准。

日志目录：`test-results/unified-validation-2026-12-03/`。Docs 与 Sheets 的独立批次记录由对应子任务维护；未完成批次、定向未选用例和默认跳过场景不能列作通过。

## 未验收边界

65 组均保持未验收；新增草稿的声明数量、接口或文件存在不作为完成证明。未运行、失败与真实通过在执行后分别更新，不使用 2026-12-01 的历史局部结果覆盖本轮修改。
