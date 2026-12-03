# 2026-12-03 完整工作台统一验证

固定参考：Univer v1.6.0 / `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。

范围继续为 COMMON 12、Sheets 30、Docs 23 共 65 组，包含全部 Pro。
本记录续接已有实现、入口清点、修改和测试草稿；局部通过不提升整组验收状态。

## 实现收口

- 迷你图采用现有 Studio 模型与唯一公式引擎解析动态、命名、日期、3D 和显式加载的外部来源，Rust/Worker 分块采样。Canvas、截图、打印消费同一派生结果；当前帧按共享真实读取足迹核权，源、用户、历史与权限变化使旧结果失效。独立工作簿的投影缓存同时绑定视图与内容版本。
- `sheet.command.set-sparklines-async` 和 `applySparklineMutationAsync` / `setSparklinesAsync` 复用普通候选、公式准备、异步来源校验与一次历史发布。新来源必须完成计算；旧损坏来源只允许保持原来源的样式修改、修复或删除。
- Docs 水印覆盖真实表格分片、重复标题单一控件身份、断页、结构、空页与 note decoration 页的原生来源。条件页域、页差和 guarded inverse 均需要真实 Word 更新与重排验证。
- 主题、图表原生公式足迹与剪贴板激活沿本轮既有改动收口。证据见 [共享](COMMON-implementation-readiness.md)、[Sheets](SHEET-implementation-readiness.md)、[Docs](DOC-implementation-readiness.md)。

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

日志目录：`test-results/unified-validation-2026-12-03/`。Docs 与 Sheets 的独立批次记录由对应子任务维护；未完成批次、定向未选用例和默认跳过场景不能列作通过。

## 未验收边界

65 组均保持未验收；新增草稿的声明数量、接口或文件存在不作为完成证明。未运行、失败与真实通过在执行后分别更新，不使用 2026-12-01 的历史局部结果覆盖本轮修改。
