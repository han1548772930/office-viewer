# 共享能力实现收口与统一验证交接

2026-12-03 最新续接已锁定本批生产实现并恢复[统一批量验证](COMMON-unified-validation-2026-12-03.md#final-batch-2026-12-03)。新增共享模型/命令/视口及合并格选区见 [图表页](SHEET-22-chart-editing.md#chart-sheet-page-2026-12-03) 和 [合并格修复](SHEET-02-selection-editing.md#imported-merge-selection-2026-12-03)；[原生 XLSX chartsheet](SHEET-29-native-charts.md#native-chart-sheets-2026-12-03) 的读写、主图重建、保护守卫和扩展资源闭包已接，Docs 五边/相邻边框同批交接。原生密码解锁和未映射扩展交互等实际开发边界仍按专题保留；不能沿用历史“尾项已全部落盘”作为完整功能结论。新增代码以此次匹配产物及验证报告为准。

更新：2026-12-03。固定基线 Univer v1.6.0 / `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。
本表与 [Sheets 30 组](SHEET-implementation-readiness.md)、[Docs 23 组](DOC-implementation-readiness.md) 合为原完整 65 组责任表。
全部仍为未验收；“已接”仅说明当前生产调用链存在，不表示完整公开行为和组合验证通过。
旧专题中的待实施文字必须与最新代码及续节结合阅读，不能把过时缺口重新开发。

| ID | 当前生产链路及本次核实 | 实际开发收口 / 统一验证工作 |
| --- | --- | --- |
| COMMON-01 | 同一应用壳、Sheets / Docs、Ribbon、Canvas 和各产品 Footer；完整 palette/highlight、Facade 四个主题方法及独立挂载的自身 token 已接，见[主题专题](COMMON-01-02-workbench.md#workbench-full-theme-2026-12-03) | 实际明暗/完整自定义主题/RTL/窄屏/焦点/IME 与双后端组合待回归，不能由无固定 hex 判定验收 |
| COMMON-02 | 统一 command/mutation/operation、菜单和 Facade；本轮补[公开剪贴板 API/四事件](SHEET-08-clipboard-ui-2026-11-22.md#sheet-clipboard-public-facade-2026-12-02) | 新核对接口与历史 API 清点分开；取消、observer 异常、参数/权限重入及入口一致性待测，其余未核实 API 不宣称已齐 |
| COMMON-03 | 单格/Docs 输入会话、逻辑选区、共享历史、系统/portable 剪贴板；实时嵌入捕获和远程附件准备已有调用 | 新增纯 HTML 读取/取消草稿未运行；图片文件实际解码、系统激活、真实 Windows IME、跨簿资源/剪切与导航仍需完整矩阵 |
| COMMON-04 | ConfigProvider、Ant locale/token、方向/地区与字体；纯 Canvas 引擎由宿主传主题 DTO | 本轮 Vue/CSS 界面颜色迁移已落；打印纸张及作者内容色保留。字体/RTL/shaping、主题切换不改内容及 Teleport 作用域待验收 |
| COMMON-05 | 领域/公开快照、输入归一化、原子候选、内容历史/savepoint；修复 outline 常量导入 | [共享保存捕获](COMMON-10-embedded-unit-workbench-2026-11-30.md) 与新字段/资源须统一内部、公开、Office 重开；旧报告不覆盖新代码 |
| COMMON-06 | 范围/story/对象保护、服务端授权、provider 交集及权限变化广播已接 | 双身份、复制来源/异步撤销、对象尾部/多范围及服务重启继续回归，不能由 UI disabled 验收权限 |
| COMMON-07 | ntex/SQLite、确认日志、离线队列/重连、changeset 重基、presence 与评论，见[协作专题](COMMON-06-07-collaboration.md) | 结构/文本/资源并发和重放按真实双客户端验证；原子附件创建新增 SQL 中途失败/幂等/重启草稿，未运行 |
| COMMON-08 | 持久版本、快照/日志、历史查询与隔离 viewer 已存在 | 恢复广播、分页边界、历史媒体拥有者及服务重启按[版本专题](COMMON-08-09-history-comparison-2026-11-30.md)验收 |
| COMMON-09 | 语义比较、定位和恢复、Facade compareUnitData / prepareUnitComparison 已接 | 复杂资源/文本/结构和权限差异、恢复新版本与真实编辑器定位待测，旧 Office 结果不外推新模型 |
| COMMON-10 | 实时/快照嵌入、子工作台、lease、保存捕获、DOCX/XLSX carrier、原生 OLE/普通附件已有生产模块 | 本轮 HTML/远程附件复用已有捕获；原生 occurrence 名称/onlineUnit、link-only、跨 story、离线 Office 激活与来源 proof 组合仍需样本和验收 |
| COMMON-11 | WebGPU/Canvas2D、四 WASM、预算/取消/lease 已接；12-02 [定向打包](COMMON-11-wasm-performance.md#wasm-build-repair-2026-12-02)是历史验证。DrawingML 效果 Worker 已接四个 Rust 效果模块；迷你图新增分块 Rust/Worker 任务和宿主接线 | 当前新协议须统一重新生成匹配产物。完整分页 Worker 已调用同一完整布局；字体往返/过期/主线程、取消和内存仍需真实测量，不能把历史构建外推到本批 |
| COMMON-12 | 媒体/OPC 来源、附件目录、几何/剪贴板依赖、原生 shape/chart/group/SmartArt 与共享 registry 已存在；图表主题消费者与 Docs effect Worker 生产链已接 | 组合效果、复杂来源 proof、结构变换、Office 外部改写与大样本预算继续验收；保留 XML 不替代绘制 |

## 当前源码证据与进入统一验证的条件

- `features/document/layout/document-text-preparation.ts` 的 `layoutModel` 在 Worker 可用时使用 `DocumentPaginationClient`；`document-pagination.worker.ts` 调用同一完整 `layoutDocumentCooperatively`，主线程提供真实度量。无 Worker 时才走同引擎本线程路径。不能继续把旧“完整分页 Worker 尚未接入”当现状。
- `services/office-server/src/store_attachment_creation.rs` 在同一 SQLite transaction 插入模型、初始快照、二进制与引用；`store_attachment_creation_tests.rs` 新增真实 SQL trigger 中途失败、重启和重试冲突草稿，未运行。
- Netlify 当前只配置示例静态站点；协作服务继续通过工作台连接，不把静态托管表述为服务端已部署。

两产品与共享模块的确认开发尾项已落盘，2026-12-03 进入统一验证；未核实的边界保持完整范围，由真实验证继续确认和修复。先生成匹配四 WASM，再按类型、合同、Rust/browser 绑定、前端构建、真实交互、Office、双客户端与同数据集性能执行，见 [本轮执行记录](COMMON-unified-validation-2026-12-03.md)。一个构建、接口数或文件数不证明全部功能完成。
