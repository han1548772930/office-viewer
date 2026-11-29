# DOC-03 / 22 旧内部快照的 Rust 逐栏水合与真实打开入口

日期：2026-11-29。状态：**开发中、未验收**。续接[连续节均衡与导出迁移批](DOC-03-12-14-22-column-balance-source-migration-2026-11-29.md)，本批补该文明确登记的“旧内部快照打开时尚无 Rust 来源水合”。全部 65 组仍未验收；测试、类型检查、前端构建、Cargo/WASM、dev、浏览器、Office 与性能均后置。

固定 Univer v1.6.0 `eaf4cfa04fabdbcfc922c692f3450459f8a29546` 的 `ISectionColumnProperties`、`section.ts::_fitColumnProperties`、既有 Docs 清点与命令依据沿用[逐栏批](DOC-03-12-22-explicit-section-columns-2026-11-29.md)。本批不增加 Ribbon 根或商业 SDK；`.office.json` 为本项目内部快照入口，不冒称是 DOCX 转换或 Univer 的私有快照格式。

## 断点与共享 Rust 边界

现有 `OfficeStudio` constructor / `createDocument` → `documentFromInput` → `normalizeDocument` 是同步模型入口，现有 parser Worker 只调用 `parse_office`。因此旧快照即使保留原生非等宽 XML，仍可能只携带旧等宽 `columnCount/gap`，Canvas 在导出前一直缺少真正逐栏字段；前批只在 writer owned 候选修复它，没有修真实打开路径。

现在迁移策略集中到 [office-io-common/document_section_migration.rs](../../crates/office-io-common/src/document_section_migration.rs)。其 typed native-reader 回调返回 count/gap/逐栏定义/完整 cols 来源，策略负责精确旧 flag、版本、唯一 marker、当前作者值与 typed baseline、一致性预算及多节原子发布。writer 的 [docx_section_legacy_geometry.rs](../../crates/office-writer/src/docx_section_legacy_geometry.rs) 变成现有 XML 适配器；parser 的 [document_snapshot.rs](../../crates/office-parser/src/document_snapshot.rs) 复用真实 `document_section_geometry::read`。没有两份迁移权威或前端 XML 解析。

parser 直接解析输入 JSON 的 owned `Value`，仅补可证明的 section setup、来源和已解决标志；保留当前 blocks/runs、comments、notes、权限、媒体、原生来源等其它快照数据。正文不经过 DOCX 写出再重读，不由旧来源恢复旧文本。旧标志仍仅为日志中实际核实的 `explicitSectionColumnWidths` / `implicitSectionColumnGap`；unknown flag、缺 explicit width、未映射 Word 内容、来源版本错误和冲突作者设置保持显式失败。

## 新增异步接口与生命周期

Rust 新增 `normalize_document_snapshot(Uint8Array, TaskControl)` Promise 导出，结果 `{ context, normalization: { snapshot, migratedSections }, transfer }`。控制与计量沿用统一协议 2、`kind=parse`；没有新 task kind 或另一套 envelope 版本。`wasm-bindgen-futures` 宏任务让出、共享 `serde-wasm-bindgen` DTO、`js-sys` 字节输入、`web-sys` Worker 平台和内存别名拒绝均走现有 bridge。

[document-snapshot.worker.ts](../../packages/office-studio/src/parser/document-snapshot.worker.ts) 与 [document-snapshot-preparation.ts](../../packages/office-studio/src/features/document/services/document-snapshot-preparation.ts) 提供独立的有界单 Worker 通道，覆盖 request/unit/revision、预算、旧产物缺接口、完整结果和复制统计检查、读取/计算超时、AbortSignal、替代任务、owner current 判断、错误与结构化进度。取消同步 Rust 内核时真正 terminate Worker，丢弃晚结果；未声称其同步 JSON/XML 内核可在调用内部接收取消消息。

新增公开入口：

- `OfficeStudio.createDocumentAsync(input, makeCurrent, options)` / `FOffice.createDocumentAsync(input, options)`：完成 Rust 准备和当前性检查后，才调用原同步创建事务。取消、dispose、重复 ID、来源错误不发布部分文档、DocCreated 或历史。
- [createOfficeStudioAsync](../../packages/office-studio/src/api/office-studio-async.ts)：在 constructor 前恢复初始旧快照；普通 `new OfficeStudio` 和 `createDocument` 对完整快照继续同步。
- `prepareDocumentSnapshotInput`：只检查 typed 旧标志和当前字段是否缺失来分派 Rust；完整逐栏或当前来源 capsule 表达作者意图时不擅自重解析或冻结等宽选择。
- `openDocumentSnapshotFile`：内部 `.office.json` 字节直接送 Rust；文件读取在分配 Worker 前可取消、超时并校验 size/预算，完整任务耗时包含读文件。快照恢复后进入原 content model/history 管道，派生水合不伪造内容撤销记录。

只有确需来源恢复的旧内部快照，同步入口抛 `DOCUMENT_SNAPSHOT_PREPARATION_REQUIRED` 并明确指向异步入口；不会先发布等宽画布再异步替换内容，也没有把普通 `createDocument` 改成 Promise。实际 async 接口仍需按公开 Facade 的长期 API 目录另行核实，本批清楚标记为本项目新增准备能力。

`OfficeStudio` 的独立 document creation controllers 在 dispose 时全部 abort。准备回调执行后再次验证 alive/current；原模型与输入始终分离。文件导入由 [parserStore.ts](../../packages/office-studio/src/stores/parserStore.ts) 根据 `.office.json` 路径分派，结果保持 `ImportedOfficeModel` 的 task provenance 在持久模型之外；现有 EditorStore 执行替换、active unit、干净 history 和来源通知。生产 Docs Ant Upload 和应用壳 Ant Upload 均增加该后缀；Canvas 控件、输入桥和 ConfigProvider 不新增替代实现。

## 内存和兼容边界

API 模型输入同步 JSON 编码为独立 UTF-8 buffer，捕获完整源数据后才让出；文件输入直接读取独立 buffer。Worker 使用 transferable 转入缓冲区，Rust 有一次入站线性内存复制、一次 JSON parse，输出走结构化 DTO/structured message。WASM `transfer.inputCopies/inputBytes/jsonConversions` 只统计该边界；主线程 clone/JSON.stringify/TextEncoder、浏览器 structured clone 和 heap 峰值尚未实测。`outputBytes=0` 表示没有二进制出站 buffer，另记 `structuredResultMessages=1`，不能解释为结果没有大小或整条链路零拷贝。

`ParserWasmModule` 现在必须暴露新端点，旧产物明确 `WASM_API_MISSING`，不探测后回退 JavaScript XML。统一验证时必须重建 parser/WASM 和匹配前端；本批没有生成新产物。为实际浏览器绑定草稿增加 parser 的 wasm32 dev dependency `wasm-bindgen-test=0.3.80`，与项目 bridge/compute 的版本一致；依赖解析、lock 更新与编译全部按后置安排执行，未手工改锁文件。

## 草稿与检查

本批新增 **21 个测试声明，运行 0**；浏览器的 1 个参数化声明按 API/file 展开两例，共 22 例。前批 7 个 writer 迁移草稿继续覆盖共享策略，未重复增加计数。

| 文件 | 新增 | 场景 |
| --- | ---: | --- |
| [document_snapshot_tests.rs](../../crates/office-parser/src/document_snapshot_tests.rs) | 8 | 当前正文/资源、gap 缺省、baseline、当前作者意图、Strict/foreign、拒绝/无迁移、真实 DOCX 重开、同一共享夹具 |
| [document_snapshot_worker.rs](../../crates/office-parser/tests/document_snapshot_worker.rs) | 4 | 实际 Worker Promise/DTO、复制统计、协议/task kind、WASM 自身 memory view 拒绝、入站预算 |
| [document-snapshot-open.contract.test.mjs](../../packages/office-studio/tests/document-snapshot-open.contract.test.mjs) | 8 | 同步/异步分派、创建发布与 history、factory/重开、cancel/dispose、stale/unit/copy、读文件 deadline、预算/旧产物、superseded/晚结果 |
| [document-section-layout.browser.test.mjs](../../packages/office-studio/tests/document-section-layout.browser.test.mjs) | 1（文件共 31） | 真 WASM 恢复、Ant Upload→生产 import、Canvas 实际栏位/输入、历史、公开重开 |

[共享旧快照](../../tests/fixtures/docs/legacy-section-snapshot.json) 同时用于 Rust、TS 和浏览器，原 body 保留，目标逐栏为 100/240 px，第一栏后间距 20 px；mock Worker 契约只验证前端编排，不伪装成 Rust 或 Office 验收。既有协议草稿的 parser mock 增加新必需端点，原错误版本预期保持。

最终只读静态覆盖本批 31 文件，错误 0：10 个 Rust 文件使用只读 rustfmt 解析，13 个 TS/mjs、2 个 SFC 脚本/模板和 1 段浏览器内嵌脚本解析；732 个本地 import/export、77 个 Rust 模块路径（4 显式/73 默认）、2 个 Rust 夹具引用、1 个新 Worker 路径和 63 个文档相对链接存在。JSON 夹具、Cargo TOML、文本及 `git diff --check` 通过，仅既有 LF/CRLF 提示。测试、类型、构建、真实 Worker/Canvas、Office 与性能仍未运行。没有新增原生可替换表单控件，也没有因为缺产物将目标降为仅同步或仅等宽。

## 剩余工作

本批补齐的是旧内部快照的 Rust 来源恢复及真实打开入口，仍需统一验证新旧快照、后续编辑意图、跨节共享来源、损坏/超大 JSON、取消/替代/销毁竞态、真实 Windows IME/主题、两渲染后端、Office 与性能/内存。未知来源、缺宽和冲突仍按原规则拒绝；没有推断出尚未知的 Office 尺寸。

复杂对象/现代 column group/表格参与的异宽均衡、全局最优均衡、writer 按真实物理栏分页投影、共享 story 动态几何等前批缺口继续保留；完整范围不缩减。
