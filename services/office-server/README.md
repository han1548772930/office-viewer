# Office Server

本目录是独立 Rust/ntex 服务，包含可执行入口 `src/main.rs` 和可复用 `src/lib.rs`，前端可选连接适配与服务进程分开。服务负责身份、确认版本、持久内容、权限、媒体、评论、嵌入关系及同步作业；Office 解析、转换与写出继续使用前端 Worker/Rust/WASM。

状态：本批源码已落盘、未验收。按当前要求没有运行编译、服务、测试、类型/前端构建、浏览器、Office 或性能验证；只执行正常 `cargo generate-lockfile`，生成225包的真实依赖锁。实际启动和完整验证留待统一验证阶段。

## 配置与启动

默认监听 `127.0.0.1:8790`，SQLite 放在本目录 `.data/office.sqlite3`。在统一验证阶段使用：

```powershell
cargo run --manifest-path services/office-server/Cargo.toml -- identity create local-user "本地用户"
$env:OFFICE_SERVER_ORIGIN = "http://localhost:5173"
cargo run --manifest-path services/office-server/Cargo.toml
```

创建身份命令只打印新生成的随机 bearer token 一次，数据库保存 SHA-256；相同身份重复创建会拒绝。失效身份命令为 `identity disable USER`。没有开放的 HTTP 注册端点，也不从任意用户请求头信任身份。浏览器通过 `Authorization: Bearer TOKEN` 调用服务；真实部署的 TLS/外部认证代理由宿主配置。

Rust 最低1.97（ntex4.11.1及其当前依赖要求）。数据目录由进程持有标准 `File::try_lock` 排他锁，SQLite打开和running作业恢复前取得；第二实例立即以 `DATA_DIRECTORY_LOCKED` 拒绝。锁随进程句柄释放，崩溃后无需删锁文件；CLI身份管理也使用同一锁，先停止服务再操作身份。

| 环境变量 | 默认 | 用途 |
| --- | --- | --- |
| `OFFICE_SERVER_BIND` | `127.0.0.1:8790` | 监听地址 |
| `OFFICE_SERVER_DATA_DIR` | 本目录 `.data` | 数据目录 |
| `OFFICE_SERVER_ORIGIN` | 未设置 | 允许的精确浏览器 Origin；设置后其它 Origin 拒绝 |
| `OFFICE_SERVER_HTTP_WORKERS` | 2 | ntex I/O workers，1–64 |
| `OFFICE_SERVER_JOB_WORKERS` | 2 | 独立持久作业线程，1–32 |
| `OFFICE_SERVER_MAX_JSON_BYTES` | 128 MiB | 控制请求与完整快照预算 |
| `OFFICE_SERVER_MAX_MEDIA_BYTES` | 64 MiB | 单媒体和作业结果预算 |
| `OFFICE_SERVER_MAX_QUEUE` | 256 | queued/running 作业总额 |
| `OFFICE_SERVER_JOB_TIMEOUT_SECONDS` | 180 | 实际作业执行截止时间 |

HTTP 数据库任务最多 `HTTP_WORKERS × 16`，事件等待任务另限 `HTTP_WORKERS × 8`，满额立即返回 429；作业使用独立有界线程。这里是实现限制，吞吐、内存、取消延迟和大样本尚未测量。

## HTTP 协议 1

除健康检查和一次 socket ticket 升级外，下列接口要求 bearer 身份。前缀为 `/api/v1`；JSON 字段使用 camelCase。失败返回真实状态码及 `{protocolVersion:1,error:{code,message,details?,retryable}}`。快照必须是项目 canonical `kind:workbook|document`，`id` 与 URL 身份相同。

| 方法 / 路由 | 输入与结果 |
| --- | --- |
| `GET /health`、`GET /api/v1/health` | 协议与 ready 状态 |
| `GET /me` | `{protocolVersion,userId,displayName}` |
| `GET /units?after=ID&limit=100` | 当前身份可读取单元列表 |
| `POST /units` | `{protocolVersion,unitId?,model}` → revision 0 Snapshot |
| `GET /units/:id/snapshot?revision=N` | Snapshot；省略 revision 读取最新确认内容 |
| `POST /units/:id/changesets` | ChangesetRequest → 完整 Changeset 确认 |
| `POST /linked-changesets` | 联合请求 `{protocolVersion,clientId,transactionId,participants:[{unitId,clientId,baseServerRevision,mutations,label?}]}` → `{protocolVersion,clientId,transactionId,changesets}`；2–100 个不同文档在一次 SQLite 事务中确认，组与成员客户端身份分别保留，每份沿用鉴权与重基，整体请求及作者模型受 JSON 预算限制 |
| `GET /units/:id/changesets?afterRevision=N&limit=100` | `{protocolVersion,unitId,afterRevision,revision,changesets,hasMore}` |
| `GET /units/:id/history?beforeRevision=N&limit=100` | `{protocolVersion,unitId,revision,versions:[{revision,timestamp,userId?,label?}],hasMore}` |
| `POST /units/:id/restore` | `{protocolVersion,requestId,clientId,baseServerRevision,sourceRevision}` → 新 Changeset；保留旧历史 |
| `GET /units/:id/permissions` | `{protocolVersion,unitId,generation,grants,canManage,capabilities}` |
| `PUT /units/:id/permissions` | `{protocolVersion,expectedGeneration,grants}`；使用 Manage 权限与 generation，响应是该提交后的当前身份策略 |
| `GET /units/:id/events?cursor=N&sessionId=ID&waitMs=25000` | 事件页；包含最新 revision、permissionGeneration 和 resyncRequired |
| `POST /units/:id/socket-ticket` | 30 秒一次票据，绑定用户和单元 |
| `GET /units/:id/socket?ticket=TOKEN` | WebSocket；每个 `{cursor,sessionId?,waitMs?}` 请求返回同一事件页 |
| `GET /units/:id/presence` | `{protocolVersion,serverTime,presence}`；成员名来自认证身份，30 秒 TTL，与内容日志分开 |
| `PUT/DELETE /units/:id/presence/:clientId` | 更新/离开，PUT body 为最多 16 KiB 的值 |
| `POST/GET /units/:id/jobs` | 创建/列出作业；创建 DTO 见下文 |
| `GET /units/:id/jobs/:jobId` | 当前持久 Job |
| `POST /units/:id/jobs/:jobId/cancel` | 队列立即取消；运行任务在实际 checkpoint 取消 |
| `GET /units/:id/jobs/:jobId/result` | 成功结果的实际 JSON 媒体；重新校验 Export 权限 |
| `POST/GET /units/:id/media` | 上传原始字节 / 媒体目录；上传用 Content-Type 与 percent 编码 X-Media-Name |
| `GET/DELETE /units/:id/media/:mediaId` | 读取字节 / 删除未被当前、历史或作业引用的资源 |
| `PUT /units/:id/media/:mediaId/references` | `{protocolVersion,references:[ID]}` 原子设置引用 |
| `GET/POST /units/:id/comments` | 读取 / 新建或带 expectedUpdatedAt 更新评论 |
| `GET /units/:id/embeddings` | 父文档嵌入关系 |
| `PUT/DELETE /units/:id/embeddings/:embeddingId` | reference/snapshot 子文档；真实身份/权限与循环校验 |
| `GET /units/:id/embedding-catalog` | 按父文档返回嵌入关系、来源及版本元数据 |
| `GET /units/:id/embeddings/:embeddingId` | 按需读取版本快照，实时引用再次校验来源查看权限 |
| `GET /units/:id/embeddings/:embeddingId/display-targets` | 已授权嵌入关系与可用工作表标识及名称 |

前端跨文档历史接入共同离线队列，要求参与文档属于同一 `OfficeServerPlugin`，自定义 `SyncJournal` 提供 `writeBatch`。初始成员和固定提交请求均批量持久化；先确认各自已有普通编辑，再固化共同请求。未固化时缺少成员会等待其重新连接，已固化请求可由一个在线成员重试全部文档；日志失败必须整组重试。`SyncUnitSession.resolveConflict('local' | 'remote')` 对关联队列共同处理；各文档需要不同合并内容时调用 `resolveLinkedConflict({unitId: choice, ...})`。旧内容与待确认请求共同归档后才切换到新队列。重基后无变更的成员仍参与共同版本确认，并校验编辑权限。以上新增路径及浏览器/服务端草稿尚未执行统一验收。

`capabilities` 包含 view/edit/copy/comment/export/print/manage/restore 八个单元整体判断；范围级规则仍需从 grants 和作者模型逐目标判断。非管理员读取 grants 只返回自己的规则及 `*` 规则。部分隐藏文档不能通过下载整份快照绕过 View；服务目前整份读取按最严格目标拒绝，并未实现受限内容的删减快照协议。

ChangesetRequest 为 `{protocolVersion,clientId,transactionId,baseServerRevision,mutations,label?}`。每个作者事务1–100000条mutation，仍受128MiB请求/快照和2m结构节点预算；原子事务不拆成多个服务器版本。unit/client/transaction/user身份最多256 UTF-8字节，label最多1024 UTF-8字节。mutation 支持：

```json
{"kind":"set","path":[{"kind":"key","value":"name"}],"value":"报告"}
{"kind":"remove","path":[{"kind":"key","value":"metadata"},{"kind":"key","value":"example"}]}
{"kind":"insert","path":[{"kind":"key","value":"blocks"}],"beforeId":"existing-block","value":{"id":"new-block","type":"paragraph"}}
{"kind":"text","path":[{"kind":"key","value":"blocks"},{"kind":"id","value":"paragraph"},{"kind":"key","value":"runs"},{"kind":"id","value":"run"},{"kind":"key","value":"text"}],"offset":2,"delete":1,"insert":"文"}
```

文字偏移是 UTF-16，禁止切开 surrogate pair。同一文字作者的连续splice先按retain/delete/insert组合整个事务，再与每个远端事务按稳定身份变换；Rust和前端使用同一组件算法。原请求先在真实base快照验证和鉴权，再对重基候选复核，不能用后来变长的文本掩盖原始越界。mutable 作者数组使用稳定 id；位置 index mutation 明确拒绝，防止并发行删除后写错对象。内容、快照和去重索引同一 SQLite 事务提交，`WAL + synchronous=FULL`；相同 unit/client/transaction 与相同内容重传返回原确认，不同内容拒绝。独立字段、同位稳定 ID 插入和原生 text splice 有确定性转换；重叠结构/替换冲突返回 409，客户端须补取确认内容并保留本地待处理意图，不能把冲突当成功。

事件页为 `{protocolVersion,unitId,sessionId,cursor,revision,permissionGeneration,resyncRequired,events:[{cursor,event}]}`。事件环最多2048条，事件不代替持久 changeset；重启改变 session，落后窗口时要求 resync。WebSocket采用客户端发起的有界长轮询，不宣称无请求服务端推送；断线后依实际 revision 补取日志。presence 不写作者内容或撤销历史。

作业创建为 `{protocolVersion,requestId,sourceRevision,kind}`，kind 仅 snapshot、revisionDiff（含 fromRevision）和 mediaManifest。固定源版本真实读取；diff 遍历作者结构、内容/格式与稳定 ID 顺序；媒体清单按该快照中的实际媒体 ID 引用过滤。结果字节和最终成功状态同一事务保存。运行中每个实际阶段及 diff 每512节点复核取消/权限/超时；每条新增/删除/顺序/内容输出都经过统一累积节点、100000条输出和实际JSON字节预算，流式计数字节每64KiB再次checkpoint，超额不发布部分结果，不等到最终保存才发现结果过大。源已确认版本不会因新编辑而被替换。重启将未完成 running 作业恢复排队，同请求 ID 的不同内容拒绝。没有 Office 转换接口或假转换结果。

评论 JSON 保存真实身份、threadId、作者 path/UTF-16 范围、sourceRevision、解决/删除及时间；编辑要求 expectedUpdatedAt。文字 splice 变换锚点；所属作者移除/替换后标 orphaned。正文、评论身份和权限由服务器复核。更复杂结构移动、所有领域范围/对象锚点的 OT 仍需要补齐，并保留未验收。

## 来源与未验收边界

固定参考为 Univer v1.6.0 / `eaf4cfa04fabdbcfc922c692f3450459f8a29546`：`packages/protocol/src/ts/universer/v1/{snapshot,history}.ts` 的确认/补取/指定版本/恢复语义；本服务使用独立 JSON URL 和 SQLite 模型，没有复制闭源服务协议。ntex4 State、to_with_state、server_with_config、Response builder 及 WS 接口对照4.11.1实际发布源码，并用[官方文档](https://github.com/ntex-rs/ntex/blob/main/ntex/migration_3to4.md)和Context7复核；当前资料没有4.11.1版本索引，未把最新文档冒称固定版。[排他文件锁](https://doc.rust-lang.org/std/fs/struct.File.html#method.try_lock)按Rust标准库合同持有。

本批最后只读检查：15个Rust生产模块通过`rustfmt --edition 2024 --emit stdout --config skip_children=true`语法读取；一个前端text delta模块通过TypeScript `createSourceFile`语法读取；本目录模块引用、Markdown本地路径及`git diff --check`检查。源码读取不执行类型、编译或产品逻辑，不代替任何验收。

尚须继续实现/统一验证：完整行列/公式/范围资源与跨域结构并发变换；细粒度 SDT 内联锁的最小范围（目前锁内容采用保守作者检查）；受限内容选择性读取；外部认证/管理员 token 轮换；引用和嵌入关系进入同一内容 changeset 的完整生命周期；跨客户端 UI/重连/恢复/服务崩溃和大样本性能。独立服务入口和路径数量不表示这些能力已经全部验收。新增联合事务与离线队列草稿未运行；完整状态以 [项目功能清单](../../docs/PROJECT_FEATURES.md) 为准。
