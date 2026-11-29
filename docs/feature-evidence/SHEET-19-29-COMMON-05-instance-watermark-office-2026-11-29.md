# SHEET-19 / SHEET-29 / COMMON-05：实例水印与真实 XLSX 投影

日期：2026-11-29。固定 `Univer v1.6.0 / eaf4cfa04fabdbcfc922c692f3450459f8a29546`。状态：开发中、未验收；所有测试、类型、构建、Cargo/WASM、OXC、dev、浏览器、Office 和性能验证后置。

本篇记录 root 的共享边界；Sheets 对话框、Canvas、入口清点及其草稿由原 Sheets 子任务分别记录，不能合并成“全部水印已验收”。Docs 的全局呈现接线由原 Docs 子任务推进，原生 DOCX / 打印和文档作者水印仍需继续开发。

## 固定源码事实与选择

- [Facade](../../../univer/packages/watermark/src/facade/f-univer.ts)：`FUniver.addWatermark('text'|'image', config)` 与 `deleteWatermark()` 返回原 Facade；枚举为 Text / Image / UserInfo。不能将它误实现为只改变活动工作表的内容命令。
- [服务](../../../univer/packages/watermark/src/services/watermark.service.ts)：实例级 storage、update / refresh 流，不进入单份文档内容历史。
- [插件](../../../univer/packages/watermark/src/plugin.ts)：启动设置依 user → text → image 优先；无当前 host 设置时清除旧 userInfo；render module 同时注册 Sheets / Docs，Slides / Bases 不在本任务范围。
- [渲染控制器](../../../univer/packages/watermark/src/controllers/watermark.render.controller.ts)：独立顶层层级、用户上下文、更新后标脏。固定 plugin 没有已经装配的 Ribbon 水印根；本地新增可发现入口必须单独统计。

本地保留同一实例契约，另增加显式工作簿作者配置及单历史命令。`undefined` 使用各工作簿作者设置；`null` 全实例隐藏；model 为实例覆盖。`deleteWatermark` 的 null 需保存在本地 storage，以免本地作者扩展在刷新后重新显现；这是相对固定版“移除 storage”的明确扩展。`useWorkbookWatermark` 恢复 undefined。

## 模型、命令与保存

| 边界 | 已落生产链路 |
| --- | --- |
| 作者 DTO | `WorkbookModel.watermark`；有版本、text / image / userInfo 与可共存 inactive profiles；入站、公共 workbook 输入、parser normalizer、view adapter 均走严格水印归一化 |
| 实例状态 | [sheet-watermark-instance.ts](../../packages/office-studio/src/features/sheet-watermark/sheet-watermark-instance.ts)：独立 Pinia、generation、有限 localStorage、可观察 storageError；当前实例不受另一个已存在 studio 的运行态修改影响 |
| 启动 | `OfficeStudioOptions.watermark` / `IUniverWatermarkConfig` 接固定三类 settings；重用真实 defaults 和优先级，构造时初始化，不创建内容历史 |
| 全局 API | `FOffice.addWatermark/deleteWatermark`、枚举；set / delete / reset 为 operations；BeforeCommand 前后先验 data descriptors、再冻结参数与实例 generation，拒绝 getter 和重入覆盖 |
| 文档 API | `FWorkbook.getWatermark/setWatermark/addWatermark/deleteWatermark` 走原内容候选、全书权限、单历史；工作簿事件为 `SheetWatermarkChanged`，不伪造空 `SheetValueChanged` |
| Docs 桥 | `FDocument.getInstanceWatermark` 与 `instanceWatermarkGeneration` 读取同一实例层，关闭文档拒绝旧宿主；不向 `DocumentModel` 添加作者字段 |
| 内部 / 公共快照 | `FWorkbook.save/getSnapshot` 在 detached 副本应用实例覆盖；Studio 原 live `getWorkbook` 合同保留；作者模型和作者历史不被全局层覆盖 |
| view | 省略 watermark 表示保留，null 表示清除；`toExcelWorkbookView` 无作者时明确 null，worksheet 投影无作者时仍 undefined |
| 示例工作台 | [useWorkspaceController.ts](../../examples/workbench/src/useWorkspaceController.ts) 在 capture 后的副本应用实例覆盖；通过 WeakMap 关联 instance generation / userId，变化后拒绝旧文件。工作台的 save / export 事件仍回传作者 view，避免 `onExcelChange` 把实例覆盖写回内容 |

## 导出准备与取消

[sheet-watermark-export.ts](../../packages/office-studio/src/features/sheet-watermark/sheet-watermark-export.ts) 复用 Sheets 的 `prepareSheetWatermarkOfficeTile`，不维护第二套文字 / 图片 / 用户绘制算法。PNG 已含 rotate / opacity，native 不能再次叠加。字体、图片与 Canvas 资源由共用 raster owner 管理。

[exportService.ts](../../packages/office-studio/src/services/exportService.ts) 将 Docs 字体与 Sheets 水印放到同一 exportGeneration / AbortController：新任务取消前一准备和 Worker，外部 signal / reset / deadline 都取消实际准备；等待期定时检查 current，过期立即 abort，不等字体 / 网络结果覆盖。准备开始前冻结完整作者快照及真实用户字段。总耗时从准备前计算，超时不在提交 Worker 时重新起算。

配置用 16MiB JSON / 100000 节点 / 32 层边界；图片作者来源保持 5MiB、16M pixels。合法 5MiB 图片的 URL 与 resource.source 两份 base64 因而不会被旧 8MiB 总 JSON 上限误拒绝。只准备 active image，外部来源嵌入后保 `resource.metadata.originalSourceUrl` 和原扩展字段。用户上下文不写入作者配置。

控制预算含实际 prepared author、PNG source、UTF-16 / UTF-8 快照及其 writer 输入；实际 tile 分配前按可用 working budget 限 backing pixels，PNG 另限 8MiB。linked image 初次准备仍复用已有 5MiB / 16M-pixel 图片服务，其解码取得实际尺寸后才可做精确输入 preflight；没有真实 heap / encoder 峰值基准，不宣称浏览器实际总峰值已达标。

临时 `officeSheetWatermarkTile` 只存在于 writer 候选；旧快照携带的同名字段在导出前丢弃。配置指纹按 typed JSON FNV64：key 依 UTF-16 顺序，字符串计 UTF-8 字节，数字用 f64 little-endian，-0 归 +0。大字符串分块宏任务让出并检查取消。该值用于防陈旧准备，不是签名或来源认证。JS / Rust 不依赖不同的 JSON 浮点拼写。

## 原生 XLSX 链路

- [common contract](../../crates/office-io-common/src/sheet_watermark.rs) 及 [作者媒体检查](../../crates/office-io-common/src/sheet_watermark_image.rs)：schema / bounded JSON、实际图片字节与 MIME / 尺寸、PNG backing、source / projection DTO。source XML 32MiB、JSON state 24MiB，base64 包封作者数据，避免 data URL 的 XML escaping 放大。
- [writer](../../crates/office-writer/src/xlsx_watermark.rs)：一个真实 `xdr:sp` 矩形加 `a:blipFill`；repeat 用 `a:tile`，single 用 stretch，共用实际 PNG。它不是会被不透明 cell fill 遮住的 worksheet background；append 到已有 chart drawing 末尾，独立 shapeId / relationship，PNG 全书只写一次。普通隐藏 sheet 也有投影，formula-calendar helper 不加投影。
- `WorksheetAxisPlan.pixel_extent` 从 compact runs 计算矩形范围，合并手动 / filter / outline 隐藏原因；重叠隐藏不重复扣除，不枚举 row × column 网格。绝对 native EMU 使用有界 i64，独立于旧 chart u32 helper。
- 作者 source 通过 workbook customXml typed relationship 写入；每个 worksheet native ID、shapeId、anchor fingerprint 与 media fingerprint 共同证明当前投影。
- [parser](../../crates/office-parser/src/sheet_watermark_sidecar.rs)：从 OPC 关系发现 source、worksheet drawing 和 image，可 relocate；显式区分 SpreadsheetML / xdr / DrawingML / relationship 命名空间。保留 source 的当前 native 投影证明后才恢复作者数据；外部图片关系、改 geometry / fill / PNG、重复 source 或没有任何当前 owner 都明确失败，不静默恢复旧作者设置。原文件字节没有被修改。

原生规格依据为 Microsoft 的 [DrawingML Tile](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.tile?view=openxml-3.0.1)、[BlipFill](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.blipfill?view=openxml-3.0.1) 与 [AbsoluteAnchor](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.spreadsheet.absoluteanchor?view=openxml-3.0.1)，查阅 2026-11-29。native 的原点相对 worksheet；本地实例层原点固定于 viewport，两者随滚动的视觉语义不同，不能仅凭写出 XML 宣称 Office 视觉等价。外部应用重写 anchor 或重编码 PNG 可能触发保守陈旧拒绝；独立 Office 样本行为尚未验收。

## 草稿与检查

| root 文件 | 声明 / 展开 | 覆盖 |
| --- | ---: | --- |
| [shared contract](../../packages/office-studio/tests/sheet-watermark-shared.contract.test.mjs) | 18 / 18 | 全实例 / 多工作簿 / 多 studio、storage、启动配置、BeforeCommand / getter / 重入、取消、事件、Docs 桥、公共重开 / view、跨语言指纹 |
| [export contract](../../packages/office-studio/tests/sheet-watermark-export.contract.test.mjs) | 9 / 9 | 双向取代 Docs / Sheets 准备、signal / timeout / stale、冻结作者副本、UTF-8 与工作预算；mock raster / Worker，不冒充真实 IO |
| [common Rust](../../crates/office-io-common/src/sheet_watermark_tests.rs) | 8 / 8 | schema、source XML、actual resource、数字身份 / -0、native projection、PNG / 像素 / 几何边界 |
| [parser ZIP](../../crates/office-parser/src/sheet_watermark_roundtrip_tests.rs) | 12 / 12 | 真 writer / ZIP / parser、top drawing、repeat / single、stale / external / relocated / renamed、隐藏组合、实际媒体来源、无水印 |
| [实际 IO 浏览器](../../tests/browser/sheet-watermark-office.spec.ts) 及 [fixture](../../packages/office-studio/tests/fixtures/sheet-watermark-office.mjs) | 2 / 6 | text / image / userInfo、repeat / single、全局覆盖、内容历史与连续两次真实 XLSX 重开、复制统计；仍需重建匹配 WASM 后运行 |

root 合计 49 声明 / 53 展开，运行 0；不与 Sheets 自有 model / editor / raster / scene / UI 草稿或 Docs 子任务草稿重复计数。草稿不能作为功能数或通过数。

中途全树只读静态快照：365 个累计在途文件、226 段脚本、17 个模板、13 个样式、2798 处本地引用、1484 个相对链接，错误 0，transforms=0；82 份 Rust 仅 rustfmt `--emit stdout --config skip_children=true` 语法读取通过，diff 空白检查通过。该快照不覆盖本篇及其后继续修改；没有执行类型、测试、OXC、Cargo、WASM 或产品。`HistorySavepoint` 只有一个 import；`pnpm dev` 仍先依次构建 parser / compute / writer / bridge，不能外推旧 release 的 0 警告结论。

## 继续项

全部 65 组仍未验收。Docs 共享顶层呈现继续在原子任务，Docs 作者水印、DOCX / 打印、Sheets 独立打印、原生 Strict / 外部编辑适配、真正大样本和浏览器 / Office / 两 Canvas 后端 / 输入法验收继续推进；没有将这些差异改写为最终范围缩减。周期 tile 的边缘 wrap 相对固定版从首 x/y 向右下铺排存在差异，详见 Sheets raster 证据；仍需相同输入下验收。
