# COMMON-06 / SHEET-28：独立打印与导出能力

2026-11-29。未验收；先实现、后统一测试。该共享批为正在开发的 Sheets 打印提供实际权限边界，不把编辑锁等同于打印限制。

固定 v1.6.0 打印 API 的方法与生命周期来自缓存的 [f-workbook.d.ts](../../.research.local/univer-1.6.0/packages/sheets-print/lib/types/facade/f-workbook.d.ts) 和 [f-event.d.ts](../../.research.local/univer-1.6.0/packages/sheets-print/lib/types/facade/f-event.d.ts)。完整入口、页面配置和打印流程由原 Sheets 子任务实现；本篇只说明共享输出能力，不能当作完整打印或全部权限已完成。

[workbook-output-permissions.ts](../../packages/office-studio/src/features/sheet-protection/workbook-output-permissions.ts) 是当前 Studio 用户的输出能力缓存，Pinia 按 unit 隔离，分别管理 `print` 和 `export`。默认允许，可信 host 可通过 `OfficeStudioOptions.workbookOutputPermissions` 为相应 unit 初始化；受限宿主应明确传入其授权结果。配置与内容快照、dirty 和内容历史分离，更新只能通过权限管理员 operation，使用参数/owner/generation 的 BeforeCommand 前后冻结。same-ID 关闭重开重新应用 host defaults，版本代数不重用。它没有宣称提供服务端身份、持久 ACL 或约束应用外部已经持有的文件；这些仍由既有后端需求另行推进。

Studio 接口：`getWorkbookOutputPermissions`、`getWorkbookOutputPermissionGeneration`、`setWorkbookOutputPermissions`、`assertCanPrintWorkbook`、`assertCanExportWorkbook`。Facade 的 `getOutputPermissions/setOutputPermissions` 复用同一 operation。观察事件为 `WorkbookOutputPermissionsChanged`，返回独立对象，不伪造内容/值变更。

两个 assert 都继续检查真正的 worksheet / range view 权限，包含相交 merge 足迹；能力本身不绕过内容保护。显式目标是 `{sheetId, range?}`，行列范围有有界严格 DTO 检查。未给目标时，print 对可见 sheet 逐一校验；整本 XLSX export 包含隐藏 sheet，因而校验全部 sheet。可编辑与可输出各自判断，允许查看但不能编辑的工作表可以在 print 能力允许时打印。

[useWorkspaceController.ts](../../examples/workbench/src/useWorkspaceController.ts) 在捕获 workbook 文件前与下载边界检查 export 能力，并把 permission generation 纳入准备/写出/下载的 current 判断。输出权限变化后丢弃旧文件；不会通过保存副本把权限缓存塞进文档。

[九条未运行契约](../../packages/office-studio/tests/workbook-output-permissions.contract.test.mjs) 覆盖只读与打印分离、host deny / 管理员、独立可读范围、隐藏内容、事件/历史隔离、参数/重入、getter/洞/越界、same-ID owner 和取消。草稿运行 0，未验证浏览器打印、原生 PDF 或跨用户服务端行为。

后续 [Sheets 打印 controller](SHEET-28-print-2026-11-29.md) 已按以上 capability / target / generation 接入；[原生 XLSX 页设置、打印区域/重复标题/页眉页脚/分页、printerSettings 与 ID 重绑](SHEET-28-29-COMMON-05-native-print-2026-11-29.md) 已从 None 占位推进到真实读写。Docs 共享打印与 export 则复用其现有 document permissionRules 的 print/export action，不建立第二套权限源。全部仍未验收，真实浏览器/文件/后端边界及本批明确的 native 缺口见专项记录。测试、类型、前端构建、Cargo/WASM、OXC、dev、浏览器、Office 和性能全部后置。
