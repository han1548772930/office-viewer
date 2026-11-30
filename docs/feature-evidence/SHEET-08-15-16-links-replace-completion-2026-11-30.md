# SHEET-08 / 15 / 16 链接及批量替换续接

日期：2026-11-30。固定对照 `E:\rust_test\univer`，v1.6.0 提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。本记录覆盖原线程 `01a22c44-bc7d-7533-93d1-1b002101ca6f` 未收尾链接与本轮增量；全部保持未验收。

## 固定入口及可观察契约

- `packages/sheets-hyper-link/src/services/parser.service.ts`：`gid`、`range`、`rangeid`、`unitid`，名称 ID 查询和工作簿/活动表目标。
- `packages/sheets-hyper-link/src/facade/f-workbook.ts`：`getUrlOfDefineName`、`parseSheetHyperlink`；UI 包同名 Facade 提供导航。
- `packages/sheets-hyper-link/src/facade/f-range.ts`：`getHyperLinks` 每格最多返回首个链接；`updateHyperLink` 省略提示保留、空串清除；无参数 `cancelHyperLink` 移除每格首链接。虽公开注释写“全部”，固定实现实际只遍历这些首链接，本项目保留该可观察细节，一次批量事务执行。
- `packages/sheets-hyper-link-ui/src/controllers/popup.controller.ts`：文字命中、悬浮打开与编辑入口；原 Ribbon 常驻和右键入口继续沿用既有清点。
- `packages/sheets-find-replace/src/commands/commands/sheet-replace.command.ts`：多格替换合并内容历史；模型和源格式由真实单元格 mutation 保持。

## 已落盘链路

[链接模型](../../packages/office-studio/src/features/sheet-workbench/sheet-hyperlink.ts) 接入共享名称目录及公式 AST，支持稳定名称 ID、名称别名、工作表局部作用域、原生 `#Name`/`#'Sheet'!Name`，拒绝循环名称和非范围表达式。存储保留名称身份，后续定义地址变化无需重新编辑链接。已打开的其他工作簿通过显式 resolver 解析 `unitid`；同簿 ID 规范化时去掉冗余 unit 参数。

[Facade](../../packages/office-studio/src/api/facade.ts) 补上述两项固定工作簿方法，导航先核对目标工作簿/表/完整范围权限再切换与选择。原局部富文本链接、样式、tooltip、独立 ID、编辑及单次范围移除复用既有命令与内容历史；内部快照保存/重开保留作者数据。[轴变换](../../packages/office-studio/src/features/sheet-workbench/sheet-axis-structure-resources.ts)、[单格移位](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-shift-resources.ts)、[剪切](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard-references.ts) 和[工作表引用](../../packages/office-studio/src/features/sheet-workbench/sheet-worksheet-references.ts) 不将名称链接固化为当时的普通地址。

[Canvas](../../packages/office-studio/src/components/spreadsheet/SpreadsheetCanvas.vue) 和 [Ant Popover](../../packages/office-studio/src/components/spreadsheet/SheetHyperlinkPopup.vue) 用实际文字片段命中显示链接标签、目标及提示，提供打开/编辑；检查源范围查看权限，编辑检查验证规则和编辑权限。跨弹层移动有受控关闭，切表、内容/用户变化、失活和卸载清理。编辑回到原链接跨度，修改后使用单一命令和历史，恢复画布焦点。控件由统一 ConfigProvider 主题管理。

[XLSX 写出](../../crates/office-writer/src/xlsx_rich_links.rs) 将定义名称 ID 投影为原生名称 location，局部名称带原生表限定。运行时 `unitid` 没有外部文件路径时保存在带内容指纹与原生目标校验的 worksheet extension，不生成错误原生文件链接；用户在本项目重开目标 unit 后仍可导航。标准 XLSX 每格只有一个原生目标，多链接保留局部作者扩展并给出既有 `RICH_CELL_HYPERLINK_PROJECTION` 诊断。未把扩展保留称为第三方 Excel 支持全部局部链接或运行时跨 unit 原生互操作。

[替换模型](../../packages/office-studio/src/features/sheet-find-replace/sheet-find-replace.ts) 输出可让出的逐格候选，使用真实文字区间由右到左更新富文本，保留未改文字、字体、局部链接及来源 ID。忽略大小写时映射折叠字符到原 UTF-16 边界，避免 `İ` 等展开字符误删后续文字。[异步准备](../../packages/office-studio/src/features/sheet-find-replace/sheet-find-query.ts) 按实际工作量更新进度并让出事件循环；取消、选区/查询/内容/主体变化拒绝旧候选，不发布部分内容。工作台候选应用仍通过全部权限、数据验证、异步公式准备和单次内容历史。

## 数量、验证及剩余边界

本批常规 Ribbon、扩展根和溢出根增量均为 0。悬浮弹层新增 2 项动作（打开/编辑）；原 tooltip 改为可操作 Popover；固定工作簿 Facade 新增 2 项方法。既有 `navigateToSheetHyperlink` 是增强，不重复计数。数量不作为功能等价证据。

只读语法检查覆盖 14 个 TS/Vue 生产文件，未发现脚本或模板语法错误；`git diff --check` 无空白错误。新增契约覆盖名称/别名/循环/动态地址、跨 unit resolver 与导航、范围替换格式和链接保留、大小写展开、取消及 stale 拒绝。原生 Rust 草稿补名称 location、局部跨度及运行时 unit 保留；浏览器草稿补真实 Popover 编辑及回焦。均未运行；类型、构建、Rust/WASM、浏览器和 Office 重开由统一验证阶段执行。

30 个 Sheets 功能组的现有入口/分层实现继续沿用全局清单，不因本批重复实现旧透视、查找 Worker、复制/写出或其他已落盘模块。静态快速核对未找到本批功能域中的提示型空命令或永久禁用替代品，但不能据此声明全量等价。允许进入统一运行测试，优先复现用户报告的 XLS/XLSX 读取异常；真实 Office 原生行为、大型数组/复杂对象交互、不同用户权限、两渲染后端、IME 和同数据集性能均须按测试结果更新。
