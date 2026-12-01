# Sheets 作者水印、实例配置与 Office 保存

合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。

[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)

- [SHEET-19 / SHEET-29 / COMMON-05：实例水印与真实 XLSX 投影](#sheet-19-29-common-05-instance-watermark-office-2026-11-29)
- [SHEET-19：水印作者模型、实例覆盖、Ant 编辑与 Canvas](#sheet-19-watermark-2026-11-29)

<a id="sheet-19-29-common-05-instance-watermark-office-2026-11-29"></a>

<a id="sheet-19-29-common-05-instance-watermark-office-2026-11-29--sheet-19--sheet-29--common-05实例水印与真实-xlsx-投影"></a>

## SHEET-19 / SHEET-29 / COMMON-05：实例水印与真实 XLSX 投影

日期：2026-11-29。固定 `Univer v1.6.0 / eaf4cfa04fabdbcfc922c692f3450459f8a29546`。状态：开发中、未验收；所有测试、类型、构建、Cargo/WASM、OXC、dev、浏览器、Office 和性能验证后置。

本篇记录 root 的共享边界；Sheets 对话框、Canvas、入口清点及其草稿由原 Sheets 子任务分别记录，不能合并成“全部水印已验收”。Docs 的全局呈现接线由原 Docs 子任务推进，原生 DOCX / 打印和文档作者水印仍需继续开发。

<a id="sheet-19-29-common-05-instance-watermark-office-2026-11-29--固定源码事实与选择"></a>

### 固定源码事实与选择

- [Facade](../../../univer/packages/watermark/src/facade/f-univer.ts)：`FUniver.addWatermark('text'|'image', config)` 与 `deleteWatermark()` 返回原 Facade；枚举为 Text / Image / UserInfo。不能将它误实现为只改变活动工作表的内容命令。
- [服务](../../../univer/packages/watermark/src/services/watermark.service.ts)：实例级 storage、update / refresh 流，不进入单份文档内容历史。
- [插件](../../../univer/packages/watermark/src/plugin.ts)：启动设置依 user → text → image 优先；无当前 host 设置时清除旧 userInfo；render module 同时注册 Sheets / Docs，Slides / Bases 不在本任务范围。
- [渲染控制器](../../../univer/packages/watermark/src/controllers/watermark.render.controller.ts)：独立顶层层级、用户上下文、更新后标脏。固定 plugin 没有已经装配的 Ribbon 水印根；本地新增可发现入口必须单独统计。

本地保留同一实例契约，另增加显式工作簿作者配置及单历史命令。`undefined` 使用各工作簿作者设置；`null` 全实例隐藏；model 为实例覆盖。`deleteWatermark` 的 null 需保存在本地 storage，以免本地作者扩展在刷新后重新显现；这是相对固定版“移除 storage”的明确扩展。`useWorkbookWatermark` 恢复 undefined。

<a id="sheet-19-29-common-05-instance-watermark-office-2026-11-29--模型命令与保存"></a>

### 模型、命令与保存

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

<a id="sheet-19-29-common-05-instance-watermark-office-2026-11-29--导出准备与取消"></a>

### 导出准备与取消

[sheet-watermark-export.ts](../../packages/office-studio/src/features/sheet-watermark/sheet-watermark-export.ts) 复用 Sheets 的 `prepareSheetWatermarkOfficeTile`，不维护第二套文字 / 图片 / 用户绘制算法。PNG 已含 rotate / opacity，native 不能再次叠加。字体、图片与 Canvas 资源由共用 raster owner 管理。

[exportService.ts](../../packages/office-studio/src/services/exportService.ts) 将 Docs 字体与 Sheets 水印放到同一 exportGeneration / AbortController：新任务取消前一准备和 Worker，外部 signal / reset / deadline 都取消实际准备；等待期定时检查 current，过期立即 abort，不等字体 / 网络结果覆盖。准备开始前冻结完整作者快照及真实用户字段。总耗时从准备前计算，超时不在提交 Worker 时重新起算。

配置用 16MiB JSON / 100000 节点 / 32 层边界；图片作者来源保持 5MiB、16M pixels。合法 5MiB 图片的 URL 与 resource.source 两份 base64 因而不会被旧 8MiB 总 JSON 上限误拒绝。只准备 active image，外部来源嵌入后保 `resource.metadata.originalSourceUrl` 和原扩展字段。用户上下文不写入作者配置。

控制预算含实际 prepared author、PNG source、UTF-16 / UTF-8 快照及其 writer 输入；实际 tile 分配前按可用 working budget 限 backing pixels，PNG 另限 8MiB。linked image 初次准备仍复用已有 5MiB / 16M-pixel 图片服务，其解码取得实际尺寸后才可做精确输入 preflight；没有真实 heap / encoder 峰值基准，不宣称浏览器实际总峰值已达标。

临时 `officeSheetWatermarkTile` 只存在于 writer 候选；旧快照携带的同名字段在导出前丢弃。配置指纹按 typed JSON FNV64：key 依 UTF-16 顺序，字符串计 UTF-8 字节，数字用 f64 little-endian，-0 归 +0。大字符串分块宏任务让出并检查取消。该值用于防陈旧准备，不是签名或来源认证。JS / Rust 不依赖不同的 JSON 浮点拼写。

<a id="sheet-19-29-common-05-instance-watermark-office-2026-11-29--原生-xlsx-链路"></a>

### 原生 XLSX 链路

- [common contract](../../crates/office-io-common/src/sheet_watermark.rs) 及 [作者媒体检查](../../crates/office-io-common/src/sheet_watermark_image.rs)：schema / bounded JSON、实际图片字节与 MIME / 尺寸、PNG backing、source / projection DTO。source XML 32MiB、JSON state 24MiB，base64 包封作者数据，避免 data URL 的 XML escaping 放大。
- [writer](../../crates/office-writer/src/xlsx_watermark.rs)：一个真实 `xdr:sp` 矩形加 `a:blipFill`；repeat 用 `a:tile`，single 用 stretch，共用实际 PNG。它不是会被不透明 cell fill 遮住的 worksheet background；append 到已有 chart drawing 末尾，独立 shapeId / relationship，PNG 全书只写一次。普通隐藏 sheet 也有投影，formula-calendar helper 不加投影。
- `WorksheetAxisPlan.pixel_extent` 从 compact runs 计算矩形范围，合并手动 / filter / outline 隐藏原因；重叠隐藏不重复扣除，不枚举 row × column 网格。绝对 native EMU 使用有界 i64，独立于旧 chart u32 helper。
- 作者 source 通过 workbook customXml typed relationship 写入；每个 worksheet native ID、shapeId、anchor fingerprint 与 media fingerprint 共同证明当前投影。
- [parser](../../crates/office-parser/src/sheet_watermark_sidecar.rs)：从 OPC 关系发现 source、worksheet drawing 和 image，可 relocate；显式区分 SpreadsheetML / xdr / DrawingML / relationship 命名空间。保留 source 的当前 native 投影证明后才恢复作者数据；外部图片关系、改 geometry / fill / PNG、重复 source 或没有任何当前 owner 都明确失败，不静默恢复旧作者设置。原文件字节没有被修改。

原生规格依据为 Microsoft 的 [DrawingML Tile](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.tile?view=openxml-3.0.1)、[BlipFill](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.blipfill?view=openxml-3.0.1) 与 [AbsoluteAnchor](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.spreadsheet.absoluteanchor?view=openxml-3.0.1)，查阅 2026-11-29。native 的原点相对 worksheet；本地实例层原点固定于 viewport，两者随滚动的视觉语义不同，不能仅凭写出 XML 宣称 Office 视觉等价。外部应用重写 anchor 或重编码 PNG 可能触发保守陈旧拒绝；独立 Office 样本行为尚未验收。

<a id="sheet-19-29-common-05-instance-watermark-office-2026-11-29--草稿与检查"></a>

### 草稿与检查

| root 文件 | 声明 / 展开 | 覆盖 |
| --- | ---: | --- |
| [shared contract](../../packages/office-studio/tests/sheet-watermark-shared.contract.test.js) | 18 / 18 | 全实例 / 多工作簿 / 多 studio、storage、启动配置、BeforeCommand / getter / 重入、取消、事件、Docs 桥、公共重开 / view、跨语言指纹 |
| [export contract](../../packages/office-studio/tests/sheet-watermark-export.contract.test.js) | 9 / 9 | 双向取代 Docs / Sheets 准备、signal / timeout / stale、冻结作者副本、UTF-8 与工作预算；mock raster / Worker，不冒充真实 IO |
| [common Rust](../../crates/office-io-common/src/sheet_watermark_tests.rs) | 8 / 8 | schema、source XML、actual resource、数字身份 / -0、native projection、PNG / 像素 / 几何边界 |
| [parser ZIP](../../crates/office-parser/src/sheet_watermark_roundtrip_tests.rs) | 12 / 12 | 真 writer / ZIP / parser、top drawing、repeat / single、stale / external / relocated / renamed、隐藏组合、实际媒体来源、无水印 |
| [实际 IO 浏览器](../../tests/browser/sheet-watermark-office.spec.ts) 及 [fixture](../../packages/office-studio/tests/fixtures/sheet-watermark-office.js) | 2 / 6 | text / image / userInfo、repeat / single、全局覆盖、内容历史与连续两次真实 XLSX 重开、复制统计；仍需重建匹配 WASM 后运行 |

root 合计 49 声明 / 53 展开，运行 0；不与 Sheets 自有 model / editor / raster / scene / UI 草稿或 Docs 子任务草稿重复计数。草稿不能作为功能数或通过数。

中途全树只读静态快照：365 个累计在途文件、226 段脚本、17 个模板、13 个样式、2798 处本地引用、1484 个相对链接，错误 0，transforms=0；82 份 Rust 仅 rustfmt `--emit stdout --config skip_children=true` 语法读取通过，diff 空白检查通过。该快照不覆盖本篇及其后继续修改；没有执行类型、测试、OXC、Cargo、WASM 或产品。`HistorySavepoint` 只有一个 import；`pnpm dev` 仍先依次构建 parser / compute / writer / bridge，不能外推旧 release 的 0 警告结论。

<a id="sheet-19-29-common-05-instance-watermark-office-2026-11-29--继续项"></a>

### 继续项

全部 65 组仍未验收。Docs 共享顶层呈现继续在原子任务，Docs 作者水印、DOCX / 打印、Sheets 独立打印、原生 Strict / 外部编辑适配、真正大样本和浏览器 / Office / 两 Canvas 后端 / 输入法验收继续推进；没有将这些差异改写为最终范围缩减。周期 tile 的边缘 wrap 相对固定版从首 x/y 向右下铺排存在差异，详见 Sheets raster 证据；仍需相同输入下验收。

---

<a id="sheet-19-watermark-2026-11-29"></a>

<a id="sheet-19-watermark-2026-11-29--sheet-19水印作者模型实例覆盖ant-编辑与-canvas"></a>

## SHEET-19：水印作者模型、实例覆盖、Ant 编辑与 Canvas

日期：2026-11-29。参考 Univer v1.6.0，固定 commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。本批续接既有图片/affine 结果，仅记录新增水印链路。**未验收；测试、类型检查、前端构建、Rust/WASM、dev、浏览器、Office 重开与性能基准均未运行。** 共享实例/Facade/Office IO 由主线另行记录，不能把这里的 Canvas helper 当成完整原生文件验收。

<a id="sheet-19-watermark-2026-11-29--固定来源入口清点与分类"></a>

### 固定来源、入口清点与分类

| 固定来源 | 已核实的契约 | 本地处理与差异 |
| --- | --- | --- |
| [plugin.ts](../../../univer/packages/watermark/src/plugin.ts) | 独立插件；先取 user/text/image 注册配置，再读实例 localStorage；为各产品注册 render module | 本批负责 Sheets；同实例覆盖配置由共享 Pinia 管理，作者配置另存于 workbook |
| [common/const.ts](../../../univer/packages/watermark/src/common/const.ts) | 三组默认值；MENU/PANEL/PANEL_FOOTER 仅常量 | 常量名称不算已装配菜单；本地补明确标记的工作簿编辑入口 |
| [WatermarkService](../../../univer/packages/watermark/src/services/watermark.service.ts) | get/update/delete 配置、刷新通知与实例存储 | 实例 operation 与作者内容 command 分开，避免写入每个工作簿历史 |
| [WatermarkRenderController](../../../univer/packages/watermark/src/controllers/watermark.render.controller.ts) | 顶层 WatermarkLayer；配置变化使主组件 dirty；userInfo 使用当前用户 | 本地 raster cache、版本与资源生命周期由 Canvas controller 持有 |
| [Facade](../../../univer/packages/watermark/src/facade/f-univer.ts) | `addWatermark('text'|'image', config)`、`deleteWatermark()` 返回当前实例；暴露一个枚举 | 共享 FOffice 保持实例 scope；工作簿作者 API 和 reset 是本地扩展 |
| [type.ts](../../../univer/packages/engine-render/src/components/sheets/watermark/type.ts) | 3 个枚举成员；general/text/image/userInfo DTO | 保留全部字段；另加 schema version 与可离线重开的图片 resource |
| [util.ts](../../../univer/packages/engine-render/src/components/sheets/watermark/util.ts) | Arial；文字 alphabetic baseline、图片左上角为旋转原点；文字/图片重复周期；userInfo 实际仅绘 name，其余三字段为注释 | 共用真实 Canvas 度量、旋转和 alpha；本地可显示显式传入的其余用户字段，不伪造资料 |
| [WatermarkLayer](../../../univer/packages/engine-render/src/components/sheets/watermark/watermark-layer.ts) | 配置驱动顶层绘制；图片独立加载 | 本地可取消解码、释放旧 bitmap，并将同一绘制数据交给两种后端 |

本固定插件没有注册 Ribbon/menu/command；常驻根、插件菜单根、上下文根、溢出专属根均为 **0**。公开 Facade 是 **2 个方法**，另有 **1 个枚举出口、3 个枚举成员**，不能与菜单项相加。固定插件同时覆盖 Docs 等产品，不把本批 Sheets 接线记为 Docs 水印完成。

本地 [sheet-ribbon.ts](../../packages/office-studio/src/components/spreadsheet/sheet-ribbon.ts) 新增 **1 个扩展根 + 3 个子项**，没有新增上下文根或专属溢出命令；通用 Ribbon 仍负责窄屏收纳。常规 Ribbon 根增量为 1，完整数量由全局入口清单复核。

| 入口 | 位置与布局 | 显隐/可执行条件 | 命令 |
| --- | --- | --- | --- |
| 水印 | View `order:40` → Display `order:0`；根 `order:.75`；classic 按统一排序落在背景图 `.5` 之后；grid row 1 / column 4 / rowSpan 2，显示标签 | 有可访问 sheet；可作者编辑或可恢复实例委托 | `sheet.menu.watermark`，纯菜单 |
| 设置水印 | 根菜单第 1 项 | 活跃工作台、全部 sheet 可查看/编辑、无冲突弹窗与组合输入 | `sheet.operation.open-watermark` |
| 删除工作簿水印 | 第 2 项 | 上述作者条件且存在作者水印 | `sheet.command.delete-watermark` |
| 使用工作簿水印 | 第 3 项 | 有实例 model 或显式 null 才显示；本地视图 operation，受宿主/输入状态限制，可在作者只读时恢复委托 | `sheet.operation.use-workbook-watermark` |

<a id="sheet-19-watermark-2026-11-29--字段与默认值"></a>

### 字段与默认值

固定 general 有 **7** 字段：`x/y/repeat/spacingX/spacingY/rotate/opacity`。font 有 **5** 字段：`fontSize/color/bold/italic/direction`。text 共 **13** 字段，image **12** 字段，userInfo **16** 字段；跨类型去重字段为 **22** 个。枚举、字段、控件与测试数量各用自己的口径。

- general 默认 x=60、y=36、repeat=true、spacingX=200、spacingY=100、rotate=0、opacity=.15。
- text 默认空 content、16px Arial、`rgb(0,0,0)`、非粗斜、ltr。
- image 默认空 url、100×100、锁比、originRatio=1。
- userInfo 默认仅 name=true、y=60、rotate=−30，其余继承文字/通用默认值。

[领域 DTO](../../packages/office-studio/src/domain/sheet-watermark.ts) 不保存 DOM、Canvas、Image 或运行时用户资料。`version:1` 是本地 schema；`image.resource` 复用现有真实媒体合同。用户上下文可提供 name/email/phone/uid，默认只以实际 currentUserId 作为本地 name/uid；缺失字段不生成替代数据。

<a id="sheet-19-watermark-2026-11-29--作者内容实例配置与持久化边界"></a>

### 作者内容、实例配置与持久化边界

[模型归一化](../../packages/office-studio/src/features/sheet-watermark/sheet-watermark-model.ts) 先拒绝非有限/有环 JSON、getter、symbol、非普通实例、数组洞及无效 UTF-16，再 clone。保留作者显式提供的 inactive profiles，规范缺省 text content；总 JSON 16MiB、深度 32、节点 100k，媒体继续使用既有 5MiB/图片像素合同。URL 与 resource.source 不一致时拒绝。坐标、间距、旋转、字体、alpha、ratio 与有效锁比高度有有限范围检查；颜色目前验证长度、非空及控制字符，完整 CSS 色彩语义仍由实际 Canvas 行为决定，未验收。

[作者命令](../../packages/office-studio/src/api/sheet-watermark-commands.ts) 共用注册、权限和工作簿内容历史：set/delete 修改 workbook.watermark，`recalculate:false`，不修改 cells；open 仅操作视图。命令检查整个工作簿的 worksheet view/edit 权限、unit/sheet 身份、revision、history generation、当前用户、原作者配置与原始参数。BeforeCommand 的共享冻结由主线配合；命令自身先严格解析 DTO 再读签名。内容资源事件为 `SheetWatermarkChanged {scope:'workbook',unitId,watermark}`，不发布虚假的 SheetValueChanged。

[编辑宿主](../../packages/office-studio/src/components/spreadsheet/use-sheet-watermark.ts) 同时支持 Studio 与 standalone：文件/用户/激活切换会取消旧任务；异步准备后再次检查来源，单次提交；命令观察者若产生较新 revision，不回传旧视图、不复写选区。单独的宿主代数及候选签名覆盖离开后重返、同 ID 替换与原地观察者修改。no-op 应用与取消不增加历史，关闭动画后只向仍匹配的宿主归还焦点。standalone 删除使用显式 null，避免 adapter 把 omission 解释为保留旧作者水印。

实例范围另用 undefined / null / model 三态：undefined 委托作者；null 显式隐藏；model 覆盖。Canvas 严格区分三者。作者修改不自动 reset 实例；弹窗提供明确“使用工作簿水印”。实例状态、localStorage、固定 Facade 与保存有效快照由主线模块持有，未混入本文作者历史。

`ExcelWorkbench` 的 save/export 事件继续传 detached **作者**视图。共享宿主会先应用此视图，因此 effective projection 必须在共享文件服务捕获后的 detached 模型上进行；否则可能把全局覆盖写回作者。该边界已与主线交接。当前没有独立 Sheets 打印生产链路；SHEET-28 及水印打印/PDF 继续是待开发/未验收项，未添加提示式打印入口。

<a id="sheet-19-watermark-2026-11-29--媒体ui-与渲染"></a>

### 媒体、UI 与渲染

[图片准备](../../packages/office-studio/src/features/sheet-watermark/sheet-watermark-io.ts) 只为 active image profile 准备真实字节。HTTP 来源离线嵌入后同步更新 url/resource.source，把原地址合并到 `resource.metadata.originalSourceUrl`；保留已有 opaque metadata。text/userInfo 的 inactive image URL 不发起下载。准备始终返回独立模型，取消或 stale 不发布部分结果。

[Ant 对话框](../../packages/office-studio/src/components/spreadsheet/SheetWatermarkDialog.vue) 包含三类型及全部通用/字体/图片/用户字段；所有交互控件使用 antdv-next Form/FormItem、Input/TextArea、Select、InputNumber、ColorPicker、Checkbox、Slider、Upload、Modal、Button、Alert。主题沿统一 ConfigProvider/token。组合输入期间不提交、不用 Escape 关闭；编辑器的剪贴板、绘图、筛选/验证、其他弹窗和回焦路径有水印 owner 阻塞。

[编辑草稿](../../packages/office-studio/src/features/sheet-watermark/sheet-watermark-editor-draft.ts) 将临时 inactive 默认控件与作者数据区分：未触及的缺省 profile 不因打开对话框而写入；真正修改的 inactive profile 保留。[实际预览](../../packages/office-studio/src/components/spreadsheet/SheetWatermarkPreview.vue) 与主画布共用栅格逻辑，传同一可选用户资料，创建标准 render surface，优先 WebGPU、失败回退 Canvas2D。

[共享 raster](../../packages/office-studio/src/features/sheet-watermark/sheet-watermark-raster.ts) 使用浏览器真实 font metrics：文字原点为 baseline，图片原点为左上；alpha/rotation 烘入透明 tile。文字周期取 measured advance + spacingX、fontSize + spacingY；图片使用实际锁比/独立高宽。浮点逻辑周期与整数 PNG backing 分开；重复 phase 为 x/y，非重复 tile 使用旋转后 AABB。viewport backing 使用 DPR，但 origin/period 始终为 CSS 像素。

render cache 持有解码、tile 与 viewport，配置变化取消并释放旧结果；字体等待可 abort，解码后清空 image.src，失败/取消/销毁清空 bitmap backing。keep-alive 失活清缓存，零尺寸不触发永久错误，临时超过 viewport 预算后缩小可重新绘制。[主场景](../../packages/office-studio/src/rendering/spreadsheet/scene.ts) 把同一个 viewport image 追加在内容/行列头之上，不随滚动或 zoom 平移；编辑内核后续覆盖层仍在其上。没有第二套 renderer 或公式引擎。

当前 raster 为主线程浏览器平台服务，tile/viewport 各有 16,777,216 像素上限，tile draw 上限 4096；没有依据宣称此同步路径已满足 50ms 或大任务指标。Office helper 在编码前让出宏任务，拒绝 stale/abort；PNG 上限 8MiB。可选 `maxWorkingBytes` 在 tile/renderer 解码分配前扣作者/用户 JSON 的 UTF-16 与 UTF-8、已准备图片的解码估算及 64KiB，剩余按 20 bytes/backing-pixel 保守预留 Canvas/PNG/base64，限制实际 tile 的 maxPixels。链接图片的既有 IO 可能在该检查前按 5MiB/像素界限解码一次；这不是浏览器实际总峰值的测量或零拷贝承诺。

主线使用的接口为 `prepareSheetWatermarkOfficeTile(model,{signal?,current?,userName?,user?,maxWorkingBytes?}) -> {watermark,tile:{source,width,height,offsetX,offsetY,repeat}}`，必返回 tile；空内容可返回透明 1×1。返回 PNG 已带 alpha/rotation，调用者不得重复叠加。width/height/offset 是逻辑浮点，不能用 PNG 整数尺寸覆盖周期。Office 原生 drawing、rels、tile 变换、custompart 来源及真实重开由主线补齐与验收。

<a id="sheet-19-watermark-2026-11-29--草稿静态检查与剩余差异"></a>

### 草稿、静态检查与剩余差异

| 草稿 | 声明数 | 待验证的行为 |
| --- | ---: | --- |
| [model / DTO / IO](../../packages/office-studio/tests/sheet-watermark-model.contract.test.js) | 19 | 默认值、schema/UTF-16/JSON/媒体预算、无变化草稿、host DTO、active-only 下载、metadata 与 stale |
| [raster / lifecycle](../../packages/office-studio/tests/sheet-watermark-raster.contract.test.js) | 21 | baseline、RTL、浮点周期、rotation/alpha/ratio、DPR、wrap、取消/释放/预算、缓存与 resize 恢复 |
| [author command / editor](../../packages/office-studio/tests/sheet-watermark-editor.contract.test.js) | 16 | set/edit/delete、undo/redo、事件、权限/host、BeforeCommand、owner替换、standalone/no-op、较新观察者与回焦 |
| [scene](../../packages/office-studio/tests/rendering/sheet-watermark-scene.contract.test.js) | 3 | 顶层 image、冻结/滚动/zoom 的固定 viewport 原点、无水印时原场景保持 |
| [实际工作台浏览器](../../packages/office-studio/tests/sheet-watermark-workbench.browser.test.js)及[夹具](../../packages/office-studio/tests/fixtures/sheet-watermark.html) | 9 | Ant 上传/配置/用户资料、历史与重开、主题/焦点、合成 composition、实例 reset、切表、实际两后端；没有 GPU 时只跳过 GPU 场景 |

共 **68 条声明**，全部未运行；共享实例/Facade/Rust/native 草稿不计入此数。模型 mock 与 Canvas context mock 只用于待运行契约，不能证明浏览器像素、真实字体 shaping 或 Office 显示效果。合成 composition 不替代 Windows IME。

本批最终只读静态检查：22 个生产/草稿/夹具文件的 22 段脚本语法、4 个 Vue 模板、4 段样式、377 个本地引用、本文 25 个本地链接（含 8 个固定源码路径）与 68 条顶层声明计数均未发现错误；5 个 mjs 草稿分别通过 `node --check`。4 个已跟踪改动文件的 `git diff --check` 无错误，新水印组件未引入原生 form/input/button/textarea/select 或 contenteditable。未执行任何测试、类型检查或产品模块加载；这些结果不证明运行行为、Office 保真或性能达标。

仍需核实/验收：固定 renderer 从首 x/y 只向右下迭代，而本地使用周期 tile 并 wrap 旋转溢出，首边缘可能出现周期延续，不能声称像素相同；原生 Office worksheet 坐标没有相同的 viewport 固定原点，需单独记录文件行为；inherit/RTL/CJK/emoji 的真实度量、字体回退与主题、Windows IME、图片异常、两后端设备丢失及窄屏溢出均待浏览器运行；真实 XLSX/PDF/打印、独立重开、大样本主线程时间/传输/JS-WASM-GPU 内存也未验收。SHEET-19、SHEET-28、COMMON-11/12 与完整 65 组目标不因这些草稿而标为完成。
