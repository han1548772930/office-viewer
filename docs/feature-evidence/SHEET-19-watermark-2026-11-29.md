# SHEET-19：水印作者模型、实例覆盖、Ant 编辑与 Canvas

日期：2026-11-29。参考 Univer v1.6.0，固定 commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。本批续接既有图片/affine 结果，仅记录新增水印链路。**未验收；测试、类型检查、前端构建、Rust/WASM、dev、浏览器、Office 重开与性能基准均未运行。** 共享实例/Facade/Office IO 由主线另行记录，不能把这里的 Canvas helper 当成完整原生文件验收。

## 固定来源、入口清点与分类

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

## 字段与默认值

固定 general 有 **7** 字段：`x/y/repeat/spacingX/spacingY/rotate/opacity`。font 有 **5** 字段：`fontSize/color/bold/italic/direction`。text 共 **13** 字段，image **12** 字段，userInfo **16** 字段；跨类型去重字段为 **22** 个。枚举、字段、控件与测试数量各用自己的口径。

- general 默认 x=60、y=36、repeat=true、spacingX=200、spacingY=100、rotate=0、opacity=.15。
- text 默认空 content、16px Arial、`rgb(0,0,0)`、非粗斜、ltr。
- image 默认空 url、100×100、锁比、originRatio=1。
- userInfo 默认仅 name=true、y=60、rotate=−30，其余继承文字/通用默认值。

[领域 DTO](../../packages/office-studio/src/domain/sheet-watermark.ts) 不保存 DOM、Canvas、Image 或运行时用户资料。`version:1` 是本地 schema；`image.resource` 复用现有真实媒体合同。用户上下文可提供 name/email/phone/uid，默认只以实际 currentUserId 作为本地 name/uid；缺失字段不生成替代数据。

## 作者内容、实例配置与持久化边界

[模型归一化](../../packages/office-studio/src/features/sheet-watermark/sheet-watermark-model.ts) 先拒绝非有限/有环 JSON、getter、symbol、非普通实例、数组洞及无效 UTF-16，再 clone。保留作者显式提供的 inactive profiles，规范缺省 text content；总 JSON 16MiB、深度 32、节点 100k，媒体继续使用既有 5MiB/图片像素合同。URL 与 resource.source 不一致时拒绝。坐标、间距、旋转、字体、alpha、ratio 与有效锁比高度有有限范围检查；颜色目前验证长度、非空及控制字符，完整 CSS 色彩语义仍由实际 Canvas 行为决定，未验收。

[作者命令](../../packages/office-studio/src/api/sheet-watermark-commands.ts) 共用注册、权限和工作簿内容历史：set/delete 修改 workbook.watermark，`recalculate:false`，不修改 cells；open 仅操作视图。命令检查整个工作簿的 worksheet view/edit 权限、unit/sheet 身份、revision、history generation、当前用户、原作者配置与原始参数。BeforeCommand 的共享冻结由主线配合；命令自身先严格解析 DTO 再读签名。内容资源事件为 `SheetWatermarkChanged {scope:'workbook',unitId,watermark}`，不发布虚假的 SheetValueChanged。

[编辑宿主](../../packages/office-studio/src/components/spreadsheet/use-sheet-watermark.ts) 同时支持 Studio 与 standalone：文件/用户/激活切换会取消旧任务；异步准备后再次检查来源，单次提交；命令观察者若产生较新 revision，不回传旧视图、不复写选区。单独的宿主代数及候选签名覆盖离开后重返、同 ID 替换与原地观察者修改。no-op 应用与取消不增加历史，关闭动画后只向仍匹配的宿主归还焦点。standalone 删除使用显式 null，避免 adapter 把 omission 解释为保留旧作者水印。

实例范围另用 undefined / null / model 三态：undefined 委托作者；null 显式隐藏；model 覆盖。Canvas 严格区分三者。作者修改不自动 reset 实例；弹窗提供明确“使用工作簿水印”。实例状态、localStorage、固定 Facade 与保存有效快照由主线模块持有，未混入本文作者历史。

`ExcelWorkbench` 的 save/export 事件继续传 detached **作者**视图。共享宿主会先应用此视图，因此 effective projection 必须在共享文件服务捕获后的 detached 模型上进行；否则可能把全局覆盖写回作者。该边界已与主线交接。当前没有独立 Sheets 打印生产链路；SHEET-28 及水印打印/PDF 继续是待开发/未验收项，未添加提示式打印入口。

## 媒体、UI 与渲染

[图片准备](../../packages/office-studio/src/features/sheet-watermark/sheet-watermark-io.ts) 只为 active image profile 准备真实字节。HTTP 来源离线嵌入后同步更新 url/resource.source，把原地址合并到 `resource.metadata.originalSourceUrl`；保留已有 opaque metadata。text/userInfo 的 inactive image URL 不发起下载。准备始终返回独立模型，取消或 stale 不发布部分结果。

[Ant 对话框](../../packages/office-studio/src/components/spreadsheet/SheetWatermarkDialog.vue) 包含三类型及全部通用/字体/图片/用户字段；所有交互控件使用 antdv-next Form/FormItem、Input/TextArea、Select、InputNumber、ColorPicker、Checkbox、Slider、Upload、Modal、Button、Alert。主题沿统一 ConfigProvider/token。组合输入期间不提交、不用 Escape 关闭；编辑器的剪贴板、绘图、筛选/验证、其他弹窗和回焦路径有水印 owner 阻塞。

[编辑草稿](../../packages/office-studio/src/features/sheet-watermark/sheet-watermark-editor-draft.ts) 将临时 inactive 默认控件与作者数据区分：未触及的缺省 profile 不因打开对话框而写入；真正修改的 inactive profile 保留。[实际预览](../../packages/office-studio/src/components/spreadsheet/SheetWatermarkPreview.vue) 与主画布共用栅格逻辑，传同一可选用户资料，创建标准 render surface，优先 WebGPU、失败回退 Canvas2D。

[共享 raster](../../packages/office-studio/src/features/sheet-watermark/sheet-watermark-raster.ts) 使用浏览器真实 font metrics：文字原点为 baseline，图片原点为左上；alpha/rotation 烘入透明 tile。文字周期取 measured advance + spacingX、fontSize + spacingY；图片使用实际锁比/独立高宽。浮点逻辑周期与整数 PNG backing 分开；重复 phase 为 x/y，非重复 tile 使用旋转后 AABB。viewport backing 使用 DPR，但 origin/period 始终为 CSS 像素。

render cache 持有解码、tile 与 viewport，配置变化取消并释放旧结果；字体等待可 abort，解码后清空 image.src，失败/取消/销毁清空 bitmap backing。keep-alive 失活清缓存，零尺寸不触发永久错误，临时超过 viewport 预算后缩小可重新绘制。[主场景](../../packages/office-studio/src/rendering/spreadsheet/scene.ts) 把同一个 viewport image 追加在内容/行列头之上，不随滚动或 zoom 平移；编辑内核后续覆盖层仍在其上。没有第二套 renderer 或公式引擎。

当前 raster 为主线程浏览器平台服务，tile/viewport 各有 16,777,216 像素上限，tile draw 上限 4096；没有依据宣称此同步路径已满足 50ms 或大任务指标。Office helper 在编码前让出宏任务，拒绝 stale/abort；PNG 上限 8MiB。可选 `maxWorkingBytes` 在 tile/renderer 解码分配前扣作者/用户 JSON 的 UTF-16 与 UTF-8、已准备图片的解码估算及 64KiB，剩余按 20 bytes/backing-pixel 保守预留 Canvas/PNG/base64，限制实际 tile 的 maxPixels。链接图片的既有 IO 可能在该检查前按 5MiB/像素界限解码一次；这不是浏览器实际总峰值的测量或零拷贝承诺。

主线使用的接口为 `prepareSheetWatermarkOfficeTile(model,{signal?,current?,userName?,user?,maxWorkingBytes?}) -> {watermark,tile:{source,width,height,offsetX,offsetY,repeat}}`，必返回 tile；空内容可返回透明 1×1。返回 PNG 已带 alpha/rotation，调用者不得重复叠加。width/height/offset 是逻辑浮点，不能用 PNG 整数尺寸覆盖周期。Office 原生 drawing、rels、tile 变换、custompart 来源及真实重开由主线补齐与验收。

## 草稿、静态检查与剩余差异

| 草稿 | 声明数 | 待验证的行为 |
| --- | ---: | --- |
| [model / DTO / IO](../../packages/office-studio/tests/sheet-watermark-model.contract.test.mjs) | 19 | 默认值、schema/UTF-16/JSON/媒体预算、无变化草稿、host DTO、active-only 下载、metadata 与 stale |
| [raster / lifecycle](../../packages/office-studio/tests/sheet-watermark-raster.contract.test.mjs) | 21 | baseline、RTL、浮点周期、rotation/alpha/ratio、DPR、wrap、取消/释放/预算、缓存与 resize 恢复 |
| [author command / editor](../../packages/office-studio/tests/sheet-watermark-editor.contract.test.mjs) | 16 | set/edit/delete、undo/redo、事件、权限/host、BeforeCommand、owner替换、standalone/no-op、较新观察者与回焦 |
| [scene](../../packages/office-studio/tests/rendering/sheet-watermark-scene.contract.test.mjs) | 3 | 顶层 image、冻结/滚动/zoom 的固定 viewport 原点、无水印时原场景保持 |
| [实际工作台浏览器](../../packages/office-studio/tests/sheet-watermark-workbench.browser.test.mjs)及[夹具](../../packages/office-studio/tests/fixtures/sheet-watermark.html) | 9 | Ant 上传/配置/用户资料、历史与重开、主题/焦点、合成 composition、实例 reset、切表、实际两后端；没有 GPU 时只跳过 GPU 场景 |

共 **68 条声明**，全部未运行；共享实例/Facade/Rust/native 草稿不计入此数。模型 mock 与 Canvas context mock 只用于待运行契约，不能证明浏览器像素、真实字体 shaping 或 Office 显示效果。合成 composition 不替代 Windows IME。

本批最终只读静态检查：22 个生产/草稿/夹具文件的 22 段脚本语法、4 个 Vue 模板、4 段样式、377 个本地引用、本文 25 个本地链接（含 8 个固定源码路径）与 68 条顶层声明计数均未发现错误；5 个 mjs 草稿分别通过 `node --check`。4 个已跟踪改动文件的 `git diff --check` 无错误，新水印组件未引入原生 form/input/button/textarea/select 或 contenteditable。未执行任何测试、类型检查或产品模块加载；这些结果不证明运行行为、Office 保真或性能达标。

仍需核实/验收：固定 renderer 从首 x/y 只向右下迭代，而本地使用周期 tile 并 wrap 旋转溢出，首边缘可能出现周期延续，不能声称像素相同；原生 Office worksheet 坐标没有相同的 viewport 固定原点，需单独记录文件行为；inherit/RTL/CJK/emoji 的真实度量、字体回退与主题、Windows IME、图片异常、两后端设备丢失及窄屏溢出均待浏览器运行；真实 XLSX/PDF/打印、独立重开、大样本主线程时间/传输/JS-WASM-GPU 内存也未验收。SHEET-19、SHEET-28、COMMON-11/12 与完整 65 组目标不因这些草稿而标为完成。
