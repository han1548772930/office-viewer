# DOC-20 实例水印接入 Docs Canvas 顶层

日期：2026-11-29。状态：**开发中、未验收**。本批接入主线共享实例水印、现有 `SheetWatermarkRenderCache` 与真实 Docs 重绘链，不增加独立内容历史或另一份水印光栅算法。没有新增顶部入口、领域持久字段、Office / Worker 协议或商业依赖；全部 65 组仍未验收。测试、类型、前端 / Rust / WASM 构建、dev、浏览器、Office 和性能继续后置。

续接：[第十二批作者水印、原生投影与分页打印](DOC-20-21-22-author-watermark-print-2026-11-29.md) 已继续实现领域作者规则与输出链；下文“没有作者字段”等描述保留第十一批当时状态，不据后续实现改写本批历史计数或验收结论。

## 固定来源和范围

固定 Univer v1.6.0：`eaf4cfa04fabdbcfc922c692f3450459f8a29546`，只读 `E:\rust_test\univer`。本批读取以下真实源码：

| 路径 / 符号 | 已核实事实 |
| --- | --- |
| `packages/watermark/src/plugin.ts::_initRenderDependencies` | 同一 WatermarkRenderController 注册给 UNIVER_SHEET / UNIVER_DOC；另列 SLIDE / BASE 不属于本轮产品范围 |
| `packages/watermark/src/controllers/watermark.render.controller.ts` | 创建独立 WatermarkLayer；读取全局存储、监听共享配置变化；userInfo 使用运行时当前用户，变化后标记主组件 dirty |
| `packages/engine-render/src/components/sheets/watermark/watermark-layer.ts` | layer 保存配置 / image / user，渲染时调用共用 renderWatermark；增量 dirty bounds 使用真实 clip |
| `packages/engine-render/src/components/sheets/watermark/util.ts` | 文字 / 图片 / userInfo 使用 Canvas 尺寸、x/y、repeat、spacing、角度与 alpha 绘制。固定版 userInfo 当前执行 name，email / phone / uid 分支仍被注释；本项目共享渲染已独立实现配置选中的字段，不把它们说成固定版已执行 |
| `packages/engine-render/src/components/sheets/constants.ts` | 水印 layer index 为 10，与内容层分离 |

本批不新增 Ribbon / 菜单项，常驻、扩展、溢出、上下文入口增量均为 0。固定 Facade `FOffice.addWatermark` / `deleteWatermark` 的实例级操作与本项目共享 Pinia 配置由主线负责；本批修复它们只影响 Sheets、Docs 没有真实画布层的断点。

本地当前 `DocumentModel` 没有 watermark 字段，Docs 也没有已实现的持久作者水印 / 原生水印映射。本批的 Workbench `watermark` 参数是调用者提供的呈现回退，不能当作 JSON / DOCX 作者水印能力。实例 `undefined` 委托该参数；`null` 显式隐藏；模型覆盖参数。实例配置和 user context 均不写入文档内容。

## 生产链路与共享边界

| 文件 | 真实改动 |
| --- | --- |
| [DocumentWorkbench.vue](../../packages/office-studio/src/components/DocumentWorkbench.vue) | 通过主线 FDocument 只读桥读取实例配置；按 API owner 和 generation 显式 watch，避免将大配置克隆绑定到每次正文变化；提供可选 watermark / watermarkUser 参数，向 Canvas 传有效呈现和 owner |
| [DocumentCanvasViewport.vue](../../packages/office-studio/src/components/document/DocumentCanvasViewport.vue) | 使用同一共享缓存；watch 只触发 draw，不重新提交模型 / 历史；正文场景和 content-control 场景完成后最后追加水印；失败反馈使用已有 ConfigProvider 下的 antdv-next Alert |
| [use-document-watermark-canvas.ts](../../packages/office-studio/src/components/document/use-document-watermark-canvas.ts)（新） | 仅负责 Vue owner / 配置 / 用户 / 视口 / 缓存生命周期；mounted / activated 同步，owner 变化及 deactivated 清除并取消旧任务，unmounted dispose |
| [document-watermark-scene.ts](../../packages/office-studio/src/features/document/rendering/document-watermark-scene.ts)（新） | 在同一 RenderScene 尾部追加视口 0 / 0 的 image 命令，携带实际尺寸和 sourceVersion；不再次施加已入光栅的旋转 / alpha |

主线独占的 [facade.ts](../../packages/office-studio/src/api/facade.ts) 新增 `FDocument.getInstanceWatermark()` / `instanceWatermarkGeneration` 只读桥，先检查 unit 仍存在，再读现有 Studio 接口。本批只消费，不重复计为 Docs 修改文件。共享初始化、操作、存储、模型、光栅、取消、预算和真实 XLSX 读写仍由主线 / Sheets 负责，不复制到 Docs。

API owner 同时用于 Canvas 缓存归属；相同文档 ID 换 Studio / Facade 后仍取消旧 owner 的准备任务。无 Facade 的独立挂载以原 document ID / model 作为 owner。缓存复用共享的真实图片下载 / 解码、字体等待、取消 token、像素与绘制预算。变更配置、关闭 / 失活和更换文档不会把过期图片异步结果写回当前层。JS 光栅 / 解码资源随 cache 释放；GPU image cache 仍按既有 renderer 预算淘汰和 surface dispose 管理，本批不宣称失活时所有 GPU 资源立即清零。

水印相对编辑视口固定；文档缩放、纸张 / 页眉页脚、正文滚动、选区、光标、内容控件和对象层保持现有坐标与命中协议。视口 resize 生成对应尺寸的缓存 source / version。Canvas2D 和 WebGPU 消费同一命令与透明光栅；WebGPU 路径仍有既有中间 Canvas 拷贝与纹理上传，不宣称全向量 GPU 或零拷贝。

新增交互控件仅为 antdv-next Alert，没有新原生表单 / 自绘按钮；现有文字输入仍为 Ant 输入桥，未改 IME 或焦点逻辑。主题 / 焦点 / 真实系统 IME 和两后端的实际表现仍未验收。

## 草稿与静态证据

| 文件 | 新增声明 / 展开 | 关注点 |
| --- | ---: | --- |
| [document-watermark-scene.contract.test.mjs](../../packages/office-studio/tests/rendering/document-watermark-scene.contract.test.mjs)（新） | 8 / 11 | 顶层命令位于内容 / caret / 控件之后、三种缩放 / 滚动、缺 raster 保原、resize / version；真实 Facade generation、跨文档共享且历史 / revision 不变、脱离副本 / Studio 隔离、关闭 unit 拒绝 |
| [document-watermark-workbench.browser.test.mjs](../../packages/office-studio/tests/document-watermark-workbench.browser.test.mjs)（新） | 8 / 9 | classic / grid 实际 Canvas 消费、Ant 输入 / 历史 / 重开、回退 / 显式隐藏 / 委托、旧图任务与 owner、KeepAlive / resize / 相位、运行时用户、Ant 错误恢复、两后端真实提交；无可用 adapter 的 WebGPU 场景单列 skip |
| [document-watermark.html](../../packages/office-studio/tests/fixtures/document-watermark.html)（新） | 浏览器夹具，非测试声明 | 真实 Workbench / Studio / FOffice，追踪实际缓存 source 到 Canvas drawImage / GPU copy 的消费；不向产品增加测试专用状态或方法 |

本批 **16 声明 / 20 展开，运行 0**；前十批 168 / 204，累计 **184 声明 / 224 展开，运行 0**。共享主线另增的 bridge / 初始化测试独立统计，不在此重复累加。

最终只读静态覆盖 8 文件：4 生产、2 草稿、1 HTML 夹具、1 专项文档。7 段 TS / mjs / SFC / HTML 内嵌脚本语法、2 份 SFC template AST、2 份 CSS 语法及 206 处本地 import / export 已核对；主线两个 bridge 签名存在。8 个文档本地链接、5 个固定上游路径存在，5 份来源与固定提交无差异；文本和 `git diff --check` 通过。没有执行 vue-tsc、SFC 编译、构建、产品函数、测试或浏览器，不能外推实际验收。

本批尝试 context7 获取 Vue 文档时返回月额度已满，随后读取 Vue 官方 [watch / reactivity API](https://vuejs.org/api/reactivity-core.html#watch) 与 [生命周期 API](https://vuejs.org/api/composition-api-lifecycle.html#onunmounted)。本地 Vue 声明为 `^3.5.44`；按显式 source watch 和 setup 同步注册 / 自动停止、onUnmounted 手动释放外部资源的契约实现，不执行框架编译。官方文档与源码静态证据均不代替真实生命周期 / 输入验收。

## 尚未完成与未验收

- Docs 持久作者水印、命令 / 专用 UI、JSON / 公开 snapshot 映射、原生 DOCX 导入导出、页 / 节范围、真实打印 / PDF 水印尚未实现；`watermark` 呈现参数和全局存储不能替代这些能力。
- 全实例配置的 Docs 文件保存 / 原生导出行为继续与主线协调，本批没有将实例配置注入文档快照，也没有承诺文件携带该层。
- 共享 cache 的视口预算失败后重试、字体变化、跨 owner / 失活 / 卸载、迟到图片、只读 / IME / 焦点、主题和双后端均需统一运行验证。共享 source 的失败状态沿现有缓存语义保留，实际恢复场景不能由一个静态 watch 推断完成。
- 实际独立应用 / Office 重开和大样本数据、耗时 / 帧时间 / 长任务 / 传输 / JS-WASM-GPU 内存未测，未声明性能优化或完整 DOC-20 验收。

完整 Sheets / Docs / Pro 范围和所有最终验收要求保持。
