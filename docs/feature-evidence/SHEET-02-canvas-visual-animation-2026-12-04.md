# Excel 线条、颜色与 Canvas 动画对齐

日期：2026-12-04。响应用户“单元格高亮线条粗细、其它线条、文字颜色和 Canvas 动画不同”的反馈，按固定 Univer v1.6.0 `eaf4cfa04fabdbcfc922c692f3450459f8a29546` 核对和修改。状态：**实现落盘，未验收**；测试、类型、构建、浏览器和性能仍统一后置。

| 可观察行为 | 固定依据 | 本批修改 |
| --- | --- | --- |
| 普通选区与填充柄 | `sheets-ui/src/services/selection/const.ts:genNormalSelectionStyle`、`selection-control.ts:_updateLayoutOfSelectionControl`：primary.600，1 CSS px，7% 填充；柄 6px / 白边 1px，抵消 sheet scale | [selection.ts](../../packages/office-studio/src/rendering/spreadsheet/selection.ts)、[interaction-theme.ts](../../packages/office-studio/src/rendering/spreadsheet/interaction-theme.ts)、[scene.ts](../../packages/office-studio/src/rendering/spreadsheet/scene.ts)；选区/柄在屏幕 CSS 坐标绘制，DPR 由后端统一处理，作者边框继续按文档缩放 |
| 表头 / 网格 / 冻结线 / 正文色 | `engine-render/src/components/sheets/extensions/{row,column}-header-layout.ts`、`sheet.render-skeleton.ts`、`sheets-ui/src/controllers/render-controllers/freeze.render-controller.ts`：13px 表头，gray.900 / gray.50 / gray.200；默认网格混合 gray.200→gray.900 7%；冻结 gray.300，2px / max(1,scale) | 同一交互主题和 Canvas scene；所有选区覆盖的行列头高亮，整轴选区单列填充，保留单元格作者文字颜色，缺省正文回到黑色 |
| 高 DPI 的物理笔宽 | `engine-render/src/canvas.ts:162` 先设 DPR native transform，`context.ts:184/346` 的 `setLineWidthByPrecision` 按完整 native scale 抵消 DPR/zoom；普通选区 `_getScale` 使用 scene ancestor scale，保留 CSS px | 共享协议增加 `physicalPixelWidth`；网格/表头/作者单元格边框声明物理笔宽，选区和复制 UI 不声明。两个 driver 按各自实际 backing scale 绘制；冻结使用实心小矩形，低缩放 .2 CSS px 不被最小 1px 的 stroke quantization 放大 |
| 普通点击选区移动 | `selection-render.service.ts:_canAnimateSelection`、`selection-control.ts:_animateMove`：单控制框、单格或完整合并当前格、左击且无修饰键、同冻结 pane，120ms `1-(1-t)^3`；reduced motion 停止 | [selection-animation.ts](../../packages/office-studio/src/rendering/spreadsheet/selection-animation.ts) 与 [SpreadsheetCanvas.vue](../../packages/office-studio/src/components/spreadsheet/SpreadsheetCanvas.vue)；逻辑选区立即生效，仅插值视觉轮廓/柄；键盘、拖选、滚动、缩放不套点击缓动 |
| 复制框动画 | `selection-util.ts:createCopyPasteSelectionStyle`、`selection-control.ts:_startAntLineAnimation`、`engine-render/src/shape/dashedrect.ts`：蓝色 1.5px 实框，灰 10% 填充；白色 3px 圆头 `[0,8]` 点线，每请求帧向负相位移动 .6 CSS px，160 回绕 | 同 scene 构建蓝底框/白点层；[dashed-stroke.ts](../../packages/office-studio/src/rendering/dashed-stroke.ts) 在完整路径累计相位后裁剪，同冻结 pane 不重启相位，零长度圆头不能省略 |
| 两种绘制后端 | 上述固定 Canvas 虚线可观察契约；本地保留 WebGPU 优先 / Canvas2D 回退 | [contracts.ts](../../packages/office-studio/src/rendering/contracts.ts) 增加 `dash/dashOffset/lineCap`；[Canvas2D](../../packages/office-studio/src/rendering/canvas2d.ts) 与 [WebGPU](../../packages/office-studio/src/rendering/webgpu.ts) 共用路径分段。圆点在 GPU 生成真实三角形，不把点线降为静态长虚线；后端不各自启动定时器 |
| 公式栏与工作表标签 | `sheets-ui/src/views/formula-bar/FormulaBar.tsx`、`design/src/helper/class-utilities.ts`、`sheet-bar/sheet-bar-tabs/SheetBarItem.tsx`：gray.200 / 暗色 gray.600 分隔，actions 宽80px；标签常规 gray.900、活动 primary.700、500 字重、圆角/颜色过渡及标签作者色 | [SheetFormulaBar.vue](../../packages/office-studio/src/components/spreadsheet/SheetFormulaBar.vue)、[SheetFooter.vue](../../packages/office-studio/src/components/spreadsheet/SheetFooter.vue)，仍用 Antdv Next Input / TextArea / Button / Tooltip，样式取统一主题与 Ant token；不以改色覆盖作者文本 |

动画通过既有 requestAnimationFrame 合帧；静止且无复制/拖动/移动时不要求连续帧，visibility、KeepAlive、reduced motion、编辑和卸载需释放对应调度。单元格富文本光标按固定 Docs TextRange（Sheets 编辑复用该输入引擎）的 500ms on / 500ms off 生命周期补齐；输入法、焦点和输入重置仍需真实浏览器核验。

新增 UI/常驻 Ribbon 根为 0。用户此前反馈的导入合并单元格高亮完整性继续使用完整 merge 闭包与冻结 pane 投影；不能因本批线宽或动画改动回退为只画主格。内容命令、撤销、保存及跨单位光标与画布视觉分离。

拖选 / 填充 / 行列头拖动还对照 `engine-render/src/scroll-timer.ts:_autoScroll`：默认顶部/左侧阈值为 0、底部15px、右侧60px，速度按超界距离逐帧计算；冻结 pane 分轴限制及越界切换独立处理。普通滚轮保留即时滚动，只有明确带 duration 的程序化滚动才对应上游 cubic 语义，未给所有滚动强加缓动。

共享草稿：[虚线路径与 DPR 7 条](../../packages/office-studio/tests/rendering/dashed-stroke.contract.test.js)、[两个实际 driver 输出合同 3 条](../../packages/office-studio/tests/rendering/dashed-driver.contract.test.js)，均**未运行**。Sheets 自有 scene / 输入草稿与静态检查记录在 [SHEET-02](SHEET-02-selection-editing.md)。真实 WebGPU/Canvas2D、DPR 1/1.25/1.5/2、10%/100%/400% 缩放、深浅与自定义主题、合并跨冻结、复制/取消、连续快速点击/拖拽、IME/焦点、后台恢复及帧耗/内存未验收。GPU 圆点三角形与浏览器原生抗锯齿的最终效果仍需运行核对，未声称像素完全一致或性能达标。
