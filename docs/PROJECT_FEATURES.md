# 本项目功能清单

更新日期为 2026-12-12。保留 Sheets、Docs 与独立 PDF 编辑器的已有能力、Pro 范围及已确认纳入的 ONLYOFFICE 补充功能。三类工作台的布局、功能行为、Canvas 内部样式与交互、功能导出及可定制化统一按 Univer 核对。源码未公开的功能使用 Univer 公开文档、API 和演示。补充功能按 Univer 对应或最接近的模式实现和验收。ONLYOFFICE 源码仅用于 Rust/WASM 底层数据实现。 [参考边界](PROJECT_CONSTRAINTS.md#reference-sources) [对外可定制约定](PROJECT_CONSTRAINTS.md#office-extension-contract)

状态：**已接通**＝已有生产实现、尚未验收；**部分实现**＝已知仍需补功能；**待核实**＝尚未确认完整实现；**已完成**＝实现及验收均完成。目前没有整组全部验收完成的证据。

本文件是唯一功能进度清单。当前优先完成 PDF 从左到右、从上到下的清点与实现；三类工作台的测试草稿随修复补齐，所有测试在实现结束后串行执行；历史验证不覆盖新增改动。共享 12、Sheets 30、Docs 23 为基础分组，下面的专项是补充细项，不相加作为完成数量。

## 当前批次：固定版本入口复核（实现中，未验收）

- **清点基线**：参考基线为 Univer **1.6.3** / `fbd23961232b6704a14c4ff91ab567f20d89023e`，OSS 工作台审计和 grid 排位按该固定提交 `git show` 取源。发行包位于 `.codex-artifacts/univer-1.6.3`；原始归档、来源、SHA-256、registry SHA-512、依赖链及排除项见 `retained-packages.json`、`registry-inventory.json`。已恢复原线程的 **82 包、7,568 文件**清点和 82 份 REA Evidence，见 `all-package-files.json`、`rea-packages.json`、`pro-ribbon.json`；PDF 五包的 522 个保留文件、原始归档及 ESM manifest 已再次核对身份一致。静态分析含大分块/图表等语义覆盖限制，不能据此认定行为对齐或验收。此前 Sheets 常规根 63、Docs 常规根 38 / 上下文根 7、PDF 常规根 23 / 上下文根 5 及两个未解析表达式均为 **1.5.2 历史记录**；旧缓存已退役。1.6.3 的动态文字 schema、响应式条件、逐入口运行行为与宿主装配继续核对，未验收。
- **PDF 1.6.3 首轮修复**：按 `pdfs-ui Jm/Lm/Xf/lp/hp/Wf/Bf/np/rp/ul/Ld` 和 `pdfs PDF_EDITOR_DEFAULT_INK_COLOR`，剪贴板并入历史组的第 3/4 列；选择对象、文字、手形依次排列，新可编辑单元进入对象选择；文本框/列表先选菜单项再进入放置，缩放选择器回显实际百分比并列七个预设，适页/适宽保留扩展入口。视图「属性」打开右侧对象/页面属性，文档信息保留文件入口。状态栏、滚轮和缩略图统一 **10–400%**，不再沿用旧版 35% 下限。画笔选项按实际 ink 模式显隐，蓝色默认、颜色设置、清除本页新增墨迹及退出走稳定 UI 命令；`FPdf/FPdfPage.clearInk` 经原生命令一次历史清除新建墨迹及回复，保留导入墨迹和其替换，不回退服务端历史。补模型/原生命令草稿，全部未运行；交互、原生重开、双后端与性能未验收。
- **PDF 原生页面复制**：同版 `pdfs-ui md/Ym/ox`、`pdfs pdfCopyPageAction/pdfInsertPageAction` 确认原页后插入并保持原活动页和选区。缩略图和组织器接 `pdf.ui.copy-page`，Facade 新增 `FPdf.copyPageAsync/FPdfPage.copyAsync` 及 `PdfCopyPageCommandParams/PdfCopyPageOutcome`；协议 2 Export Worker 先物化当前编辑，再由 Rust 复制原生页图、inspect 候选，最后一次 assemble 内容历史发布。保留原页 ID，副本对象、story、批注回复、流和选中页字段分支独立；原页链接重指副本，其他页目标保留。复制/组页双权限、Before 取消、参数改写、锁、用户、修订、关闭与写入守卫均重验；成功后不自动跳副本或夺取新焦点。资源图暂用复制，尚未对齐 Univer 的资源复用；tagged/XFA 发出待复核诊断，inline widget 仍显式拒绝。原生、Facade/UI 及浏览器草稿已补，未运行，未验收。证据见 `rea-pdf-alignment-review.json`。
- **Docs 1.6.3 首轮修复**：按同版 Docs Table UI/History UI，表格菜单接 10×14 网格、300px 宽、默认 3×5 和手动每轴 1–20，保留高级插表弹窗，使用原 `create-table` 命令一次历史；上下文、用户、选区或历史失效关闭旧选择器。编辑历史根接已连接服务及读取权限，命令锁单独禁用；独立 Facade 宿主也可进入。19 个语言目录、受影响入口及契约/浏览器草稿已补，静态语法/diff 检查通过；未跑测试，继续内容控件和表格上下文，未验收。来源见 `rea-docs-alignment-review.json`。
- **Docs 适宽、Canvas 与内容控件（1.6.3 静态复核，未验收）**：已接公开适宽的目标、模式、对齐、左右留白及 Footer，并统一内容、输入、命中、导航和双轴可见页裁剪。实际有效倍率低于 10% 时，shape/drawing/image 的控制尺寸、间距、命中及障碍投影不再钳制到 10%；零倍率不生成无效控制点或场景。按同版 `docs-sdt-ui xn/Sn`，普通复制排除 row/cell/table、普通删除排除 cell/table；重复行复制移入条件扩展组，保留原命令/锁，补齐 19 语言。新增 2/5/9% 契约、5% 真实 Canvas resize/history/undo 及 SDT placement/权限/标题草稿，均未运行。最终 Docs 只读检查 76 语法文件、9 模板、924 引用、0 错误，41 tracked 路径 diff 通过；27 OSS、11 发行源码/声明、1 样式、19 Footer 语言及 31 草稿路径核对无错误。原生/Word、IME/触控、双后端和性能未验收；未解析修订、复杂比较/合并和目录原生映射仍保留缺口，不放开固定源码明确排除的 modern 目录入口。见 `rea-docs-alignment-review.json`、`docs-implementation-static.json`。
- **Sheets 1.6.3 首轮修复**：按同版 Chart UI、Slicer UI/数据分块及 History UI，图表先选类型再执行；切片器/时间线按当前表格、透视或唯一聚焦透视图判断来源，时间线要求日期字段并排除普通表格；提交编辑后重验同来源和权限，不自动替换已失效来源。正常原始字段可选，不再强制先放到报表标签区，沿用已有公开来源/保留字段引擎。编辑历史根、19 语言、模型及浏览器草稿已接，底栏方向键钳制首末并同步聚焦候选页卡后重验宿主；测试未运行，继续活动工作表命令与其他入口，未验收。来源见 `rea-sheets-alignment-evidence.json`。
- **PDF 文字间距**：同版 `pdfs-ui Vl/Iu/Lu/Dl/Ol`、`pdfs IPdfTextRun/IPdfTextState` 补水平缩放与字符间距的属性、继承、Facade、格式刷/清除、原生文本状态与 metadata、UTF-16 glyph/caret/编号标记和 Canvas 链路；矩形/椭圆已有文字属性补接原生写出。公共有限数值不套用面板限制，艺术字保留独立包络写出且格式刷不新增无效间距。新增模型/真实命令历史与拒绝/Worker/Canvas/Rust/浏览器草稿，未运行。只读静态检查 146 文件、44 模板、1,594 引用通过，rustfmt/diff 检查通过；复杂字体、极端源变换、双后端、原生重开与性能仍未验收。见 `rea-pdf-alignment-review.json`。
- **共享接口**：Ribbon 自定义 popup 接 `update:open`，与 inline 控件同一受控关闭链。`FDocument/FWorkbook.hasHistory/canOpenHistory/openHistory` 区分服务读取能力与命令锁；同步/异步历史命令在 Before 回调后重验模型、用户、显式/隐式目标及服务会话。新增或受影响的类型、单元、构建、Rust/WASM、浏览器、原生文件和性能检查仍全部后置；目前不据草稿声明任何产品能力已验收。
- **PDF 插入（1.6.3 静态复核，未验收）**：按同版 `pdfs-ui Kc/tc/Ry/nm`、`pdfs w_/T_/E_/D_/O_/k_` 和 Facade `Y/Q` 核对。文本框 132×33、段落满可用宽×54、列表 270×135、表格每列 72/每行 27、分割线满可用宽×9 pt；默认水平居中，纵向落点与 36 pt 边距按同版 EMU 舍入。Facade 补默认插入框，显式坐标沿用已接受的显示页点坐标；画布点按/拖绘复用同一尺寸，旋转页先算物理框再投影。同版 `Ap/ap/yp/op` 和固定 `DEFAULT_STYLES.ff` 确认新文字默认 Arial、12 pt、`#111111`，已接 Facade 与画布插入；显式作者样式、局部单元格继承、旧快照和源对象保持原契约，表格 Facade 补根文字样式参数。表格默认 3×4、8×10 网格和每轴 1–50，原生四边内距 4.5 pt；公开表格数据上限保留。补默认/显式坐标、旋转、最小拖框、网格预览、分割线、默认文字及历史/原生重开浏览器草稿，文字间距草稿改从视图属性入口打开面板。只读静态位置批 9 文件/51 引用、文字与共享导出批 7 文件/647 引用通过，测试未运行；段落自动适配见下项，原生重开、复杂页框、触控、焦点与双后端未验收。
- **PDF 段落自动适配（1.6.3 静态复核，未验收）**：同版 `pdfs up/bp/Ap`、`pdfs-ui ry/vy` 与 `paragraph-autofit.d.ts` 确认新段落默认 `resizeShape`、插入高度为下限、列表为 `none`；缩短回到下限，向下增长到页面底边，溢出容差为当前倍率下半个 CSS 像素。复用 Worker/Rust 原生 writer 排版测量并返回最终框内的 glyph/caret records；协议 2 只返回一次 records 和三项适配指标，验证下限、页底与溢出一致性，旧模块缺指标明确拒绝。新增 `FPdf.getContentAutoFitLayout`、`pdf.operation.layout-content-auto-fit` 及公开类型，沿用查看权限、取消、修订/用户守卫和作者坐标到显示页的投影。内联背板、选框和文本布局共用临时适配框；布局未完成的提交保留草稿并等待当前结果，正文与框高一次更新/历史，页底裁掉活动记录时仍保留完整逻辑 story。模式及下限经原生 metadata 保存，旧对象缺省不新增模式。补 Rust、真实 WASM binding、协议/输入/插入契约与 Canvas→立即提交→撤销/重做→原生重开浏览器草稿，均未运行。定向 rustfmt/diff 通过，只读检查 16 语法文件、2 模板、892 引用、0 错误；复杂字体、旋转/页框、IME/触控/双后端及性能未验收，竖排、shrinkText 和自定义列表适配仍待核实。证据见 `rea-pdf-alignment-review.json`。
- **PDF 图片与共享接线（1.6.3 静态复核，未验收）**：同版 `pdfs-ui Fs/Is/Ls/Kc/Xc/ml/Sm` 与固定 `core shared/units.ts` 确认选文件后直接居中插入，按 0.75 pt/px 保留原图比例、不放大，最多占显示页每轴的 60%。弹窗默认直接插入，保留明确的手动拖框选项；`FPdf.addImage/FPdfPage.addImage` 可省略坐标，公开 `PdfImageInsertOptions.maxPageRatio` 与 `PdfImageInsertCommandParams`，现有显式相对显示页坐标不改默认尺寸。Worker 原生尺寸检查、图片资源/对象一次内容历史、裁剪/替换及原生写出共用既有链路；源文件、页、坐标、选项、用户、修订、权限和迟到命令锁在发布前重验，拒绝保留弹窗供重试。同版 `wc/Mc` 确认六种 MIME 和浏览器默认解码；AVIF/BMP/GIF/WebP 已接 Worker 受控解码→PNG 适配→Rust 校验/写出，JPEG/PNG 沿用原生解码，原始六种资源保留在快照、剪贴板及协作持久层。解码前核对格式、有效页/像素上限及 AVIF 属性/网格/序列尺寸包围框；适配前后检查预算，释放 bitmap/Canvas，原生输入计量以实际适配字节为准，额外记录 Blob 读取、解码和逻辑光栅字节，不据此声明整链零拷贝或峰值内存达标。补格式、预算、实际 Worker 协议、原始资源/协作重开及真实图片/alpha/原生重开草稿；AVIF 两个原始样本保留来源、哈希及许可证，均未运行。浏览器格式兼容、颜色/方向、动画默认行为、重复解码性能和极端 AVIF 仍未验收；本项目预算和包围框检查为显式适配边界。共享 `FWorkbook.bindPivotTableUiHost` 补可选筛选回调及类型导出，保留宿主 receiver、释放和历史 owner；Docs 目录制表位候选已接共享 DOCX 导出准备。此前只读检查 11 语法文件、1 模板、1,074 引用、0 错误；本轮只读检查 76 语法文件、14 模板、1,121 相对引用、0 错误，3 个服务端 Rust 文件已定向 rustfmt；类型、测试、构建、WASM、浏览器、文件和性能全后置。见 `rea-pdf-alignment-review.json`。
- **PDF 字体目录与字号控件（1.6.3 静态复核，未验收）**：同版 `pdfs-ui Iu.je/Lu`、共享 `FONT_SIZE_LIST/use-font-list/FontFamilyDropdown` 确认字体服务及字号递进依据。文字 Ribbon、对象属性、局部段落/列表与表格单元格复用同一字体目录，接 `OfficeFontListKey` 与实例字体注册；保留自定义标签、override、当前作者字体和已有 PDF 原生别名，释放插件不改作者数据。字号预设统一为 15 项并补 26；属性和局部格式增加 Ant 字号输入及相邻预设按钮，单元格先继承默认格样式再继承对象。公开 `PDF_FONT_SIZE_PRESETS/pdfFontFamilyOptions/stepPdfFontSize`，沿用现有文字命令、属性 Apply、权限/锁/IME、一次历史和原生 writer。保留项目 1–288 pt 上限及先编辑草稿再 Apply 的适配差异；同版增大超过最高预设时回落到 72 的分支按源码保留。补目录 override/释放、字号边界及 UI→历史→原生重开草稿，全部未运行。只读检查 80 语法文件、15 模板、1,140 引用、0 错误，scoped diff 通过；完整主题、字体可用性、局部范围、输入法/触控、浏览器与性能仍未验收。见 `rea-pdf-alignment-review.json`。
- **Docs 目录编号、命名样式与原生导出（1.6.3 静态复核，未验收）**：目录来源复用权威 `paragraphListMarkers`，按实际正文、表格和内容控件顺序解析编号，仅移除能证明仍相同的已物化前缀；`DocumentTocOptions.preserveTabs` 和原生 TOC `\w` 经现有 Facade、命令、恢复与全量更新保留。全量 native rebuild 按目标、层级及位置选择模板和对应 canonical named style，替换旧直接段落缓存；缺失模板按每级两字符缩进。命名标题偏移传入正文、表格及辅助布局，保留命名左 stops、清除陈旧 direct 编号 stops，`alignment=clear` 与 `clear:true` 均不限制 marker。Docs 专属段落 DTO 共用单位归一化，继承继续由权威 Rust parser 解析。原生 writer 仅处理当前 `pPr`，导入真实命名样式及依赖并重映射 ID，缺失 TOC1–9 时生成定义，保留 foreign 内容/`sectPr` 与独立 `pPrChange`；候选 `officeDocumentTocTabMetrics` 仍校验 UTF-16、twips、重复、陈旧及 owner，共享导出顺序为 CodeTab→TocTab→Math→Watermark。`DocumentCompatibility` version 1 增加可选 typed `noTabHangInd`，共享 Rust 读取当前 compat 子树的隐式 on 与显式 on/off，writer 保留未知内容和省略字段的原 flag，显式 true/false 覆盖原设置；TS 只验证与消费 DTO。typed 值优先于 direct metadata 和缓存 entry，全量目录与正文、单元格、story、注释共用瞬态布局；公开 `documentNoTabHangIndent`。补命令、Canvas、导出与 Rust 草稿，均未运行。最新只读检查 103 语法文件、9 SFC 模板、1,220 引用、0 错误，另复用 1 内联模块/9 引用静态记录，71 tracked 路径 diff 通过；33 固定 OSS、5 发行包身份、11 发行源码/声明加 1 样式、42 唯一草稿及 115 manifest 路径核对通过。高级命名边框/paragraph-mark、theme/complex-script/fontHint、自定义 Hyperlink 字体、额外 title-tab grids、center/decimal/RTL、modern 原生 cache、真实浏览器/Word 往返和性能仍未验收。见 `rea-docs-alignment-review.json`。
- **Sheets 透视标题、筛选与折叠（1.6.3 静态复核，未验收）**：新报表布局统一标题与成员坐标，单值不额外绘制 ΣValues，原生写出同步 `firstDataCol`。Canvas 的筛选/折叠按钮共用实际格 metadata、冻结/缩放/RTL、可见裁剪及文字避让；筛选 200 ms、折叠即时走统一命令，独立宿主折叠保留原候选事务与历史。336 px Ant 筛选弹窗可拖动，打开/提交重验目标格、权限、锁、用户、选区和版本，释放过期会话；`SheetPivotTableFilterUiRequest` 与可选 `openFilter` 接公共宿主。补模型、命令、独立宿主、真实 Canvas 与 Rust 草稿，均未运行。只读检查 81 文件、14 模板、1,107 引用、0 错误，定向 rustfmt/diff 通过；旧报表刷新、复杂原生布局、完整主题、IME/触控、双后端及性能未验收。见 `rea-sheets-alignment-evidence.json`。
- **PDF 状态栏与视口（1.6.3 静态复核，未验收）**：同版 `pdfs-ui Ef/Cf/Ld` 确认页码停输 500 ms 或 Enter/失焦提交、36 px 底栏、10–400% 范围和 50/80/100/130/150/200/250% 七预设。三端滑轨按固定 OSS `Slider.tsx` 接 100% 中点、50 ms 拖动提交、末次采样与移出窗口提交；键盘 ±10/±100、首末边界与现有可取消视图命令一致。同版 `pdfs-ui Rd/zd/Bd` 确认滚轮指数倍率、180 ms 手势结束、指针按下及失焦提交末次采样，单页从下一页顶部或上一页底部进入。画布按实际纸面捕获锚点，缩放后用页面布局恢复读点，即使原 Canvas 已离开挂载区。新增浏览器草稿未运行，输入法、多宿主与性能未验收。 [视口证据](../.codex-artifacts/univer-1.6.3/pdf-form-print-wheel-evidence.json)

- **PDF 段落属性与布局（1.6.3 静态复核，未验收）**：同版 `pdfs-ui Bl/Lu/Iu`、共享分块 `wr/Rr` 与固定 `core shared/units.ts` 确认行距默认 1.2 倍、面板 0.5–4，缩进和段前段后按 px 显示，原生按每行最大字号计算倍率。段落/列表属性接 Ant 行距规则、数值与五项 px 控件，只转换修改值并保留作者精度；缩进、首行和段前段后支持有界负值。公开 `PdfParagraphLineHeightMode`，新倍率走 `multiple`，旧 `lineHeight` 缺模式继续按原点数契约处理；兼容固定值和 14,400 pt 预算为显式适配差异，规则无法有效换算时保留草稿。Rust 横竖排复用同一行距解析，倍率逐行取字号，固定值独立处理 UserUnit，旧缺省/单元格的自然行距与基线语义保留。Facade 段落/列表样式、协议 2、布局 records、Apply、权限/锁/IME/冲突、一次历史和原生 metadata 共用现有链路。补模型/数值边界、真实原生写出和 UI→历史→重开草稿，均未运行。只读检查 84 文件、16 模板、1,147 引用、0 错误，定向 rustfmt/diff 通过；复杂字体、RTL/列表与竖排参考一致性、主题/触控、浏览器、原生重开和性能仍未验收。证据见 `rea-pdf-alignment-review.json`，新增静态片段核对不记为新 REA。

- **PDF 对象属性单位（1.6.3 静态复核，未验收）**：同版 `Ll/xl/Tl/Lu` 确认位置、尺寸和描边的 px 面板与两位小数。四项几何和数值线宽接 px↔pt 适配，段落间距复用同一换算；公开 `PDF_CSS_PIXELS_PER_POINT/pdfPointsToCssPx/pdfCssPxToPoints`，保留既有点坐标 API、归一化模型和原生写出。面板打开不再舍入几何作者值，两位小数回显失焦不修改未编辑的原精度；实际修改仍经 owner/权限/IME/冲突/锁、草稿 Apply 和一次历史。分割线原有 px 预设继续共用点数 writer。页内坐标限制、72 pt 线宽上限及草稿 Apply 保留为项目适配差异。补纯换算/作者精度和 0/90° UI→历史→原生重开草稿，全部未运行。只读检查 87 文件、16 模板、1,153 引用、0 错误；99 发行符号、15 声明、9 固定 OSS、46 实现哈希和 26 草稿路径核对无错误。真实焦点/主题/输入法、旋转页框、文件互操作和性能仍未验收。见 `rea-pdf-alignment-review.json`。

- **PDF 图片签署与字体目录（1.6.3 静态复核，未验收）**：按最近的同版 `pdfs-ui wc/Mc`、`PdfInsertService` 和固定共享字体目录核对。图片签署接 AVIF/BMP/GIF/JPEG/PNG/WebP 白名单，256 字节内容头判格式，现有 PDF Worker 先校验原生尺寸再做预览；原始 Blob 沿用 `addVisualSignature`、图片资源、一次历史及原生 writer，不改既有 Facade 契约。保留 8 MiB 上传预算和 PDF 的 8,000,000 像素/16,384 边长限制，预览支持浏览器默认 bitmap/HTML 回退并释放 bitmap、URL 和监听。捕获文档、宿主、页、修订、用户、权限、锁及取消，scope 释放和失效结果不写内容、不恢复旧焦点。键入签署共用完整字体目录、override、自定义标签、当前选择和插件释放，保留 Georgia/Segoe Script；公开 `pdfSignatureFontFamilyOptions`。清除旧 ONLYOFFICE UI 依据注释。三种签署方式、180×72 pt 几何及小页适配仍是已接受的补充能力，不能冒称与 Univer 直接签署界面一致；五个 PDF 包的 324 份声明仅找到 1 项 signature 枚举提及，范围见 `pdf-signature-reference-scope.json`，不等于全部 Pro 行为已查证。补六格式实际上传、未提交预览、历史/原生重开、预算拒绝、取消/过期和字体释放草稿，均未运行。只读检查 92 文件、17 模板、1,177 引用、0 错误；99 发行符号、17 声明、9 固定 OSS、53 实现哈希与 29 草稿路径核对无错误。预览额外主线程解码及 Apply 再次检查均如实保留，主题/IME/设备、格式颜色/方向/动画、真实文件和重复解码性能仍未验收；全部测试继续后置。见 `rea-pdf-alignment-review.json`。

- **PDF Ribbon 拖放（1.6.3 静态复核，未验收）**：已核对真实 `pdfs-ui Ry/tc`，同版 `N_` 是焦点重试，旧 palette 归因已删除。放置按最终松手点计算，4 CSS px 阈值、记忆方向/列表/表格、普通点击/菜单箭头/touch 保留原链路；重验按钮连接/禁用、owner、页、权限、锁及修订。输入准备合法提交后重新捕获版本；隐藏/pagehide/失焦/Escape/无效点/dispose 取消旧手势，旧 owner 不取消新工具。补纯几何/native listener、0/90° 浏览器、撤销重做和原生保存重开草稿，全部未运行。只读检查 95 文件、17 模板、1,183 引用、0 错误；100 发行符号、17 声明、9 固定 OSS、57 实现哈希和 31 草稿路径核对无错误，scoped diff 通过。跨页旧请求明确拒绝；真实旋转/复杂页框、焦点/IME/触控、双后端、原生文件和性能仍未验收。见 `rea-pdf-alignment-review.json`，新增原始片段核对不记为新 REA。

- **PDF 图章可见放置与批注生命周期（1.6.3 静态复核，未验收）**：同版 `STAMP`/FPdfPage/FPdfAnnotation 与最近的图片插入模式核对；5 个 PDF 包的 324 份声明仅 1 处图章枚举，47 个 ESM 文件的限定目录关键字无匹配，查证范围见 `pdf-stamp-reference-scope.json`，不能据此推定动态 Pro 能力缺失。21 项既有目录、名称/颜色/尺寸、本地日期和 95% 小页比例作为已接受兼容值保留，删除前端旧 ONLYOFFICE UI 归因。可见中心要求真实有限交集，空页框、无交集和非法点在清工具/准备输入前拒绝；批注发布反馈复核确切修订、工具、选区和弹窗，scope 释放清瞬态状态且不恢复旧焦点，不撤回已提交内容。补纯几何/全部目录、真实原生命令历史、重入与隐藏/页外浏览器草稿，均未运行。只读检查 100 文件、17 模板、1,202 引用、0 错误；100 发行符号、19 声明、9 固定 OSS、62 实现哈希与 33 草稿路径核对无错误，scoped diff 通过。自定义图章、提及和证书仍需补齐；新交互、原生外观、主题/IME/触控、两后端和性能未验收。见 `rea-pdf-alignment-review.json`。

- **PDF 缩略图与中央视口（1.6.3 静态复核，未验收）**：已核对真实 `tf/ef/Kd/qd/Jd/Yd/Xd/Vd/Hd` 及同版声明，保留侧栏尺寸、适页留白、双轴抓取偏移、原缩放左上角、相对主轴、范围优先和组插入位。平移独立控制器按 RAF 合并，平移/缩放最终松手采用当前点；无移动不发命令。有限点、正页框/视口/选框、parent/document、页/用户/修订/权限/锁重验，几何变化、断开/跨 Document、失焦/隐藏/pagehide/Escape/失捕获/卸载清待办帧与预览，不写内容历史。补纯几何、RAF/最终采样/重入/取消契约和旋转浏览器草稿，全部未运行。只读检查 108 文件、17 模板、1,219 引用、0 错误；109 发行符号、21 声明、9 固定 OSS、72 实现哈希与 38 草稿路径核对无错误，scoped diff 通过。旧缩略图符号归因已移出当前依据；主题/IME/触控、窄屏/高 DPI、原生文件、双后端和性能仍未验收。见 `rea-pdf-alignment-review.json`，新增静态片段不记为新 REA。

- **PDF 原生导入编辑与栅格续接（1.6.3 静态复核，未验收）。** 普通 PDF 的 Tj/TJ、引号文字、原生图片和重复 Form 已接 Canvas 命中、Facade、权限与历史。字号及间距按物理矩阵还原，原生文字分组合并在旋转后保持身份。支持的 Identity-H 字体优先用 ToUnicode，可用文件声明的 Adobe 中文、日文和韩文字符集合并保留 CID 推进。旧快照重放原始流替换后刷新对象，标准独立流保留源 token，原生写出按原阶段重放。可精确对应单一源操作的序号替换进入对象和 UTF-16 范围更新。新全文替换的原文计数与写出复用同一组已管理源对象身份。协作 DTO 接源对象身份、原始流前缀和已绑定 PDF 内的原图。输入显示当前草稿并合并排版请求；缩放保留当前帧并补最新 DPI；同一有界 Worker 中的未修改页栅格与文字选区共用已解析源，按实际记录 Blob 和 JS/WASM 复制。无关内容修订复用已完成且未变化的相邻页文字层。定向静态检查 40 个路径、26 个脚本、2 个模板和 313 个相对引用，0 错误。输入法、复杂 CMap、裁剪叠放、旧版无作用域的后置原始流与对象混用、大样本和内存仍未验收。Rust、WASM 绑定、协议及浏览器草稿均未运行。 [固定版及静态证据](../.codex-artifacts/univer-1.6.3/pdf-native-import-continuation-evidence.json)

- **Docs 段落制表与原生写出（1.6.3 静态复核，未验收）。** 正文、单元格和绘图续排共用制表网格。公开段落样式的默认间距、显式停站和清除继承进入 Canvas；显式停站进入标准 DOCX pPr，目录保留编号与页码规则。段落独立默认间距存入快照，导出时回报未映射。相关 Rust、契约与浏览器草稿未运行。 [普通段落依据](../.codex-artifacts/univer-1.6.3/docs-paragraph-grid-static.json) [公开样式与 DOCX 依据](../.codex-artifacts/univer-1.6.3/docs-paste-paragraph-tabs-static.json)

## 已有验证记录

- Sheets 原生打印页眉修复了字体名与粗斜体状态、普通页眉的物理边距和工作表页码。两后端图片裁剪、首页/偶数页和 WebGPU 当前帧编码通过。使用 Excel 自己生成的裁剪页眉样本，经生产 Worker 导出、Excel 16.0.20625 打开另存及 Worker 回读，页码、变体和裁剪保留。点胶首件原文件和实际打印仍未验。续接报告见 `.codex-artifacts/validation-20261208-cont/{sheet-native-header-excel,sheet-native-header-excel-reimport,sheet-print-frame-browser}.json`。
- Sheets 在 DPR 1.25 下实际销毁 GPU 设备，Canvas2D 恢复背板及冻结窗格、保留滚动和 F2 草稿，提交仅一条历史，撤销重做及 XLSX 重开通过。复用 Docs 的 4 项画布恢复（含真设备丢失）、4 项无障碍及 2 项合成 IME 回归。报告见 `.codex-artifacts/validation-20261208-cont/{sheet-canvas-device-recovery-recheck,docs-canvas-recovery,docs-accessibility,docs-body-ime-guards}.json`。
- Docs 彩色/灰度打印在 WebGPU 提交后立即读取帧，保留页间取消。29 项打印契约、Edge 彩色/灰度多页输出 2 项通过。浮动表锚点切换按当前排版换算，保留手填位置并联动随文字移动。114 项契约、3 项浏览器闭环通过。页面锚点复用独立 Word 结果，新增文字锚点经 UI、Worker 写出回读、Word 16.0.20625 另存以及 Worker 回读通过，保留两段正文、表头、30 格、定位和间距。报告见 `.codex-artifacts/validation-20261208-cont/{docs-print-frame-contracts-final,docs-print-frame-browser-final,docs-floating-anchor-browser,docs-floating-anchor-native-source,docs-floating-anchor-native-word}.json`。
- Ryzen 7 9800X3D、Chrome 158、同一 4,096/16,384/65,536 行数据集各三次。数值列装包改用统一宿主任务调度，取消后恢复时先检查信号。65,536 行复用 Worker 排序 P50/P95 从 47.9/49.6 降至 8.5/9.1 ms，筛选从 42.7/44.4 降至 1.7/1.8 ms。三路径结果一致，相关契约 54 项通过。报告含传输字节，Worker 峰值为估算。见 `.codex-artifacts/validation-20261208-cont/{compute-2026-12-08T11-14-40-543Z,compute-2026-12-08T11-39-40-990Z,numeric-index-yield-contracts}.json`。
- 同设备 Edge 158 画布基线。2,400 段/201 页样本的 Canvas2D/WebGPU 帧间隔 P95 为 18.1/18.0 ms，两次采样分别记录到 924/428 ms 的主线程长任务。冻结的 250×26 表在两后端各测 42 次滚轮。首屏、编辑与真实 WASM/GPU 内存仍需同数据集实测。见 `test-results/sheet-canvas-benchmark/device-recovery-validation.json` 与 `.codex-artifacts/validation-20261208-cont/{docs-canvas-2400-canvas2d,docs-canvas-2400-webgpu}.json`。
- 队尾冒烟通过：生产 Worker 的 DOCX/XLSX 确定性写出、原生筛选及手动/筛选隐藏行 2 项；计算冒烟 1 项验证 128/512 行排序筛选在 JS、新 Worker 和复用 Worker/WASM 的结果一致。旧基准开发服务器页面加载超时已修为预先构建后静态预览，保留原断言并在报告注明测量方式；浏览器、服务及临时构建目录均关闭/清理。报告见 `.codex-artifacts/validation-20261208/{production-worker-final-smoke,compute-bundled-smoke}.json`，不作为大样本性能达标证据。
- 滚轮按浏览器实际位移保留小数余数，清除反向输入刚好抵消的旧余数，并在边界截断累计量。冻结区域即时绘制及小数/边缘反向两项通过，另补 DPR 1.25、1.5、2 三项通过；报告见 `.codex-artifacts/validation-20261208/{wheel-remainder-final,wheel-dpr-matrix}.json`。范围主题 classic/grid × 单元格/公式栏四项均通过，经典布局测试改从实际溢出菜单取入口；报告见 `{range-theme-wheel-pending,range-theme-wheel-final}.json`，通过项不再重跑。
- 附件预览修正共享 runtime 在缓存工作台重复弹窗：仅活动来源 unit 显示，关闭后释放图片 URL 并恢复 Canvas。关闭按钮/Escape、继续编辑及撤销的浏览器用例通过，见 `.codex-artifacts/validation-20261208/attachment-preview-focus-current.json`；切换至 Docs 后释放预览、返回 Sheets 继续编辑也通过，见 `attachment-preview-owner-switch.json`。
- 最新滚轮及附件修复的类型编译、库和示例工作台生产构建通过，见 `.codex-artifacts/validation-20261208/attachment-wheel-final-build-exit.json`；先前完整类型检查见 `modal-recovery-types-exit.json`。构建仍提示部分模块同时静态/动态导入，不能据此声称分块或首屏性能达标。原 67 文件浏览器报告按改名/拆分关系归并后，1,228 个唯一用例通过、已记录失败队列清零，见 `main-browser-recovered-results.json`；新增共享附件用例另计，不据此声称所有入口或未执行场景已经验收。
- Docs 21 个真实弹层的关闭回调接入当前控件 API；形状插入未选对象时补齐 Canvas 焦点恢复，并检查文档、选区、用户及宿主会话，避免过期回调夺焦。按 ONLYOFFICE `Toolbar.js:2029` → `Main.js:1041` 的编辑完成行为核对。22/22 定向浏览器通过（15 入口、6 组件、1 过期焦点），仅复验失败项，专用测试服务已关闭。报告见 `.codex-artifacts/validation-20261208/docs-modal-focus-merged.json`；真实 Windows IME 仍未验收。
- Sheets 插入与编辑剩余队列 42/42 通过：固定数组图表跨页原生剪贴板 1、形状绘制/文字/定位/IME 4、迷你图余下 7 组合及关闭/过期焦点 3、classic/grid 表格创建与保护/历史/重开 15、水印 9、快捷键 3。水印实测 Canvas2D 和真实 WebGPU 的 DPR 1.25 场景，两端均通过；不据此宣称完整后端或性能验收。报告见 `.codex-artifacts/validation-20261208/insert-table-watermark-remaining.json`，这些通过项不再重复执行。
- Sheets 25 个弹层及共享搜索、扩展、图表移动、附件预览按当前 `antdv-next` 实现接入 `closable.afterClose`，恢复原有关闭后的清理/焦点回调。迷你图、表格、水印和形状闭环已过；共享搜索 classic/grid、Facade 扩展 IME/单次关闭/继续编辑、图表移动取消、打印关闭、计算选项和评论共 7 项也通过。报告见 `.codex-artifacts/validation-20261208/sheet-shared-modal-focus.json`；其余未覆盖入口保留未验收。停用打印测试的文件级 Vite 启动器，复用共享服务；完整 `pnpm run check:types` 通过，日志见 `modal-recovery-types.log`。
- 原生保护修正稀疏空格首次写入时把缺省超链接与 `null` 误判为插入链接；相关契约 10 项通过，包括密码区域授权、区域外拒绝、普通文本清除及真实超链接限制。清理失效 Vite 缓存后，密码解锁恢复编辑并保留区域外保护、外部来源读取权限恢复要求重新选区两条浏览器也通过。报告见 `.codex-artifacts/validation-20261208/{native-protection-sparse-text,formula-unlock-current-source}.json`。
- 外部公式鼠标拾取保留作者工作簿活动状态，同次编辑生成原生外链关系，真实 XLSX 保存重开通过。复用 `.codex-artifacts/validation-20261208/formula-unlock-resumed.json` 的这一通过项。
- Docs 原生 Word 水印/分栏往返 15/15 通过，保留原 14 项，仅复验 `empty-column-minimum`。SDT 属性按语义规范化，customXml 通过主文档关系及命名空间定位 Word 改名的部件，并限制预算、拒绝重复来源；相关 18 项契约通过。parser/writer WASM 已重建并用于回读。报告见 `.codex-artifacts/validation-20261208/docs-watermark-word-reimport-merged.json` 与 `docs-current-handoff.json`；其余 Office 场景未验收。
- 清除格式 8 组合、合并 8 组合、名称框/IME 两项及复制选区动画一项共 19 项通过；清除内容 8 组合修正实际按钮与溢出定位后通过。覆盖 Studio/独立宿主、单元格/公式栏、classic/grid 的草稿、历史与重开。报告见 `.codex-artifacts/validation-20261208/{range-input-matrix-resumed,clear-image-unlock-fixed}.json`；区域解锁的后续通过结果见上述原生保护记录。
- 图片 HTML 粘贴修复以已解析的便携图片检查目标权限，来源 Studio 关闭后仍能粘贴且不绕过拒绝规则；仿射图片与两张行内图片/富文本的浏览器两项通过，相关剪贴板 UI 契约 72 项通过。契约移除旧独立 SSR 服务，直接导入现有源码。报告见 `.codex-artifacts/validation-20261208/{clear-image-unlock-fixed,clipboard-portable-image-ui}.json`。
- 数字百分比编辑精度、后缀与 F2 光标经过真实历史和重开通过；函数参数拾取的取消保留及接受后回写原单元格通过。结果见 `.codex-artifacts/validation-20261208/{number-range-pending-resumed,input-media-interrupted-passed}.json` 的逐项记录；同批失败项继续修复，不重复已通过项。
- 匹配 WASM 的原生切片器浏览器往返通过：表格 North、透视 South、时间线日期和结果 15、一次历史及 XLSX 保存重开均保留。修复 Studio 销毁后应用壳以已释放模型重建工作台，双产品缓存卸载、历史释放及关闭后的快捷键/路由均通过，两项结果见 `.codex-artifacts/validation-20261208/native-slicer-workspace-disposal-fixed.json`；复用先前独立 Excel 另存结果，不重复运行。
- 格式刷剩余 18 项及新增宿主生命周期 4 项累计 22 项通过。条件格式按保留组件和重建组件分别验证焦点、草稿失效与重新打开；纠正重建后仍要求旧节点焦点的夹具假设，移除临时焦点拦截。列表颜色管理等待真实面板挂载，覆盖 classic/grid、单选/多选及内联/引用来源。复用 `.codex-artifacts/validation-20261208/{painter-remaining-resumed,painter-focus-list-second-fix,painter-host-lifetime-resumed}.json` 的逐项通过结果，不重跑；其余 Sheets 队列继续。
- 续接透视图/绘图的五项待测已通过：来源变化保留筛选草稿、重开读取新成员、Studio 替换、ΣValues 列位置，以及同帧拖动预览/一次历史/取消。修复测试常量的浏览器依赖、参数化迁移、独立脚本入口与 Canvas 指针捕获；生产逻辑未因旧夹具放宽。报告见 `.codex-artifacts/validation-20261208/{pivot-members-values-resumed,drawing-native-capture-fixed}.json`。表格资源边界 6 项及透视混合/空白类型 1 项已通过，复用前轮日志 `table-source-resource-boundary.log`、`pivot-cache-type-boundary.log`；其余队列继续，整体未验收。
- 数据验证单元格浏览器 53/53、新增复选框定向浏览器 2/2、验证宿主销毁契约 32/32 通过，保留此前复选框 44 项结果；移除两个旧文件级 Vite 启动器，统一复用服务。报告见 `.codex-artifacts/validation-20261208/{validation-cell-resumed,checkbox-resumed,validation-host-disposal}.json`；挂载中 Studio 销毁的最终浏览器已由上述双产品缓存释放用例验证，不重复运行。
- 原生切片器补齐隐藏日期字段、缓存/关联/绘图与作者配置校验；Excel 16.0 build 20228 已正常打开生产 writer 导出并另存，三个控件、表格 North、透视 South、时间线 2026-01-01 至 01-03 及透视结果 15 保留，另存后生产 parser 回读也通过。四项导入、五项切片器 writer 及四项透视定向契约通过；匹配 WASM 的界面导出重开已通过上述浏览器补测。报告见 `.codex-artifacts/validation-20261208/{native-slicer-excel-pivot-fixed,native-slicer-excel-reimport-assertions}.json`。
- 修复表格 `dataDxfId` 依赖丢失和重映射，资源预算覆盖 DXF/主题/调色板；纠正透视缓存类型标志、小计及空布局结构，普通透视文件也已通过真实 Excel 打开。归一化 11 项、表格 writer 16 项、真实 Excel 日期列解析写出回读 1 项和完整类型检查通过；对应日志为 `table-dxf-{normalization,writer,sort-fixed,excel-fixture,types}`，其它样本与最终 WASM 往返继续验收。
- 导入 XLSX 滚动复用画布有界单元格样式缓存；样式 ID、行列、表格及范围主题变更可失效重算。使用同一原始 182 格工作簿（1000×20、115% 缩放）、Edge 131、Ryzen 7 5800H、1440×900、DPR 1.5 的 90 次滚轮比较，绘制均为 91 帧，帧间隔 P95 从 78.9 ms 降到 18.2 ms。最大帧间隔依旧超过 1 秒，内存、多后端和大样本未验收。原样本四格只留 2 px 编辑边框，文本、数字、日期、公式、空白、合并、折行和保护路径已过定向浏览器。原始报告在 `.codex-artifacts/validation-20261208/imported-sheet-*.json`。
- 画布、继承和编辑定向契约 28 文件 294 项，菜单、格式刷、编辑 API 和工作簿发布的 8 个直接导入契约 204 项通过。富文本、行内格式及迷你图/切片器的测试迁入 `pnpm run test:browser:workbench`，复用现有服务，停用旧文件级 Vite 启动器。经典名称框以实际分隔线宽度检查输入对齐，定向复测通过。
- 迷你图右键支持单项和整组删除，分别核验实际修改范围权限并保留一次历史。工作簿发布合并等待成对的视图及宿主版本后启动准备，插入后 Canvas 绘制、整组权限、截取和旧任务取消共 5 条浏览器回归通过。对象全量浏览器及真实 Office 样本未验收。
- 复用上轮结果。共享队列的 Sheets 富文本输入 14 项、行内格式 19 项、导入编辑 2 项和工具栏 3 项通过。经典 Ribbon 名称框对齐、单次格式刷的历史与快照重开各 1 项通过。Docs 连续分栏的图片重排、撤销及真实 DOCX 重开，以及旧文件的不等宽栏恢复，均已通过。已通过的同一用例只计一次，后续只验证尚未执行、失败或受改动影响的用例。报告见 `.codex-artifacts/validation-20261208/{editing-and-validation-full,toolbar-and-sparkline,continuation-docs-edit-painter}.json`。
- 切片器／迷你图相关批次原有 1,278 项通过。迷你图批量准入改为累加样本数量，异步公式回调测试改用受控时钟。两项原失败用例复测通过，覆盖超过 4,096 个序列的有界分批及异步公式超时，性能仍待同数据集测量。报告见 `.codex-artifacts/validation-20261208/{sheet-slicer-sparkline-unit-all,sparkline-samples-two-fixed}.json`。
- 切片器设置新增按钮宽度，按画布的列数、间距和滚动条反推对象宽度。新契约 2 项、目标浏览器 4 项通过。覆盖 classic 切片器八项设置、classic 透视切片器和 grid 表格切片器的尺寸、历史与快照重开，以及时间线十项设置一次提交并保留共享筛选和来源。时间线的预置公式缓存以手动模式保留，设置事务仍校验内容版本。报告见 `.codex-artifacts/validation-20261208/{slicer-timeline-settings-resume,timeline-settings-classic-recheck}.json`。
- Docs 字号按 ONLYOFFICE 接受点或逗号小数，中文字号选中后保留名称回显。相关字号契约 20 项、回显专项 1 项及字号浏览器 1 项通过。真实工作台页眉的自动段前间距、同样式间距、焦点、撤销重做及快照重开通过。停用旧独立服务的重复旧格式上传用例，复用已通过的生产工作台验证及保留原构造入口。报告见 `.codex-artifacts/validation-20261208/docs-{font-comma-contracts,font-name-contract,font-header-recheck,header-paragraph-recheck}.json`。
- Docs 开始选项卡的行距菜单按固定源码组织六档倍数、段落侧栏及段前段后操作。经典模式由溢出入口打开侧栏时收起「更多」。classic/grid 菜单闭环、无 metadata 的独立工作台各 1 项及行距契约 3 项通过。其他语言实物、旧组件场景和原生 DOCX 往返待验收。报告见 `.codex-artifacts/validation-20261208/docs-{line-spacing-overflow,line-spacing-classic-recheck,standalone-metadata-recheck,line-spacing-layout-contracts}.json`。
- 独立工作台 100,001 格格式刷完整发布、宿主回传快照后继续编辑均通过。校验、图形、图表共用按内容版本失效的派生模型，避免重复全簿转换及逐属性订阅。相同 Edge 131/Canvas2D 样本及采样下，回收后 JS 堆 3,057,468,036 → 522,690,296 字节、操作 92.3 → 31.1 秒；三轮保留量稳定，受影响契约 69 项、浏览器 7 项通过。证据见 `.codex-artifacts/validation-20261208/{painter-memory-before-standalone,painter-memory-final-standalone,sheet-shared-model-consumers,sheet-shape-shared-model-fixed,sheet-shared-model-browser}.json`，完整性能仍未验收。
- Studio 销毁补释放 Pinia 中的模型、历史快照及格式刷会话，子工作台关闭保留主实例历史。销毁/多实例/打印生命周期契约 10 项通过；打印测试移除旧独立 SSR 服务。Chrome 158 同页卸载 100,001 格后，独立工作台 JS 堆降至 73,788,776 字节，Studio 从 526,032,748 降至 129,537,136 字节；两者工作台节点/组件/视图弱引用均释放、Worker 2/2 退出。卸载测量不作操作耗时比较，Worker/WASM/GPU 实际峰值仍待验。报告见 `.codex-artifacts/validation-20261208/{studio-disposal-fixed,studio-print-disposal-fixed,painter-memory-chrome-release-fixed-standalone,painter-memory-studio-disposal-fixed-studio}.json`。
- 原失败的 40,000 行帕累托及透视图设置两项通过，覆盖异步读取取消、末尾样本样式、一次历史、撤销和快照重开；复用此前同文件五项通过结果，不重复整文件运行。Docs 工作台剩余 11 项通过，加上此前 9 项，该文件 20 项已齐全。报告见 `.codex-artifacts/validation-20261208/{chart-source-resumed,docs-e2e-workbench-resumed}.json`；真实 Office 往返与大样本性能仍待验。
- Docs 结构化编辑 72 项、表格 46 项、目录 6 项、水印 9 项通过；表情虚拟列表修复越界命中，弹层/肤色/RTL/窄屏回归通过。19 种语言资源改为可重试的 JSON 加载，locale 契约 15 项及当前生产入口引用的 19 份相对资源请求通过。最新 Studio 销毁和表格比较修复已通过完整类型及生产构建；Docs 剩余生产浏览器继续执行。报告见 `.codex-artifacts/validation-20261208/{docs-table-resumed,docs-toc-resumed-recheck,docs-watermark-grid-ready,locale-built-assets,continuation-disposal-types-exit,continuation-final-build-exit}.json`。
- Docs 比较、邮件合并、拼写、原生保护和表格工具栏五文件共 27 项通过；比较的缺省表格布局统一 fixed，相关契约 30 项通过。移除 command-notes 的旧独立 SSR 服务，forms 保护保留原 60 秒预算定向通过。报告见 `.codex-artifacts/validation-20261208/{docs-e2e-five-files-resumed,docs-e2e-two-fixed}.json`；独立 Word 及剩余原生场景继续验收。
- Docs 列表级别修复 Select 输入标签关联，classic/grid 两条生产浏览器闭环及动态权限一项通过；覆盖混合选区、原生稀疏级别、Canvas 编号、一次历史、撤销重做、快照与 DOCX 往返。复杂分栏两条原生 DOCX 往返通过；公共快照把缺省表格布局误写为 auto 已纠正为 fixed，classic/grid 原失败两项、default/fixed/auto 契约三项通过。报告见 `.codex-artifacts/validation-20261208/docs-{list-level-accessible-recheck,list-level-live-permission,complex-section-recheck,object-table-width-browser-fixed,object-table-layout-modes}.json`；独立 Word、其余宿主和未执行 Docs 队列仍待验。

- 同步至 `292ac8e9` 后重跑前端单元与契约，首轮 742 文件通过，8 个 Vite 初始化超时文件串行复测通过。合计 750 文件 11,513 项通过。四个 WASM 模块同批重建，Chrome 中 bridge 31 项、compute 56 项通过。生产文件套件 14 项通过，标准 Word/Excel 样本另存后浏览器回读 4/4。
- 8 个曾初始化超时的 Node 契约改用 Vitest 直接导入，保留原 169 项和真实 Worker 场景。同机单进程前后均通过，耗时从 121.97 秒降至 67.98 秒。日志见 `.codex-artifacts/validation-20261207-cont-292ac8e9/contracts-speed-*.log`。
- XLSX 日历数组的锚点保留完整结果范围，子格保留标量缓存。写出 LET 的局部绑定使用 Excel 原生 `_xlpm.`。Excel 16.0 build 20625 打开、重算、另存定长/动态和日期/数值共四份样本，WASM 回读 4/4 保留数组范围、原公式及重算值。清理两份重复图表诊断及配置，常规套件的悬停与缩放/取消用例仍通过；共享 IndexedDB 回滚及 Docs 拼写、原生保护测试纳入 Playwright 配置。

- 验证顺序按用户最新要求：先完成专项、全量回归和问题修复，冒烟测试（含基准冒烟）统一放到最后执行。
- 当前执行约束：终止旧服务、重复队列和使用失效源码缓存的测试进程树，保留逐项结果并以新进程续测；主全量浏览器一条队列，另按失败项定向验证。全量未完成，真实 IME、完整 WebGPU/Canvas2D 对等、多 DPR 和大样本性能仍未验收。
- Sheets 本轮续修：普通无换行行高避免无关宽度度量，行高/文本布局契约 62 项通过；行高拖拽 Escape 取消、保护尾部夹具、颜色主题默认值及滚动反馈定向浏览器 6 项通过，范围主题九区段编辑/历史/保护/IME 草稿 7 项通过。数据验证弹层移入独立宿主，避免表单切换破坏 DOM 插入锚点；STOP、列表保存重开、已有规则区域拾取三条闭环通过。
- 嵌入工作台续修：子 context 在父命令 fallback 接入前注册本地菜单调度，关闭时只释放自身菜单；修复父菜单已挂载时子工作台报重复命令、Canvas 无法挂载。菜单/context 契约 33 项、Sheets 嵌入浏览器首轮 7 项通过，剩余的嵌入 Docs 自动高度定向复测通过。
- 真实透视 Worker 19 个独立案例已通过，覆盖保留来源、取消及后续计算。Studio 的 100,001 格格式刷已实际通过 Worker 写入、一次历史、工具栏撤销重做及快照重开。单次诊断重做 14.2 秒；独立工作台大范围发布和 40,000 行透视图设置已通过，大样本完整性能仍待验收。格式刷宿主契约 7 项通过。报告见 `.codex-artifacts/validation-20261208/{painter-drawing-projection-recheck,resume-painter-host-contracts,chart-source-resumed}.json`。

- 覆盖目标包含全部共享、Sheets、Docs、Pro、插件/API，以及解析→模型→Canvas/UI→编辑历史→保存重开；以下批次通过不代表全范围验收。
- 共享边界续修：DrawingML 签名去白底结果保留处理标记，通过 Worker/客户端双次归一化；公开文档读取不再跨表格/容器借用下一段属性。两项回归合计 23 项，相关图片/公式/结构/字面文本回归 48 项通过；真实签名浏览器复验由 Docs 子任务继续。排序面板补齐方向/依据/颜色下拉框与 Form 标签的关联，颜色多级排序及横向排序两条浏览器闭环通过。40,000 行图表/透视图的原超时两项已定向通过，完整性能仍未验收。
- 原生回归：parser 单元 801/801、writer 单元 434/434 通过；已修注释空归档保存失败、标记源格式丢失、段落分页属性写出遗漏和段落修订证据 DTO 不一致。另纠正 XML 属性顺序、分段文字、浮点单位及页眉/页脚 OPC 路径测试假设。IO common、compute、bridge、server 先前命令成功；本轮 WASM 浏览器绑定、双端服务交互结果见下，未覆盖场景仍待验。
- 前端全量基线曾中断并出现 SSR 初始化超时，现按文件分批持久化续测。源码类型错误已清零，完整 `pnpm run check:types`（源码、测试和示例工作台）此前通过，2026-12-07 15:42 本轮完整类型检查通过；14:26 生产前端构建通过，之后的绘图区 Tooltip 调整已有浏览器回归，最终构建仍需覆盖。
- 样式/SmartArt 定向契约 379 项通过；图库 215 个入口全部能解析到现有完整模板，保留原始图库身份。浏览器已确认原弹层越界、主题控件高度和 SmartArt 四个 ID 不匹配；完整 Ribbon 浏览器回归 10 项通过（classic/grid、溢出菜单、窄视口、明暗主题、尺寸、SmartArt 和切片器预览），其余前端仍待验。
- API 回归批次 78 项中首轮 76 通过、2 失败；已修激活受保护格漏检与非活动工作簿切表错误增长内容版本，选区全套 31 项复测通过。OLE 预览迭代耗尽异常已修且 2 项通过；自定义元数据与菜单定向契约通过，其他 API 未全验。
- 本轮前端 14 个定向测试文件共 146 项通过（字符/段落修订、注释编辑/删除/移动、选区、XML 导入、函数预览及保护宿主）；修复无效字体步进参数抛错、稀疏行缺省尺寸、保护宿主缺失权限函数及图表页导入入口。修正测试的无 ID/无保护版本夹具、数组结果和来源元数据假设；SSR 套件曾初始化超时，独立单进程复测通过，不作为性能达标证据。新增 UI 改动仅语法/类型检查，画布、签名/纠错及窗口弹窗交互仍待浏览器验收。
- 前端样式范围覆盖控件、弹层、输入覆盖层和 Canvas，按 Sheets/Docs、明暗主题、classic/grid、缩放/DPR、选区/冻结/合并、字体/装饰/边框/填充/图片、编辑/历史/保存重开逐项验收，不能只验 DOM 或截图。当前 Canvas/样式 25 文件 260 项通过；导入样式与富文本编辑浏览器 2 文件 29 项通过，包含真实截图像素、50%/100%/200% 缩放、明暗主题、提交取消及历史。修复输入框漏下划线/删除线、边框宽度与几何不一致、短行大字体裁剪、公开快照丢样式引用、草稿中文输入撤销和逐输入导出完整日志；真实输入法及性能大样本仍未验收。
- 本次续接：Sheets 布局/默认样式浏览器 2 文件 31 项、Ribbon/分列契约 2 文件 50 项通过；修复视图数组公式部分清除/合并漏保护、图形/SmartArt 外链字段、跨簿图表外链目录发布及异步准备来源变更漏检，新增回归已运行。完整类型命令通过；Sheets 布局/默认样式与 Docs 颜色/缩放/工具栏浏览器合计 117 项通过（Docs 日志有 ResizeObserver 警告）。全量单元续测与修订/比较/脚注修复由主任务和唯一 Docs 子任务按归属继续。全量未收口，仍未验收。
- 原始点胶表复用现有 WASM 经 Worker→归一化→工作台检查：166 格，B5/B6/C5 编辑保持微软雅黑 12pt（文件 115% 缩放下为 18.4px），取消不改模型，Canvas2D 无页面脚本错误；只覆盖所列格子，不代表文件全部样式、页眉图片或 Office 往返已验收。上述浏览器扩展批次及完整类型检查已通过；真实输入法、全部样本及性能仍待验。
- 中断恢复后：主任务前三批 72 文件 822 项通过，分列集成 6 项及六个数据工具的同轮打开/失效回归 24 项通过；已修弹窗监听仅比较 editable 导致宿主失效未关闭，覆盖非活动、输入阻塞、内容版本变化和缺失 ID。DOCX 附件/切片器/外链生命周期 50 项通过，修正缺失写出回执和过期夹具，未放宽生产校验。四个 WASM 模块统一构建通过；真实 Chrome/Worker 平台 31 项通过（内存、lease、异步和输入桥），生产前端构建随后通过（仍有动态导入警告），最近 API/多语言/Docs 修复须再次类型及构建检查。
- 计算浏览器 15/15 通过，覆盖真实 Worker 传输、取消后恢复、旧版本及释放；协作双端离线编辑/插行/服务重启历史、外部访客邀请/持久撤销已通过。访客夹具移除保留身份前缀，生产身份约束未放宽。生产文件测试 16/16 通过（DOCX/XLSX、二进制 DOC/XLS、损坏输入恢复和真实下载重导入）。
- 独立 Microsoft Word/Excel 16.0 build20228 打开并另存 4 个导出样本成功，其实际另存文件再次浏览器导入 4/4 通过；报告为 `test-results/native-office-roundtrip.json`。仅覆盖报告列出的样本，完整格式/Pro 保真仍未验收。
- 主任务 22 批覆盖 517 个契约文件，其中 Docs 表格工具栏交由唯一子任务；其余 516 文件的最新结果为 7,996 项通过、0 项失败，包含初始化失败后补跑，未重复累计定向复测。已修多窗口切表误改主工作簿活动页、Solver 指定目标值时重复优化同一等式导致可行解误报数值失败、文本导入把引号内换行/空格计入错误分隔符。Solver 原生计算全套 169/169 通过。组件浏览器及完整功能仍未收口。
- 关联工作簿发布失败回滚时同步重建计算客户端版本，防止后续编辑被误判版本倒退；关联发布/历史/同步会话 29/29 通过。签名工作簿激活改为核对当前编辑模型 ID，避免比较到另一个工作簿；签名证据 9/9 通过，激活/归档联合回归仍需收口。
- Ribbon 的 40 个新增入口/标签页/分组目录覆盖 19 种语言，来源和适配保存在 `third_party/onlyoffice-ribbon-locales/`，区分单元格评论与批注；i18n 契约 9/9 通过。非 Docs 原 67 文件组件浏览器队列已执行并完成失败项定向复验，图表对象/曲线/旭日图/矩形树图等复测 33 项通过，标题悬停/编辑/拖动 6/6 通过；绘图区 Tooltip 拦截恢复按钮已修，恢复单项/位置/大小/整体布局的真实浏览器复验通过，透视图面板测试已改用实际命令边界；配对/配置边界 15 项、展示与派生缓存 6 项、图案像素 1 项通过。透视图菜单遮挡值字段按钮已修，9 项定位契约和 2 条 Amount 入口浏览器复验通过；词云上传/取消/主题 4 项、值显示方式整文件 118 项通过。完整图表工作台 8 项通过，测试的动态导入/同步编辑改为持有并释放模块句柄，避免操作已执行但浏览器自动化丢失 Promise 的误报；已完成报告归并，重复/改名用例复用已有结果。Docs 唯一子任务已交接并关闭测试服务；性能、真实输入法和全功能验收仍未完成。
- 历史 Sheets 阶段使用一个 Docs 子任务，主任务负责 Sheets 和共享边界；当时优先原生与前端测试，再统一构建 WASM。原始日志在忽略目录 `.codex-artifacts/validation-20261207/`，非另一份功能清单。当前按 PDF 优先、实现完成后统一验证的安排推进。

## 共享功能

三类状态栏的缩放滑柄共用固定 Univer `packages/ui/src/views/slider/Slider.tsx` 的键盘步长：方向键 10、翻页键 100、首末键为各端下限/400。指针仍可按 1% 调节，不改变已有视图命令。Docs 加减按钮也按边界钳制。按同目录 `ZoomInput.tsx` 接入共享百分比输入及对应产品的缩放预设：Enter/失焦按当前宿主命令提交，非法输入或取消后显示实际倍率，宿主变更丢弃草稿。Docs 工具栏及底栏复核文档的缩放操作锁（可经 FDocument.getCommandDisabledReasons 查询）。PDF 已按下列同版发行物改为 7 项专用预设；滑轨已接 100% 中点与 50 ms 拖动提交，实机、输入法及多宿主行为未验收。

搜索功能：按固定 Univer `ui/src/views/components/feature-search/FeatureSearch.tsx` 显示父项/选项名及路径。恢复编辑器焦点后重新读取当前入口与命令参数，不再分派已隐藏、卸载或替换的旧命令。保留对上下文和插件菜单的路由；契约草稿未运行。

共享“搜索功能／快捷键面板”：修复 PDF 已激活却按 Sheets/Docs 单元查找宿主的问题。按钮定向到发起的 Ribbon；同一单元多个视图的公开命令仅选唯一可用或唯一聚焦宿主，命令监听器替换目标则不投递。快捷键遵循固定 Univer `ui/src/controllers/{feature-search/feature-search,shortcut-display/shortcut-panel}.controller.ts` 的虚拟键值与禁用状态；PDF 按钮按 `ui/src/menu/shortcut-panel.menu.ts` 回显面板状态。嵌入 Sheets、PDF 双视图、PDF 工作台的契约／浏览器草稿未运行。

快捷键扩展：注册的 Mod 与程序触发共用宿主平台映射（Mac 为 Meta，其他为 Ctrl），不再误匹配另一修饰键；显式组合保持有效。对照固定 Univer `packages/ui/src/services/shortcut/shortcut.service.ts`。双平台浏览器草稿未运行。对照固定 Univer 的 ShortcutPanel，已接插件快捷键可选分组、描述和组内去重；三类面板订阅各自宿主的注册/卸载，未声明分组的绑定仍不显示。新增公开展示快照/订阅和浏览器草稿，未验收。

| ID | 功能 | 状态 | 简短待办 |
| --- | --- | --- | --- |
| COMMON-01 | 应用壳、Ribbon、面板和状态栏 | 已接通 | 已补 13 个扩展位置；区分 Sheets 图标，命令弹层图文同行居中、视口限高及单层滚动已补；Docs 浮层图标/窄屏布局已调整，主题/边缘定位/焦点未验收 |
| COMMON-02 | 命令、菜单和插件 | 部分实现 | 已接服务栈、解析/写出/计算及功能 Worker 工厂；新增公式、SmartArt、PDF、邮件查询、快照、搜索、分页和水印文本实际接线、子工作台所有权及替换取消。其余独立调用覆盖和验收待补 |
| COMMON-03 | 选区、输入法、快捷键和剪贴板 | 已接通 | Docs 空结束取消、提交后输入桥退役和迟到回调已有合成 IME 回归；纯文本粘贴保留源 HTML 表格行列，切回源格式可恢复留存图像并沿用原撤销收据。浮层支持键盘取消回焦和 19 种语言，草稿未运行。真实 IME 和跨文档粘贴仍待验收。 [Docs 证据](../.codex-artifacts/univer-1.6.3/docs-paste-paragraph-tabs-static.json) |
| COMMON-04 | 主题、语言、地区和字体 | 已接通 | 已补字体目录与实例所有权；验证复杂文字 |
| COMMON-05 | 快照、公开 API、保存和撤销 | 已接通 | 已接联合候选/关联历史与回滚，回滚计算版本已修且 29 项通过；实例关闭逐单元释放并发布事件。保存/API 全覆盖未验收。[问题线索 #8484](https://github.com/dream-num/univer/issues/8484) |
| COMMON-06 | 查看、编辑、复制和输出权限 | 已接通 | 验证全部入口及异步权限变化 |
| COMMON-07 | 多人协作、离线和重连 | 已接通 | 已接 SQLite、IndexedDB 批量日志和幂等重试。双端合并不同宿主的 Docs 修订，检测同段偏移与表格归档冲突并进入恢复。双客户端离线/插行/重启及访客撤销已验，绘图及附件并发未验收 |
| COMMON-08 | 持久历史版本 | 已接通 | 新增签名历史整包/模型恢复、Manage 与重试重验、远端候选专属发布及未确认编辑守卫；草稿未运行，恢复/广播和真实签名文件未验收 |
| COMMON-09 | 内容比较、定位和恢复 | 已接通 | 验证复杂结构及资源差异 |
| COMMON-10 | 跨文档嵌入和附件 | 部分实现 | XLSX、DOCX 由 Sheets/Docs 双击、工具栏或 Facade 打开，保存经宿主权限与一次历史，写回直接 OPC 或 CFB Package、Ole10Native。内容型 PNG 可刷新。带宏附件保留原字节和类型。其他预览及独立 Office 激活待补或验收 |
| COMMON-11 | Canvas、WebGPU、Worker/WASM | 部分实现 | Sheets/Docs 已验真实设备丢失后的编辑及状态恢复；两者的 WebGPU 打印帧已验。完整后端对等、命中性能和物理内存仍未验收 |
| COMMON-12 | 图片、媒体和资源关系 | 已接通 | 验证复制、外部改写及资源释放 |

同步作业：**已接通**，包含已确认版本快照、差异及媒体清单；待验证排队、取消、重试和权限。

## Sheets 表格

缩放：按固定 Univer `set-zoom-ratio-from-toolbar.command.ts`、`set-zoom-ratio.command.ts` 接通工具栏 → 设置命令 → 视图操作；调整命令也经同一操作。按目标表透传图表页自适应，命令受理后才复位图表页滚动，扩展钩子切换隐式目标或改写参数时拒绝旧请求，嵌套操作可取消，底栏与工具栏反映各自依赖命令锁。已补命令与键盘浏览器草稿，未运行。

开始→字体：已按固定 Univer `sheets-ui/src/menu/menu.ts` 与 `font.menu.ts` 核对字体、字号选择器。非编辑状态反馈活动主单元格的有效样式，不因同选区内其他单元格不同而清空；编辑状态保留富文本选段反馈，步进与选区写入契约不变。主单元格切换与小数字号浏览器草稿未运行。按固定 Univer `sheets/src/commands/commands/set-style.command.ts` 与 `core/src/sheets/range.ts`，网格的粗体、斜体、下划线和删除线从主单元格（含富文本段）决定按下状态和切换方向，再写入整个可编辑选区；同步、Worker 与独立视图复用计算，草稿未验收。原生 XLSX `formatCells` 限制现进入字体、边框、数字格式的模型/独立视图校验，以及 Ribbon、画布和自定义数字格式面板；与输入值、插入公式的能力分开。契约草稿未运行。网格和公式栏的粗体、斜体、下划线、删除线及字号步进按固定 Univer `sheets-ui/src/controllers/shortcuts/style.shortcut.ts` 匹配虚拟键；无键码的输入桥才回退字符，额外 Ctrl+Meta 不触发格式命令。新增契约和浏览器草稿未运行。

开始→剪贴板：粘贴改为菜单入口，默认粘贴仍可从首项和快捷键使用；格式刷和清除格式复核原生 formatCells 限制，粘贴能力预测区分格式与列宽限制。已补契约及浏览器草稿，未运行。

开始左上角历史：对照 Univer `ui/src/controllers/shared-shortcut.controller.ts`，网格及富文本草稿按虚拟 Z/Y 和单一 Ctrl/Meta 分派，排除 Alt、组字、双修饰键和 Shift+Y；保留原 Shift+Z 重做别名。新增浏览器草稿未运行。撤销、重做图标随 RTL 对调，命令、位置和禁用条件不变；依据固定 Univer `ui/src/menu/history.menu.ts`，契约与浏览器草稿未运行。

共享历史续核（固定 Univer `6a0969cc` 的 `ui/src/menu/history.menu.ts` 与 `ui/src/controllers/shared-shortcut.controller.ts`）：Sheets 普通网格和图表工作表仅在本工作簿及其历史栈处于活动状态、Canvas 持有焦点且未锁定命令时派发快捷键；独立宿主未提供栈深度时保留 Canvas 请求事件；Docs 工具栏与 Canvas 按活动文档、对应方向的历史栈、只读与组字状态派发。Sheets/Docs 的产品别名继承同一单元的通用历史锁，回放前复核 BeforeUndo/BeforeRedo 期间新增的锁。PDF 沿用同一可用状态模式，Facade 和 Ribbon 随方向锁更新，同步写入守卫加锁时不移动历史栈。契约及浏览器草稿未运行；真实 IME、多宿主、文件往返未验收。

Sheets 格式刷按固定 Univer `ui/src/controllers/format-painter.controller.ts` 的焦点单元契约：打开后台 PDF 不打断采样，激活 PDF 或更换用户则结束旧会话；独立工作簿视图不改变主工作台的 PDF 焦点。嵌入工作台和独立窗口各自保存格式刷会话，关闭时只取消本宿主采样，不清除主工作台的新会话。可用状态及契约草稿未验收。

画布 Shift＋滚轮按 Univer `sheets-ui/src/controllers/render-controllers/scroll.render-controller.ts` 只横滚，优先 Y、回退 X。Sheets Canvas 图表子元素按冻结/滚动窗格命中，组合选框和图片手柄优先于下方对象；悬停退出清理提示。未做浏览器验收。插入→媒体组对齐评论上下入口、图片及超链接的上下文权限，图表类型菜单和迷你图复用选区判断。跨表焦点及文件往返未验收。开始→工具的 11 个顶层入口已静态核对：保护/清除子项区分权限，打印布局按侧栏开关高亮，打印侧栏宽 312px。浏览器未验收。开始→数字的格式选择器、百分比与货币按主单元格的实际格式反馈，预设弹层不保留伪选中。顶部文字方向区分六个预设图标，混合或自定义角度不误选水平；横向、纵向合并区分图标。顶部文本换行按溢出、自动换行、截断切换图标，混合选区不勾选；此项未验收。4 项滚轮增量契约通过；双轴浏览器用例和真实触控板未验收。

| ID | 功能 | 状态 | 简短待办 |
| --- | --- | --- | --- |
| SHEET-01 | 工作表增删、复制、排序和隐藏 | 已接通 | 按固定版 SheetBarTabs/layout，点选和键盘切页成功后回焦 Canvas，候选定位后复核宿主、内容、历史与输入，独立窗口共用激活链并恢复自身选区和缩放。新增浏览器草稿未运行，实际焦点、引用、撤销及文件重开未验收。[同版页签证据](../.codex-artifacts/univer-1.6.3/rea-sheets-tab-focus-20261212.json) |
| SHEET-02 | 选区、输入、填充、合并和移位 | 已接通 | 填充菜单定位、滚轮退出及会话清理见 `rea-sheets-fill-options-20261212.json`。无宿主的缩放与切表清理待核，未验收。已修正鼠标拖选/Shift 点击保留起始活动格，端点去重支持缩回原点及 Ctrl 多选；新增回归草稿未运行，真实 IME 与覆盖确认待验收 |
| SHEET-03 | 行列增删、尺寸和隐藏 | 已接通 | 验证对象锚点及资源同步 |
| SHEET-04 | 字体、边框、对齐和范围主题 | 部分实现 | 已补 XLSX 空白样式适配；真实样本 WASM 恢复全部 166 格（含 136 空白格），原生 3 项及前端归一化 4 项回归通过。默认垂直对齐按 ONLYOFFICE 改为底部；原样本三格输入样式及生成样本 Canvas2D 像素已验；已修编辑装饰线/短行字体/几何与公开快照样式绑定，全部冻结/高 DPR/WebGPU 及 Office 外部重开未验收 |
| SHEET-05 | 单元格富文本 | 已接通 | 本轮局部格式、输入与历史浏览器 19 项通过；真实 IME、复杂样本及原生保存重开仍待验收 |
| SHEET-06 | 数字、货币、日期和自定义格式 | 已接通 | 验证地区及 1900/1904 日期系统 |
| SHEET-07 | 冻结、缩放、网格线和视口 | 已接通 | 冻结拖动接可见末端、非零首行列和另一轴保留，见 `rea-sheets-freeze-guides-20261212.json`，未验收。核对冻结吸附及极大视区 |
| SHEET-08 | 复制、剪切和选择性粘贴 | 部分实现 | 粘贴按钮位置、展开、键盘及原剪贴板归属复核见 `rea-sheets-paste-options-20261212.json`，未验收。已接跨簿联合剪切、对象便携复制、数组锚点和来源权限。Excel HTML 新增原始数值、数字格式转义、强制文本及格内换行，草稿与独立 Excel 往返未验收。[问题线索 #6087](https://github.com/dream-num/univer/issues/6087) |
| SHEET-09 | 公式、名称、引用和重算 | 已接通 | 已接跨实例外链拾取、统一函数预览和身份/历史守卫。新补横向 SORTBY、布尔并列稳定顺序、IFS 区域形状及 MEDIAN 单格数组语义。逐函数、IME 和 Office 往返未验收 |
| SHEET-10 | 高级公式、数组和迭代计算 | 部分实现 | 定长和动态日历数组经 Excel 重算、另存及 WASM 回读 4/4；阻塞动态数组已验解除阻塞和重存回读，混合元数据、剪切与复杂函数待核对 |
| SHEET-11 | 值、条件、颜色和表格筛选 | 已接通 | 工作表和结构化表已补字面量通配符、否定前后缀、XLSX 原生读写及旧文件规则迁移。清除、重新应用、关闭及条件面板按真实筛选范围检查，不受无关受保护选区阻挡。Before 后重验目标和权限。多原因隐藏、专项草稿和 Office 往返未验收。 [同版筛选证据](../.codex-artifacts/univer-1.6.3/rea-sheets-filter-20261212.json) [发布线索 v1.6.2](https://github.com/dream-num/univer/releases/tag/v1.6.2) |
| SHEET-12 | 普通及多条件排序 | 已接通 | 固定版普通升降序按显式当前范围执行，扩展范围和自定义排序沿用自身入口。右键主区域补五项，与 Ribbon、Facade 和 Worker 共用权限、命令及历史。契约和浏览器草稿未运行，引用及原生往返未验收。 [同版排序证据](../.codex-artifacts/univer-1.6.3/rea-sheets-sort-20261212.json) |
| SHEET-13 | 数据验证、下拉和批量规则 | 已接通 | 手动列表项接拖动排序和取消，见 `rea-sheets-validation-list-order-20261212.json`，未验收。数据验证面板初始宽 312 px，数据规则共用选区权限。继续核对公式匹配、画布输入及全部输入路径，未验收。 [数据规则证据](../.codex-artifacts/univer-1.6.3/rea-sheets-data-rules-20261212.json) |
| SHEET-14 | 条件格式、色阶、数据条和图标 | 已接通 | 条件与阈值公式接按光标选区拾取本表范围，见 `rea-sheets-conditional-operand-20261212.json`，未验收。已接完整工作簿表达式准备/可见区缓存/截图打印；新增高于或低于均值若干总体标准差规则，模型/编辑/Canvas/原生读写共用，数值摘要走 Rust Worker；条件格式右侧栏宽 384 px，可拖动调整。管理中新建读取当前选区，常用规则表单按固定版取默认；工作表清除检查全部规则范围权限。范围选择支持 Canvas 多范围追加、整行整列及取消，确认只写草稿，应用进入一次历史。草稿未运行，公式范围引用、IME、双后端、大公式与 XLSX 未验收。 [数据规则证据](../.codex-artifacts/univer-1.6.3/rea-sheets-data-rules-20261212.json) |
| SHEET-15 | 查找、定位和批量替换 | 已接通 | 数据工具和 Ctrl/⌘+F 聚焦查询，Ctrl/⌘+H 展开替换并保留查询。Enter/Shift+Enter 前后定位，Esc 返回画布，组字期间不触发这些操作。沿用原 Worker 与替换历史。浮动宿主、默认范围、跨表、权限和取消待验。 [查找证据](../.codex-artifacts/univer-1.6.3/rea-sheets-find-20261212.json) |
| SHEET-16 | 普通及富文本超链接 | 已接通 | 工作台和 `navigateToSheetHyperlink` 纯工作表跳转保留选区，区域和定义名按合并范围展开并重验权限。冻结窗格锚点、同格多链接和临时跨表拾取已写，未验收。[锚点](../.codex-artifacts/univer-1.6.3/rea-sheets-hyperlink-anchor-20261212.json) [跳转](../.codex-artifacts/univer-1.6.3/rea-sheets-hyperlink-navigation-20261212.json) [拾取](../.codex-artifacts/univer-1.6.3/rea-sheets-single-range-dialog-20261212.json) 本批将工具栏、快捷键、右键、Canvas 预览接至插入、打开、复制操作及已有增删命令。共享层导出操作、类型和宿主绑定并在 Before 前捕获目标。富文本范围、权限、多宿主、XLSX 往返及冻结区域未验收。[链接证据](../.codex-artifacts/univer-1.6.3/rea-sheets-cell-hyperlink-20261212.json) 公式栏与网格按固定 Univer `sheets-hyper-link-ui/src/menu/menu.ts` 的 InsertLinkShortcut，只响应无额外修饰键的 Ctrl/⌘+K；不再拦截 Ctrl+Alt+K 或 Shift 组合。契约及浏览器草稿未运行；内部目标和文件保存待验 |
| SHEET-17 | 旧式批注、XLSX 线程评论和服务端讨论 | 部分实现 | 批注和评论接输入法保护及提及替换，旧式批注锚定等待补。见 `rea-sheets-comment-editors-20261212.json`，未验收。单元格评论面板增加当前表与全工作簿、解决状态及参与者筛选、回复展示、跨表定位和冻结窗格标记。`sheetThreadPanelRows` 仅接收已授权行。未验收。[面板证据](../.codex-artifacts/univer-1.6.3/rea-sheets-thread-panel-20261212.json) 批注/评论已接编辑、撤销、剪贴板、结构锚点及 XLSX 写出；独立 Office 重开、服务器细粒度评论并发和权限未验收 |
| SHEET-18 | 结构化表、计算列和汇总行 | 已接通 | 数值和区间保留输入草稿，日期支持季度与月份二级选择，见 `rea-sheets-table-condition-edit-20261212.json`。未验收。兼容旧记录筛选的存储键与类型组合，保留候选外成员，见 `rea-sheets-table-legacy-filter-20261212.json`。未验收。表头排序、手动筛选和日期格式取值共用表格上下文，见 `rea-sheets-table-{header-sort,manual-filter,record-value}-20261212.json`。未验收。表格设置草稿和计算列覆盖提示、按类型筛选记录、候选行计数和八列颜色筛选已写。见 `rea-sheets-table-{settings-draft,calculated-feedback,record-filter,color-filter}-20261212.json`，未验收。范围主题预览与移除接现有权限和历史，见 `rea-sheets-table-theme-gallery-20261212.json`，未验收。核对数组、未知样式和原生依赖。创建表格对话框支持标题拖动与当前页 Canvas 单范围拾取，拾取只更新草稿，单行、合并和已有表重叠即时校验，确认走原 add-table 与一次历史。独立 328px 单范围框限当前表，支持拖动，未验收。[范围框](../.codex-artifacts/univer-1.6.3/rea-sheets-single-range-dialog-20261212.json) [同版选区证据](../.codex-artifacts/univer-1.6.3/rea-sheets-table-selector-20261212.json) |
| SHEET-19 | 图片和水印 | 部分实现 | 图片实际Canvas指针已接固定Univer八柄、底部旋转/视口避让与迟滞，描边矩形命中、touch最近22px和仿射光标；四角默认等比、边柄单轴，保留显式keepRatio:false及Shift/Alt。20模型单位最小边长独立缩放，小导入对象拾取不跳大；补非零工作表原点、冻结窗格半开边界及unit/历史/选区重验。图片工具条真实DOM矩形纳入所有旋转候选与迟滞重验；普通hover用grab，裁剪保留move，忙态Delete和取消后的迟到keyup拒绝。新契约/浏览器草稿未运行。原生VML页眉图片、裁剪、打印帧和独立Excel另存回读已有证据；点胶首件原样本及其余图片格式未验收 |
| SHEET-20 | 活动行列十字高亮 | 已接通 | 共享 Ribbon 纯色菜单按 `swatchColumns` 排列，接方向键、RTL 和跳过禁用项，混合菜单保留列表，未验收。按 `rea-sheets-crosshair-theme-20261212.json` 接十六个命名色、透明度、状态栏八列色块、同色操作返回值及公共调色板。主题、冻结、多实例未验收。验证冻结及视图状态隔离 |
| SHEET-21 | 形状、连接器、组合和 SmartArt | 部分实现 | 按 `rea-sheets-shape-layers-20261212.json` 接浮动层和画布层分区、搜索、过滤、多选、名称与描述编辑、批量显隐和锁定，导出 `sheetLayerPanel`。组内锁定和原生重开未验收。图片/形状/Group共用同源Canvas八柄、旋转避障、命中与光标；普通对象角柄默认等比、Group自由，20模型单位下限保留仿射/反射/斜切与既有Shift/Alt。调整/连接点修非零sheetOrigin，调整点纳入旋转避让并标记截图overlay。Group/SmartArt工具条真实DOM矩形纳入旋转避让和释放；键盘共用IME/控件/宿主守卫，Escape分层取消与清选，SmartArt保留文本Ctrl+Enter/Escape。一次命令捕获unit/历史generation/宿主并在取消回调后重验；草稿未运行。VML模板、曲线、嵌套组、组内图片/裁剪、外阴影和单元格锚点可写成可编辑DrawingML。复杂旧特效及独立Office往返待补或验收 |
| SHEET-22 | 可编辑图表及图表工作表 | 已接通 | 按 `rea-sheets-range-ownership-20261212`，普通图表等范围手输后旧拖动失效。未验收。按 `rea-sheets-chart-source-range-20261212.json` 接普通图表跨表来源拾取、取消草稿和 `FChart.update`，未验收。图表接入图层面板分区，详见 SHEET-21，未验收。图表 hover/selected 外框及八向圆/胶囊柄按固定 Univer 接 Canvas，描边原点、仿射/反射光标、冻结四窗格、鼠标/笔矩形命中和 touch 最近22px共用几何。图表专属 `canvas-float-dom-manager.service.ts` 明确 `keepRatio:false`，保留自由四角、Shift等比、Alt中心及160×120最小显示边长。一次update-chart提交位置/尺寸/完整仿射，版本/用户/权限/重入/失焦/捕获丢失取消；Ant透明输入桥保留焦点和键盘，普通DOM hover及工具条穿透后清理cursor。绘图键盘统一拒绝已消费、IME、原生/Ant控件，支持跨realm和Shadow DOM；Enter不绕过组字，Escape按实例分层取消并释放捕获，拒绝迟到keyup；保留Shift 10步进。键盘新增16契约/10浏览器草稿，均未运行；真实触摸、历史/原生重开、逐图型、双后端及性能未验收 |
| SHEET-23 | 数据透视表 | 已接通 | 透视辅助框按会话隔离输入、取消与焦点。见 `rea-sheets-range-ownership-20261212`，未验收。按 `rea-sheets-pivot-range-dialog-20261212.json` 接 400px 主框及 328px 可拖动无蒙层单区框，选来源和位置，未验收。400px 插入透视表对话框支持无掩罩拖动与当前 Canvas 来源拾取，沿用现有来源、目标与确认命令。同版桌面入口位于分析组，移动 Data 组的入口单独记证。主画布右键单元格及列头增加同一透视表入口。范围外目标按命中定位，保留原选区。合并主格按同版扩展，扩展受查看权限约束。公开 `sourceRange` 仅用于透视表选择器。契约和浏览器草稿未运行。验证分组、下钻、刷新和原生缓存。 [同版插入证据](../.codex-artifacts/univer-1.6.3/rea-sheets-table-selector-20261212.json) [入口证据](../.codex-artifacts/univer-1.6.3/rea-sheets-data-outline-20261212.json) [透视右键证据](../.codex-artifacts/univer-1.6.3/rea-sheets-pivot-context-20261212.json) |
| SHEET-24 | 透视图 | 已接通 | 关联与独立透视图锁住常规来源表、范围及方向。公共更新和服务端待核对。见 `rea-sheets-range-ownership-20261212`。配对透视图沿用透视范围选择流程，见 `rea-sheets-pivot-range-dialog-20261212.json`，未验收。验证字段联动、历史和重开 |
| SHEET-25 | 切片器和时间线 | 部分实现 | `FWorkbook.openSlicerInsertDialog`、`bindSheetSlicerUiHost` 和 `sheet.operation.open-slicer-insert-dialog` 接选区或显式来源、字段混选、异步确认失败重试和默认视口居中。写入目标与活动会话分离。同表选中新绘图，跨表焦点、权限和文件重开未验收。见 [来源及定位](../.codex-artifacts/univer-1.6.3/rea-sheets-slicer-target-20261212.json)。按 `rea-sheets-slicer-dialogs-20261212.json` 接可拖动的插入和连接框、三列连接名单及新旧命令授权，未验收。透视与表格切片器、时间线设置及历史已验；匹配 WASM 的三种控件联动和 XLSX 重开、独立 Excel 另存后回读通过。其余组合与大样本性能未验收 |
| SHEET-26 | 迷你图 | 已接通 | `FWorkbook.openSparklinePanel/openSparklineSelector` 与右键、Ribbon 共用宿主命令。按 `rea-sheets-sparkline-anchor-20261212` 接范围、实际主格及组身份，刷新丢失原组时禁止回退。未验收。按 `rea-sheets-sparkline-sidebar-20261212` 接弹窗与侧栏容器、328px 范围辅助框、草稿及拾取隔离。多组显式定位与还焦未验收。按 `rea-sheets-sparkline-range-20261212.json` 接当前表来源和位置拾取、追加及过期取消。独立侧栏与多行辅助框待补，未验收。已补分组缓存、标记/零轴/胜负极值、数据与日期轴引用迁移、分组隔离及外链槽解析；新增隐藏汇总行日期轴依赖导入和日期制转换；草稿、权限和 Office 往返未验收 |
| SHEET-27 | 行列大纲分组 | 已接通 | 按 `rea-sheets-outline-level-permissions-20261212` 分轴判断各层权限，主线最小命中 14px。保留整轴恢复的原子权限判断。未验收。按 `rea-sheets-outline-canvas-20261212.json` 处理每层 20px、冻结区裁剪、分组线选择与层级展开折叠，单次历史和部分保护未验收。按同版桌面入口，组合位于数据整理组 classic 第 4 项、grid 第 2 行第 2 列；文本分列及其余扩展移到后列，原命令和权限入口可用。契约草稿未运行，嵌套、保护、隐藏组及设备端显示待验收。 [同版布局证据](../.codex-artifacts/univer-1.6.3/rea-sheets-data-outline-20261212.json) |
| SHEET-28 | 打印、分页、截图和 PDF | 部分实现 | 按 `rea-sheets-print-area-drafts-20261212` 隔离各表打印区域、重复标题及分页草稿。未应用的输入阻止工作台提交旧设置。跨面板与外部命令未验收。按 `rea-sheets-printer-flags-20261212` 接各表黑白和草稿设备设置，实际输出待补。浏览器保留拦截。按 `rea-sheets-print-errors-20261212.json` 接 `SheetPrintSheetSettings.printErrors` 四种错误值打印方式，普通同名文本不替换，未验收。原生 VML 页眉图片、裁剪、奇偶页和页码已验。按工作表适合页数及失效区域的临时忽略已有专项证据。同步截图新增Canvas→工作台→图表回调，先清ECharts axis-pointer并刷新当前干净位图，再取image命令；不改作者选区/历史，截图/打印排除drawingOverlay，活动草稿或忙状态拒绝。新契约/浏览器草稿未运行。按表黑白、草稿、批注、错误值、点胶原始样本和系统实际输出待补或验收。Office 转 PDF 见 [PDF-01](#pdf-office-output) |
| SHEET-29 | 多格式工作簿读取和 XLSX 写出 | 部分实现 | 按 `rea-sheets-printer-flags-20261212` 保留黑白与草稿打印的缺省、显式关闭与开启，迁移旧快照，原生重开未验收。接 XLSX pageSetup.errors 读写和旧快照恢复，SpreadsheetML 沿用 PrintErrors，见 `rea-sheets-print-errors-20261212.json`，字形与原生重开未验收。Excel 2003 XML 可读取并导出 XLSX，打印区域、重复标题、纸张和页眉页脚已验证 Excel 重开。其他旧格式复杂资源待验收 |
| SHEET-30 | 工作簿、工作表和范围保护 | 部分实现 | `sheet-permission.operation.openPanel` 和 `FWorkbook.openPermissionPanel` 接活动表的列表、选区与整表详情，已有规则按双 ID 重读。见 `rea-sheets-permission-command-20261212.json`，未验收。保护侧栏接当前表与全部表、跨表规则定位、多区域悬停和新建整表规则。见 `rea-sheets-protection-sidebar-20261212.json`。现有规则跨类型转换待补。修订支持来源与目标分别定位、跨表选区联动、按日志与修订号隔离裁决，拒绝插入前复核冲突。见 `rea-sheets-revision-navigation-20261212.json`，未验收。XLSX 保留次窗口。旧共享工作簿可审阅单元格及显式样式变更、更名、可逆行列增删和区域移动。行列恢复含本地公式和样式，补偿记录保留双表身份。复合结构、同步及 Office 往返待补或验收。 [原生移动记录](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.revisionmove) |

## Docs 文档

画布滚轮缩放依据固定 Univer `docs-ui/src/controllers/render-controllers/zoom.render-controller.ts` 与 `engine-render/src/basics/zoom.ts`：仅当前聚焦画布收到 Ctrl/⌘ 滚轮时处理，按主轴与事件单位计算倍率，不再按手势起始键或旧固定档位处理。保留文档选区及视图和内容历史隔离的契约；滚轮、输入桥、Footer 草稿未运行，触控板未验收。

开始→段落/列表：对齐反馈跟随起始段；缩进按导入的实际编号层级跳转，自动间距与混合清单不误勾；右键、Ribbon 与命令分发共用段落可编辑判断。受保护选区与稀疏编号文件往返未验收。

开始→字体与样式：正文和页眉页脚区分混合中西文字体；增减字号拒绝 Ctrl+Meta 误触，粗斜体、下划线、删除线与上下标按虚拟键匹配；色板预览归一化 Office RGB、命名高亮及 none，不回写原值。对照固定 Univer 字体格式菜单和快捷键，契约与浏览器草稿已补，真实键盘、浏览器和原生往返未验收。

开始→剪贴板：形状文字编辑时隐藏正文粘贴入口，不让已有正文选区接收误投的粘贴；清除格式按格式刷服务的清除流程退出会话。新草稿未运行。

Docs 格式刷应用期间忽略重入的选区提交；命令监听器新开的会话不会被旧单次刷写收尾关闭。依据固定 Univer 的 `ui/src/services/format-painter/format-painter-session.service.ts`；浏览器草稿未运行。 最近粘贴模式被拒绝后只关闭本次选项，不吞并其他粘贴操作。字体工具栏按固定 Univer `engine-render/src/basics/cjk-regexp.ts` 的字母表识别东亚字形；表格内检查项按所在容器的相邻段落取列表编号，多选新建列表。均已补草稿，未运行。

开始左上角撤销、重做图标按固定 Univer `ui/src/menu/history.menu.ts` 随工作台方向切换，保留命令及可用状态，未验收。

Canvas 主区域右键：按固定 Univer `docs-ui/src/menu/schema.ts` 的 MAIN_AREA 与 `context-menu.ts` 的 Copy/Cut/Paste/PasteSpecial/Delete/ParagraphSetting/SectionSetting/TableInsert/TableDeleteMenuItemFactory 核对。快捷组复制、剪切、粘贴，格式组选择性粘贴、删除，顺序不变。布局组改为段落设置、节设置、在下方插入、表格“插入”子菜单（上方行、下方行、左侧列、右侧列）、表格“删除”子菜单（删除行、删除列、删除表格）。子菜单 ID 沿用 `doc.menu.table-insert/table-delete`，每个子项单独判断表格命令状态，全部不可用时子菜单禁用。项目已接受的表格属性类菜单项排在两个子菜单之后，保留在表格组。删除类子项默认文案改为中文，新增 `doc.context.table-insert/table-delete` 中英文案。目录右键的更新和删除按 `docs-toc-ui/src/menu/menu.ts` 核对：仅当选区在目录内时显示，目录锁定时禁止更新，与现状一致。表格契约断言已改为子菜单结构，未运行，未验收。

查找按钮重复触发聚焦已有查询框；权限面板检查查看权限并在撤权时关闭。Docs Canvas 图表与组合对象的 hover、按下、双击统一命中，选中对象时不叠加正文插入光标；只读保留选框不显示手柄，捕获丢失取消拖动。未验收。高级块组按跨节、跨容器及表格完整性判断包裹；更多工具组调整评论、对象列表、图表、水印位置，输入法组字时禁新建评论。尚未浏览器验收。插入媒体、目录、内容控件组对齐表格结构选区、编辑权限和输入法限制；图片、代码块、公式、自动/自定义目录、重复节已补入口判断，未验收。插入组的分栏/分节/分页区分跨节与代码块选区，表格按钮和提交复用可用条件；未验收。开始标签字体组按固定 Univer 的 grid 宽度，段落列表及页眉页脚入口补齐 classic 排序，实际溢出未验收。顶部字号输入与增大字号命令统一以 400 pt 为上限，避免 350 pt 执行增大后变为 300 pt；未验收。正文与页眉页脚共享行内格式键匹配，按 Univer `docs-ui/src/shortcuts/toolbar.shortcut.ts` 限定修饰键和编辑焦点，不再把带 Alt 的组合误作加粗。已补契约和页眉页脚浏览器用例，未验收。

| ID | 功能 | 状态 | 简短待办 |
| --- | --- | --- | --- |
| DOC-01 | 文本模型、光标和自动排版 | 已接通 | 双后端的光标/权限/缩放及画布恢复 4 项通过；2,400 段的后端基线仍有长任务，大样本编辑、命中和内存未验收 |
| DOC-02 | 字符、段落格式和分页规则 | 部分实现 | 中文字号、逗号小数及两布局的行距菜单编辑、历史和快照已验；四项分页布尔值写出、继承和格式修订原生回归通过。注释栏、连续分节带及超高装饰已按物理栏流转。正文及页眉页脚段落快捷键仅接受 Shift 加 Ctrl/Meta 其中之一，避免双修饰键误改对齐或列表；浏览器草稿未运行。公开段落制表位已接 Canvas，显式停站已接原生 DOCX，独立默认间距保留在项目快照。跨页回填、复杂字符网格、RTL、Word 往返及新链路未验收 |
| DOC-03 | 分节、分栏、页眉页脚和字段 | 部分实现 | 连续分栏的图片重排、撤销及真实 DOCX 重开，旧文件不等宽栏恢复和页眉段落间距均已通过。跨节回溯、复杂页眉页脚及完整兼容样本未验收 |
| DOC-04 | 大纲、标题折叠和目录 | 已接通 | 验证复杂字段及 Word 更新 |
| DOC-05 | 编号、项目符号和复选列表 | 已接通 | 验证继续编号、分页和保存 |
| DOC-06 | 表格、合并、嵌套和跨页 | 部分实现 | 合并格局部清空、替换和绑定按来源槽位分区，按实际修改校验权限，见 `docs-table-{slot-clear,slot-binding}-rea.json`。未验收。矩阵粘贴按有效输入格、合并槽位和目标段落校验，见 `docs-table-{plain-paste,slot-paste}-rea.json`。未验收。补列类型、行高列宽、合并格复制粘贴和局部行列复制，见 `docs-table-{column-type,axis-dimensions,merge-paste,axis-copy}-rea.json`。未验收。本地合并格插入、裁剪、子树锁和标题拆分已写。补选区插入数量、列宽、类型排序与重复表头。见 `docs-table-{merge-trim,insertion-width,merge-extend,merge-lock,typed-sort,title-repeat}-rea.json`，未验收。合并和拆分按实际区域授权。拆分可恢复仍匹配的原格身份及当前正文。删除后重选已写。见 `docs-table-{merge-actions,merge-origin,delete-reselect}-rea.json`，未验收。合并格按逻辑轴格式化，触摸角柄保留原始位置和空白轻点间隔。见 `docs-table-{axis-format,touch-corner-radius,touch-empty-handle}-rea.json`，未验收。段落落点、成组行列重排、缩放引导线、跨栏片段、横滚中调宽及合并格结构选区已写。见 `docs-table-{paragraph-drop,range-drop,resize-canvas,desktop-slice,desktop-column,live-resize,merged-axis}-rea.json`，交互和重开未验收。按 `docs-table-focus-page-rea`、`docs-table-touch-dblclick-rea`、`docs-table-control-scrollbar-rea`、`docs-table-corner-move-rea` 接键盘目标页、触摸双击、控件悬停保留滚动条、同角柄选择和整表拖动。段落落点及真机未验收。表格右键保留结构选区，表头拖选限制在源片段。撤权取消拖动。浮动栏按同片段两端和可见范围决定方向及显隐。跨页、触摸和宿主遮挡未验收。见 `docs-table-context-selection-rea`、`docs-table-control-permission-rea`、`docs-table-popup-direction-rea`、`docs-table-popup-visibility-rea`。触摸窗口按物理片段定位，窄内表揭示沿用祖先窗口。行列标题接选中、删除预览及同表单轴重排。见 `docs-table-{touch-window-owner,narrow-child,header-state,header-drop}-rea.json`，未验收。重复表头控件按连续片段归组，插入取源行接缝，调整引导线限于可见段。见 `docs-table-{repeat-controls,insert-seams,resize-feedback}-rea.json`，未验收。表格悬停按物理片段区分，结构选区与移动焦点锁定目标。见 `docs-table-hover-zone-rea.json`，未验收。表宽阈值区分显式表宽和列宽。纸外裁剪、嵌套列逐层揭示、边缘连续滚动、滚动条拖动、重叠主体命中、行列控件避让及跨页合并热区接入。见 `docs-table-{width-policy,canvas-overflow,nested-columns,selection-edge,scrollbar-gesture,overlap-hit,resize-segments,control-occlusions}-rea.json`，未验收。正文嵌套表按祖先窗口裁剪并从内到外定位。活动页眉页脚跨页副本共享偏移，按宿主隔离查询和命令。无文本二次触摸清空结构选区与菜单并使输入会话失效，非空选区类型仍保留失效坐标。见 `docs-table-{touch-unresolved,nested-viewport,story-viewport}-rea.json`，未验收。宽表接横向滚动、拖选、设置偏移与列定位，公开 `DOCUMENT_TABLE_VIEWPORT_COMMANDS` 和 `getDocumentTableHorizontalViewport`。见 `docs-table-horizontal-viewport-rea.json` 与 `docs-table-viewport-api-rea.json`，脚注、浮动内表和复杂跨节裁剪待补，未验收。本批接触摸选表、单元格与文字编辑、角点拖选、滚动及惯性、Canvas 裁剪、移动工具栏和抽屉的颜色与布局子页。续页与重复表头、空白二次触摸、重排后的页码恢复和键盘避让已写。无文字落点时保留失焦结构选区。跨页合并、真机与 DOCX 往返未验收。[分片](../.codex-artifacts/univer-1.6.3/docs-table-touch-fragments-rea.json) [重排](../.codex-artifacts/univer-1.6.3/docs-table-touch-reflow-rea.json) [抽屉](../.codex-artifacts/univer-1.6.3/docs-table-mobile-panel-viewport-rea.json)[触摸证据](../.codex-artifacts/univer-1.6.3/docs-table-touch-selection-rea.json) 浮动表锚点换算、随文字移动、编辑历史及 Canvas 已验；页面与文字锚点样本分别通过独立 Word 另存及回读。按同版表格头行为接行列拖选及已选单行/列拖动重排，原命令提交一条历史。列插入权限覆盖整个逻辑表，末尾插行只在实际末行的可见下沿。浮动工具栏按结构选区和可见页面定位，合并、拆分、两端对齐和适用行列删除接原命令及权限。上下文菜单接实际命中的行、列和单元格清除命令；浮栏外点收起，保留当前实例锚框及 Ant 子弹层，命名样式读写左上逻辑单元格。现有文档命令接可选 `tableScope`，删除悬停范围走共享 Canvas 场景。后续接字体目录、字号、编号、符号和清单的左上单元格回显与命令，浮栏按同版六组排列，宿主失活或文档隐藏时收起。表内内容控件优先获得上下文 Ribbon，退出后保留手选普通标签。现代模式整表对齐可见禁用。新增草稿未运行，紧凑子面板、复杂跨节浮体、移动端、定制主题及 DOCX 往返未验收。 [表格头证据](../.codex-artifacts/univer-1.6.3/docs-table-header-static.json) [表格菜单证据](../.codex-artifacts/univer-1.6.3/docs-table-context-menu-static.json) [浮栏证据](../.codex-artifacts/univer-1.6.3/docs-table-floating-controls-static.json) [上下文 Ribbon 证据](../.codex-artifacts/univer-1.6.3/docs-table-contextual-ribbon-static.json) |
| DOC-07 | 图片、裁剪和文字环绕 | 已接通 | native/仿射/行内/批图与其他绘图共用DocumentDrawingControlOwner的八柄、旋转避障/迟滞、描边矩形命中与touch最近22px，scene/hover/press/preview消费同次prepared几何。角柄默认比例与两组fixMove分支、边柄单轴、20文档模型单位下限已接Canvas指针，保留图片keepAspectRatio/Alt及批图uniform契约。批图左乘公共变换，行内预览保留origin/矩阵/资源/crop；修选中native图片控制柄的双击优先级。权限/IME/捕获取消及历史/重开草稿已补，仅静态通过；真实IME/触摸、双后端、表格/脚注/页眉、DOCX/Word往返与性能未验收 |
| DOC-08 | 超链接、书签和锚点 | 已接通 | 验证结构变换及原生跳转 |
| DOC-09 | 全文及故事区查找替换 | 已接通 | 按固定 Univer docs-find.model 与 FindReplaceDialog，查找按选区首尾导航、定位不抢输入焦点、全部替换后回到查询框；查询框仅 Enter/Shift+Enter 导航，替换框回车不改写内容；打开、展开、关闭遵守快捷键开关并校验焦点归属，按钮仍可使用；受限段落不送搜索 Worker，替换复核权限，选区内查找不因故事区切换而扩大。新增草稿未运行；跨故事区、撤权、保护 DOCX 重开与单次撤销未验收 |
| DOC-10 | 线程评论 | 已接通 | 对照固定 Univer docs-thread-comment-ui/menu 和 ThreadCommentEditor 分离阅读与新增权限、按入口聚焦草稿；撤权/切用户清草稿，IME 期间不提交，编辑删除复核消息归属与线程状态。新增草稿未运行；锚点变换、持久同步及浏览器交互未验收 |
| DOC-11 | 内容控件和表单 | 部分实现 | 插入主按钮及子项按行内/完整块选区、容器和原生保护分别禁用；跨段局部、未知类型不误插，表格结构仍走重复节规则。参照固定 Univer docs-ui/menu/menu.ts 的选区与权限模式，块语义沿用项目原生命令。契约草稿未运行。已补 comb/填写校验和角色约束；新增表单签名插入、键入/手写/图片、图库、白底移除、清除及命令/Facade/历史/原生写出；白底移除走现有 Worker/Rust；异常导入、草稿及 Office 往返未验收 |
| DOC-12 | 脚注、尾注和分隔符 | 部分实现 | 修复分页、分栏块上的原生编号标记写回，脚注和尾注开头为分页符时均通过带水印双重 DOCX 往返；尾注表格按节栏宽排版，脚注/尾注表格浏览器 4 项通过。混合修订及复杂 Office 文件仍待验收 |
| DOC-13 | 代码块 | 已接通 | 已补代码行索引及滚动区域复用，移除逐容器全篇筛选与长行 spread；跨页、制表位和原生保存待验收 |
| DOC-14 | 块级多栏 | 部分实现 | 新增兄弟栏回放预算和超界对象的真实节/页归属，移除首帧兜底；注释联合排版和草稿未验收 |
| DOC-15 | LaTeX 和 OfficeMath 公式 | 已接通 | 验证嵌套、字体和原生编辑 |
| DOC-16 | 引用块 | 已接通 | 验证嵌套、跨页和保存 |
| DOC-17 | Callout 标注块 | 已接通 | 验证主题、对象和 Office 重开 |
| DOC-18 | 形状、连接器、组合和 SmartArt | 部分实现 | shape/chart/group与图片共用固定Univer八柄、旋转避障/viewport换边和迟滞，绘制/命中/hover/cursor共用prepared几何，反射/斜切保留屏幕控件尺寸。角柄默认等比、Group默认自由并保留Shift，边柄单轴及20文档模型单位下限已接实际pointer；source/权限/IME/失捕获取消和一次历史草稿未运行。VML混合组保留裁剪、成员顺序与story锚点；WordArt预设/调点/样式接原生读写。复杂旧特效、真实交互及独立Office重开待补或验收 |
| DOC-19 | 可编辑文档图表 | 部分实现 | Canvas数据页与本地工作簿刷新走一次历史，后者支持动态引用、命名区、跨表计算与嵌入XLSX缓存。样式编辑保留原工作簿。同帧派生数据/布局/scene提供真实格式化数据hover、精确路径/文字命中、Ant Tooltip和临时Canvas反馈，保留仿射/裁剪与非selectable遮挡，打印排除；按物理实例、用户、权限、IME和宿主取消。owner统一估算数据/布局/命令/交互索引内存准入与淘汰，不是实测堆峰值。26契约/18浏览器草稿未运行，固定开源无Docs图表专项，不推定私有Pro一致。在线外链、分组气泡、嵌入簿原位编辑、Word往返和完整交互未验收或待补 |
| DOC-20 | 文字和图片水印 | 已接通 | 浏览器 DOCX 水印矩阵 15 项、独立 Word 另存及匹配 WASM 回读 15 项通过；其他 Office 样本待验收 |
| DOC-21 | 打印和 PDF | 部分实现 | 已验 WebGPU 彩色/灰度打印图像、逆序、取消与资源释放。已接独立 Rust/WASM 位图 PDF。非连续物理页、打印选区、混合纸张、图形与系统实际输出待补或验收。原生保真和下载见 [PDF-01](#pdf-office-output) |
| DOC-22 | DOC/DOCX/ODT 读取和 DOCX 写出 | 部分实现 | 合成原生 DOCX 验证 52 MiB OLE 显示资源上限，截断文件报告格式损坏。约 153 MiB 的安卓样本仍受 50 MiB 预算限制，实物及资源保真待复验 |
| DOC-23 | 字数、页数和排版进度 | 已接通 | 按固定版本补 120 ms 防抖的文档/选区统计、物理页导航和 Footer，19 语言统计/扩展文案已接；当前 viewport 与 Canvas owner/generation 关联，横向页呈现与可配置页留白只投影派生布局。草稿和新链路仍未验收 |

<a id="pdf"></a>

## PDF 工作台与转换

PDF 状态栏缩放按固定 Univer `packages/ui/src/views/slider/Slider.tsx` 核对：加减从当前百分比增减 10，不先取整到十位；滑柄方向键 ±10、PageUp/Down ±100、Home/End 取 10/400，沿用可取消的视图命令，不写内容历史。键盘、按钮草稿未运行；滑轨分段映射、末次采样与窗口外提交已接通；百分比输入及预设见共享功能。

画布命中批注经可取消选择命令，图章选择被拒时不捕获指针，即使此前已选中同一图章。附契约草稿，未运行。旋转页上的图章拖动、方向键和公开 `FPdf.moveSelectedStamp(at)` 走同一 `pdf.ui.move-stamp`，按当前可视页归一化左上角定位，不改图章尺寸；取消、命令锁和原位移动不入历史。已补浏览器草稿。

批注面板定位/编辑/删除/回复/解决先核对目标与权限，拒绝不跳页；可受理的异步操作在目标页挂载后复核修订。未知批注范围、无匹配表单提交动作和无设计选区的删除不再误报成功。浏览器草稿未运行。

脱敏标记命令：选区、搜索结果、当前页和页码范围现在回传实际新增结果。空选区、重复标记、无效页和空确认拒绝，不产生内容历史；范围对话框提交与公开命令共享取消和权限检查，被拒绝时保留输入。已补浏览器草稿，未运行。

Univer 官方 PDF 对照表覆盖 15 类 70 项，列为支持 26 项、部分支持 8 项。支持项覆盖浏览与查找 4、文本与撤销 5、图像与对象 5、页面操作 5、标注 4、AcroForm 填写 1、保存和打印 2。部分支持项为书签和目标、链接和动作、查找替换、提取拆分、裁页及纸张、可搜索 OCR、可编辑 OCR、多文件批处理。OCR 与批处理仍有外部处理边界。公开指南还列出独立 PDF 单元、列表、表格、分隔线、原生文字、无界面 Facade 和工作台扩展。项目继续保留清单中已接受的补充能力。 [Univer PDF 功能对照](https://docs.univer.ai/overview/features/pdf) [Univer PDFs 集成指南](https://docs.univer.ai/guides/pdfs)

Pro 范围包括 PDF Exchange 的导入、追加合并、按本地快照或持久单元导出，独立 PDF Print，以及协作、持久历史和相关权限。导出处理当前已接纳的编辑，在线协作导出使用已确认的修订。本项目用已有 Worker/Rust/WASM 和 Rust/ntex 服务实现对应能力。Sheets 和 Docs 的公开 PDF 输出来自各自打印模块和浏览器保存，独立 PDF 的原生导入导出另有转换接口。 [转换总览](https://docs.univer.ai/overview/features/shared/file-conversion) [PDF 导入导出](https://docs.univer.ai/guides/pdfs/features/import-export) [PDF 打印](https://docs.univer.ai/guides/pdfs/features/print) [PDF 协作](https://docs.univer.ai/guides/pdfs/features/collaboration) [PDF 编辑历史](https://docs.univer.ai/guides/pdfs/features/edit-history) [Sheets 打印](https://docs.univer.ai/guides/sheets/features/print) [Docs 打印](https://docs.univer.ai/guides/docs/features/print)

<a id="pdf-office-output"></a>

| ID | 功能 | 状态 | 简短待办 |
| --- | --- | --- | --- |
| PDF-01 | Sheets 和 Docs 打印、独立 PDF 输出 | 部分实现 | 已接分页 Canvas、JPEG 页流与 Rust 写出。按各自页计划完成范围、选区、奇偶页、纸型和权限。分开验收可搜索文字、链接、目录、表单、字体和 PDF/A |
| PDF-02 | 原生打开、新建、保存和重开 | 部分实现 | 已接 PDF 单元、文件选择和拖放、原生保存、快照恢复及密码打开。保存、导出和切页提交活动输入。打印和快速打印共用忙状态、权限及真实修订检查；IME 或草稿提交拒绝时返回 false，不打开设置或启动打印。迟到的打印焦点恢复复核宿主、页、真实修订及当前焦点，不干扰已聚焦的新控件。新增浏览器草稿未运行。已连接单元可保存至服务端。复杂原生资源及独立阅读器保真待验。普通源文件的原生文字、图片和重复 Form 绘制已进入可编辑对象清点，打开原件、取消、保护及原生保存重开仍待验收。 |
| PDF-03 | Canvas 阅读与导航 | 部分实现 | `PDF-1.6.3-PAGE-WINDOW-ZOOM` 连续模式前后预挂两页，区分可见与预加载，工具栏缩放分别保留编辑页或阅读视口位置。未验收。`PDF-1.6.3-ACTIVE-PAGE-AREA` 编辑区边距和页间距取 24px，连续滚动按可见面积与 5% 视口阈值联动缩略图，首尾页和缩放预览另处理。未验收。桌面缩略图按可见区域滚动和预加载，移动抽屉保留缩放，分离单选、批量选择和菜单目标。未验收。[同版记录](../.codex-artifacts/univer-1.6.3/rea-pdf-page-panel-transform-state-20261212.json) 新增原生 PageLabels（前缀、十进制、罗马、重复字母、起始数）的有界读取；FPdf.getPageLabel/FPdfPage.getLabel、缩略图、组织器、链接/书签目标选项及状态栏共用逻辑标签，按标签跳转仍走 go-to-page，重复标签按物理页区分。未标记或过大/坏标签只回退显示，不改源。重排重开与浏览器草稿未运行。连续/单页共用旋转页面帧；缩放和侧栏宽度变化保留页内纵横读点，换owner拒绝旧滚动恢复，缩略图可视框裁剪双轴并排除预取邻页。缩略图上/下/Home/End走可取消跳页，拒绝保留焦点，成功后捕获已接受修订，按owner/真实修订/宿主恢复目标焦点；新输入获焦不再夺焦。侧栏独立滚动后，Home/End 命中已活动页也会在命令接受后重新显示页卡，等虚拟行挂载并复核修订才聚焦；拒绝不滚动。已补契约及浏览器草稿，未运行。首/末/前/后页及缩放别名回传底层命令结果；历史快捷键先检查命令锁再提交草稿。同一 PDF 多宿主的显式请求绑定注册生命周期，卸载重挂不复用旧请求；输出保留无界面路径，多活动视图且无唯一焦点时拒绝跳过草稿。契约草稿未运行。保存按协作会话隔离忙状态，下载副本异步返回时复核文档/用户/导出权限。查找/替换拒绝不可搜索状态，迟到聚焦核对宿主。连续视图滚动选页及邻页首笔改经可取消 go-to-page（preserveScroll），不重新置顶；滚动跳页取消还原原页上次读点而不是页首，拒绝的画笔手势不写入目标页。已补浏览器草稿。可见邻页文字有界缓存，首次手势激活页保留当前工具；等待激活期间同步核对owner/宿主，pointerup/cancel/失焦/Escape拒绝迟到输入。手形绑定当前页/用户/宿主和同步取消，隐藏/失焦/原生捕获失败或断开不继续滚动；滚动更新页码，状态栏页码仅提交已编辑的值，Enter 引起同步失焦也只发一次跳页；拒绝后回填真实页码，不覆盖更新的输入或另一个宿主。新增浏览器草稿未运行。新草稿未运行，大文件、双后端和无障碍未验收。滚动反馈按帧合并。缩放即时更新视图几何，活动栅格完成后只请求最新 DPI。 |
| PDF-04 | 文字选取、复制、查找和替换 | 部分实现 | 对照固定 Univer docs-find.model.ts 的 scrollToRange，PDF 命中定位取多段包围框并按最近边缘滚动，范围大于视口的轴以首段定位；本页重复定位不先跳页顶，无关修订不拉回原字段/批注。契约草稿未运行。 已接命中/复制/大小写/全词/结果导航。文字/区域/墨迹/图章共用page-pointer所有权；选择/焦点回调后和每次预览/松手实时检查工作台页/用户/模型修订，拒绝Vue属性更新前的重入旧手势；终点文字回调再次重验才应用标记。失焦/隐藏/Escape/捕获失效取消，foreign pointer不打断；父级手形接管后的旧click清理。查找上一/下一项、F3/Shift+F3、关闭/替换走可取消命令，IME拒绝导航/关闭。替换按钮与 UI 命令按有效搜索结果分别判定本页/全文档；预览截断不据此排除后续页，原生 Facade 不依赖 UI 搜索。空查询、空结果、跨页请求、IME及无选中文字不再误报替换已受理；本页替换排队时切页会取消，全文替换保留文档范围。回归草稿未运行。原生替换UTF-16区间保留中间runs格式。新增草稿未运行；复杂字体、非拉丁文字、阅读顺序及新链路未验收。按当前原生绘制次序定位，精确对应单一已建模绘制的序号替换更新对象与 UTF-16 范围。旧快照先重播原始流前缀再加载对象；新全文替换的原生计数和写出均使用同一作用域。跨绘制分组及旧版无作用域的后置原始流混用仍待核实。 |
| PDF-05 | 编辑文字、段落、列表和表格 | 部分实现 | 原生 contentLayout 导出UTF-16 glyph/caret几何，接混排WebGPU/Canvas2D覆盖层、字级命中/光标移动/单词选择和Ant输入桥；等待当前布局时显示 Ant 输入桥的现有草稿，拒绝旧几何命中，每次原生布局完成后只处理最新草稿。Enter分段、列表降级/退出、Tab缩进/换格/追加行、首尾删除共用模型/Facade/UI命令。首次结构布局尚未返回时拒绝提交，不中断排版；同步命令监听器重入提交不会生成第二笔历史。新增契约草稿未运行。结构编辑命令回传是否受理，不把 IME、忙状态、非法范围或无操作的边界删除报告为成功；页内格式及结构命令拒绝跨页请求。画布双击、Enter 与 API 经相同可取消的文字/图表编辑命令，缺失对象不再误切选择模式；已补浏览器草稿。13 项文字/段落工具栏已接段落/列表选区和表格单元格，混合值不回退默认，折叠选区保留待输入样式；Ctrl/Meta+B/I走同一命令。同版 Vl/Iu/Lu 对照补水平缩放（面板 10–400%、整数）及字符间距（pt、两位小数），root/run/cell 继承与局部清除共用模型；Facade、格式刷、Rust Tc/Tz、原生 metadata 和 Canvas 采用相同坐标，数字列表竖排同步间距，零缩放保留 caret。正文与合法选区原子更新；新段落 resizeShape 复用原生排版，正文/框高合并一次历史，等待当前布局的提交保留草稿，页底溢出保留完整 story。公开适配查询与旧 metadata 缺省语义已接，竖排/shrinkText/列表自定义适配仍待核实。同owner Ribbon/弹层保留草稿，IME及临时锁保留末值，成功提交一次历史。Rust横竖排保留RTL片段、Unicode硬换行与空行继承；片段每记录16384/总65536，glyph总65536、caret总65537，前后端16MiB逻辑预算不等于实测内存。普通原生文字已接对象与结构输入链；复杂字形及新 WASM、浏览器、原生文件和性能未验收 |
| PDF-06 | 图片和对象 | 部分实现 | `PDF-1.6.3-CONTROL-GEOMETRY` 调整旋转柄、连接线、手柄中心、鼠标和触摸容差、窄框移动与按下反馈。表格不显示旋转柄，分隔线仅保留左右柄。链接已接只移动原框，固定文字的来源标识与控制模式仍待接入。图片来源类型随换图、复制和原生元数据保留。无来源的 Blob 和旧原生图不推测类型，未验收。正文对象支持属性面板显隐、锁定、恢复和双轴镜像。原生 Form 隐藏保留数据，不能脱敏。命中、删除、重排和文字替换接锁定保护。未验收。[同版记录](../.codex-artifacts/univer-1.6.3/rea-pdf-page-panel-transform-state-20261212.json) 本批图片标签、右键与属性面板接 `pdf.ui.crop-image`。原图预览受复制权限约束，角点、移动、固定比例、方向键与重置通过 `pdf.command.crop-image` 一次提交外框及裁剪。旧百分比及 `setCrop` 仍保留外框。浏览器和重开未验收。[同版证据](../.codex-artifacts/univer-1.6.3/rea-pdf-image-page-elements-thumbnail-20261212.json) 已接JPEG/PNG插入替换、移动缩放、旋转裁剪及层序。固定Univer transformer 的1px外框、8px圆角柄、16×5胶囊边柄及1.5px描边由同源Canvas几何绘制/命中；小尺寸保留八柄，鼠标/笔按含半描边矩形和逆绘制顺序、touch按最近22px拾取。resize/rotation/icon分别保留局部-0.75/-0.5/-0.625px原点。底部默认41px旋转柄及图标沿用共享viewport避障/翻侧/inset与迟滞；连续角度不默认吸附。pointer四角按默认keepRatio与固定fixMove分支等比、边柄单轴；20页面单位最小尺寸保留小导入对象/零轴直线，边界插值保留旋转固定对边及已有页外溢出。对象更新锁保留外框/选择，取消手柄和预览；hover、格式刷、表单和图章按实际命中反馈。真实原生内容预览经公开`PdfRenderOptions.contentObjectPreview`→现有Worker/writer，不改模型/历史；调度仅一个活动任务+一个最新待办、125ms间隔，接同单元有界 Worker 复用，性能待实测。松手以完成预览Canvas移交页面背板，正式原生帧完成才替换；同页编辑保帧、无关不可变页复用，换用户/宿主同步清像素并拒绝迟到结果，提交拒绝则释放预览。一次命令合并bounds/angle、权限/页/修订/重入取消，完成后不抢回旧选择。最后采样遇零尺寸/非有限宿主或指针时取消，拒绝用旧preview提交。方向键微移经新增公开 `pdf.ui.nudge-object` / `FPdf.nudgeSelectedObject`，可取消并服从原生更新锁；参考固定 Univer `docs-drawing-ui/src/commands/commands/move-drawings.command.ts` 的方向命令，保留本项目 1/Shift 10 PDF 点步幅，不等同于 Univer Docs 的 2 单位。契约及浏览器草稿未运行。层序、剪贴板和格式刷沿用统一命令/历史；源对象按属性草稿提交后的样式取样，保留提交前的文字选区；格式刷/清除格式拒绝跨页命令，提交后复核对象、权限及锁。结构格式刷保留文字/ID/列表，工具切换提交草稿并拒绝IME。新增几何、生命周期、真实工作台帧交接/取消/历史/原生重开草稿均未运行；复杂第三方对象、表格格式刷、双后端及新链路未验收或待补 |
| PDF-07 | 页组织与页面尺寸 | 部分实现 | 页面网格的连续/离散多选、单事务旋转/删除、整体步进及拖拽重排共用UI命令和原生锁；批量pageIds复制冻结；组页网格保留虚拟区外拖动源，按宿主、用户、真实修订、原选区和本次原生载荷复核，外部载荷及无效/原位落点不发重排命令。组页预览按用户隔离；键盘定位不夺取新焦点。组页网格 Home/End 跨虚拟区导航，Ctrl/⌘ 导航只移动焦点，Space 组合键切选、Shift 延伸、Ctrl/⌘+A 全选；边界按键不反复切选，不产生内容历史。本项目扩展，非 Univer 私有 PDF 快捷键证据。已补契约与远距拖放浏览器草稿，未运行。新增close-page-organizer/reorder-pages，模态仅放行组页/跳页/缩放等关联入口，跳页成功才关闭。缩略图拖页按真实滚动视口与最终松手行计算插入位；边缘距离驱动RAF滚动，不改变活动页，虚拟列表最多额外保留一个native拖动来源，避免滚出后节点销毁。owner/用户/页数组/修订/锁变化与失焦/隐藏/Escape/外部drop/卸载取消帧和监听，松手仍由原move-page命令提交一次历史。插页导入、提取、拆分、下载格式、裁剪和纸张尺寸检查目标页后先提交正文/对象/表单草稿；拒绝的请求不清空工具状态。视觉签名、OCR、保护/解除保护及清理副本也在提交属性、表单和正文草稿后复核权限与宿主；输入法组合期间不打开工具。已补浏览器草稿，未运行。原生裁剪/尺寸或书签更新返回未更改时保留设置以供重试；文档属性更新被取消同样保留草稿。文件、页面框、目录、属性、签名、OCR、保护及清理弹窗关闭沿用宿主/页/修订焦点检查。越界/原位移动、不完整排序及全页删除在提交活动草稿前拒绝；合法组页操作提交草稿后再核对原页序、权限与命令锁。插入/删除后同步活动页与选区锚点。页码单选默认所选页；取消、原生锁或提交拒绝保留设置，成功后按宿主恢复焦点。原生复杂资源、交互矩阵与新增历史/重开草稿未验收 |
| PDF-08 | 合并、追加、提取、拆分和批处理 | 部分实现 | 已接多文件合并、按位置追加、页范围提取及分组拆分。原生顺序和目标已有专项证据。当前版本的批量、受保护源和大样本待验 |
| PDF-09 | 书签、链接与目标 | 部分实现 | `PDF-1.6.3-LINK-CROP` 保留裁剪前原生范围，移动后重新计算可见框与多边形。四向旋转和共享对象重开草稿未运行。`PDF-1.6.3-LINK-APPEARANCE` 接 `PdfRenderOptions.linkPreview`、临时原生页及提交后的位移与删除重绘。原生外观、裁剪边缘、取消和旋转未验收。`PDF-1.6.3-LINK-MOVE` 接选择模式拖动、键盘、取消及原生 `/Rect` 与 `/QuadPoints` 平移。单纯移动保留源动作。外观实时预览、裁剪边缘及文件重开未验收。书签和链接的选择、编辑、跳转走可取消命令；重验草稿、IME、宿主、页、修订及权限，临时写锁保留输入，非法显式目标不回退。目录局部展开独立于原生默认值，移动/撤销重算祖先，滚动不夺新焦点。重排/提取解析间接页号或页字典，合并将间接命名目标按源文件绑定；只改本地目标使用处，不改共享 GoToR 数组，新增原生往返草稿。原生直接/命名/GoTo 目标支持 XYZ、Fit/H/V/R，贯通 Facade、Ant 设置、Worker 和 Rust；Fit/FitR 居中剩余空间，FitH/V 不继承拟合轴旧滚动，重入导航优先。链接实际命中范围类比固定 Univer Docs 的 hover/clickCustomRanges；原生 /QuadPoints 区分斜四边形、多行间隙与 /Rect，旋转、改目标和重开保留几何与重叠顺序。点击、悬浮、右键共用命中；跟随/跳页/缩放锁影响激活而不妨碍切换链接，方向键和 Home/End 仅滚动 PDF 视口。右键重验活动页，跟随命令换页后不打开旧 URL。独立阅读器、浏览器交互、原生往返与契约草稿未验收；FitB/BH/BV 真实内容边界及其他动作待补 |
| PDF-10 | 原生标注与自由绘图 | 部分实现 | `PDF-1.6.3-STAMP-TRANSFORM` 图章复用批注控制柄、四边形命中、拖动预览与方向键。图章默认交互待核实，未验收。`PDF-1.6.3-FOREGROUND-PATH` 接连续笔迹、默认 2 CSS px 圆头与折点。临时预览的极密虚线可按覆盖率近似，原生参数保留，未验收。批注控制框复用 `PDF-1.6.3-CONTROL-GEOMETRY`，边缘保留避让，未验收。`PDF-1.6.3-ANNOTATION-CANVAS` 接选中标记和墨迹的画布移动、尺寸及旋转手柄、方向键、删除、取消。松手才提交，拖动显示选框并请求原生临时页。`PDF-1.6.3-ANNOTATION-NATIVE-PREVIEW` 含图章移动，真机未验收。按 `PDF-1.6.3-ANNOTATION-TRANSFORM/STROKE` 接四种文字标记和墨迹的中心旋转、双轴镜像、选框与命中、独立标记描边和虚线样式，写出 QuadPoints、InkList、AP 及重编辑元数据。预览接独立高亮描边、底边线、中线、八段波浪与连续墨迹虚线。原生 AP 接固定物理波幅和 BS/D、Border 虚线读取。外部自定义 AP、缩放和双后端未验收。批注层内接按索引插入和四向层序操作，原生按 Annots 槽位重排并保留审阅记录、弹窗、链接和表单。跨正文层序待补，见 `PDF-1.6.3-ANNOTATION-ORDER`，未验收。批注句柄已接框变换、独立显隐和锁定。清墨跳过隐藏及锁定项，锁定回复保护整条线程。纯状态编辑保留原生外观并更新 /F，Locked 同时限制内容，LockedContents 按只读处理。便签和图章的角度及镜像待补。未验收。[同版记录](../.codex-artifacts/univer-1.6.3/rea-pdf-page-panel-transform-state-20261212.json) 本批新增 `insertAnnotation` 和 `getAnnotationElements`，四种标记与墨迹按点转换，调整外观、位置或尺寸复用原命令，已写入的批注更新保留层序。`getAnnotations` 保留旧记录契约。独立填充和描边、任意角度与原生往返未验收。[同版证据](../.codex-artifacts/univer-1.6.3/rea-pdf-image-page-elements-thumbnail-20261212.json) 本页批注编辑/删除/回复/解决不再重复跳页；同步返回弹窗或原生命令结果，跨页仍经可取消导航，侧栏逐行响应跳页锁，不禁用当前页操作；只有滚动等待画布挂载。已补原生取消与历史不变的浏览器草稿，未运行。已接高亮、下划线、删除线、波浪线、墨迹和便签，支持颜色/删除/原生外观。区域/墨迹/便签/图章的预览与松手共用捕获owner；工具/页/尺寸/用户/修订变更同步取消，图章选择重入不再继续，松手应用最后坐标并仅提交一次。宿主断开/跨Document/失焦/隐藏/Escape/捕获失败释放帧与监听，迟到松手拒绝。新增契约及真实工作台失焦取消→新笔画→撤销/重做→原生重开草稿未运行；独立阅读器、真实设备和复杂原有外观待验 |
| PDF-11 | AcroForm 填写 | 部分实现 | NoToggleToOff 按当前覆盖值判断是否从选中转为空；原已为空的单选组重复清空不误报。 预填只读表单有原生提交按钮时允许进入填写，不自动提交或跳过本页按钮去其他页；无可写字段禁清空/重置，空白文档拒绝无目标填写命令。浏览器草稿未运行。 /MaxLen 在填写、设计默认值和 Rust 写出按 Unicode 码点计，与 UTF-8 字节预算分开；拒绝超限时保留草稿，未用 HTML maxlength 截断补充平面字符。共享字段按保留页上的可写 Widget 判定，不依赖首末 Widget 顺序。已补契约、浏览器及密码字段写出重开草稿，未验收。 填表提交/重置防同步重入：同次原生命令不重复写或提前离开，写入中出现的新草稿仍保留，Tab 等待新值提交。跨页 Tab 在 go-to-page 受理后才提交当前字段，拒绝或锁定时保留原页草稿；字段列表、前后字段命令和 Ribbon 按目标页锁/IME 判断。契约及浏览器草稿未运行。已接字段填写/跳转/复位及原生值外观，SubmitForm 支持 URL 编码、FDF、XFDF 和整份 PDF POST。完整 PDF 经现有 export 权限/Worker 写出、全部字段授权、修订重验及重复提交保护，PDF+GET 明确拒绝。无关修订保留输入法/草稿，同字段冲突保留输入并提示，延迟焦点校验 owner。Tab、Shift+Tab 与 Facade 共用旋转后的行列次序，填写跳过只读项。自动动作、高级字段及 GET PDF 待补，新链路未验收 |
| PDF-12 | PDF 打印和打印预览 | 部分实现 | 「开始」打印沿用 `pdf.ui.quick-print`，提交草稿后按当前批注显隐直达系统打印。文件页保留范围、顺序、纸型、边距、颜色和批注预览。UI、命令及 Facade 共用单实例打印会话，准备完成先释放栅格队列，浏览器 afterprint、取消或超时后释放打印帧。公开 `FPdf.isPrinting()` 和 `PdfPrintOptions.onPrepared`。低质量输出沿用 72 DPI 路径。新增浏览器草稿未运行，实机、特殊范围、兼容无 afterprint 的浏览器及移动预算未验收。 [PDF Print 证据](../.codex-artifacts/univer-1.6.3/pdf-form-print-wheel-evidence.json) |
| PDF-13 | OCR 和扫描件 | 部分实现 | 已接英简中识别、可替换服务及可搜索 Unicode 文字层。新增独立可编辑 PDF 副本，按识别行和几何生成文本框。每次 PNG 任务只组装目标页及其资源，旋转和页序沿用原生计划，识别结果仍按原文档索引提交。更换识别服务会取消在途任务。历史验证覆盖英文搜索层重开，新增多页顺序、旋转和服务更换草稿未运行。双语、复杂布局、真实复制字节和耗时未验收。 [OCR 证据](../.codex-artifacts/univer-1.6.3/pdf-ocr-raster-evidence.json) |
| PDF-14 | PDF Pro 转换和公开 API | 部分实现 | 图章接 `FPdfAnnotation.setTransform/setRotation` 和 `pdf.ui.annotation-transform`，保留 `moveSelectedStamp` 的外框定位。未验收。`FPdf.moveLink` 和 `FPdfPage.moveLink` 经 `pdf.command.update-link` 按旋转后页面的归一化左上角移动，快照拒绝原生链接改尺寸。未验收。标记和墨迹句柄接 `setTransform/setRotation` 和描边样式，公开 `PdfAnnotationFrame/PdfAnnotationPaint/PdfAnnotationStroke`，原生重开再编辑未验收。`FPdf` 与 `FPdfPage` 增 `moveAnnotation`，句柄接 `bringToFront/sendToBack/bringForward/sendBackward`，仅同层，未验收。批注句柄增加 `isVisible/isLocked/setVisible/setLocked`，正文句柄增加 `setTransform/setVisible/setLocked` 和基础形状查询。镜像保留两个原始标志，和发行包的矩阵归一表达有差异。未验收。[同版记录](../.codex-artifacts/univer-1.6.3/rea-pdf-page-panel-transform-state-20261212.json) 新增 `getData/getElements/getElementById`、图片构建器、显式点坐标及索引。批注位于正文上层。`getSource` 异步返回 Blob，`toBuilder/insertImage` 等待原生资源处理。`getImageSourceType` 与构建器支持 URL、BASE64 和 UUID。跨层排序待补，未验收。[同版证据](../.codex-artifacts/univer-1.6.3/rea-pdf-image-page-elements-thumbnail-20261212.json) 已接服务端单元导入、加载、确认修订导出、无界面对象和批注及表单、替换 Worker 和 OCR 服务。公开 `FOffice.appendPdfAsync` 支持 File、URL、显式或当前单元，沿用原生合并命令与一条历史。URL 按既有预算读取并重验用户、版本、权限及命令锁。草稿未运行，持久 API、扩展卸载、设备组合及新入口未验收。 [同版 Exchange 证据](../.codex-artifacts/univer-1.6.3/pdf-exchange-append-facade-evidence.json) |
| PDF-15 | 编辑历史、协作、权限和版本 | 部分实现 | 快照、服务端和写出校验图章基框、作者页旋转与外框。共享外观和协作草稿未运行。服务端补链接总量、边界、目标与同页替换引用约束。客户端恢复仍核原生来源和尺寸。见 `PDF-1.6.3-LINK-APPEARANCE`，协作往返未验收。新增批注变换框、描边色、透明度及虚线参数的服务端校验和恢复用例草稿，未运行。`annotationOrder` 按页保存稳定 ID，接快照、撤销重做、前端投影与服务端批注授权，协作重排和恢复未验收。ntex 同步确认快照、离线队列、版本查看和恢复。候选及服务端按页、对象和字段校验，批注独立授权。本地撤销保留可合并的远端编辑。版本列表按同版共享 History UI 的本地日期分组，保留服务端修订顺序和分页，展示已有作者与标记。草稿未运行。确认历史预览、局部授权、冲突恢复和实时生效未验收。 [History 证据](../.codex-artifacts/univer-1.6.3/pdf-history-editor-config-evidence.json) |
| PDF-16 | 配置、多实例和 UI 扩展 | 部分实现 | `pdf.ui.move-link` 接当前选中链接、宿主、页面、修订及写锁，浏览模式保留跳转。未验收。`PdfRenderOptions.annotationPreview` 按查看与批注权限生成临时页，排斥正文编辑预览和隐藏批注。未验收。批注变换命令可接收 `annotationPlacement`，冻结归一化框及角度，复核当前选区和原生更新权限。侧栏接 `pdf.ui.annotation-transform`，批注表单接描边控件，权限和主题未验收。新增 `pdf.ui.annotation-order` 和侧栏层序菜单，`pdf.ui.annotation-panel` 支持显式开关和原有切换。跨宿主、撤权未验收。新增 `pdfImageResolver` 配置及同名平台服务，按 UUID 取 Blob，卸载时取消待处理请求。新增显式 `pdfEditor.mobilePagePanel`、`pdf.ui.object-state` 和 `pdf.ui.annotation-state`，属性面板与批注侧栏恢复入口为项目适配。未验收。[同版记录](../.codex-artifacts/univer-1.6.3/rea-pdf-page-panel-transform-state-20261212.json) 新增 `pdfEditor.thumbnailWorkerURL`，左栏与组织器共用，后台普通页不切换通道。URL 由项目创建 module Worker，外部实例按请求借用，使用本项目协议。关闭、取消、多实例及真实文件未验收。[同版证据](../.codex-artifacts/univer-1.6.3/rea-pdf-image-page-elements-thumbnail-20261212.json) 四个主标签按 Univer 演示调整，文件、表单、脱敏复用 Ribbon。侧栏、画布菜单、快捷键和状态栏按单元分派。公开 `OfficeStudioOptions.pdfEditor.enabled`，缺省启用编辑。关闭时工作台进入阅读状态，Facade、原生命令和持久历史恢复共用限制，查看与输出服从原有授权。只读布局、独立缩略图 Worker 配置、宽窄屏、多实例、字体和扩展位置待验收。 [PDF UI 配置证据](../.codex-artifacts/univer-1.6.3/pdf-history-editor-config-evidence.json) |
| PDF-17 | 页内对象和排版 | 部分实现 | 形状、文本框、图片、图表、艺术字、几何层序及页码已接；矩形/椭圆的已有文字属性补接原生文本框写出，水平缩放和字符间距不再只存在于属性草稿。属性草稿按owner/页/对象及页框语义区分重置、保留和冲突；无关修订推进草稿版本，真实冲突保留输入并拒绝覆盖，提供重新载入属性。Apply/恢复整图/删除检查真实修订/IME/锁，延迟焦点与表格选区按accepted revision和宿主重验；跨owner/page/object重建面板。表格结构/合并/主题与局部六项字体接属性、Facade、页内输入及横竖排写出；恢复主题保留局部样式，无主题继承对象文字色，局部字体色优先。原生布局返回文本区域/颜色，键入合并重排。新格四边距按同版 O_/Kc 设为 4.5 pt，旧快照缺省仍为 3 pt。固定 Univer Docs 无对应四套调色板，参考 Sheets table-theme.factory.ts 的区域/空主题模式，色值精确对齐待核实。新增契约/浏览器草稿未运行，新链路及复杂排版未验收 |
| PDF-18 | 评论、盖章和签署外观 | 部分实现 | `PDF-1.6.3-STAMP-TRANSFORM` 预设外观合成页面和图章矩阵，导入图章包装各状态的源流，重置时还原原始 AP。外观缺失时保留平移。重开、不同阅读器和触摸未验收。批注侧栏默认全页线程、当前页切换、整线程筛选/分页；Canvas/命令先定位线程页，再把根/回复滚入自身列表，已可见不跳动或夺焦；owner/修订/宿主、隐藏/失焦/Escape和新输入取消旧定位，手动分页保留。手形模式跨页定位，编辑/删除/回复/解决共用 UI/原生命令锁。21 种已有图章保留名称/颜色/物理尺寸/本地日期和小页比例，零尺寸/无交集/非有限点拒绝，不清掉原工具或准备输入；一次原生批注历史，发布后的新修订/工具/选区/弹窗保留，scope 释放不恢复旧焦点。三类签署外观保留；图片签署接 PDF 六格式 Worker 预检、原资源和一次历史，保留 8 MiB/旧 Facade；键入签署接完整可覆盖字体目录和插件释放，过期预览不夺焦。图章/签署是已接受补充能力，按最近同版图片、批注与字体模式核对；五个 PDF 包的 324 份声明仅找到 STAMP 枚举提及，未确认直接 21 项目录或三模式签署 UI。旧原生结果不覆盖新交互；panel reveal、图章几何/重入/取消/scope、签署预算/目录/六格式原生重开草稿均未运行。自定义图章、提及和证书待补；主题/IME/设备、真实文件/两后端和性能未验收 |
| PDF-19 | 表单设计与角色 | 部分实现 | 设计 Facade 在进入 Worker 前按原生写出契约校验 UTF-8 名称、字段类型、选项及按钮导出值与默认值；复制部件坐标和选择项，调用方后续修改不污染已准备的 DTO。草稿未验收。 Widget /MK/R 与页旋转分离，活动输入框合成两者；有效 /Q（含 AcroForm 默认）用于文字输入对齐与原生外观，短 comb 值按整格居中或右对齐。Worker/Facade 新增兼容可选 widgetRotation、quadding。浏览器及原生样本未验收。 已接文本、下拉/组合框、列表、复选、单选和跨页共用字段的原生写出、历史和重开。原生 /Tabs /S 解析结构树 /K 与 OBJR，区分结构导航与原生绘制次序；Tab/Shift+Tab、属性面板及 FPdf/FPdfPage.getFormFieldsInTabOrder 共用页内次序，只读项不参与填写跳转。已补结构循环、重复/跨页引用、键盘与原生重开草稿，未运行。新增原生 /Tabs /R、/C 和 /ViewerPreferences /Direction。默认从左向右，按显示旋转排序，排列分组使用垂直于遍历方向的正交叠。交叠歧义、Univer 精确分组、交错非字段批注、角色及高级字段待核实。模型、Rust 与原生重开草稿未运行。 [AcroForm 证据](../.codex-artifacts/univer-1.6.3/pdf-form-print-wheel-evidence.json) |
| PDF-20 | 永久脱敏 | 部分实现 | 标记列表按目标页区分跳页锁：选择本页标记不触发跳页，跨页提交输入前先经可取消导航，返回后复核页、修订、标记与权限。浏览器草稿未运行。 已接选区/页范围/查找/区域标记及受支持字形、路径、整图移除。部分图片擦除支持有界8位Gray/RGB/CMYK无损流、Gray/RGB JPEG及8位灰度软遮罩，处理旋转/翻转/斜切并校验旧颜色/alpha流不可达。普通嵌套Form重写保留局部BBox/Matrix、继承及局部字体作用域；拒绝循环/残留别名，解码/操作数/字形/深度及父子输出/资源共用预算，安装前拒绝超额。自有对象私有作者层、透明组、复杂字体、硬遮罩/Matte、ICC/索引色、共享/重复绘制及交叠批注待补。原生/浏览器/重开草稿未运行，未验收 |
| PDF-21 | 隐藏数据与文件信息 | 部分实现 | 已接文件属性、Info/XMP 编辑，以及元数据、批注、附件、表单的选择性净化副本。`PDF-1.6.3-SANITIZE-CONTENT` 在清理副本中增加 `hiddenLayers` 和 `croppedContent`，处理默认隐藏的静态图层和页面裁剪框外正文。同版可逆图片裁剪仅作边界依据。动态配置、图片内部裁剪、组合样本和独立阅读器待补或待验，未验收 |
| PDF-22 | 文件保护和证书 | 部分实现 | 已接 AES-256 密码和权限，原生填表与批注可保留加密。签名面板核对原始 PDF 的 ByteRange、摘要和签署公钥，单独显示信任状态。证书签署、信任锚和新签名链路未验收或待补 |
| PDF-23 | 文件交付选项 | 部分实现 | 已接 TXT、JPG、PNG、可编辑文字 RTF 和 DOCX，以及可搜索 PDF/A-2b 归档，历史下载样本通过 veraPDF。在线副本走确认修订。复杂格式、PDF/A-2a 和在线交付未验收 |
| PDF-24 | 工作台辅助能力 | 部分实现 | 已接缩略图、目录、查找、功能搜索、快捷键配置、共享链接、在线成员、聊天、自动同步和离线恢复。宏、插件能力矩阵及在线交互未验收 |

此前 PDF 通过 Rust 70 项、完整类型检查、前端契约 44 项和生产构建。图章、签署、PDF/A、受限保存和 OCR 的浏览器定向 6 项通过。原生和浏览器下载的 PDF/A-2b 样本均通过 veraPDF 1.28.2。报告见 `.codex-artifacts/pdf-20261209/verapdf-{native,browser}-2b.xml` 和 `test-results/pdf-final-features-20261209.json`。这些结果不覆盖当前改动。新增协议、输入/IME、线程、表单提交、结构排版和原生重开用例均为未运行草稿；当前只做语法、相对引用、diff 和 Rust 格式化，类型、单元、构建、WASM、浏览器、文件往返与性能仍统一后置。

### Univer PDF 工作台入口

中文公开演示在 1500 × 1000 的 grid 布局显示四个主标签。经典布局、窄屏 More 和菜单覆盖复用固定 Univer 的共享 Ribbon 契约。下表记录演示可见位置和本项目链路，演示与 1.6.3 的一致性仍待核对。未公开的 Pro、插件动态位置及其他宿主模式待核实。 [Univer PDF 演示](https://univer.ai/zh-CN/demo/pdf) [固定 Ribbon 源码](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/ui/src/views/components/ribbon/Ribbon.tsx)

| 区域 | 演示位置与顺序 | 项目命令及后续核对 |
| --- | --- | --- |
| 开始 | 12 位。上行撤销、格式刷、跨行粘贴、复制、选择模式、组织页面、插入空白页、快捷键。下行重做、清除格式、剪切、搜索功能 | 撤销/重做图标按固定 Univer `ui/src/menu/history.menu.ts` 随工作台方向切换，命令语义不变；复制/剪切、粘贴和格式更新沿用页面模型、命令与历史。复制、剪切、粘贴及复制文字拒绝非活动页请求；剪切和粘贴提交草稿后重验目标页、选区与权限，迟到完成不覆盖新选区。浏览器原生复制/剪切/粘贴同走可取消命令，事件及剪贴板载荷按宿主请求隔离，不放入公开参数。PDF 对象复制/剪切生成 HTML 后再复核来源选区、修订与权限，纯文字与 HTML 同时放行；契约草稿未运行。同步命令仅报告是否受理，不代表系统剪贴板已写入；浏览器草稿未运行。选择模式分派文字、手形和对象工具；指定非当前页时不提交草稿或切换工具，禁用条件与下拉选项一致。从手形切换到对象后，粘贴按当前对象模式判断，不再沿用手形禁用状态；重选对象模式保留选区，不按插入工具二次点击退出。切换模式或全选被拒时不报告成功（未验收）。快捷键和功能搜索走共享 Ribbon |
| 插入 | 6 位。文本框、图片及右侧两行的段落、表格、分割线和列表 | 文本框、图片和结构对象按 Canvas 定位，表格支持网格选尺寸。表格尺寸、列表类型与换图选区在提交属性草稿前校验，提交后复核宿主、用户及换图目标；拒绝不产生额外编辑历史，已补浏览器草稿。分割线点击插入并记一条历史。插入工具（文本、图片、段落、列表、表格、分割线、艺术字及基础形状）在提交草稿前后核对目标页、编辑模式和命令锁，不在当前页代办其他页的请求；图表对话框检查目标页，文本框只对本次实际创建的对象开启编辑。已补跨页拒绝用例，未验收。形状、链接、页面文件和表单进入扩展组。五种表单字段插入命令共用活动页、设计权限、忙状态及草稿提交判断；填写时跨页选择及前后字段走可取消的跳页命令，拒绝时保留原字段。画布命中只接受当前页字段，不将过期点击当作跨页导航；不存在的目标不会提交草稿，清除/重置回传模型结果。未验收 |
| 批注 | 4 位。高亮，下划线/删除线，自由画笔 | 七个批注命令统一在提交草稿或切换画布工具前核对活动页、权限和锁；四种文字标记还要求复制权限，非法图章不清除原工具。批注编辑、便签和回复弹窗遇原生命令锁保留草稿并禁用提交，迟到提交不关闭新的弹窗。跨页拒绝、草稿保留及画笔浏览器用例未运行。所有标记由选区或 Canvas 上的绘制手势触发，并由原生批注命令写出。便签、签署、图章和脱敏按各自能力进入扩展组 |
| 视图 | 5 位。缩放、全屏、显示批注/连续滚动、属性 | 缩放、全屏、批注显隐和单双页展示是视图操作。属性先提交当前草稿，组合输入或提交被拒时不打开。全屏按钮与命令共享能力及请求中判断；重复设同一布局不提交草稿，缺失布局参数拒绝。上述链路未验收。属性按权限进入原生元数据编辑。导航和文件能力保留在后续组 |
| 侧栏与内容 | 左侧新建和独立滚动的页卡，中央连续/单页共用页面帧。组织页面进入独立页卡网格，打开前后复核命令锁；插页、移动或旋转后的自动定位走可取消跳页命令，取消不撤回内容编辑，也不覆盖监听器的新读页。组织器内部编辑保持网格打开（浏览器草稿未运行） | 缩略图点击或上/下/Home/End经可取消命令定位正文，成功后按已接受修订恢复合法焦点；窄侧栏按实际内容宽度等比缩放。拖拽按真实scroll-space和最终松手行的上下半区计算位置，边缘RAF滚动，最多保留一个虚拟列表外的native来源；拒绝其他载荷、旧owner/修订/用户/锁，并在失焦/隐藏/Escape/外部drop释放。连续/单页滚动、缩放及侧栏宽变化保留双轴页内读点，缩略图框裁剪真实双轴可视区域并排除预取页。聚焦正文时Ctrl/⌘＋滚轮经`pdf.ui.set-zoom`调整倍率，普通滚轮保持滚动；规则参照固定Univer `docs-ui/.../zoom.render-controller.ts`与`engine-render/src/basics/zoom.ts`，边缘滚动参考`engine-render/src/scroll-timer.ts`的最近模式，均非私有PDF实现证据。批量组页共用保存和撤销事务；新增几何、键盘、拖拽及状态栏浏览器草稿未运行，未验收 |
| 状态栏与扩展 | 页码与总数、缩小、重置、滑块、放大、菜单。扩展及溢出数量随视口与注册变化 | 状态栏走 `pdf.ui.go-to-page`、`pdf.ui.set-zoom` 与导航操作。右键、插件、快捷键与视图共用命令与权限 |

#### 当前项目入口逐组清点（实现态，未验收）

依据固定 Univer 的 `packages/ui/src/views/components/ribbon/{Ribbon,RibbonGrid,RibbonOverflow}.tsx`、`ribbon-menu/{ClassicMenu,RibbonGridMenu}.tsx` 与公开 PDF 演示，项目入口定义在 `packages/office-studio/src/components/pdf/PdfWorkbench.vue` 的 `tabs/textFormatting/stampItem`，稳定 ID 见 `features/pdf/pdf-workbench-actions.ts`。下列 ID 省略 `pdf.ui.` 前缀；原生内容命令标 `pdf.command.*`。表中的数量按顶层控件位置计算，包含有条件隐藏的位置，不将菜单子项、字体目录或插件动态项重复计入。grid 的显式行列见前表；classic 沿相同组序，容量不足交给共享 More。

PDF 页面调整与 OCR：裁剪／尺寸输入组字时不提交或退出，锁定当前操作取消该草稿。页面尺寸提交后的跟随定位使用跳页命令，旧修订不覆盖新读页。OCR 的可搜索层、可编辑副本独立判断命令锁；撤回所选输出能力会取消识别，即便另一种输出仍可用。原生页框、目录、元数据、表单设计、遮盖与 OCR 的候选文件在写入守卫之后复核命令、用户、修订及取消；识别服务生成的 OCR 层还复核复制权限和服务身份。补页框输入及 OCR 撤权的浏览器草稿，未运行。

PDF 查找／替换：固定 Univer `find-replace/src/views/dialog/FindReplaceDialog.tsx` 以输入长度而非去除首尾空格决定是否可查找。工作台、Facade、Rust 搜索现在保留字面空格，与原生替换使用同一输入。替换排队或执行中取得作用域命令锁会取消该任务；写入守卫之后、内容和历史提交前再检查取消及原生命令锁。Rust、队列契约、原生 PDF 浏览器用例已补，未运行。

缩略图拖动可视区域：已按真实 **1.6.3 `tf/ef/Kd/Jd/qd/Yd/Xd`** 核对；活动页可视框内双轴拖动保留抓取偏移，不叠加链接跳转留白，其余页卡保留选页和原生拖序。平移和缩放按 RAF 合并，最终松手同步采用当前坐标并取消旧帧；无移动不发命令。有限坐标、正页框/视口/选框、真实 parent/document、页/用户/修订/权限/锁在捕获及提交前重验，几何变化、断开/跨 Document、隐藏/pagehide/失焦/Escape/失捕获/卸载取消，resize 只释放本手势预览。`tf/Xd` 按旋转页宽高及视口减 48px 求适页；缩放独立锁定仍允许单纯跳页。`qd/Yd` 保留原左上角、相对主轴和 0.05 比例下限，14px 右下抓柄向内放大、向外缩小，使用原 set-zoom 命令和背板。侧栏行高 210、页卡 202、容器 166、预览上限 148×156。`Vd/Hd` 保留 Ctrl/⌘ 切换、Shift 锚点范围优先和多选组插入位；Delete/菜单批量旋转/移动/删除与一次 reorder-pages 历史沿用现有链路。旧 `Mv/jv/w_/E_/D_/T_` 仅属历史缩略图依据，不能充当 1.6.3 来源。补几何、RAF/最终松手、取消/重入契约及 90/180/270° 浏览器草稿，全部未运行；原生重开、触控/主题、窄屏/高 DPI、双后端和性能仍未验收。见 `rea-pdf-alignment-review.json`。

本次续接按要求将静态检查、类型、单元、构建、Rust/WASM、浏览器、原生往返和性能验证统一后置。本次新增用例均为未运行草稿。

本批源码核对（均未验收）：
- Sheets 视图→显示→冻结窗格：固定提交 `packages/sheets-ui/src/menu/frozen.menu.ts` 的工具栏入口为 SUBITEMS，不是立即冻结的分裂按钮。现在点击主入口只展开六项菜单，选择后才走原冻结命令和工作簿历史；保留原命令 ID。按 MenuItemFrozen.tsx 用主单元格之前的行号和列字母显示冻结边界（首格 1/A），19 个语言模板来自同提交 sheets-ui/src/locale。已有命令参数不变。已补菜单契约和浏览器草稿，未运行。
- Docs 插入评论、视图页面设置：按固定提交的 `docs-thread-comment-ui` 菜单/面板及 `docs-ui/src/views/PageSettings.tsx`，页眉页脚选区不能新建评论但仍可打开面板，面板初始宽 320；页边距保留两位小数，清空按 0。页眉页脚导航的 Tab 顺序按转到页眉、链接到前一节、转到页脚；独立面板首节隐藏链接，首页不同和奇偶页不同用复选框，页码按钮使用当前语言。依据同提交 DocHeaderFooterFields / DocHeaderFooterRibbonControl / DocHeaderFooterOptions。草稿未运行。另按同提交 section-setting/Setting.tsx 和 paragraph-setting/line-spacing.ts 修正分节数字框空值与 0 的区分、节起始选项和表单行布局；切换行距规则取 Canvas 实际行高/字形高度，缺布局才用回退值。用例未运行。
- PDF 文本框：按 **1.6.3 `pdfs-ui Ry/tc`** 的 palette 分支，由本工作台主按钮拖到当前页时以最终松手点放置，沿用上次文字方向、列表/表格选项、命令和内联编辑；不足 4 CSS px 的普通点击、菜单箭头与 touch 保留原路径，页外取消。原按钮连接/禁用、owner/页/权限/命令/修订及有限命中在放置前重验；合法 begin 提交输入后重新捕获修订，隐藏/pagehide/失焦/Escape/dispose 取消旧手势，旧 owner 不取消新工具。旧版 `N_` 不再作为依据，同版 `N_` 实为焦点重试。补 0/90°、最终松手、取消、一次历史和原生重开草稿，均未运行；跨页旧请求明确拒绝，真实旋转页/IME/触控/双后端未验收。另按固定提交 `engine-render/src/engine.ts` 的分辨率监听，当前页原生栅格和选框背板响应屏幕 DPR 切换，手柄命中仍使用 CSS 像素。见 `rea-pdf-alignment-review.json`。

PDF 插入→文本框：固定 OSS 中的 Docs `docs-drawing-ui/src/commands/commands/insert-shape.command.ts` 插入 inline SVG，不作为 PDF 插字依据。实际依据为额外 **1.6.3 `pdfs-ui Ry/tc`**、`pdfs Ap` 及其声明：保留单击、累计 4 CSS px 拖绘和最小 12×15 pt 框，常规默认 132×33 pt、小页有界；拖回起点仍保持拖绘。横排/竖排预设、透明内区、5/3 虚线与 I 形预览标记按同版核对，竖排单击交换预设宽高，拖绘不交换，标记换到右上角。Enter 经同一落框函数使用悬停点或当前可视区中心；Ribbon 直接拖入与旋转投影见本页当前批次。旧 `N_/es/Eu` 仅为 1.5.2 历史符号，不再充当当前行为依据。[PDF 文本与列表](https://docs.univer.ai/guides/pdfs/features/core/text-and-lists)、[页面与元素](https://docs.univer.ai/guides/pdfs/features/core/pages-and-elements)、[FPdfPage](https://docs.univer.ai/reference/facade/pdf-page) 和 [FPdfTextBox](https://docs.univer.ai/reference/facade/pdf-text-box) 作辅助公开 API 核对，其文档身份未确认 1.6.3。已接点坐标 insertTextBox/getTextBoxes、整框读写/样式及层序，与 Canvas 共用对象、权限、历史和原生 writer；局部 UTF-16 样式与文字锚点仍未完成，不降级为整框修改。源页同名字体缺嵌字形时，新框嵌入字体子集并保留已有页内容，补字母 O 内孔及混合中西文字形/提取草稿。新空框输入桥透明；重编已有文字通过 Worker 原生写出/栅格暂隐该对象旧字形，保留源页图像、填充和描边，背景就绪后切换透明输入。取消不写历史，缩略图/原生导出不使用编辑帧。相关模型、Canvas、焦点、撤销重做和真实文件草稿均未运行；复杂页框、字体、触控/IME、两后端及性能仍未验收。

PDF 搜索功能读取当前 Canvas 的绘图／主区域插件入口；对象内置菜单共用同一命令清单，右键按命中对象判层序，搜索按已选对象取参数。已锁定、已隐藏、首尾层不可用的操作不会从菜单命令旁路提交草稿。依据固定 Univer `ui/src/views/components/feature-search/FeatureSearch.tsx` 的上下文索引模式；浏览器草稿未运行。

插入页菜单、形状菜单按各子项独立判断；锁定“后插空白页”或“矩形”不锁其他子项。沿用 Univer Ribbon 的菜单分组模式，补浏览器草稿，未验收。

PDF 格式刷、清除格式的图标与组字禁用状态按固定 Univer 公开菜单模式及项目输入约束修正。刷写及清除排除同步重入，Esc 退出可由命令监听器取消，不新增内容历史。参考 `ui/src/menu/format-painter.menu.ts`、`ui/src/controllers/format-painter.controller.ts`、`ui/src/services/format-painter/format-painter-session.service.ts`；并非 PDF 私有源码证据。浏览器草稿未运行。

| 类型/标签 | 从左到右的分组和项目 | 位置数与条件 |
| --- | --- | --- |
| 常驻·开始 | 历史：撤销 `pdf.command.undo`、重做 `redo`、格式刷 `format-painter`（双击 `format-painter-continuous`，Esc 或 Facade `cancelFormatPainter()` 走独立 `pdf.ui.cancel-format-painter` 命令，不占按钮）、清除格式 `clear-formatting`；剪贴板：粘贴 `paste`、复制 `copy`、剪切 `cut`；选择模式：`select-text/select-object/hand`；页面：`organize-pages/insert-after`；工具：`pdf.menu.print` 经 `quick-print` 直达系统打印，grid 双行；辅助：共享快捷键、功能搜索 | 13；撤销栈、对象/文字选区、编辑/组页/复制权限及命令锁分别控制禁用，选择模式占一个控件 |
| 扩展·开始 | 查找：`find/replace/select-all-text`；页面调整：`rotate-left/rotate-right/crop-page/page-size/remove`；OCR：`recognize-text` | 9；页面调整组按组页/页框能力隐藏，OCR 按服务能力隐藏；最后一页不可删除 |
| 上下文·文字 | 字体组10项：字体 `text-font`、字号 `text-size`、粗体 `text-bold`、斜体 `text-italic`、下划线 `text-underline`、删除线 `text-strikeout`、上标 `text-superscript`、下标 `text-subscript`、背景色 `text-background-color`、文字色 `text-color`；段落组3项：对齐 `text-align`、编号 `text-order-list`、项目符号 `text-bullet-list`；属性 `object-properties` | 14；文字格式共13项，独立文字上下文标签按活动草稿显示。按record/UTF-16选区或待输入样式回显，混合值留空；表格落到合并锚点单元格。IME/busy及原生锁禁用，范围变化拒绝重入；同版动态 schema、交互与原生重开未验收 |
| 常驻·插入 | 上行跨两行文本框 `insert-text-box`、图片 `insert-image`，右侧上行段落 `insert-paragraph`、表格 `insert-table`，下行分割线 `insert-divider`、列表 `insert-content-list` | 6；编辑权限；表格尺寸网格，列表子菜单项目符号/编号2项 |
| 扩展·插入 | 形状（矩形/椭圆/直线3子项）、艺术字 `insert-word-art`、图表 `insert-chart`、链接 `insert-link`、页面（前/后空白页/从PDF追加/页码4子项）、表单工具 `open-form-tools` | 6；形状及文字需编辑，页面按组页/追加能力，表单入口按设计或已有字段/动作可用性 |
| 常驻·批注 | 高亮 `annotation-highlight`，右侧上/下行下划线 `annotation-underline`、删除线 `annotation-strikeout`，自由画笔 `annotation-ink` | 4；标记文字还需复制权限和文字选区，均检查批注权限 |
| 扩展·批注 | 画笔选项 `ink-color`，便签 `annotation-text`、批注列表 `annotation-panel`、波浪线 `annotation-squiggly`、批注样式 `annotation-settings`，签署外观 `visual-signature`、图章 `annotation-stamp`，脱敏工具 `open-redaction-tools` | 8；画笔选项仅 ink 模式显示，内含颜色、清除本页新增墨迹和退出；图章分组共21项，脱敏按能力隐藏，签署外观与证书签署区分 |
| 常驻·视图 | 缩放 `set-zoom`、全屏 `fullscreen`，上/下行显示批注 `toggle-annotations`、连续滚动 `set-page-layout`，属性 `object-properties` | 5；缩放选择器回显实际百分比并列七个预设，界面及滚轮边界10–400%；全屏按浏览器能力禁用；视图不写内容历史 |
| 扩展·视图 | 适页/适宽菜单 `fit-page/fit-width`，缩略图 `toggle-thumbnails`、目录 `toggle-outline`、添加书签 `add-bookmark`，文件工具 `open-file-tools`、阅读/编辑模式 `toggle-edit-mode` | 6；适页/适宽为一个顶层菜单，书签按编辑能力，模式切换按编辑/组页权限显隐 |
| 上下文·文件 | 保存/打印组：`save/save-copy/download-formats/print/quick-print`；保护组：`protect/remove-protection/inspect-signatures`；属性组：`document-information/version-history/sanitize-pdf`；页面文件：`append-pdf/extract-pages/split-pdf` | 14；文件工具打开；解除保护仅加密源，签名仅有源信息，历史仅已连接会话；下载/打印/保护分别校验能力 |
| 上下文·表单 | 设计组：`insert-form-text/insert-dropdown/insert-checkbox/insert-radio/insert-list/design-form/remove-form-field`；填写 `fill-forms`；导航 `previous-field/next-field`；字段值 `clear-fields/reset-fields`；提交 `submit-form`；属性 `form-properties` | 14；设计/填写/工具入口激活；字段删除仅设计模式，提交动作子项按实际文件动态生成，填写和操作拒绝活动 IME |
| 上下文·脱敏 | 净化 `sanitize-pdf`；标记 `redact-region/redact-selected-text/redact-current-page/redact-page-range`；查找 `find/redact-search-hit/redact-search-all`；执行 `redact-apply/redact-list/redact-clear` | 11；能力及入口激活；查找截断时不准全部标记，应用/清空需已有标记，任务期间禁用冲突修改 |
| 上下文·对象 | 属性 `object-properties`、图表数据 `edit-chart`、换图 `replace-image`；层序 `object-front/object-forward/object-backward/object-back`、删除 `remove-object` | 8；对象选中显示，按图表/图片类型显示专属项，边界层序禁用 |
| 上下文·表格 | 表格主题 `table-theme`，单元格垂直对齐 `table-vertical-align`、背景 `table-cell-fill`，属性 `object-properties` | 4；表格对象显示，局部单元格与主题保留作者样式；IME、权限与命令锁生效，未验收 |
| 上下文·图片 | 换图 `replace-image`、裁剪 `crop-image`，左右旋转 `rotate-image-left/rotate-image-right`、横竖翻转 `flip-image-horizontal/flip-image-vertical`，属性 `object-properties` | 上次清点 6 位，本批在图片组第 1 行第 2 列新增跨两行裁剪。选中图片显示，预览要求复制与编辑权限。待统一复点和验收 |
| 溢出/插件 | 共享 Ribbon More；Facade 菜单注册、UI Parts、字体和快捷键扩展；Canvas `contextMenu.mainArea/contextMenu.drawing` | 对照固定 Univer `ui/src/views/components/ribbon/RibbonOverflow.tsx`，共享 More 面板按可用宽度并排或换行排列工具组；溢出项或菜单命令结构更换时关闭旧弹层，选中值及禁用反馈变化不关闭。契约草稿未运行。0个固定插件项；More数量依实际宽度/布局/注册结果，不能当作新增功能数。动态插入/卸载和窄屏仍待浏览器验收 |

上次只读 AST 复点（早于新增图片裁剪，本批尚未复点）：主标签常驻28位、已接受补充扩展29位、条件上下文71位，合计128个定义位置。统计含隐藏控件和不同区域重复命令。文字上下文14、表格4、图片6已纳入；菜单子项、侧栏与插件动态位置不重复计数。固定版发行代码已列入 `rea-pdf-alignment-review.json`，动态 schema 及实际行为仍未验收，不用历史 ONLYOFFICE 数量替代 Univer 证据。

| 继续向下核对 | 生产链路与状态 |
| --- | --- |
| 左侧页卡/目录 | 页卡导航/重排/右键和关闭走统一命令；边缘滚动、最终drop和键盘按PDF-03/07的owner与已接受修订处理。目录5个编辑按钮共用`add-bookmark/add-child-bookmark/edit-bookmark/move-bookmark/remove-bookmark`；Tree走`select-bookmark`→`go-to-page`，确认跳页才选择书签，精确缩放转发`set-zoom`；无页heading/同页选择也提交草稿并拒绝IME，准备后重验目标。两个关闭按钮复用toggle命令及锁；正文切页/重开目录展开活动祖先，虚拟树延迟滚入核对owner/修订/页/宿主，用户输入和原生生命周期变化取消，换owner清展开状态。参考固定Univer `packages/docs-ui/src/views/DocSideMenu.tsx`、`SideMenu.tsx`；新增草稿均未运行，未验收 |
| 组织页面/页码 | 原组页入口与新增`close-page-organizer/reorder-pages`统一UI事件，旋转/删除/整体前后移/拖拽到`change-pages`；页码到`page-numbers`。pageIds有界复制冻结，组织器模态仅放行关联动作，跳页取消保留网格；单选页码默认selection，失败保留输入。界面历史/原生重开草稿未运行 |
| 书签/链接目标设置 | 原有目标页之后增加目标视图Select：保留默认、Fit、XYZ、FitH、FitV、FitR；XYZ按左/上/缩放排列，FitH/V各1坐标，FitR按左/上/右/下排列，使用Ant Form/InputNumber。仅本地页目标显示，空轴与空缩放保留当前值，继承Form禁用/IME守卫。字段不是新增Ribbon定义位置；命令和Facade分别复用`edit-outline`及`add-link/update-link`，统一历史/重开。PDF精确目标数据参照固定x2t `core/PdfFile/lib/xpdf/Link.cc`，来源/许可证与适配登记在PDF-PORT-NOTICE |
| 查找栏 | 顺序为查询、结果编号、上一/下一项、大小写/全词、替换开关、关闭；展开后为替换输入、本页/全文档替换、取消及反馈。新增 `find-previous/find-next/close-find/toggle-replace/cancel-replacement`，共用UI事件/锁；查找栏的控件独立于 Ribbon 计数。导航拒绝不更改已接受结果，查询入队、返回和选中前后复核真实修订；无可用结果时 F3 不提前提交草稿。查询框仅 Enter/Shift+Enter 导航、裸 Esc 关闭，响应公开快捷键禁用状态而不影响按钮；Ctrl/Cmd+F/H 不提交正在编辑的页内文字或表单，查找栏内不重复打开已显示的模式；展开/收起替换后按宿主和焦点复核聚焦查询。IME守卫覆盖两个输入。固定 Univer 同包 controllers/find-replace.shortcut.ts、views/dialog/FindReplaceDialog.tsx；契约和浏览器草稿未运行。参考固定Univer `packages/find-replace/src/commands/operations/find-replace.operation.ts`，草稿未运行 |
| 中央内容 | `PdfPageCanvas` Canvas命中→工作台命令→Facade模型/权限→一次mutation；结构文字由 `getContentLayout`→`pdf.operation.layout-content`→Worker `contentLayout`→Rust共用写出排版。有界glyph/caret支持原文UTF-16、RTL视觉顺序、竖排列和裁剪缺口；Canvas覆盖层绘制混排及选区，Ant桥负责输入/IME。新格式工具栏、键盘、待输入样式和一次草稿历史参照固定`docs-ui/src/commands/commands/inline-format.command.ts`、`services/doc-menu-style.service.ts`；新增草稿未验收 |
| 右侧属性/评论 | 属性/批注/表单/脱敏列表关闭统一toggle命令；对象属性应用、层序、换图和删除共用锁，删除不先提交未应用属性并保留一次历史。属性草稿保留无关修订，实际对象/页框冲突保留输入并提供重新载入，Apply与延迟焦点重验owner/真实修订/宿主；见PDF-17。批注跨页定位走go-to-page，脱敏选择/删除走`select-redaction-mark/remove-redaction-mark`；跳页拒绝保留原选择，迟到焦点核对宿主/请求/新输入。评论全页线程→`select/edit/remove/reply/resolve-annotation`，整线程分页/筛选及选择项滚入参考`thread-comment-ui/src/views/ThreadCommentPanel.tsx`；具体回复只滚自身列表，用户分页不被旧selection拉回，旧owner/原生生命周期取消；见PDF-18。新增契约、取消/锁/冲突/删除历史及焦点草稿未运行，未验收；提及仍待补 |
| 辅助弹窗 | 图表、签名报告与版本历史关闭按文档/Studio/用户/页/修订恢复焦点；版本列表与预览跟随owner取消旧任务并释放旧预览。图表提交锁只禁保存，拒绝保留数据，成功后重验owner。版本协作与全部弹窗焦点矩阵未验收 |
| Canvas 上下文 | 文字/对象/图表/层序/图片、链接、批注及插件按命中显示；链接和批注侧栏/右键/键盘共用可取消命令及原生命令锁，表单侧栏/Canvas选择和Tab导航统一UI命令。段首尾删除接 `delete-text-record-boundary`，公开API同规则。完整能力矩阵待浏览器核验 |
| 状态栏 | 跳页输入1、缩小/100%重置/滑块/放大4、页导航开关1，共6操作位。跳页取消后回填，IME不触发跳页；翻页/缩放快捷命令统一转发 `go-to-page/set-zoom`，按钮/滑块/扩展沿用对应锁及取消事件。读点、焦点和全部新链路未验收 |
| 原生与性能 | 页、对象、批注和字段变更经 export Worker/Rust writer。普通源对象按绘制实例保留身份和未修改流，编辑局部实例时只处理相应源绘制。受预算的原生清点可回传不完整状态。普通未修改页共用同一 Worker 中的有界源解析，现有帧支持缩放期间即时显示。新增 Rust、WASM 绑定、协议、Canvas 和原生往返草稿未运行。真实 IME、双渲染后端、独立阅读器、大样本及内存未验收 |

历史批次只读静态检查：相对 `bb416c80` 的82个 TS/Vue/脚本文件、1007个相对引用，失败0；修改过的 Rust 文件已 rustfmt。未执行类型、单元、构建、Rust/WASM、浏览器或文件验证。新增段首尾删除参照固定 Univer `packages/docs-ui/src/commands/commands/doc-delete.command.ts` 的段落连接及缩进/bullet预处理；嵌套列表按项目已接受的 Enter 降级规则适配，固定源码对应分支仍有 TODO。结构文字格式刷取选区首字符/折叠前字符、替换格式不改文字与ID，依据同目录`format-painter.command.ts`。图片像素及Form处理依据固定 x2t 的 `core/PdfFile/SrcWriter/RedactOutputDev.cpp`，来源与适配记录在 `third_party/onlyoffice-canvas/PDF-PORT-NOTICE`，不作为UI参考。

### PDF 工作台历史入口记录

下表保留此前按固定 `web-apps f79972a4` 统计的入口数量和出处。当前布局、功能行为及画布验收采用新的 Univer 参考规则。 [参考边界](PROJECT_CONSTRAINTS.md#reference-sources)

| 区域 | 固定源码位置与数量 | 条件、入口顺序与命令链路 |
| --- | --- | --- |
| 常驻与 Home | `template/Toolbar.template`，共享 5 组 11 位，Home 浏览/批注 4 组 10 位，表单提交 1 组 3 位，编辑分支 6 组 33 位 | 共享保存、历史、查看和剪贴板。Home 按模式切换导航、填写、文字和页面编辑。当前页删除、旋转经 `controller/Toolbar.js:774,2799,2804` 调用 `asc_CanRemovePages`、`asc_RemovePage`、`asc_RotatePage` |
| File | `template/FileMenu.template` 与 `view/FileMenu.js:435`，17 个导航项、10 个面板 | 保存、另存/下载、副本、打印、文件信息、权限、保护与历史分别受宿主和文档能力约束。`controller/LeftMenu.js:253,262,333` 分派 `asc_DownloadAs`、`asc_Print` |
| Insert | `view/InsTab.js:52`，6 个有控件的组、11 位，另有 1 个隐藏空组 | 编辑且非填表模式。按页、文字及对象、链接等组排列。`controller/InsTab.js:682` 调用 `asc_AddPage`，插入位置取当前页之前或之后 |
| Forms | `view/FormsTab.js:62`，5 组 19 位，含角色标签 | 编辑或表单查看时还需 `canFeatureForms`。字段、角色、查找、清空和预览经 `controller/FormsTab.js:135,215,265` 到字段创建和表单状态 |
| Redact | `view/RedactTab.js:63`，3 组 5 位 | 编辑且非填表模式。标记、范围、查找、应用和清理经 `controller/RedactTab.js:125,187,201,215`；查找可用 `asc_RedactSearchElement` 和 `asc_RedactAllSearchElements` |
| Comment、Collaboration、View | Comment 5 组 9 位，注入 Draw 1 组 5 位。共享 Collaboration 有 9 组 16 个静态位置。View 7 组 12 位，含缩放标签 | Draw 经 `controller/Toolbar.js:1703` 注入。协作槽按评论、分享、并编、历史和聊天权限出现。查看模式、缩放与导航经 PDF `controller/ViewTab.js`、`Statusbar.js` 和 `PageThumbnails.js` |
| 扩展和溢出 | 3 个工具栏插件注册事件、1 个画布上下文扩展入口、动态插件标签及图表辅助标签。共享 More 工厂 1 个，左右侧栏各有 1 个溢出位 | `controller/Toolbar.js:401,677,1722,2985`、`controller/DocumentHolderExt.js:121,1469`。More 按标签和可用宽度生成，插件与图表随宿主和选择动态出现 |
| 侧栏和右键菜单 | `template/LeftMenu.template` 有 7 个直接按钮、5 个面板，`template/RightMenu.template` 有 10 个对象/签署面板。 `view/DocumentHolderExt.js` 有 8 个顶层菜单、35 个菜单构造、147 个静态菜单项构造 | 按浏览、浏览页、编辑、表格、图片/形状、文字、编辑页和表单分派。动态列表、只读权限、对象锁和所选页面仍需实测 |

历史出处见固定提交的工作台和布局记录。 [PDF 工作台源码](https://github.com/ONLYOFFICE/web-apps/tree/f79972a400c3a696490094961772d1f86fac1b82/apps/pdfeditor/main/app) [共享工具栏布局](https://github.com/ONLYOFFICE/web-apps/blob/f79972a400c3a696490094961772d1f86fac1b82/apps/common/main/lib/component/Mixtbar.js)

### Rust PDF 库核对

| 候选 | 已核对的能力 | 待验项 |
| --- | --- | --- |
| `pdf_oxide` 0.3.78 | 首选评估。MIT 或 Apache-2.0。公开 Rust API 有内存读写、页面操作、注释和表单接口，支持 WASM 及可选渲染。 [crate](https://docs.rs/crate/pdf_oxide/0.3.78) [编辑接口](https://docs.rs/pdf_oxide/latest/pdf_oxide/editor/struct.DocumentEditor.html) | 用项目工具链和真实样本实测 WASM、原生往返、中文字体和解压/渲染峰值，逐项核对加密、签名、脱敏和 PDF/A |
| `lopdf` | MIT。提供 PDF 对象、页树、内容流及原生读写接口。 [crate](https://docs.rs/lopdf/latest/lopdf/) | 可评估用于特定结构读写，需实测导入后的对象分配和内存 |
| `hayro` | 纯 Rust 的页面栅格渲染候选，提供页面解译和位图输出。 [crate](https://docs.rs/hayro/latest/hayro/) | 需核对浏览器构建、页面外观覆盖、加密和透明度限制 |
| `pdfium-render` | Rust 绑定，涵盖页面渲染、读取和编辑，浏览器需要配套 PDFium WASM。 [绑定说明](https://github.com/ajrcarey/pdfium-render#webassembly-wasm) | 评估双模块部署、平台依赖、内存及现有 WASM 构建约束 |

独立 PDF 的 `office-pdf` 使用 `lopdf` 0.48.0 读写，`pdf_oxide` 0.3.78 解译文字与栅格。Office 转 PDF 的页流仍走 `office-writer`。原生保真、独立阅读器和性能按对应条目验收。 [原生 PDF crate](../crates/office-pdf/Cargo.toml) [Office 输出](../packages/office-studio/src/services/office-pdf-export.ts)

<a id="onlyoffice-additions"></a>

## 补充功能及纠错

已确认纳入的 ONLYOFFICE 补充功能适用与其他功能相同的 Univer 布局、行为、Canvas 和公开扩展约定。 [参考边界](PROJECT_CONSTRAINTS.md#reference-sources)

| 功能 | 状态 | 简短待办 |
| --- | --- | --- |
| 文本分列及高级数字选项 | 已接通 | 验证覆盖、取消和大范围 |
| 文本/CSV 文件、URL 和文本导入 | 已接通 | 已补 quoted sep、上游 53 编码及 UTF-7/32 流式解码；验证地区、文件和浏览器，未验收 |
| 普通 XML 数据导入及原子新建工作表 | 部分实现 | 已补空容器、日期顺序（DMY/MDY/YMD）、1904 转换及多份 XML 来源 XLSX 保存；核对更多地区格式和 Office 往返，未验收；不同于打开旧 XML 工作簿 |
| Excel 2003 XML（SpreadsheetML）兼容读取 | 部分实现 | 已接稀疏坐标、R1C1、数组、边框、批注、规则、工作表源透视和查询、打印。复杂资源和分页断点的画布效果待验收 |
| 删除重复项 | 已接通 | 核对复杂合并、评论和外部对象 |
| 单变量求解 | 已接通 | 验证非单调公式、取消和数值精度 |
| 多变量规划求解 | 部分实现 | 已补依赖列证明、系数探针信号消减、乘积下溢和融合消元守卫，允许零精度设置；病态模型保守返回数值限制。草稿、实际求解及性能未验收 |
| 排序扩展、合并确认和相同验证规则 | 已接通 | 验证重入、权限和文件重开 |
| 冻结拖动及行列尺寸反馈 | 已接通 | 核对吸附及极大冻结视区 |
| 字号阶梯、大小写和自动段落间距 | 已接通 | 核对条件表格样式及 DOC 继承 |
| 非断行文字和软连字符 | 已接通 | 验证真实字体和 Office 往返 |
| 文档符号与表情选择 | 已接通 | 保留虚拟列表，已补共享提示/变体弹层、导航索引、响应列数和焦点清理；新增交互与性能草稿未运行，滚动收益未验收 |
| 文档兼容模式及分页纠错 | 部分实现 | 已补跨栏注释/装饰和稳定候选的有界回填、完整恢复及预算诊断；复杂兼容文件、长期收敛和全局最小性未验收 |
| 多原因禁用及输入状态 | 部分实现 | 独立原因租约、命令事件重验、子工作台隔离已接。Sheets 普通单元格编辑、文本、公式与 IME 绑定命令状态。其余内置原因及异步提交待收口 |
| 修订跟踪、接受/拒绝及文档合并 | 部分实现 | 比较/合并对话框发现原稿版本变化后禁用提交及旧修订稿选择，重开清空；两种模式的浏览器草稿未运行。审阅 Ribbon 与分发按同一写权限判断；原生写保护允许只读审阅，撤权清旧修订文本且不向新文档转移焦点，未验收。 正文和页眉页脚已接整段、整表删除、表格行及属性裁决。纵向合并整组可归档和恢复，归档文字及段落格式可独立裁决。不同宿主协作重放已接。复杂对象、同段偏移重算及原生往返待补或验收 |
| 拼写检查、校对和自动更正 | 部分实现 | 已接跨故事区拼写、个人词典及本地 Rust 英语 curated 语法/文风规则，支持原文 UTF-16、候选/删除、定位/忽略、权限与修订历史；其他语种、超长单句及统一验收未完成 |
| 文件加密、密码和编辑限制 | 部分实现 | Docs 本地与服务端接只读、仅评论及仅审阅提交检查，变基、历史恢复和评论入口重验；服务端原生契约已通过。服务端密码验证与解除、复杂修订重放证明及表单字段鉴权待补 |
| 证书数字签名和验证 | 部分实现 | 已接 OPC/XMLDSIG、CRL、OCSP、RFC 3161 与 XAdES 归档。新增 XPointer `element()`、XPath 子树条件及 Filter 2 筛选，包内片段单列覆盖。签名原生 27 项通过；通用 XPath/XSLT、其他 XPointer 及独立 Office 往返待补 |
| 外部链接更新和断开 | 部分实现 | 已接授权刷新/断开、图表重绑定及公式栏/函数参数跨实例或本地文件拾取，编号外链与格编辑同一事务；已有实际参数计算预览及来源/历史/用户变动拒绝。IME、草稿及 Office 往返未验收 |
| 邮件合并 | 部分实现 | 原生连接/映射/收件人及嵌套字段已接；查询筛选、Unicode LIKE、三态逻辑和稳定排序已接分步 Worker/Rust，保留地区比较、预算/取消/复制计量。匹配 WASM 重建、复杂文件往返和性能未验收 |
| 自由绘图及外部 OLE/图示编辑 | 部分实现 | Sheets/Docs 绘图常驻各 4 项，支持笔/荧光笔颜色与粗细。多笔刷 InkML、成组 VML 曲线、嵌入 XLSX/DOCX 编辑及内容型 PNG 已接。复杂图表外部数据更新和独立 Office 待补或验收。 [InkML 分组与兼容分支](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/1f2db05a-03df-4a03-b462-8a58cc3e96eb) |
| 屏幕阅读器及无障碍导航 | 部分实现 | Sheets 已接逻辑行列/合并与权限；Docs 新增段落/标题/表格/注释语义及键盘退出，保留表格换格和 IME 静默。真实辅助技术、跨 story 导航和草稿未验收 |
| 协作聊天和外部用户 | 已接通 | 已接聊天分段/幂等/事件、未读和滚动；外部邀请/接受/改名/权限/延期/撤销、文档范围及到期守卫、离线目录与权限成员源共用 Rust 服务/命令/Facade/Ant。单元/双客户端/重启草稿未运行，真实交互和 IME 未验收 |

<a id="customization"></a>

## 对外可定制约定

| 功能 | 状态 | 简短待办 |
| --- | --- | --- |
| 自定义菜单、子菜单和 Ribbon 配置 | 已接通 | 验证配置、命令和卸载 |
| UI 显隐和组件注册 | 已接通 | 已补全位置、组件所有权栈及管理；验证显隐与卸载 |
| openSidebar / openDialog / showMessage | 已接通 | 已接主题宿主、单次回调及重入保护；验证动画/焦点/IME |
| FShortcut / getShortcut | 已接通 | 已补启停租约、命令触发和焦点分派；验证模态/多实例 |
| addFonts 字体目录扩展 | 已接通 | 已接双工作台及实例所有权；验证卸载与字体选择 |
| 插件、依赖注入和服务替换 | 部分实现 | 已接解析/写出/计算与功能 Worker 服务栈；补创建前快照、公式批次/条件统计、图表预览/打印、数学导出、形状效果、签名图片与画布水印实际接线，工厂按实例隔离并释放。其余调用覆盖和统一验收待补 |
| Facade、命令、事件和公共模型 | 已接通 | 核对全量签名及新功能覆盖 |
| 默认、插件、实例和运行态配置 | 已接通 | 验证优先级、非法值和内容隔离 |
| 主题、语言、方向和字体定制 | 已接通 | 验证弹层、Canvas 和嵌入宿主 |
| 权限 provider 与平台适配 | 已接通 | 验证配置和插件不能绕过权限 |
| 多文档、多实例和 owner 隔离 | 已接通 | 验证独立编辑、保存和关闭 |

<a id="wasm"></a>

## WASM 全部代码与性能

| 功能 | 状态 | 简短待办 |
| --- | --- | --- |
| 平台绑定、TypedArray 和缓冲租约 | 部分实现 | 已补 WebGPU 帧所有权、暂存视图重建、容量边界及失败恢复；新增 JS/WASM 契约草稿未运行，全入口重入与释放待验收 |
| 自定义分配器和有界复用池 | 已接通 | 验证失败回收及真实内存收益 |
| parser 完整性及 XML 预算 | 部分实现 | 已修 DOCX 包释放后的分节判断借用（E0382），保留提前释放且不克隆包；26 项分节回归及 `pnpm run build:wasm` 通过。XLSX 公式源扫描的 131,074 格解析 DTO 逐字节一致；大文本恢复及冷启动待复测 |
| writer / PDF 受控输入和输出 | 已接通 | XLSX 从借用快照取单元格，透视部件移交所有权。98,312 格样本输出一致，热跑 P50 从 1,135.5 降至 1,070.8 ms，线性内存峰值持平 |
| 分列、去重、范围和透视 Worker | 已接通 | 验证取消、越界和复制计量 |
| 条件格式统计与排序 | 部分实现 | 已接分块打包/权限过滤/Rust 排序与数值摘要及常驻来源表达式 Worker，滚动只传新增表达式，打印按页准备；主线程仍做分类/重复频次，同数据集性能/内存未验收 |
| goalSeek / solver 数值计算 | 部分实现 | 完善数值边界及全部权限组合 |
| Bidi、shaping 和完整分页 Worker | 部分实现 | Docs 同字体有界合批，16 段样本入站复制 16,735,756 降至 1,046,574 字节。完整分页回溯和大文档内存待验收 |
| 图形效果、图表和迷你图计算 | 已接通 | 验证复杂组合和两渲染后端 |
| 四 WASM 匹配产物 | 已接通 | 本地四模块重建通过，随后重建含日历数组和注释标记修复的 writer。Chrome 绑定与 Worker 用例及生产文件套件已验证对应路径，Netlify 构建、完整 Office 样本和内存指标待验收 |
| 复制账本、取消和内存基准 | 待完成 | 同数据集测量 JS/Worker/WASM/GPU |

<a id="validation"></a>

## 统一验收

已有验证按上述报告记录。当前先完成 PDF 清点和实现，类型、单元、Rust/WASM、浏览器和 Office 样本等统一后置，全部冒烟排在专项及回归之后。已有通过项仅覆盖对应版本和场景。

旧版入口记录保留 173 个源码文件和 15 条动态链路的出处。各产品当前入口、Canvas 行为、运行时布局及 Pro 能力依据 Univer 重新核对。 [历史入口记录](../third_party/onlyoffice-ui/entry-inventory.json) [参考边界](PROJECT_CONSTRAINTS.md#reference-sources)

- [ ] 对照 Univer 收口全部入口、已有功能行为、Canvas 内部样式和交互。
- [ ] 单元、契约、类型、前端构建及 Rust/WASM 检查。
- [ ] 浏览器、真实 IME、主题、焦点、权限及多实例。
- [ ] XLSX/DOCX 独立 Office 往返，Office 转 PDF 保真及原生 PDF 在独立阅读器中编辑、保存和重开。
- [ ] 双客户端协作、离线重连、持久服务及同步作业。
- [ ] WebGPU/Canvas2D、大文件、取消、复制和内存基准。在当前 32 GB 机器串行运行重型任务，监测整机可用内存。
- [ ] 全部专项与回归结束后执行队尾冒烟。

实现入口：[公开 API](../packages/office-studio/src/api)、[Sheets](../packages/office-studio/src/features/sheet-workbench)、[Docs](../packages/office-studio/src/features/document)、[Rust 模块](../crates)、[服务](../services/office-server)。约束见 [PROJECT_CONSTRAINTS.md](PROJECT_CONSTRAINTS.md) 与 [渲染计算标准](RENDERING_AND_COMPUTE_STANDARD.md)。
