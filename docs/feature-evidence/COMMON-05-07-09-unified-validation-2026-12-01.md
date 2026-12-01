# 共享快照、协作与统一验证

本记录续接 2026-11-30 实现批次和原线程 `01a22c44-bc7d-7533-93d1-1b002101ca6f`。
2026-12-01 已进入统一验证；下列结果只证明列出的合同，不提升全部 65 组的验收状态。

## 实现与来源

固定 Univer 提交为 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。
命令取消以 `E:/rust_test/univer/packages/core/src/services/command/command.service.ts`、
`packages/core/src/facade/f-univer.ts` 及其 `__tests__/f-univer.spec.ts` 为依据：取消返回
`false`，不提交内容或发布成功事件。Docs 输入结果在 `CommandExecuted` 观察者运行后
再次核对模型、版本、输入代数、用户和当前文档，避免返回过时的公式操作句柄。

`FWorkbook.dispose()` 按固定 `packages/sheets/src/facade/f-workbook.ts` 释放 Facade，
文档卸载仍由 `disposeUnit` 负责。Sheets 图表 `getChart` 按固定 Pro
`sheets-chart/lib/types/facade/f-worksheet.d.ts` 返回当前工作表内的图表。

嵌入作者增加带固定 revision 的独立快照。相关模块为
`domain/office-embedded-snapshot.ts`、`features/collaboration/office-embedded-snapshot.ts`、
`office-io-common/src/office_embed.rs`、`office-writer/src/embedded_office_package.rs` 和
`office-writer/src/xlsx_embeds.rs`。源访问权限与父文档已持有快照的查看/复制权限分开，
离线打开已存副本无需连接协作源；子工作台保持只读。
DOCX 原生包通过真实 OPC 包关系保存 XLSX/DOCX 子文件，XLSX 通过独立原生注册表关联
工作表或绘图作者。内部重复嵌入按现有 `nestedEmbed=false` 合同拒绝。
原生包关系依据 [Microsoft OI29500 嵌入对象说明](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/32be961f-d71a-4812-913f-b675c79aa88a)。
Office 桌面中的 OLE 激活与全部外部编辑器互操作仍未验收。

服务端 Docs 选区现在以稳定表格/行/单元格/段落身份定位，覆盖多栏、引用、代码、callout、
合并续段和存储的 story/note。并发移动通过作者身份重定位；同容器重排依据源 successor
反演，再按事务身份顺序重放，保留作者文本和样式。Rust 与 TypeScript 使用同一语义。
SQLite 使用经边界检查的有符号整数读取，避免平台相关的无符号读取缺失。

## 文件读取异常与修复

XLSX 的真实解析结果已正确进入 Pinia，但视图适配器对 Vue reactive metadata 执行
`structuredClone`，抛出 `DataCloneError` 并保留旧空白表视图。领域 JSON 复制改用
`cloneModel`，增加 reactive 导入和反向编辑回归。

DOCX 修复两处读取对象时循环变量遮蔽源变量引起的暂时性死区。
生产包的 MathJax 字体注册模块加入 `sideEffects`，避免被 tree shaking 删除导致整个
工作台启动失败。Rust 补齐本项目扩展 namespace 和可选 customXml 关系的读取处理。

图表命令参数和异步候选原来使用 JSON 复制，丢失显式 `undefined` 重置字段；两层边界
均改用保留这些字段的选项复制。无公式且前一版本也无公式的工作簿候选不再启动公式
Worker；已移除公式的溢出清理仍进入原计算链。日期和数值源的 `RangeError` 保留输入
诊断，实际缓冲区分配失败继续按 WASM 内存错误处理。

serde-wasm-bindgen 0.6.5 的 struct 快径只读取声明字段，不能单靠 `deny_unknown_fields`
拒绝额外参数。WASM 平台增加递归的 Serde 适配层，枚举实际 map 字段；不经 JSON 字符串
或复制大计算缓冲区。浏览器测试覆盖未知字段、TypedArray 子视图、转移/释放、内存增长、
Worker 异步让出、IME、焦点和 Canvas 宿主。

## 已执行结果

| 范围 | 实际结果 | 证据 |
| --- | --- | --- |
| 生产文件读写 | 最新生产包 8/8 通过，DOC/DOCX/XLS/XLSX 导入、Canvas 编辑、实际下载、重新打开；包含真实 Worker 初始化 | `test-results/unified-office-production-latest.log`；`tests/browser/production-office-io.spec.ts` |
| 旧版二进制样本 | Apache POI 固定 `REL_5_2_0` 的真实 OLE DOC/XLS，通过同一可见文件选择入口 | [样本来源与 SHA-256](../../tests/fixtures/legacy/README.md) |
| 正式前端构建 | 库声明生成、库 Vite 和工作台 Vite 均通过；后续本轮修复仍待最终重建 | `test-results/unified-build-production-complete.log` |
| Rust 协作服务 | 30/30 通过 | `test-results/unified-rust-server-reorder.log` |
| TypeScript 协作结构变换 | 9/9 通过，包含 3 作者全部重排组合及重复跨容器移动与文字编辑 | `test-results/unified-sync-reorder-replay.log` |
| Rust 计算内核 | 98/98 通过 | `test-results/unified-rust-compute-final.log` |
| WASM 平台浏览器/Worker | 16/16 通过，含递归未知字段、调度端口释放和计时器回退 | `test-results/unified-wasm-bindings-scheduler.log` |
| WASM 计算浏览器/Worker | 24/24 通过，含严格控制 DTO 与缓冲区生命周期 | `test-results/unified-wasm-compute-browser-strict.log` |
| 图表基础 | 98/98 通过 | `test-results/unified-chart-foundations-fixed.log` |
| 图表输入错误与重置链 | 14/14 通过 | `test-results/unified-chart-error-reset.json` |
| Docs 空操作 | 空输入、无几何变化、表导航 3 项通过，内容和历史不变 | `test-results/unified-document-noop-fixed.log` |
| Docs 观察者重入 | 公式插入后的观察者移位不返回过时句柄 | `test-results/unified-document-observer.json` |
| 小规模计算基准冒烟 | 128/512 行同数据 JS 与 Worker/WASM 结果一致 | `test-results/unified-compute-benchmark.log` |
| 最新生产 Office 文件 | 最终 parser/writer 重建后 8/8 再次通过 | `test-results/unified-office-browser-final.log` |
| 真实双浏览器协作 | 1/1 通过：离线、插行重定位、权限变化、服务重启及队列恢复 | `test-results/unified-collaboration-browser-retry.log` |
| 共享文件操作 / 输出协议 | 同步草稿已迁移到真实异步准备边界，相关定向用例通过 | `test-results/unified-shared-io-current.json`；其中剩余图表样式用例在后续定向已通过 |
| 完整工作台 | 完整稳定环境复跑 30/30 通过 | `test-results/unified-workbench-complete-verified.log` |
| 中等规模计算基准 | 4,096 / 16,384 / 65,536 行，54 个对照样本结果一致 | [调度、原始数据与限制](COMMON-11-wasm-performance.md#common-11-scheduler-benchmark-2026-12-01) |

共享命令观察者的数据复制现保留显式 `undefined`、Date 和独立二进制视图，时间线设置
恢复默认不再丢失清除参数。数字格式和默认样式变更进入同一公式调度，手动模式保留
手动语义。历史仅在事务显式改变活动工作表时恢复该表；普通内容撤销仍保留后续导航。

功能搜索使用 Form 标签关系标注文库 Select 输入，并通过 Modal 的真实 afterOpenChange
属性恢复焦点。文件级重命名使用 antdv-next Alert 和输入错误关联。对 Vue 源目录的静态
扫描未发现原生 button/input/textarea/select/option 标签；完整主题、输入法与控件浏览器
覆盖仍以实际通过场景为限。Ribbon 新入口补齐中英文标签与已有多语言功能标签的别名；
新增面板的其他语言标签现已补齐，完整翻译和中文编码检查 7/7 通过（`unified-i18n-encoding-final.json`）。中文已核对；新增其他语言以机器翻译补齐，语言人工复核仍未验收。相同技术词的例外只登记其实际同形词，不豁免缺失翻译。

## 本轮共享输入与控件修复

文档控制 DTO 的维度用于接收端复制计量校验，避免读取已转交 Worker 的 detached 输入视图。
`documentBidi` / `documentShaping` 的合法结果和伪造复制计数均有真实 transfer 回归。
输入命令结束后才发布完整会话；页眉字段命令走一次性 advance ticket，事件监听器重新导航后不返回旧成功选区。
这组 47 项合同全部通过，见 `test-results/unified-document-transfer-final.json`。

`useWorkspaceController` 按文档 ID 和内容历史 owner 复用 FDocument，防止普通输入被误认作工作台替换。
字体控件改为分别观察值、禁用状态和入口 ID，Ribbon 项重建不再清除草稿。
字体浏览器回归连续 3/3 通过；新加同值配置重建的真实输入回归。

Ant Menu 1.8 的实现未向内部列表转发任意 ARIA 属性及原生 keydown。
Ribbon 与数字格式菜单利用公开 MenuRef.list 设置菜单名称及方向，并由 DOM 宿主接收 Escape；菜单渲染和导航继续由 antdv-next 管理。
选择数字格式后仅在原焦点被销毁且没有新焦点时返回触发器；已关闭的子菜单不吞掉父更多面板的 Escape。
颜色弹层约束库容器宽度，在溢出区域使用可水平移位的居中 placement，200px 窄视口也能访问首列预设。

共享 Ribbon 浏览器套件 **37/37 通过**，证据 `test-results/unified-ribbon-complete-verified.json`。
覆盖 classic/grid、LTR/RTL、明暗主题、键盘焦点、溢出命令参数、字体输入、颜色面板、数字格式、功能搜索和快捷键面板。
几何测试等待真实弹层动画结束，使用当前 Ant MenuItem 与 Tooltip 语义。

图表悬停改为保留 ECharts 父组并更新子图形，清除已移除的子图形 ID，避免出现 `Changing parent is not supported`。
弦图 6 项与箱线图 4 项真实 Canvas 场景已定向通过；其余完整图表组件测试仍在分批回归，不提升为全部通过。

本轮进一步修复的共享边界：

- 文档 Facade 提供响应式 `isDisposed`，挂载中的 Docs 观察者在文档关闭与同 ID 重开间隙停止读取缺失 revision；同步观察者和输入发布合同 4/4 通过（`unified-lifecycle-number-final.json` 另含数值输入 1 项）。Docs 的真实内容控件保存/重开场景见 Docs 专项证据。
- 图表数值输入改用十进制字符串和 InputNumber string-mode，保留整个有限数值域，避免 `Number.MIN_VALUE` 触发组件 `toFixed(324)` 崩溃。图表 Select 使用 FormItem htmlFor 和实例唯一 ID，标签关联实际输入。
- Treemap 清除自身 clamp 钩子时改为删除覆盖属性，保留 ZRender 继承的 beforeUpdate。层级图提示及日期轴 8/8 真实 Canvas 回归通过（`unified-chart-hierarchy-date-fixed.json`）；日期轴几何按 ECharts Float32 存储误差验证。
- 图表三个浮动 Form 补齐 model，真实提交能够进入命令/历史。视图身份监听不再深度观察整个 Studio，避免普通编辑关闭工具栏；“更多设置”等待本次选择的数据帧就绪，并在宿主失效时取消。网格线/刻度的命中进一步检查真实路径，避免 rectHover 的大包围盒遮挡绘图区。浏览器完整交互仍在复验。
- 公开混合绘图排列命令补传 typed selection；公开绘图批次从 children/drawings 推导事件 unitId；形状跨运行换行不再生成附加的未格式化空运行，并保留旧 line 颜色的迁移语义。绘图及文档生命周期 48/48 通过（`unified-drawing-shared-final.json`）；绘图/图表模型 40/40（`unified-chart-drawing-contracts-latest.json`）和原生交互适配 39/39（`unified-chart-native-adapters-final.json`）分别通过，计数存在重叠，不累计为覆盖率。
- 表格排序的参数签名只包含数据 DTO，signal/assertCurrent/onProgress 分别验证原句柄身份；完成事件只发布可复制 DTO。对应排序真实 Worker 和工具栏回归由 Sheets 专项继续记录。

最新工作台与库的类型检查均通过（`unified-types-latest-fixed.log`）。图表 Drawer 的 12 项真实路由测试已完整通过（`unified-chart-navigation-render-final.json` 的对应文件）；其他文件中的失败仍按最新定向报告继续复验。
图表浏览器现按每个文件最新完整结果汇总为 22 文件、125/125（`test-results/chart-validation-index.json`），覆盖菜单、标题/绘图区/元素编辑、图例、共享及原生图型。旧夹具的重挂载工作表 ID 已固定，相关标题测试 6/6 通过。原生 focus=ancestor 验证祖先不进入 blur，未将祖先本身必须具有 emphasis 状态误当作 ECharts 的公开行为。

图案热力图批量向量路径、桑基图组生命周期、普通点击无变化历史、透视折叠状态删除及源维度绑定迁移的实现、分批回归与基准见[图表运行时验证](COMMON-07-chart-runtime-validation-2026-12-01.md)。最新公式与源结构合同 58/58 通过，真实 Worker/WASM 参与公式结果计算；公共 API 的取消断言遵循返回 false 的实际契约。

Docs 最新证据见 [Docs 统一验证](DOC-unified-validation-2026-12-01.md)；Sheets 专项见 [公式与输入统一验证](SHEET-02-04-08-09-10-25-unified-validation-2026-12-01.md)。

本轮已增加[实际 Excel / Word 独立打开、另存与重开](COMMON-09-native-office-roundtrip-2026-12-01.md)：四份 DOC/DOCX/XLS/XLSX 样本的生产浏览器读写 8/8、原生 Office 核对另存 4/4、回到生产工作台读取 4/4。修复单轴冻结窗格、重复筛选范围和 Excel 零内部图表尺寸导致的真实拒开。Writer 全库 329/329、Parser 512/512、公共 IO 195/195；新增 WASM 已重建，具体产物和样本证据见该记录。

顶层单元合同当前按每文件最新完整报告汇总为 542 文件、8452 通过、失败/跳过均 0（`test-results/latest-unit-file-audit.json`）。这来自多次定向运行，并非一次全仓最终运行，也不包括仍在收敛的浏览器家族。共享 Ribbon 在颜色改动后再复核 37/37（`unified-ribbon-current-color-final.json`）；工作台和库本次类型检查/构建通过（`unified-types-native-latest.log`、`unified-build-native-latest.log`），后续 Docs/Pivot UI 改动仍需最后重建。

首次全量单元合同为 544 文件、8437 声明：6421 通过、1623 失败、391 跳过，
另有初始化错误。此运行发生在多项共享修复之前，不能作为当前全部功能结论。
后续按失败家族定向回归，保留原始日志，不将通过总数与覆盖率等同。

Rust parser、Writer、全量单元合同、组件/完整浏览器场景、Office 外部互操作、
完整 UI 迁移检查和真实大样本渲染/计算基准仍按各模块清单继续验收。
生产文件测试使用当时已构建的 WASM；新增 Rust 修复须在最终统一重建后再复核生产链。
