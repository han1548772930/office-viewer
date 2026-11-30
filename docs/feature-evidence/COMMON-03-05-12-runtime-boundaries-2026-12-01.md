# 统一验证：输入、公开快照和绘图宿主边界

状态：本记录区分已执行的局部回归和仍在收敛的完整工作台场景。65 个功能组仍未完成整体验收。

## 实际修复

- Docs 作者运行中的 CR/LF 原来直接写入公开 `body.dataStream`，被读取器当作段落或分节标记，Quote/Code 内保存重开会报非法分节。现在以 U+2028 表达行内换行；CRLF 用零宽连接字符和一个 U+2028 保持 UTF-16 长度及一个可见换行。运行来源扩展记录作者形式与指纹，读取时恢复；公开消费者编辑文字导致指纹变化时保留新文字。
- Quote/Code 容器自身的段前、段后和分页属性原来未进入 `blockRanges` 来源，只有子段样式能保存。现在以现有段落 DTO 保存容器样式，读取时使用同一默认样式协议恢复。父子样式独立验收。
- 连续节对象场景进一步验证了普通图片、表格、分节及独立分页/分栏的段落几何来源。所有非文本块现在通过同一 typed 段落 DTO 保存；分页/分栏来源按当前流标记核对，在内容控件标记插入后重定位，保留块身份、样式和元数据。普通文本仍以公开 `paragraphStyle` 为当前权威。
- 共享 Ribbon 显式 `common.*` 状态标签直接走共享翻译，避免 Docs 退出全屏仍显示静态进入标签。
- Sheets 取消 IME 后，Ant 控件可能把同一 Vue 批次内的最后候选重新写回 DOM。输入桥在组件更新完成后按会话、宿主和组合状态校正库控件及选择；已换会话、已移除或开始下一次组合的控件不接收旧校正。内部组合状态尚在且键事件没有原生 IME 标记时，Enter 不再让 TextArea 插入额外换行。
- 切片器选区 ID 和绘图引用来自同一父组件渲染。同步观察中间属性会取消刚开始的指针手势；现统一在属性发布后核对，真实首项点击能提交筛选。
- 切片器 Slider 提交后会重建成员窗口及 Ant handle。现按当前手势、选区、版本和宿主恢复重建 handle 的键盘焦点，移到其他输入时取消恢复；时间粒度菜单在 Ant 获取焦点的过渡期间也能用 Escape 关闭。
- 快速样式原来将作者样式名传为 Vue 保留属性 `style`，经组件属性合并后变成空对象。现使用独立 `styleName` 参数，原有作者模型和保存数据无需变更。
- “隐藏无数据项”只改变切片器显示窗口。显式选择按完整源缓存验证，允许选择当前被其他筛选隐藏的有效成员；不存在的源成员仍在内容变更前拒绝。
- 新组合创建后，API 发布选区早于父视图更新，新 group 原来被旧渲染场景判为不存在。选区校验现在读取已提交作者模型，渲染仍使用视图。混合对象、形状或组不能用旧图片/图表单选投影表示时，空投影不再清除共享选区；明确的编辑器清除继续生效。
- 形状格式面板的可选 Boolean `showPlacement` 原来被 Vue 默认转换为 false，导致没有传参的 Sheets 宿主隐藏放置方式。现显式默认 true，并为 30 个现有表单输入建立实例唯一的标签关联。
- `createChartSettingsDraft` 漏掉透视图的两个作者开关，面板重开会恢复 true。草稿现规范化并复制 `controls`，保留两个开关的四种组合。
- 透视图异步提交原来只核对当前工作表，离开并返回后旧请求能重新通过宿主判断。OfficeStudio 现在记录工作台导航代次，透视图工作台请求捕获并核对该代次；工作表、文档、单位或用户切换不会恢复旧请求。

公开正文标记依据固定 Univer v1.6.0 commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546` 的
`packages/core/src/docs/data-model/types.ts:34`，其中 CR 为段落、LF 为分节。
U+2028 的手动换行语义同时见固定源码
`packages/engine-render/src/components/docs/layout/doc-no-wrap-measure.ts:29`。
原生 Office 验证继续使用[本项目读写链和独立 Office](COMMON-09-native-office-roundtrip-2026-12-01.md)。

## 已执行的回归

| 范围 | 实际结果 | 原始报告 |
| --- | --- | --- |
| 现有渲染目录 | 14 文件、101/101，通过；包含真实大纲命令及撤销重做 | `test-results/unified-rendering-family-final.json` |
| 共享文字、草稿、翻译与选区 | 47/47，通过；后续新增容器样式和选区投影另行验证 | `test-results/unified-author-selection-literal-final.json` |
| 原生输入桥、输入轨迹与选区 | 32/32，通过 | `test-results/unified-input-selection-contract-final.json` |
| 父子容器样式、手动换行及文档 API | 30/30，通过 | `test-results/unified-public-container-style-current.json` |
| 非文本块样式及流边界 | 33/33，通过；含完整混合对象样本、三种 break、真实控件标记和非法位置拒绝 | `test-results/unified-public-flow-style-final.json` |
| 透视提交导航、草稿开关及选区 | 83/83，通过 | `test-results/unified-pivot-navigation-controls-selection-final.json` |
| 完整透视图合同家族 | 365/365，通过；包括延迟进入 Facade 的显式导航代次 | `test-results/unified-pivot-chart-navigation-capture-final.json` |
| 切片器缓存与显式源成员选择 | 64/64，通过；覆盖 Pivot 和 Table 来源 | `test-results/unified-slicer-source-members-final.json` |
| Quote/隐式 Code 换行的真实重开 | 定向 2/2，通过；同文件其余 57 项未在该次执行 | `test-results/unified-doc-public-linebreak-browser-targeted.json` |
| 取消 IME 与组合 Enter | 定向 2/2，通过；使用合成组合事件 | `test-results/unified-sheet-ime-fixed-targeted.json` |
| 图片、形状格式、形状调整和水印 | 完整文件分别 7/7、3/3、4/4、9/9，通过 | `test-results/unified-sheet-*-current.json` 对应四文件 |
| 混合绘图与切片器原生控件 | 完整文件分别 14/14、20/20，通过；含快速样式、Slider、导航、主题、撤销重开 | `test-results/unified-drawing-slicer-complete-final.json` 的绘图文件、`test-results/unified-slicer-complete-final.json` |
| 边框和字体工作台 | 完整文件分别 19/19、16/16，通过 | `test-results/unified-border-format-complete-final.json`、`test-results/unified-font-properties-complete-verified.json` |
| 损坏 Office 后恢复 | DOC/DOCX/XLS/XLSX 截断样本 4/4，通过；保留未保存编辑并继续导入正常文件 | `test-results/unified-office-import-recovery-first.log` |
| 类型检查 | 当时库与工作台均通过；后续本记录源码仍需再次检查和构建 | `test-results/unified-types-convergence-current.log` |

报告来自不同定向运行，存在文件和用例重叠，不相加为覆盖率。`bail` 或 `testNamePattern`
诊断报告不替代完整文件验收；Docs/Sheets 其他工作台家族仍在收敛。
输入法证据为合成浏览器事件，真实 Windows IME 尚未验收。

## 原生身份差异及未完成项

真实 DOCX 重新导入后，普通段落会按原生文件和位置建立新身份。页眉 Code 父块的
结构来源可保留作者 ID，内部普通段落不保证保留任意项目 `paragraphId`。
例如测试 `header-field-p` 重开后为 `docx:<filehash>/word/header1.xml/0/row/0/cell/0/0`。
交互测试应从实际 Code 父块重新定位当前段落，并继续核对文字、字段指令、缓存和 UTF-16 边界。
未据此宣称所有原生身份和外部引用矩阵已验收。

最终类型检查、生产构建、四格式完整读写、实际 Word/Excel 另存及生产重开仍应在源码稳定后复核。
原生重开测试已增加源文件和另存文件 SHA-256 校验，防止旧报告被误当成当前下载文件的证据。
完整大文件、WebGPU/Canvas2D 性能和原生输入法矩阵继续保持未验收。
