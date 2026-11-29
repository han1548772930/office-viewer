# SHEET-18：表格转换为普通区域

日期：2026-11-29。固定参考 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**未验收**。续接[固定配置及删除](SHEET-18-table-config-settings-2026-11-29.md)、[自定义主题](SHEET-18-custom-table-themes-2026-11-29.md)和主线[共享公式/资源准备](SHEET-18-29-convert-shared-preparation-2026-11-29.md)。本批不表示完整SHEET-18或全部Pro工作台完成。

## 来源、入口与行为合同

先查固定版 [table commands][commands]、[Worksheet Facade][facade]、[主题面板][theme-panel]、[设置弹窗][settings]和[菜单schema][menu]；命令/Facade/menu内没有convert-to-range入口，`toRange`命中属于普通单元格移动等API。已有 `sheet.command.delete-table` 保留cells、移除表格样式/筛选并将表格引用变为#REF，不能将其改名作为转换。固定五项操作和菜单顺序继续保留。

独立扩展依据 Microsoft [Convert an Excel table to a range of data](https://support.microsoft.com/en-us/excel/convert-an-excel-table-to-a-range-of-data)：表格设计Tools或表格右键菜单有Convert to Range；转换后保留格式、移除筛选箭头，结构化引用转普通单元格引用。[ListObject.Unlist](https://learn.microsoft.com/en-us/office/vba/api/excel.listobject.unlist)进一步明确数据、格式、公式及Total row保留，AutoFilter移除。[结构化引用说明](https://support.microsoft.com/en-us/excel/using-structured-references-with-excel-tables)说明转换为绝对A1。本地不依赖商业SDK、Exchange或私有转换协议。

本批分类计数：固定常驻Ribbon、扩展Ribbon、溢出、Canvas菜单根新增均为0；在已有“表格·排序与筛选”上下文内，固定五项actions后单列1个Office扩展“转换为普通区域”。其确认弹窗含确认1、取消1；运行时取消同一按钮改为“取消转换”，不是另一个根入口。命令为 `sheet.command.convert-table-to-range`，仅有真实table及编辑权限时可启动；运行中防止重复提交，组合输入期间禁用启动/确认，取消和外部宿主变化释放任务。尚未将Office扩展额外加入Ribbon或Canvas右键，不冒称固定版存在这些入口。

## 模型、计算边界与可见格式

[转换模型](../../packages/office-studio/src/features/sheet-tables/sheet-table-convert.ts)把当前表矩形的有效样式固化为独立普通单元格的完整authoredStyle，包括没有原cell的稀疏空白格；新空白value为null，保留空格语义。按原表物理行计算标题、条纹和最后一行，避免使用普通range theme按可见行切换条纹/末可见行的不同算法。默认/行/列/普通范围主题、表格主题、cell.themeStyle和直接格式共用现有resolveSheetCellStyle；完整显式边框/metadata空对象覆盖下层继承，转换后不会重新漏出原本未显示的边线。条件格式作为既有动态规则保留，不把其一次计算结果固化为普通填充。

已有cell值、富文本、超链接、图片、sparkline、display、native formula及其它metadata保留。原单元格的authoredStyleReference、themeStyle、clearedStyleProperties以及styles/行列来源也保留，完整authored patch在它们之上冻结建模外观；不因转换删除尚未映射的独立cell来源/扩展。目标表格定义、表格筛选/自动扩展/计算列标记和真实绑定切片器由共享资源函数移除，普通worksheet筛选、独立chart/pivot静态几何和其它表格继续按原模型处理。

所有table.nativeStyleSource（包括外部手工同时提供definition的情况）及未知named样式原子拒绝；定义中明确的未投影原生XML、pattern/gradient等也拒绝。当前仅由项目作者定义/已解析目录确认的样式进入固化，不把当前Canvas缓存当作完整native tableStyle投影证明。错误保留原表及所有原来源；完整native投影/来源优先合同仍在完整目标内，不是永久删除该能力。

任务有requestId、documentId、baseRevision、kind、范围规模和进度。AbortSignal、progress及本地owner放WeakMap私有上下文，不写入命令DTO、observer快照、内容历史或Office文件。初始内存准入默认256MiB，估算包括全矩形cell/history、整书序列化/候选副本和按实际cell序列化长度增长的保守估计；超预算、取消和超时分别使用稳定错误code，失败不返回部分文档。此估算不是实测heap峰值。

当前样式固化在TypeScript主线程分块，每256格或约8ms宏任务让出，并在每次让出前后检查owner/参数/用户/版本/历史/选区与取消。共享引用改写、完整样式刷新和最终权限/DV检查目前仍为同步；其开始前、最终commit前各让一个真实timer宏任务，保证排队取消/编辑可以在发布前生效，单纯Promise微任务不充当取消证明。

本批没有新增Worker/Rust计算任务，跨Worker/WASM传输为0，不宣称零拷贝或性能优化。样式准备显式产生一份整书JSON快照及解析候选，随后共享helper还会复制独立候选，commit/history/view还有既有复制；序列化、source clone和全矩形cell所占实际内存/耗时尚未测量。大表最终仍须按统一标准迁移/比较Worker/Rust/WASM路径、记录真实复制量并做端到端基准，不能以本批宏任务分块替代重计算标准。

## 命令、历史与UI

[异步注册](../../packages/office-studio/src/api/sheet-table-convert-commands.ts)明确标记asynchronous，executeCommandSync在运行前拒绝，Facade/UI使用executeCommand等待。单次事务顺序是：冻结目标/原始DTO/私有任务及选区→独立样式稿→共享引用与关联资源准备→最终变值DV及完整资源/单元格权限→重查owner→一次commit。原参数、model identity、revision、history generation、当前用户、host和选区在每个让出及最终提交前复核；BeforeCommand同时冻结WeakMap任务identity，hook不能重绑取消/进度上下文绕过检查。

共享helper在删除表前将cell、CF/DV、定义名称、sparkline、其它表计算/汇总公式中的真实结构化/bare表引用转为带引号sheet名的绝对A1；[@]规则模板使用动态INDEX/ROW保留调用行，literal/external/name遮蔽保留，array/import有效来源同步。具体合同与8条共享草稿见[主线专项](SHEET-18-29-convert-shared-preparation-2026-11-29.md)。当前非连续联合selectors/列、含隐式引用的defined name及跨表边界implicit CF/DV仍明确拒绝且保原；不冒称已经完整支持这些公式语义。

[Facade](../../packages/office-studio/src/api/facade.ts)提供Worksheet.convertTableToRange及FSheetTable.convertToRange，使用同一命令和临时取消/进度配置；不是调用delete-table后补回格式。undo/redo一次还原整个表/格式/公式/绑定资源，内部save/reopen保存普通单元格模型。提交后事件报告受影响sheet/range，不谎报物理行列移动；observer修改选区后不恢复旧选区。

[Ant转换确认](../../packages/office-studio/src/components/spreadsheet/SheetTableConvertFields.vue)由[数据面板](../../packages/office-studio/src/components/spreadsheet/SheetDataPanel.vue)单独装配，保持目标table消失后的组件实例直到异步完成，以便关闭原面板；固定五项配置组件不承担异步转换状态。Modal/Form/Button/Progress/Alert全部为antdv-next，间距用主题token，沿全局ConfigProvider；没有新的原生可替换控件。取消关闭Modal并abort，进度/错误仍绑定捕获的host；关闭/卸载/用户或内容变化不发布旧任务。成功后仅在最终selection仍对应原选择归一结果时发布removed结构事件，否则只关闭原面板，保留observer新选区。Modal沿库默认focusTriggerAfterClose恢复触发器，真实焦点/IME/主题尚待浏览器验证。

## 草稿、静态与剩余

[20条契约草稿](../../packages/office-studio/tests/sheet-table-convert.contract.test.mjs)覆盖独立DTO/私有任务、完整物理样式/稀疏null、标题/条纹变体、默认及named/reference源不丢、A1与array/计算标记、动态CF/DV、native/未知样式保原、内存/取消/超时、宏任务与任务identity、Facade一次undo/save/reopen、同步提前拒绝、observer无信号泄漏、其它sheet权限、准备中改版/取消、私有上下文替换、BeforeCommand篡改和重绑、queued取消在最终发布前运行、联合引用原子失败和observer选区保留。

[浏览器草稿](../../tests/browser/sheet-data-toolbar.spec.ts)新增3条：取消无改动及真实转换/筛选箭头移除/一次undo、未投影native样式错误保原、受保护公式依赖原子拒绝。没有执行浏览器或Office应用。

本批静态：7段脚本、2份Vue模板、271处相对引用，语法/引用错误0、行尾空白0；20契约和3条浏览器声明计数；node --check及相关diff空白检查通过。未执行测试、类型检查、前端构建、Rust/WASM、dev、浏览器、Office或性能基准，全部功能保持未验收。

仍需完整Office样本往返与普通单元格/旧原生table part删除核验、全部native格式投影、联合/跨上下文引用适配、协作历史权限、真实取消与IME/焦点、Worker/Rust大表路径及实际峰值内存。SHEET-18其余设计入口与完整Pro范围继续，不以本批或预算错误缩减最终目标。

[commands]: https://github.com/dream-num/univer/tree/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/commands
[facade]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table/src/facade/f-worksheet.ts
[theme-panel]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/SheetTableThemePanel.tsx
[settings]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/views/components/SheetTableSettingsDialog.tsx
[menu]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-table-ui/src/menu/schema.ts
