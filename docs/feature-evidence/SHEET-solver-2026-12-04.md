# ONLYOFFICE 规划求解：生产接入与差异

2026-12-04，状态：**已实现未验收，仍有下述行为差项**。只做源码、语法、相对引用、SFC 解析及 diff 检查；没有运行测试、类型检查、构建、Cargo、浏览器、Office 往返或性能基准。新 WASM 尚未生成，旧模块缺少 `create_linear_program` 时明确拒绝加载。

## 固定来源及入口清点

- `web-apps` @ `f79972a400c3a696490094961772d1f86fac1b82`：`apps/spreadsheeteditor/main/app/controller/DataTab.js:502–573`，`view/SolverDlg.js`、`ConstraintDialog.js`、`SolverMethodDialog.js`、`SolverResultsDlg.js`；`view/DataTab.js` 和 `template/Toolbar.template` 的数据标签。
- `onlyoffice-web-comp` @ `99dbe255893b82fba46b82b337c571eb7d41f668`：`public/packages/onlyoffice/9.4.0-develop/sdkjs/cell/sdk-all.js:8249–8298`，9.4.0 build129。`e.YUj/g7j` 读写隐藏局部 `solver_*` 名称；`u.$e/Mmd/sDk/tDk/ld` 建立及迭代线性模型；`w.hRj/huk/Grk` 校验、限额及目标值约束；`UUa` 限制 200 个变量。
- x2t 固定提交 `17bd0351dd86be42e98382086938e18969a4e7ab` 保持现有格式参考，本批没有引入 x2t 求解运行时。

数据标签常驻根入口 1 个，位于单变量求解旁、分组入口前，SDK `btnSolver` 使用大按钮布局与 editCell/lostConnect/coAuth 锁；没有新增上下文或插件根入口。本地 `sheet.operation.open-solver` 位于数据分组 order=6、grid row=1/column=4，classic 使用相同序列；普通工作表、单格可读选区、结束编辑才能打开，执行时再次检查所有目标及变量权限。

| 分类 | 上游本专题入口 | 本地生产对应 |
| --- | --- | --- |
| 参数主窗口 | 目标引用、max/min/value 三选一及目标值、变量引用、约束列表、非负、方法；约束添加/修改/删除、选项、重置、求解/关闭 | Ant Form、Select、Input/Number、Checkbox；约束按行直接编辑，添加/删除；目标/变量/约束 Canvas 选取 |
| 数值选项 | 精度、自动缩放、时间和迭代四项；整数选项源码中注释 | 四项真实参与计算；本地默认 1000 次/120 秒，允许限额处继续或停止 |
| 约束窗口 | 左引用、≤/=/≥、右引用或数值、添加下一条 | 范围展开并按行主序一一配对，常数广播；最多 10000 个展开约束 |
| 结果/限额 | 保留/恢复、返回参数；四类限额继续/停止 | 可行向量显式接受；恢复原值保留参数、返回参数继续编辑；关闭保存参数、放弃参数不改模型；线性求解的时间/迭代限额继续/停止，暂停及取消 |
| 上游未执行项 | 导入 GRG/Evolutionary 后禁用 Solve；integer/bin/diff 标记不支持 | 保留原名称并展示导入诊断，不宣称已实现这些算法或整数约束 |

上述是入口分类，不是完成度计数。固定上游只允许 Simplex LP 执行，不能把方法下拉的导入项当成真实算法；原 Univer/Pro 范围保持，不以此缩减其他功能。

## 生产链路

1. [Ant 窗口](../../packages/office-studio/src/components/spreadsheet/SheetSolverDialog.vue)和[宿主](../../packages/office-studio/src/components/spreadsheet/use-sheet-solver.ts)负责参数、范围选择、进度/暂停/限额/接受与 owner 生命周期；ConfigProvider/token 沿用工作台，不创建静态 Modal 或第二套历史。
2. [命令](../../packages/office-studio/src/api/sheet-solver-commands.ts)注册 `sheet.command.solve`、`sheet.command.set-solver-settings` 和 `sheet.command.reset-solver-settings`；`FRange.solve/getSolverSettings/setSolverSettings/resetSolverSettings` 与 Ribbon 共用服务。校验普通 DTO、访问器、版本、用户、历史、权限、参数签名和自定义函数 generation，接受前后重验。候选写入全部变量、强制完整重算（含手动模式）、验证数据规则及原约束后，一次提交历史与 SheetValueChanged；参数单独保存/重置只产生参数历史，不修改单元格。
3. [表单/模型](../../packages/office-studio/src/features/sheet-workbench/sheet-solver-form.ts)、[试值服务](../../packages/office-studio/src/features/sheet-workbench/sheet-solver-service.ts)解析跨表及多个区域，校验合并首格、spill、数值/空白变量与公式目标。试算只修改独占工作簿副本；自定义 LAMBDA 每次调用收到该轮向量，并以新 host 读取候选。
4. [Worker](../../packages/office-studio/src/compute/solver.worker.ts)复用现有公式 session/numeric/regex/custom continuations；零点求值后通过[结构证明](#solver-affinity-2026-12-04)才建立系数矩阵，各变量 1/2 点及两组混合点仍作数值一致性检查，释放每轮缓存。最终候选再次运行实际公式，按原始精度检查每个约束与非负条件；不一致不提交。
5. [Rust 内核](../../crates/office-compute/src/linear_program.rs)建立两阶段 simplex tableau，支持非负/自由变量、最大/最小/指定目标，Bland 枢轴规则、负 RHS 初始可行性、冗余等式及有限数检查。每步限制标量更新量；部分枢轴期间借用独占缓存的上一个完整可行向量与目标，不暴露半成品或克隆整个 tableau。状态区分 optimal/infeasible/unbounded/numericLimit。
6. [WASM owner](../../crates/office-compute/src/linear_program_wasm.rs)使用协议 2 的 `solver` 域、类型化控制 DTO 和统一 TypedArray 受控输入。矩阵在复制前检查尺寸及累计预算，保留 tableau，结果复制失败可重试；取消/失败 finally free，不转移 linear memory。
7. [原生名称持久化](../../packages/office-studio/src/features/sheet-workbench/sheet-solver-persistence.ts)使用唯一局部 `solver_opt/adj/typ/val/neg/eng/num/pre/scl/tim/itr/lhsN/rhsN/relN`，保留未知扩展和无关名称。接现有公开 metadata、公式引用变换、XLSX definedNames writer/parser；不另存一份会失效的 `officeSolver` 配置。超过现有 8192 名称预算明确拒绝提交。

## 适配、许可证和剩余项

本批依据实际源码行为独立实现，没有复制 embedded SDK、UI 资产或引入 SDK/C++/Emscripten 运行时。web-apps 文件标明 AGPL-3.0-only 与附加条款，SDK 保持其原许可证；源码对照/许可记录沿用[参考文档](../ONLYOFFICE_REFERENCE_AND_PERFORMANCE.md)。本地新增依赖为既有 Rust std/serde/office-wasm-bridge 及 Vue/antdv-next，无第三方求解器依赖或锁文件变化。

上游暂写作者工作表再恢复，本地独立试算，接受后一次提交。上游 simplex 枢轴和本地两阶段/Bland 算法不同，不保证相同迭代数；本地自由变量拆分、自动行/目标缩放及有限值检查明确执行。公式仍只有现有权威引擎。系数矩阵进 WASM 实际一次复制；可行向量出 WASM 实际一次独立复制；Worker 快照传输、少量控制向量、DTO 转换及内部派生 tableau 分开计量，没有全链路零拷贝或性能结论。

仍待完成或验收：

- 有限采样不能证明任意公式全域仿射；后续已增加保守结构证明，支持范围及剩余差项见[补充](#solver-affinity-2026-12-04)。特殊分段/高阶公式、极端条件数、循环/易变/自定义函数、全部 Office 样本仍需实现或验证，有限证明规则不等于完整公式支持。
- 上游空限额可达 2147483647，本地时间/迭代受任务预算约束，导入时分别限制至86400/1000000。UI 整体 deadline 为24小时，单轮时间/迭代限额可以继续；API deadline 可配置。任意耗时的单次公式求值仍受现有 evaluator 分段/取消边界约束。
- 关闭参数、恢复原值但保存参数、返回参数及部分枢轴停止已接；未获得可行基时没有可接受向量。返回参数后历史/owner 切换、弹窗关闭的输入法和插件重入还需运行验收。
- 工作簿原生名称复用既有引用变换；复杂跨表、多区域重排、Excel/ONLYOFFICE 打开后的求解配置与最终数字仍待真实互操作验收。
- 所有 UI 焦点、IME、主题、插件重入、多实例、协作 ACL、图表/透视依赖和大数据性能保持未验收；全部 WASM 审阅目标仍未完成。

## 未运行草稿与静态记录

- [Rust](../../crates/office-compute/src/linear_program_tests.rs)：6 个声明，步长一致性、自由负变量、不可行/无界、等式冗余/缩放、预算和部分枢轴保留完整基。
- [浏览器绑定](../../crates/office-compute/src/linear_program_wasm_tests.rs)：3 个声明，复制计量、owner 释放、memory.grow 后独立结果及控制域/实际长度/三边界预算；后续补内存别名/共享输入拒绝及输出预算失败后重试。
- [Worker 契约](../../packages/office-studio/tests/solver-compute.contract.test.js)：6 个声明，真实公式系数、独立快照/传输、非线性、非法值/停止、旧控制句柄隔离；后续补分段反例和严格精度；固定 basis fixture 仅验证编排，不替代 Rust 求解。
- [真实 Worker/WASM 集成](../../packages/office-studio/tests/sheet-solver.integration.test.js)：9 个声明，Facade/手动重算/一次历史/公开重开、取消、状态、指定目标/自由负变量、继续限额、stale 接受、权限、范围与访问器、原生名称及参数独立保存/恢复/重置。
- [窗口草稿](../../tests/browser/sheet-data-toolbar.spec.ts)：新增 1 个真实 Ant 变量选区、约束、接受前后作者状态、undo/redo。
- [XLSX 草稿](../../tests/browser/production-office-io.spec.ts)：新增 1 个生产 writer/parser 名称/公式/约束原生往返。

最终静态记录：从 `3ab0de1` 起累计增量含未跟踪文件，180 个 TS/JS 文件、2661 个相对引用零失败；11 个 Vue SFC 及脚本仅解析、625 个相对引用零失败；16 份 Markdown 的 1586 个本地路径/锚点零失败。四个 Rust 文件经 rustfmt 仅语法，diff 和新增文件尾空白检查通过。SFC 静态引用识别包含 Vite `?raw` 后缀；首轮检查器误将该后缀当作文件名，修正解析后通过，未改动已有合法引用。这些不是类型或运行验收，草稿全部未执行。

共享控制小修：`OfficeComputeClient` 的单变量求解活动任务也记录 stop 终态，旧接口收到 stop 后不再接受 resume；与新 Solver 控制使用相同终态语义。没有执行运行验证。

<a id="solver-affinity-2026-12-04"></a>

## 2026-12-04 公式结构证明、原始精度与WASM输出预算（未验收）

继续定点核对同一固定 Cell SDK `w.hRj/UUa`（8289–8295行）的依赖/目标校验及 `linearityConditionsNotSatisfied`、`errorValInObjectiveOrConstraintCell` 结果分类。本地已确认差异：有限轴向/混合试点与最终候选一致，仍不足以证明全域线性。例如 `IF(A1>100,100000,3*A1+2*B1+7)` 能通过既有所有小数值试点。此前还把用户给出的0或小于1e-9约束精度提升到1e-9，可能接受不满足作者精度的候选。

[结构分析](../../packages/office-studio/src/features/sheet-workbench/sheet-solver-affinity.ts)复用 `parseFormula`、`bindFormulaReferences` 与既有定义名称/结构表绑定，不计算公式数值或另建公式引擎。追踪跨表单元格、局部/全局名称、结构区域和LET词法依赖；对加减、常数乘除、SUM、AVERAGE、仅一组可变因子的SUMPRODUCT及条件不依赖变量且分支数值类型固定的IF建立保守证明。常数系数可包含支持的非线性函数，值仍由权威求值器计算。整列按稀疏单元格遍历，未物化的空白可变格仍参与依赖。读取前检查权限，循环、未解析名称、潜在新spill、现有spill子格与导入日历转换不被默认为常数；按预算限制深度/工作量，每128项协作让出，继承暂停/停止/限额。

证明失败返回新增公开 `SolverStatus.linearityUnproven`，Worker guards和Ant文案同步；没有可行向量，不创建Rust tableau、不提交作者修改。该状态表示当前无法证明，不把所有拒绝公式断言为数学上的非线性。已有 `nonlinear` 继续表示实际数值一致性失败。动态引用、LAMBDA/自定义函数、易变公式、更完整函数语义及代数抵消仍是待补能力，不能将有限规则表当作完整验收。

[Worker](../../packages/office-studio/src/compute/solver.worker.ts)与[提交命令](../../packages/office-studio/src/api/sheet-solver-commands.ts)按原始 `precision` 验证约束、指定目标与非负性，0要求实际残差为0。系数/目标重算比较的数值容差单独保留，不能放宽作者约束。无法达到精度时返回numericLimit或取消提交，不假报可接受最优解。

[solverMemory](../../packages/office-studio/src/compute/solver-protocol.ts)计入结构分析预算，并显式保留Rust内核8MiB工作余量。WASM `copy_solution`复制前再次校验输出预算；失败不消耗完整基，可重试。新增绑定草稿覆盖linear-memory别名、SharedArrayBuffer拒绝、预算失败后grow/retry及owner释放后独立结果；非隔离浏览器无SharedArrayBuffer时明确输出NOT COVERED，不能算共享边界已验收。本轮也静态读取numeric sort/filter、chart、slicer构造器：已有shape与累计预算预检，未确认需要修改的缺陷，不据此宣布其全部代码审完。

新增[结构契约草稿](../../packages/office-studio/tests/sheet-solver-affinity.contract.test.js)7个声明；Worker新增2个声明覆盖分段反例与0/1e-12/1e-6约束精度，真实Worker集成草稿同步新状态；WASM新增1个声明。所有草稿未运行，未执行类型检查、构建、Cargo/WASM、dev、浏览器或基准。来源/许可证沿用上节，无上游代码复制或新增运行依赖。

本次仅静态：连同数据验证批次18个TS/JS、880个相对引用零失败；2个Vue SFC/脚本解析、11个相对引用零失败；7份Markdown的784个本地链接/锚点零失败。2个Rust文件执行rustfmt，diff检查通过。上述不构成类型、绑定或功能验收。
