# ONLYOFFICE 单变量求解：实现与待验收证据

日期：2026-12-04。状态：**已接入生产链路，未验收**。测试、类型检查、构建、WASM 生成、浏览器、Office 往返及性能测量均后置。

## 固定来源和入口

来源仓库及许可证按[源码参考](../ONLYOFFICE_REFERENCE_AND_PERFORMANCE.md)记录：

- `web-apps` @ `f79972a400c3a696490094961772d1f86fac1b82`，`apps/spreadsheeteditor/main/app/controller/DataTab.js:489,576`：启动、接受、取消；`view/GoalSeekDlg.js`：单个公式格、数值/空白可变格、目标和范围选取；`view/GoalSeekStatusDlg.js`：目标/当前值/迭代、暂停/继续和单步。`template/Toolbar.template:294–297` 位于分列/去重/数据验证组之后、分组操作之前，与 Solver 并列；`view/DataTab.js:277` 为 x-huge/icon-top 大按钮，锁定原因为 editCell/lostConnect/coAuth。本地按现有两行 schema 适配位置，并以本项目会话/权限判断替代 SDK 锁对象。
- `onlyoffice-web-comp` @ `99dbe255893b82fba46b82b337c571eb7d41f668` 的 `public/packages/onlyoffice/9.4.0-develop/sdkjs/cell/sdk-all.js:8249–8259`，9.4.0 build129：`f` 继承 `d`，`PUc=1e-4`、`RNb=100`、方向探测、指数扩大、值转向/跨目标后进入 Ridders 细化，`pause/resume/step`。嵌入 SDK 仅用于行为核对；未复制 SDK 代码、GUI 资产或 SDK 运行时。

新增入口采用已有 Univer 开放 schema/命令约定，不重新扫描 Univer：

| 分类 | 入口和顺序 | 显隐/禁用 | 命令或处理 |
| --- | --- | --- | --- |
| 常驻 Ribbon | Sheets → 数据 → 现有排序/筛选/表格/分列/去重组之后，order 5，网格 row 2 / column 3；新增 1 个根按钮 | 单个可读选区、普通工作表、没有编辑/冲突面板时可用 | `sheet.operation.open-goal-seek` |
| 扩展编辑器 | 公式地址、目标值、可变格、容差、迭代上限，共 5 个字段；公式/可变格各 1 个选取按钮 | 求解期间字段冻结；目标有限、容差正数、迭代 1..10000 | Ant Form/Input/InputNumber/Button |
| 求解控制 | 开始、取消、暂停/继续、单步、停止、接受，共 6 类动作 | 单步仅暂停时可用；接受仅终止且有最后有效试值时可用 | 同一请求的控制消息；接受经 `sheet.command.goal-seek` 提交 |
| 范围选取 | 隐藏 Modal 后保留表单，在 Canvas 选区中选取；使用当前选区、返回，共 2 类动作 | 只接受单格且可读；支持带引号/转义的跨工作表 A1 地址 | 复用现有 Canvas 选区及 A1 解析 |
| 公开 API | `FRange.goalSeek(targetValue, changingCell, options)`；当前 FRange 为单个公式格 | 与命令共用权限、来源版本和最终校验 | options 可配置容差/次数、取消、进度、控制和接受回调 |

以上为本能力增量分类计数，不是产品功能完成率。未新增上下文 Ribbon 或溢出专用入口；菜单/快捷键可通过既有注册配置调用相同命令。

## 本地生产链路

1. [对话框](../../packages/office-studio/src/components/spreadsheet/SheetGoalSeekDialog.vue)、[UI 会话](../../packages/office-studio/src/components/spreadsheet/use-sheet-goal-seek.ts)和 [Facade](../../packages/office-studio/src/api/facade.ts)进入同一[命令](../../packages/office-studio/src/api/sheet-goal-seek-commands.ts)。命令在读取公式/可变格内容前检查权限，拒绝访问器/未知 DTO 字段、非有限数值、合并非首格、公式可变格和 spill 子格。
2. [服务](../../packages/office-studio/src/features/sheet-workbench/sheet-goal-seek-service.ts)复用公式快照 codec，固定 unit/revision/历史宿主/user/locale/自定义函数注册和公式时钟。一次快照传入 Worker；运行控制只绑定自己的请求。取消/超时/注册失效释放 owner，暂停不忙轮询。
3. [Worker](../../packages/office-studio/src/compute/goal-seek.worker.ts)每个试值创建现有 `createFormulaExpressionSession`，沿原生 stored formula 上下文求值。现有 `FormulaKernelRunner`继续承担数值 WASM、正则和自定义函数 RPC；各次试值清除计算缓存，累计传输指标保留。自定义 LAMBDA 的宿主收到显式试值并建立独立读取上下文，避免从作者旧值或前次缓存读取。
4. [Rust 内核](../../crates/office-compute/src/goal_seek.rs)仅选择下一个数值。初始空格按 0；探针 0→0.01，否则 x+x/100；指数扩大后按跨目标或转向细化。误差平方/乘积先缩放，非有限输入、迭代上限、浮点区间耗尽、非数值公式和主动停止分别返回状态。数学内核不依赖 DOM、不含第二公式引擎。
5. 试算只改 Worker 独占快照。用户接受前作者模型和内容历史保持原状；取消不需要反向写作者历史。终止后的近似解需显式接受，API 默认只接受收敛解。接受后使用现有完整公式候选准备，手动计算模式也强制重算；核对可变值及最终公式值与试算一致，验证数据规则，单次历史原子发布并发送 `SheetValueChanged`。
6. 最终写入是普通数值单元格和既有公式缓存；复用内部/公开快照及原生 Office 保存链。公开快照重开、undo/redo 已有未运行集成草稿；原生 XLSX 往返和真实 Office 结果仍待验收。

共享纠错：[OfficeStudio](../../packages/office-studio/src/api/office-studio.ts)提交已准备候选时现在保留候选自己的公式时钟，不覆盖为旧作者时钟；求解提交使用已完成的重算缓存，避免接受后再次异步重算导致可观察结果变化。其他候选调用也应在统一阶段复测。

## WASM、复制和已有计算入口纠错

- 新增协议 2 任务 `goalSeek` 和 `create_goal_seek` / `GoalSeekOwner.state/observe/stop/metadata/free`，控制 DTO 使用共享 `serde-wasm-bindgen`，宏任务让出复用既有 `wasm-bindgen-futures`/`web-sys`适配；没有新建 C++/Emscripten 引擎。
- 根求解 owner 只接标量和小 DTO，无大型缓冲区复制；六个公式快照 buffer 作为独立 transferable 交给 Worker。公式数值子任务仍有实计 JS/Rust 输入/输出复制，不能称全链路零拷贝。自定义函数 RPC 单独累计字节、传输和 stateCells。
- 内存继续采用公式快照/对象/派生单元格预算和 runner 累计缓存预算，根 owner 构造前核对工作预算。估算不是浏览器 GC/WASM 总峰值实测；超时包括排队/编码/试算，用户在完成结果界面的接受等待由取消信号控制，最终候选准备有自己的超时。
- 全量平台检查发现已有 `textToColumns` 和 `removeDuplicates` 虽有计算分支，生产 Worker 入口白名单遗漏，并且最终 `structuredResultMessages` 错记为 0，客户端会拒绝结果；本次同时修正两处，新增真实 Worker/WASM 入口草稿。
- 加载器要求新 binding，旧产物明确拒绝；当前未生成新 WASM，必须在统一验证阶段生成匹配产物，不能将源码接线表述为已运行可用。

## 适配差异和剩余验收

上游会在工作表内暂写试值并于取消恢复，本地在独占候选试算并在状态窗口显示实际输入/输出，避免暂写作者模型。上游约 70 ms 定时推进，本地在计算宏任务间让出；每个公式求值的实际延迟取决于其依赖，尚无性能结论。根内核保留转向分支，但增加有限值检查、缩放和区间内候选约束，迭代计数与中间探针不保证逐次等于 SDK；复杂非单调、平坦、间断、循环/迭代及易变公式仍需对照样本。若完整重算结果与试算不同，提交明确失败，不保存不一致结果。

多变量 Solver 是独立能力，后续已接[规划求解生产链路](SHEET-solver-2026-12-04.md)，仍未验收且保留行为差项；本单变量求解不代替其验收。配置、插件重入、多实例、协作权限变化、图表/透视引用、所有 Office 往返、IME/焦点/主题以及大数据基准仍按统一验收要求执行。

未运行草稿：

- [Rust 数值](../../crates/office-compute/src/goal_seek_tests.rs)：4 个测试声明，递增/递减/非线性、初始满足、常数不收敛、非法值、停止和浮点边界。
- [WASM 绑定](../../crates/office-compute/src/goal_seek_wasm_tests.rs)：3 个声明，控制域/预算、DTO与复制指标、终止/非法值的所有权。
- [Worker/服务契约](../../packages/office-studio/tests/goal-seek-compute.contract.test.js)：7 个声明，真实公式求值、独立试值、自定义 LAMBDA、pause/step/cancel/stop、请求隔离、拒绝/取消接受。
- [真实 Worker/WASM 集成](../../packages/office-studio/tests/sheet-goal-seek.integration.test.js)：6 个声明，命令/Facade/手动依赖/一次历史/公开重开、取消、过期接受、读取/编辑保护、命令事件取消、非法内容、分列/去重生产入口。依赖重新生成的生产 WASM；不以测试夹具实现替代数值算法。
- [数据 Ribbon 浏览器草稿](../../tests/browser/sheet-data-toolbar.spec.ts)：新增 1 个求解场景，真实 Ant 选取与 Canvas 选区、接受前无作者修改、接受一次历史、取消、undo/redo；仍未执行。

本记录仅有静态检查证据，所有测试声明均未执行。静态语法/引用通过不等于类型、运行时或产品验收。

本批静态记录：从 `3ab0de1` 起累计增量含未跟踪文件，166 个 TS/JS 文件、2531 个相对引用零失败；15 份 Markdown 的 1522 个本地路径/锚点零失败；两个涉及求解界面的 Vue SFC 仅解析零错误。新增 Rust 四文件经 `rustfmt --edition 2024 --config skip_children=true`，diff 和新增文件尾空白检查通过。此记录含同批已落盘的 Docs 进展，不覆盖其后仍在途的修改；没有执行类型检查、任何测试或构建。
