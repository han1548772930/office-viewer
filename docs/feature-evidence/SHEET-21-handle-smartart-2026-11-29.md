# SHEET-21 Canvas 手柄与 SmartArt 实现增量（未验收）

本记录续接 [形状首批](SHEET-21-shapes-2026-11-29.md)，没有替代完整目标。固定源码为 `E:/rust_test/univer` v1.6.0、commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。研究 npm 声明包位于忽略目录 `.research.local/univer-1.6.0/packages`。只读 AST 提取、JSON 计数和链接检查不代表运行验收。

## 来源和机器清单

- [生成器](../../scripts/generate-sheet-smart-art-catalog.mjs)只读 TypeScript AST、标准 DiagramML 指令声明、可观察模板缓存及公开目录事实，不 import/执行商业 bundle；[逐 ID 清单](SHEET-21-smartart-catalog-1.6.0.json)记录包内容 SHA256、版本、159 IDs、类别、145 缓存变体及残余 IDs。
- 固定 `engine-shape/lib/types/smart-art/{smart-art-layout-program,smart-art-layout-template,smart-art-operation,smart-art-topology-profiles.generated,smart-art-color-style,smart-art-quick-style}.d.ts`；`shape-editor-ui/lib/types/views/smart-art/{smart-art-layout-catalog.generated,smart-art-layout-gallery-catalog.generated,SmartArtRibbonControl,SmartArtTextPane}.d.ts`。
- AST 声明事实：catalog 159 unique；gallery 215行/159 unique，分类 `list38/process47/cycle16/hierarchy13/relationship37/matrix4/pyramid4/picture32/timeline9/team4/textCard11`；program159/55530 rows；cache159/145 variants/4887子对象；semantic153；topology159；quick14/color38。缺 catalog/program/cache IDs 为0，六个没有独立 semantic overlay 的 IDs 保留在机器清单中，没有把overlay缺席推断成能力缺席。
- 固定 `ShapeTypeEnum` 和上批普通 picker188/9、常驻76及普通context13计数不变。本批普通常驻根增量0。SmartArt 本地专属上下文为共享create/layout/style/reset四个控件根加原有两个advanced入口；固定 `sheets-shape-ui` bundle没有注册这些SmartArt根，故本地tab采用 `office-studio.ribbon.smart-art-design`，不冒用已核实的普通context计数。

## 已写入实现

1. `shape-edit-handles.ts` 与 `use-sheet-shape-handles.ts`：adjustment inverse、实际 guide clamp、端点与路径点、真实site吸附、Alt解绑、drag/keyboard临时预览、取消、单commit、revision/history/user/host/view/selection守卫和old/candidate完整依赖范围权限。坏几何连接点报告unresolved，不吞权限回调异常。
2. `sheet-smart-art-catalog.ts`：完整159创建、215分组gallery、每个默认节点树与编辑能力、exact topology缓存匹配；145变体保持独立。仅匹配其真实树与方向时使用缓存；其它结构走本项目独立程序引擎。
3. `sheet-smart-art-program.ts`、`sheet-smart-art-layout-geometry.ts`、`sheet-smart-art-program-presentation.ts`：标准layoutDef decoder；axis/point type/st/cnt/step、condition、choose、forEach/ref、presOf、native layout variables；linear/snake/cycle/hierarchy/composite/shape/text/connector/pyramid十类算法与命名约束/规则；稳定有界presentation IDs。约束跨命名后代二次求解，保作者完整definitions/topology。具体复杂分支仍须继续按残余矩阵核实，不宣称159种动态布局等价。
4. `sheet-smart-art-topology.ts`、`sheet-smart-art-text.ts`：保持document/presentation/transition点、连接ID/程序/变量；移动保关系，删除只清退休节点与绑定；逻辑文字与presentation paragraph binding双向同步；多节点共享文本框、未绑定段落、富文本、样式直改和字号模式；reset重新取布局默认格式。完整public17种operation映射到同一canonical命令，另有batch保证文字窗格拆分单历史。
5. `sheet-smart-art-styles.ts`：14 quick/38 color真实修改fill/stroke/text/effects并生成标准styleDef/colorsDef；保图片资源与文本直改标志。`sheet-shape-effects.ts`与renderer接实际glow、bitmap alpha soft-edge/reflection、camera派生投影、depth和bevel。完整DrawingML灯光/透视/材质/预设视觉仍在逐项核实，不能因DTO和画法存在就宣称完整等价。
6. `sheet-smart-art-presentation.ts`：普通/自定义几何共用唯一引擎；presentation.geometry/textGeometry可选matrix权威，不再重复rotation/flips；独立文本frame映射为 `SheetShapeText.geometry`（text-local→shape-local），render/public/conversion保持。renderer同转换复用同一presentation投影与连接关系。
7. `sheet-smart-art-import.ts`：无native cache时从真实author layoutDef生成派生presentation，独立返回projection说明，不改source基线。`sheet-smart-art-office.ts`只在detached Office准备阶段补已知catalog缺失definitions；未知原生程序由原始IO/诊断保留。原生四部件与matrix写出由独立native任务维护。
8. Sheets picker/Panel/Ribbon/TextPane均为`antdv-next`，含布局/样式、树编辑、图片替换/裁剪、presentation几何。Canvas子对象双击进入、命中、move/resize/rotate、adjustment/connector控制点、单commit预览、取消、权限守卫、Ant文本输入和浮动工具。冻结pane与独立text matrix共用实际投影，owner更换使未提交编辑失效。
9. 六种绘图owner共用typed `SheetDrawingProperties`，写回各作者；没有新增第二份state.properties。对象列表按真实root/group顺序展示shape/image/chart/slicer/timeline/group，属性/排列共用命令；组visible/selectable继承到render/hit/Ant控制区与打印。新命令 `sheet.command.update-drawing-properties` 保完整范围权限、历史和可撤销持久化；Before/native字段水合由root接线。
10. `sheet-smart-art-compute.ts`/`sheet-smart-art.worker.ts`复用同一程序引擎，专用Worker任务带document/revision/history/user/author签名、超时/AbortSignal/terminate和两任务上限；API有异步操作，Sheets UI节点数>128分流并在提交前校验作者与操作proof。128为未基准验证的实现参数。记录structured-clone入/出各一次及序列化字节，绝非整链零拷贝；64MiB模块/目录预留与JSON倍率均为预算估计，不是已测JS heap。Rust批量几何/约束路径仍须继续，未声称Worker实现已满足全部WASM要求。

## 验证状态与残余

- 最新只读全局快照：348文件/247 scripts/3774引用，AST/Vue解析与引用错误0；58自有文件identifier-only import扫描无unused。此数字会随其它任务写入变化，不是累计功能统计。
- 上批40草稿仍保留；本批此前已写的18手柄contract、5history、4browser共27声明仅`node --check`，未执行。按用户最新“先实现，再批量加测试”，当前不再新增草稿。
- product tests、typecheck、build、Cargo/WASM、dev、浏览器、Office往返、性能/大样本均未运行。159布局全部未验收，机器清单保全部acceptancePendingIds；动态分支/拓扑与视觉的实现核实也单列，不把数据缺ID为0当成功能覆盖证明。
- 继续项包括：复杂命名约束、分支及布局绘制顺序的逐定义核对；所有scene/material/灯光/透视预设可观察效果；Canvas子对象完整键盘与IME/冻结pane交互；native独立文字相对shear及其它Office未知内容保真；大型图Rust批量几何/约束路径与可复现预算/取消基准。统一补测试和统一运行验收仍在这些实现之后。
