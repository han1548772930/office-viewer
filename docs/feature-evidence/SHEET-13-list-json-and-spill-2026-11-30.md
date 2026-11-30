# SHEET-13 列表 JSON 兼容与动态溢出来源

2026-11-30 核对固定 Univer v1.6.0，提交 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。本批涉及既有数据验证入口，新增 Ribbon 和上下文根入口均为 0。

同日已续接 [XLSX 原生列表来源与公式计算时间](SHEET-13-native-validation-lists-and-clock-2026-11-30.md)。下文的 Excel 内联回退和公式共享会话是该续接前的实现记录。

## 对照与实现

| 固定源码 | 可观察行为与本地链路 |
| --- | --- |
| [serializeListOptions / deserializeListOptions][upstream-codec] | 快捷创建、规则面板修改后的内联候选和发生变化的多选单元格采用字符串 JSON 数组。规则、面板、Canvas 标签和验证共读 JSON、旧公式包裹 CSV 或旧多选单元格 CSV；前端解析 DTO 保留原值。空选择继续提交空文本，导入的空 JSON 数组按 `allowBlank` 判断。 |
| [ListValidator][upstream-validator]、[来源缓存][upstream-cache] | 列表验证、表格标签、弹层或 Facade 请求动态候选时，沿共享公式会话读区域、名称、IF/CHOOSE/INDIRECT/OFFSET/INDEX 与计算数组。范围读保持行优先顺序，覆盖当前溢出行列、工作表格式、完整范围 View 和隐藏的嵌套依赖。单次源读取共享求值缓存和计算时间。 |
| [dropdown-manager.service.ts][upstream-manager]、[ListDropDown.tsx][upstream-dropdown] | 单选接受后关闭，多选接受后保持打开。现有 Ant 控件通过类型化命令写值，拒绝时保留弹层与错误反馈，成功后重建多选会话，关闭时恢复当前宿主焦点。旧 CSV 的相同选择沿用原值，选择变化进入一次内容历史，撤销恢复原 CSV，重做还原 JSON。 |

多选的候选顺序、颜色和原文字由列表选项决定，数值形状的标签和看似公式的标签仍以单元格文本存储。规则面板的批量输入框继续接受转义 CSV。旧内联规则在只改颜色或其他属性时保存原 `formula1`。

范围来源通过稀疏模型的单元格及实际相交的溢出范围读取。共享公式会话在预览中省略全工作簿静态依赖图，候选读取使用原生求值、循环计算、权限检查和派生范围预算。数组表达式可直接供列表使用，`A1#` 在公式缩为标量时拒绝残留的溢出尺寸。

XLSX 将 JSON 内联候选投影为 Excel 引号字符串，现有验证 sidecar 保留原文本、类型和调色板。Excel 内联来源无法完整表示带逗号、换行或超过 255 个 UTF-16 单位的选项，导出诊断为 `DATA_VALIDATION_INLINE_LIST_FALLBACK`。此类来源仍需可被 Excel 原生选中的区域投影，Excel 原生多选也待独立互操作验收。

## 验证草稿

- [选择命令、CSV 撤销与内部重开](../../packages/office-studio/tests/sheet-validation-input.contract.test.mjs)。
- [动态范围、无缓存溢出、缩小、整列稀疏来源与 View](../../packages/office-studio/tests/sheet-validation-source.contract.test.mjs)。
- [解析归一化、选择和空值语义](../../packages/office-studio/tests/sheet-validation-office.contract.test.mjs)及[XLSX 字面量和诊断](../../crates/office-parser/src/sheet_validation_roundtrip_tests.rs)。
- [Canvas 弹层、键盘、IME、搜索和 JSON 选择保存](../../packages/office-studio/tests/sheet-validation-cell.browser.test.mjs)。

已核对 22 个文件、8 段 TypeScript 语法、10 份 Node 脚本语法、1 个 Vue 模板及 10 个证据与固定源码链接，范围内的 `git diff --check` 通过。行为用例执行数为 0。

计算数组直接作为来源时按数组原值生成文字，源单元格数字格式仍需随计算结果传播。完整动态源依赖失效、跨命令的 volatile 计算版本、大来源 Worker/WASM 求值与前后性能数据仍待补齐。现有 Rust 查询任务负责候选集合搜索窗口。统一阶段执行行为、浏览器、XLSX 独立重开与性能验证。

[upstream-codec]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets/src/basics/utils.ts
[upstream-validator]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-data-validation/src/validators/list-validator.ts
[upstream-cache]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-data-validation/src/services/dv-list-cache.service.ts
[upstream-manager]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-data-validation-ui/src/services/dropdown-manager.service.ts
[upstream-dropdown]: https://github.com/dream-num/univer/blob/eaf4cfa04fabdbcfc922c692f3450459f8a29546/packages/sheets-ui/src/views/dropdown/ListDropDown.tsx
