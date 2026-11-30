# SHEET-09 / SHEET-10 工作簿迭代计算选项

2026-11-30 续接已提交的实时公式、批量求值和工作簿迭代配置，固定参考版本为 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。

## 入口与命令

固定 `FORMULAS → OTHERS` 的第 1 项为“计算选项”，常驻按钮。classic 放在函数组之后的计算选项组首位，grid 为 `row:1`、`column:1`、`rowSpan:2`、`columnSpan:2`、`showLabel:true`。工作表 UI 可调用 `sheets-formula-ui.operation.calculation-options` 打开 420 px 模态框，表单使用工作簿编辑权限。新增 1 个固定常驻根，扩展、溢出专用和上下文根新增 0。计算模式、编辑公式与重新计算继续沿用既有本地入口，后移 grid 列防止重叠。[固定菜单 schema](../../../univer/packages/sheets-formula-ui/src/menu/schema.ts) [菜单状态](../../../univer/packages/sheets-formula-ui/src/menu/menu.ts) [固定 operation](../../../univer/packages/sheets-formula-ui/src/commands/operations/calculation-options.operation.ts) [本地 Ribbon](../../packages/office-studio/src/components/spreadsheet/sheet-ribbon.ts)

Ant Modal、Form、Checkbox、InputNumber 管理临时草稿。启用时次数取 1–32767 的整数，最大误差取正有限数，非法输入保持对话框打开。关闭迭代沿用原有次数和误差。选项提交经过 `sheet.command.set-workbook-calculation-settings`，和 `FWorkbook.setCalculationSettings` 共用内容事务。活动工作簿、当前用户和会话版本受控，关闭时还原有效工作台焦点。`ExcelWorkbookView` 保存迭代配置并供脱离 Studio 的工作台重算，读取旧视图时保留基础模型中的配置。[固定表单](../../../univer/packages/sheets-formula-ui/src/views/calculation-options/CalculationOptions.tsx) [固定设置命令](../../../univer/packages/sheets/src/commands/commands/set-workbook-calculation-settings.command.ts) [本地表单](../../packages/office-studio/src/components/spreadsheet/SheetCalculationOptionsDialog.vue) [工作台协调](../../packages/office-studio/src/components/spreadsheet/use-sheet-calculation-options.ts) [视图适配](../../packages/office-studio/src/services/excelViewAdapter.ts)

本地 API operation 需要活跃的工作簿视图 owner。固定实现支持显式指定任意已打开的工作簿。工作簿 Facade 写入仍可显式指定非活动工作簿；本地设置命令沿用当前全表编辑权限核对，固定菜单使用工作簿级编辑权限。

## 计算与草稿

循环迭代使用实际值依赖形成强连通分组。顺序先处理被引用的循环组，再迭代依赖组。已经处理但失效的依赖公式进入现有的有界步进队列。跨迭代和跨数组输出重复的坐标只进入一次结果列表。关闭迭代时保留已有类型化缓存，没有缓存的循环成员使用 0，相关诊断保留。纯表达式环路诊断还走直接表达式入口。[固定依赖分组](../../../univer/packages/engine-formula/src/engine/dependency/dependency-groups.ts) [固定计算设置测试](../../../univer/packages/engine-formula/src/services/__tests__/calculate-formula.service.calculation-settings.spec.ts) [本地计算会话](../../packages/office-studio/src/features/formula/formula-engine.ts) [本地迭代控制器](../../packages/office-studio/src/features/formula/formula-iteration.ts)

静态读取固定函数注册表共 520 个名字、14 个源码类别。生成目录和求值分支引用均已对照，函数参数、数组形状和异常行为仍需逐项验证。该批未新增函数名称。[固定名称与参数来源](../../packages/office-studio/src/features/formula/formula-function-registry.ts)

补 8 条契约和 1 条工作台浏览器草稿，覆盖字段、来源顺序、有界步进、缓存、活动 owner、命令重入、单一历史和内部保存重开。系统 IME、明暗主题、两种布局、真实 XLSX 往返、异步内核和大工作簿性能均等待统一验证。[契约](../../packages/office-studio/tests/workbook-iterative-calculation.contract.test.mjs) [浏览器草稿](../../tests/browser/sheet-toolbar.spec.ts)
