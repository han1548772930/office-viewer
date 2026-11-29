# SHEET-18 / 29 转换回区域的共享引用准备

日期：2026-11-29。状态：**开发中、未验收**。当前共享引用 helper 已落，转换命令、可见格式固化与 UI 由 Sheets 子任务继续；不能以此记录宣称完整转换闭环已完成。固定 v1.6.0 的 delete-table 仍保留其现有引用失效语义，不借它充当转换。

Microsoft 的[转换表格为区域](https://support.microsoft.com/en-us/excel/convert-an-excel-table-to-a-range-of-data)说明保留表格格式、移除表格特性，并把结构化引用转换为普通引用；[结构化引用规则](https://support.microsoft.com/en-us/excel/using-structured-references-with-excel-tables)明确转换为等价绝对 A1。2026-11-29 已读取这两项公开依据；它们不代替真实 Office 样本验收。

## 已落共享能力

[formula-table-rename.ts](../../packages/office-studio/src/features/formula/formula-table-rename.ts) 提取同一 mapFormulaTableReferences 词法边界；原 rename/delete 包装保留原行为，新转换也复用。字符串、field caption、函数和外部工作簿继续独立，不根据裸文本替换名称。已有作用域定义名称的 bare table-name 遮蔽保持。

[formula-table-to-range.ts](../../packages/office-studio/src/features/formula/formula-table-to-range.ts) 复用既有 resolveFormulaStructuredRange 的当前表范围、表头/汇总开关与稳定列名称。普通数据单元格输出明确转义 sheet 名的全限定绝对 A1；未知列、当前行超出原数据范围与不可用 totals 保留原引用错误。CF/DV、显式 defined names 和其他表的 calculated-column template 中，`[@]` 仍随调用行求值，以既有 INDEX/ROW/IF/AND 和绝对数据范围保持 reference 语义；越界使用大于真实行数的 INDEX 行号，避免 row=0 被当成整列。

[sheet-table-convert-resources.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-table-convert-resources.ts) 提供 `convertWorkbookTableReferencesToRanges(candidate, original, tableId): void`。调用者先在 detached candidate 固化实际可见样式，helper 再改写 cell、CF/DV、定义名称、sparkline 来源和其他表的计算/汇总公式，最后移除表与真正 table-bound slicer/cache。静态 chart/pivot 的作者几何保持。实际原 cells/值和原模型不在此 helper 改动范围，内容历史/权限/DV由转换命令统一负责。

当前有效 array/import/calendar marker 随其 formula 同步；已失效旧 marker 不获得新的归属。目标表 calculated-column marker 移除，当前 native array 意图保留。INDIRECT 作者字符串不被当表达式改写；显式 import table alias 标为失效，防止之后误绑定同名新表。

## 明确未完成

不连续 header+totals、非连续多列联合引用尚未接通共享公式联合 reference 协议，返回 TABLE_CONVERT_UNION_REQUIRED。定义名称含隐式结构化引用时，表达式可由多张表的调用者共享，不能全局冻结；包含跨原表边界的 implicit CF/DV 也不能拆开改变统计范围。这两类返回 TABLE_CONVERT_CONTEXT_REQUIRED，保留原书和原表，不转换一半后冒充成功。

仍需接完整命令/UI/保存重开；未投影的 native named/pattern/gradient 样式不能仅凭 Canvas 默认色固化后丢来源。已通知 Sheets 子任务使用现有样式适配或保留来源，无适配先原子拒绝。筛选隐藏原因、复杂多区域/调用者上下文、全部 Office 样本、Worker 大范围固化、传输/内存与运行验证继续推进。

[共享草稿](../../packages/office-studio/tests/table-convert-shared-boundary.contract.test.mjs) 新增 8 个测试声明，均未运行：词法/rename兼容、absolute A1、真实范围/非法行、动态 this-row、作用域遮蔽、所有 owner/来源 marker、table-bound 资源与未支持情况的保真拒绝。只读语法/路径/diff另记；不执行测试、类型、构建、WASM、dev、浏览器或性能，65 组继续未验收。
