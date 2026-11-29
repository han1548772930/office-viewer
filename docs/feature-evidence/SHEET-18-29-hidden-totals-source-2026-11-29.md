# SHEET-18 / 29：隐藏汇总行的共享来源、引用与 Office 保存

日期：2026-11-29。固定 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。**本批共享接线已落盘，未验收；测试、类型、编译、WASM、dev、浏览器、Office和性能均未运行。** UI/设计与内容恢复见[Sheets作者内容专项](SHEET-18-hidden-totals-author-content-2026-11-29.md)，上一冻结批见[设计/实体汇总行](SHEET-18-table-design-totals-2026-11-29.md)。复制、图表、名称/主题依赖与本批最终边界见[复制专项](SHEET-08-18-29-hidden-totals-copy-2026-11-29.md)。

## 数据权威与生命周期

[领域DTO](../../packages/office-studio/src/domain/model.ts)新增 `totalsRowSource: {version:1,columns:{stableColumnId:{cell,columnFormula?,formulaIsArray?,styles?}}}`。这里是当前隐藏的作者内容，不是用来覆盖真实正文的旧快照；显示时恢复到真正新增的物理footer，成功后消耗来源，同一内容只有一份当前作者记录。真正公式仍由column.totalsRowFormula/函数/array意图决定，source中的formula和columnFormula只用于来源证明。

[共享边界](../../packages/office-studio/src/features/sheet-tables/sheet-table-totals-source.ts)提供严格有限JSON归一、当前公式/稳定列/虚拟坐标证明、受控重写后的来源协调，以及Named样式的必要定义与冲突alias。每source沿已有列JSON的32深度/100000节点/1MiB预算，整个隐藏footer16MiB；真正multi-cell/unresolved数组仍不能伪装成单格，保原拒绝。

原生解析和公开/内部输入在发布前归一，公开输入在JSON克隆前拒绝会变值的非法scalar。source.cell不进入worksheet.cells、数据验证扫描或渲染，也不因物理footer删除而被丢弃。Office最后一行的owned中间态可暂推迟目标source归一；finalizer后及外部边界仍严格校验，不放宽真实单元格坐标。

## 引用、样式和资源

受控结构/引用操作需要同时更新隐藏cell中的有效native/date/import marker、sparkline和链接，再按最终表范围重定位虚拟footer，证明仍基于原列公式。作者显式编辑走正常applyCellValue，释放过时公式来源，不把新formula直接贴到旧import证明上。

主线已接表格rename/delete/shrink、列带移位与完整轴结构、worksheet rename/delete/copy及剪贴板资源中的隐藏owner；复制重新映射稳定列ID。只有可信结构事务可调用reconcile；虚拟位置在表范围外时仍按实际table owner判断隐式引用。各变体的真实行为与草稿仍需继续核对，不能以循环增加owner就宣称全部互操作验收。

entry.styles仅保存authoredStyleReference/themeStyle两个字符串实际引用的定义。[导出上下文](../../packages/office-studio/src/features/sheet-tables/sheet-table-export-context.ts)在副本中取当前全书样式定义，内部live编辑优先；[parser归一](../../packages/office-studio/src/parser/workbookNormalizer.ts)在独立样式空间中恢复缺项，冲突分配alias，不把恰好同名的外部样式当成同一个来源。不抹引用或改成默认色。

## 二进制保存

[common来源合同](../../crates/office-io-common/src/table_totals_source.rs)和[table view](../../crates/office-io-common/src/table_view.rs)按native column ID保存每个hidden cell及有限JSON/样式依赖；[writer](../../crates/office-writer/src/xlsx_table_view.rs)检查当前版本/稳定列并写入已有项目扩展，[parser](../../crates/office-parser/src/table_view_sidecar.rs)在当前表身份/几何/列证明有效时恢复新的领域稳定ID。不是把来源塞入用户table.meta，也没有新Worker/WASM envelope。

hidden内容没有真实可见native cells可作为备用：扩展/当前归属失效时解析必须明确失败并保原文件，不能沿旧table view降级分支静默丢作者内容。任意非本项目Office程序是否保留项目扩展，仍需真实样本验证。

## 当前检查与继续项

Sheets的source作者草稿、浏览器声明和root共享/原生草稿分别计数；root来源专项累计36声明，所有草稿未运行。复制变体、原生ZIP/归一契约和新增来源边界已落盘，最终计数及只读检查写入[续接记录](WORKBENCH-CONTINUATION-2026-11-28.md)。

完整数组/未知native扩展、浮动对象专门的隐藏缓存、全部复制/跨日期系统/Office实际样本、协作、Named样式全部消费者与Worker/性能仍保持真实缺口或未验收；不把当前适配、预算准入或来源保存替代最终全功能目标。
