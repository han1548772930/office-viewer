# SHEET-18 / 29 自动扩表共享事务与原生主题依赖

日期：2026-11-29。状态：**开发中、未验收**。续接[配置与原生样式](SHEET-18-29-table-config-native-style-2026-11-29.md)。本批只实现、补测试草稿及只读语法/引用/diff；测试、类型、构建、WASM、dev、浏览器、Office 和性能全部后置。不以早先四 WASM 打包通过结论证明本批。

## 输入、Tab 与粘贴的唯一事务

[输入事务规划器](../../packages/office-studio/src/features/sheet-workbench/sheet-cell-input-transaction.ts) 先在完整 detached workbook 中应用普通输入，再调用 Sheets 的真实写入扩表 helper，协调表配置资源，最后按需合成已有物理行带插入规划。表格范围变更与物理 append 分开：普通相邻输入/粘贴只增长 metadata，不移动原单元格；末数据格 Tab 复用行带规划，移动表格列带下方内容，汇总行前追加。没有另执行输入命令或追加命令形成两份历史。

[命令入口](../../packages/office-studio/src/api/sheet-cell-input-commands.ts) 将上述候选一次交给现有 commitWorkbook，复用公式重算、所有表格筛选刷新、样式和内容历史。`navigation:'tab'|'shift-tab'`、`dismantleMerges:boolean` 是编辑命令的可选字段；结果 `selection` 只有在发布的模型/版本/历史 owner 仍有效，且最终 API 选区与当前模型归一后的预期一致时返回。BeforeCommand 前冻结原输入参数、目标、用户、模型/历史 owner、版本及导航选区；本地确认 guard 通过 WeakMap 调用，不序列化到 DTO。部分合并先抛既有确认异常，输入稿和行变化都未发布，确认后重新规划同一输入候选。

导航归一复用现有 normalizeSheetSelection/resolveVisibleSheetSelection。内容提交保存原请求点，由 commit 在真正重算/刷新筛选后的模型上解析；返回前再次按最终模型核对可见点，防止新行被隐藏后误判未导航。监听者改选或编辑其他内容后不将选区拉回。只导航、无内容变化时只执行选区 operation，不创建内容历史。多选/多格、表外与 Shift+Tab 首数据格保留原选区移动路径。

完整候选检查覆盖原生权限、生成计算列、跨表公式变化与 STOP/WARNING 数据验证。[共享验证](../../packages/office-studio/src/features/sheet-workbench/sheet-range-editor-validation.ts) 增加返回结果的 helper，已有断言调用保持原语义。纯局部文字格式不重新判定原值有效性、不自动扩表；同次新增/生成格仍校验。

[纯粘贴规划器](../../packages/office-studio/src/features/sheet-workbench/sheet-clipboard.ts) 在真实粘贴/资源进入候选后、最终权限及 DV 之前应用扩表。精确写入 geometry 包含明确空值和筛选后的实际行，不从 diff 猜触发；计算列不覆盖显式空值。cut、仅格式、仅列宽和独立图片路径不触发。最终 sheetChanges/workbookResources 包含扩表及额外生成格，新增标题和跨表公式同样进入验证。超宽下方粘贴不吞成表扩列，新增公式标题仍明确拒绝而不丢公式。

[粘贴事务](../../packages/office-studio/src/api/sheet-clipboard-commands.ts) 保存所有实际变化 sheet 和完整原 workbook resources；optional-paste 切换回仅格式时恢复原表范围、生成格和关联资源，再 amend 原一笔历史。恢复后的实际内容变更同样校验，不能只复核最初粘贴选区。程序 setValues 保留原语义，不从任意模型差异推断自动扩表。

输入/粘贴/Tab 扩表在固定 v1.6.0 中未找到对应普通编辑 hook，不能声称为固定源码原有行为；本批按目标中明确的自动扩展闭环补充。具体固定来源和 Microsoft Office 可观察行为依据见[Sheets 入口与 helper 专项](SHEET-18-auto-expand-input-tab-2026-11-29.md)，不新增常规 Ribbon 根。

## 原生主题和索引调色板

[NativeStyleSource](../../crates/office-io-common/src/table_theme.rs) 增加 optional `themeXml` / `indexedColors`，保留实际 DrawingML theme 与 styles palette，仍用同一 Worker/WASM envelope。style+DXF 合计 16 MiB、theme 16 MiB、palette 最多 256 项，每项 6/8 位十六进制；TS 归一化对全书所有表来源 XML 累计限制为 64 MiB，并深复制来源。稀疏数组、坏颜色、不合法 theme 根/方言、缺主题色或字体 scheme 依赖不静默接受。

[parser 原生来源](../../crates/office-parser/src/table_theme_sidecar.rs) 通过当前真实 OPC 关系读取 theme 和 palette；只有真实 theme/font 引用才附带 theme，保留主流/Strict 命名空间。外部或歧义 theme 关系明确失败。默认字体颜色也按当前 palette/theme 解析，不以独立默认色覆盖。旧主题来源指纹和当前单格 XF 归属规则继续有效。

[writer 主题协调](../../crates/office-writer/src/xlsx_table_theme.rs) 将表格真正需要的 native theme 与 CF/sparkline 已选择的全书主题协调；通过现有 [XLSX OPC 写出](../../crates/office-writer/src/xlsx.rs) 生成真实 theme part、content type 和关系。原始 DXF 仍保留 theme/indexed 链接，不把作者色关系平铺成固定 RGB。

[palette 输出](../../crates/office-writer/src/xlsx_sparkline.rs) 与表来源共用全书 palette，输出真实 styles/colors/indexedColors。比较时临时 materialize 源和目标有效颜色、保留 tint 与 64/65 自动色；实际 native 输出保留 indexed。多个表或其它资源的全书主题/有效索引色确实不兼容时返回 TABLE_THEME_CONFLICT/TABLE_PALETTE_CONFLICT，不能悄悄换色。本批未实现任意多主题/冲突 palette 的无损合并，不把明确失败标为完整复杂资源支持。

调色板协调先归一化等价的6/8位、大小写及sparkline既有允许的前导`#`，避免同色被误报冲突或把CSS前缀写入原生rgb属性；现有writer palette草稿追加对应断言，未运行。

这里的256项是本项目来源预算，不是Excel支持数量。[Microsoft的索引色差异说明](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/96467cf3-9915-45d8-b997-9183e29b29e4)记录标准的rgbColor条目可继续增长，而Excel限制为64项；大于65的indexed引用本批仍明确拒绝，不把预算长度当作已验证的Office兼容性。

## 草稿及未完成

主线新增[共享输入/导航/粘贴/API](../../packages/office-studio/tests/table-input-shared-transaction.contract.test.mjs) 15 个测试声明，追加[TS 来源边界](../../packages/office-studio/tests/table-config-shared-boundary.contract.test.mjs) 2 个、[common 主题/调色板](../../crates/office-io-common/src/table_theme.rs) 2 个、[真实 ZIP 依赖](../../crates/office-parser/src/sheet_table_theme_roundtrip_tests.rs) 3 个；均未运行。覆盖生成格 STOP、明确空值、Tab 原子确认、before/after 历史、optional-paste 恢复、hook/observer、筛选后真实导航点和保留颜色依赖。Sheets UI/helper 与 Docs 草稿另计，不能合并成运行通过数量。

剩余：全部运行与 Office 独立重开，Windows IME/焦点/Ant 明暗、其它输入宿主、大表 Worker/复制/内存实测，完整设计/转换回范围、多格数组、公式标题的 Office 语义、复杂 named style/多主题与 palette 合并、几何变化后的旧末行直接样式。保持完整目标，所有 65 组仍未验收；本批新增下级行为不改变 Sheets72 / Docs54 常规根或 215 函数/8 类基线。
