# DOC-13 / 14 / 16 / 17 / 22 结构宿主宽度与原生响应式投影

日期：2026-11-29。状态：**开发中、未验收**。续接[原生结构容器批](DOC-13-14-16-17-22-native-structures-2026-11-29.md)，本轮直接补生产链路和草稿；测试、类型检查、构建、Cargo/WASM、dev、浏览器、Office 与性能继续后置。新增入口、Ribbon 根和函数均为 0，全部 65 组仍未验收。

## 固定依据与实际问题

参考仍为 Univer v1.6.0、`E:\rust_test\univer@eaf4cfa04fabdbcfc922c692f3450459f8a29546`。

- 固定 OSS `packages/engine-render/src/components/docs/layout/block/column.ts`：`calculateColumnGroupLayout`、`shouldStack`、`allocateHorizontalWidths`、`compressToFit`。先扣 gap，再按比例分配；不足最小宽度时 STACK 纵排，SHRINK 仅压缩超过 minima 的部分，仍不足时保留真实溢出。
- 固定 `packages/core/src/types/interfaces/i-document-data.ts`：`ColumnResponsiveType` / `IColumnGroup`。Pro 发布类型 [.research.local/univer-1.6.0/packages/docs-column/lib/types/facade/f-document-column-group.d.ts](../../.research.local/univer-1.6.0/packages/docs-column/lib/types/facade/f-document-column-group.d.ts) 继续给出 modern、2–5 个独立栏与同一内容 mutation 契约。入口完整清点沿用[结构块记录](DOC-13-14-16-17-structured-blocks.md)，未重复把菜单数当能力证明。
- OOXML 的列属性依据 Microsoft [Columns](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.columns?view=openxml-3.0.1) 和 [Word 列定义实现说明](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/ef7027d4-e05d-473b-8777-dcc2aee91935)。等宽/非等宽列有不同属性来源；Word 默认 equalWidth 为 true。原生静态表格无法据此被称作具有 Canvas 的动态响应式能力。

上批投影恒用文档 page 的宽度，按 cell 顺序猜列、没有完整处理合并和继承 margin；已有 native sectPr 也重复使用全局 page。更窄的节栏或单元格可能因此得到过宽结构。原生 column group 未先扣 gap，且在最小宽度不足时直接拒绝，未实现既有 Canvas 的 stack/shrink 结果。本批修这些具体断点。

## 共用几何和实际输出

[docx_section_geometry.rs](../../crates/office-writer/src/docx_section_geometry.rs) 为 native sectPr 和结构投影提供同一内部 Plan。与前端 `documentEffectiveSectionSetup` 对应：传统模式按所在节覆盖页尺寸/边距；没有覆盖时用 model.page，不把前一节设置错误地全局套用。modern 使用当前文档宽度与既有 `200/3` CSS px 固定页边距规则。0 页边距保持为 0。

| 宿主 | 投影采用的宽度 |
| --- | --- |
| 正文根结构 | 当前逻辑节的正文宽度，扣等宽节栏 gap 后再除 columnCount |
| 当前独立 header/footer 六种 story | 所在节整段正文区宽度，不再误用单个正文栏 |
| 多节链接的同一原生 story | 该源 story 所有实际消费节的最窄整段正文宽度；仅输出一份 source/control |
| 普通 table/cell、水平合并、竖向 continuation | 与真正 native writer 共用 validated Grid、colspan 和本地 twip 舍入；再扣 cell margin 或 table.cellMargin |
| quote / callout / code 内部 | 使用其真实 native cell 内宽；Quote 左 inset、Code 44px gutter 和 wrap:false 底部空间与当前 Canvas 规则接齐 |
| 独立 columns 内部 | 用当前 host 先分配各栏，再扣该栏 horizontalPadding；stack 时使用每行对应的整段宽度 |
| footnote | 按引用所属节、有效脚注列数及同一 gap 规则算正文列宽；同一 note 跨多个引用节取最窄静态宽度 |
| endnote | docEnd 使用最后节整段正文宽；sectEnd 根据延期标志确定实际逻辑目标节 |
| 全局特殊 note story | 采用所有节的最窄整段正文宽，active/dormant 仍共用原有来源去重 |

已有普通表格即使不含现代结构也使用相同 host width。`docx_table.rs::projection_cells` 复用其真实合并网格、列宽和 margin adapter；不再依赖 `columnIndex ?? 0` 或用存储 cell 个数代替逻辑列数。正文分节写出使用各自真实 page、边距、方向、等宽 `<w:cols>`、显式页码起始及 header/footer 距离；`unspecified` 分节类型保持未显式指定，不输出非法枚举。

这是名义排版与 Office 格式投影，未执行字体度量或物理分页计算。Word 自己的自动表格布局/分页、note 续页跨不同物理页宽、多个消费页复用同一 story 的动态重排仍需独立验收。选择最窄静态宽度用于单个原生部件，不能据此宣称 Word 与每一页 Canvas 自动重排完全相同。

## stack / shrink 的可编辑 native 策略

`docx_structure_layout.rs::column_layout` 与既有 Canvas 按同一数学契约分配语义栏宽：

1. 先从当前 host 扣 `gap × (栏数−1)`；按 widthRatio 分配并应用 minWidth。
2. 只从超过 minima 的部分按比例压缩。SHRINK 不改 gap、不裁掉 minima；不足时原生表格有真实水平溢出。
3. STACK 超过阈值时写 **N 行 × 1 列**真实布局表格，每个单元格仍只拥有本栏当前子块；gap 作为行底部 cell margin，atLeast 行高包含该段 gap。相同的原生块级 SDT 包裹完整表格。
4. 水平模式把 gap 的一半分配给相邻 cell 的物理宽度与 margin，使实际正文起点/内宽对应 Canvas 的语义栏宽。极小几何受 Word 至少一 twip 的原生网格粒度约束，不能宣称亚 twip 像素一致。

`metadata.officeStructure.presentation` 增加内部 `mode`、`hostWidth` 与属性级 rows 基线；`officeStructureNative` 保存 hostWidth。页面/节/父 cell 可用宽度改变后，重新按当前配置投影，可以 horizontal ↔ stacked 转换；转换仍按作者栏顺序保留当前 children 和 native 属性 capsule，不把正文恢复为 JSON 回退。

`documentStructures.ts` 现在可从来源明确的 N 行单列表格重建 columns。当前多出/删除的行、合并、用户 row SDT 等不具唯一作者映射时仍保留当前普通表格/控件。重建后的 Canvas 继续按当前 frame 调 `documentColumnWidths` 动态排布；原生文件保存的是该次几何 Plan 的静态结果。回到更宽的工作台，不以文件旧 stack mode 强迫 Canvas 永久纵排。

原生当前列宽变更扣除原生 gap 分配后再更新 widthRatio，避免把间距当作栏内容比例。未改宿主宽度和受管理配置时保留当前 native 外观；宽度或对应设置改变时重新应用受管理几何，未知 table/row/cell 属性来源继续保留。

## 原生重开接口

在已有 Docs `DocumentSectionLayoutPayload` / `DocumentSectionLayoutDto` 中新增可选 `geometry`，版本 1；包括 page 尺寸、四边距、方向、等宽列数/间距/分隔、显式页码起始及 sectionStart 来源。Rust [document_section_geometry.rs](../../crates/office-parser/src/document_section_geometry.rs) 根据实际 namespace 读取当前 sectPr，不由 Vue 或正则猜 XML。

[documentSectionGeometry.ts](../../packages/office-studio/src/parser/documentSectionGeometry.ts) 先验证 DTO，再由 [documentNormalizer.ts](../../packages/office-studio/src/parser/documentNormalizer.ts) 设置首个真实 page 和每个 section.setup。节布局仍按已有 marker 归属，未把 sectionStart 按猜测索引重接到错误 marker。完整 sectPr 原文继续保留在既有 source DTO。

本批落盘时节模型只表达等宽栏。后续同日的[非等宽节栏批](DOC-03-12-22-explicit-section-columns-2026-11-29.md) 已补逐栏模型、Canvas、原生读写和静态可确定的缺省 gap（CT_Columns 720 twips / CT_Column 0）。本段原先的这两项缺口由续批替代；缺失 explicit width 或未映射 Word 内容仍保留 source 并拒绝覆盖。再续的[均衡与来源迁移批](DOC-03-12-14-22-column-balance-source-migration-2026-11-29.md) 补两个已核实旧 flag 的导出候选迁移，[旧快照打开批](DOC-03-22-legacy-snapshot-open-2026-11-29.md) 已接入共享 Rust 水合与真实异步创建/文件导入。各项仍未验收，完整范围保持不变。

没有变更 Worker/WASM envelope、导出函数、shared crate 或 bulk buffer 协议。主线同时修改 parser `CellPayload` 其他区域；本子任务仅改 `DocumentSectionLayoutPayload` 和新增 Docs geometry 类型的对应区域，没有整体替换文件。

## 草稿、静态检查及剩余工作

本续批新增 **24 条草稿，运行 0**；与上批的 43 条分别计数：

| 文件 | 本批新增 | 范围 |
| --- | ---: | --- |
| [docx_structure_width_tests.rs](../../crates/office-writer/src/docx_structure_width_tests.rs) | 12 | 相同 8 案例、每节和各 story、链接源、合并/continuation、nested gutter/columns、note 目标、stack/shrink、缩页重投影、modern 和普通表格 |
| [document_section_geometry.rs](../../crates/office-parser/src/document_section_geometry.rs) | 3 | strict/别名/foreign、0 边距、非法/重复值、非等宽来源标记 |
| [document_structures_roundtrip_tests.rs](../../crates/office-parser/src/document_structures_roundtrip_tests.rs) | 2（文件共 7） | writer→真实 ZIP→Duke parser 的每节几何及 stack 当前内容/descriptor |
| [document-structure-widths.contract.test.mjs](../../packages/office-studio/tests/document-structure-widths.contract.test.mjs) | 6 | 共享案例、实际 Canvas section/cell、stack 当前水合、变化拓扑保留、geometry normalizer/Canvas 和错误边界 |
| [document-structured-workbench.browser.test.mjs](../../packages/office-studio/tests/document-structured-workbench.browser.test.mjs) | 1（文件共 39） | 水合 stack 后窄 Canvas、responsive 历史、真实输入及公开保存重开 |

[共享案例数据](../../tests/fixtures/docs/column-layout-cases.json) 含 8 个固定输入/期望，用于两端数学契约核对；目前只解析数据，未执行任何业务算法。[原生夹具](../../packages/office-studio/tests/fixtures/document-native-structures.mjs) 扩展 stacked rows。上批两条旧宽度预期已按真实语义栏宽与物理 gap 调整，并未用一次语法检查宣称测试通过。

最终静态核对本批 23 文件：11 个 Rust 文件只读 rustfmt 解析、9 个 TS/mjs 文件及 1 段内嵌脚本解析通过；26 个 Rust 模块路径、83 处本地 import、两份本批证据的 39 个相对链接和 3 个固定源码路径均存在。共享 JSON 解析为 8 案例；文本和 `git diff --check` 通过（仅既有 LF/CRLF 提示），错误 0。没有运行测试、类型、构建或产品代码。

未完成或未验收：实际 Word/LibreOffice 的布局表格拆页与溢出、同源多节动态故事宽度、物理 note 续页跨不同宽度、普通 auto 表格的字体/内容固有宽度、原有 Callout 圆角/透明度和 Code 语法/行号显示差异。非等宽节栏/缺省 gap、最后文本片段异宽均衡、两个已知旧 flag 的导出迁移及旧快照打开时的 Rust 水合已由上述续批补生产链路与草稿，仍未验收；writer 尚无逐物理栏分页，取最窄静态栏宽，复杂对象均衡仍需实现。新增全链路草稿、Windows IME/主题/焦点、两渲染后端、真实 Office 重开和大样本性能/内存全部后置。本几何批没有新增可替换 UI；续批分节字段采用 Ant 控件和统一主题。
