# DOC-06 / DOC-13/14/16/17 / DOC-22 内容宿主与嵌套表格宽度

2026-11-29 第十四批续接，[前批表格内容区闭环](DOC-06-13-22-table-host-facade-2026-11-29.md) 已冻结。本批为候选实现，**未验收**；所有测试、类型检查、前端/Rust/WASM 构建、dev、浏览器、Office 和性能仍统一后置。

## 来源、契约与模块

固定 Univer v1.6.0 为 `E:/rust_test/univer`，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。`packages/docs-ui/src/commands/commands/table/doc-table-create.command.ts:222` 以当前 glyph 所在 page 的纸宽减边距生成 OSS 表格；`packages/engine-render/src/components/docs/layout/model/section.ts:61` 的 `_fitColumnProperties` 保持声明栏宽、先压缩间距、必要时缩放栏宽。[既有表格清点](DOC-06-enhanced-tables.md) 的 OSS Insert 根 1、Pro 替换同根和上下文 17 根不变，本批新增根 0。

本地对嵌套表、结构容器和 notes 已有真实模型，不能继续把其默认宽度一律设为整页。同步 Facade 与无 renderer 命令需要确定的名义宽度；物理分页仍由现有 Canvas layout 负责。共享源在不同页/节有不同宽度时，本批明确使用最窄消费区作为名义基准，避免一次内容命令把同一源固定成无法容纳于另一消费区的宽度。此策略和实际页片段宽度分开，不把名义值说成完整字体测量结果。

| 归属 | 生产改动 |
| --- | --- |
| [document-structural-geometry.ts](../../packages/office-studio/src/features/document/model/document-structural-geometry.ts) | 将现有 decorated inset、column metrics、minimum-constrained/responsive 栏宽算法下沉为纯模型几何；[原 layout 路径](../../packages/office-studio/src/features/document/layout/document-structural-layout.ts) 保持 re-export，Canvas 和命令复用同一实现 |
| [document-content-geometry.ts](../../packages/office-studio/src/features/document/services/document-content-geometry.ts) | 按真实 host/section/reference/ancestor 取宽；正文取 fitted 最窄栏，story 追踪独立/链接源的所有消费节，footnote 区分继承栏宽与显式等宽栏数、节覆盖，endnote 追踪 docEnd/sectEnd/suppress 的实际放置节，decoration 取各节页内容宽最小值 |
| [document-block-host.ts](../../packages/office-studio/src/features/document/services/document-block-host.ts) | scope 记录 transient `documentEditingContentGeometry` 与限制消费节纸张几何；ACL 原引用/宿主身份继续独立。提交只合回原内容/资源，几何派生记录不进入公开 snapshot 或内部持久模型 |
| [table-mutations.ts](../../packages/office-studio/src/features/document/commands/table-mutations.ts)、[table-insertion.ts](../../packages/office-studio/src/features/document/commands/table-insertion.ts) | 表格名义列宽、resize/style 与 create 默认宽度共用真实祖先路径，逐层扣除表格合并格宽/边距、quote/callout/code padding/gutter、独立栏分配/间距/双边 padding；宽度最少 1px，保留显式用户尺寸 |
| [DocumentWorkbench.vue](../../packages/office-studio/src/components/DocumentWorkbench.vue) | 插表弹窗不再先把默认 width 覆盖为完整 page.content.width；原 Ant Form/Modal、显式宽度和单次 create 命令保持，默认交由同一领域 planner 处理 |
| [document-note-references.ts](../../packages/office-studio/src/features/document/notes/document-note-references.ts)、[document-note-numbering.ts](../../packages/office-studio/src/features/document/notes/document-note-numbering.ts)、[document-note-content.ts](../../packages/office-studio/src/features/document/notes/document-note-content.ts) | 引用、编号和内容校验原来只递归 table，现复用完整结构树。结构内的 note 引用取得真实 source/section 与顺序；新增 note 的嵌套引用、页/栏/节 break 及预算校验覆盖后代。历史来源的嵌套 note 可读取/定位，不据此开放新增嵌套注释 |
| [docx_section_geometry.rs](../../crates/office-writer/src/docx_section_geometry.rs) | native 名义计划收 linked story 每个真实消费节中的 note 引用，按唯一 kind/id/section 有界展开已有 nested note 归属；endnote 改用目标节 fitted 最窄栏，与当前 Canvas endnote 共用节流一致。source/model 不被该计划改写 |

本批没有新增 Worker/WASM 控制协议。算法仍属现有领域/布局服务；纯几何共享避免另一份分配规则，不等于大型布局迁移或性能达标。字体内容驱动的 `layout:'auto'` 仍使用原 intrinsic/layout kernel；这里记录名义父宽，不能替代实际 glyph/对象测量。

## 草稿与静态记录

[table-host-width-cases.json](../../tests/fixtures/docs/table-host-width-cases.json) 共 11 个固定数据案例，由 TypeScript 和 Rust 直接读取同一文件：不等宽正文栏、脚注继承/显式三栏/显式等数不继承不等宽/节覆盖、尾注文末与节末抑制推迟/末节最终收束、共享页眉、共享 decoration、链接页眉中的脚注引用。

| 新增草稿 | 声明 | 展开 | 计划行为 |
| --- | ---: | ---: | --- |
| [document-table-content-geometry.contract.test.mjs](../../packages/office-studio/tests/document-table-content-geometry.contract.test.mjs) | 9 | 25 | 共用11案例，经 host/Facade/command 查询；真实 measurement/physical layout 的混合祖先；responsive 最小宽；单次 resize/history；结构引用编号；派生几何不持久化；实际 note 插表片段；legacy nested note 来源；非法结构内 note 内容拒绝 |
| [document-table-workbench.browser.test.mjs](../../packages/office-studio/tests/document-table-workbench.browser.test.mjs) 本批增量 | 1 | 4 | 脚注3栏、尾注目标2栏 × light/classic、dark/grid；真实 Ant 插表对话框在单元格内插入，source/Canvas fragment 宽度、正文隔离、一次历史、undo/redo、焦点 |
| [docx_section_columns_tests.rs](../../crates/office-writer/src/docx_section_columns_tests.rs) 本批增量 | 2 | 2 | 同一11数据案例的真实 native Plan；已有 nested note 来源向其真实引用节传播 |
| [docx_structure_width_tests.rs](../../crates/office-writer/src/docx_structure_width_tests.rs) 本批增量 | 1 | 1 | 尾注结构在实际目标栏的原生投影，真实 DOCX 写出检查 endnotes 表 grid 与 document 栏定义 |
| 合计 | **13** | **32** | **运行 0** |

浏览器文件整体为 16 声明 / 46 展开；前批冻结的 15 / 42 不重复累计。本批 Docs 自有草稿累计为 263 声明 / 389 展开（承接前批 250 / 357）；运行仍 0，主任务共享草稿单独计数。

只读 `.research.local/docs-table14-readonly-audit.mjs`：12 文件、13 scripts（含内嵌浏览器 fixture）、1 Vue template、1 CSS style、265 个相对/项目引用、18 个证据本地链接、11 个 JSON 数据案例，以及 3 个 Rust 文件的 rustfmt stdout 解析；语法、引用、链接与固定来源路径错误 `[]`。测试数量为 AST 声明/数据展开计数，不导入或运行产品/测试。`git diff --check` 无差异错误。这些不替代类型、Rust 编译或行为验证。

## 继续完成的缺口

- 上述名义宽度和单次命令链已落生产代码，所有真实功能仍未验收。实际 Windows IME/焦点、明暗主题弹层、Canvas2D/WebGPU、公开保存/重开、第三方 Word/LibreOffice 与独立 Office 往返均后置。
- 动态物理页、浮动图环绕和内容驱动 auto 表格可能产生更宽、换行或跨栏片段；本批仅明确共享源的保守名义宽度与实际 layout 的职责。复杂 auto 父表的无 renderer Facade 宽度、resize 后冻结实际 measured widths 和用户指定溢出宽度的 Office 效果仍需完整样本验收，不能把名义计划冒称测量结果。
- note 跨节续页、同页连续多节、独立分节栏不等宽与重复 header 中引用的跨页出现次数仍需浏览器/Office 样本；静态 source 消费节不证明物理 reference 页已经正确。
- 新的结构递归与宿主引用计划尚无峰值内存、复制字节、主线程长任务或大文档基准。布局计算 Worker/Rust/WASM 迁移及相同数据集前后测量目标保持，不宣称已优化。
- 前批作者水印物理页原生投影、原生不规则表格/修订等未完成项保持原证据。本批不替代其实现或验收。

中央功能、工具栏和总验收清单由主任务统一维护；本批冻结不代表完整工作台目标完成。
