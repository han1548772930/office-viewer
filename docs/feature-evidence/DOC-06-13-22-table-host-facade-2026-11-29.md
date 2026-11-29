# DOC-06 / DOC-13/14/16/17 / DOC-22 表格跨内容区与结构后代

状态：**未验收**。2026-11-29 第十三批实现续接。未运行测试、类型检查、前端构建、Cargo/WASM、dev、浏览器、Office 或性能基准。新增草稿不是通过记录，完整 Sheets / Docs / Pro 目标继续推进。

## 固定来源与入口

固定 OSS 为 `E:/rust_test/univer` v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。本次沿用 [DOC-06 清点](DOC-06-enhanced-tables.md)、[高级结构清点](DOC-13-14-16-17-structured-blocks.md) 和 [DOC-22 原生表格](DOC-22-native-tables.md)，没有新增或重复统计 Ribbon 根。

| 目录 | 已核实来源 | 本批关系 |
| --- | --- | --- |
| OSS 插表 | `packages/docs-ui/src/commands/commands/table/doc-table-create.command.ts`、`doc-table-insert.command.ts` | UI 命令通过当前选区、segment 和真实 mutation 进入历史；本地仍复用统一编辑服务 |
| Pro 文档 Facade | `.research.local/univer-1.6.0/packages/docs-table/lib/types/facade/f-document.d.ts` | 查询支持正文与 header/footer segment，getTableAtSelection 返回真实所属表 |
| Pro 插表参数 | 同包 `common/insert-table.d.ts` 的 `IDocsTableInsertOptions` | `segmentId` 省略默认正文；offset 优先，selection/documentEnd/offset 保留；一次提交 values、geometry 与 metadata |
| Pro 表/格 Facade | 同包 `facade/f-document-table.d.ts`、`f-document-table-cell.d.ts`、`types.d.ts` | `_segmentId`、同步命令返回 boolean、批量行列 count、稳定格句柄及带 segment 的文字范围 |

这里只静态读取固定发布类型和已有源码，没有执行、安装商业 SDK。已有分类仍是正文 Insert 根 1（Pro 替换同根）、上下文根 17（Style/Layout/Data/Options = 5/6/2/4）；本批新增根 0。完整常驻、扩展、overflow 与上下文计数见原清点，不能用本批测试数量证明功能覆盖。

## 候选实现

- [document-table-scope.ts](../../packages/office-studio/src/api/document-table-scope.ts) 在 API 边界解析公开 segment 到 typed canonical host，经现有 `getSegmentModel` 核对 view 权限。同宿主、同 revision 的有效块输入选区可复用；其他宿主、失效选区或旧字符串 story bridge 不供应坐标。无真实文字定位点仍明确拒绝。
- [document-tables.ts](../../packages/office-studio/src/api/document-tables.ts) 的 getTables/find/getTableAtSelection、源数据、文字/范围、列宽和全部原有 mutation 使用同一 scoped model。每个表/格句柄保留 segment，执行携带复制的 typed host，选择进入已有输入会话；foreign caret 不改变目标。正文、页眉页脚、脚注尾注、活动 noteDecoration 共用这一引擎，不为每类维护业务副本。
- 句柄按 live model identity、revision、history generation、user identity 缓存 scope；新快照重新解析并拒绝原 canonical owner 改变。读取完整表/后代前检查现有 block/ancestor/section/host view ACL，未引入与编辑规则不一致的第二套 cell entity ACL。返回 source、metadata 和格定位均 detached。
- Facade 插表显式填入实际 `segmentId`（省略则空串正文）及宿主，避免辅助 caret 或额外 DTO 字段把它转向其他内容区。工作台 flat create 保留当前输入宿主的原 UI 行为，区别来自入口契约。插入和查询 DTO、样式/边框/行属性以及批量命令在读取、spread 前使用共享 descriptor guard，拒绝 getter、symbols、非有限数据、空洞、循环与超预算，不执行用户 accessor。
- [table-insertion.ts](../../packages/office-studio/src/features/document/commands/table-insertion.ts) 不再对已由边界解析的非空 segment 一概拒绝；纯领域层仍不自行解释公开 segment 字符串，非 scoped 请求明确拒绝。
- [table-mutations.ts](../../packages/office-studio/src/features/document/commands/table-mutations.ts) 的完整后代遍历复用 `visitDocumentBlocks`，覆盖 quote/callout/code/columns、nested tables 和 native continuation。批量替换、删除、移动自身检测、字段投影、权限、锁、对齐与粘贴目的格式由同一真实树取值。排序文本只收实际文字叶；新行继承真实段落格式；内部对象不会因表面文本相同被漏判为 no-op。
- [document-block-host.ts](../../packages/office-studio/src/features/document/services/document-block-host.ts) 的 ID 所有权、控件与批注资源过滤改用相同 visitor。scope 读取所属节 effective page 几何；全篇作者 watermark 从局部模型隔离，避免编辑页眉表格时将全文 section 规则错当本地悬空节。提交仍仅合回原宿主内容及既有资源，不覆盖全篇作者配置或纸张设置。

共享接口由主任务接入 [document-table-command-host.ts](../../packages/office-studio/src/api/document-table-command-host.ts)、[office-studio.ts](../../packages/office-studio/src/api/office-studio.ts) 和 [facade.ts](../../packages/office-studio/src/api/facade.ts)：insert/create 公开 segment 解析、command/selection host 冲突拒绝、flat/wrapped options、Before 前后 DTO/owner/revision/history/input/user/active/host 守卫，全部现有表格 mutation 共用，Facade insertTableFromData 在 spread 前预检。共享自有草稿由主任务记录，不重复计入下表。

计算仍在现有 TypeScript 模型/命令域；本批没有新增 Worker/WASM 协议或第二个权威表格引擎，没有声称性能优化或零拷贝。新增加的完整树与 ACL 遍历尚须真实大样本测量，重操作迁移目标不变。

## 草稿与只读检查

| 新增草稿 | 声明 | 展开 | 未运行覆盖 |
| --- | ---: | ---: | --- |
| [document-table-host-facade.contract.test.mjs](../../packages/office-studio/tests/document-table-host-facade.contract.test.mjs) | 20 | 55 | 14 宿主批量插删/移动一次历史与 stable cell ID；scoped range/选表；6 story 数字排序/样式/merge/public save reopen；结构锁/字段/权限原子拒绝；作者、foreign ID、linked owner、getter、Before 参数/host/input、所属节几何、nested image no-op 和新行格式 |
| [document-table-workbench.browser.test.mjs](../../packages/office-studio/tests/document-table-workbench.browser.test.mjs) 本批增量 | 1 | 12 | 6 story × light/classic、dark/grid；真实 Canvas 选区、Ant 右键批量删除、焦点、一次历史、undo/redo、公开保存重开与正文隔离 |
| [document_table_roundtrip_tests.rs](../../crates/office-parser/src/document_table_roundtrip_tests.rs) 本批增量 | 3 | 3 | 真实 DOCX writer → 唯一 Duke parser 的14辅助表格、稳定源ID/尺寸/列提示；外部 header 文本和几何修改只影响原宿主 |
| 合计 | **24** | **70** | **运行 0** |

浏览器文件整体从 HEAD 的 14 声明 / 30 展开增加为 15 / 42；原 14 / 30 不重复累计。其 fixture 保存现在明确经过公开 `save()` 后以领域 model 返回供旧断言使用，避免把公开 snapshot 当领域 blocks；未据此宣称旧草稿已通过。本批 Docs 自有草稿承接此前 226 / 287，累计 250 / 357，实际运行仍 0；不含主任务共享表格守卫草稿。

只读检查：`.research.local/docs-table13-readonly-audit.mjs` 读取 7 个本批 TS/mjs 文件及内嵌浏览器 fixture 与 HEAD 基线，合计 10 个 script、111 个相对/项目引用、四份证据的 113 个本地链接；TS parser `parseDiagnostics=[]`，引用、链接和固定来源路径存在，新增测试声明/展开按 AST 计数。Rust 文件通过 `rustfmt --edition 2024 --emit stdout --config skip_children=true` 只读解析；`git diff --check` 无差异错误。这些均未执行产品、测试或编译，不能当类型或行为验收。

## 尚未完成与未核实

- 辅助表格路径已形成候选链路，14 宿主的运行行为、公有快照重开身份、linked alias、第三方文件、Windows IME/焦点、主题弹层及 Canvas2D/WebGPU 实际操作均未验收。
- 所属节纸张几何与局部 auto-width 已接；脚注指定/继承分栏、尾注实际放置节和共享 decoration 多节宽度、结构嵌套容器/栏 padding 的 auto-width 与真实布局一致性尚需完整对齐和样本，不能以本批 page scope 覆盖声明完整排版。
- 本批原生草稿验证目标为当前项目写出/单次 Duke 重开与外部 XML 修改；独立 Word/LibreOffice、连续多轮编辑/Office 重分页、跨 story 的复杂 SDT/字段/批注/编号/粘贴组合仍未完成。原 DOC-22 irregular grids、tracked revisions 等缺口不被本批替代。
- 作者水印第十二批的物理页续段/空白/部分结构投影等限制保持原证据，不在本批重复设计替代方案。
- 无主线程长任务、首屏/滚动/缩放、传输字节或峰值内存实测。大型复杂表格的 Worker/Rust/WASM 迁移和可复现基准仍待完成，当前保持未验收。

本证据只记录本批真实生产改动和待运行草稿。中央功能/工具栏总清单由主任务统一维护。

第十四批继续完成名义几何缺项，见[内容宿主与嵌套表格宽度](DOC-06-13-22-content-width-2026-11-29.md)：新增 13 声明 / 32 展开草稿，运行 0；前批计数保持历史冻结值，不重复累计。
