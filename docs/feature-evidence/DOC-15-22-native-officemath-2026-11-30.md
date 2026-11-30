# DOC-15 / DOC-22 公式排版与原生 OfficeMath

2026-11-30 续接。固定 Univer v1.6.0 基线为 `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。本次没有增加常驻 Ribbon、上下文 Ribbon 或模板项。公式仍使用现有插入、编辑、删除和转文本命令，已有 11 类 / 71 个模板沿原清点。固定发布包的 `docs-latex/lib/types/common/type.d.ts`、`facade/f-document-latex.d.ts` 与 `services/ratex-render.service.d.ts` 确认公开配置为 inline、范围 ID 与可编辑源文本分离，渲染服务提供有缓存的显示列表。本项目原有 block 模式及 Office 文件能力继续独立记录。[已有入口清点](DOC-15-latex-templates-ribbon.md)

- MathJax 4.1.3 的本地公式结果加入有主人的布局缓存，同一排版使用的向量与语法错误均计入预算并保留到后续分页 pass。公式数超过 512 时，合法的错误展示仍可收敛。用户更换文档或输入上下文后，早期请求终止或因版本失效而拒绝发布。Canvas 与打印继续使用同一公式向量及纹理实现。未测量跨 Worker 字节与布局耗时。
- DOCX 导出在已有 detached 候选上通过公式 Worker 重新取得当前 MathML，扫描正文、表格和保存中的辅助故事区。Rust writer 写出可编辑的 `m:oMath` 或 `m:oMathPara`，包含分式、根式、上下标、极限、定界符、矩阵、文本和若干样式。精确 TeX 通过有指纹的 ignorable XML 保留原空白与换行，Office 改变公式后以当前原生节点还原源文本。无可映射的 MathML 仍走原有带诊断的内容控件回退。
- DOCX 导入复用现有 ZIP 投影与唯一 Duke 读取。原生公式替换为 U+FFFC 后沿现有 UTF-16 地址、字段、注释和书签路径归一为可编辑公式，原生 XML 以版本化元数据保存。内部快照的公式自定义范围扩展保留原生来源，更新源文本移除旧的公式来源绑定。文件源标签与公开 inline 配置分离。

修改范围包括 `office-io-common/src/document_math_source.rs`、`office-parser/src/document_math.rs` 与 `document_shapes.rs` 的共用原生对象投影、`office-writer/src/docx_math.rs` 与 `docx.rs` 的公式 run 分支、Docs LaTeX 工作区及导出候选、公开范围和读入偏移投影。增量接口限内部 `documentMathRef`、公式范围上的 `officeStudio.latexNative` 和 detached 公式准备上下文。

新增 1 条共享 Rust 来源契约、3 条真实 DOCX Rust 往返草稿、2 条 Worker 契约草稿，另更新 1 条已有 detached 导出草稿。当前进行只读语法与 diff 检查。DOC-15 / DOC-22 仍为未验收。

复杂原生 math 样式、少数 MathML 节点与非标准原生结构、第三方编辑器保存后原 TeX 注解的保留、Word 与独立读写器样本、主题与输入法、两渲染后端和大文档性能均需要后续验收。
## 带标签矩阵、对齐公式和部件公式

MathJax `mlabeledtr` 的标签写入实际 OfficeMath 矩阵的指定侧列，普通行保留空标签槽。`mpadded` 中的水平和垂直虚框分别保存 `zeroAsc/zeroDesc` 与 `zeroWid`。当前原生 `eqArr` 的运算符对齐点重建为 `aligned` 的实际列，部分边框和斜线通过 MathJax 的 `enclose` 或取消线显示。未改变的原生公式继续保留 OfficeMath 来源。模型和写出分别回读锁定 MathJax 4.1.3 和 Word Open XML 规格。[写出](../../crates/office-writer/src/docx_math.rs) · [读取](../../crates/office-parser/src/document_math.rs) · [Word 对齐属性](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.math.alignment?view=openxml-3.0.1) · [Word 虚框属性](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.math.phantomproperties?view=openxml-3.0.1)

Word 部件库的公式复用正文的原生 OfficeMath 标记和原子水合。作者部件导出准备包括其文字块中的公式，嵌套库部件中的图片关系指向实际 Word 媒体路径。新增两条原生公式草稿，部件草稿补公式和图片，Rust 语法格式及定向 diff 检查通过。运行、真实 Word 二次编辑、复杂标签位置和独立虚框组合仍未验收。[原生公式草稿](../../crates/office-parser/src/document_math_roundtrip_tests.rs) · [部件往返草稿](../../crates/office-parser/src/document_glossary_roundtrip_tests.rs) · [部件证据](DOC-11-22-native-glossary-2026-11-30.md)
