# 原生 Excel / Word 文件互操作回归

状态：下列四份样本的真实导入、编辑、导出、Office 打开另存和浏览器重开均通过。
完整 Office 模型、布局、绘图、外部链接及大文件矩阵仍按功能组验收，不能由四份样本替代。

## 读取与写出修复

本批复用生产 Parser / Writer Worker 与 Rust/WASM，不调用第三方转换服务。
固定项目架构和格式来源沿用 [共享统一验证](COMMON-05-07-09-unified-validation-2026-12-01.md)
及 [Office 转换规格](../UNIVER_REFERENCE_RULES.md#8-rustwasm保真与服务边界)。

真实 Excel 16 打开工作台导出的带表格 XLSX 时，发现两个独立拒开原因：

- 只冻结行时，原写出仍声明 `bottomRight` 为活动窗格；现根据实际冻结方向使用 `bottomLeft`、`topRight` 或 `bottomRight`，并把活动单元格放入该窗格。
- 同一范围同时存在工作表和结构化表格的 native AutoFilter。现保留表格的原生筛选归属，完整工作表条件和隐藏状态仍写入指纹保护的项目扩展。独立条件不一致时提供明确导出诊断，保留作者状态，避免输出 Excel 拒开的重叠定义。

实际 Excel 另存后，图表 `graphicFrame` 的内部 extent 会变为零，真实尺寸由 `absoluteAnchor` 承担。
原共享绘图解析把它当无效仿射几何并拒绝整个 XLSX。现仅为直接绝对锚点的零内部尺寸使用其正外层尺寸；
分组子对象仍要求自身有效坐标，不放松缺失/负数/非正锚点的校验。

冻结窗格读取原来就通过 `freezePanes` DTO 实现；本批新增测试按该协议核对。
没有因导出兼容性处理丢弃原筛选、图表或源 XML。

## 实际执行

环境：Windows、Microsoft Excel 16.0 build 20625、Microsoft Word 16.0.20625、Edge/Chromium 158。
Office 通过独立 COM 应用实例打开实际浏览器下载文件；关闭宏与链接更新，读后另存新文件，退出实例并恢复修改过的应用选项。
脚本没有编辑源样本，也没有安装 Office 或更改登录/授权配置。

| 来源 | 浏览器编辑及 Office 校验 | 原生另存后浏览器读取 |
| --- | --- | --- |
| exchange-synthetic-docs.docx | 新增中文标记、原标题/表格文本；Word 确认 1 个表格并另存 DOCX | 通过 |
| exchange-synthetic-sheets.xlsx | A2 中文编辑、D2 `=B2*C2`；Excel 确认 2 个工作表并另存 XLSX | 通过 |
| Apache POI simple.doc | 原 Word 97 文本和新中文标记；转换导出的 DOCX 用 Word 另存 | 通过 |
| Apache POI Simple.xls | 原 BIFF 输入和 A1 中文编辑；转换导出的 XLSX 用 Excel 另存 | 通过 |

对应入口均使用用户可见的 Ant 文件打开和保存按钮。
初始浏览器生产链 8/8：`test-results/unified-office-native-writer-final.log`。
Office 原生打开、数据核对和另存 4/4：`test-results/native-office-roundtrip.json`、`test-results/unified-native-office-current.log`。
Office 另存文件的生产浏览器重开 4/4：`test-results/unified-native-office-reimport-verified.log`。
上述运行使用各次已构建产物；随后的源码修复须按共享记录最终重建，不能把这里的结果自动延用到未来改动。

真实原生 Excel 文件已作为固定回归样本保留，来源、内容和 SHA-256 见
[样本记录](../../tests/fixtures/exchange/README.md)。它包含实际共享字符串、冻结行、表格、图表及零内部尺寸锚点。

新增/关联的原生测试：

- Writer 全库 329/329，含冻结窗格和重复筛选原生 XML 回归：`test-results/unified-writer-native-compat.log`。
- Parser 全库 512/512，含独立工作表/表格条件恢复和实际 Excel 二进制样本：`test-results/unified-parser-native-all-final.log`。
- 公共 IO 模型 195/195，含锚点尺寸、非正输入拒绝及源对象不变：`test-results/unified-common-native-frame.log`。
- Parser / Writer WASM 均重建；日志分别为 `unified-parser-wasm-native-frame.log` 和 `unified-writer-wasm-frame-final.log`。

## 页眉页脚结构范围补充回归

后续完整工作台浏览器发现：页眉 Code 经真实 DOCX 保存重开后变成普通表格。
Writer 已写出正确的原生布局表格、SDT 和属性来源。问题出在 Parser 的 SDT 地址索引：
Duke 的 Header/Footer 聚合块重复引用孩子的源地址，先插入的聚合块遮蔽了实际表格，
SDT `blockIds` 因而指向 `word/header1.xml/story`，前端无法将其归一化为 Code。

源索引现在只由物理段落和表格拥有。新回归对六种页眉页脚分别执行真实 Writer→Parser，
核对 Code 的原生 SDT 指向实际表格，PAGE 缓存段落及 UTF-16 范围均保持。
改前回归明确失败（范围类型为 Header），改后完整 Parser **513/513** 通过：
`test-results/unified-parser-story-address-final.log`。
新版 Parser WASM 已生成（`test-results/unified-parser-wasm-story-address.log`）；
浏览器实际导出重开已观察到 Code、字段子段落和六个已水合 SDT，未映射列表为空。
Docs 的完整交互套件继续单独验收，不以此探针替代整文件结果。

使用上述新版 Parser 的生产包随后完成 **12/12** 文件测试：原八项加四种截断 ZIP/OLE
损坏输入。损坏导入均明确失败，同时保留当前未保存编辑，关闭错误后仍可正常再次导入。
本次生产下载的四份文件再次经真实 Word/Excel 核对另存 **4/4**，返回生产工作台读取
**4/4**，并验证源文件和另存文件 SHA-256 对应本次文件。
报告分别为 `unified-office-production-runtime-final.log`、`unified-native-office-runtime-final.log`、
`unified-native-office-browser-runtime-final.log`。之后的非文本块公开快照与其他 UI 源码变更
仍须最终类型检查和生产构建，不能将这次构建自动当作后续源码的结果。

## 复现命令

先构建匹配的 Parser / Writer WASM 与前端生产包，然后顺序执行：

```powershell
pnpm.cmd exec playwright test --config tests/browser/production-office-io.playwright.config.ts
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File scripts/validation/native-office-roundtrip.ps1
pnpm.cmd exec playwright test --config tests/browser/native-office-roundtrip.playwright.config.ts
```

第二步仅在已安装可调用的 Windows Office 环境运行，脚本结果包含应用版本、源文件和另存文件哈希。
`tests/browser/native-office-roundtrip.spec.ts` 使用该报告列出的真实另存文件，禁止用项目自身再写一次来替代独立 Office 写出。
