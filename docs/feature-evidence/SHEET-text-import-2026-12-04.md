# ONLYOFFICE 文本与 CSV 数据导入

2026-12-04，状态：**已实现未验收**。续接既有[分列链路](SHEET-02-selection-editing.md#sheet-text-to-columns-onlyoffice-2026-12-04)，本批补将外部记录写入当前工作表。所有运行检查后置，未生成新 WASM、未启动 dev。

## 来源与入口清点

固定 `web-apps@f79972a400c3a696490094961772d1f86fac1b82`：`apps/spreadsheeteditor/main/app/controller/DataTab.js:226–299` 的 `onDataFromText/onDataFromTextCallback/onDataFromXMLCallback`；`view/DataTab.js:352–364` 文件、URL、XML 菜单；`apps/common/main/lib/view/OpenDialog.js` 的 Data 模式、编码、分隔/数字设置和目标区域。外部数据与目标范围一起传给 `asc_TextToColumns`，仅分割现有一列不能代替。

固定 `onlyoffice-x2t-wasm@17bd0351dd86be42e98382086938e18969a4e7ab`：`core/OOXML/Binary/Sheets/Reader/CSVReader.cpp:284–435`，`CSVReader::Impl::Read` 的 sep 声明、引号内换行、CRLF 合并和字段/记录边界。按照这些语义扩展本项目既有 Rust 状态机；未复制 C++ 文件、Backbone UI 或 SDK 运行时。原来源许可证及附带条款见[来源总表](../ONLYOFFICE_REFERENCE_AND_PERFORMANCE.md)。依赖仅使用已有 Rust std/serde/office-wasm-bridge、Worker 客户端、数字输入服务、Vue 和 antdv-next，没有新增第三方依赖。

| 分类 | 本批入口及位置 | 状态/生产映射 |
| --- | --- | --- |
| 常驻根 | Data / 数据组，classic order 7；grid 第2行第4列，1个“从文本/CSV 导入” | `sheet.operation.open-text-import`；普通工作表、可读写选区、非输入/忙碌状态可用 |
| 扩展/独立溢出/上下文根 | 各新增0 | 通过现有schema配置显隐、次序和折叠；窄屏复用同一根 |
| 对话框来源 | 文件、URL、文本3种；不是3个Ribbon根 | Upload本地读取；HTTP(S) URL；文本交给同一Worker |
| 对话框字段 | 编码、目标单元格、自动分隔、6种分隔符、3种限定符、连续分隔合并、数字识别及小数/分组符 | Ant Form/FormItem/Input/TextArea/Select/Checkbox/Upload；预览/导入/取消共用owner |
| API | `FRange.previewTextImport/importText/importTextFile/openTextImportDialog` | 权限、版本、命令、历史一致；importTextFile接Blob或URL |
| 命令 | open/preview为operation，apply为`sheet.command.import-text` | 预览不写文档；导入一次内容事务；注册可释放，编辑器按实例/unit栈隔离 |

XML映射/重复节点及新表目标仍为独立待实现行为，不用本批CSV入口冒充上游全部导入菜单。上游storage分支为注释代码，不统计为生产功能。

## 本地生产链路

[SheetTextImportDialog.vue](../../packages/office-studio/src/components/spreadsheet/SheetTextImportDialog.vue) → [use-sheet-text-import.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-text-import.ts) → [统一命令](../../packages/office-studio/src/api/sheet-text-import-commands.ts) → [导入服务](../../packages/office-studio/src/features/sheet-workbench/sheet-text-import.ts) → 既有textToColumns Worker → [Rust内核](../../crates/office-compute/src/text_to_columns.rs)及[WASM绑定](../../crates/office-compute/src/text_to_columns_wasm.rs) → 既有分列写入、验证、权限和内容历史。

源读取流式解码，保留跨chunk多字节字符；自动识别UTF-8/UTF-16 BOM或使用显式TextDecoder编码。文件字节与UTF-16文本各上限64 MiB；拒绝坏字节、HTTP失败、超预算、超时和取消，关闭/owner变化释放请求、reader和任务。URL遵守浏览器CORS，省略凭据及referrer；没有替用户配置代理。

`recordRows`为既有控制DTO可选字段：缺省保持单元格内分列；文件模式要求一个流，按目标剩余行数限制记录。引号内CR/LF、双限定符转义、空字段/记录保留；末尾换行不产生虚构记录，空文件不清空目标。未闭合引号明确失败，不发布部分行。sep声明覆盖自动识别，显式分隔符优先。自定义分隔符仍限单UTF-16码元；补充平面分隔符及全部编码目录尚未覆盖。

目标按Excel行列上限检查，拒绝超界、相交合并或受spill保护的写入。覆盖统计包含起始格及完整矩形内作者内容，仅确认后可写。保留目标格式；数字识别复用原解析器，长数字和形似公式的文本保持文本。空字段/矩形补白清除对应旧内容。读取、预览不写历史；写入通过commitWorkbook，复验目标权限、内容版本、用户、历史及参数，验证规则拦截非法候选。预览读取一次源文件，确认使用同一文本；改设置使预览失效。

Facade、命令、导出和编辑器注册在[index.ts](../../packages/office-studio/src/index.ts)开放。observer前捕获上下文，异步结果不覆盖更换后的工作簿；保存沿用Workbook模型和XLSX writer，没有第二套数据引擎或撤销栈。

## WASM与性能边界

继续使用协议2/textToColumns域、共享控制DTO serializer、RetainedBuffer输入、宏任务让出和独立输出。新记录模式须在统一阶段重建compute，不能将旧产物按新参数降级运行。

TS/Rust估算同时纳入最大输出记录sentinel。copy_text/copy_fields/copy_rows在分配前复核完整结果预算，失败保留owner可重试。输入复制为非空text一次加offsets一次；输出为非空text一次加fields/rows各一次；2入/3出transferable分开计量，禁止转移linear memory。

主线程源解码、UTF-16打包、结果物化按批让出；读取→预览及Facade读取→写入共享截止时间。数字转换、覆盖扫描、模型克隆、历史及原observer签名仍有同步阶段。文件读取/解码复制未计入WASM boundary数字，不能据此声称端到端零拷贝、总内存或性能达标。大样本/GC/取消延迟均未测量。

## 草稿与验收

- [TS服务、协议、Facade及事务草稿](../../packages/office-studio/tests/sheet-text-import.contract.test.js)：编码/坏字节/跨chunk、URL/预算/取消、地址/访问器、结果shape、预览只读、覆盖/撤销重做、权限/过期拒绝及可释放宿主。
- Rust原生新增3项：多行引号/CRLF/转义/空记录、尾换行/空文件、边界/未闭合引号；WASM新增1项：真实记录输出、预算失败重试及memory.grow后独立结果。
- [工作台草稿](../../tests/browser/sheet-data-toolbar.spec.ts)：Ant Upload、预览、数字设置、公式样式文本及一次历史/撤销。
- [XLSX读写草稿](../../tests/browser/production-office-io.spec.ts)：真实Compute Worker导入→writer→parser重开，检查多行文本、数字及形似公式的文本。

全部未运行。静态检查仅验证语法、引用、来源/文档链接及diff，不代表类型、浏览器、Office或性能通过。不同浏览器编码、CORS故障UI、主题/焦点/IME、结构表计算列/筛选组合、XML链路及其余数据工具继续保留未验收或开发差项。
