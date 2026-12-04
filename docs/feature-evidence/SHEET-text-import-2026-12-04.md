# ONLYOFFICE 文本、CSV 与 XML 数据导入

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

此前独立保留的XML重复节点及新表目标，现由下方[XML批量续接](#xml-data-import-2026-12-04)实现；仍有明确差项和未验收项。DataTab的CSV回调传目标range，XML回调才区分现有范围/新建表；不把新表选项误记成CSV窗口的已确认差异。上游storage分支为注释代码，不统计为生产功能。

## 本地生产链路

[SheetTextImportDialog.vue](../../packages/office-studio/src/components/spreadsheet/SheetTextImportDialog.vue) → [use-sheet-text-import.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-text-import.ts) → [统一命令](../../packages/office-studio/src/api/sheet-text-import-commands.ts) → [导入服务](../../packages/office-studio/src/features/sheet-workbench/sheet-text-import.ts) → 既有textToColumns Worker → [Rust内核](../../crates/office-compute/src/text_to_columns.rs)及[WASM绑定](../../crates/office-compute/src/text_to_columns_wasm.rs) → 既有分列写入、验证、权限和内容历史。

源读取流式解码，保留跨chunk多字节字符；自动识别UTF-8/UTF-16 BOM或使用显式TextDecoder编码。文件字节与UTF-16文本各上限64 MiB；拒绝坏字节、HTTP失败、超预算、超时和取消，关闭/owner变化释放请求、reader和任务。URL遵守浏览器CORS，省略凭据及referrer；没有替用户配置代理。

`recordRows`为既有控制DTO可选字段：缺省保持单元格内分列；文件模式要求一个流，按目标剩余行数限制记录。引号内CR/LF、双限定符转义、空字段/记录保留；末尾换行不产生虚构记录，空文件不清空目标。未闭合引号明确失败，不发布部分行。sep声明覆盖自动识别，显式分隔符优先。自定义分隔符仍限单UTF-16码元；补充平面分隔符及全部编码目录尚未覆盖。

目标按Excel行列上限检查，拒绝超界、相交合并或受spill保护的写入。覆盖统计包含起始格及完整矩形内作者内容，仅确认后可写。保留目标格式；数字识别复用原解析器，长数字和形似公式的文本保持文本。空字段/矩形补白清除对应旧内容。读取、预览不写历史；写入通过commitWorkbook，复验目标权限、内容版本、用户、历史及参数，验证规则拦截非法候选。预览读取一次源文件，确认使用同一文本；改设置使预览失效。

Facade、命令、导出和编辑器注册在[index.ts](../../packages/office-studio/src/index.ts)开放。observer前捕获上下文，异步结果不覆盖更换后的工作簿；保存沿用Workbook模型和XLSX writer，没有第二套数据引擎或撤销栈。

## WASM与性能边界

继续使用协议2/textToColumns域、共享控制DTO serializer、RetainedBuffer输入、宏任务让出和独立输出。新记录模式须在统一阶段重建compute，不能将旧产物按新参数降级运行。

TS/Rust估算同时纳入最大输出记录sentinel。copy_text/copy_fields/copy_rows在分配前复核完整结果预算，失败保留owner可重试。输入复制为非空text一次加offsets一次；输出为非空text一次加fields/rows各一次；2入/3出transferable分开计量，禁止转移linear memory。

主线程源解码、UTF-16打包、结果物化与稀疏覆盖扫描按批让出；读取→预览及Facade读取→写入共享截止时间。单字段数字转换、对象枚举准备、模型克隆与历史仍有同步阶段。文件读取/解码复制未计入WASM boundary数字，不能据此声称端到端零拷贝、总内存或性能达标。大样本/GC/取消延迟均未测量。

## 草稿与验收

- [TS服务、协议、Facade及事务草稿](../../packages/office-studio/tests/sheet-text-import.contract.test.js)：编码/坏字节/跨chunk、URL/预算/取消、地址/访问器、结果shape、预览只读、覆盖/撤销重做、权限/过期拒绝及可释放宿主。
- Rust原生新增3项：多行引号/CRLF/转义/空记录、尾换行/空文件、边界/未闭合引号；WASM新增1项：真实记录输出、预算失败重试及memory.grow后独立结果。
- [工作台草稿](../../tests/browser/sheet-data-toolbar.spec.ts)：Ant Upload、预览、数字设置、公式样式文本及一次历史/撤销。
- [XLSX读写草稿](../../tests/browser/production-office-io.spec.ts)：真实Compute Worker导入→writer→parser重开，检查多行文本、数字及形似公式的文本。

全部未运行。静态检查仅验证语法、引用、来源/文档链接及diff，不代表类型、浏览器、Office或性能通过。不同浏览器编码、CORS故障UI、主题/焦点/IME、结构表计算列/筛选组合、XML链路及其余数据工具继续保留未验收或开发差项。

<a id="text-import-batch-boundaries-2026-12-04"></a>

## 同轮续接：自动识别、开放参数和数据工具互斥（未验收）

核对固定 `OpenDialog.js:581–619` 的 `asc_getCSVDelimiter`→`asc_parseText` 路线后，纠正本地直接按物理行统计标点的自动识别：[sheet-text-import-detection.ts](../../packages/office-studio/src/features/sheet-workbench/sheet-text-import-detection.ts) 对制表符、逗号、分号、冒号、空格分别读取有界逻辑记录，忽略限定符内标点及换行，以列数一致性选候选。没有数据分隔符时保留单列；显式选项/sep声明仍优先。只扫描最多65,536码元、100条非空记录，不生成导入内容；真正字段/记录仍交同一Rust内核。它是本地有界格式猜测，未证明与SDK猜测算法完全一致；歧义文件、超长首条记录及样本后变更仍可由显式设置处理，完整自动识别互操作待验收。

`openTextImportDialog(options)`开放初始文本、分隔/限定、数字与地区设置，宿主归一化后带入Ant表单。预览与导入窗口的文本输入、编码、来源和分隔字段补明确无障碍名称。API文件导入在读取源前校验普通工作表、单格目标、参数和读写权限，读取及提交共用owner检查。observer取消apply时保留原窗口和预览，不误当成成功关闭。

[use-sheet-data-tool-dialogs.ts](../../packages/office-studio/src/components/spreadsheet/use-sheet-data-tool-dialogs.ts) 按工作台实例汇总导入、分列、去重、单变量求解、Solver五个owner，双向阻断竞争的UI/API打开；每个工具只豁免自身。排序/筛选、验证和函数面板也检查这些owner，画布筛选头沿用同一阻断。没有公共全局锁或跨实例互相禁用；没有新增Ribbon根。原代码只让后装配工具检查先装配工具，API反向打开可能使前窗口失效，现移除该次序依赖。

稀疏覆盖计数每4096格让出并复核取消、版本及完整目标权限。命令与OfficeStudio observer上下文的参数签名均避开大文本序列化，以不可变字符串值比较来源；重新检查普通对象、symbol和嵌套range描述符，拒绝运行期间新增访问器，不执行其getter。正文读取在外部assertCurrent返回后再次检查取消，避免回调触发的取消漏过返回边界。

新增4个TS契约草稿覆盖引号/逻辑记录识别、稀疏预览取消、异步参数篡改、读前目标验证及初始窗口参数；工作台新增1个草稿覆盖五工具的20个竞争打开方向、初始设置和关闭无历史。加上此前导入草稿均未运行；注入client补版本注册/查询方法，仅用于候选提交测试，不实现第二CSV解析器。WASM后续核查见[迷你图与数据工具owner](COMMON-11-wasm-performance.md#data-tools-wasm-owner-2026-12-04)。

本轮最终只读静态快照以`d63dfbf`为比较基线，包含期间外部提交和当前工作区：91个TS/JS文件、1787个相对引用零失败；5个Vue的SFC/script/template解析、245个相对引用零失败；12份Markdown、1219个本地路径/锚点及4个上游源路径零失败；63个新增文本文件空白检查和基线diff检查通过。Rust修改已rustfmt。此记录不包含类型检查、测试、构建、WASM生成、dev、浏览器、Office往返或性能实测，新增能力仍为未验收。

<a id="xml-data-import-2026-12-04"></a>

## XML 数据、现有区域/新工作表与统一事务（未验收）

来源续接已清点的 Data→XML，不重新扫描 Univer。固定 web-apps 的 `DataTab.js:278–299` 调用 `asc_ImportXmlStart/End`；`view/ImportFromXmlDialog.js` 默认现有工作表，两个目标选项，新表 destination 为 null。固定 web-comp 中 `public/packages/onlyoffice/9.4.0-develop/sdkjs/cell/sdk-all-min.js:1919–1925` 的 `Pmj/X9i/Omj` 读取文件、转换 output.xlst、取临时工作簿首表并在一次历史事务中粘贴。不能据此声称提供 XML Map/XPath 编辑器。

实际通用转换器位于固定 x2t 的 `core/X2tConverter/src/lib/xlsx.h:394–419` → `XMLReader::Read2`。读取 `core/OOXML/Binary/Sheets/Reader/XMLReader/` 下 `XMLReader2.cpp/XMLMap.cpp/XMLConverter2.cpp/ColumnNameController.cpp/XLSXTableController.cpp`：先取列名和重复节点结构，再展开记录、继承标量/属性，首行表头、忽略空词、生成一张表。`BinaryFileReader::Xml2Xlsx/CXlsxFlat` 是另一条 SpreadsheetML 路径，不混为已实现。

| 本地入口与计数 | 布局/条件 | 命令与链路 |
| --- | --- | --- |
| 新增常驻根 1；新增扩展根/溢出根/上下文根各 0 | Data/tools，classic order 8，grid row 1/column 5；需要可读工作表、单选区及可用宿主 | `sheet.operation.open-xml-import` → Ant 弹窗 |
| 原上游 XML 目标两项、范围输入一项 | 本地默认现有区域；新表时隐藏范围、显示可选名称；保护或图表宿主默认新表 | 新表与数据一次候选提交，不先写空表 |
| 文件/URL/文本三种本地来源，编码选择 | 本地扩展；文件限 XML，URL遵循CORS；读取/预览时控件禁用，取消保留 | `sheet.operation.preview-xml-import` / `sheet.command.import-xml` |

生产模块：[Rust XML parser](../../crates/office-parser/src/xml_data.rs)、[现有解析绑定](../../crates/office-parser/src/wasm_api.rs)、[归一化](../../packages/office-studio/src/parser/workbookNormalizer.ts)、[模型计划与写入](../../packages/office-studio/src/features/sheet-workbench/sheet-xml-import.ts)、[统一命令](../../packages/office-studio/src/api/sheet-xml-import-commands.ts)、[宿主控制](../../packages/office-studio/src/components/spreadsheet/use-sheet-xml-import.ts)及[Ant窗口](../../packages/office-studio/src/components/spreadsheet/SheetXmlImportDialog.vue)。Facade公开 `previewXmlImport/importXml/importXmlFile/openXmlImportDialog`，命令和可释放editor类型从index导出。

现有区域保持目标格式、写入数字/布尔/文本、清空矩形内源空洞；以`=`开头文本不变成公式。拒绝越界、合并冲突、spill违规及不允许的数据验证写入。候选沿既有commitWorkbook执行依赖重算/权限/历史；新表沿planWorksheetInsert处理名称和作用域。预览无历史，覆盖需显式确认，提交再次检查来源、目标、用户、历史代数及版本，observer参数访问器不会被调用。六数据工具（XML、CSV、分列、去重、单变量、Solver）共用互斥；新表切换后的刷新和焦点按原工作簿owner处理。保存使用既有公开快照和XLSX值写出，未创建第二权威引擎。

Rust适配保留列/重复记录/祖先属性继承，并显式区别namespace和路径；独立重复集合按顺序追加，不做笛卡尔积。为避免丢内容，混合文字保留单独列、xmlns声明不当数据列，属性按共享XML树的有序键枚举；这些与上游QName分组、指针集合顺序、父值删除存在适配差异，尚未声称逐样本一致。数字沿项目无损识别，日期/地区货币识别、同名属性与元素的上游列复用、部分空属性节点、SpreadsheetML整工作簿以及XML映射/外部刷新继续待补；后两项不是本次已确认XML弹窗所提供的功能。

输入文件、解码文本及UTF-8源分别受16 MiB限额；共享XML树128深度、262144节点，矩形硬上限250000格且受任务实际预算进一步收缩。解析前估算结构、展开前限制记录槽位、物化前核对文本和DTO预算；预算估计是保守拒绝策略，不是测量堆峰值。同步Rust解析由独立Worker terminate取消/超时；不宣称内核可中途让出。原XML保存在导入来源与内部/公开模型metadata；原生XLSX源XML自定义part尚未接入，不能宣称XML映射来源原生往返。

来源、AGPL条款与修改见[NOTICE](../../third_party/onlyoffice-xml-data/NOTICE)、[LICENSE](../../third_party/onlyoffice-xml-data/LICENSE)、[ATTRIBUTION](../../third_party/onlyoffice-xml-data/ATTRIBUTION)，Rust保留上游完整头部，现有工作台开源声明同步展示XML来源。依赖仅为项目现有std/serde/quick-xml/office-io-common/office-wasm-bridge、Vue/antdv-next，无SDK/C++运行时。

草稿：[Rust六项](../../crates/office-parser/src/xml_data_tests.rs)覆盖类型、嵌套/独立重复、namespace/混合文本、UTF-16、失败预算及真实XLSX往返；[WASM新增一项](../../crates/office-parser/src/wasm_api_tests.rs)覆盖输出预算拒绝后恢复和复制计数；[TS六项](../../packages/office-studio/tests/sheet-xml-import.contract.test.js)覆盖模型、边界、参数、单次新表候选及取消/权限/来源篡改；[浏览器新增两项](../../tests/browser/sheet-data-toolbar.spec.ts)覆盖真实Worker/UI新表和Facade保存重开，既有工具互斥草稿扩为六工具30个方向。全部未运行，仍需类型、浏览器、主题/IME/焦点、Office样本及性能统一验收。
