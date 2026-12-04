# 2026-12-04 共享样式目录与菜单扩展

固定参考为 Univer v1.6.0，commit `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。本批先实现，测试/类型/构建/浏览器后置。

| 对照入口 | 固定来源与语义 | 本地链路 |
| --- | --- | --- |
| `FWorkbook.addStyles/removeStyles`（2） | `packages/sheets/src/facade/f-workbook.ts:1118/1161`、`core/src/sheets/styles.ts`：整体覆盖样式对象，忽略 nullish 条目；删除目录项但保留引用，重加同 ID 恢复 | [sheet-style-catalog-commands.ts](../../packages/office-studio/src/api/sheet-style-catalog-commands.ts) 两命令，经 Facade / 命令观察者身份守卫 / 所有 default、axis、cell、merge consumer 权限 / 一次历史提交；保作者引用，重算派生格式 |
| 菜单 builder（`createMenu/createSubmenu`，`appendTo/addSubmenu/addSeparator`） | `packages/ui/src/facade/f-univer.ts:522`、`f-menu-builder.ts`：路径 string 以 `|` 切分，嵌套菜单分组、order/gridLayout、字符串命令或回调 | [menu-facade.ts](../../packages/office-studio/src/api/menu-facade.ts) 与 [workbench-menu-registry.ts](../../packages/office-studio/src/platform/ribbon/workbench-menu-registry.ts)，挂到两工作台已有 Ribbon classic/grid/simple/collapsed、溢出和搜索、Sheets/Docs 画布右键菜单 |
| `updateMenuConfig/setRibbonType/setUIVisible/isUIVisible/registerComponent/getURL/setCurrent`（7） | `f-univer.ts:530/561/567/578/583/591`、`ui/src/services/menu/menu.ts:146`、`parts/parts.service.ts:26` | 每个 Studio 一个响应式 registry；替换控件仍为 Antdv Next；配置可变更当前菜单、标签和组的标题/顺序/显隐/禁用；组件有注册 owner，旧 dispose 不删除新注册 |

样式目录缺失 ID 按固定 `Styles.get` 派生无样式属性，不抹掉作者绑定；已有“设置默认样式”入口仍显式拒绝首次赋值未知 ID。跨簿图表导入将已删除来源样式投影为空对象并重映射碰撞 ID，避免误用目标簿同名样式。原生 Office 样式目录保真与真实重开未验收。

菜单 action 经 `ui.operation.invoke-facade-menu` 和现有命令总线执行，BeforeCommand 可取消；修改单位、参数、内容版本、用户或 registry 时拒绝旧调用。对任意子级重新核对父项 disabled/hidden；菜单是 UI 配置，不写文档内容历史。公开组件适配为 Vue Component，不引入 React 或商业 SDK。来源 JSX 内部实现不直接复制。

当前显隐接到了工作台 global/unit、header/header-menu、toolbar、content、footer 与 Docs left-sidebar。自定义 UIPart 挂载、`getShortcut/FShortcut`、`openSidebar/openDialog/getComponentManager/showMessage/addFonts` 尚未闭环；其余 part 的真实挂载与所有插件位置、嵌套配置覆盖仍需继续。不能把 API 签名或局部 menu 路径当作整组完成。

常驻 Ribbon 根增量 0。新增动态入口由插件注册数量决定，不能作为固定产品根计数；builder 方法、菜单叶子、挂载位置和回调分别统计。Sheets 数据查询/合并查询 10 个方法、自定义元数据 12 个方法及 4 个命令在 [SHEET-02](SHEET-02-selection-editing.md#sheet-custom-metadata-2026-12-04) 单列，不重复计数。

草稿：[样式目录](../../packages/office-studio/tests/sheet-default-style.contract.test.js) 新增 5 条，[菜单](../../packages/office-studio/tests/workbench-menu-facade.contract.test.js) 新增 6 条，均未运行。只读 TypeScript parser、Vue 模板语法和相对引用检查可执行，结果不等于类型/行为验收。真实主题、输入法/焦点、权限重入、内容撤销重做/保存重开、完整插件/UI 与性能均未验收。

同批继续接入 [Docs 文档属性与水平线](DOC-document-properties-rule-api-2026-12-04.md)及[公开结构文本替换](DOC-public-text-api-2026-12-04.md)，复用正文范围 / 结构坐标 / 权限和内容历史；公开 API 目标不抢交互光标。后续源码修正和合同草稿不被 2026-12-03 的历史测试结果覆盖。Canvas 视觉与动画另见[用户反馈专题](SHEET-02-canvas-visual-animation-2026-12-04.md)。
