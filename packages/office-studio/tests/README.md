# Office Studio 测试

本目录统一由 Vitest 注册和执行测试。现有 JavaScript 使用 ESM 的 `.js` 后缀；需要类型的新增测试可使用 `.ts`，不再使用 `.mjs`。工作区已设置 `"type": "module"`。测试与生命周期钩子从 `vitest` 导入，浏览器自动化可继续使用 Playwright 的浏览器和定位器 API。

| 类型 | 命名 | 根目录执行命令 | 配置 |
| --- | --- | --- | --- |
| 单元、模型及协议契约 | `*.test.js` / `*.test.ts`，契约保留 `.contract.test` | `pnpm test:unit`（或 `pnpm test`） | [vitest.config.ts](../../../vitest.config.ts) |
| 组件和浏览器交互 | `*.browser.test.js` / `*.browser.test.ts` | `pnpm test:components` | [vitest.components.config.ts](../../../vitest.components.config.ts) |
| Canvas 像素检查 | `browser/*.spec.js` / `browser/*.spec.ts` | `pnpm test:canvas` | [vitest.canvas.config.ts](../../../vitest.canvas.config.ts) |

浏览器套件需要可用的 Chromium / Microsoft Edge，并按测试夹具要求准备 WASM。Canvas 套件自行启动及关闭 Vite 与浏览器，产物写入 `test-results/canvas-contracts`。工作区外层 `tests/browser` 的应用端到端配置和 `tests/benchmarks` 的性能入口分别维护。

## 分组和夹具

按功能与测试环境组织文件。同一功能的相关契约集中在一个文件，使用 `describe` 区分模型、命令、持久化等场景；夹具放在 `fixtures`，公共辅助函数保持独立模块。新增用例优先归入已有专题，不按单个修复再建一份测试。

合并时保留各场景的变量作用域和 `beforeAll` / `afterAll` 生命周期，成对释放服务器、文档和订阅。需要文件级 mock、不同运行环境或独立资源隔离的套件继续分开。合并文件时同步更新 HTML 模块地址、导入、命令与文档引用，不通过删除断言减少文件数。

2026-12-01 整理迁移 704 个 `.mjs` 测试/辅助/夹具模块为 `.js`，54 份相关契约合为 21 份；随后将嵌入预览的独立生命周期用例并入 `sheet-embedding-preview.contract.test.js`。本轮仅做静态语法、引用与 diff 检查；测试执行、类型检查、构建、浏览器、Office 往返及性能验证按项目安排后置。

整理后静态审计：671 个脚本模块、32 段 HTML 模块脚本及 3,100 处本地引用未发现语法或路径错误；633 份测试（537 份单元/契约、95 份组件/浏览器、1 份 Canvas）均由 Vitest 注册，目录内 `.mjs` 文件为 0。合并套件中的全局替身、计时器及 mock 保留对应清理钩子。上述统计来自文件解析与引用检查，没有收集或执行测试用例，不代表行为验收通过。

同日续修将快速输入、跨格候选、图表背景保留、分数 DPR 网格线及 Docs story 字段/侧载回归继续并入既有功能文件。新增草稿未执行；GPU 替身检查的是纹理/绘制/释放合同，不能证明真实性能，合成 composition 不能证明系统 IME。所有后续打包和运行按用户最新要求后置，统一验证仍需实际 WebGPU/Canvas2D、不同 DPR、快速跨格输入、撤销重做、权限切换、Office 重开和同数据集性能记录。
