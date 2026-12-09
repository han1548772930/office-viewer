# Office Viewer / Office Studio

使用 Vue 3、TypeScript、Pinia 与 Rust/WASM 实现 Sheets / Docs / PDF 办公工作台。布局、功能导出和可定制化参考 Univer 源码，具体实现可以参考 ONLYOFFICE；包括 ONLYOFFICE 补充功能在内，都遵循统一的配置、插件、Facade、命令和多实例约定。原全部功能及 Pro 范围保留；控件统一 `antdv-next`，内容使用 Canvas，优先 WebGPU、回退 Canvas2D。功能和进度只见 [项目功能清单](docs/PROJECT_FEATURES.md)，架构及源码采用见 [项目开发约束](docs/PROJECT_CONSTRAINTS.md)。先完成实现，再统一验收。

## 开始开发

先按 [AGENTS.md](AGENTS.md) 阅读功能清单、项目约束与渲染计算标准。JavaScript 包管理只使用 pnpm。

准备支持 `--experimental-strip-types` 的 Node.js、pnpm 与 Rust 工具链。`wasm-pack` 已固定为项目开发依赖，`pnpm install` 会安装对应工具，无需全局安装。`pnpm dev` 会先以最多两个模块并发打包 parser、compute、writer、bridge 和 PDF 五个 WASM 模块，全部成功后再启动开发服务器：

```powershell
pnpm install --frozen-lockfile
rustup target add wasm32-unknown-unknown
pnpm dev
```

PowerShell 若禁止执行 `pnpm.ps1`，使用 `pnpm.cmd` 执行相同命令。开发工作台位于 `examples/workbench`，默认端口 5174。WASM 输出分别放在 `public/wasm`、`public/compute`、`public/wasm-writer`、`public/wasm-bridge` 和 `public/wasm-pdf`；任一模块构建失败后停止启动后续模块，等待已运行的构建结束并返回失败。单独打包全部 WASM 可运行 `pnpm build:wasm:all`，各模块原有独立构建命令仍可使用。每个 Cargo 进程默认使用两个编译任务，可通过 `CARGO_BUILD_JOBS` 调整。

## Netlify 示例站点

先在本地生成完整静态站点：

```powershell
pnpm run build:site
```

此命令以两个模块并发构建五个 WASM 包，全部成功后构建工作台，产物位于 `examples/workbench/dist`。将这个目录直接上传到 Netlify 的手动部署入口；上传内容包括 `index.html`、前端资源、五个 WASM 包及 OCR 资源。协作服务仍通过工作台的服务连接配置使用。

根 [netlify.toml](netlify.toml) 的发布目录指向 `examples/workbench/dist`，构建命令为空；已移除云端 Rust、Node 和 pnpm 构建环境配置及 `build:netlify`。`public/_redirects` 随本地构建进入产物，供直接上传时保留单页应用路由。`dist` 仍为忽略的本地产物，提交源码本身不会上传这些文件；原有站点应停止 Git 自动构建，改用手动上传产物。

## 代码位置

- `packages/office-studio/src/api`：公共 Facade、统一命令和应用装配。
- `packages/office-studio/src/domain`、`parser`：领域模型、序列化及解析 DTO 归一化。
- `packages/office-studio/src/features`：公式、筛选排序、图表、透视、切片器和文档业务逻辑。
- `packages/office-studio/src/rendering`、`components`：绘制后端、视口、输入桥和工作台组件。
- `crates/office-parser`、`office-compute`、`office-writer`、`office-wasm-bridge`：项目内的解析、计算、真实 Office 写出与浏览器平台模块；读写共享逻辑位于 `office-io-common`。
- `examples/workbench`：可运行的工作台集成示例。

## 验证

```powershell
pnpm check:types
pnpm test:unit
pnpm test:components
pnpm test:canvas
pnpm test:benchmark:smoke
pnpm test:browser:features
pnpm test:browser:toolbars
pnpm test:browser
cargo test --locked --manifest-path crates/office-parser/Cargo.toml
cargo test --locked --manifest-path crates/office-compute/Cargo.toml
cargo test --locked --manifest-path crates/office-writer/Cargo.toml
pnpm build
pnpm test:browser:production
```

工作台浏览器测试使用本机 Microsoft Edge 的 headless 模式；计算专项配置使用 Chrome。实际 Office 保存/重导入测试还需要上面的 WASM 构建产物。`test:browser:features` 覆盖切片器、时间线与内容控件；`test:browser:toolbars` 联合覆盖 Sheets 样式/格式/函数/筛选排序、Docs 剪贴板/符号/表格上下文和 Pro 控件。内部快照测试不代替 XLSX/DOCX 往返保真。

文档见 [文档入口](docs/README.md) 和 [测试说明](packages/office-studio/tests/README.md)。功能、状态及待办只维护 [项目功能清单](docs/PROJECT_FEATURES.md)，不再新增分散的功能对照或进度 Markdown。性能与 Office 互操作分别验收。
