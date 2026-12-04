# Office Viewer / Office Studio

使用 Vue 3、TypeScript、Pinia 与 Rust/WASM 实现 Sheets / Docs 办公工作台。目标是在达到 Univer v1.6.0 的灵活性、可配置性和插件/Facade/命令契约的前提下，实现 ONLYOFFICE 对应办公功能，并保留原全部 Pro 范围。界面控件使用 `antdv-next`，正文与网格使用 Canvas；WebGPU 优先、Canvas2D 回退。已有功能也需比对纠错，未完成能力可采用适合架构的上游源码，见 [功能对照](docs/ONLYOFFICE_FEATURE_PARITY.md) 和 [源码/性能参考](docs/ONLYOFFICE_REFERENCE_AND_PERFORMANCE.md)。当前均未完成完整验收，先实现再统一测试。

## 开始开发

先按 [AGENTS.md](AGENTS.md) 顺序阅读项目标准、参考规则、功能清单与渲染计算标准。JavaScript 包管理只使用 pnpm。

准备支持 `--experimental-strip-types` 的 Node.js、pnpm 与 Rust 工具链。`wasm-pack` 已固定为项目开发依赖，`pnpm install` 会安装对应工具，无需全局安装。`pnpm dev` 会先并行打包 parser、compute、writer 和 bridge 四个 WASM 模块，全部成功后再启动开发服务器：

```powershell
pnpm install --frozen-lockfile
rustup target add wasm32-unknown-unknown
pnpm dev
```

PowerShell 若禁止执行 `pnpm.ps1`，使用 `pnpm.cmd` 执行相同命令。开发工作台位于 `examples/workbench`，默认端口 5174。WASM 输出分别放在 `public/wasm`、`public/compute`、`public/wasm-writer` 和 `public/wasm-bridge`；任一模块构建失败都会中止启动。单独打包全部 WASM 可运行 `pnpm build:wasm:all`，各模块原有独立构建命令仍可使用。

## Netlify 示例站点

仓库根目录的 [netlify.toml](netlify.toml) 已配置展示 `examples/workbench`。在 Netlify 导入此仓库并保留根目录作为 Base directory，即可使用文件中的构建命令和发布目录 `examples/workbench/dist`。

Netlify 按根 `packageManager` 使用 pnpm 12.4.1，并安装 Rust 1.100.1 的 wasm32 target，依次生成四个 WASM 包后构建示例。Vite 直接引用本项目库源码，并将 `public/` 的 WASM 资源复制到发布目录。该站点运行浏览器中的工作台；协作服务仍通过工作台的服务连接配置使用。

已有站点若仍显示 `commandOrigin: ui`、Base 为 `packages/office-studio`，说明本次部署没有加载根配置。在 **Project configuration → Build settings** 核对部署仓库和分支，重新部署包含根 `netlify.toml` 的提交，并将旧设置改为：

| 设置 | 值 |
| --- | --- |
| Base directory | 留空（仓库根目录） |
| Package directory | 留空 |
| Build command | `pnpm run build:netlify` |
| Publish directory | `examples/workbench/dist` |

根配置生效后，构建日志应显示从配置文件读取命令，且发布路径位于 `/opt/build/repo/examples/workbench/dist`。示例构建只调用工作台的 Vite 入口；库的声明文件构建由根 `build` 脚本承担。若日志仍执行 `pnpm --filter @office-studio/office-studio... run build` 或发布 `dist/client`，先修正部署入口，再排查具体编译错误。仅凭退出码 134 无法确认中止原因，需要结合此前的内存或进程错误日志判断。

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

文档按功能归并，见 [文档入口](docs/README.md) 和 [测试说明](packages/office-studio/tests/README.md)。完整范围、逐项证据及剩余缺口见 [功能对齐清单](docs/UNIVER_FEATURE_PARITY.md)。性能与完整 Office 互操作分别验收。
