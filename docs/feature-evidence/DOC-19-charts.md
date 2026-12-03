# Docs 图表主题与共享绘图宿主

日期：2026-12-03。固定参考：Univer v1.6.0 / `eaf4cfa04fabdbcfc922c692f3450459f8a29546`。本轮补齐既有生产链的专题证据，不将旧代码或七条未运行草稿重复计为新增实现。DOC-19 及全部 65 组仍未验收。

## 固定来源与契约

缓存 `.research.local/univer-1.6.0/packages/engine-chart/lib/types/facade/f-univer.d.ts::registerTheme`、`f-chart.d.ts::setTheme/clearTheme`、`f-chart-builder-base.d.ts::setTheme` 与 `chart-builder/configuration/theme.d.ts` 定义运行时主题注册及图表作者主题名。非空作者 palette 优先于主题系列颜色；主题注册和作者配置分别处理。Docs 复用同一图表目录、配置、计算和渲染引擎，不实现第二套图表算法。

没有新增 Ribbon 根或命令。主题编辑继续通过 `doc.command.update-chart`，插入/删除沿用 `doc.command.insert-chart` / `doc.command.remove-chart`，权限、候选提交、内容历史和源引用变换共用已有链路。

## 现有生产链

| 模块 | 已接的真实行为 |
| --- | --- |
| [document-chart-model.ts](../../packages/office-studio/src/features/document/charts/document-chart-model.ts) | 严格归一化作者 `theme`，未知但有效的主题名保持，实际文字占位、数据绑定、宿主、几何和资源身份仍校验；作者不包含运行时主题注册表 |
| [document-chart-patch.ts](../../packages/office-studio/src/features/document/charts/document-chart-patch.ts)、[document-chart-settings.ts](../../packages/office-studio/src/features/document/charts/document-chart-settings.ts) | 部分更新保留主题，显式 undefined 经 clear 路径清除；完整属性替换、类型转换和数据准备保留原语义 |
| [document-chart-resources.ts](../../packages/office-studio/src/features/document/charts/document-chart-resources.ts) | 同一逻辑图表的多个 drawing 传播 theme 和清除，冲突候选拒绝；图表样式与共享数据源的 fork/update/reject 分开，传播目标仍参与整体权限校验 |
| [document-charts.ts](../../packages/office-studio/src/api/document-charts.ts)、[document-chart-public-config.ts](../../packages/office-studio/src/api/document-chart-public-config.ts) | live facade、builder、getInfo 和 public style.theme 与同一作者共用；更新进入既有内容历史，内部/公开快照保留主题名 |
| [document-chart-render.ts](../../packages/office-studio/src/features/document/charts/document-chart-render.ts)、[document-chart-render-owner.ts](../../packages/office-studio/src/features/document/charts/document-chart-render-owner.ts) | 当前主题经共享 registry 解析为 Canvas 命令；作者 palette/background 优先。registry 实例或版本变化取消旧准备并清除缓存，未同步的版本拒绝旧场景发布，不改作者或历史 |
| [use-document-chart-render.ts](../../packages/office-studio/src/components/document/use-document-chart-render.ts) | Docs 实际画布按可见 chart IDs、权限及 registry 版本同步同一准备 owner，失活/释放沿原生命周期处理 |
| [document-print-preparation.ts](../../packages/office-studio/src/features/document/printing/document-print-preparation.ts)、[document-print-scene.ts](../../packages/office-studio/src/features/document/printing/document-print-scene.ts) | 打印冻结 registry 实例/版本，实际输出场景调用同一图表准备 owner；期间主题变化拒绝陈旧输出 |

## 草稿与待验收

[document-chart-theme.contract.test.js](../../packages/office-studio/tests/document-chart-theme.contract.test.js) 已有七个声明、七个计划用例，覆盖作者校验/清除、完整设置、同图多 drawing、Canvas 默认与作者颜色、异步注册替换/取消、未同步版本拒绝、公开 builder/history/snapshot 重开与运行注册隔离。本轮仅静态核对代码及草稿，未运行测试、类型、构建、WASM、浏览器、Office 或性能。

真实 Docs 属性界面、主题重注册期间的画布/打印、跨 story 权限、撤销重做和独立 Word 图表重开仍进入统一验证。保存主题名与运行时注册隔离是当前契约；复杂原生图表主题、第三方改写和未知 Office 图型依共享图表/native-source 收口。Canvas2D/WebGPU、数据传输、主线程长任务和大样本内存没有本轮实测，不声明优化达标。
