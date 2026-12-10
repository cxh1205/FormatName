# FormatName 开发计划

本文记录版本路线与实现顺序。**状态列只有三种取值**，请照此填写：

| 取值 | 含义 |
| :--- | :--- |
| **已可用** | 代码已落地，用户现在就能用 |
| **预留接口** | 只有类型 / 骨架 / 契约，没有可用的功能入口 |
| **规划** | 还没写代码，只是方向 |

个别行会写成「部分可用」，意思是这一条里有一部分已经能用、另一部分还没写（会在说明里写清哪部分能用）。
任何一行标注「预留接口」的，都**不是**已发布的能力；写文档、提需求时请勿当成已可用。

---

## 一、已落地（3.1.1）

| 事项 | 状态 | 说明 |
| :--- | :--- | :--- |
| 双引擎契约 | 已可用 | `src/engine/contract.ts` 定义 `Engine` 接口、7 个能力位、8 个错误码；规范文本在 `spec/engine-contract.md` |
| 网页端引擎 | 已可用 | `src/engine/web/index.ts`，转调 `@formatname/core-ts` 的纯函数；7 个能力位全为 `false`（`cliStatus` 不抛 `UNSUPPORTED`，返回「未检测到」+ 下载提示） |
| 桌面端引擎 | 已可用 | `src/engine/desktop/index.ts`，走 Tauri IPC；窗口聚焦与 `state_changed` 事件会重载状态 |
| 六步状态机 | 已可用 | 步骤 `1..6` 不可绕过；`evaluate` / `resetAfter*` / `sanitizeState` 都是引擎能力，两端同构 |
| 规则唯一来源 | 已可用 | `spec/*.md` 写规则，`spec/conformance/*.json`（13 个 area）写断言，两端测试读同一份 |
| 一致性校验 | 已可用 | `pnpm parity` = 两端夹具测试 + `scripts/check-parity.mjs` 的 case 覆盖双向核对 |
| `crates/core` | 已可用 | `formatname-core`：纯逻辑，零 IO、零平台 API、零 UI 文案 |
| `crates/platform` | 已可用 | `formatname-platform`：数据目录、状态文件（锁 + 原子写 + revision）、列目录、两阶段重命名、撤销、安装版探测、产物链接 |
| `crates/cli`（`fmn`） | 已可用 | Rust 原生单文件可执行程序，命令面以 `spec/cli-commands.json` 为准；默认 dry-run，`--yes` 才写盘 |
| GUI 与 CLI 共享状态 | 已可用 | 共用 `<data dir>/workflow.json`；`revision` 单调递增，冲突返回 `CONFLICT` |
| 设置页 fmn 引导 | 已可用 | 桌面端设置页显示检测结果、下载入口、安装命令与自检提示；网页端不渲染 |
| 三语界面 | 已可用 | 简体中文 / 繁體中文 / English；界面文案走 `t('中文原文')`，核心码走 `spec/messages/*.json` |
| 产物命名唯一来源 | 已可用 | `spec/release-assets.json`；`crates/platform` 编译期内联它，设置页下载链接同源；`scripts/release-assets.mjs` 读同一份清单 |
| 独立 CLI 产物 | 已可用 | Windows / macOS（Apple Silicon 与 Intel）/ Linux 共 4 条 `fmn-<版本>-<target>`；`fmn` 用 `cargo build -p fmn` 构建，**不随桌面安装包分发** |
| 发布产物齐全性校验 | 已可用 | `scripts/release-assets.mjs --check`：缺一个或多一个都以非 0 退出码结束，CI 在创建 Release 之前拦截 |
| 架构边界检查 | 已可用 | `scripts/check-boundaries.mjs`：前端不得直接 import 平台包；`packages/core-ts` 与 `crates/core` 保持纯净 |
| 插件接口 | **预留接口** | 只有类型（`packages/core-ts/src/types.ts`）与 Rust 骨架（`src-tauri/src/commands/plugin_bridge.rs`）；不注册命令、不接入流程；`capabilities.plugins` 两端恒 `false`；接口形状与落地清单见 `spec/plugins.md` |

---

## 二、下一步（3.2）

| 事项 | 状态 | 说明 |
| :--- | :--- | :--- |
| 插件：不同文件名与文档内容检索 | **预留接口** | 接口形状已定：`run(files, roster, keywords, options) -> SearchCandidate[]`（带 `signal` 与进度回调）。3.2 要做的是：定义插件清单与运行时、把候选接进第 5 步的可选来源、把 `capabilities.plugins` 从恒 `false` 改成按安装情况取值。在此之前 UI 不出现插件入口 |
| 插件：内容识别与 OCR | 规划 | `PluginCapability` 里已留 `extract-text` / `extract-semantic` / `ocr` 三个取值，但没有任何实现；核心**只做文件名匹配**，不读文件内容 |
| 本地化更多语言 | 规划 | 当前三语（简体中文 / 繁體中文 / English）**已可用**；新增语言要同时补 `src/i18n/<locale>.ts`、`spec/messages/<locale>.json`、`LOCALES` 注册与键集合断言，并过一遍繁简术语审校 |
| 批处理与计划预览增强 | 部分可用 | 现在有 `buildNamePreviews(limit)` 与计划里的 `problems` / `targets`；3.2 想做的是：预览更多行、按冲突策略分组展示、批量重命名 / 批量映射 |
| 移动端壳 | 规划 | `src-tauri` 目前只有桌面命令注册；`crates/platform` 的数据目录与探测规则按 Windows / macOS / Linux 三平台写死。要做的是：iOS 沙盒与 Android 内部存储的数据目录、触控拖拽、窄屏布局 |
| 安装包签名与公证 | 规划 | Windows 代码签名与 macOS 公证都还没有；目前安装包未签名，系统可能提示未知开发者 |

---

## 三、更远期

| 事项 | 状态 | 说明 |
| :--- | :--- | :--- |
| 插件市场 | 规划 | 插件的发现、安装、版本更新；与「插件只做检索」的定位配套 |
| 多任务 / 队列 | 规划 | 一次跑多个作业目录；状态结构需要扩展，当前 `WorkflowState` 只描述单次工作流 |
| 无障碍与键盘导航 | 规划 | 完整的键盘流与读屏适配；目前只有第 3 步拖拽有专门交互 |
| 签名与自动更新 | 规划 | 更新通道会引入网络请求，需要先解决「禁止网络请求」这条硬约束的例外口径 |
| 状态跨设备同步 | 规划 | 同上，依赖网络；当前设计是「本地文件 + 锁」的模型，同步需要另立方案 |

---

## 四、版本节奏

| 版本 | 主题 | 进度 |
| :--- | :--- | :--- |
| 3.0.0 | 六步工作流基础版（桌面 + 网页共用一份前端） | 已发布 |
| 3.0.1 | 国际化（简体 / 繁中 / 英文） | 已发布 |
| 3.1.0 | 命令行工具 `fmn`（Node 版） | 已发布 |
| 3.1.1 | 双引擎重构、原生 Rust `fmn`、`crates/core` / `crates/platform` 拆分 | 已发布 |
| 3.1.2 | 网页版 SEO、安卓返回键与浮层联动、触摸高亮清理 | 当前版本（开发中） |
| 3.2 | 插件正式实现、本地化扩展、批处理与预览增强、移动端壳 | 规划中 |

版本号唯一来源是 `package.json.version`；本文里的版本号以它为准。
