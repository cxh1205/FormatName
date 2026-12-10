# FormatName 架构说明

本文面向维护者与 AI 编码助手，描述当前仓库（版本 3.1.2）的真实结构与约束。
**每一条都能在代码里找到出处**；凡是没有实现的，本文会明确写「预留」或「规划」。

最高规则文件是 [`AGENTS.md`](../AGENTS.md)，本文不重复它的全部条款，只补充「代码长什么样、为什么这样长」。
领域规则的**唯一权威**在 [`spec/`](../spec/README.md)，本文只描述规则的位置与流转方式。

---

## 1. 依赖方向

```
components → composables → engine → (web → @formatname/core-ts) | (desktop → Tauri IPC → src-tauri → crates/core + crates/platform)
crates/cli → crates/core + crates/platform
spec/ ← 被两端测试与 scripts 读取（不产生运行时依赖）
```

三条硬约束由 `scripts/check-boundaries.mjs` 自动校验：

| 约束 | 校验内容 | 脚本 |
| :--- | :--- | :--- |
| 前端只走引擎 | `src/components/**`、`src/composables/**` 不得 import `@tauri-apps/*`、`@formatname/core-ts` | `check-boundaries.mjs` §UI_DIRS |
| 平台判断收敛 | `@tauri-apps/*` 只允许出现在 `src/engine/desktop/**` | `check-boundaries.mjs` §「@tauri-apps 只允许出现在 src/engine/desktop」 |
| 核心纯净 | `packages/core-ts/**` 不得依赖 DOM / 平台 API；`crates/core/src/**` 不得出现 `cfg(target_os)` 与文件 IO | `check-boundaries.mjs` §packages/core-ts / §crates/core |

平台判断（`isTauri()`）只出现在 `src/engine/index.ts` 与 `src/engine/desktop/window.ts`。

---

## 2. 双引擎契约

### 2.1 契约的唯一定义位置

`src/engine/contract.ts` 是前端 ↔ 领域能力的**唯一**边界，导出：

- `Engine` 接口：前端调用领域能力的全部方法；
- `EngineCapabilities`：7 个能力位；
- `EngineError` / `EngineErrorCode`：8 个错误码；
- DTO 类型：`EngineRenamePlan`、`EngineAssignedTarget`、`EngineRenameReport`、`WorkflowEvaluation`、`EnginePlanProblem`、`CliStatus`、`ListFolderOptions`、`OSKind`；
- 从 `@formatname/core-ts/types` 转出的领域类型与常量 `STEPS`、`STATE_SCHEMA_VERSION`。

规范文本见 [`spec/engine-contract.md`](../spec/engine-contract.md)。

### 2.2 两套实现

| 实现 | 文件 | 领域规则来自 | 持久化 |
| :--- | :--- | :--- | :--- |
| 网页端 | `src/engine/web/index.ts`（`WebEngine` 类） | 直接转调 `@formatname/core-ts` 的纯函数 | `localStorage` |
| 桌面端 | `src/engine/desktop/index.ts`（`desktopEngine` 对象） | Tauri IPC → `src-tauri` → `crates/core` | `<data dir>/workflow.json` |

- 两端**方法集完全相同**，全部返回 `Promise`（网页端内部同步也包成 `async`）。
- 运行时选择发生在 `src/engine/index.ts`：`isTauri()` 为真取 `desktopEngine`，否则取 `webEngine`。
- 桌面端把 Rust 返回的错误转成 `EngineError`：码在契约集合内就透传，否则归到 `INTERNAL`（`src/engine/desktop/index.ts` 的 `normalizeCode`）。
- 网页端的「输入形态适配」在 `src/engine/web/roster.ts`；桌面端不做这层适配，直接把参数交给 Rust。

### 2.3 能力位（7 个）

`EngineCapabilities` 的 7 个布尔位，UI **只依据能力位**渲染入口，不自己判断平台。

| 能力位 | 含义 | 网页端 | 桌面端 |
| :--- | :--- | :--- | :--- |
| `listFolder` | 能否列目录 | `false` | `true` |
| `executeRename` | 能否执行重命名 | `false` | `true` |
| `undoRename` | 能否撤销重命名 | `false` | `true` |
| `pickFolder` | 能否弹出目录选择框 | `false` | `true` |
| `cliGuide` | 是否显示 `fmn` 引导 | `false` | `true` |
| `sharedState` | 是否与 `fmn` 共用状态文件 | `false` | `true` |
| `plugins` | 插件能力 | `false` | `false` |

取值来源：`src/engine/web/index.ts` 的 `WEB_ENGINE_CAPABILITIES`、`src/engine/desktop/index.ts` 的 `DESKTOP_ENGINE_CAPABILITIES`。
`plugins` 两端恒 `false`——插件只保留类型与骨架，见 §8。

### 2.4 错误码全集（8 个）

`EngineErrorCode`：`UNSUPPORTED` / `INVALID_INPUT` / `PARSE_FAILED` / `NOT_FOUND` / `CONFLICT` / `LOCKED` / `IO` / `INTERNAL`。

- 网页端抛 `EngineError` 的地方：`listFolder`、`renameFiles`、`undoRename`、`pickFolder` 抛 `UNSUPPORTED`；`saveState` 在状态非法时抛 `INVALID_INPUT`、版本冲突时抛 `CONFLICT`。
- 桌面端的码来自 Rust：`src-tauri/src/commands/mod.rs` 的 `platform_error` / `state_error` 把 `PlatformError`（`IO` / `NOT_FOUND` / `INVALID_INPUT` / `PERMISSION_DENIED`）与 `StateError`（`IO` / `LOCKED` / `CONFLICT` / `INVALID_INPUT`）映射到契约集合；`PERMISSION_DENIED` 归到 `IO`。
- `EngineError.message` **就是码本身**，不含界面文案；文案由外壳按 `spec/messages/*.json` 映射。

### 2.5 DTO 约定

| 约定 | 说明 | 出处 |
| :--- | :--- | :--- |
| camelCase | Rust 侧统一 `#[serde(rename_all = "camelCase")]` | `src-tauri/src/commands/mod.rs`、`crates/core/src/types.rs` |
| ISO 8601 | 时间字段是字符串（`updatedAt`），不传数字时间戳 | `spec/state-schema.md` §5.7 |
| 不用 `undefined` | 顶层 DTO 的缺省值用 `null`；`WorkflowState` 里的可选键（`pastedText?` / `folderPath?` / `customName?`）是**键缺失**而不是 `null`（Rust 侧 `Option<T>` + `skip_serializing_if`） | `spec/state-schema.md` §3.2 |
| base64 上限 32 MB | 花名册字节走 IPC 时上限 `32 * 1024 * 1024`，超限 `INVALID_INPUT` | `src-tauri/src/commands/roster.rs`、`src/engine/web/roster.ts` 的 `MAX_ROSTER_BYTES` |
| 不出现 `NaN` | 数值字段必须有限；`mappings[].rowIndex` 非法即丢弃该项 | `spec/state-schema.md` §5.6 |

### 2.6 改契约的流程

1. 改 `src/engine/contract.ts`（接口、能力位、错误码、DTO）。
2. 同步 `spec/engine-contract.md`（规范文本）。
3. 改两端实现：`src/engine/web/index.ts` 与 `src/engine/desktop/index.ts`；若新增领域规则，同时改 `packages/core-ts` 与 `crates/core`。
4. 桌面端新增对应的 `#[tauri::command]`（`src-tauri/src/commands/**`）并注册进 `src-tauri/src/lib.rs` 的 `invoke_handler`。
5. 补两端测试：`src/engine/__tests__/**`（fake engine）、`packages/core-ts/src/__tests__/**`、`crates/core/tests/**`；规则类改动还要加 `spec/conformance/*.json` 夹具并标 case id。
6. 记 `docs/CHANGELOG.md`。

---

## 3. crate 职责边界

| crate / 包 | 包名 | 职责 | 禁止 |
| :--- | :--- | :--- | :--- |
| `crates/core` | `formatname-core` | 领域纯逻辑：花名册规范化、列统计、关键词推荐、匹配、命名、计划、shell 命令、工作流规则、状态净化与迁移、指纹、自然排序、文件名工具 | 文件 IO、平台 API、`cfg(target_os)`、UI 文案 |
| `crates/platform` | `formatname-platform` | 全部 IO 与平台差异：数据目录解析、状态文件（锁 + 原子写 + revision）、列目录、重命名（两阶段 + manifest）、撤销、安装版探测、产物下载链接、界面偏好文件 | 重复实现领域规则 |
| `crates/cli` | `fmn` | 命令行工具：命令面、参数、`--json` 信封、退出码、三语文案 | 自己实现领域规则 |
| `src-tauri` | `formatname-desktop` | 薄命令层：参数转换 + 调用 `crates/core` / `crates/platform` | 含业务规则 |

Rust 工作区成员（根 `Cargo.toml`）：`crates/core`、`crates/platform`、`crates/cli`、`src-tauri`。
`crates/core` 的模块清单见 `crates/core/src/lib.rs`；`crates/platform` 的模块清单见 `crates/platform/src/lib.rs`。

`crates/core` 输出的都是**码**（`reasonCode` / `problem` / `failure` / `block` / `error.code`），文案由外壳映射。

---

## 4. spec-first 流程

规则变更**必须**先改 spec，再改两端实现，再补两端断言，最后跑一致性。

```
spec/*.md            规则文本（唯一权威）
   ↓
spec/conformance/*.json   一致性夹具：同一份输入 → 同一份期望输出
   ↓
packages/core-ts/    网页端实现            crates/core/   桌面端 / CLI 实现
   ↓
packages/core-ts/src/__tests__/conformance.*.test.ts   crates/core/tests/conformance_*.rs
   （`// @case <id>`）                                    （`#[case("<id>")]` 或 `// @case <id>`）
   ↓
pnpm parity          = cargo test -p formatname-core + vitest run conformance + scripts/check-parity.mjs
```

`scripts/check-parity.mjs` 做四件事：

1. 每个 area 的全部 case id 都被 TypeScript 侧断言；
2. 每个 area 的全部 case id 都被 Rust 侧断言；
3. 测试里出现的 id 必须存在于某个 area（防拼写漂移）；
4. 每个 area 至少各有一个 TypeScript 与 Rust 测试文件。

当前 `spec/conformance/` 下有 13 个 area（`fingerprint`、`file-list`、`keyword-recommend`、`keywords-stats`、`matching`、`naming`、`plan`、`roster-table`、`roster-text`、`roster-xlsx`、`shell-commands`、`state-schema`、`workflow-rules`），两端各 13 个一致性测试文件。

`spec/` 其余内容：`messages/{zh-CN,zh-TW,en}.json`（核心码 → 文案）、`fixtures/roster/*`（xlsx / xls 二进制夹具）、`cli-commands.json`（`fmn` 命令面唯一来源）、`release-assets.json`（产物命名唯一来源）。

---

## 5. 六步状态机

### 5.1 步骤与推进

六个步骤的静态定义在 `packages/core-ts/src/types.ts` 的 `STEPS`：传花名册 → 选关键词 → 排新格式 → 列文件名 → 对新旧名 → 改文件名。
`step` 是 `1 | 2 | 3 | 4 | 5 | 6` 的联合类型，**不可绕过**：第 5 步没完成映射就进不了第 6 步。

规则计算也是引擎能力，一次调用返回四个字段（`engine.evaluate(state)`）：

| 字段 | 含义 |
| :--- | :--- |
| `blockReason` | 当前步骤不能前进的原因码：`NO_ROSTER` / `NO_KEYWORD` / `NO_FORMAT_FIELD` / `NO_FILES` / `UNMAPPED_FILES` / `null` |
| `canAdvance` | 存在可前进的下一步且无阻塞（第 6 步恒为 `false`） |
| `furthestReachable` | 数据能连续推进到的最远步骤，**不低于当前步骤** |
| `clampedStep` | 启动恢复时该停在哪一步，**只降不升** |

实现位置：网页端 `packages/core-ts/src/workflowRules.ts`，桌面端经 IPC 落到 `crates/core/src/workflow_rules.rs`。

### 5.2 重置规则（`workflowRules`）

四个重置函数都是**纯函数**：返回新状态，不修改入参，数组逐项复制。

| 触发 | 函数 | `step` | 清空 | 保留 |
| :--- | :--- | :--- | :--- | :--- |
| 第 1 步换花名册（指纹变化） | `resetAfterRosterChange` | `2`（无条件） | 关键词、格式、映射 | **文件列表** |
| 第 2 步改关键词 | `resetAfterKeywordChange` | `min(step, 3)` | 格式 | 映射、文件列表 |
| 第 3 步改格式 | `resetAfterFormatChange` | `min(step, 4)` | —— | 文件列表、映射、其余全部 |
| 第 4 步换文件来源 | `resetAfterFileSourceChange` | `min(step, 5)` | 映射 | 关键词、格式 |

三条容易记错的规则：

1. **重置只回退、不自动前进**：回退目标一律 `min(当前步骤, 目标步骤)`；用户正停在被改动的步骤上时保持不动。
   唯一例外是第 1 步确认新花名册后落到第 2 步（`resetAfterRosterChange`）。
2. **指纹相同不算失败**：`resetAfterRosterChange` 在指纹相同时返回 `null`，调用方据此判断「没换花名册」。
3. **映射的清理优先级最高**：第 5 步的映射是用户手动决策的产物，只在「花名册被替换」与「文件来源被更换」时清空；改关键词、改格式都不清空映射。

启动恢复时先读持久化状态，再用 `clampStepToData()` 钳制到数据支持的范围（没有花名册一律回到第 1 步）。
保存时机：步骤切换与关键状态变更后防抖保存约 300 ms；`pagehide` / `visibilitychange` 立即落盘（`src/composables/useWorkflow.ts`）。

### 5.3 pending 守卫

`engine.evaluate` 是异步的（桌面端走 IPC），因此前端有两条纪律：

- 规则计算在途（`evaluating === true`）时**禁用**「下一步」与步骤直达按钮（`canGoNext` 恒为 `false`）；
- 用序列号（token）比对**丢弃过期结果**：只有最新一次评估会被采纳（`src/composables/useWorkflow.ts` 的 `evaluationToken`）。

---

## 6. 数据目录与状态文件

### 6.1 数据目录（桌面与 CLI 共用 `platform::data_dir`）

解析函数是 `crates/platform/src/data_dir.rs` 的 `resolve_data_dir`，优先级与来源标识：

| 顺序 | 条件 | `DataDirSource` |
| :--- | :--- | :--- |
| 1 | `--data-dir` / `--config` 显式指定 | `explicit` |
| 2 | 环境变量 `FORMATNAME_DATA_DIR`（兼容别名 `FNM_DATA_DIR`），且目录可写 | `env` |
| 3 | CLI 探测到已安装的桌面版 → 复用它的数据目录（`--isolated` 时不复用） | `app` |
| 4 | AppImage：`.AppImage` 所在目录的 `data/` | `appimage` |
| 5 | macOS：可执行文件在 `*.app/Contents/MacOS/` 时，取**该 `.app` 所在目录**的 `data/`（不写进包内；旧的包内 `data/` 复制迁移一次并保留旧目录） | `mac-bundle` |
| 6 | 可执行文件同目录的 `data/`（Windows / Linux 便携版） | `executable` |
| 7 | 系统标准路径 `com.formatname.app`（`%APPDATA%` / `~/Library/Application Support` / `$XDG_DATA_HOME`） | `system` |
| 8 | 兜底：临时目录 | `temp` |

### 6.2 状态文件

```
<data dir>/workflow.json                 # WorkflowState（GUI 与 CLI 共用）
<data dir>/settings.json                 # 桌面端界面偏好（locale / theme / accent / shell）
<data dir>/rename-manifest-<epoch>.json  # 每次执行写一份
<data dir>/.lock                         # 咨询锁
```

- `workflow.json` 的内容**就是状态对象本身**，不带外层信封（`spec/state-schema.md` §6.1）；状态对象固定 10 个字段（`spec/state-schema.md` §3.1）。
- `revision` 单调递增，`updatedAt` 是 ISO 8601；写入 = 临时文件 + `rename` 原子替换；写入前取 `.lock`（`create_new` + 重试，5 秒超时 → `LOCKED`，见 `crates/platform/src/state.rs` 的 `LOCK_TIMEOUT`）。
- `saveState(state, expectedRevision)`：文件里的 `revision` 比预期大时返回 `CONFLICT`，**不写盘**；前端提示并重载。
- 桌面端在**窗口重新聚焦**时、以及收到 `state_changed` 事件时重载状态，避免把 `fmn` 的改动覆盖掉（`src/engine/desktop/events.ts`，事件名 `formatname://state-changed`）。
- 结构版本 `STATE_SCHEMA_VERSION = 2`；升级时必须提供 `migrateState`（两端各一份：`packages/core-ts/src/persistence.ts` 与 `crates/core/src/state.rs` 的 `migrate_state`），旧状态**只迁移不丢弃**。
- Web 端用 `localStorage` 保存同一个状态对象（含花名册内容本身）。键名固定，**不要改**（会丢用户数据）：

  | 键 | 内容 | 位置 |
  | :--- | :--- | :--- |
  | `formatname.workflow` | `WorkflowState` | `src/engine/web/index.ts` 的 `WEB_STATE_KEY` |
  | `formatname.shell` | 当前 shell | `src/composables/useShell.ts` |
  | `formatname.shell.custom` | 自定义 shell | `src/composables/useShell.ts` |
  | `formatname.locale` | 界面语言 | `src/i18n/index.ts` |
  | `formatname.accent` / `formatname.color-mode` | 主色 / 亮暗模式 | `src/composables/useTheme.ts` |

- 不引入 SQLite 或任何数据库，状态就是 JSON。

### 6.3 重命名的安全约定

实现在 `crates/platform/src/rename.rs`：

- **两阶段**：先改成临时名 `.<原名>.fmn-tmp-<n>`，再改成目标名，`a → b`、`b → a` 不会互相覆盖；
- **拒绝路径穿越**：源名与目标名必须是单段文件名（不含 `/`、`\`、不是 `.` / `..`、不含空字符）；Windows 上额外拒绝 `: * ? " < > |` 与保留设备名；
- **不覆盖**：目标已存在就记一条 `TARGET_EXISTS`；
- **不删用户文件**：失败只记录；
- 每次执行往数据目录写一份 `rename-manifest-<epoch 秒>.json`；撤销按 manifest 反向改名（**倒序**处理），撤销本身不再写新 manifest。

---

## 7. `fmn` 命令行

- 命令面（唯一来源 `spec/cli-commands.json`）：`status` / `doctor` / `app` / `config` / `roster` / `keywords` / `format` / `files` / `map` / `plan` / `run` / `undo` / `verify` / `skill` / `completion` / `uninstall`。
- 全局选项：`--json`、`--quiet`、`--no-color`、`--lang zh-CN|zh-TW|en`、`--data-dir`、`--isolated`、`--app-state`、`--config`（兼容旧名）。
- `--json` 信封：`{ ok, data | error: { code, message, hint, details }, meta: { version, stateSource, dataDir } }`（`crates/cli/src/envelope.rs`）。
- 退出码：`0` 成功、`1` 一般错误、`2` 用法错误、`3` 状态未就绪、`4` 计划含问题、`5` 执行部分失败、`6` 锁或权限、`7` 目标不存在、`8` 状态冲突。
- 默认 dry-run，`--yes` 才写盘；三语输出走 `spec/messages/*.json`（`crates/cli/src/messages.rs` 内联三份码表）。
- 与桌面端**共用状态文件**：默认复用安装版数据目录；写共享状态走 `crates/platform` 的锁与 `revision` 校验。
- skill 在 `skills/fmn/`（`SKILL.md` + `references/`），由 `fmn skill show|print|path|install|doctor` 管理。

---

## 8. 插件（预留，不实现）

插件**只有类型与骨架，不注册命令、不接入任何流程**：

| 位置 | 内容 | 状态 |
| :--- | :--- | :--- |
| `packages/core-ts/src/types.ts` | `PluginManifest` / `PluginInstance` / `PluginCapability` / `PluginStatus` / `ExtractResult` / `PluginRunOptions`（已标 `@deprecated`） | 仅类型 |
| `src-tauri/src/commands/plugin_bridge.rs` | `RunPluginRequest` / `RunPluginResponse` / `SearchCandidate` / `run_plugin`（恒返回错误） | 骨架，**不在 `invoke_handler` 里** |
| `src/engine/contract.ts` | 能力位 `plugins` | 两端恒 `false` |

预留方向是「不同的文件名 / 文档内容检索逻辑」，接口形状为 `run(files, roster, keywords, options) -> SearchCandidate[]`（带 `signal` 与进度回调）。
关键词推荐**不得**再通过插件修改，改由 `KeywordPolicy` 开关控制（`shortNumericDigits` / `longTextLimit` / `maxColumns` / `includeDuplicateColumns` / `numbering`，见 `packages/core-ts/src/keywordPolicy.ts`）。
状态字段用 `status: 'available' | 'planned'`，不再用带版本号的字段。
接口形状与落地清单见 [`spec/plugins.md`](../spec/plugins.md)。

---

## 9. 国际化

| 层 | 做法 | 位置 |
| :--- | :--- | :--- |
| 界面文案 | `t('中文原文', params)`，简体中文直接回退到原文，繁体 / 英文维护对照表，支持 `{name}` 占位符 | `src/i18n/index.ts`（`zh-TW.ts`、`en.ts`） |
| 核心码 → 文案 | `messageOf(section, code, params)`，分段为 `block` / `reason` / `skip` / `problem` / `failure` / `error` | `src/i18n/messages.ts` + `spec/messages/{zh-CN,zh-TW,en}.json` |
| CLI | `--lang zh-CN|zh-TW|en`，同样读 `spec/messages/*.json` | `crates/cli/src/messages.rs` |

规矩：

- 新增界面文案必须同时补 `src/i18n/zh-TW.ts` 与 `src/i18n/en.ts`；
- 三份 `spec/messages/*.json` 的键集合必须一致（前端有断言）；
- **不要**在组件里按语言写 `if`，**不要**硬编码非中文文案；
- 语言持久化在 `formatname.locale`，默认简体中文；切换语言不改工作流状态与 URL 锚点；
- 核心**不产出文案**：`EngineError.message` 就是错误码本身。

---

## 10. 目录结构

标注说明：**已实现** = 当前仓库里存在；**规划** = `AGENTS.md` §2 的目标态里写了但尚未落地。

```
formatname/
├── src/                          # 前端（Vite + Vue 3，桌面与网页共用同一份）  已实现
│   ├── components/               # 展示与交互（Step*.vue、FileSourceInput.vue、CliGuide.vue…）  已实现
│   ├── composables/              # 状态与交互编排（useWorkflow / useRoster / useKeywords…）  已实现
│   ├── engine/                   # 契约 + 平台实现（唯一分叉点）  已实现
│   │   ├── contract.ts           # Engine 接口、DTO、能力位、错误码  已实现
│   │   ├── index.ts              # 引擎选择（isTauri）  已实现
│   │   ├── web/                  # 调 @formatname/core-ts（index.ts、roster.ts）  已实现
│   │   ├── desktop/              # invoke 封装（index.ts、events.ts、window.ts）  已实现
│   │   └── shared/               # 浏览器相关：HTML 表格展平、剪贴板、UA 推断  已实现
│   ├── i18n/                     # 界面文案（index.ts、messages.ts、zh-TW.ts、en.ts）  已实现
│   ├── lib/ui/                   # 纯 UI 工具（color / filename / shell / text）  已实现
│   ├── styles/                   # tokens.css（--accent 默认紫色）+ global.css  已实现
│   └── test/setup.ts             # 固定 UA 等测试环境  已实现
├── packages/core-ts/             # Web 引擎的纯逻辑（零 DOM、零平台 API、零文案）  已实现
├── crates/
│   ├── core/                     # formatname-core：纯逻辑（与 core-ts 同构）  已实现
│   ├── platform/                 # formatname-platform：IO 与平台  已实现
│   └── cli/                      # fmn（clap）  已实现
├── src-tauri/                    # Tauri 外壳（formatname-desktop，二进制名 FormatName）  已实现
│   └── src/commands/             # 薄命令层 + plugin_bridge 骨架  已实现
├── spec/                         # 契约文档 + 一致性夹具 + 共享码表 + 产物命名  已实现
│   ├── engine-contract.md        # 引擎契约规范文本  已实现
│   ├── conformance/*.json        # 一致性夹具（13 个 area）  已实现
│   ├── messages/*.json           # 核心码 → 文案（三份）  已实现
│   ├── fixtures/roster/*         # 二进制花名册夹具  已实现
│   ├── cli-commands.json         # fmn 命令面  已实现
│   ├── release-assets.json       # 产物命名  已实现
│   └── plugins.md                # 插件接口规范（预留，不实现）  已实现
├── skills/fmn/                   # SKILL.md + references/（CLI 构建时内联）  已实现
├── docs/                         # ARCHITECTURE.md、ROADMAP.md、CHANGELOG.md  已实现
├── scripts/                      # check-* / release-* 脚本（.mjs）+ run-parity.mjs + lib/common.mjs  已实现
│   ├── release-assets.mjs        # 产物归位、齐全性校验、manifest 与发布目录组装  已实现
│   ├── release-notes.mjs         # 中英双表 Release 正文  已实现
│   ├── release-local.mjs         # 本地演练整条发布流程  已实现
│   └── e2e.mjs                   # 端到端脚本  规划（尚未落地）
├── artifacts/                    # 统一产物目录（gitignore，脚本按需创建）  运行时目录
└── .github/workflows/            # ci.yml、release.yml  已实现
```

---

## 11. 版本与产物

- **版本唯一来源 = `package.json.version`**（当前 3.1.2）。`scripts/sync-version.mjs` 把它同步到 `src-tauri/tauri.conf.json`、根 `Cargo.toml` 的 `[workspace.package].version`、`src-tauri/Cargo.toml` 的 `[package].version`、`packages/*/package.json` 与 `skills/fmn/SKILL.md` 的 `metadata.version`；前端用 Vite `define` 注入 `__APP_VERSION__`（`src/env.d.ts` 声明），`index.html` 里的 `%APP_VERSION%` 由同一个插件替换成真实版本；Rust 用 `env!("CARGO_PKG_VERSION")`；`fmn --version` 打印 `fmn <版本>`。`pnpm check:version` 断言一致。
- **identifier 统一 `com.formatname.app`**（`tauri.conf`、状态回退目录、CLI 探测、文档、skill）。
- **产物命名唯一来源 = `spec/release-assets.json`**（`{version}` 占位符）。`crates/platform/src/release_assets.rs` 用 `include_str!` 在编译期内联它，只拼字符串、不联网；设置页的下载链接来自 `platform::release_assets`；`scripts/release-assets.mjs` 读同一份清单做归位与校验。
- 产物目录 `artifacts/`：`desktop/<target>/`、`cli/`，外加 `manifest.json`（含每个产物的 sha256 与 md5；由 `scripts/release-assets.mjs --manifest` 生成）。
- **网页版是在线站点，不作为发布附件**：`spec/release-assets.json` 的 `web` 只有站点地址，没有文件名；Release 正文的表格里给站点链接，下载链接一栏留 `-`。
- **产物齐全性校验**：`scripts/release-assets.mjs --check` 缺一个或多一个都以非 0 退出码结束，CI 在创建 Release 之前拦截（不齐就不发 Release）。
- `fmn` 体积预算 ≤ 8 MB（`scripts/check-size.mjs`）；`fmn` **不随桌面安装包分发**，从 Release 单独下载，设置页只做引导。

---

## 12. 给 AI 助手的速查

| 想做的事 | 从哪里下手 |
| :--- | :--- |
| 加一条核心规则 | `spec/<area>.md` → `spec/conformance/<area>.json` → `packages/core-ts` → `crates/core` → 两端测试标 case id → `pnpm parity` |
| 加一个 `fmn` 命令 | `spec/cli-commands.json` → `crates/cli/src/commands/<name>.rs` → 注册进 `crates/cli/src/commands/mod.rs` → `crates/cli/tests/**` |
| 加一个引擎方法 | `src/engine/contract.ts` → `spec/engine-contract.md` → 两端实现 → `src-tauri/src/commands/**` + `invoke_handler` → 两端测试 → `docs/CHANGELOG.md` |
| 加一种界面语言 | `src/i18n/<locale>.ts` → `spec/messages/<locale>.json` → `LOCALES` 注册 → `src/i18n/__tests__/**` 键集合断言 |
| 改产物名 | 只改 `spec/release-assets.json` → `scripts/release-assets.mjs` / `release-notes.mjs` 跟随 → README 下载表 → `pnpm check:docs` |
| 改界面文案 | 组件里写 `t('中文原文')` → 补 `src/i18n/zh-TW.ts` 与 `src/i18n/en.ts` |
