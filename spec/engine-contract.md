# 引擎契约（Engine Contract）

本文件是**前端 ↔ 领域能力**的规范文本。桌面端（Rust `crates/core` + `crates/platform`）与网页端
（TypeScript `packages/core-ts`）必须实现同一份契约，两端行为由 `spec/conformance/*.json` 夹具逐条约束。

- **唯一定义位置**：`src/engine/contract.ts`。本文件描述它，不替代它；两者不一致时以 `src/engine/contract.ts` 为准，并应立即修正本文件。
- **适用对象**：`src/components/**`、`src/composables/**` 只允许通过 `engine` 访问领域能力。
- **相关规范**：领域规则见 `spec/roster-normalization.md`、`spec/keyword-policy.md`、`spec/matching.md`、`spec/naming-and-plan.md`、`spec/shell-commands.md`、`spec/workflow-rules.md`、`spec/state-schema.md`、`spec/file-list.md`；码表见 `spec/messages/*.json`。

---

## 1. 总则

1. `Engine` 接口的所有方法都返回 `Promise`。网页端内部即使同步计算，也必须包成 `async`，保证两端调用形态一致。
2. `engine.capabilities` 暴露能力位；**UI 依据能力位渲染入口，不自己判断平台**。
3. 错误一律是 `EngineError`，带稳定的 `code`；`EngineError.message` 就是码本身，**不含界面文案**。
4. DTO 字段名统一 camelCase；时间用 ISO 8601 字符串；缺省用 `null`，不出现 `undefined` 或 `NaN`。
5. 核心只产出**码**（`reasonCode` / `problem` / `failure` / `block` / `error.code`），文案由外壳按 `spec/messages/{zh-CN,zh-TW,en}.json` 映射。
6. 领域规则**也是**引擎能力：规则计算走 `engine.evaluate(state)` 与 `engine.resetAfter*`，前端不自己实现规则。

---

## 2. `Engine` 接口

```ts
export interface Engine {
  readonly kind: 'web' | 'desktop'
  readonly capabilities: EngineCapabilities
  // … 32 个方法，见下表
}
```

`kind` 是运行期平台标识（`'web'` / `'desktop'`），`capabilities` 是能力位；两者都是只读。

### 2.1 方法清单

「网页端」列写的是**网页端的具体行为**，不是「不支持」的同义词。

#### 平台

| 方法 | 签名 | 语义 | 网页端 | 桌面端 |
| :--- | :--- | :--- | :--- | :--- |
| `os` | `os(): Promise<OSKind>` | 当前操作系统（`windows` / `macos` / `linux`） | 由 User-Agent 推断（`src/engine/shared/platform.ts`） | 问系统（Rust `os_kind` 命令），不用 UA 猜 |

#### 第 1 步：花名册

| 方法 | 签名 | 语义 | 网页端 | 桌面端 |
| :--- | :--- | :--- | :--- | :--- |
| `parseRosterFile` | `parseRosterFile(input: { name: string; mime: string; bytes: Uint8Array }): Promise<RosterData \| null>` | 解析上传的花名册文件（`xlsx` / `xls` / `csv` / `tsv`） | 支持（`src/engine/web/roster.ts`） | 支持（Rust `parse_roster_file`） |
| `parseRosterText` | `parseRosterText(input: { text: string; delimiter?: string \| null; hasHeader: boolean; fileName?: string }): Promise<RosterData \| null>` | 解析纯文本 / CSV 文本 | 支持 | 支持 |
| `parseRosterTable` | `parseRosterTable(input: { matrix: string[][]; hasHeader: boolean; source: RosterData['source'] }): Promise<RosterData \| null>` | 解析二维表（剪贴板 HTML 展平后的矩阵） | 支持 | 支持 |
| `rosterFingerprint` | `rosterFingerprint(roster: RosterData): Promise<string>` | 花名册指纹，`<hex>:<行数>`，FNV-1a 32 位按 UTF-8 字节 | 支持 | 支持 |

#### 第 2 步：关键词

| 方法 | 签名 | 语义 | 网页端 | 桌面端 |
| :--- | :--- | :--- | :--- | :--- |
| `columnStats` | `columnStats(roster: RosterData): Promise<RosterColumnStats[]>` | 每列统计（非空数、唯一值、重复组、非空率、是否纯数字、最大位数、最长码点数） | 支持 | 支持 |
| `recommendKeywords` | `recommendKeywords(stats: readonly RosterColumnStats[], policy?: Partial<KeywordPolicy>): Promise<KeywordRecommendation>` | 关键词推荐；阈值与开关走 `KeywordPolicy` | 支持 | 支持 |
| `duplicateValueGroups` | `duplicateValueGroups(roster: RosterData, index: number): Promise<Array<{ value: string; count: number }>>` | 某列的重复取值分组 | 支持 | 支持 |

#### 第 3 步：命名格式

| 方法 | 签名 | 语义 | 网页端 | 桌面端 |
| :--- | :--- | :--- | :--- | :--- |
| `defaultFormatSegments` | `defaultFormatSegments(keywords: readonly string[]): Promise<FormatSegment[]>` | 按关键词生成默认格式段 | 支持 | 支持 |
| `describeFormat` | `describeFormat(segments: readonly FormatSegment[]): Promise<string>` | 把格式段描述成一行文本 | 支持 | 支持 |
| `buildNamePreviews` | `buildNamePreviews(roster: RosterData, segments: readonly FormatSegment[], limit?: number): Promise<{ rows: Array<{ rowIndex: number; newName: string; duplicate: boolean }>; duplicateGroups: number }>` | 按当前格式预览新文件名与重名组 | 支持 | 支持 |

#### 第 4 步：文件来源

| 方法 | 签名 | 语义 | 网页端 | 桌面端 |
| :--- | :--- | :--- | :--- | :--- |
| `listFolder` | `listFolder(folder: string, options?: ListFolderOptions): Promise<FileEntry[]>` | 列目录下的文件（只返回文件名与大小） | **不支持**：抛 `UNSUPPORTED`（浏览器不能列目录） | 支持（`ListOptions`：递归、包含 / 排除 glob、排序） |
| `parseFileList` | `parseFileList(text: string): Promise<string[]>` | 解析粘贴 / 上传的文件名清单 | 支持 | 支持 |

#### 第 5 步：匹配

| 方法 | 签名 | 语义 | 网页端 | 桌面端 |
| :--- | :--- | :--- | :--- | :--- |
| `matchFiles` | `matchFiles(input: { entries: readonly string[]; roster: RosterData \| null; keywords: readonly string[]; segments: readonly FormatSegment[] }): Promise<MatchResult[]>` | 把文件匹配到花名册行（`matched` / `unmatched` / `duplicate`） | 支持 | 支持 |

#### 第 6 步：计划与命令

| 方法 | 签名 | 语义 | 网页端 | 桌面端 |
| :--- | :--- | :--- | :--- | :--- |
| `buildRenamePlan` | `buildRenamePlan(input: { entries: readonly string[]; mappings: readonly MappingPair[]; roster: RosterData \| null; segments: readonly FormatSegment[]; onConflict?: ConflictPolicy }): Promise<EngineRenamePlan>` | 生成重命名计划（`pairs` / `problems` / `duplicateCount` / `targets`） | 支持 | 支持 |
| `generateRenameCommands` | `generateRenameCommands(pairs: readonly RenamePair[], shell: ShellKind): Promise<string>` | 生成该 shell 的重命名命令文本 | 支持 | 支持 |
| `generateListCommands` | `generateListCommands(shell: ShellKind, clipboard?: boolean): Promise<string>` | 生成该 shell 的「列出文件名」命令 | 支持 | 支持 |
| `renameFiles` | `renameFiles(folder: string, plan: EngineRenamePlan): Promise<EngineRenameReport>` | 真正改文件（两阶段 + manifest） | **不支持**：抛 `UNSUPPORTED` | 支持 |
| `undoRename` | `undoRename(folder: string, manifestPath?: string): Promise<EngineRenameReport>` | 按 manifest 反向改名 | **不支持**：抛 `UNSUPPORTED` | 支持 |

#### 工作流规则

| 方法 | 签名 | 语义 | 网页端 | 桌面端 |
| :--- | :--- | :--- | :--- | :--- |
| `evaluate` | `evaluate(state: WorkflowState): Promise<WorkflowEvaluation>` | 一次返回 `{ blockReason, canAdvance, furthestReachable, clampedStep }` | 支持 | 支持 |
| `resetAfterRosterChange` | `resetAfterRosterChange(state: WorkflowState, next: RosterData): Promise<WorkflowState \| null>` | 第 1 步换花名册后的重置；指纹相同返回 `null` | 支持 | 支持 |
| `resetAfterKeywordChange` | `resetAfterKeywordChange(state: WorkflowState, keywords: readonly string[]): Promise<WorkflowState>` | 第 2 步改关键词后的重置 | 支持 | 支持 |
| `resetAfterFormatChange` | `resetAfterFormatChange(state: WorkflowState, segments: readonly FormatSegment[]): Promise<WorkflowState>` | 第 3 步改格式后的重置 | 支持 | 支持 |
| `resetAfterFileSourceChange` | `resetAfterFileSourceChange(state: WorkflowState, fileSource: WorkflowState['fileSource']): Promise<WorkflowState>` | 第 4 步换文件来源后的重置 | 支持 | 支持 |
| `sanitizeState` | `sanitizeState(input: unknown): Promise<WorkflowState \| null>` | 状态净化 + 版本迁移；不可用返回 `null` | 支持 | 支持 |

#### 持久化

| 方法 | 签名 | 语义 | 网页端 | 桌面端 |
| :--- | :--- | :--- | :--- | :--- |
| `loadState` | `loadState(): Promise<WorkflowState \| null>` | 读取上次的工作流状态 | `localStorage` 键 `formatname.workflow` | `<data dir>/workflow.json` |
| `saveState` | `saveState(state: WorkflowState, expectedRevision?: number): Promise<{ revision: number }>` | 写入状态并返回新的 `revision`；版本冲突抛 `CONFLICT` | 支持 | 支持（取 `.lock` + 原子替换） |
| `clearState` | `clearState(): Promise<void>` | 清空持久化状态（回到第 1 步） | 支持 | 支持 |

#### 桌面专属与外壳能力

| 方法 | 签名 | 语义 | 网页端 | 桌面端 |
| :--- | :--- | :--- | :--- | :--- |
| `pickFolder` | `pickFolder(): Promise<string \| null>` | 弹出目录选择框 | **不支持**：抛 `UNSUPPORTED` | 支持（`pick_folder` 命令） |
| `cliStatus` | `cliStatus(): Promise<CliStatus>` | `fmn` 安装状态与下载链接 | **不抛 `UNSUPPORTED`**：返回 `found: false` + 下载 / 安装提示 | 支持（探测已安装桌面版 + `spec/release-assets.json`） |
| `openUrl` | `openUrl(url: string): Promise<void>` | 打开外部链接（只允许 `http` / `https`） | 用浏览器新标签页打开 | 支持（`open_url` 命令） |
| `onStateChanged` | `onStateChanged(handler: () => void \| Promise<void>): Promise<() => void>` | 订阅「状态已变化」，返回取消订阅的函数 | **空实现**（不抛 `UNSUPPORTED`）：状态就在 `localStorage`，没有跨进程并发 | 支持（窗口重新聚焦 + `formatname://state-changed` 事件） |

---

## 3. 能力位 `EngineCapabilities`

7 个布尔位，UI 据此渲染入口。

| 能力位 | 含义 | 网页端 | 桌面端 |
| :--- | :--- | :--- | :--- |
| `listFolder` | 能否列目录 | `false` | `true` |
| `executeRename` | 能否执行重命名 | `false` | `true` |
| `undoRename` | 能否撤销重命名 | `false` | `true` |
| `pickFolder` | 能否弹出目录选择框 | `false` | `true` |
| `cliGuide` | 是否显示 `fmn` 引导 | `false` | `true` |
| `sharedState` | 是否与 `fmn` 共用状态文件 | `false` | `true` |
| `plugins` | 插件能力 | `false` | `false` |

`plugins` 两端恒 `false`：插件只保留类型与 Rust 骨架，不注册命令、不接入任何流程。

---

## 4. 错误

```ts
export class EngineError extends Error {
  readonly code: EngineErrorCode
  readonly details?: unknown
}
```

`message` 就是 `code`；`details` 放诊断信息（不保证结构，外壳不解析它）。

### 4.1 错误码全集

| 码 | 出现场景 |
| :--- | :--- |
| `UNSUPPORTED` | 网页端调用桌面专属能力：`listFolder`、`renameFiles`、`undoRename`、`pickFolder` |
| `INVALID_INPUT` | 参数不合法：花名册字节超过 32 MB 上限；`.txt` 不是花名册来源（网页端 `UNSUPPORTED_FILE`）；状态净化失败后写盘；Rust 侧 `PlatformError::InvalidInput`（非法文件名、未知排序方式、非法 glob、非法 manifest 内容） |
| `PARSE_FAILED` | 内容无法解析：工作簿解析失败（Rust `WorkbookError::ParseFailed`）；字节不是合法 UTF-8（网页端 `NOT_UTF8`）；核心抛出非 `INVALID_INPUT` 的 `CoreError` |
| `NOT_FOUND` | 目标不存在：目录、文件、manifest；Rust 侧 `PlatformError::NotFound` |
| `CONFLICT` | 状态版本冲突：`saveState` 给了 `expectedRevision`，而文件里的 `revision` 更大（桌面端 `StateError::Conflict`，网页端同理） |
| `LOCKED` | 状态文件锁超时（5 秒）：桌面端取 `.lock` 失败；CLI 侧对应退出码 6 |
| `IO` | 读写失败：桌面端 `PlatformError::Io` 与 `PermissionDenied`（权限问题归到 `IO`）、`StateError::Io`；网页端不产生 |
| `INTERNAL` | 未分类的内部错误：桌面端收到契约之外的码时归到此处（`normalizeCode`），或 IPC 调用本身失败 |

### 4.2 网页端「不支持」的项

网页端**一律**抛 `UNSUPPORTED` 的方法：`listFolder`、`renameFiles`、`undoRename`、`pickFolder`。
这四个能力对应的能力位在网页端都是 `false`，UI 不得渲染这些入口。

反过来，网页端**不抛** `UNSUPPORTED` 的两处是刻意设计：

- `cliStatus`：设置页需要「未检测到」这个状态，因此返回 `found: false` 并附下载与安装提示；
- `onStateChanged`：返回空实现（返回取消订阅的函数），调用方可以无条件订阅。

---

## 5. DTO 规则

| 规则 | 说明 |
| :--- | :--- |
| camelCase | 所有 DTO 字段名统一 camelCase；Rust 侧用 `#[serde(rename_all = "camelCase")]` |
| ISO 8601 | 时间字段是字符串（`updatedAt`），形状为 `YYYY-MM-DDTHH:mm:ss`，可选 1–9 位小数秒与时区；不用数字时间戳 |
| `null` 而非 `undefined` | 顶层 DTO 的缺省值用 `null`；`WorkflowState` 里的可选键（`pastedText?` / `folderPath?` / `customName?`）是**键缺失**，不是 `null`（Rust 侧 `Option<T>` + `skip_serializing_if = "Option::is_none"`；序列化后「没有这个键」与「值是 `null`」不等价，见 `spec/state-schema.md` §3.2） |
| 无 `NaN` | 数值字段必须有限；`mappings[].rowIndex` 非法（`NaN` / `±Infinity` / 非数字）时该映射项被丢弃 |
| 字节数组 base64，上限 32 MB | 花名册文件走 `bytes`：网页端直接传 `Uint8Array`，桌面端 IPC 用 base64，上限 `32 * 1024 * 1024` 字节，超限抛 `INVALID_INPUT` |
| 状态字段名固定 | `WorkflowState` 固定 10 个字段（`step`、`rosterFingerprint`、`roster`、`selectedKeywords`、`formatSegments`、`fileSource`、`mappings`、`version`、`revision`、`updatedAt`），详见 `spec/state-schema.md` §3.1 |
| 结构版本 | `STATE_SCHEMA_VERSION = 2`，两端常量必须一致；旧版本走 `migrateState` 迁移，**只迁移不丢弃** |

---

## 6. pending 守卫

`engine.evaluate` 与 `engine.resetAfter*` 是异步的（桌面端走 IPC），因此前端必须遵守两条纪律：

1. **禁用**：规则计算在途时，禁用「下一步」与步骤直达按钮。
   实现：`src/composables/useWorkflow.ts` 的 `evaluating` 引用；`canGoNext` 在 `evaluating` 为真时恒为 `false`。
2. **丢弃过期结果**：用序列号（token）比对，只采纳最新一次评估的结果。
   实现：每次评估前 `++evaluationToken`，返回后 `token !== evaluationToken` 就丢弃。

宁可晚一帧，不可放行错误状态。

---

## 7. 改契约的流程

1. **改 `src/engine/contract.ts`**：接口方法、能力位、错误码、DTO。
2. **同步 `spec/engine-contract.md`**（本文件）：方法签名与语义、码的含义。
3. **改两端实现**：`src/engine/web/index.ts` 与 `src/engine/desktop/index.ts`；涉及领域规则时同时改 `packages/core-ts` 与 `crates/core`。
4. **加 Tauri 命令**：桌面端新增 `#[tauri::command]`（`src-tauri/src/commands/**`），并注册进 `src-tauri/src/lib.rs` 的 `invoke_handler`；错误只给 `{ code, message }`。
5. **补两端测试**：`src/engine/__tests__/**`（fake engine）、`packages/core-ts/src/__tests__/**`、`crates/core/tests/**`；规则类改动还要加 `spec/conformance/*.json` 夹具并在两端标注 case id，然后跑 `pnpm parity`。
6. **记 `docs/CHANGELOG.md`**。
