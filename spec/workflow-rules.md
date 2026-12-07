# 工作流规则（六步状态机的推进与重置）

> 本规范描述六步工作流状态的**纯规则**：当前步骤能不能前进、数据最多能支撑到第几步、
> 改了上游数据之后后续步骤怎么回退。
> 规则实现必须同时存在于 `packages/core-ts`（网页端）与 `crates/core`（桌面端 / CLI），
> 行为由 `spec/conformance/workflow-rules.json` 约束。

## 0. 范围

**属于本规范：**

- `advanceBlockReason(state, from)`：第 `from` 步的阻塞原因**码**。
- `evaluate(state)`：一次返回 `{ blockReason, canAdvance, furthestReachable, clampedStep }`。
- `furthestReachableStep(state)`：当前数据能连续推进到的最远步骤。
- `clampStepToData(state)`：启动恢复时把步骤钳制到数据支撑的范围内。
- `resetAfterRosterChange` / `resetAfterKeywordChange` / `resetAfterFormatChange` /
  `resetAfterFileSourceChange`：改了上游数据之后的回退与清理。
- 花名册指纹的取值方式（算法细节与 `spec/state-schema.md` 一致，见 §8）。

**不属于本规范：**

- 状态净化、迁移、版本判定 → `spec/state-schema.md`。
- 码 → 中文文案的映射 → `spec/messages/{zh-CN,zh-TW,en}.json`（`block` 段）。
- 匹配、命名、计划、shell 命令 → 各自的 spec。
- 持久化、防抖保存、文件锁 → `spec/state-schema.md` 与平台层。

**硬约束：**

- core 只返回**码**，不产出任何文案（含中文）。
- 本规范的函数都是**纯函数**：不修改入参、不读文件、不依赖平台 API。
- 本规范假定传入的 `WorkflowState` 已被 `sanitizeState` 净化过；本规范**不解释**
  `version` 字段，只是原样透传。

## 1. 数据形状（字段名固定，不得另起名字）

```ts
type StepIndex = 1 | 2 | 3 | 4 | 5 | 6

interface RosterData {
  headers: string[]
  rows: string[][]
  source: 'xlsx' | 'csv' | 'clipboard-html' | 'clipboard-text'
}

interface FormatSegment {
  id: string
  kind: 'field' | 'separator'
  value: string
}

interface FileSourceState {
  mode: 'pasted-list' | 'folder'
  pastedText?: string
  folderPath?: string
  entries: string[]
}

interface MappingPair {
  fileName: string
  rowIndex: number
  customName?: string
}

interface WorkflowState {
  step: StepIndex
  rosterFingerprint: string
  roster: RosterData | null
  selectedKeywords: string[]
  formatSegments: FormatSegment[]
  fileSource: FileSourceState
  mappings: MappingPair[]
  version: number
  revision: number
  updatedAt: string
}

type BlockReason =
  | 'NO_ROSTER'
  | 'NO_KEYWORD'
  | 'NO_FORMAT_FIELD'
  | 'NO_FILES'
  | 'UNMAPPED_FILES'

interface WorkflowEvaluation {
  blockReason: BlockReason | null
  canAdvance: boolean
  furthestReachable: StepIndex
  clampedStep: StepIndex
}
```

补充约定：

- `roster` 为 `null` 与 `roster.rows` 为空数组，**同样**算「没有花名册」。
- `MappingPair.rowIndex` 为 `-1` 表示该文件使用 `customName`（自由命名）。
- `FileSourceState.entries` 是**已解析出的文件名列表**（不含路径）；`mode` 决定
  `pastedText` / `folderPath` 哪个有意义，但两者都可能缺失。
- `WorkflowState` 的**完整形状**由 `spec/state-schema.md` §3.1 定义（v2 共 10 个字段）。
  本规范只用到其中 8 个**规则字段**：`step`、`rosterFingerprint`、`roster`、
  `selectedKeywords`、`formatSegments`、`fileSource`、`mappings`、`version`。
  另两个字段 `revision`（写盘序号）与 `updatedAt`（最近写入时刻）是**持久化字段**，
  本规范**不解释、不修改**，在所有重置函数里**原样透传**。
- `version` 是**状态结构版本号**，恒等于 `STATE_SCHEMA_VERSION`（`2`，见 state-schema §4.1）；
  本规范**不解释**它，只是原样透传。

## 2. 三个判定原语

三个谓词是后面所有规则的唯一定义来源，实现不得另写等价判断。

### 2.1 `hasRoster(state) → boolean`

```
hasRoster = state.roster !== null 且 state.roster.rows.length > 0
```

- 只要**有表头但没有数据行**，也算没有花名册。
- 与 `rows` 的宽度、与 `headers` 的内容都无关。

### 2.2 `hasFormatField(state) → boolean`

```
hasFormatField = 存在某个 segment，满足 segment.kind === 'field' 且 segment.value.trim() !== ''
```

- `value` 先 `trim` 再判空：只含空白字符的字段段**不算**字段。
- 只有分隔符段（`kind === 'separator'`）时为 `false`。
- 段的数量不限，一个字段段就够。

### 2.3 `allFilesMapped(state) → boolean`

```
entries = state.fileSource.entries
若 entries.length === 0 → false
mapped = 集合 { pair.fileName | pair ∈ state.mappings }
返回：entries 中每一个文件名都在 mapped 里
```

- 只比对**文件名**（精确相等，大小写敏感），不比对行号。
- `rowIndex` 为 `-1`（自定义名称）**也算已映射**。
- `mappings` 里有 `entries` 中不存在的多余项，不影响结果。
- `entries` 为空时一律 `false`（没有文件就不可能「全部映射」）。

## 3. `advanceBlockReason(state, from) → BlockReason | null`

返回「从第 `from` 步前进到第 `from + 1` 步」被挡住的原因码；`null` 表示可以前进。

| `from` | 判定条件 | 有问题时返回 | 无问题时返回 |
| :--- | :--- | :--- | :--- |
| 1 | `hasRoster(state)` | `NO_ROSTER` | `null` |
| 2 | `state.selectedKeywords.length > 0` | `NO_KEYWORD` | `null` |
| 3 | `hasFormatField(state)` | `NO_FORMAT_FIELD` | `null` |
| 4 | `state.fileSource.entries.length > 0` | `NO_FILES` | `null` |
| 5 | `allFilesMapped(state)` | `UNMAPPED_FILES` | `null` |
| 6 | —— | —— | **恒为 `null`** |
| 其它（非 1–6） | —— | —— | `null` |

规则要点：

1. **第 6 步恒为 `null`**：第 6 步没有下一步，没有「阻塞」这回事。
2. **每一步只检查自己的那一个条件**，不连带检查前序步骤；前序缺数据由
   `furthestReachableStep` / `clampStepToData` 负责表达。
3. **core 只给码**。`NO_FILES` 在 `fileSource.mode === 'folder'` 与
   `fileSource.mode === 'pasted-list'` 两种情况下返回**同一个码** `NO_FILES`；
   「请选择作业文件夹」与「请粘贴文件名列表」两条细分文案由**外壳**按
   `fileSource.mode` 决定（`spec/messages/*.json` 的 `block.NO_FILES` + 外壳分支）。
4. `UNMAPPED_FILES` 的文案含 `{count}`（未映射的文件数），`count` 由**外壳**统计，
   core 不产出数字。
5. 第 5 步的判定只看「文件名是否都出现在 `mappings` 里」，**不检查**映射的行号是否
   有效、是否越界、是否重复 —— 那属于净化与计划阶段。

## 4. `evaluate(state) → WorkflowEvaluation`

引擎契约里的一次性派生结果（`engine.evaluate(state)`，两端实现都必须是 `async`，
Web 引擎内部同步计算也要包成 `async`）。

```
evaluate(state):
  blockReason     = advanceBlockReason(state, state.step)
  canAdvance      = (state.step < 6) 且 (blockReason === null)
  furthestReachable = furthestReachableStep(state)
  clampedStep     = clampStepToData(state)
  返回这四个字段
```

四个字段的确切含义：

| 字段 | 含义 | 计算来源 |
| :--- | :--- | :--- |
| `blockReason` | 当前步骤**不能前进**的原因码；能前进或已在第 6 步时为 `null` | §3 |
| `canAdvance` | **存在**可前进的下一步且没有阻塞 | `step < 6 且 blockReason === null` |
| `furthestReachable` | 数据能连续推进到的最远步骤；**不会低于当前步骤** | §5 |
| `clampedStep` | 启动恢复时应把步骤钳制到哪一步；**只降不升** | §6 |

注意：

- 第 6 步 `blockReason === null` 只表示「没有阻塞」，**不表示**「可以前进」；
  第 6 步 `canAdvance` 恒为 `false`。
- `evaluate` **不修改** `state`，也不写回任何字段。
- `furthestReachable` 与 `clampedStep` 是两个不同的东西：
  `furthestReachable` 表达「数据能到哪」，`clampedStep` 表达「恢复时该停在哪」，
  两者在 `state.step` 偏高时会出现分歧（见 §5.3、§6.2 的例子）。

## 5. `furthestReachableStep(state) → StepIndex`

数据**连续**推进能到达的最远步骤。顶部步骤导航据此决定哪些步骤可以直接点过去。

### 5.1 算法（逐字可实现）

```
cursor = 1
while cursor < 6:
    若 advanceBlockReason(state, cursor) !== null:
        break
    cursor = cursor + 1
返回 (cursor > state.step) ? cursor : state.step
```

等价描述：从第 1 步起逐级问「这一步能不能前进」；遇到第一个被挡住的步骤就停，
那个步骤本身就是最远可达步骤（因为用户可以停在它上面，只是不能再往前）。

### 5.2 边界

- **不会把当前步骤压低**：返回 `max(cursor, state.step)`。
  例：停在第 6 步但映射被清空 → `cursor` 停在 5，但返回仍是 **6**。
- `state.step` 为 6 时，只要数据全齐，`cursor` 走到 6，返回 6。
- 数据全齐且 `state.step` 为 1 时，返回 **6**（顶部导航允许直接跳到第 6 步）。

### 5.3 与 `clampedStep` 的区别（易错点）

| 场景 | `furthestReachable` | `clampedStep` |
| :--- | :--- | :--- |
| `step = 6`，关键词为空 | 6（不压低当前步骤） | 2（数据只支撑到第 2 步） |

`furthestReachable` 用于「能不能点过去」，`clampedStep` 用于「恢复时该停在哪」。
两者都按 §3 的判定条件算，但 `clampedStep` 会主动下调。

## 6. `clampStepToData(state) → StepIndex`

启动时恢复上次的状态用：状态文件可能被手改、可能是旧版本残留
（`step = 5` 但花名册是空的）。钳制保证恢复后不会停在一个没有数据支撑的步骤上。

### 6.1 算法（逐字可实现，顺序敏感）

```
定义 cap(target) = (state.step > target) ? target : state.step

若 !hasRoster(state)                       → 返回 1
若 state.selectedKeywords.length === 0     → 返回 cap(2)
若 !hasFormatField(state)                  → 返回 cap(3)
若 state.fileSource.entries.length === 0   → 返回 cap(4)
若 !allFilesMapped(state)                  → 返回 cap(5)
否则                                        → 返回 state.step
```

**第一个缺口即返回**，不再看后面的条件。

### 6.2 边界

- `cap(target) = min(state.step, target)`：**只降不升**。当前步骤已经在目标步之内
  时保持原步骤（例：`step = 1` 且关键词为空 → 返回 1，不是 2）。
- 没有花名册时**无条件返回 1**（连 `cap` 都不走）：`step` 再大也要回到第 1 步。
- 数据全齐时返回 `state.step` 原值（不改动）。
- 结果永远落在 1–6 之间。

## 7. 重置规则

### 7.0 总则

1. **重置只回退、不自动前进**：回退目标步骤一律用
   `min(state.step, target)`，即 `state.step > target ? target : state.step`。
   用户正停在被改动的步骤上时**保持不动**，不被弹走。
   例：`step = 2` 时改关键词 → 仍是 2（不会跳到 3）；`step = 6` 时改关键词 → 3。
2. **唯一例外**：第 1 步确认新花名册后**落到第 2 步**（`resetAfterRosterChange`），
   不受「只回退不前进」约束 —— 此时用户刚换掉花名册，本来就该从第 2 步重新选关键词。
3. **重置只清自己该清的**：每个函数按下表清理，未列出的字段**原样保留**。
4. **映射的优先级高于第 2、3 条**（见 §7.6）。
5. 所有重置函数都**返回新状态**，不修改入参；数组字段必须**复制**后再放进新状态
   （`selectedKeywords` / `formatSegments` / `mappings` / `fileSource.entries`），
   不得与入参共享引用。
6. 所有重置函数都**原样透传** `version`、`revision`、`updatedAt`（持久化字段由写盘层更新，本规范不改）。

### 7.1 `resetAfterRosterChange(state, next) → WorkflowState | null`

第 1 步换花名册。

```
fingerprint = rosterFingerprint(next)
若 fingerprint === state.rosterFingerprint:
    返回 null            // 同一份花名册：什么也不做，也不回退
否则:
    返回新状态：
      step             = 2                 // 无条件，唯一例外
      roster           = next
      rosterFingerprint = fingerprint
      selectedKeywords = []
      formatSegments   = []
      mappings         = []
      fileSource       = 保留（连同 mode / pastedText / folderPath / entries）
      version          = 保留
```

- 指纹相同 → 返回 `null`，调用方据此判断「没换花名册」，**不得**当成失败。
- 指纹只由**内容**决定，与 `source` 无关（见 §8）：同一份数据从 CSV 上传还是从剪贴板
  粘贴进来，指纹相同，`resetAfterRosterChange` 返回 `null`。
- **`fileSource` 保留**：文件清单不是花名册的派生数据，换花名册不影响用户已经列好的文件。

### 7.2 `resetAfterKeywordChange(state, keywords) → WorkflowState`

第 2 步改关键词。

```
返回新状态：
  step             = min(state.step, 3)
  selectedKeywords = keywords 的副本
  formatSegments   = []
  mappings         = 保留
  fileSource       = 保留
  roster / rosterFingerprint / version 保留
```

- 格式里引用的列可能已经被取消勾选，所以格式必须清空。
- **映射保留**（§7.6）。

### 7.3 `resetAfterFormatChange(state, segments) → WorkflowState`

第 3 步改格式。

```
返回新状态：
  step             = min(state.step, 4)
  formatSegments   = segments 的逐项副本（每项 { id, kind, value }）
  其它字段全部保留（fileSource、mappings、selectedKeywords、roster、rosterFingerprint、version）
```

- **只替换格式**，不清空任何别的东西：新文件名会按新格式重算，
  「文件名 → 花名册行」的映射关系本身没有失效。
- **映射保留**（§7.6）。

### 7.4 `resetAfterFileSourceChange(state, fileSource) → WorkflowState`

第 4 步更换文件来源。

```
返回新状态：
  step             = min(state.step, 5)
  fileSource       = 新值（entries 数组副本；mode / pastedText / folderPath 取新值）
  mappings         = []
  selectedKeywords / formatSegments / roster / rosterFingerprint / version 保留
```

- 文件都换了，旧的「文件名 → 学生」对应关系必然失效，所以映射清空。
- 关键词与格式保留：它们与文件名无关。

### 7.5 四个重置函数一览

| 函数 | `step` | 清空 | 保留 |
| :--- | :--- | :--- | :--- |
| `resetAfterRosterChange` | `2`（无条件） | `selectedKeywords`、`formatSegments`、`mappings` | `fileSource`、花名册换新 |
| `resetAfterKeywordChange` | `min(step, 3)` | `formatSegments` | `mappings`、`fileSource` |
| `resetAfterFormatChange` | `min(step, 4)` | —— | `fileSource`、`mappings`、其它全部 |
| `resetAfterFileSourceChange` | `min(step, 5)` | `mappings` | `fileSource`（取新值）、`selectedKeywords`、`formatSegments` |

### 7.6 映射的优先级（优先于 §7.2、§7.3）

**第 5 步的映射是用户手动决策的产物**，只在下面两种情况下清空：

1. 花名册被替换（`resetAfterRosterChange` 指纹变化）；
2. 文件来源被更换（`resetAfterFileSourceChange`）。

改关键词、改格式都**不清空映射**。这条优先于「改上游就清下游」的直觉：
映射指向的是花名册**行**，而改关键词 / 改格式不会改变行号与文件的对应关系
（新文件名的重算属于计划阶段）。

判定时只看 `mappings` 里的 `fileName` 覆盖了 `fileSource.entries` 的全部条目，
`rowIndex` 与 `customName` 不参与判断。

## 8. 花名册指纹

指纹用于判断「花名册是不是被换了一份」。取值方式与 `spec/state-schema.md` 一致：

- **载荷**：`[headers.join('\u{1F}'), ...rows.map(row => row.join('\u{1F}'))].join('\u{1E}')`
  —— 表头与每行用 `U+001F`（单元分隔符）连接，行与行之间用 `U+001E`（记录分隔符）连接，
  表头也算一条记录。
- **哈希**：FNV-1a 32 位，**按 UTF-8 字节**（TypeScript 用 `TextEncoder`，
  Rust 用 `str::as_bytes()`）：初值 `0x811c9dc5`，逐字节
  `hash ^= byte; hash = (hash * 0x01000193) mod 2^32`。
- **输出**：`"<hex>:<行数>"`，`hex` 是小写十六进制、**不补前导零**，行数是 `rows.length`。
- **与来源无关**：`source` 字段不参与载荷，因此 CSV 上传与剪贴板粘贴的同一份数据指纹相同。

示例（`headers = ['姓名','学号']`，`rows = [['张三','01'],['李四','02']]`）：
载荷 = `姓名\u{1F}学号\u{1E}张三\u{1F}01\u{1E}李四\u{1F}02`，
指纹 = `a4187023:2`。
另一份 `rows = [['王五','03'],['赵六','04']]` 的指纹 = `92a3b38a:2`。

> 与现状实现的差异：现状 `src/lib/workflowRules.ts` 按 **UTF-16 码元** 逐字符计算
> （`charCodeAt`），上述两份数据会得到 `5f2fdad0:2` / `935c742f:2`。
> 迁移后指纹字符串会变：旧状态里的指纹与重新算出的指纹不同，
> 重新导入同一份花名册会被判为「已更换」并清空派生状态。此变更须写进 `docs/CHANGELOG.md`。

## 9. 不进 core 的东西

### 9.1 `snapshotWorkflowState` 留在前端

「去掉 Vue 响应式代理」是**前端壳层**的职责（把 `reactive` 对象拷成普通对象再传给引擎），
**不进 core**（`packages/core-ts` 与 `crates/core` 都不提供这个函数）。
理由：core 不认识 Vue，Rust 侧也没有对应概念；两端只需要「拿到一份普通数据结构」。

调用约定：前端在调用 `engine.evaluate` / `engine.resetAfter*` 之前，
先对 `state` 做一次快照（浅拷贝 + 拷贝各数组），避免把响应式代理穿过 IPC。

### 9.2 异步 pending 守卫（前端职责）

`engine.evaluate` 是异步的（桌面端走 IPC）。规则计算在途时，前端必须：

- 禁用「下一步」与步骤直达按钮；
- 用序号（token）比对，丢弃过期结果。

这属于前端交互纪律，不在本规范。

### 9.3 `sanitizeState`

状态净化（版本不符 → `null`、行宽补齐、`mappings` 校验等）属于 `spec/state-schema.md`，
由 `engine.sanitizeState` 提供，本规范不重复定义。本规范的所有函数假定入参已净化。

## 10. 与现状实现的差异（迁移清单）

| 项 | 现状 `src/lib/workflowRules.ts` | 本规范 |
| :--- | :--- | :--- |
| `advanceBlockReason` 返回值 | 中文文案（`'请先解析花名册'` 等） | **码**（`NO_ROSTER` 等），文案由外壳映射 |
| 第 4 步无文件 | 按 `mode` 返回两条不同中文 | 统一 `NO_FILES`，细分文案由外壳决定 |
| 第 5 步未映射 | 中文 `'还有文件未映射到学生'` | `UNMAPPED_FILES`（`{count}` 由外壳填） |
| `canAdvance(state, 6)` | `true` | `false`（`canAdvance` 定义为「存在可前进的下一步且无阻塞」） |
| 指纹 | UTF-16 码元 | **UTF-8 字节** |
| `evaluate` | 无此函数（前端分散调用） | 一次返回四个字段 |
| 重置四函数 | 语义已一致 | 语义一致（只把字段名与「返回新状态、不共享引用」写死） |

`furthestReachableStep` 与 `clampStepToData` 的**算法语义与现状一致**，逐条对应见 §5、§6。

## 11. 一致性夹具

夹具文件：`spec/conformance/workflow-rules.json`（`area: "workflow-rules"`）。

### 11.1 形状

```json
{
  "area": "workflow-rules",
  "cases": [
    {
      "id": "<case id>",
      "note": "中文一句话说明",
      "input": { "state": { "...WorkflowState" } },
      "expected": { "blockReason": "...", "canAdvance": false, "furthestReachable": 1, "clampedStep": 1 }
    }
  ]
}
```

- **eval 类**：`input` 只有 `state`；`expected` 是完整的 `WorkflowEvaluation`
  （四个字段写全）。
- **reset 类**：`input` = `{ state, nextRoster?, keywords?, segments?, fileSource? }`；
  `expected` 是完整的 `WorkflowState`（重置后的状态）；结果是 `null` 时 `expected` 就是 `null`。
- **操作类型由 `input` 里出现的可选字段唯一确定**（一次 case 只做一次重置）：
  - 出现 `nextRoster` → `resetAfterRosterChange(state, nextRoster)`
  - 出现 `keywords` → `resetAfterKeywordChange(state, keywords)`
  - 出现 `segments` → `resetAfterFormatChange(state, segments)`
  - 出现 `fileSource` → `resetAfterFileSourceChange(state, fileSource)`
  - 出现多个 → 夹具非法。
- `state` 与 `expected` 里的状态都是 **v2 完整状态**（state-schema §3.1 的 10 个字段，
  含 `version: 2`、`revision`、`updatedAt`）。两端测试**整体逐字段相等**即可，
  不需要挑选字段比较；`version` / `revision` / `updatedAt` 在 `expected` 里与 `input.state` 相同，
  用来固定「重置只改自己该改的字段、其余透传」。
- `state.rosterFingerprint` **直接写死**成按 §8 算出的字符串，不依赖被测实现的指纹函数；
  `reset-roster-same-fingerprint` 的 `nextRoster` 必须与 `state.roster` 内容一致
  （可以换 `source`），否则不会返回 `null`。

### 11.2 case id 清单

必需的 id（不得删减、不得改名）：

`eval-step1-no-roster`、`eval-step2-no-keyword`、`eval-step3-no-field`、
`eval-step4-no-files-folder`、`eval-step4-no-files-pasted`、`eval-step5-unmapped`、
`eval-step6-always-null`、`eval-furthest-reachable`、`eval-clamp`、
`reset-roster-changed`、`reset-roster-same-fingerprint`、`reset-roster-keeps-filesource`、
`reset-keyword-clears-format-keeps-mappings`、`reset-format-keeps-files-and-mappings`、
`reset-filesource-clears-mappings`、`reset-no-forward`、`rules-all-mapped-custom-name`。

增补 id：

`reset-roster-from-step1-goes-step2`（第 1 步确认新花名册落到第 2 步 —— 唯一例外）。

### 11.3 两端测试的写法

- TypeScript：`packages/core-ts/src/__tests__/conformance.workflow-rules.test.ts`，
  逐 `id` 断言，断言处标注 `// @case <id>`。
- Rust：`crates/core/tests/conformance_workflow_rules.rs`，逐 `id` 断言，
  标注 `#[case("<id>")]` 或注释 `// @case <id>`。
- `pnpm parity`（`scripts/check-parity.mjs`）检查两端都覆盖了上面全部 id。

## 12. 实现要点清单

TypeScript（`packages/core-ts/src/workflowRules.ts`）：

- `advanceBlockReason` 返回 `'NO_ROSTER' | 'NO_KEYWORD' | 'NO_FORMAT_FIELD' | 'NO_FILES' | 'UNMAPPED_FILES' | null`，
  **不得**返回任何中文字符串。
- `evaluate` 一次算完四个字段，不改 `state`。
- `rosterFingerprint` 用 `TextEncoder` 编码载荷后逐字节算 FNV-1a。
- 重置函数返回**新对象**，数组逐项复制。

Rust（`crates/core/src/workflow_rules.rs`）：

- `BlockReason` 用 `enum`，序列化到前端时用 camelCase 字符串（`NO_ROSTER` 等）。
- `WorkflowEvaluation` 的 `block_reason` 序列化为 `blockReason`，`can_advance` → `canAdvance`，
  `furthest_reachable` → `furthestReachable`，`clamped_step` → `clampedStep`。
- `StepIndex` 用 `u8` 或带校验的枚举，`1..=6` 之外的值在 `sanitizeState` 阶段就被拒绝。
- 指纹：`payload.as_bytes()` 逐字节算 FNV-1a，输出 `format!("{:x}:{}", hash, rows.len())`。
