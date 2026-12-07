# 状态结构、净化、迁移与指纹

本文件是**状态契约**的唯一来源。桌面端（Rust `crates/core`）与网页端（TypeScript `packages/core-ts`）必须实现同一份规则；
一致性夹具在 `spec/conformance/state-schema.json`（状态净化 / 迁移）与 `spec/conformance/fingerprint.json`（指纹），两端测试读同一份 JSON。

规则写到可执行级别：阈值、字符集、顺序、边界都写清楚，不允许出现「与 TS 保持一致」这种表述。

---

## 1. 范围

| 规则 | 归属 | 目标实现位置 | 夹具 area |
| :--- | :--- | :--- | :--- |
| 状态结构（字段、类型、键集合） | 本文 §3 | core / core-ts | `state-schema` |
| 状态结构版本与 `migrateState` | 本文 §4 | core / core-ts | `state-schema` |
| 状态净化 `sanitizeState` | 本文 §5 | core / core-ts | `state-schema` |
| 持久化文件结构、`revision` / `updatedAt`、`saveState` 并发语义 | 本文 §6 | core（纯逻辑）+ platform（IO） | `state-schema` |
| 花名册指纹 `rosterFingerprint` | 本文 §7 | core / core-ts | `fingerprint` |

不在本文范围：六步状态机的推进 / 重置规则（见 `spec/workflow-rules.md`）、花名册解析（见 `spec/roster-normalization.md`）、文件 IO 与锁的具体实现（platform 层）。

**core 侧的纯函数不得做 IO、不得读时钟、不得取随机数。** 需要「当前时刻」时由调用方以参数传入。

---

## 2. 术语与标识符

| 概念 | 统一用词 | 标识符 / 常量 | 说明 |
| :--- | :--- | :--- | :--- |
| 状态结构版本 | 状态结构版本 | `STATE_SCHEMA_VERSION` | **取代旧的 `WORKFLOW_VERSION`**；常量值 `2` |
| 状态对象 | 状态 / 工作流状态 | `WorkflowState` | 见 §3.1 |
| 状态净化 | 净化 | `sanitizeState(input): WorkflowState \| null` | **取代旧的 `sanitizeWorkflowState`** |
| 状态迁移 | 迁移 | `migrateState(input): Record<string, unknown> \| null` | v1 → v2 |
| 写盘前的版本推进 | 推进 | `bumpRevision(state, updatedAt): WorkflowState` | 纯函数，`revision + 1` |
| 花名册指纹 | 指纹 | `rosterFingerprint(roster): string` | 见 §7 |
| 状态快照（去响应式代理） | 快照 | `snapshotWorkflowState(state)` | **留在前端，不进 core**（手动 §4.6） |

`WORKFLOW_VERSION` 这个名字在重构完成后全仓消失（含 `git grep` 检查项，手册附录 C）。

---

## 3. 状态结构（v2）

### 3.1 `WorkflowState`

| 字段 | 类型 | 必填 | 说明 |
| :--- | :--- | :--- | :--- |
| `step` | `1 \| 2 \| 3 \| 4 \| 5 \| 6` | 是 | 当前步骤；六步状态机不可绕过 |
| `rosterFingerprint` | `string` | 是 | 花名册指纹，见 §7；无花名册时为 `""` |
| `roster` | `RosterData \| null` | 是 | 解析后的花名册；无花名册时为 `null` |
| `selectedKeywords` | `string[]` | 是 | 参与匹配的列名（花名册列） |
| `formatSegments` | `FormatSegment[]` | 是 | 命名格式编排 |
| `fileSource` | `FileSourceState` | 是 | 文件来源 |
| `mappings` | `MappingPair[]` | 是 | 文件 → 花名册行 / 自定义名的映射 |
| `version` | `number` | 是 | 恒等于 `STATE_SCHEMA_VERSION`（`2`） |
| `revision` | `number` | 是 | 写盘序号，单调递增的非负整数 |
| `updatedAt` | `string` | 是 | 最近一次写入时刻，ISO 8601；未知时为 `""` |

**输出对象的键集合固定为上表这 10 个**，顺序不影响相等性，但建议按上表顺序构造以便逐字节比对。输入里的未知键一律丢弃。

### 3.2 子结构

```ts
interface FileSourceState {
  mode: 'pasted-list' | 'folder'
  pastedText?: string   // Web 端粘贴的原始列表文本
  folderPath?: string   // 桌面端选择的文件夹路径
  entries: string[]     // 解析后的文件名（不含路径）
}

interface MappingPair {
  fileName: string
  rowIndex: number      // -1 表示自定义名称
  customName?: string   // 仅当用户显式填了非空名字时存在
}

interface FormatSegment {
  id: string
  kind: 'field' | 'separator'
  value: string         // kind==='field' 时是花名册列名；kind==='separator' 时是分隔符原文
}

interface RosterData {
  headers: string[]
  rows: string[][]      // 不含表头行
  source: 'xlsx' | 'csv' | 'clipboard-html' | 'clipboard-text'
}
```

**可选键的表示**：TS 用 `undefined`（`JSON.stringify` 会丢弃该键），Rust 用 `Option<T>` + `skip_serializing_if = "Option::is_none"`。
序列化结果里「没有这个键」与「值是 `null`」**不等价**：可选键缺失就是缺失，不得写成 `null`。

---

## 4. 状态结构版本与迁移

### 4.1 `STATE_SCHEMA_VERSION`

- 常量名 `STATE_SCHEMA_VERSION`，常量值 **`2`**。
- 取代旧常量 `WORKFLOW_VERSION`（旧值 `1`）。两端各定义一份，常量值必须一致，由 `spec/conformance/state-schema.json` 的 `version` 字段断言。
- 语义：**状态对象的字段结构版本**，与产品版本（`package.json.version`）无关，不要混用。

### 4.2 v1 → v2 的差异

v2 相对 v1 **只新增两个字段**，不改任何既有字段：

| 字段 | v1 | v2 |
| :--- | :--- | :--- |
| `revision` | 不存在 | `number`，整数且 ≥ 0，缺省 `0` |
| `updatedAt` | 不存在 | `string`，ISO 8601，缺省 `""`（空串表示「未知」） |

`version` 字段本身在 v2 中恒为 `2`。

### 4.3 `migrateState(input)`

```
migrateState(input: unknown): Record<string, unknown> | null
```

规则：

1. `input` 不是普通对象（`null` / 原始类型 / 数组）→ 返回 `null`。
2. `input.version` 不是数字 `1` → 返回 `null`（只负责 v1 → v2，不处理其它版本）。
3. 否则返回**新对象**：
   - 复制 `input` 的全部自有键（含未知键），**不删除、不改写任何业务字段**（`step` / `rosterFingerprint` / `roster` / `selectedKeywords` / `formatSegments` / `fileSource` / `mappings` 一律原样搬运）。
   - `version` 置为 `2`。
   - `revision` 键不存在 → 补 `0`；已存在则**原样保留**（值是否合法由净化层判定）。
   - `updatedAt` 键不存在 → 补 `""`；已存在则**原样保留**。
4. **纯函数**：不修改入参、不读时钟、不取随机数、不做 IO；相同输入永远得到相同输出。

### 4.4 版本分派

`sanitizeState` 按 `version` 分派（`version` 必须是**数字** `1` 或 `2`，字符串 `"2"` 不算）：

| `version` | 处理 | 结果 |
| :--- | :--- | :--- |
| `2` | 直接按 v2 净化 | `WorkflowState` |
| `1` | `migrateState` → 再按 v2 净化 | `WorkflowState`（`revision` 缺省 `0`、`updatedAt` 缺省 `""`） |
| `0` / `3` / `99` / 缺失 / 非数字 | 未知版本 | `null`（整份状态丢弃） |

> 迁移先于净化：旧状态里字段损坏时，迁移后仍会被净化规则修好，不会因为「版本旧」就整份丢弃。

---

## 5. 状态净化 `sanitizeState`

```
sanitizeState(input: unknown): WorkflowState | null
```

### 5.1 总则

1. `input` 不是**普通对象**（`null` / 字符串 / 数字 / 布尔 / 数组）→ 返回 `null`，调用方丢弃整份状态。
2. 按 §4.4 分派版本；未知版本 → `null`。
3. v2 路径逐字段净化：类型不对 → 回退到安全默认值；可枚举的数组类字段逐项校验，不合法项丢弃。
4. 净化**不改动合法字段的值**：合法的 `step` / 指纹 / 花名册 / 关键词 / 格式 / 文件来源 / 映射必须逐字节保留（包括前后空格、大小写、emoji）。
5. 净化结果是**新对象**，不修改入参。

下表是逐字段速查，后面小节给细则。

| 字段 | 规则 | 非法时的回退 |
| :--- | :--- | :--- |
| `step` | 整数且 ∈ 1..6 | `1` |
| `rosterFingerprint` | 字符串 | `""` |
| `roster` | 见 §5.2 | `null` |
| `selectedKeywords` | 数组且**每项**都是字符串 | `[]`（整体回退） |
| `formatSegments` | 数组，逐项校验 | `[]` |
| `fileSource` | 对象 | `{ mode: 'pasted-list', entries: [] }` |
| `mappings` | 数组，逐项校验 | `[]` |
| `version` | — | 输出恒为 `2` |
| `revision` | 有限数 → 截断为整数 → 负数归零 | `0` |
| `updatedAt` | ISO 8601 形状的字符串 | `""` |

### 5.2 `roster`

- `roster` 为 `null` / `undefined` / 非对象 / 数组 → `roster = null`（**不是**回退成空表）。
- `headers` 必须是**字符串数组**（每项都是 `string`）；不是 → 整份花名册丢弃为 `null`。`headers` 可以是空数组 `[]`。
- `rows` 必须是数组；不是 → 整份花名册丢弃为 `null`。
- 逐行处理：
  - 该行不是数组或不是**字符串数组** → **整行丢弃**（不做逐格转换）。
  - 该行是字符串数组 → 按表头宽度 `width = headers.length` 对齐：
    - `row.length < width` → 末尾补 `""` 到 `width` 个单元格。
    - `row.length > width` → 截断，只保留前 `width` 个单元格。
    - `row.length === width` → 原样保留。
  - 行的**顺序**保持不变。
- `source` 必须是 `'xlsx'` / `'csv'` / `'clipboard-html'` / `'clipboard-text'` 之一；不是 → `'clipboard-text'`。
- `source` **不参与指纹计算**（§7），因此 source 非法回退不会改变指纹。

### 5.3 `selectedKeywords`

- 不是数组 → `[]`。
- 是数组但**任一项不是字符串** → 整体回退为 `[]`（全有或全无；不逐项丢弃）。
- 是字符串数组 → 丢弃 `trim()` 为空串的项，其余项**原样保留**（不 trim、不改大小写），顺序不变。

### 5.4 `formatSegments`

- 不是数组 → `[]`。
- 逐项（**下标 `i` 是该项在输入数组中的原始下标**，即使前面有项被丢弃也不重新编号）：
  - 不是普通对象（含 `null`、数组、字符串）→ 丢弃该项。
  - `kind` 不是字符串 `'field'` / `'separator'` → 丢弃该项。
  - `value` 不是字符串 → 丢弃该项。
  - `id` 必须是 `trim()` 非空的字符串 → 原样保留；否则**确定性补齐**为 `` `${kind}-${i}` ``（例：`separator-1`、`field-4`）。
- 输出段的顺序 = 输入顺序（丢弃项后不压缩）。

> 旧实现用 `Math.random()` 生成兜底 id，同一份输入净化两次结果不同，无法做跨语言一致性断言；改为按「kind + 原始下标」确定性生成。

### 5.5 `fileSource`

- 不是普通对象 → `{ mode: 'pasted-list', entries: [] }`。
- `mode` 是 `'folder'` → `'folder'`；其它任何值（含 `'pasted-list'` 之外的字符串、缺失、非字符串）→ `'pasted-list'`。
- `pastedText` 是字符串 → 原样保留（可为空串）；不是字符串 → **不写该键**。
- `folderPath` 是字符串且 `trim()` 非空 → 原样保留；否则 → **不写该键**。
- `entries`：
  - 不是字符串数组 → `[]`。
  - 是字符串数组 → 丢弃 `trim()` 为空串的项；保留项**原样保留**（不 trim、不改大小写），顺序不变。

### 5.6 `mappings`

- 不是数组 → `[]`。
- 逐项：
  - 不是普通对象 → 丢弃该项。
  - `fileName` 必须是字符串且 `trim()` 非空 → 否则丢弃该项。保留时**原样保留**（不 trim）。
  - `rowIndex` 必须是数字且**有限**（`Na`N / `±Infinity` / 非数字都算非法）→ 否则丢弃该项。合法时 `rowIndex = Math.trunc(rowIndex)`（**向零截断**，`1.7 → 1`、`-1.7 → -1`）。
  - `customName` 是字符串且 `trim()` 非空 → 原样保留该键；否则**不写该键**。
- `rowIndex = -1` 是**合法值**（表示该文件用自定义名称），不得丢弃。
- 输出顺序 = 输入顺序。

### 5.7 `revision` 与 `updatedAt`

- `revision`：
  - 缺失 / 不是数字 / 不是有限数 → `0`。
  - 是有限数 → `Math.trunc` 截断为整数；截断后 < 0 → `0`。
  - 因此 `revision` 恒为 **≥ 0 的整数**。
- `updatedAt`：
  - 缺失 / 不是字符串 → `""`。
  - 是字符串但**形状不合法** → `""`。合法形状（正则，ASCII）：

    ```
    ^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d{1,9})?(Z|[+-]\d{2}:\d{2})?$
    ```

    即 `YYYY-MM-DDTHH:mm:ss`，可选 1–9 位小数秒，可选 `Z` 或 `±HH:MM` 时区；时区可省略。
  - `""`（空串）是「未知时间」的合法取值，表示这份状态还没有写入时刻。
  - 只做**形状**校验，不校验日历有效性（`2026-13-45T99:99:99` 形状合法即接受）—— 两端正则行为一致优先于语义严格。
  - 净化**不得**改写合法的 `updatedAt`（包括时区表示 `Z` 与 `+00:00` 的差异）。

---

## 6. 持久化与并发

### 6.1 状态文件结构

```
<data dir>/workflow.json
```

**文件内容就是状态对象本身**（一个 JSON 对象，顶层字段与 §3.1 的 10 个字段一一对应），**不额外包一层信封**：

```json
{
  "step": 4,
  "rosterFingerprint": "a4187023:2",
  "roster": { "headers": ["姓名", "学号"], "rows": [["张三", "01"]], "source": "csv" },
  "selectedKeywords": ["姓名"],
  "formatSegments": [{ "id": "f1", "kind": "field", "value": "姓名" }],
  "fileSource": { "mode": "pasted-list", "entries": ["张三.docx"] },
  "mappings": [{ "fileName": "张三.docx", "rowIndex": 0 }],
  "version": 2,
  "revision": 8,
  "updatedAt": "2026-02-03T04:05:06.000Z"
}
```

- 没有 `{ "state": {...} }` 这样的外层包装，也没有 `{ "schemaVersion": ..., "data": ... }` 这样的信封；`version` 就是结构版本字段。
- `revision` / `updatedAt` **在状态对象内部**，是状态的一部分，跟着状态一起读、一起写、一起比较。
- 数据目录解析见 AGENTS §5.1；`<data dir>/workflow.json` 由 GUI 与 CLI 共用。

### 6.2 `revision` 与 `updatedAt` 的生命周期

- `revision` 是**单调递增**的写盘序号：每次成功写入 `revision = 上一次写入的 revision + 1`。
  - 纯函数形式（core，platform 调用它）：`bumpRevision(state, updatedAt) = { ...state, revision: state.revision + 1, updatedAt }`。
  - 「上一次的 revision」= 读取时拿到的那个 revision；文件不存在时按 `0` 处理，首次写入得到 `1`。
  - `revision` **只增不减**：不得回退、不得重置为 `0`（除非文件被显式清空）。
- `updatedAt` 是**最近一次写入的时刻**，ISO 8601 字符串，由写入方（platform 层）以参数传入；core 不读时钟。
- 净化层**原样保留** `revision` 与 `updatedAt`，不重置、不改小（见夹具 `revision-increment` / `conflict-detected`）。

### 6.3 `saveState(state, expectedRevision)` 并发语义

```
saveState(state, expectedRevision): { ok: true, state: WorkflowState } | { ok: false, code: 'CONFLICT' | 'LOCKED' | 'IO' }
```

判定顺序：

1. 读磁盘上的状态，得到文件里的 `revision`（文件不存在 / 损坏 → 视为 `0`）。
2. **文件里的 `revision` > `expectedRevision` → 返回 `CONFLICT`，且不得写盘**（不能覆盖别人的改动）。前端收到 `CONFLICT` 后提示「状态已被 fmn 修改」并重新载入状态。
3. 否则写入 `bumpRevision(state, now)`：临时文件 + `rename` 原子替换；写入前取 `.lock`（`create_new` + 重试，超时 5 s → `LOCKED`）。
4. 写成功后返回新状态（含新的 `revision` 与 `updatedAt`）。

> `CONFLICT` 的**判定**在 platform 层（要读文件），但「`revision` 单调递增」是**状态契约**：两端实现的状态对象里 `revision` 的语义一致，才能让 platform 层的判定有意义。

### 6.4 其它持久化约定

- 桌面端在窗口重新聚焦时、以及收到 `state_changed` 事件时重新载入状态，避免把 CLI 的改动覆盖掉。
- Web 端用 `localStorage` 保存**同一个状态对象**（含花名册内容本身），键名保持 `formatname.workflow` 不变。
- 状态读出后必须先经 `sanitizeState` 再使用；`null` 表示这份状态不可用，回退到空状态（`step = 1`、`roster = null`、`revision = 0`、`updatedAt = ""`、`version = 2`）。
- 不引入 SQLite 或任何数据库。

---

## 7. 花名册指纹

### 7.1 载荷

```
SEP = U+001F  （INFORMATION SEPARATOR ONE）
REC = U+001E  （RECORD SEPARATOR）

payload = [ headers.join(SEP), ...rows.map(row => row.join(SEP)) ].join(REC)
```

- 第一段是表头（`headers.join(SEP)`），其后每段是一行数据（`row.join(SEP)`），段与段之间用 `REC` 连接。
- `rows` 为空时，载荷只有表头一段，**末尾不追加 `REC`**。
- `source` **不参与**载荷：同一份内容从 CSV 导入还是从剪贴板粘贴，指纹必须相同。

### 7.2 哈希算法

FNV-1a 32 位，**按 UTF-8 字节**计算：

```
hash = 0x811C9DC5                    // 32 位偏移基准
for each byte b in UTF-8 bytes of payload:
    hash = hash XOR b                // 按字节
    hash = (hash * 0x01000193) mod 2^32
```

- TS：`new TextEncoder().encode(payload)` 逐字节迭代。
- Rust：`payload.as_bytes()` 逐字节迭代。
- 中间值一律按 **32 位无符号**处理（TS 用 `Math.imul` + `>>> 0`，Rust 用 `u32` 运算）。

> 旧实现用 `charCodeAt` 按 **UTF-16 code unit** 逐字符哈希。中文在 UTF-16 里是 1 个 code unit、UTF-8 里是 3 个字节；emoji 在 UTF-16 里是 2 个代理、UTF-8 里是 4 个字节 —— 两者结果必然不同，这是**行为变更**：旧状态里的指纹会被判为「换了一份花名册」，第 1 步重置会清空派生状态。须写入 `docs/CHANGELOG.md`。

### 7.3 输出格式

```
fingerprint = `${hex}:${rows}`
```

- `hex`：32 位哈希值的小写十六进制，**无前导零填充**（即 `hash.toString(16)`，`0x0000000a → "a"`）。
- `rows`：**数据行数**（`roster.rows.length`，**不含表头行**），十进制，无前导零。
- 分隔符是半角冒号 `:`，前后无空格。

例：`a4187023:2`。

### 7.4 边界与已知歧义

- `rows` 为空 → 指纹后缀是 `:0`。
- 单元格内容里若含 `U+001E` / `U+001F`，载荷会与「把这些字符当作结构分隔符」的另一种切分完全相同（例如表头 `["a␞b"]` + 1 行 `["c"]` 与表头 `["a"]` + 2 行 `["b"],["c"]` 的载荷都是 `a␞b␞c`）。分隔符方案**不能彻底消除**这种歧义；此时靠指纹后缀的数据行数区分（`:1` vs `:2`）。夹具 `fp-separator-collision` / `fp-separator-collision-alt` 固定了这个行为。
- 指纹只用于「判断花名册是否被替换」，**不用于安全校验**：FNV-1a 32 位可被刻意构造碰撞，不得据此判断文件可信。

---

## 8. 与现状行为的差异清单

| # | 规则 | 现状 | 目标 | 影响 |
| :--- | :--- | :--- | :--- | :--- |
| 1 | 指纹字节序 | 按 UTF-16 code unit（`charCodeAt`） | 按 UTF-8 字节 | 行为变更：旧指纹全部失效，重新导入同一份花名册会被判为「已更换」并清空派生状态；须写 CHANGELOG |
| 2 | 版本常量 | `WORKFLOW_VERSION = 1` | `STATE_SCHEMA_VERSION = 2` | 重命名 + 升版；`WORKFLOW_VERSION` 全仓消失 |
| 3 | v1 状态 | `version !== 1` → 整份丢弃 | `version === 1` → `migrateState` → 净化 | 行为变更：旧状态可继续用，不再丢弃 |
| 4 | `revision` / `updatedAt` | 无 | 状态内新增 | 状态对象多两个字段；`workflow.json` 同步多两个键 |
| 5 | 写盘并发 | `save_state` 直接覆盖 | `revision` 判定 + `CONFLICT` + 原子写 + 锁 | 行为变更：CLI 与 GUI 同时写不再互相覆盖 |
| 6 | 段 `id` 兜底 | `Math.random()` 随机后缀 | `kind-原始下标` 确定性 | 行为变更：净化结果可复现（原来两次净化结果不同） |
| 7 | `sanitizeState` 名字 | `sanitizeWorkflowState` | `sanitizeState` | 重命名 |
| 8 | `updatedAt` 形状 | — | 非 ISO 形状回退 `""` | 新增校验 |

现状未变、逐条抄进本文的规则：`step` 越界回退 `1`；行宽补齐 / 截断；`source` 未知回退 `clipboard-text`；`entries` 过滤空串；`mappings` 要求 `fileName` 非空、`rowIndex` 有限数并截断为整数；`customName` 非空才保留；`selectedKeywords` 必须是字符串数组（全有或全无）。

---

## 9. 一致性夹具

### 9.1 `spec/conformance/state-schema.json`

- `input` 固定为 `{ "state": <任意值> }`（故意给非法输入）；`expected` 是 `WorkflowState` 或 `null`（净化后的完整状态）。
- case id：`sanitize-ok`、`sanitize-version-mismatch`、`sanitize-not-object`、`sanitize-bad-step`、`sanitize-roster-row-width`、`sanitize-roster-source-unknown`、`sanitize-segments`、`sanitize-filesource`、`sanitize-mappings`、`migrate-v1-to-v2`、`revision-increment`、`conflict-detected`，以及补充分支 `sanitize-version-missing-null`、`sanitize-revision-invalid`、`sanitize-updated-at-invalid`、`sanitize-roster-invalid`。
- `revision-increment` / `conflict-detected` 断言的是**状态层**的不变量：净化不得改写 `revision` / `updatedAt`；写盘时的 `revision + 1` 与 `CONFLICT` 判定属 platform 层，规则见本文 §6.2 / §6.3。

### 9.2 `spec/conformance/fingerprint.json`

- `input` 固定为 `{ "roster": <RosterData> }`；`expected` 固定为 `{ "fingerprint": "<hex>:<行数>" }`。
- case id：`fp-basic`、`fp-differs-on-cell`、`fp-utf8`、`fp-rows-count`、`fp-separator-collision`，以及补充 `fp-source-independent`、`fp-separator-collision-alt`。
- `fp-basic` 与 `fp-source-independent` 的内容完全相同、只有 `source` 不同，两者期望值必须相同 —— 这是「同一内容不同来源同指纹」的可执行证明。

### 9.3 两端测试

- TS：`packages/core-ts/src/__tests__/conformance.state-schema.test.ts`、`conformance.fingerprint.test.ts`，断言处标注 `// @case <id>`。
- Rust：`crates/core/tests/conformance_state_schema.rs`、`conformance_fingerprint.rs`，标注 `#[case("<id>")]` 或 `// @case <id>`。
- `scripts/check-parity.mjs` 校验每个 `id` 在两端都被覆盖。
