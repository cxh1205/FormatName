# 命名生成与重命名计划（naming-and-plan）

> 本文件是「命名」与「重命名计划」两个领域的**唯一规则来源**。
> 网页端（`packages/core-ts`）与桌面端 / CLI（`crates/core`）必须实现同一份规则，
> 行为差异由 `spec/conformance/naming.json` 与 `spec/conformance/plan.json` 约束。
>
> 对应手册：`upgrade/UPGRADE-MANUAL.md` §4.4（命名与计划）、§3.2（引擎契约）、§6.2（夹具 case id）、附录 A（夹具格式）。

---

## 0. 术语与数据结构

| 名称 | 类型 | 说明 |
| :--- | :--- | :--- |
| `FormatSegment` | `{ id: string, kind: 'field' \| 'separator', value: string }` | 第 3 步编排的格式段 |
| `RosterData` | `{ headers: string[], rows: string[][], source: 'xlsx' \| 'csv' \| 'clipboard-html' \| 'clipboard-text' }` | 第 1 步解析结果 |
| `MappingPair` | `{ fileName: string, rowIndex: number, customName?: string }` | 第 5 步一条映射；`rowIndex = -1` 表示「走自定义名」 |
| `RenamePair` | `{ from: string, to: string }` | 一条重命名动作 |
| `RenamePlanResult` | `{ pairs: RenamePair[], problems: PlanProblem[], duplicateCount: number }` | 一次计划的结果 |
| `PlanProblem` | `{ code: string, fileName?: string }` | 一个进不了计划的文件；**只带码，不带文案** |

- `rowIndex` 是花名册行下标（0 起）；`customName` 非空时优先用自定义名。
- 计划里的「原名」= `entries` 中给出的文件名（不含路径），「目标名」= 该文件最终要改成的名字（含扩展名）。
- core 只产出**码**（`UNMAPPED` / `EMPTY_TARGET` / `CONFLICT_SKIPPED` / `CONFLICT_BLOCKED`），文案由外壳按 `spec/messages/{zh-CN,zh-TW,en}.json` 的 `problem` 段映射（`CONFLICT_*` 的文案含 `{target}` 占位符，外壳从该文件的原始目标名取）。

---

## 1. 常量与字符集

| 名称 | 值 | 说明 |
| :--- | :--- | :--- |
| `MAX_CODEPOINTS` | `120` | 文件名长度上限，**按 Unicode 码点计** |
| 非法字符集 `I` | `\` `/` `:` `*` `?` `"` `<` `>` `\|` 与 `U+0000–U+001F` | 三平台通用；`U+007F`（DEL）**不在**集内，原样保留 |
| 空白集 `W` | `U+0009 U+000A U+000B U+000C U+000D U+0020 U+00A0 U+1680 U+2000–U+200A U+2028 U+2029 U+202F U+205F U+3000 U+FEFF` | 与匹配领域（§4.3）同一套，**两端必须显式枚举** |

### 1.1 空白集必须显式枚举（跨端一致性）

| 运行时 | 内置 `\s` / `trim` 的差异 |
| :--- | :--- |
| JavaScript | `\s` = `W` ∪ {`U+FEFF`}，**不含** `U+0085`；`String.prototype.trim()` 与 `\s` 同集 |
| Rust | `\s`（regex）与 `char::is_whitespace` = `W` ∪ {`U+0085`}，**不含** `U+FEFF` |

因此两端都**不得**直接用内置 `\s` / `trim()`，必须按下表判定：

```ts
const WS = '\u0009\u000a\u000b\u000c\u000d\u0020\u00a0\u1680\u2000\u2001\u2002\u2003\u2004\u2005\u2006\u2007\u2008\u2009\u200a\u2028\u2029\u202f\u205f\u3000\ufeff'
const isWs = (c: string) => WS.includes(c)
```

```rust
fn is_ws(c: char) -> bool {
    matches!(c,
        '\u{09}'..='\u{0d}' | '\u{20}' | '\u{a0}' | '\u{1680}'
        | '\u{2000}'..='\u{200a}' | '\u{2028}' | '\u{2029}'
        | '\u{202f}' | '\u{205f}' | '\u{3000}' | '\u{feff}')
}
```

> 后果（两端一致的具体行为）：`U+0085`（NEL）**不是**空白，原样保留；`U+FEFF` **是**空白，折叠成空格。

### 1.2 大小写折叠

占用判定用的键一律是「**Unicode 默认小写映射**」的结果：

- TS：`s.toLowerCase()`
- Rust：`s.to_lowercase()`

不做 locale 特殊处理（不用 `toLocaleLowerCase` / `to_lowercase` 之外的土耳其语规则）。三平台统一按此判定大小写不敏感冲突。

### 1.3 码点计数

- TS：`[...s].length` / `[...s].slice(0, n).join('')`
- Rust：`s.chars().count()` / `s.chars().take(n).collect::<String>()`

**禁止**用 `.length`（UTF-16 单元）或 `s.len()`（UTF-8 字节）做长度判断。

---

## 2. `sanitizeFileName(name: string): string`

清洗文件名主体（**不含**扩展名处理）。四步，**顺序不可交换**：

| 步 | 动作 | 细则 |
| :--- | :--- | :--- |
| 1 | 删除非法字符 | 逐字符删掉 `I` 里的字符（`U+0000–U+001F` 整段删） |
| 2 | 空白折叠 | 把每一段**连续**的 `W` 字符替换成**单个** `U+0020` |
| 3 | 去首尾 | 去掉首部与尾部连续的「点」和「`W` 字符」；中间的点和空白保留 |
| 4 | 截断 | 取前 `120` 个**码点** |

```ts
function sanitizeFileName(name: string): string {
  const s1 = name.replace(/[\\/:*?"<>|\u0000-\u001f]/g, '')          // 1
  const s2 = s1.replace(/[\u0009\u000a\u000b\u000c\u000d\u0020\u00a0\u1680\u2000-\u200a\u2028\u2029\u202f\u205f\u3000\ufeff]+/g, ' ') // 2
  const s3 = s2.replace(/^[.\u0009-\u000d\u0020\u00a0\u1680\u2000-\u200a\u2028\u2029\u202f\u205f\u3000\ufeff]+|[.\u0009-\u000d\u0020\u00a0\u1680\u2000-\u200a\u2028\u2029\u202f\u205f\u3000\ufeff]+$/g, '') // 3
  return [...s3].slice(0, 120).join('')                              // 4
}
```

### 2.1 顺序带来的确定行为（必须与夹具一致）

1. **`U+0009–U+000D`（制表 / 换行 / 回车等控制字符）是被「删除」，不是被折叠成空格。**
   因为步 1 先于步 2 执行，且这 5 个码点同时属于 `I` 与 `W`。
   → `"a\tb"` → `"ab"`，不是 `"a b"`。
2. 步 2 之后串里只剩 `U+0020` 形式的空白，所以步 3 的「去空白」等价于「去空格」。
3. 步 3 去掉**所有**首尾的点（不只一个）：`"..a.."` → `"a"`；`"a...b"` → `"a...b"`（中间的点是内容）。
4. **步 4 之后不再回头做步 3**：截断可能留下尾部的点或空格（例如第 120 个码点恰好是 `.`），此时**保留**，不再清理。
5. 结果为空串是合法的（见 §8 的 `EMPTY_TARGET`）。

### 2.2 边界

| 输入 | 输出 | 依据 |
| :--- | :--- | :--- |
| `""` | `""` | 四步都无操作 |
| `"   "` | `""` | 步 2 → `" "`，步 3 → `""` |
| `" . "` | `""` | 步 3 把「点 + 空白」整段去掉 |
| `"..a.."` | `"a"` | 步 3 |
| `"a...b"` | `"a...b"` | 中间的点保留 |
| `"张".repeat(200)` | 120 个 `张` | 步 4 按码点 |
| `"😀".repeat(130)` | 120 个 `😀` | 步 4 按码点（现状按 UTF-16 单元只剩 60 个 —— **行为变更**） |
| `"a\u0000b"` | `"ab"` | 步 1 |

---

## 3. `buildNewName(segments, values): string`

按第 3 步的格式编排拼出文件名主体。

1. 逐段按 `segments` 的顺序取文本：
   - `kind = 'field'`：取 `values[segment.value]`；**键缺失**按空串；存在则**去掉两端空白**（空白集 `W`，见 §1.1）。
   - `kind = 'separator'`：**原样保留**（不 trim、不折叠、不改写）。末尾分隔符同样保留。
2. 直接拼接（**不额外加分隔符**）。
3. 结果过一遍 `sanitizeFileName`（§2）。

要点：

- 末尾分隔符只在「不是空白、不是点」时可见：`"张三_"` → `"张三_"`；`"张三 "` → `"张三"`（尾部空格被步 3 去掉）；`"张三\t"` → `"张三"`（制表符在步 1 被删）。
- 分隔符里的非法字符（`:` `/` `*` 等）会在步 1 被删掉。
- 分隔符里的多个连续空白会被步 2 折叠成一个空格。
- 字段值两端空白先 trim，所以 `"  张三  "` 与 `"张三"` 等价；但分隔符两端的空白**不** trim。
- 格式为空（`segments = []`）→ 结果 `""`。

---

## 4. `withExtension(base: string, fileName: string): string`

把主体接回**原文件名的扩展名**（扩展名取自 `fileName`，不是取自主体）。

1. `dot` = `fileName` 中**最后一个** `.` 的下标（0 起）。
2. `dot > 0` → `extension = fileName.slice(dot)`（**含点**、**大小写原样**）；`dot <= 0` → `extension = ''`。
   - `".gitignore"` 的 `dot = 0` → 没有扩展名 → 新名不含点。
   - `"a."` 的 `dot = 1` → `extension = "."` → 新名 = `base + "."`。
   - `"a.tar.gz"` 的 `dot = 5` → `extension = ".gz"` → 新名 = `base + ".gz"`（`.tar` **不保留**）。
3. `room = max(1, 120 - extension 的码点数)`。
4. `base` 截断到 `room` 个码点。
5. 截断后 `base` 为空 → 返回 `''`（**不加扩展名**）；否则返回 `截断后的 base + extension`。

```ts
function withExtension(base: string, fileName: string): string {
  const dot = fileName.lastIndexOf('.')
  const extension = dot > 0 ? fileName.slice(dot) : ''
  const room = Math.max(1, 120 - [...extension].length)
  const trimmed = [...base].slice(0, room).join('')
  return trimmed === '' ? '' : trimmed + extension
}
```

> 最终文件名的长度上界 = `room + 扩展名码点数` ≤ `120`；`room` 最少为 1（扩展名超过 119 个码点时仍保留 1 个码点的主体）。

---

## 5. `addDuplicateSuffix(target: string, index: number): string`

在目标名里插入重名编号（`index ≥ 1`，**第二个同名从 `(1)` 开始**）。

1. `dot` = `target` 中**最后一个** `.` 的下标。
2. `dot <= 0` → `target + '(' + index + ')'`。
3. 否则 → `target[0..dot) + '(' + index + ')' + target[dot..]`。

| `target` | `index` | 结果 |
| :--- | :--- | :--- |
| `"张三.docx"` | `1` | `"张三(1).docx"` |
| `"张三"` | `1` | `"张三(1)"` |
| `"a.b.c"` | `2` | `"a.b(2).c"` |
| `".gitignore"` | `1` | `".gitignore(1)"`（`dot = 0` → 接在末尾） |

> 编号永远插在**最后一个点之前**；只按最后一个点切分，不考虑多点扩展名。

---

## 6. `plannedTarget(fileName, mapping, roster, segments): string`

算出**一个文件**的目标名（未编号、未去冲突）。返回 `''` 表示「生成不出名字」。

判定顺序：

1. `mapping` 不存在（该文件未映射）→ `''`。
2. `mapping.customName` 存在且 **trim 后非空** → 自定义名优先：
   - `base = sanitizeFileName(customName)`；`base === ''` → `''`；否则 `withExtension(base, fileName)`。
   - 自定义名同样会被清洗：非法字符删除、空白折叠、首尾点与空白去除。
   - `customName` 存在但 trim 后为空 → **视为没有自定义名**，继续走第 3 步（与现状一致）。
3. 否则按行号生成：
   - `roster` 为 `null` → `''`；
   - `mapping.rowIndex < 0` → `''`；
   - `roster.rows[rowIndex]` 不存在（行越界）→ `''`；
   - `base = buildNewName(segments, rowValues(roster.headers, row))`；`base === ''` → `''`；否则 `withExtension(base, fileName)`。

说明：

- 两条路径都用**原文件名**的扩展名。
- `rowIndex = -1` 且没有自定义名 → 必然 `''`（进 `EMPTY_TARGET`）。

---

## 7. `assignTargetNames(entries, mappings, roster, segments)`

给每个文件分配**最终**目标名：解决「谁占用谁」和「重名编号」。

### 7.1 步骤

1. 建 `fileName → mapping` 表；`mappings` 里出现重复 `fileName` 时以**最后一条**为准。
2. 逐个 `entry`（按 `entries` 顺序）算原始目标 `raw = plannedTarget(...)`。
3. **先占位**：对每个 `entry`，若 `raw === ''`（未映射或生成不出名字）**或** `raw` 与原名**完全相等** → 把该文件**原名的小写形式**放进占用集合 `occupied`。
   （即：不改名的文件先占住自己的名字，别人不能用。）
4. **再分配**（按 `entries` 顺序）：
   - 若 `raw === ''` 或 `raw` 与原名完全相等 → 目标名 = `raw`（即 `''` 或原名），编号索引 = `0`。
   - 否则：`candidate = raw`，`suffix = 0`；
     **只要** `candidate` 的小写形式已在 `occupied` 里 → `suffix += 1`，`candidate = addDuplicateSuffix(raw, suffix)`；
     循环结束后把 `candidate` 的小写形式加入 `occupied`；目标名 = `candidate`，编号索引 = `suffix`。
5. 输出与 `entries` **一一对应**、顺序 = `entries` 顺序的结果数组。

### 7.2 规则要点

| 规则 | 判定方式 | 说明 |
| :--- | :--- | :--- |
| 「是否等于原名」 | **完全相等**（区分大小写） | `A.docx` → `A.docx` 算不改名；`a.docx` 不算 |
| 「是否占用」 | **小写比较** | `Report` 与 `report` 互相占用；**三平台统一** |
| 编号起点 | 第二个同名 → `(1)` | 第三个 → `(2)`，依次递增；编号从 `raw` 重新生成，不是叠加 |
| 编号对象 | 原始目标 `raw` | 不对已编号的名字再编号 |

### 7.3 边界

- 编号后的候选名**恰好等于该文件自己的原名**时（例如原名 `张三_01(1).docx`、目标被编号成同名）→ 最终目标名与原名完全相等 → **不算改动**（不进 `pairs`，见 §8）。
- 未映射的文件也会占位（它的原名被别人撞到时，别人会被编号）。
- 互换改名（`a.docx → b.docx`、`b.docx → a.docx`）**不算冲突**：两个文件都在改名，谁也不占位。

---

## 8. `buildRenamePlan(entries, mappings, roster, segments, onConflict = 'suffix')`

产出 `{ pairs, problems, duplicateCount }`。

### 8.1 问题码

| 码 | 何时产生 | 是否进 `pairs` |
| :--- | :--- | :--- |
| `UNMAPPED` | 该文件没有映射 | 否 |
| `EMPTY_TARGET` | 有映射，但 `plannedTarget` 返回 `''` | 否 |
| `CONFLICT_SKIPPED` | `onConflict = 'skip'` 且该文件冲突 | 否 |
| `CONFLICT_BLOCKED` | `onConflict = 'fail'` 且该文件冲突 | 否（且整批 `pairs` 为空） |

- 目标名与原名完全相等的文件：**既不进 `pairs` 也不进 `problems`**（不算改动）。
- `problems` 的每一项是 `{ code, fileName }`；`UNMAPPED` / `EMPTY_TARGET` / `CONFLICT_*` 都带 `fileName`。
- core **不产出中文文案**；外壳按 `spec/messages/*.json` 的 `problem` 段映射，`CONFLICT_*` 文案里的 `{target}` 取该文件的原始目标名。

### 8.2 冲突判定

冲突是「**目标名集合**」的性质，先于策略判定：

- **占位名集合** = 所有「不改名」文件的**原名小写形式**（含未映射、生成不出名字、目标名等于原名这三类）。
- **期望名键** = 待改名文件的目标名的小写形式。
- 待改名文件**冲突** ⇔
  1. 期望名键落在占位名集合里（撞上不参与改名的现有文件），**或**
  2. 同一期望名键被 **≥ 2 个**待改名文件共享（互相撞名）。
- 同一期望名下的**全部**待改名文件都算冲突，**不按先后决胜**（见 §11 的说明）。

### 8.3 策略

| `onConflict` | 行为 |
| :--- | :--- |
| `'suffix'`（**默认**） | 按 §7 分配：撞名就编号（`(1)`、`(2)`…），**不算问题**；被编号的文件计入 `duplicateCount` |
| `'skip'` | 冲突文件 → `problems`（`CONFLICT_SKIPPED`），不进 `pairs`；**不冲突**的文件按其**原始目标名**改名（**不编号**）；`duplicateCount = 0` |
| `'fail'` | **整批阻断**：`pairs = []`（本来不冲突的文件也不改名）；冲突文件 → `problems`（`CONFLICT_BLOCKED`）；`UNMAPPED` / `EMPTY_TARGET` 照常进 `problems`；`duplicateCount = 0` |

> `onConflict` 只影响冲突的处理方式：`UNMAPPED` / `EMPTY_TARGET` 的判定与 `pairs` / `problems` 的顺序不受影响。

### 8.4 顺序与计数

- `pairs` 与 `problems` 都按 **`entries` 顺序**（不按字母序、不按映射顺序）。
- `duplicateCount` = 「因重名或撞名被编号」的文件数（`suffix` 模式专有；`skip` / `fail` 恒为 `0`）。
- `pairs` 只包含「最终目标名与原名不完全相等」的项。

### 8.5 结果形状

```ts
interface RenamePlanResult {
  pairs: RenamePair[]                  // 按 entries 顺序
  problems: Array<{ code: string, fileName?: string }>  // 按 entries 顺序
  duplicateCount: number
}
```

引擎可另返回与 `entries` 一一对应的中间分配结果（每项：原名、原始目标名、最终目标名、编号索引）供 UI 与 `{target}` 文案取用；它**不参与**一致性夹具断言。

---

## 9. 一致性夹具约定

### 9.1 `spec/conformance/naming.json`

```json
{
  "area": "naming",
  "cases": [
    {
      "id": "name-basic",
      "note": "中文一句话说明",
      "input": { "segments": [ … ], "values": { "姓名": "张三" } },
      "expected": { "newName": "张三-01" }
    }
  ]
}
```

`input` 三种形态，**按下面的顺序判定**：

| `input` 形态 | 断言 |
| :--- | :--- |
| `{ name: string }` | `sanitizeFileName(input.name) === expected.newName` |
| `{ roster, segments, limit? }` | `buildNamePreviews(roster, segments, limit ?? 8)`：`(rows[0]?.newName ?? '') === expected.newName` 且 `duplicateGroups === expected.duplicateGroups`（此形态下 `expected` **必须**含 `duplicateGroups`） |
| `{ segments, values }` | `buildNewName(segments, values) === expected.newName` |

- `expected = { newName: string }`；涉及重复预览的 case 追加 `duplicateGroups`。
- `buildNamePreviews` 的重名统计**基于全部行**（不只预览的前 `limit` 行）。
- `values` 是「表头 → 单元格值」的表；键缺失按空串。

### 9.2 `spec/conformance/plan.json`

```json
{
  "area": "plan",
  "cases": [
    {
      "id": "plan-basic",
      "note": "中文一句话说明",
      "input": {
        "entries": ["张三的作业.docx"],
        "mappings": [{ "fileName": "张三的作业.docx", "rowIndex": 0 }],
        "roster": { "headers": ["姓名"], "rows": [["张三"]], "source": "csv" },
        "segments": [{ "id": "f1", "kind": "field", "value": "姓名" }],
        "onConflict": "suffix"
      },
      "expected": {
        "pairs": [{ "from": "张三的作业.docx", "to": "张三.docx" }],
        "problems": [],
        "duplicateCount": 0
      }
    }
  ]
}
```

- `input.roster` 可以是 `null`（表示没有花名册）。
- `input.onConflict` 可省略，缺省按 `'suffix'` 处理。
- 断言：`pairs` 逐项相等（**含顺序**）、`problems` 逐项相等（**含顺序**）、`duplicateCount` 相等。

### 9.3 case id 清单

**naming**（11 个，前 9 个为手册 §6.2 必测项）：

`name-basic`、`name-trailing-separator`、`name-missing-field`、`name-illegal-chars`、
`name-whitespace-collapse`、`name-trim-dots`、`name-truncate-120-codepoints`、`name-empty-result`、
`name-preview-duplicates`、**`name-field-trim`**（增补）、**`name-no-segments`**（增补）

**plan**（21 个，前 17 个为手册 §6.2 必测项）：

`plan-basic`、`plan-unmapped`、`plan-empty-target`、`plan-same-name`、`plan-duplicate-suffix`、
`plan-suffix-with-extension`、`plan-suffix-no-extension`、`plan-case-insensitive-collision`、
`plan-collision-with-unchanged-file`、`plan-swap`、`plan-custom-name`、`plan-custom-illegal`、
`plan-long-base`、`plan-order`、`plan-conflict-skip`、`plan-conflict-fail`、`plan-duplicate-count`、
**`plan-default-conflict-suffix`**、**`plan-custom-priority`**、**`plan-mixed-problems`**、
**`plan-skip-unchanged-collision`**（以上 4 个为增补）

---

## 10. 与现状实现的差异（行为变更清单）

> 现状 = `src/lib/naming.ts` + `src/lib/renamePlan.ts`（Phase 1 迁移前）。

| # | 差异 | 影响的 case |
| :--- | :--- | :--- |
| 1 | **长度按码点**：现状 `sanitizeFileName` 用 `.slice(0,120)`（UTF-16 单元）、`withExtension` 用 `extension.length` 与 `base.slice(0, room)`（UTF-16 单元）；目标态按码点（TS `[...s].slice(0,120)`，Rust `chars().take(120)`）。emoji 等增补平面字符的主名会变长 | `name-truncate-120-codepoints`、`plan-long-base` |
| 2 | **问题改码**：现状 `problems[].reason` 是中文文案（`还没有映射到学生` / `生成不出新文件名，请检查格式或映射`）；目标态是 `problems[].code` ∈ {`UNMAPPED`,`EMPTY_TARGET`,`CONFLICT_SKIPPED`,`CONFLICT_BLOCKED`} | 所有带 `problems` 的 plan case |
| 3 | **新增 `onConflict`**：现状只有「自动编号」一种行为；目标态新增 `'skip'` / `'fail'` | `plan-conflict-skip`、`plan-conflict-fail`、`plan-skip-unchanged-collision` |
| 4 | **空白集显式化**：现状 TS 用 `\s`，恰好等于 `W`；Rust 侧若用 `\s` / `char::is_whitespace` 会多出 `U+0085`、少掉 `U+FEFF` | `name-whitespace-collapse`、`name-field-trim` |
| 5 | **计划结果形状**：现状 `RenamePlan` 只有 `pairs`（`types.ts`），`RenamePlanResult` 另有 `targets`；目标态统一 `{ pairs, problems, duplicateCount }`，`problems` 项为 `{ code, fileName }` | 全部 plan case |

不变的部分（与现状一致）：末尾分隔符保留、字段缺失按空串、非法字符集、去首尾点与空白、
大小写不敏感判重、第二个同名从 `(1)` 开始、`duplicateCount` 统计口径、互换改名不算冲突、
`pairs` / `problems` 按 `entries` 顺序。

---

## 11. 需要维护者确认的解释点

**「冲突」是集合性的，不按先后决胜。** 手册 §4.4 只写了「`'skip'` → 冲突文件进 problems」，
没有规定同一目标名下多个文件时谁胜出。本 spec 规定：**同一期望名下的全部待改名文件都算冲突**
（`'skip'` 时全部跳过、`'fail'` 时全部列出），只有 `'suffix'` 模式才「先到先得」（第一个拿原名，其余编号）。
这样 `'skip'` / `'fail'` 的判定与 `entries` 顺序无关，两端更容易一致；代价是 `'skip'` 下
「两个文件算出同一个名字」会导致两个都不改名。若维护者希望 `'skip'` 采用「第一个保留、其余跳过」，
需同步改 §8.2 与 `plan-conflict-skip` 夹具。

---

## 12. 实现要点速查

| 规则 | TypeScript | Rust |
| :--- | :--- | :--- |
| 码点截断 | `[...s].slice(0, n).join('')` | `s.chars().take(n).collect::<String>()` |
| 码点计数 | `[...s].length` | `s.chars().count()` |
| 小写键 | `s.toLowerCase()` | `s.to_lowercase()` |
| 显式空白集 | 正则字符类 | `is_ws(c)` 函数 |
| 非法字符 | `/[\\/:*?"<>|\u0000-\u001f]/g` | 逐字符判断 + `('\u{0}'..='\u{1f}')` |
| 去首尾点与空白 | 正则 `^[.W]+｜[.W]+$` | 逐字符从两端剥 |

两端**都不得**用 `.length` / `s.len()` 判断长度，**都不得**用内置 `\s` / `trim()` 判空白。
