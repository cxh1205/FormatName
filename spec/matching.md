# spec/matching.md — 文件名与花名册匹配

本文件是「文件名 ↔ 花名册行」匹配的**唯一规则来源**。桌面端 / CLI（Rust `crates/core`）与网页端
（`packages/core-ts`）必须实现同一份规则，行为由 `spec/conformance/matching.json` 的夹具逐条约束。

- 规则只依赖**文件名文本**与**花名册单元格文本**：不读文件内容，不按扩展名写业务分支。
- 匹配只决定「哪个文件对应哪一行」与「按格式能生成什么新名」；最终改名计划由 `spec/naming-and-plan.md` 负责。

---

## 1. 术语

| 词 | 含义 |
| :--- | :--- |
| 花名册 / roster | 解析并规范化后的表格：`headers` + `rows`（`rows` **不含**表头） |
| 关键词 / keyword | 用户勾选参与匹配的列，顺序即**优先级**（越靠前优先级越高） |
| 行 / row | `roster.rows` 中的一行，下标从 0 开始，`rowIndex` 即该下标 |
| 文件名 / entry | 用户给出的文件名（不含路径） |
| 归一化 | `normalizeForMatch` 的结果，见 §3 |

---

## 2. 数据契约

字段名以 `src/lib/types.ts` 为准，不得另起名字。

```ts
type MatchStatus = 'matched' | 'unmatched' | 'duplicate'

interface MatchResult {
  fileName: string          // 原样回显输入的文件名
  rowIndex: number          // 命中的行号；-1 表示未命中
  status: MatchStatus
  candidateRows: number[]   // 同分候选行号（升序、去重）；未命中时为 []
  matchedKeywords: string[] // 命中的关键词（= 列名），按优先级升序；未命中时为 []
  newName?: string          // 仅 status === 'matched' 时存在；主名，不含扩展名
}

interface RosterData {
  headers: string[]
  rows: string[][]
  source: 'xlsx' | 'csv' | 'clipboard-html' | 'clipboard-text'
}

interface FormatSegment {
  id: string
  kind: 'field' | 'separator'
  value: string             // kind==='field' 时是列名；kind==='separator' 时是分隔符原文
}
```

入口函数（两端同名同签名）：

```ts
matchFiles(
  entries: readonly string[],
  roster: RosterData | null,
  keywords: readonly string[],
  segments: readonly FormatSegment[],
): MatchResult[]
```

---

## 3. `normalizeForMatch`：归一化

```
normalizeForMatch(value: string): string
```

**固定三步，顺序不可调换**：

| 步 | 动作 |
| :--- | :--- |
| 1 | Unicode 小写（§3.1） |
| 2 | 删除**空白集**中的全部字符（§3.2） |
| 3 | 删除**分隔符集**中的全部字符（§3.3） |

每一步都是逐**码点**处理：小写在整串上做一次，删除按码点逐个过滤。

### 3.1 小写

- 使用 Unicode **无条件默认小写映射**（Unicode Default Case Conversion），不带 locale、不做土耳其语 `İ` 特例。
- **不做**大小写折叠（case folding）：`ß`（U+00DF）小写后仍是 `ß`，不变成 `ss`；`ẞ`（U+1E9E）小写后是 `ß`。
- 映射可能改变码点个数：`İ`（U+0130）小写后是 **两个**码点 `U+0069 U+0307`。
- 参考实现：TS `String.prototype.toLowerCase()`、Rust `str::to_lowercase()`（两者对上述各例结果一致）。

### 3.2 空白集（25 个码点，**显式枚举**）

```
U+0009  U+000A  U+000B  U+000C  U+000D  U+0020  U+00A0  U+1680
U+2000  U+2001  U+2002  U+2003  U+2004  U+2005  U+2006  U+2007
U+2008  U+2009  U+200A  U+2028  U+2029  U+202F  U+205F  U+3000
U+FEFF
```

即 `U+2000–U+200A` 逐个列出（含 `U+2007` 图行分隔符）。命中其中任一码点即**删除**，不是替换成空格。

### 3.3 分隔符集（17 个码点，**显式枚举**）

```
U+005F `_`    U+002D `-`    U+2013 `–`    U+2014 `—`    U+00B7 `·`
U+002E `.`    U+3001 `、`   U+002C `,`    U+FF0C `，`   U+0028 `(`
U+0029 `)`    U+FF08 `（`   U+FF09 `）`   U+005B `[`    U+005D `]`
U+3010 `【`   U+3011 `】`
```

命中其中任一码点即**删除**。注意 `U+3001`、`U+FF0C`、`U+FF08`、`U+FF09` 是**全角**逗号与括号，已在集合内。

### 3.4 明确**不**做的事

| 不做 | 后果 |
| :--- | :--- |
| 不做 NFKC / NFKD 折叠 | 全角数字 `２０２４` ≠ 半角 `2024`；全角字母 `Ａ` ≠ `A` |
| 不删除 `U+3001` 以外的其它标点 | `。`、`!`、`?`（ASCII 与全角）都参与比较 |
| 不折叠空白为单个空格 | 空白是**删除**，所以 `张 三` 与 `张三` 归一化后相同 |

> 例：`normalizeForMatch(' 张 三_01 ')` → `'张三01'`；`normalizeForMatch('Zhang San-01')` → `'zhangsan01'`。

---

## 4. `extensionOf` / `stripExtension`：扩展名

匹配时**先剥扩展名再归一化**，扩展名不参与比较。

### 4.1 `extensionOf(fileName): string`

规则（逐字来自 `src/lib/fileList.ts` 现状）：

1. `dot` = 文件名中**最后一个** `.` 的下标（从右往左找）。
2. `dot <= 0`（即没有 `.`，或 `.` 位于下标 0）→ 返回 `''`（**无扩展名**）。
3. 否则返回 `fileName.slice(dot)` 的**小写**形式。

例：`'张三.DOCX'` → `'.docx'`；`'a.b.c'` → `'.c'`；`'张三'` → `''`；`'.gitignore'` → `''`。

### 4.2 `stripExtension(fileName): string`

1. `ext = extensionOf(fileName)`。
2. `ext === ''` → 原样返回 `fileName`。
3. 否则返回 `fileName.slice(0, fileName.length - ext.length)`（按**长度**切分）。

因为只用到长度，`extensionOf` 的小写化**不影响** `stripExtension` 的结果。

例：`'张三.docx'` → `'张三'`；`'张三.tar.gz'` → `'张三.tar'`；`'张三'` → `'张三'`；`'.gitignore'` → `'.gitignore'`。

### 4.3 大小写：匹配域与计划域不是同一件事（易错点）

- **匹配域**：`extensionOf` 返回**小写**扩展名；扩展名整体被剥掉，`.docx` / `.DOCX` / 无扩展名 / `a.b.c` 一律只比主名。
- **计划域**：`spec/naming-and-plan.md` 的 `withExtension(base, fileName)` 需要**保留扩展名原始大小写**
  （`.DOCX` 仍是 `.DOCX`），它必须**直接从原名取扩展名**，不得使用 `extensionOf` 的小写结果。

---

## 5. `includesValue(text, value): boolean`

`text` 与 `value` 都必须**已经归一化**（§3）。判定顺序：

1. `value === ''` → `false`（空取值不命中任何文件）。
2. `value` **全部是 ASCII 数字**（`U+0030`–`U+0039`，且至少 1 位）→ 走**数字边界**规则（§5.1）。
3. 否则 → `text.includes(value)`（普通子串包含，允许出现在任意位置）。

> 注意：「纯数字」判定只认 ASCII `0`–`9`。`value` 含非 ASCII 数字（如全角 `１`）时走普通子串规则。

### 5.1 数字边界规则

从左往右**遍历 `value` 在 `text` 中的每一次出现**（允许重叠），对每一次出现判定：

- 左邻字符 = 出现位置的前一个码点；右邻字符 = 出现结束位置的后一个码点。
- **左邻不是 ASCII 数字，且右邻不是 ASCII 数字** → 命中，返回 `true`。
- 越界（出现在串首 / 串尾）视为「满足该侧不是数字」。
- 只要有一次出现满足条件就命中；全部不满足则 `false`。

例（`text` 为归一化后的文件名主名）：

| text | value | 结果 | 原因 |
| :--- | :--- | :--- | :--- |
| `张三01` | `01` | `true` | 左邻 `张`、右邻越界 |
| `20190101` | `01` | `false` | 两次出现的左邻都是数字 |
| `1901` | `01` | `false` | 左邻 `9` 是数字 |
| `2024001` | `2024001` | `true` | 两侧越界 |
| `20240011` | `2024001` | `false` | 右邻 `1` 是数字 |
| `20190101张三` | `01` | `false` | 两次出现的左邻都是数字 |
| `张三的作业` | `张三` | `true` | 非纯数字 → 子串包含 |

---

## 6. 逐行打分与选行

### 6.1 关键词优先级

- 关键词的**优先级 = 它在 `keywords` 数组中的下标**（从 0 开始，越小越优先）。
- `keywords` 里**不在 `roster.headers` 中**的关键词被**剔除**：不参与打分、不进入 `matchedKeywords`。
  剔除**不改变**其余关键词的下标（优先级按原下标计算）。
- 若 `roster === null`，或 `keywords` 为空，或剔除后一个都不剩 → 所有 entry 全部 `unmatched`（§8）。

### 6.2 每个文件对每一行的得分

对文件 `f` 与行 `i`：

| 量 | 定义 |
| :--- | :--- |
| `matchedCount(i)` | 命中的关键词个数（同一关键词只计一次） |
| `firstPriority(i)` | 命中关键词中**最小的优先级下标**；一个都没命中时记为 +∞ |
| `matchedKeywords(i)` | 命中关键词的**列名**，按优先级升序 |

逐个关键词判定（对每行独立进行）：

```
value = normalizeForMatch(row[该关键词对应的列] ?? '')
命中 ⟺ includesValue(normalizeForMatch(stripExtension(fileName)), value)
```

### 6.3 选行

1. 候选 = 所有 `matchedCount > 0` 的行。
2. 候选为空 → 该文件 `unmatched`（§8）。
3. `bestCount` = 候选中 `matchedCount` 的最大值；保留 `matchedCount == bestCount` 的行。
4. `bestPriority` = 上述行中 `firstPriority` 的最小值；再保留 `firstPriority == bestPriority` 的行 → **并列行**。
5. 并列行只有 1 行 → `status='matched'`，`rowIndex` = 该行号，`candidateRows=[rowIndex]`，
   `matchedKeywords` = 该行的命中关键词。
6. 并列行 > 1 行 → `status='duplicate'`，`rowIndex` = **行号最小的并列行**（仅作建议值），
   `candidateRows` = 全部并列行号（**升序、去重**），`matchedKeywords` = 行号最小的并列行的命中关键词。

> 「命中数优先，其次优先级」：命中 2 列的行永远胜过只命中 1 列但优先级更高的行。

---

## 7. 跨文件冲突

在**全部文件**都算完 §6 之后做一次冲突扫描：

1. 统计每个行号被多少个 `status='matched'` 的文件命中。
2. 若某行被 **≥ 2 个**文件命中，则**这些文件全部**降级：
   - `status` 改为 `'duplicate'`；
   - `newName` **置空**（不生成新名）；
   - `rowIndex` **保持不变**（仍是该行）；
   - `candidateRows` **保持不变**（仍是 `[rowIndex]`）；
   - `matchedKeywords` **保持不变**。
3. `status='duplicate'`（同分候选）或 `'unmatched'` 的文件不参与冲突统计。

例：`['张三.docx', '张三的作业.pdf']` 对同一行 → 两个文件都是 `duplicate`，都没有 `newName`。

---

## 8. 未命中与早退

`status='unmatched'` 时的**固定**取值：

| 字段 | 值 |
| :--- | :--- |
| `rowIndex` | `-1` |
| `candidateRows` | `[]` |
| `matchedKeywords` | `[]` |
| `newName` | 不出现（省略） |

以下情况**全部** entry 都是 `unmatched`：

| 条件 | 说明 |
| :--- | :--- |
| `roster === null` | 没有花名册 |
| `keywords.length === 0` | 没勾选关键词 |
| `keywords` 里没有一个出现在 `roster.headers` | 关键词列不存在，等价于没勾选 |

`entries` 为空数组时返回空数组。

---

## 9. `matchedKeywords`

- 内容是**列名**（即 `keywords` 里的字符串），不是单元格取值。
- 只包含**真正命中**的关键词：空单元格（取值归一化后为 `''`）不算命中。
- 顺序 = **优先级升序**（即 `keywords` 数组中的下标升序）。
- 结果取自**最终选中的那一行**（§6.3 步骤 5 / 6），不是所有候选行的并集。
- `unmatched` 时为空数组；`duplicate` 时取行号最小的并列行的命中关键词。

> **实现要点**：命中关键词的**名字**必须来自该关键词本身，不能用「过滤后列数组的下标」去回取 `keywords`。
> 例：`keywords = ['不存在的列', '姓名']` 且表头含「姓名」时，命中结果必须是 `['姓名']`。

---

## 10. `newName`：按格式生成

### 10.1 生成时机

**只有最终 `status === 'matched'` 才生成 `newName`**；`unmatched` 与 `duplicate` 一律不出现该字段。

### 10.2 拼装

取命中行 `row = roster.rows[rowIndex]`，按 `segments` 的**数组顺序**逐段拼成字符串：

| 段 | 取值 |
| :--- | :--- |
| `kind === 'field'` | `values[segment.value].trim()`；`values[header]` 取 `row` 中该表头对应的单元格并 `trim`；`segment.value` **不在 `roster.headers` 里** → 空串 |
| `kind === 'separator'` | `segment.value` **原样**保留（含首尾空白、含结尾分隔符） |

拼接完成后整体交给 `sanitizeFileName`（§10.3）。

> `newName` 是**主名**，**不含扩展名**。扩展名由计划域的 `withExtension` 追加（见 `spec/naming-and-plan.md`）。

### 10.3 `sanitizeFileName(name): string`

四步，**顺序不可调换**：

1. **删除非法字符**：
   `U+005C \`、`U+002F /`、`U+003A :`、`U+002A *`、`U+003F ?`、`U+0022 "`、`U+003C <`、`U+003E >`、`U+007C |`，
   以及 `U+0000`–`U+001F` 的全部控制字符。
2. **折叠空白**：把「空白集」（§3.2）里**连续**出现的字符替换成**一个** `U+0020` 空格。
3. **去首尾**：反复删除字符串首尾的 `U+002E .` 与空白集字符。
4. **截断**：保留前 **120 个 Unicode 码点**（不是 UTF-16 码元），其余丢弃。
   - TS：`[...s].slice(0, 120).join('')`；Rust：`s.chars().take(120).collect::<String>()`。
   - 例：121 个 emoji → 保留 120 个 emoji（若按 UTF-16 码元截断只会剩 60 个 —— 那是现状行为，本规范已改）。

### 10.4 与取值的关系

- **匹配**用归一化后的取值（去空白、去分隔符、小写）。
- **生成新名**用**原始取值**（只 `trim` 首尾空白），内部的空格与分隔符**原样保留**。

例：花名册单元格 `" 张 三 "` → 匹配时等价于 `张三`；生成的新名是 `"张 三"`（中间空格保留）。

---

## 11. 不进 core 的部分

- **`rowLabel(roster, rowIndex, keywords)`** 属于**界面展示拼装**（把一行按关键词顺序拼成「张三 · 01」这样的文本），
  **不进 core**，不进本文件的夹具，由前端 / CLI 外壳自行拼装。
- 同理，第 5 步界面上的「未命中 / 重复 / 已匹配」文案由外壳按 `spec/messages/*.json` 映射，core 只给状态码。

---

## 12. 输出顺序与不变量

- 返回数组与 `entries` **一一对应、同序**；`entries` 里的重复文件名也逐个返回（不去重）。
- 不变量（两端测试都应断言）：

| 条件 | 不变量 |
| :--- | :--- |
| `status='unmatched'` | `rowIndex === -1` ∧ `candidateRows === []` ∧ `matchedKeywords === []` ∧ 无 `newName` |
| `status='matched'` | `candidateRows === [rowIndex]` ∧ `newName` 存在（可能是空串） |
| `status='duplicate'` | `candidateRows` 非空且升序去重 ∧ `rowIndex === min(candidateRows)` ∧ 无 `newName` |
| 全部 | `matchedKeywords ⊆ keywords`，且按 `keywords` 下标升序 |

---

## 13. 一致性夹具

夹具文件：`spec/conformance/matching.json`（`area = "matching"`）。
两端测试读同一份 JSON，逐 `id` 断言，断言处标注 case id（TS `// @case <id>`、Rust `#[case("<id>")]`）。

| case id | 覆盖的规则 |
| :--- | :--- |
| `match-exact-name` | 完全同名命中唯一行并生成新名 |
| `match-id-in-name` | 文件名同时含姓名与学号，两列都命中，命中关键词按优先级升序 |
| `match-case-insensitive` | 英文字母大小写不参与比较（§3.1） |
| `match-separator-insensitive` | 分隔符集里的字符不参与比较（§3.3） |
| `match-fullwidth` | 全角空格 `U+3000`、全角括号按空白集 / 分隔符集处理（§3.2、§3.3） |
| `match-numeric-boundary` | 纯数字关键词的数字边界：`01` 不命中 `20190101`，`2024001` 命中（§5.1） |
| `match-numeric-boundary-edge` | 数字在开头 / 结尾时越界视为满足；相邻字符仍是数字则不命中（§5.1） |
| `match-extension-ignored` | `.docx` / `.DOCX` / 无扩展名 / `a.b.c` 都只比主名（§4） |
| `match-priority` | 命中数相同时按优先级决定（§6.3） |
| `match-count-beats-priority` | 命中数优先于优先级（§6.3） |
| `match-duplicate-candidates` | 同分候选 → `duplicate` + `candidateRows`（§6.3 步骤 6） |
| `match-cross-file-conflict` | 多文件命中同一行 → 全部降级 `duplicate`（§7） |
| `match-unmatched` | 未命中的固定字段（§8） |
| `match-empty-keywords` | 空关键词 → 全部 `unmatched`（§8） |
| `match-null-roster` | 无花名册 → 全部 `unmatched`（§8） |
| `match-unknown-keyword` | 关键词列不存在 → 全部 `unmatched`（§6.1、§8） |
| `match-empty-value` | 空单元格不命中、不计入命中关键词（§5、§9） |
| `match-whitespace-in-value` | 取值含空白：匹配用归一化值，新名用 trim 后的原值（§10.4） |
| `match-emoji-name` | emoji 按码点参与匹配与展示（§3、§10.3） |
| `match-new-name-generated` | 按分段生成新名：字段段 trim、分隔符段原样（§10.2） |
| `match-keyword-not-in-roster-mixed` | 增补：剔除无效关键词后，命中关键词的名字不能错位（§9） |
| `match-fullwidth-digits-not-folded` | 增补：不做 NFKC 折叠，全角数字 ≠ 半角数字（§3.4） |
| `match-new-name-truncate-codepoints` | 增补：按 120 个 Unicode 码点截断，不是 UTF-16 码元（§10.3 步骤 4） |
| `match-value-contains-separator` | 增补：取值里的分隔符匹配时去掉、生成新名时保留（§10.4） |
| `match-numeric-boundary-multi-keyword` | 增补：手册附录 A 的输入，按 §7 跨文件冲突规则判定（见 §14.2） |

---

## 14. 与现状实现 / 手册的差异

### 14.1 与现状实现（`src/lib/matching.ts`、`src/lib/naming.ts`）的差异

| # | 差异 | 说明 |
| :--- | :--- | :--- |
| 1 | `matchedKeywords` 的名字 | **现状有 bug**：关键词被过滤后用「过滤后列数组的下标」回取 `keywords`，名字会错位（`['不存在的列','姓名']` → 现状输出 `['不存在的列']`）。本规范按**真实关键词名**输出。 |
| 2 | 截断长度 | **现状按 UTF-16 码元** `slice(0, 120)`（121 个 emoji 只剩 60 个）；本规范按 **120 个 Unicode 码点**。 |
| 3 | 空白集 / 分隔符集 | 现状用 JS 正则 `\s` 与字符类；本规范**显式枚举码点**。集合内容与现状一致（JS `\s` 恰好等于 §3.2 的 25 个码点），行为无差异，只是把「靠语言默认」变成「写死」。 |
| 4 | `extensionOf` 大小写 | 现状返回**小写**扩展名；本规范沿用现状（§4.1）。计划域要保留原大小写，见 §4.3。 |

### 14.2 与升级手册的冲突（需维护者裁决）

- **手册附录 A 的示例与 §4.3 冲突**：附录 A 的 `match-numeric-boundary` 示例里，两个文件都命中同一行，
  期望却写成 `status="matched"` 且都有 `newName`；而 §4.3（及本规范 §7）要求
  「多个文件命中同一行 → 全部降级为 `duplicate` 且 `newName` 置空」。
  **本规范按 §4.3 走**，并把附录 A 的原始输入固化为夹具 `match-numeric-boundary-multi-keyword`，
  其 `note` 里写明了差异。建议后续修订附录 A 的示例，避免实现时按示例写出错误的期望。
- **§4.3 与 §4.4 对扩展名大小写的表述不同**：§4.3 说 `extensionOf` / `stripExtension` 以现状为准（现状返回小写），
  §4.4 说 `withExtension` 的扩展名保留大小写。本规范按 §4.3 写 `extensionOf`（小写），
  并在 §4.3 明确划清两个域的边界。
