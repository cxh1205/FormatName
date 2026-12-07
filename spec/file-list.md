# 文件列表解析、自然排序与文件名工具（file-list）

本文件定义四个纯函数族的**唯一**规则：文件列表解析、扩展名切分、自然排序、文件名工具。
桌面端（`crates/core`）与网页端（`packages/core-ts`）必须实现同一份规则，断言读取同一份夹具
`spec/conformance/file-list.json`。

- 本文件里的规则写到**可执行级别**：字符集、顺序、边界都写死，不允许出现「与 TS 保持一致」这类表述。
- 与其它 spec 的关系：
  - `spec/matching.md` 的匹配规则会调用 `stripExtension`（比较主名），**以本文件 §3 为准**，`matching` 侧不得另定义一份。
  - `spec/naming-and-plan.md` 的 `sanitizeFileName` / `withExtension` 负责生成新名字，与本文件 §3 的扩展名规则互不冲突（见 §3.3）。
- 改动本文件的任何规则，必须同步改 `spec/conformance/file-list.json`、两端实现、两端测试（TS `// @case <id>`，Rust `#[case("<id>")]`）与 `docs/CHANGELOG.md`。

---

## 1. 通用约定

### 1.1 字符与码点

1. 字符串一律按 **Unicode 码点**处理；本文中的「字符个数」「长度」都指**码点数**。
2. 「码点顺序」= 把字符串拆成码点序列，逐位比较码点数值；一方是另一方的前缀时，短者在前。
   - **不是** UTF-16 码元顺序。TypeScript 的 `a < b` 走 UTF-16 码元顺序（增补平面字符的代理对 `0xD800–0xDFFF` 排在 `0xE000–0xFFFF` 之前），与码点顺序不同；实现必须显式按码点比较（TS：`[...s]` 后逐个 `codePointAt(0)`；Rust：`chars()`）。
3. 「ASCII 大小写折叠」= 只把 `A`–`Z`（U+0041–U+005A）映射为 `a`–`z`（U+0061–U+007A），其余码点保持不变。
   非 ASCII 字母（`Ä`、`É`、全角 `Ａ` 等）**不折叠**。

### 1.2 空白集

「去首尾空白」使用的空白集（与 `spec/matching.md` §4.3 的空白集一致）：

```
U+0009 U+000A U+000B U+000C U+000D U+0020 U+00A0 U+1680
U+2000–U+200A U+2028 U+2029 U+202F U+205F U+3000 U+FEFF
```

- U+0020（普通空格）在空白集里，但**不是**非法文件名字符（见 §5.1）。
- U+FEFF（BOM）按空白处理；U+200B（零宽空格）不在空白集里，会被当作普通字符保留。

### 1.3 非法字符集

见 §5.1。命名阶段的 `sanitizeFileName` 使用同一组字符。

---

## 2. 文件列表解析

### 2.1 换行符

换行符 = `U+000A`（LF）或 `U+000D`（CR）；`CRLF`（`U+000D U+000A`）视作**一个**换行符。
按换行符切分文本，**末尾的空段也算一行**（例如 `"a\n"` 切成 `["a", ""]`）。

> 现状实现用 `text.split(/\r?\n/)`，单独的 `CR` 不分行；本 spec 要求 `CR` 也分行，见 §8。

### 2.2 `basenameOf(line) → string`

输入一行原始文本，返回「文件名部分」（不含目录）。

1. 去掉首尾空白（§1.2）。
2. 结果为空串 → 返回 `''`。
3. 用 `/`（U+002F）或 `\`（U+005C）切分（连续分隔符会产生空段；两种分隔符混用也照样切分）。
4. 取**最后一段**，再对这一段去掉首尾空白。
5. 返回该串（可能为空串）。

示例：

| 输入 | 输出 |
| :--- | :--- |
| `"  a/b/c.txt "` | `"c.txt"` |
| `"a\\b\\c.txt"` | `"c.txt"` |
| `"c.txt"` | `"c.txt"` |
| `"   "` | `""` |
| `"a/b/"` | `""`（最后一段是空串） |
| `"C:\\作业\\张三.docx"` | `"张三.docx"` |

### 2.3 `parseFileList(text) → string[]`

把用户粘贴的文本清洗成「不含路径的文件名数组」。

1. 按换行符（§2.1）切成行序列。
2. 每行按 §2.2 取文件名。
3. 文件名为空串 → **丢弃该行**（不产生空文件名）。
4. 与已出现过的文件名**精确相等**（区分大小写）→ **丢弃**，只保留第一次出现。
5. 输出顺序 = 首次出现顺序。

要点：

- **路径前缀一律剥离**：`/` 与 `\` 都算路径分隔符，不区分 Windows / POSIX（`C:\作业\张三.docx` 与 `/mnt/home/李四.pdf` 都得到文件名）。
- 不改大小写、不改扩展名、不排序。
- 去重按**剥离路径后的文件名**比较：`docs/a.txt` 与 `b.txt` 视为同名，只保留第一个。

### 2.4 `formatBytes(bytes) → string`

人类可读的文件大小（Web 端粘贴列表拿不到大小时返回空串）。

1. `bytes` 为 `undefined` 或 `NaN` → 返回 `''`。
2. `bytes < 1024` → `` `${bytes} B` ``（整数原样，无小数；负数也走这一分支，如 `-5 B`）。
3. `bytes < 1048576` → `` `${KB} KB` ``，其中 `KB = bytes / 1024`，保留**一位**小数。
4. 其余 → `` `${MB} MB` ``，其中 `MB = bytes / 1048576`，保留**一位**小数。

- 一位小数的取整规则：四舍五入，恰好落在 `0.05` 边界时取较大值（与 ECMAScript `Number.prototype.toFixed(1)` 一致）。
  因为 `bytes` 是整数，`bytes / 1024` 与 `bytes / 1048576` 都不会恰好落在 `0.05` 边界上，因此两端各自使用语言内置的「保留一位小数」也不会出现差异。
- 夹具里 `input.bytes` 为 `null` 表示「拿不到大小」（对应实现里的 `undefined`）；`NaN` 无法用 JSON 表达，由两端单元测试覆盖。

---

## 3. 扩展名

### 3.1 `extensionOf(name) → string`

返回**带点的扩展名**（小写）。没有扩展名时返回空串。

```
dot = name.lastIndexOf('.')
dot <= 0                  → ''                      // 没有点，或点在开头
否则                      → name.slice(dot).toLowerCase()   // 含点，转小写
```

示例：

| 输入 | 输出 | 说明 |
| :--- | :--- | :--- |
| `"张三.DOCX"` | `".docx"` | 含点、转小写 |
| `"a.b.c"` | `".c"` | 只取最后一个点之后 |
| `"张三"` | `""` | 没有点 |
| `".gitignore"` | `""` | 点在开头（`dot = 0`） |
| `"README."` | `"."` | 点在末尾，取到点本身 |
| `""` | `""` | 空串 |

> **已裁定（2026-12-08）**：本节按手册 §4.3「以 `src/lib/fileList.ts` 的现状为准」写成
> 「**含点、小写**」形态，与 `spec/matching.md` §4 一致；早先版本写的「不含点、保留大小写」作废。
> 理由：手册明确要求以现状为准，且 `extensionOf` 只是「切扩展名长度」的辅助函数，
> 大小写与是否含点都不影响匹配结果。计划域要保留原始大小写，由 `withExtension` 自己从原名取扩展名（§3.3）。

### 3.2 `stripExtension(name) → string`

去掉扩展名，只留主名。基于 §3.1 的 `extensionOf` 实现：

```
extension = extensionOf(name)
extension === ''   → name            // 没有扩展名，原样
否则                → name.slice(0, name.length - extension.length)
```

示例：

| 输入 | 输出 | 说明 |
| :--- | :--- | :--- |
| `"张三.docx"` | `"张三"` | |
| `"张三.tar.gz"` | `"张三.tar"` | 只去掉**最后一段**扩展名 |
| `"a.b.c"` | `"a.b"` | 同上 |
| `"张三"` | `"张三"` | 没有点，原样 |
| `".gitignore"` | `".gitignore"` | 点在开头，原样 |
| `"README."` | `"README"` | 点在末尾，扩展名就是 `"."` |

匹配侧（`spec/matching.md`）比较文件名时只取主名，用的就是本函数。

### 3.3 与命名规则的边界

- 本节的扩展名规则只服务于「取扩展名 / 去扩展名」。
- 生成新名字时保留**原扩展名（含点、含大小写）**：`withExtension(base, fileName)`（规则见
  `spec/naming-and-plan.md` §4）**自己**从原名取「带点扩展名」：`dot > 0` 即取 `fileName.slice(dot)`
  （`"a."` 的 `dot = 1` → 扩展名就是 `"."`，新名保留这个点）；
  `room = max(1, 120 - 该扩展名的码点数)`，`base` 截到 `room`；`base` 为空 → 返回 `''`。
- **`withExtension` 不调用 `extensionOf`**，因此 §3.1 的「转小写」只影响
  `extensionOf` / `stripExtension`，不影响新名字的扩展名；`withExtension` 保留原扩展名的原始大小写。

---

## 4. 自然排序

目标：让 `file2` 排在 `file10` 前面，同时保证**两端结果逐字节一致**。

### 4.1 分段

把字符串切成最长的连续段，段只有两类，交替出现：

- **数字段**：连续的 ASCII 数字 `0`–`9`。
- **文字段**：连续的非 ASCII 数字字符。

示例：

| 字符串 | 分段 |
| :--- | :--- |
| `"file10.txt"` | `["file", "10", ".txt"]` |
| `"第1章"` | `["第", "1", "章"]` |
| `"1.txt"` | `["1", ".txt"]` |
| `"a"` | `["a"]` |
| `""` | `[]` |

注意：只有 ASCII `0`–`9` 算数字段。`"第一章"`、`"١٢"`（阿拉伯-印度数字）里的字符属于文字段。

### 4.2 数字段比较

比较两个数字段 `x`（左）、`y`（右）：

1. 去掉前导零；全是零时记为 `"0"`。
2. 去零后的长度不同 → **长度长的数值大**（返回长度差）。
3. 长度相同 → 按码点（= ASCII 数字）字典序比较。
4. 完全相同 → 比较**原始长度**，短的在前（= 前导零少的在前）。

示例：`"2" < "10"`；`"3" < "0003" < "0010"`；`"0" < "00"`；`"7" < "007"`（数值相等 → 原始长度短的在前）。

大整数不转数字类型、不做数值转换，因此不存在浮点精度问题。

### 4.3 文字段比较

1. 先做 ASCII 大小写折叠（§1.1）。
2. 再按**码点顺序**比较（§1.1）。
3. 折叠后相同 → 该段视为**相同**，继续比较下一段（不再比较原字符的大小写）。

示例：`"a" < "B"`（折叠后 `a < b`）；`"A"` 与 `"a"` 视为相同；`"Ä"` 与 `"ä"` **不**视为相同（按码点 `0xC4 < 0xE4`）。

**不使用 `localeCompare`。** 原因：

- `crates/core` 的依赖只有 `serde` / `serde_json` / `calamine` / `csv` / `regex`，没有 ICU 排序库，无法实现 `zh-CN` 排序；
- locale 排序结果随 ICU 版本与平台变化，跨端不可复现，一致性夹具无法逐字节断言。

因此本规则是 **locale 无关**的：中文按码点排序（如 `"张三"` U+5F20 < `"李四"` U+674E），而不是按拼音。

### 4.4 `naturalCompare(left, right) → number`

1. `left === right` → 返回 `0`。
2. 取两者的分段（§4.1），逐位比较，最多比 `min(段数)` 段：
   1. 双方都是数字段 → 按 §4.2 比较；结果非 0 → 返回。
   2. 只有一方是数字段 → **数字段在前**（数字段是左 → `-1`，是右 → `1`）。
   3. 双方都是文字段 → 按 §4.3 比较；结果非 0 → 返回。
3. 分段数不同 → **段数少的在前**（返回段数差）。
4. 全部相同 → 返回 `0`（两串相等）。

完整示例（`"第10章"` vs `"第2章"`）：分段 `["第","10","章"]` vs `["第","2","章"]`；
第 1 段文字相同 → 第 2 段都是数字段 → `2 < 10` → `"第2章"` 在前。

### 4.5 `naturalSortBy(items, selector) → T[]`

1. 取每项的排序键 `key = selector(item)`（`selector` 的返回值按字符串处理）。
2. 按 `naturalCompare(key)` 升序排列；**比较结果为 0 时按原下标升序**（稳定排序）。
3. 返回**新数组**，不修改入参、不修改元素。

「比较结果为 0」包含两类：`key` 完全相同，以及 §4.3 折叠后相同（如 `"b.txt"` 与 `"B.txt"`）。
两类都保持原顺序，不允许用原字符再比一次大小。

### 4.6 排序结果示例

| 输入 | 输出 |
| :--- | :--- |
| `["file10.txt","file2.txt","file1.txt"]` | `["file1.txt","file2.txt","file10.txt"]` |
| `["第10章","第2章","第1章"]` | `["第1章","第2章","第10章"]` |
| `["0003.txt","3.txt","0010.txt"]` | `["3.txt","0003.txt","0010.txt"]` |
| `["b.txt","B.txt","a.txt"]` | `["a.txt","b.txt","B.txt"]`（`b.txt` 与 `B.txt` 相等，保持原顺序） |

---

## 5. 文件名工具

这些函数只**检测并提示**，不做清洗；清洗是 `spec/naming-and-plan.md` 里 `sanitizeFileName` 的事。

### 5.1 非法字符集

- **固定 9 个字符**（按此顺序，用于拼接展示清单）：
  `\`（U+005C）、`/`（U+002F）、`:`（U+003A）、`*`（U+002A）、`?`（U+003F）、
  `"`（U+0022）、`<`（U+003C）、`>`（U+003E）、`|`（U+007C）。
- **控制字符**：码点 < U+0020（即 U+0000–U+001F）也视为非法。
  - U+0020（空格）本身不是非法字符；U+007F（DEL）**不是**控制字符，不算非法。
- 判定按**码点**遍历：增补平面字符（如 emoji U+1F600）不是控制字符，不算非法。

### 5.2 `illegalCharsIn(value) → string[]`

1. 按码点顺序遍历 `value`。
2. 命中 §5.1 的字符（9 个固定字符或控制字符）→ 收集。
3. **去重，且保留首次出现顺序**。
4. 没有命中 → 返回 `[]`。

示例：`"张三/李四:01?"` → `["/", ":", "?"]`；`"a\\b*c\"d<e>f|g"` → `["\\", "*", "\"", "<", ">", "|"]`；`"正常名字"` → `[]`。

### 5.3 `hasIllegalChars(value) → boolean`

`illegalCharsIn(value).length > 0`。

### 5.4 `displayChar(char) → string`

- 参数是**单个码点**。
- 若是控制字符 → 返回 `"U+"` + 4 位**大写**十六进制（`U+0000`、`U+0001`、`U+001F`）。
- 否则原样返回该字符。

### 5.5 `illegalCharsLabel(chars) → string`

把每个字符按 §5.4 显示，再用 `、`（U+3001）连接。例：`["/", "?"]` → `"/、?"`；`["\u0001"]` → `"U+0001"`。

### 5.6 `findColumnIssues(roster) → Map<string, ColumnIssue>`

扫描花名册每一列的非法字符。

**判定条件**

1. `roster` 为 `null` → 返回空 Map。
2. 按表头顺序遍历第 `i` 列（`i` 从 0 到 `headers.length - 1`）：
   1. 逐行取值 `value = row[i]`；**行长度不足时按空串 `''` 处理**（缺列不算非法字符）。
   2. `found = illegalCharsIn(value)`；`found` 为空 → 该单元格不计入。
   3. 否则 `invalidCells += 1`，并把 `found` 里的字符按出现顺序追加到该列的 `chars`（去重、保留首次出现顺序）。
   4. 该列 `invalidCells === 0` → **该列不出现在结果里**（不是 `invalidCells = 0` 的条目）。
   5. 否则写入 `issues.set(header, { header, invalidCells, chars })`。
3. **表头重复时按 Map 语义覆盖**：后出现的同名列覆盖先出现的，前一列的统计丢失。

**返回结构**

```ts
interface ColumnIssue {
  header: string        // 表头原文
  invalidCells: number  // 该列里含非法字符的单元格数量
  chars: string[]       // 该列出现过的非法字符（去重、按首次出现顺序）
}
```

> **已裁定（2026-12-08）**：按 `AGENTS.md` §8「核心不产出文案」，`ColumnIssue` **不含 `message`**。
> 展示文案由外壳拼装：`该列有 {invalidCells} 个单元格包含文件名不支持的字符：{illegalCharsLabel(chars)}`
> （例：`invalidCells = 2`、`chars = ["/", "*"]` → `该列有 2 个单元格包含文件名不支持的字符：/、*`）。
> `displayChar` / `illegalCharsLabel` 属于展示辅助，保留在 core-ts 但不产出成句文案。

### 5.7 当前**不**检测的项（明确边界）

| 项 | 判定 | 原因 |
| :--- | :--- | :--- |
| 空白 | 单元格里的首尾空白、连续空白**不算** issue | 命名阶段由 `sanitizeFileName` 折叠空白并去掉首尾的点与空白；花名册单元格不是最终文件名 |
| 过长 | 单元格码点数 > 120 **不算** issue | 120 码点上限作用于**生成的新名字**（`sanitizeFileName` / `withExtension`），不是输入单元格 |
| 保留名（`CON`、`PRN` 等） | 不检测 | 本期不做 |

若将来要检测空白 / 过长，**新增字段**（不改动现有 4 个字段），并同步补夹具。

---

## 6. 夹具格式

`spec/conformance/file-list.json`，形状为 `{ "area": "file-list", "cases": [{ id, note, input, expected }] }`。
每个 case 只调用**一个**函数；`expected` 必须写全。

### 6.1 `expected` 字段表

| 函数 | `input` | `expected` |
| :--- | :--- | :--- |
| `parseFileList` | `{ text: string }` | `{ entries: string[] }` |
| `basenameOf` | `{ line: string }` | `{ basename: string }` |
| `extensionOf` | `{ name: string }` | `{ extension: string }` |
| `stripExtension` | `{ name: string }` | `{ name: string }` |
| `formatBytes` | `{ bytes: number \| null }`（`null` = 拿不到大小） | `{ text: string }` |
| `naturalSortBy` | `{ names: string[] }`（键 = 字符串本身） | `{ order: string[] }` |
| `naturalSortBy` | `{ items: object[], selectBy: string }`（键 = 指定字段） | `{ order: object[] }`（排序后的 items 原样） |
| `naturalCompare` | `{ left: string, right: string }` | `{ result: -1 \| 0 \| 1 }`（**只表示符号**，不比较数值大小） |
| `illegalCharsIn` | `{ value: string }` | `{ chars: string[] }` |
| `hasIllegalChars` | `{ value: string }` | `{ result: boolean }` |
| `displayChar` | `{ char: string }` | `{ text: string }` |
| `illegalCharsLabel` | `{ chars: string[] }` | `{ label: string }` |
| `findColumnIssues` | `{ roster: RosterData \| null }` | `{ issues: Array<{ header, invalidCells, chars }> }`（按列顺序，只含有问题的列；对应实现里的 Map 逐项展开） |

`RosterData` 结构：`{ headers: string[], rows: string[][], source: 'xlsx' \| 'csv' \| 'clipboard-html' \| 'clipboard-text' }`
（字段名以 `src/lib/types.ts` 为准）。

### 6.2 case id

现有 `src/lib/__tests__/{fileList,naturalSort,filename}.test.ts` 的断言已逐条迁入，
另按 `upgrade/UPGRADE-MANUAL.md` §6.2 补了 `filelist-crlf`、`filelist-blank-lines`、`filelist-path-prefix`、
`naturalsort-basic`、`naturalsort-case`、`naturalsort-cjk`、`naturalsort-stability`、
`filename-illegal-chars`、`filename-column-issues`。共 51 个 case，id 全局唯一。

---

## 7. 现状实现与本 spec 的差异（迁移必读）

以下 2 个 case 的期望值**与现状实现不同**，属于行为变更，迁移时必须改实现并记入 `docs/CHANGELOG.md`：

| case | 现状 | 本 spec |
| :--- | :--- | :--- |
| `filelist-cr-only` | `/\r?\n/` 切分，单独的 `CR` 不分行 → `["a.txt\rb.txt"]` | `CR` 也算换行 → `["a.txt", "b.txt"]` |
| `naturalsort-cjk` | `localeCompare('zh-CN')` → 中文按拼音：`["李四.txt", "张三.txt"]` | 码点顺序：`["张三.txt", "李四.txt"]` |

其余 49 个 case 与现状一致（`extensionOf` / `stripExtension` 已按 §3 的裁定保持现状形态）。

影响面：

- 自然排序改成码点顺序后，**网页端与桌面端第 5 步的中文文件名顺序会变**（从拼音序变成码点序）。
  理由：`crates/core` 不引入 ICU 排序库，`localeCompare` 的结果无法在两端复现；
  跨端一致性（G2）优先于本地排序习惯。

---

## 8. 与手册的冲突 / 待确认（已裁决）

1. **手册 §4.3 的「以现状为准」**：已按现状落地 —— `extensionOf` 返回**含点小写**扩展名，
   `stripExtension` 由它派生。本文件 §3.1/§3.2 已改写，4 个夹具同步改为现状值。
2. **手册 §4.3 的空白集**与本文件 §1.2 一致（已对齐）。
3. **手册 §4.4 的 `withExtension`** 用的是「带点扩展名」且 `dot > 0`；本文件 §3.1/§3.3 明确了两者的关系，不冲突。
4. **`AGENTS.md` §8「核心不产出文案」**：已按 §5.6 的裁定把 `message` 从 `ColumnIssue` 里去掉，
   文案由外壳拼装，夹具同步更新。
5. **`crates/core` 依赖不含 ICU 排序库**，因此自然排序必须是 locale 无关的码点顺序（§4.3）。
   如果坚持中文按拼音排序，需要给 `crates/core` 增加 ICU 依赖并接受「夹具随 ICU 版本漂移」的风险。
6. `parseFileList` 的 `CR`-only 分行（§2.1）同样是行为变更，需要在 `docs/CHANGELOG.md` 记录。
