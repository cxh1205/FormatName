# 关键词策略（列统计与关键词推荐）

> 适用范围：第 2 步「选关键词」的全部领域规则。
> 本文件是**可执行级契约**：阈值、字符集、判定顺序、边界值都写死，Web 引擎（`packages/core-ts`）与桌面 / CLI（`crates/core`）必须逐字段一致。
> 与现状（`src/lib/keywords.ts`、`src/lib/keywordStrategy.ts`）不同的行为在 §6 逐条列出，Phase 5 需据此补 `docs/CHANGELOG.md`。
> 一致性夹具：`spec/conformance/keywords-stats.json`（6 个 case）、`spec/conformance/keyword-recommend.json`（18 个 case）。两端测试读同一份 JSON，逐 `id` 断言。

---

## 0. 数据契约

字段名以 `src/lib/types.ts` 为准，两端与夹具**不得另起名字**。

### 0.1 RosterColumnStats（第 2 步的列统计卡片）

```ts
interface RosterColumnStats {
  index: number          // 列下标，从 0 开始，等于表头在 headers 中的位置
  header: string         // 表头原文
  nonEmpty: number       // 非空单元格数
  unique: number         // 去重后的非空取值个数
  duplicateGroups: number // 出现次数 ≥ 2 的不同取值个数
  nonEmptyRate: number   // 非空率，取值 0–1，不四舍五入
  allNumeric: boolean    // 非空取值是否全部为纯数字
  maxDigits: number      // 纯数字列的最大位数；非纯数字列为 0
  maxLength: number      // 非空取值中的最大码点数（Unicode 码点）
}
```

### 0.2 KeywordPolicy（阈值与开关）

```ts
interface KeywordPolicy {
  shortNumericDigits: number       // 默认 3
  longTextLimit: number            // 默认 24
  maxColumns: number | null        // 默认 null（不限制）
  includeDuplicateColumns: boolean // 默认 false
  numbering: 'priority' | 'quality' // 默认 'priority'
}
```

### 0.3 KeywordRecommendation（推荐结果）

```ts
interface KeywordRecommendation {
  headers: string[]
  reasonCode: 'RECOMMENDED' | 'FALLBACK_UNIQUE' | 'NONE'
  count: number
  skipped: Array<{
    header: string
    reasonCode: 'SERIAL' | 'SHORT_NUMERIC' | 'DATE' | 'LONG_TEXT' | 'EMPTY'
  }>
  policy: KeywordPolicy   // 最终生效的策略（已补齐默认值）
}
```

- `count` 恒等于 `headers.length`（三种 `reasonCode` 都成立）。
- `skipped` 的 `reasonCode` 里 `EMPTY` **永远不会出现**：`unique === 0` 的列既不推荐也不进 `skipped`（§2.2）。该码保留在类型里仅供 CLI `--explain` 说明文本使用。
- 核心只产出**码**，文案由外壳按 `spec/messages/{zh-CN,zh-TW,en}.json` 映射；核心不得输出中文。

### 0.4 入口函数

| 能力 | TypeScript | Rust |
| :--- | :--- | :--- |
| 列统计 | `columnStats(roster: RosterData): RosterColumnStats[]` | `column_stats(&RosterData) -> Vec<RosterColumnStats>` |
| 关键词推荐 | `recommendKeywords(stats: readonly RosterColumnStats[], policy?: KeywordPolicy): KeywordRecommendation` | `recommend_keywords(&[RosterColumnStats], Option<&KeywordPolicy>) -> KeywordRecommendation` |

---

## 1. 列统计 `columnStats`

**输入**：`headers: string[]` 与 `rows: string[][]`（`rows` **不含表头**）。
**输出**：与 `headers` 等长、同序的 `RosterColumnStats[]`（`stats[i].index === i`，`stats[i].header === headers[i]`）。

### 1.1 取值与清洗

1. 单元格取值：`cell = row[index] ?? ''`（行宽不足时视为空串）。
2. 裁掉首尾空白，得到 `value`。**空白集显式枚举**（两端一致，等价于 JavaScript 的 `String.prototype.trim`）：

   ```
   U+0009 U+000A U+000B U+000C U+000D U+0020 U+00A0 U+1680
   U+2000–U+200A U+2028 U+2029 U+202F U+205F U+3000 U+FEFF
   ```

   Rust 端**必须按此集合显式裁剪**，不得直接用 `str::trim()`——`char::is_whitespace` 多含 `U+0085`，且不含 `U+FEFF`，两端会漂移。
3. `value === ''` 的单元格是**空值**：不计入 `nonEmpty`、不参与唯一性统计、不计入 `maxDigits` / `maxLength`。
4. 空白只出现在首尾时按「首尾空白裁掉」处理；**中间的空白保留**（`"张 三"` 是 3 个码点、是一个非空取值）。
5. 唯一性比较用**裁剪后的 `value` 精确比较**（区分大小写、全角半角不做折叠）：`" 张三 "` 与 `"张三"` 是同一个取值。

### 1.2 逐字段定义

设该列的非空取值集合为 `V`（`V` 是按行序排列的数组，含重复），`|V| = nonEmpty`，`rows.length = total`。

| 字段 | 定义 | 边界 |
| :--- | :--- | :--- |
| `nonEmpty` | `\|V\|` | `total === 0` 时为 0 |
| `unique` | `V` 中不同取值的个数 | 全空列时为 0 |
| `duplicateGroups` | `V` 中**出现次数 ≥ 2** 的不同取值个数 | 全空列时为 0；`unique` 与 `duplicateGroups` 不互斥（`unique = 出现 1 次的取值数 + duplicateGroups`） |
| `nonEmptyRate` | `nonEmpty / total`；`total === 0` 时为 `0` | **不四舍五入**，不取百分比整数；`total === 0` 时不是 `NaN` |
| `allNumeric` | `V` 非空 **且** 每个 `value` 都匹配 `^[0-9]+$` | 空列（`V` 为空）时为 `false`（不是「空集全真」）；只认 ASCII `0–9`，不含符号、正负号、小数点、千分位、全角数字 |
| `maxDigits` | `allNumeric` 时为 `V` 中取值的**最大位数**（纯数字串的码点数）；否则为 `0` | `"001"` → 3；`"12345"` → 5 |
| `maxLength` | `V` 中取值的**最大 Unicode 码点数** | 空列时为 0；见 §1.3 |

- `maxDigits` 与 `maxLength` 都按**码点**计；纯数字列因为只有 ASCII 数字，两者在数值上相同。
- `allNumeric` 的判定只看**非空取值**；空单元格不参与。

### 1.3 `maxLength` 按 Unicode 码点计（行为变更）

- `maxLength` 统计的是 **Unicode 码点（code point）** 数，**不是 UTF-16 码元（code unit）** 数，也**不是字形簇（grapheme cluster）** 数。
- TS 实现：`[...value].length`（或 `Array.from(value).length`）；Rust 实现：`value.chars().count()`。
- 示例：
  - `"😀"`（U+1F600）→ **1** 个码点（UTF-16 单元数是 2）。
  - `"😀😀"` → 2 个码点。
  - `"e" + U+0301`（组合字符）→ **2** 个码点（不是 1 个字形簇）。
  - `"😀ab"` → 3 个码点。
- 现状实现用 `value.length`（UTF-16 单元），因此 emoji 列会多算，**这是行为变更**，必须写进 CHANGELOG。
- 关联规则：命名侧的 `sanitizeFileName` 截断 120 码点（见 `spec/naming-and-plan.md`）与此处口径一致。

---

## 2. 关键词推荐 `recommendKeywords`

### 2.1 策略解析（policy 生效值）

1. `policy` 省略 → 全部取默认值。
2. `policy` 给出 → **逐字段覆盖**默认值；未给出的字段取默认值。
3. 字段的合法值与非法值处理：

| 字段 | 合法值 | 非法值处理 |
| :--- | :--- | :--- |
| `shortNumericDigits` | 整数 ≥ 0 | `null` / `undefined` → 默认 3；非整数 → 取 `floor`；负数 → 视作 0（任何纯数字列都会被跳过） |
| `longTextLimit` | 整数 ≥ 0 | `null` / `undefined` → 默认 24；非整数 → 取 `floor`；负数 → 视作 0 |
| `maxColumns` | `null`（不限制）或整数 ≥ 1 | `null` / `undefined` → 不限制；非整数 → 取 `floor`；`< 1` 或非有限数 → 视作 `null`（不限制） |
| `includeDuplicateColumns` | `true` / `false` | 非布尔 → 默认 `false` |
| `numbering` | `'priority'` / `'quality'` | 其它值 → 默认 `'priority'` |

4. 返回值里的 `policy` 字段写**最终生效值**（已补齐默认值），不是调用方传入的原始对象。

### 2.2 判定顺序（逐列，短路求值）

对每一列按下面的顺序判定，**命中即止**，不再继续往下判：

```
1. EMPTY         : unique === 0                                   → 既不推荐，也不进 skipped（整列丢弃）
2. SERIAL        : 表头命中 SERIAL 正则                          → skipped，reasonCode = SERIAL
3. SHORT_NUMERIC : allNumeric && maxDigits <= shortNumericDigits  → skipped，reasonCode = SHORT_NUMERIC
4. DATE          : 表头命中 DATE 正则                             → skipped，reasonCode = DATE
   ── 以上四步都没命中的列进入 usable，进入 §2.3 的归类 ──
5. 归类：命中 NAME → name；否则命中 ID → id；
         否则（其余列）duplicateGroups === 0 且 maxLength > longTextLimit
                                              → skipped，reasonCode = LONG_TEXT
         否则（其余列）duplicateGroups === 0   → unique
         否则（其余列）duplicateGroups > 0      → duplicates
```

要点：

- **EMPTY 最优先**：`unique === 0` 的列**不再参与任何后续判定**。即使它的表头命中序号正则（表头就叫「序号」但整列为空），也**不进 `skipped`**（夹具 `rec-empty-column-ignored`）。
- **SHORT_NUMERIC 早于 id/name 归类**：表头是「编号」「工号」但取值是 3 位以内纯数字的列，按 `SHORT_NUMERIC` 跳过，**不会**被当成号码类推荐（夹具 `rec-skip-short-numeric`）。
- **DATE 早于 id/name 归类**：表头是「入学日期」「出生日期」的列一律按 `DATE` 跳过，即使取值唯一（夹具 `rec-skip-date`）。
- **LONG_TEXT 只作用于「其余」列**（既不是 id 也不是 name 的列）：号码类、姓名类列不会因为文本长而被跳过。

### 2.3 归类（usable 列）

设 `usable` = 通过 §2.2 第 1–4 步（EMPTY / SERIAL / SHORT_NUMERIC / DATE）未被跳过的列。
**LONG_TEXT 是在归类阶段才判定的，因此被 LONG_TEXT 跳过的列仍然留在 `usable` 里**（它只是没进 `unique` 类），详见 §2.6 与 §6 C8。

按**表头正则**（表头原文，非锚定搜索，大小写不敏感）归类：

| 类别 | 判定条件 | 优先级 |
| :--- | :--- | :--- |
| `name` | 命中 NAME 正则 | 2 |
| `id` | **未**命中 NAME 正则 **且** 命中 ID 正则 | 1 |
| `unique` | 既不命中 NAME 也不命中 ID，且 `duplicateGroups === 0` 且 `maxLength <= longTextLimit` | 3 |
| `duplicates`（其余有重复值的列） | 既不命中 NAME 也不命中 ID，且 `duplicateGroups > 0` | 不推荐（除非 `includeDuplicateColumns = true`） |

- **姓名优先**：同时命中 NAME 与 ID 正则的列归 `name`（优先级 2），**不是** `id`（夹具 `rec-id-name-both`，表头「姓名编号」）。
- `unique` 类的 `maxLength <= longTextLimit` 与 LONG_TEXT 互为补集：既不是 id/name、又无重复的列，要么超长被 LONG_TEXT 跳过，要么进入 `unique` 类。
- `duplicates` 类的列**既不推荐也不进 `skipped`**（`skipped` 只收 SERIAL / SHORT_NUMERIC / DATE / LONG_TEXT 四种原因）。它们只是「没被勾选」。
- `duplicateGroups > 0` 且文本很长的列仍属于 `duplicates`（LONG_TEXT 要求 `duplicateGroups === 0`），不会被 LONG_TEXT 跳过。

### 2.4 排序与组内顺序

**`byQuality`（组内排序，全文唯一定义）**：

```
1. nonEmptyRate 降序
2. unique 降序
3. index 升序
```

`index` 互不相同，因此 `byQuality` 是**全序**，不存在并列歧义。

**`numbering = 'priority'`（默认）**：推荐顺序为 `id → name → unique`，每组内部按 `byQuality` 排序。

**`numbering = 'quality'`**：把 `id + name + unique` 合并后整体按 `byQuality` 排序，**不区分三类**（夹具 `policy-numbering-quality`）。

**追加重复列**：当 `includeDuplicateColumns = true` 时，把 `duplicates` 类的列按 `byQuality` 排序后**追加到推荐列表末尾**（两种 `numbering` 都一样，追加永远在末尾）。

**截断**：当 `maxColumns` 非 `null` 时，对**最终推荐列表**（`id + name + unique`（+ 追加的重复列），已按 `numbering` 排好序）取前 `maxColumns` 个。即 `maxColumns` 是推荐列数的**硬上限**，先追加再截断。

**推荐列数不再限制 3 列**：所有符合条件的列都会进推荐列表（夹具 `rec-all-unique-columns`）。

### 2.5 `skipped` 的顺序

- `skipped` 里的列**互不重复**（每列最多一条）。
- 一列若同时满足多个跳过原因，只记**第一个命中**的原因，顺序按 §2.2：`SERIAL` → `SHORT_NUMERIC` → `DATE` → `LONG_TEXT`。
- `skipped` 整体按 `byQuality` 排序（非空率降序 → 唯一值降序 → 列序升序）。

### 2.6 兜底规则

设 `pool` = §2.4 排好序并截断后的推荐列表（不含兜底）。

| 条件 | `headers` | `reasonCode` | `count` |
| :--- | :--- | :--- | :--- |
| `pool` 非空 | `pool` 的表头，按 §2.4 顺序 | `RECOMMENDED` | `pool.length` |
| `pool` 为空，但 `usable` 非空 | `[usable[0]]`（`usable` 按 `byQuality` 排序后的第一列） | `FALLBACK_UNIQUE` | 1 |
| `pool` 为空，且 `usable` 为空 | `[]` | `NONE` | 0 |

- `usable` 的定义见 §2.3：**包含被 LONG_TEXT 跳过的列**。因此当一列既是长文本又是唯一候选时，它会同时出现在 `skipped`（`LONG_TEXT`）与兜底选出的 `headers` 里 —— **这是现状行为，必须保留**（§6 C8）。
- `includeDuplicateColumns = true` 时 `pool` 含重复列，因此只要存在重复列就按 `RECOMMENDED` 走，不进兜底。
- 兜底只在「三类（id / name / unique）皆空」时发生；此时 `usable` 里能被选中的列必然都是 `duplicates` 类或 LONG_TEXT 列。
- `usable` 为空意味着所有列都被 EMPTY 或 SERIAL / SHORT_NUMERIC / DATE 跳过。

### 2.7 四条正则

**大小写不敏感**（Rust 用 `RegexBuilder::new(...).case_insensitive(true)`；TS 用 `/i`）。
**空白一律写成 `[ \t]*`**（不用 `\s`，避免 JS 与 Rust 的 Unicode 空白差异）。
**不使用反向引用与前后瞻**（Rust `regex` 不支持）。
对表头做**非锚定搜索**：表头任意位置出现匹配即算命中。

```
NAME   = 姓名|名字|学生姓名|学员姓名|曾用名|别名|花名|昵称|英文名|student[ \t]*name|(^|[^a-z])name([^a-z]|$)
ID     = 学号|工号|学籍号|考号|考生号|准考证|编号|身份证|证件|护照|通行证|社保|手机|电话|联系方式|邮箱|email|student[ \t]*id|employee[ \t]*id|(^|[^a-z])id([^a-z]|$)
SERIAL = 序号|流水号|行号|顺序|排序|(^|[^a-z])index([^a-z]|$)|(^|[^a-z])no\.?([^a-z]|$)
DATE   = 日期|时间|生日|出生|入学|毕业|date|time
```

说明：

- `(^|[^a-z])name([^a-z]|$)`：`Name`、`name`、`Full Name` 命中；`Nickname`、`Names` **不命中**（右侧紧跟字母）。
- `(^|[^a-z])id([^a-z]|$)`：`ID`、`Id`、`Student ID` 命中；`Idea`、`Identity` **不命中**。
- `(^|[^a-z])index([^a-z]|$)`：`Index`、`index` 命中；`Indexing` 不命中。
- `(^|[^a-z])no\.?([^a-z]|$)`：`No`、`No.` 命中（`.` 可选）；`Number` 不命中（右侧是字母）。
- `student[ \t]*name` / `student[ \t]*id` / `employee[ \t]*id`：中间允许 0 个或多个**半角空格 / 制表符**，`StudentID` 也命中。
- `DATE` 的 `time` 是**子串**匹配，`Runtime`、`Timeline` 都会命中；这是既定行为，不要「优化」成词边界。
- 表头原文参与匹配，**不做 trim、不做全角半角折叠**（如需规整请在花名册规范化阶段做，见 `spec/roster-normalization.md`）。

---

## 3. 删除关键词策略注册表（唯一入口）

**关键词推荐不再可插拔。** 以下 API 全部删除，不得保留、不得以任何形式复活：

- `registerKeywordStrategy`
- `installKeywordStrategy`
- `listKeywordStrategies`
- `setActiveKeywordStrategy`
- `getActiveKeywordStrategy`
- `resetKeywordStrategyRegistry`

- 唯一入口：`recommendKeywords(stats, policy = DEFAULT_POLICY)`。
- `DEFAULT_POLICY` 固定为：

  ```ts
  const DEFAULT_POLICY: KeywordPolicy = {
    shortNumericDigits: 3,
    longTextLimit: 24,
    maxColumns: null,
    includeDuplicateColumns: false,
    numbering: 'priority',
  }
  ```

- **插件不得改写关键词推荐**：Web 端与桌面端的 `capabilities.plugins` 恒为 `false`，插件市场 UI 与 `pluginHost` 运行时删除。
- 未来要调整「推荐哪些列、怎么编号」，只改 `KeywordPolicy` 的字段，不改架构、不加注册表。
- CLI 侧对应 `--policy k=v,...`（`shortNumericDigits` / `longTextLimit` / `maxColumns` / `includeDuplicateColumns` / `numbering`），解析后走同一个 `recommendKeywords`。

---

## 4. 默认策略参数

| 参数 | 默认值 | 含义 |
| :--- | :--- | :--- |
| `shortNumericDigits` | `3` | 纯数字且位数 ≤ 3 的列按 SHORT_NUMERIC 跳过 |
| `longTextLimit` | `24` | 无重复且最长取值 > 24 **码点**的列按 LONG_TEXT 跳过 |
| `maxColumns` | `null` | 不限制推荐列数（不再限 3 列） |
| `includeDuplicateColumns` | `false` | 不把有重复值的列追加进推荐 |
| `numbering` | `'priority'` | 按 id → name → unique 编号 |

---

## 5. 行为速查表（判定 → 结果）

| 判定 | 精确条件 | 结果 |
| :--- | :--- | :--- |
| `EMPTY` | `unique === 0` | 既不推荐也不进 `skipped` |
| `SERIAL` | 表头命中 SERIAL 正则 | `skipped`，`reasonCode = 'SERIAL'` |
| `SHORT_NUMERIC` | `allNumeric && maxDigits <= policy.shortNumericDigits` | `skipped`，`reasonCode = 'SHORT_NUMERIC'` |
| `DATE` | 表头命中 DATE 正则 | `skipped`，`reasonCode = 'DATE'` |
| `LONG_TEXT` | 非 id/name 且 `duplicateGroups === 0 && maxLength > policy.longTextLimit` | `skipped`，`reasonCode = 'LONG_TEXT'` |
| `id` | 非 name 且表头命中 ID 正则 | 可用，优先级 1 |
| `name` | 表头命中 NAME 正则 | 可用，优先级 2 |
| `unique` | 非 id/name 且 `duplicateGroups === 0 && maxLength <= policy.longTextLimit` | 可用，优先级 3 |
| `duplicates` | 非 id/name 且 `duplicateGroups > 0` | 可用但不推荐（`includeDuplicateColumns = true` 时追加在末尾） |

---

## 6. 相对现状的行为变更

| # | 变更 | 影响 |
| :--- | :--- | :--- |
| C1 | `maxLength` 按 **Unicode 码点**计（现状按 UTF-16 单元） | 含 emoji 的列长度少算；组合字符按 2 个码点计（夹具 `stats-maxlength-codepoints`） |
| C2 | 新增 `KeywordPolicy`（`shortNumericDigits` / `longTextLimit` / `maxColumns` / `includeDuplicateColumns` / `numbering`） | 现状无策略参数，阈值写死 3 / 24、列数不限、无开关（夹具 `policy-*`） |
| C3 | 新增 `reasonCode` / `count` / `policy` 字段 | 现状只有中文 `reason` 字符串 + `strategyId`；核心不再产出文案 |
| C4 | 删除关键词策略注册表（§3） | `registerKeywordStrategy` 等 6 个 API 移除 |
| C5 | `skipped` 整体按 `byQuality` 排序，且带 `reasonCode` | 现状 `skipped` 只是表头字符串数组，且长文本列排在最后 |
| C6 | 单元格首尾空白裁剪改为**显式空白集** | 与现状的 JS `trim()` 等价；Rust 端必须显式枚举，避免 `str::trim()` 多含 `U+0085`、少含 `U+FEFF` |
| C7 | 名字类与号码类同时命中时**姓名优先** | 与现状一致（现状 `isIdColumn` 已排除姓名列），此处固化为契约 |
| C8 | **保留现状的兜底口径**：被 LONG_TEXT 跳过的列仍留在 `usable` 里 | 当一列既是长文本又是唯一候选时，它会同时出现在 `skipped`（`LONG_TEXT`）和兜底选出的 `headers` 里。手册 §4.2 未定义 `usable` 的口径，按「与现状 TS 行为一致」保留 |

---

## 7. 一致性夹具索引

### 7.1 `spec/conformance/keywords-stats.json`（area = `keywords-stats`）

输入 `{ headers: string[], rows: string[][] }`，输出 `RosterColumnStats[]`（按列顺序）。

| case id | 钉住的规则 |
| :--- | :--- |
| `stats-basic` | 非空数 / 唯一数 / 重复组 / 非空率的常规取值，列序即输出序 |
| `stats-empty-column` | `unique = 0`、`nonEmptyRate = 0`、`allNumeric = false`、`maxDigits = maxLength = 0` |
| `stats-numeric` | `allNumeric = true`、`maxDigits` 取最大位数、前导零保留、重复值计入 `duplicateGroups` |
| `stats-mixed-numeric` | 混入非数字后 `allNumeric = false`、`maxDigits = 0`、`maxLength` 仍按最长非空值 |
| `stats-maxlength-codepoints` | **行为变更 C1**：`maxLength` 按码点计（emoji 两字符 = 2；`e`+U+0301 = 2） |
| `stats-whitespace-only` | 纯空白单元格视为空值；首尾空白先裁剪再参与唯一性与长度统计 |

### 7.2 `spec/conformance/keyword-recommend.json`（area = `keyword-recommend`）

输入 `{ stats: RosterColumnStats[], policy?: KeywordPolicy }`，输出 `KeywordRecommendation`（`policy` 写最终生效值）。

| case id | 钉住的规则 |
| :--- | :--- |
| `rec-id-first` | 号码类排在姓名类之前 |
| `rec-name-only` | 只有姓名类被推荐；有重复值的列既不推荐也不进 `skipped` |
| `rec-all-unique-columns` | 不再限制 3 列 |
| `rec-skip-serial` | SERIAL 跳过 |
| `rec-skip-short-numeric` | SHORT_NUMERIC 早于号码类归类 |
| `rec-skip-date` | DATE 跳过（取值唯一也跳） |
| `rec-skip-long-text` | LONG_TEXT 跳过 |
| `rec-short-numeric-boundary` | 阈值 3：3 位跳过 / 4 位保留 |
| `rec-long-text-boundary` | 阈值 24：24 码点保留 / 25 码点跳过 |
| `rec-id-name-both` | 同时命中姓名与号码时按姓名判定 |
| `rec-english-headers` | `Student ID` / `Name` / `Index` / `No.` / `Date` 的归类 |
| `rec-fallback-unique` | 三类皆空但 `usable` 非空 → `FALLBACK_UNIQUE` |
| `rec-none` | 无可用列 → `headers = []`、`reasonCode = 'NONE'` |
| `rec-empty-column-ignored` | `unique = 0` 的列既不推荐也不进 `skipped`（EMPTY 优先于 SERIAL） |
| `policy-max-columns` | **行为变更 C2**：`maxColumns` 截断最终推荐列数 |
| `policy-include-duplicates` | **行为变更 C2**：`includeDuplicateColumns = true` 时追加重复列 |
| `policy-custom-thresholds` | **行为变更 C2**：自定义 `shortNumericDigits` 与 `longTextLimit` |
| `policy-numbering-quality` | **行为变更 C2**：`numbering = 'quality'` 时整体按 `byQuality` 排序 |

---

## 8. 实施要点（两端共同遵守）

1. **先改本文件与夹具，再改两端实现**；两端测试读同一份 JSON，断言处标注 case id（TS `// @case <id>`，Rust `#[case("<id>")]`）。
2. TS 端：`maxLength` 用 `[...value].length`；Rust 端用 `value.chars().count()`。
3. TS 端：单元格裁剪按 §1.1 的显式空白集（等价 `String.prototype.trim`）；Rust 端**不得**用 `str::trim()`。
4. Rust 正则用 `RegexBuilder::new(...).case_insensitive(true)`，四条正则逐字复制 §2.7。
5. TS 端用 `/i` 正则，四条正则逐字复制 §2.7；`[ \t]*` 不要写成 `\s*`。
6. 核心不得返回中文文案；`reasonCode` 的文案在 `spec/messages/*.json` 中补齐三语。
7. `KeywordPolicy` 的默认值只允许有一处定义（`DEFAULT_POLICY`），两端常量值必须相同。
