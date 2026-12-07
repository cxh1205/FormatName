/**
 * 关键词推荐（策略开关式）。
 *
 * 契约：spec/keyword-policy.md（唯一权威）。
 * 一致性夹具：spec/conformance/keyword-recommend.json。
 *
 * 关键约束（AGENTS.md §1.8 / §8）：
 * - 核心只产出**码**（`reasonCode`），不产出任何文案；文案由外壳按 spec/messages/*.json 映射；
 * - 关键词推荐**不可插拔**：没有策略注册表，唯一入口是 `recommendKeywords()`；
 * - 阈值与开关统一走 `KeywordPolicy`：调用方给出的字段逐字段覆盖默认值，未给出的字段取默认值。
 *
 * 判定顺序（spec §2.2，逐列短路求值，命中即止）：
 * `EMPTY` → `SERIAL` → `SHORT_NUMERIC` → `DATE` → 归类（`name` / `id` / `unique` / `duplicates`）。
 *
 * 要点：
 * - `unique === 0` 的列整列丢弃：既不推荐，也不进 `skipped`；
 * - `SHORT_NUMERIC` / `DATE` 早于号码类 / 姓名类归类；
 * - `LONG_TEXT` 只作用于「其余」列，且被它跳过的列**仍留在 `usable` 里**（spec §2.3 / §6 C8）。
 */

import type {
  KeywordPolicy,
  KeywordRecommendation,
  KeywordSkipReasonCode,
  RosterColumnStats,
} from './types'

/** 默认策略。spec/keyword-policy.md §3 固定值，两端常量必须相同。 */
export const DEFAULT_POLICY: KeywordPolicy = {
  shortNumericDigits: 3,
  longTextLimit: 24,
  maxColumns: null,
  includeDuplicateColumns: false,
  numbering: 'priority',
}

/* ------------------------------------------------------------------ *
 * 表头正则（spec §2.7，逐字复制）
 *
 * - 大小写不敏感（TS 用 /i，Rust 用 RegexBuilder::case_insensitive(true)）；
 * - 空白一律写成 [ \t]*（不用 \s，避免两端 Unicode 空白差异）；
 * - 不使用反向引用与前后瞻（Rust regex 不支持）；
 * - 对表头做**非锚定搜索**：表头任意位置出现匹配即算命中。
 * ------------------------------------------------------------------ */

/** 姓名类列：中英文都要覆盖。 */
const NAME_PATTERN =
  /姓名|名字|学生姓名|学员姓名|曾用名|别名|花名|昵称|英文名|student[ \t]*name|(^|[^a-z])name([^a-z]|$)/i

/** 号码 / 联系方式类列：学号、工号、考号、证件、手机号、邮箱等。 */
const ID_PATTERN =
  /学号|工号|学籍号|考号|考生号|准考证|编号|身份证|证件|护照|通行证|社保|手机|电话|联系方式|邮箱|email|student[ \t]*id|employee[ \t]*id|(^|[^a-z])id([^a-z]|$)/i

/** 序号类列：名字就说明它只是行号，不适合参与匹配。 */
const SERIAL_PATTERN =
  /序号|流水号|行号|顺序|排序|(^|[^a-z])index([^a-z]|$)|(^|[^a-z])no\.?([^a-z]|$)/i

/** 日期 / 时间类列。 */
const DATE_PATTERN = /日期|时间|生日|出生|入学|毕业|date|time/i

/* ------------------------------------------------------------------ *
 * 策略解析（spec §2.1）
 * ------------------------------------------------------------------ */

/**
 * 非负整数阈值：`null` / `undefined` 取默认值；非整数取 floor；负数视作 0。
 * 非有限数（NaN / Infinity）不在 spec 的枚举里，按非法值处理：取默认值。
 */
function resolveThreshold(value: unknown, fallback: number): number {
  if (value === null || value === undefined) return fallback
  if (typeof value !== 'number' || !Number.isFinite(value)) return fallback
  const floored = Math.floor(value)
  return floored < 0 ? 0 : floored
}

/** 推荐列数上限：`null` / `undefined` 表示不限制；非整数取 floor；< 1 或非有限数视作不限制。 */
function resolveMaxColumns(value: unknown): number | null {
  if (value === null || value === undefined) return null
  if (typeof value !== 'number' || !Number.isFinite(value)) return null
  const floored = Math.floor(value)
  return floored < 1 ? null : floored
}

/** 补齐默认值：逐字段覆盖，缺失或非法的字段回落默认（spec §2.1）。 */
function resolvePolicy(policy?: Partial<KeywordPolicy>): KeywordPolicy {
  const source: Partial<KeywordPolicy> = policy ?? {}
  return {
    shortNumericDigits: resolveThreshold(
      source.shortNumericDigits,
      DEFAULT_POLICY.shortNumericDigits,
    ),
    longTextLimit: resolveThreshold(source.longTextLimit, DEFAULT_POLICY.longTextLimit),
    maxColumns: resolveMaxColumns(source.maxColumns),
    includeDuplicateColumns:
      typeof source.includeDuplicateColumns === 'boolean'
        ? source.includeDuplicateColumns
        : DEFAULT_POLICY.includeDuplicateColumns,
    numbering: source.numbering === 'quality' ? 'quality' : DEFAULT_POLICY.numbering,
  }
}

/* ------------------------------------------------------------------ *
 * 列归类
 * ------------------------------------------------------------------ */

/**
 * 列质量排序（spec §2.4，全文唯一定义）：
 * 1. 非空率降序；2. 唯一值数降序；3. 列序升序。
 * `index` 互不相同，因此这是全序，不存在并列歧义。
 */
function byQuality(a: RosterColumnStats, b: RosterColumnStats): number {
  if (b.nonEmptyRate !== a.nonEmptyRate) return b.nonEmptyRate - a.nonEmptyRate
  if (b.unique !== a.unique) return b.unique - a.unique
  return a.index - b.index
}

/** 一列被跳过的记录：内部保留原始统计，排序时需要用到。 */
interface SkippedColumn {
  stat: RosterColumnStats
  reasonCode: KeywordSkipReasonCode
}

/** 归类结果。`skipped` 的项带原因码，顺序按 `byQuality`。 */
export interface RankedColumns {
  /**
   * 通过 EMPTY / SERIAL / SHORT_NUMERIC / DATE 判定的列。
   * **包含**被 LONG_TEXT 跳过的列（spec §2.3 / §6 C8），兜底时按它取第一列。
   */
  usable: RosterColumnStats[]
  /** 姓名类（优先级 2）。 */
  name: RosterColumnStats[]
  /** 号码类（优先级 1），未命中姓名正则才算。 */
  id: RosterColumnStats[]
  /** 其余无重复且不超长的列（优先级 3）。 */
  unique: RosterColumnStats[]
  /** 其余有重复值的列：默认不推荐，`includeDuplicateColumns = true` 时追加到末尾。 */
  duplicates: RosterColumnStats[]
  /** 被跳过的列与原因码（每列最多一条，按 `byQuality` 排序）。 */
  skipped: Array<{ header: string; reasonCode: KeywordSkipReasonCode }>
}

/**
 * 把列按 spec §2.2 / §2.3 归类，供推荐入口复用。
 *
 * 保留这个导出名是为了让 `src/` 与 `cli/` 仍能拿到「哪列是姓名类 / 号码类」的判断；
 * 它不再提供任何策略切换能力。
 */
export function rankKeywordColumns(
  stats: readonly RosterColumnStats[],
  policy?: Partial<KeywordPolicy>,
): RankedColumns {
  const effective = resolvePolicy(policy)
  const usable: RosterColumnStats[] = []
  const skippedColumns: SkippedColumn[] = []

  for (const item of stats) {
    // 1. EMPTY：整列丢弃，既不推荐也不进 skipped（EMPTY 优先于 SERIAL）。
    if (item.unique === 0) continue
    // 2. SERIAL
    if (SERIAL_PATTERN.test(item.header)) {
      skippedColumns.push({ stat: item, reasonCode: 'SERIAL' })
      continue
    }
    // 3. SHORT_NUMERIC（早于号码类 / 姓名类归类）
    if (item.allNumeric && item.maxDigits <= effective.shortNumericDigits) {
      skippedColumns.push({ stat: item, reasonCode: 'SHORT_NUMERIC' })
      continue
    }
    // 4. DATE（早于号码类 / 姓名类归类）
    if (DATE_PATTERN.test(item.header)) {
      skippedColumns.push({ stat: item, reasonCode: 'DATE' })
      continue
    }
    usable.push(item)
  }

  const name: RosterColumnStats[] = []
  const id: RosterColumnStats[] = []
  const unique: RosterColumnStats[] = []
  const duplicates: RosterColumnStats[] = []

  for (const item of usable) {
    // 姓名优先：同时命中姓名与号码正则时归 name。
    if (NAME_PATTERN.test(item.header)) {
      name.push(item)
      continue
    }
    if (ID_PATTERN.test(item.header)) {
      id.push(item)
      continue
    }
    if (item.duplicateGroups > 0) {
      duplicates.push(item)
      continue
    }
    if (item.maxLength > effective.longTextLimit) {
      // LONG_TEXT：被跳过，但列仍留在 usable 里（spec §2.3 / §6 C8）。
      skippedColumns.push({ stat: item, reasonCode: 'LONG_TEXT' })
      continue
    }
    unique.push(item)
  }

  usable.sort(byQuality)
  name.sort(byQuality)
  id.sort(byQuality)
  unique.sort(byQuality)
  duplicates.sort(byQuality)
  skippedColumns.sort((a, b) => byQuality(a.stat, b.stat))

  return {
    usable,
    name,
    id,
    unique,
    duplicates,
    skipped: skippedColumns.map((item) => ({
      header: item.stat.header,
      reasonCode: item.reasonCode,
    })),
  }
}

/* ------------------------------------------------------------------ *
 * 唯一入口
 * ------------------------------------------------------------------ */

/**
 * 给出关键词推荐（spec §2）。
 *
 * `policy` 省略时全部取默认值；给出时**逐字段覆盖**默认值，未给出的字段取默认值。
 * 返回值里的 `policy` 写的是最终生效值（已补齐默认值）。
 *
 * 参数类型写成 `Partial<KeywordPolicy>`：spec §0.4 的签名是 `policy?: KeywordPolicy`，
 * 但 §2.1 与夹具都要求支持「只给部分字段」（如 `{ maxColumns: 2 }`），
 * 因此这里放宽成 Partial；完整的 `KeywordPolicy` 依然可以直接传入。
 */
export function recommendKeywords(
  stats: readonly RosterColumnStats[],
  policy?: Partial<KeywordPolicy>,
): KeywordRecommendation {
  const effective = resolvePolicy(policy)
  const ranked = rankKeywordColumns(stats, effective)

  // 推荐列表：priority 按 id → name → unique 分组；quality 把三类合并后整体按 byQuality 排序。
  const pool: RosterColumnStats[] =
    effective.numbering === 'quality'
      ? [...ranked.id, ...ranked.name, ...ranked.unique].sort(byQuality)
      : [...ranked.id, ...ranked.name, ...ranked.unique]

  // 重复列追加在末尾（两种 numbering 都一样）。
  if (effective.includeDuplicateColumns) {
    pool.push(...ranked.duplicates)
  }

  // maxColumns 是推荐列数的硬上限：先追加再截断。
  const limited =
    effective.maxColumns === null ? pool : pool.slice(0, effective.maxColumns)

  if (limited.length > 0) {
    return {
      headers: limited.map((item) => item.header),
      reasonCode: 'RECOMMENDED',
      count: limited.length,
      skipped: ranked.skipped,
      policy: effective,
    }
  }

  // 兜底：三类皆空但 usable 非空时，取 usable 里质量最好的一列。
  if (ranked.usable.length > 0) {
    return {
      headers: [ranked.usable[0].header],
      reasonCode: 'FALLBACK_UNIQUE',
      count: 1,
      skipped: ranked.skipped,
      policy: effective,
    }
  }

  return {
    headers: [],
    reasonCode: 'NONE',
    count: 0,
    skipped: ranked.skipped,
    policy: effective,
  }
}
