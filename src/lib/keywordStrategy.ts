/**
 * 关键词推荐策略（可插拔）。
 *
 * 第 2 步的默认勾选不再写死「唯一值最多」，而是交给一个策略对象决定。
 * 3.0 只内置默认策略；后续插件适配时调用 registerKeywordStrategy 注册实现、
 * 再 setActiveKeywordStrategy 切换即可，不需要改第 2 步的界面代码。
 *
 * 内置策略的优先级：
 * 1. 号码类列（身份证、学号、工号、考号、手机号、邮箱等）；
 * 2. 姓名类列（姓名、学生姓名、花名、昵称等）；
 * 3. 其余所有无重复值的列，一并勾选；
 * 4. 兜底：全都有重复值时，选唯一值最多的一列。
 *
 * 以下列默认不推荐：
 * - 序号 / 流水号 / 行号等序列列；
 * - 3 位以内的纯数字（过短，容易在文件名里过度匹配）；
 * - 日期 / 时间类列；
 * - 超过 24 个字符的长文本（备注、地址等，不适合做文件名关键词）。
 */

import type { RosterColumnStats } from './types'

/** 策略返回的推荐结果。headers 按优先级排序，界面据此勾选。 */
export interface KeywordRecommendation {
  headers: string[]
  /** 展示给用户的原因，说明为什么推荐这些列。 */
  reason: string
  /** 被策略主动跳过的列，界面用来说明「为什么没勾」。 */
  skipped?: string[]
  strategyId: string
}

export interface KeywordStrategy {
  id: string
  name: string
  description?: string
  recommend(stats: readonly RosterColumnStats[]): KeywordRecommendation
}

const DEFAULT_KEYWORD_STRATEGY_ID = 'builtin.default'

/** 姓名类列：中英文都要覆盖。 */
const NAME_PATTERN =
  /姓名|名字|学生姓名|学员姓名|曾用名|别名|花名|昵称|英文名|student\s*name|(^|[^a-z])name([^a-z]|$)/i

/** 号码 / 联系方式类列：学号、工号、考号、证件、手机号、邮箱等。 */
const ID_PATTERN =
  /学号|工号|学籍号|考号|考生号|准考证|编号|身份证|证件|护照|通行证|社保|手机|电话|联系方式|邮箱|email|student\s*id|employee\s*id|(^|[^a-z])id([^a-z]|$)/i

/** 序号类列：名字就说明它只是行号，不适合参与匹配。 */
const SERIAL_PATTERN = /序号|流水号|行号|顺序|排序|(^|[^a-z])index([^a-z]|$)|(^|[^a-z])no\.?([^a-z]|$)/i

/** 日期 / 时间类列。 */
const DATE_PATTERN = /日期|时间|生日|出生|入学|毕业|date|time/i

/** 3 位以内的纯数字视为「短序号」，容易在文件名里过度匹配。 */
const SHORT_NUMERIC_DIGITS = 3

/** 超过这个长度的列视为长文本，不自动勾选。 */
const LONG_TEXT_LIMIT = 24

/** 列质量排序：非空率高优先，其次唯一值多，最后保持原列序。 */
function byQuality(a: RosterColumnStats, b: RosterColumnStats): number {
  if (b.nonEmptyRate !== a.nonEmptyRate) return b.nonEmptyRate - a.nonEmptyRate
  if (b.unique !== a.unique) return b.unique - a.unique
  return a.index - b.index
}

function isNameColumn(item: RosterColumnStats): boolean {
  return NAME_PATTERN.test(item.header)
}

function isIdColumn(item: RosterColumnStats): boolean {
  return !isNameColumn(item) && ID_PATTERN.test(item.header)
}

/** 返回该列被主动跳过的原因；空字符串表示可以参与推荐。 */
function exclusionReason(item: RosterColumnStats): string {
  if (SERIAL_PATTERN.test(item.header)) return '序号类列'
  if (item.allNumeric && item.maxDigits <= SHORT_NUMERIC_DIGITS) return '短数字序号'
  if (DATE_PATTERN.test(item.header)) return '日期 / 时间列'
  return ''
}

export interface RankedColumns {
  usable: RosterColumnStats[]
  name: RosterColumnStats[]
  id: RosterColumnStats[]
  unique: RosterColumnStats[]
  skipped: RosterColumnStats[]
}

/** 把列按优先级归类，供默认策略与后续插件复用。 */
export function rankKeywordColumns(stats: readonly RosterColumnStats[]): RankedColumns {
  const usable: RosterColumnStats[] = []
  const skipped: RosterColumnStats[] = []

  for (const item of stats) {
    if (item.unique === 0) continue
    if (exclusionReason(item) !== '') {
      skipped.push(item)
      continue
    }
    usable.push(item)
  }

  usable.sort(byQuality)
  skipped.sort(byQuality)

  const id = usable.filter(isIdColumn)
  const name = usable.filter(isNameColumn)
  const rest = usable.filter((item) => !isIdColumn(item) && !isNameColumn(item))
  const unique = rest.filter(
    (item) => item.duplicateGroups === 0 && item.maxLength <= LONG_TEXT_LIMIT,
  )
  // 无重复但过长的列（备注、地址等）也不自动勾选
  const longUnique = rest.filter(
    (item) => item.duplicateGroups === 0 && item.maxLength > LONG_TEXT_LIMIT,
  )
  skipped.push(...longUnique)

  return { usable, name, id, unique, skipped }
}

export const defaultKeywordStrategy: KeywordStrategy = {
  id: DEFAULT_KEYWORD_STRATEGY_ID,
  name: '内置策略（号码优先）',
  description:
    '号码类优先，姓名类次之，其余无重复列一并勾选；短数字序号、日期与长文本不推荐',
  recommend(stats) {
    const { usable, name, id, unique, skipped } = rankKeywordColumns(stats)
    const headers = [...id, ...name, ...unique].map((item) => item.header)
    const skippedHeaders = skipped.map((item) => item.header)

    if (headers.length > 0) {
      return {
        headers,
        reason: '已推荐 {count} 列：号码类优先，姓名类次之，其余唯一列一并勾选',
        skipped: skippedHeaders,
        strategyId: DEFAULT_KEYWORD_STRATEGY_ID,
      }
    }
    if (usable.length > 0) {
      return {
        headers: [usable[0].header],
        reason: '没有无重复列，先选唯一值最多的一列',
        skipped: skippedHeaders,
        strategyId: DEFAULT_KEYWORD_STRATEGY_ID,
      }
    }
    return {
      headers: [],
      reason: '没有适合作为关键词的列（短序号或长文本不建议参与匹配）',
      skipped: skippedHeaders,
      strategyId: DEFAULT_KEYWORD_STRATEGY_ID,
    }
  },
}

const strategies = new Map<string, KeywordStrategy>()
let activeId = DEFAULT_KEYWORD_STRATEGY_ID

/** 注册一个策略。插件适配时调用这里。 */
export function registerKeywordStrategy(strategy: KeywordStrategy): void {
  if (!strategy.id || !strategy.name || typeof strategy.recommend !== 'function') {
    throw new Error('关键词策略必须提供 id、name 与 recommend()')
  }
  strategies.set(strategy.id, strategy)
}

/** 注册并立即启用（例如用户安装了新的推荐插件）。 */
export function installKeywordStrategy(strategy: KeywordStrategy): void {
  registerKeywordStrategy(strategy)
  setActiveKeywordStrategy(strategy.id)
}

export function listKeywordStrategies(): KeywordStrategy[] {
  return [...strategies.values()]
}

export function setActiveKeywordStrategy(id: string): void {
  if (!strategies.has(id)) throw new Error(`未注册的关键词策略：${id}`)
  activeId = id
}

export function getActiveKeywordStrategy(): KeywordStrategy {
  return strategies.get(activeId) ?? defaultKeywordStrategy
}

/** 用当前策略给出一份推荐。 */
export function recommendKeywords(stats: readonly RosterColumnStats[]): KeywordRecommendation {
  return getActiveKeywordStrategy().recommend(stats)
}

/** 恢复成只有内置策略的状态（供测试与「重置偏好」使用）。 */
export function resetKeywordStrategyRegistry(): void {
  strategies.clear()
  strategies.set(defaultKeywordStrategy.id, defaultKeywordStrategy)
  activeId = defaultKeywordStrategy.id
}

resetKeywordStrategyRegistry()
