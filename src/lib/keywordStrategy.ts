/**
 * 关键词推荐策略（可插拔）。
 *
 * 第 2 步的默认勾选不再写死「唯一值最多」，而是交给一个策略对象决定。
 * 3.0 只内置默认策略；后续插件适配时调用 registerKeywordStrategy 注册实现、
 * 再 setActiveKeywordStrategy 切换即可，不需要改第 2 步的界面代码。
 *
 * 内置策略的优先级：
 * 1. 姓名 / 名字 / name 类列；
 * 2. 学号 / 工号 / 编号 / 身份证号等 ID 类列；
 * 3. 重复率为 0 的列；
 * 4. 兜底：唯一值最多的一列。
 */

import type { RosterColumnStats } from './types'

/** 策略返回的推荐结果。headers 按优先级排序，界面据此勾选。 */
export interface KeywordRecommendation {
  headers: string[]
  /** 展示给用户的原因，说明为什么推荐这些列。 */
  reason: string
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
const NAME_PATTERN = /姓名|名字|学生|学员|name/i

/** ID 类列：学号、工号、考号、证件号等。 */
const ID_PATTERN = /学号|工号|学籍号|考号|编号|身份证|证件|student\s*id|(^|[^a-z])id([^a-z]|$)/i

/** 列质量排序：非空率高优先，其次唯一值多，最后保持原列序。 */
function byQuality(a: RosterColumnStats, b: RosterColumnStats): number {
  if (b.nonEmptyRate !== a.nonEmptyRate) return b.nonEmptyRate - a.nonEmptyRate
  if (b.unique !== a.unique) return b.unique - a.unique
  return a.index - b.index
}

export interface RankedColumns {
  usable: RosterColumnStats[]
  name: RosterColumnStats[]
  id: RosterColumnStats[]
  unique: RosterColumnStats[]
}

/** 把列按三档归类，供默认策略与后续插件复用。 */
export function rankKeywordColumns(stats: readonly RosterColumnStats[]): RankedColumns {
  const usable = stats.filter((item) => item.unique > 0).sort(byQuality)
  const name = usable.filter((item) => NAME_PATTERN.test(item.header))
  const id = usable.filter((item) => !NAME_PATTERN.test(item.header) && ID_PATTERN.test(item.header))
  const unique = usable.filter(
    (item) => !NAME_PATTERN.test(item.header) && !ID_PATTERN.test(item.header) && item.duplicateGroups === 0,
  )
  return { usable, name, id, unique }
}

/** 推荐列数上限：推荐是给用户省事的，不是替用户勾满整张表。 */
const MAX_RECOMMENDED = 3

function build(headers: RosterColumnStats[], reason: string): KeywordRecommendation {
  return {
    headers: headers.slice(0, MAX_RECOMMENDED).map((item) => item.header),
    reason,
    strategyId: DEFAULT_KEYWORD_STRATEGY_ID,
  }
}

export const defaultKeywordStrategy: KeywordStrategy = {
  id: DEFAULT_KEYWORD_STRATEGY_ID,
  name: '内置策略（姓名优先）',
  description: '姓名/名字/name 优先，其次是学号/工号/ID/身份证号，最后是重复率为 0 的列',
  recommend(stats) {
    const { usable, name, id, unique } = rankKeywordColumns(stats)
    if (name.length > 0) return build(name, '检测到姓名类列，优先用姓名匹配')
    if (id.length > 0) return build(id, '没有姓名类列，改用学号 / 工号 / 证件号类列')
    if (unique.length > 0) return build(unique, '没有姓名或学号类列，改用重复率为 0 的列')
    if (usable.length > 0) return build([usable[0]], '所有列都有重复值，先选唯一值最多的一列')
    return { headers: [], reason: '没有可用的关键词列', strategyId: DEFAULT_KEYWORD_STRATEGY_ID }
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
