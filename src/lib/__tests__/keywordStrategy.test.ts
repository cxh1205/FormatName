import { beforeEach, describe, expect, it } from 'vitest'
import {
  defaultKeywordStrategy,
  getActiveKeywordStrategy,
  installKeywordStrategy,
  listKeywordStrategies,
  rankKeywordColumns,
  recommendKeywords,
  registerKeywordStrategy,
  resetKeywordStrategyRegistry,
  setActiveKeywordStrategy,
  type KeywordStrategy,
} from '../keywordStrategy'
import type { RosterColumnStats } from '../types'

function stat(header: string, index: number, unique: number, duplicateGroups: number, rate = 1): RosterColumnStats {
  return { header, index, nonEmpty: 10, unique, duplicateGroups, nonEmptyRate: rate }
}

beforeEach(() => {
  resetKeywordStrategyRegistry()
})

describe('rankKeywordColumns', () => {
  it('把列归入姓名 / ID / 无重复三档', () => {
    const stats = [
      stat('姓名', 0, 10, 0),
      stat('学号', 1, 10, 0),
      stat('班级', 2, 2, 2),
      stat('备注', 3, 10, 0),
      stat('空列', 4, 0, 0),
    ]
    const ranked = rankKeywordColumns(stats)
    expect(ranked.name.map((item) => item.header)).toEqual(['姓名'])
    expect(ranked.id.map((item) => item.header)).toEqual(['学号'])
    expect(ranked.unique.map((item) => item.header)).toEqual(['备注'])
    expect(ranked.usable.map((item) => item.header)).not.toContain('空列')
  })
})

describe('默认策略', () => {
  it('姓名类列优先于学号，即使学号唯一值更多', () => {
    const recommendation = recommendKeywords([
      stat('学号', 0, 40, 0),
      stat('姓名', 1, 35, 2),
    ])
    expect(recommendation.headers).toEqual(['姓名'])
    expect(recommendation.reason).toContain('姓名')
  })

  it('没有姓名时选 ID 类列', () => {
    const recommendation = recommendKeywords([
      stat('班级', 0, 2, 3),
      stat('学号', 1, 40, 0),
      stat('备注', 2, 40, 0),
    ])
    expect(recommendation.headers).toEqual(['学号'])
    expect(recommendation.reason).toContain('学号')
  })

  it('没有姓名与 ID 时选重复率为 0 的列', () => {
    const recommendation = recommendKeywords([
      stat('班级', 0, 2, 3),
      stat('小组', 1, 6, 2),
      stat('邮箱', 2, 40, 0),
    ])
    expect(recommendation.headers).toEqual(['邮箱'])
    expect(recommendation.reason).toContain('重复率')
  })

  it('全都有重复时退化为唯一值最多的一列', () => {
    const recommendation = recommendKeywords([
      stat('班级', 0, 2, 3),
      stat('小组', 1, 6, 2),
    ])
    expect(recommendation.headers).toEqual(['小组'])
  })

  it('没有可用列时返回空推荐', () => {
    expect(recommendKeywords([stat('空', 0, 0, 0)]).headers).toEqual([])
  })

  it('同一档内按非空率与唯一值排序，最多推荐 3 列', () => {
    const recommendation = recommendKeywords([
      stat('姓名', 0, 10, 0, 0.6),
      stat('学生姓名', 1, 10, 0, 1),
      stat('姓名拼音', 2, 10, 0, 1),
      stat('曾用名', 3, 10, 0, 1),
    ])
    expect(recommendation.headers).toHaveLength(3)
    expect(recommendation.headers[0]).not.toBe('姓名')
  })
})

describe('策略注册表', () => {
  const custom: KeywordStrategy = {
    id: 'plugin.test',
    name: '测试策略',
    recommend: () => ({ headers: ['自定义列'], reason: '由插件决定', strategyId: 'plugin.test' }),
  }

  it('注册后可以切换并生效', () => {
    registerKeywordStrategy(custom)
    expect(listKeywordStrategies().map((item) => item.id)).toContain('plugin.test')

    setActiveKeywordStrategy('plugin.test')
    expect(getActiveKeywordStrategy().id).toBe('plugin.test')
    expect(recommendKeywords([]).headers).toEqual(['自定义列'])
  })

  it('installKeywordStrategy 一步完成注册与启用', () => {
    installKeywordStrategy(custom)
    expect(getActiveKeywordStrategy().name).toBe('测试策略')
  })

  it('拒绝缺少必要字段的策略', () => {
    expect(() => registerKeywordStrategy({ id: '', name: '', recommend: defaultKeywordStrategy.recommend })).toThrow()
    expect(() => setActiveKeywordStrategy('missing')).toThrow('未注册的关键词策略')
  })

  it('重置后只剩内置策略', () => {
    installKeywordStrategy(custom)
    resetKeywordStrategyRegistry()
    expect(listKeywordStrategies()).toHaveLength(1)
    expect(getActiveKeywordStrategy().id).toBe('builtin.default')
  })
})
