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

function stat(
  header: string,
  index: number,
  unique: number,
  duplicateGroups: number,
  rate = 1,
  extra: Partial<RosterColumnStats> = {},
): RosterColumnStats {
  return {
    header,
    index,
    nonEmpty: 10,
    unique,
    duplicateGroups,
    nonEmptyRate: rate,
    allNumeric: false,
    maxDigits: 0,
    maxLength: 4,
    ...extra,
  }
}

beforeEach(() => {
  resetKeywordStrategyRegistry()
})

describe('rankKeywordColumns', () => {
  it('把列归入号码 / 姓名 / 其余唯一列，并记录被跳过的列', () => {
    const stats = [
      stat('姓名', 0, 10, 0),
      stat('学号', 1, 10, 0),
      stat('班级', 2, 2, 2),
      stat('备注', 3, 10, 0),
      stat('空列', 4, 0, 0),
      stat('序号', 5, 10, 0, 1, { allNumeric: true, maxDigits: 2, maxLength: 2 }),
      stat('提交日期', 6, 10, 0),
    ]
    const ranked = rankKeywordColumns(stats)
    expect(ranked.id.map((item) => item.header)).toEqual(['学号'])
    expect(ranked.name.map((item) => item.header)).toEqual(['姓名'])
    expect(ranked.unique.map((item) => item.header)).toEqual(['备注'])
    expect(ranked.usable.map((item) => item.header)).not.toContain('空列')
    expect(ranked.skipped.map((item) => item.header)).toEqual(['序号', '提交日期'])
  })
})

describe('默认策略', () => {
  it('号码类优先于姓名类，两者都会自动勾选', () => {
    const recommendation = recommendKeywords([
      stat('姓名', 0, 35, 2),
      stat('学号', 1, 40, 0),
    ])
    expect(recommendation.headers).toEqual(['学号', '姓名'])
    expect(recommendation.reason).toContain('号码')
  })

  it('所有无重复值的列都会自动勾选，不再限制 3 列', () => {
    const recommendation = recommendKeywords([
      stat('姓名', 0, 40, 0),
      stat('学号', 1, 40, 0),
      stat('邮箱', 2, 40, 0),
      stat('手机号', 3, 40, 0),
      stat('备注', 4, 40, 0),
    ])
    expect(recommendation.headers).toEqual(['学号', '邮箱', '手机号', '姓名', '备注'])
  })

  it('短数字序号不推荐，并说明已跳过', () => {
    const recommendation = recommendKeywords([
      stat('序号', 0, 40, 0, 1, { allNumeric: true, maxDigits: 2, maxLength: 2 }),
      stat('姓名', 1, 40, 0),
    ])
    expect(recommendation.headers).toEqual(['姓名'])
    expect(recommendation.skipped).toEqual(['序号'])
  })

  it('长文本备注即使无重复也不推荐', () => {
    const recommendation = recommendKeywords([
      stat('姓名', 0, 40, 0),
      stat('备注', 1, 40, 0, 1, { maxLength: 30 }),
    ])
    expect(recommendation.headers).toEqual(['姓名'])
    expect(recommendation.skipped).toEqual(['备注'])
  })

  it('没有号码与姓名时选其余无重复列', () => {
    const recommendation = recommendKeywords([
      stat('班级', 0, 2, 3),
      stat('小组', 1, 6, 2),
      stat('邮箱', 2, 40, 0),
    ])
    expect(recommendation.headers).toEqual(['邮箱'])
  })

  it('全都有重复时退化为唯一值最多的一列', () => {
    const recommendation = recommendKeywords([
      stat('班级', 0, 2, 3),
      stat('小组', 1, 6, 2),
    ])
    expect(recommendation.headers).toEqual(['小组'])
  })

  it('只有短序号时返回空推荐', () => {
    const recommendation = recommendKeywords([
      stat('序号', 0, 4, 0, 1, { allNumeric: true, maxDigits: 1, maxLength: 1 }),
    ])
    expect(recommendation.headers).toEqual([])
    expect(recommendation.skipped).toEqual(['序号'])
    expect(recommendation.reason).toContain('短序号')
  })

  it('同一档内按非空率与唯一值排序，全部推荐', () => {
    const recommendation = recommendKeywords([
      stat('姓名', 0, 10, 0, 0.6),
      stat('学生姓名', 1, 10, 0, 1),
      stat('姓名拼音', 2, 10, 0, 1),
      stat('曾用名', 3, 10, 0, 1),
    ])
    expect(recommendation.headers).toHaveLength(4)
    expect(recommendation.headers[0]).toBe('学生姓名')
    expect(recommendation.headers.at(-1)).toBe('姓名')
  })

  it('日期列即使唯一也不推荐', () => {
    const recommendation = recommendKeywords([
      stat('姓名', 0, 40, 0),
      stat('入学日期', 1, 40, 0),
    ])
    expect(recommendation.headers).toEqual(['姓名'])
    expect(recommendation.skipped).toEqual(['入学日期'])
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
