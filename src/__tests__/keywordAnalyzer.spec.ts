/**
 * 关键词分析工具测试
 */
import { describe, it, expect } from 'vitest'
import {
  hasDuplicates,
  averageCharCount,
  emptyRate,
  isAllNumeric,
  lengthStandardDeviation,
  scoreColumn,
  analyzeColumns,
  getDefaultSelectedColumns,
} from '@/utils/keywordAnalyzer'
import type { TableColumn } from '@/types'

/* ==================== hasDuplicates ==================== */
describe('hasDuplicates', () => {
  it('无重复项返回 false', () => {
    expect(hasDuplicates(['张三', '李四', '王五'])).toBe(false)
  })

  it('有重复项返回 true', () => {
    expect(hasDuplicates(['张三', '李四', '张三'])).toBe(true)
  })

  it('忽略空字符串后判断', () => {
    expect(hasDuplicates(['', '', '张三'])).toBe(false)
  })

  it('空数组返回 false', () => {
    expect(hasDuplicates([])).toBe(false)
  })
})

/* ==================== averageCharCount ==================== */
describe('averageCharCount', () => {
  it('计算平均字符数', () => {
    expect(averageCharCount(['ab', 'cd', 'efg'])).toBeCloseTo(2.33, 1)
  })

  it('忽略空值', () => {
    expect(averageCharCount(['ab', '', 'cd'])).toBe(2)
  })

  it('全部为空返回0', () => {
    expect(averageCharCount(['', '', ''])).toBe(0)
  })
})

/* ==================== emptyRate ==================== */
describe('emptyRate', () => {
  it('计算空值率', () => {
    expect(emptyRate(['a', '', '', 'b'])).toBe(0.5)
  })

  it('空数组返回1', () => {
    expect(emptyRate([])).toBe(1)
  })
})

/* ==================== isAllNumeric ==================== */
describe('isAllNumeric', () => {
  it('全数字返回 true', () => {
    expect(isAllNumeric(['1', '2', '100'])).toBe(true)
  })

  it('含非数字返回 false', () => {
    expect(isAllNumeric(['1', 'abc', '2'])).toBe(false)
  })

  it('全空返回 false', () => {
    expect(isAllNumeric(['', ''])).toBe(false)
  })
})

/* ==================== lengthStandardDeviation ==================== */
describe('lengthStandardDeviation', () => {
  it('计算标准差', () => {
    const std = lengthStandardDeviation(['a', 'abc', 'abcde'])
    expect(std).toBeGreaterThan(0)
  })

  it('单个值返回0', () => {
    expect(lengthStandardDeviation(['abc'])).toBe(0)
  })
})

/* ==================== scoreColumn ==================== */
describe('scoreColumn', () => {
  it('优质列得分高', () => {
    // 无重复、长度适中、非数字
    const score = scoreColumn(['张三丰', '李四海', '王五峰'])
    expect(score).toBeGreaterThanOrEqual(70)
  })

  it('有重复项得分降低', () => {
    const scoreWithDup = scoreColumn(['张三', '李四', '张三'])
    const scoreClean = scoreColumn(['张三', '李四', '王五'])
    expect(scoreWithDup).toBeLessThan(scoreClean)
  })

  it('全数字列不再扣分（学号等唯一标识很有用）', () => {
    // 纯数字唯一值只受其他因素影响，不因数字而扣分
    const score = scoreColumn(['001', '002', '003'])
    expect(score).toBeGreaterThanOrEqual(70)
  })

  it('高空白率得分降低', () => {
    const score = scoreColumn(['a', '', '', '', ''])
    expect(score).toBeLessThan(60)
  })

  it('平均字数低于2扣分', () => {
    const scoreShort = scoreColumn(['a', 'b', 'c'])
    const scoreLong = scoreColumn(['abc', 'def', 'ghi'])
    expect(scoreShort).toBeLessThan(scoreLong)
  })
})

/* ==================== analyzeColumns ==================== */
describe('analyzeColumns', () => {
  const makeCol = (id: string, name: string, values: string[]): TableColumn => ({
    id,
    name,
    values,
    selected: false,
    recommendation: 'neutral',
    reason: null,
  })

  it('为推荐列生成推荐状态', () => {
    const cols = [makeCol('c1', '姓名', ['张三', '李四', '王五'])]
    const results = analyzeColumns(cols)
    expect(results[0]!.recommendation).toBe('recommended')
    expect(results[0]!.reason).toBeNull()
  })

  it('重复列标记为 neutral（有提示）', () => {
    const cols = [makeCol('c1', '重复列', ['张三', '张三', '李四'])]
    const results = analyzeColumns(cols)
    // 重复文字 → priority 5 → neutral
    expect(results[0]!.recommendation).toBe('neutral')
    expect(results[0]!.reason).toBeTruthy()
    expect(results[0]!.reason).toContain('重复')
  })

  it('短文字唯一列仍推荐（带提示）', () => {
    const cols = [makeCol('c1', '短列', ['a', 'b', 'c'])]
    const results = analyzeColumns(cols)
    // 唯一文字，字数<2 → priority 3 → recommended with hint
    expect(results[0]!.recommendation).toBe('recommended')
    expect(results[0]!.reason).toContain('字数')
  })

  it('纯数字唯一列标记为推荐（学号等）', () => {
    const cols = [makeCol('c1', '学号', ['001', '002', '003'])]
    const results = analyzeColumns(cols)
    // 唯一数字 → priority 2 → recommended
    expect(results[0]!.recommendation).toBe('recommended')
    expect(results[0]!.reason).toContain('纯数字')
  })

  it('返回 score 在 0-100 之间', () => {
    const cols = [makeCol('c1', '测试', ['a', 'b', 'c'])]
    const results = analyzeColumns(cols)
    expect(results[0]!.score).toBeGreaterThanOrEqual(0)
    expect(results[0]!.score).toBeLessThanOrEqual(100)
  })
})

/* ==================== getDefaultSelectedColumns ==================== */
describe('getDefaultSelectedColumns', () => {
  const makeCol = (id: string, name: string, values: string[]): TableColumn => ({
    id, name, values, selected: false, recommendation: 'neutral', reason: null,
  })

  it('默认选中推荐的列', () => {
    const cols = [
      makeCol('c1', '好列', ['张三', '李四', '王五']),
      makeCol('c2', '坏列', ['a', 'b', 'a']),
    ]
    const analyses = analyzeColumns(cols)
    const selected = getDefaultSelectedColumns(cols, analyses)
    expect(selected).toContain('c1')
    expect(selected).not.toContain('c2')
  })
})
