import { describe, expect, it } from 'vitest'
import {
  columnValues,
  computeColumnStats,
  duplicateValueGroups,
  formatRate,
  moveItem,
  suggestKeywordColumns,
} from '../keywords'
import type { RosterData } from '../types'

const roster: RosterData = {
  headers: ['姓名', '学号', '班级'],
  rows: [
    ['张三', '01', '三班'],
    ['李四', '02', '三班'],
    ['张三', '03', '三班'],
    ['', '', '三班'],
  ],
  source: 'csv',
}

describe('columnValues', () => {
  it('只返回非空值并去掉首尾空白', () => {
    expect(columnValues(roster, 0)).toEqual(['张三', '李四', '张三'])
    expect(columnValues({ ...roster, rows: [[' 王五 ']] }, 0)).toEqual(['王五'])
  })
})

describe('computeColumnStats', () => {
  it('统计非空数、唯一值、重复组与非空率', () => {
    const stats = computeColumnStats(roster)
    expect(stats.map((item) => item.header)).toEqual(['姓名', '学号', '班级'])
    expect(stats[0]).toMatchObject({ nonEmpty: 3, unique: 2, duplicateGroups: 1, nonEmptyRate: 0.75 })
    expect(stats[1]).toMatchObject({ nonEmpty: 3, unique: 3, duplicateGroups: 0, nonEmptyRate: 0.75 })
    expect(stats[2]).toMatchObject({ nonEmpty: 4, unique: 1, duplicateGroups: 1, nonEmptyRate: 1 })
  })

  it('空花名册的非空率为 0', () => {
    const stats = computeColumnStats({ headers: ['姓名'], rows: [], source: 'csv' })
    expect(stats[0].nonEmptyRate).toBe(0)
  })
})

describe('suggestKeywordColumns', () => {
  it('默认推荐唯一值最多的列', () => {
    expect(suggestKeywordColumns(computeColumnStats(roster))).toEqual(['学号'])
  })

  it('没有可用列时返回空数组', () => {
    expect(
      suggestKeywordColumns(
        computeColumnStats({ headers: ['空'], rows: [['']], source: 'csv' }),
      ),
    ).toEqual([])
  })
})

describe('duplicateValueGroups', () => {
  it('列出重复取值并降序', () => {
    expect(duplicateValueGroups(roster, 0)).toEqual([{ value: '张三', count: 2 }])
    expect(duplicateValueGroups(roster, 1)).toEqual([])
  })
})

describe('moveItem', () => {
  it('上移与下移', () => {
    expect(moveItem(['a', 'b', 'c'], 2, 0)).toEqual(['c', 'a', 'b'])
    expect(moveItem(['a', 'b', 'c'], 0, 2)).toEqual(['b', 'c', 'a'])
  })

  it('越界与原地移动保持原顺序', () => {
    expect(moveItem(['a', 'b'], 0, 0)).toEqual(['a', 'b'])
    expect(moveItem(['a', 'b'], -1, 0)).toEqual(['a', 'b'])
    expect(moveItem(['a', 'b'], 2, 0)).toEqual(['a', 'b'])
  })
})

describe('formatRate', () => {
  it('百分比展示', () => {
    expect(formatRate(0)).toBe('0%')
    expect(formatRate(1)).toBe('100%')
    expect(formatRate(0.755)).toBe('75.5%')
  })
})
