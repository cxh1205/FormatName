/**
 * 关键字统计与优先级。
 *
 * 第 2 步的职责是让用户看清每列的数据质量，再决定用哪些列参与文件名匹配。
 * 统计全部是纯函数，输入 RosterData，输出 RosterColumnStats。
 */

import type { RosterColumnStats, RosterData } from './types'

/** 取某列的全部非空单元格，去首尾空白。 */
export function columnValues(roster: RosterData, index: number): string[] {
  return roster.rows
    .map((row) => (row[index] ?? '').trim())
    .filter((value) => value !== '')
}

/** 统计单列：非空数、唯一值数、重复组数、非空率。 */
export function computeColumnStats(roster: RosterData): RosterColumnStats[] {
  const total = roster.rows.length
  return roster.headers.map((header, index) => {
    const values = columnValues(roster, index)
    const counts = new Map<string, number>()
    for (const value of values) counts.set(value, (counts.get(value) ?? 0) + 1)
    let duplicateGroups = 0
    for (const count of counts.values()) {
      if (count > 1) duplicateGroups += 1
    }
    return {
      index,
      header,
      nonEmpty: values.length,
      unique: counts.size,
      duplicateGroups,
      nonEmptyRate: total === 0 ? 0 : values.length / total,
    }
  })
}

/**
 * 默认勾选：唯一值最多的列。
 * 唯一值多意味着这一列最可能承载“唯一标识”（姓名/学号），匹配撞车概率最低。
 * 全空列不参与推荐。
 */
export function suggestKeywordColumns(stats: RosterColumnStats[]): string[] {
  const usable = stats.filter((item) => item.unique > 0)
  if (usable.length === 0) return []
  const best = usable.reduce((winner, item) => (item.unique > winner.unique ? item : winner), usable[0])
  return [best.header]
}

/** 单列里重复出现的取值及次数，按次数降序。第 2 步用它提示“哪些名字撞了”。 */
export function duplicateValueGroups(roster: RosterData, index: number): { value: string; count: number }[] {
  const counts = new Map<string, number>()
  for (const value of columnValues(roster, index)) counts.set(value, (counts.get(value) ?? 0) + 1)
  return [...counts.entries()]
    .filter(([, count]) => count > 1)
    .map(([value, count]) => ({ value, count }))
    .sort((a, b) => b.count - a.count || a.value.localeCompare(b.value, 'zh-CN'))
}

/** 移动数组元素，用于调整关键字的匹配优先级。越界时原样返回。 */
export function moveItem<T>(items: readonly T[], from: number, to: number): T[] {
  const next = [...items]
  if (from < 0 || from >= next.length || to < 0 || to >= next.length || from === to) return next
  const [moved] = next.splice(from, 1)
  next.splice(to, 0, moved)
  return next
}

/** 百分比展示，保留一位小数。 */
export function formatRate(rate: number): string {
  return `${(rate * 100).toFixed(rate === 0 || rate === 1 ? 0 : 1)}%`
}
