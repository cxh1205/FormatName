/**
 * 自然排序（接近 Windows 资源管理器的排序习惯）。
 *
 * 规则：
 * - 数字段按数值比较，所以 file2 排在 file10 前面；
 * - 数字段与文字段相邻时数字在前（1.txt 在 a.txt 前）；
 * - 数值相同则前导零少的在前（3.txt 在 0003.txt 前）；
 * - 文字段忽略大小写，用 zh-CN 规则比较；
 * - 完全相等时保持原顺序（稳定排序）。
 */

const TOKEN_PATTERN = /\d+|\D+/g

function isNumericChunk(value: string): boolean {
  return /^\d+$/.test(value)
}

/** 比较两个数字段：先按数值（去前导零后按长度/字典序，避免大数精度问题），再按原始长度。 */
function compareNumeric(left: string, right: string): number {
  const leftTrimmed = left.replace(/^0+/, '') || '0'
  const rightTrimmed = right.replace(/^0+/, '') || '0'
  if (leftTrimmed.length !== rightTrimmed.length) return leftTrimmed.length - rightTrimmed.length
  if (leftTrimmed !== rightTrimmed) return leftTrimmed < rightTrimmed ? -1 : 1
  return left.length - right.length
}

export function naturalCompare(left: string, right: string): number {
  if (left === right) return 0

  const leftChunks = left.match(TOKEN_PATTERN) ?? []
  const rightChunks = right.match(TOKEN_PATTERN) ?? []
  const limit = Math.min(leftChunks.length, rightChunks.length)

  for (let index = 0; index < limit; index += 1) {
    const a = leftChunks[index]
    const b = rightChunks[index]
    const aNumeric = isNumericChunk(a)
    const bNumeric = isNumericChunk(b)

    if (aNumeric && bNumeric) {
      const compared = compareNumeric(a, b)
      if (compared !== 0) return compared
      continue
    }
    if (aNumeric !== bNumeric) return aNumeric ? -1 : 1

    const compared = a.localeCompare(b, 'zh-CN', { sensitivity: 'base' })
    if (compared !== 0) return compared
  }

  if (leftChunks.length !== rightChunks.length) return leftChunks.length - rightChunks.length
  return left.localeCompare(right, 'zh-CN', { sensitivity: 'base' })
}

/** 按某个字段自然排序；键完全相同时保持原顺序。 */
export function naturalSortBy<T>(items: readonly T[], selector: (item: T) => string): T[] {
  return items
    .map((item, index) => ({ item, index, key: selector(item) }))
    .sort((a, b) => naturalCompare(a.key, b.key) || a.index - b.index)
    .map((entry) => entry.item)
}
