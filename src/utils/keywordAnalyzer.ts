import type { TableColumn, RecommendationStatus } from '@/types'

/**
 * 关键词分析结果
 */
export interface KeywordAnalysis {
  columnId: string
  recommendation: RecommendationStatus
  reason: string | null
  /** 综合评分 0-100 */
  score: number
  /** 优先级（数字越小越优先，用于匹配排序） */
  priority: number
  /** 是否为纯数字列 */
  isNumeric: boolean
  /** 是否有重复项 */
  hasDuplicates: boolean
}

/**
 * 检测列中是否有重复项（忽略空值）
 */
export function hasDuplicates(values: string[]): boolean {
  const nonEmpty = values.filter((v) => v.trim().length > 0)
  return new Set(nonEmpty).size < nonEmpty.length
}

/**
 * 计算列中非空值的平均字符数
 */
export function averageCharCount(values: string[]): number {
  const nonEmpty = values.filter((v) => v.trim().length > 0)
  if (nonEmpty.length === 0) return 0
  const totalChars = nonEmpty.reduce((sum, v) => sum + v.trim().length, 0)
  return totalChars / nonEmpty.length
}

/**
 * 检测列的空白率
 */
export function emptyRate(values: string[]): number {
  if (values.length === 0) return 1
  const emptyCount = values.filter((v) => v.trim().length === 0).length
  return emptyCount / values.length
}

/**
 * 检测列中值是否全部为数字（学号等唯一标识即使用纯数字也是好关键词）
 */
export function isAllNumeric(values: string[]): boolean {
  const nonEmpty = values.filter((v) => v.trim().length > 0)
  if (nonEmpty.length === 0) return false
  return nonEmpty.every((v) => !isNaN(Number(v)) && v.trim().length > 0)
}

/**
 * 检测列值长度标准差
 */
export function lengthStandardDeviation(values: string[]): number {
  const nonEmpty = values.filter((v) => v.trim().length > 0)
  if (nonEmpty.length < 2) return 0
  const lengths = nonEmpty.map((v) => v.trim().length)
  const mean = lengths.reduce((a, b) => a + b, 0) / lengths.length
  const variance = lengths.reduce((sum, l) => sum + (l - mean) ** 2, 0) / lengths.length
  return Math.sqrt(variance)
}

/**
 * 单个列的得分计算
 * 唯一性权重最高，纯数字不扣分但影响优先级
 */
export function scoreColumn(values: string[]): number {
  let score = 100
  const empty = emptyRate(values)
  if (empty > 0.5) score -= 40
  else if (empty > 0.2) score -= 15

  if (hasDuplicates(values)) score -= 35

  const avgLen = averageCharCount(values)
  if (avgLen < 1) score -= 25
  else if (avgLen < 2) score -= 10

  const stdDev = lengthStandardDeviation(values)
  if (stdDev > 10) score -= 8

  return Math.max(0, score)
}

/**
 * 计算列的优先级（数字越小越优先）
 *
 * 优先级规则：
 *   1 — 无重复 + 文字 + 字数 ≥ 2    例：姓名
 *   2 — 无重复 + 纯数字 + 字数 ≥ 2  例：学号
 *   3 — 无重复 + 文字 + 字数 < 2    例：缩写
 *   4 — 无重复 + 纯数字 + 字数 < 2  例：序号
 *   5 — 有重复 + 文字              例：部门
 *   6 — 有重复 + 数字              例：年级
 *   7 — 空值率高 / 极短             不适合
 */
export function columnPriority(values: string[]): number {
  const dup = hasDuplicates(values)
  const num = isAllNumeric(values)
  const avg = averageCharCount(values)
  const empty = emptyRate(values)

  if (empty > 0.5) return 7
  if (avg < 1) return 7

  if (!dup) {
    if (!num && avg >= 2) return 1   // 最佳：唯一文字
    if (num && avg >= 2) return 2    // 很好：唯一数字（学号）
    if (!num && avg < 2) return 3    // 一般：短文字
    return 4                          // 短数字
  }
  // 有重复
  if (!num) return 5                  // 重复文字
  return 6                            // 重复数字
}

/**
 * 优先级对应的推荐状态和说明
 */
function priorityToRecommendation(pri: number): {
  recommendation: RecommendationStatus
  reason: string | null
} {
  switch (pri) {
    case 1: return { recommendation: 'recommended', reason: null }
    case 2: return { recommendation: 'recommended', reason: '纯数字，可作为辅助匹配' }
    case 3: return { recommendation: 'recommended', reason: '字数偏短，可能匹配不精确' }
    case 4: return { recommendation: 'neutral', reason: '纯数字且字数偏短' }
    case 5: return { recommendation: 'neutral', reason: '存在重复项，匹配可能不准确' }
    case 6: return { recommendation: 'not-recommended', reason: '存在重复项且为纯数字' }
    default: return { recommendation: 'not-recommended', reason: '空值率高或字数过短，不适合作为关键词' }
  }
}

/**
 * 分析所有列，返回每列的分析结果
 */
export function analyzeColumns(columns: TableColumn[]): KeywordAnalysis[] {
  return columns.map((col) => {
    const pri = columnPriority(col.values)
    const score = scoreColumn(col.values)
    const { recommendation, reason } = priorityToRecommendation(pri)

    return {
      columnId: col.id,
      recommendation,
      reason,
      score,
      priority: pri,
      isNumeric: isAllNumeric(col.values),
      hasDuplicates: hasDuplicates(col.values),
    }
  })
}

/**
 * 获取默认推荐选择的列 ID 列表（按优先级排序）
 */
export function getDefaultSelectedColumns(
  columns: TableColumn[],
  analyses: KeywordAnalysis[],
): string[] {
  return analyses
    .filter((a) => a.recommendation === 'recommended')
    .sort((a, b) => a.priority - b.priority)
    .map((a) => a.columnId)
}

/**
 * 按优先级对分析结果排序（用于UI展示）
 */
export function sortByPriority(analyses: KeywordAnalysis[]): KeywordAnalysis[] {
  return [...analyses].sort((a, b) => a.priority - b.priority)
}
