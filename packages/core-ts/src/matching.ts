/**
 * 3.0 的核心：只基于文件名的匹配（规范见 spec/matching.md）。
 *
 * 规则（AGENTS.md 第 1 节）：不得读取文件内容，不得按扩展名做特殊分支。
 * 匹配完全由「已勾选的关键字列」与文件名文本决定：
 * 1. 文件名与关键字取值都做归一化（小写、删空白、删分隔符）；
 * 2. 命中的关键字越多越可信，命中越靠前的关键字优先级越高；
 * 3. 无法区分的多个候选、以及多个文件抢同一个学生，都标记为 duplicate 交给用户裁决。
 */

import { buildNewName, rowValues } from './naming'
import { stripExtension } from './fileList'
import type { FormatSegment, MatchResult, RosterData } from './types'

/** 空白集（25 个码点，显式枚举，两端一致）。 */
const WHITESPACE_PATTERN =
  /[\u0009\u000A\u000B\u000C\u000D\u0020\u00A0\u1680\u2000\u2001\u2002\u2003\u2004\u2005\u2006\u2007\u2008\u2009\u200A\u2028\u2029\u202F\u205F\u3000\uFEFF]/g

/** 分隔符集（17 个码点，显式枚举，两端一致）。 */
const SEPARATOR_PATTERN = /[_\-–—·.、,，()（）\[\]【】]/g

/** 归一化文本：大小写、空白与常见分隔符都不参与比较。 */
export function normalizeForMatch(value: string): string {
  return value.toLowerCase().replace(WHITESPACE_PATTERN, '').replace(SEPARATOR_PATTERN, '')
}

export { stripExtension }

/** 未命中的统一结构。 */
function unmatched(fileName: string): MatchResult {
  return { fileName, rowIndex: -1, status: 'unmatched', candidateRows: [], matchedKeywords: [] }
}

/**
 * 取值是否出现在文件名里。
 *
 * 纯数字（学号、工号）要求两侧不是数字，避免「01」命中「20190101」这种假阳性；
 * 其他取值直接做子串判断。
 */
export function includesValue(text: string, value: string): boolean {
  if (value === '') return false
  if (!/^[0-9]+$/.test(value)) return text.includes(value)

  const isDigit = (char: string | undefined): boolean => char !== undefined && char >= '0' && char <= '9'
  let from = 0
  while (from <= text.length) {
    const index = text.indexOf(value, from)
    if (index < 0) return false
    if (!isDigit(text[index - 1]) && !isDigit(text[index + value.length])) return true
    from = index + 1
  }
  return false
}

/**
 * 给每个文件算出一个匹配结果。
 * 不做任何 IO，纯函数，便于 Vitest 覆盖。
 */
export function matchFiles(
  entries: readonly string[],
  roster: RosterData | null,
  keywords: readonly string[],
  segments: readonly FormatSegment[],
): MatchResult[] {
  if (!roster || keywords.length === 0) return entries.map(unmatched)

  // 关键词与它的列下标一一对应；花名册里没有的列直接跳过（不参与优先级）。
  const columns = keywords
    .map((keyword, priority) => ({ keyword, priority, column: roster.headers.indexOf(keyword) }))
    .filter((item) => item.column >= 0)
  if (columns.length === 0) return entries.map(unmatched)

  const firstPass: MatchResult[] = entries.map((fileName) => {
    const normalized = normalizeForMatch(stripExtension(fileName))

    const scored = roster.rows.map((row, rowIndex) => {
      let matchedCount = 0
      let firstPriority = Number.POSITIVE_INFINITY
      const matchedKeywords: string[] = []

      for (const { keyword, priority, column } of columns) {
        const value = normalizeForMatch(row[column] ?? '')
        if (includesValue(normalized, value)) {
          matchedCount += 1
          firstPriority = Math.min(firstPriority, priority)
          matchedKeywords.push(keyword)
        }
      }

      return { rowIndex, matchedCount, firstPriority, matchedKeywords }
    })

    const positive = scored.filter((item) => item.matchedCount > 0)
    if (positive.length === 0) return unmatched(fileName)

    const bestCount = Math.max(...positive.map((item) => item.matchedCount))
    const byCount = positive.filter((item) => item.matchedCount === bestCount)
    const bestPriority = Math.min(...byCount.map((item) => item.firstPriority))
    const finalists = byCount.filter((item) => item.firstPriority === bestPriority)

    return {
      fileName,
      rowIndex: finalists[0].rowIndex,
      status: finalists.length === 1 ? 'matched' : 'duplicate',
      candidateRows: finalists.map((item) => item.rowIndex),
      matchedKeywords: finalists[0].matchedKeywords,
    } satisfies MatchResult
  })

  // 两个文件指向同一个学生时，无法判断谁是谁：全部降级为 duplicate。
  const filesByRow = new Map<number, number>()
  for (const result of firstPass) {
    if (result.status !== 'matched') continue
    filesByRow.set(result.rowIndex, (filesByRow.get(result.rowIndex) ?? 0) + 1)
  }
  const conflictedRows = new Set(
    [...filesByRow.entries()].filter(([, count]) => count > 1).map(([rowIndex]) => rowIndex),
  )

  return firstPass.map((result) => {
    if (result.status !== 'matched') return result
    if (conflictedRows.has(result.rowIndex)) {
      return { ...result, status: 'duplicate', newName: undefined }
    }
    const row = roster.rows[result.rowIndex]
    return { ...result, newName: buildNewName(segments, rowValues(roster.headers, row)) }
  })
}

/** 学生行在界面上的展示文本：按关键字顺序拼出该行的取值。 */
export function rowLabel(
  roster: RosterData,
  rowIndex: number,
  keywords: readonly string[],
  fallback = '未知行',
): string {
  const row = roster.rows[rowIndex]
  if (!row) return fallback
  const values = keywords
    .map((keyword) => {
      const column = roster.headers.indexOf(keyword)
      return column >= 0 ? (row[column] ?? '').trim() : ''
    })
    .filter((value) => value !== '')
  return values.length > 0 ? values.join(' · ') : fallback
}
