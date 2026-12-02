/**
 * 文件名非法字符检测。
 *
 * 与 naming.ts 的 sanitizeFileName 使用同一组字符，但这里的目的是「提示」而不是「清理」：
 * 用户填了非法字符时要醒目标红，不能让它在预览里悄悄消失。
 */

import type { RosterData } from './types'

/** Windows / macOS / Linux 都不接受（或会造成歧义）的文件名字符。 */
export const ILLEGAL_FILENAME_CHARS = ['\\', '/', ':', '*', '?', '"', '<', '>', '|'] as const

/** 控制字符也属于非法。 */
function isControlChar(char: string): boolean {
  return char.charCodeAt(0) < 32
}

/** 把字符转成可读形式：控制字符显示成 U+0001。 */
export function displayChar(char: string): string {
  if (isControlChar(char)) {
    return `U+${char.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}`
  }
  return char
}

/** 返回文本里出现的非法字符（去重、保持出现顺序）。 */
export function illegalCharsIn(value: string): string[] {
  const found: string[] = []
  for (const char of value) {
    if (isControlChar(char) || (ILLEGAL_FILENAME_CHARS as readonly string[]).includes(char)) {
      if (!found.includes(char)) found.push(char)
    }
  }
  return found
}

export function hasIllegalChars(value: string): boolean {
  return illegalCharsIn(value).length > 0
}

/** 「/、?、*」这种可读的字符清单。 */
export function illegalCharsLabel(chars: readonly string[]): string {
  return chars.map(displayChar).join('、')
}

/** 某一列里的非法字符统计。 */
export interface ColumnIssue {
  header: string
  /** 含非法字符的单元格数量。 */
  invalidCells: number
  chars: string[]
  /** 直接展示给用户的原因。 */
  message: string
}

/**
 * 扫描花名册每列的非法字符。
 * key 是表头，只有真正出现非法字符的列才会出现。
 */
export function findColumnIssues(roster: RosterData | null): Map<string, ColumnIssue> {
  const issues = new Map<string, ColumnIssue>()
  if (!roster) return issues

  roster.headers.forEach((header, columnIndex) => {
    let invalidCells = 0
    const chars: string[] = []
    for (const row of roster.rows) {
      const value = row[columnIndex] ?? ''
      const found = illegalCharsIn(value)
      if (found.length === 0) continue
      invalidCells += 1
      for (const char of found) {
        if (!chars.includes(char)) chars.push(char)
      }
    }
    if (invalidCells === 0) return
    issues.set(header, {
      header,
      invalidCells,
      chars,
      message: `该列有 ${invalidCells} 个单元格包含文件名不支持的字符：${illegalCharsLabel(chars)}`,
    })
  })

  return issues
}
