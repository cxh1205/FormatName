/**
 * 命名格式的拼装。
 *
 * 格式由若干段组成：字段引用（花名册列）与分隔符都是独立元素，
 * 顺序由用户拖拽决定。这里只负责把一段格式 + 一行数据拼成文件名。
 */

import type { FormatSegment, RosterData } from './types'

/** Windows / macOS / Linux 都不接受的文件名字符。 */
const ILLEGAL_CHARS = /[\\/:*?"<>|\u0000-\u001f]/g

/** 文件名的常见分隔符，用于去除首尾多余的分隔符。 */
const EDGE_SEPARATORS = /^[-–—_·.\s]+|[-–—_·.\s]+$/g

/** 分隔符面板上的预设。空格也在其中，用于「张 三」这种格式。 */
export const SEPARATOR_PRESETS: readonly string[] = ['-', '_', ' ', '·', '.', '、', '（', '）']

/** 生成段 id。crypto.randomUUID 不可用时退回随机串。 */
export function newSegmentId(prefix: 'field' | 'sep' = 'field'): string {
  const random =
    typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function'
      ? crypto.randomUUID().slice(0, 8)
      : Math.random().toString(36).slice(2, 10)
  return `${prefix}-${random}`
}

/**
 * 清洗文件名：去掉非法字符、压缩空白、去掉首尾的点与空白，并限制长度。
 * 不处理扩展名——扩展名由调用方保留。
 */
export function sanitizeFileName(name: string): string {
  return name
    .replace(ILLEGAL_CHARS, '')
    .replace(/\s+/g, ' ')
    .replace(/^[.\s]+|[.\s]+$/g, '')
    .slice(0, 120)
}

/**
 * 按格式拼出新文件名。
 * 字段缺失时按空串处理，并去掉因此产生的首尾分隔符（`-张三` → `张三`）。
 */
export function buildNewName(
  segments: readonly FormatSegment[],
  values: Readonly<Record<string, string>>,
): string {
  const joined = segments
    .map((segment) => (segment.kind === 'field' ? (values[segment.value] ?? '').trim() : segment.value))
    .join('')
  return sanitizeFileName(joined.replace(EDGE_SEPARATORS, ''))
}

/** 格式里是否至少有一个有效字段。没有字段的格式生成不了名字。 */
export function hasFieldSegment(segments: readonly FormatSegment[]): boolean {
  return segments.some((segment) => segment.kind === 'field' && segment.value.trim() !== '')
}

/** 默认格式：关键字按优先级用下划线连接。 */
export function defaultFormatSegments(keywords: readonly string[]): FormatSegment[] {
  const segments: FormatSegment[] = []
  keywords.forEach((keyword, index) => {
    if (index > 0) segments.push({ id: newSegmentId('sep'), kind: 'separator', value: '_' })
    segments.push({ id: newSegmentId('field'), kind: 'field', value: keyword })
  })
  return segments
}

/** 格式的人类可读形式，如「姓名-学号」，用于预览标题。 */
export function describeFormat(segments: readonly FormatSegment[]): string {
  return segments
    .map((segment) => (segment.kind === 'field' ? `{${segment.value}}` : segment.value))
    .join('')
}

/** 按表头把一行数据转成字段取值表。 */
export function rowValues(headers: readonly string[], row: readonly string[]): Record<string, string> {
  const values: Record<string, string> = {}
  headers.forEach((header, index) => {
    values[header] = (row[index] ?? '').trim()
  })
  return values
}

/** 预览中的一行。 */
export interface NamePreview {
  rowIndex: number
  newName: string
  /** 这个名字在整份花名册里是否重复。 */
  duplicate: boolean
}

/**
 * 按格式给花名册生成新名字预览。
 * duplicate 基于**全部行**统计，不只统计预览的这几行。
 */
export function buildNamePreviews(
  roster: RosterData,
  segments: readonly FormatSegment[],
  limit = 8,
): { rows: NamePreview[]; duplicateGroups: number } {
  const names = roster.rows.map((row) => buildNewName(segments, rowValues(roster.headers, row)))
  const counts = new Map<string, number>()
  for (const name of names) counts.set(name, (counts.get(name) ?? 0) + 1)

  const rows = names.slice(0, limit).map((newName, rowIndex) => ({
    rowIndex,
    newName,
    duplicate: (counts.get(newName) ?? 0) > 1,
  }))

  const duplicateGroups = [...counts.values()].filter((count) => count > 1).length
  return { rows, duplicateGroups }
}
