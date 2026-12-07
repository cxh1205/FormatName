/**
 * 命名格式的拼装（规范见 spec/naming-and-plan.md §2–§4）。
 *
 * 格式由若干段组成：字段引用（花名册列）与分隔符都是独立元素，
 * 顺序由用户拖拽决定。这里只负责把一段格式 + 一行数据拼成文件名。
 */

import { trimWhitespace } from './text'
import type { FormatSegment, RosterData } from './types'

/** Windows / macOS / Linux 都不接受的文件名字符。 */
const ILLEGAL_CHARS = /[\\/:*?"<>|\u0000-\u001f]/g

/** 空白集（显式枚举，两端一致）。 */
const WHITESPACE_RUN = /[\u0009\u000a\u000b\u000c\u000d\u0020\u00a0\u1680\u2000-\u200a\u2028\u2029\u202f\u205f\u3000\ufeff]+/g

/** 首尾要一起去掉的「点 + 空白」。 */
const EDGE_DOTS_AND_SPACES = /^[.\u0009-\u000d\u0020\u00a0\u1680\u2000-\u200a\u2028\u2029\u202f\u205f\u3000\ufeff]+|[.\u0009-\u000d\u0020\u00a0\u1680\u2000-\u200a\u2028\u2029\u202f\u205f\u3000\ufeff]+$/g

/** 文件名主体的长度上限（按 Unicode 码点）。 */
export const MAX_NAME_CODEPOINTS = 120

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
 * 清洗文件名主体：删非法字符 → 空白折叠 → 去首尾的点与空白 → 截断到 120 码点。
 * 四步顺序不可交换（控制字符是被「删除」而不是被折叠成空格）。
 */
export function sanitizeFileName(name: string): string {
  const withoutIllegal = name.replace(ILLEGAL_CHARS, '')
  const collapsed = withoutIllegal.replace(WHITESPACE_RUN, ' ')
  const trimmed = collapsed.replace(EDGE_DOTS_AND_SPACES, '')
  return [...trimmed].slice(0, MAX_NAME_CODEPOINTS).join('')
}

/**
 * 按格式拼出新文件名主体。
 *
 * 用户显式加进格式的分隔符会原样保留（包括末尾的 `_`、`-`），
 * 否则「预览里看不到、实际生成却有」会让人困惑。
 * 只有文件名本身非法的尾部空格与点会被 sanitizeFileName 去掉。
 * 字段缺失时按空串处理，分隔符也照原样保留。
 */
export function buildNewName(
  segments: readonly FormatSegment[],
  values: Readonly<Record<string, string>>,
): string {
  const joined = segments
    .map((segment) =>
      segment.kind === 'field' ? trimWhitespace(values[segment.value] ?? '') : segment.value,
    )
    .join('')
  return sanitizeFileName(joined)
}

/**
 * 把主体接回原文件名的扩展名（扩展名含点、保留原始大小写）。
 * 最终名字的长度上界 = 主体 + 扩展名 ≤ 120 码点。
 */
export function withExtension(base: string, fileName: string): string {
  const dot = fileName.lastIndexOf('.')
  const extension = dot > 0 ? fileName.slice(dot) : ''
  const room = Math.max(1, MAX_NAME_CODEPOINTS - [...extension].length)
  const trimmed = [...base].slice(0, room).join('')
  return trimmed === '' ? '' : `${trimmed}${extension}`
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
    values[header] = trimWhitespace(row[index] ?? '')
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
