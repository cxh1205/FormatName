/**
 * 命名格式的 CLI 适配：预设 + 自定义模板解析。
 *
 * 复用 lib/naming 的 FormatSegment 与 buildNewName，这里只负责把用户说出的
 * 「期望格式」转成 segments：模板用 `{字段}` 引用列，其余字符当分隔符原样保留。
 */

import {
  defaultFormatSegments,
  describeFormat,
  hasFieldSegment,
  newSegmentId,
} from '../../src/lib/naming'
import { rankKeywordColumns } from '../../src/lib/keywordStrategy'
import { computeColumnStats } from '../../src/lib/keywords'
import type { FormatSegment, RosterData } from '../../src/lib/types'

export interface FormatPreset {
  id: string
  name: string
  description: string
  /** 按已选关键词与花名册构建 segments；无法构建时返回 null。 */
  build(keywords: readonly string[], roster: RosterData): FormatSegment[] | null
}

/** 把一组字段用 _ 连接成 segments。 */
function joinFields(fields: readonly string[]): FormatSegment[] {
  const segments: FormatSegment[] = []
  fields.forEach((field, index) => {
    if (index > 0) segments.push({ id: newSegmentId('sep'), kind: 'separator', value: '_' })
    segments.push({ id: newSegmentId('field'), kind: 'field', value: field })
  })
  return segments
}

/** 在已选关键词里挑出姓名类 / 号码类列（顺序保持用户勾选顺序）。 */
function classifySelected(keywords: readonly string[], roster: RosterData) {
  const stats = computeColumnStats(roster)
  const ranked = rankKeywordColumns(stats)
  const name = new Set(ranked.name.map((item) => item.header))
  const id = new Set(ranked.id.map((item) => item.header))
  const selected = keywords.filter((keyword) => roster.headers.includes(keyword))
  return {
    name: selected.filter((keyword) => name.has(keyword)),
    id: selected.filter((keyword) => id.has(keyword)),
    rest: selected.filter((keyword) => !name.has(keyword) && !id.has(keyword)),
  }
}

export const FORMAT_PRESETS: readonly FormatPreset[] = [
  {
    id: 'all',
    name: '全部关键词',
    description: '按勾选顺序用下划线连接全部关键词（默认）',
    build: (keywords) => joinFields(keywords),
  },
  {
    id: 'name_id',
    name: '姓名_号码',
    description: '姓名类列在前，号码类列在后，下划线连接',
    build: (keywords, roster) => {
      const { name, id } = classifySelected(keywords, roster)
      const fields = [...name, ...id]
      return fields.length > 0 ? joinFields(fields) : null
    },
  },
  {
    id: 'id_name',
    name: '号码_姓名',
    description: '号码类列在前，姓名类列在后，下划线连接',
    build: (keywords, roster) => {
      const { name, id } = classifySelected(keywords, roster)
      const fields = [...id, ...name]
      return fields.length > 0 ? joinFields(fields) : null
    },
  },
  {
    id: 'name',
    name: '仅姓名',
    description: '只取姓名类列',
    build: (keywords, roster) => {
      const { name } = classifySelected(keywords, roster)
      return name.length > 0 ? joinFields(name) : null
    },
  },
  {
    id: 'id',
    name: '仅号码',
    description: '只取号码类列',
    build: (keywords, roster) => {
      const { id } = classifySelected(keywords, roster)
      return id.length > 0 ? joinFields(id) : null
    },
  },
]

export function presetById(id: string): FormatPreset | undefined {
  return FORMAT_PRESETS.find((preset) => preset.id === id)
}

/**
 * 把「{姓名}-{学号}」这样的模板解析成 segments。
 * `{字段}` 引用花名册列名；其余文字当分隔符。字段名不在表头里时报错。
 */
export function parseFormatTemplate(template: string, headers: readonly string[]): FormatSegment[] {
  const text = template.trim()
  if (text === '') throw new Error('格式模板不能为空')

  const segments: FormatSegment[] = []
  const pattern = /\{([^{}]+)\}|[^{}]+/g
  let match: RegExpExecArray | null
  while ((match = pattern.exec(text)) !== null) {
    const token = match[0]
    if (token.startsWith('{') && token.endsWith('}')) {
      const field = token.slice(1, -1).trim()
      if (!headers.includes(field)) {
        throw new Error(`模板里的字段「${field}」不在花名册表头中（可用字段：${headers.join('、')}）`)
      }
      segments.push({ id: newSegmentId('field'), kind: 'field', value: field })
    } else {
      segments.push({ id: newSegmentId('sep'), kind: 'separator', value: token })
    }
  }

  if (!hasFieldSegment(segments)) throw new Error('模板里至少需要一个 {字段}')
  return segments
}

/** 人类可读的当前格式。 */
export function formatLabel(segments: readonly FormatSegment[]): string {
  if (segments.length === 0) return '（空）'
  return describeFormat(segments)
}

export { defaultFormatSegments }
