import { computed } from 'vue'
import { findColumnIssues, illegalCharsLabel } from '../lib/filename'
import {
  buildNamePreviews,
  defaultFormatSegments,
  describeFormat,
  hasFieldSegment,
  newSegmentId,
  SEPARATOR_PRESETS,
} from '../lib/naming'
import type { FormatSegment } from '../lib/types'
import { useWorkflow } from './useWorkflow'

/** 预览表中的一行。 */
export interface FormatPreviewRow {
  index: number
  newName: string
  duplicate: boolean
}

/** 预览行数上限：够看出格式效果，又不至于把页面撑长。 */
const PREVIEW_LIMIT = 8

/**
 * 第 3 步：格式编排。
 * 字段与分隔符都是列表里的独立元素，顺序可拖拽，分隔符可以重复出现。
 */
export function useFormatBuilder() {
  const { state, setFormatSegments } = useWorkflow()

  /** 可用的字段：第 2 步勾选的关键字，顺序即优先级（默认格式用它）。 */
  const fields = computed<string[]>(() => state.selectedKeywords)

  /** 编排区可选字段：花名册的全部表头，不再局限于已勾选的关键字。 */
  const paletteFields = computed<string[]>(() => state.roster?.headers ?? [])

  /** 花名册里出现非法文件名字符的列。 */
  const columnIssues = computed(() => findColumnIssues(state.roster))

  const columnIssueList = computed(() => [...columnIssues.value.values()])

  /** 字段名 → 提示文案，供面板与编排区标红。文案在外壳拼装（核心只返回码与数据）。 */
  const fieldIssueMessages = computed<Record<string, string>>(() => {
    const messages: Record<string, string> = {}
    for (const issue of columnIssues.value.values()) {
      messages[issue.header] = `该列有 ${issue.invalidCells} 个单元格包含文件名不支持的字符：${illegalCharsLabel(issue.chars)}`
    }
    return messages
  })

  const segments = computed<FormatSegment[]>(() => state.formatSegments)

  const formatLabel = computed(() => describeFormat(segments.value))

  const hasField = computed(() => hasFieldSegment(segments.value))

  const separators = SEPARATOR_PRESETS

  /** 按当前格式给花名册前几行生成新名字，并标出重名。 */
  const previewData = computed(() =>
    state.roster
      ? buildNamePreviews(state.roster, state.formatSegments, PREVIEW_LIMIT)
      : { rows: [], duplicateGroups: 0 },
  )

  const previews = computed<FormatPreviewRow[]>(() =>
    previewData.value.rows.map((row) => ({
      index: row.rowIndex,
      newName: row.newName,
      duplicate: row.duplicate,
    })),
  )

  /** 全部行里的重名组数（含预览之外的行）。 */
  const duplicateCount = computed(() => previewData.value.duplicateGroups)

  /** 进入第 3 步时补一份默认格式，不改变步骤。 */
  function ensureDefaults(): void {
    if (!hasField.value && fields.value.length > 0) {
      setFormatSegments(defaultFormatSegments(fields.value), { keepStep: true })
    }
  }

  function addField(header: string): void {
    insertSegment('field', header, segments.value.length)
  }

  function addSeparator(value: string): void {
    if (value === '') return
    insertSegment('separator', value, segments.value.length)
  }

  /** 在指定位置插入一个段。调色板拖拽与点击都走这里。 */
  function insertSegment(kind: 'field' | 'separator', value: string, index: number): void {
    if (value.trim() === '' && kind === 'field') return
    const next = [...segments.value]
    const at = Math.max(0, Math.min(index, next.length))
    next.splice(at, 0, {
      id: newSegmentId(kind === 'field' ? 'field' : 'sep'),
      kind,
      value,
    })
    setFormatSegments(next)
  }

  function removeSegment(id: string): void {
    setFormatSegments(segments.value.filter((segment) => segment.id !== id))
  }

  /** 拖拽结束后提交新顺序。 */
  function reorder(next: readonly FormatSegment[]): void {
    setFormatSegments([...next])
  }

  function resetToDefault(): void {
    setFormatSegments(defaultFormatSegments(fields.value))
  }

  function clearAll(): void {
    setFormatSegments([])
  }

  return {
    fields,
    paletteFields,
    columnIssues,
    columnIssueList,
    fieldIssueMessages,
    segments,
    separators,
    formatLabel,
    hasField,
    previews,
    duplicateCount,
    ensureDefaults,
    addField,
    addSeparator,
    insertSegment,
    removeSegment,
    reorder,
    resetToDefault,
    clearAll,
  }
}
