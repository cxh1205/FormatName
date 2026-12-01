import { computed } from 'vue'
import {
  buildNewName,
  defaultFormatSegments,
  describeFormat,
  hasFieldSegment,
  newSegmentId,
  rowValues,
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

  /** 可用的字段：第 2 步勾选的关键字，顺序即优先级。 */
  const fields = computed<string[]>(() => state.selectedKeywords)

  const segments = computed<FormatSegment[]>(() => state.formatSegments)

  const formatLabel = computed(() => describeFormat(segments.value))

  const hasField = computed(() => hasFieldSegment(segments.value))

  const separators = SEPARATOR_PRESETS

  /** 按当前格式给花名册前几行生成新名字，并标出重名。 */
  const previews = computed<FormatPreviewRow[]>(() => {
    const roster = state.roster
    if (!roster) return []
    const names = roster.rows.map((row) => buildNewName(state.formatSegments, rowValues(roster.headers, row)))
    const counts = new Map<string, number>()
    for (const name of names) counts.set(name, (counts.get(name) ?? 0) + 1)

    return roster.rows.slice(0, PREVIEW_LIMIT).map((_, index) => ({
      index,
      newName: names[index],
      duplicate: (counts.get(names[index]) ?? 0) > 1,
    }))
  })

  /** 全部行里的重名数量（含预览之外的行）。 */
  const duplicateCount = computed(() => {
    const roster = state.roster
    if (!roster) return 0
    const counts = new Map<string, number>()
    for (const row of roster.rows) {
      const name = buildNewName(state.formatSegments, rowValues(roster.headers, row))
      counts.set(name, (counts.get(name) ?? 0) + 1)
    }
    return [...counts.values()].filter((count) => count > 1).length
  })

  /** 进入第 3 步时补一份默认格式，不改变步骤。 */
  function ensureDefaults(): void {
    if (!hasField.value && fields.value.length > 0) {
      setFormatSegments(defaultFormatSegments(fields.value), { keepStep: true })
    }
  }

  function addField(header: string): void {
    setFormatSegments([...segments.value, { id: newSegmentId('field'), kind: 'field', value: header }])
  }

  function addSeparator(value: string): void {
    if (value === '') return
    setFormatSegments([...segments.value, { id: newSegmentId('sep'), kind: 'separator', value }])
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
    segments,
    separators,
    formatLabel,
    hasField,
    previews,
    duplicateCount,
    ensureDefaults,
    addField,
    addSeparator,
    removeSegment,
    reorder,
    resetToDefault,
    clearAll,
  }
}
