import { computed, ref, watch } from 'vue'
import { findColumnIssues, illegalCharsLabel } from '../lib/ui/filename'
import { newSegmentId, SEPARATOR_PRESETS } from '../lib/ui/text'
import { engine } from '../engine'
import type { FormatSegment } from '../engine/contract'
import { t } from '../i18n'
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
 *
 * 预览与默认格式由**引擎**算（桌面端走 Rust，网页端走 TypeScript）。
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
      messages[issue.header] = t('该列有 {count} 个单元格包含文件名不支持的字符：{chars}', {
        count: issue.invalidCells,
        chars: illegalCharsLabel(issue.chars),
      })
    }
    return messages
  })

  const segments = computed<FormatSegment[]>(() => state.formatSegments)

  /** 格式的可读描述（引擎算）。 */
  const formatLabel = ref('')

  /** 格式里是否至少有一个字段（引擎算）。 */
  const hasField = ref(false)

  const separators = SEPARATOR_PRESETS

  /** 按当前格式给花名册前几行生成新名字，并标出重名。 */
  const previewData = ref<{
    rows: Array<{ rowIndex: number; newName: string; duplicate: boolean }>
    duplicateGroups: number
  }>({ rows: [], duplicateGroups: 0 })

  const previews = computed<FormatPreviewRow[]>(() =>
    previewData.value.rows.map((row) => ({
      index: row.rowIndex,
      newName: row.newName,
      duplicate: row.duplicate,
    })),
  )

  /** 全部行里的重名组数（含预览之外的行）。 */
  const duplicateCount = computed(() => previewData.value.duplicateGroups)

  /** 重新计算描述、字段检查与预览。 */
  async function refresh(): Promise<void> {
    formatLabel.value = await engine.describeFormat(segments.value)
    hasField.value = segments.value.some(
      (segment) => segment.kind === 'field' && segment.value.trim() !== '',
    )
    if (state.roster) {
      previewData.value = await engine.buildNamePreviews(
        state.roster,
        segments.value,
        PREVIEW_LIMIT,
      )
    } else {
      previewData.value = { rows: [], duplicateGroups: 0 }
    }
  }

  /** 进入第 3 步时补一份默认格式，不改变步骤。 */
  async function ensureDefaults(): Promise<void> {
    if (!hasField.value && fields.value.length > 0) {
      const defaults = await engine.defaultFormatSegments(fields.value)
      await setFormatSegments(defaults, { keepStep: true })
    }
  }

  async function addField(header: string): Promise<void> {
    await insertSegment('field', header, segments.value.length)
  }

  async function addSeparator(value: string): Promise<void> {
    if (value === '') return
    await insertSegment('separator', value, segments.value.length)
  }

  /** 在指定位置插入一个段。调色板拖拽与点击都走这里。 */
  async function insertSegment(
    kind: 'field' | 'separator',
    value: string,
    index: number,
  ): Promise<void> {
    if (value.trim() === '' && kind === 'field') return
    const next = [...segments.value]
    const at = Math.max(0, Math.min(index, next.length))
    next.splice(at, 0, {
      id: newSegmentId(kind === 'field' ? 'field' : 'sep'),
      kind,
      value,
    })
    await setFormatSegments(next)
  }

  async function removeSegment(id: string): Promise<void> {
    await setFormatSegments(segments.value.filter((segment) => segment.id !== id))
  }

  /** 拖拽结束后提交新顺序。 */
  async function reorder(next: readonly FormatSegment[]): Promise<void> {
    await setFormatSegments([...next])
  }

  async function resetToDefault(): Promise<void> {
    const defaults = await engine.defaultFormatSegments(fields.value)
    await setFormatSegments(defaults)
  }

  async function clearAll(): Promise<void> {
    await setFormatSegments([])
  }

  // 格式或花名册变化时重算。
  watch(
    () => [state.formatSegments, state.roster],
    () => void refresh(),
    { deep: true, immediate: true },
  )

  return {
    fields,
    paletteFields,
    columnIssueList,
    fieldIssueMessages,
    segments,
    formatLabel,
    hasField,
    separators,
    previews,
    duplicateCount,
    refresh,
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
