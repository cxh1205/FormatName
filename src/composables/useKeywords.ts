import { computed, ref, watch } from 'vue'

import { engine } from '../engine'
import { moveItem } from '../lib/ui/text'
import { messageOf } from '../i18n/messages'
import type {
  KeywordRecommendation,
  KeywordSkipReasonCode,
  RosterColumnStats,
} from '../engine/contract'
import { useWorkflow } from './useWorkflow'

/** 某一列里重复出现的姓名，用于提示“这些名字会被错误匹配”。 */
export interface DuplicatePreview {
  header: string
  values: { value: string; count: number }[]
}

/**
 * 第 2 步：关键字统计与优先级。
 * 勾选顺序即匹配优先级，排在前面的列先参与匹配。
 *
 * 列统计与推荐都走**引擎**（桌面端由 Rust 算，网页端由 TypeScript 算）。
 */
export function useKeywords() {
  const { state, setKeywords } = useWorkflow()

  const stats = ref<RosterColumnStats[]>([])
  const recommendation = ref<KeywordRecommendation | null>(null)

  /** 重新计算列统计与推荐。 */
  async function refresh(): Promise<void> {
    if (!state.roster) {
      stats.value = []
      recommendation.value = null
      return
    }
    stats.value = await engine.columnStats(state.roster)
    recommendation.value = await engine.recommendKeywords(stats.value)

    // 已选列里的重复取值：界面用它们提示「哪些名字会撞车」。
    const groups: Record<string, Array<{ value: string; count: number }>> = {}
    for (const column of stats.value) {
      groups[column.header] = await engine.duplicateValueGroups(state.roster, column.index)
    }
    duplicateGroups.value = groups
  }

  /** 已选关键词，顺序即优先级。 */
  const selected = computed<string[]>(() => state.selectedKeywords)

  /** 推荐勾选的列，顺序即优先级。 */
  const suggested = computed<string[]>(() => recommendation.value?.headers ?? [])

  /** 策略主动跳过的列（短序号、日期、长文本等），带原因码。 */
  const skipped = computed<Array<{ header: string; reasonCode: KeywordSkipReasonCode }>>(
    () => recommendation.value?.skipped ?? [],
  )

  /** 结论文案：核心只给码，文案在这里按语言映射。 */
  const reasonText = computed(() =>
    recommendation.value
      ? messageOf('reason', recommendation.value.reasonCode, { count: suggested.value.length })
      : '',
  )

  /** 某一列里重复出现的取值（引擎算）。 */
  const duplicateGroups = ref<Record<string, Array<{ value: string; count: number }>>>({})

  /** 按优先级列出已选列里的重复值，最多保留前 6 条。 */
  const duplicates = computed<DuplicatePreview[]>(() => {
    const roster = state.roster
    if (!roster) return []
    return selected.value.map((header) => {
      const values = (duplicateGroups.value[header] ?? []).slice(0, 6)
      return { header, values }
    })
  })

  const hasDuplicates = computed(() => duplicates.value.some((item) => item.values.length > 0))

  /** 进入第 2 步时补默认勾选；不改步骤，不打断用户当前位置。 */
  async function ensureDefaults(): Promise<void> {
    if (state.selectedKeywords.length === 0 && suggested.value.length > 0) {
      await setKeywords(suggested.value, { keepStep: true })
    }
  }

  function isSelected(header: string): boolean {
    return selected.value.includes(header)
  }

  async function toggle(header: string): Promise<void> {
    const next = isSelected(header)
      ? selected.value.filter((item) => item !== header)
      : [...selected.value, header]
    await setKeywords(next)
  }

  async function move(from: number, to: number): Promise<void> {
    await setKeywords(moveItem(selected.value, from, to))
  }

  async function useSuggested(): Promise<void> {
    await setKeywords(suggested.value)
  }

  async function clearAll(): Promise<void> {
    await setKeywords([])
  }

  // 花名册变化时重新统计与推荐。
  watch(
    () => state.roster,
    () => void refresh(),
    { immediate: true },
  )

  return {
    stats,
    selected,
    suggested,
    skipped,
    reasonText,
    duplicates,
    hasDuplicates,
    refresh,
    ensureDefaults,
    isSelected,
    toggle,
    move,
    useSuggested,
    clearAll,
  }
}
