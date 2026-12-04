import { computed } from 'vue'
import {
  computeColumnStats,
  duplicateValueGroups,
  moveItem,
} from '../lib/keywords'
import { getActiveKeywordStrategy, recommendKeywords } from '../lib/keywordStrategy'
import type { RosterColumnStats } from '../lib/types'
import { useWorkflow } from './useWorkflow'

/** 某一列里重复出现的姓名，用于提示“这些名字会被错误匹配”。 */
export interface DuplicatePreview {
  header: string
  values: { value: string; count: number }[]
}

/**
 * 第 2 步：关键字统计与优先级。
 * 勾选顺序即匹配优先级，排在前面的列先参与匹配。
 */
export function useKeywords() {
  const { state, setKeywords } = useWorkflow()

  const stats = computed<RosterColumnStats[]>(() =>
    state.roster ? computeColumnStats(state.roster) : [],
  )

  /** 已选关键词，顺序即优先级。 */
  const selected = computed<string[]>(() => state.selectedKeywords)

  /** 策略给出的推荐（列名 + 原因）。默认策略：姓名 > 学号 > 重复率为 0 的列。 */
  const recommendation = computed(() => recommendKeywords(stats.value))

  /** 推荐勾选的列，顺序即优先级。 */
  const suggested = computed<string[]>(() => recommendation.value.headers)

  /** 策略主动跳过的列（短序号、日期、长文本等）。 */
  const skipped = computed<string[]>(() => recommendation.value.skipped ?? [])

  /** 当前生效的推荐策略名，展示在第 2 步。 */
  const strategyName = computed(() => getActiveKeywordStrategy().name)

  const strategyReason = computed(() => recommendation.value.reason)

  /** 按优先级列出已选列里的重复值，最多保留前 6 条。 */
  const duplicates = computed<DuplicatePreview[]>(() => {
    const roster = state.roster
    if (!roster) return []
    return selected.value.map((header) => {
      const column = stats.value.find((item) => item.header === header)
      const values = column ? duplicateValueGroups(roster, column.index).slice(0, 6) : []
      return { header, values }
    })
  })

  const hasDuplicates = computed(() => duplicates.value.some((item) => item.values.length > 0))

  /** 进入第 2 步时补默认勾选；不改步骤，不打断用户当前位置。 */
  function ensureDefaults(): void {
    if (state.selectedKeywords.length === 0 && suggested.value.length > 0) {
      setKeywords(suggested.value, { keepStep: true })
    }
  }

  function isSelected(header: string): boolean {
    return selected.value.includes(header)
  }

  function toggle(header: string): void {
    const next = isSelected(header)
      ? selected.value.filter((item) => item !== header)
      : [...selected.value, header]
    setKeywords(next)
  }

  function move(from: number, to: number): void {
    setKeywords(moveItem(selected.value, from, to))
  }

  function useSuggested(): void {
    setKeywords(suggested.value)
  }

  function clearAll(): void {
    setKeywords([])
  }

  return {
    stats,
    selected,
    suggested,
    skipped,
    strategyName,
    strategyReason,
    duplicates,
    hasDuplicates,
    ensureDefaults,
    isSelected,
    toggle,
    move,
    useSuggested,
    clearAll,
  }
}
