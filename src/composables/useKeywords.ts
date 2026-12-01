import { computed } from 'vue'
import {
  computeColumnStats,
  duplicateValueGroups,
  moveItem,
  suggestKeywordColumns,
} from '../lib/keywords'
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

  /** 已选关键字，顺序即优先级。 */
  const selected = computed<string[]>(() => state.selectedKeywords)

  /** 推荐勾选：唯一值最多的列。 */
  const suggested = computed<string[]>(() => suggestKeywordColumns(stats.value))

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
