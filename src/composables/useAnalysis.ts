/**
 * 第 5 步：文件名匹配与映射队列。
 *
 * 匹配、目标名分配都走**引擎**（桌面端由 Rust 算，网页端由 TypeScript 算）；
 * 这里只做展示拼装与用户动作。
 *
 * 自动匹配只给出建议；真正写进 state.mappings 的是本模块的 assign 系列动作。
 */

import { computed, ref, watch } from 'vue'

import { engine } from '../engine'
import type { MappingPair, MatchResult } from '../engine/contract'
import { rowLabel } from '../lib/ui/text'
import { t } from '../i18n'
import { useWorkflow } from './useWorkflow'

/** 队列里一个文件的状态：已映射 / 需要裁决 / 未命中。 */
export type QueueStatus = 'mapped' | 'duplicate' | 'unmatched'

export interface QueueEntry {
  fileName: string
  index: number
  status: QueueStatus
  mapping?: MappingPair
  suggestion?: MatchResult
  /** 当前生效的行号；-1 表示自定义名称或未映射。 */
  rowIndex: number
  newName: string
  /** 目标名因重名被自动编号时的编号；0 表示没有编号。 */
  duplicateIndex: number
  /** 是否与其他文件映射到了同一个学生。 */
  duplicateStudent: boolean
  /** 自动匹配给出的候选行。 */
  candidates: number[]
}

/** 右侧学生列表的一行。 */
export interface RosterRow {
  rowIndex: number
  /** 按关键字拼出的学生标识，用于搜索与辅助识别。 */
  label: string
  /** 按当前格式算出的新文件名（不含扩展名），用户按它来选择。 */
  newName: string
  takenBy: string[]
}

/**
 * 第 5 步：文件名匹配与映射队列。
 */
export function useAnalysis() {
  const { state, setMappings } = useWorkflow()

  const roster = computed(() => state.roster)
  const keywords = computed<string[]>(() => state.selectedKeywords)

  /** 匹配结果（引擎算）。 */
  const suggestions = ref<MatchResult[]>([])

  /** 目标名分配（引擎算，与第 6 步执行计划同源）。 */
  const targets = ref<Array<{ fileName: string; target: string; duplicateIndex: number }>>([])

  /** 学生的展示名（按关键字拼出）。 */
  const rosterLabels = ref<string[]>([])

  /** 每个学生按当前格式算出的新名字（不含扩展名）。 */
  const previewNames = ref<string[]>([])

  const mappingMap = computed(() => {
    const map = new Map<string, MappingPair>()
    for (const mapping of state.mappings) map.set(mapping.fileName, mapping)
    return map
  })

  const assignmentMap = computed(() => {
    const map = new Map<string, { fileName: string; target: string; duplicateIndex: number }>()
    for (const item of targets.value) map.set(item.fileName, item)
    return map
  })

  /** 每个学生被多少个文件映射。 */
  const rowUsage = computed(() => {
    const counts = new Map<number, number>()
    for (const mapping of state.mappings) {
      if (mapping.rowIndex < 0) continue
      counts.set(mapping.rowIndex, (counts.get(mapping.rowIndex) ?? 0) + 1)
    }
    return counts
  })

  const queue = computed<QueueEntry[]>(() =>
    state.fileSource.entries.map((fileName, index) => {
      const suggestion = suggestions.value[index]
      const mapping = mappingMap.value.get(fileName)
      const assignment = assignmentMap.value.get(fileName)
      const status: QueueStatus = mapping
        ? 'mapped'
        : suggestion?.status === 'duplicate'
          ? 'duplicate'
          : 'unmatched'
      const rowIndex = mapping ? mapping.rowIndex : (suggestion?.rowIndex ?? -1)
      const newName = mapping ? (assignment?.target ?? '') : (suggestion?.newName ?? '')
      const duplicateStudent =
        mapping !== undefined &&
        mapping.rowIndex >= 0 &&
        (rowUsage.value.get(mapping.rowIndex) ?? 0) > 1
      return {
        fileName,
        index,
        status,
        mapping,
        suggestion,
        rowIndex,
        newName,
        duplicateIndex: mapping ? (assignment?.duplicateIndex ?? 0) : 0,
        duplicateStudent,
        candidates: suggestion?.candidateRows ?? [],
      }
    }),
  )

  const pending = computed(() => queue.value.filter((entry) => entry.status !== 'mapped'))

  /** 同一个学生被多个文件映射的组数。 */
  const duplicateMappingGroups = computed(
    () => [...rowUsage.value.values()].filter((count) => count > 1).length,
  )

  const stats = computed(() => ({
    total: queue.value.length,
    mapped: queue.value.filter((entry) => entry.status === 'mapped').length,
    pending: pending.value.length,
    duplicates: queue.value.filter((entry) => entry.status === 'duplicate').length,
    unmatched: queue.value.filter((entry) => entry.status === 'unmatched').length,
    /** 因重名被自动编号的文件数。 */
    autoNumbered: targets.value.filter((item) => item.duplicateIndex > 0).length,
    /** 重复映射到同一个学生的组数。 */
    duplicateMappings: duplicateMappingGroups.value,
  }))

  /** 右侧学生列表；takenBy 记录这个学生已被哪些文件占用。 */
  const rosterRows = computed<RosterRow[]>(() => {
    const data = state.roster
    if (!data) return []
    const used = new Map<number, string[]>()
    for (const mapping of state.mappings) {
      if (mapping.rowIndex < 0) continue
      const list = used.get(mapping.rowIndex) ?? []
      list.push(mapping.fileName)
      used.set(mapping.rowIndex, list)
    }
    return data.rows.map((_row, rowIndex) => ({
      rowIndex,
      label: rosterLabels.value[rowIndex] ?? '',
      newName: previewNames.value[rowIndex] ?? '',
      takenBy: used.get(rowIndex) ?? [],
    }))
  })

  /** 重新计算匹配与目标名分配。 */
  async function refresh(): Promise<void> {
    suggestions.value = await engine.matchFiles({
      entries: state.fileSource.entries,
      roster: state.roster,
      keywords: state.selectedKeywords,
      segments: state.formatSegments,
    })

    const plan = await engine.buildRenamePlan({
      entries: state.fileSource.entries,
      mappings: state.mappings,
      roster: state.roster,
      segments: state.formatSegments,
    })
    targets.value = plan.targets.map((item) => ({
      fileName: item.fileName,
      target: item.target,
      duplicateIndex: item.duplicateIndex,
    }))

    if (state.roster) {
      const previews = await engine.buildNamePreviews(
        state.roster,
        state.formatSegments,
        state.roster.rows.length,
      )
      previewNames.value = previews.rows.map((row) => row.newName)
    } else {
      previewNames.value = []
    }
    rosterLabels.value = state.roster
      ? state.roster.rows.map((_row, rowIndex) =>
          rowLabel(
            state.roster as NonNullable<typeof state.roster>,
            rowIndex,
            state.selectedKeywords,
            t('未知行'),
          ),
        )
      : []
  }

  async function assign(fileName: string, rowIndex: number, customName?: string): Promise<void> {
    const rest = state.mappings.filter((mapping) => mapping.fileName !== fileName)
    const pair: MappingPair = { fileName, rowIndex }
    if (customName !== undefined && customName.trim() !== '') {
      pair.customName = customName.trim()
      pair.rowIndex = -1
    }
    rest.push(pair)
    await setMappings(rest)
  }

  async function unassign(fileName: string): Promise<void> {
    await setMappings(state.mappings.filter((mapping) => mapping.fileName !== fileName))
  }

  /** 采用自动匹配的建议（只对可信的建议有效）。 */
  async function acceptSuggestion(fileName: string): Promise<void> {
    const entry = queue.value.find((item) => item.fileName === fileName)
    if (!entry?.suggestion || entry.suggestion.status !== 'matched') return
    await assign(fileName, entry.suggestion.rowIndex)
  }

  /** 一键采用所有可信的自动匹配建议，返回新增数量。 */
  async function autoAssign(): Promise<number> {
    const mapped = new Set(state.mappings.map((mapping) => mapping.fileName))
    const next = [...state.mappings]
    let added = 0
    for (const entry of queue.value) {
      if (mapped.has(entry.fileName)) continue
      const suggestion = entry.suggestion
      if (suggestion?.status === 'matched' && suggestion.rowIndex >= 0) {
        next.push({ fileName: entry.fileName, rowIndex: suggestion.rowIndex })
        mapped.add(entry.fileName)
        added += 1
      }
    }
    if (added > 0) await setMappings(next)
    return added
  }

  async function resetMappings(): Promise<void> {
    await setMappings([])
  }

  // 文件清单、映射、格式变化时重新计算。
  watch(
    () => [state.fileSource.entries, state.mappings, state.formatSegments, state.roster],
    () => void refresh(),
    { deep: true, immediate: true },
  )

  return {
    roster,
    keywords,
    suggestions,
    queue,
    pending,
    stats,
    rosterRows,
    refresh,
    assign,
    unassign,
    acceptSuggestion,
    autoAssign,
    resetMappings,
  }
}
