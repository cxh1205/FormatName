import { computed } from 'vue'
import { matchFiles, rowLabel } from '../lib/matching'
import { buildNewName, rowValues } from '../lib/naming'
import { assignTargetNames, type AssignedTarget } from '../lib/renamePlan'
import type { MappingPair, MatchResult } from '../lib/types'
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
 *
 * 自动匹配只给出建议；真正写进 state.mappings 的是本模块的 assign 系列动作。
 * 3.0 不调用 pluginHost.run()，这里只有文件名。
 */
export function useAnalysis() {
  const { state, setMappings } = useWorkflow()

  const roster = computed(() => state.roster)
  const keywords = computed<string[]>(() => state.selectedKeywords)

  const suggestions = computed(() =>
    matchFiles(state.fileSource.entries, state.roster, state.selectedKeywords, state.formatSegments),
  )

  const mappingMap = computed(() => {
    const map = new Map<string, MappingPair>()
    for (const mapping of state.mappings) map.set(mapping.fileName, mapping)
    return map
  })

  /** 目标名分配：重名会自动追加 (2)、(3)，与第 6 步执行计划同源。 */
  const assignments = computed(() =>
    assignTargetNames(
      state.fileSource.entries,
      state.mappings,
      state.roster,
      state.formatSegments,
    ),
  )

  const assignmentMap = computed(() => {
    const map = new Map<string, AssignedTarget>()
    for (const item of assignments.value) map.set(item.fileName, item)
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
      const newName = mapping
        ? (assignment?.target ?? '')
        : (suggestion?.newName ?? '')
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
    autoNumbered: assignments.value.filter((item) => item.duplicateIndex > 0).length,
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
    return data.rows.map((row, rowIndex) => ({
      rowIndex,
      label: rowLabel(data, rowIndex, state.selectedKeywords),
      // 选择时展示重命名后的名字，用户才能按最终文件名做决定
      newName: buildNewName(state.formatSegments, rowValues(data.headers, row)),
      takenBy: used.get(rowIndex) ?? [],
    }))
  })

  function assign(fileName: string, rowIndex: number, customName?: string): void {
    const rest = state.mappings.filter((mapping) => mapping.fileName !== fileName)
    const pair: MappingPair = { fileName, rowIndex }
    if (customName !== undefined && customName.trim() !== '') {
      pair.customName = customName.trim()
      pair.rowIndex = -1
    }
    rest.push(pair)
    setMappings(rest)
  }

  function unassign(fileName: string): void {
    setMappings(state.mappings.filter((mapping) => mapping.fileName !== fileName))
  }

  /** 采用自动匹配的建议（只对非 duplicate 的建议有效）。 */
  function acceptSuggestion(fileName: string): void {
    const entry = queue.value.find((item) => item.fileName === fileName)
    if (!entry?.suggestion || entry.suggestion.status !== 'matched') return
    assign(fileName, entry.suggestion.rowIndex)
  }

  /** 一键采用所有可信的自动匹配建议，返回新增数量。 */
  function autoAssign(): number {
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
    if (added > 0) setMappings(next)
    return added
  }

  function resetMappings(): void {
    setMappings([])
  }

  return {
    roster,
    keywords,
    suggestions,
    queue,
    pending,
    stats,
    rosterRows,
    assign,
    unassign,
    acceptSuggestion,
    autoAssign,
    resetMappings,
  }
}
