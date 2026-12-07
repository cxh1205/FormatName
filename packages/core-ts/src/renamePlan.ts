/**
 * 第 6 步的重命名计划。
 *
 * 把「文件清单 + 映射 + 花名册 + 格式」换算成一批 from → to。
 * 两个文件算出同一个目标名（或目标名撞上不参与改名的现有文件）时，
 * 自动追加 `(2)`、`(3)` 编号，而不是把整批计划拦下来。
 * 纯函数，不起任何 IO。
 */

import { buildNewName, rowValues, sanitizeFileName } from './naming'
import type { FormatSegment, MappingPair, RenamePair, RosterData } from './types'

/** 一个无法进入执行计划的文件。 */
export interface RenameProblem {
  fileName: string
  reason: string
}

/** 一个文件的最终目标名。duplicateIndex 为 0 表示没有因重名被编号。 */
export interface AssignedTarget {
  fileName: string
  /** 未映射或生成不出名字时为空串。 */
  target: string
  duplicateIndex: number
}

export interface RenamePlanResult {
  pairs: RenamePair[]
  problems: RenameProblem[]
  /** 与 entries 一一对应的目标名分配结果。 */
  targets: AssignedTarget[]
  /** 因重名被自动编号的文件数。 */
  duplicateCount: number
}

/** 保留原扩展名（含大小写），把主名截到 120 字符以内。 */
function withExtension(base: string, fileName: string): string {
  const dot = fileName.lastIndexOf('.')
  const extension = dot > 0 ? fileName.slice(dot) : ''
  const room = Math.max(1, 120 - extension.length)
  const trimmed = base.slice(0, room)
  return trimmed === '' ? '' : `${trimmed}${extension}`
}

/** 在扩展名前面插入 (n)：`张三.docx` → `张三(2).docx`。 */
export function addDuplicateSuffix(target: string, index: number): string {
  const dot = target.lastIndexOf('.')
  if (dot <= 0) return `${target}(${index})`
  return `${target.slice(0, dot)}(${index})${target.slice(dot)}`
}

/**
 * 算出一个文件的新名字。
 * 自定义名称优先；否则按映射行号 + 格式生成。生成不出名字时返回空串。
 */
export function plannedTarget(
  fileName: string,
  mapping: MappingPair | undefined,
  roster: RosterData | null,
  segments: readonly FormatSegment[],
): string {
  if (!mapping) return ''

  if (mapping.customName !== undefined && mapping.customName.trim() !== '') {
    const base = sanitizeFileName(mapping.customName)
    return base === '' ? '' : withExtension(base, fileName)
  }

  if (!roster || mapping.rowIndex < 0) return ''
  const row = roster.rows[mapping.rowIndex]
  if (!row) return ''

  const base = buildNewName(segments, rowValues(roster.headers, row))
  return base === '' ? '' : withExtension(base, fileName)
}

/**
 * 给每个文件分配最终目标名。
 *
 * 顺序按 entries 的原始顺序（用户看到的文件清单顺序）：
 * - 先占住「不改名」的文件名（未映射、生成不出名字、或目标名与原名相同）；
 * - 再按顺序分配目标名，被占用就追加 `(2)`、`(3)`，直到找到空闲名字。
 */
export function assignTargetNames(
  entries: readonly string[],
  mappings: readonly MappingPair[],
  roster: RosterData | null,
  segments: readonly FormatSegment[],
): AssignedTarget[] {
  const mappingMap = new Map<string, MappingPair>()
  for (const mapping of mappings) mappingMap.set(mapping.fileName, mapping)

  const rawTargets = new Map<string, string>()
  for (const fileName of entries) {
    rawTargets.set(fileName, plannedTarget(fileName, mappingMap.get(fileName), roster, segments))
  }

  // 不改名的文件先占住自己的名字
  const occupied = new Set<string>()
  for (const fileName of entries) {
    const target = rawTargets.get(fileName) ?? ''
    if (target === '' || target === fileName) {
      occupied.add(fileName.toLowerCase())
    }
  }

  const assigned = new Map<string, AssignedTarget>()
  for (const fileName of entries) {
    const base = rawTargets.get(fileName) ?? ''
    if (base === '' || base === fileName) {
      assigned.set(fileName, { fileName, target: base, duplicateIndex: 0 })
      continue
    }

    let suffix = 0
    let candidate = base
    // 第二个同名的文件从 (1) 开始编号，而不是 (2)
    while (occupied.has(candidate.toLowerCase())) {
      suffix += 1
      candidate = addDuplicateSuffix(base, suffix)
    }
    occupied.add(candidate.toLowerCase())
    assigned.set(fileName, {
      fileName,
      target: candidate,
      duplicateIndex: suffix,
    })
  }

  return entries.map(
    (fileName) => assigned.get(fileName) ?? { fileName, target: '', duplicateIndex: 0 },
  )
}

/**
 * 生成执行计划。
 *
 * - 未映射 / 生成不出名字 → 问题列表；
 * - 新名字与原名相同 → 不算改动；
 * - 重名与撞名 → 自动编号，计入 duplicateCount，不再阻断执行。
 */
export function buildRenamePlan(
  entries: readonly string[],
  mappings: readonly MappingPair[],
  roster: RosterData | null,
  segments: readonly FormatSegment[],
): RenamePlanResult {
  const mappingSet = new Set(mappings.map((mapping) => mapping.fileName))
  const targets = assignTargetNames(entries, mappings, roster, segments)

  const problems: RenameProblem[] = []
  const pairs: RenamePair[] = []

  for (const item of targets) {
    if (!mappingSet.has(item.fileName)) {
      problems.push({ fileName: item.fileName, reason: '还没有映射到学生' })
      continue
    }
    if (item.target === '') {
      problems.push({ fileName: item.fileName, reason: '生成不出新文件名，请检查格式或映射' })
      continue
    }
    if (item.target === item.fileName) continue
    pairs.push({ from: item.fileName, to: item.target })
  }

  const duplicateCount = targets.filter((item) => item.duplicateIndex > 0).length
  return { pairs, problems, targets, duplicateCount }
}
