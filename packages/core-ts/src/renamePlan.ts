/**
 * 第 6 步的重命名计划（规范见 spec/naming-and-plan.md §5–§8）。
 *
 * 把「文件清单 + 映射 + 花名册 + 格式」换算成一批 from → to。
 * 两个文件算出同一个目标名（或目标名撞上不参与改名的现有文件）时，
 * 按冲突策略处理：默认自动追加 `(1)`、`(2)` 编号，也可以跳过或整批阻断。
 * 纯函数，不起任何 IO；核心只产出码，不产出文案。
 */

import { buildNewName, rowValues, sanitizeFileName, withExtension } from './naming'
import type {
  ConflictPolicy,
  FormatSegment,
  MappingPair,
  PlanProblem,
  PlanProblemCode,
  RenamePair,
  RosterData,
} from './types'

export type { PlanProblem, PlanProblemCode }

/** 一个文件的最终目标名。duplicateIndex 为 0 表示没有因重名被编号。 */
export interface AssignedTarget {
  fileName: string
  /** 未映射或生成不出名字时为空串。 */
  target: string
  /** 未编号时的原始目标名。 */
  rawTarget: string
  duplicateIndex: number
}

/** 计划结果：附带的 targets 不参与一致性断言，供界面展示用。 */
export interface RenamePlanResult {
  pairs: RenamePair[]
  problems: PlanProblem[]
  /** 因重名被自动编号的文件数。 */
  duplicateCount: number
  /** 与 entries 一一对应的目标名分配结果。 */
  targets: AssignedTarget[]
}

/** 在扩展名前面插入 (n)：`张三.docx` → `张三(1).docx`。 */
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
 * - 再按顺序分配目标名，被占用就追加 `(1)`、`(2)`，直到找到空闲名字。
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
      assigned.set(fileName, { fileName, target: base, rawTarget: base, duplicateIndex: 0 })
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
      rawTarget: base,
      duplicateIndex: suffix,
    })
  }

  return entries.map(
    (fileName) =>
      assigned.get(fileName) ?? { fileName, target: '', rawTarget: '', duplicateIndex: 0 },
  )
}

/**
 * 判定哪些文件冲突（规范 §8.2）。
 *
 * 冲突是「目标名集合」的性质：
 * - 占位名集合 = 所有「不改名」文件的原名小写形式；
 * - 期望名键 = 待改名文件的目标名小写形式；
 * - 撞上占位名，或同一期望名键被 ≥ 2 个待改名文件共享，都算冲突。
 */
function detectConflicts(
  entries: readonly string[],
  rawTargets: ReadonlyMap<string, string>,
): Set<string> {
  const placeholders = new Set<string>()
  const expected = new Map<string, string[]>()
  for (const fileName of entries) {
    const target = rawTargets.get(fileName) ?? ''
    if (target === '' || target === fileName) {
      placeholders.add(fileName.toLowerCase())
      continue
    }
    const key = target.toLowerCase()
    const bucket = expected.get(key)
    if (bucket) bucket.push(fileName)
    else expected.set(key, [fileName])
  }

  const conflicts = new Set<string>()
  for (const [key, files] of expected) {
    if (placeholders.has(key) || files.length > 1) {
      for (const fileName of files) conflicts.add(fileName)
    }
  }
  return conflicts
}

/**
 * 生成执行计划。
 *
 * - 未映射 / 生成不出名字 → 问题列表（UNMAPPED / EMPTY_TARGET）；
 * - 新名字与原名相同 → 不算改动；
 * - 重名与撞名 → 按 onConflict 策略处理（默认编号，其次跳过，最后整批阻断）。
 */
export function buildRenamePlan(
  entries: readonly string[],
  mappings: readonly MappingPair[],
  roster: RosterData | null,
  segments: readonly FormatSegment[],
  onConflict: ConflictPolicy = 'suffix',
): RenamePlanResult {
  const mappingSet = new Set(mappings.map((mapping) => mapping.fileName))
  const assigned = assignTargetNames(entries, mappings, roster, segments)

  const rawTargets = new Map<string, string>()
  for (const item of assigned) rawTargets.set(item.fileName, item.rawTarget)
  const conflicts = detectConflicts(entries, rawTargets)

  const problems: PlanProblem[] = []
  const pairs: RenamePair[] = []

  for (const item of assigned) {
    if (!mappingSet.has(item.fileName)) {
      problems.push({ code: 'UNMAPPED', fileName: item.fileName })
      continue
    }
    if (item.rawTarget === '') {
      problems.push({ code: 'EMPTY_TARGET', fileName: item.fileName })
      continue
    }
    if (conflicts.has(item.fileName)) {
      if (onConflict === 'skip') {
        problems.push({ code: 'CONFLICT_SKIPPED', fileName: item.fileName })
        continue
      }
      if (onConflict === 'fail') {
        problems.push({ code: 'CONFLICT_BLOCKED', fileName: item.fileName })
        continue
      }
      // suffix：按分配结果改名（可能带编号）
      if (item.target !== item.fileName) pairs.push({ from: item.fileName, to: item.target })
      continue
    }
    const target = onConflict === 'suffix' ? item.target : item.rawTarget
    if (target === item.fileName) continue
    pairs.push({ from: item.fileName, to: target })
  }

  if (onConflict === 'fail') {
    return { pairs: [], problems, targets: assigned, duplicateCount: 0 }
  }

  const duplicateCount =
    onConflict === 'suffix' ? assigned.filter((item) => item.duplicateIndex > 0).length : 0
  return { pairs, problems, targets: assigned, duplicateCount }
}
