/**
 * 第 6 步的重命名计划。
 *
 * 把「文件清单 + 映射 + 花名册 + 格式」换算成一批 from → to，并提前把
 * 无法执行的情况（未映射、生成不出名字、目标重名、与现有文件冲突）挑出来。
 * 纯函数，不起任何 IO。
 */

import { buildNewName, rowValues, sanitizeFileName } from './naming'
import type { FormatSegment, MappingPair, RenamePair, RosterData } from './types'

/** 一个无法进入执行计划的文件。 */
export interface RenameProblem {
  fileName: string
  reason: string
}

export interface RenamePlanResult {
  pairs: RenamePair[]
  problems: RenameProblem[]
}

/** 保留原扩展名（含大小写），把主名截到 120 字符以内。 */
function withExtension(base: string, fileName: string): string {
  const dot = fileName.lastIndexOf('.')
  const extension = dot > 0 ? fileName.slice(dot) : ''
  const room = Math.max(1, 120 - extension.length)
  const trimmed = base.slice(0, room)
  return trimmed === '' ? '' : `${trimmed}${extension}`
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
 * 生成执行计划。
 *
 * - 新名字与原名相同 → 不算改动，也不进计划；
 * - 两个文件算出同一个新名字 → 都算问题，交给用户回去改；
 * - 目标名撞上「不参与改名」的现有文件 → 视为冲突，避免覆盖。
 */
export function buildRenamePlan(
  entries: readonly string[],
  mappings: readonly MappingPair[],
  roster: RosterData | null,
  segments: readonly FormatSegment[],
): RenamePlanResult {
  const mappingMap = new Map<string, MappingPair>()
  for (const mapping of mappings) mappingMap.set(mapping.fileName, mapping)

  const problems: RenameProblem[] = []
  const candidates: RenamePair[] = []

  for (const fileName of entries) {
    const mapping = mappingMap.get(fileName)
    if (!mapping) {
      problems.push({ fileName, reason: '还没有映射到学生' })
      continue
    }
    const target = plannedTarget(fileName, mapping, roster, segments)
    if (target === '') {
      problems.push({ fileName, reason: '生成不出新文件名，请检查格式或映射' })
      continue
    }
    if (target === fileName) continue
    candidates.push({ from: fileName, to: target })
  }

  // 目标重名检测（大小写不敏感，跨平台行为一致）
  const byTarget = new Map<string, string[]>()
  for (const pair of candidates) {
    const key = pair.to.toLowerCase()
    const list = byTarget.get(key) ?? []
    list.push(pair.from)
    byTarget.set(key, list)
  }

  const sources = new Set(candidates.map((pair) => pair.from.toLowerCase()))
  const pairs: RenamePair[] = []

  for (const pair of candidates) {
    const sameTarget = byTarget.get(pair.to.toLowerCase()) ?? []
    if (sameTarget.length > 1) {
      problems.push({
        fileName: pair.from,
        reason: `与「${sameTarget.filter((name) => name !== pair.from).join('、')}」算出同一个新名字`,
      })
      continue
    }

    const collidesWithUntouched = entries.some(
      (name) => name.toLowerCase() === pair.to.toLowerCase() && !sources.has(name.toLowerCase()),
    )
    if (collidesWithUntouched) {
      problems.push({ fileName: pair.from, reason: '目标文件名与现有文件冲突' })
      continue
    }

    pairs.push(pair)
  }

  return { pairs, problems }
}
