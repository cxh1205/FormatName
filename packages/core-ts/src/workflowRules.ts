/**
 * 六步状态机的纯规则：当前步骤能不能前进、数据能支撑到第几步、改了上游数据后怎么回退。
 *
 * 契约：spec/workflow-rules.md（唯一权威）、spec/state-schema.md §7（指纹）。
 * 夹具：spec/conformance/workflow-rules.json。
 *
 * 约束（AGENTS.md §1.8）：
 * - 核心只返回**码**（blockReason），不产出任何文案；文案由外壳按 spec/messages/*.json 映射。
 * - 纯函数：不修改入参、不读文件、不依赖 DOM / 平台 API / 网络。
 */

import { rosterFingerprint } from './fingerprint'
import type {
  FileSourceState,
  FormatSegment,
  MappingPair,
  RosterData,
  StepIndex,
  WorkflowState,
} from './types'

/**
 * 花名册指纹（FNV-1a 32 位，按 UTF-8 字节；输出 `<hex>:<数据行数>`）。
 *
 * 实现集中在 `packages/core-ts/src/fingerprint.ts`（spec/state-schema.md §7）；
 * 这里原样转出，外壳仍可从 `core-ts/workflowRules` 取到同一个 binding。
 */
export { rosterFingerprint } from './fingerprint'

/**
 * 阻塞原因码。
 *
 * core 只给码：第 4 步无文件时 `pasted-list` 与 `folder` 返回**同一个**码 `NO_FILES`，
 * 「请选择作业文件夹」与「请粘贴文件名列表」两条细分文案由**外壳**按 `fileSource.mode` 决定。
 */
export type BlockReason =
  | 'NO_ROSTER'
  | 'NO_KEYWORD'
  | 'NO_FORMAT_FIELD'
  | 'NO_FILES'
  | 'UNMAPPED_FILES'

/**
 * 一次规则求值的结果（引擎契约 `engine.evaluate(state)`）。
 *
 * - `blockReason`：当前步骤不能前进的原因码；能前进或已在第 6 步时为 `null`。
 * - `canAdvance`：**存在**可前进的下一步且没有阻塞（第 6 步恒为 `false`）。
 * - `furthestReachable`：数据能连续推进到的最远步骤，**不会低于当前步骤**。
 * - `clampedStep`：启动恢复时应把步骤钳制到哪一步，**只降不升**。
 */
export interface WorkflowEvaluation {
  blockReason: BlockReason | null
  canAdvance: boolean
  furthestReachable: StepIndex
  clampedStep: StepIndex
}

/** 花名册是否算“有效”：至少有一行数据（有表头没数据行也算没有）。 */
export function hasRoster(state: WorkflowState): boolean {
  return !!state.roster && state.roster.rows.length > 0
}

/** 全部文件是否都已映射（自定义名称 rowIndex = -1 也算已映射）。 */
export function allFilesMapped(state: WorkflowState): boolean {
  const entries = state.fileSource.entries
  if (entries.length === 0) return false
  const mapped = new Set(state.mappings.map((pair) => pair.fileName))
  return entries.every((name) => mapped.has(name))
}

/** 格式编排是否至少含一个字段。只有分隔符的格式无法生成名字。 */
export function hasFormatField(state: WorkflowState): boolean {
  return state.formatSegments.some((segment) => segment.kind === 'field' && segment.value.trim() !== '')
}

/**
 * 从第 from 步前进到 from + 1 的阻塞原因**码**；返回 null 表示可以前进。
 *
 * 每一步只检查自己的那一个条件，不连带检查前序步骤；前序缺数据由
 * `furthestReachableStep` / `clampStepToData` 表达。第 6 步没有下一步，恒为 null。
 */
export function advanceBlockReason(state: WorkflowState, from: StepIndex): BlockReason | null {
  switch (from) {
    case 1:
      return hasRoster(state) ? null : 'NO_ROSTER'
    case 2:
      return state.selectedKeywords.length > 0 ? null : 'NO_KEYWORD'
    case 3:
      return hasFormatField(state) ? null : 'NO_FORMAT_FIELD'
    case 4:
      return state.fileSource.entries.length > 0 ? null : 'NO_FILES'
    case 5:
      return allFilesMapped(state) ? null : 'UNMAPPED_FILES'
    default:
      // 第 6 步恒为 null；非 1–6 的入参同样没有阻塞可言。
      return null
  }
}

/** 便捷判断：第 from 步能否前进（只问这一步自己的条件）。 */
export function canAdvance(state: WorkflowState, from: StepIndex): boolean {
  return advanceBlockReason(state, from) === null
}

/** 第 from 步的下一步；第 6 步返回 null。 */
export function nextStepOf(from: StepIndex): StepIndex | null {
  return from >= 6 ? null : ((from + 1) as StepIndex)
}

/**
 * 数据最多能连续推进到第几步。
 *
 * 顶部导航据此决定「可以直接点过去」的范围：前序步骤没缺数据时，
 * 用户可以一步跳到最新进度，而不必逐步点击。
 *
 * **不会把当前步骤压低**：返回 `max(cursor, state.step)`。
 */
export function furthestReachableStep(state: WorkflowState): StepIndex {
  let cursor: StepIndex = 1
  while (cursor < 6) {
    if (advanceBlockReason(state, cursor) !== null) break
    cursor = nextStepOf(cursor) as StepIndex
  }
  return cursor > state.step ? cursor : state.step
}

/**
 * 一次算完四个派生字段：不修改 `state`，也不写回任何字段。
 *
 * 第 6 步 `blockReason === null` 只表示「没有阻塞」，**不表示**「可以前进」：
 * 第 6 步的 `canAdvance` 恒为 `false`。
 */
export function evaluate(state: WorkflowState): WorkflowEvaluation {
  const blockReason = advanceBlockReason(state, state.step)
  return {
    blockReason,
    canAdvance: state.step < 6 && blockReason === null,
    furthestReachable: furthestReachableStep(state),
    clampedStep: clampStepToData(state),
  }
}

/**
 * 回到前面的步骤并替换了数据时，把步骤退回到该步骤；
 * 如果用户本来就停在这个步骤，则保持不动，避免编辑中途被弹走。
 *
 * 重置**只回退、不自动前进**：回退目标一律用 `min(state.step, target)`。
 */
function resetStep(state: WorkflowState, target: StepIndex): StepIndex {
  return state.step > target ? target : state.step
}

/** 复制文件来源：数组逐项复制，不与入参共享引用。 */
function copyFileSource(source: FileSourceState): FileSourceState {
  return { ...source, entries: [...source.entries] }
}

/** 复制格式段：逐项复制，不与入参共享引用。 */
function copySegments(segments: FormatSegment[]): FormatSegment[] {
  return segments.map((segment) => ({ ...segment }))
}

/** 复制映射：逐项复制，不与入参共享引用。 */
function copyMappings(mappings: MappingPair[]): MappingPair[] {
  return mappings.map((pair) => ({ ...pair }))
}

/** 复制花名册：表头与每行都复制，不与入参共享引用。 */
function copyRoster(roster: RosterData | null): RosterData | null {
  if (!roster) return null
  return {
    ...roster,
    headers: [...roster.headers],
    rows: roster.rows.map((row) => [...row]),
  }
}

/**
 * 启动恢复时把步骤钳制到数据支持的范围内。
 *
 * 状态文件可能被手改、可能是旧版本残留：step 为 5 但花名册是空的就是坏状态。
 * 这里保证恢复后不会停在一个没有数据支撑的步骤上。
 *
 * **第一个缺口即返回**；`cap(target) = min(state.step, target)`，只降不升；
 * 没有花名册时无条件回到第 1 步。
 */
export function clampStepToData(state: WorkflowState): StepIndex {
  const cap = (target: StepIndex): StepIndex => (state.step > target ? target : state.step)
  if (!hasRoster(state)) return 1
  if (state.selectedKeywords.length === 0) return cap(2)
  if (!hasFormatField(state)) return cap(3)
  if (state.fileSource.entries.length === 0) return cap(4)
  if (!allFilesMapped(state)) return cap(5)
  return state.step
}

/**
 * 第 1 步替换花名册：清空第 2–6 步的派生状态，步骤落到第 2 步。
 *
 * 指纹相同 → 返回 `null`，调用方据此判断「没换花名册」，**不得**当成失败。
 * 文件清单保留——它不属于花名册的派生数据。
 * 「只回退、不自动前进」的唯一例外就是这里：确认新花名册后落到第 2 步。
 */
export function resetAfterRosterChange(state: WorkflowState, next: RosterData): WorkflowState | null {
  const fingerprint = rosterFingerprint(next)
  if (fingerprint === state.rosterFingerprint) return null
  return {
    ...state,
    step: 2,
    roster: copyRoster(next),
    rosterFingerprint: fingerprint,
    selectedKeywords: [],
    formatSegments: [],
    mappings: [],
    fileSource: copyFileSource(state.fileSource),
  }
}

/**
 * 第 2 步改关键词：清空第 3 步的格式（格式里引用的列可能已被取消勾选）。
 *
 * **映射保留**：映射只在花名册被替换或文件来源被更换时清空（spec/workflow-rules.md §7.6）。
 */
export function resetAfterKeywordChange(state: WorkflowState, keywords: string[]): WorkflowState {
  return {
    ...state,
    step: resetStep(state, 3),
    roster: copyRoster(state.roster),
    selectedKeywords: [...keywords],
    formatSegments: [],
    mappings: copyMappings(state.mappings),
    fileSource: copyFileSource(state.fileSource),
  }
}

/**
 * 第 3 步改格式：只替换格式段，其余全部保留。
 *
 * 新文件名会按新格式重算，「文件名 → 花名册行」的映射关系本身没有失效，
 * 所以文件清单与映射都保留。
 */
export function resetAfterFormatChange(state: WorkflowState, segments: FormatSegment[]): WorkflowState {
  return {
    ...state,
    step: resetStep(state, 4),
    roster: copyRoster(state.roster),
    selectedKeywords: [...state.selectedKeywords],
    formatSegments: copySegments(segments),
    mappings: copyMappings(state.mappings),
    fileSource: copyFileSource(state.fileSource),
  }
}

/**
 * 第 4 步更换文件来源：清空第 5 步的映射（文件都换了，旧的对应关系必然失效）。
 *
 * 关键词与格式保留：它们与文件名无关。
 */
export function resetAfterFileSourceChange(state: WorkflowState, fileSource: FileSourceState): WorkflowState {
  return {
    ...state,
    step: resetStep(state, 5),
    roster: copyRoster(state.roster),
    selectedKeywords: [...state.selectedKeywords],
    formatSegments: copySegments(state.formatSegments),
    fileSource: copyFileSource(fileSource),
    mappings: [],
  }
}
