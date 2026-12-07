/**
 * 六步状态机的纯规则：能不能进入下一步、下一步是哪一步。
 *
 * 不依赖 Vue，也不依赖任何平台 API，便于 Vitest 直接覆盖。
 * 递进重置规则（第 5.3 节）也放在这里，与推进规则同源，避免两处判断打架。
 */

import type { StepIndex, WorkflowState, RosterData, FileSourceState } from './types'

/** 花名册是否算“有效”：至少有一行数据。 */
export function hasRoster(state: WorkflowState): boolean {
  return !!state.roster && state.roster.rows.length > 0
}

/** 全部文件是否都已映射（自定义名称也算已映射）。 */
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
 * 从第 from 步前进到 from + 1 的阻塞原因；返回 null 表示可以前进。
 * 第 6 步没有下一步，恒为 null。
 */
export function advanceBlockReason(state: WorkflowState, from: StepIndex): string | null {
  switch (from) {
    case 1:
      return hasRoster(state) ? null : '请先解析花名册'
    case 2:
      return state.selectedKeywords.length > 0 ? null : '至少勾选一个关键词列'
    case 3:
      return hasFormatField(state) ? null : '命名格式中至少需要一个字段'
    case 4:
      if (state.fileSource.entries.length > 0) return null
      return state.fileSource.mode === 'folder' ? '请先选择作业文件夹' : '请粘贴文件名列表'
    case 5:
      return allFilesMapped(state) ? null : '还有文件未映射到学生'
    default:
      return null
  }
}

/** 便捷判断：第 from 步能否前进。 */
export function canAdvance(state: WorkflowState, from: StepIndex): boolean {
  return advanceBlockReason(state, from) === null
}

/** 第 from 步的下一步；第 6 步返回 null。 */
export function nextStepOf(from: StepIndex): StepIndex | null {
  return from >= 6 ? null : ((from + 1) as StepIndex)
}

/**
 * 数据最多能连续推进到第几步。
 * 顶部导航据此决定「可以直接点过去」的范围：前序步骤没改过数据时，
 * 用户可以一步跳回最新进度，而不必逐步点击。
 */
export function furthestReachableStep(state: WorkflowState): StepIndex {
  let cursor: StepIndex = 1
  while (cursor < 6) {
    if (!canAdvance(state, cursor)) break
    cursor = nextStepOf(cursor) as StepIndex
  }
  return cursor > state.step ? cursor : state.step
}

/** 花名册指纹：用表头与全部单元格内容做稳定哈希（FNV-1a，够用且无依赖）。 */
export function rosterFingerprint(roster: RosterData): string {
  const payload = [roster.headers.join('\u001f'), ...roster.rows.map((row) => row.join('\u001f'))].join('\u001e')
  let hash = 0x811c9dc5
  for (let i = 0; i < payload.length; i++) {
    hash ^= payload.charCodeAt(i)
    hash = Math.imul(hash, 0x01000193) >>> 0
  }
  // 只哈希内容本身：同一份数据从 CSV 还是粘贴进来，不应被当成「换了一份花名册」。
  return `${hash.toString(16)}:${roster.rows.length}`
}

/**
 * 回到前面的步骤并替换了数据时，把步骤退回到该步骤；
 * 如果用户本来就停在这个步骤，则保持不动，避免编辑中途被弹走。
 *
 * 这是 AGENTS 5.3 的落地解释：重置只回退、不自动前进；需要前进时由调用方显式 goTo / next。
 */
function resetStep(state: WorkflowState, target: StepIndex): StepIndex {
  return state.step > target ? target : state.step
}

/**
 * 启动恢复时把步骤钳制到数据支持的范围内。
 *
 * 状态文件可能被手改、可能是旧版本残留：step 为 5 但花名册是空的就是坏状态。
 * 这里保证恢复后不会停在一个没有数据支撑的步骤上。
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
 * 第 1 步替换花名册后要清空的状态。指纹相同则什么也不做，返回 null。
 * 符合 5.3 第 2 条：清空第 2–6 步的派生状态并把步骤落到第 2 步。
 * 文件清单保留——它不属于花名册派生数据，与第 6 条一致。
 */
export function resetAfterRosterChange(state: WorkflowState, next: RosterData): WorkflowState | null {
  const fingerprint = rosterFingerprint(next)
  if (fingerprint === state.rosterFingerprint) return null
  return {
    ...state,
    step: 2,
    roster: next,
    rosterFingerprint: fingerprint,
    selectedKeywords: [],
    formatSegments: [],
    mappings: [],
  }
}

/**
 * 第 2 步改关键词：清空第 3–4 步的派生状态（格式）。
 * **映射保留**：按 5.3 第 6 条，映射只在花名册被替换或文件来源被更换时清空。
 */
export function resetAfterKeywordChange(state: WorkflowState, keywords: string[]): WorkflowState {
  return {
    ...state,
    step: resetStep(state, 3),
    selectedKeywords: [...keywords],
    formatSegments: [],
  }
}

/**
 * 第 3 步改格式：第 4 步的文件列表保留，第 5 步的映射也保留（同第 6 条）。
 * 新文件名会按新格式重算，映射关系（文件名 → 花名册行）本身没有失效。
 */
export function resetAfterFormatChange(state: WorkflowState, segments: WorkflowState['formatSegments']): WorkflowState {
  return {
    ...state,
    step: resetStep(state, 4),
    formatSegments: segments.map((segment) => ({ ...segment })),
  }
}

/** 第 4 步更换文件来源：清空第 5–6 步的映射（文件都换了，旧的对应关系必然失效）。 */
export function resetAfterFileSourceChange(state: WorkflowState, fileSource: FileSourceState): WorkflowState {
  return {
    ...state,
    step: resetStep(state, 5),
    fileSource: { ...fileSource, entries: [...fileSource.entries] },
    mappings: [],
  }
}
