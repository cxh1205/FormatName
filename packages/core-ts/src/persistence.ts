/**
 * 持久化数据的净化。
 *
 * 状态文件可能来自旧版本、被用户手改，或者 localStorage 里是半个 JSON。
 * 这里做一次严格校验：版本不符直接丢弃，字段类型不对就回退到安全默认值。
 */

import {
  WORKFLOW_VERSION,
  type FileSourceState,
  type FormatSegment,
  type MappingPair,
  type RosterData,
  type RosterSource,
  type StepIndex,
  type WorkflowState,
} from './types'

const STEP_VALUES = [1, 2, 3, 4, 5, 6] as const
const ROSTER_SOURCES: readonly RosterSource[] = ['xlsx', 'csv', 'clipboard-html', 'clipboard-text']

export function isStepIndex(value: unknown): value is StepIndex {
  return typeof value === 'number' && (STEP_VALUES as readonly number[]).includes(value)
}

function isStringArray(value: unknown): value is string[] {
  return Array.isArray(value) && value.every((item) => typeof item === 'string')
}

function isNonEmptyString(value: unknown): value is string {
  return typeof value === 'string' && value.trim() !== ''
}

function sanitizeRoster(value: unknown): RosterData | null {
  if (!value || typeof value !== 'object') return null
  const raw = value as Record<string, unknown>
  if (!isStringArray(raw.headers) || !Array.isArray(raw.rows)) return null
  const rows = raw.rows.filter(isStringArray)
  const source = ROSTER_SOURCES.includes(raw.source as RosterSource)
    ? (raw.source as RosterSource)
    : 'clipboard-text'
  // 表头与行宽不一致会导致后续按列取值越界，统一补齐/截断到表头宽度。
  const width = raw.headers.length
  const normalizedRows = rows.map((row) => {
    if (row.length === width) return row
    return Array.from({ length: width }, (_, index) => row[index] ?? '')
  })
  return { headers: raw.headers, rows: normalizedRows, source }
}

function sanitizeSegments(value: unknown): FormatSegment[] {
  if (!Array.isArray(value)) return []
  return value.flatMap((item) => {
    if (!item || typeof item !== 'object') return []
    const raw = item as Record<string, unknown>
    if (raw.kind !== 'field' && raw.kind !== 'separator') return []
    if (typeof raw.value !== 'string') return []
    const id = isNonEmptyString(raw.id) ? raw.id : `${raw.kind}-${Math.random().toString(36).slice(2, 8)}`
    return [{ id, kind: raw.kind, value: raw.value }]
  })
}

function sanitizeFileSource(value: unknown): FileSourceState {
  if (!value || typeof value !== 'object') {
    return { mode: 'pasted-list', entries: [] }
  }
  const raw = value as Record<string, unknown>
  const mode = raw.mode === 'folder' ? 'folder' : 'pasted-list'
  return {
    mode,
    pastedText: typeof raw.pastedText === 'string' ? raw.pastedText : undefined,
    folderPath: isNonEmptyString(raw.folderPath) ? raw.folderPath : undefined,
    entries: isStringArray(raw.entries) ? raw.entries.filter((name) => name.trim() !== '') : [],
  }
}

function sanitizeMappings(value: unknown): MappingPair[] {
  if (!Array.isArray(value)) return []
  return value.flatMap((item) => {
    if (!item || typeof item !== 'object') return []
    const raw = item as Record<string, unknown>
    if (!isNonEmptyString(raw.fileName)) return []
    if (typeof raw.rowIndex !== 'number' || !Number.isFinite(raw.rowIndex)) return []
    const pair: MappingPair = { fileName: raw.fileName, rowIndex: Math.trunc(raw.rowIndex) }
    if (typeof raw.customName === 'string' && raw.customName.trim() !== '') {
      pair.customName = raw.customName
    }
    return [pair]
  })
}

/**
 * 净化持久化状态；版本不符或根本不是对象时返回 null（调用方应丢弃）。
 */
export function sanitizeWorkflowState(input: unknown): WorkflowState | null {
  if (!input || typeof input !== 'object') return null
  const raw = input as Record<string, unknown>
  if (raw.version !== WORKFLOW_VERSION) return null

  return {
    step: isStepIndex(raw.step) ? raw.step : 1,
    rosterFingerprint: typeof raw.rosterFingerprint === 'string' ? raw.rosterFingerprint : '',
    roster: sanitizeRoster(raw.roster),
    selectedKeywords: isStringArray(raw.selectedKeywords)
      ? raw.selectedKeywords.filter((keyword) => keyword.trim() !== '')
      : [],
    formatSegments: sanitizeSegments(raw.formatSegments),
    fileSource: sanitizeFileSource(raw.fileSource),
    mappings: sanitizeMappings(raw.mappings),
    version: WORKFLOW_VERSION,
  }
}

/** 去掉 Vue 的响应式代理，得到可直接序列化的普通对象。 */
export function snapshotWorkflowState(state: WorkflowState): WorkflowState {
  return JSON.parse(JSON.stringify(state)) as WorkflowState
}
