/**
 * 持久化状态的净化、迁移与版本推进。
 *
 * 状态文件可能来自旧版本、被用户手改，或者 localStorage 里是半个 JSON。
 * 这里做一次严格校验：版本 1 先迁移再净化，版本 2 直接净化，未知版本整份丢弃，
 * 字段类型不对就回退到安全默认值。
 *
 * 契约：spec/state-schema.md（唯一权威）。
 */

import {
  STATE_SCHEMA_VERSION,
  type FileSourceState,
  type FormatSegment,
  type MappingPair,
  type RosterData,
  type RosterSource,
  type StepIndex,
  type WorkflowState,
} from './types'

/** 六步状态机的合法步骤值。 */
const STEP_VALUES = [1, 2, 3, 4, 5, 6] as const

/** 花名册来源的合法取值。 */
const ROSTER_SOURCES: readonly RosterSource[] = ['xlsx', 'csv', 'clipboard-html', 'clipboard-text']

/** 迁移的源版本：v1 → v2（spec/state-schema.md §4.2）。 */
const LEGACY_SCHEMA_VERSION = 1

/**
 * updatedAt 的 ISO 8601 形状校验（只看形状，不校验日历有效性）。
 * 允许 1–9 位小数秒与可选时区；时区可省略。空串是「未知时间」的合法取值。
 */
const UPDATED_AT_PATTERN = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d{1,9})?(Z|[+-]\d{2}:\d{2})?$/

export function isStepIndex(value: unknown): value is StepIndex {
  return typeof value === 'number' && (STEP_VALUES as readonly number[]).includes(value)
}

/** 普通对象：不是 null、不是原始类型、不是数组。 */
function isPlainObject(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value)
}

function isStringArray(value: unknown): value is string[] {
  return Array.isArray(value) && value.every((item) => typeof item === 'string')
}

function isNonEmptyString(value: unknown): value is string {
  return typeof value === 'string' && value.trim() !== ''
}

/**
 * 花名册净化：headers 必须是字符串数组、rows 必须是数组，否则整份丢弃为 null。
 * 行宽按表头宽度补齐（缺列补空串）或截断（多列丢弃），避免后续按列取值越界。
 */
function sanitizeRoster(value: unknown): RosterData | null {
  if (!isPlainObject(value)) return null
  if (!isStringArray(value.headers) || !Array.isArray(value.rows)) return null
  const width = value.headers.length
  const rows = value.rows.filter(isStringArray).map((row) => {
    if (row.length === width) return [...row]
    return Array.from({ length: width }, (_, index) => row[index] ?? '')
  })
  const source = ROSTER_SOURCES.includes(value.source as RosterSource)
    ? (value.source as RosterSource)
    : 'clipboard-text'
  return { headers: [...value.headers], rows, source }
}

/**
 * 格式编排净化：逐项校验，非法项整段丢弃。
 * id 缺失或空白时按「kind-原始下标」确定性补齐（禁止随机数，否则同输入两次结果不同）。
 */
function sanitizeSegments(value: unknown): FormatSegment[] {
  if (!Array.isArray(value)) return []
  const segments: FormatSegment[] = []
  value.forEach((item, index) => {
    if (!isPlainObject(item)) return
    const kind = item.kind
    if (kind !== 'field' && kind !== 'separator') return
    if (typeof item.value !== 'string') return
    const id = isNonEmptyString(item.id) ? item.id : `${kind}-${index}`
    segments.push({ id, kind, value: item.value })
  })
  return segments
}

/** 文件来源净化：mode 非法回退 pasted-list；可选键不合法时直接不写该键。 */
function sanitizeFileSource(value: unknown): FileSourceState {
  if (!isPlainObject(value)) return { mode: 'pasted-list', entries: [] }
  const mode = value.mode === 'folder' ? 'folder' : 'pasted-list'
  const entries = isStringArray(value.entries)
    ? value.entries.filter((name) => name.trim() !== '')
    : []
  return {
    mode,
    ...(typeof value.pastedText === 'string' ? { pastedText: value.pastedText } : {}),
    ...(isNonEmptyString(value.folderPath) ? { folderPath: value.folderPath } : {}),
    entries,
  }
}

/** 映射净化：fileName 必须非空、rowIndex 必须是有限数（合法截断为整数）。 */
function sanitizeMappings(value: unknown): MappingPair[] {
  if (!Array.isArray(value)) return []
  const mappings: MappingPair[] = []
  for (const item of value) {
    if (!isPlainObject(item)) continue
    if (!isNonEmptyString(item.fileName)) continue
    if (typeof item.rowIndex !== 'number' || !Number.isFinite(item.rowIndex)) continue
    const pair: MappingPair = { fileName: item.fileName, rowIndex: Math.trunc(item.rowIndex) }
    if (typeof item.customName === 'string' && item.customName.trim() !== '') {
      pair.customName = item.customName
    }
    mappings.push(pair)
  }
  return mappings
}

/** revision 净化：恒为 ≥ 0 的整数（负数归零、小数向零截断）。 */
function sanitizeRevision(value: unknown): number {
  if (typeof value !== 'number' || !Number.isFinite(value)) return 0
  const truncated = Math.trunc(value)
  return truncated < 0 ? 0 : truncated
}

/** updatedAt 净化：必须是 ISO 8601 形状的字符串，否则回退空串（未知时间）。 */
function sanitizeUpdatedAt(value: unknown): string {
  if (typeof value !== 'string') return ''
  return UPDATED_AT_PATTERN.test(value) ? value : ''
}

/** 按 v2 结构逐字段净化。输出的键集合固定为 spec/state-schema.md §3.1 的 10 个字段。 */
function sanitizeV2(raw: Record<string, unknown>): WorkflowState {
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
    version: STATE_SCHEMA_VERSION,
    revision: sanitizeRevision(raw.revision),
    updatedAt: sanitizeUpdatedAt(raw.updatedAt),
  }
}

/**
 * v1 → v2 迁移的内部实现（spec/state-schema.md §4.3）。
 *
 * 复制 input 的全部自有键（含未知键），不删除、不改写任何业务字段；
 * version 置 2；revision / updatedAt 缺失时补默认值，已存在则原样保留（合法性由净化层判定）。
 */
function migrateStateRecord(v1: unknown): Record<string, unknown> | null {
  if (!isPlainObject(v1)) return null
  if (v1.version !== LEGACY_SCHEMA_VERSION) return null
  const migrated: Record<string, unknown> = { ...v1 }
  migrated.version = STATE_SCHEMA_VERSION
  if (!('revision' in migrated)) migrated.revision = 0
  if (!('updatedAt' in migrated)) migrated.updatedAt = ''
  return migrated
}

/**
 * v1 → v2 迁移（纯函数）：不修改入参、不读时钟、不取随机数、不做 IO。
 * 只负责 v1 → v2，版本不是数字 1 一律返回 null。
 */
export function migrateState(v1: unknown): WorkflowState | null {
  const migrated = migrateStateRecord(v1)
  if (migrated === null) return null
  return migrated as unknown as WorkflowState
}

/**
 * 净化持久化状态（spec/state-schema.md §5）。
 *
 * 版本分派：2 直接净化；1 先 migrateState 再净化；其它（0 / 3 / 99 / 缺失 / 字符串 "2"）返回 null。
 * 净化不改动合法字段的值，也不修改入参。
 */
export function sanitizeState(input: unknown): WorkflowState | null {
  if (!isPlainObject(input)) return null
  if (input.version === STATE_SCHEMA_VERSION) return sanitizeV2(input)
  if (input.version === LEGACY_SCHEMA_VERSION) {
    const migrated = migrateStateRecord(input)
    if (migrated === null) return null
    return sanitizeV2(migrated)
  }
  return null
}

/**
 * 旧名（spec/state-schema.md §2）：保留给现有调用方，等价于 `sanitizeState`。
 *
 * @deprecated 新代码请用 `sanitizeState`。
 */
export const sanitizeWorkflowState = sanitizeState

/**
 * 写盘前的版本推进（纯函数，spec/state-schema.md §6.2）：revision + 1 并写入 updatedAt。
 * 时刻由调用方以参数传入，核心不读时钟。
 */
export function bumpRevision(state: WorkflowState, updatedAt: string): WorkflowState {
  return { ...state, revision: state.revision + 1, updatedAt }
}

/** 去掉 Vue 的响应式代理，得到可直接序列化的普通对象。 */
export function snapshotWorkflowState(state: WorkflowState): WorkflowState {
  return JSON.parse(JSON.stringify(state)) as WorkflowState
}
