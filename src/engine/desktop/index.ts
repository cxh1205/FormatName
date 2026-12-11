/**
 * 桌面端引擎：契约在 Tauri 上的实现。
 *
 * 硬约束（AGENTS.md §1.2、§3）：
 * - **只有 `src/engine/desktop/**` 允许 import `@tauri-apps/*`**；
 * - 领域规则一律走 Rust（`crates/core`），这里只做参数转换与错误码透传；
 * - DTO 字段名统一 camelCase（Rust 侧 serde 已处理）；
 * - 状态与 `fmn` 共用同一个状态文件。
 */

import { invoke } from '@tauri-apps/api/core'

import type {
  ConflictPolicy,
  FileEntry,
  FormatSegment,
  KeywordPolicy,
  KeywordRecommendation,
  MappingPair,
  MatchResult,
  RosterColumnStats,
  RosterData,
  WorkflowState,
} from '@formatname/core-ts/types'
import type { ShellKind } from '@formatname/core-ts/shell'

import {
  EngineError,
  type CliStatus,
  type Engine,
  type EngineCapabilities,
  type EngineRenamePlan,
  type ListFolderOptions,
  type OSKind,
  type WorkflowEvaluation,
} from '../contract'
import { emitStateChanged, watchStateChanges } from './events'
import { t } from '../../i18n'

/** 桌面端的能力位：除插件外全部为 true。 */
export const DESKTOP_ENGINE_CAPABILITIES: EngineCapabilities = Object.freeze({
  listFolder: true,
  executeRename: true,
  undoRename: true,
  pickFolder: true,
  cliGuide: true,
  sharedState: true,
  plugins: false,
})

/** Rust 命令返回的错误：稳定的码 + 诊断说明。 */
interface CommandError {
  code: string
  message: string
}

/** 把 Rust 的错误转成 `EngineError`。 */
function toEngineError(error: unknown): EngineError {
  if (error && typeof error === 'object' && 'code' in error) {
    const commandError = error as CommandError
    return new EngineError(
      normalizeCode(commandError.code),
      commandError.message,
    )
  }
  return new EngineError('INTERNAL', error instanceof Error ? error.message : String(error))
}

/** 把 Rust 的码规整成契约里的一组。 */
function normalizeCode(code: string): EngineError['code'] {
  const known = [
    'UNSUPPORTED',
    'INVALID_INPUT',
    'PARSE_FAILED',
    'NOT_FOUND',
    'CONFLICT',
    'LOCKED',
    'IO',
    'INTERNAL',
  ] as const
  return known.includes(code as EngineError['code'])
    ? (code as EngineError['code'])
    : 'INTERNAL'
}

/** 调用一个 Tauri 命令并把错误转成 `EngineError`。 */
async function call<T>(command: string, args?: Record<string, unknown>): Promise<T> {
  try {
    return await invoke<T>(command, args)
  } catch (error) {
    throw toEngineError(error)
  }
}

/** 字节数组 → base64（IPC 用）。 */
function toBase64(bytes: Uint8Array): string {
  let binary = ''
  const chunk = 0x8000
  for (let index = 0; index < bytes.length; index += chunk) {
    binary += String.fromCharCode(...bytes.subarray(index, index + chunk))
  }
  return btoa(binary)
}

/** 桌面端引擎。 */
export const desktopEngine: Engine = {
  kind: 'desktop',
  capabilities: DESKTOP_ENGINE_CAPABILITIES,

  async os(): Promise<OSKind> {
    const value = await call<string>('os_kind')
    return value as OSKind
  },

  /* 第 1 步 */
  async parseRosterFile(input): Promise<RosterData | null> {
    return call<RosterData | null>('parse_roster_file', {
      name: input.name,
      mime: input.mime,
      bytes: toBase64(input.bytes),
      hasHeader: true,
    })
  },

  async parseRosterText(input): Promise<RosterData | null> {
    return call<RosterData | null>('parse_roster_text', {
      text: input.text,
      delimiter: input.delimiter ?? null,
      hasHeader: input.hasHeader,
      fileName: input.fileName ?? null,
    })
  },

  async parseRosterTable(input): Promise<RosterData | null> {
    return call<RosterData | null>('parse_roster_table', {
      matrix: input.matrix,
      hasHeader: input.hasHeader,
      source: input.source,
    })
  },

  async rosterFingerprint(roster: RosterData): Promise<string> {
    return call<string>('roster_fingerprint', { roster })
  },

  /* 第 2 步 */
  async columnStats(roster: RosterData): Promise<RosterColumnStats[]> {
    return call<RosterColumnStats[]>('column_stats', { roster })
  },

  async recommendKeywords(
    stats: readonly RosterColumnStats[],
    policy?: Partial<KeywordPolicy>,
  ): Promise<KeywordRecommendation> {
    return call<KeywordRecommendation>('recommend_keywords', {
      stats: [...stats],
      policy: policy ?? null,
    })
  },

  async duplicateValueGroups(
    roster: RosterData,
    index: number,
  ): Promise<Array<{ value: string; count: number }>> {
    return call<Array<{ value: string; count: number }>>('duplicate_value_groups', {
      roster,
      index,
    })
  },

  /* 第 3 步 */
  async defaultFormatSegments(keywords: readonly string[]): Promise<FormatSegment[]> {
    return call<FormatSegment[]>('default_format_segments', { keywords: [...keywords] })
  },

  async describeFormat(segments: readonly FormatSegment[]): Promise<string> {
    return call<string>('describe_format', { segments: [...segments] })
  },

  async buildNamePreviews(roster, segments, limit) {
    const result = await call<{
      rows: Array<{ rowIndex: number; newName: string; duplicate: boolean }>
      duplicateGroups: number
    }>('build_name_previews', {
      roster,
      segments: [...segments],
      limit: limit ?? null,
    })
    return result
  },

  /* 第 4 步 */
  async listFolder(folder: string, options: ListFolderOptions = {}): Promise<FileEntry[]> {
    return call<FileEntry[]>('list_folder', {
      request: {
        folder,
        recursive: options.recursive ?? false,
        include: options.include ?? [],
        exclude: options.exclude ?? [],
        sort: options.sort ?? null,
      },
    })
  },

  async parseFileList(text: string): Promise<string[]> {
    return call<string[]>('parse_file_list', { text })
  },

  /* 第 5 步 */
  async matchFiles(input): Promise<MatchResult[]> {
    return call<MatchResult[]>('match_files', {
      entries: [...input.entries],
      roster: input.roster,
      keywords: [...input.keywords],
      segments: [...input.segments],
    })
  },

  /* 第 6 步 */
  async buildRenamePlan(input): Promise<EngineRenamePlan> {
    return call<EngineRenamePlan>('build_rename_plan', {
      entries: [...input.entries],
      mappings: [...input.mappings] as MappingPair[],
      roster: input.roster,
      segments: [...input.segments],
      onConflict: (input.onConflict ?? 'suffix') as ConflictPolicy,
    })
  },

  async generateRenameCommands(pairs, shell: ShellKind): Promise<string> {
    return call<string>('generate_rename_commands', {
      pairs: [...pairs],
      shell,
    })
  },

  async generateListCommands(shell: ShellKind, clipboard = false): Promise<string> {
    return call<string>('generate_list_commands', { shell, clipboard })
  },

  async renameFiles(folder: string, plan: EngineRenamePlan) {
    return call<{
      renamed: number
      failures: Array<{ from: string; to: string; code: string }>
      manifestPath?: string
    }>('rename_files', { folder, pairs: plan.pairs })
  },

  async undoRename(folder: string, manifestPath?: string) {
    return call<{
      renamed: number
      failures: Array<{ from: string; to: string; code: string }>
      manifestPath?: string
    }>('undo_rename', { folder, manifestPath: manifestPath ?? null })
  },

  /* 工作流规则 */
  async evaluate(state: WorkflowState): Promise<WorkflowEvaluation> {
    return call<WorkflowEvaluation>('evaluate', { state })
  },

  async resetAfterRosterChange(state, next): Promise<WorkflowState | null> {
    return call<WorkflowState | null>('reset_after_roster_change', { state, next })
  },

  async resetAfterKeywordChange(state, keywords): Promise<WorkflowState> {
    return call<WorkflowState>('reset_after_keyword_change', { state, keywords: [...keywords] })
  },

  async resetAfterFormatChange(state, segments): Promise<WorkflowState> {
    return call<WorkflowState>('reset_after_format_change', { state, segments: [...segments] })
  },

  async resetAfterFileSourceChange(state, fileSource): Promise<WorkflowState> {
    return call<WorkflowState>('reset_after_file_source_change', { state, fileSource })
  },

  async sanitizeState(input: unknown): Promise<WorkflowState | null> {
    return call<WorkflowState | null>('sanitize_state', { input })
  },

  /* 持久化 */
  async loadState(): Promise<WorkflowState | null> {
    return call<WorkflowState | null>('load_state')
  },

  async saveState(state: WorkflowState, expectedRevision?: number): Promise<{ revision: number }> {
    const revision = await call<number>('save_state', {
      state,
      expectedRevision: expectedRevision ?? null,
    })
    // 广播「状态已变化」：其它窗口据此重载，不会把本次改动覆盖掉。
    await emitStateChanged()
    return { revision }
  },

  async clearState(): Promise<void> {
    await call<void>('clear_state')
    await emitStateChanged()
  },

  /* 桌面专属 */
  async pickFolder(): Promise<string | null> {
    // 系统对话框的标题也是界面文案，跟着当前语言走。
    return call<string | null>('pick_folder', { title: t('选择作业文件夹') })
  },

  async cliStatus(): Promise<CliStatus> {
    return call<CliStatus>('cli_status')
  },

  /** 打开外部链接（用户显式动作：下载 fmn、打开发布页）。 */
  async openUrl(url: string): Promise<void> {
    await call<void>('open_url', { url })
  },

  /** 订阅「状态已变化」（窗口聚焦 + 事件广播）。 */
  async onStateChanged(handler: () => void | Promise<void>): Promise<() => void> {
    return watchStateChanges(handler)
  },
}
