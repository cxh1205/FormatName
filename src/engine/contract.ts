/**
 * 引擎契约：前端访问领域能力的**唯一**边界。
 *
 * 规则（AGENTS.md §3）：
 * - 所有方法返回 `Promise`（Web 引擎内部同步也必须 `async`），两端调用形态一致；
 * - `capabilities` 暴露能力位，UI 依据能力位渲染入口，**不要自己判断平台**；
 * - 错误一律 `EngineError` + `code`；
 * - DTO 字段名统一 camelCase（与 Rust 侧的 serde `rename_all = "camelCase"` 一致）；
 * - 时间用 ISO 8601 字符串；不要出现 `NaN` / `undefined`（用 `null`）。
 *
 * 两套实现：网页端调 `@formatname/core-ts`，桌面端走 Tauri IPC 调 Rust。
 */

import type {
  ConflictPolicy,
  FileEntry,
  FileSourceMode,
  FileSourceState,
  FormatSegment,
  KeywordPolicy,
  KeywordRecommendation,
  KeywordSkipReasonCode,
  MappingPair,
  MatchResult,
  PlanProblem,
  RenameFailure,
  RenamePair,
  RenamePlan,
  RosterColumnStats,
  RosterData,
  RosterSource,
  StepIndex,
  WorkflowState,
} from '@formatname/core-ts/types'
import type { ShellKind } from '@formatname/core-ts/shell'
import { STEPS, STATE_SCHEMA_VERSION } from '@formatname/core-ts/types'

export type {
  ConflictPolicy,
  FileEntry,
  FileSourceMode,
  FileSourceState,
  FormatSegment,
  KeywordPolicy,
  KeywordRecommendation,
  KeywordSkipReasonCode,
  MappingPair,
  MatchResult,
  PlanProblem,
  RenameFailure,
  RenamePair,
  RenamePlan,
  RosterColumnStats,
  RosterData,
  RosterSource,
  ShellKind,
  StepIndex,
  WorkflowState,
}

export { STEPS, STATE_SCHEMA_VERSION }

/** 操作系统类型。 */
export type OSKind = 'windows' | 'macos' | 'linux'

/** 引擎的能力位。UI 据此渲染入口，不自己判断平台。 */
export interface EngineCapabilities {
  /** 能否列目录（网页端为 false）。 */
  listFolder: boolean
  /** 能否执行重命名（网页端为 false）。 */
  executeRename: boolean
  /** 能否撤销重命名（网页端为 false）。 */
  undoRename: boolean
  /** 能否弹出目录选择框（网页端为 false）。 */
  pickFolder: boolean
  /** 是否显示 fmn 引导（仅桌面端为 true）。 */
  cliGuide: boolean
  /** 是否与 fmn 共用状态文件（仅桌面端为 true）。 */
  sharedState: boolean
  /** 插件能力：两端恒为 false（插件只保留类型，不实现）。 */
  plugins: boolean
}

/** 错误码。核心与外壳统一使用这一组。 */
export type EngineErrorCode =
  | 'UNSUPPORTED'
  | 'INVALID_INPUT'
  | 'PARSE_FAILED'
  | 'NOT_FOUND'
  | 'CONFLICT'
  | 'LOCKED'
  | 'IO'
  | 'INTERNAL'

/** 带错误码的异常。message 就是码本身，不含界面文案。 */
export class EngineError extends Error {
  readonly code: EngineErrorCode
  readonly details?: unknown

  constructor(code: EngineErrorCode, details?: unknown) {
    super(code)
    this.name = 'EngineError'
    this.code = code
    this.details = details
  }
}

/** 列目录的选项。 */
export interface ListFolderOptions {
  recursive?: boolean
  include?: string[]
  exclude?: string[]
  sort?: 'natural' | 'name' | 'mtime' | 'size'
}

/** 工作流评估结果（规则也在引擎能力里）。 */
export interface WorkflowEvaluation {
  blockReason: 'NO_ROSTER' | 'NO_KEYWORD' | 'NO_FORMAT_FIELD' | 'NO_FILES' | 'UNMAPPED_FILES' | null
  canAdvance: boolean
  furthestReachable: StepIndex
  clampedStep: StepIndex
}

/** 计划里的问题（只给码，文案由外壳映射）。 */
export interface EnginePlanProblem {
  code: PlanProblem['code']
  fileName?: string
}

/** 重命名计划的结果。 */
export interface EngineRenamePlan {
  pairs: RenamePair[]
  problems: EnginePlanProblem[]
  duplicateCount: number
  /** 与 entries 一一对应的目标名分配结果（供界面展示，不参与一致性断言）。 */
  targets: EngineAssignedTarget[]
}

/** 一个文件的目标名分配结果。 */
export interface EngineAssignedTarget {
  fileName: string
  /** 最终目标名；不改名时为空串或与原名相同。 */
  target: string
  /** 未编号前的原始目标名。 */
  rawTarget: string
  /** 因重名被编号时的编号；0 表示没有编号。 */
  duplicateIndex: number
}

/** 重命名执行报告。 */
export interface EngineRenameReport {
  renamed: number
  failures: Array<{ from: string; to: string; code: string }>
  manifestPath?: string
}

/** 已安装的桌面端信息（设置页的 fmn 引导用）。 */
export interface CliStatus {
  found: boolean
  path?: string
  version?: string
  expectedVersion: string
  downloadUrl: string
  releaseUrl: string
  installHint: string[]
}

/** 引擎接口：前端访问领域能力的唯一入口。 */
export interface Engine {
  readonly kind: 'web' | 'desktop'
  readonly capabilities: EngineCapabilities

  os(): Promise<OSKind>

  /* 第 1 步 */
  parseRosterFile(input: { name: string; mime: string; bytes: Uint8Array }): Promise<RosterData | null>
  parseRosterText(input: {
    text: string
    delimiter?: string | null
    hasHeader: boolean
    fileName?: string
  }): Promise<RosterData | null>
  parseRosterTable(input: {
    matrix: string[][]
    hasHeader: boolean
    source: RosterData['source']
  }): Promise<RosterData | null>
  rosterFingerprint(roster: RosterData): Promise<string>

  /* 第 2 步 */
  columnStats(roster: RosterData): Promise<RosterColumnStats[]>
  recommendKeywords(
    stats: readonly RosterColumnStats[],
    policy?: Partial<KeywordPolicy>,
  ): Promise<KeywordRecommendation>
  duplicateValueGroups(
    roster: RosterData,
    index: number,
  ): Promise<Array<{ value: string; count: number }>>

  /* 第 3 步 */
  defaultFormatSegments(keywords: readonly string[]): Promise<FormatSegment[]>
  describeFormat(segments: readonly FormatSegment[]): Promise<string>
  buildNamePreviews(
    roster: RosterData,
    segments: readonly FormatSegment[],
    limit?: number,
  ): Promise<{ rows: Array<{ rowIndex: number; newName: string; duplicate: boolean }>; duplicateGroups: number }>

  /* 第 4 步 */
  listFolder(folder: string, options?: ListFolderOptions): Promise<FileEntry[]>
  parseFileList(text: string): Promise<string[]>

  /* 第 5 步 */
  matchFiles(input: {
    entries: readonly string[]
    roster: RosterData | null
    keywords: readonly string[]
    segments: readonly FormatSegment[]
  }): Promise<MatchResult[]>

  /* 第 6 步 */
  buildRenamePlan(input: {
    entries: readonly string[]
    mappings: readonly MappingPair[]
    roster: RosterData | null
    segments: readonly FormatSegment[]
    onConflict?: ConflictPolicy
  }): Promise<EngineRenamePlan>
  generateRenameCommands(pairs: readonly RenamePair[], shell: ShellKind): Promise<string>
  generateListCommands(shell: ShellKind, clipboard?: boolean): Promise<string>
  renameFiles(folder: string, plan: EngineRenamePlan): Promise<EngineRenameReport>
  undoRename(folder: string, manifestPath?: string): Promise<EngineRenameReport>

  /* 工作流规则：一次调用返回全部派生结果 */
  evaluate(state: WorkflowState): Promise<WorkflowEvaluation>
  resetAfterRosterChange(state: WorkflowState, next: RosterData): Promise<WorkflowState | null>
  resetAfterKeywordChange(state: WorkflowState, keywords: readonly string[]): Promise<WorkflowState>
  resetAfterFormatChange(state: WorkflowState, segments: readonly FormatSegment[]): Promise<WorkflowState>
  resetAfterFileSourceChange(
    state: WorkflowState,
    fileSource: WorkflowState['fileSource'],
  ): Promise<WorkflowState>
  sanitizeState(input: unknown): Promise<WorkflowState | null>

  /* 持久化 */
  loadState(): Promise<WorkflowState | null>
  saveState(state: WorkflowState, expectedRevision?: number): Promise<{ revision: number }>
  clearState(): Promise<void>

  /* 桌面专属（网页端一律抛 UNSUPPORTED） */
  pickFolder(): Promise<string | null>
  cliStatus(): Promise<CliStatus>
  /** 打开外部链接（仅桌面端；只允许 http / https）。 */
  openUrl(url: string): Promise<void>

  /**
   * 订阅「状态已变化」事件（桌面端有实现，网页端为空实现）。
   *
   * 桌面端与 `fmn` 共用同一个状态文件：窗口重新聚焦、或别的进程写盘后，
   * 前端据此重新载入状态，避免把 CLI 的改动覆盖掉。
   *
   * @returns 取消订阅的函数
   */
  onStateChanged(handler: () => void | Promise<void>): Promise<() => void>
}
