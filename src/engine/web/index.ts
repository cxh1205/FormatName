/**
 * 网页端引擎：契约（`src/engine/contract.ts`）在浏览器里的实现。
 *
 * 设计要点（AGENTS.md §1 / §3）：
 * - **规则不重写**：列统计、关键词推荐、匹配、命名、计划、shell 命令、工作流规则
 *   全部直接转调 `@formatname/core-ts`，网页端只做「输入形态适配 + 错误码翻译」；
 * - **所有方法都是 `async`**：即使内部是同步计算，也返回 `Promise`，两端调用形态一致；
 * - **能力位全 false**：网页端不列目录、不执行重命名、不撤销、不弹目录选择框、
 *   不与 fmn 共用状态、不实现插件（AGENTS.md §1.11）；
 * - **持久化用 `localStorage`**：键名固定为 `formatname.workflow`，不可用时静默降级。
 *
 * 网页端能做的只有一件事：把「花名册 → 关键词 → 格式 → 文件名清单 → 映射 → 命令」
 * 这一条纯计算链路跑完，最后把命令交给用户去终端执行。
 */

import { columnStats, duplicateValueGroups } from '@formatname/core-ts/keywords'
import { recommendKeywords } from '@formatname/core-ts/keywordPolicy'
import { matchFiles } from '@formatname/core-ts/matching'
import { buildNamePreviews, defaultFormatSegments, describeFormat } from '@formatname/core-ts/naming'
import { buildRenamePlan } from '@formatname/core-ts/renamePlan'
import { generateListCommands, generateRenameCommands } from '@formatname/core-ts/shell'
import type { ShellKind } from '@formatname/core-ts/shell'
import { parseFileList } from '@formatname/core-ts/fileList'
import { rosterFingerprint } from '@formatname/core-ts/fingerprint'
import { bumpRevision, sanitizeState, snapshotWorkflowState } from '@formatname/core-ts/persistence'
import {
  evaluate,
  resetAfterFileSourceChange,
  resetAfterFormatChange,
  resetAfterKeywordChange,
  resetAfterRosterChange,
} from '@formatname/core-ts/workflowRules'
import type {
  ConflictPolicy,
  FileEntry,
  FormatSegment,
  KeywordPolicy,
  KeywordRecommendation,
  MappingPair,
  MatchResult,
  RenamePair,
  RosterColumnStats,
  RosterData,
  WorkflowState,
} from '@formatname/core-ts/types'

import packageJson from '../../../package.json'
import releaseSpec from '../../../spec/release-assets.json'

import { detectOS } from '../../engine/shared/platform'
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
import { parseRosterFile, parseRosterTable, parseRosterText } from './roster'

/**
 * 网页端的状态存储键。
 *
 * **键名不可更改**（AGENTS.md §5.2）：改了会丢用户数据。
 * 同一组键还有 `formatname.shell`、`formatname.shell.custom`、`formatname.locale`，
 * 由界面层（`useShell` / `i18n`）直接读写，引擎只负责工作流状态这一个键。
 */
export const WEB_STATE_KEY = 'formatname.workflow'

/** 网页端的能力位：全部为 false（网页端只生成命令，不动用户的文件）。 */
export const WEB_ENGINE_CAPABILITIES: EngineCapabilities = Object.freeze({
  listFolder: false,
  executeRename: false,
  undoRename: false,
  pickFolder: false,
  cliGuide: false,
  sharedState: false,
  plugins: false,
})

/** GitHub 仓库（owner/name），用于拼 Release 页面与下载地址。与 crates/platform 保持一致。 */
const REPO_SLUG = 'cxh1205/FormatName'

/** 应用版本：唯一来源是 `package.json.version`（AGENTS.md §6），这里不硬编码。 */
const APP_VERSION: string = packageJson.version

/** spec 里的一条产物条目。 */
interface ReleaseAssetSpec {
  id: string
  kind: string
  target: string
  platform: string
  arch: string
  file: string
}

/** spec 里的全部产物（`spec/release-assets.json` 是产物命名的唯一来源）。 */
const RELEASE_ASSETS: readonly ReleaseAssetSpec[] = releaseSpec.assets as ReleaseAssetSpec[]

/** Release 页面地址（设置页的「查看发布页」入口）。 */
const RELEASE_PAGE_URL = `https://github.com/${REPO_SLUG}/releases`

/** 网页端检测不到本机是否装了 fmn，提示语固定为这两条。 */
const WEB_CLI_HINTS: readonly string[] = [
  '网页版无法探测本机是否安装 fmn，状态固定为「未检测到」。',
  '需要在终端里直接执行重命名时，可从 Release 页面下载 fmn 并加入 PATH，再运行 fmn status 验证。',
]

/**
 * 取得 localStorage 句柄。
 *
 * 不可用时（SSR / 隐私模式 / 被 iframe 沙箱禁用）返回 `null`，
 * 持久化随之静默降级，绝不因为存不了状态就让整个应用启动失败。
 */
function storage(): Storage | null {
  try {
    if (typeof localStorage === 'undefined') return null
    return localStorage
  } catch {
    // 某些隐私模式在**访问** localStorage 时就会抛安全错误。
    return null
  }
}

/**
 * 读出已存状态的 revision；读不到或数据坏了都按 0 计（与桌面端 `current_revision` 一致）。
 */
function storedRevision(store: Storage | null): number {
  if (!store) return 0
  let raw: string | null = null
  try {
    raw = store.getItem(WEB_STATE_KEY)
  } catch {
    return 0
  }
  if (raw === null) return 0
  try {
    const parsed = JSON.parse(raw) as { revision?: unknown }
    const revision = parsed?.revision
    return typeof revision === 'number' && Number.isFinite(revision) ? revision : 0
  } catch {
    return 0
  }
}

/** 从 User-Agent 猜架构：macOS 上区分 Apple Silicon 与 Intel，其余按 x86_64 处理。 */
function detectArch(os: OSKind): string {
  const ua = typeof navigator === 'undefined' ? '' : navigator.userAgent.toLowerCase()
  if (os === 'macos') return ua.includes('arm') || ua.includes('aarch64') ? 'aarch64' : 'x86_64'
  return 'x86_64'
}

/** 当前平台的 fmn 下载地址；spec 里没有对应产物时退回 Release 页面。 */
function cliDownloadUrl(os: OSKind): string {
  const arch = detectArch(os)
  const asset = RELEASE_ASSETS.find(
    (item) => item.kind === 'cli' && item.platform === os && item.arch === arch,
  )
  if (!asset) return RELEASE_PAGE_URL
  const file = asset.file.replace('{version}', APP_VERSION)
  return `https://github.com/${REPO_SLUG}/releases/download/v${APP_VERSION}/${file}`
}

/**
 * 网页端引擎。
 *
 * 实例是无状态的（持久化由 `localStorage` 承担），因此可以随时创建一个新的。
 */
export class WebEngine implements Engine {
  readonly kind = 'web' as const
  readonly capabilities: EngineCapabilities = WEB_ENGINE_CAPABILITIES

  /* ------------------------------------------------------------------ *
   * 平台
   * ------------------------------------------------------------------ */

  /** 网页端只能靠 User-Agent 推断系统（桌面端可以问 Tauri）。 */
  async os(): Promise<OSKind> {
    return detectOS()
  }

  /* ------------------------------------------------------------------ *
   * 第 1 步：花名册
   * ------------------------------------------------------------------ */

  async parseRosterFile(input: {
    name: string
    mime: string
    bytes: Uint8Array
  }): Promise<RosterData | null> {
    return parseRosterFile(input)
  }

  async parseRosterText(input: {
    text: string
    delimiter?: string | null
    hasHeader: boolean
    fileName?: string
  }): Promise<RosterData | null> {
    return parseRosterText(input)
  }

  async parseRosterTable(input: {
    matrix: string[][]
    hasHeader: boolean
    source: RosterData['source']
  }): Promise<RosterData | null> {
    return parseRosterTable(input)
  }

  async rosterFingerprint(roster: RosterData): Promise<string> {
    return rosterFingerprint(roster)
  }

  /* ------------------------------------------------------------------ *
   * 第 2 步：列统计与关键词推荐
   * ------------------------------------------------------------------ */

  async columnStats(roster: RosterData): Promise<RosterColumnStats[]> {
    return columnStats(roster)
  }

  async recommendKeywords(
    stats: readonly RosterColumnStats[],
    policy?: Partial<KeywordPolicy>,
  ): Promise<KeywordRecommendation> {
    return recommendKeywords(stats, policy)
  }

  async duplicateValueGroups(
    roster: RosterData,
    index: number,
  ): Promise<Array<{ value: string; count: number }>> {
    return duplicateValueGroups(roster, index)
  }

  /* ------------------------------------------------------------------ *
   * 第 3 步：命名格式
   * ------------------------------------------------------------------ */

  async defaultFormatSegments(keywords: readonly string[]): Promise<FormatSegment[]> {
    return defaultFormatSegments(keywords)
  }

  async describeFormat(segments: readonly FormatSegment[]): Promise<string> {
    return describeFormat(segments)
  }

  async buildNamePreviews(
    roster: RosterData,
    segments: readonly FormatSegment[],
    limit?: number,
  ): Promise<{ rows: Array<{ rowIndex: number; newName: string; duplicate: boolean }>; duplicateGroups: number }> {
    return buildNamePreviews(roster, segments, limit)
  }

  /* ------------------------------------------------------------------ *
   * 第 4 步：文件名清单
   * ------------------------------------------------------------------ */

  /** 浏览器没有目录访问能力：网页端只能让用户粘贴文件名清单。 */
  async listFolder(_folder: string, _options?: ListFolderOptions): Promise<FileEntry[]> {
    throw new EngineError('UNSUPPORTED', { method: 'listFolder' })
  }

  async parseFileList(text: string): Promise<string[]> {
    return parseFileList(text)
  }

  /* ------------------------------------------------------------------ *
   * 第 5 步：匹配
   * ------------------------------------------------------------------ */

  async matchFiles(input: {
    entries: readonly string[]
    roster: RosterData | null
    keywords: readonly string[]
    segments: readonly FormatSegment[]
  }): Promise<MatchResult[]> {
    return matchFiles(input.entries, input.roster, input.keywords, input.segments)
  }

  /* ------------------------------------------------------------------ *
   * 第 6 步：计划与命令
   * ------------------------------------------------------------------ */

  async buildRenamePlan(input: {
    entries: readonly string[]
    mappings: readonly MappingPair[]
    roster: RosterData | null
    segments: readonly FormatSegment[]
    onConflict?: ConflictPolicy
  }): Promise<EngineRenamePlan> {
    const result = buildRenamePlan(
      input.entries,
      input.mappings,
      input.roster,
      input.segments,
      input.onConflict ?? 'suffix',
    )
    return {
      pairs: result.pairs,
      problems: result.problems,
      duplicateCount: result.duplicateCount,
      targets: result.targets.map((item) => ({
        fileName: item.fileName,
        target: item.target,
        rawTarget: item.rawTarget,
        duplicateIndex: item.duplicateIndex,
      })),
    }
  }

  async generateRenameCommands(pairs: readonly RenamePair[], shell: ShellKind): Promise<string> {
    return generateRenameCommands(pairs, shell)
  }

  async generateListCommands(shell: ShellKind, clipboard?: boolean): Promise<string> {
    return generateListCommands(shell, clipboard ?? false)
  }

  /** 网页端不能改用户的文件：只给命令，让用户自己在终端里执行。 */
  async renameFiles(_folder: string, _plan: EngineRenamePlan): Promise<never> {
    throw new EngineError('UNSUPPORTED', { method: 'renameFiles' })
  }

  /** 网页端没有执行过重命名，自然也没有可撤销的 manifest。 */
  async undoRename(_folder: string, _manifestPath?: string): Promise<never> {
    throw new EngineError('UNSUPPORTED', { method: 'undoRename' })
  }

  /* ------------------------------------------------------------------ *
   * 工作流规则
   * ------------------------------------------------------------------ */

  async evaluate(state: WorkflowState): Promise<WorkflowEvaluation> {
    return evaluate(state)
  }

  async resetAfterRosterChange(
    state: WorkflowState,
    next: RosterData,
  ): Promise<WorkflowState | null> {
    return resetAfterRosterChange(state, next)
  }

  async resetAfterKeywordChange(
    state: WorkflowState,
    keywords: readonly string[],
  ): Promise<WorkflowState> {
    return resetAfterKeywordChange(state, [...keywords])
  }

  async resetAfterFormatChange(
    state: WorkflowState,
    segments: readonly FormatSegment[],
  ): Promise<WorkflowState> {
    return resetAfterFormatChange(state, [...segments])
  }

  async resetAfterFileSourceChange(
    state: WorkflowState,
    fileSource: WorkflowState['fileSource'],
  ): Promise<WorkflowState> {
    return resetAfterFileSourceChange(state, fileSource)
  }

  async sanitizeState(input: unknown): Promise<WorkflowState | null> {
    return sanitizeState(input)
  }

  /* ------------------------------------------------------------------ *
   * 持久化（localStorage）
   * ------------------------------------------------------------------ */

  /**
   * 读取上次的工作流状态。
   *
   * - 没有存过 → `null`；
   * - JSON 非法（用户手改 / 旧版本残留）→ **删掉键**并返回 `null`，按新会话启动；
   * - JSON 合法但结构不对（版本不符等）→ 返回 `null`，键保留，不做破坏性删除。
   */
  async loadState(): Promise<WorkflowState | null> {
    const store = storage()
    if (!store) return null

    let raw: string | null = null
    try {
      raw = store.getItem(WEB_STATE_KEY)
    } catch {
      return null
    }
    if (raw === null) return null

    let parsed: unknown
    try {
      parsed = JSON.parse(raw)
    } catch {
      // 脏数据：删键，避免每次启动都踩同一颗雷。
      this.removeState(store)
      return null
    }
    return sanitizeState(parsed)
  }

  /**
   * 写入工作流状态。
   *
   * - 先把响应式代理拍平成普通对象（`snapshotWorkflowState`），再净化（`sanitizeState`）；
   * - revision 取「已存 revision + 1」（`bumpRevision`），`updatedAt` 写 ISO 8601；
   * - 给了 `expectedRevision` 且已存的 revision 更大 → `CONFLICT`（与桌面端同语义）。
   */
  async saveState(state: WorkflowState, expectedRevision?: number): Promise<{ revision: number }> {
    const snapshot = snapshotWorkflowState(state)
    const clean = sanitizeState(snapshot)
    if (!clean) throw new EngineError('INVALID_INPUT', { reason: 'STATE_INVALID' })

    const store = storage()
    const current = storedRevision(store)
    if (expectedRevision !== undefined && current > expectedRevision) {
      throw new EngineError('CONFLICT', { currentRevision: current, expectedRevision })
    }

    const updatedAt = new Date().toISOString()
    const next = bumpRevision({ ...clean, revision: current }, updatedAt)

    if (store) {
      try {
        store.setItem(WEB_STATE_KEY, JSON.stringify(next))
      } catch {
        // 配额不足 / 隐私模式：静默降级，不让保存失败打断工作流。
      }
    }
    return { revision: next.revision }
  }

  /** 清空持久化状态（回到第 1 步）。 */
  async clearState(): Promise<void> {
    this.removeState(storage())
  }

  /* ------------------------------------------------------------------ *
   * 桌面专属能力
   * ------------------------------------------------------------------ */

  /** 浏览器没有目录选择框。 */
  async pickFolder(): Promise<string | null> {
    throw new EngineError('UNSUPPORTED', { method: 'pickFolder' })
  }

  /**
   * fmn 安装状态。
   *
   * 网页端没有进程探测能力，**不抛 UNSUPPORTED**：设置页需要「未检测到」这个状态，
   * 因此返回 `found: false` 并附上下载与安装提示。
   */
  async cliStatus(): Promise<CliStatus> {
    const os = detectOS()
    return {
      found: false,
      expectedVersion: APP_VERSION,
      downloadUrl: cliDownloadUrl(os),
      releaseUrl: RELEASE_PAGE_URL,
      installHint: [...WEB_CLI_HINTS],
    }
  }

  /** 网页端用浏览器的新标签页打开链接。 */
  async openUrl(url: string): Promise<void> {
    if (typeof window === 'undefined') return
    window.open(url, '_blank', 'noopener')
  }

  /**
   * 网页端没有跨进程状态：状态就在 `localStorage` 里，不会被别人改。
   *
   * 因此这里是空实现（返回取消订阅的函数），但**不抛 UNSUPPORTED** ——
   * 调用方无条件订阅即可，两端行为一致。
   */
  async onStateChanged(_handler?: () => void | Promise<void>): Promise<() => void> {
    return () => {
      // 什么都不用取消。
    }
  }

  /** 删掉状态键（localStorage 不可用时什么都不做）。 */
  private removeState(store: Storage | null): void {
    if (!store) return
    try {
      store.removeItem(WEB_STATE_KEY)
    } catch {
      // 删不掉就算了：下次读取时仍会按「脏数据」处理。
    }
  }
}

/** 创建一个网页端引擎实例。 */
export function createWebEngine(): WebEngine {
  return new WebEngine()
}

export default WebEngine
