/**
 * 唯一的平台适配层。
 *
 * 组件和 composables 只调用本模块，不关心 isTauri() 的分支，也不直接 import
 * @tauri-apps/*。Web 端的限制（不列目录、不执行重命名、不持久化到磁盘）
 * 在这里以明确的错误抛出，由 UI 层转成提示。
 */

import { invoke } from '@tauri-apps/api/core'
import type {
  FileEntry,
  RenamePlan,
  RenameReport,
  WorkflowState,
} from './types'
import { WORKFLOW_VERSION } from './types'
import { applyPlatformString, detectOS, type OSKind } from './platform'

/** Web 端持久化用的 localStorage key。 */
export const WEB_STATE_KEY = 'formatname.workflow'

/** 当前是否运行在 Tauri 桌面端。 */
export function isTauri(): boolean {
  if (typeof window === 'undefined') return false
  return '__TAURI__' in window || '__TAURI_INTERNALS__' in window
}

/** 第 4 步可用的文件来源能力：桌面可读目录，网页只能粘贴。 */
export type FileSourceCapability = 'folder' | 'paste'

/**
 * 暴露给界面层的平台能力，而不是让 composables / 组件自己判断 isTauri()。
 * 这样「平台差异只在一个适配层里分叉」这条约束才守得住。
 */
export function fileSourceCapability(): FileSourceCapability {
  return isTauri() ? 'folder' : 'paste'
}

/** 当前环境能否直接执行重命名（网页端只能生成命令）。 */
export function canExecuteRename(): boolean {
  return isTauri()
}

/** 列目录。Web 端是浏览器的硬限制，文件名列表由用户粘贴。 */
export async function listFiles(folder: string): Promise<FileEntry[]> {
  if (isTauri()) return invoke<FileEntry[]>('list_files', { folder })
  throw new Error('Web 端不列目录，文件名列表由用户粘贴')
}

/** 执行重命名。Web 端不执行，只生成命令。 */
export async function renameFiles(folder: string, plan: RenamePlan): Promise<RenameReport> {
  if (isTauri()) return invoke<RenameReport>('rename_files', { folder, plan })
  throw new Error('Web 端不执行重命名，请复制命令到终端运行')
}

/** Windows 命令的参数引号：文件名里不允许出现双引号，这里兜底剔除。 */
function quoteWindows(value: string): string {
  return `"${value.replace(/"/g, '')}"`
}

/** POSIX 命令的参数引号：转义 \ " $ 与反引号，避免命令替换。 */
function quotePosix(value: string): string {
  return `"${value.replace(/(["\\$`])/g, '\\$1')}"`
}

/**
 * 生成三平台可执行的命令文本。
 * Windows 用 ren，macOS / Linux 用 mv；每条一行，正常按行粘贴即可执行。
 * 命令基于「当前工作目录」，调用方需要提示用户先切换到作业文件夹。
 */
export function generateCommands(plan: RenamePlan, os: OSKind): string {
  if (plan.pairs.length === 0) return ''
  return plan.pairs
    .map((pair) =>
      os === 'windows'
        ? `ren ${quoteWindows(pair.from)} ${quoteWindows(pair.to)}`
        : `mv ${quotePosix(pair.from)} ${quotePosix(pair.to)}`,
    )
    .join('\n')
}

/** 弹出系统文件夹选择框。Web 端没有这个能力，返回 null。 */
export async function pickFolder(): Promise<string | null> {
  if (!isTauri()) return null
  const { open } = await import('@tauri-apps/plugin-dialog')
  const selected = await open({
    directory: true,
    multiple: false,
    title: '选择作业文件夹',
  })
  return typeof selected === 'string' ? selected : null
}

/** 读取工作流状态。桌面读状态文件，Web 读 localStorage。 */
export async function loadWorkflowState(): Promise<WorkflowState | null> {
  if (isTauri()) return invoke<WorkflowState | null>('load_state')
  if (typeof localStorage === 'undefined') return null
  const raw = localStorage.getItem(WEB_STATE_KEY)
  if (!raw) return null
  try {
    return JSON.parse(raw) as WorkflowState
  } catch {
    // 脏数据（用户手改或旧版本残留）直接丢弃，不让启动失败。
    localStorage.removeItem(WEB_STATE_KEY)
    return null
  }
}

/** 保存工作流状态。Web 端连花名册内容本身一起存，刷新后无需重新上传。 */
export async function saveWorkflowState(state: WorkflowState): Promise<void> {
  if (isTauri()) return invoke('save_state', { state })
  if (typeof localStorage === 'undefined') return
  localStorage.setItem(WEB_STATE_KEY, JSON.stringify(state))
}

/** 清空持久化状态，回到第 1 步。 */
export async function clearWorkflowState(): Promise<void> {
  if (isTauri()) {
    await invoke('clear_state')
    return
  }
  if (typeof localStorage !== 'undefined') localStorage.removeItem(WEB_STATE_KEY)
}

/** 桌面端向系统取真实平台；Web 端保持 UA 推断结果。 */
export async function resolvePlatform(): Promise<OSKind> {
  if (!isTauri()) return detectOS()
  try {
    const { platform } = await import('@tauri-apps/plugin-os')
    return applyPlatformString(await platform()) ?? detectOS()
  } catch (error) {
    // 插件未注册或调用失败时不要让启动流程崩掉，退回 UA 推断。
    console.warn('读取系统平台失败，使用 User-Agent 推断', error)
    return detectOS()
  }
}

/** 生成一份空的工作流状态，持久化恢复失败时使用。 */
export function createEmptyWorkflow(): WorkflowState {
  return {
    step: 1,
    rosterFingerprint: '',
    roster: null,
    selectedKeywords: [],
    formatSegments: [],
    fileSource: { mode: 'pasted-list', entries: [] },
    mappings: [],
    version: WORKFLOW_VERSION,
  }
}
