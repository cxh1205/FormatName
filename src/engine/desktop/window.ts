/**
 * 桌面端窗口控制与平台识别。
 *
 * **只有本目录允许 import `@tauri-apps/*`**（AGENTS.md §1.2）。
 * 这些能力与领域逻辑无关，因此放在 engine/desktop 而不是 engine/contract：
 * 网页端没有「最小化 / 最大化 / 关闭」这回事。
 */

import { invoke } from '@tauri-apps/api/core'
import { getCurrentWindow } from '@tauri-apps/api/window'
import { platform } from '@tauri-apps/plugin-os'

import type { OSKind } from '../contract'
import { isTauri } from '../index'

/** 窗口标题栏形态：桌面端自绘、网页无窗口。 */
export type WindowChrome = 'custom' | 'none'

/** 当前环境的窗口标题栏形态。 */
export function windowChrome(): WindowChrome {
  return isTauri() ? 'custom' : 'none'
}

/** 最小化窗口。网页端没有窗口，什么都不做。 */
export async function minimizeWindow(): Promise<void> {
  if (!isTauri()) return
  await (await getCurrentWindow()).minimize()
}

/** 切换最大化。 */
export async function toggleMaximizeWindow(): Promise<void> {
  if (!isTauri()) return
  await (await getCurrentWindow()).toggleMaximize()
}

/** 关闭窗口。 */
export async function closeWindow(): Promise<void> {
  if (!isTauri()) return
  await (await getCurrentWindow()).close()
}

/**
 * 桌面端向系统取真实平台；Web 端保持 UA 推断结果。
 *
 * 桌面端的 UA 在 WebView 里可能失真，因此这里优先问系统。
 */
export async function resolvePlatform(fallback: OSKind): Promise<OSKind> {
  if (!isTauri()) return fallback
  try {
    const value = await platform()
    if (value === 'windows' || value === 'macos' || value === 'linux') return value
    return fallback
  } catch (error) {
    // 插件未注册或调用失败时不要让启动流程崩掉，退回 UA 推断。
    console.warn('读取系统平台失败，使用 User-Agent 推断', error)
    return fallback
  }
}

/** 供需要直接调用后端命令的少数场景使用。 */
export { invoke }
