/**
 * 引擎选择：运行时挑一个实现。
 *
 * 规则（AGENTS.md §1.2）：
 * - 平台判断（`isTauri()`）**只允许出现在 `src/engine/**`**；
 * - 组件与 composables 只 import 本模块，拿到的永远是同一个引擎。
 */

import { desktopEngine } from './desktop'
import { createWebEngine } from './web'
import type { Engine } from './contract'

/** 当前是否运行在 Tauri 桌面端。 */
export function isTauri(): boolean {
  if (typeof window === 'undefined') return false
  return '__TAURI__' in window || '__TAURI_INTERNALS__' in window
}

/** 网页端引擎实例。 */
export const webEngine: Engine = createWebEngine()

/** 当前引擎：桌面端走 IPC，网页端走 TypeScript 实现。 */
export const engine: Engine = isTauri() ? desktopEngine : webEngine

export { desktopEngine, createWebEngine }
export * from './contract'
