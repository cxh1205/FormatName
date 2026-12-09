/**
 * 桌面端的窗口事件桥。
 *
 * 桌面端与 `fmn` 共用同一个状态文件，因此桌面端要在**窗口重新聚焦**时
 * 重新载入状态，避免把 CLI 的改动覆盖掉。
 *
 * 只有本文件允许 import `@tauri-apps/api/event` 与 `@tauri-apps/api/window`。
 */

import { emit, listen } from '@tauri-apps/api/event'
import { getCurrentWindow } from '@tauri-apps/api/window'

/** 状态变化事件名：CLI 或桌面端写盘后广播，其它窗口据此重载。 */
export const STATE_CHANGED_EVENT = 'formatname://state-changed'

/**
 * 监听「窗口重新聚焦」与「状态变化」事件。
 *
 * @param onReload 重新载入状态的回调
 * @returns 取消监听的函数
 */
export async function watchStateChanges(onReload: () => void | Promise<void>): Promise<() => void> {
  const disposers: Array<() => void> = []

  try {
    const unlisten = await listen(STATE_CHANGED_EVENT, () => {
      void onReload()
    })
    disposers.push(unlisten)
  } catch {
    // 事件监听失败不影响主流程（桌面端仍会在聚焦时重载）。
  }

  try {
    const window = await getCurrentWindow()
    const unlisten = await window.onFocusChanged(({ payload }) => {
      if (payload) void onReload()
    })
    disposers.push(unlisten)
  } catch {
    // 同上。
  }

  return () => {
    for (const dispose of disposers) {
      try {
        dispose()
      } catch {
        // 忽略取消监听时的异常。
      }
    }
  }
}

/** 广播「状态已变化」，让其它窗口重载。 */
export async function emitStateChanged(): Promise<void> {
  try {
    await emit(STATE_CHANGED_EVENT)
  } catch {
    // 广播失败不影响主流程。
  }
}
