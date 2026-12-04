/**
 * CLI 的平台识别适配器。
 *
 * GUI 用 @tauri-apps/plugin-os 拿真实平台，CLI 直接读 process.platform，
 * 两者都归一成 lib/platform.ts 的 OSKind，命令生成逻辑完全复用。
 */

import { normalizeOS } from '../../src/lib/platform'
import type { OSKind } from '../../src/lib/platform'

/** 当前操作系统（windows / macos / linux）。 */
export function cliOS(): OSKind {
  return normalizeOS(process.platform) ?? 'windows'
}
