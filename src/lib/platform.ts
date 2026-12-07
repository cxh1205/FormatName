/**
 * 操作系统识别与命令语法。
 *
 * 这里不导入任何 Tauri API：桌面端的真实 OS 由 backend.ts 通过
 * @tauri-apps/plugin-os 取到后调用 applyPlatformString 回填。
 * 这样 platform.ts 保持纯函数，可在 Vitest 中直接测。
 */

export type { OSKind }
import type { OSKind } from '@formatname/core-ts/types'

let cachedOS: OSKind | null = null

/** 把 plugin-os 返回的字符串归一成三平台。未知值按 UA 兜底。 */
export function normalizeOS(value: string): OSKind | null {
  const v = value.trim().toLowerCase()
  if (v === 'windows' || v === 'win32') return 'windows'
  if (v === 'macos' || v === 'darwin' || v === 'mac') return 'macos'
  if (v === 'linux' || v === 'android' || v === 'freebsd') return 'linux'
  return null
}

/** 从 User-Agent 推断平台。Web 端只能这么做，不假设用户一定在 Windows 上。 */
export function detectFromUserAgent(ua: string): OSKind {
  const value = ua.toLowerCase()
  if (value.includes('windows') || value.includes('win32') || value.includes('win64')) return 'windows'
  if (value.includes('mac os') || value.includes('macintosh') || value.includes('iphone') || value.includes('ipad')) {
    return 'macos'
  }
  if (value.includes('linux') || value.includes('x11') || value.includes('android') || value.includes('cros')) {
    return 'linux'
  }
  // 识别不出时按 Windows 处理：命令生成有明确平台切换入口，误判可手工纠正。
  return 'windows'
}

/** 回填桌面端探测到的真实平台，避免 UA 在 WebView 中失真。 */
export function applyPlatformString(value: string): OSKind | null {
  const os = normalizeOS(value)
  if (os) cachedOS = os
  return os
}

/** 同步获取当前平台。桌面端启动时应先 await resolvePlatform 再调用。 */
export function detectOS(): OSKind {
  if (cachedOS) return cachedOS
  if (typeof navigator === 'undefined') return 'windows'
  cachedOS = detectFromUserAgent(navigator.userAgent)
  return cachedOS
}

/** 测试用：重置缓存。 */
export function resetPlatformCache(): void {
  cachedOS = null
}

/** 目录分隔符。 */
export function pathSeparator(os: OSKind): '\\' | '/' {
  return os === 'windows' ? '\\' : '/'
}

/** 重命名命令名。Windows 用 ren，macOS/Linux 用 mv。 */
export function renameCommand(os: OSKind): 'ren' | 'mv' {
  return os === 'windows' ? 'ren' : 'mv'
}

/** 三平台的中文显示名，第 6 步的平台切换用它。 */
export function osLabel(os: OSKind): string {
  if (os === 'windows') return 'Windows'
  if (os === 'macos') return 'macOS'
  return 'Linux'
}
