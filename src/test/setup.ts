/**
 * Vitest 全局环境准备。
 *
 * jsdom 的 `navigator.userAgent` 默认取宿主平台（形如 `Mozilla/5.0 (win32) ... jsdom/x.y.z`），
 * 于是同一份组件测试在 Windows 上被 `detectOS()` 推断为 `windows`，在 Linux CI 上推断为
 * `linux`：断言「系统默认 shell 是 PowerShell」便只在 Windows 通过。
 *
 * 组件测试验证的是「按系统默认 shell 渲染」这一行为，与宿主平台无关，因此这里把 UA
 * 固定为 Windows，让默认 shell 稳定为 PowerShell。需要验证其它平台时，测试内部用
 * `applyPlatformString()` + `resetPlatformCache()` 显式指定，不要依赖宿主的 UA。
 */
const FIXED_USER_AGENT =
  'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) jsdom'

if (typeof navigator !== 'undefined') {
  Object.defineProperty(navigator, 'userAgent', {
    configurable: true,
    get: () => FIXED_USER_AGENT,
  })
}
