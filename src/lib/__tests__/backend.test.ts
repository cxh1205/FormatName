import { describe, expect, it, vi } from 'vitest'
import {
  clearWorkflowState,
  createEmptyWorkflow,
  isTauri,
  loadWorkflowState,
  saveWorkflowState,
  WEB_STATE_KEY,
} from '../backend'
import {
  applyPlatformString,
  detectFromUserAgent,
  detectOS,
  osLabel,
  normalizeOS,
  pathSeparator,
  renameCommand,
  resetPlatformCache,
} from '../platform'
import { STATE_SCHEMA_VERSION } from '../types'

describe('backend 适配层', () => {
  it('jsdom 环境下判定为 Web 端', () => {
    expect(isTauri()).toBe(false)
    expect((window as unknown as Record<string, unknown>).__TAURI__).toBeUndefined()
  })

  it('注入了 __TAURI__ 时判定为桌面端', () => {
    ;(window as unknown as Record<string, unknown>).__TAURI__ = {}
    try {
      expect(isTauri()).toBe(true)
    } finally {
      delete (window as unknown as Record<string, unknown>).__TAURI__
    }
  })

  it('Web 端没有历史状态时返回 null', async () => {
    localStorage.clear()
    await expect(loadWorkflowState()).resolves.toBeNull()
  })

  it('Web 端保存后可以原样读回', async () => {
    localStorage.clear()
    const state = { ...createEmptyWorkflow(), step: 3 as const }
    await saveWorkflowState(state)
    await expect(loadWorkflowState()).resolves.toEqual(state)
    expect(localStorage.getItem(WEB_STATE_KEY)).toBeTruthy()
  })

  it('脏数据被丢弃并清理，不会让启动失败', async () => {
    localStorage.setItem(WEB_STATE_KEY, '{"step": 2, "roster"')
    await expect(loadWorkflowState()).resolves.toBeNull()
    expect(localStorage.getItem(WEB_STATE_KEY)).toBeNull()
  })

  it('清空后回到没有历史状态', async () => {
    await saveWorkflowState(createEmptyWorkflow())
    await clearWorkflowState()
    await expect(loadWorkflowState()).resolves.toBeNull()
  })

  it('网页端没有窗口标题栏控件', async () => {
    const { windowChrome, minimizeWindow } = await import('../backend')
    expect(windowChrome()).toBe('none')
    await expect(minimizeWindow()).resolves.toBeUndefined()
  })

  it('空工作流从第 1 步开始', () => {
    const state = createEmptyWorkflow()
    expect(state.step).toBe(1)
    expect(state.roster).toBeNull()
    expect(state.fileSource.entries).toEqual([])
    expect(state.version).toBe(STATE_SCHEMA_VERSION)
  })

  it('Web 端不执行重命名', async () => {
    const { renameFiles } = await import('../backend')
    await expect(renameFiles('D:\\作业', { pairs: [] })).rejects.toThrow('Web 端不执行重命名')
  })

  it('Web 端不列目录', async () => {
    const { listFiles } = await import('../backend')
    await expect(listFiles('D:\\作业')).rejects.toThrow('Web 端不列目录')
  })
})

describe('platform 平台识别', () => {
  it('归一化 plugin-os 的返回值', () => {
    expect(normalizeOS('Windows')).toBe('windows')
    expect(normalizeOS('macOS')).toBe('macos')
    expect(normalizeOS('linux')).toBe('linux')
    expect(normalizeOS('plan9')).toBeNull()
  })

  it('从 User-Agent 推断平台', () => {
    expect(detectFromUserAgent('Mozilla/5.0 (Windows NT 10.0; Win64; x64)')).toBe('windows')
    expect(detectFromUserAgent('Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7)')).toBe('macos')
    expect(detectFromUserAgent('Mozilla/5.0 (X11; Linux x86_64)')).toBe('linux')
    expect(detectFromUserAgent('Mozilla/5.0 (Linux; Android 14)')).toBe('linux')
  })

  it('识别不出时兜底为 Windows', () => {
    expect(detectFromUserAgent('SomeWeirdBrowser/1.0')).toBe('windows')
  })

  it('命令名与路径分隔符随平台变化', () => {
    expect(renameCommand('windows')).toBe('ren')
    expect(renameCommand('macos')).toBe('mv')
    expect(renameCommand('linux')).toBe('mv')
    expect(pathSeparator('windows')).toBe('\\')
    expect(pathSeparator('macos')).toBe('/')
    expect(pathSeparator('linux')).toBe('/')
  })

  it('桌面端回填的平台优先于 UA 推断，且可重置', () => {
    resetPlatformCache()
    vi.stubGlobal('navigator', { userAgent: 'Mozilla/5.0 (X11; Linux x86_64)' })
    expect(detectOS()).toBe('linux')

    expect(applyPlatformString('macOS')).toBe('macos')
    expect(detectOS()).toBe('macos')

    expect(applyPlatformString('plan9')).toBeNull()
    expect(detectOS()).toBe('macos')

    resetPlatformCache()
    expect(detectOS()).toBe('linux')
    vi.unstubAllGlobals()
    resetPlatformCache()
  })

  it('三平台的中文显示名', () => {
    expect(osLabel('windows')).toBe('Windows')
    expect(osLabel('macos')).toBe('macOS')
    expect(osLabel('linux')).toBe('Linux')
  })
})
