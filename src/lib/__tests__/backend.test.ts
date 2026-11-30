import { describe, expect, it } from 'vitest'
import { isTauri, loadWorkflowState, createEmptyWorkflow } from '../backend'
import { detectFromUserAgent, normalizeOS, renameCommand, pathSeparator } from '../platform'

describe('backend 适配层', () => {
  it('jsdom 环境下判定为 Web 端', () => {
    expect(isTauri()).toBe(false)
  })

  it('Web 端没有历史状态时返回 null', async () => {
    localStorage.clear()
    await expect(loadWorkflowState()).resolves.toBeNull()
  })

  it('空工作流从第 1 步开始', () => {
    const state = createEmptyWorkflow()
    expect(state.step).toBe(1)
    expect(state.roster).toBeNull()
    expect(state.fileSource.entries).toEqual([])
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
  })

  it('命令名与路径分隔符随平台变化', () => {
    expect(renameCommand('windows')).toBe('ren')
    expect(renameCommand('macos')).toBe('mv')
    expect(renameCommand('linux')).toBe('mv')
    expect(pathSeparator('windows')).toBe('\\')
    expect(pathSeparator('macos')).toBe('/')
  })
})
