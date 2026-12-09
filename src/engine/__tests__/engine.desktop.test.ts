/**
 * 桌面端引擎的契约测试：用 fake `invoke` 验证参数与错误码。
 */

import { beforeEach, describe, expect, it, vi } from 'vitest'

const invoke = vi.fn()

vi.mock('@tauri-apps/api/core', () => ({
  invoke: (...args: unknown[]) => invoke(...args),
}))

vi.mock('@tauri-apps/api/event', () => ({
  listen: vi.fn(async () => () => {}),
  emit: vi.fn(async () => {}),
}))

vi.mock('@tauri-apps/api/window', () => ({
  getCurrentWindow: vi.fn(async () => ({
    onFocusChanged: vi.fn(async () => () => {}),
  })),
}))

import { desktopEngine } from '../desktop'

describe('桌面端引擎', () => {
  beforeEach(() => {
    invoke.mockReset()
  })

  it('能力位除插件外全部为真', () => {
    expect(desktopEngine.capabilities).toEqual({
      listFolder: true,
      executeRename: true,
      undoRename: true,
      pickFolder: true,
      cliGuide: true,
      sharedState: true,
      plugins: false,
    })
  })

  it('花名册字节走 base64，字段名是 camelCase', async () => {
    invoke.mockResolvedValue(null)
    await desktopEngine.parseRosterFile({
      name: '花名册.csv',
      mime: 'text/csv',
      bytes: new TextEncoder().encode('姓名\n张三'),
    })
    const [command, args] = invoke.mock.calls[0]
    expect(command).toBe('parse_roster_file')
    expect(args.name).toBe('花名册.csv')
    expect(args.hasHeader).toBe(true)
    expect(typeof args.bytes).toBe('string')
    // atob 给的是 latin1 字符串，按字节还原再解 UTF-8。
    const binary = atob(args.bytes)
    const bytes = Uint8Array.from(binary, (char) => char.charCodeAt(0))
    expect(new TextDecoder().decode(bytes)).toBe('姓名\n张三')
  })

  it('规则计算走 Rust，不在前端重复实现', async () => {
    invoke.mockResolvedValue({
      blockReason: 'NO_ROSTER',
      canAdvance: false,
      furthestReachable: 1,
      clampedStep: 1,
    })
    const result = await desktopEngine.evaluate({
      step: 1,
      rosterFingerprint: '',
      roster: null,
      selectedKeywords: [],
      formatSegments: [],
      fileSource: { mode: 'pasted-list', entries: [] },
      mappings: [],
      version: 2,
      revision: 0,
      updatedAt: '',
    })
    expect(invoke.mock.calls[0][0]).toBe('evaluate')
    expect(result.blockReason).toBe('NO_ROSTER')
  })

  it('错误码透传：Rust 的 LOCKED 变成 EngineError', async () => {
    invoke.mockRejectedValue({ code: 'LOCKED', message: '状态文件被占用' })
    await expect(
      desktopEngine.saveState({
        step: 1,
        rosterFingerprint: '',
        roster: null,
        selectedKeywords: [],
        formatSegments: [],
        fileSource: { mode: 'pasted-list', entries: [] },
        mappings: [],
        version: 2,
        revision: 0,
        updatedAt: '',
      }),
    ).rejects.toMatchObject({ code: 'LOCKED' })
  })

  it('未知错误码归到 INTERNAL', async () => {
    invoke.mockRejectedValue({ code: 'WHATEVER', message: '?' })
    await expect(desktopEngine.loadState()).rejects.toMatchObject({ code: 'INTERNAL' })
  })

  it('列目录把选项整成 camelCase', async () => {
    invoke.mockResolvedValue([])
    await desktopEngine.listFolder('D:/作业', {
      recursive: true,
      include: ['*.docx'],
      exclude: ['~$*'],
      sort: 'natural',
    })
    const [command, args] = invoke.mock.calls[0]
    expect(command).toBe('list_folder')
    expect(args.request.recursive).toBe(true)
    expect(args.request.include).toEqual(['*.docx'])
    expect(args.request.exclude).toEqual(['~$*'])
    expect(args.request.sort).toBe('natural')
  })

  it('保存状态带上期望的修订号', async () => {
    invoke.mockResolvedValue(8)
    const result = await desktopEngine.saveState(
      {
        step: 1,
        rosterFingerprint: '',
        roster: null,
        selectedKeywords: [],
        formatSegments: [],
        fileSource: { mode: 'pasted-list', entries: [] },
        mappings: [],
        version: 2,
        revision: 7,
        updatedAt: '',
      },
      7,
    )
    expect(result).toEqual({ revision: 8 })
    expect(invoke.mock.calls[0][1].expectedRevision).toBe(7)
  })

  it('fmn 状态透传安装版信息', async () => {
    invoke.mockResolvedValue({
      found: true,
      path: 'C:/Program Files/FormatName/FormatName.exe',
      version: '3.1.1',
      expectedVersion: '3.1.1',
      downloadUrl: 'https://example.invalid/fmn.exe',
      releaseUrl: 'https://example.invalid/releases',
      installHint: ['把 fmn 放进 PATH'],
    })
    const status = await desktopEngine.cliStatus()
    expect(status.found).toBe(true)
    expect(status.installHint).toHaveLength(1)
  })

  it('打开外部链接走 open_url 命令', async () => {
    invoke.mockResolvedValue(null)
    await desktopEngine.openUrl('https://example.invalid/releases')
    expect(invoke.mock.calls[0][0]).toBe('open_url')
    expect(invoke.mock.calls[0][1]).toEqual({ url: 'https://example.invalid/releases' })
  })

  it('订阅状态变化会拿到取消订阅的函数', async () => {
    const dispose = await desktopEngine.onStateChanged(() => {})
    expect(typeof dispose).toBe('function')
    dispose()
  })
})
