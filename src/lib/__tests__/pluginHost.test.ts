import { beforeEach, describe, expect, it } from 'vitest'
import {
  BUILTIN_MANIFESTS,
  canInstall,
  getInstance,
  getInstances,
  install,
  registerBuiltins,
  registerManifest,
  resetPluginHost,
  run,
  uninstall,
} from '../pluginHost'
import type { PluginManifest } from '../types'

const demo: PluginManifest = {
  id: 'demo',
  name: '演示插件',
  version: '1.0.0',
  description: '测试用',
  supportedExtensions: ['.txt'],
  runtimeDependency: 'none',
  installSource: {},
  capabilities: ['extract-text'],
  requiresProgress: false,
  requiresCancel: false,
  availableInV3: true,
}

beforeEach(() => {
  resetPluginHost()
})

describe('插件注册', () => {
  it('注册后出现在实例列表里，初始未安装', () => {
    const instance = registerManifest(demo)
    expect(instance.status).toBe('not-installed')
    expect(getInstances()).toHaveLength(1)
    expect(getInstance('demo')?.manifest.name).toBe('演示插件')
  })

  it('重复注册保留安装状态', async () => {
    registerManifest(demo)
    await install('demo')
    registerManifest({ ...demo, description: '更新后的描述' })
    expect(getInstance('demo')?.status).toBe('installed')
    expect(getInstance('demo')?.manifest.description).toBe('更新后的描述')
  })

  it('缺少 id 或 name 时拒绝注册', () => {
    expect(() => registerManifest({ ...demo, id: '' })).toThrow()
    expect(() => registerManifest({ ...demo, name: '' })).toThrow()
  })

  it('registerBuiltins 幂等，可用插件排在前面', () => {
    registerBuiltins()
    registerBuiltins()
    expect(getInstances()).toHaveLength(BUILTIN_MANIFESTS.length)
    expect(getInstances()[0].manifest.availableInV3).toBe(true)
    expect(canInstall(BUILTIN_MANIFESTS[0])).toBe(true)
    expect(canInstall(BUILTIN_MANIFESTS[1])).toBe(false)
  })
})

describe('插件安装与卸载', () => {
  it('可安装的插件安装后状态为 installed', async () => {
    registerManifest(demo)
    const instance = await install('demo')
    expect(instance.status).toBe('installed')
  })

  it('availableInV3 为 false 的插件拒绝安装', async () => {
    registerManifest({ ...demo, id: 'future', availableInV3: false })
    await expect(install('future')).rejects.toThrow('内容识别将在后续版本提供')
    expect(getInstance('future')?.status).toBe('not-installed')
  })

  it('未注册的插件报错', async () => {
    await expect(install('missing')).rejects.toThrow('插件未注册')
  })

  it('卸载回到未安装', async () => {
    registerManifest(demo)
    await install('demo')
    expect(uninstall('demo').status).toBe('not-installed')
    expect(getInstance('demo')?.binaryPath).toBeUndefined()
  })
})

describe('插件调用（3.0 只留签名）', () => {
  it('拒绝在 3.0 中实际提取内容', async () => {
    registerManifest(demo)
    await install('demo')
    // Web 环境下先命中环境判断，桌面端会命中「未启用」判断；两者都必须是错误。
    await expect(run('demo', '/tmp/a.txt')).rejects.toThrow()
  })

  it('不可用插件直接说明原因', async () => {
    registerManifest({ ...demo, id: 'future', availableInV3: false })
    await expect(run('future', '/tmp/a.txt')).rejects.toThrow('内容识别将在后续版本提供')
  })

  it('已取消的 signal 优先报错', async () => {
    registerManifest(demo)
    const controller = new AbortController()
    controller.abort()
    await expect(run('demo', '/tmp/a.txt', { signal: controller.signal })).rejects.toThrow()
  })
})
