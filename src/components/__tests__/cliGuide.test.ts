/**
 * 设置页「命令行 fmn」引导的组件测试。
 *
 * 用 fake engine 覆盖桌面端路径：能力位打开 → 渲染引导区块 →
 * 点「下载 fmn」走 engine.openUrl。
 */

import { beforeEach, describe, expect, it, vi } from 'vitest'
import { flushPromises, mount } from '@vue/test-utils'

const cliStatus = vi.fn()
const openUrl = vi.fn()

vi.mock('../../engine', async (importOriginal) => {
  const actual = await importOriginal<typeof import('../../engine')>()
  const base = actual.createWebEngine()
  const fake = new Proxy(base, {
    get(target, property) {
      if (property === 'capabilities') {
        return { ...target.capabilities, cliGuide: true }
      }
      if (property === 'cliStatus') return cliStatus
      if (property === 'openUrl') return openUrl
      const value = Reflect.get(target, property)
      return typeof value === 'function' ? value.bind(target) : value
    },
  })
  return { ...actual, engine: fake }
})

import CliGuide from '../CliGuide.vue'

beforeEach(() => {
  cliStatus.mockReset()
  openUrl.mockReset()
  cliStatus.mockResolvedValue({
    found: true,
    path: 'C:/Program Files/FormatName/FormatName.exe',
    version: '3.1.1',
    expectedVersion: '3.1.1',
    downloadUrl: 'https://example.invalid/fmn.exe',
    releaseUrl: 'https://example.invalid/releases',
    installHint: ['把 fmn 放进 PATH'],
  })
})

describe('设置页的命令行 fmn 引导', () => {
  it('显示已安装的桌面版与安装提示', async () => {
    const wrapper = mount(CliGuide)
    await flushPromises()

    expect(wrapper.text()).toContain('命令行 fmn')
    expect(wrapper.text()).toContain('已安装桌面版：3.1.1')
    expect(wrapper.text()).toContain('把 fmn 放进 PATH')
  })

  it('点「下载 fmn」交给引擎打开链接', async () => {
    const wrapper = mount(CliGuide)
    await flushPromises()

    const button = wrapper.findAll('button').find((item) => item.text().trim() === '下载 fmn')
    expect(button).toBeTruthy()
    await button?.trigger('click')

    expect(openUrl).toHaveBeenCalledWith('https://example.invalid/fmn.exe')
  })

  it('没有检测到桌面版时给出提示', async () => {
    cliStatus.mockResolvedValue({
      found: false,
      expectedVersion: '3.1.1',
      downloadUrl: 'https://example.invalid/fmn.exe',
      releaseUrl: 'https://example.invalid/releases',
      installHint: [],
    })
    const wrapper = mount(CliGuide)
    await flushPromises()

    expect(wrapper.text()).toContain('没有检测到已安装的 FormatName 桌面版。')
  })
})
