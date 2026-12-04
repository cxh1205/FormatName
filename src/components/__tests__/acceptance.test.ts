import { beforeEach, describe, expect, it } from 'vitest'
import { nextTick } from 'vue'
import { mount } from '@vue/test-utils'
import Step6Execute from '../steps/Step6Execute.vue'
import PluginMarket from '../PluginMarket.vue'
import { resetPluginHost } from '../../lib/pluginHost'
import { resetWorkflow, useWorkflow } from '../../composables/useWorkflow'

const roster = {
  headers: ['姓名', '学号'],
  rows: [
    ['张三', '01'],
    ['李四', '02'],
  ],
  source: 'csv' as const,
}

beforeEach(async () => {
  await resetWorkflow()
  resetPluginHost()
})

describe('PluginMarket', () => {
  it('渲染内置插件，未在 3.0 提供的条目显示“即将推出”且安装按钮禁用', async () => {
    const wrapper = mount(PluginMarket)
    await nextTick()
    const plugins = wrapper.findAll('.plugin')

    expect(plugins.length).toBe(5)
    expect(wrapper.findAll('.plugin.future')).toHaveLength(4)
    expect(wrapper.text()).toContain('即将推出')

    const disabledInstallButtons = wrapper.findAll('button[disabled]')
    expect(disabledInstallButtons.length).toBeGreaterThanOrEqual(4)
    expect(wrapper.text()).toContain('纯文本提取')
  })
})

describe('Step6Execute', () => {
  function prepareWorkflow(): void {
    const flow = useWorkflow()
    flow.applyRoster(roster)
    flow.setKeywords(['姓名'])
    flow.setFormatSegments([{ id: 'f1', kind: 'field', value: '姓名' }])
    flow.setFileSource({
      mode: 'pasted-list',
      entries: ['张三的作业.docx'],
      pastedText: '张三的作业.docx',
    })
    flow.setMappings([{ fileName: '张三的作业.docx', rowIndex: 0 }])
  }

  it('网页端默认用系统 shell 生成命令，尾随菜单可切换并记住', async () => {
    prepareWorkflow()

    const wrapper = mount(Step6Execute)
    // 测试环境的 UA 在 src/test/setup.ts 中固定为 Windows → 默认 PowerShell
    const commands = () => wrapper.find('[data-testid="commands"]').text()
    expect(commands()).toContain("Rename-Item -LiteralPath '张三的作业.docx'")

    await wrapper.find('.menu-btn').trigger('click')
    const items = wrapper.findAll('.menu-item')
    expect(items.map((item) => item.text().replace('✓', '').trim())).toEqual([
      'PowerShell',
      'CMD',
      'Git Bash',
      'macOS Bash',
      'Linux Bash',
    ])

    await items[1].trigger('click')
    await nextTick()

    expect(commands()).toBe('ren "张三的作业.docx" "张三.docx"')
    // 回退命令默认收在折叠卡片里，内容是反向改名
    expect(wrapper.find('[data-testid="rollback-commands"]').text()).toBe(
      'ren "张三.docx" "张三的作业.docx"',
    )
    // 选中的 CMD 被追加到系统默认按钮之后，菜单按钮仍在末尾
    expect(wrapper.findAll('.tab').map((tab) => tab.text().trim())).toEqual(['PowerShell', 'CMD'])

    // 第 6 步不显示“下一步”按钮（只有底部的说明文字会提到）
    const nextButtons = wrapper.findAll('button').filter((button) => button.text().trim() === '下一步')
    expect(nextButtons).toHaveLength(0)
  })
})
