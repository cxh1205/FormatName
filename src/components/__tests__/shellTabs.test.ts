import { describe, expect, it } from 'vitest'
import { nextTick } from 'vue'
import { mount } from '@vue/test-utils'
import ShellTabs from '../ShellTabs.vue'

/** 测试环境的 UA 在 src/test/setup.ts 中固定为 Windows，默认 shell 是 PowerShell。 */
describe('ShellTabs', () => {
  it('切回默认 shell 后仍保留最近一次选择，且只保留一个', async () => {
    const wrapper = mount(ShellTabs)
    await nextTick()

    const tabTexts = (): string[] => wrapper.findAll('.tab').map((tab) => tab.text().trim())
    const openMenu = async (): Promise<void> => {
      await wrapper.find('.menu-btn').trigger('click')
      await nextTick()
    }
    const pick = async (label: string): Promise<void> => {
      const item = wrapper.findAll('.menu-item').find((node) => node.text().replace('✓', '').trim() === label)
      expect(item).toBeTruthy()
      await item!.trigger('click')
      await nextTick()
    }

    // 初始只有系统默认
    expect(tabTexts()).toEqual(['PowerShell'])

    // 选择 CMD：追加到默认按钮后面
    await openMenu()
    await pick('CMD')
    expect(tabTexts()).toEqual(['PowerShell', 'CMD'])
    expect(wrapper.find('.tab.active').text().trim()).toBe('CMD')

    // 切回默认：CMD 仍然留在 tablist 里，只是不再高亮
    const defaultTab = wrapper.findAll('.tab')[0]
    await defaultTab.trigger('click')
    expect(tabTexts()).toEqual(['PowerShell', 'CMD'])
    expect(wrapper.find('.tab.active').text().trim()).toBe('PowerShell')

    // 再选 Git Bash：只保留最新的这一个非默认项
    await openMenu()
    await pick('Git Bash')
    expect(tabTexts()).toEqual(['PowerShell', 'Git Bash'])
    expect(wrapper.find('.tab.active').text().trim()).toBe('Git Bash')
  })
})
