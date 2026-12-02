import { beforeEach, describe, expect, it } from 'vitest'
import { nextTick } from 'vue'
import { mount } from '@vue/test-utils'
import FileSourceInput from '../FileSourceInput.vue'
import { resetWorkflow } from '../../composables/useWorkflow'

beforeEach(async () => {
  await resetWorkflow()
})

describe('FileSourceInput（网页端）', () => {
  it('取文件名的命令块排在输入框上方', async () => {
    const wrapper = mount(FileSourceInput)
    await nextTick()

    const commands = wrapper.find('[data-testid="commands"]')
    const textarea = wrapper.find('textarea')
    expect(commands.exists()).toBe(true)
    expect(textarea.exists()).toBe(true)

    // commands 必须在 textarea 之前
    expect(
      commands.element.compareDocumentPosition(textarea.element) & Node.DOCUMENT_POSITION_FOLLOWING,
    ).toBeTruthy()

    expect(wrapper.text()).toContain('获取文件名列表（自动复制）')
    expect(wrapper.text()).toContain('如何打开终端')
  })
})
