import { beforeEach, describe, expect, it } from 'vitest'
import { nextTick } from 'vue'
import { mount } from '@vue/test-utils'
import { VueDraggable } from 'vue-draggable-plus'
import Step3Format from '../steps/Step3Format.vue'
import { resetWorkflow, useWorkflow } from '../../composables/useWorkflow'

const roster = {
  headers: ['姓名', '学号', '班级'],
  rows: [['张三', '01', '三班']],
  source: 'csv' as const,
}

beforeEach(async () => {
  await resetWorkflow()
})

describe('Step3Format', () => {
  it('字段面板包含花名册全部表头，全部可拖入编排区', async () => {
    const flow = useWorkflow()
    flow.applyRoster(roster)
    flow.setKeywords(['姓名'])
    flow.setFormatSegments([{ id: 'f1', kind: 'field', value: '姓名' }])

    const wrapper = mount(Step3Format)
    await nextTick()

    const fieldTexts = wrapper
      .findAll('.palette-items')[0]
      .findAll('.palette-btn')
      .map((node) => node.text().replace('+', '').trim())
    expect(fieldTexts).toEqual(['姓名', '学号', '班级'])

    const draggables = wrapper.findAllComponents(VueDraggable)
    expect(draggables.length).toBeGreaterThanOrEqual(3)

    // 编排区：整块可拖（没有 handle），只有删除按钮被排除
    const formatList = draggables[0]
    expect(formatList.props('filter')).toBe('.segment-remove')
    expect(formatList.props('handle')).toBeUndefined()
    expect(formatList.props('group')).toBe('format')

    // 调色板：拖出时克隆，不允许拖回
    const palettes = draggables.slice(1)
    for (const palette of palettes) {
      const group = palette.props('group') as { name: string; pull: string; put: boolean }
      expect(group).toMatchObject({ name: 'format', pull: 'clone', put: false })
    }
  })

  it('末尾添加分隔符后，实时预览里能看到它', async () => {
    const flow = useWorkflow()
    flow.applyRoster(roster)
    flow.setKeywords(['姓名'])
    flow.setFormatSegments([{ id: 'f1', kind: 'field', value: '姓名' }])

    const wrapper = mount(Step3Format)
    await nextTick()

    const underscore = wrapper
      .findAll('.sep-btn')
      .find((button) => button.text().trim() === '_')
    expect(underscore).toBeTruthy()
    await underscore!.trigger('click')
    await nextTick()

    expect(wrapper.find('.preview-name').text()).toBe('张三_')
  })
})
