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
  it('字段面板包含花名册全部表头，编排区整块可拖', async () => {
    const flow = useWorkflow()
    await flow.applyRoster(roster)
    await flow.setKeywords(['姓名'])
    await flow.setFormatSegments([{ id: 'f1', kind: 'field', value: '姓名' }])

    const wrapper = mount(Step3Format)
    await nextTick()

    const fieldTexts = wrapper
      .findAll('.palette-items')[0]
      .findAll('.palette-btn')
      .map((node) => node.text().replace('+', '').trim())
    expect(fieldTexts).toEqual(['姓名', '学号', '班级'])

    const draggables = wrapper.findAllComponents(VueDraggable)
    expect(draggables).toHaveLength(1)
    const formatList = draggables[0]
    expect(formatList.props('filter')).toBe('.segment-remove')
    expect(formatList.props('handle')).toBeUndefined()
    expect(formatList.props('group')).toBe('format')
  })

  it('末尾添加分隔符后，实时预览里能看到它', async () => {
    const flow = useWorkflow()
    await flow.applyRoster(roster)
    await flow.setKeywords(['姓名'])
    await flow.setFormatSegments([{ id: 'f1', kind: 'field', value: '姓名' }])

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

  it('自定义分隔符含非法字符时按钮变红并禁用', async () => {
    const flow = useWorkflow()
    await flow.applyRoster(roster)
    await flow.setKeywords(['姓名'])
    await flow.setFormatSegments([{ id: 'f1', kind: 'field', value: '姓名' }])

    const wrapper = mount(Step3Format)
    await nextTick()

    const input = wrapper.find('input[aria-label="自定义分隔符"]')
    await input.setValue('a/b')

    const addButton = wrapper
      .findAll('button')
      .find((button) => button.text().trim() === '添加')
    expect(addButton?.classes()).toContain('btn-danger')
    expect(addButton?.attributes('disabled')).toBeDefined()
    expect(wrapper.find('.sep-error').text()).toContain('文件名不支持')
    expect(input.classes()).toContain('invalid')
  })

  it('花名册列里出现非法字符时，字段面板与编排区都标红并带原因', async () => {
    const dirtyRoster = {
      headers: ['姓名', '备注'],
      rows: [
        ['张三', 'a/b'],
        ['李四', '正常'],
      ],
      source: 'csv' as const,
    }

    const flow = useWorkflow()
    await flow.applyRoster(dirtyRoster)
    await flow.setKeywords(['姓名'])
    await flow.setFormatSegments([{ id: 'f1', kind: 'field', value: '备注' }])

    const wrapper = mount(Step3Format)
    await nextTick()

    const invalidSegment = wrapper.find('.segment.invalid')
    expect(invalidSegment.exists()).toBe(true)
    expect(invalidSegment.attributes('title')).toContain('文件名不支持')

    const remarkPalette = wrapper
      .findAll('.field-btn')
      .find((button) => button.text().includes('备注'))
    expect(remarkPalette?.classes()).toContain('invalid')
    expect(remarkPalette?.attributes('title')).toContain('1 个单元格')
    expect(wrapper.find('.column-warning').text()).toContain('备注')
  })
})
