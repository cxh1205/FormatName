import { beforeEach, describe, expect, it, vi } from 'vitest'
import { nextTick } from 'vue'
import { mount } from '@vue/test-utils'
import Step3Format from '../steps/Step3Format.vue'
import { resetWorkflow, useWorkflow } from '../../composables/useWorkflow'

const roster = {
  headers: ['姓名', '学号'],
  rows: [['张三', '01']],
  source: 'csv' as const,
}

function makeRect(left: number, top: number, width: number, height: number): DOMRect {
  return {
    x: left,
    y: top,
    left,
    top,
    width,
    height,
    right: left + width,
    bottom: top + height,
    toJSON: () => ({}),
  } as DOMRect
}

function pointerEvent(type: string, x: number, y: number): MouseEvent {
  return new MouseEvent(type, { bubbles: true, cancelable: true, button: 0, clientX: x, clientY: y })
}

beforeEach(async () => {
  await resetWorkflow()
  vi.restoreAllMocks()
})

describe('调色板拖入编排区', () => {
  it('从字段面板拖到编排区会新增一个段', async () => {
    const flow = useWorkflow()
    await flow.applyRoster(roster)
    await flow.setKeywords(['姓名'])
    await flow.setFormatSegments([{ id: 'f1', kind: 'field', value: '姓名' }])

    const wrapper = mount(Step3Format, { attachTo: document.body })
    await nextTick()

    const formatList = wrapper.find('.segment-list').element as HTMLElement
    const paletteList = wrapper.find('.palette-items').element as HTMLElement
    const paletteButton = wrapper.find('.field-btn').element as HTMLElement
    const existingSegment = wrapper.find('.segment').element as HTMLElement

    vi.spyOn(Element.prototype, 'getBoundingClientRect').mockImplementation(function (this: Element) {
      if (this === formatList) return makeRect(0, 100, 600, 160)
      if (this === paletteList) return makeRect(0, 400, 600, 80)
      if (this === paletteButton) return makeRect(10, 410, 120, 28)
      if (this === existingSegment) return makeRect(10, 110, 120, 28)
      return makeRect(0, 0, 100, 30)
    })

    paletteButton.dispatchEvent(pointerEvent('pointerdown', 20, 420))
    await nextTick()

    window.dispatchEvent(pointerEvent('pointermove', 40, 300))
    window.dispatchEvent(pointerEvent('pointermove', 40, 150))
    await nextTick()
    expect(wrapper.find('.segment-list').classes()).toContain('drop-active')

    window.dispatchEvent(pointerEvent('pointerup', 40, 150))
    await nextTick()
    await nextTick()

    expect(wrapper.findAll('.segment')).toHaveLength(2)
    wrapper.unmount()
  })

  it('点击调色板按钮追加到末尾', async () => {
    const flow = useWorkflow()
    await flow.applyRoster(roster)
    await flow.setKeywords(['姓名'])
    await flow.setFormatSegments([{ id: 'f1', kind: 'field', value: '姓名' }])

    const wrapper = mount(Step3Format)
    await nextTick()

    await wrapper.find('.field-btn').trigger('click')
    await nextTick()

    const values = wrapper.findAll('.segment-field').map((node) => node.text())
    expect(values).toEqual(['姓名', '姓名'])
    wrapper.unmount()
  })
})
